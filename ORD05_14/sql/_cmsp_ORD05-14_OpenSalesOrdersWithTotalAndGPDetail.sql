/* ============================================================================
   Report : ORD05-14 - Open Sales Orders with Total & GP Detail
   v3: LineType-aware value/cost logic, confirmed against real sample data.

   LineType classification (confirmed via sample rows):
     '1' -> Stock item      : value = MPrice (UOM-aware), cost = InvWarehouse.UnitCost (UOM-aware)
     '4','5' -> Misc charge : value = NMscChargeValue (flat), cost = NMscChargeCost (flat)
     '6' -> Comment line    : no value/cost - excluded from totals
     '7' -> Non-stock item  : value = MPrice (flat), cost = MUnitCost (flat) -- matches %OrdLinCostNonS

   This replaces the earlier "everything not LineType=1 is non-stock" logic,
   which incorrectly zeroed-out real freight/charge values and would have
   let comment lines pollute cost totals.

   v4 update: VALIDATED against two real report runs (order B12690, B14039).
   %OSQty, %OrdLineValue (stock), %OrdLineTotal, %LineMargin, and %LineGP all
   matched the legacy report exactly once %LineGP was changed from ROUND to
   TRUNCATE at 1 decimal (see below). This is strong confirmation the core
   value/cost/margin logic is correct.

   ⚠ STILL UNCONFIRMED (not exercised by the two validated orders so far,
   since neither contained these line types/branches):
     - Non-stock (LineType='7') value/cost formula - only 1 row of this type
       exists in the sample data, never appeared in a validated order
     - The divide-branch (MMulDivPrcFct = 'D') arithmetic for stock items -
       both validated orders happened to use the '<>D' (multiply) branch
     - Whether %OrdLineCostChr is a distinct component from %OrdLineCostOth,
       or an alias/subtotal of the same charge cost
     - IMPORTANT: if you build %OrdValue/%OrdGP as SSRS group/report-scope
       aggregates rather than in SQL, make sure the GP% expression there ALSO
       truncates to 1 decimal (e.g. via a custom code function), not the
       default SSRS "N1"/"P1" format string, which rounds - that would
       silently reintroduce this exact mismatch at the subtotal/total level.
   ============================================================================ */

CREATE OR ALTER PROCEDURE dbo._cmsp_ORD05_14_OpenSalesOrdersWithTotalAndGPDetail
(
    @StartBranch    CHAR(2),
    @EndBranch      CHAR(2),
    @OrderNum       CHAR(6)          -- exclusive lower bound: SalesOrder > @OrderNum
)
AS
BEGIN
    SET NOCOUNT ON;

    ;WITH Base AS
    (
        SELECT
            sm.SalesOrder,
            sm.SourceWarehouse,
            sm.TargetWarehouse,
            sm.Customer,
            ac.Name                                    AS CustomerName,
            sm.Branch,
            sm.OrderType,
            sm.OrderStatus,
            sm.EntrySystemDate,
            sm.ReqShipDate,
            sm.Salesperson,
            sm.CustomerPoNumber,
            sm.LastOperator,
            sm.SpecialInstrs,
            sm.ShippingInstrs,

            sd.SalesOrderLine,
            sd.LineType,
            sd.MStockCode,
            sd.NComment,
            sd.MStockDes,
            sd.MWarehouse,
            sd.MPrice,
            sd.NMscChargeValue,
            sd.NMscChargeCost,
            sd.MPriceUom,
            sd.MPriceCode,
            sd.MOrderQty,
            sd.MShipQty,
            sd.MBackOrderQty,
            sd.MOrderUom,
            sd.MLineShipDate,
            sd.MStockingUom,
            sd.MUnitCost,
            sd.MConvFactOrdUm,
            sd.MMulDivPrcFct,

            im.StockUom                                AS InvStockUom,
            iw.UnitCost                                AS WhseUnitCost,

            -- %OSQty : Outstanding Qty  [VERIFIED]
            (sd.MShipQty + sd.MBackOrderQty)            AS OSQty

        FROM dbo.SorMaster        AS sm
        INNER JOIN dbo.ArCustomer AS ac ON ac.Customer   = sm.Customer
        INNER JOIN dbo.SorDetail  AS sd ON sd.SalesOrder = sm.SalesOrder
        LEFT  JOIN dbo.InvMaster    AS im ON im.StockCode = sd.MStockCode
        LEFT  JOIN dbo.InvWarehouse AS iw ON iw.StockCode = sd.MStockCode
                                          AND iw.Warehouse = sd.MWarehouse
        WHERE   sm.Branch BETWEEN @StartBranch AND @EndBranch
            AND sm.Branch <> 'BT'
            AND sm.SalesOrder > @OrderNum
            AND ( sm.OrderStatus BETWEEN '0' AND '4' OR sm.OrderStatus = 'S' )
    ),

    Calc AS
    (
        SELECT
            b.*,

            -- ---------- %OrdLineValue / %OrdLineValueD : LineType = '1' (stock) ----------
            -- Confirmed condition: IF MMulDivPrcFct <> 'D' THEN MPrice * MConvFactOrdUm * %OSQty
            CASE WHEN b.LineType = '1' AND b.MMulDivPrcFct <> 'D'
                 THEN b.MPrice * b.MConvFactOrdUm * b.OSQty
                 WHEN b.LineType = '1' AND b.MMulDivPrcFct = 'D'
                 THEN (b.MPrice / NULLIF(b.MConvFactOrdUm, 0)) * b.OSQty
                 ELSE NULL
            END                                                         AS StockLineValue,

            -- ---------- Non-stock value : LineType = '7' [inferred flat, no UOM math] ----------
            CASE WHEN b.LineType = '7'
                 THEN b.MPrice * b.OSQty
                 ELSE NULL
            END                                                         AS NonStockLineValue,

            -- ---------- Charge value : LineType IN ('4','5') [confirmed flat, no UOM/qty math] ----------
            CASE WHEN b.LineType IN ('4','5')
                 THEN b.NMscChargeValue
                 ELSE NULL
            END                                                         AS ChargeLineValue,

            -- ---------- %OrdLineCost : LineType = '1', UOM already matches stock UOM ----------
            CASE WHEN b.LineType = '1' AND b.MOrderUom = b.InvStockUom
                 THEN ISNULL(b.WhseUnitCost, b.MUnitCost) * b.OSQty
                 ELSE NULL
            END                                                         AS StockLineCost,

            -- ---------- %OrdLineCostAID : LineType = '1', UOM conversion needed [⚠ VERIFY calc] ----------
            CASE WHEN b.LineType = '1' AND b.MOrderUom <> b.InvStockUom
                 THEN (ISNULL(b.WhseUnitCost, b.MUnitCost) / NULLIF(b.MConvFactOrdUm, 0)) * b.OSQty
                 ELSE NULL
            END                                                         AS StockLineCostAltD,

            -- ---------- %OrdLinCostNonS : LineType = '7' [confirmed flat, no InvWarehouse lookup] ----------
            CASE WHEN b.LineType = '7'
                 THEN b.MUnitCost * b.OSQty
                 ELSE NULL
            END                                                         AS NonStockLineCost,

            -- ---------- %OrdLineCostOth : LineType IN ('4','5') [confirmed flat] ----------
            CASE WHEN b.LineType IN ('4','5')
                 THEN b.NMscChargeCost
                 ELSE NULL
            END                                                         AS ChargeLineCost

        FROM Base b
    ),

    Rollup AS
    (
        SELECT
            c.*,

            -- %OrdLineTotal : Total Value of Order Line (0 for comment lines, LineType='6')
            COALESCE(c.StockLineValue, c.NonStockLineValue, c.ChargeLineValue, 0)   AS OrdLineTotal,

            -- %OrdLineCostTot : Total Cost of Order Line (0 for comment lines)
            COALESCE(c.StockLineCost, c.StockLineCostAltD, c.NonStockLineCost, c.ChargeLineCost, 0) AS OrdLineCostTot

        FROM Calc c
    )

    SELECT
        r.SalesOrder,
        r.Branch,
        r.SourceWarehouse,
        r.TargetWarehouse,
        r.Customer,
        r.CustomerName,
        r.OrderType,
        r.OrderStatus,
        r.EntrySystemDate,
        r.ReqShipDate,
        r.Salesperson,
        r.CustomerPoNumber,
        r.SalesOrderLine,
        r.LineType,
        r.MStockCode,
        r.NComment,
        r.MStockDes,
        r.MPrice,
        r.NMscChargeValue,
        r.MPriceUom,
        r.MPriceCode,
        r.MOrderQty,
        r.MShipQty,
        r.MBackOrderQty,
        r.MOrderUom,
        r.MLineShipDate,
        r.MStockingUom,
        r.MUnitCost,
        r.WhseUnitCost,
        r.LastOperator,
        r.SpecialInstrs,
        r.ShippingInstrs,

        r.OSQty                                                        AS [%OSQty],
        r.OrdLineTotal                                                 AS [%OrdLineTotal],
        r.OrdLineCostTot                                                AS [%OrdLineCostTot],

        -- %LineMargin  [⚠ VERIFY]
        (r.OrdLineTotal - r.OrdLineCostTot)                             AS [%LineMargin],

        -- %LineGP  [VERIFIED against real report output: B12690 order-level 26.371821% -> shows
        -- 26.3; B14039 line 3 exact 36.49% -> shows 36.4; order-level 43.572212% -> shows 43.5.
        -- All three confirm TRUNCATION to 1 decimal, not rounding. ROUND(x, 1, 1) truncates in
        -- T-SQL (the third argument makes it truncate instead of round).]
        CASE WHEN r.OrdLineTotal = 0 THEN 0
             ELSE ROUND( (r.OrdLineTotal - r.OrdLineCostTot)
                          / r.OrdLineTotal * 100.0, 1, 1)   -- truncate to 1 decimal
        END                                                             AS [%LineGP]

    FROM Rollup r
    ORDER BY
        r.SalesOrder ASC,
        r.Branch ASC,
        r.SalesOrderLine ASC;

END
GO

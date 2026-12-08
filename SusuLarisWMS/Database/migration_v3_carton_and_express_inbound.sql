-- ============================================================================
-- FreshMartWMS V3 Migration — Carton/Multi-UOM, Direct Backroom Sale & Express Inbound
-- Idempotent migration on db_minimarket_fefo.
-- ============================================================================

USE db_minimarket_fefo;
GO

-- 1. Add Carton / Pack UOM columns to ms_products
IF COL_LENGTH(N'dbo.ms_products', N'carton_barcode_ean') IS NULL
BEGIN
    ALTER TABLE dbo.ms_products
        ADD carton_barcode_ean NVARCHAR(50) NULL;
END;
GO

IF COL_LENGTH(N'dbo.ms_products', N'pcs_per_carton') IS NULL
BEGIN
    ALTER TABLE dbo.ms_products
        ADD pcs_per_carton INT NOT NULL
            CONSTRAINT DF_ms_products_pcs_per_carton DEFAULT (1)
            CONSTRAINT CK_ms_products_pcs_per_carton CHECK (pcs_per_carton >= 1);
END;
GO

IF COL_LENGTH(N'dbo.ms_products', N'carton_selling_price') IS NULL
BEGIN
    ALTER TABLE dbo.ms_products
        ADD carton_selling_price DECIMAL(12,2) NULL;
END;
GO

-- 2. Seed realistic Carton Barcodes, Pack Sizes, and Carton Selling Prices on existing SKUs
UPDATE dbo.ms_products
SET carton_barcode_ean   = N'18991001001008',
    pcs_per_carton       = 12,
    carton_selling_price = 210000.00
WHERE sku_code = N'UHT-FC-1L' AND carton_barcode_ean IS NULL;

UPDATE dbo.ms_products
SET carton_barcode_ean   = N'18991001002005',
    pcs_per_carton       = 24,
    carton_selling_price = 150000.00
WHERE sku_code = N'UHT-CK-250' AND carton_barcode_ean IS NULL;

UPDATE dbo.ms_products
SET carton_barcode_ean   = N'18992002001001',
    pcs_per_carton       = 40,
    carton_selling_price = 124000.00
WHERE sku_code = N'MIE-GRG-85' AND carton_barcode_ean IS NULL;

UPDATE dbo.ms_products
SET carton_barcode_ean   = N'18992002002008',
    pcs_per_carton       = 40,
    carton_selling_price = 120000.00
WHERE sku_code = N'MIE-STO-75' AND carton_barcode_ean IS NULL;

UPDATE dbo.ms_products
SET carton_barcode_ean   = N'18993003001004',
    pcs_per_carton       = 24,
    carton_selling_price = 324000.00
WHERE sku_code = N'SAU-SMB-335' AND carton_barcode_ean IS NULL;

UPDATE dbo.ms_products
SET carton_barcode_ean   = N'18994004001007',
    pcs_per_carton       = 20,
    carton_selling_price = 220000.00
WHERE sku_code = N'SNK-KRP-68' AND carton_barcode_ean IS NULL;
GO

-- 3. Expand tr_stock_movements.movement_type CHECK constraint to allow DIRECT_BACKROOM_SALE
DECLARE @ckMov SYSNAME;
SELECT TOP 1 @ckMov = cc.name
FROM sys.check_constraints cc
INNER JOIN sys.columns c
    ON cc.parent_object_id = c.object_id
   AND cc.parent_column_id = c.column_id
WHERE cc.parent_object_id = OBJECT_ID(N'dbo.tr_stock_movements')
  AND c.name = N'movement_type';

IF @ckMov IS NOT NULL
BEGIN
    DECLARE @dropMovSql NVARCHAR(MAX) = N'ALTER TABLE dbo.tr_stock_movements DROP CONSTRAINT ' + QUOTENAME(@ckMov) + N';';
    EXEC sp_executesql @dropMovSql;
END;

ALTER TABLE dbo.tr_stock_movements
    ADD CONSTRAINT CK_tr_stock_movements_movement_type CHECK (movement_type IN (
        'INBOUND', 'TRANSFER_OUT', 'TRANSFER_IN', 'POS_SALE', 'DIRECT_BACKROOM_SALE', 'EXPIRED_WRITEOFF', 'ADJUSTMENT'
    ));
GO


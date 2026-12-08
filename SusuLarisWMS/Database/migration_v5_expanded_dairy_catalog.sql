-- ============================================================================
-- FreshMartWMS / SusuLarisWMS V5 Migration — Expanded 30-SKU Dairy Catalog
-- Adds 7 Dairy Suppliers, 4 Dairy Categories, 6 Storage Locations,
-- 30 SKUs across 115ml–1000ml (Ultra Milk, Oatside, Nobo, Milku, Indomilk,
-- Frisian Flag, Greenfields, Bear Brand), and multi-batch Backroom + Display
-- Shelf inventory with Near-Expiry H-7/H-14, Expired, and Replenishment queues.
-- Idempotent: Safe to execute multiple times without breaking existing FKs.
-- ============================================================================

USE db_minimarket_fefo;
GO

SET NOCOUNT ON;
DECLARE @Today DATE = CAST(GETDATE() AS DATE);
DECLARE @SystemUserId INT = (SELECT TOP 1 user_id FROM dbo.ms_users WHERE role = N'ADMIN' ORDER BY user_id ASC);
IF @SystemUserId IS NULL SET @SystemUserId = 1;

-- ============================================================================
-- 1. CATEGORIES (ms_categories) — Expand CHECK constraint & seed dairy categories
-- ============================================================================
DECLARE @ckCat SYSNAME;
SELECT TOP 1 @ckCat = cc.name
FROM sys.check_constraints cc
INNER JOIN sys.columns c
    ON cc.parent_object_id = c.object_id
   AND cc.parent_column_id = c.column_id
WHERE cc.parent_object_id = OBJECT_ID(N'dbo.ms_categories')
  AND c.name = N'category_code';

IF @ckCat IS NOT NULL
BEGIN
    DECLARE @dropCatSql NVARCHAR(MAX) = N'ALTER TABLE dbo.ms_categories DROP CONSTRAINT ' + QUOTENAME(@ckCat) + N';';
    EXEC sp_executesql @dropCatSql;
END;

ALTER TABLE dbo.ms_categories
    ADD CONSTRAINT CK_ms_categories_category_code CHECK (category_code IN (
        'SUSU_UHT', 'MI_INSTAN', 'SAUS_KEMASAN', 'MAKANAN_RINGAN',
        'UHT_KOTAK', 'PLANT_BASED', 'SUSU_BOTOL', 'SUSU_KENTAL_STERIL'
    ));
GO

SET NOCOUNT ON;
DECLARE @Today DATE = CAST(GETDATE() AS DATE);
DECLARE @SystemUserId INT = (SELECT TOP 1 user_id FROM dbo.ms_users WHERE role = N'ADMIN' ORDER BY user_id ASC);
IF @SystemUserId IS NULL SET @SystemUserId = 1;

MERGE dbo.ms_categories AS tgt
USING (VALUES
    (N'UHT_KOTAK',          N'Susu UHT Kotak'),
    (N'PLANT_BASED',        N'Susu Nabati (Oat & Coconut)'),
    (N'SUSU_BOTOL',         N'Susu Botol Siap Minum'),
    (N'SUSU_KENTAL_STERIL', N'Susu Steril Kaleng')
) AS src(category_code, category_name)
ON tgt.category_code = src.category_code
WHEN MATCHED THEN
    UPDATE SET category_name = src.category_name
WHEN NOT MATCHED THEN
    INSERT (category_code, category_name) VALUES (src.category_code, src.category_name);

-- ============================================================================
-- 2. ADDITIONAL SUPPLIERS (ms_suppliers)
-- ============================================================================
MERGE dbo.ms_suppliers AS tgt
USING (VALUES
    (N'SUP-ULT', N'PT Ultrajaya Milk Industry (Distributor Karawang)',     N'0267-8451100', N'Jl. Raya Klari Km 12, Karawang Timur',      1),
    (N'SUP-WNG', N'PT Wings Surya (Milku Distributor Cikarang-Karawang)', N'021-89105520', N'Kawasan Industri Jababeka, Cikarang',       1),
    (N'SUP-IDM', N'PT Indolakto / Indomilk Regional Jabar',               N'021-8752200',  N'Jl. Raya Bogor Km 26, Depok-Jabar',         1),
    (N'SUP-OAT', N'PT Oatside Indonesia / Nobo Beverage',                 N'021-50983311', N'Jl. Industri Bandung-Karawang, Jawa Barat', 1),
    (N'SUP-FFI', N'PT Frisian Flag Indonesia (Distribusi Karawang)',      N'021-8400611',  N'Jl. Raya Pasar Minggu Km 5, Jakarta',       1),
    (N'SUP-GRF', N'PT Greenfields Dairy Indonesia',                       N'021-29418800', N'Hub Cold-Chain Cikampek, Karawang',         1),
    (N'SUP-NST', N'PT Nestlé Indonesia (Bear Brand Karawang)',            N'0267-8630900', N'Kawasan Suryacipta, Karawang Timur',        1)
) AS src(supplier_code, supplier_name, phone, address, is_active)
ON tgt.supplier_code = src.supplier_code
WHEN MATCHED THEN
    UPDATE SET supplier_name = src.supplier_name,
               phone         = src.phone,
               address       = src.address,
               is_active     = src.is_active
WHEN NOT MATCHED THEN
    INSERT (supplier_code, supplier_name, phone, address, is_active)
    VALUES (src.supplier_code, src.supplier_name, src.phone, src.address, src.is_active);

-- ============================================================================
-- 3. STORAGE LOCATIONS (ms_locations)
-- ============================================================================
MERGE dbo.ms_locations AS tgt
USING (VALUES
    (N'GDG-PALET-A',  N'Gudang Palet A (UHT Kotak)',             N'BACKROOM'),
    (N'GDG-PALET-B',  N'Gudang Palet B (Botol & Kaleng)',        N'BACKROOM'),
    (N'GDG-SEJUK',    N'Gudang Sejuk (Oat, Nobo & Greenfields)', N'BACKROOM'),
    (N'RAK-UHT-1L',   N'Rak Display UHT Family 750ml-1L',        N'DISPLAY_SHELF'),
    (N'RAK-UHT-KIDS', N'Rak Display Susu Anak, Kids & Botol',    N'DISPLAY_SHELF'),
    (N'RAK-OAT-NOBO', N'Rak Display Oatside, Nobo & Steril',     N'DISPLAY_SHELF')
) AS src(location_code, location_name, location_type)
ON tgt.location_code = src.location_code
WHEN MATCHED THEN
    UPDATE SET location_name = src.location_name,
               location_type = src.location_type
WHEN NOT MATCHED THEN
    INSERT (location_code, location_name, location_type)
    VALUES (src.location_code, src.location_name, src.location_type);

-- ============================================================================
-- 4. 30-SKU DAIRY CATALOG ACROSS SIZES (115ml - 1000ml)
-- ============================================================================
DECLARE @ProductSeed TABLE (
    sku_code             NVARCHAR(30),
    barcode_ean          NVARCHAR(30),
    carton_barcode_ean   NVARCHAR(50),
    product_name         NVARCHAR(150),
    category_code        NVARCHAR(30),
    unit                 NVARCHAR(20),
    selling_price        DECIMAL(12,2),
    pcs_per_carton       INT,
    carton_selling_price DECIMAL(12,2),
    min_shelf_life_days  INT,
    min_display_stock    INT,
    min_backroom_stock   INT,
    backroom_loc_code    NVARCHAR(30),
    display_loc_code     NVARCHAR(30),
    backroom_cartons     INT,
    display_qty          INT
);

INSERT INTO @ProductSeed VALUES
-- Ultra Milk (14 SKUs)
(N'ULT-CK-125',   N'8998000100010', N'18998000100017', N'Ultra Milk Kids Cokelat 125ml',             N'UHT_KOTAK',          N'kotak',  3500.00, 40, 132000.00,  60, 20, 80, N'GDG-PALET-A', N'RAK-UHT-KIDS', 4, 8),   -- Replenish deficit
(N'ULT-STR-125',  N'8998000100027', N'18998000100024', N'Ultra Milk Kids Stroberi 125ml',            N'UHT_KOTAK',          N'kotak',  3500.00, 40, 132000.00,  60, 20, 80, N'GDG-PALET-A', N'RAK-UHT-KIDS', 4, 6),   -- Replenish deficit
(N'ULT-FC-200',   N'8998000100034', N'18998000100031', N'Ultra Milk Full Cream 200ml',               N'UHT_KOTAK',          N'kotak',  5500.00, 24, 126000.00,  60, 16, 48, N'GDG-PALET-A', N'RAK-UHT-KIDS', 5, 24),
(N'ULT-CK-200',   N'8998000100041', N'18998000100048', N'Ultra Milk Cokelat 200ml',                  N'UHT_KOTAK',          N'kotak',  5500.00, 24, 126000.00,  60, 16, 48, N'GDG-PALET-A', N'RAK-UHT-KIDS', 5, 22),
(N'ULT-STR-200',  N'8998000100058', N'18998000100055', N'Ultra Milk Stroberi 200ml',                 N'UHT_KOTAK',          N'kotak',  5500.00, 24, 126000.00,  60, 14, 48, N'GDG-PALET-A', N'RAK-UHT-KIDS', 4, 18),
(N'ULT-TR-200',   N'8998000100065', N'18998000100062', N'Ultra Milk Taro 200ml',                     N'UHT_KOTAK',          N'kotak',  5800.00, 24, 132000.00,  60, 12, 48, N'GDG-PALET-A', N'RAK-UHT-KIDS', 4, 16),
(N'ULT-KR-200',   N'8998000100072', N'18998000100079', N'Ultra Milk Karamel 200ml',                  N'UHT_KOTAK',          N'kotak',  5800.00, 24, 132000.00,  60, 12, 48, N'GDG-PALET-A', N'RAK-UHT-KIDS', 4, 16),
(N'ULT-FC-250',   N'8998000100089', N'18998000100086', N'Ultra Milk Full Cream 250ml',               N'UHT_KOTAK',          N'kotak',  6500.00, 24, 148000.00,  60, 16, 48, N'GDG-PALET-A', N'RAK-UHT-KIDS', 5, 20),
(N'ULT-CK-250',   N'8998000100096', N'18998000100093', N'Ultra Milk Cokelat 250ml',                  N'UHT_KOTAK',          N'kotak',  6500.00, 24, 148000.00,  60, 16, 48, N'GDG-PALET-A', N'RAK-UHT-KIDS', 5, 20),
(N'ULT-LF-250',   N'8998000100102', N'18998000100109', N'Ultra Milk Low Fat High Calcium 250ml',     N'UHT_KOTAK',          N'kotak',  7000.00, 24, 160000.00,  60, 12, 48, N'GDG-PALET-A', N'RAK-UHT-KIDS', 4, 15),
(N'ULT-CK-750',   N'8998000100119', N'18998000100116', N'Ultra Milk Cokelat Family Pack 750ml',      N'UHT_KOTAK',          N'kotak', 14500.00, 12, 166000.00,  60, 10, 24, N'GDG-PALET-A', N'RAK-UHT-1L',   5, 14),
(N'ULT-FC-1000',  N'8998000100126', N'18998000100123', N'Ultra Milk Full Cream 1000ml',              N'UHT_KOTAK',          N'kotak', 18500.00, 12, 212000.00,  60, 12, 36, N'GDG-SEJUK',   N'RAK-UHT-1L',   4, 12),  -- Multi-batch FEFO special
(N'ULT-CK-1000',  N'8998000100133', N'18998000100130', N'Ultra Milk Cokelat 1000ml',                 N'UHT_KOTAK',          N'kotak', 19000.00, 12, 218000.00,  60, 12, 36, N'GDG-SEJUK',   N'RAK-UHT-1L',   5, 18),
(N'ULT-LF-1000',  N'8998000100140', N'18998000100147', N'Ultra Milk Low Fat Plain 1000ml',           N'UHT_KOTAK',          N'kotak', 20500.00, 12, 236000.00,  60, 10, 24, N'GDG-SEJUK',   N'RAK-UHT-1L',   4, 14),

-- Oatside & Nobo Plant-Based (6 SKUs)
(N'OAT-BRS-200',  N'8998000100157', N'18998000100154', N'Oatside Barista Blend Pocket 200ml',        N'PLANT_BASED',        N'kotak',  8500.00, 24, 194000.00,  90, 12, 48, N'GDG-SEJUK',   N'RAK-OAT-NOBO', 4, 12),  -- Has H-7 batch
(N'OAT-CK-200',   N'8998000100164', N'18998000100161', N'Oatside Chocolate Pocket 200ml',            N'PLANT_BASED',        N'kotak',  8500.00, 24, 194000.00,  90, 12, 48, N'GDG-SEJUK',   N'RAK-OAT-NOBO', 4, 16),
(N'OAT-BRS-1000', N'8998000100171', N'18998000100178', N'Oatside Barista Blend Oat Milk 1000ml',     N'PLANT_BASED',        N'kotak', 34000.00,  6, 195000.00,  90, 12, 24, N'GDG-SEJUK',   N'RAK-OAT-NOBO', 6, 4),   -- Replenish deficit
(N'OAT-CK-1000',  N'8998000100188', N'18998000100185', N'Oatside Chocolate Oat Milk 1000ml',         N'PLANT_BASED',        N'kotak', 35000.00,  6, 201000.00,  90, 10, 24, N'GDG-SEJUK',   N'RAK-OAT-NOBO', 5, 12),
(N'NOB-COC-200',  N'8998000100195', N'18998000100192', N'Nobo Coconut & Oat Milk Mini 200ml',        N'PLANT_BASED',        N'kotak',  7500.00, 24, 170000.00,  75, 12, 48, N'GDG-SEJUK',   N'RAK-OAT-NOBO', 4, 16),
(N'NOB-COC-1000', N'8998000100201', N'18998000100208', N'Nobo Coconut & Oat Milk 1000ml',            N'PLANT_BASED',        N'kotak', 29000.00,  6, 168000.00,  75, 10, 24, N'GDG-SEJUK',   N'RAK-OAT-NOBO', 5, 12),

-- Milku Botol PET (3 SKUs)
(N'MLK-CK-200',   N'8998000100218', N'18998000100215', N'Milku Susu UHT Cokelat Botol 200ml',        N'SUSU_BOTOL',         N'botol',  3500.00, 12,  38000.00,  45, 16, 36, N'GDG-PALET-B', N'RAK-UHT-KIDS', 6, 5),   -- Replenish deficit
(N'MLK-STR-200',  N'8998000100225', N'18998000100222', N'Milku Susu UHT Stroberi Botol 200ml',       N'SUSU_BOTOL',         N'botol',  3500.00, 12,  38000.00,  45, 16, 36, N'GDG-PALET-B', N'RAK-UHT-KIDS', 5, 12),  -- Has H-14 batch
(N'MLK-ORI-200',  N'8998000100232', N'18998000100239', N'Milku Susu UHT Original Botol 200ml',       N'SUSU_BOTOL',         N'botol',  3500.00, 12,  38000.00,  45, 16, 36, N'GDG-PALET-B', N'RAK-UHT-KIDS', 5, 18),

-- Indomilk (4 SKUs)
(N'IDM-CK-115',   N'8998000100249', N'18998000100246', N'Indomilk Kids Cokelat 115ml',               N'UHT_KOTAK',          N'kotak',  3000.00, 40, 112000.00,  60, 20, 80, N'GDG-PALET-A', N'RAK-UHT-KIDS', 4, 24),
(N'IDM-STR-180',  N'8998000100256', N'18998000100253', N'Indomilk Susu Cair Botol Stroberi 180ml',   N'SUSU_BOTOL',         N'botol',  4500.00, 24, 102000.00,  45, 14, 48, N'GDG-PALET-B', N'RAK-UHT-KIDS', 4, 18),
(N'IDM-CK-190',   N'8998000100263', N'18998000100260', N'Indomilk Kids Cokelat 190ml',               N'UHT_KOTAK',          N'kotak',  5000.00, 30, 142000.00,  60, 15, 60, N'GDG-PALET-A', N'RAK-UHT-KIDS', 4, 20),
(N'IDM-FC-950',   N'8998000100270', N'18998000100277', N'Indomilk UHT Full Cream 950ml',             N'UHT_KOTAK',          N'kotak', 17500.00, 12, 200000.00,  60, 12, 36, N'GDG-PALET-A', N'RAK-UHT-1L',   5, 4),   -- Replenish deficit

-- Frisian Flag, Greenfields & Bear Brand (3 SKUs)
(N'FFI-CK-225',   N'8998000100287', N'18998000100284', N'Frisian Flag Purefarm Cokelat 225ml',       N'UHT_KOTAK',          N'kotak',  6000.00, 36, 205000.00,  60, 18, 72, N'GDG-PALET-A', N'RAK-UHT-KIDS', 4, 14),  -- Has H-7 batch
(N'GRF-FC-946',   N'8998000100294', N'18998000100291', N'Greenfields UHT Full Cream 946ml',          N'UHT_KOTAK',          N'kotak', 22000.00, 12, 252000.00,  60, 12, 36, N'GDG-SEJUK',   N'RAK-UHT-1L',   5, 3),   -- Replenish deficit
(N'BRB-STR-189',  N'8998000100300', N'18998000100307', N'Bear Brand Susu Steril Kaleng 189ml',       N'SUSU_KENTAL_STERIL', N'kaleng',10500.00, 30, 302000.00, 120, 20, 60, N'GDG-PALET-B', N'RAK-OAT-NOBO', 4, 24);

MERGE dbo.ms_products AS tgt
USING (
    SELECT
        ps.sku_code,
        ps.barcode_ean,
        ps.carton_barcode_ean,
        ps.product_name,
        c.category_id,
        ps.unit,
        ps.selling_price,
        ps.pcs_per_carton,
        ps.carton_selling_price,
        ps.min_shelf_life_days,
        ps.min_display_stock,
        ps.min_backroom_stock
    FROM @ProductSeed ps
    INNER JOIN dbo.ms_categories c ON c.category_code = ps.category_code
) AS src
ON tgt.sku_code = src.sku_code
WHEN MATCHED THEN
    UPDATE SET
        barcode_ean          = src.barcode_ean,
        carton_barcode_ean   = src.carton_barcode_ean,
        product_name         = src.product_name,
        category_id          = src.category_id,
        unit                 = src.unit,
        selling_price        = src.selling_price,
        pcs_per_carton       = src.pcs_per_carton,
        carton_selling_price = src.carton_selling_price,
        min_shelf_life_days  = src.min_shelf_life_days,
        min_display_stock    = src.min_display_stock,
        min_backroom_stock   = src.min_backroom_stock,
        is_active            = 1
WHEN NOT MATCHED THEN
    INSERT (
        sku_code, barcode_ean, carton_barcode_ean, product_name, category_id, unit,
        selling_price, pcs_per_carton, carton_selling_price,
        min_shelf_life_days, min_display_stock, min_backroom_stock, is_active
    )
    VALUES (
        src.sku_code, src.barcode_ean, src.carton_barcode_ean, src.product_name, src.category_id, src.unit,
        src.selling_price, src.pcs_per_carton, src.carton_selling_price,
        src.min_shelf_life_days, src.min_display_stock, src.min_backroom_stock, 1
    );

-- ============================================================================
-- 5. REALISTIC MULTI-BATCH INVENTORY (BACKROOM + DISPLAY_SHELF + FEFO CASES)
-- ============================================================================
DECLARE @BatchSeed TABLE (
    sku_code      NVARCHAR(30),
    location_code NVARCHAR(30),
    batch_number  NVARCHAR(50),
    mfg_date      DATE,
    expiry_date   DATE,
    qty_on_hand   INT,
    batch_status  NVARCHAR(20),
    ref_no        NVARCHAR(50)
);

-- A. Standard Backroom carton stock for all 30 SKUs + Secondary fresher Backroom batch for first 10
INSERT INTO @BatchSeed (sku_code, location_code, batch_number, mfg_date, expiry_date, qty_on_hand, batch_status, ref_no)
SELECT
    ps.sku_code,
    ps.backroom_loc_code,
    ps.sku_code + N'-BR-01',
    DATEADD(DAY, -45, @Today),
    DATEADD(DAY, ps.min_shelf_life_days + 95, @Today),
    ps.backroom_cartons * ps.pcs_per_carton,
    N'ACTIVE',
    N'GR-INIT-V5-BR'
FROM @ProductSeed ps;

-- B. Display shelf fresh stock for 26 SKUs (excluding the 4 special multi-batch promo/expired SKUs handled explicitly below)
INSERT INTO @BatchSeed (sku_code, location_code, batch_number, mfg_date, expiry_date, qty_on_hand, batch_status, ref_no)
SELECT
    ps.sku_code,
    ps.display_loc_code,
    ps.sku_code + N'-DSP-01',
    DATEADD(DAY, -30, @Today),
    DATEADD(DAY, ps.min_shelf_life_days + 65, @Today),
    ps.display_qty,
    N'ACTIVE',
    N'TRF-INIT-V5-DSP'
FROM @ProductSeed ps
WHERE ps.sku_code NOT IN (N'ULT-FC-1000', N'OAT-BRS-200', N'MLK-STR-200', N'FFI-CK-225');

-- C. Special FEFO test batches on ULT-FC-1000 (Expired -4d, Promo H-7 @ -30%, Promo H-14 @ -15%, + fresh Display fallback)
INSERT INTO @BatchSeed (sku_code, location_code, batch_number, mfg_date, expiry_date, qty_on_hand, batch_status, ref_no) VALUES
(N'ULT-FC-1000', N'RAK-UHT-1L',   N'ULT1000-EXP-01', DATEADD(DAY, -184, @Today), DATEADD(DAY, -4, @Today),  2,  N'EXPIRED', N'TRF-V5-EXP'),
(N'ULT-FC-1000', N'RAK-UHT-1L',   N'ULT1000-H07-02', DATEADD(DAY, -175, @Today), DATEADD(DAY, 5, @Today),   4,  N'ACTIVE',  N'TRF-V5-H07'),
(N'ULT-FC-1000', N'RAK-UHT-1L',   N'ULT1000-H14-03', DATEADD(DAY, -168, @Today), DATEADD(DAY, 12, @Today),  8,  N'ACTIVE',  N'TRF-V5-H14'),

-- Additional Near-Expiry H-7 / H-14 promo batches + fresh companion batch on OAT-BRS-200, MLK-STR-200, FFI-CK-225
(N'OAT-BRS-200', N'RAK-OAT-NOBO', N'OAT200-H07-01',  DATEADD(DAY, -176, @Today), DATEADD(DAY, 4, @Today),   5,  N'ACTIVE',  N'TRF-V5-H07'),
(N'OAT-BRS-200', N'RAK-OAT-NOBO', N'OAT200-DSP-02',  DATEADD(DAY, -40, @Today),  DATEADD(DAY, 150, @Today), 10, N'ACTIVE',  N'TRF-V5-DSP'),

(N'MLK-STR-200', N'RAK-UHT-KIDS', N'MLK200-H14-01',  DATEADD(DAY, -109, @Today), DATEADD(DAY, 11, @Today),  6,  N'ACTIVE',  N'TRF-V5-H14'),
(N'MLK-STR-200', N'RAK-UHT-KIDS', N'MLK200-DSP-02',  DATEADD(DAY, -25, @Today),  DATEADD(DAY, 95, @Today),  12, N'ACTIVE',  N'TRF-V5-DSP'),

(N'FFI-CK-225',  N'RAK-UHT-KIDS', N'FFI225-H07-01',  DATEADD(DAY, -174, @Today), DATEADD(DAY, 6, @Today),   6,  N'ACTIVE',  N'TRF-V5-H07'),
(N'FFI-CK-225',  N'RAK-UHT-KIDS', N'FFI225-DSP-02',  DATEADD(DAY, -30, @Today),  DATEADD(DAY, 130, @Today), 14, N'ACTIVE',  N'TRF-V5-DSP');

-- Insert missing batches idempotently + record opening INBOUND ledger entry
DECLARE
    @pId INT, @lId INT, @bNo NVARCHAR(50),
    @mfg DATE, @exp DATE, @qty INT, @st NVARCHAR(20), @ref NVARCHAR(50),
    @newBatchId INT;

DECLARE batch_cursor CURSOR LOCAL FAST_FORWARD FOR
SELECT
    p.product_id, l.location_id, bs.batch_number,
    bs.mfg_date, bs.expiry_date, bs.qty_on_hand, bs.batch_status, bs.ref_no
FROM @BatchSeed bs
INNER JOIN dbo.ms_products p  ON p.sku_code      = bs.sku_code
INNER JOIN dbo.ms_locations l ON l.location_code = bs.location_code;

OPEN batch_cursor;
FETCH NEXT FROM batch_cursor INTO @pId, @lId, @bNo, @mfg, @exp, @qty, @st, @ref;

WHILE @@FETCH_STATUS = 0
BEGIN
    IF NOT EXISTS (
        SELECT 1
        FROM dbo.tr_inventory_batches
        WHERE product_id = @pId
          AND location_id = @lId
          AND batch_number = @bNo
    )
    BEGIN
        INSERT INTO dbo.tr_inventory_batches (
            product_id, location_id, batch_number, mfg_date, expiry_date, qty_on_hand, batch_status
        )
        VALUES (
            @pId, @lId, @bNo, @mfg, @exp, @qty, @st
        );
        SET @newBatchId = CAST(SCOPE_IDENTITY() AS INT);

        INSERT INTO dbo.tr_stock_movements (
            batch_id, product_id, location_id, movement_type,
            qty_change, qty_before, qty_after, ref_no, created_by, created_at
        )
        VALUES (
            @newBatchId, @pId, @lId, N'INBOUND',
            @qty, 0, @qty, @ref, @SystemUserId, SYSDATETIME()
        );
    END;

    FETCH NEXT FROM batch_cursor INTO @pId, @lId, @bNo, @mfg, @exp, @qty, @st, @ref;
END;

CLOSE batch_cursor;
DEALLOCATE batch_cursor;
GO

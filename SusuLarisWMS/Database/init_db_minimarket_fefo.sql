-- ============================================================================
-- FreshMartWMS — Retail Minimarket Warehouse & Integrated POS (Strict FEFO)
-- Database DDL & Realistic Seed Data for SQL Server (db_minimarket_fefo)
-- ============================================================================

USE master;
GO

IF DB_ID(N'db_minimarket_fefo') IS NOT NULL
BEGIN
    ALTER DATABASE db_minimarket_fefo SET SINGLE_USER WITH ROLLBACK IMMEDIATE;
    DROP DATABASE db_minimarket_fefo;
END;
GO

CREATE DATABASE db_minimarket_fefo;
GO

USE db_minimarket_fefo;
GO

-- 1. Master Users & RBAC
CREATE TABLE ms_users (
    user_id        INT IDENTITY(1,1) PRIMARY KEY,
    username       NVARCHAR(50)  NOT NULL UNIQUE,
    password_hash  NVARCHAR(64)  NOT NULL,
    full_name      NVARCHAR(100) NOT NULL,
    role           NVARCHAR(20)  NOT NULL CHECK (role IN ('ADMIN', 'WAREHOUSE_STAFF', 'CASHIER')),
    is_active      BIT           NOT NULL DEFAULT 1,
    created_at     DATETIME2     NOT NULL DEFAULT SYSDATETIME()
);

-- 2. Master Suppliers
CREATE TABLE ms_suppliers (
    supplier_id    INT IDENTITY(1,1) PRIMARY KEY,
    supplier_code  NVARCHAR(30)  NOT NULL UNIQUE,
    supplier_name  NVARCHAR(120) NOT NULL,
    phone          NVARCHAR(30)  NULL,
    address        NVARCHAR(255) NULL,
    is_active      BIT           NOT NULL DEFAULT 1
);

-- 3. Master FMCG Categories
CREATE TABLE ms_categories (
    category_id    INT IDENTITY(1,1) PRIMARY KEY,
    category_code  NVARCHAR(30)  NOT NULL UNIQUE CHECK (category_code IN ('SUSU_UHT', 'MI_INSTAN', 'SAUS_KEMASAN', 'MAKANAN_RINGAN')),
    category_name  NVARCHAR(100) NOT NULL
);

-- 4. Master Products (SKU + Shelf-Life Rules)
CREATE TABLE ms_products (
    product_id          INT IDENTITY(1,1) PRIMARY KEY,
    sku_code            NVARCHAR(30)   NOT NULL UNIQUE,
    barcode_ean         NVARCHAR(30)   NOT NULL UNIQUE,
    product_name        NVARCHAR(150)  NOT NULL,
    category_id         INT            NOT NULL FOREIGN KEY REFERENCES ms_categories(category_id),
    unit                NVARCHAR(20)   NOT NULL,
    selling_price       DECIMAL(12,2)  NOT NULL CHECK (selling_price >= 0),
    min_shelf_life_days INT            NOT NULL CHECK (min_shelf_life_days >= 0),
    min_display_stock   INT            NOT NULL CHECK (min_display_stock >= 0),
    min_backroom_stock  INT            NOT NULL CHECK (min_backroom_stock >= 0),
    is_active           BIT            NOT NULL DEFAULT 1
);

-- 5. Master Storage Locations (BACKROOM vs DISPLAY_SHELF)
CREATE TABLE ms_locations (
    location_id    INT IDENTITY(1,1) PRIMARY KEY,
    location_code  NVARCHAR(30)  NOT NULL UNIQUE,
    location_name  NVARCHAR(100) NOT NULL,
    location_type  NVARCHAR(20)  NOT NULL CHECK (location_type IN ('BACKROOM', 'DISPLAY_SHELF'))
);

-- 6. Goods Receipts Header
CREATE TABLE tr_goods_receipts (
    receipt_id         INT IDENTITY(1,1) PRIMARY KEY,
    receipt_no         NVARCHAR(40)  NOT NULL UNIQUE,
    supplier_id        INT           NOT NULL FOREIGN KEY REFERENCES ms_suppliers(supplier_id),
    delivery_order_no  NVARCHAR(50)  NOT NULL,
    truck_plate_no     NVARCHAR(20)  NULL,
    received_by        INT           NOT NULL FOREIGN KEY REFERENCES ms_users(user_id),
    received_at        DATETIME2     NOT NULL DEFAULT SYSDATETIME(),
    notes              NVARCHAR(255) NULL
);

-- 7. Goods Receipt Items (Batch & Shelf-Life Inspection)
CREATE TABLE tr_goods_receipt_items (
    receipt_item_id           INT IDENTITY(1,1) PRIMARY KEY,
    receipt_id                INT           NOT NULL FOREIGN KEY REFERENCES tr_goods_receipts(receipt_id),
    product_id                INT           NOT NULL FOREIGN KEY REFERENCES ms_products(product_id),
    batch_number              NVARCHAR(50)  NOT NULL,
    mfg_date                  DATE          NOT NULL,
    expiry_date               DATE          NOT NULL,
    qty_received              INT           NOT NULL CHECK (qty_received > 0),
    remaining_days_at_receipt INT           NOT NULL,
    receipt_status            NVARCHAR(30)  NOT NULL CHECK (receipt_status IN ('ACCEPTED', 'REJECTED_SHELF_LIFE')),
    reject_reason             NVARCHAR(255) NULL
);

-- 8. Core FEFO Inventory Batches (Per Product + Location + Batch + Expiry)
CREATE TABLE tr_inventory_batches (
    batch_id      INT IDENTITY(1,1) PRIMARY KEY,
    product_id    INT          NOT NULL FOREIGN KEY REFERENCES ms_products(product_id),
    location_id   INT          NOT NULL FOREIGN KEY REFERENCES ms_locations(location_id),
    batch_number  NVARCHAR(50) NOT NULL,
    mfg_date      DATE         NOT NULL,
    expiry_date   DATE         NOT NULL,
    qty_on_hand   INT          NOT NULL CHECK (qty_on_hand >= 0),
    batch_status  NVARCHAR(20) NOT NULL CHECK (batch_status IN ('ACTIVE', 'EXPIRED', 'DEPLETED')),
    CONSTRAINT UQ_Batch_Product_Loc_Batch_Exp UNIQUE (product_id, location_id, batch_number, expiry_date)
);

CREATE INDEX IX_FEFO_Lookup
    ON tr_inventory_batches (product_id, location_id, expiry_date ASC)
    INCLUDE (qty_on_hand, batch_status, batch_number, mfg_date);

-- 9. Stock Transfers Header (BACKROOM -> DISPLAY_SHELF)
CREATE TABLE tr_stock_transfers (
    transfer_id       INT IDENTITY(1,1) PRIMARY KEY,
    transfer_no       NVARCHAR(40)  NOT NULL UNIQUE,
    from_location_id  INT           NOT NULL FOREIGN KEY REFERENCES ms_locations(location_id),
    to_location_id    INT           NOT NULL FOREIGN KEY REFERENCES ms_locations(location_id),
    transferred_by    INT           NOT NULL FOREIGN KEY REFERENCES ms_users(user_id),
    transferred_at    DATETIME2     NOT NULL DEFAULT SYSDATETIME(),
    notes             NVARCHAR(255) NULL
);

-- 10. Stock Transfer Items (Batch-level Traceability)
CREATE TABLE tr_stock_transfer_items (
    transfer_item_id  INT IDENTITY(1,1) PRIMARY KEY,
    transfer_id       INT          NOT NULL FOREIGN KEY REFERENCES tr_stock_transfers(transfer_id),
    source_batch_id   INT          NOT NULL FOREIGN KEY REFERENCES tr_inventory_batches(batch_id),
    target_batch_id   INT          NOT NULL FOREIGN KEY REFERENCES tr_inventory_batches(batch_id),
    product_id        INT          NOT NULL FOREIGN KEY REFERENCES ms_products(product_id),
    batch_number      NVARCHAR(50) NOT NULL,
    expiry_date       DATE         NOT NULL,
    qty_transferred   INT          NOT NULL CHECK (qty_transferred > 0)
);

-- 11. POS Sales Header
CREATE TABLE tr_pos_sales (
    sale_id                INT IDENTITY(1,1) PRIMARY KEY,
    invoice_no             NVARCHAR(40)   NOT NULL UNIQUE,
    cashier_id             INT            NOT NULL FOREIGN KEY REFERENCES ms_users(user_id),
    sale_date              DATETIME2      NOT NULL DEFAULT SYSDATETIME(),
    subtotal_amount        DECIMAL(14,2)  NOT NULL,
    total_discount_amount  DECIMAL(14,2)  NOT NULL,
    grand_total_amount     DECIMAL(14,2)  NOT NULL,
    cash_received          DECIMAL(14,2)  NOT NULL,
    change_amount          DECIMAL(14,2)  NOT NULL,
    payment_method         NVARCHAR(20)   NOT NULL CHECK (payment_method IN ('CASH', 'QRIS', 'DEBIT'))
);

-- 12. POS Sale Line Items
CREATE TABLE tr_pos_sale_items (
    sale_item_id     INT IDENTITY(1,1) PRIMARY KEY,
    sale_id          INT            NOT NULL FOREIGN KEY REFERENCES tr_pos_sales(sale_id),
    product_id       INT            NOT NULL FOREIGN KEY REFERENCES ms_products(product_id),
    qty_sold         INT            NOT NULL CHECK (qty_sold > 0),
    unit_price       DECIMAL(12,2)  NOT NULL,
    discount_percent DECIMAL(5,2)   NOT NULL,
    discount_amount  DECIMAL(14,2)  NOT NULL,
    line_total       DECIMAL(14,2)  NOT NULL
);

-- 13. POS Multi-Batch Deduction Allocations
CREATE TABLE tr_pos_sale_batch_allocations (
    allocation_id            INT IDENTITY(1,1) PRIMARY KEY,
    sale_item_id             INT           NOT NULL FOREIGN KEY REFERENCES tr_pos_sale_items(sale_item_id),
    batch_id                 INT           NOT NULL FOREIGN KEY REFERENCES tr_inventory_batches(batch_id),
    batch_number             NVARCHAR(50)  NOT NULL,
    expiry_date              DATE          NOT NULL,
    qty_deducted             INT           NOT NULL CHECK (qty_deducted > 0),
    applied_discount_percent DECIMAL(5,2)  NOT NULL
);

-- 14. Stock Movement Ledger (Kartu Stok)
CREATE TABLE tr_stock_movements (
    movement_id    INT IDENTITY(1,1) PRIMARY KEY,
    batch_id       INT          NOT NULL FOREIGN KEY REFERENCES tr_inventory_batches(batch_id),
    product_id     INT          NOT NULL FOREIGN KEY REFERENCES ms_products(product_id),
    location_id    INT          NOT NULL FOREIGN KEY REFERENCES ms_locations(location_id),
    movement_type  NVARCHAR(25) NOT NULL CHECK (movement_type IN ('INBOUND', 'TRANSFER_OUT', 'TRANSFER_IN', 'POS_SALE', 'EXPIRED_WRITEOFF', 'ADJUSTMENT')),
    qty_change     INT          NOT NULL,
    qty_before     INT          NOT NULL,
    qty_after      INT          NOT NULL,
    ref_no         NVARCHAR(50) NULL,
    created_by     INT          NOT NULL FOREIGN KEY REFERENCES ms_users(user_id),
    created_at     DATETIME2    NOT NULL DEFAULT SYSDATETIME()
);

-- 15. Immutable Audit Trail
CREATE TABLE log_audit_trail (
    audit_id          INT IDENTITY(1,1) PRIMARY KEY,
    table_name        NVARCHAR(50)   NOT NULL,
    record_id         NVARCHAR(50)   NOT NULL,
    action_type       NVARCHAR(40)   NOT NULL CHECK (action_type IN (
        'INBOUND_ACCEPTED', 'INBOUND_REJECTED', 'FEFO_TRANSFER',
        'FEFO_TRANSFER_BLOCKED', 'POS_EXPIRED_BLOCKED', 'POS_CHECKOUT',
        'EXPIRED_WRITEOFF', 'ADJUSTMENT', 'USER_LOGIN', 'USER_LOGOUT'
    )),
    old_value         NVARCHAR(MAX)  NULL,
    new_value         NVARCHAR(MAX)  NULL,
    user_id           INT            NOT NULL FOREIGN KEY REFERENCES ms_users(user_id),
    workstation_name  NVARCHAR(100)  NOT NULL,
    created_at        DATETIME2      NOT NULL DEFAULT SYSDATETIME()
);
GO

-- ============================================================================
-- SEED DATA
-- Password for all demo accounts: '123456'
-- SHA-256 hex: 8d969eef6ecad3c29a3a629280e686cf0c3f5d5a86aff3ca12020c923adc6c92
-- ============================================================================
INSERT INTO ms_users (username, password_hash, full_name, role, is_active) VALUES
('admin',       '8d969eef6ecad3c29a3a629280e686cf0c3f5d5a86aff3ca12020c923adc6c92', 'Andi Pratama (Store Manager)', 'ADMIN',           1),
('gudang_budi', '8d969eef6ecad3c29a3a629280e686cf0c3f5d5a86aff3ca12020c923adc6c92', 'Budi Santoso (Gudang)',        'WAREHOUSE_STAFF', 1),
('kasir_siti',  '8d969eef6ecad3c29a3a629280e686cf0c3f5d5a86aff3ca12020c923adc6c92', 'Siti Rahma (Kasir POS)',       'CASHIER',         1);

INSERT INTO ms_suppliers (supplier_code, supplier_name, phone, address) VALUES
('SUP-UHT', 'PT Ultra Segar Nusantara',      '021-5551010', 'Kawasan Industri Cikarang Blok C2'),
('SUP-MIE', 'PT Indopangan Makmur Tbk',      '021-5552020', 'Jl. Raya Bekasi KM 24'),
('SUP-SAU', 'PT Saus Nusantara Jaya',        '021-5553030', 'Kawasan Jababeka Tahap II'),
('SUP-SNK', 'PT Kripik Renyah Sejahtera',    '021-5554040', 'Kawasan Industri Karawang Barat');

INSERT INTO ms_categories (category_code, category_name) VALUES
('SUSU_UHT',       'Susu UHT'),
('MI_INSTAN',      'Mi Instan'),
('SAUS_KEMASAN',   'Saus Kemasan'),
('MAKANAN_RINGAN', 'Makanan Ringan');

INSERT INTO ms_locations (location_code, location_name, location_type) VALUES
('GDG-A1',      'Gudang Dry Rack A1',       'BACKROOM'),
('GDG-B1',      'Gudang Dry Rack B1',       'BACKROOM'),
('GDG-CHILL',   'Gudang Sejuk Susu UHT',    'BACKROOM'),
('RAK-MINUMAN', 'Rak Pajang Susu & Minuman','DISPLAY_SHELF'),
('RAK-MIE',     'Rak Pajang Mi Instan',     'DISPLAY_SHELF'),
('RAK-BUMBU',   'Rak Pajang Saus & Bumbu',  'DISPLAY_SHELF'),
('RAK-SNACK',   'Rak Pajang Makanan Ringan','DISPLAY_SHELF');

DECLARE @catUht INT = (SELECT category_id FROM ms_categories WHERE category_code = 'SUSU_UHT');
DECLARE @catMie INT = (SELECT category_id FROM ms_categories WHERE category_code = 'MI_INSTAN');
DECLARE @catSau INT = (SELECT category_id FROM ms_categories WHERE category_code = 'SAUS_KEMASAN');
DECLARE @catSnk INT = (SELECT category_id FROM ms_categories WHERE category_code = 'MAKANAN_RINGAN');

INSERT INTO ms_products (sku_code, barcode_ean, product_name, category_id, unit, selling_price, min_shelf_life_days, min_display_stock, min_backroom_stock) VALUES
('UHT-FC-1L',  '8991001001001', 'Susu UHT Full Cream 1L',         @catUht, 'Kotak',   18500.00, 60,  15, 24),
('UHT-CK-250', '8991001002008', 'Susu UHT Cokelat 250ml',         @catUht, 'Kotak',    6500.00, 60,  20, 40),
('MIE-GRG-85', '8992002001004', 'Mi Instan Goreng Spesial 85g',   @catMie, 'Bungkus',  3200.00, 90,  24, 80),
('MIE-STO-75', '8992002002001', 'Mi Instan Kuah Soto 75g',        @catMie, 'Bungkus',  3100.00, 90,  20, 60),
('SAU-SMB-335','8993003001007', 'Saus Sambal Ekstra Pedas 335ml', @catSau, 'Botol',   14000.00, 120, 10, 20),
('SNK-KRP-68', '8994004001000', 'Keripik Kentang Rumput Laut 68g',@catSnk, 'Pouch',   11500.00, 60,  15, 30);

DECLARE @today DATE = CAST(GETDATE() AS DATE);

DECLARE @pUht1L  INT = (SELECT product_id FROM ms_products WHERE sku_code = 'UHT-FC-1L');
DECLARE @pUht250 INT = (SELECT product_id FROM ms_products WHERE sku_code = 'UHT-CK-250');
DECLARE @pMieGrg INT = (SELECT product_id FROM ms_products WHERE sku_code = 'MIE-GRG-85');
DECLARE @pMieSto INT = (SELECT product_id FROM ms_products WHERE sku_code = 'MIE-STO-75');
DECLARE @pSaus   INT = (SELECT product_id FROM ms_products WHERE sku_code = 'SAU-SMB-335');
DECLARE @pSnack  INT = (SELECT product_id FROM ms_products WHERE sku_code = 'SNK-KRP-68');

DECLARE @locGdgA1    INT = (SELECT location_id FROM ms_locations WHERE location_code = 'GDG-A1');
DECLARE @locGdgB1    INT = (SELECT location_id FROM ms_locations WHERE location_code = 'GDG-B1');
DECLARE @locGdgChill INT = (SELECT location_id FROM ms_locations WHERE location_code = 'GDG-CHILL');
DECLARE @locRakMin   INT = (SELECT location_id FROM ms_locations WHERE location_code = 'RAK-MINUMAN');
DECLARE @locRakMie   INT = (SELECT location_id FROM ms_locations WHERE location_code = 'RAK-MIE');
DECLARE @locRakBmb   INT = (SELECT location_id FROM ms_locations WHERE location_code = 'RAK-BUMBU');
DECLARE @locRakSnk   INT = (SELECT location_id FROM ms_locations WHERE location_code = 'RAK-SNACK');

-- Realistic Inventory Batches
-- 1) Susu UHT 1L: Expired (H-5), H-7 (sisa 5 hari, qty 3), H-14 (sisa 12 hari, qty 10) on DISPLAY_SHELF + 2 batches on BACKROOM
INSERT INTO tr_inventory_batches (product_id, location_id, batch_number, mfg_date, expiry_date, qty_on_hand, batch_status) VALUES
(@pUht1L,  @locRakMin,   'UHT-EXP-001', DATEADD(DAY, -185, @today), DATEADD(DAY, -5,  @today),  2, 'EXPIRED'),
(@pUht1L,  @locRakMin,   'UHT-H07-002', DATEADD(DAY, -175, @today), DATEADD(DAY,  5,  @today),  3, 'ACTIVE'),
(@pUht1L,  @locRakMin,   'UHT-H14-003', DATEADD(DAY, -168, @today), DATEADD(DAY, 12,  @today), 10, 'ACTIVE'),
(@pUht1L,  @locGdgChill, 'UHT-BR-004',  DATEADD(DAY, -155, @today), DATEADD(DAY, 25,  @today), 24, 'ACTIVE'),
(@pUht1L,  @locGdgChill, 'UHT-BR-005',  DATEADD(DAY,  -60, @today), DATEADD(DAY, 120, @today), 36, 'ACTIVE'),

-- 2) Susu UHT Cokelat 250ml: DISPLAY_SHELF = 12 (< min_display_stock 20 -> appears in Replenishment)
(@pUht250, @locRakMin,   'UCK-RAK-101', DATEADD(DAY, -135, @today), DATEADD(DAY, 45,  @today), 12, 'ACTIVE'),
(@pUht250, @locGdgChill, 'UCK-BR-102',  DATEADD(DAY, -160, @today), DATEADD(DAY, 20,  @today), 24, 'ACTIVE'),
(@pUht250, @locGdgChill, 'UCK-BR-103',  DATEADD(DAY,  -90, @today), DATEADD(DAY, 90,  @today), 36, 'ACTIVE'),

-- 3) Mi Instan Goreng: DISPLAY_SHELF = 8 (< min_display_stock 24 -> appears in Replenishment) + 2 BACKROOM batches
(@pMieGrg, @locRakMie,   'MIE-RAK-201', DATEADD(DAY, -250, @today), DATEADD(DAY, 18,  @today),  8, 'ACTIVE'),
(@pMieGrg, @locGdgA1,    'MIE-BR-202',  DATEADD(DAY, -240, @today), DATEADD(DAY, 28,  @today), 40, 'ACTIVE'),
(@pMieGrg, @locGdgA1,    'MIE-BR-203',  DATEADD(DAY,  -60, @today), DATEADD(DAY, 150, @today), 80, 'ACTIVE'),

-- 4) Mi Instan Kuah Soto: Healthy stock
(@pMieSto, @locRakMie,   'MST-RAK-301', DATEADD(DAY, -100, @today), DATEADD(DAY, 110, @today), 25, 'ACTIVE'),
(@pMieSto, @locGdgA1,    'MST-BR-302',  DATEADD(DAY,  -50, @today), DATEADD(DAY, 160, @today), 60, 'ACTIVE'),

-- 5) Saus Sambal Botol: Near-Expiry H-14 (sisa 10 hari, qty 4 < min_display_stock 10)
(@pSaus,   @locRakBmb,   'SAU-H14-401', DATEADD(DAY, -350, @today), DATEADD(DAY, 10,  @today),  4, 'ACTIVE'),
(@pSaus,   @locGdgB1,    'SAU-BR-402',  DATEADD(DAY, -120, @today), DATEADD(DAY, 140, @today), 24, 'ACTIVE'),

-- 6) Keripik Kentang: Near-Expiry H-7 (sisa 6 hari, qty 6) + normal stock
(@pSnack,  @locRakSnk,   'SNK-H07-501', DATEADD(DAY, -174, @today), DATEADD(DAY,  6,  @today),  6, 'ACTIVE'),
(@pSnack,  @locRakSnk,   'SNK-RAK-502', DATEADD(DAY, -105, @today), DATEADD(DAY, 75,  @today), 12, 'ACTIVE'),
(@pSnack,  @locGdgB1,    'SNK-BR-503',  DATEADD(DAY,  -85, @today), DATEADD(DAY, 95,  @today), 36, 'ACTIVE');

-- Seed initial goods receipt & movement records for traceability
DECLARE @uAdmin INT = (SELECT user_id FROM ms_users WHERE username = 'admin');
DECLARE @supUht INT = (SELECT supplier_id FROM ms_suppliers WHERE supplier_code = 'SUP-UHT');

INSERT INTO tr_goods_receipts (receipt_no, supplier_id, delivery_order_no, truck_plate_no, received_by, notes)
VALUES ('GR-SEED-2026001', @supUht, 'DO-UHT-8801', 'B 9412 KRT', @uAdmin, 'Initial Seed Receipt');

DECLARE @recId INT = SCOPE_IDENTITY();
INSERT INTO tr_goods_receipt_items (receipt_id, product_id, batch_number, mfg_date, expiry_date, qty_received, remaining_days_at_receipt, receipt_status)
VALUES (@recId, @pUht1L, 'UHT-BR-005', DATEADD(DAY, -60, @today), DATEADD(DAY, 120, @today), 36, 120, 'ACCEPTED');

INSERT INTO tr_stock_movements (batch_id, product_id, location_id, movement_type, qty_change, qty_before, qty_after, ref_no, created_by)
SELECT batch_id, product_id, location_id, 'INBOUND', qty_on_hand, 0, qty_on_hand, 'SEED-INIT', @uAdmin
FROM tr_inventory_batches;
GO


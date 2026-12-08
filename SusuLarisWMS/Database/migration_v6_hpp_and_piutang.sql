/*
===============================================================================
  SusuLarisWMS - Migration V6: Cost Price (HPP), Gross Profit & Tempo Piutang
  Target DB : db_minimarket_fefo (SQL Server)
  Idempotent: Yes (safe to re-run multiple times)
===============================================================================
*/

USE db_minimarket_fefo;
GO

SET NOCOUNT ON;
GO

/* ---------------------------------------------------------------------------
   1. HPP / Cost Price Columns on ms_products, tr_goods_receipt_items,
      tr_inventory_batches, and tr_pos_sale_items
   --------------------------------------------------------------------------- */
IF COL_LENGTH('dbo.ms_products', 'default_purchase_price') IS NULL
BEGIN
    ALTER TABLE dbo.ms_products
        ADD default_purchase_price DECIMAL(12, 2) NOT NULL
            CONSTRAINT DF_ms_products_default_purchase_price DEFAULT (0);
END
GO

IF COL_LENGTH('dbo.tr_goods_receipt_items', 'unit_cost_price') IS NULL
BEGIN
    ALTER TABLE dbo.tr_goods_receipt_items
        ADD unit_cost_price DECIMAL(12, 2) NOT NULL
            CONSTRAINT DF_tr_gri_unit_cost_price DEFAULT (0);
END
GO

IF COL_LENGTH('dbo.tr_inventory_batches', 'unit_cost_price') IS NULL
BEGIN
    ALTER TABLE dbo.tr_inventory_batches
        ADD unit_cost_price DECIMAL(12, 2) NOT NULL
            CONSTRAINT DF_tr_batches_unit_cost_price DEFAULT (0);
END
GO

IF COL_LENGTH('dbo.tr_pos_sale_items', 'unit_cost_price') IS NULL
BEGIN
    ALTER TABLE dbo.tr_pos_sale_items
        ADD unit_cost_price DECIMAL(12, 2) NOT NULL
            CONSTRAINT DF_tr_psi_unit_cost_price DEFAULT (0);
END
GO

IF COL_LENGTH('dbo.tr_pos_sale_items', 'gross_profit') IS NULL
BEGIN
    ALTER TABLE dbo.tr_pos_sale_items
        ADD gross_profit DECIMAL(12, 2) NOT NULL
            CONSTRAINT DF_tr_psi_gross_profit DEFAULT (0);
END
GO

/* Seed realistic wholesale purchase price (~82%-88% of selling_price, rounded Rp 50) */
UPDATE dbo.ms_products
SET default_purchase_price =
    CASE
        WHEN selling_price <= 0 THEN 0
        ELSE ROUND(
            (selling_price * CASE (product_id % 4)
                WHEN 0 THEN 0.85
                WHEN 1 THEN 0.84
                WHEN 2 THEN 0.86
                ELSE 0.82
            END) / 50.0, 0) * 50.0
    END
WHERE default_purchase_price = 0;
GO

/* Backfill existing receipt items & batches from ms_products.default_purchase_price */
UPDATE gri
SET gri.unit_cost_price = p.default_purchase_price
FROM dbo.tr_goods_receipt_items gri
INNER JOIN dbo.ms_products p ON gri.product_id = p.product_id
WHERE gri.unit_cost_price = 0;
GO

UPDATE b
SET b.unit_cost_price = p.default_purchase_price
FROM dbo.tr_inventory_batches b
INNER JOIN dbo.ms_products p ON b.product_id = p.product_id
WHERE b.unit_cost_price = 0;
GO

/* Backfill existing POS sale items */
UPDATE psi
SET psi.unit_cost_price = p.default_purchase_price,
    psi.gross_profit = psi.line_total - (p.default_purchase_price * CAST(psi.qty_sold AS DECIMAL(12, 2)))
FROM dbo.tr_pos_sale_items psi
INNER JOIN dbo.ms_products p ON psi.product_id = p.product_id
WHERE psi.unit_cost_price = 0;
GO

/* ---------------------------------------------------------------------------
   2. Customer Credit / Tempo Warung Columns on tr_pos_sales
   --------------------------------------------------------------------------- */
DECLARE @dropPayCkSql NVARCHAR(MAX) = N'';
SELECT @dropPayCkSql = @dropPayCkSql +
    N'ALTER TABLE dbo.tr_pos_sales DROP CONSTRAINT ' + QUOTENAME(cc.name) + N';' + CHAR(13)
FROM sys.check_constraints cc
WHERE cc.parent_object_id = OBJECT_ID('dbo.tr_pos_sales')
  AND cc.definition LIKE '%payment_method%';

IF LEN(@dropPayCkSql) > 0
BEGIN
    EXEC sp_executesql @dropPayCkSql;
END
GO

IF OBJECT_ID('dbo.CK_tr_pos_sales_payment_method', 'C') IS NULL
BEGIN
    ALTER TABLE dbo.tr_pos_sales
        ADD CONSTRAINT CK_tr_pos_sales_payment_method
            CHECK (payment_method IN ('CASH', 'QRIS', 'DEBIT', 'TEMPO'));
END
GO

IF COL_LENGTH('dbo.tr_pos_sales', 'customer_name') IS NULL
BEGIN
    ALTER TABLE dbo.tr_pos_sales ADD customer_name NVARCHAR(120) NULL;
END
IF COL_LENGTH('dbo.tr_pos_sales', 'customer_phone') IS NULL
BEGIN
    ALTER TABLE dbo.tr_pos_sales ADD customer_phone NVARCHAR(30) NULL;
END
IF COL_LENGTH('dbo.tr_pos_sales', 'due_date') IS NULL
BEGIN
    ALTER TABLE dbo.tr_pos_sales ADD due_date DATE NULL;
END
IF COL_LENGTH('dbo.tr_pos_sales', 'paid_amount') IS NULL
BEGIN
    ALTER TABLE dbo.tr_pos_sales
        ADD paid_amount DECIMAL(14, 2) NOT NULL
            CONSTRAINT DF_tr_pos_sales_paid_amount DEFAULT (0);
END
IF COL_LENGTH('dbo.tr_pos_sales', 'remaining_balance') IS NULL
BEGIN
    ALTER TABLE dbo.tr_pos_sales
        ADD remaining_balance DECIMAL(14, 2) NOT NULL
            CONSTRAINT DF_tr_pos_sales_remaining_balance DEFAULT (0);
END
IF COL_LENGTH('dbo.tr_pos_sales', 'payment_status') IS NULL
BEGIN
    ALTER TABLE dbo.tr_pos_sales
        ADD payment_status VARCHAR(20) NOT NULL
            CONSTRAINT DF_tr_pos_sales_payment_status DEFAULT ('LUNAS');
END
GO

IF OBJECT_ID('dbo.CK_tr_pos_sales_payment_status', 'C') IS NULL
BEGIN
    ALTER TABLE dbo.tr_pos_sales
        ADD CONSTRAINT CK_tr_pos_sales_payment_status
            CHECK (payment_status IN ('LUNAS', 'BELUM_LUNAS'));
END
GO

/* Backfill historical non-TEMPO transactions as paid & LUNAS */
UPDATE dbo.tr_pos_sales
SET paid_amount = grand_total_amount,
    remaining_balance = 0,
    payment_status = 'LUNAS'
WHERE payment_method <> 'TEMPO'
  AND payment_status = 'LUNAS'
  AND paid_amount = 0
  AND remaining_balance = 0
  AND grand_total_amount > 0;
GO

/* ---------------------------------------------------------------------------
   3. Receivable Installment Payments Table (tr_receivable_payments)
   --------------------------------------------------------------------------- */
IF OBJECT_ID('dbo.tr_receivable_payments', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.tr_receivable_payments (
        payment_id     INT IDENTITY(1, 1) NOT NULL CONSTRAINT PK_tr_receivable_payments PRIMARY KEY,
        transaction_id INT                NOT NULL CONSTRAINT FK_tr_receivable_payments_sale FOREIGN KEY REFERENCES dbo.tr_pos_sales(sale_id),
        payment_date   DATETIME2          NOT NULL CONSTRAINT DF_tr_receivable_payments_date DEFAULT (SYSDATETIME()),
        amount         DECIMAL(14, 2)     NOT NULL CONSTRAINT CK_tr_receivable_payments_amount CHECK (amount > 0),
        payment_method VARCHAR(20)        NOT NULL CONSTRAINT CK_tr_receivable_payments_method CHECK (payment_method IN ('CASH', 'TRANSFER', 'QRIS', 'DEBIT')),
        notes          NVARCHAR(200)      NULL,
        received_by    INT                NOT NULL CONSTRAINT FK_tr_receivable_payments_user FOREIGN KEY REFERENCES dbo.ms_users(user_id)
    );
END
GO

IF NOT EXISTS (
    SELECT 1 FROM sys.indexes
    WHERE name = 'IX_tr_receivable_payments_tx'
      AND object_id = OBJECT_ID('dbo.tr_receivable_payments')
)
BEGIN
    CREATE INDEX IX_tr_receivable_payments_tx
        ON dbo.tr_receivable_payments (transaction_id, payment_date DESC);
END
GO

/* ---------------------------------------------------------------------------
   4. Expand Audit Trail action_type constraint for RECEIVABLE_PAYMENT
   --------------------------------------------------------------------------- */
DECLARE @dropAuditCkSql NVARCHAR(MAX) = N'';
SELECT @dropAuditCkSql = @dropAuditCkSql +
    N'ALTER TABLE dbo.log_audit_trail DROP CONSTRAINT ' + QUOTENAME(cc.name) + N';' + CHAR(13)
FROM sys.check_constraints cc
WHERE cc.parent_object_id = OBJECT_ID('dbo.log_audit_trail')
  AND cc.definition LIKE '%action_type%';

IF LEN(@dropAuditCkSql) > 0
BEGIN
    EXEC sp_executesql @dropAuditCkSql;
END
GO

ALTER TABLE dbo.log_audit_trail
    ADD CONSTRAINT CK_log_audit_trail_action_type CHECK (
        action_type IN (
            'INBOUND_ACCEPTED', 'INBOUND_REJECTED',
            'FEFO_TRANSFER', 'FEFO_TRANSFER_BLOCKED',
            'POS_EXPIRED_BLOCKED', 'POS_CHECKOUT', 'POS_RETURN',
            'RECEIVABLE_PAYMENT',
            'SHIFT_CLOSED', 'MASTER_DATA_UPDATED', 'USER_MANAGEMENT',
            'EXPIRED_WRITEOFF', 'ADJUSTMENT',
            'USER_LOGIN', 'USER_LOGOUT'
        )
    );
GO


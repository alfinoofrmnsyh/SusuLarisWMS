-- ============================================================================
-- FreshMartWMS V2 Migration — Enterprise T-Code Modules
-- Adds tr_pos_returns, tr_pos_return_items, tr_cashier_shifts,
-- and expands log_audit_trail action_type CHECK constraint (idempotent).
-- ============================================================================

USE db_minimarket_fefo;
GO

-- 1. POS Customer Returns Header
IF OBJECT_ID(N'dbo.tr_pos_returns', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.tr_pos_returns (
        return_id      INT IDENTITY(1,1) PRIMARY KEY,
        return_no      NVARCHAR(40)   NOT NULL UNIQUE,
        sale_id        INT            NOT NULL FOREIGN KEY REFERENCES dbo.tr_pos_sales(sale_id),
        returned_by    INT            NOT NULL FOREIGN KEY REFERENCES dbo.ms_users(user_id),
        returned_at    DATETIME2      NOT NULL DEFAULT SYSDATETIME(),
        refund_amount  DECIMAL(14,2)  NOT NULL CHECK (refund_amount >= 0),
        notes          NVARCHAR(255)  NULL
    );
END;
GO

-- 2. POS Customer Return Line Items (FEFO Disposition)
IF OBJECT_ID(N'dbo.tr_pos_return_items', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.tr_pos_return_items (
        return_item_id  INT IDENTITY(1,1) PRIMARY KEY,
        return_id       INT            NOT NULL FOREIGN KEY REFERENCES dbo.tr_pos_returns(return_id),
        sale_item_id    INT            NOT NULL FOREIGN KEY REFERENCES dbo.tr_pos_sale_items(sale_item_id),
        product_id      INT            NOT NULL FOREIGN KEY REFERENCES dbo.ms_products(product_id),
        batch_number    NVARCHAR(50)   NOT NULL,
        expiry_date     DATE           NOT NULL,
        qty_returned    INT            NOT NULL CHECK (qty_returned > 0),
        disposition     NVARCHAR(30)   NOT NULL CHECK (disposition IN ('RESTOCK_DISPLAY', 'DISPOSE_EXPIRED')),
        unit_refund     DECIMAL(12,2)  NOT NULL,
        line_refund     DECIMAL(14,2)  NOT NULL
    );
END;
GO

-- 3. Cashier Shift Closing & Cash Drawer Reconciliation
IF OBJECT_ID(N'dbo.tr_cashier_shifts', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.tr_cashier_shifts (
        shift_id             INT IDENTITY(1,1) PRIMARY KEY,
        shift_no             NVARCHAR(40)   NOT NULL UNIQUE,
        cashier_id           INT            NOT NULL FOREIGN KEY REFERENCES dbo.ms_users(user_id),
        shift_date           DATE           NOT NULL,
        opened_at            DATETIME2      NOT NULL,
        closed_at            DATETIME2      NULL,
        opening_cash         DECIMAL(12,2)  NOT NULL DEFAULT 0,
        expected_cash_sales  DECIMAL(12,2)  NOT NULL DEFAULT 0,
        qris_total           DECIMAL(12,2)  NOT NULL DEFAULT 0,
        debit_total          DECIMAL(12,2)  NOT NULL DEFAULT 0,
        actual_cash_counted  DECIMAL(12,2)  NOT NULL DEFAULT 0,
        variance_amount      DECIMAL(12,2)  NOT NULL DEFAULT 0,
        shift_status         NVARCHAR(20)   NOT NULL CHECK (shift_status IN ('OPEN', 'CLOSED')),
        closing_notes        NVARCHAR(255)  NULL
    );
END;
GO

-- 4. Expand log_audit_trail action_type CHECK constraint safely
DECLARE @ckName SYSNAME;
SELECT TOP 1 @ckName = cc.name
FROM sys.check_constraints cc
INNER JOIN sys.columns c
    ON cc.parent_object_id = c.object_id
   AND cc.parent_column_id = c.column_id
WHERE cc.parent_object_id = OBJECT_ID(N'dbo.log_audit_trail')
  AND c.name = N'action_type';

IF @ckName IS NOT NULL
BEGIN
    DECLARE @dropSql NVARCHAR(MAX) = N'ALTER TABLE dbo.log_audit_trail DROP CONSTRAINT ' + QUOTENAME(@ckName) + N';';
    EXEC sp_executesql @dropSql;
END;

ALTER TABLE dbo.log_audit_trail
    ADD CONSTRAINT CK_log_audit_trail_action_type CHECK (action_type IN (
        'INBOUND_ACCEPTED', 'INBOUND_REJECTED', 'FEFO_TRANSFER',
        'FEFO_TRANSFER_BLOCKED', 'POS_EXPIRED_BLOCKED', 'POS_CHECKOUT',
        'POS_RETURN', 'SHIFT_CLOSED', 'MASTER_DATA_UPDATED', 'USER_MANAGEMENT',
        'EXPIRED_WRITEOFF', 'ADJUSTMENT', 'USER_LOGIN', 'USER_LOGOUT'
    ));
GO


/*
===============================================================================
  SusuLarisWMS - Production Clean Dairy-Only Database Script
  Target DB : db_minimarket_fefo (SQL Server)
  Idempotent: Yes (safe to re-run multiple times)
===============================================================================
*/

USE db_minimarket_fefo;
GO

SET NOCOUNT ON;
GO

BEGIN TRANSACTION;
BEGIN TRY
    DECLARE @NonDairyProducts TABLE (product_id INT PRIMARY KEY);
    INSERT INTO @NonDairyProducts (product_id)
    SELECT p.product_id
    FROM dbo.ms_products p
    INNER JOIN dbo.ms_categories c ON p.category_id = c.category_id
    WHERE p.sku_code IN ('MIE-GRG-85', 'MIE-STO-75', 'SAU-SMB-335', 'SNK-KRP-68')
       OR c.category_code NOT IN (
           'SUSU_UHT',
           'UHT_KOTAK',
           'SUSU_BOTOL',
           'PLANT_BASED',
           'SUSU_KENTAL_STERIL',
           'SUSU_BUBUK'
       );

    DECLARE @NonDairyBatches TABLE (batch_id INT PRIMARY KEY);
    INSERT INTO @NonDairyBatches (batch_id)
    SELECT b.batch_id
    FROM dbo.tr_inventory_batches b
    INNER JOIN @NonDairyProducts ndp ON b.product_id = ndp.product_id;

    -- 1. Purge child POS returns / allocations / sale items referencing non-dairy products
    DELETE ri
    FROM dbo.tr_pos_return_items ri
    INNER JOIN @NonDairyProducts ndp ON ri.product_id = ndp.product_id;

    DELETE alloc
    FROM dbo.tr_pos_sale_batch_allocations alloc
    INNER JOIN @NonDairyBatches ndb ON alloc.batch_id = ndb.batch_id;

    DELETE alloc
    FROM dbo.tr_pos_sale_batch_allocations alloc
    INNER JOIN dbo.tr_pos_sale_items psi ON alloc.sale_item_id = psi.sale_item_id
    INNER JOIN @NonDairyProducts ndp ON psi.product_id = ndp.product_id;

    DELETE psi
    FROM dbo.tr_pos_sale_items psi
    INNER JOIN @NonDairyProducts ndp ON psi.product_id = ndp.product_id;

    -- 2. Purge stock transfers, movements, and goods receipt items referencing non-dairy products
    DELETE sti
    FROM dbo.tr_stock_transfer_items sti
    WHERE EXISTS (SELECT 1 FROM @NonDairyProducts ndp WHERE ndp.product_id = sti.product_id)
       OR EXISTS (SELECT 1 FROM @NonDairyBatches ndb WHERE ndb.batch_id = sti.source_batch_id)
       OR EXISTS (SELECT 1 FROM @NonDairyBatches ndb WHERE ndb.batch_id = sti.target_batch_id);

    DELETE sm
    FROM dbo.tr_stock_movements sm
    WHERE EXISTS (SELECT 1 FROM @NonDairyProducts ndp WHERE ndp.product_id = sm.product_id)
       OR EXISTS (SELECT 1 FROM @NonDairyBatches ndb WHERE ndb.batch_id = sm.batch_id);

    DELETE gri
    FROM dbo.tr_goods_receipt_items gri
    INNER JOIN @NonDairyProducts ndp ON gri.product_id = ndp.product_id;

    -- 3. Purge non-dairy batches & products
    DELETE b
    FROM dbo.tr_inventory_batches b
    INNER JOIN @NonDairyProducts ndp ON b.product_id = ndp.product_id;

    DELETE p
    FROM dbo.ms_products p
    INNER JOIN @NonDairyProducts ndp ON p.product_id = ndp.product_id;

    -- 4. Remove empty non-dairy categories so Category Donut Chart is 100% dairy
    DELETE c
    FROM dbo.ms_categories c
    WHERE c.category_code NOT IN (
        'SUSU_UHT',
        'UHT_KOTAK',
        'SUSU_BOTOL',
        'PLANT_BASED',
        'SUSU_KENTAL_STERIL',
        'SUSU_BUBUK'
    )
      AND NOT EXISTS (SELECT 1 FROM dbo.ms_products p WHERE p.category_id = c.category_id);

    COMMIT TRANSACTION;
END TRY
BEGIN CATCH
    IF @@TRANCOUNT > 0
        ROLLBACK TRANSACTION;
    THROW;
END CATCH;
GO

SELECT
    c.category_code,
    c.category_name,
    COUNT(p.product_id) AS sku_count
FROM dbo.ms_categories c
LEFT JOIN dbo.ms_products p ON c.category_id = p.category_id
GROUP BY c.category_code, c.category_name
ORDER BY c.category_code ASC;
GO

/* ============================================================================
   [OPTIONAL RESET TRANSAKSI UJI COBA]
   Uncomment blok di bawah ini sebelum serah-terima aplikasi ke klien jika
   ingin mengosongkan seluruh transaksi POS uji coba, tutup shift, retur,
   dan batch kedaluwarsa dummy dengan tetap mempertahankan master produk & user.
   ============================================================================
BEGIN TRANSACTION;
BEGIN TRY
    IF OBJECT_ID('dbo.tr_receivable_payments', 'U') IS NOT NULL
        DELETE FROM dbo.tr_receivable_payments;

    DELETE FROM dbo.tr_pos_return_items;
    DELETE FROM dbo.tr_pos_returns;
    DELETE FROM dbo.tr_pos_sale_batch_allocations;
    DELETE FROM dbo.tr_pos_sale_items;
    DELETE FROM dbo.tr_pos_sales;
    DELETE FROM dbo.tr_cashier_shifts;

    -- Opsional: hapus batch uji coba yang sudah EXPIRED sebelum go-live
    DELETE sti
    FROM dbo.tr_stock_transfer_items sti
    INNER JOIN dbo.tr_inventory_batches b
        ON sti.source_batch_id = b.batch_id OR sti.target_batch_id = b.batch_id
    WHERE b.expiry_date < CAST(GETDATE() AS DATE) OR b.batch_status = 'EXPIRED';

    DELETE sm
    FROM dbo.tr_stock_movements sm
    INNER JOIN dbo.tr_inventory_batches b ON sm.batch_id = b.batch_id
    WHERE b.expiry_date < CAST(GETDATE() AS DATE) OR b.batch_status = 'EXPIRED';

    DELETE FROM dbo.tr_inventory_batches
    WHERE expiry_date < CAST(GETDATE() AS DATE) OR batch_status = 'EXPIRED';

    COMMIT TRANSACTION;
END TRY
BEGIN CATCH
    IF @@TRANCOUNT > 0
        ROLLBACK TRANSACTION;
    THROW;
END CATCH;
GO
*/


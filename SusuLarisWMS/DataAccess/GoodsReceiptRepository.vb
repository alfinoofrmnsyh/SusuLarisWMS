Option Strict On
Option Explicit On

Imports SusuLarisWMS.Models
Imports Microsoft.Data.SqlClient

Namespace DataAccess
    ''' <summary>
    ''' Repository for tr_goods_receipts and tr_goods_receipt_items.
    ''' </summary>
    Public Class GoodsReceiptRepository
        Public Function InsertReceipt(receipt As GoodsReceiptModel, tx As SqlTransaction) As Integer
            If receipt Is Nothing Then Throw New ArgumentNullException(NameOf(receipt))
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx), "InsertReceipt requires an active SqlTransaction.")

            Const sql As String = "
                INSERT INTO tr_goods_receipts (
                    receipt_no, supplier_id, delivery_order_no, truck_plate_no, received_by, received_at, notes
                )
                VALUES (
                    @ReceiptNo, @SupplierId, @DeliveryOrderNo, @TruckPlateNo, @ReceivedBy, @ReceivedAt, @Notes
                );
                SELECT CAST(SCOPE_IDENTITY() AS INT);"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@ReceiptNo", SqlDbType.NVarChar, 40).Value = receipt.ReceiptNo
                    cmd.Parameters.Add("@SupplierId", SqlDbType.Int).Value = receipt.SupplierId
                    cmd.Parameters.Add("@DeliveryOrderNo", SqlDbType.NVarChar, 50).Value = receipt.DeliveryOrderNo
                    cmd.Parameters.Add("@TruckPlateNo", SqlDbType.NVarChar, 20).Value = SqlHelper.ToDbString(receipt.TruckPlateNo, True)
                    cmd.Parameters.Add("@ReceivedBy", SqlDbType.Int).Value = receipt.ReceivedBy
                    cmd.Parameters.Add("@ReceivedAt", SqlDbType.DateTime2).Value = receipt.ReceivedAt
                    cmd.Parameters.Add("@Notes", SqlDbType.NVarChar, 255).Value = SqlHelper.ToDbString(receipt.Notes, True)
                    Return Convert.ToInt32(cmd.ExecuteScalar())
                End Using
            End Function)
        End Function

        Public Function InsertReceiptItem(item As GoodsReceiptItemModel, tx As SqlTransaction) As Integer
            If item Is Nothing Then Throw New ArgumentNullException(NameOf(item))
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx), "InsertReceiptItem requires an active SqlTransaction.")

            Const sql As String = "
                INSERT INTO tr_goods_receipt_items (
                    receipt_id, product_id, batch_number, mfg_date, expiry_date,
                    qty_received, remaining_days_at_receipt, unit_cost_price, receipt_status, reject_reason
                )
                VALUES (
                    @ReceiptId, @ProductId, @BatchNumber, @MfgDate, @ExpiryDate,
                    @QtyReceived, @RemainingDays, @UnitCostPrice, @ReceiptStatus, @RejectReason
                );
                SELECT CAST(SCOPE_IDENTITY() AS INT);"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@ReceiptId", SqlDbType.Int).Value = item.ReceiptId
                    cmd.Parameters.Add("@ProductId", SqlDbType.Int).Value = item.ProductId
                    cmd.Parameters.Add("@BatchNumber", SqlDbType.NVarChar, 50).Value = item.BatchNumber
                    cmd.Parameters.Add("@MfgDate", SqlDbType.Date).Value = item.MfgDate.Date
                    cmd.Parameters.Add("@ExpiryDate", SqlDbType.Date).Value = item.ExpiryDate.Date
                    cmd.Parameters.Add("@QtyReceived", SqlDbType.Int).Value = item.QtyReceived
                    cmd.Parameters.Add("@RemainingDays", SqlDbType.Int).Value = item.RemainingDaysAtReceipt
                    cmd.Parameters.Add("@UnitCostPrice", SqlDbType.Decimal).Value = Math.Max(0D, item.UnitCostPrice)
                    cmd.Parameters.Add("@ReceiptStatus", SqlDbType.NVarChar, 30).Value = item.ReceiptStatus
                    cmd.Parameters.Add("@RejectReason", SqlDbType.NVarChar, 255).Value = SqlHelper.ToDbString(item.RejectReason, True)
                    Return Convert.ToInt32(cmd.ExecuteScalar())
                End Using
            End Function)
        End Function
    End Class
End Namespace


Option Strict On
Option Explicit On

Imports SusuLarisWMS.Models
Imports Microsoft.Data.SqlClient

Namespace DataAccess
    ''' <summary>
    ''' Repository for tr_stock_transfers and tr_stock_transfer_items.
    ''' </summary>
    Public Class StockTransferRepository
        Public Function InsertTransfer(transfer As StockTransferModel, tx As SqlTransaction) As Integer
            If transfer Is Nothing Then Throw New ArgumentNullException(NameOf(transfer))
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx), "InsertTransfer requires an active SqlTransaction.")

            Const sql As String = "
                INSERT INTO tr_stock_transfers (
                    transfer_no, from_location_id, to_location_id, transferred_by, transferred_at, notes
                )
                VALUES (
                    @TransferNo, @FromLocationId, @ToLocationId, @TransferredBy, @TransferredAt, @Notes
                );
                SELECT CAST(SCOPE_IDENTITY() AS INT);"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@TransferNo", SqlDbType.NVarChar, 40).Value = transfer.TransferNo
                    cmd.Parameters.Add("@FromLocationId", SqlDbType.Int).Value = transfer.FromLocationId
                    cmd.Parameters.Add("@ToLocationId", SqlDbType.Int).Value = transfer.ToLocationId
                    cmd.Parameters.Add("@TransferredBy", SqlDbType.Int).Value = transfer.TransferredBy
                    cmd.Parameters.Add("@TransferredAt", SqlDbType.DateTime2).Value = transfer.TransferredAt
                    cmd.Parameters.Add("@Notes", SqlDbType.NVarChar, 255).Value = SqlHelper.ToDbString(transfer.Notes, True)
                    Return Convert.ToInt32(cmd.ExecuteScalar())
                End Using
            End Function)
        End Function

        Public Function InsertTransferItem(item As StockTransferItemModel, tx As SqlTransaction) As Integer
            If item Is Nothing Then Throw New ArgumentNullException(NameOf(item))
            If tx Is Nothing Then Throw New ArgumentNullException(NameOf(tx), "InsertTransferItem requires an active SqlTransaction.")

            Const sql As String = "
                INSERT INTO tr_stock_transfer_items (
                    transfer_id, source_batch_id, target_batch_id, product_id, batch_number, expiry_date, qty_transferred
                )
                VALUES (
                    @TransferId, @SourceBatchId, @TargetBatchId, @ProductId, @BatchNumber, @ExpiryDate, @QtyTransferred
                );
                SELECT CAST(SCOPE_IDENTITY() AS INT);"

            Return SqlHelper.ExecuteWithConnection(tx, Function(conn, activeTx)
                Using cmd As SqlCommand = SqlHelper.CreateCommand(sql, conn, activeTx)
                    cmd.Parameters.Add("@TransferId", SqlDbType.Int).Value = item.TransferId
                    cmd.Parameters.Add("@SourceBatchId", SqlDbType.Int).Value = item.SourceBatchId
                    cmd.Parameters.Add("@TargetBatchId", SqlDbType.Int).Value = item.TargetBatchId
                    cmd.Parameters.Add("@ProductId", SqlDbType.Int).Value = item.ProductId
                    cmd.Parameters.Add("@BatchNumber", SqlDbType.NVarChar, 50).Value = item.BatchNumber
                    cmd.Parameters.Add("@ExpiryDate", SqlDbType.Date).Value = item.ExpiryDate.Date
                    cmd.Parameters.Add("@QtyTransferred", SqlDbType.Int).Value = item.QtyTransferred
                    Return Convert.ToInt32(cmd.ExecuteScalar())
                End Using
            End Function)
        End Function
    End Class
End Namespace


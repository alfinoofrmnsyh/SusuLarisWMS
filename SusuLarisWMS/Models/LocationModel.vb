Option Strict On
Option Explicit On

Namespace Models
    ''' <summary>
    ''' Represents a warehouse (BACKROOM) or retail floor (DISPLAY_SHELF) location in ms_locations.
    ''' </summary>
    Public Class LocationModel
        Public Property LocationId As Integer
        Public Property LocationCode As String = String.Empty
        Public Property LocationName As String = String.Empty
        Public Property LocationType As String = String.Empty

        Public ReadOnly Property DisplayLabel As String
            Get
                Return $"{LocationCode} - {LocationName}"
            End Get
        End Property
    End Class
End Namespace


Option Strict On
Option Explicit On

Imports System.Windows.Forms
Imports SusuLarisWMS.Config
Imports SusuLarisWMS.Forms
Imports SusuLarisWMS.Services

Module Program
    <STAThread()>
    Public Sub Main()
        Application.SetHighDpiMode(HighDpiMode.SystemAware)
        Application.EnableVisualStyles()
        Application.SetCompatibleTextRenderingDefault(False)

        Do
            Using loginForm As New FrmLogin()
                Dim loginResult As DialogResult = loginForm.ShowDialog()
                If loginResult <> DialogResult.OK OrElse Not AppSession.IsAuthenticated Then
                    Exit Do
                End If
            End Using

            Using mainForm As New FrmMain()
                Application.Run(mainForm)
            End Using

            ' If AppSession is still authenticated, the user closed FrmMain directly (not via Sign Out).
            If AppSession.IsAuthenticated Then
                Dim auth As New AuthService()
                auth.Logout()
                Exit Do
            End If
        Loop
    End Sub
End Module

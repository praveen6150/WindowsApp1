Imports CrystalDecisions.CrystalReports.Engine
Imports CrystalDecisions.Shared

Public Class CallOfOrderPrint
    Dim myReport As New ReportDocument
    Dim crConnectionInfo As New ConnectionInfo
    Dim crtableLogoninfos As New TableLogOnInfos
    Dim crtableLogoninfo As New TableLogOnInfo
    Dim CrTables As Tables
    Dim CrTable As Table
    Private Sub CallOfOrderPrint_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        myReport.Load("C:\forvbdotnet\CallOfOrder.rpt")
        With crConnectionInfo
            .ServerName = "fsrv"
            .DatabaseName = "SALE"
            .UserID = "SALE"
            .Password = "SALE"
            .IntegratedSecurity = False
        End With
        CrTables = myReport.Database.Tables
        For Each CrTable In CrTables
            crtableLogoninfo = CrTable.LogOnInfo
            crtableLogoninfo.ConnectionInfo = crConnectionInfo
            CrTable.ApplyLogOnInfo(crtableLogoninfo)
        Next
        '        DateTimePicker1.Value = Now
        '        DateTimePicker2.Value = Now
        myReport.SetParameterValue("lb", CallOfOrder.Label23.Text)
        '        myReport.SetParameterValue("XY", DateTimePicker2.Value.ToString("dd-MM-yyyy"))
        CrystalReportViewer1.ReportSource = myReport
        CrystalReportViewer1.Refresh()
    End Sub
End Class
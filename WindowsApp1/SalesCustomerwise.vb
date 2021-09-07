Imports CrystalDecisions.CrystalReports.Engine
Imports CrystalDecisions.Shared

Public Class SalesCustomerwise
    Dim myReport As New ReportDocument
    Dim crConnectionInfo As New ConnectionInfo
    Dim crtableLogoninfos As New TableLogOnInfos
    Dim crtableLogoninfo As New TableLogOnInfo
    Dim CrTables As Tables
    Dim CrTable As Table

    Private Sub CrystalReportViewer1_Load(sender As Object, e As EventArgs) Handles CrystalReportViewer1.Load
        myReport.Load("C:\forvbdotnet\SalesCustomerwise.rpt")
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

        DateTimePicker1.Value = Now
        DateTimePicker2.Value = Now

        myReport.SetParameterValue("YY", DateTimePicker4.Value.ToString("dd-MM-yyyy"))
        myReport.SetParameterValue("YZ", DateTimePicker3.Value.ToString("dd-MM-yyyy"))
        CrystalReportViewer1.ReportSource = myReport
        CrystalReportViewer1.Refresh()
    End Sub

    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click
        myReport.Load("C:\forvbdotnet\SalesCustomerwise.rpt")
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

        myReport.SetParameterValue("YY", DateTimePicker4.Value.ToString("dd-MM-yyyy"))
        myReport.SetParameterValue("YZ", DateTimePicker3.Value.ToString("dd-MM-yyyy"))
        CrystalReportViewer1.ReportSource = myReport
        CrystalReportViewer1.Refresh()
    End Sub
End Class
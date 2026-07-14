Imports CrystalDecisions.CrystalReports.Engine
Imports CrystalDecisions.Shared

Public Class Requisition_List
    Dim myReport As New ReportDocument
    Dim crConnectionInfo As New ConnectionInfo
    Dim crtableLogoninfos As New TableLogOnInfos
    Dim crtableLogoninfo As New TableLogOnInfo
    Dim CrTables As Tables
    Dim CrTable As Table

    Private Sub CrystalReportViewer1_Load(sender As Object, e As EventArgs) Handles CrystalReportViewer1.Load
        myReport.Load("C:\forvbdotnet\REQ_S.rpt")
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
        myReport.SetParameterValue("XX", DateTimePicker1.Value.ToString("dd-MM-yyyy"))
        myReport.SetParameterValue("XY", DateTimePicker2.Value.ToString("dd-MM-yyyy"))
        CrystalReportViewer1.ReportSource = myReport
        CrystalReportViewer1.Refresh()
    End Sub

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        myReport.Load("C:\forvbdotnet\REQ_S.rpt")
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

        myReport.SetParameterValue("XX", DateTimePicker1.Value.ToString("dd-MM-yyyy"))
        myReport.SetParameterValue("XY", DateTimePicker2.Value.ToString("dd-MM-yyyy"))
        CrystalReportViewer1.ReportSource = myReport
        CrystalReportViewer1.Refresh()
    End Sub

    Private Sub Requisition_List_Load(sender As Object, e As EventArgs) Handles MyBase.Load

    End Sub
End Class
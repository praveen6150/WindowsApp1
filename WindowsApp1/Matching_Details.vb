Imports CrystalDecisions.CrystalReports.Engine
Imports CrystalDecisions.Shared
Public Class Matching_Details
    Dim myReport As New ReportDocument
    Private Sub CrystalReportViewer1_Load(sender As Object, e As EventArgs) Handles CrystalReportViewer1.Load
        myReport.Load("C:\forvbdotnet\MatchingDetails.rpt")
        DateTimePicker1.Value = Now
        DateTimePicker2.Value = Now
        myReport.SetParameterValue("XX", DateTimePicker1.Value.ToString("dd-MM-yyyy"))
        myReport.SetParameterValue("XY", DateTimePicker2.Value.ToString("dd-MM-yyyy"))
        CrystalReportViewer1.ReportSource = myReport
        CrystalReportViewer1.Refresh()
    End Sub
    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        myReport.Load("C:\forvbdotnet\MatchingDetails.rpt")
        myReport.SetParameterValue("XX", DateTimePicker1.Value.ToString("dd-MM-yyyy"))
        myReport.SetParameterValue("XY", DateTimePicker2.Value.ToString("dd-MM-yyyy"))
        CrystalReportViewer1.ReportSource = myReport
        CrystalReportViewer1.Refresh()
    End Sub
End Class
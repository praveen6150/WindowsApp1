Imports CrystalDecisions.CrystalReports.Engine
Imports Oracle.ManagedDataAccess.Client
Imports CrystalDecisions.Shared
Public Class HiredPickup
    Public rdr As OracleDataReader
    Dim myReport As New ReportDocument
    Dim crConnectionInfo As New ConnectionInfo
    Dim crtableLogoninfos As New TableLogOnInfos
    Dim crtableLogoninfo As New TableLogOnInfo
    Dim CrTables As Tables
    Dim CrTable As Table
    Private Sub CrystalReportViewer1_Load(sender As Object, e As EventArgs) Handles CrystalReportViewer1.Load
        myReport.Load("C:\forvbdotnet\HIRED_PICKUP_CHARGES.rpt")
        With crConnectionInfo
            .ServerName = "fsrv"
            .DatabaseName = "SALE"
            .UserID = "SALE"
            .Password = "SALE"
            .IntegratedSecurity = False
        End With
        If Not (Form1.connection.State = ConnectionState.Open) Then
            Form1.connection.Open()
        End If

        Try
            Dim cmd As New OracleCommand With {
            .Connection = Form1.connection,
            .CommandText = "SELECT VSSV_CODE FROM IM_VS_STATIC_VALUE WHERE VSSV_VS_CODE = 'TRUCK_FCL' AND NVL(VSSV_FRZ_FLAG_NUM,2) = 2",
            .CommandType = CommandType.Text
            }
            rdr = cmd.ExecuteReader()
            If rdr.HasRows Then
                While rdr.Read
                    ComboBox1.Items.Add(rdr.GetValue(0).ToString)
                End While
            End If
        Catch ex As Exception
            MsgBox("Error while adding Hired Pickup Registration numbers." & vbCrLf & ex.Message)
        End Try

        CrTables = myReport.Database.Tables
        For Each CrTable In CrTables
            crtableLogoninfo = CrTable.LogOnInfo
            crtableLogoninfo.ConnectionInfo = crConnectionInfo
            CrTable.ApplyLogOnInfo(crtableLogoninfo)
        Next
        DateTimePicker1.Value = Now
        DateTimePicker2.Value = Now
        ComboBox1.Text = ComboBox1.Items.Item(2)
        myReport.SetParameterValue("XX", ComboBox1.Text.ToString)
        myReport.SetParameterValue("XY", DateTimePicker1.Value.ToString("dd-MM-yyyy"))
        myReport.SetParameterValue("XZ", DateTimePicker2.Value.ToString("dd-MM-yyyy"))
        CrystalReportViewer1.ReportSource = myReport
        CrystalReportViewer1.Refresh()
    End Sub

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        myReport.Load("C:\forvbdotnet\HIRED_PICKUP_CHARGES.rpt")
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
        myReport.SetParameterValue("XX", ComboBox1.Text.ToString)
        myReport.SetParameterValue("XY", DateTimePicker1.Value.ToString("dd-MM-yyyy"))
        myReport.SetParameterValue("XZ", DateTimePicker2.Value.ToString("dd-MM-yyyy"))
        CrystalReportViewer1.ReportSource = myReport
        CrystalReportViewer1.Refresh()
    End Sub
End Class
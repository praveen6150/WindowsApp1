Imports System.ComponentModel
Imports System.Data
Imports Oracle.ManagedDataAccess.Client
Imports Oracle.ManagedDataAccess.Types
Imports CrystalDecisions.CrystalReports.Engine
Imports CrystalDecisions.Shared
Public Class RMPur
    Public oradb As String = "Data Source=(DESCRIPTION = (ADDRESS = (PROTOCOL = TCP)(HOST = fsrv.falconchemicals.com)(PORT = 1521)) (CONNECT_DATA =(SID = FSRV) (SERVER = DEDICATED) (SERVICE_NAME = fsrv.falconchemicals.com)));User Id=SALE;Password=SALE;"
    Public connection As New OracleConnection(oradb)
    Public rdr As OracleDataReader
    Public i, J As Integer
    '    Dim ds3, ds1 As New DataSet

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        If Not (connection.State = ConnectionState.Open) Then
            connection.Open()
        End If
        Try
            Dim cmd As New OracleCommand With {
            .Connection = connection,
            .CommandText = " select GH_DT GRN_Date,GH_TXN_CODE TXN, GH_NO TXN_No, " _
                            + " GH_SUPP_CODE Supp_Code,SUPP_NAME Supplier_Name, GI_QTY Qty, GI_FC_VAL Total, GH_CURR_CODE Currency, GI_FC_VAL/GI_QTY Unit_Price " _
                            + " From ot_gr_head, ot_gr_item, OM_ITEM, OM_SUPPLIER  " _
                            + " where gh_sys_id = gi_gh_sys_id And gi_item_code = ITEM_CODE  " _
                            + " And gi_item_code = '" & TextBox1.Text & "'  " _
                            + " And GH_SUPP_CODE = SUPP_CODE ORDER BY GH_DT DESC ",
            .CommandType = CommandType.Text
            }
            Dim da As New OracleDataAdapter(cmd)
            Dim cb As New OracleCommandBuilder(da)
            Dim ds As New DataSet
            da.Fill(ds)
            DataGridView1.AutoGenerateColumns = True
            DataGridView1.DataSource = ds.Tables(0)
            DataGridView1.Columns(0).Width = 70
            DataGridView1.Columns(1).Width = 40
            DataGridView1.Columns(2).Width = 60
            DataGridView1.Columns(3).Width = 80
            DataGridView1.Columns(4).Width = 300
            DataGridView1.Columns(5).Width = 60
            DataGridView1.Columns(6).Width = 60
            DataGridView1.Columns(7).Width = 80
            DataGridView1.Columns(8).Width = 75
            DataGridView1.Refresh()
        Catch ex As Exception
            MsgBox("Can't find given item on table." & vbCrLf & ex.Message)
        End Try
    End Sub

    Private Sub Button3_Click(sender As Object, e As EventArgs) Handles Button3.Click

    End Sub

    Private Sub RMPur_Load(sender As Object, e As EventArgs) Handles MyBase.Load

    End Sub

    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click
        ItemQuery.Show()
    End Sub

    Private Sub RMPur_LocationChanged(sender As Object, e As EventArgs) Handles Me.LocationChanged
        Me.Location = New Point(Form1.Location.X + 10, Form1.Location.Y + 10)
    End Sub
End Class
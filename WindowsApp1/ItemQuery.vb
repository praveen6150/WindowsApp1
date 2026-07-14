Imports System.ComponentModel
Imports System.Data
Imports Oracle.ManagedDataAccess.Client
Imports Oracle.ManagedDataAccess.Types
Public Class ItemQuery
    Public oradb As String = "Data Source=(DESCRIPTION = (ADDRESS = (PROTOCOL = TCP)(HOST = fsrv.falconchemicals.com)(PORT = 1521)) (CONNECT_DATA =(SID = FSRV) (SERVER = DEDICATED) (SERVICE_NAME = fsrv.falconchemicals.com)));User Id=SALE;Password=SALE;"
    Public connection As New OracleConnection(oradb)
    Public rdr As OracleDataReader
    Public i, J As Integer
    Dim ds3, ds1 As New DataSet

    Private Sub TextBox1_TextChanged(sender As Object, e As EventArgs) Handles TextBox1.TextChanged
        TryCast(DataGridView1.DataSource, DataTable).DefaultView.RowFilter = "ITEM_DESCRIPTION LIKE '%" & TextBox1.Text & "%'"
        DataGridView1.Sort(DataGridView1.Columns(1), ListSortDirection.Ascending)
    End Sub
    Function ClearDataGrid1()
        ds3.Tables.Clear()
        Return 0
    End Function

    Private Sub DataGridView1_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridView1.CellContentClick

        'J = 0
        'For Each row As DataGridViewRow In DataGridView1.Rows
        '    If DataGridView1(0, e.RowIndex).Style.BackColor = Color.Aqua Then
        '        DataGridView1(0, e.RowIndex).Style.BackColor = Color.White
        '        DataGridView1(1, e.RowIndex).Style.BackColor = Color.White
        '        DataGridView1(2, e.RowIndex).Style.BackColor = Color.White
        '    End If
        '    J += 1
        '    If J >= 10 Then Exit For
        'Next

        DataGridView1(0, e.RowIndex).Style.BackColor = Color.Aqua
        DataGridView1(1, e.RowIndex).Style.BackColor = Color.Aqua
        DataGridView1(2, e.RowIndex).Style.BackColor = Color.Aqua

    End Sub

    Private Sub ComboBox1_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ComboBox1.SelectedIndexChanged
        If Not (connection.State = ConnectionState.Open) Then
            connection.Open()
        End If
        Call ClearDataGrid1()
        Try
            Dim cmd3 As New OracleCommand With {
            .Connection = connection,
            .CommandText = "SELECT ITEM_CODE, ITEM_NAME Item_Description, ITEM_UOM_CODE UOM from OM_ITEM " _
            + " WHERE ITEM_IG_CODE = '" & ComboBox1.Text & "'  " _
            + " ORDER BY ITEM_NAME ASC",
            .CommandType = CommandType.Text
            }

            Dim da3 As New OracleDataAdapter(cmd3)
            Dim cb As New OracleCommandBuilder(da3)

            da3.Fill(ds3)
            DataGridView1.AutoGenerateColumns = True
            DataGridView1.DataSource = ds3.Tables(0)
            DataGridView1.Columns(0).Width = 88
            DataGridView1.Columns(1).Width = 320
            DataGridView1.Columns(2).Width = 50
            DataGridView1.Refresh()
        Catch ex As Exception
            MsgBox("Can't find given number on table." & vbCrLf & ex.Message)
        End Try
    End Sub

    Private Sub ItemQuery_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        If Not (connection.State = ConnectionState.Open) Then
            connection.Open()
        End If
        Try
            Dim cmd As New OracleCommand With {
            .Connection = connection,
            .CommandText = "SELECT VSSV_CODE FROM  IM_VS_STATIC_VALUE " _
                           + " WHERE VSSV_VS_CODE = 'ITEM_GROUP' AND   " _
                           + " NVL(VSSV_FRZ_FLAG_NUM,2) = 2 ORDER BY VSSV_CODE ASC",
            .CommandType = CommandType.Text
            }

            rdr = cmd.ExecuteReader()
            While rdr.Read
                If rdr.GetValue(0).ToString <> "0" Then
                    ComboBox1.Items.Add(rdr.GetValue(0).ToString)
                End If
            End While
            ComboBox1.Text = ComboBox1.Items(0)

        Catch ex As Exception
            MsgBox("Can't find given number on table." & vbCrLf & ex.Message)
        End Try
    End Sub

    Private Sub DataGridView1_CellDoubleClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridView1.CellDoubleClick
        'MessageBox.Show(DataGridView1(e.ColumnIndex, e.RowIndex).Value)
        RMPur.TextBox1.Text = DataGridView1(0, e.RowIndex).Value
        RMPur.TextBox2.Text = DataGridView1(1, e.RowIndex).Value
        RMPur.TextBox3.Text = DataGridView1(2, e.RowIndex).Value
        Me.Hide()

    End Sub
End Class
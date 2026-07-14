Imports System.ComponentModel
Imports System.Data
Imports Oracle.ManagedDataAccess.Client
Imports Oracle.ManagedDataAccess.Types
Public Class CallOfOrder
    Public oradb As String = "Data Source=(DESCRIPTION = (ADDRESS = (PROTOCOL = TCP)(HOST = fsrv.falconchemicals.com)(PORT = 1521)) (CONNECT_DATA =(SID = FSRV) (SERVER = DEDICATED) (SERVICE_NAME = fsrv.falconchemicals.com)));User Id=SALE;Password=SALE;"
    Public connection As New OracleConnection(oradb)
    Public rdr As OracleDataReader
    Public i As Integer

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        If Not (connection.State = ConnectionState.Open) Then
            connection.Open()
        End If
        Try
            Dim cmd As New OracleCommand With {
            .Connection = connection,
            .CommandText = "select ph_txn_code, ph_no,ph_addr_code, ph_ref_txn_code, ph_ref_no, " _
            + "addr_name, addr_code, addr_line_1, addr_line_2, addr_line_3, addr_country_code, addr_contact, " _
            + "addr_email, addr_fax, addr_tel, addr_mobile, addr_flex_20 from ot_po_head, om_address, " _
            + "om_supplier_address where ph_ref_no = ' " & TextBox1.Text & " ' and ph_addr_code = sa_addr_code " _
            + "and sa_supp_code = addr_code ",
            .CommandType = CommandType.Text
            }
            Dim da As New OracleDataAdapter(cmd)
            Dim cb As New OracleCommandBuilder(da)
            Dim ds As New DataSet
            da.Fill(ds)

            TextBox2.Text = ds.Tables(0).Rows(0)("ph_no").ToString
            Label4.Text = ds.Tables(0).Rows(0)("ph_txn_code").ToString
            Label3.Text = ds.Tables(0).Rows(0)("ph_ref_txn_code").ToString
            TextBox7.Text = ds.Tables(0).Rows(0)("addr_name").ToString
            TextBox19.Text = ds.Tables(0).Rows(0)("addr_code").ToString
            TextBox8.Text = ds.Tables(0).Rows(0)("addr_line_1").ToString
            TextBox10.Text = ds.Tables(0).Rows(0)("addr_line_3").ToString
            TextBox11.Text = ds.Tables(0).Rows(0)("addr_line_2").ToString
            TextBox9.Text = ds.Tables(0).Rows(0)("addr_country_code").ToString
            TextBox11.Text = ds.Tables(0).Rows(0)("addr_flex_20").ToString
            TextBox3.Text = ds.Tables(0).Rows(0)("addr_contact").ToString
            TextBox4.Text = ds.Tables(0).Rows(0)("addr_fax").ToString
            TextBox5.Text = ds.Tables(0).Rows(0)("addr_mobile").ToString
            TextBox6.Text = ds.Tables(0).Rows(0)("addr_email").ToString
            TextBox17.Text = ""
            TextBox18.Text = ""
            TextBox14.Text = ""
        Catch ex As Exception
            MsgBox("Can't find given number on table." & vbCrLf & ex.Message)
        End Try

        Try
            Dim cmd1 As New OracleCommand With {
            .Connection = connection,
            .CommandText = "select  pi_item_code, pi_item_desc,pi_uom_code, pi_qty," _
            + "ph_exge_rate*pi_qty*pi_fc_val from ot_po_head, ot_po_item " _
            + " where ph_sys_id = pi_ph_sys_id And ph_no = ' " & TextBox2.Text & " ' ",
            .CommandType = CommandType.Text
            }

            Dim da1 As New OracleDataAdapter(cmd1)
            Dim cb1 As New OracleCommandBuilder(da1)
            Dim ds1 As New DataSet
            da1.Fill(ds1)

            DataGridView1.AutoGenerateColumns = True
            DataGridView1.DataSource = ds1.Tables(0)
            DataGridView1.Refresh()
            Call FillDataGrid(connection)
            Call FillListView(connection)
            '            connection.Dispose()
        Catch ex As Exception
            MsgBox("Can't find given number on table." & vbCrLf & ex.Message)
        End Try
    End Sub

    Function FillListView(ByVal con2 As OracleConnection) As OracleConnection
        'Dim str As String
        Dim cmd2 As New OracleCommand With {
        .Connection = con2,
        .CommandText = "select co_no, ph_txn_code, ph_no, supp_name from call_of_order order by co_no desc",
        .CommandType = CommandType.Text
        }

        Try
            rdr = cmd2.ExecuteReader()
            ListView1.Columns.Add("CO No", 50, HorizontalAlignment.Left)
            ListView1.Columns.Add("PO TXN", 50, HorizontalAlignment.Left)
            ListView1.Columns.Add("PO No", 50, HorizontalAlignment.Left)
            ListView1.Columns.Add("Supplier Name", 50, HorizontalAlignment.Left)

            While rdr.Read
                'str = rdr.GetValue(0) & " | " & rdr.GetValue(1) & "-" & rdr.GetValue(2) & "|" & rdr.GetValue(3)
                ListView1.Items.Add(rdr.GetValue(0))

            End While
        Catch ex As Exception
            MessageBox.Show(ex.ToString())
        Finally
            rdr.Close()
            connection.Close()
        End Try

        Return con2
    End Function

    Function FillDataGrid(ByVal con1 As OracleConnection) As OracleConnection
        Dim cmd1 As New OracleCommand With {
        .Connection = con1,
        .CommandText = "select  pi_item_code, pi_item_desc,pi_uom_code, pi_qty," _
        + "ph_exge_rate*pi_qty*pi_fc_val from ot_po_head, ot_po_item " _
        + " where ph_sys_id = pi_ph_sys_id And ph_no = ' " & TextBox2.Text & " ' ",
        .CommandType = CommandType.Text
           }
        Dim da1 As New OracleDataAdapter(cmd1)
        Dim cb1 As New OracleCommandBuilder(da1)
        Dim ds1 As New DataSet
        da1.Fill(ds1)

        DataGridView1.AutoGenerateColumns = True
        DataGridView1.DataSource = ds1.Tables(0)
        DataGridView1.Refresh()
        Return con1
    End Function
    Private Sub CallOfOrder_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Me.Location = New Point(1, 1)
        TextBox13.Text = DateTime.Now.ToString("yyyyMMddHHmmss")

        If Not (connection.State = ConnectionState.Open) Then
            connection.Open()
        End If
        Try
            Dim cmd As New OracleCommand With {
            .Connection = connection,
            .CommandText = "select MAX(CO_NO_ID) from CALL_OF_ORDER",
            .CommandType = CommandType.Text
            }

            rdr = cmd.ExecuteReader()
            If rdr.Read Then
                Label23.Text = rdr.GetValue(0) + 1
            End If
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try

    End Sub

    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click
        If Not (connection.State = ConnectionState.Open) Then
            connection.Open()
        End If

        Try
            Dim cmd As New OracleCommand With {
        .Connection = connection,
        .CommandText = "select ph_txn_code, ph_no,ph_addr_code, ph_ref_txn_code, ph_ref_no, " _
        + "addr_name, addr_code, addr_line_1, addr_line_2, addr_line_3, addr_country_code, addr_contact, " _
        + "addr_email, addr_fax, addr_tel, addr_mobile, addr_flex_20 from ot_po_head, om_address, " _
        + "om_supplier_address where ph_no = ' " & TextBox2.Text & " ' and ph_addr_code = sa_addr_code " _
        + "and sa_supp_code = addr_code ",
        .CommandType = CommandType.Text
           }
            Dim da As New OracleDataAdapter(cmd)
            Dim cb As New OracleCommandBuilder(da)
            Dim ds As New DataSet
            da.Fill(ds)

            TextBox1.Text = ds.Tables(0).Rows(0)("ph_ref_no").ToString
            Label4.Text = ds.Tables(0).Rows(0)("ph_txn_code").ToString
            Label3.Text = ds.Tables(0).Rows(0)("ph_ref_txn_code").ToString
            TextBox7.Text = ds.Tables(0).Rows(0)("addr_name").ToString
            TextBox8.Text = ds.Tables(0).Rows(0)("addr_line_1").ToString
            TextBox10.Text = ds.Tables(0).Rows(0)("addr_line_3").ToString
            TextBox19.Text = ds.Tables(0).Rows(0)("addr_code").ToString
            TextBox11.Text = ds.Tables(0).Rows(0)("addr_line_2").ToString
            TextBox9.Text = ds.Tables(0).Rows(0)("addr_country_code").ToString
            TextBox11.Text = ds.Tables(0).Rows(0)("addr_flex_20").ToString
            TextBox3.Text = ds.Tables(0).Rows(0)("addr_contact").ToString
            TextBox4.Text = ds.Tables(0).Rows(0)("addr_fax").ToString
            TextBox5.Text = ds.Tables(0).Rows(0)("addr_mobile").ToString
            TextBox6.Text = ds.Tables(0).Rows(0)("addr_email").ToString
            TextBox17.Text = ""
            TextBox14.Text = ""
            TextBox18.Text = ""
        Catch ex As Exception
            MsgBox("Can't find given number on table." & vbCrLf & ex.Message)
        End Try

        Try
            Dim cmd1 As New OracleCommand With {
        .Connection = connection,
        .CommandText = "select  pi_item_code, pi_item_desc,pi_uom_code, pi_qty," _
        + "ph_exge_rate*pi_qty*pi_fc_val from ot_po_head, ot_po_item " _
        + " where ph_sys_id = pi_ph_sys_id And ph_no = ' " & TextBox2.Text & " ' ",
        .CommandType = CommandType.Text
           }
            Dim da1 As New OracleDataAdapter(cmd1)
            Dim cb1 As New OracleCommandBuilder(da1)
            Dim ds1 As New DataSet
            da1.Fill(ds1)

            DataGridView1.AutoGenerateColumns = True
            DataGridView1.DataSource = ds1.Tables(0)
            DataGridView1.Refresh()
            Call FillDataGrid(connection)
            '            connection.Dispose()
        Catch ex As Exception
            MsgBox("Can't find given number on table." & vbCrLf & ex.Message)
        End Try
    End Sub

    Private Sub Timer1_Tick(sender As Object, e As EventArgs) Handles Timer1.Tick
        TextBox13.Text = DateTime.Now.ToString("yyyyMMddHHmmss")
    End Sub

    Private Sub DataGridView1_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridView1.CellClick
        Dim CellValue As String = DataGridView1.Rows(e.RowIndex).Cells(0).Value.ToString
        If Not (String.IsNullOrEmpty(CellValue)) Then
            If Not (connection.State = ConnectionState.Open) Then
                connection.Open()
            End If
            Try
                Dim cmd As New OracleCommand With {
                .Connection = connection,
                .CommandText = "select PI_QTY, PI_GI_QTY_BU, IU_MAX_LOOSE_1 from ot_po_head, ot_po_item, OM_ITEM_UOM where ph_sys_id = pi_ph_sys_id and PI_ITEM_CODE = IU_ITEM_CODE AND PI_UOM_CODE = IU_UOM_CODE AND " _
                & "ph_txn_code = '" & Label4.Text & "' AND ph_no = '" & TextBox2.Text & "' AND PI_ITEM_CODE = '" & DataGridView1.Rows(e.RowIndex).Cells(0).Value & "' ",
                .CommandType = CommandType.Text
                }
                Dim da As New OracleDataAdapter(cmd)
                Dim cb As New OracleCommandBuilder(da)
                Dim ds As New DataSet
                da.Fill(ds)
                TextBox14.Text = ds.Tables(0).Rows(0)("PI_QTY").ToString - ds.Tables(0).Rows(0)("PI_GI_QTY_BU").ToString / (1 + ds.Tables(0).Rows(0)("IU_MAX_LOOSE_1").ToString)
            Catch ex As Exception
                MsgBox("Can't find given number on table." & vbCrLf & ex.Message)
            End Try
            TextBox17.Text = DataGridView1.Rows(e.RowIndex).Cells(1).Value
            TextBox18.Text = DataGridView1.Rows(e.RowIndex).Cells(2).Value
        End If
    End Sub

    Private Sub CallOfOrder_Closing(sender As Object, e As CancelEventArgs) Handles Me.Closing
        connection.Dispose()
    End Sub

    Private Sub Button3_Click(sender As Object, e As EventArgs) Handles Button3.Click
        If Not (connection.State = ConnectionState.Open) Then
            connection.Open()
        End If
        Try
            Dim cmd As New OracleCommand With {
                .Connection = connection,
                .CommandText = "insert into CALL_OF_ORDER VALUES('" & TextBox13.Text & "','LPO','" & TextBox2.Text & "', to_date('" & DateValue(Now) & "','DD-MM-YYYY'), '" & TextBox19.Text & "','" & TextBox7.Text & "','" & TextBox8.Text & "','" & TextBox12.Text & "','" & TextBox10.Text & "','" & TextBox3.Text & "','" & TextBox4.Text & "','" & TextBox5.Text & "','" & TextBox17.Text & "','1','1','" & TextBox18.Text & "','0','0','" & TextBox16.Text & "','" & TextBox15.Text & "',to_date('" & DateTimePicker1.Value.Date & "','DD-MM-YYYY'),'" & Label23.Text & "' ) ",
                .CommandType = CommandType.Text
                }
            cmd.ExecuteNonQuery()
            MsgBox("Your record is saved.")

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try

    End Sub

    Private Sub Button4_Click(sender As Object, e As EventArgs) Handles Button4.Click
        CallOfOrderPrint.Show()
        CallOfOrderPrint.BringToFront()
    End Sub
End Class
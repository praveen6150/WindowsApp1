Imports Oracle.ManagedDataAccess.Client
Public Class Details_Window
    Public rdr As OracleDataReader
    Private Sub Details_Window_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Me.Location = New Point(Screen.PrimaryScreen.Bounds.Width / 2, Screen.PrimaryScreen.Bounds.Height / 3)
        If Not (Form1.connection.State = ConnectionState.Open) Then
            Form1.connection.Open()
        End If
    End Sub

    Function Dispatch_Qty(ByVal fmdt As Date, ByVal todt As Date, ByVal Pl_Code As String, ByVal Fg As Integer)

        Dim cmd2 As New OracleCommand With {
                .Connection = Form1.connection,
                .CommandText = "SELECT ITEM_CODE,ITEM_NAME,ITEM_UOM_CODE as UOM, NVL(SUM (invi_qty * iu_item_net_wt),0) as Qty_Wt " _
                                + " FROM ot_invoice_head, ot_invoice_item, om_item_uom, im_vs_static_value, om_plant, om_item  WHERE ot_invoice_head.invh_sys_id = ot_invoice_item.invi_invh_sys_id  " _
                                + " AND ot_invoice_item.invi_item_code = om_item_uom.iu_item_code AND ot_invoice_item.invi_uom_code = om_item_uom.iu_uom_code  " _
                                + " And om_item_uom.iu_item_code = om_item.item_code And om_item_uom.iu_uom_code = om_item.item_uom_code And om_item.item_ig_code = im_vs_static_value.vssv_code And  " _
                                + " im_vs_static_value.vssv_vs_code = 'ITEM_GROUP'  AND im_vs_static_value.vssv_field_01 = om_plant.plant_code AND  " _
                                + " ot_invoice_head.invh_dt >= TO_DATE ('" & fmdt & "', 'DD-MM-YYYY') AND ot_invoice_head.invh_dt <= TO_DATE ('" & todt & "', 'DD-MM-YYYY') AND plant_code = TRIM('" & Pl_Code & "') " _
                                + " And ot_invoice_head.invh_txn_code in ('DEL','DELAD') GROUP BY ITEM_Code, item_name, item_uom_code ORDER BY Qty_Wt desc ",
                .CommandType = CommandType.Text
                }
        Dim da As New OracleDataAdapter(cmd2)
        Dim cb As New OracleCommandBuilder(da)
        Dim ds As New DataSet
        da.Fill(ds)
        DataGridView1.AutoGenerateColumns = True
        DataGridView1.DataSource = ds.Tables(0)
        DataGridView1.Columns(1).Width = 300
        DataGridView1.Update()
        DataGridView1.Refresh()
        Return 0
    End Function

    Function Prod_Qty(ByVal fmdt As Date, ByVal todt As Date, ByVal Pl_Code As String, ByVal Fg As Integer)
        Dim cmd2 As New OracleCommand With {
                .Connection = Form1.connection,
                .CommandText = "Select PSH_DT, PSH_TXN_CODE ||' - '|| PSH_NO AS TXN_NO, ITEM_CODE, ITEM_NAME, " _
                                + " ITEM_UOM_CODE, NVL(SUM(PSWD_QTY_BU/IU_MAX_LOOSE_1*IU_ITEM_NET_WT),0) As TOTALQTY  " _
                                + " FROM OT_PS_HEAD, OT_PS_WO_DETAIL, OM_ITEM_UOM, OM_ITEM   " _
                                + " WHERE OT_PS_HEAD.PSH_SYS_ID = OT_PS_WO_DETAIL.PSWD_PSH_SYS_ID And   " _
                                + " PSWD_ITEM_CODE = IU_ITEM_CODE And   " _
                                + " PSWD_UOM_CODE =IU_UOM_CODE And " _
                                + " IU_ITEM_CODE = ITEM_CODE AND " _
                                + " IU_UOM_CODE = ITEM_UOM_CODE And " _
                                + " OT_PS_HEAD.PSH_DT >= TO_DATE('" & fmdt & "','DD-MM-YYYY') AND   " _
                                + " OT_PS_HEAD.PSH_DT <= TO_DATE('" & todt & "','DD-MM-YYYY')  AND " _
                                + " PSH_PLANT_CODE = '" & Pl_Code & "' " _
                                + " GROUP BY PSH_DT, PSH_TXN_CODE, PSH_NO, ITEM_CODE, ITEM_NAME, ITEM_UOM_CODE    " _
                                + " ORDER BY PSH_DT DESC ",
                .CommandType = CommandType.Text
                }

        Dim da As New OracleDataAdapter(cmd2)
        Dim cb As New OracleCommandBuilder(da)
        Dim ds As New DataSet
        da.Fill(ds)
        DataGridView1.AutoGenerateColumns = True
        DataGridView1.DataSource = ds.Tables(0)
        DataGridView1.AutoResizeColumns(DataGridViewAutoSizeColumnsMode.AllCells)
        DataGridView1.Update()
        DataGridView1.Refresh()
        Return 0
    End Function

    Function Find_Width() As Integer
        Dim i, width_value As Integer
        For i = 0 To DataGridView1.Columns.Count - 1
            width_value += DataGridView1.Columns(i).Width
        Next
        Return width_value
    End Function

    Private Sub DataGridView1_ColumnWidthChanged(sender As Object, e As DataGridViewColumnEventArgs) Handles DataGridView1.ColumnWidthChanged
        Me.Width = Find_Width() + 75
    End Sub
End Class
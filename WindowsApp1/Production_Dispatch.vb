Imports Oracle.ManagedDataAccess.Client

Public Class Production_Dispatch
    Public rdr As OracleDataReader
    Public i, J, wL, cL, n, Add_Flag As Integer
    Public fromdate, todate As Date
    Dim InitTime As DateTime

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        InitTime = DateTime.Now
        Cursor = Cursors.WaitCursor
        Prod_Qty(DateTimePicker1.Value.Date, DateTimePicker1.Value.Date, 1)
        Prod_Qty(Fetch_Date(DateTimePicker1.Value.Date).GetValue(0), DateTimePicker1.Value.Date, 2)
        Dispatch_Qty(DateTimePicker1.Value.Date, DateTimePicker1.Value.Date, 1)
        Dispatch_Qty(Fetch_Date(DateTimePicker1.Value.Date).GetValue(0), DateTimePicker1.Value.Date, 2)
        DataGridView1.Update()
        DataGridView1.Refresh()
        Form1.ToolStripStatusLabel1.Text = "Calculations finished successfully in " + (DateTime.Now - InitTime).TotalSeconds.ToString + " Seconds."
        For i = 0 To 13
            For J = 0 To 3
                If DataGridView1.Rows(i).Cells(J + 6).Value.ToString = "" Then
                    'DataGridView1.Rows(i).Cells(J).Frozen = True
                End If
            Next
        Next
        Cursor = Cursors.Default
    End Sub

    Function Prod_Qty(ByVal fmdt As Date, ByVal todt As Date, ByVal Fg As Integer)
        Dim cmd2 As New OracleCommand With {
                .Connection = Form1.connection,
                .CommandText = "Select PSH_PLANT_CODE, NVL(SUM(PSWD_QTY_BU/IU_MAX_LOOSE_1*IU_ITEM_NET_WT),0) As TOTALQTY " _
                                + " FROM OT_PS_HEAD, OT_PS_WO_DETAIL, OM_ITEM_UOM  " _
                                + " WHERE OT_PS_HEAD.PSH_SYS_ID = OT_PS_WO_DETAIL.PSWD_PSH_SYS_ID And  " _
                                + " PSWD_ITEM_CODE = IU_ITEM_CODE And  " _
                                + " PSWD_UOM_CODE =IU_UOM_CODE And  " _
                                + " OT_PS_HEAD.PSH_DT >= TO_DATE('" & fmdt & "','DD-MM-YYYY') AND  " _
                                + " OT_PS_HEAD.PSH_DT <= TO_DATE('" & todt & "','DD-MM-YYYY')  " _
                                + " GROUP BY PSH_PLANT_CODE  " _
                                + " ORDER BY PSH_PLANT_CODE ASC ",
                .CommandType = CommandType.Text
                }
        rdr = cmd2.ExecuteReader()

        If rdr.HasRows Then
            While rdr.Read
                If Fg = 1 Then
                    DataGridView1.Rows(rdr.GetValue(0).ToString - 1).Cells("Daily Production").Value = Format(rdr.GetValue(1), "###,##0.000")
                End If
                If Fg = 2 Then
                    DataGridView1.Rows(rdr.GetValue(0).ToString - 1).Cells("Cummulative Production").Value = Format(rdr.GetValue(1), "###,##0.000")
                End If
            End While
        End If
        Return 0
    End Function

    Function Dispatch_Qty(ByVal fmdt As Date, ByVal todt As Date, ByVal Fg As Integer)
        Dim cmd5 As New OracleCommand With {
                            .Connection = Form1.connection,
                            .CommandText = "SELECT PLANT_CODE, NVL(SUM(INVI_QTY_BU/IU_MAX_LOOSE_1 * IU_ITEM_NET_WT),0) " _
                                            + " FROM OT_INVOICE_HEAD, OT_INVOICE_ITEM, OM_ITEM_UOM, IM_VS_STATIC_VALUE, OM_PLANT, OM_ITEM  WHERE OT_INVOICE_HEAD.INVH_SYS_ID = OT_INVOICE_ITEM.INVI_INVH_SYS_ID   " _
                                            + " AND OT_INVOICE_ITEM.INVI_ITEM_CODE = OM_ITEM_UOM.IU_ITEM_CODE AND OT_INVOICE_ITEM.INVI_UOM_CODE = OM_ITEM_UOM.IU_UOM_CODE   " _
                                            + " And OM_ITEM_UOM.IU_ITEM_CODE = OM_ITEM.ITEM_CODE And OM_ITEM_UOM.IU_UOM_CODE = OM_ITEM.ITEM_UOM_CODE And OM_ITEM.ITEM_IG_CODE = IM_VS_STATIC_VALUE.VSSV_CODE And   " _
                                            + " IM_VS_STATIC_VALUE.VSSV_VS_CODE = 'ITEM_GROUP'  AND IM_VS_STATIC_VALUE.VSSV_FIELD_01 = OM_PLANT.PLANT_CODE AND   " _
                                            + " INVH_DT >= TO_DATE('" & fmdt & "','DD-MM-YYYY') AND  " _
                                            + " INVH_DT <= TO_DATE('" & todt & "','DD-MM-YYYY') AND  " _
                                            + " OT_INVOICE_HEAD.INVH_TXN_CODE IN ('DEL','DELAD')  " _
                                            + " GROUP BY PLANT_CODE  " _
                                            + " ORDER BY PLANT_CODE ASC",
                            .CommandType = CommandType.Text
                            }
        rdr = cmd5.ExecuteReader()
            If rdr.HasRows Then
                While rdr.Read
                    If Fg = 1 Then
                    DataGridView1.Rows(rdr.GetValue(0).ToString - 1).Cells("Daily Dispatch").Value = Format(rdr.GetValue(1), "###,##0.000")
                End If
                    If Fg = 2 Then
                    DataGridView1.Rows(rdr.GetValue(0).ToString - 1).Cells("Cummulative Dispatch").Value = Format(rdr.GetValue(1), "###,##0.000")
                End If
                End While
            End If
            Return 0
    End Function

    Private Sub Production_Dispatch_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Me.Location = New Point(1, 1)
        If Not (Form1.connection.State = ConnectionState.Open) Then
            Form1.connection.Open()
        End If
        Try
            Dim cmd As New OracleCommand With {
            .Connection = Form1.connection,
            .CommandText = "SELECT PLANT_CODE, PLANT_NAME, NVL('',null) AS Daily_Production, NVL('',null) AS Cummulative_Production,  " _
            + " NVL('',null) AS Daily_Dispatch, NVL('',null) AS Cummulative_Dispatch, NVL('',null) AS Total " _
            + " FROM OM_PLANT WHERE PLANT_FRZ_FLAG_NUM = 2 ORDER BY PLANT_CODE ASC",
            .CommandType = CommandType.Text
            }
            Dim da As New OracleDataAdapter(cmd)
            Dim cb As New OracleCommandBuilder(da)
            Dim ds As New DataSet
            da.Fill(ds)
            DataGridView1.AutoGenerateColumns = True
            DataGridView1.DataSource = ds.Tables(0)

            DataGridView1.Columns(0).Name = "Plant Code"
            DataGridView1.Columns(1).Name = "Plant Name"

            DataGridView1.Columns(2).Name = "Daily Production"
            Dim Daily_Production As New DataGridViewButtonColumn With {
                .HeaderText = "?",
                .Name = "DP",
                .Width = 20,
                .UseColumnTextForButtonValue = False
            }
            DataGridView1.Columns.Insert(3, Daily_Production)

            DataGridView1.Columns(4).Name = "Cummulative Production"
            Dim Cumm_Production As New DataGridViewButtonColumn With {
                .HeaderText = "?",
                .Name = "CP",
                .Width = 20,
                .UseColumnTextForButtonValue = False
            }
            DataGridView1.Columns.Insert(5, Cumm_Production)

            DataGridView1.Columns(6).Name = "Daily Dispatch"
            Dim Daily_Dispatch As New DataGridViewButtonColumn With {
                .HeaderText = "?",
                .Name = "DD",
                .Width = 20,
                .UseColumnTextForButtonValue = False
            }
            DataGridView1.Columns.Insert(7, Daily_Dispatch)

            DataGridView1.Columns(8).Name = "Cummulative Dispatch"
            Dim Cumm_Dispatch As New DataGridViewButtonColumn With {
                .HeaderText = "?",
                .Name = "CD",
                .Width = 20,
                .UseColumnTextForButtonValue = False
            }
            DataGridView1.Columns.Insert(9, Cumm_Dispatch)
            DataGridView1.Columns(9).Name = "Total"
            DataGridView1.Columns(0).Width = 88
            DataGridView1.Columns(1).Width = 180
            DataGridView1.Columns(2).Width = 120
            DataGridView1.Columns(4).Width = 120
            DataGridView1.Refresh()
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub

    Function Fetch_Date(ByVal Fch_Dt As Date) As Date()
        Dim dts(1) As Date
        Dim cmd2 As New OracleCommand With {
                .Connection = Form1.connection,
                .CommandText = "SELECT APER_FRM_DT, APER_TO_DT FROM FM_ACNT_PERIOD " _
                + " WHERE APER_CAL_YEAR = EXTRACT(YEAR FROM TO_DATE('" & Fch_Dt & "', 'DD-MM-YYYY')) " _
                + " AND APER_CAL_MONTH = EXTRACT(MONTH FROM TO_DATE('" & Fch_Dt & "', 'DD-MM-YYYY')) ",
                .CommandType = CommandType.Text
                }
        rdr = cmd2.ExecuteReader()
        If rdr.HasRows Then
            While rdr.Read
                dts(0) = rdr.GetValue(0)
                dts(1) = rdr.GetValue(1)
            End While
        End If
        Return dts
    End Function

    Private Sub DataGridView1_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridView1.CellClick
        Details_Window.Show()
        Details_Window.BringToFront()
        If e.ColumnIndex = 0 Then
            Details_Window.Prod_Qty(DateTimePicker1.Value.Date, DateTimePicker1.Value.Date, DataGridView1.Rows(e.RowIndex).Cells(4).Value.ToString, 1)
        ElseIf e.ColumnIndex = 1 Then
            Details_Window.Prod_Qty(Fetch_Date(DateTimePicker1.Value.Date).GetValue(0), DateTimePicker1.Value.Date, DataGridView1.Rows(e.RowIndex).Cells(4).Value.ToString, 2)
        ElseIf e.ColumnIndex = 2 Then
            Details_Window.Dispatch_Qty(DateTimePicker1.Value.Date, DateTimePicker1.Value.Date, DataGridView1.Rows(e.RowIndex).Cells(4).Value.ToString, 1)
        ElseIf e.ColumnIndex = 3 Then
            Details_Window.Dispatch_Qty(Fetch_Date(DateTimePicker1.Value.Date).GetValue(0), DateTimePicker1.Value.Date, DataGridView1.Rows(e.RowIndex).Cells(4).Value.ToString, 2)
        End If
    End Sub

    Private Sub DataGridView1_CellPainting(sender As Object, e As DataGridViewCellPaintingEventArgs) Handles DataGridView1.CellPainting
        Dim someImage As Image = Image.FromFile("C:\scanner\Untitled1.jpg")
        Dim w, h, x, y As Integer
        If (e.ColumnIndex <= 3 And e.ColumnIndex >= 0 And e.RowIndex >= 0 And e.RowIndex <= 13) Then
            e.Paint(e.CellBounds, DataGridViewPaintParts.All)
            w = someImage.Width
            h = someImage.Height
            x = e.CellBounds.Left + (e.CellBounds.Width - w) / 2
            y = e.CellBounds.Top + (e.CellBounds.Height - h) / 2
            e.Graphics.DrawImage(someImage, New Rectangle(x, y, w, h))
            e.Handled = True
        End If
    End Sub
End Class
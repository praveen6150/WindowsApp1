Imports Oracle.ManagedDataAccess.Client
Imports Excel = Microsoft.Office.Interop.Excel

Public Class ELRM
    Public rdr As OracleDataReader
    Public i, J, wL, cL, n, Add_Flag As Integer
    Dim InitTime As DateTime
    Dim FormLoading As Boolean = True
    Dim Flag1 As Boolean = False

    Private Sub ELRM_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Me.Location = New Point(1, 1)
        For i = 0 To 11
            wL = 2022 + i
            cL = 1 + i
            ComboBox1.Items.Add(wL)
            ComboBox3.Items.Add(wL)
            ComboBox2.Items.Add(cL)
        Next
        ComboBox1.Text = Year(Now)
        ComboBox3.Text = Year(Now)
        ComboBox2.Text = Month(Now)

        If Not (Form1.connection.State = ConnectionState.Open) Then
            Form1.connection.Open()
        End If

        Try
            Dim cmd As New OracleCommand With {
            .Connection = Form1.connection,
            .CommandText = "SELECT EL_ITEM_CODE ECOLAB_ITEM_CODE, EL_ITEM_NAME ECOLAB_ITEM_DESC, " _
                            + " OEF_ITEM_CODE ITEM_CODE, OEF_ITEM__DESC Item_Description, OEF_UOM_CODE UOM, '' AS QTY " _
                            + " From OM_ECOLAB_FG",
            .CommandType = CommandType.Text
            }

            Dim da As New OracleDataAdapter(cmd)
            Dim cb As New OracleCommandBuilder(da)
            Dim ds As New DataSet
            da.Fill(ds)
            DataGridView1.AutoGenerateColumns = True
            DataGridView1.DataSource = ds.Tables(0)
            Dim chk As New DataGridViewCheckBoxColumn()
            DataGridView1.Columns.Add(chk)
            chk.HeaderText = "Check_Data"
            chk.Name = "chk"
            DataGridView1.Columns.Add("PendQty", "Pending_SO_Qty")
            DataGridView1.Columns(0).Width = 65
            DataGridView1.Columns(1).Width = 250
            DataGridView1.Columns(2).Width = 2
            DataGridView1.Columns(3).Width = 2
            DataGridView1.Columns(4).Width = 35
            DataGridView1.Columns(5).Width = 50
            DataGridView1.Columns(6).Width = 70
            DataGridView1.Columns(7).Width = 95
            DateTimePicker1.Value = DateTime.Now.AddDays(-180)
            DataGridView1.Refresh()
        Catch ex As Exception
            MsgBox("Can't find given number on table." & vbCrLf & ex.Message)
        End Try

        Try
            DataGridView2.ColumnCount = 5
            DataGridView2.Columns(0).Name = "ITEM_CODE"
            DataGridView2.Columns(1).Name = "ITEM_DESCRIPTION"
            DataGridView2.Columns(2).Name = "UOM"
            DataGridView2.Columns(3).Name = "QTY"
            DataGridView2.Columns(4).Name = "Current_Stock"
            DataGridView2.Columns(0).Width = 88
            DataGridView2.Columns(1).Width = 320
            DataGridView2.Columns(2).Width = 50
            DataGridView2.Columns(3).Width = 60
            Form1.ToolStripProgressBar1.Maximum = 100

            DataGridView1.Columns(7).DefaultCellStyle.Format = "N3"
            DataGridView1.Columns(5).DefaultCellStyle.Format = "N3"
            DataGridView1.Columns(7).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
            DataGridView1.Columns(5).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight

        Catch ex As Exception
            MsgBox("Error while adding Header Details." & vbCrLf & ex.Message)
        End Try
        Add_Flag = 0
        FormLoading = False
    End Sub
    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        Cursor = Cursors.WaitCursor
        Form1.ToolStripProgressBar1.Value = 0
        InitTime = DateTime.Now
        Dim k, j, i As Integer
        Dim hldv As String
        Call ClearDataGrid2()
        wL = 0
        For j = 0 To DataGridView1.Rows.Count - 2
            Dim isSelected As Boolean = Convert.ToBoolean(DataGridView1.Rows(j).Cells("chk").Value)
            If isSelected Then
                DataGridView1.Rows(j).Cells("ECOLAB_ITEM_CODE").Style.BackColor = Color.Yellow
                DataGridView1.Rows(j).Cells("ECOLAB_ITEM_DESC").Style.BackColor = Color.Yellow
                DataGridView1.Rows(j).Cells("ITEM_CODE").Style.BackColor = Color.Yellow
                DataGridView1.Rows(j).Cells("ITEM_DESCRIPTION").Style.BackColor = Color.Yellow
                DataGridView1.Rows(j).Cells("UOM").Style.BackColor = Color.Yellow
                DataGridView1.Rows(j).Cells("QTY").Style.BackColor = Color.Yellow
                hldv = DataGridView1.Rows(j).Cells("ITEM_CODE").Value.ToString()
                Form1.ToolStripStatusLabel1.Text = "Reading FG item " + hldv + " from DataGridView1's Column1 and passing it To Oracle Database..."
                Form1.StatusStrip1.Update()

                Try
                    If DataGridView1.Rows(j).Cells("QTY").Value.ToString Is DBNull.Value Or DataGridView1.Rows(j).Cells("QTY").Value.ToString = "" Then
                        k = 0
                    Else
                        k = (DataGridView1.Rows(j).Cells("QTY").Value)
                    End If
                Catch ex As Exception
                    MsgBox(ex.Message)
                End Try

                If Not (Form1.connection.State = ConnectionState.Open) Then
                    Form1.connection.Open()
                End If

                Try
                    '---Find Pending Quantity to be delivered with respect to Sales Order Qty made----'
                    Dim cmd4 As New OracleCommand With {
                            .Connection = Form1.connection,
                            .CommandText = "Select SUM((PENDQTY)/(IU_MAX_LOOSE_1)) FROM OM_ITEM_UOM, PEND_SO " _
                                            + " WHERE SOI_ITEM_CODE = IU_ITEM_CODE And SOI_ITEM_CODE = '" & hldv & "' " _
                                            + " AND SOI_UOM_CODE =IU_UOM_CODE  AND SOH_DT >= to_date('" & DateTimePicker1.Value.Date & "', 'DD-MM-YYYY') " _
                                            + " AND SOH_DT <= to_date('" & DateTimePicker2.Value.Date & "', 'DD-MM-YYYY') " _
                                            + " GROUP BY SOI_ITEM_CODE ",
                            .CommandType = CommandType.Text
                            }
                    rdr = cmd4.ExecuteReader()

                    If rdr.Read = Nothing Then
                        DataGridView1.Rows(j).Cells("PendQty").Value = 0
                    Else
                        DataGridView1.Rows(j).Cells("PendQty").Value = rdr.GetValue(0).ToString
                    End If

                    '---- To populate all RM ingredients on datagridview2 based on user selection.
                    'Dim cmd As New OracleCommand With {
                    '        .Connection = Form1.connection,
                    '        .CommandText = "SELECT BI_ITEM_CODE, ITEM_NAME, BI_UOM_CODE, BI_QTY + BI_QTY_LS/IU_MAX_LOOSE_1" _
                    '                        + " From OV_BOM, OV_BOM_ITEM_DETAIL, OM_ITEM_UOM, OM_ITEM " _
                    '                        + " WHERE BI_BOM_CODE IN (SELECT * FROM (SELECT bom_code FROM ov_bom WHERE bom_item_code = '" & hldv & "'  " _
                    '                        + " AND bom_frz_flag_num = 2 AND bom_active = 1 ORDER BY BOM_EFF_FROM DESC)WHERE ROWNUM =1) AND   " _
                    '                        + " BI_UOM_CODE = IU_UOM_CODE AND IU_ITEM_CODE = OM_ITEM.ITEM_CODE AND  " _
                    '                        + " BI_ITEM_CODE = IU_ITEM_CODE AND   " _
                    '                        + " BI_BOM_VERSION_NO = BOM_VERSION_NO AND   " _
                    '                        + " BOM_CODE = BI_BOM_CODE AND BOM_ACTIVE = 1 ORDER BY BI_ITEM_CODE ASC  ",
                    '        .CommandType = CommandType.Text
                    '        }
                    'rdr = cmd.ExecuteReader()

                    Dim query As String = "SELECT BI_ITEM_CODE, ITEM_NAME, BI_UOM_CODE, BI_QTY + BI_QTY_LS/IU_MAX_LOOSE_1" _
                                            + " From OV_BOM, OV_BOM_ITEM_DETAIL, OM_ITEM_UOM, OM_ITEM " _
                                            + " WHERE BI_BOM_CODE IN (SELECT * FROM (SELECT bom_code FROM ov_bom WHERE bom_item_code = :hldv  " _
                                            + " AND bom_frz_flag_num = 2 AND bom_active = 1 ORDER BY BOM_EFF_FROM DESC)WHERE ROWNUM =1) AND   " _
                                            + " BI_UOM_CODE = IU_UOM_CODE AND IU_ITEM_CODE = OM_ITEM.ITEM_CODE AND  " _
                                            + " BI_ITEM_CODE = IU_ITEM_CODE AND   " _
                                            + " BI_BOM_VERSION_NO = BOM_VERSION_NO AND   " _
                                            + " BOM_CODE = BI_BOM_CODE AND BOM_ACTIVE = 1 ORDER BY BI_ITEM_CODE ASC  "

                    Dim cmd As New OracleCommand With {
                        .Connection = Form1.connection,
                        .CommandText = query,
                        .CommandType = CommandType.Text
                    }
                    cmd.Parameters.Add(New OracleParameter("hldv", hldv))
                    rdr = cmd.ExecuteReader()

                    '---- To populate all RM ingredients on datagridview2 based on user selection.
                    'If rdr.HasRows Then
                    '    While rdr.Read
                    '        DataGridView2.Rows.Add(rdr.GetValue(0).ToString, rdr.GetValue(1).ToString, rdr.GetValue(2).ToString, k * (rdr.GetValue(3).ToString) / 10000)
                    '        Form1.ToolStripStatusLabel1.Text = "Writing " + rdr.GetValue(0).ToString + " and updating DataGridView2. Please wait..."
                    '        DataGridView2.Update()
                    '    End While
                    'End If

                    If rdr.HasRows Then
                        Dim rows As New List(Of DataGridViewRow)()
                        While rdr.Read
                            Dim row As New DataGridViewRow()
                            row.CreateCells(DataGridView2, rdr.GetValue(0).ToString(), rdr.GetValue(1).ToString(), rdr.GetValue(2).ToString(), k * (rdr.GetValue(3).ToString) / 10000)
                            rows.Add(row)
                        End While
                        DataGridView2.Rows.AddRange(rows.ToArray())
                        Form1.ToolStripStatusLabel1.Text = "Writing " + rows.Count.ToString() + " rows and updating DataGridView2. Please wait..."
                        DataGridView2.Update()
                    End If

                    '---- population ends here.
                Catch ex As Exception
                    MsgBox(ex.Message)
                End Try
                '---- previously selected item removed? then remove yellow highlighting.
            ElseIf DataGridView1.Rows(j).Cells("ITEM_CODE").Style.BackColor = Color.Yellow Then
                DataGridView1.Rows(j).Cells("ECOLAB_ITEM_CODE").Style.BackColor = Color.White
                DataGridView1.Rows(j).Cells("ECOLAB_ITEM_DESC").Style.BackColor = Color.White
                DataGridView1.Rows(j).Cells("ITEM_CODE").Style.BackColor = Color.White
                DataGridView1.Rows(j).Cells("ITEM_DESCRIPTION").Style.BackColor = Color.White
                DataGridView1.Rows(j).Cells("UOM").Style.BackColor = Color.White
                DataGridView1.Rows(j).Cells("QTY").Style.BackColor = Color.White
            End If

            Form1.ToolStripProgressBar1.Value = (j / (DataGridView1.Rows.Count - 2)) * 100
            Form1.StatusStrip1.Update()

        Next
        '----- Below procedure is to remove duplicates.
        '------What happens if same RM is found for another FG?
        '------The below successfull logic has the answer!
        '----- Simply add that RM quantity to previous listed RM.
        '----- Now, again purge this row and move rest of rows one step up.:)
        Try
            '-----  Loop for - *** Purge duplicates*** starts here----------------------------------------------
            For j = 0 To DataGridView2.Rows.Count - 1
                For i = j To DataGridView2.Rows.Count - 1
                    If i + 1 < DataGridView2.Rows.Count - 1 Then
                        If Not DataGridView2.Rows(i + 1).Cells(0).Value = Nothing Then
                            If DataGridView2.Rows(j).Cells(0).Value.ToString = DataGridView2.Rows(i + 1).Cells(0).Value.ToString Then
                                DataGridView2(3, j).Value = DataGridView2(3, j).Value + DataGridView2(3, i + 1).Value
                                '---This function will move rest of rows up. It is MoveUP() 
                                Form1.ToolStripStatusLabel1.Text = "Pruging duplicates such as " + DataGridView2.Rows(j).Cells(0).Value.ToString + " and additing Qty to existing RM along with row removal, horizontal movement and adjustments. So please wait... "
                                Form1.ToolStripProgressBar1.Value = (j / (DataGridView2.Rows.Count - 1)) * 100
                                MoveUP(i + 1)
                                '---Extenal private call ends here
                            End If
                        End If
                    End If
                Next
                DataGridView2.Update()
                Form1.StatusStrip1.Update()
            Next
            '----- Purge Loop - ***purge duplicates*** ends here :)----------------------------------------------

        Catch ex As Exception
            MsgBox(ex.Message) '--to catch any error while purging
        End Try

        '*******************************************************************************************************************************************************************************************************
        '---Display a new Form or window and proceed to remove bulks from DATAGRIDVIEW2----
        Try
            For j = 0 To DataGridView2.Rows.Count - 2
                Dim cmd4 As New OracleCommand With {
                    .Connection = Form1.connection,
                    .CommandText = "SELECT BI_ITEM_CODE, ITEM_NAME, BI_UOM_CODE, BI_QTY + BI_QTY_LS/IU_MAX_LOOSE_1 " _
                                    + " From OV_BOM, OV_BOM_ITEM_DETAIL, OM_ITEM_UOM, OM_ITEM " _
                                    + " WHERE BI_BOM_CODE IN (SELECT * FROM (SELECT bom_code FROM ov_bom WHERE bom_item_code = '" & DataGridView2.Rows(j).Cells(0).Value & "'  " _
                                    + " AND bom_frz_flag_num = 2 AND bom_active = 1 ORDER BY BOM_EFF_FROM DESC)WHERE ROWNUM =1) AND " _
                                    + " BI_UOM_CODE = IU_UOM_CODE AND IU_ITEM_CODE = OM_ITEM.ITEM_CODE AND OM_ITEM_UOM.IU_UOM_CODE = OM_ITEM.ITEM_UOM_CODE AND " _
                                    + " BI_ITEM_CODE = IU_ITEM_CODE AND  BI_BOM_VERSION_NO = BOM_VERSION_NO AND " _
                                    + " BOM_CODE = BI_BOM_CODE AND BOM_ACTIVE = 1 ORDER BY BI_ITEM_CODE ASC  ",
                    .CommandType = CommandType.Text
                    }
                rdr = cmd4.ExecuteReader()

                '---- To populate all RM ingredients on datagridview1 of Absolute RMs based on user selection.
                AbsoluteRMs.Show()
                AbsoluteRMs.BringToFront()
                AbsoluteRMs.DataGridView1.ColumnCount = 5 'this will add extra columns if number is increased it add from right to left.
                AbsoluteRMs.DataGridView1.Columns(0).Name = "ITEM_CODE"
                AbsoluteRMs.DataGridView1.Columns(1).Name = "ITEM_DESCRIPTION"
                AbsoluteRMs.DataGridView1.Columns(2).Name = "UOM"
                AbsoluteRMs.DataGridView1.Columns(3).Name = "QTY"
                AbsoluteRMs.DataGridView1.Columns(4).Name = "Current_Stock"
                AbsoluteRMs.DataGridView1.Columns.Add(5, "Pending_PO Qty")
                AbsoluteRMs.DataGridView1.Columns.Add(6, "Additional Req. Qty")
                AbsoluteRMs.DataGridView1.Columns(0).Width = 88
                AbsoluteRMs.DataGridView1.Columns(1).Width = 320
                AbsoluteRMs.DataGridView1.Columns(2).Width = 50
                AbsoluteRMs.DataGridView1.Columns(3).Width = 88

                AbsoluteRMs.DataGridView1.Columns(3).DefaultCellStyle.Format = "N3"
                AbsoluteRMs.DataGridView1.Columns(4).DefaultCellStyle.Format = "N3"
                AbsoluteRMs.DataGridView1.Columns(5).DefaultCellStyle.Format = "N3"
                AbsoluteRMs.DataGridView1.Columns(6).DefaultCellStyle.Format = "N3"
                AbsoluteRMs.DataGridView1.Columns(4).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                AbsoluteRMs.DataGridView1.Columns(5).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                AbsoluteRMs.DataGridView1.Columns(3).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                AbsoluteRMs.DataGridView1.Columns(6).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight

                If Not rdr.HasRows Then
                    AbsoluteRMs.DataGridView1.Rows.Add(DataGridView2.Rows(j).Cells(0).Value, DataGridView2.Rows(j).Cells(1).Value, DataGridView2.Rows(j).Cells(2).Value, DataGridView2.Rows(j).Cells(3).Value) ', DataGridView2.Rows(j).Cells(4).Value)
                Else
                    While rdr.Read
                        AbsoluteRMs.DataGridView1.Rows.Add(rdr.GetValue(0).ToString, rdr.GetValue(1).ToString, rdr.GetValue(2).ToString, DataGridView2.Rows(j).Cells(3).Value * (rdr.GetValue(3).ToString) / 10000)
                        Form1.ToolStripStatusLabel1.Text = "Writing " + rdr.GetValue(0).ToString + " and updating DataGridView2. Please wait..."
                        AbsoluteRMs.DataGridView1.Update()
                    End While
                End If
                Form1.ToolStripProgressBar1.Value = (j / (DataGridView2.Rows.Count - 2)) * 100
                Form1.StatusStrip1.Update()
            Next

            '---now remove duplicates in AbsoluteRMs----
            '-----  Purging Loop - ***purge duplicates again*** starts here----------------------------------------------
            For j = 0 To AbsoluteRMs.DataGridView1.Rows.Count - 1
                For i = j To AbsoluteRMs.DataGridView1.Rows.Count - 1
                    If i + 1 < AbsoluteRMs.DataGridView1.Rows.Count - 1 Then
                        If Not AbsoluteRMs.DataGridView1.Rows(i + 1).Cells(0).Value = Nothing Then
                            If AbsoluteRMs.DataGridView1.Rows(j).Cells(0).Value.ToString = AbsoluteRMs.DataGridView1.Rows(i + 1).Cells(0).Value.ToString Then
                                AbsoluteRMs.DataGridView1(3, j).Value = AbsoluteRMs.DataGridView1(3, j).Value + AbsoluteRMs.DataGridView1(3, i + 1).Value
                                '---This function is not unnecessary written without a break to stop infinite loop instead i believe it will break the loop.
                                Form1.ToolStripStatusLabel1.Text = "Pruging Duplicates such as " + AbsoluteRMs.DataGridView1.Rows(j).Cells(0).Value.ToString + " and additing Qty to existing one with row removal, horizontal row movement and arrangements. So please wait... "
                                Form1.ToolStripProgressBar1.Value = (j / (AbsoluteRMs.DataGridView1.Rows.Count - 1)) * 100
                                AbsoluteRMs.DataGridView1.Update()
                                Form1.StatusStrip1.Update()
                                AbsoluteRMs.DataGridView1.Rows.RemoveAt(i + 1)
                                '---Extenal Private Function call ends here :)
                            End If
                        End If
                    End If
                Next
            Next
            '----- Purging Loop ***purge duplicates*** ends here :)----------------------------------------------
            '----- For calculating Pending Purchased Qty and Remaining Qty and displaying it in same window
            '----- during the given period again using j variable since it is free from super loop of above! 
            For j = 0 To AbsoluteRMs.DataGridView1.Rows.Count - 2
                'This Is to Find Pending_LPO Quantity.
                AbsoluteRMs.DataGridView1.Rows(j).Cells(4).Value = FindCurrStk(AbsoluteRMs.DataGridView1.Rows(j).Cells(0).Value, AbsoluteRMs.DataGridView1.Rows(j).Cells(2).Value)
                AbsoluteRMs.DataGridView1.Rows(j).Cells(5).Value = Pending_PO(AbsoluteRMs.DataGridView1.Rows(j).Cells(0).Value, AbsoluteRMs.DataGridView1.Rows(j).Cells(2).Value, DateTimePicker1.Value.Date, DateTimePicker2.Value.Date)
                AbsoluteRMs.DataGridView1.Rows(j).Cells(6).Value = (AbsoluteRMs.DataGridView1.Rows(j).Cells(3).Value - (AbsoluteRMs.DataGridView1.Rows(j).Cells(4).Value + AbsoluteRMs.DataGridView1.Rows(j).Cells(5).Value))
                Form1.ToolStripProgressBar1.Value = (j / (AbsoluteRMs.DataGridView1.Rows.Count - 2)) * 100
                Form1.StatusStrip1.Update()
            Next
            '----- For calculating Pending Purchased Qty and Remaining Qty ends here
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
        Form1.ToolStripStatusLabel1.Text = "Calculations finished successfully in " + (DateTime.Now - InitTime).TotalSeconds.ToString + " Seconds."
        Form1.StatusStrip1.Update()
        Cursor = Cursors.Default

    End Sub
    Private Sub Button3_Click(sender As Object, e As EventArgs) Handles Button3.Click
        EL_Forecast_Qty.ComboBox1.Text = ComboBox1.Text
        EL_Forecast_Qty.ComboBox2.Text = ComboBox2.Text
        EL_Forecast_Qty.Show()
        EL_Forecast_Qty.BringToFront()
    End Sub

    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click
        EL_Add_New_Product.Show()
        EL_Add_New_Product.BringToFront()
    End Sub
    Function MoveUP(ByRef FmRow As Integer)
        DataGridView2.Rows.RemoveAt(FmRow)
        Return 0
    End Function

    Function ClearDataGrid2()
        DataGridView2.Rows.Clear()
        Return 0
    End Function
    Function ADD_Addional_Qty(ByVal Mn As Integer, ByVal Yr As Integer) 'As OracleCommand
        Try
            Dim cmd2 As New OracleCommand With {
                .Connection = Form1.connection,
                .CommandText = "SELECT OEM_ITEM_CODE, OEM_UOM_CODE, OEM_ADD_QTY " _
                            + " FROM OM_ECOLAB_MN " _
                            + " WHERE  OEM_CAL_MONTH = '" & Mn & "' AND OEM_CAL_YEAR = '" & Yr & "'  " _
                            + " AND OEM_ADD_QTY IS NOT NULL ",
                .CommandType = CommandType.Text
                }

            rdr = cmd2.ExecuteReader()
            If rdr.HasRows Then
                While rdr.Read
                    For J = 0 To DataGridView1.Rows.Count - 2
                        If DataGridView1.Rows(J).Cells(4).Value.ToString() = rdr.GetValue(0) Then
                            DataGridView1.Rows(J).Cells("QTY").Value += rdr.GetValue(2)
                        End If
                        Add_Flag += 1
                    Next
                End While
            End If
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
        Return 0
    End Function

    Function Remove_Addional_Qty(ByVal Mn As Integer, ByVal Yr As Integer) As Integer
        Try
            Dim cmd2 As New OracleCommand With {
            .Connection = Form1.connection,
            .CommandText = "SELECT OEM_ITEM_CODE, OEM_ADD_QTY FROM OM_ECOLAB_MN WHERE OEM_CAL_MONTH = :month AND OEM_CAL_YEAR = :year AND OEM_ADD_QTY IS NOT NULL",
            .CommandType = CommandType.Text
        }
            cmd2.Parameters.Add(":month", OracleDbType.Int32).Value = Mn
            cmd2.Parameters.Add(":year", OracleDbType.Int32).Value = Yr

            Dim adapter As New OracleDataAdapter(cmd2)
            Dim table As New DataTable()
            adapter.Fill(table)

            If table.Rows.Count > 0 Then
                For Each row As DataRow In table.Rows
                    Dim matchingRows = From dgvRow As DataGridViewRow In DataGridView1.Rows.Cast(Of DataGridViewRow)()
                                       Where dgvRow.Cells(4).Value.ToString() = row("OEM_ITEM_CODE").ToString()
                                       Select dgvRow

                    For Each matchingRow As DataGridViewRow In matchingRows
                        matchingRow.Cells("QTY").Value -= row("OEM_ADD_QTY")
                    Next
                Next
            End If
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
        Return 0
    End Function

    Private Sub CheckBox1_CheckedChanged(sender As Object, e As EventArgs) Handles CheckBox1.CheckedChanged
        Try
            Dim checkBoxes As New List(Of CheckBox)({CheckBox2, CheckBox3, CheckBox4, CheckBox5, CheckBox6, CheckBox7, CheckBox8, CheckBox9, CheckBox10, CheckBox11, CheckBox12, CheckBox13})

            For Each checkBox As CheckBox In checkBoxes
                If CheckBox1.Checked Then
                    If checkBox.Checked Then
                        ADD_Addional_Qty(checkBoxes.IndexOf(checkBox) + 1, ComboBox1.Text)
                    End If
                Else
                    If checkBox.Checked Then
                        Remove_Addional_Qty(checkBoxes.IndexOf(checkBox) + 1, ComboBox1.Text)
                    End If
                End If
            Next
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub


    Private Sub Button4_Click(sender As Object, e As EventArgs) Handles Button4.Click
        Dim appXL As Excel.Application
        Dim wbXl As Excel.Workbook
        Dim shXL As Excel.Worksheet

        Try
            ' Start Excel and get Application object.
            appXL = CreateObject("Excel.Application")
            appXL.Visible = True

            ' Add a new workbook.
            wbXl = appXL.Workbooks.Add
            shXL = wbXl.ActiveSheet

            ' Add table headers going cell by cell.
            shXL.Cells(4, 1).Value = "SKU Code"
            shXL.Cells(4, 2).Value = "SKU Description"
            shXL.Cells(4, 3).Value = "UOM"
            shXL.Cells(4, 4).Value = "Unit Weight"
            Dim mn() As String = {"January", "February", "March", "April", "May", "June", "July",
                                  "August", "September", "October", "November", "December"}
            shXL.Cells(3, 6).value = "Ecolab's forecast"
            shXL.Cells(3, 18).value = "Falcon's Supply"

            J = 0
            For i = 0 To 23
                shXL.Cells(4, 5 + i).Value = mn(i Mod 12) & "-" & ComboBox3.Text
            Next

            'populate items in excel sheet
            For i = 0 To DataGridView1.Rows.Count - 2
                shXL.Cells(i + 5, 1).value = DataGridView1.Rows(i).Cells("ECOLAB_ITEM_CODE").Value
                shXL.Cells(i + 5, 2).value = DataGridView1.Rows(i).Cells("ECOLAB_ITEM_DESC").Value
                shXL.Cells(i + 5, 3).value = DataGridView1.Rows(i).Cells("UOM").Value
                shXL.Cells(i + 5, 4).value = Unit_Weight(DataGridView1.Rows(i).Cells(4).Value.ToString(), DataGridView1.Rows(i).Cells("UOM").Value.ToString)

                For wL = 0 To 11
                    rdr = Fetch_Qty(1 + wL, ComboBox3.Text, DataGridView1.Rows(i).Cells(4).Value.ToString()).ExecuteReader()
                    If rdr.Read = Nothing Then
                        shXL.Cells(i + 5, 5 + wL).value = ""
                    Else
                        shXL.Cells(i + 5, 5 + wL).value = rdr.GetValue(0).ToString
                        shXL.Cells(i + 5, 17 + wL).value = Supply_Qty(ComboBox3.Text, wL + 1, DataGridView1.Rows(i).Cells(4).Value.ToString(), DataGridView1.Rows(i).Cells("UOM").Value.ToString)

                    End If
                Next
            Next
            shXL.Range("A1:K2").EntireColumn.AutoFit()

            shXL.Range("E3:P3").Merge()
            With shXL.Range("E3:P3")
                .Font.Bold = True
                .Font.Color = Color.Blue
                .Cells.Interior.Color = Color.Yellow
                .Font.Size = 12
                .HorizontalAlignment = Excel.XlVAlign.xlVAlignCenter
            End With

            shXL.Range("Q3:AB3").Merge()
            With shXL.Range("Q3:AB3")
                .Font.Bold = True
                .Font.Color = Color.DarkBlue
                .Cells.Interior.Color = Color.Orange
                .Font.Size = 12
                .HorizontalAlignment = Excel.XlVAlign.xlVAlignCenter
            End With

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try

    End Sub

    Function Unit_Weight(ByVal ItemCode As String, ByVal ItemUOM As String) As Double
        Dim unitWeight As Double = 0
        Try
            Using connection As New OracleConnection(Form1.oradb)
                connection.Open()
                Dim command As New OracleCommand("SELECT NVL(IU_ITEM_NET_WT,0) FROM OM_ITEM_UOM " &
                                             "WHERE IU_ITEM_CODE = :ItemCode AND IU_UOM_CODE = :ItemUOM", connection)
                command.Parameters.Add(New OracleParameter("ItemCode", ItemCode))
                command.Parameters.Add(New OracleParameter("ItemUOM", ItemUOM))
                Dim reader As OracleDataReader = command.ExecuteReader()
                If reader.Read() Then
                    unitWeight = reader.GetDouble(0)
                End If
            End Using
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
        Return unitWeight
    End Function

    Function Supply_Qty(ByVal Yr As Integer, ByVal Mn As Integer, ByVal ItemCode As String, ByVal ItemUOM As String) As Double
        Dim qty As Double = 0
        Dim query As String = "SELECT NVL(SUM(INVI_QTY_BU/IU_MAX_LOOSE_1),0) FROM OT_INVOICE_HEAD, OT_INVOICE_ITEM, FM_ACNT_PERIOD, OM_ITEM_UOM WHERE INVH_SYS_ID = INVI_INVH_SYS_ID AND INVI_ITEM_CODE = IU_ITEM_CODE AND INVI_UOM_CODE = IU_UOM_CODE And INVH_TXN_CODE IN ('INV','INVAD') AND APER_CAL_YEAR = :yr AND APER_CAL_MONTH = :mn AND INVH_DT >= APER_FRM_DT AND INVH_DT <= APER_TO_DT AND INVI_ITEM_CODE = :itemcode AND INVI_UOM_CODE = :itemuom"

        Dim connectionString As String = Form1.oradb
        Using conn As New OracleConnection(connectionString)
            Using cmd As New OracleCommand(query, conn)
                cmd.Parameters.Add(":yr", OracleDbType.Int32).Value = Yr
                cmd.Parameters.Add(":mn", OracleDbType.Int32).Value = Mn
                cmd.Parameters.Add(":itemcode", OracleDbType.Varchar2).Value = ItemCode
                cmd.Parameters.Add(":itemuom", OracleDbType.Varchar2).Value = ItemUOM
                conn.Open()
                qty = Convert.ToDouble(cmd.ExecuteScalar())
            End Using
        End Using
        Return qty
    End Function

    Function Pending_PO(ByVal Item_Code As String, ByVal Item_UOM As String, ByVal FromDT As Date, ByVal ToDT As Date) As Double
        Dim result As Double = 0.0
        Try
            Using cmd As New OracleCommand("SELECT NVL(SUM(((OT_PO_ITEM.PI_QTY_BU)-(OT_PO_ITEM.PI_GI_QTY_BU))/(1+(OM_ITEM_UOM.IU_MAX_LOOSE))),0) " &
                                       "FROM OT_PO_HEAD, OT_PO_ITEM, OM_ITEM_UOM " &
                                       "WHERE PH_SYS_ID = PI_PH_SYS_ID AND PI_ITEM_CODE = :ItemCode AND " &
                                       "PI_UOM_CODE = :ItemUOM AND PI_ITEM_CODE = IU_ITEM_CODE AND " &
                                       "PI_UOM_CODE = IU_UOM_CODE AND PH_DT BETWEEN :FromDT AND :ToDT", Form1.connection)
                cmd.Parameters.Add("ItemCode", OracleDbType.Varchar2).Value = Item_Code
                cmd.Parameters.Add("ItemUOM", OracleDbType.Varchar2).Value = Item_UOM
                cmd.Parameters.Add("FromDT", OracleDbType.Date).Value = FromDT
                cmd.Parameters.Add("ToDT", OracleDbType.Date).Value = ToDT
                result = Convert.ToDouble(cmd.ExecuteScalar())
            End Using
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
        Return result
    End Function


    Private Sub DateTimePicker1_ValueChanged(sender As Object, e As EventArgs) Handles DateTimePicker2.ValueChanged
        Call ComboBox2_SelectedValueChanged(sender, e)
    End Sub

    Private Sub DateTimePicker2_ValueChanged(sender As Object, e As EventArgs) Handles DateTimePicker2.ValueChanged
        Call ComboBox2_SelectedValueChanged(sender, e)
    End Sub

    Private Sub CheckBox2_CheckedChanged(sender As Object, e As EventArgs) Handles CheckBox2.CheckedChanged
        If Flag1 = True Then
            CheckBox2.Checked = False
        Else
            If Not CheckBox2.Checked Then
                Selected_Combo_rm(1)
                If CheckBox1.Checked Then
                    Remove_Addional_Qty(1, ComboBox1.Text)
                End If
            Else
                Selected_Combo(1)
                If CheckBox1.Checked Then
                    ADD_Addional_Qty(1, ComboBox1.Text)
                End If
            End If
        End If
    End Sub

    Private Sub CheckBox3_CheckedChanged(sender As Object, e As EventArgs) Handles CheckBox3.CheckedChanged
        If Flag1 = True Then
            CheckBox3.Checked = False
        Else
            If Not CheckBox3.Checked Then
                Selected_Combo_rm(2)
                If CheckBox1.Checked Then
                    Remove_Addional_Qty(2, ComboBox1.Text)
                End If
            Else
                Selected_Combo(2)
                If CheckBox1.Checked Then
                    ADD_Addional_Qty(2, ComboBox1.Text)
                End If
            End If
        End If
    End Sub

    Function Selected_Combo_rm(ByVal s As Integer)
        For J = 0 To DataGridView1.Rows.Count - 2
            rdr = Fetch_Qty(s, ComboBox1.Text, DataGridView1.Rows(J).Cells(4).Value.ToString()).ExecuteReader()

            If rdr.Read = Nothing Then
                DataGridView1.Rows(J).Cells("chk").Value = True
            Else
                If DataGridView1.Rows(J).Cells("QTY").Value.ToString = "" Then
                    DataGridView1.Rows(J).Cells("chk").Value = False
                Else
                    If Not IsDBNull(rdr.GetValue(0)) Then
                        DataGridView1.Rows(J).Cells("QTY").Value -= rdr.GetValue(0)
                        DataGridView1.Rows(J).Cells("chk").Value = True
                    Else
                    End If
                End If
            End If

            If DataGridView1.Rows(J).Cells("QTY").Value.ToString = "" Then
                DataGridView1.Rows(J).Cells("PendQty").Value = ""
            Else
                DataGridView1.Rows(J).Cells("PendQty").Value = PendingSO_Qty(DataGridView1.Rows(J).Cells(4).Value.ToString(), DataGridView1.Rows(J).Cells(6).Value.ToString(), DateTimePicker1.Value.Date, DateTimePicker2.Value.Date)
            End If
        Next
        DataGridView1.Update()
        Return 0
    End Function

    Function Selected_Combo(ByVal s As Integer)
        For J = 0 To DataGridView1.Rows.Count - 2
            rdr = Fetch_Qty(s, ComboBox1.Text, DataGridView1.Rows(J).Cells(4).Value.ToString()).ExecuteReader()
            If rdr.Read = Nothing Then
                DataGridView1.Rows(J).Cells("chk").Value = True
            Else
                If DataGridView1.Rows(J).Cells("QTY").Value.ToString = "" Then
                    DataGridView1.Rows(J).Cells("QTY").Value = rdr.GetValue(0)
                    DataGridView1.Rows(J).Cells("chk").Value = True
                Else
                    DataGridView1.Rows(J).Cells("QTY").Value += rdr.GetValue(0)
                    DataGridView1.Rows(J).Cells("chk").Value = True
                End If
            End If

            If DataGridView1.Rows(J).Cells("QTY").Value.ToString = "" Then
                DataGridView1.Rows(J).Cells("PendQty").Value = ""
            Else
                DataGridView1.Rows(J).Cells("PendQty").Value = PendingSO_Qty(DataGridView1.Rows(J).Cells(4).Value.ToString(), DataGridView1.Rows(J).Cells(6).Value.ToString(), DateTimePicker1.Value.Date, DateTimePicker2.Value.Date)
            End If
        Next
        DataGridView1.Update()
        Return 0
    End Function

    Private Sub CheckBox4_CheckedChanged(sender As Object, e As EventArgs) Handles CheckBox4.CheckedChanged
        If Flag1 = True Then
            CheckBox4.Checked = False
        Else
            If Not CheckBox4.Checked Then
                Selected_Combo_rm(3)
                If CheckBox1.Checked Then
                    Remove_Addional_Qty(3, ComboBox1.Text)
                End If
            Else
                Selected_Combo(3)
                If CheckBox1.Checked Then
                    ADD_Addional_Qty(3, ComboBox1.Text)
                End If
            End If
        End If
    End Sub

    Private Sub CheckBox5_CheckedChanged(sender As Object, e As EventArgs) Handles CheckBox5.CheckedChanged
        If Flag1 = True Then
            CheckBox5.Checked = False
        Else
            If Not CheckBox5.Checked Then
                Selected_Combo_rm(4)
                If CheckBox1.Checked Then
                    Remove_Addional_Qty(4, ComboBox1.Text)
                End If
            Else
                Selected_Combo(4)
                If CheckBox1.Checked Then
                    ADD_Addional_Qty(42, ComboBox1.Text)
                End If
            End If
        End If
    End Sub

    Private Sub CheckBox6_CheckedChanged(sender As Object, e As EventArgs) Handles CheckBox6.CheckedChanged
        If Flag1 = True Then
            CheckBox6.Checked = False
        Else
            If Not CheckBox6.Checked Then
                Selected_Combo_rm(5)
                If CheckBox1.Checked Then
                    Remove_Addional_Qty(5, ComboBox1.Text)
                End If
            Else
                Selected_Combo(5)
                If CheckBox1.Checked Then
                    ADD_Addional_Qty(5, ComboBox1.Text)
                End If
            End If
        End If
    End Sub

    Private Sub CheckBox7_CheckedChanged(sender As Object, e As EventArgs) Handles CheckBox7.CheckedChanged
        If Flag1 = True Then
            CheckBox7.Checked = False
        Else
            If Not CheckBox7.Checked Then
                Selected_Combo_rm(6)
                If CheckBox1.Checked Then
                    Remove_Addional_Qty(6, ComboBox1.Text)
                End If
            Else
                Selected_Combo(6)
                If CheckBox1.Checked Then
                    ADD_Addional_Qty(6, ComboBox1.Text)
                End If
            End If
        End If

    End Sub

    Private Sub CheckBox8_CheckedChanged(sender As Object, e As EventArgs) Handles CheckBox8.CheckedChanged
        If Flag1 = True Then
            CheckBox8.Checked = False
        Else
            If Not CheckBox8.Checked Then
                Selected_Combo_rm(7)
                If CheckBox1.Checked Then
                    Remove_Addional_Qty(7, ComboBox1.Text)
                End If
            Else
                Selected_Combo(7)
                If CheckBox1.Checked Then
                    ADD_Addional_Qty(7, ComboBox1.Text)
                End If
            End If
        End If

    End Sub

    Private Sub CheckBox9_CheckedChanged(sender As Object, e As EventArgs) Handles CheckBox9.CheckedChanged
        If Flag1 = True Then
            CheckBox9.Checked = False
        Else
            If Not CheckBox9.Checked Then
                Selected_Combo_rm(8)
                If CheckBox1.Checked Then
                    Remove_Addional_Qty(8, ComboBox1.Text)
                End If
            Else
                Selected_Combo(8)
                If CheckBox1.Checked Then
                    ADD_Addional_Qty(8, ComboBox1.Text)
                End If
            End If
        End If

    End Sub

    Private Sub CheckBox10_CheckedChanged(sender As Object, e As EventArgs) Handles CheckBox10.CheckedChanged
        If Flag1 = True Then
            CheckBox10.Checked = False
        Else
            If Not CheckBox10.Checked Then
                Selected_Combo_rm(9)
                If CheckBox1.Checked Then
                    Remove_Addional_Qty(9, ComboBox1.Text)
                End If
            Else
                Selected_Combo(9)
                If CheckBox1.Checked Then
                    ADD_Addional_Qty(9, ComboBox1.Text)
                End If
            End If
        End If

    End Sub

    Private Sub CheckBox11_CheckedChanged(sender As Object, e As EventArgs) Handles CheckBox11.CheckedChanged
        If Flag1 = True Then
            CheckBox11.Checked = False
        Else
            If Not CheckBox11.Checked Then
                Selected_Combo_rm(10)
                If CheckBox1.Checked Then
                    Remove_Addional_Qty(10, ComboBox1.Text)
                End If
            Else
                Selected_Combo(10)
                If CheckBox1.Checked Then
                    ADD_Addional_Qty(10, ComboBox1.Text)
                End If
            End If
        End If

    End Sub

    Private Sub CheckBox12_CheckedChanged(sender As Object, e As EventArgs) Handles CheckBox12.CheckedChanged
        If Flag1 = True Then
            CheckBox12.Checked = False
        Else
            If Not CheckBox12.Checked Then
                Selected_Combo_rm(11)
                If CheckBox1.Checked Then
                    Remove_Addional_Qty(11, ComboBox1.Text)
                End If
            Else
                Selected_Combo(11)
                If CheckBox1.Checked Then
                    ADD_Addional_Qty(11, ComboBox1.Text)
                End If
            End If
        End If

    End Sub

    Private Sub CheckBox13_CheckedChanged(sender As Object, e As EventArgs) Handles CheckBox13.CheckedChanged
        If Flag1 = True Then
            CheckBox13.Checked = False
        Else
            If Not CheckBox13.Checked Then
                Selected_Combo_rm(12)
                If CheckBox1.Checked Then
                    Remove_Addional_Qty(12, ComboBox1.Text)
                End If
            Else
                Selected_Combo(12)
                If CheckBox1.Checked Then
                    ADD_Addional_Qty(12, ComboBox1.Text)
                End If
            End If
        End If

    End Sub

    Private Sub Button5_Click(sender As Object, e As EventArgs) Handles Button5.Click
        Try
            For J = 0 To DataGridView1.Rows.Count - 2
                Dim isSelected As Boolean = Convert.ToBoolean(DataGridView1.Rows(J).Cells("chk").Value)
                If isSelected = True Then
                    DataGridView1.Rows(J).Cells("ECOLAB_ITEM_CODE").Style.BackColor = Color.White
                    DataGridView1.Rows(J).Cells("ECOLAB_ITEM_DESC").Style.BackColor = Color.White
                    DataGridView1.Rows(J).Cells("ITEM_CODE").Style.BackColor = Color.White
                    DataGridView1.Rows(J).Cells("ITEM_DESCRIPTION").Style.BackColor = Color.White
                    DataGridView1.Rows(J).Cells("UOM").Style.BackColor = Color.White
                    DataGridView1.Rows(J).Cells("QTY").Style.BackColor = Color.White
                    DataGridView1.Rows(J).Cells("QTY").Value = ""
                    DataGridView1.Rows(J).Cells("PendQty").Value = ""
                    DataGridView1.Rows(J).Cells("chk").Value = False
                End If
            Next
            DataGridView1.Update()

            Dim checkBoxes() As CheckBox = {CheckBox2, CheckBox3, CheckBox4, CheckBox5, CheckBox6, CheckBox7, CheckBox8, CheckBox9, CheckBox10, CheckBox11, CheckBox12, CheckBox13}
            For Each checkBox As CheckBox In checkBoxes
                If checkBox.Checked Then
                    checkBox.Checked = False
                    Exit For
                End If
            Next

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub

    Function Find_WAC(ByVal Item_Code As String) As Double
        Dim TS As Double = 0
        Try
            Dim cmd6 As New OracleCommand("SELECT CGCV_COST_1 FROM OS_COST_GROUP_CURR_VAL WHERE CGCV_ITEM_CODE = :itemCode AND CGCV_COST_GROUP_CODE = 'NF'", Form1.connection)
            cmd6.Parameters.Add("itemCode", OracleDbType.Varchar2).Value = Item_Code

            Dim rdr As OracleDataReader = cmd6.ExecuteReader()
            If rdr.Read() Then
                TS = Convert.ToDouble(rdr.GetValue(0))
            End If
            rdr.Close()
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
        Return TS
    End Function

    Function FindCurrStk(ByVal Item_Code As String, ByVal Item_UOMS As String) As Double
        Try
            Dim cmd5 As New OracleCommand("SELECT (LCS_STK_QTY_BU/IU_MAX_LOOSE_1) FROM OS_LOCN_CURR_STK, OM_ITEM_UOM WHERE LCS_ITEM_CODE = IU_ITEM_CODE AND IU_ITEM_CODE = :Item_Code AND IU_UOM_CODE = :Item_UOMS AND LCS_LOCN_CODE = 'NF'", Form1.connection)
            cmd5.Parameters.Add("Item_Code", OracleDbType.Varchar2).Value = Item_Code
            cmd5.Parameters.Add("Item_UOMS", OracleDbType.Varchar2).Value = Item_UOMS
            Dim result = cmd5.ExecuteScalar()
            If result Is Nothing OrElse IsDBNull(result) Then
                Return 0
            Else
                Return Convert.ToDouble(result)
            End If
        Catch ex As Exception
            MsgBox(ex.Message)
            Return 0
        End Try
    End Function


    Private Sub ComboBox2_SelectedValueChanged(sender As Object, e As EventArgs) Handles ComboBox2.SelectedValueChanged
        If CheckBox1.Checked = True Then
            CheckBox1.Checked = False
        End If

        For J = 0 To DataGridView1.Rows.Count - 2
            rdr = Fetch_Qty(ComboBox2.Text, ComboBox1.Text, DataGridView1.Rows(J).Cells(4).Value.ToString()).ExecuteReader()
            If rdr.Read = Nothing Then
                DataGridView1.Rows(J).Cells("QTY").Value = ""
                DataGridView1.Rows(J).Cells("chk").Value = False
            Else
                DataGridView1.Rows(J).Cells("QTY").Value = rdr.GetValue(0).ToString
                DataGridView1.Rows(J).Cells("chk").Value = True

            End If

            If DataGridView1.Rows(J).Cells("QTY").Value = "" Then
                DataGridView1.Rows(J).Cells("PendQty").Value = ""
            Else
                DataGridView1.Rows(J).Cells("PendQty").Value = PendingSO_Qty(DataGridView1.Rows(J).Cells(4).Value.ToString(), DataGridView1.Rows(J).Cells(6).Value.ToString(), DateTimePicker1.Value.Date, DateTimePicker2.Value.Date)
            End If
        Next
    End Sub

    Function Fetch_Qty(ByVal Mn As Integer, ByVal Yr As Integer, ByVal ItemCode As String) As OracleCommand
        Dim cmd2 As New OracleCommand()
        cmd2.Connection = Form1.connection
        cmd2.CommandText = "SELECT OEM_PROP_QTY, OEM_ADD_QTY " _
                        + "FROM OM_ECOLAB_MN " _
                        + "WHERE OEM_CAL_MONTH = :Month AND OEM_CAL_YEAR = :Year AND OEM_ITEM_CODE = :ItemCode"
        cmd2.CommandType = CommandType.Text
        cmd2.Parameters.Add("Month", OracleDbType.Int32).Value = Mn
        cmd2.Parameters.Add("Year", OracleDbType.Int32).Value = Yr
        cmd2.Parameters.Add("ItemCode", OracleDbType.Varchar2).Value = ItemCode
        Return cmd2
    End Function

    Function PendingSO_Qty(ByVal Item_Code As String, ByVal Item_UOMS As String, ByVal FMDT As Date, ByVal TODT As Date) As Double
        Dim TS As Double = 0
        Try
            Dim cmd As New OracleCommand()
            cmd.Connection = Form1.connection
            cmd.CommandText = "SELECT SUM((PENDQTY)/(IU_MAX_LOOSE_1)) FROM OM_ITEM_UOM, PEND_SO " _
                            + "WHERE SOI_ITEM_CODE = IU_ITEM_CODE AND SOI_ITEM_CODE = :ItemCode AND SOI_UOM_CODE = :ItemUOMS " _
                            + "AND SOI_UOM_CODE = IU_UOM_CODE AND SOH_DT >= :FromDate AND SOH_DT <= :ToDate " _
                            + "GROUP BY SOI_ITEM_CODE"
            cmd.CommandType = CommandType.Text
            cmd.Parameters.Add("ItemCode", OracleDbType.Varchar2).Value = Item_Code
            cmd.Parameters.Add("ItemUOMS", OracleDbType.Varchar2).Value = Item_UOMS
            cmd.Parameters.Add("FromDate", OracleDbType.Date).Value = FMDT
            cmd.Parameters.Add("ToDate", OracleDbType.Date).Value = TODT
            Dim rdr As OracleDataReader = cmd.ExecuteReader()
            If rdr.Read() Then
                Double.TryParse(rdr.GetValue(0).ToString(), TS)
            End If
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
        Return TS
    End Function


    Private Sub ComboBox1_TextChanged(sender As Object, e As EventArgs) Handles ComboBox1.TextChanged
        If FormLoading = False Then
            Flag1 = True
            Clear_CheckedBoxes_of_Months()
            Flag1 = False
        End If
    End Sub

    Function Clear_CheckedBoxes_of_Months()
        Dim sender1 As Object = Nothing
        Dim e1 As EventArgs = Nothing
        If CheckBox2.Checked = True Then
            Call CheckBox2_CheckedChanged(sender1, e1)
        End If
        If CheckBox3.Checked = True Then
            Call CheckBox3_CheckedChanged(sender1, e1)
        End If
        If CheckBox4.Checked = True Then
            Call CheckBox4_CheckedChanged(sender1, e1)
        End If
        If CheckBox5.Checked = True Then
            Call CheckBox5_CheckedChanged(sender1, e1)
        End If
        If CheckBox6.Checked = True Then
            Call CheckBox6_CheckedChanged(sender1, e1)
        End If
        If CheckBox7.Checked = True Then
            Call CheckBox7_CheckedChanged(sender1, e1)
        End If
        If CheckBox8.Checked = True Then
            Call CheckBox8_CheckedChanged(sender1, e1)
        End If
        If CheckBox9.Checked = True Then
            Call CheckBox9_CheckedChanged(sender1, e1)
        End If
        If CheckBox10.Checked = True Then
            Call CheckBox10_CheckedChanged(sender1, e1)
        End If
        If CheckBox11.Checked = True Then
            Call CheckBox11_CheckedChanged(sender1, e1)
        End If
        If CheckBox12.Checked = True Then
            Call CheckBox12_CheckedChanged(sender1, e1)
        End If
        If CheckBox13.Checked = True Then
            Call CheckBox13_CheckedChanged(sender1, e1)
        End If
        Return 0
    End Function
End Class
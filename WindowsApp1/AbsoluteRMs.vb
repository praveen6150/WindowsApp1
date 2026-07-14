Imports Excel = Microsoft.Office.Interop.Excel

Public Class AbsoluteRMs
    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        Dim appXL As Excel.Application
        Dim wbXl As Excel.Workbook
        Dim shXL As Excel.Worksheet
        Dim i, J, wL, n As Integer
        ' Start Excel and get Application object.
        appXL = CreateObject("Excel.Application")
        appXL.Visible = True

        ' Add a new workbook.
        wbXl = appXL.Workbooks.Add
        shXL = wbXl.ActiveSheet
        '-----------------------------------------
        Try
            '' Add table headers going cell by cell.
            shXL.Cells(2, 2).Value = "Raw Material Forecasting for ECOLAB"
            shXL.Cells(3, 2).value = "Pending SO From :" & ELRM.DateTimePicker1.Value & "       To :" & ELRM.DateTimePicker2.Value
            shXL.Cells.Range("B2", "F2").Merge()
            shXL.Cells.Range("B3", "F3").Merge()
            shXL.Cells.Range("B3", "F3").HorizontalAlignment = Excel.Constants.xlCenter
            shXL.Cells.Range("B2", "F2").HorizontalAlignment = Excel.Constants.xlCenter

            With shXL.Cells.Range("B2", "F3")
                .Font.Bold = True
                .Cells.Font.Size = 14
            End With

            shXL.Cells(5, 1).Value = "ECOLAB ITEM CODE"
            shXL.Cells(5, 2).Value = "ECOLAB ITEM DESC."
            shXL.Cells(5, 3).Value = "ITEM CODE"
            shXL.Cells(5, 4).Value = "ITEM NAME"
            shXL.Cells(5, 5).Value = "ITEM UOM CODE"
            shXL.Cells(5, 6).Value = "Req. QTY"
            shXL.Cells(5, 7).Value = "Pending SO Qty"
            shXL.Cells(5, 8).Value = "Current Stk"

            'Format A1:D1 as bold, vertical alignment = center.
            With shXL.Range("A5", "H5")
                .Font.Bold = True
                .Font.Color = Color.Blue
                .Cells.Interior.Color = Color.Yellow
                .Font.Size = 12
                .VerticalAlignment = Excel.XlVAlign.xlVAlignCenter
            End With

            For i = 0 To ELRM.DataGridView1.Rows.Count - 2
                Dim isSelected As Boolean = Convert.ToBoolean(ELRM.DataGridView1.Rows(i).Cells("chk").Value)
                If isSelected Then
                    wL += 1
                    For J = 2 To 7
                        shXL.Cells(wL + 5, J - 1).value = ELRM.DataGridView1(J, i).Value.ToString
                    Next
                    shXL.Cells(wL + 5, J - 1).value = ELRM.DataGridView1.Rows(i).Cells("PendQty").Value
                    If ELRM.DataGridView1.Rows(i).Cells(4).Value.ToString = "" Then
                        ELRM.DataGridView1.Rows(i).Cells(4).Value = "PSERV"
                        ELRM.DataGridView1.Rows(i).Cells(6).Value = 0
                    End If
                    shXL.Cells(wL + 5, J).value = ELRM.FindCurrStk(ELRM.DataGridView1.Rows(i).Cells(4).Value, ELRM.DataGridView1.Rows(i).Cells(6).Value)
                End If
            Next
            n = wL + 7

            shXL.Cells(n, 1).Value = "ITEM CODE"
            shXL.Cells(n, 2).Value = "ITEM NAME"
            shXL.Cells(n, 3).Value = "ITEM UOM CODE"
            shXL.Cells(n, 4).Value = "RM Req. Qty"
            shXL.Cells(n, 5).Value = "RM Curr. Stk"
            shXL.Cells(n, 6).Value = "Pending PO Qty"
            shXL.Cells(n, 7).Value = "Additional Req. Qty"
            shXL.Cells(n, 8).Value = "Current WAC"

            With shXL.Range("A" & n, "H" & n)
                .Font.Bold = True
                .Font.Size = 12
                .Font.Color = Color.Blue
                .Cells.Interior.Color = Color.Yellow
                .VerticalAlignment = Excel.XlVAlign.xlVAlignCenter
            End With

            For i = 0 To DataGridView1.Rows.Count - 2
                For J = 0 To 6
                    If DataGridView1(J, i).Value Is Nothing Then
                        shXL.Cells(wL + i + 8, J + 1).value = ELRM.FindCurrStk(DataGridView1(J, i).Value, DataGridView1(J + 2, i).Value)
                        MsgBox(DataGridView1(J, i + 2).Value)
                    Else
                        shXL.Cells(wL + i + 8, J + 1).value = DataGridView1(J, i).Value.ToString
                    End If
                    shXL.Cells(wL + i + 8, J + 2).value = ELRM.Find_WAC(DataGridView1(0, i).Value)
                Next
            Next

            Dim rng As String = "D" & wL + 8 & ":" & "H" & wL + i + J
            Dim brng As String = "A" & wL + 7 & ":" & "H" & wL + i + J
            shXL.Cells.Range(rng).NumberFormat = "#,##0.000"
            shXL.Cells.Range(brng).Borders.Color = Color.LightGreen
            shXL.Cells.Range(brng).Borders(Excel.XlBordersIndex.xlEdgeTop).Color = Color.PaleVioletRed
            shXL.Cells.Range(brng).Borders(Excel.XlBordersIndex.xlEdgeLeft).Color = Color.PaleVioletRed
            shXL.Cells.Range(brng).Borders(Excel.XlBordersIndex.xlEdgeRight).Color = Color.PaleVioletRed
            shXL.Cells.Range(brng).Borders(Excel.XlBordersIndex.xlEdgeBottom).Color = Color.PaleVioletRed
            shXL.Range("A1:Q1").EntireColumn.AutoFit()

            'Release Object references.
            shXL = Nothing
            wbXl = Nothing
            '        appXL.Quit()
            appXL = Nothing

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub
End Class
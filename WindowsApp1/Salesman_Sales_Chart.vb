Imports Oracle.ManagedDataAccess.Client

Public Class Salesman_Sales_Chart
    Public rdr, rdr1, rdr2, rdr4 As OracleDataReader
    Dim vl2, vl3, vl As Integer

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        Chart1.Series.Clear()
    End Sub

    Private Sub CheckedListBox1_SelectedIndexChanged(sender As Object, e As EventArgs) Handles CheckedListBox1.SelectedIndexChanged
        Dim str2 As String
        str2 = CheckedListBox1.SelectedItem.ToString()
        Select Case True
            Case RadioButton2.Checked
                Try
                    Cursor = Cursors.WaitCursor
                    Dim y(ComboBox1.Text) As Integer
                    Dim x(ComboBox1.Text) As String
                    vl = 0
                    vl3 = Year(Now) - ComboBox1.Text
                    Dim cmd As New OracleCommand With {
                    .Connection = Form1.connection,
                    .CommandText = "SELECT * FROM (SELECT CAY_FRM_DT, CAY_TO_DT, CAY_ACNT_YEAR " _
                    + " FROM FM_COMP_ACNT_YEAR " _
                    + " ORDER BY CAY_ACNT_YEAR DESC) WHERE ROWNUM <= '" & ComboBox1.Text & "' " _
                    + " ORDER BY CAY_ACNT_YEAR ASC",
                    .CommandType = CommandType.Text
                    }
                    rdr = cmd.ExecuteReader()

                    If Chart1.Series.IsUniqueName(str2) Then
                        Chart1.Series.Add(str2)
                    End If
                    Chart1.Series(str2).ChartType = DataVisualization.Charting.SeriesChartType.Line
                    Chart1.Series(str2).MarkerStyle = DataVisualization.Charting.MarkerStyle.Triangle
                    Chart1.ChartAreas(0).AxisX.Interval = 1

                    While rdr.Read
                        rdr2 = Chart_Series_Year(str2, rdr(0), rdr(1)).ExecuteReader
                        While rdr2.Read
                            x(vl) = vl3 + 2
                            y(vl) = rdr2.GetValue(0)
                        End While
                        vl += 1
                        vl3 += 1
                    End While

                    With Chart1.Series(str2)
                        .BorderWidth = 1
                        .BorderDashStyle = DataVisualization.Charting.ChartDashStyle.Solid
                        .MarkerSize = 4
                        .IsVisibleInLegend = True
                        .LabelBackColor = Color.White
                        .LabelForeColor = Color.Blue
                        .LabelFormat = "AED: #,###.00"
                        .IsValueShownAsLabel = True
                    End With
                    Chart1.Series(str2).Points.DataBindXY(x, y)
                    Cursor = Cursors.Default
                Catch ex As Exception
                    MsgBox(ex.Message)
                End Try

            Case RadioButton1.Checked
                Cursor = Cursors.WaitCursor
                If Chart1.Series.IsUniqueName(str2) Then
                    Chart1.Series.Add(str2)
                End If
                Dim da As New OracleDataAdapter(Chart_Series(CheckedListBox1.Text, ComboBox2.Text))
                Dim dt As New DataTable
                da.Fill(dt)
                Chart1.Series(str2).ChartType = DataVisualization.Charting.SeriesChartType.Line
                Chart1.Series(str2).MarkerStyle = DataVisualization.Charting.MarkerStyle.Triangle
                Dim y(dt.Rows.Count - 1) As Integer
                Dim x(dt.Rows.Count - 1) As String
                For rs As Integer = 0 To dt.Rows.Count - 1
                    x(rs) = MonthName(dt.Rows(rs).Item(0))
                    y(rs) = dt.Rows(rs).Item(4).ToString
                    With Chart1.Series(str2)
                        .BorderWidth = 1
                        .BorderDashStyle = DataVisualization.Charting.ChartDashStyle.Solid
                        .MarkerSize = 4
                        .IsVisibleInLegend = True
                        .LabelBackColor = Color.Black
                        .LabelForeColor = Color.Yellow
                        .LabelFormat = "AED: #,###.00"
                        .IsValueShownAsLabel = True
                    End With
                Next
                Chart1.Series(str2).Points.DataBindXY(x, y)
                Cursor = Cursors.Default
        End Select
    End Sub

    Private Sub Button3_Click(sender As Object, e As EventArgs) Handles Button3.Click
        Dim Notepadprocess As New Process() With
            {.StartInfo = New ProcessStartInfo("notepad.exe", "C:\forvbdotnet\spa.txt")
                           }
        Notepadprocess.Start()
    End Sub

    Function Chart_Series_Year(ByVal Salesman_Code As String, ByVal FromDt As Date, ByVal ToDt As Date) As OracleCommand
        Dim cmd4 As New OracleCommand
        Try

            cmd4.Connection = Form1.connection
            cmd4.CommandText = "SELECT SUM(INVI_FC_VAL*INVH_EXGE_RATE) Amount " _
                                + " FROM OT_INVOICE_HEAD, OT_INVOICE_ITEM " _
                                + " WHERE INVH_SYS_ID = INVI_INVH_SYS_ID AND INVH_TXN_CODE IN ('INV','INVAD') AND  " _
                                + " INVH_DT >= to_date('" & FromDt & "', 'DD-MM-YYYY') And INVH_DT <= to_date('" & ToDt & "', 'DD-MM-YYYY') And " _
                                + " INVH_SM_CODE = '" & Salesman_Code & "' GROUP BY INVH_SM_CODE "
            cmd4.CommandType = CommandType.Text
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
        Return cmd4
    End Function

    Function Chart_Series(ByVal Salesman_Code As String, ByVal CalYr As Integer) As OracleCommand
        Dim cmd4 As New OracleCommand
        Try
            cmd4.Connection = Form1.connection
            cmd4.CommandText = "SELECT APER_CAL_MONTH, APER_FRM_DT, APER_TO_DT, INVH_SM_CODE, SUM(INVI_FC_VAL*INVH_EXGE_RATE) Amount " _
                            + " FROM OT_INVOICE_HEAD, OT_INVOICE_ITEM, FM_ACNT_PERIOD " _
                            + " WHERE INVH_SYS_ID = INVI_INVH_SYS_ID AND INVH_TXN_CODE IN ('INV','INVAD') AND " _
                            + " INVH_DT >= APER_FRM_DT And INVH_DT <= APER_TO_DT And APER_CAL_YEAR = '" & CalYr & "'  " _
                            + " And INVH_SM_CODE = '" & Salesman_Code & "' GROUP BY APER_CAL_MONTH, APER_FRM_DT, " _
                            + " APER_TO_DT, APER_CAL_MONTH, INVH_SM_CODE ORDER BY APER_CAL_MONTH ASC "
            cmd4.CommandType = CommandType.Text
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
        Return cmd4
    End Function

    Private Sub Salesman_Sales_Chart_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Dim dt As New DataTable
        Dim vl As Integer
        vl2 = 0
        Me.Location = New Point(1, 1)
        Chart1.Series.Clear()
        ComboBox1.SelectedIndex = 0
        RadioButton1.Checked = True
        If Not (Form1.connection.State = ConnectionState.Open) Then
            Form1.connection.Open()
        End If
        Try
            Dim cmd As New OracleCommand With {
            .Connection = Form1.connection,
            .CommandText = "select SM_CODE, SM_NAME " _
                            + "from om_salesman where sm_frz_flag_num = 2  " _
                            + " ORDER BY SM_NAME ASC",
            .CommandType = CommandType.Text
            }
            rdr = cmd.ExecuteReader()
            vl = 0

            If rdr.HasRows Then
                While rdr.Read
                    CheckedListBox1.Items.Add(rdr.GetValue(0).ToString, CheckState.Unchecked)
                End While
            End If

            Dim cmd1 As New OracleCommand With {
            .Connection = Form1.connection,
            .CommandText = "Select DISTINCT APER_CAL_YEAR FROM FM_ACNT_PERIOD ORDER BY APER_CAL_YEAR ASC",
            .CommandType = CommandType.Text
            }
            rdr1 = cmd1.ExecuteReader()
            If rdr1.HasRows Then
                While rdr1.Read
                    ComboBox2.Items.Add(rdr1.GetValue(0).ToString)
                End While
            End If
            ComboBox2.Text = Year(Now)

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try

    End Sub

    Private Sub ComboBox2_Click(sender As Object, e As EventArgs) Handles ComboBox2.Click
        If RadioButton1.Checked = False Then
            RadioButton1.Checked = True
            RadioButton2.Checked = False
        End If
    End Sub

    Private Sub ComboBox1_Click(sender As Object, e As EventArgs) Handles ComboBox1.Click
        If RadioButton2.Checked = False Then
            RadioButton2.Checked = True
            RadioButton1.Checked = False
        End If
    End Sub
End Class
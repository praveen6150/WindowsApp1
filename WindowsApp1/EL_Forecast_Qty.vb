Imports System.ComponentModel
Imports System.Data
Imports Oracle.ManagedDataAccess.Client
Imports Oracle.ManagedDataAccess.Types
Public Class EL_Forecast_Qty
    Public oradb As String = "Data Source=(DESCRIPTION = (ADDRESS = (PROTOCOL = TCP)(HOST = fsrv.falconchemicals.com)(PORT = 1521)) (CONNECT_DATA =(SID = FSRV) (SERVER = DEDICATED) (SERVICE_NAME = fsrv.falconchemicals.com)));User Id=SALE;Password=SALE;"
    Public connection As New OracleConnection(oradb)
    Public rdr As OracleDataReader
    Public i, J, wL, cL, n, p, q As Integer

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        Call Button3_Click(sender, e)
        Me.Close()
    End Sub

    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click
        Me.Close()
    End Sub

    Private Sub Button3_Click(sender As Object, e As EventArgs) Handles Button3.Click
        Dim UPR As String = ""
        Dim DGValue As Double
        Try
            For J = 0 To DataGridView1.Rows.Count - 3
                Form1.ToolStripStatusLabel1.Text = DataGridView1.Rows(J).Cells(8).Value.ToString
                Form1.StatusStrip1.Update()
                If DataGridView1.Rows(J).Cells(8).Value.ToString = "" Then
                    DGValue = 0
                Else
                    DGValue = DataGridView1.Rows(J).Cells(8).Value
                End If
                If DGValue <> RetrieveADD_Qty(ComboBox2.Text, ComboBox1.Text, DataGridView1.Rows(J).Cells(4).Value, DataGridView1.Rows(J).Cells(6).Value).ToString Then
                    UPR = Update_Qty(ComboBox2.Text, ComboBox1.Text, DGValue, DataGridView1.Rows(J).Cells(4).Value, DataGridView1.Rows(J).Cells(6).Value).ToString
                    MsgBox(UPR)
                End If
            Next
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub

    Private Sub EL_Forecast_Qty_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Me.Location = New Point(200, 150)
        If Not (connection.State = ConnectionState.Open) Then
            connection.Open()
        End If
        Try
            For i = 0 To 11
                wL = 2022 + i
                cL = 1 + i
                ComboBox1.Items.Add(wL)
                ComboBox2.Items.Add(cL)
            Next

            Dim da As New OracleDataAdapter(Data_Query(ComboBox2.Text, ComboBox1.Text))
            Dim cb As New OracleCommandBuilder(da)
            Dim ds As New DataSet
            da.Fill(ds)
            DataGridView1.AutoGenerateColumns = True
            DataGridView1.DataSource = ds.Tables(0)
            DataGridView1.Columns(0).Width = 45
            DataGridView1.Columns(1).Width = 40
            DataGridView1.Columns(2).Width = 80
            DataGridView1.Columns(3).Width = 280
            DataGridView1.Columns(4).Width = 2
            DataGridView1.Columns(5).Width = 2
            DataGridView1.Columns(6).Width = 40
            DataGridView1.Columns(7).Width = 45
            DataGridView1.Columns(8).Width = 100
            DataGridView1.Columns(9).Width = 205
            DataGridView1.Refresh()
        Catch ex As Exception
            MsgBox("@ Form loading time, this error has happened => " & vbCrLf & ex.Message)
        End Try
    End Sub

    Private Sub ComboBox2_SelectedValueChanged(sender As Object, e As EventArgs) Handles ComboBox2.SelectedValueChanged
        Try
            Dim da As New OracleDataAdapter(Data_Query(ComboBox2.Text, ComboBox1.Text))
            Dim cb As New OracleCommandBuilder(da)
            Dim ds As New DataSet

            da.Fill(ds)
            DataGridView1.AutoGenerateColumns = True
            DataGridView1.DataSource = ds.Tables(0)
            If ds.Tables(0).Rows.Count = 0 Then
                Dim ask As MsgBoxResult = MsgBox("Do you want to generate for the Year " & ComboBox1.Text & " and for the month " & ComboBox2.Text & " ", MsgBoxStyle.YesNoCancel, "User Action")
                If ask = MsgBoxResult.Yes Then

                End If


            End If
            DataGridView1.Refresh()
        Catch ex As Exception
            MsgBox("combo2." & vbCrLf & ex.Message)
        End Try
    End Sub

    Function Data_Query(ByVal Mn As Integer, ByVal Yr As Integer) As OracleCommand
        Dim cmd1 As New OracleCommand With {
                .Connection = connection,
                .CommandText = "SELECT OEM_CAL_MONTH MNTH, OEM_CAL_YEAR YR, EL_ITEM_CODE ITEM_CODE, EL_ITEM_NAME, " _
                                + " OEM_ITEM_CODE, OEF_ITEM__DESC ITEM_NAME, OEM_UOM_CODE UOM, OEM_PROP_QTY QTY, OEM_ADD_QTY ADDITONAL_QTY, OEM_FLEX_01 REMARKS " _
                                + " FROM OM_ECOLAB_MN WHERE OEM_CAL_MONTH = '" & Mn & "' AND OEM_CAL_YEAR = '" & Yr & "' ORDER BY MNTH ASC ",
                .CommandType = CommandType.Text
                }
        Return cmd1
    End Function

    Function RetrieveADD_Qty(ByVal Mn As Integer, ByVal Yr As Integer, ByVal ItemCode As String, ByVal ItemUOM As String) As String
        Dim TS As String = ""
        Try
            Dim cmd2 As New OracleCommand With {
                .Connection = connection,
                .CommandText = "SELECT NVL(OEM_ADD_QTY,0) FROM OM_ECOLAB_MN WHERE OEM_ITEM_CODE = '" & ItemCode & "' AND " _
                                + " OEM_UOM_CODE = '" & ItemUOM & "' AND OEM_CAL_MONTH ='" & Mn & "' AND OEM_CAL_YEAR = '" & Yr & "' ",
                .CommandType = CommandType.Text
                }
            rdr = cmd2.ExecuteReader()

            If rdr.Read = Nothing Then
                TS = ""
            Else
                TS = rdr.GetValue(0).ToString
            End If

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
        Return TS
    End Function

    Function Update_Qty(ByVal Mn As Integer, ByVal Yr As Integer, ByVal UpdatingValue As Double, ByVal ItemCode As String, ByVal ItemUOM As String) As String
        Dim TS As String = ""
        Try
            Dim cmd2 As New OracleCommand With {
                .Connection = connection,
                .CommandText = "UPDATE OM_ECOLAB_MN " _
                             + " SET OEM_ADD_QTY = DECODE('" & UpdatingValue & "', 0, NULL, SIGN('" & UpdatingValue & "'), 1, '" & UpdatingValue & "') " _  ' NVL('" & UpdatingValue & "', NULL) " _
                             + " WHERE OEM_ITEM_CODE = '" & ItemCode & "' AND " _
                             + " OEM_UOM_CODE = '" & ItemUOM & "' AND OEM_CAL_MONTH ='" & Mn & "' AND OEM_CAL_YEAR = '" & Yr & "' ",
                .CommandType = CommandType.Text
                }
            rdr = cmd2.ExecuteReader()
            If rdr.HasRows Then
                TS = "Null value!"
            Else
                TS = "Record Updated Successfully."
            End If

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
        Return TS
    End Function
End Class
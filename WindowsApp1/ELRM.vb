Imports System.ComponentModel
Imports System.Data
Imports Oracle.ManagedDataAccess.Client
Imports Oracle.ManagedDataAccess.Types
Public Class ELRM
    Public oradb As String = "Data Source=(DESCRIPTION = (ADDRESS = (PROTOCOL = TCP)(HOST = fsrv.falconchemicals.com)(PORT = 1521)) (CONNECT_DATA =(SID = FSRV) (SERVER = DEDICATED) (SERVICE_NAME = fsrv.falconchemicals.com)));User Id=SALE;Password=SALE;"
    Public connection As New OracleConnection(oradb)
    Public rdr As OracleDataReader
    Public i As Integer
    Dim ds3 As New DataSet
    Private Sub ELRM_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        If Not (connection.State = ConnectionState.Open) Then
            connection.Open()
        End If
        Try
            Dim cmd As New OracleCommand With {
            .Connection = connection,
            .CommandText = "SELECT ITEM_CODE, ITEM_NAME Item_Description, ITEM_UOM_CODE UOM, '' AS QTY  FROM OM_ITEM, " _
            + " OM_ITEM_TYPE_PROPERTY WHERE ITEM_IG_CODE = 'MEL' AND ITP_ITEM_TYPE = 'FG' " _
            + " AND ITEM_CODE = ITP_ITEM_CODE AND ITEM_FRZ_FLAG_NUM =2 " _
            + " ORDER BY ITEM_NAME ASC",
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
            DataGridView1.Columns(0).Width = 88
            DataGridView1.Columns(1).Width = 320
            DataGridView1.Columns(2).Width = 50
            DataGridView1.Columns(3).Width = 60
            DataGridView1.Columns(4).Width = 50
            DataGridView1.Refresh()
        Catch ex As Exception
            MsgBox("Can't find given number on table." & vbCrLf & ex.Message)
        End Try

        Try
            Dim cmd1 As New OracleCommand With {
            .Connection = connection,
            .CommandText = "SELECT OER_ITEM_CODE RM_Code, OER_ITEM_NAME Item_Desc, OER_UOM_CODE UOM, '' as Quantity " _
                            + " FROM OM_ECOLAB_RM",
            .CommandType = CommandType.Text
            }
            Dim da1 As New OracleDataAdapter(cmd1)
            Dim cb1 As New OracleCommandBuilder(da1)
            Dim ds1 As New DataSet
            da1.Fill(ds1)
            DataGridView2.AutoGenerateColumns = True
            DataGridView2.DataSource = ds1.Tables(0)
            Dim chk As New DataGridViewCheckBoxColumn()
            DataGridView2.Columns(0).Width = 88
            DataGridView2.Columns(1).Width = 320
            DataGridView2.Columns(2).Width = 50
            DataGridView2.Refresh()
        Catch ex As Exception
            MsgBox("Can't find given number on table." & vbCrLf & ex.Message)
        End Try

    End Sub

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        Dim k, j, i As Integer
        Dim hldv As String
        Call ClearDataGrid2()

        For Each row As DataGridViewRow In DataGridView1.Rows
            Dim isSelected As Boolean = Convert.ToBoolean(row.Cells("chk").Value)
            If isSelected Then
                row.Cells("ITEM_CODE").Style.BackColor = Color.Yellow
                row.Cells("ITEM_DESCRIPTION").Style.BackColor = Color.Yellow
                row.Cells("UOM").Style.BackColor = Color.Yellow
                row.Cells("QTY").Style.BackColor = Color.Yellow
                hldv = row.Cells("ITEM_CODE").Value.ToString()
                If row.Cells("QTY").Value.ToString Is DBNull.Value Or row.Cells("QTY").Value.ToString = "" Then
                    k = 0
                Else
                    k = (row.Cells("QTY").Value)
                End If

                If Not (connection.State = ConnectionState.Open) Then
                    connection.Open()
                End If
                Try
                    Dim cmd As New OracleCommand With {
                            .Connection = connection,
                            .CommandText = " SELECT BI_ITEM_CODE, ITEM_NAME, BI_UOM_CODE, BI_QTY + BI_QTY_LS/IU_MAX_LOOSE_1  " _
                                            + " From OV_BOM, OV_BOM_ITEM_DETAIL, OM_ITEM_UOM,OM_ITEM " _
                                            + " WHERE BI_BOM_CODE IN (SELECT * FROM(SELECT BOM_CODE FROM OV_BOM WHERE BOM_ITEM_CODE = '" & hldv & "' AND BOM_FRZ_FLAG_NUM = 2 AND BOM_ACTIVE = 1) " _
                                            + " WHERE ROWNUM <= 1) And BI_UOM_CODE = IU_UOM_CODE And IU_ITEM_CODE = OM_ITEM.ITEM_CODE And " _
                                            + " ITEM_UOM_CODE = IU_UOM_CODE AND BI_ITEM_CODE = IU_ITEM_CODE AND BI_BOM_VERSION_NO = BOM_VERSION_NO AND   " _
                                            + " BOM_CODE = BI_BOM_CODE AND BOM_ACTIVE = 1 ORDER BY BI_ITEM_CODE ASC ",
                            .CommandType = CommandType.Text
                            }

                    rdr = cmd.ExecuteReader()

                    While rdr.Read
                        '                        MsgBox(rdr.GetValue(0))
                        For i = 3 To 3
                            For j = 0 To DataGridView2.Rows.Count - 1
                                If rdr.GetValue(0) = DataGridView2(0, j).Value Then
                                    If DataGridView2(3, j).Value Is DBNull.Value Then
                                        DataGridView2(3, j).Value = k * (rdr.GetValue(3).ToString) / 10000
                                    Else
                                        DataGridView2(3, j).Value = DataGridView2(3, j).Value + (k * (rdr.GetValue(3).ToString) / 10000)
                                    End If
                                End If
                            Next
                        Next
                    End While

                Catch ex As Exception
                    MsgBox(ex.Message)
                End Try
            End If
        Next
    End Sub
    Function ClearDataGrid2()
        Dim J As Integer
        For Each row As DataGridViewRow In DataGridView2.Rows
            DataGridView2(3, J).Value = Nothing
            J += 1
        Next
        Return 0
    End Function

    Private Sub TextBox1_TextChanged(sender As Object, e As EventArgs) Handles TextBox1.TextChanged
        If Not (connection.State = ConnectionState.Open) Then
            connection.Open()
        End If
        Try
            Dim cmd3 As New OracleCommand With {
            .Connection = connection,
            .CommandText = "SELECT ITEM_CODE, ITEM_NAME Item_Description, ITEM_UOM_CODE UOM from OM_ITEM " _
            + " WHERE ITEM_FRZ_FLAG_NUM = 2 AND ITEM_NAME LIKE '" & TextBox1.Text & "' " _
            + " ORDER BY ITEM_NAME ASC",
            .CommandType = CommandType.Text
            }

            Dim da3 As New OracleDataAdapter(cmd3)
            Dim cb As New OracleCommandBuilder(da3)

            da3.Fill(ds3)
            DataGridView3.AutoGenerateColumns = True
            DataGridView3.DataSource = ds3.Tables(0)
            DataGridView3.Columns(0).Width = 88
            DataGridView3.Columns(1).Width = 320
            DataGridView3.Columns(2).Width = 50
            DataGridView1.Refresh()
        Catch ex As Exception
            MsgBox("Can't find given number on table." & vbCrLf & ex.Message)
        End Try
    End Sub

    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click

        'Dim dr As DataRow = ds3.Tables(0).NewRow()
        'dr.Item("ITEM_CODE") = "EE" 'DataGridView3.CurrentRow.Cells(0).Value.ToString
        'dr.Item("ITEM_DESCRIPTION") = "EE" 'DataGridView3.CurrentRow.Cells(1).Value.ToString
        'dr.Item("UOM") = "EE" 'DataGridView3.CurrentRow.Cells(2).Value.ToString
        'ds3.Tables(0).Rows.Add(dr)
        'ds3.Tables(0).AcceptChanges()

        'Dim chk1 As New DataGridViewCheckBoxColumn()
        'DataGridView1.Columns.Add(chk1)
        'chk1.HeaderText = "Check_Data"
        'chk1.Name = "chk1"
        'DataGridView1.Refresh()


    End Sub

    Private Sub DataGridView3_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridView3.CellClick

    End Sub
End Class
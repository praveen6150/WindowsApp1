Imports System.ComponentModel
Imports System.Data
Imports Oracle.ManagedDataAccess.Client
Imports Oracle.ManagedDataAccess.Types
Imports Excel = Microsoft.Office.Interop.Excel
Public Class EL_Add_New_Product
    Public rdr As OracleDataReader
    Dim da As New OracleDataAdapter
    Dim cb As New OracleCommandBuilder
    Dim ds As New DataSet

    Private Sub EL_Add_New_Product_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Me.Location = New Point(250, 120)
        If Not (Form1.connection.State = ConnectionState.Open) Then
            Form1.connection.Open()
        End If
        Try
            Dim cmd2 As New OracleCommand With {
            .Connection = Form1.connection,
            .CommandText = "SELECT EL_ITEM_CODE EL_CODE, EL_ITEM_NAME EL_NAME, OEF_ITEM_CODE ITEM_CODE, " _
            + " OEF_ITEM__DESC ITEM_NAME, OEF_UOM_CODE UOM FROM OM_ECOLAB_FG ",
            .CommandType = CommandType.Text
            }

            'Dim da As New OracleDataAdapter(cmd2)
            da = New OracleDataAdapter(cmd2)
            'Dim cb As New OracleCommandBuilder(da)
            cb = New OracleCommandBuilder(da)
            'Dim ds As New DataSet
            ds = New DataSet
            da.Fill(ds)
            DataGridView1.AutoGenerateColumns = True
            DataGridView1.DataSource = ds.Tables(0)
            DataGridView1.Columns(0).Width = 65
            DataGridView1.Columns(1).Width = 240
            DataGridView1.Columns(2).Width = 85
            DataGridView1.Columns(3).Width = 280
            DataGridView1.Columns(4).Width = 35

            Dim cmd As New OracleCommand With {
            .Connection = Form1.connection,
            .CommandText = "SELECT ITEM_CODE, ITEM_NAME, ITEM_UOM_CODE " _
                            + " FROM OM_ITEM WHERE ITEM_IG_CODE  = 'MEL' " _
                            + " AND ITEM_FRZ_FLAG_NUM = 2",
            .CommandType = CommandType.Text
            }
            rdr = cmd.ExecuteReader()
            If rdr.HasRows Then
                While rdr.Read
                    ComboBox1.Items.Add(rdr(1))
                End While
                ComboBox1.AutoCompleteMode = AutoCompleteMode.Suggest
                ComboBox1.AutoCompleteSource = AutoCompleteSource.ListItems
            End If

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub

    Private Sub ComboBox1_KeyDown(sender As Object, e As KeyEventArgs) Handles ComboBox1.KeyDown
        Try
            If (e.KeyCode = 13) Then
                Dim cmd1 As New OracleCommand With {
                           .Connection = Form1.connection,
                           .CommandText = "SELECT count(*) FROM OM_ECOLAB_FG " _
                                           + "  WHERE OEF_ITEM__DESC = '" & ComboBox1.Text & "' ",
                           .CommandType = CommandType.Text
                           }
                rdr = cmd1.ExecuteReader()
                rdr.Read()

                If rdr.GetValue(0) >= 1 Then
                    MsgBox("Item already exists!")
                Else
                    'NEEDS AUTOFILL PROGRAM FOR ITEM CODE AND UOM
                End If
            End If

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub
    Function Add_New_ELFG(ByVal EL_Item_Code As String, ByVal EL_Item_Name As String, ByVal Item_Code As String, ByVal Item_Name As String, ByVal UOM_Code As String)
        Try
            Dim cmd5 As New OracleCommand With {
                .Connection = Form1.connection,
                .CommandText = "INSERT INTO OM_ECOLAB_FG " _
                                + " VALUES ('" & Replace$(EL_Item_Code, "'", "''") & "', '" & Replace$(EL_Item_Name, "'", "''") & "', '" & Replace$(Item_Code, "'", "''") & "' , '" & Replace$(Item_Name, "'", "''") & "' , '" & Replace$(UOM_Code, "'", "''") & "','','') ",
                .CommandType = CommandType.Text
                }
            rdr = cmd5.ExecuteReader()
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
        Me.DataGridView1.Update()
        Me.DataGridView1.Refresh()
        Return 0
    End Function

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        If Not TextBox1.Text Is Nothing And Not TextBox2.Text Is Nothing And Not TextBox3.Text Is Nothing And Not TextBox4.Text Is Nothing And Not ComboBox1.Text Is Nothing Then
            Add_New_ELFG(TextBox1.Text, TextBox2.Text, TextBox3.Text, ComboBox1.Text, TextBox4.Text)
        End If
    End Sub

    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click
        Me.Close()
    End Sub

    Private Sub Button3_Click(sender As Object, e As EventArgs) Handles Button3.Click

        '   Dim cmdBuilder As OracleCommandBuilder
        Dim changes As DataSet
        '   Dim adapter As OracleDataAdapter

        Try
            'cmdBuilder = New OracleCommandBuilder(adapter)
            changes = ds.GetChanges()
            If changes IsNot Nothing Then
                da.Update(changes)
            End If
            MsgBox("Changes Done")

        Catch ex As Exception
            MsgBox(ex.Message.ToString)
        End Try
    End Sub

    Private Sub DataGridView1_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridView1.CellContentClick
        Button1.Enabled = False
    End Sub
End Class
Imports Oracle.ManagedDataAccess.Client
Public Class NewProduct
    Public rdr As OracleDataReader

    Private Sub NewProduct_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        If Not (Form1.connection.State = ConnectionState.Open) Then
            Form1.connection.Open()
        End If

        Try
            Dim cmd As New OracleCommand With {
                .Connection = Form1.connection,
                .CommandText = "SELECT max(NPI_NO) from OM_NPI_HEAD",
                .CommandType = CommandType.Text
                }
            rdr = cmd.ExecuteReader()

            If rdr.Read = Nothing Then
                TextBox2.Text = 0
            Else
                TextBox2.Text = rdr.GetValue(0).ToString
            End If

            Dim cmd2 As New OracleCommand With {
            .Connection = Form1.connection,
            .CommandText = "SELECT PLANT_CODE ||' - '||PLANT_NAME PLANT FROM OM_PLANT ORDER BY PLANT_CODE ASC",
            .CommandType = CommandType.Text
            }
            rdr = cmd2.ExecuteReader()
            If rdr.HasRows Then
                While rdr.Read
                    ComboBox1.Items.Add(rdr.GetValue(0).ToString)
                End While
            End If
        Catch ex As Exception
            MsgBox("Error opening new NPI number!" & vbCrLf & ex.Message)
        End Try
    End Sub
End Class
Imports System.ComponentModel
Imports System.Data
Imports Oracle.ManagedDataAccess.Client
Public Class Debugging_Win
    Public oradb As String = "Data Source=(DESCRIPTION = (ADDRESS = (PROTOCOL = TCP)(HOST = fsrv.falconchemicals.com)(PORT = 1521)) (CONNECT_DATA =(SID = FSRV) (SERVER = DEDICATED) (SERVICE_NAME = fsrv.falconchemicals.com)));User Id=SALE;Password=SALE;"
    Public connection As New OracleConnection(oradb)
    Public rdr As OracleDataReader
    Private Sub Debugging_Win_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Me.Location = New Point(1, 1)

        If Not (connection.State = ConnectionState.Open) Then
            connection.Open()
        End If
        Try
            Dim cmd As New OracleCommand With {
            .Connection = connection,
            .CommandText = "SELECT V$SESSION.USERNAME, V$SESSION.STATUS, V$SESSION.OSUSER, V$SESSION.MACHINE, " _
                            + " DBA_LOCKS.SESSION_ID, DBA_LOCKS.BLOCKING_OTHERS " _
                            + " FROM V$SESSION, DBA_LOCKS " _
                            + " WHERE V$SESSION.SID = DBA_LOCKS.SESSION_ID " _
                            + " AND DBA_LOCKS.BLOCKING_OTHERS = 'Blocking' ",
            .CommandType = CommandType.Text
            }

            Dim da As New OracleDataAdapter(cmd)
            Dim cb As New OracleCommandBuilder(da)
            Dim ds As New DataSet
            da.Fill(ds)
            DataGridView1.AutoGenerateColumns = True
            DataGridView1.DataSource = ds.Tables(0)
            DataGridView1.Columns(0).Width = 65
            DataGridView1.Columns(1).Width = 65
            DataGridView1.Columns(2).Width = 65
            DataGridView1.Columns(3).Width = 65
            DataGridView1.Columns(4).Width = 65
            DataGridView1.Columns(5).Width = 120
            DataGridView1.Refresh()
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub
End Class
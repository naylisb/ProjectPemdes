Imports CrystalDecisions
Imports CrystalDecisions.CrystalReports.Engine
Imports MySql.Data.MySqlClient

Public Class FormNota
    Private Sub FormNota_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Try
            Dim conn As New MySqlConnection("server=localhost;userid=root;password=adelansb@2556_;database=hikmah")
            Dim ds As New dsTrans()
            conn.Open()

            ' --- Ambil nota terakhir ---
            Dim lastNota As String = ""
            Using cmd As New MySqlCommand("SELECT nota FROM transaksi ORDER BY tanggal DESC, jam DESC LIMIT 1", conn)
                Dim result = cmd.ExecuteScalar()
                If result IsNot Nothing Then lastNota = result.ToString()
            End Using

            If String.IsNullOrEmpty(lastNota) Then
                MessageBox.Show("Belum ada transaksi.", "Info", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Me.Close()
                Return
            End If

            ' --- Load master transaksi ---
            Dim daMaster As New MySqlDataAdapter("SELECT * FROM transaksi WHERE nota=@nota", conn)
            daMaster.SelectCommand.Parameters.AddWithValue("@nota", lastNota)
            daMaster.Fill(ds.transaksi)

            ' --- Load detail transaksi ---
            Dim daDetail As New MySqlDataAdapter("SELECT * FROM detail_transaksi WHERE nota=@nota", conn)
            daDetail.SelectCommand.Parameters.AddWithValue("@nota", lastNota)
            daDetail.Fill(ds.detail_transaksi)

            conn.Close()

            ' --- Load Crystal Report ---
            Dim rpt As New Nota() ' ganti dengan nama reportmu
            rpt.SetDataSource(ds)
            CrystalReportViewer1.ReportSource = rpt
            CrystalReportViewer1.Refresh()
        Catch ex As Exception
            MessageBox.Show("Gagal load laporan: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub
End Class
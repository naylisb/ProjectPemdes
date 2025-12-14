Public Class FormMenuUtama
    Public roleUser As String

    Private Sub FormMenuUtama_Activated(sender As Object, e As EventArgs) Handles Me.Activated
        ' cek role user setiap kali form muncul
        If roleUser = "Admin" Then
            btnTransaksi.Visible = True
            btnBarang.Visible = True
            btnJasa.Visible = True
            btnPegawai.Visible = True
            btnLaporan.Visible = True
            btnLogout.Visible = True
        ElseIf roleUser = "Kasir" Then
            btnTransaksi.Visible = True
            btnLogout.Visible = True
            btnBarang.Visible = False
            btnJasa.Visible = False
            btnPegawai.Visible = False
            btnLaporan.Visible = False
        End If
    End Sub

    Private Sub btnBarang_Click(sender As Object, e As EventArgs) Handles btnBarang.Click
        FormBarang.Show()
        Me.Hide()
    End Sub

    Private Sub btnLogout_Click(sender As Object, e As EventArgs) Handles btnLogout.Click
        Dim konfirmasi As DialogResult
        konfirmasi = MessageBox.Show("Yakin ingin keluar dari aplikasi?", "Logout", MessageBoxButtons.YesNo, MessageBoxIcon.Question)
        If konfirmasi = DialogResult.Yes Then
            Application.Exit()
        End If
    End Sub

    Private Sub btnPegawai_Click(sender As Object, e As EventArgs) Handles btnPegawai.Click
        FormPegawai.Show()
        Me.Hide()
    End Sub

    Private Sub btnJasa_Click(sender As Object, e As EventArgs) Handles btnJasa.Click
        FormJasaFC.Show()
        Me.Hide()
    End Sub

    Private Sub btnTransaksi_Click(sender As Object, e As EventArgs) Handles btnTransaksi.Click
        Dim f As New FormTransaksi()
        f.roleUser = Me.roleUser
        f.Show()
        Me.Hide()
    End Sub

    Private Sub btnLaporan_Click(sender As Object, e As EventArgs) Handles btnLaporan.Click
        ' Membuka form laporan tanpa perlu kirim role
        Dim laporanForm As New formLaporan()
        laporanForm.Show()
        Me.Hide()
    End Sub
End Class
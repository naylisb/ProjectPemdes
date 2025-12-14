Imports MySql.Data.MySqlClient

Public Class FormPegawai
    Public roleUser As String
    Dim cn As New MySqlConnection("server=localhost;userid=root;password=adelansb@2556_;database=hikmah")
    Dim cmd As MySqlCommand
    Dim dr As MySqlDataReader
    Dim isEdit As Boolean = False ' Flag untuk insert/update

    Private Sub FormPegawai_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Try
            cn.Open()
            LoadRole()
            SetTabIndex()
            Me.KeyPreview = True
            GenerateIDPegawai()
            LoadDataPegawai()
        Catch ex As Exception
            MessageBox.Show("Error saat membuka form: " & ex.Message)
        End Try
    End Sub

    ' ========== KEYDOWN UNTUK ENTER & PANAH ==========  
    Private Sub FormPegawai_KeyDown(sender As Object, e As KeyEventArgs) Handles Me.KeyDown
        If e.Alt AndAlso e.KeyCode = Keys.Left Then
            btnBack.PerformClick()
            Return
        End If

        If e.KeyCode = Keys.Enter Then
            e.SuppressKeyPress = True
            If mtbTelp.Focused Then
                tbNmPeg.Focus()
            ElseIf tbNmPeg.Focused Then
                cbRole.Focus()
            ElseIf cbRole.Focused Then
                rbLaki.Focus()
            ElseIf rbLaki.Focused Or rbPerempuan.Focused Then
                tbAlamat.Focus()
            ElseIf tbAlamat.Focused Then
                tbUname.Focus()
            ElseIf tbUname.Focused Then
                tbPwd.Focus()
            ElseIf tbPwd.Focused Then
                btnSimpan.Focus()
            End If
        End If

        ' Toggle gender dengan panah kiri/kanan
        If e.KeyCode = Keys.Right Or e.KeyCode = Keys.Left Then
            If rbLaki.Focused Then
                rbPerempuan.Focus()
            ElseIf rbPerempuan.Focused Then
                rbLaki.Focus()
            End If
        End If
    End Sub

    ' ========== GENERATE ID PEGAWAI ==========
    Private Sub GenerateIDPegawai()
        Try
            Dim query As String = "SELECT MAX(CAST(SUBSTRING(id_pegawai, 2) AS UNSIGNED)) FROM pegawai"
            cmd = New MySqlCommand(query, cn)
            Dim result As Object = cmd.ExecuteScalar()
            Dim nextNumber As Integer = If(IsDBNull(result) OrElse result Is Nothing, 1, CInt(result) + 1)
            tbKodePeg.Text = "P" & nextNumber.ToString("000")
        Catch ex As Exception
            MessageBox.Show("Error generate ID pegawai: " & ex.Message)
        End Try
    End Sub

    ' ========== LOAD ROLE ==========
    Private Sub LoadRole()
        cbRole.Items.Clear()
        cbRole.Items.Add("Kasir")
        cbRole.Items.Add("Admin")
        cbRole.SelectedIndex = 0
    End Sub

    ' ========== LOAD DATA KE DATAGRID ==========
    Private Sub LoadDataPegawai()
        Try
            dgvPegawai.Rows.Clear()
            Dim query As String = "SELECT p.id_pegawai, p.nm_pegawai, u.role, p.alamat, p.jns_kelamin, p.no_telp, u.username, p.tgl_masuk, p.jam_masuk " &
                                  "FROM pegawai p LEFT JOIN user u ON p.id_user = u.id_user"
            cmd = New MySqlCommand(query, cn)
            dr = cmd.ExecuteReader()
            While dr.Read()
                Dim tgl As String = If(Not IsDBNull(dr("tgl_masuk")), CDate(dr("tgl_masuk")).ToString("dd/MM/yyyy"), "")
                Dim jam As String = If(Not IsDBNull(dr("jam_masuk")), TimeSpan.Parse(dr("jam_masuk").ToString()).ToString("hh\:mm\:ss"), "")
                Dim tglJam As String = If(jam <> "", tgl & " " & jam, tgl)

                dgvPegawai.Rows.Add(dr("id_pegawai"), dr("nm_pegawai"), dr("role"), dr("alamat"),
                                    dr("jns_kelamin"), dr("no_telp"), dr("username"), tglJam)
            End While
            dr.Close()

            ' Atur lebar kolom
            dgvPegawai.Columns("kodePeg").Width = 60
            dgvPegawai.Columns("nmPeg").Width = 120
            dgvPegawai.Columns("role").Width = 80
            dgvPegawai.Columns("alamat").Width = 120
            dgvPegawai.Columns("jk").Width = 80
            dgvPegawai.Columns("noTelp").Width = 100
            dgvPegawai.Columns("uname").Width = 80
            dgvPegawai.Columns("tglMasuk").Width = 150
        Catch ex As Exception
            MessageBox.Show("Error Load Data Pegawai: " & ex.Message)
        End Try
    End Sub

    ' ========== CELL CLICK DATAGRID ==========
    Private Sub dgvPegawai_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dgvPegawai.CellClick
        If e.RowIndex >= 0 Then
            isEdit = True
            tbKodePeg.Text = dgvPegawai.Rows(e.RowIndex).Cells("kodePeg").Value.ToString()
            tbNmPeg.Text = dgvPegawai.Rows(e.RowIndex).Cells("nmPeg").Value.ToString()
            cbRole.Text = dgvPegawai.Rows(e.RowIndex).Cells("role").Value.ToString()
            tbAlamat.Text = dgvPegawai.Rows(e.RowIndex).Cells("alamat").Value.ToString()
            If dgvPegawai.Rows(e.RowIndex).Cells("jk").Value.ToString() = "Laki-laki" Then
                rbLaki.Checked = True
            Else
                rbPerempuan.Checked = True
            End If
            mtbTelp.Text = dgvPegawai.Rows(e.RowIndex).Cells("noTelp").Value.ToString()
            tbUname.Text = dgvPegawai.Rows(e.RowIndex).Cells("uname").Value.ToString()
            mtbTelp.Focus()
        End If
    End Sub

    ' ========== SIMPAN / TAMBAH / UPDATE ==========
    Private Sub btnSimpan_Click(sender As Object, e As EventArgs) Handles btnSimpan.Click
        If tbUname.Text = "" Or tbPwd.Text = "" Then
            MessageBox.Show("Username dan Password wajib diisi!")
            Return
        End If

        Dim jk As String = If(rbLaki.Checked, "Laki-laki", "Perempuan")
        Dim tanggal As String = DateTime.Now.ToString("yyyy-MM-dd")
        Dim jam As String = DateTime.Now.ToString("HH:mm:ss")

        Try
            If isEdit Then
                Dim idUser As Integer = GetIDUser(tbUname.Text)
                ' UPDATE pegawai
                Dim queryPeg As String = "UPDATE pegawai SET nm_pegawai=@nm, alamat=@alamat, jns_kelamin=@jk, no_telp=@telp, tgl_masuk=@tgl, jam_masuk=@jam WHERE id_pegawai=@id"
                cmd = New MySqlCommand(queryPeg, cn)
                AddParameters(cmd, tbKodePeg.Text, tbNmPeg.Text, tbAlamat.Text, jk, mtbTelp.Text, idUser, tanggal, jam)
                cmd.ExecuteNonQuery()

                ' UPDATE user
                Dim queryUser As String = "UPDATE user SET username=@uname, role=@role WHERE id_user=@iduser"
                cmd = New MySqlCommand(queryUser, cn)
                cmd.Parameters.AddWithValue("@uname", tbUname.Text)
                cmd.Parameters.AddWithValue("@role", cbRole.Text)
                cmd.Parameters.AddWithValue("@iduser", idUser)
                cmd.ExecuteNonQuery()
                MessageBox.Show("Pegawai berhasil diupdate!")
            Else
                ' INSERT baru
                Dim queryUser As String = "INSERT INTO user (username, pwd, role) VALUES (@uname, @pwd, @role)"
                cmd = New MySqlCommand(queryUser, cn)
                cmd.Parameters.AddWithValue("@uname", tbUname.Text)
                cmd.Parameters.AddWithValue("@pwd", tbPwd.Text)
                cmd.Parameters.AddWithValue("@role", cbRole.Text)
                cmd.ExecuteNonQuery()
                Dim idUser As Integer = CInt(cmd.LastInsertedId)

                Dim queryPeg As String = "INSERT INTO pegawai (id_pegawai, nm_pegawai, alamat, jns_kelamin, no_telp, id_user, tgl_masuk, jam_masuk) " &
                                         "VALUES (@id, @nm, @alamat, @jk, @telp, @iduser, @tgl, @jam)"
                cmd = New MySqlCommand(queryPeg, cn)
                AddParameters(cmd, tbKodePeg.Text, tbNmPeg.Text, tbAlamat.Text, jk, mtbTelp.Text, idUser, tanggal, jam)
                cmd.ExecuteNonQuery()
                MessageBox.Show("Pegawai berhasil ditambahkan!")
            End If

            ClearInputs()
            GenerateIDPegawai()
            LoadDataPegawai()
            isEdit = False
            mtbTelp.Focus()
        Catch ex As Exception
            MessageBox.Show("Error Simpan Pegawai: " & ex.Message)
        End Try
    End Sub

    ' ========== HAPUS ==========
    Private Sub btnHapus_Click(sender As Object, e As EventArgs) Handles btnHapus.Click
        If tbKodePeg.Text = "" Then
            MessageBox.Show("Pilih pegawai yang ingin dihapus!")
            Return
        End If
        If MessageBox.Show("Apakah Anda yakin ingin menghapus pegawai ini?", "Konfirmasi", MessageBoxButtons.YesNo, MessageBoxIcon.Question) = DialogResult.No Then
            Return
        End If

        Try
            Dim idUser As Integer = GetIDUser(tbUname.Text)
            Dim queryPeg As String = "DELETE FROM pegawai WHERE id_pegawai=@id"
            cmd = New MySqlCommand(queryPeg, cn)
            cmd.Parameters.AddWithValue("@id", tbKodePeg.Text)
            cmd.ExecuteNonQuery()

            Dim queryUser As String = "DELETE FROM user WHERE id_user=@iduser"
            cmd = New MySqlCommand(queryUser, cn)
            cmd.Parameters.AddWithValue("@iduser", idUser)
            cmd.ExecuteNonQuery()

            MessageBox.Show("Pegawai berhasil dihapus!")
            ClearInputs()
            LoadDataPegawai()
            GenerateIDPegawai()
            mtbTelp.Focus()
            isEdit = False
        Catch ex As Exception
            MessageBox.Show("Error Hapus Pegawai: " & ex.Message)
        End Try
    End Sub

    ' ========== BTN BARU ==========
    Private Sub btnBaru_Click(sender As Object, e As EventArgs) Handles btnBaru.Click
        ClearInputs()
        GenerateIDPegawai()
        isEdit = False
        mtbTelp.Focus()
    End Sub

    ' ========== GET ID USER ==========
    Private Function GetIDUser(username As String) As Integer
        Try
            Dim query As String = "SELECT id_user FROM user WHERE username=@username"
            cmd = New MySqlCommand(query, cn)
            cmd.Parameters.AddWithValue("@username", username)
            Dim result As Object = cmd.ExecuteScalar()
            If result IsNot Nothing Then Return CInt(result)
            Return 0
        Catch ex As Exception
            MessageBox.Show("Error GetIDUser: " & ex.Message)
            Return 0
        End Try
    End Function

    ' ========== CLEAR INPUT ==========
    Private Sub ClearInputs()
        mtbTelp.Clear()
        tbNmPeg.Clear()
        tbAlamat.Clear()
        tbUname.Clear()
        tbPwd.Clear()
        rbLaki.Checked = False
        rbPerempuan.Checked = False
        cbRole.SelectedIndex = 0
    End Sub

    ' ========== TABINDEX ==========
    Private Sub SetTabIndex()
        tbKodePeg.TabIndex = 0
        mtbTelp.TabIndex = 1
        tbNmPeg.TabIndex = 2
        cbRole.TabIndex = 3
        rbLaki.TabIndex = 4
        rbPerempuan.TabIndex = 5
        tbAlamat.TabIndex = 6
        tbUname.TabIndex = 7
        tbPwd.TabIndex = 8
        btnSimpan.TabIndex = 9
        btnBaru.TabIndex = 10
        btnHapus.TabIndex = 11
        btnBack.TabIndex = 12
        dgvPegawai.TabIndex = 13
    End Sub

    ' ========== SUB UNTUK ADD PARAMETER (REUSE) ==========
    Private Sub AddParameters(cmd As MySqlCommand, ParamArray values() As Object)
        cmd.Parameters.Clear()
        If values.Length > 0 Then cmd.Parameters.AddWithValue("@id", values(0))
        If values.Length > 1 Then cmd.Parameters.AddWithValue("@nm", values(1))
        If values.Length > 2 Then cmd.Parameters.AddWithValue("@alamat", values(2))
        If values.Length > 3 Then cmd.Parameters.AddWithValue("@jk", values(3))
        If values.Length > 4 Then cmd.Parameters.AddWithValue("@telp", values(4))
        If values.Length > 5 Then cmd.Parameters.AddWithValue("@iduser", values(5))
        If values.Length > 6 Then cmd.Parameters.AddWithValue("@tgl", values(6))
        If values.Length > 7 Then cmd.Parameters.AddWithValue("@jam", values(7))
    End Sub

    ' ======== BTN BACK ========
    Private Sub btnBack_Click(sender As Object, e As EventArgs) Handles btnBack.Click
        Dim fm As New FormMenuUtama()
        fm.roleUser = Me.roleUser
        fm.Show()
        Me.Close()
    End Sub
End Class

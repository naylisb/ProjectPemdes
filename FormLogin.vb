Imports System.Data.SqlClient
Imports MySql.Data.MySqlClient

Public Class FormLogin
    Dim cn As MySqlConnection
    Dim cmd As MySqlCommand
    Dim dr As MySqlDataReader
    Public Shared namaPegawai As String
    Public Shared userRole As String

    Private Sub btnLogin_Click(sender As Object, e As EventArgs) Handles btnLogin.Click
        Try
            cn = New MySqlConnection("server=localhost;user id=root;password=adelansb@2556_;database=hikmah")
            cn.Open()

            cmd = New MySqlCommand("SELECT * FROM user WHERE username=@user AND pwd=@pass", cn)
            cmd.Parameters.AddWithValue("@user", tbUname.Text)
            cmd.Parameters.AddWithValue("@pass", tbPwd.Text)

            dr = cmd.ExecuteReader()

            If dr.Read() Then
                Dim role As String = dr("role").ToString()
                namaPegawai = dr("username").ToString()
                userRole = role
                MessageBox.Show("Login berhasil sebagai " & role, "Sukses", MessageBoxButtons.OK, MessageBoxIcon.Information)

                Dim menuUtama As New FormMenuUtama()
                menuUtama.roleUser = role
                menuUtama.Show()
                Me.Hide()
            Else
                MessageBox.Show("Username atau Password salah!", "Login Gagal", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End If

            dr.Close()
            cn.Close()

        Catch ex As Exception
            MessageBox.Show("Terjadi kesalahan: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub
End Class

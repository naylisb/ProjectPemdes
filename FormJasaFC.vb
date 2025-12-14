Imports MySql.Data.MySqlClient

Public Class FormJasaFC
    Public roleUser As String
    Dim cn As New MySqlConnection("server=localhost;userid=root;password=adelansb@2556_;database=hikmah")
    Dim cmd As MySqlCommand
    Dim dr As MySqlDataReader
    Public FromTransaksi As Boolean = False

    Private isEntryMode As Boolean = False

    Private Sub FormJasaFC_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Try
            cn.Open()
            Me.KeyPreview = True
            cbSatuanJasa.Items.Clear()
            cbSatuanJasa.Items.AddRange(New String() {"jilid", "lembar"})
            LoadJenisJasa()
            LoadDataJasa()
            GenerateKodeJasa()
            Label8.Text = "0"   ' 0 = mode tambah
            isEntryMode = False

            If FromTransaksi Then
                tbKodeJasa.ReadOnly = True
                tbNmJasa.ReadOnly = True
                cbJenisJasa.Enabled = False
                cbSatuanJasa.Enabled = False
                tbHrgJasa.ReadOnly = True
                tbKet.ReadOnly = True
                btnBaru.Enabled = False
                btnHapus.Enabled = False
            End If

        Catch ex As Exception
            MessageBox.Show("Error: " & ex.Message)
        End Try

        Label8.Text = "0"   ' 0 = mode baru
    End Sub

    Private Sub FormJasaFC_KeyDown(sender As Object, e As KeyEventArgs) Handles Me.KeyDown
        ' ALT+LEFT for back (keamanan lama)
        If e.Alt AndAlso e.KeyCode = Keys.Left Then
            btnBack.PerformClick()
            Return
        End If

        ' Enter to start new (only when focus NOT already inside the input fields)
        If e.KeyCode = Keys.Enter Then
            Dim active = Me.ActiveControl

            Dim isInsideInputs As Boolean =
                (active Is tbNmJasa) OrElse (active Is cbJenisJasa) OrElse (active Is cbSatuanJasa) OrElse
                (active Is tbHrgJasa) OrElse (active Is tbKet)

            ' Jika saat ini fokus bukan di input dan bukan di tombol (mis. fokus di dgv atau form),
            ' maka pertama kali Enter kita anggap "mulai entry baru".
            If Not isInsideInputs AndAlso Not isEntryMode Then
                e.SuppressKeyPress = True
                ResetForm()
                Return
            End If
        End If

        If e.KeyCode = Keys.Enter AndAlso Me.ActiveControl Is btnHapus Then
            e.SuppressKeyPress = True
            btnHapus.PerformClick()
        End If
    End Sub

    Private Sub ResetForm()
        ' Clear fields (but keep tbKodeBrg updated)
        tbNmJasa.Clear()
        tbHrgJasa.Clear()
        tbKet.Clear()
        cbJenisJasa.Text = ""
        cbSatuanJasa.Text = ""

        GenerateKodeJasa()
        Label8.Text = "0"      ' mode insert
        isEntryMode = True

        tbNmJasa.Focus()
    End Sub

    Private Sub LoadJenisJasa()
        Try
            Dim query As String = "SELECT DISTINCT jns_jasa FROM jasa"
            cmd = New MySqlCommand(query, cn)
            dr = cmd.ExecuteReader()
            cbJenisJasa.Items.Clear()
            While dr.Read()
                cbJenisJasa.Items.Add(dr("jns_jasa").ToString())
            End While
            dr.Close()
        Catch ex As Exception
            MessageBox.Show("Load Jenis Jasa Error: " & ex.Message)
        End Try
    End Sub
    Private Sub LoadDataJasa()
        Try
            dgvJasa.Rows.Clear()
            Dim query As String = "SELECT id_jasa, nm_jasa, jns_jasa, satuan, hrg_jasa, ket FROM jasa"
            cmd = New MySqlCommand(query, cn)
            dr = cmd.ExecuteReader()
            While dr.Read()
                dgvJasa.Rows.Add(dr("id_jasa"), dr("nm_jasa"), dr("jns_jasa"), dr("satuan"), dr("hrg_jasa"), dr("ket"))
            End While
            dr.Close()
        Catch ex As Exception
            MessageBox.Show("Load Data Error: " & ex.Message)
        End Try
    End Sub

    Private Sub GenerateKodeJasa()
        Try
            Dim query As String = "SELECT MAX(CAST(SUBSTRING(id_jasa,2) AS UNSIGNED)) FROM jasa"
            Dim cmd2 As New MySqlCommand(query, cn)
            Dim result As Object = cmd2.ExecuteScalar()

            Dim nextNumber As Integer
            If IsDBNull(result) OrElse result Is Nothing Then
                nextNumber = 1
            Else
                nextNumber = CInt(result) + 1
            End If

            tbKodeJasa.Text = "J" & nextNumber.ToString("000")
        Catch ex As Exception
            MessageBox.Show("Error generate kode jasa: " & ex.Message)
        End Try
    End Sub

    Private Sub SetJasaParameters(cmd As MySqlCommand)
        cmd.Parameters.AddWithValue("@id", tbKodeJasa.Text)
        cmd.Parameters.AddWithValue("@nm", tbNmJasa.Text)
        cmd.Parameters.AddWithValue("@jns", cbJenisJasa.Text)
        cmd.Parameters.AddWithValue("@satuan", cbSatuanJasa.Text)
        cmd.Parameters.AddWithValue("@hrg", tbHrgJasa.Text)
        cmd.Parameters.AddWithValue("@ket", tbKet.Text)
    End Sub

    Private Sub btnBaru_Click(sender As Object, e As EventArgs) Handles btnBaru.Click
        If tbNmJasa.Text = "" Or cbJenisJasa.Text = "" Or cbSatuanJasa.Text = "" Then
            MessageBox.Show("Lengkapi data terlebih dahulu!")
            Return
        End If

        Try
            If Label8.Text = "0" Then
                Dim query As String = "INSERT INTO jasa (id_jasa, nm_jasa, jns_jasa, satuan, hrg_jasa, ket)" &
                    "VALUES(@id, @nm, @jns, @satuan, @hrg, @ket)"
                cmd = New MySqlCommand(query, cn)
                SetJasaParameters(cmd)
                cmd.ExecuteNonQuery()
                MessageBox.Show("Jasa berhasil ditambahkan!")
            ElseIf Label8.Text = "1" Then
                Dim query As String =
                    "UPDATE jasa SET nm_jasa=@nm, jns_jasa=@jns, satuan=@satuan, " &
                    "hrg_jasa=@hrg, ket=@ket WHERE id_jasa=@id"

                cmd = New MySqlCommand(query, cn)
                SetJasaParameters(cmd)
                cmd.ExecuteNonQuery()
                MessageBox.Show("Data berhasil diupdate!")
            End If

            LoadDataJasa()
            LoadJenisJasa()
            ResetForm()

            isEntryMode = False
            Label8.Text = "0"

            dgvJasa.Focus()

        Catch ex As Exception
            MessageBox.Show("Simpan Error: " & ex.Message)
        End Try
    End Sub

    Private Sub btnHapus_Click(sender As Object, e As EventArgs) Handles btnHapus.Click
        If tbKodeJasa.Text = "" Then
            MessageBox.Show("Pilih jasa yang ingin dihapus!")
            Return
        End If
        Try
            Dim query As String = "DELETE FROM jasa WHERE id_jasa=@id"
            cmd = New MySqlCommand(query, cn)
            cmd.Parameters.AddWithValue("@id", tbKodeJasa.Text)
            cmd.ExecuteNonQuery()

            MessageBox.Show("Data berhasil dihapus!")
            LoadDataJasa()
            LoadJenisJasa()
            GenerateKodeJasa()

            isEntryMode = False
            Label8.Text = "0"
            dgvJasa.Focus()
        Catch ex As Exception
            MessageBox.Show("Hapus Error: " & ex.Message)
        End Try
    End Sub

    Private Sub dgvJasa_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dgvJasa.CellClick
        If e.RowIndex < 0 Then Return
        Dim row = dgvJasa.Rows(e.RowIndex)

        If FromTransaksi Then
            Try
                Dim kode As String = row.Cells(0).Value.ToString()
                Dim nama As String = row.Cells(1).Value.ToString()
                Dim f As FormTransaksi = CType(Application.OpenForms("FormTransaksi"), FormTransaksi)
                If f IsNot Nothing Then
                    f.SetItemDariSearch("Jasa", kode, nama)
                End If
                Me.Close()
            Catch ex As Exception
                MessageBox.Show("Error memilih jasa: " & ex.Message)
            End Try
            Return
        End If
        tbKodeJasa.Text = row.Cells(0).Value.ToString()
        tbNmJasa.Text = row.Cells(1).Value.ToString()
        cbJenisJasa.Text = row.Cells(2).Value.ToString()
        cbSatuanJasa.Text = row.Cells(3).Value.ToString()
        tbHrgJasa.Text = row.Cells(4).Value.ToString()
        tbKet.Text = row.Cells(5).Value.ToString()
        Label8.Text = "1"
        tbNmJasa.Focus()
        isEntryMode = True
    End Sub

    Private Sub btnBack_Click(sender As Object, e As EventArgs) Handles btnBack.Click
        If FromTransaksi Then
            FormTransaksi.Show()
        Else
            Dim fm As New FormMenuUtama()
            fm.roleUser = Me.roleUser
            fm.Show()
        End If
        Me.Close()
    End Sub

    Private Sub SemuaField_KeyDown(sender As Object, e As KeyEventArgs) _
        Handles tbNmJasa.KeyDown, cbJenisJasa.KeyDown, cbSatuanJasa.KeyDown,
                tbHrgJasa.KeyDown, tbKet.KeyDown

        If e.KeyCode = Keys.Enter Then
            e.SuppressKeyPress = True

            If sender Is tbNmJasa Then
                cbJenisJasa.Focus()
            ElseIf sender Is cbJenisJasa Then
                cbSatuanJasa.Focus()
            ElseIf sender Is cbSatuanJasa Then
                tbHrgJasa.Focus()
            ElseIf sender Is tbHrgJasa Then
                tbKet.Focus()
            ElseIf sender Is tbKet Then
                If Label8.Text = "1" Then
                    btnHapus.Focus()
                Else
                    btnBaru.Focus()
                End If
            End If
        End If
    End Sub
End Class
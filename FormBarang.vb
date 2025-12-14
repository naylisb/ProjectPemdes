Imports MySql.Data.MySqlClient

Public Class FormBarang
    Public roleUser As String
    Dim cn As New MySqlConnection("server=localhost;userid=root;password=adelansb@2556_;database=hikmah")
    Dim cmd As MySqlCommand
    Dim dr As MySqlDataReader
    Public FromTransaksi As Boolean = False

    ' Internal flag: apakah user sedang dalam "mode baru / edit entry" yang dimulai dari Enter
    Private isEntryMode As Boolean = False

    '==========================================================
    ' FORM LOAD
    '==========================================================
    Private Sub FormBarang_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Try
            cn.Open()
            Me.KeyPreview = True

            cbSatuan.Items.Clear()
            cbSatuan.Items.AddRange(New String() {"pcs", "lembar", "pack"})

            LoadJenisBarang()
            LoadDataBarang()
            GenerateKodeBarang()

            ' default mode: bukan sedang mengisi entry
            isEntryMode = False

            If FromTransaksi Then
                tbKodeBrg.ReadOnly = True
                tbNmBrg.ReadOnly = True
                cbJenisBrg.Enabled = False
                cbSatuan.Enabled = False
                tbHrgBeli.ReadOnly = True
                tbHrgJual.ReadOnly = True
                tbStok.ReadOnly = True
                btnBaru.Enabled = False
                btnHapus.Enabled = False
            End If

        Catch ex As Exception
            MessageBox.Show("Error: " & ex.Message)
        End Try
    End Sub


    '==========================================================
    ' FORM KEYDOWN (shortcut Back & Start New via Enter)
    ' - If Enter pressed while focus is NOT in the input fields,
    '   we treat it as "Start New" (prepare input, focus tbNmBrg).
    '==========================================================
    Private Sub FormBarang_KeyDown(sender As Object, e As KeyEventArgs) Handles Me.KeyDown
        ' ALT+LEFT for back (keamanan lama)
        If e.Alt AndAlso e.KeyCode = Keys.Left Then
            btnBack.PerformClick()
            Return
        End If

        ' Enter to start new (only when focus NOT already inside the input fields)
        If e.KeyCode = Keys.Enter Then
            Dim active = Me.ActiveControl

            Dim isInsideInputs As Boolean =
                (active Is tbNmBrg) OrElse (active Is cbJenisBrg) OrElse (active Is cbSatuan) OrElse
                (active Is tbHrgBeli) OrElse (active Is tbHrgJual) OrElse (active Is tbStok)

            ' Jika saat ini fokus bukan di input dan bukan di tombol (mis. fokus di dgv atau form),
            ' maka pertama kali Enter kita anggap "mulai entry baru".
            If Not isInsideInputs AndAlso Not isEntryMode Then
                e.SuppressKeyPress = True
                PrepareForNewEntry()
                Return
            End If
        End If

        If e.KeyCode = Keys.Enter AndAlso Me.ActiveControl Is btnHapus Then
            e.SuppressKeyPress = True
            btnHapus.PerformClick()
        End If
    End Sub


    '==========================================================
    ' PREPARE NEW ENTRY (dipanggil ketika user tekan Enter pertama kali)
    ' - Clear fields, set Label9 ke "0", generate kode, fokus ke tbNmBrg
    ' - Set isEntryMode = True
    '==========================================================
    Private Sub PrepareForNewEntry()
        ' Clear fields (but keep tbKodeBrg updated)
        tbNmBrg.Clear()
        tbHrgBeli.Clear()
        tbHrgJual.Clear()
        tbStok.Clear()
        cbJenisBrg.Text = ""
        cbSatuan.Text = ""

        GenerateKodeBarang()
        Label9.Text = "0"      ' mode insert
        isEntryMode = True

        tbNmBrg.Focus()
    End Sub


    '==========================================================
    ' LOAD JENIS BARANG
    '==========================================================
    Private Sub LoadJenisBarang()
        Try
            Dim query As String = "SELECT DISTINCT jns_brg FROM barang"
            cmd = New MySqlCommand(query, cn)
            dr = cmd.ExecuteReader()
            cbJenisBrg.Items.Clear()
            While dr.Read()
                cbJenisBrg.Items.Add(dr("jns_brg").ToString())
            End While
            dr.Close()
        Catch ex As Exception
            MessageBox.Show("Load Jenis Barang Error: " & ex.Message)
        End Try
    End Sub


    '==========================================================
    ' LOAD DATA BARANG
    '==========================================================
    Private Sub LoadDataBarang()
        Try
            dgvBarang.Rows.Clear()
            Dim query As String = "SELECT id_barang, nm_barang, jns_brg, satuan, hrg_beli, hrg_jual, stok FROM barang"
            cmd = New MySqlCommand(query, cn)
            dr = cmd.ExecuteReader()
            While dr.Read()
                dgvBarang.Rows.Add(dr("id_barang"), dr("nm_barang"), dr("jns_brg"), dr("satuan"), dr("hrg_beli"), dr("hrg_jual"), dr("stok"))
            End While
            dr.Close()
        Catch ex As Exception
            MessageBox.Show("Load Data Error: " & ex.Message)
        End Try
    End Sub


    '==========================================================
    ' GENERATE KODE BARANG
    '==========================================================
    Private Sub GenerateKodeBarang()
        Try
            Dim query As String = "SELECT MAX(CAST(SUBSTRING(id_barang, 2) AS UNSIGNED)) FROM barang"
            Dim cmd2 As New MySqlCommand(query, cn)
            Dim result As Object = cmd2.ExecuteScalar()

            Dim nextNumber As Integer
            If IsDBNull(result) OrElse result Is Nothing Then
                nextNumber = 1
            Else
                nextNumber = CInt(result) + 1
            End If

            tbKodeBrg.Text = "B" & nextNumber.ToString("000")
        Catch ex As Exception
            MessageBox.Show("Error generate kode barang: " & ex.Message)
        End Try
    End Sub


    '==========================================================
    ' SET PARAMETER BARANG
    '==========================================================
    Private Sub SetBarangParameters(cmd As MySqlCommand)
        cmd.Parameters.AddWithValue("@id", tbKodeBrg.Text)
        cmd.Parameters.AddWithValue("@nm", tbNmBrg.Text)
        cmd.Parameters.AddWithValue("@jns", cbJenisBrg.Text)
        cmd.Parameters.AddWithValue("@satuan", cbSatuan.Text)
        cmd.Parameters.AddWithValue("@hb", tbHrgBeli.Text)
        cmd.Parameters.AddWithValue("@hj", tbHrgJual.Text)
        cmd.Parameters.AddWithValue("@stok", tbStok.Text)
    End Sub


    '==========================================================
    ' BTN BARU (sekarang berfungsi sebagai SAVE: insert/update)
    ' - Setelah save, refresh dgv and return to default state (focus dgv)
    '==========================================================
    Private Sub btnBaru_Click(sender As Object, e As EventArgs) Handles btnBaru.Click
        If tbNmBrg.Text = "" Or cbJenisBrg.Text = "" Or cbSatuan.Text = "" Then
            MessageBox.Show("Lengkapi data terlebih dahulu!")
            Return
        End If

        Try
            If Label9.Text = "0" Then
                Dim query As String = "INSERT INTO barang (id_barang, nm_barang, jns_brg, satuan, hrg_beli, hrg_jual, stok) " &
                                  "VALUES (@id,@nm,@jns,@satuan,@hb,@hj,@stok)"
                cmd = New MySqlCommand(query, cn)
                SetBarangParameters(cmd)
                cmd.ExecuteNonQuery()
                MessageBox.Show("Barang berhasil ditambahkan!")
            ElseIf Label9.Text = "1" Then
                Dim query As String = "UPDATE barang SET nm_barang=@nm, jns_brg=@jns, satuan=@satuan, hrg_beli=@hb, hrg_jual=@hj, stok=@stok " &
                                  "WHERE id_barang=@id"
                cmd = New MySqlCommand(query, cn)
                SetBarangParameters(cmd)
                cmd.ExecuteNonQuery()
                MessageBox.Show("Data berhasil diupdate!")
            End If

            LoadDataBarang()
            LoadJenisBarang()

            tbNmBrg.Clear()
            tbHrgBeli.Clear()
            tbHrgJual.Clear()
            tbStok.Clear()
            cbJenisBrg.Text = ""
            cbSatuan.Text = ""
            GenerateKodeBarang()

            isEntryMode = False
            Label9.Text = "0"

            dgvBarang.Focus()

        Catch ex As Exception
            MessageBox.Show("Simpan Error: " & ex.Message)
        End Try
    End Sub


    '==========================================================
    ' BTN HAPUS (tetap butuh klik row -> Tab -> Enter)
    '==========================================================
    Private Sub btnHapus_Click(sender As Object, e As EventArgs) Handles btnHapus.Click
        If tbKodeBrg.Text = "" Then
            MessageBox.Show("Pilih barang yang ingin dihapus!")
            Return
        End If
        Try
            Dim query As String = "DELETE FROM barang WHERE id_barang=@id"
            cmd = New MySqlCommand(query, cn)
            cmd.Parameters.AddWithValue("@id", tbKodeBrg.Text)
            cmd.ExecuteNonQuery()

            MessageBox.Show("Data berhasil dihapus!")
            LoadDataBarang()
            LoadJenisBarang()
            GenerateKodeBarang()

            isEntryMode = False
            Label9.Text = "0"
            dgvBarang.Focus()
        Catch ex As Exception
            MessageBox.Show("Hapus Error: " & ex.Message)
        End Try
    End Sub


    '==========================================================
    ' DGV CELLCLICK    
    '==========================================================
    Private Sub dgvBarang_CellClick(sender As Object, e As DataGridViewCellEventArgs) Handles dgvBarang.CellClick
        If e.RowIndex < 0 Then Return
        Dim row = dgvBarang.Rows(e.RowIndex)

        If FromTransaksi Then
            Try
                Dim kode As String = row.Cells(0).Value.ToString()
                Dim nama As String = row.Cells(1).Value.ToString()
                Dim f As FormTransaksi = CType(Application.OpenForms("FormTransaksi"), FormTransaksi)
                If f IsNot Nothing Then
                    f.SetItemDariSearch("Barang", kode, nama)
                End If
                Me.Close()
            Catch ex As Exception
                MessageBox.Show("Error memilih barang: " & ex.Message)
            End Try
            Return
        End If

        tbKodeBrg.Text = row.Cells(0).Value.ToString()
        tbNmBrg.Text = row.Cells(1).Value.ToString()
        cbJenisBrg.Text = row.Cells(2).Value.ToString()
        cbSatuan.Text = row.Cells(3).Value.ToString()
        tbHrgBeli.Text = row.Cells(4).Value.ToString()
        tbHrgJual.Text = row.Cells(5).Value.ToString()
        tbStok.Text = row.Cells(6).Value.ToString()
        Label9.Text = "1"

        tbNmBrg.Focus()
        isEntryMode = True
    End Sub


    '==========================================================
    ' BUTTON BACK
    '==========================================================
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
        Handles tbNmBrg.KeyDown, cbJenisBrg.KeyDown, cbSatuan.KeyDown,
                tbHrgBeli.KeyDown, tbHrgJual.KeyDown, tbStok.KeyDown

        If e.KeyCode = Keys.Enter Then
            e.SuppressKeyPress = True

            If sender Is tbNmBrg Then
                cbJenisBrg.Focus()
            ElseIf sender Is cbJenisBrg Then
                cbSatuan.Focus()
            ElseIf sender Is cbSatuan Then
                tbHrgBeli.Focus()
            ElseIf sender Is tbHrgBeli Then
                tbHrgJual.Focus()
            ElseIf sender Is tbHrgJual Then
                tbStok.Focus()
            ElseIf sender Is tbStok Then
                If Label9.Text = "1" Then
                    btnHapus.Focus()
                Else
                    btnBaru.Focus()
                End If
            End If
        End If
    End Sub

End Class
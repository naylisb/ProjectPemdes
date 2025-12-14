Imports MySql.Data.MySqlClient
Imports System.Globalization

Public Class FormTransaksi
    Private dsTrans As New dsTrans()
    Public roleUser As String
    Dim conn As New MySqlConnection("server=localhost;userid=root;password=adelansb@2556_;database=hikmah")
    Dim cmd As MySqlCommand

    Private jenisList As New Dictionary(Of String, String)
    Private totalSemua As Long = 0
    Private selectedKode As String = ""
    Private selectedNama As String = ""
    Private selectedJenis As String = ""

    Private Sub FormTransaksi_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Me.KeyPreview = True

        ' --- Koneksi Database ---
        Try
            If conn.State = ConnectionState.Closed Then conn.Open()
        Catch ex As Exception
            MessageBox.Show("Gagal koneksi DB: " & ex.Message)
            Return
        End Try

        ' --- Setup Awal Form ---
        cbJenis.Items.Clear()
        cbJenis.Items.Add("Barang")
        cbJenis.Items.Add("Jasa")
        nudqty.Minimum = 1
        nudqty.Value = 1
        txtKasir.Text = FormLogin.namaPegawai
        DateTimePicker.Value = Date.Now

        ' --- Setup DataGridView ---
        ' Pastikan kolom No, Kode, Nama, Harga, Qty, Subtotal sudah ada di Designer
        If dgvTransaksi.Columns.Count = 6 Then
            dgvTransaksi.Columns(3).DefaultCellStyle.Format = "N0" ' Harga
            dgvTransaksi.Columns(3).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
            dgvTransaksi.Columns(4).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
            dgvTransaksi.Columns(5).DefaultCellStyle.Format = "N0" ' Subtotal
            dgvTransaksi.Columns(5).DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
        End If

        ' --- Timer Jam ---
        Timer1.Interval = 1000
        Timer1.Enabled = True
        txtJam.Text = Date.Now.ToString("HH:mm:ss")

        ' --- Load Data ke Dataset dsTrans ---
        Try

            ' Transaksi
            Dim daTrans As New MySqlDataAdapter("SELECT * FROM transaksi", conn)
            daTrans.Fill(dsTrans.transaksi)

            ' Detail Transaksi
            Dim daDetail As New MySqlDataAdapter("SELECT * FROM detail_transaksi", conn)
            daDetail.Fill(dsTrans.detail_transaksi)
        Catch ex As Exception
            MessageBox.Show("Gagal load data ke dataset: " & ex.Message)
        End Try

        ' --- Hitung & Update UI ---
        UpdateJumlahItemLabel() ' update label jumlah item
        HitungTotal()           ' update total transaksi
        AutoNota()              ' generate nomor nota otomatis
    End Sub

    ' ===================== TIMER =====================
    Private Sub Timer1_Tick(sender As Object, e As EventArgs) Handles Timer1.Tick
        txtJam.Text = Date.Now.ToString("HH:mm:ss")
    End Sub

    ' ===================== AUTO NOTA =====================
    Sub AutoNota()
        Try
            Dim tahun As String = Date.Now.ToString("yy")
            Dim bulan As String = Date.Now.ToString("MM")
            Dim urutan As Integer = 1

            Dim query As String = "SELECT COUNT(*) FROM transaksi WHERE MONTH(tanggal)=MONTH(CURDATE()) AND YEAR(tanggal)=YEAR(CURDATE())"
            Using c As New MySqlCommand(query, conn)
                urutan = CInt(c.ExecuteScalar()) + 1
            End Using

            txtNota.Text = "JLC-" & tahun & "-" & bulan & "-" & urutan.ToString("D5")
        Catch ex As Exception
            txtNota.Text = "JLC-" & Date.Now.ToString("yy-MM") & "-00001"
        End Try
    End Sub

    ' ===================== BTN CARI (gabungan) =====================
    Private Sub btnCari_Click(sender As Object, e As EventArgs) Handles btnCari.Click
        If String.IsNullOrWhiteSpace(cbJenis.Text) Then
            MessageBox.Show("Pilih jenis item terlebih dahulu (Barang / Jasa).", "Info", MessageBoxButtons.OK, MessageBoxIcon.Information)
            cbJenis.Focus()
            Return
        End If

        Try
            If cbJenis.Text = "Barang" Then
                Dim f As New FormBarang()
                f.FromTransaksi = True
                ' Open modal: FormBarang will call SetItemDariSearch on selection
                f.ShowDialog()
            Else
                Dim f As New FormJasaFC()
                f.FromTransaksi = True
                f.ShowDialog()
            End If
            ' After dialog closes, FormBarang/FormJasaFC should have called SetItemDariSearch(...)
            ' which sets selectedKode/selectedNama/selectedJenis and fills txtKodeItem/txtNamaItem/nudQty
        Catch ex As Exception
            MessageBox.Show("Error open search form: " & ex.Message)
        End Try
    End Sub

    ' ===================== METHOD DIPANGGIL DARI SEARCH FORM =====================
    ' Hanya set field input (jenis, kode, nama, qty). Harga TIDAK ditampilkan.
    Public Sub SetItemDariSearch(jenis As String, kode As String, nama As String)
        selectedJenis = jenis
        selectedKode = kode
        selectedNama = nama

        cbJenis.Text = jenis
        txtKodeItem.Text = kode
        txtNamaItem.Text = nama
        nudqty.Value = 1
        txtKodeItem.Focus()
    End Sub

    ' ===================== BTN TAMBAH =====================
    Private Sub btnTambah_Click(sender As Object, e As EventArgs) Handles btnTambah.Click
        If String.IsNullOrWhiteSpace(cbJenis.Text) OrElse String.IsNullOrWhiteSpace(txtKodeItem.Text) OrElse String.IsNullOrWhiteSpace(txtNamaItem.Text) Then
            MessageBox.Show("Lengkapi input item (jenis, kode, nama).", "Peringatan", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Dim kode As String = txtKodeItem.Text.Trim()
        Dim nama As String = txtNamaItem.Text.Trim()
        Dim qty As Integer = CInt(nudqty.Value)
        Dim hargaLong As Long = 0

        ' Ambil harga dari DB sesuai jenis
        Try
            If conn.State = ConnectionState.Closed Then conn.Open()

            If cbJenis.Text = "Barang" Then
                cmd = New MySqlCommand("SELECT hrg_jual FROM barang WHERE id_barang=@id LIMIT 1", conn)
                cmd.Parameters.AddWithValue("@id", kode)
                Dim r = cmd.ExecuteScalar()
                If r IsNot Nothing AndAlso Not IsDBNull(r) Then hargaLong = CLng(r)
            Else
                cmd = New MySqlCommand("SELECT hrg_jasa FROM jasa WHERE id_jasa=@id LIMIT 1", conn)
                cmd.Parameters.AddWithValue("@id", kode)
                Dim r = cmd.ExecuteScalar()
                If r IsNot Nothing AndAlso Not IsDBNull(r) Then hargaLong = CLng(r)
            End If
        Catch ex As Exception
            MessageBox.Show("Gagal ambil harga: " & ex.Message)
            Return
        Finally
            If conn.State = ConnectionState.Open Then conn.Close()
        End Try

        If hargaLong <= 0 Then
            MessageBox.Show("Harga item tidak ditemukan atau bernilai 0.", "Peringatan", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        Dim subtotal As Long = CLng(qty) * hargaLong
        Dim nomor As Integer = dgvTransaksi.Rows.Cast(Of DataGridViewRow)().Count(Function(r) Not r.IsNewRow) + 1

        ' --- Tambah baris ke dgv ---
        dgvTransaksi.Rows.Add(nomor, kode, nama, hargaLong, qty, subtotal)

        ' --- Simpan jenis ke dictionary menggunakan kode sebagai key ---
        jenisList(kode) = cbJenis.Text

        ' --- Reset input ---
        cbJenis.Text = ""
        txtKodeItem.Clear()
        txtNamaItem.Clear()
        nudqty.Value = 1

        HitungTotal()
        UpdateJumlahItemLabel()
    End Sub

    ' ===================== HITUNG TOTAL =====================
    Sub HitungTotal()
        totalSemua = 0
        For Each row As DataGridViewRow In dgvTransaksi.Rows
            If Not row.IsNewRow AndAlso row.Cells(5).Value IsNot Nothing Then
                totalSemua += CLng(row.Cells(5).Value)
            End If
        Next
        txtTotal.Text = totalSemua.ToString("N0")
    End Sub

    ' ===================== HAPUS ITEM =====================
    Private Sub btnHapus_Click(sender As Object, e As EventArgs) Handles btnHapus.Click
        If dgvTransaksi.SelectedCells.Count = 0 Then
            MessageBox.Show("Pilih baris yang ingin dihapus.", "Info", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Return
        End If

        Dim idx As Integer = dgvTransaksi.SelectedCells(0).RowIndex
        If MessageBox.Show("Yakin hapus item ini?", "Konfirmasi", MessageBoxButtons.YesNo, MessageBoxIcon.Question) = DialogResult.Yes Then
            If idx >= 0 AndAlso idx < dgvTransaksi.Rows.Count Then
                dgvTransaksi.Rows.RemoveAt(idx)
                ' Re-number rows
                Dim no As Integer = 1
                For Each r As DataGridViewRow In dgvTransaksi.Rows
                    If Not r.IsNewRow Then
                        r.Cells(0).Value = no
                        no += 1
                    End If
                Next
                HitungTotal()
                UpdateJumlahItemLabel()
            End If
        End If
    End Sub

    ' ===================== UPDATE JUMLAH ITEM LABEL =====================
    Private Sub UpdateJumlahItemLabel()
        Dim cnt As Integer = dgvTransaksi.Rows.Cast(Of DataGridViewRow)().Count(Function(r) Not r.IsNewRow)
        jmlhItem.Text = cnt.ToString()
    End Sub

    ' ===================== BAYAR & KEMBALIAN =====================
    Private Sub txtBayar_TextChanged(sender As Object, e As EventArgs) Handles txtBayar.TextChanged
        If String.IsNullOrWhiteSpace(txtBayar.Text) Then
            txtKembalian.Text = ""
            Return
        End If

        Dim bayarVal As Long = 0
        Dim parsed As Boolean = Long.TryParse(txtBayar.Text.Replace(".", ""), Nothing)
        ' use Decimal.TryParse with culture if input may have separators
        Dim bayarDec As Decimal
        If Decimal.TryParse(txtBayar.Text, NumberStyles.Any, CultureInfo.GetCultureInfo("id-ID"), bayarDec) Then
            bayarVal = CLng(bayarDec)
        Else
            If Long.TryParse(txtBayar.Text.Replace(".", ""), bayarVal) = False Then
                txtKembalian.Text = ""
                Return
            End If
        End If

        Dim kembali As Long = bayarVal - totalSemua
        txtKembalian.Text = If(kembali >= 0, kembali.ToString("N0"), "0")
    End Sub

    ' ===================== DOUBLE CLICK DATA GRID =====================
    Private Sub dgvTransaksi_CellDoubleClick(sender As Object, e As DataGridViewCellEventArgs) Handles dgvTransaksi.CellDoubleClick
        If e.RowIndex < 0 Then Return

        Dim row As DataGridViewRow = dgvTransaksi.Rows(e.RowIndex)
        Dim kode As String = row.Cells(1).Value.ToString()

        ' --- Ambil data dari baris ---
        txtKodeItem.Text = kode
        txtNamaItem.Text = row.Cells(2).Value.ToString()

        Dim qtyVal As Integer = 1
        If row.Cells(4).Value IsNot Nothing Then Integer.TryParse(row.Cells(4).Value.ToString(), qtyVal)
        nudqty.Value = Math.Min(Math.Max(qtyVal, nudqty.Minimum), nudqty.Maximum)

        ' --- Ambil jenis dari dictionary ---
        If jenisList.ContainsKey(kode) Then
            cbJenis.Text = jenisList(kode)
        Else
            cbJenis.Text = ""
        End If

        ' --- Hapus baris dari dgv sementara (biar bisa update di urutan terakhir) ---
        dgvTransaksi.Rows.RemoveAt(e.RowIndex)

        ' --- Fokus ke qty untuk langsung edit ---
        nudqty.Focus()

        ' --- Update nomor baris di dgv ---
        Dim no As Integer = 1
        For Each r As DataGridViewRow In dgvTransaksi.Rows
            If Not r.IsNewRow Then
                r.Cells(0).Value = no
                no += 1
            End If
        Next

        HitungTotal()
        UpdateJumlahItemLabel()
    End Sub

    ' ===================== SIMPAN TRANSAKSI (MASTER + DETAIL) =====================
    Private Sub btnSimpan_Click(sender As Object, e As EventArgs) Handles btnSimpan.Click
        ' --- Cek apakah ada item di DataGridView ---
        If dgvTransaksi.Rows.Cast(Of DataGridViewRow)().All(Function(r) r.IsNewRow) Then
            MessageBox.Show("Tidak ada item untuk disimpan.", "Info", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Return
        End If

        Try
            ' --- Buka koneksi jika belum ---
            If conn.State = ConnectionState.Closed Then conn.Open()

            ' --- Insert master transaksi ---
            Dim qMaster As String = "INSERT INTO transaksi(nota, tanggal, jam, kasir, total, bayar, kembalian) " &
                                "VALUES (@nota, @tanggal, @jam, @kasir, @total, @bayar, @kembalian)"
            Using cmdMaster As New MySqlCommand(qMaster, conn)
                cmdMaster.Parameters.AddWithValue("@nota", txtNota.Text)
                cmdMaster.Parameters.AddWithValue("@tanggal", DateTime.Now.Date)
                cmdMaster.Parameters.AddWithValue("@jam", DateTime.Now.TimeOfDay) ' TimeSpan untuk DB TIME
                cmdMaster.Parameters.AddWithValue("@kasir", txtKasir.Text)
                cmdMaster.Parameters.AddWithValue("@total", totalSemua)

                ' Parsing bayar & kembalian
                Dim bayarVal As Long = 0
                Long.TryParse(txtBayar.Text.Replace(".", ""), bayarVal)
                Dim kembaliVal As Long = 0
                Long.TryParse(txtKembalian.Text.Replace(".", ""), kembaliVal)

                cmdMaster.Parameters.AddWithValue("@bayar", bayarVal)
                cmdMaster.Parameters.AddWithValue("@kembalian", kembaliVal)

                cmdMaster.ExecuteNonQuery()
            End Using

            ' --- Insert detail transaksi ---
            For Each row As DataGridViewRow In dgvTransaksi.Rows
                If row.IsNewRow Then Continue For

                Dim qDetail As String = "INSERT INTO detail_transaksi(nota, kode_item, nama_item, harga, qty, subtotal) " &
                                    "VALUES (@nota, @kode, @nama, @harga, @qty, @subtotal)"
                Using cmdDetail As New MySqlCommand(qDetail, conn)
                    cmdDetail.Parameters.AddWithValue("@nota", txtNota.Text)
                    cmdDetail.Parameters.AddWithValue("@kode", row.Cells(1).Value.ToString())
                    cmdDetail.Parameters.AddWithValue("@nama", row.Cells(2).Value.ToString())
                    cmdDetail.Parameters.AddWithValue("@harga", CLng(row.Cells(3).Value))
                    cmdDetail.Parameters.AddWithValue("@qty", CInt(row.Cells(4).Value))
                    cmdDetail.Parameters.AddWithValue("@subtotal", CLng(row.Cells(5).Value))
                    cmdDetail.ExecuteNonQuery()
                End Using
            Next

            ' --- Tambahkan transaksi ke dataset dsTrans ---
            Dim newTrans As dsTrans.transaksiRow = dsTrans.transaksi.NewtransaksiRow()
            newTrans.nota = txtNota.Text
            newTrans.tanggal = DateTime.Now.Date
            newTrans.jam = DateTime.Now.TimeOfDay ' TimeSpan sesuai dataset
            newTrans.kasir = txtKasir.Text
            newTrans.total = totalSemua

            Dim bayarDS As Long = 0
            Long.TryParse(txtBayar.Text.Replace(".", ""), bayarDS)
            Dim kembaliDS As Long = 0
            Long.TryParse(txtKembalian.Text.Replace(".", ""), kembaliDS)

            newTrans.bayar = bayarDS
            newTrans.kembalian = kembaliDS
            dsTrans.transaksi.Rows.Add(newTrans)

            For Each row As DataGridViewRow In dgvTransaksi.Rows
                If row.IsNewRow Then Continue For
                Dim newDetail As dsTrans.detail_transaksiRow = dsTrans.detail_transaksi.Newdetail_transaksiRow()
                newDetail.nota = txtNota.Text
                newDetail.kode_item = row.Cells(1).Value.ToString()
                newDetail.nama_item = row.Cells(2).Value.ToString()
                newDetail.harga = CLng(row.Cells(3).Value)
                newDetail.qty = CInt(row.Cells(4).Value)
                newDetail.subtotal = CLng(row.Cells(5).Value)
                dsTrans.detail_transaksi.Rows.Add(newDetail)
            Next

            ' --- Sukses ---
            MessageBox.Show("Transaksi berhasil disimpan!", "Sukses", MessageBoxButtons.OK, MessageBoxIcon.Information)

            ' --- Reset Form ---
            dgvTransaksi.Rows.Clear()
            HitungTotal()
            UpdateJumlahItemLabel()
            AutoNota()
            txtBayar.Text = ""
            txtKembalian.Text = ""

            ' --- Buka FormNota jika mau ---
            'Dim frmNota As New FormNota()
            'frmNota.notaId = txtNota.Text
            'frmNota.ShowDialog()

        Catch ex As Exception
            MessageBox.Show("Gagal menyimpan transaksi: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        Finally
            If conn.State = ConnectionState.Open Then conn.Close()
        End Try
    End Sub

    ' ===================== CETAK (placeholder) =====================
    Private Sub btnCetak_Click(sender As Object, e As EventArgs) Handles btnCetak.Click
        Dim frmNota As New FormNota()
        frmNota.ShowDialog()
    End Sub

    ' ===================== KELUAR =====================
    Private Sub btnKeluar_Click(sender As Object, e As EventArgs) Handles btnKeluar.Click
        If MessageBox.Show("Keluar aplikasi?", "Konfirmasi", MessageBoxButtons.YesNo, MessageBoxIcon.Question) = DialogResult.Yes Then
            Me.Close()
        End If
    End Sub

    ' ===================== SHORTCUT ENTER BEHAVIOUR =====================
    Private Sub FormTransaksi_KeyDown(sender As Object, e As KeyEventArgs) Handles Me.KeyDown
        If e.Alt AndAlso e.KeyCode = Keys.Left Then
            btnBack.PerformClick()
            Return
        End If

        If e.KeyCode = Keys.Enter Then
            e.SuppressKeyPress = True
            If cbJenis.Focused Then
                btnCari.Focus()
            ElseIf txtKodeItem.Focused Then
                txtNamaItem.Focus()
            ElseIf txtNamaItem.Focused Then
                nudqty.Focus()
            ElseIf nudqty.Focused Then
                btnTambah.PerformClick()
            End If
        End If
    End Sub

    Private Sub btnBack_Click(sender As Object, e As EventArgs) Handles btnBack.Click
        Dim fm As New FormMenuUtama()
        fm.roleUser = Me.roleUser
        fm.Show()
        Me.Close()
    End Sub
End Class
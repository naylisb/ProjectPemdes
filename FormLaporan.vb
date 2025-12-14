Imports MySql.Data.MySqlClient

Public Class formLaporan

    Dim cn As New MySqlConnection("server=localhost;userid=root;password=adelansb@2556_;database=hikmah")
    Dim cm As MySqlCommand
    Dim dr As MySqlDataReader

    Private Sub formLaporan_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Me.KeyPreview = True

        dtpAwal.Value = Date.Today
        dtpAkhir.Value = Date.Today

        cbJenis.Items.Clear()
        cbJenis.Items.Add("Semua")
        cbJenis.Items.Add("Barang")
        cbJenis.Items.Add("Jasa")
        cbJenis.SelectedIndex = 0

        LoadDataAwal()

        dgvLaporan.Columns(1).DefaultCellStyle.Format = "dd-MM-yyyy" ' Tanggal
        dgvLaporan.Columns(5).DefaultCellStyle.Format = "N0"          ' Harga
        dgvLaporan.Columns(6).DefaultCellStyle.Format = "N0"          ' Subtotal
    End Sub

    ' ======================================
    ' LOAD DATA AWAL
    ' ======================================
    Sub LoadDataAwal()
        Try
            cn.Open()
            dgvLaporan.Rows.Clear()

            cm = cn.CreateCommand()
            cm.CommandText =
                "SELECT 
                    dt.nota,
                    DATE(t.tanggal),
                    dt.kode_item,
                    dt.nama_item,
                    dt.qty,
                    dt.harga,
                    dt.subtotal,
                    CASE 
                        WHEN dt.kode_item LIKE 'B%' THEN 'Barang'
                        WHEN dt.kode_item LIKE 'J%' THEN 'Jasa'
                        ELSE 'Lainnya'
                    END AS jenis_item
                FROM detail_transaksi dt
                INNER JOIN transaksi t ON dt.nota = t.nota
                ORDER BY t.tanggal DESC"

            dr = cm.ExecuteReader()

            While dr.Read()
                TambahRow(dr)
            End While

            HitungTotal()

        Catch ex As Exception
            MessageBox.Show("Error load data: " & ex.Message)
        Finally
            If dr IsNot Nothing Then dr.Close()
            cn.Close()
        End Try
    End Sub

    ' ======================================
    ' BTN CARI (FILTER)
    ' ======================================
    Private Sub btnCari_Click(sender As Object, e As EventArgs) Handles btnCari.Click
        Try
            cn.Open()
            dgvLaporan.Rows.Clear()

            cm = cn.CreateCommand()
            cm.CommandText =
                "SELECT 
                    dt.nota,
                    DATE(t.tanggal),
                    dt.kode_item,
                    dt.nama_item,
                    dt.qty,
                    dt.harga,
                    dt.subtotal,
                    CASE 
                        WHEN dt.kode_item LIKE 'B%' THEN 'Barang'
                        WHEN dt.kode_item LIKE 'J%' THEN 'Jasa'
                        ELSE 'Lainnya'
                    END AS jenis_item
                FROM detail_transaksi dt
                INNER JOIN transaksi t ON dt.nota = t.nota
                WHERE DATE(t.tanggal) BETWEEN '" &
                Format(dtpAwal.Value, "yyyy-MM-dd") & "' AND '" &
                Format(dtpAkhir.Value, "yyyy-MM-dd") & "'"

            If cbJenis.Text = "Barang" Then
                cm.CommandText &= " AND dt.kode_item LIKE 'B%'"
            ElseIf cbJenis.Text = "Jasa" Then
                cm.CommandText &= " AND dt.kode_item LIKE 'J%'"
            End If

            cm.CommandText &= " ORDER BY t.tanggal DESC"

            dr = cm.ExecuteReader()

            While dr.Read()
                TambahRow(dr)
            End While

            HitungTotal()

            If dgvLaporan.Rows.Count = 0 Then
                MessageBox.Show("Data tidak ditemukan")
            End If

        Catch ex As Exception
            MessageBox.Show("Error filter: " & ex.Message)
        Finally
            If dr IsNot Nothing Then dr.Close()
            cn.Close()
        End Try
    End Sub

    ' ======================================
    ' FUNGSI TAMBAH ROW (ANTI KEBOLAK-BALIK)
    ' ======================================
    Sub TambahRow(dr As MySqlDataReader)
        dgvLaporan.Rows.Add()
        Dim i As Integer = dgvLaporan.Rows.Count - 1

        dgvLaporan.Rows(i).Cells(0).Value = dr.Item(0) ' Nota
        dgvLaporan.Rows(i).Cells(1).Value = Convert.ToDateTime(dr.Item(1))
        dgvLaporan.Rows(i).Cells(2).Value = dr.Item(2) ' Kode
        dgvLaporan.Rows(i).Cells(3).Value = dr.Item(3) ' Nama
        dgvLaporan.Rows(i).Cells(4).Value = dr.Item(4) ' Qty
        dgvLaporan.Rows(i).Cells(5).Value = dr.Item(5) ' Harga
        dgvLaporan.Rows(i).Cells(6).Value = dr.Item(6) ' Subtotal
        dgvLaporan.Rows(i).Cells(7).Value = dr.Item(7) ' Jenis Item
    End Sub

    ' ======================================
    ' HITUNG TOTAL PENDAPATAN (DARI DGV)
    ' ======================================
    Sub HitungTotal()
        Dim total As Decimal = 0

        For Each row As DataGridViewRow In dgvLaporan.Rows
            If row.Cells(6).Value IsNot Nothing Then
                total += Convert.ToDecimal(row.Cells(6).Value)
            End If
        Next

        tbTotal.Text = total.ToString("N0")
    End Sub

    ' ======================================
    ' CLEAR
    ' ======================================
    Private Sub btnClear_Click(sender As Object, e As EventArgs) Handles btnClear.Click
        dtpAwal.Value = Date.Today
        dtpAkhir.Value = Date.Today
        cbJenis.SelectedIndex = 0
        LoadDataAwal()
    End Sub

    ' ======================================
    ' BACK + SHORTCUT
    ' ======================================
    Private Sub btnBack_Click(sender As Object, e As EventArgs) Handles btnBack.Click
        FormMenuUtama.Show()
        Me.Close()
    End Sub

    Private Sub formLaporan_KeyDown(sender As Object, e As KeyEventArgs) Handles Me.KeyDown
        If e.Alt AndAlso e.KeyCode = Keys.Left Then
            FormMenuUtama.Show()
            Me.Close()
        End If
    End Sub

    Private Sub btnCetak_Click(sender As Object, e As EventArgs) Handles btnCetak.Click
        If dgvLaporan.Rows.Count = 0 Then
            MessageBox.Show("Tidak ada data untuk dicetak")
            Exit Sub
        End If

        ' =========================
        ' SIAPKAN DATATABLE
        ' =========================
        Dim dt As New DataTable
        dt.Columns.Add("nota")
        dt.Columns.Add("tgl", GetType(String))
        dt.Columns.Add("kode_item")
        dt.Columns.Add("nama_item")
        dt.Columns.Add("qty")
        dt.Columns.Add("harga")
        dt.Columns.Add("subtotal")
        dt.Columns.Add("jenis_item")

        Dim totalPendapatan As Decimal = 0

        For Each rowDGV As DataGridViewRow In dgvLaporan.Rows
            If rowDGV.IsNewRow Then Continue For

            Dim row As DataRow = dt.NewRow()
            row("nota") = rowDGV.Cells(0).Value
            row("tgl") = rowDGV.Cells(1).Value
            row("kode_item") = rowDGV.Cells(2).Value
            row("nama_item") = rowDGV.Cells(3).Value
            row("qty") = rowDGV.Cells(4).Value
            row("harga") = rowDGV.Cells(5).Value
            row("subtotal") = rowDGV.Cells(6).Value
            row("jenis_item") = rowDGV.Cells(7).Value

            totalPendapatan += Convert.ToDecimal(rowDGV.Cells(6).Value)

            dt.Rows.Add(row)
        Next

        ' =========================
        ' PARAMETER
        ' =========================
        Dim periode As String =
            Format(dtpAwal.Value, "dd-MM-yyyy") & " s/d " &
            Format(dtpAkhir.Value, "dd-MM-yyyy")

        Dim jenis As String = cbJenis.Text
        Dim total As String = Format(totalPendapatan, "N0")

        ' =========================
        ' TAMPILKAN REPORT
        ' =========================
        Dim frm As New formLaporanView
        frm.SetData(dt, periode, jenis, total)
        frm.ShowDialog()
    End Sub
End Class
Public Class formLaporanView
    ' CrystalReportViewer di form diberi nama CrystalReportViewer1

    Public Sub SetData(dt As DataTable, periode As String, jenis As String, total As String)
        Try
            Dim rpt As New Laporan() ' Laporan.rpt

            rpt.SetDataSource(dt)
            rpt.SetParameterValue("pTanggal", periode)
            rpt.SetParameterValue("pJenis", jenis)
            rpt.SetParameterValue("pTotal", total)

            CrystalReportViewer1.ReportSource = rpt
            CrystalReportViewer1.Refresh()

        Catch ex As Exception
            MessageBox.Show("Gagal menampilkan laporan: " & ex.Message,
                            "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub
End Class
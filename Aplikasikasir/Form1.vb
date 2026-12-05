Imports MySql.Data.MySqlClient

Public Class Form1
    Dim pnlHeader As New Panel
    Dim lblJudul As New Label
    Dim grpInput As New GroupBox

    Dim lbl1 As New Label
    Dim lbl2 As New Label
    Dim lbl3 As New Label
    Dim lbl4 As New Label

    Dim txtKode As New TextBox
    Dim txtNama As New TextBox
    Dim txtHarga As New TextBox
    Dim txtStok As New TextBox

    Dim btnSimpan As New Button
    Dim btnUbah As New Button
    Dim btnHapus As New Button
    Dim btnReset As New Button

    Dim dgvData As New DataGridView

    Dim strKoneksi As String = "server=localhost;user id=root;password=;database=db_toko"
    Dim conn As MySqlConnection
    Dim cmd As MySqlCommand
    Dim da As MySqlDataAdapter
    Dim dt As DataTable

    Private Sub Form1_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        AturDesain()
        MuatData()
    End Sub

    Sub AturDesain()
        Me.Text = "Sistem Informasi Inventaris Barang"
        Me.Width = 720
        Me.Height = 540
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.BackColor = Color.WhiteSmoke
        Me.FormBorderStyle = FormBorderStyle.FixedSingle
        Me.MaximizeBox = False
        Me.Font = New Font("Segoe UI", 9.5F, FontStyle.Regular)

        pnlHeader.Dock = DockStyle.Top
        pnlHeader.Height = 55
        pnlHeader.BackColor = Color.FromArgb(41, 68, 97)

        lblJudul.Text = "DATA MASTER BARANG"
        lblJudul.ForeColor = Color.White
        lblJudul.Font = New Font("Segoe UI", 13.0F, FontStyle.Bold)
        lblJudul.AutoSize = True
        lblJudul.Location = New Point(20, 15)
        pnlHeader.Controls.Add(lblJudul)

        grpInput.Text = "Input Data Barang"
        grpInput.Location = New Point(20, 70)
        grpInput.Width = 665
        grpInput.Height = 165
        grpInput.BackColor = Color.White

        lbl1.Text = "Kode Barang"
        lbl1.Location = New Point(20, 32)
        lbl1.AutoSize = True

        txtKode.Location = New Point(125, 29)
        txtKode.Width = 170

        lbl2.Text = "Nama Barang"
        lbl2.Location = New Point(20, 70)
        lbl2.AutoSize = True

        txtNama.Location = New Point(125, 67)
        txtNama.Width = 210

        lbl3.Text = "Harga (Rp)"
        lbl3.Location = New Point(370, 32)
        lbl3.AutoSize = True

        txtHarga.Location = New Point(460, 29)
        txtHarga.Width = 175

        lbl4.Text = "Jumlah Stok"
        lbl4.Location = New Point(370, 70)
        lbl4.AutoSize = True

        txtStok.Location = New Point(460, 67)
        txtStok.Width = 110

        AturGayaTombol(btnSimpan, "Simpan", New Point(125, 112), Color.FromArgb(46, 139, 87))
        AturGayaTombol(btnUbah, "Ubah", New Point(225, 112), Color.FromArgb(52, 116, 180))
        AturGayaTombol(btnHapus, "Hapus", New Point(325, 112), Color.FromArgb(192, 57, 43))
        AturGayaTombol(btnReset, "Reset", New Point(425, 112), Color.DimGray)

        grpInput.Controls.Add(lbl1)
        grpInput.Controls.Add(txtKode)
        grpInput.Controls.Add(lbl2)
        grpInput.Controls.Add(txtNama)
        grpInput.Controls.Add(lbl3)
        grpInput.Controls.Add(txtHarga)
        grpInput.Controls.Add(lbl4)
        grpInput.Controls.Add(txtStok)
        grpInput.Controls.Add(btnSimpan)
        grpInput.Controls.Add(btnUbah)
        grpInput.Controls.Add(btnHapus)
        grpInput.Controls.Add(btnReset)

        dgvData.Location = New Point(20, 250)
        dgvData.Width = 665
        dgvData.Height = 230
        dgvData.BackgroundColor = Color.White
        dgvData.BorderStyle = BorderStyle.FixedSingle
        dgvData.ReadOnly = True
        dgvData.AllowUserToAddRows = False
        dgvData.RowHeadersVisible = False
        dgvData.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        dgvData.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
        dgvData.AlternatingRowsDefaultCellStyle.BackColor = Color.AliceBlue

        dgvData.EnableHeadersVisualStyles = False
        dgvData.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(41, 68, 97)
        dgvData.ColumnHeadersDefaultCellStyle.ForeColor = Color.White
        dgvData.ColumnHeadersDefaultCellStyle.Font = New Font("Segoe UI", 9.5F, FontStyle.Bold)
        dgvData.ColumnHeadersHeight = 32

        AddHandler btnSimpan.Click, AddressOf KlikSimpan
        AddHandler btnUbah.Click, AddressOf KlikUbah
        AddHandler btnHapus.Click, AddressOf KlikHapus
        AddHandler btnReset.Click, AddressOf KlikReset
        AddHandler dgvData.CellClick, AddressOf PilihBaris

        Me.Controls.Add(pnlHeader)
        Me.Controls.Add(grpInput)
        Me.Controls.Add(dgvData)
    End Sub

    Sub AturGayaTombol(btn As Button, teks As String, posisi As Point, warna As Color)
        btn.Text = teks
        btn.Location = posisi
        btn.Width = 90
        btn.Height = 32
        btn.FlatStyle = FlatStyle.Flat
        btn.FlatAppearance.BorderSize = 0
        btn.BackColor = warna
        btn.ForeColor = Color.White
        btn.Font = New Font("Segoe UI", 9.0F, FontStyle.Bold)
        btn.Cursor = Cursors.Hand
    End Sub

    Sub BukaKoneksi()
        conn = New MySqlConnection(strKoneksi)
        If conn.State = ConnectionState.Closed Then
            conn.Open()
        End If
    End Sub

    Sub KosongkanInput()
        txtKode.Text = ""
        txtNama.Text = ""
        txtHarga.Text = ""
        txtStok.Text = ""
        txtKode.Enabled = True
        txtKode.Focus()
    End Sub

    Sub MuatData()
        Try
            BukaKoneksi()
            da = New MySqlDataAdapter("SELECT kode_barang AS 'Kode Barang', nama_barang AS 'Nama Barang', harga AS 'Harga', stok AS 'Stok' FROM tbl_barang", conn)
            dt = New DataTable
            da.Fill(dt)
            dgvData.DataSource = dt
        Catch ex As Exception
            MsgBox("Koneksi database bermasalah: " & ex.Message, MsgBoxStyle.Critical)
        Finally
            conn.Close()
        End Try
    End Sub

    Private Sub KlikSimpan(sender As Object, e As EventArgs)
        If txtKode.Text.Trim = "" Or txtNama.Text.Trim = "" Then
            MsgBox("Kode dan Nama barang tidak boleh kosong!", MsgBoxStyle.Exclamation)
            Exit Sub
        End If

        Try
            BukaKoneksi()
            Dim sql As String = "INSERT INTO tbl_barang VALUES (@kode, @nama, @harga, @stok)"
            cmd = New MySqlCommand(sql, conn)
            cmd.Parameters.AddWithValue("@kode", txtKode.Text)
            cmd.Parameters.AddWithValue("@nama", txtNama.Text)
            cmd.Parameters.AddWithValue("@harga", Val(txtHarga.Text))
            cmd.Parameters.AddWithValue("@stok", Val(txtStok.Text))
            cmd.ExecuteNonQuery()

            MsgBox("Data tersimpan.", MsgBoxStyle.Information)
            MuatData()
            KosongkanInput()
        Catch ex As Exception
            MsgBox("Gagal simpan data: " & ex.Message, MsgBoxStyle.Critical)
        Finally
            conn.Close()
        End Try
    End Sub

    Private Sub KlikUbah(sender As Object, e As EventArgs)
        If txtKode.Text.Trim = "" Then
            MsgBox("Pilih data di tabel terlebih dahulu.", MsgBoxStyle.Exclamation)
            Exit Sub
        End If

        Try
            BukaKoneksi()
            Dim sql As String = "UPDATE tbl_barang SET nama_barang=@nama, harga=@harga, stok=@stok WHERE kode_barang=@kode"
            cmd = New MySqlCommand(sql, conn)
            cmd.Parameters.AddWithValue("@kode", txtKode.Text)
            cmd.Parameters.AddWithValue("@nama", txtNama.Text)
            cmd.Parameters.AddWithValue("@harga", Val(txtHarga.Text))
            cmd.Parameters.AddWithValue("@stok", Val(txtStok.Text))
            cmd.ExecuteNonQuery()

            MsgBox("Data berhasil diubah.", MsgBoxStyle.Information)
            MuatData()
            KosongkanInput()
        Catch ex As Exception
            MsgBox("Gagal ubah data: " & ex.Message, MsgBoxStyle.Critical)
        Finally
            conn.Close()
        End Try
    End Sub

    Private Sub KlikHapus(sender As Object, e As EventArgs)
        If txtKode.Text.Trim = "" Then
            MsgBox("Pilih data yang akan dihapus!", MsgBoxStyle.Exclamation)
            Exit Sub
        End If

        Dim tanya = MsgBox("Hapus barang " & txtNama.Text & "?", MsgBoxStyle.YesNo + MsgBoxStyle.Question)
        If tanya = MsgBoxResult.Yes Then
            Try
                BukaKoneksi()
                Dim sql As String = "DELETE FROM tbl_barang WHERE kode_barang=@kode"
                cmd = New MySqlCommand(sql, conn)
                cmd.Parameters.AddWithValue("@kode", txtKode.Text)
                cmd.ExecuteNonQuery()

                MsgBox("Data dihapus.", MsgBoxStyle.Information)
                MuatData()
                KosongkanInput()
            Catch ex As Exception
                MsgBox("Gagal hapus data: " & ex.Message, MsgBoxStyle.Critical)
            Finally
                conn.Close()
            End Try
        End If
    End Sub

    Private Sub KlikReset(sender As Object, e As EventArgs)
        KosongkanInput()
    End Sub

    Private Sub PilihBaris(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex >= 0 Then
            txtKode.Text = dgvData.Rows(e.RowIndex).Cells(0).Value.ToString()
            txtNama.Text = dgvData.Rows(e.RowIndex).Cells(1).Value.ToString()
            txtHarga.Text = dgvData.Rows(e.RowIndex).Cells(2).Value.ToString()
            txtStok.Text = dgvData.Rows(e.RowIndex).Cells(3).Value.ToString()
            txtKode.Enabled = False
        End If
    End Sub
End Class
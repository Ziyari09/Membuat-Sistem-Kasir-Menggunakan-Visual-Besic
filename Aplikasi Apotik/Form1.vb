Imports System.Data.OleDb
Public Class Form1
    Dim connString As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=Db_kasir_obat.accdb"
    Dim conn As OleDbConnection
    Dim cmd As OleDbCommand
    Dim da As OleDbDataAdapter
    Dim dt As DataTable

    Sub TampilObat()
        conn = New OleDbConnection(connString)
        da = New OleDbDataAdapter("SELECT * FROM obat", conn)
        dt = New DataTable
        da.Fill(dt)
        DataGridView1.DataSource = dt

    End Sub


    Sub TampilRiwayat()
        conn = New OleDbConnection(connString)
        da = New OleDbDataAdapter("SELECT id_transaksi, kode_obat, nama_obat ,harga, jumlah, subtotal, tanggal FROM transaksi ORDER BY id_transaksi DESC", conn)
        dt = New DataTable
        da.Fill(dt)
        DataGridView2.DataSource = dt
        HitungTotalHarga()


    End Sub


    Sub HitungTotalHarga()
        Dim total As Decimal = 0
        For Each row As DataGridViewRow In DataGridView2.Rows
            If Not row.IsNewRow Then
                total += Convert.ToDecimal(row.Cells("subtotal").Value)
            End If
        Next
        Label6.Text = "Total Harga: Rp " & total.ToString("NO")

    End Sub




    Private Sub Form1_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        TampilObat()
        TampilRiwayat()
    End Sub


    Private Sub Button1_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button1.Click
        conn = New OleDbConnection(connString)
        conn.Open()
        Dim query As String = "INSERT INTO obat (kode_obat, nama_obat, harga, stok) VALUES (?, ?, ?,?)"
        cmd = New OleDbCommand(query, conn)
        cmd.Parameters.AddWithValue("?", TextBox1.Text)
        cmd.Parameters.AddWithValue("?", TextBox2.Text)
        cmd.Parameters.AddWithValue("?", Convert.ToInt32(Val(TextBox3.Text)))
        cmd.Parameters.AddWithValue("?", Convert.ToInt32(Val(TextBox4.Text)))
        cmd.ExecuteNonQuery()
        conn.Close()

        TampilObat()




    End Sub

    Private Sub Button4_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Button4.Click
        Dim jumlahBeli As Integer = Convert.ToInt32(Val(TextBox5.Text))
        Dim stockTersedia As Integer = Convert.ToInt32(Val(TextBox4.Text))
        Dim hargSatuan As Integer = Convert.ToInt32(Val(TextBox3.Text))

        If jumlahBeli <= 0 Or jumlahBeli > stockTersedia Then
            MessageBox.Show("Jumlah Tidak Valid Atau Melebihi Stock! ", "Peringatan", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim subtotal As Integer = hargSatuan * jumlahBeli

        conn = New OleDbConnection(connString)
        conn.Open()

        Dim queryTransaksi As String = "INSERT INTO transaksi (kode_obat, nama_obat, harga, jumlah, subtotal) VALUES (?, ?, ?, ?, ?)"
        cmd = New OleDbCommand(queryTransaksi, conn)
        cmd.Parameters.AddWithValue("?", TextBox1.Text)
        cmd.Parameters.AddWithValue("?", TextBox2.Text)
        cmd.Parameters.AddWithValue("?", hargSatuan)
        cmd.Parameters.AddWithValue("?", jumlahBeli)
        cmd.Parameters.AddWithValue("?", subtotal)
        cmd.ExecuteNonQuery()

        Dim queryUpdateStok As String = "UPDATE obat SET stok = stok - ? WHERE kode_obat = ?"
        cmd = New OleDbCommand(queryUpdateStok, conn)
        cmd.Parameters.AddWithValue("?", jumlahBeli)
        cmd.Parameters.AddWithValue("?", TextBox1.Text)
        cmd.ExecuteNonQuery()

        conn.Close()

        TampilObat()
        TampilRiwayat()
        TextBox5.Clear()
    End Sub
End Class

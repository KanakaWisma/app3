VERSION 5.00
Begin VB.Form frmMahasiswa 
   Caption         =   "Form Mahasiswa"
   ClientHeight    =   6135
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   10680
   LinkTopic       =   "Form1"
   ScaleHeight     =   6135
   ScaleWidth      =   10680
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cmbJurusan 
      Height          =   315
      Left            =   1440
      TabIndex        =   20
      Text            =   "Jurusan"
      Top             =   3480
      Width           =   2175
   End
   Begin VB.CommandButton btnDelete 
      Caption         =   "Delete"
      Height          =   375
      Left            =   6480
      TabIndex        =   19
      Top             =   5280
      Width           =   1095
   End
   Begin VB.CommandButton btnSave 
      Caption         =   "Save"
      Height          =   375
      Left            =   5280
      TabIndex        =   18
      Top             =   5280
      Width           =   975
   End
   Begin VB.CommandButton btnUpdate 
      Caption         =   "Update"
      Height          =   375
      Left            =   4080
      TabIndex        =   17
      Top             =   5280
      Width           =   975
   End
   Begin VB.CommandButton btnReset 
      Caption         =   "Reset"
      Height          =   375
      Left            =   2760
      TabIndex        =   16
      Top             =   5280
      Width           =   1095
   End
   Begin VB.ListBox lstmahasiswa 
      Height          =   3960
      Left            =   6000
      TabIndex        =   15
      Top             =   600
      Width           =   4215
   End
   Begin VB.ComboBox cmbJenjang 
      Height          =   315
      Left            =   1440
      TabIndex        =   14
      Text            =   "jenjang"
      Top             =   4440
      Width           =   1815
   End
   Begin VB.TextBox txtFakultas 
      Height          =   285
      Left            =   1440
      TabIndex        =   13
      Text            =   "txtfakultas"
      Top             =   3960
      Width           =   3855
   End
   Begin VB.TextBox txtAlamat 
      Height          =   855
      Left            =   1440
      TabIndex        =   12
      Text            =   "txtalamat"
      Top             =   2160
      Width           =   3855
   End
   Begin VB.TextBox txtTglLahir 
      Height          =   285
      Left            =   1440
      TabIndex        =   11
      Text            =   "txttgllahir"
      Top             =   1680
      Width           =   3015
   End
   Begin VB.TextBox txtNIM 
      Height          =   285
      Left            =   1440
      TabIndex        =   10
      Text            =   "txtnim"
      Top             =   1200
      Width           =   3855
   End
   Begin VB.TextBox txtUmur 
      Height          =   285
      Left            =   1440
      TabIndex        =   9
      Text            =   "txtumur"
      Top             =   720
      Width           =   3855
   End
   Begin VB.TextBox txtNama 
      Height          =   285
      Left            =   1440
      TabIndex        =   8
      Text            =   "txtnama"
      Top             =   240
      Width           =   3855
   End
   Begin VB.Label jenjang 
      Caption         =   "Jenjang"
      Height          =   255
      Left            =   360
      TabIndex        =   7
      Top             =   4440
      Width           =   495
   End
   Begin VB.Label fakultas 
      Caption         =   "Fakultas"
      Height          =   255
      Left            =   360
      TabIndex        =   6
      Top             =   3960
      Width           =   495
   End
   Begin VB.Label jurusan 
      Caption         =   "jurusan"
      Height          =   255
      Left            =   360
      TabIndex        =   5
      Top             =   3480
      Width           =   495
   End
   Begin VB.Label alamat 
      Caption         =   "Alamat"
      Height          =   255
      Left            =   360
      TabIndex        =   4
      Top             =   2160
      Width           =   495
   End
   Begin VB.Label tgllahir 
      Caption         =   "Tgl Lahir"
      Height          =   255
      Left            =   360
      TabIndex        =   3
      Top             =   1680
      Width           =   495
   End
   Begin VB.Label NIM 
      Caption         =   "NIM"
      Height          =   255
      Left            =   360
      TabIndex        =   2
      Top             =   1200
      Width           =   495
   End
   Begin VB.Label umur 
      Caption         =   "Umur"
      Height          =   255
      Left            =   360
      TabIndex        =   1
      Top             =   720
      Width           =   495
   End
   Begin VB.Label nama 
      Caption         =   "Nama"
      Height          =   255
      Left            =   360
      TabIndex        =   0
      Top             =   240
      Width           =   495
   End
End
Attribute VB_Name = "frmMahasiswa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim selectedId As Long

Private Sub btnDelete_Click()

    If selectedId = 0 Then

        MsgBox "Pilih data dulu"

        Exit Sub

    End If

    Conn.Execute _
        "DELETE FROM mahasiswa WHERE id=" & selectedId

    MsgBox "Data berhasil dihapus"

    LoadData

End Sub

Private Sub btnReset_Click()

    txtNama.Text = ""
    txtUmur.Text = ""
    txtNIM.Text = ""
    txtTglLahir.Text = ""
    txtAlamat.Text = ""

    txtFakultas.Text = ""

    cmbJurusan.ListIndex = -1
    cmbJenjang.ListIndex = -1

    selectedId = 0

End Sub

Private Sub btnSave_Click()

    Dim SQL As String
    Dim idJurusan As Integer

    If cmbJurusan.Text = "Teknik Informatika" Then
        idJurusan = 1
    ElseIf cmbJurusan.Text = "RPL" Then
        idJurusan = 2
    End If

    SQL = "INSERT INTO mahasiswa " & _
          "(nama, umur, nim, tgl_lahir, alamat, id_jurusan) " & _
          "VALUES ('" & txtNama.Text & "'," & _
          txtUmur.Text & ",'" & _
          txtNIM.Text & "','" & _
          txtTglLahir.Text & "','" & _
          txtAlamat.Text & "'," & _
          idJurusan & ")"

    Conn.Execute SQL

    MsgBox "Data berhasil disimpan"
    
    LoadData

End Sub
    
Private Sub btnUpdate_Click()

    Dim SQL As String
    Dim idJurusan As Integer

    If selectedId = 0 Then

        MsgBox "Pilih data dulu"

        Exit Sub

    End If

    If cmbJurusan.Text = "Teknik Informatika" Then

        idJurusan = 1

    ElseIf cmbJurusan.Text = "RPL" Then

        idJurusan = 2

    End If

    SQL = "UPDATE mahasiswa SET " & _
          "nama='" & txtNama.Text & "'," & _
          "umur=" & txtUmur.Text & "," & _
          "nim='" & txtNIM.Text & "'," & _
          "tgl_lahir='" & txtTglLahir.Text & "'," & _
          "alamat='" & txtAlamat.Text & "'," & _
          "id_jurusan=" & idJurusan & _
          " WHERE id=" & selectedId

    Conn.Execute SQL

    MsgBox "Data berhasil diupdate"

    LoadData

End Sub

Private Sub cmbJurusan_Click()

    If cmbJurusan.Text = "Teknik Informatika" Then

        txtFakultas.Text = "FIF"
        cmbJenjang.Text = "S1"

    ElseIf cmbJurusan.Text = "RPL" Then

        txtFakultas.Text = "FRI"
        cmbJenjang.Text = "S1"

    End If

End Sub

Private Sub Form_Load()

    Koneksi

    cmbJurusan.AddItem "Teknik Informatika"
    cmbJurusan.AddItem "RPL"

    LoadData

End Sub

Private Sub LoadData()

    Dim RS As ADODB.Recordset

    Set RS = New ADODB.Recordset

    lstmahasiswa.Clear

    RS.Open "SELECT * FROM mahasiswa", Conn, adOpenStatic, adLockOptimistic

    While Not RS.EOF

        lstmahasiswa.AddItem RS!id & " - " & RS!nama

        RS.MoveNext

    Wend

    RS.Close

End Sub

Private Sub lstMahasiswa_Click()

    Dim RS As ADODB.Recordset
    Dim id As Long
    Dim posisiStrip As Integer

    posisiStrip = InStr(lstmahasiswa.Text, "-")
    id = Trim(Left(lstmahasiswa.Text, posisiStrip - 1))

    selectedId = id

    Set RS = New ADODB.Recordset

    RS.Open "SELECT * FROM mahasiswa WHERE id=" & id, Conn

    If Not RS.EOF Then

        txtNama.Text = RS!nama
        txtUmur.Text = RS!umur
        txtNIM.Text = RS!NIM
        txtTglLahir.Text = RS!tgl_lahir
        txtAlamat.Text = RS!alamat

        If RS!id_jurusan = 1 Then
            cmbJurusan.Text = "Teknik Informatika"
            txtFakultas.Text = "FIF"
        ElseIf RS!id_jurusan = 2 Then
            cmbJurusan.Text = "RPL"
            txtFakultas.Text = "FRI"
        End If

        cmbJenjang.Text = "S1"

    End If

    RS.Close

End Sub

Attribute VB_Name = "Module1"
Option Explicit

Public Conn As ADODB.Connection

Public Sub Koneksi()
    
    Set Conn = New ADODB.Connection
    
    Conn.Open _
        "DSN=Mahasiswa;" & _
        "Uid=postgres;" & _
        "Pwd=Wismar123;"
    
End Sub

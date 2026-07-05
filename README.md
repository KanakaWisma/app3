# Aplikasi Manajemen Mahasiswa - VB6

## Deskripsi

Aplikasi Manajemen Mahasiswa merupakan aplikasi desktop yang dibangun menggunakan Visual Basic 6 (VB6) dengan database PostgreSQL.

Aplikasi ini menerapkan konsep Client-Server tanpa REST API, dimana aplikasi terhubung langsung ke database PostgreSQL menggunakan ODBC Connection.

## Teknologi yang Digunakan

* Visual Basic 6 (VB6)
* PostgreSQL
* ODBC Driver PostgreSQL
* ADO (ActiveX Data Objects)

## Arsitektur

Client (VB6 Desktop Application)
↓
ODBC Connection
↓
PostgreSQL Database

## Fitur

* Menampilkan data mahasiswa
* Menambah data mahasiswa
* Mengubah data mahasiswa
* Menghapus data mahasiswa
* Pemilihan jurusan
* Pengisian fakultas dan jenjang otomatis

## Struktur Database

### Tabel Mahasiswa

| Field      | Tipe Data |
| ---------- | --------- |
| id         | Integer   |
| nama       | Varchar   |
| umur       | Integer   |
| nim        | Varchar   |
| tgl_lahir  | Date      |
| alamat     | Text      |
| id_jurusan | Integer   |

## Cara Menjalankan

1. Install PostgreSQL
2. Install PostgreSQL ODBC Driver (32-bit)
3. Buat DSN dengan nama:

Mahasiswa

4. Sesuaikan username dan password database pada file:

modKoneksi.bas

5. Jalankan project:

Project1.vbp

6. Tekan F5 untuk menjalankan aplikasi

## Fitur CRUD

### Create

Menambahkan data mahasiswa baru ke database.

### Read

Menampilkan seluruh data mahasiswa pada ListBox.

### Update

Mengubah data mahasiswa yang sudah tersimpan.

### Delete

Menghapus data mahasiswa dari database.

## Pengembang

Kanaka Wisma
Telkom University

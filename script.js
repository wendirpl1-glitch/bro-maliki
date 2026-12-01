// Mengambil elemen HTML menggunakan DOM
const inputTugas = document.getElementById("inputTugas");
const tombolTambah = document.getElementById("tombolTambah");
const daftarTugas = document.getElementById("daftarTugas");
const pesanKosong = document.getElementById("pesanKosong");

const jumlahSemua = document.getElementById("jumlahSemua");
const jumlahSelesai = document.getElementById("jumlahSelesai");
const jumlahBelum = document.getElementById("jumlahBelum");

const tombolHapusSemua =
    document.getElementById("tombolHapusSemua");

// Mengambil data dari LocalStorage
let Tugas = JSON.parse(localStorage.getItem("dataTugas")) || [];
// Fungsi menyimpan data
function simpanData() {
    localStorage.setItem("dataTugas", JSON.stringify(Tugas));
}
// Fungsi menampilkan daftar tugas
function tampilkanTugas() {
    // mengosongkan daftar sebelum di tampilkan ulang //
    daftarTugas.
}
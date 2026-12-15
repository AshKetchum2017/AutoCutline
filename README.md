# AutoCutline

Macro CorelDRAW VBA untuk membuat garis potong horizontal dan vertikal dari bounding box (bbox) rectangle dan objek petak.

## Cara pakai

1. Jalankan macro `AutoCutline` untuk membuka `AutoCutlineMenu`.
2. Pada halaman aktif, pilih setiap petak yang akan diproses. Jika semua petak dipilih sebagai satu group, macro membaca satu bbox untuk seluruh group.
3. Isi **Offset** dalam mm. Nilai awalnya `2`. Masukkan `0` agar ujung garis berhenti tepat di batas bbox. Pecahan dapat ditulis dengan koma atau titik.
4. Klik **Process** pada mode **A3**, yang terpilih saat form dibuka. Hasil dibuat sebagai curve terbuka berwarna merah pada layer halaman yang aktif, terlihat, dan bisa diedit. Seleksi objek sumber dipulihkan setelah proses.

Garis mengikuti bbox tanpa ketebalan outline objek. Tepi yang segaris dan bersambung menghasilkan satu curve, termasuk saat perpanjangan ujung saling menyentuh. Offset memperpanjang kedua ujung sepanjang arah garis. Posisi garis horizontal atau vertikal tetap mengikuti sisi bbox.

Jika perpanjangan akan masuk ke bagian dalam bbox petak terpilih, ujung garis berhenti di batas bbox terdekat. Pada sambungan T, ujung berhenti tepat di batas petak yang menghalangi. Perpanjangan di perimeter dan yang berjalan sepanjang sisi bbox tetap berlaku selama jalurnya bebas.

Pada grid rapat 6 kolom × 9 baris, hasilnya 17 curve. Dari belakang ke depan, garis 1–10 adalah horizontal dari atas ke bawah, diikuti garis 11–17 yang vertikal dari kiri ke kanan. Hasil berada dalam satu grup perintah Undo.

**Reverse** (`chkReverse`) aktif hanya pada A3. Saat kosong, path vertikal berjalan dari atas ke bawah dan segmen atas di kolom yang sama berada di belakang segmen bawah. Saat dicentang, path vertikal berjalan dari bawah ke atas dan segmen bawah berada di belakang segmen atas. Path horizontal berjalan dari kiri ke kanan, dan kolom vertikal tetap diurutkan dari kiri ke kanan.

## Pemasangan

Salin kode `src/modules/ACLCutlines.bas` ke standard module `ACLCutlines`. Gunakan kode `src/forms/AutoCutlineMenu.vba` pada UserForm `AutoCutlineMenu` yang sudah ada, dan gunakan `src/wizard/AutoCutlineWizard.bas` sebagai sumber macro pembuka. Workspace menyediakan source kode form.

HiDie dan HiKiss masih berupa opsi tanpa pemrosesan. Compile VBE dan uji A3 dengan Reverse di CorelDRAW masih pending.

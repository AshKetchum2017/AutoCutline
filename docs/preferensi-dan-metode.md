# Preferensi dan Metode AutoCutline

Dokumen ini menjelaskan kontrak produksi, alasan pemilihan metode, dan bagian yang perlu dijaga saat AutoCutline dikembangkan. [Panduan penggunaan](../README.md).

## Seleksi dan target

- Satu objek atau group artwork biasa mewakili satu petak. Bbox dibaca sejajar sumbu halaman, tanpa ketebalan outline. Cara ini memungkinkan artwork dalam satu petak diawali dari satu group, tetapi cocok hanya jika batas potong yang dimaksud memang persegi panjang bbox.
- Group `Target` buatan macro dikenali melalui `Shape.Properties`. Macro membaca isinya dan mempertahankan group artwork sebagai satu petak. Group `Cutline` dilewati saat membaca seleksi. Peran tersimpan terpisah dari nama group sehingga pengguna bebas mengganti nama yang terlihat di Objects docker.
- Group target dibuat jika semua root target berada pada satu layer yang terlihat di halaman yang sama dan berurutan di tumpukan. Saat layer sumber berbeda dari layer aktif, macro mengaktifkan layer sumber saat grouping, lalu kembali ke layer Cutline. Ini menjaga posisi tumpukan karena CorelDRAW bisa menempatkan hasil grouping pada layer aktif. Pilihan campuran antara group Target lama dan petak baru diproses dengan struktur asal agar group tidak bertambah tingkat. Anggota Cutline tetap berupa curve individual dengan urutan yang diperiksa setelah grouping.

## Pemeriksaan sebelum pembuatan garis

`ValidateTargetOverlap` membandingkan bbox sumber. Tepi yang bersentuhan boleh berbagi satu garis. Bbox berimpit dalam toleransi 0,001 mm boleh memakai tepi yang sama, dan `MergeSegments` menggabungkan hasilnya. Jika lebar dan tinggi irisan melebihi toleransi pada bbox yang berbeda, Process berhenti. Pemeriksaan memakai bbox, jadi artwork yang kontur aslinya terpisah masih bisa ditolak bila bbox saling menutupi.

`CollectCutlineGroups` menelusuri anggota group pada halaman aktif untuk menemukan group Cutline bertanda. `FindReusableCutline` memeriksa jumlah curve, urutan belakang ke depan, subpath terbuka, segmen lurus beserta urutan dan arah simpulnya, serta outline dan fill. Pemeriksaan hasil aktual menangkap perubahan pada curve. Process hanya memilih ulang group tingkat atas yang cocok, terlihat, dan tidak terkunci. Layer group harus terlihat dan dapat diedit. Layer non-printable dapat menyimpan hasil baru maupun hasil yang dipakai ulang untuk draf. Group yang cocok di dalam pembungkus menghentikan Process agar operator dapat memeriksa hasil lama dalam konteks pembungkusnya. Jika lebih dari satu group cocok, Process meminta pengguna memeriksa duplikasi hasil.

Group hasil baru menyimpan kunci dari `StaticID` petak sumber yang diurutkan. Kunci ini menyamakan seleksi ulang yang urutannya berbeda, termasuk setelah target dibungkus group AutoCutline. Jika group dengan kunci yang sama memiliki hasil berbeda, Process berhenti dan memberi pengguna kendali atas hasil lama. Group lama yang hanya memiliki penanda peran tetap bisa dipakai ulang jika cocok.

Group baru menyimpan mode dan status Join Line di samping kunci target. Ketiganya harus cocok sebelum bentuk aktual diperiksa untuk reuse. Untuk group lama tanpa kedua metadata ini, mode lama tetap memakai pemeriksaan geometris. Rekursi `CollectCutlineGroups` mengikuti `Shape.Shapes` pada group biasa. Isi `PowerClip.Shapes` berada di luar cakupan deteksi group Cutline, termasuk pemeriksaan reuse dan irisan.

`CutlineGroupOverlaps` menangani jalur ganda ketika himpunan target berbeda, seperti A/B/C lalu B/C/D. Selama satu preflight, macro menyimpan koordinat segmen lurus dari setiap curve yang diperiksa. Reuse dan pemeriksaan irisan memakai pembacaan yang sama. Salinan rencana diurutkan per sumbu sekali dan diperiksa melalui `CutlineOverlapsOnAxis`. Jika irisan panjangnya melebihi 0,001 mm, Process berhenti. Persilangan di satu titik tetap valid. Pemeriksaan mencakup group Cutline bertanda yang bertingkat, tersembunyi, atau berada pada layer non-printable, serta terbatas pada segmen lurus sejajar sumbu halaman.

## Perencanaan geometri dan lintasan

- `MergeSegments` mengelompokkan sumbu dengan toleransi 0,001 mm dan menyatukan interval yang bertemu. Tepi petak yang berdampingan cukup dipotong sekali.
- `PlanCutSegments` menggabungkan tepi dasar sebelum menghitung perpanjangan offset. `ExtendCutSegment` memotong offset saat garis akan memasuki interior bbox petak terpilih, sehingga sambungan T berhenti di batas petak dan perpanjangan di perimeter tetap tersedia. Merge akhir memakai sumbu yang sama persis dan memberi toleransi pembulatan **0,000001 mm** untuk dua ujung yang mencapai panjang offset penuh. Gap hasil clipping memakai perbandingan jarak dengan toleransi nol. Pemeriksaan collision memakai bbox petak terpilih.
- HiKiss memakai urutan dasar. Die A dapat membalik path vertikal beserta urutan segmen satu kolom, dan menambahkan dua garis bantu. Semua garis memakai outline CMYK `0,100,100,0`.
- Kiss A dengan Join Line memakai bbox gabungan dan posisi setiap petak untuk memvalidasi grid penuh. Planner membentuk dua zigzag yang bertemu di akhir lintasan horizontal. Pemeriksaan tepi petak yang bersebelahan mencegah toleransi koordinat grid menyembunyikan gutter. Pada Offset 0, sambungan memakai tepi grid seperti referensi S-cut. Pada Offset positif, sambungan bergeser ke luar grid dan dua kaki berbentuk L mempertemukan kedua lintasan. [Roadmap Kiss A](roadmap-kiss-a.md).
- HiDie menata ulang curve yang sudah direncanakan. Segmen segaris yang berdekatan dan sisipan yang memenuhi syarat dipotong searah. Arah berikutnya berubah setelah panjang potong searah melampaui 50% lebar atau tinggi bbox gabungan. Jarak melintasi celah dikecualikan dari hitungan 50%. Validasi memastikan setiap segmen masuk tepat satu kali sebelum dokumen berubah.
- `ArrangeHiDiePaths` membandingkan paling banyak 48 kombinasi attachment horizontal, attachment vertikal, dan sisi awal vertikal. Kandidat horizontal memakai mekanisme ujung, celah tepi dan pemindahan segmen pendek yang sama dengan sweep vertikal. `AttachHiDiePerimeterGap` memeriksa dua sumbu pertama di sebelah dalam tepi. Sisipan dua segmen berlaku saat ujungnya bertemu sesuai urutan undakan, dalam toleransi yang mencakup perpanjangan offset. Panjang kedua segmen ikut dihitung untuk aturan 50%.
- `AttachHiDieSplitEnds` menambah kandidat vertikal yang memeriksa dua kolom tetangga langsung. Kolom yang diteruskan searah memenuhi syarat sebagai lintasan panjang ketika panjang potongnya melebihi 50%. Kandidat dapat menyambungkan satu segmen pendek ke kolom terputus ketika kedua tetangga cocok di ujung yang sama, atau memasangkan dua segmen pendek ke kedua ujung satu lintasan panjang. Kolom yang sudah menampung sisipan pada celahnya tetap ditulis pada posisi sweep semula agar sisipannya ikut ditulis. Pemilihan akhir memakai skor perpindahan seluruh rencana.
- `AttachHiDieEnds` juga memeriksa kandidat horizontal yang berada di dalam bentang garis panjang dan memiliki satu ujung yang hampir segaris, dalam batas offset. Saat dua baris memenuhi syarat, kandidat dapat menyambung ke masing-masing baris meskipun jarak antarbaris sama. Ini memungkinkan planner menilai kedua arah segmen pendek tanpa mengubah aturan arah baris panjang.
- `MoveHiDieShortPaths` membandingkan posisi segmen pendek sebelum dan sesudah dua potongan searah di sumbu berikutnya dengan menghitung seluruh perpindahan yang berubah. Pemindahan hanya dilakukan jika jarak berkurang dan semua arah path dipertahankan. Skor akhir memakai jumlah jarak lurus antar-curve, termasuk perpindahan dari horizontal terakhir ke vertikal pertama. Sisi seberang hanya dinilai jika titik awalnya sama dekat atau lebih dekat dari ujung horizontal. Saat jarak setara, pilihan yang dinilai lebih dulu dipakai. Skor mengukur jarak perpindahan geometris.

## Alur kode dan verifikasi

| File | Tanggung jawab |
| --- | --- |
| [AutoCutlineMenu.vba](../src/forms/AutoCutlineMenu.vba) | Membaca mode, Reverse, Join Line, dan Offset, lalu memanggil `ACLCreateBoundingBoxLines`. Menyimpan dua nilai Offset selama form terbuka. Form ditutup dengan `Unload Me` setelah Process berhasil. |
| [ACLCutlines.bas](../src/modules/ACLCutlines.bas) | Membaca target, merencanakan geometri, memeriksa dan memilih hasil lama, lalu menulis dan mengelompokkan hasil. Saat memakai kembali group, modul membaca `Printable` sebelum mengganti seleksi dan menampilkan pesan informasi atau peringatan draf setelah seleksi berhasil. |
| [ACLHiDiePlanner.bas](../src/modules/ACLHiDiePlanner.bas) | Mengurutkan lintasan HiDie berdasarkan segmen, ukuran bbox gabungan, offset, dan toleransi. Modul ini mendefinisikan `ACLCutSegment` serta menyediakan pembalikan arah dan pencarian akhir sumbu yang dipakai bersama. |
| [ACLKissAPlanner.bas](../src/modules/ACLKissAPlanner.bas) | Memvalidasi grid dan mengembalikan urutan titik dua curve Kiss A. Modul ini mendefinisikan `ACLTargetBounds` dan `ACLPathPoint`. |

Perencanaan dan pemeriksaan hasil lama selesai sebelum `BeginCommandGroup`. Penulisan hasil dan grouping berada dalam satu langkah Undo. `SelectCutlineGroup` mengganti seleksi dengan group Cutline baru atau yang dipakai ulang dan memverifikasi group tersebut menjadi satu-satunya objek terpilih. Jika seleksi hasil lama gagal, handler mencoba memulihkan seleksi target. Saat penulisan atau seleksi hasil baru gagal, handler mencoba membatalkan perubahan dan memulihkan seleksi. Form tetap terbuka pada jalur error.

Pisahkan hasil simulasi dari compile VBE dan uji CorelDRAW. Untuk perubahan produksi, periksa juga Z-order dan arah node pada group hasil, perilaku Process ulang setelah edit, seleksi akhir, serta satu langkah Undo. Riwayat bukti dicatat pada bagian AutoCutline di `Development.log` workspace.

## Evaluasi berikutnya

- Ukur waktu collision pada susunan rapat dan tidak teratur sebelum mengubah pencarian kandidat bbox. Periksa hasil dengan fixture sambungan T, celah, serta perimeter.

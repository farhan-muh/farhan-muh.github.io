---
title: "Menggunakan Fungsi IF Bertingkat di Excel"
author: ["Muhamad Farhan"]
description: "Fungsi IF bertingkat (nested IF) di Excel untuk membagi nilai siswa ke beberapa kategori sekaligus, misalnya predikat A sampai E, lengkap dengan cara membaca rumusnya."
date: 2026-12-04
series: ["Rumus Excel"]
draft: false
series_order: 7
featureImage: "tabel-keterangan-full.webp"
---

## Pembuka {#pembuka}

Pada artikel sebelumnya kita sudah menggunakan fungsi `IF` tunggal untuk membuat keterangan **Lulus** atau **Tidak Lulus** untuk masing-masing siswa berdasarkan nilainya. Pada kasus itu, hanya ada dua kemungkinan hasil yang kita harapkan, jadi satu fungsi `IF` sudah cukup.

Tapi kalau hasil yang kita harapkan ada lebih dari dua kemungkinan bagaimana? Misalnya sekarang kita mau menambahkan predikat nilai yaitu: `A`, `B`, `C`, `D`, dan `E`. Ada lima kemungkinan hasil yang akan muncul, jadi fungsi `IF` tunggal tidak akan cukup. Maka dari itu kita butuh fungsi `IF` bertingkat (_nested if_).


## Konsep Dasar {#konsep-dasar}


### Apa Itu Fungsi IF Bertingkat? {#apa-itu-fungsi-if-bertingkat}

Fungsi `IF` bertingkat atau yang dalam bahasa Inggrisnya disebut _Nested IF_ sebenarnya mirip dengan fungsi `IF` tunggal namun ada perbedaannya di sini yaitu, daripada kita memasukkan `nilai_jika_benar` dan `nilai_jika_salah` pada argumen kedua dan ketiga, kita bisa memasukkan fungsi `IF` lagi pada salah satu argumen itu. Fungsi `IF` tambahan itulah yang kita sebut `IF` bertingkat.

Ini notasi `IF` tunggal yang sudah kita bahas sebelumnya:

```text
=IF(kondisi;nilai_jika_benar;nilai_jika_salah)
```

Dengan `IF` bertingkat kita bisa buat jadi seperti ini:

```text
=IF(kondisi1;nilai_jika_benar1;IF(kondisi2;nilai_jika_benar2;IF(kondisi3;nilai_jika_benar3;nilai_jika_salah)))
```

Dengan fungsi `IF` bertingkat di atas kita bisa mendapatkan empat kemungkinan hasil yang akan muncul.


### Bagaimana Fungsi IF Bertingkat Bekerja? {#bagaimana-fungsi-if-bertingkat-bekerja}

Fungsi `IF` bekerja dengan berurutan, jadi dia periksa kondisi pertama dulu, baru lanjut kondisi kedua dan seterusnya.

Kalau kita menggunakan notasi rumus seperti ini:

```text
=IF(kondisi1;nilai_jika_benar1;IF(kondisi2;nilai_jika_benar2;IF(kondisi3;nilai_jika_benar3;nilai_jika_salah)))
```

`IF` akan memeriksa `kondisi1` dulu, jika kondisinya sudah terpenuhi maka `nilai_jika_benar1` akan ditampilkan. Tapi jika kondisinya salah maka `IF` akan lanjut memeriksa `kondisi2`, `kondisi3` dan seterusnya. Bila tidak ada kondisi yang terpenuhi maka `nilai_jika_salah` yang akan ditampilkan.


## Menggunakan Fungsi IF Bertingkat {#menggunakan-fungsi-if-bertingkat}

Sekarang mari kita terapkan fungsi `IF` bertingkat tersebut.


### Membuat Tabel Nilai Siswa {#membuat-tabel-nilai-siswa}

**Kasus**: Seorang guru ingin memberikan predikat dari nilai siswa yang ada di dalam tabel di bawah ini. Ketentuan untuk mengisi `Predikat` adalah sebagai berikut:

<div class="table-caption">
  <span class="table-number">Table 1:</span>
  Aturan predikat nilai
</div>

| Predikat | Batas nilai |
|----------|-------------|
| A        | &gt;= 90    |
| B        | &gt;= 80    |
| C        | &gt;= 70    |
| D        | &gt;= 60    |
| E        | &lt; 60     |

**Instruksi**: Buatlah tabel berikut di sheet baru mulai dari sel **A1**.

<div class="table-caption">
  <span class="table-number">Table 2:</span>
  Tabel tanpa rumus
</div>

| Nama Siswa      | Nilai | Predikat | Keterangan |
|-----------------|-------|----------|------------|
| Amanda Astana   | 93    |          |            |
| Sabeni Sochi    | 87    |          |            |
| Nanda Naryn     | 59    |          |            |
| Yahya Izmir     | 75    |          |            |
| Citra Samarkand | 60    |          |            |

Berikut tampilannya di Excel.

{{< figure src="tabel-tanpa-rumus.webp" caption="<span class=\"figure-number\">Figure 1: </span>Tabel tanpa rumus di Excel" >}}


### Mengisi Rumus Kolom Predikat {#mengisi-rumus-kolom-predikat}

Pada sel **C2** ketiklah rumus berikut:

```text
=IF(B2>=90;"A";IF(B2>=80;"B";IF(B2>=70;"C";IF(B2>=60;"D";"E"))))
```

Setelah di **Enter** kita akan dapatkan `Predikat` untuk `Amanda Astana` adalah `A`. Selanjutnya tinggal kita tarik fill handle untuk mengisi `Predikat` siswa yang lain. Hasilnya akan jadi seperti ini:

{{< figure src="tabel-predikat-full.webp" caption="<span class=\"figure-number\">Figure 2: </span>Tabel predikat full" >}}


### Membedah Cara Kerja Fungsi IF Bertingkat pada Kolom Predikat {#membedah-cara-kerja-fungsi-if-bertingkat-pada-kolom-predikat}

Mari kita jabarkan bagaimana predikat untuk tiga siswa didapatkan:


#### 1. Predikat Amanda Astana {#1-dot-predikat-amanda-astana}

1.  Nilai Amanda `93`.
2.  `IF` memeriksa apakah `93 >= 90`? Hasilnya `TRUE`.
3.  Maka `nilai_jika_benar` yaitu `A` ditampilkan. Dan pemeriksaan berhenti di sini.


#### 2. Predikat Sabeni Sochi {#2-dot-predikat-sabeni-sochi}

1.  Nilai Sabeni `87`.
2.  `IF` memeriksa apakah `87 >= 90`? Hasilnya `FALSE`, maka pemeriksaan dilanjutkan pada kondisi kedua.
3.  `IF` memeriksa apakah `87 >= 80`? Hasilnya `TRUE`.
4.  Maka `nilai_jika_benar` `kondisi2` yaitu `B` ditampilkan. Dan pemeriksaan berhenti di sini.


#### 3. Predikat Nanda Naryn {#3-dot-predikat-nanda-naryn}

1.  Nilai Nanda `59`.
2.  `IF` memeriksa apakah `59 >= 90`? `FALSE`.
3.  Apakah `59 >= 80`? `FALSE`.
4.  Apakah `59 >= 70`? `FALSE`.
5.  Apakah `59 >= 60`? `FALSE`.
6.  Dari empat kondisi yang disebutkan tidak ada yang menghasilkan `TRUE`, maka `nilai_jika_salah` yang paling akhir yaitu `E` akan ditampilkan.

Dari penjabaran di atas ada satu fakta yang dapat kita simpulkan: pemeriksaan yang dilakukan fungsi `IF` dilakukan secara berurutan dari kondisi pertama, baru lanjut kondisi kedua dan seterusnya. Dan ketika sudah dapat hasil `TRUE`, pemeriksaan dihentikan, fungsi `IF` berikutnya jika masih ada akan diabaikan.

Berdasarkan fakta tersebut ada satu konsekuensi yang perlu kita perhatikan dalam penulisan rumus: kita harus mulai dari kondisi yang paling tinggi atau lebih spesifik baru turun ke kondisi yang lebih rendah. Pada rumus di atas kita mulai dari `90` -&gt; `80` -&gt; `70` -&gt; `60`, jangan dibalik jadi 60 lebih dahulu karena hasilnya jadi tidak sesuai.

Kalau penasaran ayo kita coba ketik rumus yang urutannya dibalik seperti ini pada sel kosong misalnya **F2**:

```text
=IF(B2>=60;"D";IF(B2>=70;"C";IF(B2>=80;"B";IF(B2>=90;"A";"E"))))
```

Setelah rumus itu di **Enter** kita akan dapatkan predikat `Amanda Astana` adalah `D`. Lalu coba tarik fill handle, maka semua siswa akan dapat predikat `D` kecuali `Nanda Naryn` yang dapat `E`. Kenapa ini bisa terjadi? Pada nilai Amanda, yang pertama Excel periksa adalah, apakah `93 >= 60`? Jawabannya benar, karena Excel sudah dapat `TRUE` maka pemeriksaan berhenti di sini dan ditampilkan hasilnya adalah `D`.


### Mengisi Rumus untuk Kolom Keterangan {#mengisi-rumus-untuk-kolom-keterangan}

**Kasus**: Sekarang guru ingin menambahkan keterangan untuk tiap predikat dengan ketentuan sebagai berikut:

<div class="table-caption">
  <span class="table-number">Table 3:</span>
  Aturan keterangan predikat
</div>

| Predikat | Keterangan    |
|----------|---------------|
| A        | Sangat Baik   |
| B        | Baik          |
| C        | Cukup         |
| D        | Kurang        |
| E        | Sangat Kurang |

Sekarang kita akan memeriksa isi kolom predikat untuk mencari keterangannya. Kolom predikat sendiri tadi kita dapat dari rumus dan sekarang kita akan menggunakan nilai hasil rumus itu ke dalam rumus lagi. Di Excel ini hal yang wajar dan cukup umum bagi rumus untuk bergantung pada rumus dari sel lain. Ini jadi semacam rantai rumus ya.

**Instruksi**: Berdasarkan ketentuan di atas mari kita buat rumusnya di sel **D2** seperti ini:

```text
=IF(C2="A";"Sangat Baik";IF(C2="B";"Baik";IF(C2="C";"Cukup";IF(C2="D";"Kurang";"Sangat Kurang"))))
```

Maka akan kita dapatkan keterangan untuk Amanda adalah `Sangat Baik`. Selanjutnya tinggal ditarik fill handle-nya dan hasilnya akan jadi seperti ini:

{{< figure src="tabel-keterangan-full.webp" caption="<span class=\"figure-number\">Figure 3: </span>Tabel keterangan full" >}}

Pada rumus di atas kita bisa melihat `IF` juga bisa digunakan untuk memeriksa teks, bukan hanya angka. Untuk memeriksa teks di sini kita menggunakan operator tanda sama dengan `=`.

Operator tanda sama dengan memeriksa teks yang sama persis dengan kondisi yang diminta, jadi `Predikat` harus `A` agar `Keterangan`-nya `Sangat Baik` dan seterusnya. Tapi dalam kasus ini huruf besar atau kecil sebenarnya tidak masalah, jadi `A` dan `a` akan dianggap sama.

Selain itu urutan kondisi tidak terlalu berpengaruh di sini karena yang diperiksa adalah kondisi yang spesifik atau sama persis, beda dengan rumus sebelumnya yang memeriksa rentang nilai.

`Keterangan Sangat Kurang` adalah `nilai_jika_salah`, yang akan muncul jika tidak ditemukan predikat `A, B, C`, atau `D`. Predikat `E` sendiri tidak pernah diuji di sini.


## Kesalahan Umum {#kesalahan-umum}


### Jumlah Tanda Kurung Buka dan Tutup Tidak Sama {#jumlah-tanda-kurung-buka-dan-tutup-tidak-sama}

Setiap kita menulis fungsi di Excel pasti akan diiringi dengan tanda kurung buka, baru setelahnya diikuti argumen fungsinya kalau ada, dan diakhiri dengan tanda kurung tutup.

Pada rumus yang kita kerjakan di sini, kita menggunakan fungsi `IF` empat kali, berarti ada empat tanda kurung buka yang digunakan, maka di akhir kita harus menutupnya dengan empat tanda kurung tutup.

Bila jumlah tanda kurung buka dan tutupnya tidak sama, biasanya Excel akan menampilkan pesan error dan saran perbaikan. Kita bisa klik "Yes" kalau mau menerima saran perbaikan itu, atau "No" kalau mau perbaiki sendiri.

{{< figure src="pesan-error.webp" caption="<span class=\"figure-number\">Figure 4: </span>Tampilan jendela pesan error" >}}


### Lupa Menggunakan Tanda Kutip Dua pada Teks {#lupa-menggunakan-tanda-kutip-dua-pada-teks}

Tiap teks yang diketik langsung di dalam rumus harus diberi tanda kutip dua di awal dan akhirnya, misalnya: `"A"` atau `"Sangat Baik"`. Kalau terlupa nanti bisa muncul pesan error atau rumusnya menghasilkan `#NAME?`.


### Ada Spasi Tersembunyi {#ada-spasi-tersembunyi}

Spasi dianggap sebagai karakter sendiri, jadi `"A"` dengan `"A "` dianggap beda. Misalnya di rumus mencari keterangan dari predikat kita tidak sengaja menambahkan spasi di belakang `A` jadinya gini: `"A "`, maka hasil pemeriksaan akan bernilai `FALSE`, dan hasil yang ditampilkan menjadi `Sangat Kurang`.


## Catatan Tambahan {#catatan-tambahan}


### Sampai Berapa Kali Kita Bisa Menumpuk Fungsi IF? {#sampai-berapa-kali-kita-bisa-menumpuk-fungsi-if}

Secara teknis Excel mengizinkan kita menumpuknya sampai 64 kali. Tapi haruskah kita melakukannya sampai sebanyak itu? 😆 Semakin banyak kita menumpuk, semakin sulit juga kita membaca dan memahami rumus yang kita buat kan?

Jadi sebaiknya kita tidak usah menumpuk terlalu banyak, menurut saya mungkin sampai lima sudah cukup. Kalau kondisinya memang mengharuskan sampai lebih dari itu, ada cara lain yang lebih tepat untuk kita gunakan. Insyaallah akan kita bahas di beberapa artikel berikutnya.


### Fungsi IF Bertingkat Juga Bisa Ditulis pada Argumen `nilai_jika_benar` {#fungsi-if-bertingkat-juga-bisa-ditulis-pada-argumen-nilai-jika-benar}

Kedua rumus sebelumnya menaruh tingkatan `IF` berikutnya pada argumen `nilai_jika_salah` seperti ini:

```text
=IF(B2>=90;"A";IF(B2>=80;"B";IF(B2>=70;"C";IF(B2>=60;"D";"E"))))
```

Tapi sebenarnya tingkatan `IF` yang berikutnya juga bisa dibuat pada argumen `nilai_jika_benar`, hasilnya jadi seperti ini:

```text
=IF(B2>=60;IF(B2>=70;IF(B2>=80;IF(B2>=90;"A";"B");"C");"D");"E")
```

Menurut kamu mana yang lebih mudah dibaca? Kalau menurut saya rumus pertama lebih mudah dibaca, jadi itu yang saya jadikan contoh pada bahasan kali ini.


## Referensi {#referensi}

-   [Fungsi IF – rumus bertumpuk dan menghindari kesalahan](https://support.microsoft.com/id-id/excel/if-function-nested-formulas-and-avoiding-pitfalls). Diakses pada 08 Desember 2026

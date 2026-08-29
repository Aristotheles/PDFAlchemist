<div align="center">

# ⚗️ PDFAlchemist

### Turn any pile of files into one clean PDF

**Merge JPG, PNG, PDF, TXT, DOC, and DOCX files into a single PDF — or split a PDF back apart. Free reordering, drag &amp; drop, Save As. A native Windows desktop app, no installation required.**

[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?style=for-the-badge&logo=python&logoColor=white)](https://www.python.org/)
[![Platform](https://img.shields.io/badge/Platform-Windows-0078D6?style=for-the-badge&logo=windows&logoColor=white)](#)
[![License](https://img.shields.io/github/license/Aristotheles/PDFAlchemist?style=for-the-badge)](LICENSE)
[![GitHub release](https://img.shields.io/github/v/release/Aristotheles/PDFAlchemist?style=for-the-badge&logo=github)](https://github.com/Aristotheles/PDFAlchemist/releases)

[English](#english) · [Türkçe](#türkçe)

</div>

---

# English

## Why PDFAlchemist?

You have a folder full of scan photos, screenshots, an old Word report, and a couple of PDFs — and you need them as *one* ordered PDF, right now. PDFAlchemist is a small, focused desktop tool that does exactly that: no email attachments, no online converters, no uploading your documents to a random website. Everything runs locally on your machine.

## Features

- 🖼️ **Multi-format input** — JPG, PNG, BMP, GIF, TIFF, WEBP, PDF, TXT, DOC, DOCX
- 🔀 **Free page ordering** — drag files up/down directly in the list, or use the Up/Down buttons
- ✂️ **Split PDFs** — by a fixed page count per file, or into equal parts (with one-click 2/3/4-way presets)
- 💾 **Save As** — pick the output name and location yourself
- 📊 **Live progress bar** while converting, merging, and splitting
- 🧵 **Non-blocking UI** — everything runs in a background thread
- 🖥️ **Single portable .exe** — built with PyInstaller, no Python installation needed on the target machine

## How it works

**Merge tab** — combine multiple files into one PDF:

| Input type | Conversion |
|---|---|
| `.pdf` | Pages copied as-is |
| `.jpg` `.png` `.bmp` `.gif` `.tiff` `.webp` | Rendered as a single-page PDF (EXIF rotation respected) |
| `.txt` | Word-wrapped, paginated PDF |
| `.doc` `.docx` | Converted via Microsoft Word automation (COM) — **requires Microsoft Word installed** |

All converted pages are merged in the exact order shown in the list, then written to the PDF you choose.

**Split tab** — break one PDF apart:

- **Fixed page count:** enter a number N, and the PDF is cut into consecutive files of N pages each.
- **Equal parts:** enter a number of parts (or use the 2/3/4-way quick buttons) and the pages are distributed as evenly as possible across that many files.

Output files are named `<original-name>_part1.pdf`, `_part2.pdf`, and so on, saved to a folder you choose.

## Download & Run

Grab the latest `PDFAlchemist.exe` from the [Releases](https://github.com/Aristotheles/PDFAlchemist/releases) page and double-click it. No installer, no admin rights needed.

> DOC/DOCX conversion needs Microsoft Word installed on the machine running the app (it uses Word's own PDF export). Everything else works standalone.

## Run from source

```bash
git clone https://github.com/Aristotheles/PDFAlchemist.git
cd PDFAlchemist
pip install -r requirements.txt
python main.py
```

## Build your own .exe

```bash
build.bat
```

This installs dependencies and runs PyInstaller, producing `dist\PDFAlchemist.exe`.

## Tech stack

- **UI:** Tkinter (stdlib)
- **PDF merge:** [pypdf](https://pypi.org/project/pypdf/)
- **Images → PDF:** [Pillow](https://pypi.org/project/Pillow/)
- **Text → PDF:** [reportlab](https://pypi.org/project/reportlab/)
- **Word → PDF:** [pywin32](https://pypi.org/project/pywin32/) (Word COM automation)
- **Packaging:** [PyInstaller](https://pyinstaller.org/)

## Contributing

Issues and pull requests are welcome. Keep changes focused and add a short description of what you tested.

---

# Türkçe

## Neden PDFAlchemist?

Elinizde tarama fotoğrafları, ekran görüntüleri, eski bir Word raporu ve birkaç PDF var — ve hepsini tek, sıralı bir PDF olarak istiyorsunuz, hemen. PDFAlchemist tam olarak bunu yapan küçük, odaklı bir masaüstü aracı: e-posta eki yok, online dönüştürücü yok, belgelerinizi rastgele bir siteye yüklemek yok. Her şey bilgisayarınızda, yerel olarak çalışır.

## Özellikler

- 🖼️ **Çoklu format desteği** — JPG, PNG, BMP, GIF, TIFF, WEBP, PDF, TXT, DOC, DOCX
- 🔀 **Serbest sayfa sıralama** — listede dosyaları doğrudan sürükleyerek veya Yukarı/Aşağı butonlarıyla sıralayın
- ✂️ **PDF bölme** — sabit sayfa sayısına göre veya eşit parçalara (tek tıkla 2'ye/3'e/4'e bölme seçenekleriyle)
- 💾 **Farklı Kaydet** — çıktı adını ve konumunu siz seçin
- 📊 **Canlı ilerleme çubuğu** dönüştürme, birleştirme ve bölme sırasında
- 🧵 **Kilitlenmeyen arayüz** — her işlem arka planda ayrı bir iş parçacığında çalışır
- 🖥️ **Tek parça taşınabilir .exe** — PyInstaller ile derlenmiş, hedef makinede Python kurulu olmasına gerek yok

## Nasıl çalışır

**Birleştir sekmesi** — birden fazla dosyayı tek bir PDF'de toplar:

| Girdi türü | Dönüşüm |
|---|---|
| `.pdf` | Sayfalar olduğu gibi kopyalanır |
| `.jpg` `.png` `.bmp` `.gif` `.tiff` `.webp` | Tek sayfalık PDF'e dönüştürülür (EXIF döndürmesi uygulanır) |
| `.txt` | Satır kaydırmalı, çok sayfalı PDF |
| `.doc` `.docx` | Microsoft Word otomasyonu (COM) ile dönüştürülür — **Microsoft Word kurulu olmalıdır** |

Tüm dönüştürülen sayfalar, listede gösterilen sırayla birleştirilip seçtiğiniz PDF dosyasına yazılır.

**Böl sekmesi** — tek bir PDF'i parçalara ayırır:

- **Sabit sayfa sayısı:** bir N sayısı girin, PDF art arda N'er sayfalık dosyalara bölünür.
- **Eşit parça:** parça sayısını girin (veya 2/3/4'e böl hızlı butonlarını kullanın), sayfalar bu sayıda dosyaya olabildiğince eşit dağıtılır.

Çıktı dosyaları `<orijinal-ad>_part1.pdf`, `_part2.pdf` şeklinde adlandırılıp seçtiğiniz klasöre kaydedilir.

## İndir ve Çalıştır

[Releases](https://github.com/Aristotheles/PDFAlchemist/releases) sayfasından en son `PDFAlchemist.exe` dosyasını indirip çift tıklamanız yeterli. Kurulum yok, yönetici izni gerekmez.

> DOC/DOCX dönüşümü için uygulamayı çalıştıran bilgisayarda Microsoft Word kurulu olmalıdır (Word'ün kendi PDF dışa aktarma özelliği kullanılır). Diğer her şey bağımsız çalışır.

## Kaynak koddan çalıştırma

```bash
git clone https://github.com/Aristotheles/PDFAlchemist.git
cd PDFAlchemist
pip install -r requirements.txt
python main.py
```

## Kendi .exe'nizi derleyin

```bash
build.bat
```

Bu komut bağımlılıkları kurar ve PyInstaller'ı çalıştırarak `dist\PDFAlchemist.exe` dosyasını üretir.

## Katkıda bulunma

Issue ve pull request'ler memnuniyetle karşılanır. Değişiklikleri odaklı tutun ve neyi test ettiğinizi kısaca belirtin.

---

<div align="center">

### 💖 Support this project / Bu projeye destek ol

This tool is free, open-source, and ad-free. If it saved you time, consider fueling further development — your support also helps fund my daughter's international higher education in engineering and architecture.

Bu araç ücretsiz, açık kaynak ve reklamsızdır. Zamanınızı kısalttıysa geliştirmeye devam etmem için destek olabilirsiniz — desteğiniz kızımın mühendislik & mimarlık alanındaki uluslararası yükseköğrenimini finanse etmeme de yardımcı oluyor.

<p>
  <a href="https://patreon.com/opensource2" target="_blank">
    <img src="https://img.shields.io/badge/Patreon-F96854?style=for-the-badge&logo=patreon&logoColor=white" alt="Become a Patron" />
  </a>
</p>

🪙 **Bitcoin (BTC, BlueWallet):** `bc1q7kpfdc9stpnexvwgpzxl8nzaua8wfyp2ht8xxa`

📷 **Instagram:** [@germanchunksofficial](https://instagram.com/germanchunksofficial) · [@kalptennagme](https://instagram.com/kalptennagme)
📺 **YouTube:** [Breath of Rumi](https://www.youtube.com/@BreathofRumi) · [Kalpten Nağme](https://www.youtube.com/@KalptenNa%C4%9Fme)
👤 **GitHub:** [@Aristotheles](https://github.com/Aristotheles)

</div>

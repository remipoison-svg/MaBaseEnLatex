# 📘 MaBaseDocxEnLatex

**Convertisseur massif DOCX & ODT → LaTeX (Pandoc + Python + PySide6)**

![badge-python](https://img.shields.io/badge/Python-3.10+-blue)
![badge-platform](https://img.shields.io/badge/Platforms-macOS%20%7C%20Windows%20%7C%20Linux-lightgrey)
![badge-license](https://img.shields.io/badge/License-GPLv3-green)
![badge-pandoc](https://img.shields.io/badge/Pandoc-Required-red)
![badge-status](https://img.shields.io/badge/Build-Reproducible-brightgreen)

## ✨ Fonctionnalités

-   Conversion .docx et .odt vers .tex\
-   Extraction et renommage automatique des images\
-   Copie optionnelle des autres fichiers\
-   UI moderne (PySide6)\
-   Build reproductible macOS / Windows / Linux

## 📦 Installation via les sources

``` bash
git clone https://github.com/<votre_repo>/MaBaseDocxEnLatex.git
cd MaBaseDocxEnLatex
pip install -r requirements.txt
```

## ⚠️ Pandoc requis

macOS :

``` bash
brew install pandoc
```

Windows : utiliser l'installeur officiel.\
Linux :

``` bash
sudo apt install pandoc
```

## 🏗 Rebuilder l'application

### macOS (.app)

``` bash
pyinstaller --windowed --noconfirm \
    --icon icon.icns \
    --name MaBaseDocxEnLatex \
    MaBaseDocxEnLatex.py
```

### Windows (.exe)

``` powershell
pyinstaller --windowed --noconfirm `
    --icon icon.ico `
    --name MaBaseDocxEnLatex `
    MaBaseDocxEnLatex.py
```

### Linux

``` bash
pyinstaller --windowed --noconfirm     --icon icon.png     --name MaBaseDocxEnLatex     MaBaseDocxEnLatex.py
```

## 📜 Licence

GPLv3 --- toute dérivation doit rester open‑source.

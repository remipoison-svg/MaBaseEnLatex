"""
MaBaseEnLatex — Convertisseur simple de fichiers .docx en LaTeX via Pandoc

Développé par Rémi Poison
Licence : GPLv3

Usage :
    python3 MaBaseEnLatex.py

Description :
    Cette application graphique permet de convertir des fichiers .docx en fichiers LaTeX
    en utilisant Pandoc. Elle offre une interface simple pour sélectionner un dossier source
    contenant des fichiers .docx et un dossier de destination pour les fichiers .tex générés. 
    Les images contenues dans les documents .docx sont extraites dans des sous-dossiers dédiés.
    L'application gère également l'installation de Pandoc via Homebrew (macOS) ou Chocolatey (Windows).
    
Requirements :
    - Python 3.x
    - PySide6
    - Pandoc (installable via l'application si nécessaire)
"""


import sys
import os
import subprocess
import shutil
import re
from pathlib import Path

def bundled_path(rel_path: str) -> str:
    """
    Retourne le chemin vers un fichier dans le bundle .app.
    En mode développement, renvoie juste le chemin relatif.
    """
    if hasattr(sys, "_MEIPASS"):
        return os.path.join(sys._MEIPASS, rel_path)
    # Mode normal (en dehors du .app)
    return os.path.join(os.path.dirname(__file__), rel_path)

def get_pandoc_path() -> str:
    """
    Retourne le chemin vers le binaire pandoc.

    Priorité :
    1) En mode application packagée (PyInstaller) :
       - macOS : MaBaseDocxEnLatex.app/Contents/Resources/pandoc
       - Windows/Linux : pandoc ou pandoc.exe dans le même dossier que l'exécutable
    2) En mode développement :
       - pandoc trouvé dans le PATH
       - sinon binaire local au dossier du script (pandoc ou pandoc.exe)
    """
    # 1) Cas application packagée (PyInstaller)
    if getattr(sys, "frozen", False):
        exe_path = Path(sys.executable).resolve()
        exe_dir = exe_path.parent

        # Cas spécifique macOS : bundle .app avec Resources/pandoc
        if sys.platform == "darwin":
            contents = exe_dir.parent  # .../Contents
            resources = contents / "Resources"
            mac_pandoc = resources / "pandoc"
            if mac_pandoc.exists():
                return str(mac_pandoc)

        # Cas générique (Windows / Linux) : pandoc à côté de l'exe
        candidates = [
            exe_dir / "pandoc",
            exe_dir / "pandoc.exe",
        ]
        for c in candidates:
            if c.exists():
                return str(c)

        # Si on n'a rien trouvé dans le bundle, on tente quand même le PATH
        import shutil
        from_path = shutil.which("pandoc")
        if from_path:
            return from_path

        # Échec total
        raise FileNotFoundError("Impossible de trouver pandoc (bundle PyInstaller).")

    # 2) Mode développement (script normal)
    import shutil

    # 2.a. D'abord essayer le PATH système
    from_path = shutil.which("pandoc")
    if from_path:
        return from_path

    # 2.b. Sinon, chercher un binaire local au dossier du script
    script_dir = Path(__file__).resolve().parent
    candidates = [
        script_dir / "pandoc",
        script_dir / "pandoc.exe",
    ]
    for c in candidates:
        if c.exists():
            return str(c)

    raise FileNotFoundError(
        "Pandoc introuvable : ni dans le PATH, ni à côté du script (pandoc/pandoc.exe)."
    )


from PySide6.QtCore import QObject, Signal, Qt, QThread, QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QApplication,
    QMainWindow,
    QWidget,
    QLabel,
    QPushButton,
    QVBoxLayout,
    QHBoxLayout,
    QLineEdit,
    QFileDialog,
    QProgressBar,
    QPlainTextEdit,
    QMessageBox,
    QStackedWidget,
    QCheckBox,
    QGroupBox,
    QFormLayout,
    QFrame
)


# ==========================
# Worker de conversion
# ==========================

class ConversionWorker(QObject):
    progress = Signal(int, int)       # courant, total
    log = Signal(str)
    finished = Signal()
    error = Signal(str)

    def __init__(self, input_dir: Path, output_dir: Path, recursive: bool = True, copy_others: bool = False):
        super().__init__()
        self.input_dir = Path(input_dir)
        self.output_dir = Path(output_dir)
        self.recursive = recursive
        self.copy_others = copy_others
        self._cancelled = False

    def cancel(self):
        self._cancelled = True

    def _rename_images_for_tex(self, tex_path: Path, docx_stem: str):
        """
        Renomme les fichiers d'images référencés par \\includegraphics
        en [docx_stem]_img_XXX.ext et met à jour le .tex en conséquence.
        """
        try:
            content = tex_path.read_text(encoding="utf-8")
        except Exception as e:
            self.log.emit(f"Impossible de lire {tex_path} pour renommer les images : {e!r}")
            return

        pattern = re.compile(r'\\includegraphics(?:\[[^\]]*\])?\{([^}]+)\}')
        matches = pattern.findall(content)

        if not matches:
            return

        mapping = {}
        counter = 1

        for rel_path in matches:
            # Éviter de traiter plusieurs fois le même chemin
            if rel_path in mapping:
                continue

            img_abs = (tex_path.parent / rel_path).resolve()
            if not img_abs.exists() or not img_abs.is_file():
                continue

            ext = img_abs.suffix
            if not ext:
                continue

            # Nouveau nom : [docx_stem]_img_XXX.ext
            while True:
                new_name = f"{docx_stem}_img_{counter:03d}{ext}"
                counter += 1
                new_abs = img_abs.with_name(new_name)
                if not new_abs.exists():
                    break

            try:
                img_abs.rename(new_abs)
            except Exception as e:
                self.log.emit(f"Erreur lors du renommage de {img_abs} → {new_abs} : {e!r}")
                continue

            # Chemin relatif depuis le .tex
            new_rel = os.path.relpath(new_abs, tex_path.parent)
            new_rel = Path(new_rel).as_posix()  # slashes façon LaTeX

            mapping[rel_path] = new_rel

        if not mapping:
            return

        for old, new in mapping.items():
            content = content.replace(old, new)

        try:
            tex_path.write_text(content, encoding="utf-8")
            self.log.emit(f"Renommage des images pour {tex_path.name} terminé ({len(mapping)} fichier(s)).")
        except Exception as e:
            self.log.emit(f"Erreur lors de l'écriture de {tex_path} après renommage : {e!r}")

    def _copy_other_files(self):
        """
        Copie tous les fichiers non .docx, non .odt et non .tex du dossier source
        vers le dossier de sortie, en conservant l'arborescence.
        """
        if not self.copy_others:
            return

        other_files = []

        if self.recursive:
            iterator = self.input_dir.rglob("*")
        else:
            iterator = self.input_dir.glob("*")

        for p in iterator:
            if p.is_file():
                suffix = p.suffix.lower()
                # On NE copie pas les fichiers source .docx/.odt ni les .tex générés
                if suffix not in {".docx", ".odt", ".tex"}:
                    other_files.append(p)

        if not other_files:
            return

        self.log.emit(f"Copie de {len(other_files)} autre(s) fichier(s) (PDF, images, etc.).")

        for src in other_files:
            if self._cancelled:
                self.log.emit("Copie de fichiers annulée par l’utilisateur.")
                return

            rel_path = src.relative_to(self.input_dir)
            dest = self.output_dir / rel_path
            dest.parent.mkdir(parents=True, exist_ok=True)

            if dest.exists():
                self.log.emit(f"Fichier déjà présent, non recopié : {dest}")
                continue

            try:
                shutil.copy2(src, dest)
            except Exception as e:
                self.log.emit(f"Erreur lors de la copie de {src} : {e!r}")

    def run(self):
        try:
            if not self.input_dir.exists():
                self.error.emit(f"Dossier source introuvable : {self.input_dir}")
                self.finished.emit()
                return

            # Récupérer tous les fichiers .docx ET .odt
            if self.recursive:
                candidates = list(self.input_dir.rglob("*"))
            else:
                candidates = list(self.input_dir.glob("*"))

            source_files = [
                p for p in candidates
                if p.is_file() and p.suffix.lower() in {".docx", ".odt"}
            ]

            total = len(source_files)

            # Éventuellement copier les autres fichiers
            self.output_dir.mkdir(parents=True, exist_ok=True)
            self._copy_other_files()

            if total == 0:
                self.log.emit("Aucun fichier .docx ou .odt trouvé dans le dossier sélectionné.")
                self.finished.emit()
                return

            for idx, src_path in enumerate(source_files, start=1):
                if self._cancelled:
                    self.log.emit("Conversion annulée par l’utilisateur.")
                    self.finished.emit()
                    return

                rel_path = src_path.relative_to(self.input_dir)
                # On garde la structure de sous-dossiers dans la sortie
                target_dir = self.output_dir / rel_path.parent
                target_dir.mkdir(parents=True, exist_ok=True)

                tex_name = src_path.stem + ".tex"
                tex_path = target_dir / tex_name

                self.log.emit(f"Conversion de : {src_path}")

                # Dossier où pandoc va extraire les médias de CE document
                media_dir = target_dir / f"{src_path.stem}_files"

                try:
                    # Choix du format d'entrée selon l'extension
                    suffix = src_path.suffix.lower()
                    if suffix == ".docx":
                        from_format = "docx"
                    elif suffix == ".odt":
                        from_format = "odt"
                    else:
                        # Ne devrait pas arriver, mais on sécurise
                        self.log.emit(f"Extension non gérée pour {src_path}, ignoré.")
                        continue

                    # Chemin vers le binaire pandoc
                    pandoc_path = get_pandoc_path()

                    cmd = [
                        pandoc_path,
                        str(src_path),
                        "-o",
                        str(tex_path),
                        f"--from={from_format}",
                        "--to=latex",
                        "--standalone",
                        f"--extract-media={media_dir}",
                    ]

                    result = subprocess.run(
                        cmd,
                        capture_output=True,
                        text=True,
                        check=False,
                    )

                    if result.returncode != 0:
                        msg = (
                            f"Erreur pandoc pour {src_path} :\n"
                            f"{result.stderr.strip()}\n"
                        )
                        self.log.emit(msg)
                    else:
                        self.log.emit(f"OK → {tex_path}")
                        # Renommer les images et mettre à jour le .tex
                        self._rename_images_for_tex(tex_path, src_path.stem)

                except Exception as e:
                    self.log.emit(f"Exception pendant la conversion de {src_path} : {e!r}")

                self.progress.emit(idx, total)

            self.finished.emit()

        except Exception as e:
            self.error.emit(str(e))
            self.finished.emit()


# ==========================
# Page d’introduction
# ==========================

class IntroPage(QWidget):
    start_requested = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self._build_ui()

    def _build_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(40, 40, 40, 40)
        layout.setSpacing(20)

        title = QLabel("MaBaseEnLatex")
        title.setAlignment(Qt.AlignCenter)
        title.setStyleSheet("font-size: 24px; font-weight: bold;")

        intro_text = QLabel(
            "<b>Bienvenue dans l'utilitaire MaBaseDocxEnLatex.</b><br><br>"
            "Cet outil vous permet de convertir facilement un dossier complet de documents "
            "<code>.docx</code> ou <code>.odt</code> en fichiers <code>.tex</code> (LaTeX), en extrayant "
            "et en renommant les images automatiquement. Idéal pour construire rapidement une base de "
            "documents LaTeX à partir de vos documents existants, en quelques clics seulement."
        )
        intro_text.setWordWrap(True)

        files_text = QLabel(
            "<b>Gestion des fichiers et des médias.</b><br><br>"
            "Pour chaque fichier <code>.docx</code> ou <code>.odt</code> trouvé dans le dossier source, "
            "un fichier <code>.tex</code> portant le même nom est créé dans le dossier "
            "de destination (en conservant éventuellement la structure de sous-dossiers).<br><br>"
            "Les images et autres médias intégrés dans les documents sont extraits par l'utilitaire "
            "dans un dossier dédié (par exemple <code>MonDocument_files/</code>) à côté du fichier "
            "<code>.tex</code>. Les noms des images sont automatiquement renommés sous la forme "
            "<code>[NomDuFichier]_img_001.ext</code>, <code>_img_002.ext</code>, etc. "
            "Vos fichiers d’origine ne sont jamais modifiés."
        )
        files_text.setWordWrap(True)

        # 🔹 Layout pour le bouton en bas de la page
        buttons_layout = QHBoxLayout()
        buttons_layout.setContentsMargins(0, 0, 0, 0)
        buttons_layout.setSpacing(0)

        start_button = QPushButton("Démarrer")
        start_button.setFixedWidth(160)
        start_button.setStyleSheet("font-size: 16px;")
        start_button.clicked.connect(self.start_requested.emit)

        buttons_layout.addStretch()
        buttons_layout.addWidget(start_button)
        buttons_layout.addStretch()

        layout.addWidget(title)
        layout.addSpacing(10)
        layout.addWidget(intro_text)
        layout.addWidget(files_text)
        layout.addStretch()
        layout.addLayout(buttons_layout)


# ==========================
# Page principale (conversion)
# ==========================

class MainPage(QWidget):
    start_conversion = Signal(str, str, bool, bool)

    def __init__(self, parent=None):
        super().__init__(parent)
        self._build_ui()

    def _build_ui(self):
        main_layout = QVBoxLayout(self)
        main_layout.setContentsMargins(20, 20, 20, 20)
        main_layout.setSpacing(15)

        # Groupe : Dossiers
        group_paths = QGroupBox("Dossiers")
        form_layout = QFormLayout()
        group_paths.setLayout(form_layout)

        # Dossier source
        self.input_edit = QLineEdit()
        btn_input = QPushButton("Parcourir…")
        btn_input.clicked.connect(self._choose_input_dir)

        input_layout = QHBoxLayout()
        input_layout.addWidget(self.input_edit)
        input_layout.addWidget(btn_input)

        form_layout.addRow("Dossier contenant les fichiers .docx :", input_layout)

        # Dossier de destination
        self.output_edit = QLineEdit()
        btn_output = QPushButton("Parcourir…")
        btn_output.clicked.connect(self._choose_output_dir)

        output_layout = QHBoxLayout()
        output_layout.addWidget(self.output_edit)
        output_layout.addWidget(btn_output)

        form_layout.addRow("Dossier de destination pour les .tex :", output_layout)

        # Options
        self.recursive_checkbox = QCheckBox("Inclure les sous-dossiers")
        self.recursive_checkbox.setChecked(True)
        form_layout.addRow("", self.recursive_checkbox)

        self.copy_others_checkbox = QCheckBox("Copier aussi les autres fichiers (PDF, PNG, etc.)")
        self.copy_others_checkbox.setChecked(False)
        form_layout.addRow("", self.copy_others_checkbox)

        main_layout.addWidget(group_paths)

        # Bouton Procéder + barre de progression
        controls_layout = QHBoxLayout()
        self.run_button = QPushButton("Procéder")
        self.run_button.clicked.connect(self._on_run_clicked)

        self.cancel_button = QPushButton("Annuler")
        self.cancel_button.setEnabled(False)

        controls_layout.addWidget(self.run_button)
        controls_layout.addWidget(self.cancel_button)
        controls_layout.addStretch()

        self.progress_bar = QProgressBar()
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)

        main_layout.addLayout(controls_layout)
        main_layout.addWidget(self.progress_bar)

        # Zone de log
        self.log_widget = QPlainTextEdit()
        self.log_widget.setReadOnly(True)
        self.log_widget.setPlaceholderText("Journal de conversion…")
        main_layout.addWidget(self.log_widget, stretch=1)

    def _choose_input_dir(self):
        directory = QFileDialog.getExistingDirectory(
            self,
            "Choisir le dossier contenant les fichiers .docx",
            "",
        )
        if directory:
            self.input_edit.setText(directory)

    def _choose_output_dir(self):
        directory = QFileDialog.getExistingDirectory(
            self,
            "Choisir le dossier de destination pour les fichiers .tex",
            "",
        )
        if directory:
            self.output_edit.setText(directory)

    def _on_run_clicked(self):
        input_dir = self.input_edit.text().strip()
        output_dir = self.output_edit.text().strip()
        recursive = self.recursive_checkbox.isChecked()
        copy_others = self.copy_others_checkbox.isChecked()

        if not input_dir:
            QMessageBox.warning(self, "Dossier source manquant",
                                "Veuillez sélectionner un dossier source contenant des fichiers .docx.")
            return

        if not output_dir:
            QMessageBox.warning(self, "Dossier de destination manquant",
                                "Veuillez sélectionner un dossier de destination pour les fichiers .tex.")
            return

        self.log_widget.clear()
        self.progress_bar.setValue(0)
        self.run_button.setEnabled(False)
        self.cancel_button.setEnabled(True)

        self.start_conversion.emit(input_dir, output_dir, recursive, copy_others)

    # Méthodes utilitaires pour le MainWindow

    def append_log(self, text: str):
        self.log_widget.appendPlainText(text)

    def set_progress(self, value: int):
        self.progress_bar.setValue(value)

    def set_running(self, running: bool):
        self.run_button.setEnabled(not running)
        self.cancel_button.setEnabled(running)


# ==========================
# Fenêtre principale
# ==========================

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("MaBaseEnLatex")
        self.resize(900, 600)

        self.thread: QThread | None = None
        self.worker: ConversionWorker | None = None

        self._build_ui()

    def _build_ui(self):
        self.stacked = QStackedWidget()
                # --- conteneur principal : pages + bandeau ---
        container = QWidget()
        vbox = QVBoxLayout(container)
        vbox.setContentsMargins(0, 0, 0, 0)
        vbox.setSpacing(0)

        # zone principale avec les pages
        vbox.addWidget(self.stacked)

        # --- Bandeau bas fixe ---
        footer = QFrame()
        footer.setFrameShape(QFrame.NoFrame)
        footer.setStyleSheet("background: #e6e6e6;")
        footer_layout = QHBoxLayout(footer)
        footer_layout.setContentsMargins(10, 4, 10, 4)

        footer_label = QLabel(
            "Développé par Rémi Poison - novembre 2025 - licence GPLv3"
        )
        footer_label.setStyleSheet("color: #555; font-size: 11px;")
        footer_label.setAlignment(Qt.AlignCenter)

        footer_layout.addWidget(footer_label)

        vbox.addWidget(footer)

        self.setCentralWidget(container)


        self.intro_page = IntroPage()
        self.main_page = MainPage()

        self.stacked.addWidget(self.intro_page)
        self.stacked.addWidget(self.main_page)

        # Connexions
        self.intro_page.start_requested.connect(
            lambda: self.stacked.setCurrentWidget(self.main_page)
        )

        self.main_page.start_conversion.connect(self._start_conversion)
        self.main_page.cancel_button.clicked.connect(self._cancel_conversion)

        # On démarre sur la page d’intro
        self.stacked.setCurrentWidget(self.intro_page)

    def _check_pandoc_available(self) -> bool:
        try:
            pandoc_path = get_pandoc_path()
            result = subprocess.run(
                [pandoc_path, "--version"],
                capture_output=True,
                text=True,
            )
            if result.returncode != 0:
                raise RuntimeError("pandoc renvoie un code de retour non nul.")
            return True
        except Exception:
            QMessageBox.critical(
                self,
                "Pandoc introuvable",
                "Pandoc ne semble pas installé ou n’est pas accessible dans l'appli.",
            )
            return False

    def _start_conversion(self, input_dir: str, output_dir: str, recursive: bool, copy_others: bool):
        if not self._check_pandoc_available():
            self.main_page.set_running(False)
            return

        input_path = Path(input_dir)
        output_path = Path(output_dir)

        self.thread = QThread()
        self.worker = ConversionWorker(input_path, output_path, recursive, copy_others)
        self.worker.moveToThread(self.thread)

        # Connexions worker ↔ thread
        self.thread.started.connect(self.worker.run)
        self.worker.finished.connect(self.thread.quit)
        self.worker.finished.connect(self._on_conversion_finished)
        self.worker.finished.connect(self.worker.deleteLater)
        self.thread.finished.connect(self.thread.deleteLater)

        self.worker.progress.connect(self._on_progress)
        self.worker.log.connect(self.main_page.append_log)
        self.worker.error.connect(self._on_error)

        self.thread.start()

    def _cancel_conversion(self):
        if self.worker is not None:
            self.worker.cancel()
            self.main_page.append_log("Demande d’annulation envoyée…")

    def _on_progress(self, current: int, total: int):
        if total > 0:
            percent = int(current * 100 / total)
        else:
            percent = 0
        self.main_page.set_progress(percent)

    def _on_conversion_finished(self):
        self.main_page.set_running(False)
        self.main_page.append_log("Conversion terminée.")
        self.worker = None
        self.thread = None

    def _on_error(self, message: str):
        QMessageBox.critical(self, "Erreur", message)
        self.main_page.append_log(f"[ERREUR] {message}")


# ==========================
# Point d’entrée
# ==========================

def main():
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()

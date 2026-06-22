# PDF vers DOCX

Convertisseur Python pour transformer un PDF en fichier `.docx` ouvrable avec Microsoft Word, LibreOffice ou Google Docs.

## Pourquoi il y a deux modes

Un PDF peut contenir du vrai texte, ou seulement une image/des formes vectorielles qui ressemblent a du texte.

- PDF avec texte natif: le script extrait directement les paragraphes.
- PDF scanne ou texte vectorise: le script doit utiliser l'OCR, c'est-a-dire une reconnaissance visuelle du texte, comme si on demandait a un humain de lire une photo.

Piege courant: un PDF peut afficher du texte a l'ecran sans contenir de texte copiable. Si tu ne peux pas selectionner/copier le texte dans ton lecteur PDF, il faut probablement l'OCR.

## Installation

```bash
python3 -m venv .venv
source .venv/bin/activate
python3 -m pip install -r requirements.txt
```

Pour l'OCR, il faut aussi installer Tesseract sur la machine:

```bash
sudo apt update
sudo apt install tesseract-ocr tesseract-ocr-fra tesseract-ocr-eng
```

Verification:

```bash
python3 pdf_to_docx.py --help
tesseract --version
```

## Utilisation

Conversion automatique: extraction texte si possible, OCR sinon.

```bash
python3 pdf_to_docx.py document.pdf document.docx
```

Par defaut, le script utilise `--engine auto`:

- si le PDF contient du texte selectionnable, il utilise le moteur `layout`, qui conserve mieux les positions, images et tableaux;
- sinon, il revient au moteur `simple`, qui peut faire de l'OCR.

Pour privilegier la mise en page:

```bash
python3 pdf_to_docx.py document.pdf document.docx --engine layout
```

PDF avec du texte selectionnable uniquement:

```bash
python3 pdf_to_docx.py document.pdf document.docx --engine simple --mode text
```

Forcer l'OCR sur toutes les pages:

```bash
python3 pdf_to_docx.py document.pdf document.docx --engine simple --mode ocr --ocr-lang fra+eng
```

Garder une image de chaque page dans le `.docx`, utile si le PDF contient des schemas ou elements vectoriels que Word ne peut pas reconstruire proprement:

```bash
python3 pdf_to_docx.py document.pdf document.docx --include-page-preview
```

## Verification du resultat

```bash
ls -lh document.docx
```

Puis ouvre `document.docx` avec Word ou LibreOffice.

## Limites importantes

- Word ne sait pas reconstruire parfaitement la mise en page complexe d'un PDF.
- Le moteur `layout` donne une meilleure disposition, mais il a besoin d'un PDF avec texte selectionnable.
- Les dessins vectoriels du PDF ne deviennent pas des formes Word editables; `--include-page-preview` les ajoute comme images.
- L'OCR peut faire des erreurs sur les accents, les tableaux, les polices fantaisie ou les scans flous.
- Pour un document administratif important, relis toujours le `.docx` genere.

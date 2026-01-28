# Docky (Fabric Digital SEO)

Internal tool for the SEO team. Turns a SEMrush Keyword Strategy Builder CSV into a client DOCX.

## Install (editable)
In PowerShell, from the repo folder:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -e .
```

That creates a `docky` command in this virtual environment.

## Run
```powershell
docky
```

## What pip install does
- Downloads and installs the Python dependencies (aiohttp, pandas, python-docx, etc.)
- Installs this repo as a package into the current Python environment
- Creates a `docky` command that runs `docky.cli:main`

## API key
First run asks for your OpenRouter API key and saves it here:

- `%APPDATA%\Docky\openrouter_api_key.txt`

Do not commit keys into GitHub.

## CSV input (SEMrush)
Export from **Keyword Strategy Builder**.

Required columns:
- `Tags` (all rows must be tagged)
- `Keyword`
- `Volume`
- `Keyword Difficulty`

Tags are used as page names and the script groups output by Tag.

## Fonts
Roboto font files are bundled in the repo for the wordcloud image.
Word will use Roboto only if it is installed on your PC; if not, Word will fall back to another font.

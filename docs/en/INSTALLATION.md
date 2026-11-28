# Installation guide

> Português: [../INSTALACAO.md](../INSTALACAO.md)

| | VBA (inside Excel) | Python (command line) |
|---|---|---|
| Needs Excel? | Yes (Windows recommended) | **No** |
| Install anything? | No, just import modules | Python 3.10+ |
| Best for | daily use inside the workbook | many files, automation, machines without Excel |

## Option 1: VBA (Excel for Windows)

1. Download the repository (**Code › Download ZIP**) and extract it.
2. In Excel, open your workbook and press **Alt+F11**.
3. Select your workbook's project, then use **File › Import File...** (`Ctrl+M`) for each module in `src/vba`:

   | File | Required | Purpose |
   |---|---|---|
   | `modCondoExcelConfig.bas` | yes | settings (sheet name, total cell, tolerance) |
   | `modCondoExcelUtils.bas` | yes | helpers (value parsing, formatting) |
   | `modCondoExcelRateio.bas` | yes | validation rules and the `ValidarRateio` macro |
   | `modCondoExcelRelatorios.bas` | yes | report generation |
   | `modCondoExcelModelo.bas` | no | blank template (`CriarModeloRateio`) |
   | `modCondoExcelTestes.bas` | no | automated tests (`ExecutarTestesCondoExcel`); needs the template module |

4. Run **Debug › Compile VBAProject**. If nothing happens, the modules compiled successfully.
5. Save as **Excel Macro-Enabled Workbook (*.xlsm)**, or import the modules into
   your **Personal Macro Workbook** (`PERSONAL.XLSB`) to use them everywhere.

**Troubleshooting:**
- If accents look like `Ã§`, the `.bas` file was re-saved as UTF-8. Download it again; the repository files are ANSI/Windows-1252.
- "User-defined type not defined" means a required module is missing.

## Option 2: Python (Windows, Linux, macOS)

1. Install Python 3.10+ from [python.org](https://www.python.org/downloads/).
   On Windows, tick **"Add python.exe to PATH"**. Check the version with
   `python --version`, or use `py` on Windows.
2. Get the code and install:

```bash
git clone https://github.com/germanoreichel/CondoExcel-Toolkit.git
cd CondoExcel-Toolkit
python -m venv .venv
.venv\Scripts\activate          # Windows  (Linux/Mac: source .venv/bin/activate)
python -m pip install -r requirements.txt   # openpyxl + the condoexcel package
```

3. Smoke test:

```bash
python -m condoexcel --version
python -m condoexcel examples/Exemplo_Rateio_Valido.xlsx --output test.xlsx
```

The expected result is `Resultado final ......: APROVADO`.

4. Optional, Windows: drag workbooks onto **`Validar_Rateio.bat`** (or a desktop shortcut to it) to validate them without typing commands.

For development: `python -m pip install -r requirements-dev.txt && python -m pytest`.

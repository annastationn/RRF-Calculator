# RRF Calculator v2

Desktop application for macOS and Windows for chromatographic RRF calculations.

## What changed in v2

The old dictionary schema:

```text
class | H_formula | summary_group
```

was replaced by a chemistry-oriented schema:

```text
name | type | formula_rule | summary_group
```

Two entry types are supported:

- `class` — a homologous class that requires `C<number>` in `Group Name`.
- `compound` — an exact compound with a fixed molecular formula.

Input workbooks may contain `Compound Name`, `Group Name`, or both. `Volume`
is always required. If both names are present, `Compound Name` supplies the
exact formula and `Group Name` supplies the classification used in the summary.
If the compound is unknown but the group is recognized, the group rule is used
as a fallback.

Parameterized classes may use either source naming convention: `aromatic C10`
or prefix notation such as `C2-benzene`. In both cases the extracted number is
substituted for `n` in that class's formula rule.

A trailing uncertainty marker such as `Methylpiperazine (?)` is ignored during
dictionary lookup. Rows whose `Group Name` is `Unidentified` use a fixed
RRF selected before calculation. The Calculation tab offers `0.8`, `1.0` and
`1.2` (default), and also accepts another positive number entered manually.
The selected value applies to every `Unidentified` row in that calculation.
These rows keep C, H, Formula and Molecular Weight empty and participate in the
same `RRF*V` normalization as identified components. For compatibility,
the same behavior applies when `Compound Name` is `Unidentified` and Group Name
is empty. Additional unknown-component labels can be added to
`core.UNIDENTIFIED_LABELS`.

Examples:

```text
aromatic | class | C[n]H[2*n-6] | monocyclic aromatics
phenol class example | class | C[n]H[2*n-6]O | phenols
shifted series | class | C[n+6]H[2*n+6]O2N | nitrogen compounds
benzoic acid | compound | C7H6O2 | acids
```

The built-in defaults contain only the original validated hydrocarbon classes. Oxygenated or other new classes can be added through the GUI.

## Molecular formula and molecular weight

For a class entry:

```text
Group Name: aromatic C10
rule: C[n]H[2*n-6]
result: C10H14
```

`n` is always the number written after the class name in `Group Name`. It may
be used in an arithmetic expression for any element. For example:

```text
Group Name: shifted series C10
rule: C[n+6]H[2*n+6]O2N
result: C16H26O2N
```

Supported operators inside square brackets are `+`, `-`, `*`, `/`, `**`, and
parentheses. Every resulting atom count must be a non-negative integer.

For an exact compound:

```text
Group Name: benzoic acid
formula_rule: C7H6O2
result: C7H6O2
```

The program parses the final formula and automatically calculates:

- C
- H
- Formula
- Molecular Weight
- RRF
- RRF*V
- w, %

All 118 currently named chemical elements are recognized. For elements without
a standard atomic weight, the representative isotope mass number is used.

## Moving the chemical dictionary to another computer

The **Chemical dictionary** tab includes two portability actions:

- **Export dictionary…** validates the entries currently shown in the table and
  saves them to a portable UTF-8 JSON file.
- **Import dictionary…** validates a previously exported JSON file, asks for
  confirmation, replaces the current dictionary and saves it as the active
  user dictionary on that computer.

This makes custom classes and compounds available on another installation
without manually recreating them. Importing replaces the whole current
dictionary, so export a backup first if the destination already contains
custom entries.

## RRF model

The calculation is isolated in `core.calculate_rrf()`:

```text
RRF = MolecularWeight * 0.83905 / (12.011 * number_of_C_atoms)
```

For the original hydrocarbon classes this is exactly equivalent to the previous implementation. For heteroatom-containing compounds the full molecular weight is used in the numerator. If the analytical methodology requires another model, only `calculate_rrf()` needs to be changed.

## Backward compatibility

- Existing input names such as `aromatic C10`, `naphthene C12`, etc. continue to work.
- `C19+` and `C14 ?` continue to use the numeric C value with a warning.
- A class without `C<number>` is still skipped with a warning.
- Old user `classes.json` dictionaries are automatically migrated to the v2 format when the app starts.
- Class summary and heatmap are retained.

## Run on macOS

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python app.py
```

## Run on Windows

```powershell
py -3.12 -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python app.py
```

## Build a single Windows EXE

```powershell
pyinstaller --noconfirm --clean --onefile --windowed --name "RRF Calculator" --add-data "default_classes.json;." app.py
```

The result will be:

```text
dist\RRF Calculator.exe
```

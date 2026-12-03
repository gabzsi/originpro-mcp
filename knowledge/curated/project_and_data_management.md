# Project and Data Management (OriginPro 2025)

Clean organization of folders, file formats, column designations, and metadata rows keeps OriginPro projects reproducible and automation-friendly.

## Project Explorer (PE) Folders

Organize raw data, analysis sheets, and final figures into dedicated Project Explorer folders:

```python
import originpro as op

op.pe.mkdir('RawData', chk=True)
op.pe.mkdir('Analysis', chk=True)
op.pe.mkdir('Figures', chk=True)

op.pe.cd('/RawData')
print(op.pe.pwd())      # '/RawData'
print(op.pe.dir())      # List windows/subfolders in current PE folder
```
- LabTalk equivalents: `pe_mkdir`, `pe_cd`, `pe_dir`, `pe_move`.
- Keep window **short names** unique across the project; use **long names** (`lname`) for human-readable titles.

## `.opju` vs `.opj` Project Formats

| Feature | `.opju` (Unicode) | `.opj` (Legacy ANSI) |
| :--- | :--- | :--- |
| **Status** | Default since Origin 2018 (recommended) | Legacy format |
| **Character Set** | Full UTF-8 / Unicode (symbols, Greek letters, units) | ANSI / code-page limited |
| **File Size** | Smaller (compressed) | Larger |
| **Compatibility** | Origin 2018 through OriginPro 2025 | Pre-2018 Origin versions |

Always save new projects as `.opju` (`op.save('C:/proj/study.opju')`) unless an older Origin version must open the file.

## Column Designations (`X`, `Y`, `Z`, `E`, `L`)

OriginPro uses column designations to infer plot roles automatically:

- **`X`**: Independent variable. Multiple `X` columns in one sheet pair each `Y` column with the **nearest preceding `X` column**.
- **`Y`**: Dependent variable.
- **`Z`**: Third coordinate for 3D scatter, surface, and contour plots.
- **`E`** (`yEr±` / `xEr±`): Error bar column associated with the preceding `Y` (or `X`) column.
- **`L`**: Text label column for annotating data points.

### Setting Designations
```python
# Set across columns using a designation string
wks.cols_axis('XYEY')

# Or per column when populating data
wks.from_list(0, x_data, axis='X')
wks.from_list(1, y_data, axis='Y')
wks.from_list(2, err_data, axis='E')
```
In LabTalk: `wks.col1.type = 4;` (`1`=Y, `2`=Disregard, `3`=Y Error, `4`=X, `5`=Label, `6`=Z, `7`=X Error).

## Worksheet Label Rows (`L`, `U`, `C`, `F`, `P`)

OriginPro worksheets store structured metadata in header rows above row 1:

| Code | Row Name | Purpose |
| :--- | :--- | :--- |
| `L` | **Long Name** | Descriptive column title (used in axis titles & legends) |
| `U` | **Units** | Physical units (e.g., `nm`, `mV`, `K`) |
| `C` | **Comments** | Sample/run metadata (often displayed in legends) |
| `F(x)=` | **Formula** | Column expression (e.g., `Col(A)*2`) |
| `P1`, `P2`... | **Parameters** | User-defined metadata rows (e.g., `Temperature`, `Batch`) |

### Reading and Writing Label Rows
```python
# Python API
wks.set_labels(['Time', 'Current'], type='L')
wks.set_labels(['s', 'mA'], type='U')
wks.set_labels(['Control', 'Sample 1'], type='C')

long_names = wks.get_labels(type='L')
```
```labtalk
// LabTalk
col(A)[L]$ = "Time";
col(A)[U]$ = "s";
col(A)[C]$ = "Control";
```

## Memory-Efficient Imports & Data Types

Large spectral or time-series batches can consume significant RAM and `.opju` storage if imported with default settings:

- **Shared X column (`shared_x=True`)**: Store a single X column for all spectra sharing the same axis instead of repeating X/Y pairs.
- **32-bit Float vs 64-bit Double (`dtype="float"` vs `"double"`)**: OriginPro defaults to 64-bit `double` (`wks.colN.numerictype = 1`). Setting Y columns to 32-bit `float` (`wks.colN.numerictype = 2`) halves worksheet RAM for large datasets while keeping X in `double`.
- **Data Connector lifecycle (`keep_dc=False` vs `True`)**: Keeping `keep_dc=False` (default) removes the Data Connector after import to avoid connector RAM overhead; `keep_dc=True` links huge external files without embedding all data in `.opju`.
- **Natural numeric sorting**: Discover batch files with `folder` + `pattern` so numbered filenames sort naturally (e.g., `2uL` before `10uL` before `100uL`).
- **Avoiding `impASC` stray workbooks**: When using LabTalk `impASC` directly, pass `options.ImpMode:=0 options.Names.FNameToBk:=0 options.Names.FNameToSht:=0` to import into the target sheet without spawning extra workbooks.

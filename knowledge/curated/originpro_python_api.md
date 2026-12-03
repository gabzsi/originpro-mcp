# OriginPro Python API (`originpro`)

The `originpro` package (`import originpro as op`) provides Pythonic access to OriginPro 2025 from external Python processes or Origin's embedded Python environment.

## Connecting and Lifecycle (`attach` / `detach`)

When running from an external Python process (e.g., an MCP server or CLI script):

```python
import originpro as op

# Attach to an already-running OriginPro instance
op.attach()

# Optional: show or hide the OriginPro GUI window
op.set_show(True)

# Always detach when finished so OriginPro stays responsive and clean
op.detach()
```
- Use `op.new()` to start a fresh project, `op.open(path)` to load `.opju`/`.opj`, and `op.save(path)` to save.
- **0-based indexing**: All Python sequence/index access in `originpro` (`wb[0]`, `gp[0]`, `wks.to_list(0)`) is **0-based**, unlike LabTalk's 1-based indexing.

## Workbooks and Worksheets (`WBook` / `WSheet`)

```python
# Create or find a workbook
wb = op.new_book('w', lname='MeasurementData')   # 'w' = workbook
wb = op.find_book('w', 'Book1')

# Access sheets (0-based index or sheet name)
wks = wb[0]
wks_by_name = wb['Sheet1']

# Populate columns from Python lists or pandas DataFrames
wks.from_list(0, [1.0, 2.0, 3.0], lname='Time', units='s', axis='X')
wks.from_list(1, [10.2, 20.5, 30.1], lname='Voltage', units='mV', comments='Ch1', axis='Y')

# Read columns back to Python
x_vals = wks.to_list(0)

# pandas DataFrame round-trip
# wks.from_df(df)
# df_out = wks.to_df()

# Dimensions and column formulas
n_rows = wks.rows
n_cols = wks.cols
wks.set_formula(2, 'A * B')
```

### Label Rows (`L`, `U`, `C`)
```python
wks.set_labels(['Time', 'Voltage', 'Power'], type='L')   # Long Name
wks.set_labels(['s', 'mV', 'uW'], type='U')              # Units
wks.set_labels(['Input', 'Raw', 'Computed'], type='C')   # Comments
long_names = wks.get_labels(type='L')
```

## Graphs (`GPage` / `GLayer`)

```python
# Create or find a graph page
gp = op.new_graph(template='scatter', lname='IV_Curve')
gp = op.find_graph('Graph1')

# Access layer (0-based)
gl = gp[0]

# Add plot from worksheet (coly=1, colx=0)
plot = gl.add_plot(wks, coly=1, colx=0, type='linesymb')
gl.rescale()

# Axes and scale
gl.set_xlim(0, 5, 1)
gl.set_ylim(0, 50, 10)
gl.xscale = 'linear'    # or 'log10'
gl.yscale = 'log10'

# Export figure
gp.save_fig('C:/output/iv_curve.png', type='png', width=1600, dpi=300)
```

## Notes Windows (`Notes`)

```python
note = op.new_notes(lname='ExperimentLog')
note = op.find_notes('Notes1')
note.syntax = 2   # 0 = Plain Text, 1 = HTML, 2 = Markdown
note.text = "# Run Summary\n- Sample: Si wafer\n- Temp: 300 K"
```

## Project Explorer (`op.pe`)

```python
op.pe.mkdir('Analysis', chk=True)   # Create folder if missing
op.pe.cd('/Analysis')               # Change current PE folder
current = op.pe.pwd()               # Get current PE folder path
items = op.pe.dir()                 # List items in current folder
```

## LabTalk Bridge (`lt_exec`, `lt_float`, `get_lt_str`)

When a feature is only exposed in LabTalk or X-Functions, bridge directly from `originpro`:

```python
# Execute LabTalk commands
op.lt_exec('double avg = mean([Book1]Sheet1!Col(B));')

# Read numeric LabTalk variables
avg_val = op.lt_float('avg')
n_val = op.lt_int('page.nlayers')

# Read LabTalk string variables or system registers (%X, %G, %H)
proj_dir = op.get_lt_str('%X')
proj_name = op.get_lt_str('%G')
str_var = op.lt_str('my_str$')

# Set LabTalk variables from Python
op.set_lt_var('threshold', 0.05)
op.set_lt_str('label$', 'Baseline')
```

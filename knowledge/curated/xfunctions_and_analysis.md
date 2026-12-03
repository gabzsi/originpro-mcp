# X-Functions and Analysis (OriginPro 2025)

X-Functions are OriginPro's modular, typed commands for data import, export, signal processing, statistics, and curve fitting.

## X-Function Syntax

```labtalk
xfname arg1:=value1 arg2:=value2;
```
- **Headless execution**: Omit `-d` to run without opening a GUI dialog.
- **Interactive dialog**: Append `-d` (`xfname -d`) to open the X-Function dialog.
- **Help**: Run `xfname -h` in the Command Window to inspect all parameters.
- **From Python**: Execute via `op.lt_exec('xfname arg1:=val1;')` or the `run_xfunction` MCP tool.

## Data Import (`impASC`)

Import CSV, TSV, or ASCII text files into worksheets:

```labtalk
// ImpMode: 0=Replace active sheet, 3=New workbook, 4=New sheet
impASC fname:="C:/data/spectrum.csv" options.ImpMode:=3;

// Specify delimiter and header lines if needed
impASC fname:="C:/data/raw.txt" options.ImpMode:=4 options.Headers.SubheaderLines:=2;
```
- In Python, `wks.from_file('C:/data/spectrum.csv')` is also available for standard delimited files.

## Graph Export (`expGraph`)

Export one or more graphs with fine-grained resolution, margin, and format control:

```labtalk
expGraph type:=png filename:="figure1" path:="C:/exports" tr1.unit:=2 tr1.width:=1600 tr2.dpi:=300 overwrite:=replace;
```
- `type`: `png`, `pdf`, `svg`, `eps`, `tif`, `jpg`.
- `tr1.unit:=2`: Pixels (`0`=inch, `1`=cm, `2`=pixel, `3`=mm).
- `overwrite:=replace`: Overwrite existing file without prompting.

## Linear Regression (`fitlr`)

Perform ordinary linear regression on an XY range:

```labtalk
fitlr iy:=[Book1]Sheet1!(1,2) oy:=[Book1]Sheet1!(1,3);
type "Slope=$(fitlr.slope), Intercept=$(fitlr.intercept), AdjR2=$(fitlr.adjr2)";
```
- `iy`: Input XY range.
- `oy`: Output XY range for the fitted line.
- Results are stored in the `fitlr` tree (`fitlr.slope`, `fitlr.intercept`, `fitlr.adjr2`, `fitlr.chisqr`).

## Nonlinear Curve Fitting (`nlbegin` / `nlfit` / `nlend`)

OriginPro's Levenberg-Marquardt nonlinear fitter uses a three-step LabTalk workflow:

```labtalk
// 1. Initialize fitter with input XY range and fitting function (e.g., Gauss, ExpDec1, Lorentz)
nlbegin iy:=[Book1]Sheet1!(1,2) func:=Gauss nltree:=tt;

// 2. Optional: set initial guesses and fix parameters (f_<param> = 1 fixes it)
tt.y0 = 0;
tt.f_y0 = 1;
tt.xc = 520;

// 3. Run fit iterations
nlfit;
type "Center=$(tt.xc), Width=$(tt.w), AdjR2=$(tt.adjr2)";

// 4. Finalize: nlend <create_report> <create_fit_curve>
nlend 1 1;
```
- Common built-in functions: `Gauss`, `Lorentz`, `ExpDec1`, `ExpDec2`, `Boltzmann`, `Hill`, `Sine`.
- Always call `nlend` to release the fitter session cleanly.

## Smoothing (`smooth`)

Smooth noisy 1D signals:

```labtalk
// Savitzky-Golay smoothing with 11-point window and 2nd-order polynomial
smooth iy:=[Book1]Sheet1!(1,2) method:=sg npts:=11 polyorder:=2 oy:=[Book1]Sheet1!(1,3);
```
- `method`: `aav` (Adjacent-Averaging), `sg` (Savitzky-Golay), `pf` (Percentile Filter), `fft` (FFT Filter), `lowess`, `loess`.

## Fast Fourier Transform (`fft1`)

Compute 1D FFT of a signal column:

```labtalk
fft1 ix:=[Book1]Sheet1!Col(B) window:=hanning amp:=1 power:=1 rd:=<new>;
```
- `window`: `rect`, `hanning`, `hamming`, `blackman`, `welch`, `bartlett`.
- `rd:=<new>`: Outputs frequency, amplitude, and power columns to a new sheet/book.

## Descriptive Statistics (`stats`)

Compute quick summary statistics on a column or range:

```labtalk
stats ix:=[Book1]Sheet1!Col(B);
type "N=$(stats.n), Mean=$(stats.mean), SD=$(stats.sd), Min=$(stats.min), Max=$(stats.max)";
```
- Populates `stats.n`, `stats.mean`, `stats.sd`, `stats.se`, `stats.min`, `stats.max`, `stats.median`, `stats.sum`.
- Use `descstats` when you need a formatted multi-column statistics report sheet.

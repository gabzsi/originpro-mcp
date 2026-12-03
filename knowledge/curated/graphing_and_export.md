# Graphing and Export (OriginPro 2025)

OriginPro separates graph containers (`GPage`) from coordinate layers (`GLayer`) and individual data plots.

## Creating and Finding Graphs

```python
import originpro as op

# Create a new graph from a built-in template
gp = op.new_graph(template='scatter', lname='AbsorptionSpectrum')

# Or locate an existing graph by short or long name
gp = op.find_graph('Graph1')

# Access the primary layer (0-based)
gl = gp[0]
```
Common templates: `'scatter'`, `'line'`, `'linesymb'`, `'column'`, `'bar'`, `'area'`, `'doubley'`, `'stack'`, `'contour'`.

## Adding and Styling Plots (`add_plot`)

```python
# Plot coly (index 1) vs colx (index 0) from a WSheet
p1 = gl.add_plot(wks, coly=1, colx=0, type='linesymb')

# Add error bars using colyerr
p2 = gl.add_plot(wks, coly=2, colx=0, colyerr=3, type='scatter')

# Style plot properties
p1.color = '#1f77b4'
p1.linewidth = 2.0
p1.symbol_kind = 2      # Circle
p1.symbol_size = 7

# Auto-fit axes to plotted data
gl.rescale()
```
Common `type` values: `'line'` (`'l'`), `'scatter'` (`'s'`), `'linesymb'` (`'y'`), `'column'` (`'c'`), `'bar'` (`'b'`), `'area'` (`'a'`).

### Grouping Plots
To cycle colors/symbols automatically across multiple curves in a layer:
```python
gl.group(True, 0, -1)   # Group all plots in layer 0
```

## Axes, Limits, and Scales

```python
# Set explicit axis limits and major tick increment
gl.set_xlim(begin=400, end=800, step=100)
gl.set_ylim(begin=0, end=1.2, step=0.2)

# Change axis scale type ('linear', 'log10', 'ln', 'prob', 'logit', 'reciprocal')
gl.xscale = 'linear'
gl.yscale = 'log10'

# Set axis titles
gl.axis('x').title = 'Wavelength (nm)'
gl.axis('y').title = 'Absorbance (a.u.)'

# Reconstruct the legend via LabTalk if plots were added/renamed
gl.lt_exec('legend -r;')
```

## Exporting Figures (`save_fig` and DPI/Width)

```python
# Raster export (PNG, TIFF, JPG): control pixel width and DPI
gp.save_fig('C:/exports/spectrum.png', type='png', width=1800, dpi=300)

# Vector export (PDF, SVG, EPS): crisp scalable graphics
gp.save_fig('C:/exports/spectrum.pdf', type='pdf')
gp.save_fig('C:/exports/spectrum.svg', type='svg')
```

### DPI and Width Guidelines
- **Raster (`png`, `tif`, `jpg`)**: Set `dpi=300` (or `600` for line art) and `width` in pixels (e.g., `1600`–`2400` px for publication figures).
- **Vector (`pdf`, `svg`, `eps`)**: Vector paths scale losslessly; `dpi` only affects embedded raster elements (such as 3D surfaces or bitmap backgrounds).
- **Batch / Advanced Export**: Use the `expGraph` X-Function when you need tight margin clipping (`tr1.margin:=tight`) or batch export across folders.

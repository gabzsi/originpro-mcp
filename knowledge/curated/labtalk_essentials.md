# LabTalk Essentials (OriginPro 2025)

LabTalk is OriginPro's built-in scripting language for automating worksheets, graphs, analysis, and project navigation.

## Variables and Data Types

LabTalk variable names are **case-insensitive** (`MyVar` and `myvar` refer to the same variable).

### Numeric Variables
```labtalk
double x = 3.14159;
int count = 10;
const PI_VAL = 3.14159265;
```
- Untyped assignment (`x = 5;`) creates a session-level `double` variable.
- `double` and `int` declarations can be scoped to a block or script.

### String Variables and Registers
```labtalk
string s$ = "Sample A";
string path$ = "%X";        // %X = current project folder path
%A = "Legacy register";     // %A..%Z are built-in string registers
```
- User string variables end with `$` (e.g., `s$`).
- Built-in string registers `%A`–`%Z` do not use `$`.

### Substitution in Commands
- `$(var)`: Evaluates a numeric variable or expression to text:
  ```labtalk
  int n = 5;
  type "Count is $(n), doubled is $(n * 2)";
  ```
- `%(str$)` or `%A`: Substitutes a string variable or register:
  ```labtalk
  string bname$ = "Book1";
  win -a %(bname$);
  ```

## System String Registers

| Register | Meaning |
| :--- | :--- |
| `%X` | Current project directory path (with trailing backslash) |
| `%G` | Current project filename (without `.opju` extension) |
| `%H` | Active window short name (e.g., `Book1`, `Graph1`) |
| `%C` | Active dataset or column name |
| `%Y` | Origin user files folder path |

## Iterating Objects with `doc -e`

Use `doc -e` to loop over windows, layers, or datasets in the active project or window:

```labtalk
// Iterate over all Workbooks in the project
doc -e W {
    type "Workbook: %H";
}

// Iterate over all Graph windows
doc -e G {
    type "Graph: %H";
}

// Iterate over all Pages (Workbooks, Graphs, Matrices, Notes)
doc -e P {
    type "Page: %H";
}

// Iterate over all Layers in the active Graph
doc -e L {
    rescale;
}

// Iterate over all Datasets in the active layer/sheet
doc -e D {
    type "Dataset: %C";
}
```

## Range Notation and Column Operations

OriginPro ranges identify books, sheets, columns, and row slices:

```labtalk
// Full range syntax: [BookName]SheetName!Col(NameOrIndex)[rowStart:rowEnd]
range rX = [Book1]Sheet1!Col(A);
range rY = [Book1]1!2[1:100];         // 1st sheet, 2nd column, rows 1..100
range rSub = [Book1]Sheet1!(1,2);     // XY range: col 1 as X, col 2 as Y

// Vectorized column math
col(C) = col(A) * 2 + col(B);
wcol(4) = sin(wcol(1));               // wcol(n) accesses column by 1-based index
```

## Common Pitfalls

1. **1-based vs 0-based indexing**: LabTalk is **1-based** (`col(1)`, `sheet1`, `page.active = 1`), whereas the `originpro` Python API is **0-based** (`wb[0]`, `wks.to_list(0)`).
2. **Semicolons**: Always terminate statements with `;` in multi-line scripts and `{ ... }` blocks.
3. **String comparison**: Use `==` or `Compare()` for comparisons (`if (s$ == "ok")`), never `=` (which is assignment).
4. **Short name vs Long name**: `%H` and `page.name$` give the short name (unique identifier), while `page.longname$` gives the display title.
5. **Path separators**: Prefer forward slashes `/` or escaped backslashes `\\` in string literals to avoid escape-sequence issues.
6. **Case insensitivity**: Avoid naming two variables `Data` and `data`—LabTalk treats them as identical.

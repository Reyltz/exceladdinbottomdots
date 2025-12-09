# Excel Add-in: Bottom Dots

A simple Excel add-in that applies a dotted bottom border to all selected cells.

## Features

- Applies a dotted underline (bottom border) to all selected cells
- Works with any selection (single cell, multiple cells, or ranges)
- Applies the border to all cells in the selection, not just the bottom row

## Installation

### Method 1: Create Add-in from VBA Module

1. **Open Excel** and press `Alt + F11` to open the Visual Basic Editor (VBE)

2. **Create a new workbook**:
   - File → New → Blank Workbook

3. **Import the VBA module**:
   - In VBE: File → Import File
   - Select `BottomDots.bas`
   - The module will appear in your workbook

4. **Add a button/menu item** (Optional but recommended):
   - In VBE, go to: Insert → Module (if not already there)
   - You can also add it to the Quick Access Toolbar or create a custom ribbon button

5. **Save as Add-in**:
   - File → Save As
   - Choose "Excel Add-in (*.xlam)" as the file type
   - Save it as `BottomDots.xlam` in the default add-ins folder or your preferred location

6. **Install the Add-in**:
   - File → Options → Add-ins
   - At the bottom, select "Excel Add-ins" from the dropdown and click "Go..."
   - Click "Browse..." and select your `BottomDots.xlam` file
   - Check the box next to "BottomDots" to enable it
   - Click "OK"

### Method 2: Quick Access Toolbar (After Installation)

1. File → Options → Quick Access Toolbar
2. Choose "Macros" from the dropdown
3. Select "ApplyBottomDots" and click "Add >>"
4. Click "OK"

## Usage

1. **Select the cells** you want to apply the dotted bottom border to
2. **Run the macro**:
   - Press `Alt + F8`, select "ApplyBottomDots", and click "Run"
   - Or use the Quick Access Toolbar button if you added it
   - Or assign it to a keyboard shortcut

## Keyboard Shortcut (Optional)

To assign a keyboard shortcut:

1. File → Options → Customize Ribbon
2. Click "Keyboard Shortcuts: Customize..." at the bottom
3. Select "Macros" from Categories
4. Select "ApplyBottomDots" from Commands
5. Press your desired key combination (e.g., Ctrl+Shift+D)
6. Click "Assign" then "Close"

## Technical Details

- The add-in uses VBA to apply `xlDot` line style to the bottom border
- Border weight is set to `xlThin`
- Works with any valid Excel range selection

## Troubleshooting

- **Macro not appearing**: Make sure macros are enabled (File → Options → Trust Center → Trust Center Settings → Macro Settings)
- **Add-in not loading**: Check that the file path is correct and the add-in is enabled in File → Options → Add-ins


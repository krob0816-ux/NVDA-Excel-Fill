# Excel Cell Fill Colour — NVDA add-on, version 1.0.1

Sets the fill (background) colour of the selected cells in Microsoft Excel, or clears the fill back to white.

## Keystrokes

- NVDA+Alt+R — red fill
- NVDA+Alt+G — green fill
- NVDA+Alt+A — amber fill (RGB 255, 192, 0)
- NVDA+Alt+W — clear the fill, back to white (no fill)

Each one also works with Caps Lock as the NVDA key. NVDA speaks the colour name when the fill is set, for example "Red fill", and says "White" when the fill is cleared. The keystrokes work on the whole selection, not just one cell.

## Install

1. Download `excelFill-1.0.1.nvda-addon`.
2. Press NVDA+N, go to Tools, then Add-on Store.
3. Find Install from external source, select the file and press Enter.
4. Choose Yes when NVDA warns that add-ons can contain code, then restart NVDA when offered.

## Notes

- The keystrokes only do anything in Excel. Anywhere else NVDA says "Not in Excel".
- This version has not yet been tested in a live copy of NVDA. Test it first on a copy of the worksheet, not the original.
- Version 1.0.0 had NVDA+Alt+B for a black fill. That was changed in 1.0.1: the cells need to go back to white, so the key is now NVDA+Alt+W and it clears the fill instead of setting it black.

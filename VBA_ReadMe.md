# VBA System README

## Overview
This workbook includes automated VBA scripts that allow:
- Adding expenses and income
- Deleting entries via double-click
- Auto-sorting tables
- Auto rebuilding UI buttons

## How To Use

### Add Expense / Add Income
Click the **+ Add Item +** button at the top of the sheet.
The macro will prompt for Vendor/Source, Date, Amount, and Description.

### Delete Expense / Delete Income
Double-click the blue link in the **Delete** column:
- `Delete Expense`
- `Delete Income`

A confirmation box will appear.
After deleting, the table auto-sorts.

### Maintenance Commands

If your UI changes or if delete stops working:

1. Press **ALT + F8**
2. Run:
   - **RepairDeleteLinks**
   - **BuildAddButtons**

These will restore:
- Delete text links
- Button placement
- hyperlink formatting

## Requirements
- Excel with macros enabled
- Workbook saved as `.xlsm`


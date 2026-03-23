# 📊 Excel Navigator (Row + Column Highlight)

A small VBA utility I use while working with large Excel sheets.
It highlights the selected row and column so it’s easier to track where you are — especially useful in dense data.

---

## ✨ What it does

* Highlights the active row
* Highlights the active column
* Works across all sheets in the workbook
* Updates instantly when you move (mouse or arrow keys)

---

## 🎯 Why I made this

While working on large datasets (reports, TDD sheets, etc.), it’s easy to lose track of the active cell.
This just adds a simple visual guide so you can stay focused.

---

## ⚙️ Setup

### 1. Open VBA Editor

Press:

```
ALT + F11
```

---

### 2. Add the code

* In the left panel → open **ThisWorkbook**
* Paste the following:

```vba
Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)

    Application.ScreenUpdating = False

    ' Clear previous highlight
    Sh.Cells.FormatConditions.Delete

    Dim selectedRow As Long
    Dim selectedCol As Long

    selectedRow = Target.Row
    selectedCol = Target.Column

    With Sh.Cells
        
        ' Highlight row
        .FormatConditions.Add Type:=xlExpression, _
        Formula1:="=ROW()=" & selectedRow
        .FormatConditions(.FormatConditions.Count).Interior.Color = RGB(220, 230, 241)
        
        ' Highlight column
        .FormatConditions.Add Type:=xlExpression, _
        Formula1:="=COLUMN()=" & selectedCol
        .FormatConditions(.FormatConditions.Count).Interior.Color = RGB(220, 230, 241)

    End With

    Application.ScreenUpdating = True

End Sub
```

---

### 3. Save the file

Save as:

```
Excel Macro-Enabled Workbook (.xlsm)
```

---

### 4. Enable macros

When reopening the file, click **Enable Content**

---

## 🌍 Make it default (optional)

If you want this in every new Excel file:

1. Save your file as:

```
Book.xltm
```

2. Place it in:

```
C:\Users\YourName\AppData\Roaming\Microsoft\Excel\XLSTART
```

Now every new workbook will already have this behavior.

---

## ⚡ Notes

* This clears existing conditional formatting on selection change
* Works on click/selection (Excel doesn’t support true hover events)
* On very large sheets, you may want to limit it to `UsedRange` for better performance

---

## 📁 Files

```
README.md
navigator.xlsm (example file)
```

---

## 🚀 Possible improvements

* Keep existing conditional formatting intact
* Highlight only inside a specific table
* Add stronger focus on the active cell
* Optimize for very large datasets

---

## 👨‍💻

Built for day-to-day Excel work where readability matters more than anything fancy.

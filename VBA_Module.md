# VBA Module Documentation

This file documents all VBA macros used in the Business Expense & Income Tracker.

## Module1 (Main Logic)

Paste your full Module1 VBA content here.

## Sheet Events

### Expenses Sheet
```
Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    Dim lo As ListObject: Set lo = Me.ListObjects("Table4")
    If Not Intersect(Target, lo.ListColumns("Delete").DataBodyRange) Is Nothing Then
        If Trim(Target.Value) = "Delete Expense" Then
            Cancel = True
            DeleteRowFromTable Me, "Table4", Target.Row
        End If
    End If
End Sub
```

### Income Sheet
```
Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    Dim lo As ListObject: Set lo = Me.ListObjects("Table44")
    If Not Intersect(Target, lo.ListColumns("Delete").DataBodyRange) Is Nothing Then
        If Trim(Target.Value) = "Delete Income" Then
            Cancel = True
            DeleteRowFromTable Me, "Table44", Target.Row
        End If
    End If
End Sub
```

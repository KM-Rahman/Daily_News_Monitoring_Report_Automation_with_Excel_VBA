Attribute VB_Name = "MobileHandset_DummyData"

Sub Mobile_Handset_Report()

    Dim lastRow As Long
    Dim lastCell As Range

    'Find the last used row anywhere in columns A:Z.
    Set lastCell = ActiveSheet.Range("A:Z").Find( _
        What:="*", _
        After:=ActiveSheet.Range("A1"), _
        LookIn:=xlFormulas, _
        LookAt:=xlPart, _
        SearchOrder:=xlByRows, _
        SearchDirection:=xlPrevious, _
        MatchCase:=False)

    If lastCell Is Nothing Then
        MsgBox "No data found in columns A:Z.", vbExclamation
        Exit Sub
    End If

    If lastCell.Row < 2 Then
        MsgBox "No data rows found below the header row.", vbExclamation
        Exit Sub
    End If

    lastRow = lastCell.Row

    Application.CutCopyMode = False

    ActiveSheet.ListObjects.Add(xlSrcRange, Range("$A$1:$Z$" & lastRow), , xlYes).Name = _
        "Table15"

    Range("Table15[#All]").Select
    ActiveSheet.ListObjects("Table15").TableStyle = ""

    Selection.Borders(xlDiagonalDown).LineStyle = xlNone
    Selection.Borders(xlDiagonalUp).LineStyle = xlNone

    With Selection.Borders(xlEdgeLeft)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With

    With Selection.Borders(xlEdgeTop)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With

    With Selection.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With

    With Selection.Borders(xlEdgeRight)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With

    With Selection.Borders(xlInsideVertical)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With

    With Selection.Borders(xlInsideHorizontal)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With

    Range("Table15[[#All],[Media Tier]:[Pub Freq]]").Select

    Selection.ListObject.ListColumns(4).Delete
    Selection.ListObject.ListColumns(4).Delete
    Selection.ListObject.ListColumns(4).Delete
    Selection.ListObject.ListColumns(4).Delete

    Range("Table15[[#Headers],[Genre]]").Select
    Range(Selection, Selection.End(xlToRight)).Select
    Range("Table15[[#All],[Genre]:[Keyword]]").Select

    Selection.ListObject.ListColumns(9).Delete
    Selection.ListObject.ListColumns(9).Delete
    Selection.ListObject.ListColumns(9).Delete
    Selection.ListObject.ListColumns(9).Delete
    Selection.ListObject.ListColumns(9).Delete
    Selection.ListObject.ListColumns(9).Delete
    Selection.ListObject.ListColumns(9).Delete
    Selection.ListObject.ListColumns(9).Delete
    Selection.ListObject.ListColumns(9).Delete
    Selection.ListObject.ListColumns(9).Delete
    Selection.ListObject.ListColumns(9).Delete
    Selection.ListObject.ListColumns(9).Delete
    Selection.ListObject.ListColumns(9).Delete
    Selection.ListObject.ListColumns(9).Delete

    Selection.End(xlToLeft).Select
    Selection.End(xlToLeft).Select
    Selection.End(xlToRight).Select

    ActiveCell.FormulaR1C1 = "Link"

    Range("Table15[Link]").Select
    Selection.ClearContents

    Selection.Formula2R1C1 = "=PERSONAL.XLSB!GetURL([@[News Title & Link]])"
    Selection.Copy

    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False

    Range("Table15[[#Headers],[Link]]").Select
    Application.CutCopyMode = False

    ActiveWorkbook.Worksheets("Sheet1").ListObjects("Table15").Sort.SortFields.Clear

    ActiveWorkbook.Worksheets("Sheet1").ListObjects("Table15").Sort.SortFields.Add2 _
        Key:=Range("Table15[Company/Org]"), SortOn:=xlSortOnValues, Order:= _
        xlAscending, DataOption:=xlSortNormal

    ActiveWorkbook.Worksheets("Sheet1").ListObjects("Table15").Sort.SortFields.Add2 _
        Key:=Range("Table15[Media Type]"), SortOn:=xlSortOnValues, Order:= _
        xlAscending, DataOption:=xlSortNormal

    With ActiveWorkbook.Worksheets("Sheet1").ListObjects("Table15").Sort
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .SortMethod = xlPinYin
        .Apply
    End With

    Range("Table15[[#All],[Pub Lang]]").Select
    Selection.ListObject.ListColumns.Add Position:=4

    Range("D2").Select
    ActiveCell.FormulaR1C1 = _
        "=IF(OR([@[Media Type]]=""National"",[@[Media Type]]=""Local""),""Print"",[@[Media Type]])"

    Range("Table15[Column1]").Select
    Selection.Copy

    Range("C2").Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False

    Range("D2").Select
    Selection.End(xlUp).Select

    Range("Table15[[#All],[Column1]]").Select
    Application.CutCopyMode = False
    Selection.ListObject.ListColumns(4).Delete

    Range("Table15[[#All],[News Title & Link]]").Select
    Selection.ListObject.ListColumns.Add Position:=6

    Range("F2").Select
    ActiveCell.FormulaR1C1 = _
        "=IF(OR([@[Company/Org]]=""Mobile Handset Industry"",ISERROR(LEFT([@[Company/Org]],FIND("" "",[@[Company/Org]])-1))),[@[Company/Org]],LEFT([@[Company/Org]],FIND("" "",[@[Company/Org]])-1))"

    Range("Table15[Column1]").Select
    Selection.Copy

    Range("E2").Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False

    Range("F2").Select
    Application.CutCopyMode = False

    Range("Table15[Column1]").Select
    Selection.ClearContents
    Selection.FormulaR1C1 = "=IF([@[Company/Org]]=""Zentra"",0,1)"

    Range("Table15[[#All],[News Title & Link]]").Select
    Selection.ListObject.ListColumns.Add Position:=7

    Range("G2").Select
    ActiveCell.FormulaR1C1 = "1"

    Range("G3").Select
    ActiveCell.FormulaR1C1 = "2"

    Range("G2:G3").Select
    Selection.AutoFill Destination:=Range("Table15[Column2]")

    Range("Table15[Column2]").Select
    Range("Table15[[#Headers],[Column1]]").Select

    ActiveWorkbook.Worksheets("Sheet1").ListObjects("Table15").Sort.SortFields.Clear

    ActiveWorkbook.Worksheets("Sheet1").ListObjects("Table15").Sort.SortFields.Add2 _
        Key:=Range("Table15[Column1]"), SortOn:=xlSortOnValues, Order:= _
        xlAscending, DataOption:=xlSortNormal

    ActiveWorkbook.Worksheets("Sheet1").ListObjects("Table15").Sort.SortFields.Add2 _
        Key:=Range("Table15[Column2]"), SortOn:=xlSortOnValues, Order:= _
        xlAscending, DataOption:=xlSortNormal

    With ActiveWorkbook.Worksheets("Sheet1").ListObjects("Table15").Sort
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .SortMethod = xlPinYin
        .Apply
    End With

    Range("Table15[[#All],[Column1]:[Column2]]").Select

    Selection.ListObject.ListColumns(6).Delete
    Selection.ListObject.ListColumns(6).Delete

    Range("Table15[[#Headers],[Company/Org]]").Select
    Selection.FormulaR1C1 = "Company"

    Range("Table15[[#All],[Company]]").Select
    Selection.Cut
    Selection.End(xlToLeft).Select
    Selection.Insert Shift:=xlToRight

    Range("Table15[[#All],[News Date]]").Select
    Selection.ListObject.ListColumns.Add Position:=2

    Range("Table15[[#Headers],[Column1]]").Select
    ActiveCell.FormulaR1C1 = "Phone Model"

    Range("Table15[[#Headers],[Pub Lang]]").Select
    ActiveCell.FormulaR1C1 = "Category (Bangla/English)"

    Range("Table15[[#All],[Category (Bangla/English)]]").Select
    Selection.Cut

    Range("Table15[[#Headers],[News Date]]").Select
    Selection.Insert Shift:=xlToRight

    Range("Table15[[#All],[News Date]]").Select
    Selection.ListObject.ListColumns.Add Position:=4

    Range("Table15[[#Headers],[Column1]]").Select
    ActiveCell.FormulaR1C1 = "Global/Local"

    Range("Table15[News Date]").Select
    Selection.ListObject.ListColumns.Add Position:=5

    Range("Table15[[#Headers],[Column1]]").Select
    ActiveCell.FormulaR1C1 = "Coverage Week"

    Range("E2").Select
    ActiveCell.FormulaR1C1 = _
        "=IF(DAY([@[News Date]])<=7,""01-07 ""&TEXT([@[News Date]],""mmm"")," & Chr(10) & _
        " IF(DAY([@[News Date]])<=14,""08-14 ""&TEXT([@[News Date]],""mmm"")," & Chr(10) & _
        " IF(DAY([@[News Date]])<=21,""15-21 ""&TEXT([@[News Date]],""mmm"")," & Chr(10) & _
        " ""22-""&DAY(EOMONTH([@[News Date]],0))&"" ""&TEXT([@[News Date]],""mmm""))))"

    Range("E2").Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.Copy

    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False

    Selection.End(xlUp).Select

    Range("Table15[[#Headers],[News Date]]").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "Date"

    Range("Table15[[#Headers],[Media Type]]").Select
    Selection.FormulaR1C1 = "Print/Online"

    Range("Table15[[#All],[Print/Online]]").Select
    Selection.Cut

    Range("Table15[[#Headers],[Media Name]]").Select
    Selection.Insert Shift:=xlToRight

    Range("Table15[[#All],[Media Name]]").Select
    Selection.ListObject.ListColumns.Add Position:=8

    Selection.End(xlUp).Select
    ActiveCell.FormulaR1C1 = "News Quantity"

    Range("H2").Select
    ActiveCell.FormulaR1C1 = _
        "=IF(COUNTIFS(R2C1:RC[-7],RC[-7],R2C7:RC[-1],RC[-1])=1, COUNTIFS(C1,RC[-7],C7,RC[-1]), """")"

    Range("H2").Select
    Selection.Copy

    Range("G2").Select
    Selection.End(xlDown).Select

    Range("H" & lastRow).Select
    Range("Table15[News Quantity]").Select
    Range("H" & lastRow).Activate

    ActiveSheet.Paste
    Application.CutCopyMode = False

    Selection.End(xlUp).Select
    Selection.End(xlUp).Select
    Selection.End(xlUp).Select

    Range("G2").Select
    Selection.End(xlDown).Select

    Range("H" & lastRow).Select
    Selection.End(xlUp).Select
    Selection.End(xlUp).Select

    Range("Table15[[#All],[News Title & Link]:[Title Translation]]").Select

    Selection.ListObject.ListColumns.Add Position:=10
    Selection.ListObject.ListColumns.Add Position:=11

    Selection.End(xlUp).Select
    ActiveCell.FormulaR1C1 = "Tier"

    Range("Table15[[#Headers],[Column2]]").Select
    ActiveCell.FormulaR1C1 = "Key Topic"

    Range("Table15[[#Headers],[Title Translation]]").Select
    Selection.FormulaR1C1 = "News Title"

    Range("Table15[[#All],[News Title & Link]]").Select
    Selection.ListObject.ListColumns(12).Delete

    Selection.End(xlUp).Select

    Range("H2").Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.Copy

    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False

    Selection.End(xlUp).Select
    Selection.End(xlToRight).Select
    Selection.End(xlToLeft).Select
    Selection.End(xlUp).Select

    Range(Selection, Selection.End(xlToRight)).Select
    Application.CutCopyMode = False

    With Selection.Interior
        .Pattern = xlSolid
        .PatternColor = 0
        .Color = 16764057
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With

    With Selection.Font
        .Name = "Cambria"
        .Size = 11
        .Strikethrough = False
        .Superscript = False
        .Subscript = False
        .OutlineFont = False
        .Shadow = False
        .Underline = xlUnderlineStyleNone
        .Color = -16777216
        .TintAndShade = 0
        .ThemeFont = xlThemeFontNone
    End With

    With Selection
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlBottom
        .WrapText = False
        .Orientation = 0
        .AddIndent = False
        .IndentLevel = 0
        .ShrinkToFit = False
        .ReadingOrder = xlContext
        .MergeCells = False
    End With

    Range("E2:F2").Select
    Range(Selection, Selection.End(xlDown)).Select

    With Selection
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlBottom
        .WrapText = False
        .Orientation = 0
        .AddIndent = False
        .IndentLevel = 0
        .ShrinkToFit = False
        .ReadingOrder = xlContext
        .MergeCells = False
    End With

    Columns("H:H").Select

    Selection.FormatConditions.Add Type:=xlExpression, Formula1:= _
        "=SUM(H:H)<>COUNTA(G:G)-1"

    Selection.FormatConditions(Selection.FormatConditions.Count).SetFirstPriority

    With Selection.FormatConditions(1).Font
        .ColorIndex = xlAutomatic
        .TintAndShade = 0
    End With

    With Selection.FormatConditions(1).Interior
        .PatternColorIndex = xlAutomatic
        .Color = 255
        .TintAndShade = 0
    End With

    Selection.FormatConditions(1).StopIfTrue = False

    Range("Table15[#All]").Select
    Range("Table15[[#Headers],[Print/Online]]").Activate

    Selection.Columns.AutoFit

End Sub





Attribute VB_Name = "StyleSweep"
'===============================================================================
' StyleSweep -- clean up messy Word formatting by reapplying the Normal style
'
' Project page : https://github.com/markbeachill/stylesweep
' License      : Public domain (Unlicense)
' Origin       : Based on "reapply-normal" by Mark Beachill (public domain)
'
' WHAT THE TWO PUBLIC MACROS DO
' -----------------------------
' 1) CleanText
'      Reapplies the Normal style to every Normal-styled (or unstyled)
'      paragraph in the active document, while preserving:
'        - numbered lists
'        - bullet points
'        - bold and italic, even on part of a word
'      Word's own "reapply style" behaviour is unreliable -- it has odd ideas
'      about when to keep or drop bold/italic. This macro fixes that.
'
' 2) CleanTextAndTables
'      Everything CleanText does, PLUS:
'        - creates a reusable table style ("StyleSweep Table")
'        - creates a reusable table-text paragraph style ("StyleSweep Table Text")
'        - applies the table style to every table in the document
'        - applies the table-text style to all text inside tables
'
' Typical uses:
'   - fixing Markdown text pasted into Word via HTML (Dillinger, PanWriter...)
'   - tidying AI chatbot output (ChatGPT, Claude...) pasted into Word
'   - repairing documents that don't use styles consistently
'
' NOTES
'   - Each macro is a single undo step ("StyleSweep" in the Undo dropdown).
'   - Large documents take a while: the macro checks formatting word by word.
'   - Backwards compatibility: ReapplyNormal and ApplyFormatting still work
'     as aliases for CleanText and CleanTextAndTables.
'===============================================================================
Option Explicit

' Names of the styles created by CleanTextAndTables.
Private Const TABLE_STYLE_NAME As String = "StyleSweep Table"
Private Const TABLE_TEXT_STYLE_NAME As String = "StyleSweep Table Text"

' Table appearance defaults.
Private Const TABLE_FONT_SIZE As Single = 8
Private Const TABLE_LINE_SPACING As Single = 12     ' points, exact
Private Const TABLE_WIDTH_PERCENT As Single = 95

'-------------------------------------------------------------------------------
' PUBLIC MACROS
'-------------------------------------------------------------------------------

' Reapply the Normal style to body text, preserving lists, bullets,
' and bold/italic.
Public Sub CleanText()
    RunSweep False
End Sub

' Everything CleanText does, plus create table styles and apply them
' to every table in the document.
Public Sub CleanTextAndTables()
    RunSweep True
End Sub

'-------------------------------------------------------------------------------
' BACKWARDS-COMPATIBLE ALIASES (original macro names)
'-------------------------------------------------------------------------------

Public Sub ReapplyNormal()
    CleanText
End Sub

Public Sub ApplyFormatting()
    CleanTextAndTables
End Sub

'-------------------------------------------------------------------------------
' PRIVATE HELPERS
'-------------------------------------------------------------------------------

' Shared body of the two public macros. If a step fails part-way, the lists,
' bold and italic already recorded are still put back before the error is shown.
Private Sub RunSweep(ByVal includeTables As Boolean)
    Dim objUndo As UndoRecord
    Dim savedRuns As String
    Dim savedLists As String
    Dim listTemplates As Variant
    Dim errorText As String

    Set objUndo = Application.UndoRecord
    objUndo.StartCustomRecord "StyleSweep"
    Application.ScreenUpdating = False

    On Error GoTo Failed
    savedRuns = SaveInlineFormatting()
    savedLists = SaveLists(listTemplates)
    ReapplyNormalStyle
    If includeTables Then FormatTables TABLE_STYLE_NAME, TABLE_TEXT_STYLE_NAME

Finish:
    On Error GoTo RestoreFailed
    RestoreLists savedLists, listTemplates
    RestoreInlineFormatting savedRuns

Done:
    On Error GoTo 0
    Application.ScreenUpdating = True
    objUndo.EndCustomRecord
    If errorText <> "" Then
        MsgBox "StyleSweep stopped with an error: " & errorText, _
               vbExclamation, "StyleSweep"
    End If
    Exit Sub

Failed:
    errorText = Err.Description
    Resume Finish

RestoreFailed:
    If errorText = "" Then errorText = Err.Description
    Resume Done
End Sub

' Record every bold and/or italic stretch of the document as a string of
' "start,end,code;" entries, where code is "B", "I" or "X" (both).
' Positions stay valid because applying a style never adds or removes text.
Private Function SaveInlineFormatting() As String
    Dim para As Paragraph
    Dim oWord As Range
    Dim oChar As Range
    Dim runs As String

    For Each para In ActiveDocument.Paragraphs
        If IsUniform(para.Range) Then
            AddRun runs, para.Range
        Else
            For Each oWord In para.Range.Words
                If IsUniform(oWord) Then
                    AddRun runs, oWord
                Else
                    ' Part of the word (or the space after it) differs.
                    For Each oChar In oWord.Characters
                        AddRun runs, oChar
                    Next
                End If
            Next
        End If
    Next

    SaveInlineFormatting = runs
End Function

' True if the whole range has the same bold/italic. The last character is
' checked separately because Word ignores a differently formatted trailing
' space or paragraph mark when it reports the font of a range.
Private Function IsUniform(ByVal rng As Range) As Boolean
    Dim lastFont As Font

    IsUniform = False
    If rng.Font.Bold = wdUndefined Or rng.Font.Italic = wdUndefined Then Exit Function
    Set lastFont = rng.Characters.Last.Font
    IsUniform = (lastFont.Bold = rng.Font.Bold And lastFont.Italic = rng.Font.Italic)
End Function

' Append a uniformly formatted range to the record if it is bold or italic.
Private Sub AddRun(ByRef runs As String, ByVal rng As Range)
    Dim code As String

    If rng.Font.Bold = True And rng.Font.Italic = True Then
        code = "X"
    ElseIf rng.Font.Bold = True Then
        code = "B"
    ElseIf rng.Font.Italic = True Then
        code = "I"
    Else
        Exit Sub
    End If
    runs = runs & rng.Start & "," & rng.End & "," & code & ";"
End Sub

' Put back the bold/italic recorded by SaveInlineFormatting. Text that is
' already right (a bold heading style, say) is left alone, so it doesn't
' pick up needless direct formatting.
Private Sub RestoreInlineFormatting(ByVal runs As String)
    Dim entries As Variant
    Dim parts As Variant
    Dim rng As Range
    Dim i As Long

    entries = Split(runs, ";")
    For i = 0 To UBound(entries) - 1
        parts = Split(entries(i), ",")
        Set rng = ActiveDocument.Range(CLng(parts(0)), CLng(parts(1)))
        If parts(2) <> "I" Then
            If rng.Font.Bold <> True Then rng.Font.Bold = True
        End If
        If parts(2) <> "B" Then
            If rng.Font.Italic <> True Then rng.Font.Italic = True
        End If
    Next
End Sub

' Record every list paragraph as a "start,level,restart;" entry, where restart
' is 1 if the paragraph begins a new list, with its list template at the same
' index in templates. All of this is read before anything changes, because
' taking one paragraph out of a list renumbers the ones after it.
Private Function SaveLists(ByRef templates As Variant) As String
    Dim para As Paragraph
    Dim entries As String
    Dim restart As Long
    Dim n As Long

    ReDim templates(ActiveDocument.Paragraphs.Count)
    For Each para In ActiveDocument.Paragraphs
        With para.Range.ListFormat
            If .ListType <> wdListNoNumbering Then
                If Not .ListTemplate Is Nothing Then
                    restart = 0
                    If .ListType <> wdListBullet And .ListLevelNumber = 1 _
                        And .ListValue = 1 Then restart = 1
                    Set templates(n) = .ListTemplate
                    entries = entries & para.Range.Start & "," & _
                              .ListLevelNumber & "," & restart & ";"
                    n = n + 1
                End If
            End If
        End With
    Next

    SaveLists = entries
End Function

' Put paragraphs back in the lists recorded by SaveLists, at the same level.
' Paragraphs that never lost their list are left alone.
Private Sub RestoreLists(ByVal lists As String, ByVal templates As Variant)
    Dim entries As Variant
    Dim parts As Variant
    Dim lstTemplate As ListTemplate
    Dim rng As Range
    Dim i As Long

    entries = Split(lists, ";")
    For i = 0 To UBound(entries) - 1
        parts = Split(entries(i), ",")
        ' An insertion point, not the whole paragraph: a range that reaches the
        ' end of a table cell would change every paragraph in the cell.
        Set rng = ActiveDocument.Range(CLng(parts(0)), CLng(parts(0)))
        If rng.ListFormat.ListType = wdListNoNumbering Then
            Set lstTemplate = templates(i)
            ' Arguments: template, continue previous list, apply to,
            ' behaviour, level.
            rng.ListFormat.ApplyListTemplateWithLevel lstTemplate, _
                (parts(2) = "0"), wdListApplyToSelection, _
                wdWord10ListBehavior, CLng(parts(1))
        End If
    Next
End Sub

' Reapply the Normal style to every paragraph that is currently Normal,
' turning outline levels 3 and 4 (common in converted HTML) into
' Heading 3 / Heading 4. This drops list formatting; see RestoreLists.
Private Sub ReapplyNormalStyle()
    Dim para As Paragraph
    Dim normalStyle As Style
    Dim normalName As String
    Dim level As Long

    Set normalStyle = ActiveDocument.Styles(wdStyleNormal)
    normalName = normalStyle.NameLocal

    For Each para In ActiveDocument.Paragraphs
        If para.Style = normalName Then
            level = para.OutlineLevel
            para.Style = normalStyle
            If level = wdOutlineLevel3 Then
                para.Style = ActiveDocument.Styles(wdStyleHeading3)
            ElseIf level = wdOutlineLevel4 Then
                para.Style = ActiveDocument.Styles(wdStyleHeading4)
            End If
        End If
    Next
End Sub

' Create (or update) a compact table style and a table-text paragraph style,
' then apply them to every table in the document.
Private Sub FormatTables(ByVal tableStyleName As String, _
                         ByVal tableTextStyleName As String)
    Dim tbl As Table
    Dim cel As Cell
    Dim textStyle As Style
    Dim tblStyle As Style

    ' --- Table-text paragraph style -----------------------------------------
    Set textStyle = GetOrCreateStyle(tableTextStyleName, wdStyleTypeParagraphOnly)
    If textStyle.BaseStyle = "" Then
        textStyle.BaseStyle = ActiveDocument.Styles(wdStyleBodyText).BaseStyle
    End If
    With textStyle.Font
        .Size = TABLE_FONT_SIZE
    End With
    With textStyle.ParagraphFormat
        .LineSpacingRule = wdLineSpaceExactly
        .LineSpacing = TABLE_LINE_SPACING
    End With
    textStyle.QuickStyle = True

    ' --- Table style ---------------------------------------------------------
    Set tblStyle = GetOrCreateStyle(tableStyleName, wdStyleTypeTable)
    On Error Resume Next
    tblStyle.BaseStyle = ActiveDocument.Styles("Table Grid")
    On Error GoTo 0
    With tblStyle.Font
        .Size = TABLE_FONT_SIZE
    End With
    With tblStyle.ParagraphFormat
        .LineSpacingRule = wdLineSpaceExactly
        .LineSpacing = TABLE_LINE_SPACING
    End With
    With tblStyle.Table.Borders
        ' Set the lines here too: "Table Grid" has another name in
        ' non-English Word, so the base style above may not supply them.
        .OutsideLineStyle = wdLineStyleSingle
        .InsideLineStyle = wdLineStyleSingle
        .OutsideColor = RGB(211, 211, 211)   ' light grey
        .InsideColor = RGB(211, 211, 211)
    End With

    ' --- Apply to every table ------------------------------------------------
    For Each tbl In ActiveDocument.Tables
        tbl.Style = ActiveDocument.Styles(tableStyleName)
        tbl.PreferredWidthType = wdPreferredWidthPercent
        tbl.PreferredWidth = TABLE_WIDTH_PERCENT
        tbl.Rows.Alignment = wdAlignRowLeft
        tbl.ApplyStyleFirstColumn = False
        tbl.ApplyStyleRowBands = True
        tbl.Spacing = 0

        ' Header row: repeat across pages. Reached through its first cell
        ' because tbl.Rows(1) fails if the table has vertically merged cells.
        tbl.Cell(1, 1).Range.Rows.HeadingFormat = True

        ' Cells: grey header, tight padding, top-aligned, table-text style.
        For Each cel In tbl.Range.Cells
            With cel
                .TopPadding = 0
                .BottomPadding = 0
                .LeftPadding = 3
                .RightPadding = 3
                .VerticalAlignment = wdCellAlignVerticalTop
                .Range.Style = textStyle
                If .RowIndex = 1 Then
                    .Shading.BackgroundPatternColor = RGB(198, 198, 198)
                End If
            End With
        Next cel
    Next tbl
End Sub

' Return an existing style by name, or create it if it doesn't exist.
Private Function GetOrCreateStyle(ByVal styleName As String, _
                                  ByVal styleType As WdStyleType) As Style
    Dim s As Style
    For Each s In ActiveDocument.Styles
        If s.NameLocal = styleName Then
            Set GetOrCreateStyle = s
            Exit Function
        End If
    Next s
    Set GetOrCreateStyle = ActiveDocument.Styles.Add(Name:=styleName, Type:=styleType)
End Function

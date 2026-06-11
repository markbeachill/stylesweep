Attribute VB_Name = "StyleSweep"
'===============================================================================
' StyleSweep -- clean up messy Word formatting by reapplying the Normal style
'
' Project page : https://github.com/YOUR-USERNAME/stylesweep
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
'        - bold and italic at the individual word level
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
'   - Large documents take a while: the macro walks every word twice.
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
' and word-level bold/italic.
Public Sub CleanText()
    Dim objUndo As UndoRecord
    Set objUndo = Application.UndoRecord
    objUndo.StartCustomRecord "StyleSweep"

    Application.ScreenUpdating = False
    On Error GoTo CleanUp

    Dim strInlineFormatting As String
    strInlineFormatting = SaveInlineFormatting()

    ReapplyNormalPreservingLists
    RestoreInlineFormatting strInlineFormatting

CleanUp:
    Application.ScreenUpdating = True
    objUndo.EndCustomRecord
    If Err.Number <> 0 Then
        MsgBox "StyleSweep stopped with an error: " & Err.Description, _
               vbExclamation, "StyleSweep"
    End If
End Sub

' Everything CleanText does, plus create table styles and apply them
' to every table in the document.
Public Sub CleanTextAndTables()
    Dim objUndo As UndoRecord
    Set objUndo = Application.UndoRecord
    objUndo.StartCustomRecord "StyleSweep"

    Application.ScreenUpdating = False
    On Error GoTo CleanUp

    Dim strInlineFormatting As String
    strInlineFormatting = SaveInlineFormatting()

    ReapplyNormalPreservingLists
    FormatTables TABLE_STYLE_NAME, TABLE_TEXT_STYLE_NAME
    RestoreInlineFormatting strInlineFormatting

CleanUp:
    Application.ScreenUpdating = True
    objUndo.EndCustomRecord
    If Err.Number <> 0 Then
        MsgBox "StyleSweep stopped with an error: " & Err.Description, _
               vbExclamation, "StyleSweep"
    End If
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

' Walk every word in the document and record its bold/italic state as a
' single character per word:
'   " " = neither   "B" = bold   "I" = italic   "X" = bold and italic
Private Function SaveInlineFormatting() As String
    Dim para As Paragraph
    Dim oWord As Range
    Dim sb As String
    Dim code As String

    sb = ""
    For Each para In ActiveDocument.Paragraphs
        For Each oWord In para.Range.Words
            code = " "
            If oWord.Font.Italic = True And oWord.Font.Bold = True Then
                code = "X"
            ElseIf oWord.Font.Bold = True Then
                code = "B"
            ElseIf oWord.Font.Italic = True Then
                code = "I"
            End If
            sb = sb & code
        Next oWord
    Next para

    SaveInlineFormatting = sb
End Function

' Re-walk every word and restore bold/italic from the string produced by
' SaveInlineFormatting. Word counts are stable because reapplying a
' paragraph style never adds or removes words.
Private Sub RestoreInlineFormatting(ByVal codes As String)
    Dim para As Paragraph
    Dim oWord As Range
    Dim n As Long
    Dim code As String

    n = 1
    For Each para In ActiveDocument.Paragraphs
        For Each oWord In para.Range.Words
            If n > Len(codes) Then Exit Sub
            code = Mid$(codes, n, 1)
            If code = "B" Or code = "X" Then oWord.Font.Bold = True
            If code = "I" Or code = "X" Then oWord.Font.Italic = True
            n = n + 1
        Next oWord
    Next para
End Sub

' Reapply the Normal style to every paragraph that is currently Normal
' (or has no style), preserving list numbering and bullets, and keeping
' outline levels 3 and 4 as Heading 3 / Heading 4.
Private Sub ReapplyNormalPreservingLists()
    Dim para As Paragraph
    Dim originalListType As WdListType
    Dim originalListTemplate As ListTemplate
    Dim normalStyle As Style

    Set normalStyle = ActiveDocument.Styles(wdStyleNormal)

    For Each para In ActiveDocument.Paragraphs
        If para.Style = normalStyle Or para.Style Is Nothing Then

            ' Remember list formatting before the style reset wipes it.
            originalListType = para.Range.ListFormat.ListType
            Set originalListTemplate = para.Range.ListFormat.ListTemplate

            ' Reapply the style. Paragraphs that carry outline levels 3/4
            ' (common in converted HTML) become proper headings.
            Select Case para.OutlineLevel
                Case wdOutlineLevel3
                    para.Style = normalStyle
                    para.Style = ActiveDocument.Styles(wdStyleHeading3)
                Case wdOutlineLevel4
                    para.Style = normalStyle
                    para.Style = ActiveDocument.Styles(wdStyleHeading4)
                Case Else
                    para.Style = normalStyle
            End Select

            ' Restore numbering / bullets.
            If originalListType <> wdListNoNumbering Then
                para.Range.ListFormat.ApplyListTemplateWithLevel _
                    ListTemplate:=originalListTemplate, _
                    ContinuePreviousList:=True, _
                    ApplyTo:=wdListApplyToWholeList, _
                    DefaultListBehavior:=wdWord10ListBehavior
            End If
        End If
    Next para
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

        ' Header row: repeat across pages, grey background.
        tbl.Rows(1).HeadingFormat = True
        tbl.Rows(1).Shading.BackgroundPatternColor = RGB(198, 198, 198)

        ' Cells: tight padding, top-aligned, table-text style.
        For Each cel In tbl.Range.Cells
            With cel
                .TopPadding = 0
                .BottomPadding = 0
                .LeftPadding = 3
                .RightPadding = 3
                .VerticalAlignment = wdCellAlignVerticalTop
                .Range.Style = ActiveDocument.Styles(tableTextStyleName)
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

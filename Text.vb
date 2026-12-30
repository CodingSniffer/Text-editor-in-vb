'-----------------------------------------------------------------
' FORM SETUP INSTRUCTIONS
' ────────────────────────────────────────────────────────────────
' Controls needed on Form1:
'
'  Text2  – Line-number gutter (LEFT side)
'           MultiLine=True, ScrollBars=0(None), Locked=True
'           Alignment=1(Right), TabStop=False
'           BackColor=&H002D2D2D, ForeColor=&H00858585
'           Font = same as Text1 (Courier New 10pt)
'           Width = 600 twips, same Top & Height as Text1
'
'  Text1  – Main code editor (RIGHT of Text2)
'           MultiLine=True, ScrollBars=2(Vertical)
'           Font = Courier New 10pt
'
'  List1  – Autocomplete dropdown
'           Visible=False at design time
'           Width = ~2400 twips
'
'  Timer1 – Scroll-sync heartbeat
'           Interval=50, Enabled=True
'-----------------------------------------------------------------

Option Explicit

' ── Windows API ──────────────────────────────────────────────────
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" _
    (ByVal hwnd As Long, ByVal wMsg As Long, _
     ByVal wParam As Long, lParam As Any) As Long

Private Declare Function ClientToScreen Lib "user32" _
    (ByVal hwnd As Long, lpPoint As POINTAPI) As Long

Private Declare Function ScreenToClient Lib "user32" _
    (ByVal hwnd As Long, lpPoint As POINTAPI) As Long

Private Type POINTAPI
    X As Long
    Y As Long
End Type

Private Const EM_GETFIRSTVISIBLELINE As Long = &HCE
Private Const EM_LINESCROLL          As Long = &HB6
Private Const EM_GETLINECOUNT        As Long = &HBA
Private Const EM_POSFROMCHAR         As Long = &HD6

' ── Tag & Attribute arrays (SEPARATE) ────────────────────────────
Dim tags(200)     As String
Dim tagCount      As Integer

Dim attrs(300)    As String
Dim attrCount     As Integer

' ── State globals ─────────────────────────────────────────────────
Dim ignoreChange  As Boolean
Dim ignoreClick   As Boolean
Dim lastFirstLine As Long
Dim inAttrMode    As Boolean

' =================================================================
'  FORM LOAD
' =================================================================
Private Sub Form_Load()
    Text1.Text = ""
    List1.Visible = False
    ignoreChange  = False
    ignoreClick   = False
    tagCount      = 0
    attrCount     = 0
    lastFirstLine = 0
    inAttrMode    = False

    Text2.BackColor = &H2D2D2D
    Text2.ForeColor = &H858585
    Text2.Locked    = True

    ' ── HTML TAGS ─────────────────────────────────────────────
    AddTag "html":    AddTag "head":     AddTag "title":      AddTag "body"
    AddTag "h1":      AddTag "h2":       AddTag "h3":         AddTag "h4":    AddTag "h5":  AddTag "h6"
    AddTag "p":       AddTag "br":       AddTag "hr":         AddTag "div":   AddTag "span"
    AddTag "a":       AddTag "img":      AddTag "video":      AddTag "audio": AddTag "source"
    AddTag "table":   AddTag "thead":    AddTag "tbody":      AddTag "tfoot"
    AddTag "tr":      AddTag "td":       AddTag "th":         AddTag "caption"
    AddTag "ul":      AddTag "ol":       AddTag "li":         AddTag "dl":    AddTag "dt":  AddTag "dd"
    AddTag "form":    AddTag "input":    AddTag "button":     AddTag "select"
    AddTag "option":  AddTag "optgroup": AddTag "textarea":   AddTag "label"
    AddTag "fieldset": AddTag "legend"
    AddTag "header":  AddTag "footer":   AddTag "nav":        AddTag "main"
    AddTag "section": AddTag "article":  AddTag "aside":      AddTag "details"
    AddTag "summary": AddTag "figure":   AddTag "figcaption": AddTag "dialog"
    AddTag "canvas":  AddTag "svg":      AddTag "path":       AddTag "circle"
    AddTag "rect":    AddTag "line":     AddTag "polygon":    AddTag "polyline"
    AddTag "script":  AddTag "style":    AddTag "link":       AddTag "meta"
    AddTag "strong":  AddTag "em":       AddTag "b":          AddTag "i":     AddTag "u"
    AddTag "small":   AddTag "big":      AddTag "sub":        AddTag "sup"
    AddTag "code":    AddTag "pre":      AddTag "blockquote": AddTag "q"
    AddTag "abbr":    AddTag "cite":     AddTag "kbd":        AddTag "mark"
    AddTag "del":     AddTag "ins":      AddTag "s":          AddTag "var"
    AddTag "iframe":  AddTag "embed":    AddTag "object":     AddTag "param"
    AddTag "map":     AddTag "area":     AddTag "picture":    AddTag "track"
    AddTag "col":     AddTag "colgroup": AddTag "template":   AddTag "slot"
    AddTag "data":    AddTag "time":     AddTag "progress":   AddTag "meter"
    AddTag "output":  AddTag "datalist": AddTag "noscript"

    ' ── HTML ATTRIBUTES (value) ───────────────────────────────
    AddAttr "id":            AddAttr "class":         AddAttr "style"
    AddAttr "src":           AddAttr "href":          AddAttr "alt"
    AddAttr "title":         AddAttr "type":          AddAttr "name"
    AddAttr "value":         AddAttr "placeholder":   AddAttr "action"
    AddAttr "method":        AddAttr "enctype":       AddAttr "target"
    AddAttr "rel":           AddAttr "lang":          AddAttr "charset"
    AddAttr "width":         AddAttr "height":        AddAttr "tabindex"
    AddAttr "role":          AddAttr "aria-label":    AddAttr "aria-hidden"
    AddAttr "aria-expanded": AddAttr "aria-controls": AddAttr "aria-describedby"
    AddAttr "data-id":       AddAttr "data-value":    AddAttr "data-type"
    AddAttr "colspan":       AddAttr "rowspan":       AddAttr "cellpadding"
    AddAttr "cellspacing":   AddAttr "bgcolor":       AddAttr "align"
    AddAttr "valign":        AddAttr "border"
    AddAttr "preload":       AddAttr "poster":        AddAttr "download"
    AddAttr "crossorigin":   AddAttr "integrity"
    AddAttr "max":           AddAttr "min":           AddAttr "step"
    AddAttr "pattern":       AddAttr "size":          AddAttr "maxlength"
    AddAttr "minlength":     AddAttr "rows":          AddAttr "cols"
    AddAttr "wrap":          AddAttr "accept":        AddAttr "capture"
    AddAttr "list":          AddAttr "for":           AddAttr "form"
    AddAttr "autocomplete":  AddAttr "dir":           AddAttr "accesskey"
    AddAttr "translate":     AddAttr "dropzone":      AddAttr "contenteditable"

    ' ── HTML ATTRIBUTES (boolean) ─────────────────────────────
    AddAttr "disabled":  AddAttr "checked":    AddAttr "selected"
    AddAttr "readonly":  AddAttr "required":   AddAttr "multiple"
    AddAttr "autofocus": AddAttr "hidden":     AddAttr "novalidate"
    AddAttr "controls":  AddAttr "autoplay":   AddAttr "loop"
    AddAttr "muted":     AddAttr "defer":      AddAttr "async"
    AddAttr "draggable": AddAttr "spellcheck": AddAttr "reversed"
    AddAttr "open":      AddAttr "default":    AddAttr "ismap"

    ' ── HTML ATTRIBUTES (events) ──────────────────────────────
    AddAttr "onclick":      AddAttr "ondblclick":   AddAttr "onchange"
    AddAttr "onsubmit":     AddAttr "onload":       AddAttr "onunload"
    AddAttr "onmouseover":  AddAttr "onmouseout":   AddAttr "onmousedown"
    AddAttr "onmouseup":    AddAttr "onmousemove":  AddAttr "onkeydown"
    AddAttr "onkeyup":      AddAttr "onkeypress":   AddAttr "onfocus"
    AddAttr "onblur":       AddAttr "oninput":      AddAttr "onerror"
    AddAttr "onresize":     AddAttr "onscroll":     AddAttr "onselect"
    AddAttr "oncopy":       AddAttr "oncut":        AddAttr "onpaste"
    AddAttr "ondrag":       AddAttr "ondrop":       AddAttr "oncontextmenu"

    UpdateLineNumbers
End Sub

' =================================================================
'  AddTag / AddAttr – skip duplicates
' =================================================================
Sub AddTag(t As String)
    Dim j As Integer
    For j = 0 To tagCount - 1
        If LCase(tags(j)) = LCase(t) Then Exit Sub
    Next j
    tags(tagCount) = t
    tagCount = tagCount + 1
End Sub

Sub AddAttr(a As String)
    Dim j As Integer
    For j = 0 To attrCount - 1
        If LCase(attrs(j)) = LCase(a) Then Exit Sub
    Next j
    attrs(attrCount) = a
    attrCount = attrCount + 1
End Sub

' =================================================================
'  IsBooleanAttr
' =================================================================
Private Function IsBooleanAttr(a As String) As Boolean
    Select Case LCase(a)
        Case "disabled", "checked", "selected", "readonly", "required", _
             "multiple", "autofocus", "hidden", "novalidate", "controls", _
             "autoplay", "loop", "muted", "defer", "async", "draggable", _
             "spellcheck", "reversed", "open", "default", "ismap"
            IsBooleanAttr = True
        Case Else
            IsBooleanAttr = False
    End Select
End Function

' =================================================================
'  UpdateLineNumbers
' =================================================================
Private Sub UpdateLineNumbers()
    Dim totalLines As Long
    Dim i          As Long
    Dim numText    As String

    totalLines = SendMessage(Text1.hwnd, EM_GETLINECOUNT, 0, 0)
    If totalLines < 1 Then totalLines = 1

    numText = "1"
    For i = 2 To totalLines
        numText = numText & vbCrLf & CStr(i)
    Next i

    ignoreChange = True
    Text2.Text = numText
    ignoreChange = False

    lastFirstLine = -1
End Sub

' =================================================================
'  PositionListAtCursor
' =================================================================
Private Sub PositionListAtCursor()
    Dim charIndex As Long
    Dim lResult   As Long
    Dim pt        As POINTAPI
    Dim formPt    As POINTAPI

    charIndex = Text1.SelStart

    lResult = SendMessage(Text1.hwnd, EM_POSFROMCHAR, charIndex, 0)
    pt.X = lResult And &HFFFF&
    pt.Y = (lResult \ &H10000) And &HFFFF&

    ClientToScreen Text1.hwnd, pt
    formPt.X = pt.X
    formPt.Y = pt.Y
    ScreenToClient Me.hwnd, formPt

    Dim listLeft As Long
    Dim listTop  As Long
    listLeft = formPt.X * Screen.TwipsPerPixelX
    listTop  = formPt.Y * Screen.TwipsPerPixelY + 240

    If listLeft + List1.Width > Me.ScaleWidth Then
        listLeft = Me.ScaleWidth - List1.Width
    End If
    If listLeft < 0 Then listLeft = 0

    If listTop + List1.Height > Me.ScaleHeight Then
        listTop = formPt.Y * Screen.TwipsPerPixelY - List1.Height
    End If
    If listTop < 0 Then listTop = 0

    List1.Left = listLeft
    List1.Top  = listTop
    List1.ZOrder 0
End Sub

' =================================================================
'  Timer1_Timer – sync Text2 scroll with Text1 every 50 ms
' =================================================================
Private Sub Timer1_Timer()
    Dim firstLine As Long
    firstLine = SendMessage(Text1.hwnd, EM_GETFIRSTVISIBLELINE, 0, 0)
    If firstLine <> lastFirstLine Then
        Dim delta As Long
        delta = firstLine - lastFirstLine
        SendMessage Text2.hwnd, EM_LINESCROLL, 0, ByVal delta
        lastFirstLine = firstLine
    End If
End Sub

' =================================================================
'  Text1_KeyDown
' =================================================================
Private Sub Text1_KeyDown(KeyCode As Integer, Shift As Integer)
    If List1.Visible Then
        Select Case KeyCode
            Case 40  ' Down
                ignoreClick = True
                If List1.ListIndex < List1.ListCount - 1 Then
                    List1.ListIndex = List1.ListIndex + 1
                End If
                ignoreClick = False
                KeyCode = 0
            Case 38  ' Up
                ignoreClick = True
                If List1.ListIndex > 0 Then
                    List1.ListIndex = List1.ListIndex - 1
                End If
                ignoreClick = False
                KeyCode = 0
            Case 13  ' Enter
                KeyCode = 0
                If inAttrMode Then
                    Call InsertAttr
                Else
                    Call InsertTag
                End If
            Case 27  ' Escape
                List1.Visible = False
                KeyCode = 0
        End Select
    End If
End Sub

' =================================================================
'  Text1_KeyPress – "!" expands to HTML boilerplate
' =================================================================
Private Sub Text1_KeyPress(KeyAscii As Integer)
    If Chr(KeyAscii) = "!" Then
        Dim bp As String
        bp = "<!DOCTYPE html>" & vbCrLf & _
             "<html lang=""en"">" & vbCrLf & _
             "<head>" & vbCrLf & _
             "    <meta charset=""UTF-8"">" & vbCrLf & _
             "    <meta name=""viewport"" content=""width=device-width, initial-scale=1.0"">" & vbCrLf & _
             "    <title>Document</title>" & vbCrLf & _
             "</head>" & vbCrLf & _
             "<body>" & vbCrLf & _
             "    " & vbCrLf & _
             "</body>" & vbCrLf & _
             "</html>"
        ignoreChange = True
        Text1.Text = bp
        ignoreChange = False
        Text1.selStart = InStr(Text1.Text, "<body>") + Len("<body>") + Len(vbCrLf) + 4
        Text1.SelLength = 0
        KeyAscii = 0
        List1.Visible = False
        UpdateLineNumbers
        Exit Sub
    End If
End Sub

' =================================================================
'  Text1_Change – line numbers + smart autocomplete
'
'  LOGIC:
'   • cursor INSIDE a tag  (last "<" after last ">") → ATTRIBUTE MODE
'     – shows attrs filtered by partial word typed after tag name
'   • cursor OUTSIDE a tag → TAG MODE
'     – always shows list filtered by last word
'     – empty word (space/newline) → shows ALL tags
' =================================================================
Private Sub Text1_Change()
    If ignoreChange Then Exit Sub

    UpdateLineNumbers

    Dim textToCursor As String
    textToCursor = Left(Text1.Text, Text1.SelStart)

    Dim lastOpen  As Integer
    Dim lastClose As Integer
    lastOpen  = InStrRev(textToCursor, "<")
    lastClose = InStrRev(textToCursor, ">")

    List1.Clear

    ' ── ATTRIBUTE MODE: cursor is inside an open tag ──────────
    If lastOpen > lastClose And lastOpen > 0 Then
        Dim tagContent As String
        tagContent = Mid(textToCursor, lastOpen + 1)

        Dim firstSpace As Integer
        firstSpace = InStr(tagContent, " ")

        If firstSpace = 0 Then GoTo ShowTags  ' still typing tag name

        Dim attrWord As String
        attrWord = GetAttrWord(tagContent)

        Dim i As Integer
        For i = 0 To attrCount - 1
            If attrWord = "" Or InStr(1, LCase(attrs(i)), LCase(attrWord)) = 1 Then
                If IsBooleanAttr(attrs(i)) Then
                    List1.AddItem attrs(i)
                Else
                    List1.AddItem attrs(i) & "=" & Chr(34) & Chr(34)
                End If
            End If
        Next i

        If List1.ListCount > 0 Then
            inAttrMode = True
            PositionListAtCursor
            ignoreClick = True
            List1.ListIndex = 0
            ignoreClick = False
            List1.Visible = True
        Else
            List1.Visible = False
        End If
        Exit Sub
    End If

ShowTags:
    ' ── TAG MODE: always show list for last word ───────────────
    ' empty word (space/newline) = show ALL tags
    inAttrMode = False

    Dim word       As String
    Dim searchWord As String
    word = GetLastWord(textToCursor)

    Dim startsWithBracket As Boolean
    startsWithBracket = (Len(word) > 0 And Left(word, 1) = "<")

    Dim j As Integer
    If startsWithBracket Then
        searchWord = Mid(word, 2)
        For j = 0 To tagCount - 1
            If searchWord = "" Or InStr(1, LCase(tags(j)), LCase(searchWord)) = 1 Then
                List1.AddItem "<" & tags(j) & ">"
            End If
        Next j
    Else
        searchWord = LCase(word)
        For j = 0 To tagCount - 1
            If searchWord = "" Or InStr(1, LCase(tags(j)), searchWord) = 1 Then
                List1.AddItem "<" & tags(j) & ">"
            End If
        Next j
    End If

    If List1.ListCount > 0 Then
        PositionListAtCursor
        ignoreClick = True
        List1.ListIndex = 0
        ignoreClick = False
        List1.Visible = True
    Else
        List1.Visible = False
    End If
End Sub

' =================================================================
'  GetAttrWord – partial attr name being typed inside a tag
' =================================================================
Private Function GetAttrWord(tagContent As String) As String
    Dim i      As Integer
    Dim ch     As String
    Dim result As String

    result = ""
    For i = 1 To Len(tagContent)
        ch = Mid(tagContent, i, 1)
        Select Case ch
            Case " ", vbTab, Chr(34), "="
                result = ""
            Case Else
                result = result & ch
        End Select
    Next i

    If InStr(tagContent, " ") = 0 Then
        GetAttrWord = ""
    Else
        GetAttrWord = result
    End If
End Function

' =================================================================
'  GetLastWord – current token from text-up-to-cursor
' =================================================================
Function GetLastWord(txt As String) As String
    Dim posSpace As Integer
    Dim posAngle As Integer
    Dim posNL    As Integer
    Dim posTab   As Integer
    Dim posMax   As Integer

    posSpace = InStrRev(txt, " ")
    posAngle = InStrRev(txt, "<")
    posNL    = InStrRev(txt, vbCrLf)
    posTab   = InStrRev(txt, vbTab)

    posMax = posSpace
    If posNL  > posMax Then posMax = posNL
    If posTab > posMax Then posMax = posTab

    If posAngle > posMax Then
        GetLastWord = Mid(txt, posAngle)
    ElseIf posMax > 0 Then
        GetLastWord = Mid(txt, posMax + 1)
    Else
        GetLastWord = txt
    End If
End Function

' =================================================================
'  List1_Click
' =================================================================
Private Sub List1_Click()
    If ignoreClick Then Exit Sub
    If List1.ListIndex = -1 Then Exit Sub
    If inAttrMode Then
        Call InsertAttr
    Else
        Call InsertTag
    End If
End Sub

' =================================================================
'  InsertTag – replace typed word with full tag pair
' =================================================================
Private Sub InsertTag()
    Dim word       As String
    Dim tagName    As String
    Dim insertText As String
    Dim selStart   As Long

    If List1.ListIndex = -1 Then Exit Sub

    Dim textToCursor As String
    textToCursor = Left(Text1.Text, Text1.SelStart)
    word = GetLastWord(textToCursor)

    tagName = List1.List(List1.ListIndex)
    tagName = Replace(tagName, "<", "")
    tagName = Replace(tagName, ">", "")

    Dim selfClosing As Boolean
    selfClosing = (tagName = "br"     Or tagName = "hr"    Or tagName = "img"   Or _
                   tagName = "input"  Or tagName = "meta"  Or tagName = "link"  Or _
                   tagName = "source" Or tagName = "track" Or tagName = "area"  Or _
                   tagName = "col"    Or tagName = "param" Or tagName = "embed")

    If selfClosing Then
        insertText = "<" & tagName & " />"
    Else
        insertText = "<" & tagName & "></" & tagName & ">"
    End If

    ignoreChange = True
    selStart = Text1.SelStart - Len(word)
    Text1.selStart  = selStart
    Text1.SelLength = Len(word)
    Text1.SelText   = insertText

    If Not selfClosing Then
        Text1.selStart = selStart + Len("<" & tagName & ">")
    End If
    Text1.SelLength = 0
    ignoreChange = False

    UpdateLineNumbers
    List1.Visible = False
    Text1.SetFocus
End Sub

' =================================================================
'  InsertAttr – insert attribute at cursor
'   Boolean  →  disabled            (no value)
'   Value    →  id=""               (cursor between quotes)
' =================================================================
Private Sub InsertAttr()
    If List1.ListIndex = -1 Then Exit Sub

    Dim textToCursor As String
    textToCursor = Left(Text1.Text, Text1.SelStart)

    Dim tagContent As String
    Dim lastOpen   As Integer
    lastOpen   = InStrRev(textToCursor, "<")
    tagContent = Mid(textToCursor, lastOpen + 1)

    Dim attrWord As String
    attrWord = GetAttrWord(tagContent)

    Dim chosen As String
    chosen = List1.List(List1.ListIndex)

    Dim insertText  As String
    Dim cursorDelta As Long

    If IsBooleanAttr(Replace(Replace(chosen, Chr(34), ""), "=", "")) Then
        insertText  = chosen & " "
        cursorDelta = Len(insertText)
    Else
        insertText  = chosen & " "
        cursorDelta = Len(insertText) - 2   ' land between the ""
    End If

    ignoreChange = True

    Dim selStart As Long
    selStart = Text1.SelStart - Len(attrWord)
    Text1.selStart  = selStart
    Text1.SelLength = Len(attrWord)
    Text1.SelText   = insertText

    Text1.selStart  = selStart + cursorDelta
    Text1.SelLength = 0

    ignoreChange = False

    List1.Visible = False
    Text1.SetFocus
End Sub

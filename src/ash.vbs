' ash - a POSIX-style command shell for Windows, written in VBScript.
' Run with: cscript //nologo ash.vbs [OPTION]... [FILE [ARG]...]
' MIT License, see LICENSE.md.
Option Explicit

Const ASH_VERSION = "0.1.2"
Const CTL_BRK = 1
Const CTL_CONT = 2
Const CTL_RET = 3
Const CTL_EXIT = 4

Dim fso, wshell, penv
Dim E_INC, E_SYN, E_EXP
Dim gVars, gExp, gRO, gFuncs, gAliases, gAliasBusy, gHash, gTraps, gReCache
Dim gArgs, gArg0, gStatus, gCtl, gCtlN, gExitCode, gLoopDepth, gFuncDepth, gCond, gSrcDepth, gEOk
Dim gOptE, gOptX, gOptU, gOptF
Dim gIn, gOut, gErr, gConIn, gConOut, gConErr
Dim gFrames, gLocals, gArgStack, gSnaps, gTemps
Dim gInteractive, gSubstSt, gPid, gLastBg, gParseMsg, gParseLine, gRedirErr
Dim gOptSub, gOptLast, gAx, gAp, gADepth, gStop, gPfArgs, gPfIdx, gPfErr
Dim gTArgs, gTPos, gTErr, gScript

Set fso = CreateObject("Scripting.FileSystemObject")
Set wshell = CreateObject("WScript.Shell")
Set penv = wshell.Environment("Process")
E_INC = vbObjectError + 1001
E_SYN = vbObjectError + 1002
E_EXP = vbObjectError + 1003

' ---------------------------------------------------------------- containers

Class List
  Private a, n
  Private Sub Class_Initialize()
    ReDim a(7)
    n = 0
  End Sub
  Public Sub Add(v)
    If n > UBound(a) Then ReDim Preserve a(2 * n + 1)
    If IsObject(v) Then Set a(n) = v Else a(n) = v
    n = n + 1
  End Sub
  Public Property Get Count()
    Count = n
  End Property
  Public Default Property Get Item(i)
    If IsObject(a(i)) Then Set Item = a(i) Else Item = a(i)
  End Property
  Public Sub SetAt(i, v)
    If IsObject(v) Then Set a(i) = v Else a(i) = v
  End Sub
  Public Sub Clear()
    ReDim a(7)
    n = 0
  End Sub
  Public Sub RemoveFirst()
    Dim i
    For i = 1 To n - 1
      If IsObject(a(i)) Then Set a(i - 1) = a(i) Else a(i - 1) = a(i)
    Next
    n = n - 1
    a(n) = Empty
  End Sub
  Public Sub RemoveLast()
    n = n - 1
    a(n) = Empty
  End Sub
  Public Function Last()
    If IsObject(a(n - 1)) Then Set Last = a(n - 1) Else Last = a(n - 1)
  End Function
  Public Function JoinFrom(k, sep)
    Dim r, i
    If k >= n Then
      JoinFrom = ""
      Exit Function
    End If
    ReDim r(n - 1 - k)
    For i = k To n - 1
      r(i - k) = a(i)
    Next
    JoinFrom = Join(r, sep)
  End Function
  Public Function Copy()
    Dim c, i
    Set c = New List
    For i = 0 To n - 1
      c.Add a(i)
    Next
    Set Copy = c
  End Function
End Class

Class Tok
  Public k, v
End Class

Function MkTok(k, v)
  Dim t
  Set t = New Tok
  t.k = k
  t.v = v
  Set MkTok = t
End Function

Function NewDict()
  Set NewDict = CreateObject("Scripting.Dictionary")
End Function

Function NewNode(t)
  Dim d
  Set d = CreateObject("Scripting.Dictionary")
  d("t") = t
  Set NewNode = d
End Function

Function CopyDict(d)
  Dim c, k
  Set c = CreateObject("Scripting.Dictionary")
  c.CompareMode = d.CompareMode
  For Each k In d.Keys
    If IsObject(d(k)) Then Set c(k) = d(k) Else c(k) = d(k)
  Next
  Set CopyDict = c
End Function

Function IIf(c, a, b)
  If c Then IIf = a Else IIf = b
End Function

' ---------------------------------------------------------------- streams

Class Sink
  Public kind, ts, parts
  Public Sub W(s)
    If Len(s) = 0 Then Exit Sub
    On Error Resume Next
    Select Case kind
      Case "con": WScript.StdOut.Write s
      Case "err": WScript.StdErr.Write s
      Case "buf": parts.Add s
      Case "file": ts.Write s
    End Select
    Err.Clear
  End Sub
  Public Function Text()
    If kind = "buf" Then Text = parts.JoinFrom(0, "") Else Text = ""
  End Function
  Public Sub CloseIt()
    On Error Resume Next
    If kind = "file" Then ts.Close
    Err.Clear
  End Sub
End Class

Class Source
  Public kind, text, p
  Public Function ReadLine(ln)
    Dim j
    ReadLine = False
    ln = ""
    Select Case kind
      Case "con"
        If WScript.StdIn.AtEndOfStream Then Exit Function
        ln = WScript.StdIn.ReadLine
        ReadLine = True
      Case "buf"
        If p > Len(text) Then Exit Function
        j = InStr(p, text, vbLf)
        If j = 0 Then
          ln = Mid(text, p)
          p = Len(text) + 1
        Else
          ln = Mid(text, p, j - p)
          p = j + 1
        End If
        If Right(ln, 1) = vbCr Then ln = Left(ln, Len(ln) - 1)
        ReadLine = True
    End Select
  End Function
  Public Function Rest()
    If kind = "buf" Then
      Rest = Mid(text, p)
      p = Len(text) + 1
    Else
      Rest = ""
    End If
  End Function
End Class

Function NewSink(kind)
  Dim s
  Set s = New Sink
  s.kind = kind
  If kind = "buf" Then Set s.parts = New List
  Set NewSink = s
End Function

Function NewSource(kind, text)
  Dim s
  Set s = New Source
  s.kind = kind
  s.text = text
  s.p = 1
  Set NewSource = s
End Function

Function NormNL(s)
  NormNL = Replace(s, vbCrLf, vbLf)
End Function

Function IsNullDev(p)
  Dim l
  l = LCase(p)
  IsNullDev = (l = "/dev/null" Or l = "nul" Or l = "\dev\null")
End Function

Function ReadFileText(p)
  Dim ts
  ReadFileText = ""
  On Error Resume Next
  If fso.GetFile(p).Size = 0 Then Exit Function
  Set ts = fso.OpenTextFile(p, 1, False, 0)
  ReadFileText = ts.ReadAll
  ts.Close
  Err.Clear
End Function

Sub WriteTextFile(p, s)
  Dim ts
  On Error Resume Next
  Set ts = fso.CreateTextFile(p, True, False)
  ts.Write s
  ts.Close
  Err.Clear
End Sub

Function TempPath()
  TempPath = fso.BuildPath(fso.GetSpecialFolder(2), "ash" & fso.GetTempName())
End Function

Sub DelFile(p)
  On Error Resume Next
  If p <> "" Then fso.DeleteFile p, True
  Err.Clear
End Sub

Function OpenOutFile(p, app)
  Dim s, ts
  If IsNullDev(p) Then
    Set OpenOutFile = NewSink("null")
    Exit Function
  End If
  On Error Resume Next
  Set ts = fso.OpenTextFile(p, IIf(app, 8, 2), True, 0)
  If Err.Number <> 0 Then
    gRedirErr = Err.Description
    Err.Clear
    Set OpenOutFile = Nothing
    Exit Function
  End If
  On Error GoTo 0
  Set s = NewSink("file")
  Set s.ts = ts
  Set OpenOutFile = s
End Function

Function OpenInFile(p)
  If IsNullDev(p) Then
    Set OpenInFile = NewSource("null", "")
  ElseIf fso.FileExists(p) Then
    Set OpenInFile = NewSource("buf", NormNL(ReadFileText(p)))
  Else
    Set OpenInFile = Nothing
  End If
End Function

' ---------------------------------------------------------------- character helpers

Dim reName, reAssign, reInt, reNeedQ
Set reName = New RegExp
reName.Pattern = "^[A-Za-z_][A-Za-z0-9_]*$"
Set reAssign = New RegExp
reAssign.Pattern = "^[A-Za-z_][A-Za-z0-9_]*="
Set reInt = New RegExp
reInt.Pattern = "^[+-]?[0-9]+$"
Set reNeedQ = New RegExp
reNeedQ.Pattern = "[ \t&|<>^(),;=""]"

Function IsName(s)
  IsName = reName.Test(s)
End Function

Function IsAssign(s)
  IsAssign = reAssign.Test(s)
End Function

Function IsNameStart(c)
  IsNameStart = (c <> "" And InStr("abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ_", c) > 0)
End Function

Function IsNameCh(c)
  IsNameCh = (c <> "" And InStr("abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ_0123456789", c) > 0)
End Function

Function IsDigit(c)
  IsDigit = (c <> "" And InStr("0123456789", c) > 0)
End Function

Function IsDigits(s)
  Dim i
  IsDigits = (Len(s) > 0)
  For i = 1 To Len(s)
    If Not IsDigit(Mid(s, i, 1)) Then
      IsDigits = False
      Exit Function
    End If
  Next
End Function

Function ShQuote(s)
  ShQuote = "'" & Replace(s, "'", "'\''") & "'"
End Function

Function TraceWord(s)
  Dim re
  Set re = New RegExp
  re.Pattern = "^[A-Za-z0-9_./:=+,@%-]+$"
  If re.Test(s) Then TraceWord = s Else TraceWord = ShQuote(s)
End Function

Function QuoteArg(s)
  Dim t, k
  If s = "" Then
    QuoteArg = """"""
  ElseIf reNeedQ.Test(s) Then
    t = Replace(s, """", "\""")
    k = 0
    Do While k < Len(t)
      If Mid(t, Len(t) - k, 1) <> "\" Then Exit Do
      k = k + 1
    Loop
    QuoteArg = """" & t & String(k, "\") & """"
  Else
    QuoteArg = s
  End If
End Function

Sub SortList(l)
  Dim a, i, j, t, n
  n = l.Count
  If n < 2 Then Exit Sub
  ReDim a(n - 1)
  For i = 0 To n - 1
    a(i) = l(i)
  Next
  For i = 1 To n - 1
    t = a(i)
    j = i - 1
    Do While j >= 0
      If StrComp(a(j), t, vbTextCompare) <= 0 Then Exit Do
      a(j + 1) = a(j)
      j = j - 1
    Loop
    a(j + 1) = t
  Next
  For i = 0 To n - 1
    l.SetAt i, a(i)
  Next
End Sub

Function SortedKeys(d)
  Dim l, k
  Set l = New List
  For Each k In d.Keys
    l.Add k
  Next
  SortList l
  Set SortedKeys = l
End Function

Function FmtNum(d)
  If d = 0 Then
    FmtNum = "0"
  Else
    FmtNum = CStr(Fix(d))
  End If
End Function

' Integer from a string: decimal, 0x hex, 0 octal, optional sign. ok = False when invalid.
Function ParseInt(s0, ok)
  Dim s, neg, i, c, v, base, d
  s = Trim(s0)
  ok = False
  ParseInt = 0
  neg = False
  v = CDbl(0)
  If Left(s, 1) = "-" Or Left(s, 1) = "+" Then
    neg = (Left(s, 1) = "-")
    s = Mid(s, 2)
  End If
  If s = "" Then Exit Function
  base = 10
  If LCase(Left(s, 2)) = "0x" And Len(s) > 2 Then
    base = 16
    s = Mid(s, 3)
  ElseIf Left(s, 1) = "0" And Len(s) > 1 Then
    base = 8
    s = Mid(s, 2)
  End If
  v = 0
  For i = 1 To Len(s)
    c = LCase(Mid(s, i, 1))
    d = InStr("0123456789abcdef", c) - 1
    If d < 0 Or d >= base Then Exit Function
    v = v * base + d
  Next
  If neg Then v = -v
  ParseInt = v
  ok = True
End Function

' Decimal number with an optional fraction, independent of the locale.
Function ParseDec(s0, ok)
  Dim s, neg, i, c, v, f, sc, seenDot
  s = Trim(s0)
  ok = False
  ParseDec = 0
  neg = False
  If Left(s, 1) = "-" Or Left(s, 1) = "+" Then
    neg = (Left(s, 1) = "-")
    s = Mid(s, 2)
  End If
  If s = "" Then Exit Function
  If LCase(Left(s, 2)) = "0x" Then
    v = ParseInt(s, ok)
    If neg Then v = -v
    ParseDec = v
    Exit Function
  End If
  v = 0
  sc = 1
  seenDot = False
  For i = 1 To Len(s)
    c = Mid(s, i, 1)
    If c = "." And Not seenDot Then
      seenDot = True
    ElseIf IsDigit(c) Then
      If seenDot Then
        sc = sc / 10
        v = v + CInt(c) * sc
      Else
        v = v * 10 + CInt(c)
      End If
    Else
      Exit Function
    End If
  Next
  If neg Then v = -v
  ParseDec = v
  ok = True
End Function

' ---------------------------------------------------------------- lexer

Function ScanDQ(s, p0)
  Dim p, c, n
  p = p0
  n = Len(s)
  Do While p <= n
    c = Mid(s, p, 1)
    If c = """" Then
      ScanDQ = p + 1
      Exit Function
    ElseIf c = "\" Then
      p = p + 2
    ElseIf c = "$" Then
      p = ScanDollar(s, p)
    ElseIf c = "`" Then
      p = ScanBQ(s, p + 1)
    Else
      p = p + 1
    End If
  Loop
  Err.Raise E_INC, "ash", "unterminated quoted string"
End Function

Function ScanBQ(s, p0)
  Dim p, c, n
  p = p0
  n = Len(s)
  Do While p <= n
    c = Mid(s, p, 1)
    If c = "\" Then
      p = p + 2
    ElseIf c = "`" Then
      ScanBQ = p + 1
      Exit Function
    Else
      p = p + 1
    End If
  Loop
  Err.Raise E_INC, "ash", "unterminated `"
End Function

Function ScanDollar(s, p)
  Dim c
  c = Mid(s, p + 1, 1)
  If c = "(" Then
    ScanDollar = ScanGroup(s, p + 1, "(", ")")
  ElseIf c = "{" Then
    ScanDollar = ScanGroup(s, p + 1, "{", "}")
  Else
    ScanDollar = p + 1
  End If
End Function

Function ScanGroup(s, p0, o, cl)
  Dim p, c, d, n, j
  n = Len(s)
  d = 0
  p = p0
  Do While p <= n
    c = Mid(s, p, 1)
    If c = o Then
      d = d + 1
      p = p + 1
    ElseIf c = cl Then
      d = d - 1
      p = p + 1
      If d = 0 Then
        ScanGroup = p
        Exit Function
      End If
    ElseIf c = "\" Then
      p = p + 2
    ElseIf c = "'" Then
      j = InStr(p + 1, s, "'")
      If j = 0 Then Err.Raise E_INC, "ash", "unterminated quoted string"
      p = j + 1
    ElseIf c = """" Then
      p = ScanDQ(s, p + 1)
    ElseIf c = "`" Then
      p = ScanBQ(s, p + 1)
    ElseIf c = "$" Then
      p = ScanDollar(s, p)
    Else
      p = p + 1
    End If
  Loop
  Err.Raise E_INC, "ash", "missing " & cl
End Function

Function Unquote(s)
  Dim i, c, r, j
  r = ""
  i = 1
  Do While i <= Len(s)
    c = Mid(s, i, 1)
    If c = "\" Then
      r = r & Mid(s, i + 1, 1)
      i = i + 2
    ElseIf c = "'" Then
      j = InStr(i + 1, s, "'")
      If j = 0 Then j = Len(s) + 1
      r = r & Mid(s, i + 1, j - i - 1)
      i = j + 1
    ElseIf c = """" Then
      i = i + 1
    Else
      r = r & c
      i = i + 1
    End If
  Loop
  Unquote = r
End Function

Class Lexer
  Public src, pos, slen, buf, pend, lineNo

  Public Sub Init(s)
    src = s
    pos = 1
    slen = Len(s)
    lineNo = 1
    Set buf = New List
    Set pend = New List
  End Sub

  Public Function Peek()
    If buf.Count = 0 Then buf.Add Lex()
    Set Peek = buf(0)
  End Function

  Public Function Peek2()
    Do While buf.Count < 2
      buf.Add Lex()
    Loop
    Set Peek2 = buf(1)
  End Function

  Public Function NextTok()
    Set NextTok = Peek()
    buf.RemoveFirst
  End Function

  Private Function Lex()
    Dim c, op, start, w
    Do
      If pos > slen Then
        If pend.Count > 0 Then Err.Raise E_INC, "ash", "unterminated here-document"
        Set Lex = MkTok("EOF", "")
        Exit Function
      End If
      c = Mid(src, pos, 1)
      If c = " " Or c = vbTab Or c = vbCr Then
        pos = pos + 1
      ElseIf c = "\" And Mid(src, pos + 1, 1) = vbLf Then
        pos = pos + 2
        lineNo = lineNo + 1
      ElseIf c = "#" Then
        Do While pos <= slen
          If Mid(src, pos, 1) = vbLf Then Exit Do
          pos = pos + 1
        Loop
      Else
        Exit Do
      End If
    Loop
    If c = vbLf Then
      pos = pos + 1
      lineNo = lineNo + 1
      If pend.Count > 0 Then ReadHeredocs
      Set Lex = MkTok("NL", vbLf)
      Exit Function
    End If
    For Each op In Array("<<-", "&&", "||", ";;", "<<", ">>", ">&", "<&", ">|", "<>", "|", "&", ";", "<", ">", "(", ")")
      If Mid(src, pos, Len(op)) = op Then
        pos = pos + Len(op)
        Set Lex = MkTok("OP", op)
        Exit Function
      End If
    Next
    start = pos
    ScanWord
    w = Mid(src, start, pos - start)
    lineNo = lineNo + Len(w) - Len(Replace(w, vbLf, ""))
    c = Mid(src, pos, 1)
    If (c = "<" Or c = ">") And IsDigits(w) Then
      Set Lex = MkTok("IO", w)
    Else
      Set Lex = MkTok("W", w)
    End If
  End Function

  Private Sub ScanWord()
    Dim c, j
    Do While pos <= slen
      c = Mid(src, pos, 1)
      Select Case c
        Case " ", vbTab, vbLf, vbCr, ";", "&", "|", "<", ">", "(", ")"
          Exit Do
        Case "\"
          pos = pos + 2
        Case "'"
          j = InStr(pos + 1, src, "'")
          If j = 0 Then Err.Raise E_INC, "ash", "unterminated quoted string"
          pos = j + 1
        Case """"
          pos = ScanDQ(src, pos + 1)
        Case "$"
          pos = ScanDollar(src, pos)
        Case "`"
          pos = ScanBQ(src, pos + 1)
        Case Else
          pos = pos + 1
      End Select
    Loop
    If pos > slen + 1 Then pos = slen + 1
  End Sub

  Private Sub ReadHeredocs()
    Dim i, r, body, ln, j
    For i = 0 To pend.Count - 1
      Set r = pend(i)
      body = ""
      Do
        If pos > slen Then Err.Raise E_INC, "ash", "unterminated here-document"
        j = InStr(pos, src, vbLf)
        If j = 0 Then
          ln = Mid(src, pos)
          pos = slen + 1
        Else
          ln = Mid(src, pos, j - pos)
          pos = j + 1
        End If
        lineNo = lineNo + 1
        If Right(ln, 1) = vbCr Then ln = Left(ln, Len(ln) - 1)
        If r("strip") Then
          Do While Left(ln, 1) = vbTab
            ln = Mid(ln, 2)
          Loop
        End If
        If ln = r("delim") Then Exit Do
        body = body & ln & vbLf
      Loop
      r("body") = body
    Next
    pend.Clear
  End Sub
End Class

' ---------------------------------------------------------------- parser

Class Parser
  Public lx

  Private Function P()
    Set P = lx.Peek()
  End Function

  Private Function Nx()
    Set Nx = lx.NextTok()
  End Function

  Private Function IsW(t, w)
    IsW = (t.k = "W" And t.v = w)
  End Function

  Private Function IsOp(t, o)
    IsOp = (t.k = "OP" And t.v = o)
  End Function

  Private Sub SkipNL()
    Do While P().k = "NL"
      Nx
    Loop
  End Sub

  Private Sub Fail(t)
    If t.k = "EOF" Then Err.Raise E_INC, "ash", "unexpected end of file"
    If t.k = "NL" Then Err.Raise E_SYN, "ash", "unexpected newline"
    Err.Raise E_SYN, "ash", "unexpected """ & t.v & """"
  End Sub

  Private Sub ExpectW(w)
    Dim t
    Set t = Nx()
    If Not IsW(t, w) Then Fail t
  End Sub

  Private Sub ExpectOp(o)
    Dim t
    Set t = Nx()
    If Not IsOp(t, o) Then Fail t
  End Sub

  Private Function AtStop(t, stops)
    AtStop = False
    If t.k = "EOF" Then
      AtStop = True
    ElseIf t.k = "OP" Then
      AtStop = (t.v = ")" Or t.v = ";;")
    ElseIf t.k = "W" Then
      AtStop = (InStr(stops, "|" & t.v & "|") > 0)
    End If
  End Function

  Private Function IsRedirTok(t)
    IsRedirTok = False
    If t.k = "IO" Then
      IsRedirTok = True
    ElseIf t.k = "OP" Then
      Select Case t.v
        Case "<", ">", ">>", ">|", "<>", "<&", ">&", "<<", "<<-": IsRedirTok = True
      End Select
    End If
  End Function

  ' One command line of the program; Nothing at the end.
  Public Function ParseNext()
    Dim t, l
    SkipNL
    If P().k = "EOF" Then
      Set ParseNext = Nothing
      Exit Function
    End If
    Set l = ParseList("", True, False)
    Set t = P()
    If t.k = "NL" Then
      Nx
    ElseIf t.k <> "EOF" Then
      Fail t
    End If
    Set ParseNext = l
  End Function

  Public Function ParseList(stops, top, allowEmpty)
    Dim n, items, t, ao, it
    Set n = NewNode("list")
    Set items = New List
    Set n("items") = items
    If Not top Then SkipNL
    Do
      Set t = P()
      If AtStop(t, stops) Then Exit Do
      If t.k = "NL" Then Exit Do
      Set ao = ParseAndOr()
      Set it = NewNode("item")
      Set it("ao") = ao
      it("bg") = False
      items.Add it
      Set t = P()
      If IsOp(t, ";") Or IsOp(t, "&") Then
        it("bg") = (t.v = "&")
        Nx
        If Not top Then SkipNL
      ElseIf t.k = "NL" Then
        If top Then Exit Do
        SkipNL
      Else
        Exit Do
      End If
    Loop
    If items.Count = 0 And Not allowEmpty Then Fail P()
    Set ParseList = n
  End Function

  Private Function ParseAndOr()
    Dim n, pipes, ops, t
    Set n = NewNode("andor")
    Set pipes = New List
    Set ops = New List
    Set n("pipes") = pipes
    Set n("ops") = ops
    pipes.Add ParsePipeline()
    Do
      Set t = P()
      If IsOp(t, "&&") Or IsOp(t, "||") Then
        Nx
        ops.Add t.v
        SkipNL
        pipes.Add ParsePipeline()
      Else
        Exit Do
      End If
    Loop
    Set ParseAndOr = n
  End Function

  Private Function ParsePipeline()
    Dim n, cmds
    Set n = NewNode("pipe")
    Set cmds = New List
    Set n("cmds") = cmds
    n("bang") = False
    If IsW(P(), "!") Then
      Nx
      n("bang") = True
    End If
    cmds.Add ParseCommand()
    Do While IsOp(P(), "|")
      Nx
      SkipNL
      cmds.Add ParseCommand()
    Loop
    Set ParsePipeline = n
  End Function

  Private Function ParseCommand()
    Dim t, n
    Set t = P()
    If t.k = "W" Then
      Select Case t.v
        Case "if": Set n = ParseIf()
        Case "while", "until": Set n = ParseLoop()
        Case "for": Set n = ParseFor()
        Case "case": Set n = ParseCase()
        Case "{": Set n = ParseBrace()
        Case "then", "else", "elif", "fi", "do", "done", "esac", "}", "!": Fail t
      End Select
      If IsEmpty(n) Then
        If IsName(t.v) Then
          If IsOp(lx.Peek2(), "(") Then
            Set ParseCommand = ParseFunc()
            Exit Function
          End If
        End If
        Set ParseCommand = ParseSimple()
        Exit Function
      End If
    ElseIf IsOp(t, "(") Then
      Set n = ParseSub()
    Else
      Set ParseCommand = ParseSimple()
      Exit Function
    End If
    Set n("redirs") = ParseRedirs()
    Set ParseCommand = n
  End Function

  Private Function ParseRedirs()
    Dim l
    Set l = New List
    Do While IsRedirTok(P())
      l.Add ParseRedir()
    Loop
    Set ParseRedirs = l
  End Function

  Private Function ParseRedir()
    Dim r, t, w
    Set r = NewNode("redir")
    r("fd") = -1
    Set t = Nx()
    If t.k = "IO" Then
      r("fd") = CLng(t.v)
      Set t = Nx()
    End If
    r("op") = t.v
    Set w = Nx()
    If w.k <> "W" Then Fail w
    r("w") = w.v
    If t.v = "<<" Or t.v = "<<-" Then
      r("delim") = Unquote(w.v)
      r("quoted") = (InStr(w.v, "'") + InStr(w.v, """") + InStr(w.v, "\") > 0)
      r("strip") = (t.v = "<<-")
      r("body") = ""
      lx.pend.Add r
    End If
    Set ParseRedir = r
  End Function

  Private Function ParseSimple()
    Dim n, words, assigns, redirs, t
    Set n = NewNode("simple")
    Set words = New List
    Set assigns = New List
    Set redirs = New List
    Set n("words") = words
    Set n("assigns") = assigns
    Set n("redirs") = redirs
    Do
      Set t = P()
      If IsRedirTok(t) Then
        redirs.Add ParseRedir()
      ElseIf t.k = "W" Then
        Nx
        If words.Count = 0 And IsAssign(t.v) Then assigns.Add t.v Else words.Add t.v
      Else
        Exit Do
      End If
    Loop
    If words.Count + assigns.Count + redirs.Count = 0 Then Fail P()
    Set ParseSimple = n
  End Function

  Private Function ParseIf()
    Dim n, conds, bodies
    Set n = NewNode("if")
    Set conds = New List
    Set bodies = New List
    Set n("conds") = conds
    Set n("bodies") = bodies
    Nx
    conds.Add ParseList("|then|", False, False)
    ExpectW "then"
    bodies.Add ParseList("|elif|else|fi|", False, False)
    Do While IsW(P(), "elif")
      Nx
      conds.Add ParseList("|then|", False, False)
      ExpectW "then"
      bodies.Add ParseList("|elif|else|fi|", False, False)
    Loop
    If IsW(P(), "else") Then
      Nx
      Set n("else") = ParseList("|fi|", False, False)
    End If
    ExpectW "fi"
    Set ParseIf = n
  End Function

  Private Function ParseLoop()
    Dim n, t
    Set n = NewNode("loop")
    Set t = Nx()
    n("until") = (t.v = "until")
    Set n("cond") = ParseList("|do|", False, False)
    ExpectW "do"
    Set n("body") = ParseList("|done|", False, False)
    ExpectW "done"
    Set ParseLoop = n
  End Function

  Private Function ParseFor()
    Dim n, t, words
    Set n = NewNode("for")
    Nx
    Set t = Nx()
    If t.k <> "W" Then Fail t
    If Not IsName(t.v) Then Err.Raise E_SYN, "ash", "bad for loop variable"
    n("var") = t.v
    Set words = New List
    Set n("words") = words
    n("hasIn") = False
    If IsOp(P(), ";") Then
      Nx
      SkipNL
    Else
      SkipNL
      If IsW(P(), "in") Then
        Nx
        n("hasIn") = True
        Do While P().k = "W"
          Set t = Nx()
          words.Add t.v
        Loop
        Set t = P()
        If IsOp(t, ";") Or t.k = "NL" Then
          Nx
        Else
          Fail t
        End If
        SkipNL
      End If
    End If
    ExpectW "do"
    Set n("body") = ParseList("|done|", False, False)
    ExpectW "done"
    Set ParseFor = n
  End Function

  Private Function ParseCase()
    Dim n, t, items, it, pats
    Set n = NewNode("case")
    Nx
    Set t = Nx()
    If t.k <> "W" Then Fail t
    n("w") = t.v
    Set items = New List
    Set n("items") = items
    SkipNL
    ExpectW "in"
    SkipNL
    Do
      Set t = P()
      If IsW(t, "esac") Then
        Nx
        Exit Do
      End If
      If IsOp(t, "(") Then Nx
      Set it = NewNode("ci")
      Set pats = New List
      Set it("pats") = pats
      Set t = Nx()
      If t.k <> "W" Then Fail t
      pats.Add t.v
      Do While IsOp(P(), "|")
        Nx
        Set t = Nx()
        If t.k <> "W" Then Fail t
        pats.Add t.v
      Loop
      ExpectOp ")"
      Set it("body") = ParseList("|esac|", False, True)
      items.Add it
      Set t = P()
      If IsOp(t, ";;") Then
        Nx
        SkipNL
      ElseIf Not IsW(t, "esac") Then
        Fail t
      End If
    Loop
    Set ParseCase = n
  End Function

  Private Function ParseBrace()
    Dim n
    Set n = NewNode("brace")
    Nx
    Set n("body") = ParseList("|}|", False, False)
    ExpectW "}"
    Set ParseBrace = n
  End Function

  Private Function ParseSub()
    Dim n
    Set n = NewNode("sub")
    Nx
    Set n("body") = ParseList("", False, False)
    ExpectOp ")"
    Set ParseSub = n
  End Function

  Private Function ParseFunc()
    Dim n, t
    Set n = NewNode("func")
    Set t = Nx()
    n("name") = t.v
    Nx
    ExpectOp ")"
    SkipNL
    Set n("body") = ParseCommand()
    Set ParseFunc = n
  End Function
End Class

Function NewParser(text)
  Dim lx, ps
  Set lx = New Lexer
  lx.Init text
  Set ps = New Parser
  Set ps.lx = lx
  Set NewParser = ps
End Function

' 0 parsed (node is Nothing at the end), 1 incomplete, 2 syntax error
Function TryParse(ps, node)
  On Error Resume Next
  Set node = Nothing
  Set node = ps.ParseNext()
  If Err.Number = 0 Then
    TryParse = 0
    Exit Function
  End If
  gParseLine = ps.lx.lineNo
  If Err.Number = E_INC Then
    TryParse = 1
    gParseMsg = "unexpected end of file"
  Else
    TryParse = 2
    gParseMsg = Err.Description
  End If
  Set node = Nothing
  Err.Clear
End Function

Function CheckParse(text)
  Dim ps, node, r
  Set ps = NewParser(text)
  Do
    r = TryParse(ps, node)
    If r <> 0 Then Exit Do
    If node Is Nothing Then Exit Do
  Loop
  CheckParse = r
End Function

' ---------------------------------------------------------------- variables

Function GetVar(name)
  If gVars.Exists(name) Then GetVar = gVars(name) Else GetVar = ""
End Function

Sub EnvSet(k, v)
  On Error Resume Next
  penv(k) = v
  Err.Clear
End Sub

Sub EnvDel(k)
  On Error Resume Next
  penv.Remove k
  Err.Clear
End Sub

Function SetVar(name, v)
  If gRO.Exists(name) Then
    gErr.W "ash: " & name & ": is read only" & vbLf
    SetVar = False
    Exit Function
  End If
  gVars(name) = v
  If gExp.Exists(name) Then EnvSet name, v
  If name = "PATH" Or name = "PATHEXT" Then gHash.RemoveAll
  SetVar = True
End Function

Function UnsetVar(name)
  If gRO.Exists(name) Then
    gErr.W "ash: " & name & ": is read only" & vbLf
    UnsetVar = False
    Exit Function
  End If
  If gVars.Exists(name) Then gVars.Remove name
  If gExp.Exists(name) Then
    gExp.Remove name
    EnvDel name
  End If
  If name = "PATH" Then gHash.RemoveAll
  UnsetVar = True
End Function

Sub ExportVar(name)
  gExp(name) = True
  If gVars.Exists(name) Then EnvSet name, gVars(name)
End Sub

Function GetIFS()
  If gVars.Exists("IFS") Then GetIFS = gVars("IFS") Else GetIFS = " " & vbTab & vbLf
End Function

Function IFSFirst()
  If gVars.Exists("IFS") Then IFSFirst = Left(gVars("IFS"), 1) Else IFSFirst = " "
End Function

Function OptFlags()
  Dim s
  s = ""
  If gOptE Then s = s & "e"
  If gOptF Then s = s & "f"
  If gInteractive Then s = s & "i"
  If gOptU Then s = s & "u"
  If gOptX Then s = s & "x"
  OptFlags = s
End Function

Function GetPid()
  If gPid = 0 Then ProcInfo
  If gPid = 0 Then
    Randomize
    gPid = Int(Rnd * 30000) + 1000
  End If
  GetPid = gPid
End Function

' The PID and the raw command line of this cscript process (WScript.Arguments drops every quote).
Function ProcInfo()
  Dim e, svc, c, m
  ProcInfo = ""
  On Error Resume Next
  Set e = wshell.Exec("cmd /d /c pause")
  If Err.Number <> 0 Then
    Err.Clear
    Exit Function
  End If
  Set svc = GetObject("winmgmts:")
  Set c = svc.Get("Win32_Process.Handle='" & e.ProcessID & "'")
  gPid = c.ParentProcessId
  Set m = svc.Get("Win32_Process.Handle='" & gPid & "'")
  ProcInfo = m.CommandLine
  If Err.Number <> 0 Then ProcInfo = ""
  ' closing the input ends pause at once; Terminate waits about two seconds
  e.StdIn.Close
  Err.Clear
End Function

' Splits a command line by the rules of the Microsoft C runtime.
Function SplitCmdLine(s)
  Dim l, i, n, c, cur, inQ, bs, has
  Set l = New List
  i = 1
  n = Len(s)
  cur = ""
  inQ = False
  has = False
  Do While i <= n
    c = Mid(s, i, 1)
    If c = "\" Then
      bs = 0
      Do While Mid(s, i, 1) = "\"
        bs = bs + 1
        i = i + 1
      Loop
      If Mid(s, i, 1) = """" Then
        cur = cur & String(bs \ 2, "\")
        If bs Mod 2 = 1 Then
          cur = cur & """"
          i = i + 1
        End If
      Else
        cur = cur & String(bs, "\")
      End If
      has = True
    ElseIf c = """" Then
      If inQ And Mid(s, i + 1, 1) = """" Then
        cur = cur & """"
        i = i + 2
      Else
        inQ = Not inQ
        i = i + 1
      End If
      has = True
    ElseIf (c = " " Or c = vbTab) And Not inQ Then
      If has Then l.Add cur
      cur = ""
      has = False
      i = i + 1
    Else
      cur = cur & c
      has = True
      i = i + 1
    End If
  Loop
  If has Then l.Add cur
  Set SplitCmdLine = l
End Function

' The script arguments with their quotes, or WScript.Arguments when the command line is not readable.
Function ScriptArgs()
  Dim l, r, i, k, t, cl
  Set r = New List
  If WScript.Arguments.Count > 0 Then cl = ProcInfo() Else cl = ""
  If cl <> "" Then
    Set l = SplitCmdLine(cl)
    k = -1
    For i = 1 To l.Count - 1
      t = l(i)
      If Left(t, 1) <> "/" Then
        k = i
        Exit For
      End If
    Next
    If k > 0 Then
      If LCase(Right(Replace(l(k), "/", "\"), Len(WScript.ScriptName) + 1)) = LCase("\" & WScript.ScriptName) Or LCase(l(k)) = LCase(WScript.ScriptName) Then
        For i = k + 1 To l.Count - 1
          If Left(l(i), 2) <> "//" Then r.Add l(i)
        Next
        Set ScriptArgs = r
        Exit Function
      End If
    End If
  End If
  For i = 0 To WScript.Arguments.Count - 1
    r.Add WScript.Arguments(i)
  Next
  Set ScriptArgs = r
End Function

Function GetParam(name)
  Dim k
  Select Case name
    Case "#": GetParam = CStr(gArgs.Count)
    Case "?": GetParam = CStr(gStatus)
    Case "$": GetParam = CStr(GetPid())
    Case "!": GetParam = gLastBg
    Case "-": GetParam = OptFlags()
    Case "0": GetParam = gArg0
    Case "@", "*": GetParam = gArgs.JoinFrom(0, " ")
    Case Else
      If IsDigits(name) Then
        k = CDbl(name)
        If k >= 1 And k <= gArgs.Count Then GetParam = gArgs(k - 1) Else GetParam = ""
      Else
        GetParam = GetVar(name)
      End If
  End Select
End Function

Function ParamIsSet(name)
  Dim k
  If IsDigits(name) Then
    k = CDbl(name)
    ParamIsSet = (k = 0 Or k <= gArgs.Count)
  ElseIf name = "!" Then
    ParamIsSet = (gLastBg <> "")
  ElseIf InStr("#?$-@*", name) > 0 And Len(name) = 1 Then
    ParamIsSet = True
  Else
    ParamIsSet = gVars.Exists(name)
  End If
End Function

Sub ExpError(msg)
  gErr.W "ash: " & msg & vbLf
  Err.Raise E_EXP, "ash", msg
End Sub

Sub CheckSet(name)
  If gOptU Then
    If Not ParamIsSet(name) Then ExpError name & ": parameter not set"
  End If
End Sub

' ---------------------------------------------------------------- expansion

Function HasGlob(s)
  HasGlob = (InStr(s, "*") + InStr(s, "?") + InStr(s, "[") > 0)
End Function

Function EscGlob(s)
  Dim i, c, r
  If InStr(s, "*") + InStr(s, "?") + InStr(s, "[") + InStr(s, "]") + InStr(s, "\") = 0 Then
    EscGlob = s
    Exit Function
  End If
  r = ""
  For i = 1 To Len(s)
    c = Mid(s, i, 1)
    If c = "*" Or c = "?" Or c = "[" Or c = "]" Or c = "\" Then r = r & "\"
    r = r & c
  Next
  EscGlob = r
End Function

' Collects the fields of a word. mode "w": split and glob; "s": one string; "p": a pattern.
Class FB
  Public fields, mode, cur, curPat, curHas, curGlob

  Public Sub Init(m)
    mode = m
    Set fields = New List
    Reset
  End Sub

  Private Sub Reset()
    cur = ""
    curPat = ""
    curHas = False
    curGlob = False
  End Sub

  Public Sub Q(s)
    cur = cur & s
    curPat = curPat & EscGlob(s)
    curHas = True
  End Sub

  Public Sub L(s)
    If Len(s) = 0 Then Exit Sub
    cur = cur & s
    curPat = curPat & s
    curHas = True
    If HasGlob(s) Then curGlob = True
  End Sub

  Public Sub S(v)
    Dim ifs, i, c
    If Len(v) = 0 Then Exit Sub
    If mode <> "w" Then
      L v
      Exit Sub
    End If
    ifs = GetIFS()
    If ifs = "" Then
      L v
      Exit Sub
    End If
    For i = 1 To Len(v)
      c = Mid(v, i, 1)
      If InStr(ifs, c) > 0 Then
        If c = " " Or c = vbTab Or c = vbLf Then
          EndField
        Else
          curHas = True
          EndField
        End If
      Else
        L c
      End If
    Next
  End Sub

  Public Sub EndField()
    If curHas Then fields.Add Array(cur, curPat, curGlob)
    Reset
  End Sub

  Public Sub Force()
    curHas = True
  End Sub
End Class

Function NewFB(m)
  Dim f
  Set f = New FB
  f.Init m
  Set NewFB = f
End Function

Sub Ins(v, fb, q)
  If q Then fb.Q v Else fb.S v
End Sub

Sub ExpandRaw(raw, fb, hd)
  Dim i, n, c, d, j
  n = Len(raw)
  i = 1
  Do While i <= n
    c = Mid(raw, i, 1)
    Select Case c
      Case "\"
        d = Mid(raw, i + 1, 1)
        If d = vbLf Then
          i = i + 2
        ElseIf hd Then
          If d = "$" Or d = "`" Or d = "\" Then
            fb.Q d
            i = i + 2
          Else
            fb.Q "\"
            i = i + 1
          End If
        ElseIf i = n Then
          fb.Q "\"
          i = i + 1
        Else
          fb.Q d
          i = i + 2
        End If
      Case "'"
        If hd Then
          fb.L c
          i = i + 1
        Else
          j = InStr(i + 1, raw, "'")
          If j = 0 Then j = n + 1
          fb.Q Mid(raw, i + 1, j - i - 1)
          i = j + 1
        End If
      Case """"
        If hd Then
          fb.L c
          i = i + 1
        Else
          i = ExpandDQ(raw, i + 1, fb)
        End If
      Case "$"
        i = ExpandDollar(raw, i, fb, hd)
      Case "`"
        i = ExpandBQ(raw, i, fb, hd)
      Case "~"
        If i = 1 And Not hd Then
          i = ExpandTilde(raw, fb)
        Else
          fb.L c
          i = i + 1
        End If
      Case Else
        If hd Then fb.Q c Else fb.L c
        i = i + 1
    End Select
  Loop
End Sub

Function ExpandTilde(raw, fb)
  Dim j
  j = 2
  Do While j <= Len(raw)
    If Mid(raw, j, 1) = "/" Then Exit Do
    j = j + 1
  Loop
  If j = 2 Then
    fb.Q GetVar("HOME")
    ExpandTilde = 2
  Else
    fb.L "~"
    ExpandTilde = 2
  End If
End Function

Function ExpandDQ(raw, i0, fb)
  Dim i, c, d, j, inner
  j = ScanDQ(raw, i0)
  inner = Mid(raw, i0, j - i0 - 1)
  If (inner = "$@" Or inner = "${@}") And gArgs.Count = 0 Then
    ExpandDQ = j
    Exit Function
  End If
  fb.Force
  i = i0
  Do While i < j - 1
    c = Mid(raw, i, 1)
    If c = "\" Then
      d = Mid(raw, i + 1, 1)
      If d = "$" Or d = "`" Or d = """" Or d = "\" Then
        fb.Q d
        i = i + 2
      ElseIf d = vbLf Then
        i = i + 2
      Else
        fb.Q c
        i = i + 1
      End If
    ElseIf c = "$" Then
      i = ExpandDollar(raw, i, fb, True)
    ElseIf c = "`" Then
      i = ExpandBQ(raw, i, fb, True)
    Else
      fb.Q c
      i = i + 1
    End If
  Loop
  ExpandDQ = j
End Function

Function ExpandBQ(raw, i, fb, q)
  Dim j, inner
  j = ScanBQ(raw, i + 1)
  inner = Mid(raw, i + 1, j - i - 2)
  inner = Replace(Replace(Replace(inner, "\\", Chr(1)), "\`", "`"), "\$", "$")
  inner = Replace(inner, Chr(1), "\")
  Ins CmdSubst(inner), fb, q
  ExpandBQ = j
End Function

Function ExpandDollar(raw, i, fb, q)
  Dim c, j, inner, name
  c = Mid(raw, i + 1, 1)
  If c = "{" Then
    j = ScanGroup(raw, i + 1, "{", "}")
    inner = Mid(raw, i + 2, j - i - 3)
    ParamExp inner, fb, q
    ExpandDollar = j
  ElseIf c = "(" Then
    j = ScanGroup(raw, i + 1, "(", ")")
    If Mid(raw, i + 2, 1) = "(" And Mid(raw, j - 2, 1) = ")" Then
      inner = Mid(raw, i + 3, j - i - 5)
      Ins FmtNum(ArithStr(ExpandStr(inner))), fb, q
    Else
      inner = Mid(raw, i + 2, j - i - 3)
      Ins CmdSubst(inner), fb, q
    End If
    ExpandDollar = j
  ElseIf IsNameStart(c) Then
    j = i + 1
    Do While j <= Len(raw)
      If Not IsNameCh(Mid(raw, j, 1)) Then Exit Do
      j = j + 1
    Loop
    name = Mid(raw, i + 1, j - i - 1)
    InsParam name, fb, q
    ExpandDollar = j
  ElseIf c <> "" And InStr("0123456789@*#?-$!", c) > 0 Then
    InsParam c, fb, q
    ExpandDollar = i + 2
  Else
    If q Then fb.Q "$" Else fb.L "$"
    ExpandDollar = i + 1
  End If
End Function

Sub InsParam(name, fb, q)
  Dim i, sep
  If name = "@" Or name = "*" Then
    If fb.mode <> "w" Then
      If name = "*" And q Then sep = IFSFirst() Else sep = " "
      Ins gArgs.JoinFrom(0, sep), fb, q
    ElseIf q And name = "*" Then
      fb.Q gArgs.JoinFrom(0, IFSFirst())
    Else
      For i = 0 To gArgs.Count - 1
        If i > 0 Then fb.EndField
        Ins gArgs(i), fb, q
      Next
    End If
    Exit Sub
  End If
  CheckSet name
  Ins GetParam(name), fb, q
End Sub

Sub InsWord(word, fb, q)
  If q Then fb.Q ExpandStr(word) Else ExpandRaw word, fb, False
End Sub

Sub ParamExp(inner, fb, q)
  Dim name, rest, op, word, isSet, v, use, j, c
  If Len(inner) > 1 And Left(inner, 1) = "#" Then
    name = Mid(inner, 2)
    If name = "@" Or name = "*" Then
      Ins CStr(gArgs.Count), fb, q
      Exit Sub
    End If
    If IsName(name) Or IsDigits(name) Or (Len(name) = 1 And InStr("#?$!-", name) > 0) Then
      CheckSet name
      Ins CStr(Len(GetParam(name))), fb, q
      Exit Sub
    End If
  End If
  c = Left(inner, 1)
  If IsNameStart(c) Then
    j = 2
    Do While j <= Len(inner)
      If Not IsNameCh(Mid(inner, j, 1)) Then Exit Do
      j = j + 1
    Loop
  ElseIf IsDigit(c) Then
    j = 2
    Do While j <= Len(inner)
      If Not IsDigit(Mid(inner, j, 1)) Then Exit Do
      j = j + 1
    Loop
  ElseIf c <> "" And InStr("@*#?-$!", c) > 0 Then
    j = 2
  Else
    ExpError "${" & inner & "}: bad substitution"
  End If
  name = Left(inner, j - 1)
  rest = Mid(inner, j)
  If rest = "" Then
    If name = "@" Or name = "*" Then
      InsParam name, fb, q
    Else
      CheckSet name
      Ins GetParam(name), fb, q
    End If
    Exit Sub
  End If
  op = ""
  For Each c In Array(":-", ":=", ":?", ":+", "##", "%%", "-", "=", "?", "+", "#", "%")
    If Left(rest, Len(c)) = c Then
      op = c
      Exit For
    End If
  Next
  If op = "" Then ExpError "${" & inner & "}: bad substitution"
  word = Mid(rest, Len(op) + 1)
  isSet = ParamIsSet(name)
  v = GetParam(name)
  use = Not isSet
  If Left(op, 1) = ":" And v = "" Then use = True
  Select Case op
    Case ":-", "-"
      If use Then
        InsWord word, fb, q
      ElseIf name = "@" Or name = "*" Then
        InsParam name, fb, q
      Else
        Ins v, fb, q
      End If
    Case ":=", "="
      If use Then
        If Not IsName(name) Then ExpError name & ": bad substitution"
        v = ExpandStr(word)
        SetVar name, v
      End If
      Ins v, fb, q
    Case ":?", "?"
      If use Then
        If word = "" Then ExpError name & ": parameter not set" Else ExpError name & ": " & ExpandStr(word)
      End If
      Ins v, fb, q
    Case ":+", "+"
      If Not use Then InsWord word, fb, q
    Case Else
      CheckSet name
      Ins RemovePat(v, ExpandPat(word), op), fb, q
  End Select
End Sub

Function RemovePat(v, pat, op)
  Dim k, n
  n = Len(v)
  RemovePat = v
  Select Case op
    Case "#"
      For k = 0 To n
        If GlobMatch(Left(v, k), pat, False) Then
          RemovePat = Mid(v, k + 1)
          Exit Function
        End If
      Next
    Case "##"
      For k = n To 0 Step -1
        If GlobMatch(Left(v, k), pat, False) Then
          RemovePat = Mid(v, k + 1)
          Exit Function
        End If
      Next
    Case "%"
      For k = n To 0 Step -1
        If GlobMatch(Mid(v, k + 1), pat, False) Then
          RemovePat = Left(v, k)
          Exit Function
        End If
      Next
    Case "%%"
      For k = 0 To n
        If GlobMatch(Mid(v, k + 1), pat, False) Then
          RemovePat = Left(v, k)
          Exit Function
        End If
      Next
  End Select
End Function

Function ExpandFields(words)
  Dim r, i, fb, j, f, g, k, fl
  Set r = New List
  For i = 0 To words.Count - 1
    Set fb = NewFB("w")
    ExpandRaw words(i), fb, False
    fb.EndField
    Set fl = fb.fields
    For j = 0 To fl.Count - 1
      f = fl(j)
      If f(2) And Not gOptF Then
        Set g = GlobExpand(f(1))
        If g.Count > 0 Then
          For k = 0 To g.Count - 1
            r.Add g(k)
          Next
        Else
          r.Add f(0)
        End If
      Else
        r.Add f(0)
      End If
    Next
  Next
  Set ExpandFields = r
End Function

Function ExpandStr(raw)
  Dim fb
  Set fb = NewFB("s")
  ExpandRaw raw, fb, False
  ExpandStr = fb.cur
End Function

Function ExpandPat(raw)
  Dim fb
  Set fb = NewFB("p")
  ExpandRaw raw, fb, False
  ExpandPat = fb.curPat
End Function

Function ExpandHeredoc(body)
  Dim fb
  Set fb = NewFB("s")
  ExpandRaw body, fb, True
  ExpandHeredoc = fb.cur
End Function

Function CmdSubst(cmd)
  Dim sink, so, st, s
  Set sink = NewSink("buf")
  Set so = gOut
  Set gOut = sink
  st = SubshellRun(Empty, cmd)
  Set gOut = so
  gStatus = st
  gSubstSt = st
  s = NormNL(sink.Text())
  Do While Right(s, 1) = vbLf
    s = Left(s, Len(s) - 1)
  Loop
  CmdSubst = s
End Function

' ---------------------------------------------------------------- patterns and globbing

Function ReEsc(c)
  If InStr("\^$.|?*+()[]{}/", c) > 0 Then ReEsc = "\" & c Else ReEsc = c
End Function

Function ClassName(nm)
  Select Case nm
    Case "alpha": ClassName = "a-zA-Z"
    Case "digit": ClassName = "0-9"
    Case "alnum": ClassName = "a-zA-Z0-9"
    Case "upper": ClassName = "A-Z"
    Case "lower": ClassName = "a-z"
    Case "space": ClassName = " \t\n\r\f\v"
    Case "blank": ClassName = " \t"
    Case "xdigit": ClassName = "0-9a-fA-F"
    Case "punct": ClassName = "!-/:-@\[-`{-~"
    Case "cntrl": ClassName = "\x00-\x1f\x7f"
    Case "print": ClassName = " -~"
    Case "graph": ClassName = "!-~"
    Case Else: ClassName = ""
  End Select
End Function

Function GlobToRe(pat)
  Dim r, i, n, c, j, k, cls, d, e
  r = "^"
  i = 1
  n = Len(pat)
  Do While i <= n
    c = Mid(pat, i, 1)
    Select Case c
      Case "\"
        If i < n Then
          r = r & ReEsc(Mid(pat, i + 1, 1))
          i = i + 2
        Else
          r = r & "\\"
          i = i + 1
        End If
      Case "*"
        r = r & "[\s\S]*"
        i = i + 1
      Case "?"
        r = r & "[\s\S]"
        i = i + 1
      Case "["
        j = i + 1
        If Mid(pat, j, 1) = "!" Or Mid(pat, j, 1) = "^" Then j = j + 1
        If Mid(pat, j, 1) = "]" Then j = j + 1
        Do While j <= n
          d = Mid(pat, j, 1)
          If d = "]" Then Exit Do
          If d = "[" And Mid(pat, j + 1, 1) = ":" Then
            e = InStr(j + 2, pat, ":]")
            If e > 0 Then j = e + 1
          ElseIf d = "\" Then
            j = j + 1
          End If
          j = j + 1
        Loop
        If j > n Then
          r = r & "\["
          i = i + 1
        Else
          cls = Mid(pat, i + 1, j - i - 1)
          d = "["
          k = 1
          If Left(cls, 1) = "!" Or Left(cls, 1) = "^" Then
            d = d & "^"
            k = 2
          End If
          Do While k <= Len(cls)
            c = Mid(cls, k, 1)
            If c = "[" And Mid(cls, k + 1, 1) = ":" And InStr(k + 2, cls, ":]") > 0 Then
              e = InStr(k + 2, cls, ":]")
              d = d & ClassName(Mid(cls, k + 2, e - k - 2))
              k = e + 2
            ElseIf c = "\" And k < Len(cls) Then
              c = Mid(cls, k + 1, 1)
              If InStr("\]^-[", c) > 0 Then d = d & "\" & c Else d = d & c
              k = k + 2
            ElseIf c = "\" Or c = "^" Or c = "[" Or c = "]" Then
              d = d & "\" & c
              k = k + 1
            Else
              d = d & c
              k = k + 1
            End If
          Loop
          r = r & d & "]"
          i = j + 1
        End If
      Case Else
        r = r & ReEsc(c)
        i = i + 1
    End Select
  Loop
  GlobToRe = r & "$"
End Function

Function GlobMatch(s, pat, ic)
  Dim key, re
  key = IIf(ic, "i", "c") & pat
  If gReCache.Exists(key) Then
    Set re = gReCache(key)
  Else
    Set re = New RegExp
    re.Pattern = GlobToRe(pat)
    re.IgnoreCase = ic
    re.Global = False
    If gReCache.Count > 500 Then gReCache.RemoveAll
    Set gReCache(key) = re
  End If
  GlobMatch = re.Test(s)
End Function

Function HasGlobPat(seg)
  Dim i, c
  HasGlobPat = False
  i = 1
  Do While i <= Len(seg)
    c = Mid(seg, i, 1)
    If c = "\" Then
      i = i + 2
    Else
      If c = "*" Or c = "?" Or c = "[" Then
        HasGlobPat = True
        Exit Function
      End If
      i = i + 1
    End If
  Loop
End Function

Function UnescGlob(seg)
  Dim i, c, r
  r = ""
  i = 1
  Do While i <= Len(seg)
    c = Mid(seg, i, 1)
    If c = "\" Then
      r = r & Mid(seg, i + 1, 1)
      i = i + 2
    Else
      r = r & c
      i = i + 1
    End If
  Loop
  UnescGlob = r
End Function

Function GlobExpand(pat)
  Dim segs, seps, cur, nres, res, i, j, seg, pre, dirp, f, x, isLast, c, s, k
  Set segs = New List
  Set seps = New List
  s = ""
  k = 1
  Do While k <= Len(pat)
    c = Mid(pat, k, 1)
    If c = "\" Then
      If Mid(pat, k + 1, 1) = "\" Then
        segs.Add s
        seps.Add "\"
        s = ""
      Else
        s = s & Mid(pat, k, 2)
      End If
      k = k + 2
    ElseIf c = "/" Then
      segs.Add s
      seps.Add "/"
      s = ""
      k = k + 1
    Else
      s = s & c
      k = k + 1
    End If
  Loop
  segs.Add s
  seps.Add ""
  Set cur = New List
  cur.Add ""
  On Error Resume Next
  For i = 0 To segs.Count - 1
    seg = segs(i)
    isLast = (i = segs.Count - 1)
    Set nres = New List
    For j = 0 To cur.Count - 1
      pre = cur(j)
      If seg = "" Then
        nres.Add pre & seps(i)
      ElseIf HasGlobPat(seg) Then
        dirp = pre
        If dirp = "" Then dirp = "."
        If fso.FolderExists(dirp) Then
          Set f = fso.GetFolder(dirp)
          For Each x In f.SubFolders
            If GlobOk(x.Name, seg) Then nres.Add pre & x.Name & seps(i)
          Next
          If isLast Then
            For Each x In f.Files
              If GlobOk(x.Name, seg) Then nres.Add pre & x.Name
            Next
          End If
        End If
      Else
        nres.Add pre & UnescGlob(seg) & seps(i)
      End If
    Next
    Set cur = nres
  Next
  Err.Clear
  On Error GoTo 0
  Set res = New List
  For j = 0 To cur.Count - 1
    If fso.FileExists(cur(j)) Or fso.FolderExists(cur(j)) Then res.Add cur(j)
  Next
  SortList res
  Set GlobExpand = res
End Function

Function GlobOk(nm, seg)
  If Left(nm, 1) = "." And Left(seg, 1) <> "." And Left(seg, 2) <> "\." Then
    GlobOk = False
  Else
    GlobOk = GlobMatch(nm, seg, True)
  End If
End Function

' ---------------------------------------------------------------- arithmetic

Function ArithStr(s)
  Dim sx, sp
  sx = gAx
  sp = gAp
  gADepth = gADepth + 1
  If gADepth > 50 Then
    gADepth = 0
    ExpError "arithmetic: expression recursion too deep"
  End If
  gAx = s
  gAp = 1
  ArithStr = AAssign()
  ASkip
  If gAp <= Len(gAx) Then ExpError "arithmetic syntax error: " & s
  gADepth = gADepth - 1
  gAx = sx
  gAp = sp
End Function

Sub ASkip()
  Dim c
  Do While gAp <= Len(gAx)
    c = Mid(gAx, gAp, 1)
    If c = " " Or c = vbTab Or c = vbLf Or c = vbCr Then
      gAp = gAp + 1
    Else
      Exit Do
    End If
  Loop
End Sub

Function AName()
  Dim j
  ASkip
  AName = ""
  If Not IsNameStart(Mid(gAx, gAp, 1)) Then Exit Function
  j = gAp
  Do While j <= Len(gAx)
    If Not IsNameCh(Mid(gAx, j, 1)) Then Exit Do
    j = j + 1
  Loop
  AName = Mid(gAx, gAp, j - gAp)
  gAp = j
End Function

Function AVar(nm)
  Dim v, ok, r
  If gOptU And Not gVars.Exists(nm) Then ExpError nm & ": parameter not set"
  v = Trim(GetVar(nm))
  If v = "" Then
    AVar = 0
    Exit Function
  End If
  r = ParseInt(v, ok)
  If ok Then
    AVar = r
  Else
    AVar = ArithStr(v)
  End If
End Function

Function AAssign()
  Dim save, nm, op, v
  ASkip
  save = gAp
  nm = AName()
  If nm <> "" Then
    ASkip
    For Each op In Array("<<=", ">>=", "+=", "-=", "*=", "/=", "%=", "&=", "|=", "^=", "=")
      If Mid(gAx, gAp, Len(op)) = op And Mid(gAx, gAp, 2) <> "==" Then
        gAp = gAp + Len(op)
        v = AAssign()
        If op <> "=" Then v = ABin(AVar(nm), Left(op, Len(op) - 1), v)
        If Not SetVar(nm, FmtNum(v)) Then ExpError nm & ": is read only"
        AAssign = v
        Exit Function
      End If
    Next
  End If
  gAp = save
  AAssign = ATern()
End Function

Function ATern()
  Dim c, a, b
  c = ABinary(1)
  ASkip
  If Mid(gAx, gAp, 1) = "?" Then
    gAp = gAp + 1
    a = AAssign()
    ASkip
    If Mid(gAx, gAp, 1) <> ":" Then ExpError "arithmetic syntax error: " & gAx
    gAp = gAp + 1
    b = AAssign()
    If c <> 0 Then ATern = a Else ATern = b
  Else
    ATern = c
  End If
End Function

Function APeekOp()
  Dim op
  APeekOp = ""
  For Each op In Array("||", "&&", "==", "!=", "<=", ">=", "<<", ">>", "|", "^", "&", "<", ">", "+", "-", "*", "/", "%")
    If Mid(gAx, gAp, Len(op)) = op Then
      ' an assignment operator such as += belongs to AAssign
      If Mid(gAx, gAp + Len(op), 1) = "=" And op <> "==" And op <> "!=" And op <> "<=" And op <> ">=" Then Exit Function
      APeekOp = op
      Exit Function
    End If
  Next
End Function

Function APrec(op)
  Select Case op
    Case "||": APrec = 1
    Case "&&": APrec = 2
    Case "|": APrec = 3
    Case "^": APrec = 4
    Case "&": APrec = 5
    Case "==", "!=": APrec = 6
    Case "<", "<=", ">", ">=": APrec = 7
    Case "<<", ">>": APrec = 8
    Case "+", "-": APrec = 9
    Case Else: APrec = 10
  End Select
End Function

Function ABin(l, op, r)
  Select Case op
    Case "+": ABin = l + r
    Case "-": ABin = l - r
    Case "*": ABin = l * r
    Case "/"
      If r = 0 Then ExpError "arithmetic: division by zero"
      ABin = Fix(l / r)
    Case "%"
      If r = 0 Then ExpError "arithmetic: division by zero"
      ABin = l - Fix(l / r) * r
    Case "<<": ABin = l * (2 ^ r)
    Case ">>": ABin = Int(l / (2 ^ r))
    Case "<": ABin = IIf(l < r, 1, 0)
    Case "<=": ABin = IIf(l <= r, 1, 0)
    Case ">": ABin = IIf(l > r, 1, 0)
    Case ">=": ABin = IIf(l >= r, 1, 0)
    Case "==": ABin = IIf(l = r, 1, 0)
    Case "!=": ABin = IIf(l <> r, 1, 0)
    Case "&": ABin = CDbl(CLng(l) And CLng(r))
    Case "|": ABin = CDbl(CLng(l) Or CLng(r))
    Case "^": ABin = CDbl(CLng(l) Xor CLng(r))
    Case "&&": ABin = IIf(l <> 0 And r <> 0, 1, 0)
    Case "||": ABin = IIf(l <> 0 Or r <> 0, 1, 0)
  End Select
End Function

Function ABinary(minP)
  Dim l, r, op, p
  l = AUnary()
  Do
    ASkip
    op = APeekOp()
    If op = "" Then Exit Do
    p = APrec(op)
    If p < minP Then Exit Do
    gAp = gAp + Len(op)
    r = ABinary(p + 1)
    l = ABin(l, op, r)
  Loop
  ABinary = l
End Function

Function AUnary()
  Dim c, v, j, ok, nm
  ASkip
  c = Mid(gAx, gAp, 1)
  Select Case c
    Case "-"
      gAp = gAp + 1
      AUnary = -AUnary()
    Case "+"
      gAp = gAp + 1
      AUnary = AUnary()
    Case "!"
      gAp = gAp + 1
      AUnary = IIf(AUnary() = 0, 1, 0)
    Case "~"
      gAp = gAp + 1
      AUnary = -AUnary() - 1
    Case "("
      gAp = gAp + 1
      v = AAssign()
      ASkip
      If Mid(gAx, gAp, 1) <> ")" Then ExpError "arithmetic syntax error: missing )"
      gAp = gAp + 1
      AUnary = v
    Case Else
      If IsDigit(c) Then
        j = gAp
        Do While j <= Len(gAx)
          If Not IsNameCh(Mid(gAx, j, 1)) Then Exit Do
          j = j + 1
        Loop
        v = ParseInt(Mid(gAx, gAp, j - gAp), ok)
        If Not ok Then ExpError "arithmetic: bad number " & Mid(gAx, gAp, j - gAp)
        gAp = j
        AUnary = v
      ElseIf IsNameStart(c) Then
        nm = AName()
        AUnary = AVar(nm)
      Else
        ExpError "arithmetic syntax error: " & gAx
      End If
  End Select
End Function

' ---------------------------------------------------------------- state stacks

Sub PushSnap()
  Dim s
  Set s = NewDict()
  Set s("vars") = CopyDict(gVars)
  Set s("exp") = CopyDict(gExp)
  Set s("ro") = CopyDict(gRO)
  Set s("funcs") = CopyDict(gFuncs)
  Set s("al") = CopyDict(gAliases)
  Set s("args") = gArgs.Copy()
  s("arg0") = gArg0
  s("cwd") = wshell.CurrentDirectory
  s("opts") = Array(gOptE, gOptX, gOptU, gOptF)
  s("depths") = Array(gLoopDepth, gFuncDepth, gSrcDepth, gCond)
  gSnaps.Add s
End Sub

Sub RestoreSnap(s)
  Dim k, ov, oe, o, d
  Set ov = s("vars")
  Set oe = s("exp")
  For Each k In gExp.Keys
    If Not oe.Exists(k) Then EnvDel k
  Next
  For Each k In oe.Keys
    If ov.Exists(k) Then
      If Not gExp.Exists(k) Or Not gVars.Exists(k) Then
        EnvSet k, ov(k)
      ElseIf gVars(k) <> ov(k) Then
        EnvSet k, ov(k)
      End If
    Else
      EnvDel k
    End If
  Next
  Set gVars = ov
  Set gExp = oe
  Set gRO = s("ro")
  Set gFuncs = s("funcs")
  Set gAliases = s("al")
  Set gArgs = s("args")
  gArg0 = s("arg0")
  If wshell.CurrentDirectory <> s("cwd") Then wshell.CurrentDirectory = s("cwd")
  o = s("opts")
  gOptE = o(0)
  gOptX = o(1)
  gOptU = o(2)
  gOptF = o(3)
  d = s("depths")
  gLoopDepth = d(0)
  gFuncDepth = d(1)
  gSrcDepth = d(2)
  gCond = d(3)
  gHash.RemoveAll
End Sub

Sub PopSnap()
  RestoreSnap gSnaps.Last
  gSnaps.RemoveLast
End Sub

' Runs a node or a string in a subshell. An error ends only the subshell.
Function RunInSubshell(node)
  RunInSubshell = SubshellRun(node, "")
End Function

Function SubshellRun(node, text)
  Dim st, lv, si, so, se, num
  Set si = gIn
  Set so = gOut
  Set se = gErr
  lv = Array(gFrames.Count, gTemps.Count, gLocals.Count, gArgStack.Count, gSnaps.Count)
  PushSnap
  st = GuardedRun(node, text, num)
  If num <> 0 Then
    DropAbove lv
    Set gIn = si
    Set gOut = so
    Set gErr = se
    st = 2
  End If
  If gCtl = CTL_EXIT Then st = gExitCode
  gCtl = 0
  PopSnap
  SubshellRun = st
End Function

Function GuardedRun(node, text, num)
  Dim st, desc
  On Error Resume Next
  If IsObject(node) Then st = ExecNode(node) Else st = RunString(text, False)
  num = Err.Number
  desc = Err.Description
  Err.Clear
  On Error GoTo 0
  If num <> 0 And num <> E_EXP Then gConErr.W "ash: " & desc & vbLf
  GuardedRun = st
End Function

' Drops what an aborted subshell left on the stacks; its snapshot restores the variables.
Sub DropAbove(lv)
  Dim fr, o, i
  On Error Resume Next
  Do While gFrames.Count > lv(0)
    Set fr = gFrames.Last
    Set o = fr("open")
    For i = 0 To o.Count - 1
      o(i).CloseIt
    Next
    gFrames.RemoveLast
  Loop
  Do While gTemps.Count > lv(1)
    gTemps.RemoveLast
  Loop
  Do While gLocals.Count > lv(2)
    gLocals.RemoveLast
  Loop
  Do While gArgStack.Count > lv(3)
    gArgStack.RemoveLast
  Loop
  Do While gSnaps.Count > lv(4) + 1
    gSnaps.RemoveLast
  Loop
  gAliasBusy.RemoveAll
  gADepth = 0
  Err.Clear
End Sub

Sub PushTemps(names, vals)
  Dim fr, i, nm
  Set fr = New List
  For i = 0 To UBound(names)
    nm = names(i)
    fr.Add Array(nm, gVars.Exists(nm), GetVar(nm), gExp.Exists(nm))
    If Not gRO.Exists(nm) Then
      gVars(nm) = vals(i)
      gExp(nm) = True
      EnvSet nm, vals(i)
      If nm = "PATH" Then gHash.RemoveAll
    End If
  Next
  gTemps.Add fr
End Sub

Sub RestoreTemps(fr)
  Dim i, a
  For i = fr.Count - 1 To 0 Step -1
    a = fr(i)
    If Not gRO.Exists(a(0)) Then
      If a(1) Then
        gVars(a(0)) = a(2)
      ElseIf gVars.Exists(a(0)) Then
        gVars.Remove a(0)
      End If
      If a(3) Then
        gExp(a(0)) = True
        If a(1) Then EnvSet a(0), a(2) Else EnvDel a(0)
      Else
        If gExp.Exists(a(0)) Then gExp.Remove a(0)
        EnvDel a(0)
      End If
      If a(0) = "PATH" Then gHash.RemoveAll
    End If
  Next
End Sub

Sub PopTemps()
  RestoreTemps gTemps.Last
  gTemps.RemoveLast
End Sub

Sub RestoreLocals(d)
  Dim k, s
  For Each k In d.Keys
    s = d(k)
    If s(0) Then
      gVars(k) = s(1)
    ElseIf gVars.Exists(k) Then
      gVars.Remove k
    End If
    If s(2) Then
      gExp(k) = True
      If s(0) Then EnvSet k, s(1) Else EnvDel k
    ElseIf gExp.Exists(k) Then
      gExp.Remove k
      EnvDel k
    End If
  Next
End Sub

Sub PopFrame(fr)
  Dim o, i
  Set o = fr("open")
  For i = 0 To o.Count - 1
    o(i).CloseIt
  Next
  Set gIn = fr("in")
  Set gOut = fr("out")
  Set gErr = fr("err")
  If gFrames.Count > 0 Then gFrames.RemoveLast
End Sub

' After an error: drop every frame, local, argument list, subshell and temporary assignment.
Sub UnwindAll()
  Dim k, o, i, fr
  On Error Resume Next
  For k = gFrames.Count - 1 To 0 Step -1
    Set fr = gFrames(k)
    Set o = fr("open")
    For i = 0 To o.Count - 1
      o(i).CloseIt
    Next
  Next
  gFrames.Clear
  For k = gTemps.Count - 1 To 0 Step -1
    RestoreTemps gTemps(k)
  Next
  gTemps.Clear
  For k = gLocals.Count - 1 To 0 Step -1
    RestoreLocals gLocals(k)
  Next
  gLocals.Clear
  If gArgStack.Count > 0 Then Set gArgs = gArgStack(0)
  gArgStack.Clear
  If gSnaps.Count > 0 Then RestoreSnap gSnaps(0)
  gSnaps.Clear
  Set gIn = gConIn
  Set gOut = gConOut
  Set gErr = gConErr
  gFuncDepth = 0
  gLoopDepth = 0
  gSrcDepth = 0
  gCond = 0
  gCtl = 0
  gADepth = 0
  gAliasBusy.RemoveAll
  Err.Clear
End Sub

' ---------------------------------------------------------------- redirections

Sub SetFd(fd, o)
  Select Case fd
    Case 0
      If TypeName(o) = "Source" Then Set gIn = o
    Case 1
      If TypeName(o) = "Sink" Then Set gOut = o
    Case 2
      If TypeName(o) = "Sink" Then Set gErr = o
  End Select
End Sub

Function ApplyRedirs(redirs)
  Dim fr, i, r, fd, op, t, sk, src, opened
  Set fr = NewDict()
  Set fr("in") = gIn
  Set fr("out") = gOut
  Set fr("err") = gErr
  Set opened = New List
  Set fr("open") = opened
  gFrames.Add fr
  For i = 0 To redirs.Count - 1
    Set r = redirs(i)
    op = r("op")
    fd = r("fd")
    If fd < 0 Then
      If Left(op, 1) = "<" Then fd = 0 Else fd = 1
    End If
    Select Case op
      Case "<", "<>"
        t = ExpandStr(r("w"))
        Set src = OpenInFile(t)
        If src Is Nothing Then
          If op = "<>" Then
            Set sk = OpenOutFile(t, True)
            If Not sk Is Nothing Then sk.CloseIt
            Set src = NewSource("buf", "")
          Else
            gErr.W "ash: can't open '" & t & "': No such file or directory" & vbLf
            PopFrame fr
            Set ApplyRedirs = Nothing
            Exit Function
          End If
        End If
        SetFd fd, src
      Case "<<", "<<-"
        If r("quoted") Then t = r("body") Else t = ExpandHeredoc(r("body"))
        SetFd fd, NewSource("buf", t)
      Case ">", ">|", ">>"
        t = ExpandStr(r("w"))
        Set sk = OpenOutFile(t, op = ">>")
        If sk Is Nothing Then
          gErr.W "ash: can't create '" & t & "': " & gRedirErr & vbLf
          PopFrame fr
          Set ApplyRedirs = Nothing
          Exit Function
        End If
        opened.Add sk
        SetFd fd, sk
      Case ">&", "<&"
        t = ExpandStr(r("w"))
        Select Case t
          Case "-"
            If fd = 0 Then SetFd 0, NewSource("null", "") Else SetFd fd, NewSink("null")
          Case "0": SetFd fd, gIn
          Case "1": SetFd fd, gOut
          Case "2": SetFd fd, gErr
          Case Else
            gErr.W "ash: " & t & ": bad file descriptor" & vbLf
            PopFrame fr
            Set ApplyRedirs = Nothing
            Exit Function
        End Select
    End Select
  Next
  Set ApplyRedirs = fr
End Function

' ---------------------------------------------------------------- execution

Function ExecNode(n)
  Dim st, fr, rl
  If n("t") <> "simple" And n.Exists("redirs") Then
    Set rl = n("redirs")
    If rl.Count > 0 Then
      Set fr = ApplyRedirs(rl)
      If fr Is Nothing Then
        gStatus = 1
        ExecNode = 1
        Exit Function
      End If
      st = ExecCore(n)
      PopFrame fr
      gStatus = st
      ExecNode = st
      Exit Function
    End If
  End If
  st = ExecCore(n)
  gStatus = st
  ExecNode = st
End Function

Function ExecCore(n)
  Select Case n("t")
    Case "list": ExecCore = ExecList(n)
    Case "andor": ExecCore = ExecAndOr(n)
    Case "pipe": ExecCore = ExecPipe(n)
    Case "simple": ExecCore = ExecSimple(n)
    Case "if": ExecCore = ExecIf(n)
    Case "loop": ExecCore = ExecLoop(n)
    Case "for": ExecCore = ExecFor(n)
    Case "case": ExecCore = ExecCase(n)
    Case "brace": ExecCore = ExecNode(n("body"))
    Case "sub": ExecCore = RunInSubshell(n("body"))
    Case "func"
      Set gFuncs(n("name")) = n("body")
      ExecCore = 0
  End Select
End Function

Function ExecList(n)
  Dim items, i, st, it
  st = 0
  Set items = n("items")
  For i = 0 To items.Count - 1
    Set it = items(i)
    gEOk = False
    st = ExecNode(it("ao"))
    If it("bg") Then
      st = 0
      gStatus = 0
      gLastBg = ""
    End If
    If gCtl <> 0 Then Exit For
    If gOptE And st <> 0 And gCond = 0 And gEOk Then
      gCtl = CTL_EXIT
      gExitCode = st
      Exit For
    End If
  Next
  ExecList = st
End Function

Function ExecAndOr(n)
  Dim pipes, ops, i, st, k, lastIdx, p
  Set pipes = n("pipes")
  Set ops = n("ops")
  k = pipes.Count - 1
  If k > 0 Then gCond = gCond + 1
  st = ExecNode(pipes(0))
  If k > 0 Then gCond = gCond - 1
  lastIdx = 0
  i = 1
  Do While i <= k And gCtl = 0
    If (ops(i - 1) = "&&" And st = 0) Or (ops(i - 1) = "||" And st <> 0) Then
      If i < k Then gCond = gCond + 1
      st = ExecNode(pipes(i))
      If i < k Then gCond = gCond - 1
      lastIdx = i
    End If
    i = i + 1
  Loop
  Set p = pipes(k)
  gEOk = (lastIdx = k) And Not p("bang")
  ExecAndOr = st
End Function

Function ExecPipe(n)
  Dim cmds, st, i, so, si, buf
  Set cmds = n("cmds")
  If n("bang") Then gCond = gCond + 1
  If cmds.Count = 1 Then
    st = ExecNode(cmds(0))
  Else
    Set si = gIn
    Set so = gOut
    For i = 0 To cmds.Count - 1
      If i < cmds.Count - 1 Then
        Set buf = NewSink("buf")
        Set gOut = buf
      Else
        Set gOut = so
      End If
      st = RunInSubshell(cmds(i))
      If i < cmds.Count - 1 Then Set gIn = NewSource("buf", NormNL(buf.Text()))
    Next
    Set gIn = si
    Set gOut = so
  End If
  If n("bang") Then
    gCond = gCond - 1
    If st = 0 Then st = 1 Else st = 0
  End If
  ExecPipe = st
End Function

Function ExecIf(n)
  Dim i, st, conds, bodies
  Set conds = n("conds")
  Set bodies = n("bodies")
  For i = 0 To conds.Count - 1
    gCond = gCond + 1
    st = ExecNode(conds(i))
    gCond = gCond - 1
    If gCtl <> 0 Then
      ExecIf = st
      Exit Function
    End If
    If st = 0 Then
      ExecIf = ExecNode(bodies(i))
      Exit Function
    End If
  Next
  If n.Exists("else") Then ExecIf = ExecNode(n("else")) Else ExecIf = 0
End Function

Function LoopCtl()
  LoopCtl = False
  Select Case gCtl
    Case 0
    Case CTL_BRK
      gCtlN = gCtlN - 1
      If gCtlN <= 0 Then gCtl = 0
      LoopCtl = True
    Case CTL_CONT
      gCtlN = gCtlN - 1
      If gCtlN <= 0 Then gCtl = 0 Else LoopCtl = True
    Case Else
      LoopCtl = True
  End Select
End Function

Function ExecLoop(n)
  Dim st, cst
  st = 0
  gLoopDepth = gLoopDepth + 1
  Do
    gCond = gCond + 1
    cst = ExecNode(n("cond"))
    gCond = gCond - 1
    If LoopCtl() Then Exit Do
    If n("until") Then
      If cst = 0 Then Exit Do
    Else
      If cst <> 0 Then Exit Do
    End If
    st = ExecNode(n("body"))
    If LoopCtl() Then Exit Do
  Loop
  gLoopDepth = gLoopDepth - 1
  ExecLoop = st
End Function

Function ExecFor(n)
  Dim items, i, st
  If n("hasIn") Then Set items = ExpandFields(n("words")) Else Set items = gArgs.Copy()
  st = 0
  gLoopDepth = gLoopDepth + 1
  For i = 0 To items.Count - 1
    If Not SetVar(n("var"), items(i)) Then
      st = 1
      Exit For
    End If
    st = ExecNode(n("body"))
    If LoopCtl() Then Exit For
  Next
  gLoopDepth = gLoopDepth - 1
  ExecFor = st
End Function

Function ExecCase(n)
  Dim w, items, i, j, it, pats
  w = ExpandStr(n("w"))
  Set items = n("items")
  ExecCase = 0
  For i = 0 To items.Count - 1
    Set it = items(i)
    Set pats = it("pats")
    For j = 0 To pats.Count - 1
      If GlobMatch(w, ExpandPat(pats(j)), False) Then
        ExecCase = ExecNode(it("body"))
        Exit Function
      End If
    Next
  Next
End Function

Sub Trace(s)
  Dim p
  p = GetVar("PS4")
  If p = "" Then p = "+ "
  gErr.W p & s & vbLf
End Sub

Function IsSpecialBuiltin(nm)
  IsSpecialBuiltin = (InStr("|:|.|break|continue|eval|exec|exit|export|readonly|return|set|shift|times|trap|unset|", "|" & nm & "|") > 0)
End Function

Function IsBuiltin(nm)
  IsBuiltin = (InStr("|:|.|[|alias|break|cd|command|continue|echo|eval|exec|exit|export|false|getopts|hash|help|local|printf|pwd|read|readonly|return|set|shift|source|test|times|trap|true|type|umask|unalias|unset|wait|", "|" & nm & "|") > 0)
End Function

Function IsKeyword(nm)
  IsKeyword = (InStr("|!|{|}|case|do|done|elif|else|esac|fi|for|if|in|then|until|while|", "|" & nm & "|") > 0)
End Function

Function ExecSimple(n)
  Dim words, assigns, redirs, fields, i, j, a, nm, st, fr, special, names, vals, w0, nA, tr
  Set words = n("words")
  Set assigns = n("assigns")
  Set redirs = n("redirs")
  gSubstSt = -1
  If words.Count > 0 And gAliases.Count > 0 Then
    w0 = words(0)
    If gAliases.Exists(w0) And Not gAliasBusy.Exists(w0) Then
      ExecSimple = ExecAlias(n)
      Exit Function
    End If
  End If
  Set fields = ExpandFields(words)
  nA = assigns.Count
  If nA > 0 Then
    ReDim names(nA - 1)
    ReDim vals(nA - 1)
    For i = 0 To nA - 1
      a = assigns(i)
      j = InStr(a, "=")
      names(i) = Left(a, j - 1)
      vals(i) = ExpandStr(Mid(a, j + 1))
    Next
  End If
  If gOptX Then
    tr = ""
    For i = 0 To nA - 1
      tr = tr & names(i) & "=" & TraceWord(vals(i)) & " "
    Next
    For i = 0 To fields.Count - 1
      tr = tr & TraceWord(fields(i)) & " "
    Next
    If tr <> "" Then Trace Left(tr, Len(tr) - 1)
  End If
  If fields.Count = 0 Then
    st = 0
    fr = Empty
    If redirs.Count > 0 Then
      Set fr = ApplyRedirs(redirs)
      If fr Is Nothing Then st = 1
    End If
    If st = 0 Then
      For i = 0 To nA - 1
        If Not SetVar(names(i), vals(i)) Then st = 1
      Next
    End If
    If IsObject(fr) Then
      If Not fr Is Nothing Then PopFrame fr
    End If
    If st = 0 And gSubstSt >= 0 Then st = gSubstSt
    ExecSimple = st
    Exit Function
  End If
  nm = fields(0)
  special = IsSpecialBuiltin(nm)
  If nA > 0 Then
    If special Then
      For i = 0 To nA - 1
        SetVar names(i), vals(i)
      Next
    Else
      PushTemps names, vals
    End If
  End If
  If nm = "exec" And fields.Count = 1 Then
    st = 0
    If redirs.Count > 0 Then
      Set fr = ApplyRedirs(redirs)
      If fr Is Nothing Then st = 1 Else gFrames.RemoveLast
    End If
    ExecSimple = st
    Exit Function
  End If
  If redirs.Count > 0 Then
    Set fr = ApplyRedirs(redirs)
    If fr Is Nothing Then
      st = 1
    Else
      st = RunCommand(fields, False)
      PopFrame fr
    End If
  Else
    st = RunCommand(fields, False)
  End If
  If nA > 0 And Not special Then PopTemps
  ExecSimple = st
End Function

Function ExecAlias(n)
  Dim words, assigns, redirs, w0, txt, i, r, st
  Set words = n("words")
  Set assigns = n("assigns")
  Set redirs = n("redirs")
  w0 = words(0)
  txt = ""
  For i = 0 To assigns.Count - 1
    txt = txt & assigns(i) & " "
  Next
  txt = txt & gAliases(w0)
  For i = 1 To words.Count - 1
    txt = txt & " " & words(i)
  Next
  For i = 0 To redirs.Count - 1
    Set r = redirs(i)
    If r("op") <> "<<" And r("op") <> "<<-" Then
      If r("fd") >= 0 Then txt = txt & " " & r("fd") & r("op") & " " & r("w") Else txt = txt & " " & r("op") & " " & r("w")
    End If
  Next
  gAliasBusy(w0) = True
  st = RunString(txt, False)
  If gAliasBusy.Exists(w0) Then gAliasBusy.Remove w0
  ExecAlias = st
End Function

Function RunCommand(f, noFunc)
  Dim nm
  nm = f(0)
  If IsSpecialBuiltin(nm) Then
    RunCommand = RunBuiltin(nm, f)
    Exit Function
  End If
  If Not noFunc Then
    If gFuncs.Exists(nm) Then
      RunCommand = CallFunc(nm, f)
      Exit Function
    End If
  End If
  If IsBuiltin(nm) Then
    RunCommand = RunBuiltin(nm, f)
    Exit Function
  End If
  RunCommand = ExecExternal(f)
End Function

Function CallFunc(nm, f)
  Dim na, i, st, body
  Set na = New List
  For i = 1 To f.Count - 1
    na.Add f(i)
  Next
  gArgStack.Add gArgs
  Set gArgs = na
  gLocals.Add NewDict()
  gFuncDepth = gFuncDepth + 1
  Set body = gFuncs(nm)
  st = ExecNode(body)
  If gCtl = CTL_RET Then
    st = gCtlN
    gCtl = 0
  End If
  gFuncDepth = gFuncDepth - 1
  RestoreLocals gLocals.Last
  gLocals.RemoveLast
  Set gArgs = gArgStack.Last
  gArgStack.RemoveLast
  CallFunc = st
End Function

' ---------------------------------------------------------------- external commands

Function PathExts()
  Dim p
  p = GetVar("PATHEXT")
  If p = "" Then p = penv("PATHEXT")
  If p = "" Then p = ".COM;.EXE;.BAT;.CMD"
  PathExts = p
End Function

Function InPathExt(ext)
  InPathExt = (ext <> "" And InStr(";" & UCase(PathExts()) & ";", ";." & UCase(ext) & ";") > 0)
End Function

Function IsCmdInternal(nm)
  IsCmdInternal = (InStr("|assoc|call|cls|color|copy|date|del|dir|echo|erase|ftype|md|mkdir|mklink|move|path|pause|popd|prompt|pushd|rd|ren|rename|rmdir|start|time|title|type|ver|vol|", "|" & LCase(nm) & "|") > 0)
End Function

Function TryExts(base, explicit)
  Dim x
  TryExts = ""
  On Error Resume Next
  If fso.FileExists(base) And Not fso.FolderExists(base) Then
    If explicit Or InPathExt(fso.GetExtensionName(base)) Then
      TryExts = base
      Exit Function
    End If
  End If
  For Each x In Split(PathExts(), ";")
    If x <> "" Then
      If fso.FileExists(base & x) Then
        TryExts = base & x
        Exit Function
      End If
    End If
  Next
  Err.Clear
End Function

Function FindCommand(nm)
  Dim p, d, r
  If gHash.Exists(nm) Then
    r = gHash(nm)
    If Left(r, 1) = "@" Or fso.FileExists(r) Then
      FindCommand = r
      Exit Function
    End If
    gHash.Remove nm
  End If
  r = ""
  If InStr(nm, "/") > 0 Or InStr(nm, "\") > 0 Or InStr(nm, ":") > 0 Then
    On Error Resume Next
    p = fso.GetAbsolutePathName(Replace(nm, "/", "\"))
    If Err.Number = 0 Then r = TryExts(p, True)
    Err.Clear
    On Error GoTo 0
  Else
    For Each d In Split(GetVar("PATH"), ";")
      d = Replace(d, """", "")
      If d <> "" Then
        r = TryExts(d & "\" & nm, False)
        If r <> "" Then Exit For
      End If
    Next
    If r = "" And IsCmdInternal(nm) Then r = "@" & nm
    If r <> "" Then gHash(nm) = r
  End If
  FindCommand = r
End Function

Function IsShScript(path)
  Dim ext, ts, l
  IsShScript = False
  If Left(path, 1) = "@" Then Exit Function
  ext = LCase(fso.GetExtensionName(path))
  If ext = "sh" Then
    IsShScript = True
  ElseIf Not InPathExt(ext) Then
    On Error Resume Next
    Set ts = fso.OpenTextFile(path, 1, False, 0)
    l = ts.Read(2)
    ts.Close
    IsShScript = (l = "#!")
    Err.Clear
  End If
End Function

Function OutMode(sk)
  Select Case sk.kind
    Case "null": OutMode = "null"
    Case "con", "err": If gInteractive Then OutMode = "dev" Else OutMode = "pipe"
    Case Else: OutMode = "tmp"
  End Select
End Function

Function ExecExternal(f)
  Dim nm, path, cl, rd, i, tin, tout, terr, e, om, em, so, se, st, ln
  nm = f(0)
  path = FindCommand(nm)
  If path = "" Then
    gErr.W "ash: " & nm & ": not found" & vbLf
    ExecExternal = 127
    Exit Function
  End If
  If IsShScript(path) Then
    cl = "cscript //nologo " & QuoteArg(WScript.ScriptFullName) & " " & QuoteArg(path)
  ElseIf Left(path, 1) = "@" Then
    cl = Mid(path, 2)
  Else
    cl = QuoteArg(path)
  End If
  For i = 1 To f.Count - 1
    cl = cl & " " & QuoteArg(f(i))
  Next
  rd = ""
  tin = ""
  tout = ""
  terr = ""
  Select Case gIn.kind
    Case "buf"
      tin = TempPath()
      WriteTextFile tin, Replace(gIn.Rest(), vbLf, vbCrLf)
      rd = rd & " <" & QuoteArg(tin)
    Case "null"
      rd = rd & " <NUL"
    Case "con"
      If gInteractive Then rd = rd & " <CON"
  End Select
  Set so = gOut
  Set se = gErr
  om = OutMode(so)
  Select Case om
    Case "null": rd = rd & " >NUL"
    Case "dev": rd = rd & " >CON"
    Case "tmp"
      tout = TempPath()
      rd = rd & " >" & QuoteArg(tout)
  End Select
  If se Is so Then
    rd = rd & " 2>&1"
  Else
    em = OutMode(se)
    Select Case em
      Case "null": rd = rd & " 2>NUL"
      Case "dev": rd = rd & " 2>CON"
      Case Else
        terr = TempPath()
        rd = rd & " 2>" & QuoteArg(terr)
    End Select
  End If
  On Error Resume Next
  If rd <> "" Then cl = Mid(rd, 2) & " " & cl
  Set e = wshell.Exec("cmd /d /s /c """ & cl & """")
  If Err.Number <> 0 Then
    gErr.W "ash: " & nm & ": " & Err.Description & vbLf
    Err.Clear
    DelFile tin
    DelFile tout
    DelFile terr
    ExecExternal = 126
    Exit Function
  End If
  On Error GoTo 0
  e.StdIn.Close
  If om = "pipe" Then
    Do Until e.StdOut.AtEndOfStream
      ln = e.StdOut.ReadLine()
      If Right(ln, 1) = vbCr Then ln = Left(ln, Len(ln) - 1)
      so.W ln & vbLf
    Loop
  End If
  Do While e.Status = 0
    WScript.Sleep 5
  Loop
  If Not e.StdOut.AtEndOfStream Then so.W NormNL(e.StdOut.ReadAll())
  If Not e.StdErr.AtEndOfStream Then se.W NormNL(e.StdErr.ReadAll())
  st = e.ExitCode
  If tout <> "" Then so.W NormNL(ReadFileText(tout))
  If terr <> "" Then se.W NormNL(ReadFileText(terr))
  DelFile tin
  DelFile tout
  DelFile terr
  If st = 9009 Then st = 127
  ExecExternal = st
End Function

' ---------------------------------------------------------------- running text

Function RunString(text, isTop)
  Dim ps, node, r, st
  Set ps = NewParser(text)
  st = 0
  Do
    r = TryParse(ps, node)
    If r <> 0 Then
      If gScript <> "" And isTop Then
        gErr.W "ash: " & gScript & ": line " & gParseLine & ": syntax error: " & gParseMsg & vbLf
      Else
        gErr.W "ash: syntax error: " & gParseMsg & vbLf
      End If
      st = 2
      gStatus = 2
      If isTop And Not gInteractive Then
        gCtl = CTL_EXIT
        gExitCode = 2
      End If
      Exit Do
    End If
    If node Is Nothing Then Exit Do
    If isTop Then st = ExecTop(node) Else st = ExecNode(node)
    If gCtl <> 0 Then Exit Do
  Loop
  RunString = st
End Function

Function ExecTop(node)
  Dim st, num, desc
  On Error Resume Next
  st = ExecNode(node)
  num = Err.Number
  desc = Err.Description
  Err.Clear
  On Error GoTo 0
  If num <> 0 Then
    If num <> E_EXP Then gConErr.W "ash: " & desc & vbLf
    UnwindAll
    st = 2
    If Not gInteractive Then
      gCtl = CTL_EXIT
      gExitCode = 2
    End If
  End If
  gStatus = st
  ExecTop = st
End Function

' ---------------------------------------------------------------- builtins

Function BErr(nm, msg, code)
  gErr.W "ash: " & nm & ": " & msg & vbLf
  BErr = code
End Function

Function RunBuiltin(nm, a)
  Select Case nm
    Case ":", "true": RunBuiltin = 0
    Case "false": RunBuiltin = 1
    Case "echo": RunBuiltin = B_echo(a)
    Case "printf": RunBuiltin = B_printf(a)
    Case "cd": RunBuiltin = B_cd(a)
    Case "pwd"
      gOut.W wshell.CurrentDirectory & vbLf
      RunBuiltin = 0
    Case "export": RunBuiltin = B_export(a, False)
    Case "readonly": RunBuiltin = B_export(a, True)
    Case "unset": RunBuiltin = B_unset(a)
    Case "set": RunBuiltin = B_set(a)
    Case "shift": RunBuiltin = B_shift(a)
    Case "exit"
      gCtl = CTL_EXIT
      gExitCode = NumArg(a, gStatus) And 255
      RunBuiltin = gExitCode
    Case "return"
      gCtl = CTL_RET
      gCtlN = NumArg(a, gStatus) And 255
      RunBuiltin = gCtlN
    Case "break", "continue": RunBuiltin = B_break(a, nm)
    Case "eval": RunBuiltin = RunString(a.JoinFrom(1, " "), False)
    Case ".", "source": RunBuiltin = B_source(a)
    Case "test": RunBuiltin = B_test(a, False)
    Case "[": RunBuiltin = B_test(a, True)
    Case "read": RunBuiltin = B_read(a)
    Case "local": RunBuiltin = B_local(a)
    Case "type": RunBuiltin = B_type(a)
    Case "command": RunBuiltin = B_command(a)
    Case "alias": RunBuiltin = B_alias(a)
    Case "unalias": RunBuiltin = B_unalias(a)
    Case "getopts": RunBuiltin = B_getopts(a)
    Case "trap": RunBuiltin = B_trap(a)
    Case "exec": RunBuiltin = B_exec(a)
    Case "hash"
      If a.Count > 1 Then
        If a(1) = "-r" Then gHash.RemoveAll
      End If
      RunBuiltin = 0
    Case "umask"
      If a.Count = 1 Then gOut.W "0022" & vbLf
      RunBuiltin = 0
    Case "wait": RunBuiltin = 0
    Case "times"
      gOut.W "0m0.000s 0m0.000s" & vbLf & "0m0.000s 0m0.000s" & vbLf
      RunBuiltin = 0
    Case "help": RunBuiltin = B_help()
    Case Else: RunBuiltin = 127
  End Select
End Function

Function NumArg(a, dflt)
  Dim ok, v
  NumArg = dflt
  If a.Count > 1 Then
    v = ParseInt(a(1), ok)
    If ok Then NumArg = CLng(v) Else gErr.W "ash: " & a(0) & ": illegal number: " & a(1) & vbLf: NumArg = 2
  End If
End Function

' Decodes the escape at s(i); returns the text and moves i. \c sets gStop.
Function EscAt(s, i)
  Dim d, j, v, k
  d = Mid(s, i + 1, 1)
  i = i + 2
  Select Case d
    Case "n": EscAt = vbLf
    Case "t": EscAt = vbTab
    Case "r": EscAt = vbCr
    Case "a": EscAt = Chr(7)
    Case "b": EscAt = Chr(8)
    Case "f": EscAt = Chr(12)
    Case "v": EscAt = Chr(11)
    Case "e": EscAt = Chr(27)
    Case "\": EscAt = "\"
    Case """": EscAt = """"
    Case "'": EscAt = "'"
    Case "c"
      EscAt = ""
      gStop = True
    Case "0", "1", "2", "3", "4", "5", "6", "7"
      v = 0
      j = i - 1
      k = 0
      If d = "0" Then
        j = i
        k = 0
      End If
      Do While k < 3 And j <= Len(s)
        If InStr("01234567", Mid(s, j, 1)) = 0 Or Mid(s, j, 1) = "" Then Exit Do
        v = v * 8 + CInt(Mid(s, j, 1))
        j = j + 1
        k = k + 1
      Loop
      i = j
      EscAt = Chr(v And 255)
    Case ""
      EscAt = "\"
      i = i - 1
    Case Else
      EscAt = "\" & d
  End Select
End Function

Function Unescape(s)
  Dim i, r, c
  r = ""
  i = 1
  Do While i <= Len(s)
    c = Mid(s, i, 1)
    If c = "\" Then
      r = r & EscAt(s, i)
      If gStop Then Exit Do
    Else
      r = r & c
      i = i + 1
    End If
  Loop
  Unescape = r
End Function

Function B_echo(a)
  Dim i, s, nl, esc, k, ok, out
  nl = True
  esc = False
  i = 1
  Do While i < a.Count
    s = a(i)
    If Len(s) < 2 Or Left(s, 1) <> "-" Then Exit Do
    ok = True
    For k = 2 To Len(s)
      If InStr("neE", Mid(s, k, 1)) = 0 Then ok = False
    Next
    If Not ok Then Exit Do
    For k = 2 To Len(s)
      Select Case Mid(s, k, 1)
        Case "n": nl = False
        Case "e": esc = True
        Case "E": esc = False
      End Select
    Next
    i = i + 1
  Loop
  out = a.JoinFrom(i, " ")
  If esc Then
    gStop = False
    out = Unescape(out)
    If gStop Then nl = False
    gStop = False
  End If
  If nl Then out = out & vbLf
  gOut.W out
  B_echo = 0
End Function

Function PfNext()
  If gPfIdx < gPfArgs.Count Then
    PfNext = gPfArgs(gPfIdx)
    gPfIdx = gPfIdx + 1
  Else
    PfNext = ""
  End If
End Function

Function PfNum(s)
  Dim ok, v
  If s = "" Then
    PfNum = 0
  ElseIf Left(s, 1) = "'" Or Left(s, 1) = """" Then
    If Len(s) > 1 Then PfNum = AscW(Mid(s, 2, 1)) Else PfNum = 0
  Else
    v = ParseInt(s, ok)
    If Not ok Then v = ParseDec(s, ok)
    If Not ok Then
      gErr.W "ash: printf: " & s & ": invalid number" & vbLf
      gPfErr = True
      v = 0
    End If
    PfNum = v
  End If
End Function

Function FmtFloat(v, p)
  Dim av, m, t, ip, fr, s
  av = Abs(v)
  m = 10 ^ p
  t = Int(av * m + 0.5)
  ip = Int(t / m)
  fr = t - ip * m
  s = FmtNum(ip)
  If p > 0 Then s = s & "." & Right(String(p, "0") & FmtNum(fr), p)
  If v < 0 And t <> 0 Then s = "-" & s
  FmtFloat = s
End Function

Function PfOnce(fmt)
  Dim r, i, n, c, j, flags, width, prec, hasPrec, conv, s, v, num, sign
  r = ""
  i = 1
  n = Len(fmt)
  Do While i <= n
    c = Mid(fmt, i, 1)
    If c = "\" Then
      r = r & EscAt(fmt, i)
      If gStop Then Exit Do
    ElseIf c = "%" Then
      If Mid(fmt, i + 1, 1) = "%" Then
        r = r & "%"
        i = i + 2
      Else
        j = i + 1
        flags = ""
        Do While j <= n And InStr("-+ 0#", Mid(fmt, j, 1)) > 0
          flags = flags & Mid(fmt, j, 1)
          j = j + 1
        Loop
        width = 0
        If Mid(fmt, j, 1) = "*" Then
          width = PfNum(PfNext())
          If width < 0 Then
            flags = flags & "-"
            width = -width
          End If
          j = j + 1
        Else
          Do While IsDigit(Mid(fmt, j, 1))
            width = width * 10 + CInt(Mid(fmt, j, 1))
            j = j + 1
          Loop
        End If
        hasPrec = False
        prec = 0
        If Mid(fmt, j, 1) = "." Then
          hasPrec = True
          j = j + 1
          If Mid(fmt, j, 1) = "*" Then
            prec = PfNum(PfNext())
            j = j + 1
          Else
            Do While IsDigit(Mid(fmt, j, 1))
              prec = prec * 10 + CInt(Mid(fmt, j, 1))
              j = j + 1
            Loop
          End If
        End If
        conv = Mid(fmt, j, 1)
        i = j + 1
        num = False
        Select Case conv
          Case "s"
            s = PfNext()
            If hasPrec Then s = Left(s, prec)
          Case "b"
            s = Unescape(PfNext())
          Case "c"
            s = Left(PfNext(), 1)
          Case "d", "i", "u"
            v = Fix(PfNum(PfNext()))
            s = FmtNum(Abs(v))
            If hasPrec Then
              If Len(s) < prec Then s = String(prec - Len(s), "0") & s
            End If
            sign = ""
            If v < 0 Then
              sign = "-"
            ElseIf InStr(flags, "+") > 0 Then
              sign = "+"
            ElseIf InStr(flags, " ") > 0 Then
              sign = " "
            End If
            s = sign & s
            num = True
          Case "o", "x", "X"
            v = Fix(PfNum(PfNext()))
            If conv = "o" Then s = Oct(CLng(v)) Else s = Hex(CLng(v))
            If conv = "x" Then s = LCase(s)
            If InStr(flags, "#") > 0 And v <> 0 Then
              If conv = "o" Then s = "0" & s Else s = "0" & conv & s
            End If
            num = True
          Case "f", "F", "e", "E", "g", "G"
            v = PfNum(PfNext())
            If hasPrec Then s = FmtFloat(v, prec) Else s = FmtFloat(v, 6)
            If v >= 0 And InStr(flags, "+") > 0 Then s = "+" & s
            num = True
          Case Else
            s = "%" & conv
        End Select
        If Len(s) < width Then
          If InStr(flags, "-") > 0 Then
            s = s & Space(width - Len(s))
          ElseIf InStr(flags, "0") > 0 And num Then
            If Left(s, 1) = "-" Or Left(s, 1) = "+" Or Left(s, 1) = " " Then
              s = Left(s, 1) & String(width - Len(s), "0") & Mid(s, 2)
            Else
              s = String(width - Len(s), "0") & s
            End If
          Else
            s = Space(width - Len(s)) & s
          End If
        End If
        r = r & s
        If gStop Then Exit Do
      End If
    Else
      r = r & c
      i = i + 1
    End If
  Loop
  PfOnce = r
End Function

Function B_printf(a)
  Dim fmt, used
  If a.Count < 2 Then
    B_printf = BErr("printf", "usage: printf FORMAT [ARGUMENT]...", 2)
    Exit Function
  End If
  fmt = a(1)
  Set gPfArgs = a
  gPfIdx = 2
  gPfErr = False
  gStop = False
  Do
    used = gPfIdx
    gOut.W PfOnce(fmt)
    If gStop Or gPfIdx >= a.Count Or gPfIdx = used Then Exit Do
  Loop
  gStop = False
  If gPfErr Then B_printf = 1 Else B_printf = 0
End Function

Function B_cd(a)
  Dim t, np, show, old
  show = False
  t = ""
  If a.Count > 1 Then t = a(1)
  If t = "-L" Or t = "-P" Then
    If a.Count > 2 Then t = a(2) Else t = ""
  End If
  If t = "" Then
    t = GetVar("HOME")
    If t = "" Then
      B_cd = BErr("cd", "HOME not set", 1)
      Exit Function
    End If
  ElseIf t = "-" Then
    t = GetVar("OLDPWD")
    If t = "" Then
      B_cd = BErr("cd", "OLDPWD not set", 1)
      Exit Function
    End If
    show = True
  End If
  If Not fso.FolderExists(t) Then
    B_cd = BErr("cd", "can't cd to " & t, 1)
    Exit Function
  End If
  old = wshell.CurrentDirectory
  On Error Resume Next
  np = fso.GetAbsolutePathName(t)
  wshell.CurrentDirectory = np
  If Err.Number <> 0 Then
    Err.Clear
    B_cd = BErr("cd", "can't cd to " & t, 1)
    Exit Function
  End If
  On Error GoTo 0
  SetVar "OLDPWD", old
  SetVar "PWD", wshell.CurrentDirectory
  If show Then gOut.W wshell.CurrentDirectory & vbLf
  B_cd = 0
End Function

Function B_export(a, ro)
  Dim i, s, j, nm, k, l, word, d
  If ro Then
    word = "readonly"
    Set d = gRO
  Else
    word = "export"
    Set d = gExp
  End If
  If a.Count = 1 Or (a.Count = 2 And a(a.Count - 1) = "-p") Then
    Set l = SortedKeys(d)
    For k = 0 To l.Count - 1
      If gVars.Exists(l(k)) Then gOut.W word & " " & l(k) & "=" & ShQuote(gVars(l(k))) & vbLf Else gOut.W word & " " & l(k) & vbLf
    Next
    B_export = 0
    Exit Function
  End If
  B_export = 0
  For i = 1 To a.Count - 1
    s = a(i)
    If s <> "-p" Then
      j = InStr(s, "=")
      If j > 0 Then nm = Left(s, j - 1) Else nm = s
      If Not IsName(nm) Then
        B_export = BErr(word, nm & ": bad variable name", 1)
      Else
        If j > 0 Then
          If Not SetVar(nm, Mid(s, j + 1)) Then B_export = 1
        End If
        If ro Then gRO(nm) = True Else ExportVar nm
      End If
    End If
  Next
End Function

Function B_unset(a)
  Dim i, fn, s
  fn = False
  B_unset = 0
  For i = 1 To a.Count - 1
    s = a(i)
    If s = "-f" Then
      fn = True
    ElseIf s = "-v" Then
      fn = False
    ElseIf fn Then
      If gFuncs.Exists(s) Then gFuncs.Remove s
    Else
      If Not UnsetVar(s) Then B_unset = 1
    End If
  Next
End Function

Function SetOpt(c, onv)
  SetOpt = True
  Select Case c
    Case "e", "errexit": gOptE = onv
    Case "u", "nounset": gOptU = onv
    Case "x", "xtrace": gOptX = onv
    Case "f", "noglob": gOptF = onv
    Case "v", "n", "a", "b", "C", "h", "m", "verbose", "noexec", "allexport", "notify", "noclobber", "monitor", "vi", "emacs", "ignoreeof", "pipefail"
    Case Else: SetOpt = False
  End Select
End Function

Function B_set(a)
  Dim i, s, onv, k, l, na, j
  If a.Count = 1 Then
    Set l = SortedKeys(gVars)
    For k = 0 To l.Count - 1
      gOut.W l(k) & "=" & ShQuote(gVars(l(k))) & vbLf
    Next
    B_set = 0
    Exit Function
  End If
  i = 1
  Do While i < a.Count
    s = a(i)
    If s = "--" Or s = "-" Then
      i = i + 1
      Exit Do
    End If
    If (Left(s, 1) = "-" Or Left(s, 1) = "+") And Len(s) > 1 Then
      onv = (Left(s, 1) = "-")
      If Mid(s, 2) = "o" Then
        If i + 1 < a.Count Then
          If Not SetOpt(a(i + 1), onv) Then
            B_set = BErr("set", "illegal option -o " & a(i + 1), 2)
            Exit Function
          End If
          i = i + 2
        Else
          gOut.W "errexit " & IIf(gOptE, "on", "off") & vbLf & "noglob " & IIf(gOptF, "on", "off") & vbLf
          gOut.W "nounset " & IIf(gOptU, "on", "off") & vbLf & "xtrace " & IIf(gOptX, "on", "off") & vbLf
          i = i + 1
        End If
      Else
        For k = 2 To Len(s)
          If Not SetOpt(Mid(s, k, 1), onv) Then
            B_set = BErr("set", "illegal option " & Left(s, 1) & Mid(s, k, 1), 2)
            Exit Function
          End If
        Next
        i = i + 1
      End If
    Else
      Exit Do
    End If
  Loop
  If i < a.Count Or (i = a.Count And (a(i - 1) = "--" Or a(i - 1) = "-")) Then
    Set na = New List
    For j = i To a.Count - 1
      na.Add a(j)
    Next
    Set gArgs = na
  End If
  B_set = 0
End Function

Function B_shift(a)
  Dim n, na, i
  n = NumArg(a, 1)
  If n > gArgs.Count Or n < 0 Then
    B_shift = BErr("shift", "can't shift that many", 1)
    Exit Function
  End If
  Set na = New List
  For i = n To gArgs.Count - 1
    na.Add gArgs(i)
  Next
  Set gArgs = na
  B_shift = 0
End Function

Function B_break(a, nm)
  Dim n
  n = NumArg(a, 1)
  If n < 1 Then
    B_break = BErr(nm, "illegal number: " & n, 1)
    Exit Function
  End If
  If gLoopDepth = 0 Then
    B_break = 0
    Exit Function
  End If
  If n > gLoopDepth Then n = gLoopDepth
  If nm = "break" Then gCtl = CTL_BRK Else gCtl = CTL_CONT
  gCtlN = n
  B_break = 0
End Function

Function B_source(a)
  Dim f, p, d, text, na, i, st, saved
  If a.Count < 2 Then
    B_source = BErr(a(0), "filename argument required", 2)
    Exit Function
  End If
  f = a(1)
  p = ""
  If InStr(f, "/") > 0 Or InStr(f, "\") > 0 Then
    If fso.FileExists(f) Then p = f
  Else
    For Each d In Split(GetVar("PATH"), ";")
      If d <> "" Then
        If fso.FileExists(d & "\" & f) Then
          p = d & "\" & f
          Exit For
        End If
      End If
    Next
    If p = "" And fso.FileExists(f) Then p = f
  End If
  If p = "" Then
    B_source = BErr(a(0), "can't open '" & f & "'", 1)
    Exit Function
  End If
  text = NormNL(ReadFileText(p))
  If Left(text, 3) = Chr(239) & Chr(187) & Chr(191) Then text = Mid(text, 4)
  saved = (a.Count > 2)
  If saved Then
    Set na = New List
    For i = 2 To a.Count - 1
      na.Add a(i)
    Next
    gArgStack.Add gArgs
    Set gArgs = na
  End If
  gSrcDepth = gSrcDepth + 1
  st = RunString(text, False)
  gSrcDepth = gSrcDepth - 1
  If gCtl = CTL_RET Then
    st = gCtlN
    gCtl = 0
  End If
  If saved Then
    Set gArgs = gArgStack.Last
    gArgStack.RemoveLast
  End If
  B_source = st
End Function

' test / [
Function IsUnOp(s)
  IsUnOp = (InStr("|-e|-f|-d|-s|-r|-w|-x|-n|-z|-L|-h|-p|-c|-b|-S|-t|-g|-u|-k|-O|-G|", "|" & s & "|") > 0)
End Function

Function IsBinOp(s)
  IsBinOp = (InStr("|=|==|!=|<|>|-eq|-ne|-lt|-le|-gt|-ge|-nt|-ot|-ef|", "|" & s & "|") > 0)
End Function

Function TArg(k)
  If k < gTArgs.Count Then TArg = gTArgs(k) Else TArg = ""
End Function

Function TInt(s, ok)
  Dim v
  v = 0
  ok = reInt.Test(Trim(s))
  If ok Then v = CDbl(Trim(s)) Else gErr.W "ash: test: " & s & ": integer expected" & vbLf: gTErr = True
  TInt = v
End Function

Function TUnary(op, x)
  Dim f, ext
  TUnary = False
  On Error Resume Next
  Select Case op
    Case "-n": TUnary = (x <> "")
    Case "-z": TUnary = (x = "")
    Case "-e": TUnary = (fso.FileExists(x) Or fso.FolderExists(x))
    Case "-f": TUnary = fso.FileExists(x)
    Case "-d": TUnary = fso.FolderExists(x)
    Case "-s"
      If fso.FileExists(x) Then
        TUnary = (fso.GetFile(x).Size > 0)
      ElseIf fso.FolderExists(x) Then
        TUnary = True
      End If
    Case "-r": TUnary = (fso.FileExists(x) Or fso.FolderExists(x))
    Case "-w"
      If fso.FileExists(x) Then
        TUnary = ((fso.GetFile(x).Attributes And 1) = 0)
      ElseIf fso.FolderExists(x) Then
        TUnary = True
      End If
    Case "-x"
      If fso.FolderExists(x) Then
        TUnary = True
      ElseIf fso.FileExists(x) Then
        ext = fso.GetExtensionName(x)
        TUnary = (InPathExt(ext) Or LCase(ext) = "sh")
      End If
    Case Else: TUnary = False
  End Select
  Err.Clear
End Function

Function TBinary(l, op, r)
  Dim a, b, ok1, ok2
  TBinary = False
  Select Case op
    Case "=", "==": TBinary = (l = r)
    Case "!=": TBinary = (l <> r)
    Case "<": TBinary = (StrComp(l, r, vbBinaryCompare) < 0)
    Case ">": TBinary = (StrComp(l, r, vbBinaryCompare) > 0)
    Case "-nt", "-ot"
      On Error Resume Next
      a = fso.GetFile(l).DateLastModified
      b = fso.GetFile(r).DateLastModified
      If Err.Number = 0 Then
        If op = "-nt" Then TBinary = (a > b) Else TBinary = (a < b)
      End If
      Err.Clear
    Case "-ef"
      On Error Resume Next
      TBinary = (LCase(fso.GetAbsolutePathName(l)) = LCase(fso.GetAbsolutePathName(r))) And (fso.FileExists(l) Or fso.FolderExists(l))
      Err.Clear
    Case Else
      a = TInt(l, ok1)
      b = TInt(r, ok2)
      If ok1 And ok2 Then
        Select Case op
          Case "-eq": TBinary = (a = b)
          Case "-ne": TBinary = (a <> b)
          Case "-lt": TBinary = (a < b)
          Case "-le": TBinary = (a <= b)
          Case "-gt": TBinary = (a > b)
          Case "-ge": TBinary = (a >= b)
        End Select
      End If
  End Select
End Function

Function TOr()
  Dim r
  r = TAnd()
  Do While TArg(gTPos) = "-o" And gTPos < gTArgs.Count
    gTPos = gTPos + 1
    If TAnd() Then r = True
  Loop
  TOr = r
End Function

Function TAnd()
  Dim r
  r = TNot()
  Do While TArg(gTPos) = "-a" And gTPos < gTArgs.Count
    gTPos = gTPos + 1
    If Not TNot() Then r = False
  Loop
  TAnd = r
End Function

Function TNot()
  If TArg(gTPos) = "!" And gTPos + 1 < gTArgs.Count Then
    gTPos = gTPos + 1
    TNot = Not TNot()
  Else
    TNot = TPrim()
  End If
End Function

Function TPrim()
  Dim t, r
  If gTPos >= gTArgs.Count Then
    gErr.W "ash: test: argument expected" & vbLf
    gTErr = True
    TPrim = False
    Exit Function
  End If
  t = TArg(gTPos)
  If gTPos + 2 < gTArgs.Count And IsBinOp(TArg(gTPos + 1)) Then
    TPrim = TBinary(t, TArg(gTPos + 1), TArg(gTPos + 2))
    gTPos = gTPos + 3
  ElseIf t = "(" And gTPos + 1 < gTArgs.Count Then
    gTPos = gTPos + 1
    r = TOr()
    If TArg(gTPos) <> ")" Then
      gErr.W "ash: test: missing )" & vbLf
      gTErr = True
    End If
    gTPos = gTPos + 1
    TPrim = r
  ElseIf IsUnOp(t) And gTPos + 1 < gTArgs.Count Then
    TPrim = TUnary(t, TArg(gTPos + 1))
    gTPos = gTPos + 2
  Else
    TPrim = (t <> "")
    gTPos = gTPos + 1
  End If
End Function

Function B_test(a, br)
  Dim args, i, r, n
  Set args = New List
  For i = 1 To a.Count - 1
    args.Add a(i)
  Next
  If br Then
    If args.Count = 0 Then
      B_test = BErr("[", "missing ]", 2)
      Exit Function
    End If
    If args.Last <> "]" Then
      B_test = BErr("[", "missing ]", 2)
      Exit Function
    End If
    args.RemoveLast
  End If
  Set gTArgs = args
  gTPos = 0
  gTErr = False
  n = args.Count
  If n = 0 Then
    B_test = 1
    Exit Function
  End If
  If n = 3 And IsBinOp(args(1)) Then
    r = TBinary(args(0), args(1), args(2))
    gTPos = 3
  ElseIf n = 4 And args(0) = "!" And IsBinOp(args(2)) Then
    r = Not TBinary(args(1), args(2), args(3))
    gTPos = 4
  ElseIf n = 2 And args(0) = "!" Then
    r = (args(1) = "")
    gTPos = 2
  Else
    r = TOr()
  End If
  If gTPos < n And Not gTErr Then
    gErr.W "ash: test: " & TArg(gTPos) & ": unexpected operator" & vbLf
    gTErr = True
  End If
  If gTErr Then
    B_test = 2
  ElseIf r Then
    B_test = 0
  Else
    B_test = 1
  End If
End Function

Function IsIfsWs(c, ifs)
  IsIfsWs = (InStr(ifs, c) > 0 And (c = " " Or c = vbTab Or c = vbLf))
End Function

Function B_read(a)
  Dim i, raw, prompt, names, ln, more, ok, ifs, k, p, n, v, startP, c, s
  raw = False
  prompt = ""
  i = 1
  Do While i < a.Count
    s = a(i)
    If s = "-r" Then
      raw = True
    ElseIf s = "-p" Then
      i = i + 1
      If i < a.Count Then prompt = a(i)
    ElseIf s = "--" Then
      i = i + 1
      Exit Do
    ElseIf Left(s, 1) = "-" And Len(s) > 1 Then
      B_read = BErr("read", "illegal option " & s, 2)
      Exit Function
    Else
      Exit Do
    End If
    i = i + 1
  Loop
  Set names = New List
  For k = i To a.Count - 1
    names.Add a(k)
  Next
  If names.Count = 0 Then names.Add "REPLY"
  If prompt <> "" Then gErr.W prompt
  ok = gIn.ReadLine(ln)
  If ok And Not raw Then
    Do While Right(ln, 1) = "\" And (Len(ln) - Len(RTrimCh(ln, "\"))) Mod 2 = 1
      ln = Left(ln, Len(ln) - 1)
      If Not gIn.ReadLine(more) Then Exit Do
      ln = ln & more
    Loop
    s = ""
    k = 1
    Do While k <= Len(ln)
      c = Mid(ln, k, 1)
      If c = "\" Then
        s = s & Mid(ln, k + 1, 1)
        k = k + 2
      Else
        s = s & c
        k = k + 1
      End If
    Loop
    ln = s
  End If
  ifs = GetIFS()
  p = 1
  n = Len(ln)
  For k = 0 To names.Count - 1
    Do While p <= n
      If Not IsIfsWs(Mid(ln, p, 1), ifs) Then Exit Do
      p = p + 1
    Loop
    If k = names.Count - 1 Then
      v = Mid(ln, p)
      Do While Len(v) > 0
        If Not IsIfsWs(Right(v, 1), ifs) Then Exit Do
        v = Left(v, Len(v) - 1)
      Loop
      If names.Count = 1 And names(0) = "REPLY" And a.Count - i = 0 Then v = ln
    Else
      startP = p
      Do While p <= n
        If InStr(ifs, Mid(ln, p, 1)) > 0 Then Exit Do
        p = p + 1
      Loop
      v = Mid(ln, startP, p - startP)
      If p <= n Then
        If Not IsIfsWs(Mid(ln, p, 1), ifs) Then
          p = p + 1
        Else
          Do While p <= n
            If Not IsIfsWs(Mid(ln, p, 1), ifs) Then Exit Do
            p = p + 1
          Loop
          If p <= n Then
            If InStr(ifs, Mid(ln, p, 1)) > 0 Then p = p + 1
          End If
        End If
      End If
    End If
    If Not IsName(names(k)) Then
      B_read = BErr("read", names(k) & ": bad variable name", 2)
      Exit Function
    End If
    SetVar names(k), v
  Next
  If ok Then B_read = 0 Else B_read = 1
End Function

Function RTrimCh(s, ch)
  Dim r
  r = s
  Do While Right(r, 1) = ch
    r = Left(r, Len(r) - 1)
  Loop
  RTrimCh = r
End Function

Function B_local(a)
  Dim top, i, s, j, nm
  If gLocals.Count = 0 Then
    B_local = BErr("local", "not in a function", 2)
    Exit Function
  End If
  Set top = gLocals.Last
  B_local = 0
  For i = 1 To a.Count - 1
    s = a(i)
    j = InStr(s, "=")
    If j > 0 Then nm = Left(s, j - 1) Else nm = s
    If Not IsName(nm) Then
      B_local = BErr("local", nm & ": bad variable name", 2)
    Else
      If Not top.Exists(nm) Then top(nm) = Array(gVars.Exists(nm), GetVar(nm), gExp.Exists(nm))
      If j > 0 Then SetVar nm, Mid(s, j + 1)
    End If
  Next
End Function

Function DescribeCmd(nm, verbose)
  Dim p
  If gAliases.Exists(nm) Then
    If verbose Then DescribeCmd = nm & " is an alias for " & gAliases(nm) Else DescribeCmd = "alias " & nm & "=" & ShQuote(gAliases(nm))
  ElseIf IsKeyword(nm) Then
    If verbose Then DescribeCmd = nm & " is a shell keyword" Else DescribeCmd = nm
  ElseIf IsSpecialBuiltin(nm) Then
    If verbose Then DescribeCmd = nm & " is a special shell builtin" Else DescribeCmd = nm
  ElseIf gFuncs.Exists(nm) Then
    If verbose Then DescribeCmd = nm & " is a function" Else DescribeCmd = nm
  ElseIf IsBuiltin(nm) Then
    If verbose Then DescribeCmd = nm & " is a shell builtin" Else DescribeCmd = nm
  Else
    p = FindCommand(nm)
    If p = "" Then
      DescribeCmd = ""
    ElseIf Left(p, 1) = "@" Then
      If verbose Then DescribeCmd = nm & " is a cmd.exe command" Else DescribeCmd = nm
    Else
      If verbose Then DescribeCmd = nm & " is " & p Else DescribeCmd = p
    End If
  End If
End Function

Function B_type(a)
  Dim i, d
  B_type = 0
  For i = 1 To a.Count - 1
    d = DescribeCmd(a(i), True)
    If d = "" Then
      gErr.W a(i) & ": not found" & vbLf
      B_type = 1
    Else
      gOut.W d & vbLf
    End If
  Next
End Function

Function B_command(a)
  Dim i, mode, f, d
  mode = ""
  i = 1
  Do While i < a.Count
    If a(i) = "-v" Then
      mode = "v"
    ElseIf a(i) = "-V" Then
      mode = "V"
    ElseIf a(i) = "-p" Then
    ElseIf a(i) = "--" Then
      i = i + 1
      Exit Do
    Else
      Exit Do
    End If
    i = i + 1
  Loop
  If i >= a.Count Then
    B_command = 0
    Exit Function
  End If
  If mode <> "" Then
    d = DescribeCmd(a(i), mode = "V")
    If d = "" Then
      If mode = "V" Then gErr.W a(i) & ": not found" & vbLf
      B_command = 1
    Else
      gOut.W d & vbLf
      B_command = 0
    End If
    Exit Function
  End If
  Set f = New List
  Do While i < a.Count
    f.Add a(i)
    i = i + 1
  Loop
  B_command = RunCommand(f, True)
End Function

Function B_alias(a)
  Dim i, s, j, l, k
  B_alias = 0
  If a.Count = 1 Then
    Set l = SortedKeys(gAliases)
    For k = 0 To l.Count - 1
      gOut.W l(k) & "=" & ShQuote(gAliases(l(k))) & vbLf
    Next
    Exit Function
  End If
  For i = 1 To a.Count - 1
    s = a(i)
    j = InStr(s, "=")
    If j > 1 Then
      gAliases(Left(s, j - 1)) = Mid(s, j + 1)
    ElseIf gAliases.Exists(s) Then
      gOut.W s & "=" & ShQuote(gAliases(s)) & vbLf
    Else
      B_alias = BErr("alias", s & " not found", 1)
    End If
  Next
End Function

Function B_unalias(a)
  Dim i
  B_unalias = 0
  For i = 1 To a.Count - 1
    If a(i) = "-a" Then
      gAliases.RemoveAll
    ElseIf gAliases.Exists(a(i)) Then
      gAliases.Remove a(i)
    Else
      B_unalias = BErr("unalias", a(i) & " not found", 1)
    End If
  Next
End Function

Function B_getopts(a)
  Dim os, nm, args, i, idx, arg, c, p, silent, ok
  If a.Count < 3 Then
    B_getopts = BErr("getopts", "usage: getopts OPTSTRING NAME [ARG]...", 2)
    Exit Function
  End If
  os = a(1)
  nm = a(2)
  If a.Count > 3 Then
    Set args = New List
    For i = 3 To a.Count - 1
      args.Add a(i)
    Next
  Else
    Set args = gArgs
  End If
  idx = ParseInt(GetVar("OPTIND"), ok)
  If Not ok Or idx < 1 Then idx = 1
  If idx <> gOptLast Then gOptSub = 1
  silent = (Left(os, 1) = ":")
  B_getopts = 0
  If idx > args.Count Then
    SetVar nm, "?"
    B_getopts = 1
    Exit Function
  End If
  arg = args(idx - 1)
  If gOptSub <= 1 Then
    If arg = "--" Then
      SetVar "OPTIND", CStr(idx + 1)
      gOptLast = idx + 1
      SetVar nm, "?"
      B_getopts = 1
      Exit Function
    End If
    If Left(arg, 1) <> "-" Or arg = "-" Then
      SetVar nm, "?"
      B_getopts = 1
      Exit Function
    End If
    gOptSub = 2
  End If
  c = Mid(arg, gOptSub, 1)
  gOptSub = gOptSub + 1
  p = 0
  If c <> ":" Then p = InStr(os, c)
  If p = 0 Then
    SetVar nm, "?"
    If silent Then
      SetVar "OPTARG", c
    Else
      UnsetVar "OPTARG"
      gErr.W "ash: illegal option -- " & c & vbLf
    End If
  ElseIf Mid(os, p + 1, 1) = ":" Then
    If gOptSub <= Len(arg) Then
      SetVar "OPTARG", Mid(arg, gOptSub)
      SetVar nm, c
      gOptSub = Len(arg) + 1
    ElseIf idx < args.Count Then
      SetVar "OPTARG", args(idx)
      SetVar nm, c
      idx = idx + 1
      gOptSub = Len(arg) + 1
    Else
      If silent Then
        SetVar nm, ":"
        SetVar "OPTARG", c
      Else
        SetVar nm, "?"
        UnsetVar "OPTARG"
        gErr.W "ash: option requires an argument -- " & c & vbLf
      End If
    End If
  Else
    SetVar nm, c
    UnsetVar "OPTARG"
  End If
  If gOptSub > Len(arg) Then
    idx = idx + 1
    gOptSub = 1
  End If
  SetVar "OPTIND", CStr(idx)
  gOptLast = idx
End Function

Function B_trap(a)
  Dim i, act, sig, k, l
  B_trap = 0
  If a.Count = 1 Then
    Set l = SortedKeys(gTraps)
    For k = 0 To l.Count - 1
      gOut.W "trap -- " & ShQuote(gTraps(l(k))) & " " & l(k) & vbLf
    Next
    Exit Function
  End If
  act = a(1)
  i = 2
  If a.Count = 2 Then
    act = "-"
    i = 1
  End If
  For k = i To a.Count - 1
    sig = UCase(a(k))
    If sig = "0" Then sig = "EXIT"
    If Left(sig, 3) = "SIG" Then sig = Mid(sig, 4)
    If act = "-" Then
      If gTraps.Exists(sig) Then gTraps.Remove sig
    Else
      gTraps(sig) = act
    End If
  Next
End Function

Function B_exec(a)
  Dim f, i, st
  Set f = New List
  For i = 1 To a.Count - 1
    f.Add a(i)
  Next
  st = RunCommand(f, True)
  gCtl = CTL_EXIT
  gExitCode = st
  B_exec = st
End Function

Function B_help()
  gOut.W "ash " & ASH_VERSION & ", a POSIX-style shell for Windows" & vbLf & vbLf & _
    "Builtins: . : [ alias break cd command continue echo eval exec exit export false" & vbLf & _
    "  getopts hash help local printf pwd read readonly return set shift source test" & vbLf & _
    "  times trap true type umask unalias unset wait" & vbLf & vbLf & _
    "Other commands are looked up in PATH (with PATHEXT) and run through cmd.exe." & vbLf
  B_help = 0
End Function

' ---------------------------------------------------------------- startup

Sub InitShell()
  Dim s, j, nm, v
  Set gVars = NewDict()
  Set gExp = NewDict()
  Set gRO = NewDict()
  Set gFuncs = NewDict()
  Set gAliases = NewDict()
  Set gAliasBusy = NewDict()
  Set gHash = NewDict()
  gHash.CompareMode = vbTextCompare
  Set gTraps = NewDict()
  Set gReCache = NewDict()
  Set gArgs = New List
  Set gFrames = New List
  Set gLocals = New List
  Set gArgStack = New List
  Set gSnaps = New List
  Set gTemps = New List
  Set gConOut = NewSink("con")
  Set gConErr = NewSink("err")
  Set gConIn = NewSource("con", "")
  Set gIn = gConIn
  Set gOut = gConOut
  Set gErr = gConErr
  gArg0 = "ash"
  gStatus = 0
  gCtl = 0
  gPid = 0
  gLastBg = ""
  gOptSub = 1
  gOptLast = 0
  gOptE = False
  gOptX = False
  gOptU = False
  gOptF = False
  gInteractive = False
  gCond = 0
  gLoopDepth = 0
  gFuncDepth = 0
  gSrcDepth = 0
  gADepth = 0
  For Each s In penv
    j = InStr(2, s, "=")
    If j > 1 Then
      nm = Left(s, j - 1)
      v = Mid(s, j + 1)
      If UCase(nm) = "PATH" Then nm = "PATH"
      If IsName(nm) Then
        gVars(nm) = v
        gExp(nm) = True
      End If
    End If
  Next
  If Not gVars.Exists("HOME") Then
    If gVars.Exists("USERPROFILE") Then
      gVars("HOME") = gVars("USERPROFILE")
      ExportVar "HOME"
    End If
  End If
  gVars("PWD") = wshell.CurrentDirectory
  gVars("IFS") = " " & vbTab & vbLf
  gVars("PS1") = "$ "
  gVars("PS2") = "> "
  gVars("PS4") = "+ "
  gVars("OPTIND") = "1"
  gVars("SHELL_VERSION") = ASH_VERSION
  If gExp.Exists("PS1") Then gExp.Remove "PS1"
End Sub

Sub Usage(code)
  Dim t
  t = "Usage: ash [-eufxi] [-c COMMAND [NAME [ARG]...] | -s [ARG]... | FILE [ARG]...]" & vbLf & vbLf & _
    "A POSIX-style command shell for Windows, written in VBScript." & vbLf & vbLf & _
    "  -c COMMAND   run COMMAND; NAME becomes $0 and the ARGs $1, $2..." & vbLf & _
    "  -s           read commands from standard input" & vbLf & _
    "  -i           interactive: prompt and give commands the console" & vbLf & _
    "  -e -u -f -x  set options as the set builtin does" & vbLf & _
    "      --help     display this help and exit" & vbLf & _
    "      --version  output version information and exit" & vbLf & vbLf & _
    "With no FILE and no -c, ash reads commands from the console interactively." & vbLf
  If code = 0 Then gConOut.W t Else gConErr.W t
  WScript.Quit code
End Sub

Sub RunExitTrap()
  Dim t
  If gTraps.Exists("EXIT") Then
    t = gTraps("EXIT")
    gTraps.Remove "EXIT"
    gCtl = 0
    RunString t, True
  End If
End Sub

Sub Repl()
  Dim buf, r, more
  Do
    gConErr.W PromptText("PS1")
    If WScript.StdIn.AtEndOfStream Then Exit Do
    buf = WScript.StdIn.ReadLine
    Do
      r = CheckParse(buf & vbLf)
      If r <> 1 Then Exit Do
      gConErr.W PromptText("PS2")
      If WScript.StdIn.AtEndOfStream Then Exit Do
      more = WScript.StdIn.ReadLine
      buf = buf & vbLf & more
    Loop
    If r = 2 Then
      gConErr.W "ash: syntax error: " & gParseMsg & vbLf
      gStatus = 2
    ElseIf r = 1 Then
      gConErr.W "ash: syntax error: unexpected end of file" & vbLf
      gStatus = 2
    Else
      RunString buf & vbLf, True
    End If
    If gCtl = CTL_EXIT Then Exit Do
    gCtl = 0
  Loop
  If gCtl <> CTL_EXIT Then gConErr.W vbLf
End Sub

Function PromptText(nm)
  On Error Resume Next
  PromptText = ExpandStr(GetVar(nm))
  If Err.Number <> 0 Then PromptText = "$ "
  Err.Clear
End Function

Sub Main()
  Dim args, i, s, mode, cmd, rest, k, text, code, forceI
  InitShell
  Set args = ScriptArgs()
  mode = ""
  forceI = False
  i = 0
  Do While i < args.Count
    s = args(i)
    If s = "-c" Then
      mode = "c"
      i = i + 1
      If i >= args.Count Then
        gConErr.W "ash: -c requires an argument" & vbLf
        WScript.Quit 2
      End If
      cmd = args(i)
      i = i + 1
      Exit Do
    ElseIf s = "-s" Then
      mode = "s"
      i = i + 1
    ElseIf s = "-i" Then
      forceI = True
      i = i + 1
    ElseIf s = "--help" Then
      Usage 0
    ElseIf s = "--version" Then
      gConOut.W "ash " & ASH_VERSION & vbLf
      WScript.Quit 0
    ElseIf s = "--" Or s = "-" Then
      i = i + 1
      Exit Do
    ElseIf (Left(s, 1) = "-" Or Left(s, 1) = "+") And Len(s) > 1 Then
      For k = 2 To Len(s)
        If Not SetOpt(Mid(s, k, 1), Left(s, 1) = "-") Then
          gConErr.W "ash: illegal option " & Left(s, 1) & Mid(s, k, 1) & vbLf
          Usage 2
        End If
      Next
      i = i + 1
    Else
      Exit Do
    End If
  Loop
  Set rest = New List
  Do While i < args.Count
    rest.Add args(i)
    i = i + 1
  Loop
  If mode = "c" Then
    gInteractive = forceI
    If rest.Count > 0 Then gArg0 = rest(0)
    For k = 1 To rest.Count - 1
      gArgs.Add rest(k)
    Next
    RunString cmd, True
  ElseIf mode = "s" Then
    gInteractive = forceI
    For k = 0 To rest.Count - 1
      gArgs.Add rest(k)
    Next
    text = ""
    If Not WScript.StdIn.AtEndOfStream Then text = NormNL(WScript.StdIn.ReadAll)
    Set gConIn = NewSource("null", "")
    Set gIn = gConIn
    RunString text, True
  ElseIf rest.Count > 0 Then
    gInteractive = forceI
    gArg0 = rest(0)
    For k = 1 To rest.Count - 1
      gArgs.Add rest(k)
    Next
    If Not fso.FileExists(rest(0)) Then
      gConErr.W "ash: can't open '" & rest(0) & "': No such file or directory" & vbLf
      WScript.Quit 127
    End If
    text = NormNL(ReadFileText(rest(0)))
    gScript = rest(0)
    If Left(text, 3) = Chr(239) & Chr(187) & Chr(191) Then text = Mid(text, 4)
    RunString text, True
  Else
    gInteractive = True
    Repl
  End If
  If gCtl = CTL_EXIT Then code = gExitCode Else code = gStatus
  RunExitTrap
  WScript.Quit code
End Sub

Main

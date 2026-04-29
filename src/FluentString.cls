VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FluentString"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'@Folder("RyoYoshizawa")
'@PredeclaredId
Option Explicit
Private mstr As String

'@DefaultMember
Public Property Get Value() As String
Attribute Value.VB_UserMemId = 0
    Value = mstr
End Property

Public Property Let Value(ByVal str As String)
    mstr = str
End Property

Public Property Get Length() As Long
    Length = Len(mstr)
End Property

Public Function CharAt(ByVal Position As Long) As FluentString
    Set CharAt = Me.SetValue(Mid$(mstr, Position + 1, 1))
End Function

Public Function CharCodeAt(ByVal Index As Long) As Long
    If Index < 0 Or Index >= Len(mstr) Then
        CharCodeAt = -1
    Else
        CharCodeAt = AscW(Mid$(mstr, Index + 1, 1))
    End If
End Function

Public Function Concat(ParamArray Args() As Variant) As FluentString
    Dim res As String: res = mstr
    Dim i As Long: For i = LBound(Args) To UBound(Args)
        res = res & ParseVal(Args(i))
    Next
    Set Concat = Me.SetValue(res)
End Function

Public Function CompareTo(ByVal target As String, Optional CompareMode As VbCompareMethod = VbCompareMethod.vbBinaryCompare) As Long
    CompareTo = VBA.StrComp(mstr, target, CompareMode)
End Function

Public Function EndsWith(ByVal SearchString As String, _
                         Optional ByVal Length As Long = -1, _
                         Optional ByVal CompareMode As VbCompareMethod = vbBinaryCompare) As Boolean

    Dim effectiveLength As Long
    If Length >= 0 Then
        effectiveLength = Length
    Else
        effectiveLength = Len(mstr)
    End If

    If Len(SearchString) > effectiveLength Then
        EndsWith = False
        Exit Function
    End If

    Dim StartPos As Long
    StartPos = effectiveLength - Len(SearchString) + 1

    Dim subStr As String
    subStr = Mid$(mstr, StartPos, Len(SearchString))

    EndsWith = (StrComp(subStr, SearchString, CompareMode) = 0)
End Function

Public Function Format(ParamArray Args() As Variant) As FluentString
    Dim res As String: res = mstr
    ' エスケープ対応
    res = VBA.Replace(res, "{{", "≪OPEN≫")
    res = VBA.Replace(res, "}}", "≪CLOSE≫")
    
    ' 正規表現拡張: {index[,alignment][:format]}
    Dim regex As Object: Set regex = CreateObject("VBScript.RegExp")
    regex.Pattern = "\{(\d+)(?:,(-?\d+))?(?:\:([^}]+))?\}"
    regex.IgnoreCase = False
    regex.Global = True
    
    Dim matches As Object: Set matches = regex.Execute(res)
        
    Dim i As Long: For i = matches.Count - 1 To 0 Step -1
        Dim m As Object: Set m = matches(i)
        Dim idx As Long: idx = CLng(m.SubMatches(0))
        Dim align As Long: align = 0
        If m.SubMatches(1) <> "" Then align = CLng(m.SubMatches(1))
        Dim fmtSpec As String: fmtSpec = m.SubMatches(2)
        
        Dim raw As String
        If idx <= UBound(Args) Then
            raw = ParseVal(Args(idx))
        Else
            raw = ""
        End If
        
        ' 書式適用
        Dim formatted As String
        If fmtSpec <> "" Then
            On Error Resume Next
            If IsNumeric(raw) Or IsDate(raw) Then
                formatted = VBA.Format(raw, fmtSpec)
            Else
                formatted = raw
            End If
            If Err.Number <> 0 Then
                Err.Clear
                formatted = raw
            End If
            On Error GoTo 0
        Else
            formatted = raw
        End If
        
        ' パディング（配置）処理
        Dim padWidth As Long: padWidth = Abs(align)
        If padWidth > 0 Then
            If Len(formatted) < padWidth Then
                If align < 0 Then
                    ' 左寄せ
                    formatted = formatted & Space$(padWidth - Len(formatted))
                Else
                    ' 右寄せ
                    formatted = Space$(padWidth - Len(formatted)) & formatted
                End If
            End If
        End If
        
        ' 置換
        res = Left$(res, m.FirstIndex) & formatted & Mid$(res, m.FirstIndex + m.Length + 1)
    Next i
    
    ' エスケープ復元
    res = VBA.Replace(res, "≪OPEN≫", "{")
    res = VBA.Replace(res, "≪CLOSE≫", "}")
    
    Set Format = Me.SetValue(res)
End Function

Public Function Includes(ByVal Search As String, _
                         Optional ByVal start As Long = 0, _
                         Optional ByVal CompareMode As VbCompareMethod = vbBinaryCompare) As Boolean
                         
    Dim Position As Long
    Position = InStr(start + 1, mstr, ParseVal(Search), CompareMode)
    
    Includes = (Position > 0)
End Function

Public Function IndexOf(ByVal Search As String, _
                        Optional ByVal start As Long = 0, _
                        Optional ByVal CompareMode As VbCompareMethod = vbBinaryCompare) As Long

    Dim textLength As Long: textLength = Len(mstr)

    If start >= textLength Then
        IndexOf = -1
        Exit Function
    End If

    If start < 0 Then start = 0

    Dim Position As Long
    Position = InStr(start + 1, mstr, ParseVal(Search), CompareMode)

    If Position > 0 Then
        IndexOf = Position - 1
    Else
        IndexOf = -1
    End If
End Function

Public Function Join(ByVal Separator As String, ParamArray Args()) As FluentString
    Dim res As String: res = mstr
    If (Len(res) > 0) Then res = res & Separator
    Dim i As Long: For i = LBound(Args) To UBound(Args)
        res = res & ParseVal(Args(i))
        If i < UBound(Args) Then res = res & Separator
    Next
    Set Join = Me.SetValue(res)
End Function

Public Function LastIndexOf(ByVal Search As Variant, _
                            Optional ByVal StartPos As Long = -1, _
                            Optional ByVal CompareMode As VbCompareMethod = vbBinaryCompare) As Long

    Search = ParseVal(Search)
    
    If Len(Search) = 0 Then
        LastIndexOf = -1
        Exit Function
    End If

    Dim maxPos As Long
    If StartPos < 0 Or StartPos > Len(mstr) - 1 Then
        maxPos = Len(mstr) - Len(Search)
    Else
        maxPos = StartPos
    End If

    Dim i As Long
    For i = maxPos To 0 Step -1
        If StrComp(Mid$(mstr, i + 1, Len(Search)), Search, CompareMode) = 0 Then
            LastIndexOf = i
            Exit Function
        End If
    Next i

    LastIndexOf = -1
End Function

Public Function Match(ByVal Pattern As String, _
                      Optional ByVal IgnoreCase As Boolean = False) As FluentString()
    Dim regex As Object: Set regex = CreateObject("VBScript.RegExp")
    regex.Pattern = Pattern
    regex.IgnoreCase = IgnoreCase
    regex.Global = True

    Dim matches As Object: Set matches = regex.Execute(mstr)
    Dim res() As FluentString
    If matches.Count = 0 Then
        Match = Array()
    Else
        ReDim res(matches.Count - 1)
        Dim i As Long: For i = 0 To matches.Count - 1
            Set res(i) = FluentString.SetValue(matches.Item(i).Value)
        Next i
        Match = res
    End If
End Function

Public Function PadEnd(ByVal TargetLength As Long, Optional ByVal PadString As String = " ") As FluentString
    If TargetLength <= Len(mstr) Then
        Set PadEnd = Me.SetValue(mstr)
        Exit Function
    End If

    If Len(PadString) = 0 Then
        PadString = " "
    End If

    Dim padLen As Long: padLen = TargetLength - Len(mstr)

    Dim repeatedPad As String
    Do While Len(repeatedPad) < padLen
        repeatedPad = repeatedPad & PadString
    Loop

    Dim res As String: res = mstr & Left$(repeatedPad, padLen)
    Set PadEnd = Me.SetValue(res)
End Function

Public Function PadStart(ByVal TargetLength As Long, Optional ByVal PadString As String = " ") As FluentString
    If TargetLength <= Len(mstr) Then
        Set PadStart = Me.SetValue(mstr)
        Exit Function
    End If

    If Len(PadString) = 0 Then PadString = " "

    Dim padLen As Long: padLen = TargetLength - Len(mstr)

    Dim repeatedPad As String
    Do While Len(repeatedPad) < padLen
        repeatedPad = repeatedPad & PadString
    Loop

    Dim res As String: res = Left$(repeatedPad, padLen) & mstr
    Set PadStart = Me.SetValue(res)
End Function

Private Function ParseVal(ByVal inputVar As Variant) As String
    On Error GoTo ErrorHandler

    If IsNull(inputVar) Or IsEmpty(inputVar) Then
        ParseVal = ""
        Exit Function
    End If

    If VarType(inputVar) = vbObject Then
        If TypeOf inputVar Is FluentString Then
            ParseVal = inputVar.Value
        Else
            ParseVal = TypeName(inputVar)
        End If
        Exit Function
    End If

    ParseVal = CStr(inputVar)
    Exit Function

ErrorHandler:
    ParseVal = "[Error parsing Variant]"
End Function

Public Function Repeat(ByVal Count As Long) As FluentString
    
    If Count < 0 Then
        Err.Raise vbObjectError + 513, "repeat", "Repeat count must be non-negative"
    End If
    
    Dim res As String
    Dim i As Long: For i = 1 To Count
        res = res & mstr
    Next i
    
    Set Repeat = Me.SetValue(res)
End Function

Public Function Replace(ByVal Pattern As String, _
                        ByVal Replacement As String, _
                        Optional ByVal UseRegex As Boolean = False, _
                        Optional ByVal IgnoreCase As Boolean = True) As FluentString

    If UseRegex Then
        Dim regex As Object: Set regex = CreateObject("VBScript.RegExp")
        regex.Pattern = Pattern
        regex.Global = False
        regex.IgnoreCase = IgnoreCase
        
        
        Set Replace = Me.SetValue(regex.Replace(mstr, Replacement))
    Else
        Dim pos As Long
        Dim compare As Long: compare = 0
        If IgnoreCase Then
            compare = 1
        End If
        pos = InStr(1, mstr, Pattern, compare)

        If pos > 0 Then
            Set Replace = Me.SetValue(Left$(mstr, pos - 1) & Replacement & Mid$(mstr, pos + Len(Pattern)))
        Else
            Set Replace = Me.SetValue(mstr)
        End If
    End If
End Function

Public Function ReplaceAll(ByVal Pattern As String, _
                           ByVal Replacement As String, _
                           Optional UseRegex As Boolean = False, _
                           Optional ByVal IgnoreCase As Boolean = True) As FluentString
    If UseRegex Then
        Dim regex As Object: Set regex = CreateObject("VBScript.RegExp")
        regex.Pattern = Pattern
        regex.IgnoreCase = IgnoreCase
        regex.Global = True
        
        Set ReplaceAll = Me.SetValue(regex.Replace(mstr, Replacement))
    Else
        If IgnoreCase Then
            Set ReplaceAll = Me.SetValue(VBA.Replace(mstr, Pattern, Replacement, 1, -1, vbTextCompare))
        Else
            Set ReplaceAll = Me.SetValue(VBA.Replace(mstr, Pattern, Replacement, 1, -1, vbBinaryCompare))
        End If
    End If
End Function

Public Function Reverse() As FluentString
    Set Reverse = Me.SetValue(VBA.StrReverse(mstr))
End Function

Public Function Search(ByVal Pattern As String, _
                       Optional ByVal IgnoreCase As Boolean = False) As Long

    Dim regex As Object: Set regex = CreateObject("VBScript.RegExp")
    regex.Pattern = Pattern
    regex.IgnoreCase = IgnoreCase
    regex.Global = False

    If regex.Test(mstr) Then
        Search = regex.Execute(mstr)(0).FirstIndex
    Else
        Search = -1
    End If
End Function

Public Function SetValue(Optional ByVal val As String = "") As FluentString
    Set SetValue = New FluentString
    SetValue.Value = val
End Function

Public Function Slice(Optional ByVal IndexStart As Long = 0, Optional ByVal IndexEnd As Variant) As FluentString
    Dim Length As Long
    Length = Me.Length

    Dim StartPos As Long
    Dim endPos As Long

    ' --- start ---
    If IndexStart < 0 Then
        StartPos = Length + IndexStart
        If StartPos < 0 Then StartPos = 0
    Else
        If IndexStart > Length Then
            StartPos = Length
        Else
            StartPos = IndexStart
        End If
    End If

    ' --- end ---
    If IsMissing(IndexEnd) Then
        endPos = Length
    Else
        Dim e As Long
        e = CLng(IndexEnd)

        If e < 0 Then
            endPos = Length + e
            If endPos < 0 Then endPos = 0
        Else
            If e > Length Then
                endPos = Length
            Else
                endPos = e
            End If
        End If
    End If

    ' --- 範囲チェック ---
    If endPos <= StartPos Then
        Set Slice = Me.SetValue("")
    Else
        Set Slice = Me.SetValue(Mid$(mstr, StartPos + 1, endPos - StartPos))
    End If
End Function

Public Function Split(Optional ByVal Separator As Variant, Optional Limit As Long = -1) As FluentString()
    Dim res() As FluentString

    Dim useLimit As Boolean: useLimit = False
    Dim maxParts As Long
    If Limit >= 0 Then
        If CLng(Limit) <= 0 Then
            Split = Array()
            Exit Function
        Else
            maxParts = CLng(Limit)
            useLimit = True
        End If
    End If

    If IsMissing(Separator) Then
        ReDim res(0)
        Set res(0) = FluentString.SetValue(mstr)
        Split = res
        Exit Function
    End If
    
    Separator = CStr(Separator)

    If Separator = "" Then
        Dim i As Long
        If useLimit And maxParts < Me.Length Then
            ReDim res(0 To maxParts - 1)
            For i = 1 To maxParts - 1
                Set res(i - 1) = FluentString.SetValue(Mid$(mstr, i, 1))
            Next i
            res(maxParts - 1) = FluentString.SetValue(Mid$(mstr, maxParts))
        Else
        If Me.Length = 0 Then
            Split = Array()
            Exit Function
        End If
            For i = 1 To Me.Length
                Set res(i - 1) = FluentString.SetValue(Mid$(mstr, i, 1))
            Next i
        End If
        Split = res
        Exit Function
    End If

    Dim sepLength As Long: sepLength = Len(Separator)
    Dim StartPos As Long: StartPos = 1
    Dim Index As Long: Index = 0

    Do
        If useLimit And Index >= maxParts - 1 Then Exit Do
        Dim pos As Long: pos = InStr(StartPos, mstr, Separator)
        If pos > 0 Then
            ReDim Preserve res(Index)
            Set res(Index) = FluentString.SetValue(Mid$(mstr, StartPos, pos - StartPos))
            StartPos = pos + sepLength
            Index = Index + 1
        Else
            Exit Do
        End If
    Loop

    ReDim Preserve res(Index)
    Set res(Index) = FluentString.SetValue(Mid$(mstr, StartPos))

    Split = res
End Function

Public Function StartsWith(ByVal Prefix As Variant, _
                           Optional ByVal Position As Long = 0, _
                           Optional ByVal CompareMode As VbCompareMethod = vbBinaryCompare) As Boolean

    Prefix = ParseVal(Prefix)
    Dim prefixLength As Long: prefixLength = Len(Prefix)

    If Position < 0 Then
        StartsWith = False
        Exit Function
    End If

    If Position >= Me.Length Then
        StartsWith = False
        Exit Function
    End If

    If (Me.Length - Position) < prefixLength Then
        StartsWith = False
        Exit Function
    End If

    Dim target As String
    target = Mid$(mstr, Position + 1, prefixLength)

    StartsWith = (StrComp(target, Prefix, CompareMode) = 0)
End Function

Public Function SubString(ByVal Starts As Long, Optional ByVal Ends As Variant) As FluentString
    Dim Length As Long
    Length = Me.Length

    Dim s As Long, e As Long

    ' --- start clamp ---
    If Starts < 0 Then
        s = 0
    ElseIf Starts > Length Then
        s = Length
    Else
        s = Starts
    End If

    ' --- end ---
    If IsMissing(Ends) Then
        e = Length
    Else
        Dim tmp As Long
        tmp = CLng(Ends)

        If tmp < 0 Then
            e = 0
        ElseIf tmp > Length Then
            e = Length
        Else
            e = tmp
        End If
    End If

    ' --- swap ---
    If s > e Then
        Dim t As Long
        t = s: s = e: e = t
    End If

    Set SubString = Me.SetValue(Mid$(mstr, s + 1, e - s))
End Function

Public Function ToCharArray() As String()
    Dim arr() As String: ReDim arr(Me.Length - 1)
    Dim i As Long: For i = 0 To Me.Length - 1
        arr(i) = Mid$(mstr, i + 1, 1)
    Next
    ToCharArray = arr
End Function

Public Function ToCharCodeArray() As Long()
    Dim arr() As Long: ReDim arr(Me.Length - 1)
    Dim i As Long: For i = 0 To Me.Length - 1
        arr(i) = AscW(Mid$(mstr, i + 1, 1))
    Next
    ToCharCodeArray = arr
End Function

Public Function ToLowerCase() As FluentString
    Set ToLowerCase = Me.SetValue(VBA.LCase$(mstr))
End Function

Public Function ToString() As String
    ToString = mstr
End Function

Public Function ToUpperCase() As FluentString
    Set ToUpperCase = Me.SetValue(VBA.UCase$(mstr))
End Function

Public Function Trim() As FluentString
    Set Trim = Me.SetValue(VBA.Trim$(mstr))
End Function

Public Function TrimEnd() As FluentString
    Set TrimEnd = Me.SetValue(VBA.RTrim$(mstr))
End Function

Public Function TrimStart() As FluentString
    Set TrimStart = Me.SetValue(VBA.LTrim$(mstr))
End Function

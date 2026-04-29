Attribute VB_Name = "Example"
'@Folder("VBAProject")
Option Explicit

Sub Example_Basic()
    Dim fs As FluentString
    Set fs = FluentString.SetValue("Hello")

    Debug.Print fs.Value         ' Hello
    Debug.Print fs.Length        ' 5
End Sub

Sub Example_Char()
    Dim fs As FluentString
    Set fs = FluentString.SetValue("ABC")

    Debug.Print fs.CharAt(1).Value     ' B
    Debug.Print fs.CharCodeAt(1)       ' 66
End Sub

Sub Example_Concat()
    Dim fs As FluentString
    Set fs = FluentString.SetValue("Hello")

    Debug.Print fs.Concat(" ", "World", "!").Value   ' Hello World!
End Sub

Sub Example_CompareTo()
    Dim fs As FluentString
    Set fs = FluentString.SetValue("abc")

    Debug.Print fs.CompareTo("ABC", vbBinaryCompare) ' != 0
    Debug.Print fs.CompareTo("ABC", vbTextCompare)   ' 0
End Sub

Sub Example_StartEnd()
    Dim fs As FluentString
    Set fs = FluentString.SetValue("HelloWorld")

    Debug.Print fs.StartsWith("Hello")   ' True
    Debug.Print fs.EndsWith("World")     ' True
End Sub

Sub Example_Format()
    Dim fs As FluentString
    Set fs = FluentString.SetValue("Name:{0}, Age:{1}")

    Debug.Print fs.Format("Alice", 30).Value
    ' Name:Alice, Age:30
End Sub

Sub Example_Search()
    Dim fs As FluentString
    Set fs = FluentString.SetValue("banana")

    Debug.Print fs.Includes("na")        ' True
    Debug.Print fs.IndexOf("na")         ' 3 (1-based)
    Debug.Print fs.LastIndexOf("na")     ' 4 (0-based内部ロジック)
End Sub

Sub Example_Join()
    Dim fs As FluentString
    Set fs = FluentString.SetValue("A")

    Debug.Print fs.Join(",", "B", "C", "D").Value
    ' A,B,C,D
End Sub

Sub Example_Match()
    Dim fs As FluentString
    Set fs = FluentString.SetValue("abc123def456")

    Dim arr() As FluentString
    arr = fs.Match("\d+")

    Dim i As Long
    For i = LBound(arr) To UBound(arr)
        Debug.Print arr(i)  ' 123, 456
    Next
End Sub

Sub Example_Pad()
    Dim fs As FluentString
    Set fs = FluentString.SetValue("42")

    Debug.Print fs.PadStart(5, "0").Value   ' 00042
    Debug.Print fs.PadEnd(5, "_").Value     ' 42___
End Sub

Sub Example_Repeat()
    Dim fs As FluentString
    Set fs = FluentString.SetValue("ab")

    Debug.Print fs.Repeat(3).Value   ' ababab
End Sub

Sub Example_Replace()
    Dim fs As FluentString
    Set fs = FluentString.SetValue("foo bar foo")

    Debug.Print fs.Replace("foo", "baz").Value
    ' baz bar foo

    Debug.Print fs.ReplaceAll("foo", "baz").Value
    ' baz bar baz
End Sub

Sub Example_Reverse()
    Dim fs As FluentString
    Set fs = FluentString.SetValue("abc")

    Debug.Print fs.Reverse().Value   ' cba
End Sub

Sub Example_RegexSearch()
    Dim fs As FluentString
    Set fs = FluentString.SetValue("abc123")

    Debug.Print fs.Search("\d+")   ' 3（0-based）
End Sub

Sub Example_Split()
    Dim fs As FluentString
    Set fs = FluentString.SetValue("a,b,c")

    Dim arr() As FluentString
    arr = fs.Split(",")

    Dim i As Long
    For i = LBound(arr) To UBound(arr)
        Debug.Print arr(i)
    Next
End Sub

Sub Example_Slice()
    Dim fs As FluentString
    Set fs = FluentString.SetValue("abcdef")

    Debug.Print fs.Slice(1, 4).Value   ' bcd
    Debug.Print fs.SubString(2, 5).Value ' cde
End Sub

Sub Example_Array()
    Dim fs As FluentString
    Set fs = FluentString.SetValue("ABC")

    Dim chars() As String
    chars = fs.ToCharArray()

    Dim codes() As Long
    codes = fs.ToCharCodeArray()

    Debug.Print chars(0)  ' A
    Debug.Print codes(0)  ' 65
End Sub

Sub Example_Case()
    Dim fs As FluentString
    Set fs = FluentString.SetValue("AbC")

    Debug.Print fs.ToLowerCase().Value  ' abc
    Debug.Print fs.ToUpperCase().Value  ' ABC
End Sub

Sub Example_Trim()
    Dim fs As FluentString
    Set fs = FluentString.SetValue("  abc  ")

    Debug.Print fs.Trim().Value       ' "abc"
    Debug.Print fs.TrimStart().Value  ' "abc  "
    Debug.Print fs.TrimEnd().Value    ' "  abc"
End Sub

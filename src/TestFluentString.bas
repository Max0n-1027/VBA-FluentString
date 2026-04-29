Attribute VB_Name = "TestFluentString"
'@TestModule
Option Explicit
Option Private Module

Private Assert As Rubberduck.AssertClass

'@ModuleInitialize
Public Sub ModuleInitialize()
    Set Assert = CreateObject("Rubberduck.AssertClass")
End Sub

'@TestMethod
Public Sub IndexOf_Basic()
    Dim s As FluentString
    Set s = FluentString.SetValue("hello")

    Assert.AreEqual 0, s.IndexOf("h")
    Assert.AreEqual 4, s.IndexOf("o")
    Assert.AreEqual -1, s.IndexOf("x")
End Sub

'@TestMethod
Public Sub Includes_CompareMode()
    Dim s As FluentString
    Set s = FluentString.SetValue("Hello")

    Assert.IsFalse s.Includes("hello")
    Assert.IsTrue s.Includes("hello", 0, vbTextCompare)
End Sub

'@TestMethod
Public Sub LastIndexOf_Test()
    Dim s As FluentString
    Set s = FluentString.SetValue("ababa")

    Assert.AreEqual 4, s.LastIndexOf("a")
    Assert.AreEqual 2, s.LastIndexOf("a", 3)
End Sub

'@TestMethod
Public Sub Replace_CompareMode()
    Dim s As FluentString
    Set s = FluentString.SetValue("Hello")

    Assert.AreEqual "Hello", s.Replace("h", "X").Value
    Assert.AreEqual "Xello", s.Replace("h", "X", False, vbTextCompare).Value
End Sub

'@TestMethod
Public Sub Replace_Test()
    Dim s As FluentString
    Set s = FluentString.SetValue("abcabc")

    Assert.AreEqual "123abc", s.Replace("abc", "123").Value
    Assert.AreEqual "123abc", s.Replace("abc", "123", False, True).Value
    Assert.AreEqual "123abc", s.Replace("ABC", "123", False, True).Value
    Assert.AreEqual "123abc", s.Replace("abc", "123", False, False).Value
    Assert.AreEqual "abcabc", s.Replace("ABC", "123", False, False).Value
    Assert.AreEqual "zbcabc", s.Replace("^[ac]", "z", True, False).Value
    Assert.AreEqual "zbcabc", s.Replace("[ac]", "z", True, False).Value
End Sub

'@TestMethod
Public Sub ReplaceAll_Test()
    Dim s As FluentString
    Set s = FluentString.SetValue("abcabc")

    Assert.AreEqual "123123", s.ReplaceAll("abc", "123").Value
    Assert.AreEqual "123123", s.ReplaceAll("abc", "123", False, True).Value
    Assert.AreEqual "123123", s.ReplaceAll("ABC", "123", False, True).Value
    Assert.AreEqual "123123", s.ReplaceAll("abc", "123", False, False).Value
    Assert.AreEqual "abcabc", s.ReplaceAll("ABC", "123", False, False).Value
    Assert.AreEqual "zbcabc", s.ReplaceAll("^[ac]", "z", True, False).Value
    Assert.AreEqual "zbzzbz", s.ReplaceAll("[ac]", "z", True, False).Value
End Sub

'@TestMethod
Public Sub Reverse_Test()
    Dim s As FluentString
    Set s = FluentString.SetValue("abcdef")

    Assert.AreEqual "fedcba", s.Reverse.Value
End Sub

'@TestMethod
Public Sub Search_Test()
    Dim s As FluentString
    Set s = FluentString.SetValue("abcdef")
    
    Assert.AreEqual CLng(0), CLng(s.Search("a"))
    Assert.AreEqual CLng(0), CLng(s.Search("abc"))
    Assert.AreEqual CLng(2), CLng(s.Search("cd"))
    Assert.AreEqual CLng(-1), CLng(s.Search("dc"))
End Sub

'@TestMethod
Public Sub Slice_Test()
    Dim s As FluentString
    Set s = FluentString.SetValue("abcdef")

    Assert.AreEqual "def", s.Slice(3).Value
    Assert.AreEqual "def", s.Slice(-3).Value
    Assert.AreEqual "cd", s.Slice(2, 4).Value
    Assert.AreEqual "", s.Slice(-2, 4).Value
End Sub

'@TestMethod
Public Sub Split_Test()
    Dim s As FluentString
    Set s = FluentString.SetValue("a,b,c,d")

    Dim arr() As FluentString

    arr = s.Split(",")
    Assert.AreEqual CLng(4), CLng(UBound(arr) + 1)
    Assert.AreEqual "a", arr(0)
    Assert.AreEqual "d", arr(3)
    
    arr = s.Split(",", 2)
    Assert.AreEqual CLng(2), CLng(UBound(arr) + 1)
    Assert.AreEqual "a", arr(0)
    Assert.AreEqual "b,c,d", arr(1)
End Sub

'@TestMethod
Public Sub StartsWith_Test()
    Dim s As FluentString
    Set s = FluentString.SetValue("abcdef")
    
    Assert.IsTrue s.StartsWith("abc")
    Assert.IsTrue s.StartsWith("abc", 0, vbBinaryCompare)
    Assert.IsFalse s.StartsWith("ABC", 0, vbBinaryCompare)
    Assert.IsTrue s.StartsWith("bcd", 1, vbBinaryCompare)
End Sub

'@TestMethod
Public Sub SubString_Test()
    Dim s As FluentString: Set s = FluentString.SetValue("Mozilla")
    Assert.AreEqual "M", s.SubString(0, 1).Value
    Assert.AreEqual "M", s.SubString(1, 0).Value
    Assert.AreEqual "Mozill", s.SubString(0, 6).Value
    
    Assert.AreEqual "lla", s.SubString(4).Value
    Assert.AreEqual "lla", s.SubString(4, 7).Value
    Assert.AreEqual "lla", s.SubString(7, 4).Value
    
    Assert.AreEqual "Mozilla", s.SubString(0, 7).Value
    Assert.AreEqual "Mozilla", s.SubString(0, 10).Value
End Sub

'@TestMethod
Public Sub ToCharCode_Test()
    Dim chrs As Variant: chrs = FluentString.SetValue("ABC").ToCharArray
    Assert.AreEqual CLng(2), UBound(chrs)
    Assert.AreEqual "A", CStr(chrs(0))
    Assert.AreEqual "B", CStr(chrs(1))
    Assert.AreEqual "C", CStr(chrs(2))
End Sub

'@TestMethod
Public Sub ToCharCodeArray_Test()
    Dim chrs As Variant: chrs = FluentString.SetValue("ABC").ToCharCodeArray
    Assert.AreEqual CLng(2), UBound(chrs)
    Assert.AreEqual CLng(65), CLng(chrs(0))
    Assert.AreEqual CLng(66), CLng(chrs(1))
    Assert.AreEqual CLng(67), CLng(chrs(2))
End Sub

'@TestMethod
Public Sub ToLowerCase_Test()
    Dim s As FluentString
    Set s = FluentString.SetValue("ABC")

    Assert.AreEqual "abc", s.ToLowerCase.Value
End Sub

'@TestMethod
Public Sub ToUpperCase_Test()
    Dim s As FluentString
    Set s = FluentString.SetValue("abc")

    Assert.AreEqual "ABC", s.ToUpperCase.Value
End Sub

'@TestMethod
Public Sub Trim_Test()
    Dim s As FluentString
    Set s = FluentString.SetValue("  abc  ")

    Assert.AreEqual "abc", s.Trim.Value
End Sub

'@TestMethod
Public Sub TrimEnd_Test()
    Dim s As FluentString
    Set s = FluentString.SetValue("  abc  ")

    Assert.AreEqual "  abc", s.TrimEnd.Value
End Sub

'@TestMethod
Public Sub TrimStart_Test()
    Dim s As FluentString
    Set s = FluentString.SetValue("  abc  ")

    Assert.AreEqual "abc  ", s.TrimStart.Value
End Sub

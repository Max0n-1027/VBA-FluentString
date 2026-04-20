Attribute VB_Name = "TestFluentString"
'@TestModule

'@Folder "Tests"p

Option Explicit
Option Private Module

Private SUT As FluentString ' System Under Test

Private Assert As Object
Private Fakes As Object
Private Mocks As Object

'@ModuleInitialize
Private Sub ModuleInitialize()
    'this method runs once per module.
    Set Assert = CreateObject("Rubberduck.AssertClass")
    Set Fakes = CreateObject("Rubberduck.FakesProvider")
    Set Mocks = CreateObject("Rubberduck.MockProvider")
End Sub

'@ModuleCleanup
Private Sub ModuleCleanup()
    'this method runs once per module.
    Set Assert = Nothing
    Set Fakes = Nothing
    Set Mocks = Nothing
End Sub

'@TestInitialize
Private Sub TestInitialize()
    Set SUT = New FluentString
End Sub

'@TestCleanup
Private Sub TestCleanup()
    Set SUT = Nothing
End Sub

'@TestMethod
Public Sub Value_GetSet()
    SUT.Value = "Hello"
    
    Assert.AreEqual "Hello", SUT.Value
End Sub

'@TestMethod
Public Sub Length_ReturnsCorrect()
    SUT.Value = "Hello"
    
    Assert.AreEqual 5, SUT.Length
End Sub

'@TestMethod
Public Sub CharAt_ReturnsCorrectCharacter()
    SUT.Value = "ABC"
    
    Assert.AreEqual "A", SUT.CharAt(0)
End Sub

'@TestMethod
Public Sub CharCodeAt_Valid()
    SUT.Value = "ABC"
    
    Assert.AreEqual AscW("B"), SUT.CharCodeAt(1)
End Sub

'@TestMethod
Public Sub CharCodeAt_OutOfRange()
    SUT.Value = "ABC"
    
    Assert.AreEqual -1, SUT.CharCodeAt(99)
End Sub

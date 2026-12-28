Attribute VB_Name = "TestsForUtility"
Option Compare Database
Option Explicit
Option Private Module

'@TestModule
'@Folder("Tests")

' Late bound, so that the project compiles without a reference to Rubberduck.
Private Assert As Object

'@ModuleInitialize
Private Sub ModuleInitialize()
    Set Assert = CreateObject("Rubberduck.AssertClass")
End Sub

'@ModuleCleanup
Private Sub ModuleCleanup()
    Set Assert = Nothing
End Sub

'@TestMethod("MultiReplace")
Private Sub MultiReplaceReplacesEveryPair()
    On Error GoTo TestFail
    Assert.AreEqual "1-2-c", MultiReplace("a-b-c", "a", "1", "b", "2")
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & Err.Number & " - " & Err.Description
End Sub

'@TestMethod("GetDatabaseFileName")
Private Sub GetDatabaseFileNameReturnsCurrentDatabase()
    On Error GoTo TestFail
    Assert.AreEqual CurrentProject.Name, Dir$(GetDatabaseFileName())
    Exit Sub
TestFail:
    Assert.Fail "Test raised an error: #" & Err.Number & " - " & Err.Description
End Sub

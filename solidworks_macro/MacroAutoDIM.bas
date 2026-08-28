Attribute VB_Name = "AutoDimFromSolidWorks"
Option Explicit

Sub main()
    Dim swApp As Object
    Dim model As Object
    Dim shell As Object
    Dim batPath As String
    Dim modelPath As String
    Dim modelTitle As String
    Dim docType As Long
    Dim cmd As String

    batPath = "D:\XQT SW 模板文件夹\solidworks-mcp\auto_dim_file_dang_mo.bat"

    If Dir(batPath) = "" Then
        MsgBox "Khong tim thay file:" & vbCrLf & batPath, vbCritical, "Auto Dim"
        Exit Sub
    End If

    On Error Resume Next
    Set swApp = Application.SldWorks
    Set model = swApp.ActiveDoc
    On Error GoTo 0

    If model Is Nothing Then
        MsgBox "Hay mo san file Part, Assembly hoac Drawing truoc khi chay Auto Dim.", vbExclamation, "Auto Dim"
        Exit Sub
    End If

    modelPath = model.GetPathName
    modelTitle = model.GetTitle
    docType = model.GetType

    If modelPath = "" Then
        MsgBox "File dang mo chua duoc save. Hay save file truoc roi chay Auto Dim.", vbExclamation, "Auto Dim"
        Exit Sub
    End If

    cmd = """" & batPath & """ " & _
          """" & modelPath & """ " & _
          CStr(docType) & " " & _
          """" & modelTitle & """"

    Set shell = CreateObject("WScript.Shell")
    shell.Run cmd, 1, False
End Sub

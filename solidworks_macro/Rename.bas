Attribute VB_Name = "RenameModelAndDrawing"
Option Explicit

Private Const swDocPART As Long = 1
Private Const swDocASSEMBLY As Long = 2
Private Const swDocDRAWING As Long = 3

Private Const swOpenDocOptions_Silent As Long = 1
Private Const swSaveAsOptions_Silent As Long = 1

Sub main()
    Dim swApp As Object
    Dim model As Object
    Dim modelExt As Object
    Dim drawDoc As Object
    Dim fso As Object

    Dim docType As Long
    Dim oldModelPath As String
    Dim oldFolder As String
    Dim oldBase As String
    Dim modelExtName As String
    Dim oldDrawingPath As String
    Dim newBase As String
    Dim newModelPath As String
    Dim newDrawingPath As String
    Dim modelTitle As String
    Dim drawingTitle As String
    Dim renameErrors As Long
    Dim errors As Long
    Dim warnings As Long
    Dim status As Boolean
    Dim usedSaveAsFallback As Boolean

    On Error GoTo MacroError

    Set swApp = Application.SldWorks
    Set model = swApp.ActiveDoc
    Set fso = CreateObject("Scripting.FileSystemObject")

    If model Is Nothing Then
        MsgBox "Hay mo file Part hoac Assembly truoc khi chay macro rename.", vbExclamation, "Rename SW"
        Exit Sub
    End If

    docType = model.GetType
    If docType <> swDocPART And docType <> swDocASSEMBLY Then
        MsgBox "Macro nay chi chay khi file dang active la Part (.SLDPRT) hoac Assembly (.SLDASM)." & vbCrLf & _
               "Neu dang mo Drawing, hay chuyen sang file model truoc.", vbExclamation, "Rename SW"
        Exit Sub
    End If

    oldModelPath = model.GetPathName
    If oldModelPath = "" Then
        MsgBox "File model dang mo chua duoc save. Hay save file truoc roi chay macro rename.", vbExclamation, "Rename SW"
        Exit Sub
    End If

    oldFolder = Left(oldModelPath, InStrRev(oldModelPath, "\"))
    oldBase = GetBaseName(oldModelPath)
    modelExtName = Mid(oldModelPath, InStrRev(oldModelPath, "."))
    oldDrawingPath = oldFolder & oldBase & ".SLDDRW"

    newBase = InputBox("Nhap ten moi, khong can duoi file:" & vbCrLf & _
                       "Macro se rename model va file .SLDDRW cung ten.", _
                       "Rename SW", oldBase)
    newBase = CleanBaseName(Trim(newBase))

    If newBase = "" Then Exit Sub
    If StrComp(newBase, oldBase, vbTextCompare) = 0 Then
        MsgBox "Ten moi giong ten cu, khong can rename.", vbInformation, "Rename SW"
        Exit Sub
    End If

    newModelPath = oldFolder & newBase & modelExtName
    newDrawingPath = oldFolder & newBase & ".SLDDRW"

    If fso.FileExists(newModelPath) Then
        MsgBox "Da co file model ten moi:" & vbCrLf & newModelPath & vbCrLf & _
               "Macro dung lai de tranh ghi de.", vbCritical, "Rename SW"
        Exit Sub
    End If

    If fso.FileExists(newDrawingPath) Then
        MsgBox "Da co file Drawing ten moi:" & vbCrLf & newDrawingPath & vbCrLf & _
               "Macro dung lai de tranh ghi de.", vbCritical, "Rename SW"
        Exit Sub
    End If

    If fso.FileExists(oldDrawingPath) Then
        Set drawDoc = FindOpenDocumentByPath(swApp, oldDrawingPath)
        If drawDoc Is Nothing Then
            Set drawDoc = swApp.OpenDoc6(oldDrawingPath, swDocDRAWING, swOpenDocOptions_Silent, "", errors, warnings)
        End If
        If drawDoc Is Nothing Then
            MsgBox "Khong mo duoc Drawing cung ten:" & vbCrLf & oldDrawingPath & vbCrLf & _
                   "Macro dung lai de tranh mat tham chieu.", vbCritical, "Rename SW"
            Exit Sub
        End If
        drawingTitle = drawDoc.GetTitle
    Else
        If MsgBox("Khong tim thay Drawing cung ten:" & vbCrLf & oldDrawingPath & vbCrLf & vbCrLf & _
                  "Ban co muon chi rename model khong?", _
                  vbQuestion + vbYesNo, "Rename SW") <> vbYes Then
            Exit Sub
        End If
    End If

    modelTitle = model.GetTitle
    swApp.ActivateDoc2 modelTitle, False, errors
    Set model = swApp.ActiveDoc
    Set modelExt = model.Extension

    usedSaveAsFallback = False
    renameErrors = modelExt.RenameDocument(newBase)
    If renameErrors = 0 Then
        On Error Resume Next
        modelExt.Rebuild 0
        On Error GoTo MacroError

        status = model.Save3(swSaveAsOptions_Silent, errors, warnings)
        If Not status Then
            MsgBox "RenameDocument da thanh cong trong SOLIDWORKS nhung save model that bai." & vbCrLf & _
                   "Errors: " & CStr(errors) & "  Warnings: " & CStr(warnings), vbCritical, "Rename SW"
            Exit Sub
        End If
    Else
        status = SaveModelAsPath(model, newModelPath, errors, warnings)
        If Not status Then
            MsgBox "RenameDocument bao loi: " & CStr(renameErrors) & " - " & RenameErrorText(renameErrors) & vbCrLf & _
                   "Fallback SaveAs3 cung that bai." & vbCrLf & _
                   "Save errors: " & CStr(errors) & vbCrLf & _
                   "Warnings: " & CStr(warnings) & vbCrLf & vbCrLf & _
                   "Chua doi ten Drawing.", vbCritical, "Rename SW"
            Exit Sub
        End If
        usedSaveAsFallback = True
    End If

    If Not fso.FileExists(newModelPath) Then
        MsgBox "Da goi RenameDocument va Save3, nhung chua thay file model ten moi:" & vbCrLf & _
               newModelPath & vbCrLf & vbCrLf & _
               "Dung lai de ban kiem tra trong SOLIDWORKS truoc khi doi Drawing.", vbExclamation, "Rename SW"
        Exit Sub
    End If

    If Not drawDoc Is Nothing Then
        swApp.ActivateDoc2 drawingTitle, False, errors
        Set drawDoc = swApp.ActiveDoc
        If Not drawDoc Is Nothing Then
            On Error Resume Next
            drawDoc.ForceRebuild3 False
            On Error GoTo MacroError

            status = drawDoc.Save3(swSaveAsOptions_Silent, errors, warnings)
            If Not status Then
                MsgBox "Model da rename, nhung save Drawing that bai." & vbCrLf & _
                       "Drawing van dang o ten cu:" & vbCrLf & oldDrawingPath & vbCrLf & _
                       "Errors: " & CStr(errors) & "  Warnings: " & CStr(warnings), vbExclamation, "Rename SW"
                Exit Sub
            End If

            swApp.CloseDoc drawingTitle
        End If

        If fso.FileExists(oldDrawingPath) Then
            fso.MoveFile oldDrawingPath, newDrawingPath
        Else
            MsgBox "Drawing da duoc close/save nhung khong thay file cu de doi ten:" & vbCrLf & _
                   oldDrawingPath, vbExclamation, "Rename SW"
            Exit Sub
        End If
    End If

    If usedSaveAsFallback And fso.FileExists(oldModelPath) And fso.FileExists(newModelPath) Then
        On Error Resume Next
        fso.DeleteFile oldModelPath, False
        If Err.Number <> 0 Then
            MsgBox "Da tao model ten moi va rename Drawing, nhung khong xoa duoc model ten cu:" & vbCrLf & _
                   oldModelPath & vbCrLf & vbCrLf & _
                   "Hay dong cac file lien quan roi xoa file cu bang tay neu reference da OK.", vbExclamation, "Rename SW"
            Err.Clear
        End If
        On Error GoTo MacroError
    End If

    swApp.ActivateDoc2 GetFileName(newModelPath), False, errors

    MsgBox "Da rename xong:" & vbCrLf & _
           oldBase & modelExtName & "  ->  " & newBase & modelExtName & vbCrLf & _
           IIf(fso.FileExists(newDrawingPath), oldBase & ".SLDDRW  ->  " & newBase & ".SLDDRW", "Khong co Drawing de rename") & _
           IIf(usedSaveAsFallback, vbCrLf & "(Da dung fallback SaveAs3 vi RenameDocument khong chap nhan ngu canh hien tai.)", ""), _
           vbInformation, "Rename SW"
    Exit Sub

MacroError:
    MsgBox "Loi macro rename: " & Err.Number & vbCrLf & Err.Description, vbCritical, "Rename SW"
End Sub

Private Function FindOpenDocumentByPath(ByVal swApp As Object, ByVal targetPath As String) As Object
    Dim docs As Variant
    Dim doc As Object
    Dim i As Long

    On Error Resume Next
    docs = swApp.GetDocuments
    On Error GoTo 0

    If IsEmpty(docs) Then Exit Function

    For i = LBound(docs) To UBound(docs)
        Set doc = docs(i)
        If StrComp(doc.GetPathName, targetPath, vbTextCompare) = 0 Then
            Set FindOpenDocumentByPath = doc
            Exit Function
        End If
    Next i
End Function

Private Function CleanBaseName(ByVal value As String) As String
    value = StripKnownExtension(value)
    value = Replace(value, "\", "_")
    value = Replace(value, "/", "_")
    value = Replace(value, ":", "_")
    value = Replace(value, "*", "_")
    value = Replace(value, "?", "_")
    value = Replace(value, """", "_")
    value = Replace(value, "<", "_")
    value = Replace(value, ">", "_")
    value = Replace(value, "|", "_")
    CleanBaseName = Trim(value)
End Function

Private Function SaveModelAsPath(ByVal model As Object, ByVal targetPath As String, ByRef errors As Long, ByRef warnings As Long) As Boolean
    Dim ext As Object

    errors = 0
    warnings = 0
    Set ext = model.Extension

    On Error Resume Next
    SaveModelAsPath = ext.SaveAs3(targetPath, 0, swSaveAsOptions_Silent, Nothing, Nothing, errors, warnings)
    If Err.Number = 0 And SaveModelAsPath Then
        On Error GoTo 0
        Exit Function
    End If

    Err.Clear
    SaveModelAsPath = ext.SaveAs(targetPath, 0, swSaveAsOptions_Silent, errors, warnings)
    On Error GoTo 0
End Function

Private Function RenameErrorText(ByVal errCode As Long) As String
    Select Case errCode
        Case 0
            RenameErrorText = "khong co loi"
        Case 1
            RenameErrorText = "ten moi khong hop le hoac document khong the rename trong ngu canh hien tai"
        Case 2
            RenameErrorText = "SOLIDWORKS tu choi ten/ngu canh rename; thuong gap khi ten bi trung, file dang mo, hoac RenameDocument khong ap dung cho document active nay"
        Case 4
            RenameErrorText = "component/document can rename chua duoc resolve"
        Case Else
            RenameErrorText = "ma loi RenameDocument khac, xem swRenameDocumentError_e"
    End Select
End Function

Private Function StripKnownExtension(ByVal value As String) As String
    Dim lowerValue As String

    lowerValue = LCase(value)
    If Right(lowerValue, 7) = ".sldprt" Or _
       Right(lowerValue, 7) = ".sldasm" Or _
       Right(lowerValue, 7) = ".slddrw" Then
        StripKnownExtension = Left(value, Len(value) - 7)
    Else
        StripKnownExtension = value
    End If
End Function

Private Function GetBaseName(ByVal filePath As String) As String
    Dim fileName As String
    Dim dotPos As Long

    fileName = GetFileName(filePath)
    dotPos = InStrRev(fileName, ".")
    If dotPos > 0 Then
        GetBaseName = Left(fileName, dotPos - 1)
    Else
        GetBaseName = fileName
    End If
End Function

Private Function GetFileName(ByVal filePath As String) As String
    GetFileName = Mid(filePath, InStrRev(filePath, "\") + 1)
End Function

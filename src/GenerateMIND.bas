Attribute VB_Name = "GenerateMIND"
Option Explicit

' Membuat 1 file Excel MIND per baris di sheet Input.
' Nama file: MIND_DUID_SUBCON.xlsx, disimpan di folder "Output MIND <tanggal jam>"
' di folder yang sama dengan file tools ini.

Public Sub GenerateAllMIND()
    Dim wbTool As Workbook, wsIn As Worksheet, wsOut As Worksheet
    Dim wbNew As Workbook, wsNew As Worksheet
    Dim sep As String, folder As String, fName As String
    Dim lastRow As Long, r As Long, nOk As Long, nSkip As Long
    Dim mindNo As String, duid As String, subcon As String, siteAddr As String
    Dim c As Range, oldSel As Variant, skipLog As String
    Dim links As Variant, i As Long

    Set wbTool = ThisWorkbook
    Set wsIn = wbTool.Worksheets("Input")
    Set wsOut = wbTool.Worksheets("Outbound")

    If wbTool.Path = "" Then
        MsgBox "Simpan dulu file tools ini (format .xlsm), lalu jalankan lagi.", vbExclamation
        Exit Sub
    End If

    lastRow = wsIn.Cells(wsIn.Rows.Count, "B").End(xlUp).Row
    If lastRow < 2 Then
        MsgBox "Sheet Input masih kosong.", vbExclamation
        Exit Sub
    End If

    sep = Application.PathSeparator
    folder = wbTool.Path & sep & "Output MIND " & Format(Now, "yyyy-mm-dd hhmmss")
    MkDir folder

#If Mac Then
    If Not GrantAccessToMultipleFiles(Array(folder)) Then
        MsgBox "Akses ke folder output ditolak. Jalankan lagi dan klik Grant Access.", vbExclamation
        Exit Sub
    End If
#End If

    oldSel = wsOut.Range("S2").Value
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    On Error GoTo Fail

    For r = 2 To lastRow
        mindNo = Trim(CStr(wsIn.Cells(r, "B").Value))
        duid = Trim(CStr(wsIn.Cells(r, "C").Value))
        subcon = Trim(CStr(wsIn.Cells(r, "D").Value))
        siteAddr = CStr(wsIn.Cells(r, "F").Value)

        If mindNo <> "" Then
            If duid = "" Or subcon = "" Or Left(siteAddr, 5) = "DU ID" Then
                nSkip = nSkip + 1
                skipLog = skipLog & vbLf & "Baris " & r & " (" & mindNo & ")"
            Else
                Application.StatusBar = "Membuat MIND " & (nOk + 1) & ": " & mindNo
                wsOut.Range("S2").Value = mindNo
                wsOut.Calculate

                wsOut.Copy
                Set wbNew = ActiveWorkbook
                Set wsNew = wbNew.Worksheets(1)

                ' ubah semua rumus jadi nilai tetap
                For Each c In wsNew.UsedRange.Cells
                    If c.HasFormula Then c.Value = c.Value
                Next c
                On Error Resume Next
                wsNew.Range("S2").Validation.Delete
                On Error GoTo Fail
                wsNew.Range("S1:S3").Clear

                ' putuskan link ke file tools bila ada
                links = wbNew.LinkSources(xlExcelLinks)
                If Not IsEmpty(links) Then
                    For i = LBound(links) To UBound(links)
                        wbNew.BreakLink Name:=links(i), Type:=xlLinkTypeExcelLinks
                    Next i
                End If

                fName = CleanName(mindNo & "_" & duid & "_" & subcon) & ".xlsx"
                wbNew.SaveAs Filename:=folder & sep & fName, FileFormat:=xlOpenXMLWorkbook
                wbNew.Close SaveChanges:=False
                Set wbNew = Nothing
                nOk = nOk + 1
            End If
        End If
    Next r

Done:
    wsOut.Range("S2").Value = oldSel
    wbTool.Activate
    Application.StatusBar = False
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    If nSkip > 0 Then
        MsgBox nOk & " file MIND dibuat di:" & vbLf & folder & vbLf & vbLf & _
               nSkip & " baris dilewati (DU ID/Subcon kosong atau DU ID tidak ada di Data Mentah):" & skipLog, vbInformation
    Else
        MsgBox nOk & " file MIND dibuat di:" & vbLf & folder, vbInformation
    End If
    Exit Sub

Fail:
    Dim msg As String
    msg = "Berhenti di baris " & r & " (" & mindNo & "): " & Err.Description
    If Not wbNew Is Nothing Then wbNew.Close SaveChanges:=False
    Resume FailDone
FailDone:
    wsOut.Range("S2").Value = oldSel
    Application.StatusBar = False
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox msg & vbLf & nOk & " file sudah dibuat di:" & vbLf & folder, vbCritical
End Sub

Private Function CleanName(ByVal s As String) As String
    Dim bad As Variant, i As Long
    bad = Array("/", "\", ":", "*", "?", """", "<", ">", "|")
    For i = LBound(bad) To UBound(bad)
        s = Replace(s, bad(i), "-")
    Next i
    CleanName = Trim(s)
End Function

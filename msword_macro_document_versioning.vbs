'   # Microsoft Word - Automatic Document Versioning on Save                  '
'   By Joseph Juma                                                            '
'                                                                             '
'   ## Version                                                                '
'   v1.0.0                                                                    '
'                                                                             '
'   ## About                                                                  '
'   A macro that automatically appends a version suffix to a Microsoft word   '
'   document. The version has the format "( vYYYY.MM.DD.####)" where, "YYYY"  '
'   is a 4-digit year, "MM" is a 2-digit month, "DD" is a 2-digit day, and    '
'   "####" is a 4-digit version number. Just don't save more than 9999 times  '
'   in a single day, or it will throw an error!                               '
'                                                                             '
'   ## License                                                                '
'   Copyright 2026 Joseph Juma
'                                                                             '
'   Permission is hereby granted, free of charge, to any person obtaining a   '
'   copy of this software and associated documentation files                  '
'   (the “Software”), to deal in the Software without restriction,            '
'   including without limitation the rights to use, copy, modify, merge,      '
'   publish, distribute, sublicense, and/or sell copies of the Software,      '
'   and to permit persons to whom the Software is furnished to do so,         '
'   subject to the following conditions:                                      '
'   The above copyright notice and this permission notice shall be included   '
'   in all copies or substantial portions of the Software.                    '
'                                                                             '
'   THE SOFTWARE IS PROVIDED “AS IS”, WITHOUT WARRANTY OF ANY KIND, EXPRESS   '
'   OR IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF                '
'   MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT.    '
'   IN NO EVENT SHALL THE AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY      '
'   CLAIM, DAMAGES OR OTHER LIABILITY, WHETHER IN AN ACTION OF CONTRACT,      '
'   TORT OR OTHERWISE, ARISING FROM, OUT OF OR IN CONNECTION WITH THE         '
'   SOFTWARE OR THE USE OR OTHER DEALINGS IN THE SOFTWARE.                    '
'                                                                             '
'   ## LLM Disclosure                                                         '
'   -   I'm unfamiliar with VBScript in Microsoft Word, so an LLM was used    '
'       to learn syntaxes, suggest improvements, and spot bugs.               '
'                                                                             '
'   -   Each line of code was written and reviewed by me (a  human).          '
'                                                                             '

' Options '
Option Explicit ' Force every variable to be defined before use.

' Macros '
Sub FileSave()

    ' Overrides the default save behavior to save as with an automatically    '
    ' incrementing filename.                                                  '

    ' Define some variables for the versioning '
    Dim documentPath As String
    Dim documentName As String
    Dim documentBaseName As String
    Dim documentExtension As String

    Dim dateString As String
    Dim versionNumber As Integer
    Dim versionString As String
    Dim versionSuffix As String

    Dim newDocumentName As String

    Dim versionSearchPattern As String
    Dim highestFoundVersionFile As String
    Dim highestFoundVersion As Integer

    ' If document hasn't ever been saved, do the normal save as.
    If ActiveDocument.Path = "" Then
        Dialogs(wdDialogFileSaveAs).Show
        Exit Sub
    End If

    ' Get the document path and name '
    documentPath = ActiveDocument.Path & Application.PathSeparator ' e.g. path + "\" in other langs.
    documentName = ActiveDocument.Name

    ' Separate the file extension (.docx or .docm) from the document name. '
    documentExtension = Mid(documentName, InStrRev(documentName, "."))
    documentBaseName = Left(documentName, InStrRev(documentName, ".") - 1)

    ' Generate today's date string. '
    dateString = Format(Date, "yyyy.mm.dd")

    ' Set the default version number. '
    versionNumber = 1

    ' If the name already has version data in it... '
    versionSuffix = Right(documentBaseName, 19)
    If versionSuffix Like " (v####.##.##.####)" Then
        
        If Mid(versionSuffix, 4, 10) = dateString Then  '@note: VBScript indices start at 1, not 0.
            ' Get the version number from it, and increment by 1. '
            versionNumber = CInt(Mid(versionSuffix, 15, 4)) + 1
        End If

        ' Strip the old version from the document's name. `
        documentBaseName = Left(documentBaseName, Len(documentBaseName) - 19)

    End If

    ' Build a version search pattern. '
    versionSearchPattern = documentPath & documentBaseName & " (v" & dateString & ".????)" & documentExtension
    highestFoundVersionFile = Dir(versionSearchPattern)

    ' Find the highest version number copy of the file in the current directory. '
    Do While highestFoundVersionFile <> ""

        versionString = Mid(highestFoundVersionFile, Len(highestFoundVersionFile) - Len(documentExtension) - 4, 4)
        
        If versionString Like "####" Then

            highestFoundVersion = CInt(versionString)

            if highestFoundVersion >= versionNumber Then
                versionNumber = highestFoundVersion + 1
            End If

        End If

        highestFoundVersionFile = Dir()

    Loop

    ' Check we don't exceed 9999 versions in a day, cuz it'll cause errors. '
    If versionNumber > 9999 Then
        MsgBox "Daily file version limit exceeded. Wtf man?", vbExclamation
        Exit Sub
    End If

    ' Construct the final versioned document name. '
    newDocumentName = documentPath & documentBaseName & _
    " (v" & dateString & "." & Format(versionNumber, "0000") & ")" & documentExtension

    ' Save the file, without adding it to the recent files list automatically. '
    ActiveDocument.SaveAs2 Filename:=newDocumentName, AddToRecentFiles:=False

    ' Define some variables for the recent files list stuff. '
    Dim i as Integer
    Dim recentName As String
    Dim recentSuffix As String

    ' For each recent file... '
    For i = RecentFiles.Count To 1 Step -1

        ' If that file is in the same path as this document... '
        If StrComp(RecentFiles(i).Path, ActiveDocument.Path, vbTextCompare) = 0 Then

            ' Get the file name and suffix. '
            recentName = RecentFiles(i).Name
            recentSuffix = Mid(recentName, Len(documentBaseName) + 1, 19)

            ' If the suffix matches our versioning. '
            If recentSuffix Like " (v####.##.##.####)" Then

                ' If that files a version of this file... '
                If StrComp(recentName, documentBaseName & recentSuffix & documentExtension, vbTextCompare) = 0 Then

                    ' Delete it from recent files list. '
                    If StrComp(recentName, ActiveDocument.Name, vbTextCompare) < 0 Then
                        RecentFiles(i).Delete
                    End If

                End If
            
            ' Otherwise, if suffix doesn't match our versioning, but it's still one of the past files... '
            ElseIf StrComp(recentName, documentBaseName & documentExtension, vbTextCompare) = 0 Then
                RecentFiles(i).Delete
            End If
        End If
    Next i

' Add the newest version.
RecentFiles.Add Document:=ActiveDocument.FullName

End Sub

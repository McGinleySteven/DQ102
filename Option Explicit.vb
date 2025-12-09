Option Explicit

' =======================================================
' MAIN MACRO: Match full hostname with "english." and "en." stripped
' =======================================================
Sub CopyMatchedText_FullDomainMatch()
    Dim wsOther As Worksheet, wsMaster As Worksheet
    Dim lastRowOther As Long, lastRowMaster As Long
    Dim i As Long, j As Long
    Dim urlToFind As String, fullText As String
    Dim matchRow As Variant
    Dim masterDomains() As String
    
    ' Set sheets
    Set wsOther = ThisWorkbook.Sheets("Other School Name")
    Set wsMaster = ThisWorkbook.Sheets("Master Academic")
    
    ' Get last rows
    lastRowOther = wsOther.Cells(wsOther.Rows.Count, "J").End(xlUp).Row
    lastRowMaster = wsMaster.Cells(wsMaster.Rows.Count, "M").End(xlUp).Row
    
    ' Store cleaned FULL hostnames from Master for faster lookup
    ReDim masterDomains(1 To lastRowMaster - 1)
    For j = 2 To lastRowMaster
        masterDomains(j - 1) = CleanFullDomain(wsMaster.Cells(j, "M").Value)
    Next j
    
    ' Loop through "Other School Name"
    For i = 2 To lastRowOther
        fullText = wsOther.Cells(i, "J").Value
        urlToFind = CleanFullDomain(ExtractURL(fullText))
        
        If urlToFind <> "" Then
            ' Exact match lookup
            matchRow = Application.Match(urlToFind, masterDomains, 0)
            
            If Not IsError(matchRow) Then
                wsOther.Cells(i, "I").Value = wsMaster.Cells(matchRow + 1, "D").Value
            Else
                wsOther.Cells(i, "I").Value = "No match found"
            End If
        Else
            wsOther.Cells(i, "I").Value = "No URL found"
        End If
    Next i
    
    MsgBox "Done! Matches copied to column I.", vbInformation
End Sub

' =======================================================
' Extract first usable URL from text
' Handles: Google redirects, http/https, bare domains
' =======================================================
Function ExtractURL(ByVal text As String) As String
    Dim parts() As String, part As String, i As Long
    Dim realURL As String, pos As Long
    
    parts = Split(text, ",")
    
    For i = LBound(parts) To UBound(parts)
        part = Trim(parts(i))
        
        ' Case 1: Google redirect link
        If part Like "https://www.google.com/url*" Then
            pos = InStr(part, "url=")
            If pos > 0 Then
                realURL = Mid(part, pos + 4)
                If InStr(realURL, "&") > 0 Then
                    realURL = Left(realURL, InStr(realURL, "&") - 1)
                End If
                ExtractURL = realURL
                Exit Function
            End If
        End If
        
        ' Case 2: full URL
        If part Like "http://*" Or part Like "https://*" Then
            ExtractURL = part
            Exit Function
        End If
        
        ' Case 3: bare domain (must contain a dot and no spaces)
        If InStr(part, ".") > 0 And InStr(part, " ") = 0 Then
            ExtractURL = "http://" & part   ' normalize
            Exit Function
        End If
    Next i
End Function

' =======================================================
' Clean FULL domain and remove "english." and "en." subdomains
' =======================================================
Function CleanFullDomain(ByVal url As String) As String
    Dim temp As String
    
    If Len(url) = 0 Then Exit Function
    
    ' Normalize
    temp = LCase(url)
    temp = Replace(temp, "https://", "")
    temp = Replace(temp, "http://", "")
    temp = Replace(temp, "www.", "")
    
    ' Remove path/query/anchor
    If InStr(temp, "/") > 0 Then temp = Left(temp, InStr(temp, "/") - 1)
    If InStr(temp, "?") > 0 Then temp = Left(temp, InStr(temp, "?") - 1)
    If InStr(temp, "#") > 0 Then temp = Left(temp, InStr(temp, "#") - 1)
    
    ' Remove the "english." or "en." subdomain if present
    If Left(temp, 8) = "english." Then
        temp = Mid(temp, 9)
    ElseIf Left(temp, 3) = "en." Then
        temp = Mid(temp, 4)
    End If
    
    ' Return cleaned hostname
    CleanFullDomain = Trim(temp)
End Function

Attribute VB_Name = "MMUWordCount"
Option Explicit

' MMU Word Count
' Generated with assistance from Microsoft Copilot, December 2026.
' Unofficial tool. Verify your assignment's word-count rules.

Public Sub MMU_Word_Count()
    Dim doc As Document
    Dim para As Paragraph
    Dim tbl As Table
    Dim rng As Range
    Dim refStart As Long
    Dim totalWords As Long
    Dim tableWords As Long
    Dim captionWords As Long
    Dim referenceWords As Long
    Dim adjustedWords As Long
    Dim heading As String
    Dim styleName As String

    Set doc = ActiveDocument
    totalWords = doc.Content.ComputeStatistics(wdStatisticWords)
    refStart = doc.Content.End

    For Each para In doc.Paragraphs
        heading = LCase$(Trim$(Replace(para.Range.Text, vbCr, "")))
        If heading = "references" Or heading = "bibliography" Or _
           heading = "reference list" Then
            refStart = para.Range.Start
            Exit For
        End If
    Next para

    If refStart < doc.Content.End Then
        Set rng = doc.Range(refStart, doc.Content.End)
        referenceWords = rng.ComputeStatistics(wdStatisticWords)
    End If

    For Each tbl In doc.Tables
        If tbl.Range.Start < refStart Then
            Set rng = tbl.Range.Duplicate
            If rng.End > refStart Then rng.End = refStart
            tableWords = tableWords + rng.ComputeStatistics(wdStatisticWords)
        End If
    Next tbl

    For Each para In doc.Paragraphs
        If para.Range.Start >= refStart Then Exit For
        styleName = ""
        On Error Resume Next
        styleName = para.Range.Style.NameLocal
        On Error GoTo 0
        If LCase$(styleName) = "caption" And _
           Not para.Range.Information(wdWithInTable) Then
            captionWords = captionWords + _
                para.Range.ComputeStatistics(wdStatisticWords)
        End If
    Next para

    adjustedWords = totalWords - tableWords - captionWords - referenceWords

    MsgBox "MMU ASSIGNMENT WORD COUNT" & vbCrLf & _
           "-----------------------------" & vbCrLf & _
           "Total words: " & totalWords & vbCrLf & _
           "Tables excluded: " & tableWords & vbCrLf & _
           "Captions excluded: " & captionWords & vbCrLf & _
           "References excluded: " & referenceWords & vbCrLf & _
           "-----------------------------" & vbCrLf & _
           "MMU WORD COUNT: " & adjustedWords, _
           vbInformation, "MMU Word Count"
End Sub

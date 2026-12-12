# Remove All Animations From All the Slides:
```
Sub RemoveAllAnimationsFromAllSlides()
    Dim sld As Slide
    Dim eff As Effect
    Dim i As Long
    Dim removedCount As Long
    
    If ActivePresentation Is Nothing Then
        MsgBox "No open presentation found.", vbExclamation, "Remove Animations"
        Exit Sub
    End If
    
    removedCount = 0
    
    For Each sld In ActivePresentation.Slides
        ' Loop backwards so deleting items doesn't skip the next index
        For i = sld.TimeLine.MainSequence.Count To 1 Step -1
            sld.TimeLine.MainSequence(i).Delete
            removedCount = removedCount + 1
        Next i
        
        ' Also clear interactive/trigger sequences if any exist
        If sld.TimeLine.InteractiveSequences.Count > 0 Then
            Dim seq As Sequence
            For Each seq In sld.TimeLine.InteractiveSequences
                For i = seq.Count To 1 Step -1
                    seq(i).Delete
                    removedCount = removedCount + 1
                Next i
            Next seq
        End If
    Next sld
    
    MsgBox "Done! Removed " & removedCount & " animation(s) across all slides.", vbInformation, "Remove Animations"
End Sub
```
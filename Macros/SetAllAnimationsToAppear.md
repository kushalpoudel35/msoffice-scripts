# Set all the animations in all slides to "Appear" type:
```
Sub SetAllAnimationsToAppear()
    Dim sld As Slide
    Dim eff As Effect
    Dim seq As Sequence
    Dim updatedCount As Long
    
    If ActivePresentation Is Nothing Then
        MsgBox "No open presentation found.", vbExclamation, "Animations to Appear"
        Exit Sub
    End If
    
    updatedCount = 0
    
    For Each sld In ActivePresentation.Slides
        ' Update main sequence animations
        For Each eff In sld.TimeLine.MainSequence
            On Error Resume Next
            eff.EffectType = msoAnimEffectAppear
            If Err.Number = 0 Then
                updatedCount = updatedCount + 1
            End If
            On Error GoTo 0
        Next eff
        
        ' Update interactive/trigger sequence animations if any exist
        If sld.TimeLine.InteractiveSequences.Count > 0 Then
            For Each seq In sld.TimeLine.InteractiveSequences
                For Each eff In seq
                    On Error Resume Next
                    eff.EffectType = msoAnimEffectAppear
                    If Err.Number = 0 Then
                        updatedCount = updatedCount + 1
                    End If
                    On Error GoTo 0
                Next eff
            Next seq
        End If
    Next sld
    
    MsgBox "Done! Changed " & updatedCount & " animation(s) to Appear.", vbInformation, "Animations to Appear"
End Sub
```
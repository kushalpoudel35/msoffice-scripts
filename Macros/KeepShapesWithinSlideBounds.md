# Keep Shapes Within Slide Bounds (if shapes are out of the slide field):
```
Sub KeepShapesWithinSlideBounds()
    Dim sld As Slide
    Dim shp As Shape
    Dim slideW As Single
    Dim slideH As Single
    Dim margin As Single
    Dim adjustedCount As Long
    Dim changed As Boolean
    
    If ActivePresentation Is Nothing Then
        MsgBox "No open presentation found.", vbExclamation, "Keep Shapes In Bounds"
        Exit Sub
    End If
    
    slideW = ActivePresentation.PageSetup.SlideWidth
    slideH = ActivePresentation.PageSetup.SlideHeight
    margin = 12 ' Small breathing room (in points) from slide edges
    adjustedCount = 0
    
    For Each sld In ActivePresentation.Slides
        For Each shp In sld.Shapes
            changed = False
            
            ' Shrink oversized shape if wider/taller than usable slide area
            If shp.Width > (slideW - 2 * margin) Then
                shp.Width = slideW - 2 * margin
                changed = True
            End If
            
            If shp.Height > (slideH - 2 * margin) Then
                shp.Height = slideH - 2 * margin
                changed = True
            End If
            
            ' Pull right edge back inside slide
            If (shp.Left + shp.Width) > (slideW - margin) Then
                shp.Left = (slideW - margin) - shp.Width
                changed = True
            End If
            
            ' Pull left edge back inside slide
            If shp.Left < margin Then
                shp.Left = margin
                changed = True
            End If
            
            ' Pull bottom edge back inside slide
            If (shp.Top + shp.Height) > (slideH - margin) Then
                shp.Top = (slideH - margin) - shp.Height
                changed = True
            End If
            
            ' Pull top edge back inside slide
            If shp.Top < margin Then
                shp.Top = margin
                changed = True
            End If
            
            If changed Then
                adjustedCount = adjustedCount + 1
            End If
        Next shp
    Next sld
    
    MsgBox "Done! Adjusted " & adjustedCount & " out-of-bounds shape(s).", vbInformation, "Keep Shapes In Bounds"
End Sub
```
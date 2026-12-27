# Clear All Transitions
```
Sub ClearAllTransitions()
    Dim sld As Slide
    Dim des As Design
    Dim clr As CustomLayout

    ' Clear transitions on existing slides
    For Each sld In ActivePresentation.Slides
        sld.SlideShowTransition.EntryEffect = ppEffectNone
    Next sld

    ' Clear transitions on slide masters and layouts
    For Each des In ActivePresentation.Designs
        des.SlideMaster.SlideShowTransition.EntryEffect = ppEffectNone
        For Each clr In des.SlideMaster.CustomLayouts
            clr.SlideShowTransition.EntryEffect = ppEffectNone
        Next clr
    Next des

    MsgBox "All slide and layout transitions cleared.", vbInformation
End Sub
```
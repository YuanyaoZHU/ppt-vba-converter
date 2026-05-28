# PPT VBA Converter

Convert HTML/CSS static slides to editable PowerPoint VBA macros. Designed for 16:9 presentation templates with top/bottom blue bars.

## When to Use

When the user asks to:
- Convert HTML slides to PowerPoint VBA
- Generate `.bas` files for PPT slides
- Create VBA macros to build PPT slides programmatically
- "做PPT" / "做第X页" / "生成VBA"

**Not for:** python-pptx, screenshots, or manual PPT editing.

## Workflow

1. **Locate source**: Find the HTML file (usually named `*.html` in the project output directory).
2. **Read target slides**: Extract the specific slide(s) requested from the HTML.
3. **Read CSS**: Understand the styling rules for those slides (colors, fonts, layout).
4. **Generate VBA**: Write one `.bas` file per slide with a `CreateSlideNN_Name()` subroutine.
5. **Self-check**: Scan the generated VBA for known pitfalls before delivery.
6. **Deliver**: Report the file path and ask user to copy-paste into PPT VBA editor (Alt+F11).

## Canvas Specs

- **PowerPoint 16:9 canvas**: 960 x 540 points
- **Content safe zone**: y=55 (below top blue bar) to y=485 (above bottom blue bar)
- **Head-bar standard height**: 48px → y=55 to y=103
- **Content area**: y=105 to y=480

## Color Mapping (CSS → VBA RGB)

Use **exact RGB values**. Never use hex directly.

```vba
' --c-primary:      #0E3D72  → RGB(14, 61, 114)
' --c-primary-dark: #082549  → RGB(8, 37, 73)
' --c-primary-light:#1F5A9C  → RGB(31, 90, 156)
' --c-accent:       #C8102E  → RGB(200, 16, 46)
' --c-gold:         #C8A96A  → RGB(200, 169, 106)
' --c-gold-light:   #E8D8B0  → RGB(232, 216, 176)
' --c-bg-soft:      #F4F7FB  → RGB(244, 247, 251)
' --c-bg-section:   #EAF1F9  → RGB(234, 241, 249)
' --c-text:         #1A2740  → RGB(26, 39, 64)
' --c-text-soft:    #4D5B73  → RGB(77, 91, 115)
' --c-text-muted:   #8A93A6  → RGB(138, 147, 166)
' --c-border:       #D9E1EC  → RGB(217, 225, 236)
' --c-success:      #2E8B57  → RGB(46, 139, 87)
' --c-warning:      #D97706  → RGB(217, 119, 6)
```

## Font Size Standard

CSS px values are too small for PPT. Apply this mapping:

| CSS px | PPT pt |
|--------|--------|
| 72px (hero title) | 42-48pt |
| 48px | 28-32pt |
| 36px | 20-22pt |
| 34px | 20pt |
| 28px | 16-17pt |
| 26px | 15-16pt |
| 22px | 13-14pt |
| 20px | 12pt |
| 18px | 11pt |
| 16px | 10pt |
| 14px | 9pt |
| 12px | 8pt |
| 10px | 7-8pt |
| 9px | 7pt |

**Font names**: Chinese text → "微软雅黑", numbers/English → "Arial".

## Layout Patterns

### Standard Head-Bar (every non-cover slide)

```vba
Dim hbY As Single: hbY = 55
Dim padL As Single: padL = 35

' Blue underline
Set shp = sld.Shapes.AddShape(msoShapeRectangle, 0, hbY + 38, 960, 2)
shp.Line.Visible = msoFalse: shp.Fill.ForeColor.RGB = RGB(14, 61, 114)

' Number badge (e.g., "03")
Set shp = sld.Shapes.AddShape(msoShapeRectangle, padL, hbY + 4, 30, 30)
shp.Line.Visible = msoFalse: shp.Fill.ForeColor.RGB = RGB(14, 61, 114)
Set shp = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, padL, hbY + 4, 30, 30)
With shp.TextFrame
    .TextRange.Text = "03": .TextRange.Font.Name = "Arial": .TextRange.Font.Size = 17
    .TextRange.Font.Color.RGB = RGB(255, 255, 255): .TextRange.Font.Bold = msoTrue
    .TextRange.ParagraphFormat.Alignment = ppAlignCenter
End With

' Title
Set shp = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, padL + 38, hbY + 4, 560, 30)
With shp.TextFrame
    .TextRange.Text = "中文标题": .TextRange.Font.Name = "微软雅黑"
    .TextRange.Font.Size = 17: .TextRange.Font.Color.RGB = RGB(14, 61, 114)
    .TextRange.Font.Bold = msoTrue
End With

' English subtitle (right aligned)
Set shp = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 720, hbY + 4, 210, 30)
With shp.TextFrame
    .TextRange.Text = "ENGLISH SUBTITLE": .TextRange.Font.Name = "Arial"
    .TextRange.Font.Size = 10: .TextRange.Font.Color.RGB = RGB(138, 147, 166)
    .TextRange.ParagraphFormat.Alignment = ppAlignRight
End With
```

### Slide initialization

```vba
Dim pres As Presentation
Dim sld As Slide
Dim shp As Shape
Dim i As Integer

Set pres = ActivePresentation
Dim sldIdx As Integer: sldIdx = XX  ' target slide number
If pres.Slides.Count < sldIdx Then
    pres.Slides.Add pres.Slides.Count + 1, ppLayoutBlank
End If
Set sld = pres.Slides(sldIdx)
Do While sld.Shapes.Count > 0: sld.Shapes(1).Delete: Loop
```

### Common element patterns

**Card with left accent line:**
```vba
' Background
Set shp = sld.Shapes.AddShape(msoShapeRectangle, x, y, w, h)
With shp
    .Line.Visible = msoTrue: .Line.ForeColor.RGB = RGB(217, 225, 236)
    .Line.Weight = 1: .Fill.ForeColor.RGB = RGB(255, 255, 255)
End With
' Left accent
Set shp = sld.Shapes.AddShape(msoShapeRectangle, x, y, 3, h)
shp.Line.Visible = msoFalse: shp.Fill.ForeColor.RGB = RGB(14, 61, 114)
```

**Blue gradient highlight block:**
```vba
Set shp = sld.Shapes.AddShape(msoShapeRectangle, x, y, w, h)
With shp
    .Line.Visible = msoFalse
    .Fill.TwoColorGradient msoGradientDiagonalUp, 2
    .Fill.ForeColor.RGB = RGB(14, 61, 114)
    .Fill.BackColor.RGB = RGB(31, 90, 156)
End With
```

**Rounded pill badge:**
```vba
Set shp = sld.Shapes.AddShape(msoShapeRoundedRectangle, x, y, w, h)
With shp
    .Line.Visible = msoFalse: .Fill.ForeColor.RGB = RGB(14, 61, 114)
    .Adjustments(1) = 0.3  ' corner radius
End With
```

**Image placeholder:**
```vba
Set shp = sld.Shapes.AddShape(msoShapeRectangle, x, y, w, h)
With shp
    .Line.Visible = msoTrue: .Line.ForeColor.RGB = RGB(217, 225, 236)
    .Line.Weight = 1: .Fill.ForeColor.RGB = RGB(245, 247, 250)
End With
Set shp = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, x, y + h/2 - 10, w, 20)
With shp.TextFrame.TextRange
    .Text = "[图片占位] filename.jpg": .Font.Name = "微软雅黑"
    .Font.Size = 10: .Font.Color.RGB = RGB(138, 147, 166)
    .ParagraphFormat.Alignment = ppAlignCenter
End With
```

**Text with partial character emphasis:**
```vba
With shp.TextFrame.TextRange
    .Text = "全文内容"
    .Font.Name = "微软雅黑": .Font.Size = 10: .Font.Color.RGB = RGB(77, 91, 115)
    ' Emphasize specific characters
    .Characters(13, 6).Font.Color.RGB = RGB(220, 38, 38)
    .Characters(13, 6).Font.Bold = msoTrue
End With
```

## CRITICAL Pitfalls (MUST check)

### 1. VBA is CASE-INSENSITIVE
`gY` and `gy` are the SAME variable. **Never declare a variable inside a loop if a same-named (case-insensitive) variable exists outside.**

**WRONG:**
```vba
Dim gY As Single: gY = 100
For i = 1 To 5
    Dim gy As Single: gy = gY + i * 30  ' COMPILE ERROR: duplicate declaration
    ...
Next i
```

**CORRECT:**
```vba
Dim gY As Single: gY = 100
For i = 1 To 5
    Dim itemY As Single: itemY = gY + i * 30
    ...
Next i
```

### 2. Do NOT use these properties (cause compile/runtime errors)
- ❌ `.VerticalAnchor` on TextRange (it's a TextFrame property, not TextRange)
- ❌ `.LineRuleWithin` or `.LinesWithin` on TextRange (not valid in many PPT versions)
- ❌ `.Fill.Transparency` on shapes (not supported, use solid fill instead)

### 3. Block If/Then only
Never mix single-line If with ElseIf/End If.

**WRONG:**
```vba
If i = 1 Then x = 1: y = 2  ' single-line
ElseIf i = 2 Then            ' ERROR: no matching If
    x = 2
End If
```

**CORRECT:**
```vba
If i = 1 Then
    x = 1: y = 2
ElseIf i = 2 Then
    x = 2
End If
```

### 4. Slide index safety
Always auto-create slides to avoid "index out of range":
```vba
If pres.Slides.Count < sldIdx Then
    pres.Slides.Add pres.Slides.Count + 1, ppLayoutBlank
End If
Set sld = pres.Slides(sldIdx)
```

### 5. Arrays must be declared before use
```vba
Dim arr(1 To 5) As String   ' Correct
arr(1) = "value"            ' Must come AFTER Dim
```

## Self-Check Checklist

Before delivering each `.bas` file, scan for:

- [ ] No `Dim` inside For loops that conflicts with outer-scope variables (case-insensitive)
- [ ] No `.VerticalAnchor`, `.LineRuleWithin`, `.LinesWithin`, `.Fill.Transparency`
- [ ] All `If` blocks use `Then` + newline, never single-line `If ... ElseIf`
- [ ] Slide index safety guard present
- [ ] Arrays declared before assignment
- [ ] Font sizes enlarged per the size mapping table
- [ ] Content stays within y=55 to y=485
- [ ] RGB values are exact integers (e.g. `RGB(14, 61, 114)` not approximate)

## Output Convention

- One `.bas` file per slide
- File naming: `SlideNN_Description.bas`
- Subroutine naming: `CreateSlideNN_Description()`
- Save in the project's `output/` directory alongside the HTML source
- Always end with: `MsgBox "Slide NN 已生成！", vbInformation, "完成"`

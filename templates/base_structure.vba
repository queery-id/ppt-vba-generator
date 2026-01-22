' ==========================================
' HELPER FUNCTIONS (BASE STRUCTURE)
' ==========================================

Sub FormatSlideBackground(sld As Slide, clr As Long)
    sld.FollowMasterBackground = msoFalse
    sld.Background.Fill.Solid
    sld.Background.Fill.ForeColor.RGB = clr
End Sub

Sub AddHeader(sld As Slide, title As String, clr As Long)
    Dim shp As Shape
    ' Accent Bar
    Set shp = sld.Shapes.AddShape(msoShapeRectangle, 40, 40, 5, 50)
    shp.Fill.ForeColor.RGB = clr
    shp.Line.Visible = msoFalse
    
    ' Title Text
    Set shp = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 60, 40, 800, 50)
    With shp.TextFrame2.TextRange
        .Text = title
        .Font.Size = 36
        .Font.Name = "Georgia"
        .Font.Fill.ForeColor.RGB = RGB(60, 60, 60)
        .Font.Bold = msoTrue
    End With
End Sub

Sub AddContentBox(sld As Slide, x As Single, y As Single, w As Single, h As Single, title As String, content As String, clr As Long)
    Dim shp As Shape
    
    ' Box Background
    Set shp = sld.Shapes.AddShape(msoShapeRoundedRectangle, x, y, w, h)
    shp.Fill.ForeColor.RGB = RGB(255, 255, 255) ' White Card
    shp.Line.Visible = msoFalse
    shp.Shadow.Visible = msoTrue
    shp.Shadow.Blur = 10
    shp.Shadow.Transparency = 0.8
    
    ' Title Strip
    Set shp = sld.Shapes.AddShape(msoShapeRoundedRectangle, x, y, w, 40)
    shp.Fill.ForeColor.RGB = clr
    shp.Line.Visible = msoFalse
    
    ' Title Text
    Set shp = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, x + 15, y + 8, w - 30, 30)
    With shp.TextFrame2.TextRange
        .Text = title
        .Font.Size = 14
        .Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .Font.Bold = msoTrue
    End With
    
    ' Content Text
    Set shp = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, x + 15, y + 50, w - 30, h - 60)
    With shp.TextFrame2.TextRange
        .Text = content
        .Font.Size = 12
        .Font.Fill.ForeColor.RGB = RGB(80, 80, 80)
    End With
End Sub

Sub AddRedFlagBox(sld As Slide, x As Single, y As Single, w As Single, h As Single, content As String)
    Dim shp As Shape
    ' Box
    Set shp = sld.Shapes.AddShape(msoShapeRoundedRectangle, x, y, w, h)
    shp.Fill.ForeColor.RGB = RGB(250, 230, 230) ' Light Red
    shp.Line.ForeColor.RGB = RGB(200, 100, 100)
    shp.Line.Weight = 2
    
    ' Text
    Set shp = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, x + 20, y + 20, w - 40, h - 40)
    With shp.TextFrame2.TextRange
        .Text = content
        .Font.Size = 14
        .Font.Fill.ForeColor.RGB = RGB(150, 50, 50)
        .Font.Bold = msoTrue
        .ParagraphFormat.Alignment = msoAlignCenter
    End With
End Sub

Sub AddQuoteBox(sld As Slide, quote As String, author As String, clrText As Long)
    Dim shp As Shape
    
    ' Quote Text
    Set shp = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 100, 150, 760, 200)
    With shp.TextFrame2.TextRange
        .Text = quote
        .Font.Size = 32
        .Font.Name = "Georgia"
        .Font.Fill.ForeColor.RGB = clrText
        .Font.Italic = msoTrue
        .ParagraphFormat.Alignment = msoAlignCenter
    End With
    
    ' Author
    Set shp = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 100, 350, 760, 50)
    With shp.TextFrame2.TextRange
        .Text = "- " & author
        .Font.Size = 18
        .Font.Fill.ForeColor.RGB = clrText
        .ParagraphFormat.Alignment = msoAlignCenter
    End With
End Sub

Sub AddActionItem(sld As Slide, x As Single, y As Single, num As String, title As String, desc As String, clr As Long)
    Dim shp As Shape
    
    ' Card
    Set shp = sld.Shapes.AddShape(msoShapeRoundedRectangle, x, y, 400, 120)
    shp.Fill.ForeColor.RGB = RGB(255, 255, 255)
    shp.Line.Visible = msoFalse
    
    ' Number Circle
    Set shp = sld.Shapes.AddShape(msoShapeOval, x + 20, y + 20, 40, 40)
    shp.Fill.ForeColor.RGB = clr
    shp.Line.Visible = msoFalse
    
    Set shp = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, x + 20, y + 28, 40, 30)
    With shp.TextFrame2.TextRange
        .Text = num
        .Font.Size = 16
        .Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .Font.Bold = msoTrue
        .ParagraphFormat.Alignment = msoAlignCenter
    End With
    
    ' Title
    Set shp = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, x + 70, y + 20, 300, 30)
    With shp.TextFrame2.TextRange
        .Text = title
        .Font.Size = 14
        .Font.Fill.ForeColor.RGB = RGB(60, 60, 60)
        .Font.Bold = msoTrue
    End With
    
    ' Desc
    Set shp = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, x + 70, y + 55, 300, 50)
    With shp.TextFrame2.TextRange
        .Text = desc
        .Font.Size = 11
        .Font.Fill.ForeColor.RGB = RGB(100, 100, 100)
    End With
End Sub

Sub AddOrganicShape(sld As Slide, x As Single, y As Single, w As Single, h As Single, clr As Long, transp As Single)
    Dim shp As Shape
    Set shp = sld.Shapes.AddShape(msoShapeOval, x, y, w, h)
    shp.Fill.ForeColor.RGB = clr
    shp.Fill.Transparency = transp
    shp.Line.Visible = msoFalse
End Sub

Sub AddBadge(sld As Slide, x As Single, y As Single, w As Single, h As Single, txt As String, clrTxt As Long, clrBg As Long)
    Dim shp As Shape
    Set shp = sld.Shapes.AddShape(msoShapeRoundedRectangle, x, y, w, h)
    shp.Fill.ForeColor.RGB = clrBg
    shp.Line.Visible = msoFalse
    
    Set shp = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, x, y + 5, w, h)
    With shp.TextFrame2.TextRange
        .Text = txt
        .Font.Size = 10
        .Font.Fill.ForeColor.RGB = clrTxt
        .Font.Bold = msoTrue
        .ParagraphFormat.Alignment = msoAlignCenter
    End With
End Sub

Sub AddFooter(sld As Slide, txt As String, clr As Long)
    Dim shp As Shape
    Set shp = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 60, 500, 840, 20)
    With shp.TextFrame2.TextRange
        .Text = txt
        .Font.Size = 10
        .Font.Fill.ForeColor.RGB = clr
        .ParagraphFormat.Alignment = msoAlignCenter
    End With
End Sub

Sub AddNoteBox(sld As Slide, x As Single, y As Single, w As Single, h As Single, txt As String)
    Dim shp As Shape
    Set shp = sld.Shapes.AddShape(msoShapeRoundedRectangle, x, y, w, h)
    shp.Fill.ForeColor.RGB = RGB(230, 230, 230)
    shp.Line.Visible = msoFalse
    
    Set shp = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, x + 10, y + 10, w - 20, h - 20)
    With shp.TextFrame2.TextRange
        .Text = txt
        .Font.Size = 11
        .Font.Fill.ForeColor.RGB = RGB(80, 80, 80)
        .ParagraphFormat.Alignment = msoAlignCenter
    End With
End Sub

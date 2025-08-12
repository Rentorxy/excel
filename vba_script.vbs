Sub CreateCirclesFromCells()
    ' Toto makro vytvorí kruhové tvary z vybraných buniek.
    ' Hodnota každej bunky bude zobrazená vo vnútri kruhu.

    Dim cell As Range
    Dim shp As Shape
    Dim selectionRange As Range

    ' Skontroluje, či používateľ niečo vybral
    If Not TypeName(Selection) = "Range" Then
        MsgBox "Najprv prosím vyberte bunky, z ktorých chcete vytvoriť kruhy.", vbInformation
        Exit Sub
    End If

    Set selectionRange = Selection

    ' Požiada o potvrdenie
    If MsgBox("Naozaj chcete vytvoriť klikateľné kruhy pre vybrané bunky? " & _
              "Existujúce tvary v týchto bunkách budú odstránené.", _
              vbYesNo + vbQuestion) = vbNo Then
        Exit Sub
    End If

    ' Najprv odstránime existujúce tvary vo vybranom rozsahu, aby sa neprekrývali
    For Each shp In ActiveSheet.Shapes
        If Not Intersect(shp.TopLeftCell, selectionRange) Is Nothing Then
            shp.Delete
        End If
    Next shp

    ' Prejde každú bunku vo výbere
    For Each cell In selectionRange
        ' Preskočí prázdne bunky
        If IsEmpty(cell.Value) Then GoTo NextCell

        Dim left As Double
        Dim top As Double
        Dim size As Double

        ' Vypočíta veľkosť a pozíciu kruhu
        ' Veľkosť bude menšia z rozmerov bunky, aby sa kruh zmestil
        If cell.Width < cell.Height Then
            size = cell.Width - 4 ' Malý okraj
        Else
            size = cell.Height - 4 ' Malý okraj
        End If

        ' Centrovanie kruhu v bunke
        left = cell.left + (cell.Width - size) / 2
        top = cell.top + (cell.Height - size) / 2

        ' Vytvorí ovál (ktorý bude kruhom)
        Set shp = ActiveSheet.Shapes.AddShape(msoShapeOval, left, top, size, size)

        With shp
            ' Vloží text z bunky do tvaru
            .TextFrame2.TextRange.Text = CStr(cell.Value)
            .TextFrame2.TextRange.Font.Size = 10 ' Môžete zmeniť veľkosť písma
            .TextFrame2.TextRange.Font.Bold = True
            .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter ' Horizontálne centrovanie
            .TextFrame2.VerticalAnchor = msoAnchorMiddle ' Vertikálne centrovanie

            ' Nastavenie farby a štýlu
            .Fill.ForeColor.RGB = RGB(79, 129, 189) ' Modrá výplň
            .Line.ForeColor.RGB = RGB(0, 0, 0) ' Čierny okraj
            .Line.Weight = 1 ' Hrúbka okraja

            ' Priradí makro, ktoré sa spustí po kliknutí
            .OnAction = "CircleClicked"
        End With

NextCell:
    Next cell

    MsgBox "Kruhy boli úspešne vytvorené!", vbInformation

End Sub

Sub CircleClicked()
    ' Toto makro sa spustí po kliknutí na ktorýkoľvek z vytvorených kruhov.
    ' Zobrazí adresu bunky, ktorá je pod kliknutým tvarom.

    Dim clickedShapeName As String
    Dim clickedShape As Shape
    Dim targetCell As Range

    ' Získa názov tvaru, na ktorý sa kliklo
    clickedShapeName = Application.Caller

    ' Nájde tvar podľa názvu
    Set clickedShape = ActiveSheet.Shapes(clickedShapeName)

    ' Získa bunku pod ľavým horným rohom tvaru
    Set targetCell = clickedShape.TopLeftCell

    ' Zobrazí správu
    MsgBox "Klikli ste na kruh pre bunku: " & targetCell.Address(False, False) & vbCrLf & _
           "Hodnota v bunke: " & targetCell.Value
End Sub

# VBA Makro na Kreslenie Kruhov v Exceli

Tento repozitár obsahuje VBA (Visual Basic for Applications) skript pre Microsoft Excel, ktorý umožňuje dynamicky generovať tvary kruhov na základe dát v bunkách.

Hlavná funkcionalita makra `CreateCirclesAtCoordinates` je vykresliť kruhy na presne zadaných X/Y súradniciach s priemerom definovaným v bunkách.

## Vlastnosti

- **Dynamické vytváranie:** Generuje kruhy na základe označených dát.
- **Presné pozicovanie:** Umiestňuje kruhy na X/Y súradnice (v mm) relatívne k nulovému bodu (štandardne bunka `A1`).
- **Definovaná veľkosť:** Priemer každého kruhu je určený hodnotou v bunke (v mm).
- **Interaktivita:** Po kliknutí na vygenerovaný kruh sa zobrazia jeho pôvodné parametre (súradnice a priemer).
- **Jednoduchá konfigurácia:** Nulový bod a jednotky sa dajú ľahko zmeniť na začiatku kódu.

---

## Návod na použitie

1.  **Pripravte si dáta:** Vytvorte si v Exceli tri stĺpce s dátami. Všetky hodnoty by mali byť v milimetroch.
    -   **1. stĺpec:** X-ová súradnica stredu kruhu.
    -   **2. stĺpec:** Y-ová súradnica stredu kruhu.
    -   **3. stĺpec:** Priemer kruhu.

    *Príklad:*
    | A | B | C |
    |---|---|---|
    | 50 | 50 | 30 |
    | 100| 80 | 50 |
    | 20 | 120| 25 |

2.  **Otvorte VBA Editor:** V Exceli stlačte klávesovú skratku `Alt + F11`.

3.  **Vložte nový modul:** V menu VBA editora kliknite na `Insert` -> `Module`.

4.  **Skopírujte kód:** Skopírujte celý obsah súboru [`draw_circles_macro.vba`](./draw_circles_macro.vba) a vložte ho do nového modulu.

5.  **Uložte súbor:** Zavrite VBA editor. Pri ukladaní súboru zvoľte typ **Excel Macro-Enabled Workbook (`*.xlsm`)**. Toto je kľúčový krok.

6.  **Spustite makro:**
    -   V Exceli **označte myšou všetky bunky s dátami** (v našom príklade rozsah `A1:C3`).
    -   Stlačte klávesovú skratku `Alt + F8` pre zobrazenie zoznamu makier.
    -   Vyberte makro `CreateCirclesAtCoordinates` a kliknite na `Run`.

7.  **Výsledok:** Na hárku sa vykreslia kruhy podľa vašich dát.

---

## Kompletný kód

```vba
Sub CreateCirclesAtCoordinates()
    ' --- KONFIGURÁCIA ---
    ' Nulový bod (0,0) pre súradnice. Štandardne je to ľavý horný roh bunky A1.
    Const originCellAddress As String = "A1"
    ' Predpokladané jednotky pre X, Y a priemer sú milimetre.
    Const coordinateUnits As String = "mm"
    ' -------------------

    Dim sel As Range
    Dim ws As Worksheet ' Objekt pre konkrétny hárok
    Dim dataRow As Range
    Dim origin As Range

    ' Konverzný faktor z milimetrov na body (Excel používa body)
    Const mmToPoints As Double = 72 / 25.4

    ' --- VALIDÁCIA VSTUPU ---
    If Not TypeName(Selection) = "Range" Then
        MsgBox "Najprv prosím vyberte dáta.", vbInformation
        Exit Sub
    End If

    ' Bezpečnejší spôsob, ako zistiť, s ktorým hárkom pracovať
    Set sel = Selection
    Set ws = sel.Worksheet

    If sel.Columns.Count <> 3 Then
        MsgBox "Prosím, vyberte presne tri stĺpce: " & vbCrLf & _
               "1. stĺpec: X súradnica (" & coordinateUnits & ")" & vbCrLf & _
               "2. stĺpec: Y súradnica (" & coordinateUnits & ")" & vbCrLf & _
               "3. stĺpec: Priemer kruhu (" & coordinateUnits & ")", vbCritical
        Exit Sub
    End If

    On Error Resume Next
    ' Použije sa konkrétny hárok 'ws' namiesto ActiveSheet
    Set origin = ws.Range(originCellAddress)
    On Error GoTo 0
    If origin Is Nothing Then
        MsgBox "Nulový bod '" & originCellAddress & "' nebol nájdený na hárku '" & ws.Name & "'.", vbCritical
        Exit Sub
    End If

    ' --- SPRACOVANIE ---
    Dim x_val As Double, y_val As Double, d_val As Double
    Dim x_points As Double, y_points As Double, d_points As Double
    Dim shp_left As Double, shp_top As Double
    Dim shp As Shape
    Dim skippedRows As Long

    If MsgBox("Naozaj chcete vytvoriť kruhy na zadaných súradniciach? " & _
              "UPOZORNENIE: Všetky existujúce tvary na tomto hárku '" & ws.Name & "' budú odstránené.", _
              vbYesNo + vbQuestion, "Potvrdenie") = vbNo Then
        Exit Sub
    End If

    ' Odstráni tvary na konkrétnom hárku 'ws'
    If ws.Shapes.Count > 0 Then
        ws.Shapes.SelectAll
        Selection.Delete
    End If

    For Each dataRow In sel.Rows
        If IsNumeric(dataRow.Cells(1, 1).Value) And _
           IsNumeric(dataRow.Cells(1, 2).Value) And _
           IsNumeric(dataRow.Cells(1, 3).Value) And _
           dataRow.Cells(1, 3).Value > 0 Then

            x_val = dataRow.Cells(1, 1).Value
            y_val = dataRow.Cells(1, 2).Value
            d_val = dataRow.Cells(1, 3).Value

            x_points = x_val * mmToPoints
            y_points = y_val * mmToPoints
            d_points = d_val * mmToPoints

            shp_left = origin.left + x_points - (d_points / 2)
            shp_top = origin.top + y_points - (d_points / 2)

            ' Vytvorí kruh na konkrétnom hárku 'ws'
            Set shp = ws.Shapes.AddShape(msoShapeOval, shp_left, shp_top, d_points, d_points)

            With shp
                .TextFrame2.TextRange.Text = CStr(d_val)
                .TextFrame2.TextRange.Font.Size = 9
                .TextFrame2.TextRange.Font.Bold = True
                .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
                .TextFrame2.VerticalAnchor = msoAnchorMiddle

                .Fill.ForeColor.RGB = RGB(146, 208, 80)
                .Line.Visible = msoFalse

                .AlternativeText = "X: " & x_val & " mm;Y: " & y_val & " mm;Priemer: " & d_val & " mm"
                .OnAction = "PositionedCircleClicked"
            End With
        Else
            skippedRows = skippedRows + 1
        End If
    Next dataRow

    Dim finalMsg As String
    finalMsg = "Kreslenie kruhov dokončené."
    If skippedRows > 0 Then
        finalMsg = finalMsg & vbCrLf & vbCrLf & "Počet preskočených riadkov (neplatné dáta): " & skippedRows
    End If
    MsgBox finalMsg, vbInformation
End Sub


Sub PositionedCircleClicked()
    Dim clickedShape As Shape
    Dim shapeInfo As String

    On Error Resume Next
    Set clickedShape = ActiveSheet.Shapes(Application.Caller)
    If clickedShape Is Nothing Then Exit Sub
    On Error GoTo 0

    shapeInfo = clickedShape.AlternativeText

    If shapeInfo <> "" Then
        shapeInfo = Replace(shapeInfo, ";", vbCrLf)
        MsgBox "Informácie o kruhu:" & vbCrLf & "---" & vbCrLf & shapeInfo, vbInformation, "Detail kruhu"
    Else
        MsgBox "Pre tento tvar neboli nájdené žiadne uložené informácie.", vbExclamation
    End If
End Sub
```

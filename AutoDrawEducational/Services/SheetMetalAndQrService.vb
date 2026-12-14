' ============================================================================
' ARCHIVO: Services/SheetMetalAndQrService.vb
' ETAPA 4: Vistas de Chapa Metalica (Flat Pattern), Codigos QR y Tabla
' NOTA VB.NET: System.IO y System.Drawing se califican explicitamente para
'              evitar conflictos con Inventor.File, Inventor.Path e Inventor.Color.
' ============================================================================
Option Explicit On
Option Infer On

Imports System
Imports Inventor
Imports AutoDrawEducational.Models

Namespace Services

    ''' <summary>
    ''' Gestiona piezas de chapa metalica desplegando su FlatPattern para corte CNC
    ''' e inserta un Codigo QR de trazabilidad + CustomTable en el plano activo.
    ''' </summary>
    Public Class SheetMetalAndQrService

        Private ReadOnly _app As Inventor.Application

        Public Sub New(app As Inventor.Application)
            _app = app
        End Sub

        ''' <summary>
        ''' PASO 1: Verifica si la pieza tiene FlatPattern; si no existe, lo despliega
        ''' automaticamente y coloca la vista de desarrollo en el plano.
        ''' </summary>
        Public Sub AddFlatPatternViewIfValid(drwDoc As DrawingDocument, item As ScannedComponentItem)
            Dim partDoc As PartDocument = TryCast(_app.Documents.Open(item.FullFileName, OpenVisible:=False), PartDocument)
            If partDoc Is Nothing Then Return

            Dim smDef As SheetMetalComponentDefinition = TryCast(partDoc.ComponentDefinition, SheetMetalComponentDefinition)
            If smDef Is Nothing Then Return

            If Not smDef.HasFlatPattern Then
                smDef.Unfold()
                partDoc.Save()
            End If

            Dim sheet As Sheet = drwDoc.ActiveSheet
            Dim tg As TransientGeometry = _app.TransientGeometry

            ' PASO 2: NameValueMap con "SheetMetalFoldedModel = False" indica a Inventor
            ' que la BaseView debe representar el desarrollo desplegado (Flat Pattern).
            Dim baseViewOptions As NameValueMap = _app.TransientObjects.CreateNameValueMap()
            baseViewOptions.Add("SheetMetalFoldedModel", False)

            Dim isPortrait As Boolean = (sheet.Height > sheet.Width)
            Dim slotLeft As Double = If(isPortrait, 2.4, sheet.Width * 0.64)
            Dim slotRight As Double = sheet.Width - If(isPortrait, 1.0, 1.4)
            Dim slotBottom As Double = If(isPortrait, 4.8, 4.4)
            Dim slotTop As Double = If(isPortrait, 4.8 + (sheet.Height - 7.2) * 0.30, sheet.Height * 0.48)
            Dim slotW As Double = Math.Max(slotRight - slotLeft, 4.0)
            Dim slotH As Double = Math.Max(slotTop - slotBottom, 4.0)
            Dim flatCenter As Point2d = tg.CreatePoint2d((slotLeft + slotRight) * 0.5, (slotBottom + slotTop) * 0.5)

            Dim flatView As DrawingView = sheet.DrawingViews.AddBaseView(
                Model:=partDoc,
                Position:=flatCenter,
                Scale:=1.0,
                ViewOrientation:=ViewOrientationTypeEnum.kDefaultViewOrientation,
                ViewStyle:=DrawingViewStyleEnum.kHiddenLineRemovedDrawingViewStyle,
                AdditionalOptions:=baseViewOptions
            )

            ' Auto-escalar el desarrollo plano para que ocupe comodamente su zona sin invadir las vistas ni el rotulo
            Dim rawW As Double = Math.Max(flatView.Width, 0.5)
            Dim rawH As Double = Math.Max(flatView.Height, 0.5)
            Dim flatScales As Double() = {2.0, 1.5, 1.0, 0.75, 0.5, 0.4, 0.25, 0.2, 0.125, 0.1, 0.05, 0.02}
            Dim bestFlatScale As Double = flatScales(flatScales.Length - 1)
            For Each s As Double In flatScales
                If (rawW * s <= slotW * 0.86) AndAlso (rawH * s <= slotH * 0.78) Then
                    bestFlatScale = s
                    Exit For
                End If
            Next
            flatView.Scale = bestFlatScale
            flatView.Position = flatCenter

            flatView.ShowLabel = True
            flatView.Label.FormattedText = $"<StyleOverride Bold='True'>DESARROLLO CHAPA (e={item.SheetThicknessMm} mm)</StyleOverride>"
        End Sub

        ''' <summary>
        ''' PASO 3: Genera un codigo QR de trazabilidad (PartNumber | Revision | Fecha)
        ''' e inserta la imagen dentro de un SketchedSymbolDefinition (simbolo de boceto),
        ''' evitando crear bocetos sueltos sobre la hoja y garantizando ExitEdit en Finally.
        ''' </summary>
        Public Sub InsertQrCodeSymbol(drwDoc As DrawingDocument, item As ScannedComponentItem)
            Dim sheet As Sheet = drwDoc.ActiveSheet
            Dim tg As TransientGeometry = _app.TransientGeometry
            Dim isPortrait As Boolean = (sheet.Height > sheet.Width)
            Dim baseY As Double = If(isPortrait, sheet.Height * 0.25, sheet.Height * 0.18)
            Dim baseX As Double = If(isPortrait, sheet.Width * 0.08, sheet.Width * 0.06)

            Dim qrPayload As String = $"{item.PartNumber}|REV:{item.Revision}|{item.Material}|{DateTime.Now:yyyy-MM-dd}"
            Dim tempPngPath As String = System.IO.Path.Combine(System.IO.Path.GetTempPath(), $"AutoDRAW_QR_{Guid.NewGuid():N}.png")
            Dim symbolName As String = $"AutoDRAW_QR_{SanitizarNombreSimbolo(item.PartNumber)}"

            Try
                GenerarBitmapQrEducativo(qrPayload, tempPngPath, sizePx:=180)

                ' Inventor no permite insertar imagenes en un DrawingSketch suelto sobre la hoja;
                ' deben ir encapsuladas en un SketchedSymbolDefinition (Recursos para dibujos).
                Dim symbolDef As SketchedSymbolDefinition = Nothing
                Try
                    symbolDef = drwDoc.SketchedSymbolDefinitions.Item(symbolName)
                Catch
                    symbolDef = Nothing
                End Try

                If symbolDef Is Nothing Then
                    symbolDef = drwDoc.SketchedSymbolDefinitions.Add(symbolName)
                    Dim sketch As DrawingSketch = Nothing
                    Dim saved As Boolean = False
                    symbolDef.Edit(sketch)
                    Try
                        Dim qrOrigin As Point2d = tg.CreatePoint2d(0.0, 0.0)
                        Dim skImg As SketchImage = sketch.SketchImages.Add(tempPngPath, qrOrigin, False)
                        skImg.Width = 2.0 ' 20 mm en coordenadas internas de Inventor (cm)
                        skImg.Height = 2.0
                        saved = True
                    Finally
                        symbolDef.ExitEdit(saved)
                    End Try
                End If

                sheet.SketchedSymbols.Add(symbolDef, tg.CreatePoint2d(baseX, baseY), 0.0, 1.0, Nothing)
            Finally
                If System.IO.File.Exists(tempPngPath) Then
                    Try : System.IO.File.Delete(tempPngPath) : Catch : End Try
                End If
            End Try
        End Sub

        ''' <summary>
        ''' PASO 4: Inserta una CustomTable de referencia en la hoja activa sin abrir bocetos.
        ''' </summary>
        Public Sub InsertReferenceTable(drwDoc As DrawingDocument, item As ScannedComponentItem)
            Dim sheet As Sheet = drwDoc.ActiveSheet
            Dim tg As TransientGeometry = _app.TransientGeometry
            Dim isPortrait As Boolean = (sheet.Height > sheet.Width)
            Dim baseY As Double = If(isPortrait, sheet.Height * 0.25, sheet.Height * 0.18)
            Dim baseX As Double = If(isPortrait, sheet.Width * 0.08, sheet.Width * 0.06)

            Dim colTitles As String() = {"Propiedad", "Valor Trazabilidad"}
            Dim contents As String() = {
                "Codigo Pieza", item.PartNumber,
                "Revision", item.Revision,
                "Material", item.Material,
                "Caja (mm)", $"{item.BoundingWidthMm} x {item.BoundingHeightMm} x {item.BoundingDepthMm}"
            }
            Dim colWidths As Double() = {3.2, 4.8}

            Dim tablePos As Point2d = tg.CreatePoint2d(baseX + 2.4, baseY)
            sheet.CustomTables.Add(
                Title:="REFERENCIA AUTODRAW",
                PlacementPoint:=tablePos,
                NumberOfColumns:=2,
                NumberOfRows:=4,
                ColumnTitles:=colTitles,
                Contents:=contents,
                ColumnWidths:=colWidths
            )
        End Sub

        Private Function SanitizarNombreSimbolo(raw As String) As String
            Dim cleaned As String = If(raw, "PIEZA")
            For Each ch As Char In System.IO.Path.GetInvalidFileNameChars()
                cleaned = cleaned.Replace(ch, "_"c)
            Next
            Return cleaned.Replace(":"c, "_"c).Replace(" "c, "_")
        End Function

        ''' <summary>
        ''' Generador matricial deterministico en VB.NET puro para demostracion educativa del flujo PNG.
        ''' </summary>
        Private Sub GenerarBitmapQrEducativo(payload As String, outputPngPath As String, sizePx As Integer)
            Const gridSize As Integer = 21
            Dim cellPx As Integer = Math.Max(4, sizePx \ gridSize)
            Dim imgPx As Integer = cellPx * gridSize

            Using bmp As New System.Drawing.Bitmap(imgPx, imgPx)
                Using g As System.Drawing.Graphics = System.Drawing.Graphics.FromImage(bmp)
                    g.Clear(System.Drawing.Color.White)
                    Dim hash As Integer = payload.GetHashCode()

                    For row As Integer = 0 To gridSize - 1
                        For col As Integer = 0 To gridSize - 1
                            Dim isFinder As Boolean =
                                (row < 7 AndAlso col < 7) OrElse
                                (row < 7 AndAlso col >= gridSize - 7) OrElse
                                (row >= gridSize - 7 AndAlso col < 7)

                            Dim drawCell As Boolean
                            If isFinder Then
                                Dim localR As Integer = If(row >= gridSize - 7, row - (gridSize - 7), row)
                                Dim localC As Integer = If(col >= gridSize - 7, col - (gridSize - 7), col)
                                drawCell = (localR = 0 OrElse localR = 6 OrElse localC = 0 OrElse localC = 6 OrElse (localR >= 2 AndAlso localR <= 4 AndAlso localC >= 2 AndAlso localC <= 4))
                            Else
                                drawCell = (((row * 31 + col * 17 + Math.Abs(hash)) Mod 3) = 0)
                            End If

                            If drawCell Then
                                g.FillRectangle(System.Drawing.Brushes.Black, col * cellPx, row * cellPx, cellPx, cellPx)
                            End If
                        Next
                    Next
                End Using
                bmp.Save(outputPngPath, System.Drawing.Imaging.ImageFormat.Png)
            End Using
        End Sub

    End Class

End Namespace

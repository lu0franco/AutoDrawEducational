' ============================================================================
' ARCHIVO: Services/DrawingGeneratorService.vb
' ETAPA 3: Generacion automatica con Layouts 3x3, Archivo Unico Multi-Hoja y Escala
' ============================================================================
Option Explicit On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports Inventor
Imports AutoDrawEducational.Models

Namespace Services

    ''' <summary>
    ''' Genera planos en archivo unico multi-hoja (.idw/.dwg) o archivos individuales,
    ''' evalua dimensiones proyectadas reales 1:1, selecciona la mejor hoja de la
    ''' plantilla y distribuye las vistas segun el Layout 3x3 (Vistas 1..9 y Offsets).
    ''' </summary>
    Public Class DrawingGeneratorService

        Private ReadOnly _app As Inventor.Application

        Public Property LastDecisionSummary As String = String.Empty
        Public Property LastSheetPlacedFlatPattern As Boolean = False

        Private Class SheetFitCandidate
            Public Property SheetObj As Sheet
            Public Property FormatName As String
            Public Property WidthMm As Double
            Public Property HeightMm As Double
            Public Property ScaleRatio As Double
            Public Property OccupancyPct As Integer
            Public Property Score As Double
        End Class

        Public Sub New(app As Inventor.Application)
            _app = app
        End Sub

        Public Function GetAvailableTemplateFormats(templatePath As String) As List(Of String)
            Dim formats As New List(Of String)()
            If String.IsNullOrWhiteSpace(templatePath) OrElse Not System.IO.File.Exists(templatePath) Then
                Return formats
            End If

            Dim tplDoc As DrawingDocument = TryCast(_app.Documents.Open(templatePath, OpenVisible:=False), DrawingDocument)
            If tplDoc Is Nothing Then Return formats

            Try
                For Each sh As Sheet In tplDoc.Sheets
                    Dim cleanName As String = sh.Name.Split(":"c)(0).Trim()
                    If Not String.IsNullOrEmpty(cleanName) AndAlso
                       Not formats.Exists(Function(f) String.Equals(f, cleanName, StringComparison.OrdinalIgnoreCase)) Then
                        formats.Add(cleanName)
                    End If
                Next

                For Each sf As SheetFormat In tplDoc.SheetFormats
                    Dim sfName As String = sf.Name.Trim()
                    If Not String.IsNullOrEmpty(sfName) AndAlso
                       Not formats.Exists(Function(f) String.Equals(f, sfName, StringComparison.OrdinalIgnoreCase)) Then
                        formats.Add(sfName)
                    End If
                Next
            Finally
                tplDoc.Close(SkipSave:=True)
            End Try

            Return formats
        End Function

        ''' <summary>
        ''' MODO ARCHIVO UNICO: Crea un solo .idw/.dwg conteniendo una hoja independiente por cada
        ''' componente seleccionado, copiando la mejor hoja de la plantilla via Sheet.CopyTo.
        ''' </summary>
        Public Function GenerateMultiSheetDrawing(
            items As List(Of ScannedComponentItem),
            masterDrawingPath As String,
            profile As DrawingLayoutProfile,
            Optional onProgress As Action(Of Integer, ScannedComponentItem, String) = Nothing,
            Optional onPostSheet As Action(Of DrawingDocument, ScannedComponentItem) = Nothing
        ) As DrawingDocument
            CerrarDocumentoSiEstaAbierto(masterDrawingPath)

            Dim masterDoc As DrawingDocument = DirectCast(
                _app.Documents.Add(DocumentTypeEnum.kDrawingDocumentObject, profile.TemplatePath, CreateVisible:=True),
                DrawingDocument
            )

            ' Marcamos las hojas iniciales de plantilla para borrarlas limpiamente al terminar
            For i As Integer = 1 To masterDoc.Sheets.Count
                masterDoc.Sheets.Item(i).Name = $"__AUTO_DROP_{i}"
            Next

            Dim tplDoc As DrawingDocument = DirectCast(_app.Documents.Open(profile.TemplatePath, OpenVisible:=False), DrawingDocument)
            Dim createdCount As Integer = 0

            Try
                For idx As Integer = 0 To items.Count - 1
                    Dim item As ScannedComponentItem = items(idx)
                    LastSheetPlacedFlatPattern = False

                    Dim modelDoc As Document = _app.Documents.Open(item.FullFileName, OpenVisible:=False)
                    Dim preset As ViewLayoutPreset = ResolverPresetParaComponente(item, profile)

                    ' Sonda 1:1 en hoja temporal
                    Dim frontWMm As Double = Math.Max(item.BoundingWidthMm, 10.0)
                    Dim frontHMm As Double = Math.Max(item.BoundingHeightMm, 10.0)
                    Dim depthMm As Double = Math.Max(item.BoundingDepthMm, 10.0)
                    MedirDimensionesRealesProyeccion(masterDoc.Sheets.Item(1), modelDoc, frontWMm, frontHMm, depthMm)

                    ' Elegir la mejor hoja dentro de tplDoc (sin destruir tplDoc)
                    Dim chosen As SheetFitCandidate = SeleccionarMejorHojaParaPreset(tplDoc, profile, preset, item, frontWMm, frontHMm, depthMm)
                    Dim scaleRatio As Double = If(profile.AutoComputeScale, chosen.ScaleRatio, profile.FixedScaleRatio)

                    ' Copiar la hoja ganadora desde tplDoc hacia masterDoc (permite distinto documento origen/destino)
                    Dim sourceTplSheet As Sheet = BuscarHojaPorNombre(tplDoc, chosen.FormatName)
                    Dim targetSheet As Sheet = sourceTplSheet.CopyTo(masterDoc)
                    targetSheet.Name = GenerarNombreHojaUnico(masterDoc, item.PartNumber)
                    targetSheet.Activate()
                    createdCount += 1

                    ColocarVistasSegunPreset3x3(targetSheet, modelDoc, item, profile, preset, scaleRatio, frontWMm, frontHMm, depthMm)

                    LastDecisionSummary = $"Hoja '{targetSheet.Name}' ({chosen.FormatName} · {Math.Round(chosen.WidthMm)}x{Math.Round(chosen.HeightMm)} mm) · Escala {FormatearEscala(scaleRatio)} · Ocup. ~{chosen.OccupancyPct}%"

                    If onPostSheet IsNot Nothing Then
                        onPostSheet(masterDoc, item)
                    End If
                    If onProgress IsNot Nothing Then
                        onProgress(idx + 1, item, LastDecisionSummary)
                    End If
                Next

                ' Eliminar las hojas temporales vacias que venian con la plantilla
                If createdCount > 0 Then
                    For i As Integer = masterDoc.Sheets.Count To 1 Step -1
                        Dim sh As Sheet = masterDoc.Sheets.Item(i)
                        If sh.Name.StartsWith("__AUTO_DROP_", StringComparison.OrdinalIgnoreCase) Then
                            Try : sh.Delete() : Catch : End Try
                        End If
                    Next
                End If

                If masterDoc.Sheets.Count > 0 Then
                    masterDoc.Sheets.Item(1).Activate()
                End If
                masterDoc.SaveAs(masterDrawingPath, SaveCopyAs:=False)
            Finally
                Try : tplDoc.Close(SkipSave:=True) : Catch : End Try
            End Try

            Return masterDoc
        End Function

        ''' <summary>
        ''' MODO INDIVIDUAL: Crea o abre un archivo .idw/.dwg exclusivo para un componente.
        ''' </summary>
        Public Function CreateOrOpenDrawing(item As ScannedComponentItem, profile As DrawingLayoutProfile) As DrawingDocument
            LastSheetPlacedFlatPattern = False
            Dim targetPath As String = System.IO.Path.ChangeExtension(item.FullFileName, profile.DrawingExtension)
            Dim modelDoc As Document = _app.Documents.Open(item.FullFileName, OpenVisible:=False)
            Dim preset As ViewLayoutPreset = ResolverPresetParaComponente(item, profile)

            Dim drwDoc As DrawingDocument
            Dim isNewDrawing As Boolean = Not System.IO.File.Exists(targetPath)
            If Not isNewDrawing Then
                drwDoc = DirectCast(_app.Documents.Open(targetPath, OpenVisible:=True), DrawingDocument)
                LimpiarVistasExistentes(drwDoc.ActiveSheet)
            Else
                drwDoc = DirectCast(_app.Documents.Add(DocumentTypeEnum.kDrawingDocumentObject, profile.TemplatePath, CreateVisible:=True), DrawingDocument)
            End If

            Dim frontWMm As Double = Math.Max(item.BoundingWidthMm, 10.0)
            Dim frontHMm As Double = Math.Max(item.BoundingHeightMm, 10.0)
            Dim depthMm As Double = Math.Max(item.BoundingDepthMm, 10.0)
            MedirDimensionesRealesProyeccion(drwDoc.ActiveSheet, modelDoc, frontWMm, frontHMm, depthMm)

            Dim chosen As SheetFitCandidate = SeleccionarMejorHojaYEscala(drwDoc, profile, preset, item, frontWMm, frontHMm, depthMm)
            Dim sheet As Sheet = chosen.SheetObj
            Dim scaleRatio As Double = If(profile.AutoComputeScale, chosen.ScaleRatio, profile.FixedScaleRatio)
            LastDecisionSummary = $"Hoja '{chosen.FormatName}' ({Math.Round(chosen.WidthMm)}x{Math.Round(chosen.HeightMm)} mm) · Escala {FormatearEscala(scaleRatio)} · Ocupacion ~{chosen.OccupancyPct}%"

            ColocarVistasSegunPreset3x3(sheet, modelDoc, item, profile, preset, scaleRatio, frontWMm, frontHMm, depthMm)

            If isNewDrawing Then
                drwDoc.SaveAs(targetPath, SaveCopyAs:=False)
            End If

            Return drwDoc
        End Function

        Private Sub ColocarVistasSegunPreset3x3(
            sheet As Sheet,
            modelDoc As Document,
            item As ScannedComponentItem,
            profile As DrawingLayoutProfile,
            preset As ViewLayoutPreset,
            scaleRatio As Double,
            frontWMm As Double,
            frontHMm As Double,
            depthMm As Double
        )
            Dim tg As TransientGeometry = _app.TransientGeometry
            Dim offsets As DrawingOffsetsConfig = If(item.Category = ComponentCategory.Assembly, preset.AssyOffsets, preset.PartOffsets)

            Dim sheetWMm As Double = sheet.Width * 10.0
            Dim sheetHMm As Double = sheet.Height * 10.0
            Dim leftMm As Double = Math.Min(offsets.X1Mm, sheetWMm * 0.14)
            Dim rightMm As Double = sheetWMm - Math.Min(offsets.X2Mm, sheetWMm * 0.14)
            Dim bottomMm As Double = Math.Min(offsets.Y1Mm, sheetHMm * 0.22)
            Dim topMm As Double = sheetHMm - Math.Min(offsets.Y2Mm, sheetHMm * 0.14)

            Dim areaW As Double = Math.Max(rightMm - leftMm, 40.0)
            Dim areaH As Double = Math.Max(topMm - bottomMm, 40.0)

            ' Filtrar slots activos (ignorar FlatPatternView en piezas que no son chapa metalica)
            Dim activeSlots As New List(Of LayoutSlotConfig)()
            For Each sl As LayoutSlotConfig In preset.Slots
                If sl.ViewType = ViewSlotType.NoView Then Continue For
                If sl.ViewType = ViewSlotType.FlatPatternView AndAlso (item.Category <> ComponentCategory.SheetMetalPart OrElse Not profile.CreateFlatPatternView) Then
                    Continue For
                End If
                activeSlots.Add(sl)
            Next

            If activeSlots.Count = 0 Then Return

            Dim activeCols As New List(Of Integer)()
            Dim activeRows As New List(Of Integer)()
            Dim colWidthsMm(2) As Double
            Dim rowHeightsMm(2) As Double

            For Each sl As LayoutSlotConfig In activeSlots
                Dim c As Integer = (sl.SlotIndex - 1) Mod 3
                Dim r As Integer = (sl.SlotIndex - 1) \ 3
                If Not activeCols.Contains(c) Then activeCols.Add(c)
                If Not activeRows.Contains(r) Then activeRows.Add(r)

                Dim rawSize As Double() = EstimarTamanoRawSlotMm(sl, frontWMm, frontHMm, depthMm, item)
                Dim sEff As Double = If(sl.Orientation = ViewSlotOrientation.IsoTopRight OrElse sl.Orientation = ViewSlotOrientation.IsoTopLeft, scaleRatio * 0.85, scaleRatio)
                colWidthsMm(c) = Math.Max(colWidthsMm(c), rawSize(0) * sEff)
                rowHeightsMm(r) = Math.Max(rowHeightsMm(r), rawSize(1) * sEff)
            Next
            activeCols.Sort()
            activeRows.Sort()

            Dim totalGridWMm As Double = Math.Max(0.0, activeCols.Count - 1) * offsets.X3Mm
            For Each c As Integer In activeCols
                totalGridWMm += colWidthsMm(c)
            Next

            Dim totalGridHMm As Double = Math.Max(0.0, activeRows.Count - 1) * offsets.Y3Mm
            For Each r As Integer In activeRows
                totalGridHMm += rowHeightsMm(r)
            Next

            Dim startXMm As Double = leftMm + Math.Max(0.0, (areaW - totalGridWMm) * 0.5)
            Dim startYMm As Double = bottomMm + Math.Max(0.0, (areaH - totalGridHMm) * 0.5)

            Dim colCenterXMm(2) As Double
            Dim curX As Double = startXMm
            For Each c As Integer In activeCols
                colCenterXMm(c) = curX + colWidthsMm(c) * 0.5
                curX += colWidthsMm(c) + offsets.X3Mm
            Next

            Dim rowCenterYMm(2) As Double
            Dim curY As Double = startYMm
            For Each r As Integer In activeRows
                rowCenterYMm(r) = curY + rowHeightsMm(r) * 0.5
                curY += rowHeightsMm(r) + offsets.Y3Mm
            Next

            Dim createdViews As New Dictionary(Of Integer, DrawingView)()
            Dim primaryBaseView As DrawingView = Nothing

            ' PASO A: Crear primero todas las Base View y Flat Pattern View
            For Each sl As LayoutSlotConfig In activeSlots
                Dim c As Integer = (sl.SlotIndex - 1) Mod 3
                Dim r As Integer = (sl.SlotIndex - 1) \ 3
                Dim ptCm As Point2d = tg.CreatePoint2d(colCenterXMm(c) / 10.0, rowCenterYMm(r) / 10.0)

                If sl.ViewType = ViewSlotType.BaseView Then
                    Dim viewScale As Double = If(sl.Orientation = ViewSlotOrientation.IsoTopRight OrElse sl.Orientation = ViewSlotOrientation.IsoTopLeft, scaleRatio * 0.85, scaleRatio)
                    Dim v As DrawingView = sheet.DrawingViews.AddBaseView(
                        Model:=modelDoc,
                        Position:=ptCm,
                        Scale:=viewScale,
                        ViewOrientation:=MapOrientation(sl.Orientation),
                        ViewStyle:=MapViewStyle(sl.ViewStyle, DrawingViewStyleEnum.kHiddenLineRemovedDrawingViewStyle)
                    )
                    createdViews(sl.SlotIndex) = v
                    If primaryBaseView Is Nothing AndAlso sl.Orientation <> ViewSlotOrientation.IsoTopRight AndAlso sl.Orientation <> ViewSlotOrientation.IsoTopLeft Then
                        primaryBaseView = v
                    End If
                ElseIf sl.ViewType = ViewSlotType.FlatPatternView Then
                    Dim partDoc As PartDocument = TryCast(modelDoc, PartDocument)
                    If partDoc IsNot Nothing AndAlso TypeOf partDoc.ComponentDefinition Is SheetMetalComponentDefinition Then
                        Dim smDef As SheetMetalComponentDefinition = DirectCast(partDoc.ComponentDefinition, SheetMetalComponentDefinition)
                        If Not smDef.HasFlatPattern Then
                            smDef.Unfold()
                            partDoc.Save()
                        End If
                        Dim flatOpts As NameValueMap = _app.TransientObjects.CreateNameValueMap()
                        flatOpts.Add("SheetMetalFoldedModel", False)
                        Dim flatView As DrawingView = sheet.DrawingViews.AddBaseView(
                            Model:=partDoc,
                            Position:=ptCm,
                            Scale:=scaleRatio,
                            ViewOrientation:=ViewOrientationTypeEnum.kDefaultViewOrientation,
                            ViewStyle:=MapViewStyle(sl.ViewStyle, DrawingViewStyleEnum.kHiddenLineRemovedDrawingViewStyle),
                            AdditionalOptions:=flatOpts
                        )
                        ' Ajustar para no salir de su celda ni invadir rotulo
                        Dim maxCellWCm As Double = Math.Max(colWidthsMm(c) / 10.0, areaW / 22.0)
                        Dim maxCellHCm As Double = Math.Max(rowHeightsMm(r) / 10.0, areaH / 22.0)
                        If flatView.Width > maxCellWCm OrElse flatView.Height > maxCellHCm Then
                            Dim fitFactor As Double = Math.Min(maxCellWCm / Math.Max(flatView.Width, 0.5), maxCellHCm / Math.Max(flatView.Height, 0.5)) * 0.88
                            flatView.Scale = Math.Max(0.02, flatView.Scale * fitFactor)
                            flatView.Position = ptCm
                        End If
                        flatView.ShowLabel = True
                        flatView.Label.FormattedText = $"<StyleOverride Bold='True'>DESARROLLO CHAPA (e={item.SheetThicknessMm} mm)</StyleOverride>"
                        createdViews(sl.SlotIndex) = flatView
                        LastSheetPlacedFlatPattern = True
                    End If
                End If
            Next

            ' PASO B: Crear todas las Projected View referenciando su LinkedSlotIndex
            For Each sl As LayoutSlotConfig In activeSlots
                If sl.ViewType <> ViewSlotType.ProjectedView Then Continue For

                Dim parentView As DrawingView = Nothing
                If sl.LinkedSlotIndex > 0 AndAlso createdViews.ContainsKey(sl.LinkedSlotIndex) Then
                    parentView = createdViews(sl.LinkedSlotIndex)
                Else
                    parentView = primaryBaseView
                End If
                If parentView Is Nothing Then Continue For

                Dim c As Integer = (sl.SlotIndex - 1) Mod 3
                Dim r As Integer = (sl.SlotIndex - 1) \ 3
                Dim pCol As Integer = If(sl.LinkedSlotIndex > 0, (sl.LinkedSlotIndex - 1) Mod 3, c)
                Dim pRow As Integer = If(sl.LinkedSlotIndex > 0, (sl.LinkedSlotIndex - 1) \ 3, r)

                Dim projXCm As Double = If(c = pCol, parentView.Position.X, colCenterXMm(c) / 10.0)
                Dim projYCm As Double = If(r = pRow, parentView.Position.Y, rowCenterYMm(r) / 10.0)

                Dim pv As DrawingView = sheet.DrawingViews.AddProjectedView(
                    ParentView:=parentView,
                    Position:=tg.CreatePoint2d(projXCm, projYCm),
                    ViewStyle:=MapViewStyle(sl.ViewStyle, DrawingViewStyleEnum.kFromBaseDrawingViewStyle)
                )
                createdViews(sl.SlotIndex) = pv
            Next

            If profile.AddGeneralDimensions AndAlso primaryBaseView IsNot Nothing Then
                Try
                    sheet.DrawingDimensions.GeneralDimensions.Retrieve(primaryBaseView)
                Catch
                End Try
            End If
        End Sub

        Private Function ResolverPresetParaComponente(item As ScannedComponentItem, profile As DrawingLayoutProfile) As ViewLayoutPreset
            Dim targetName As String = If(String.IsNullOrWhiteSpace(item.AssignedLayoutName),
                                          ProfileStorageHelper.DefaultLayoutNameForCategory(item.Category, profile.LayoutCatalog),
                                          item.AssignedLayoutName)
            Return ProfileStorageHelper.FindPresetByName(profile.LayoutCatalog, targetName)
        End Function

        Private Sub MedirDimensionesRealesProyeccion(
            probeSheet As Sheet,
            modelDoc As Document,
            ByRef frontWMm As Double,
            ByRef frontHMm As Double,
            ByRef depthMm As Double
        )
            Dim tg As TransientGeometry = _app.TransientGeometry
            Dim probeView As DrawingView = Nothing
            Dim probeTop As DrawingView = Nothing

            Try
                probeView = probeSheet.DrawingViews.AddBaseView(
                    Model:=modelDoc,
                    Position:=tg.CreatePoint2d(probeSheet.Width * 0.5, probeSheet.Height * 0.5),
                    Scale:=1.0,
                    ViewOrientation:=ViewOrientationTypeEnum.kFrontViewOrientation,
                    ViewStyle:=DrawingViewStyleEnum.kHiddenLineRemovedDrawingViewStyle
                )
                frontWMm = Math.Max(probeView.Width * 10.0, 5.0)
                frontHMm = Math.Max(probeView.Height * 10.0, 5.0)

                probeTop = probeSheet.DrawingViews.AddProjectedView(
                    ParentView:=probeView,
                    Position:=tg.CreatePoint2d(probeView.Position.X, probeView.Position.Y + probeView.Height + 2.0),
                    ViewStyle:=DrawingViewStyleEnum.kFromBaseDrawingViewStyle
                )
                depthMm = Math.Max(probeTop.Height * 10.0, 5.0)
            Catch
                ' Conservamos medidas del RangeBox si la sonda falla
            Finally
                If probeTop IsNot Nothing Then
                    Try : probeTop.Delete() : Catch : End Try
                End If
                If probeView IsNot Nothing Then
                    Try : probeView.Delete() : Catch : End Try
                End If
            End Try
        End Sub

        Private Function SeleccionarMejorHojaParaPreset(
            tplDoc As DrawingDocument,
            profile As DrawingLayoutProfile,
            preset As ViewLayoutPreset,
            item As ScannedComponentItem,
            frontWMm As Double,
            frontHMm As Double,
            depthMm As Double
        ) As SheetFitCandidate
            Dim isAutoMode As Boolean = String.IsNullOrWhiteSpace(profile.SheetFormatName) OrElse
                                        String.Equals(profile.SheetFormatName, "AUTO", StringComparison.OrdinalIgnoreCase)

            If Not isAutoMode Then
                Dim fixedSheet As Sheet = BuscarHojaPorNombre(tplDoc, profile.SheetFormatName)
                Return EvaluarPresetParaHoja(fixedSheet, profile, preset, item, frontWMm, frontHMm, depthMm, fixedSheet.Width * fixedSheet.Height * 100.0)
            End If

            Dim sheetList As New List(Of Sheet)()
            For Each sh As Sheet In tplDoc.Sheets
                sheetList.Add(sh)
            Next
            sheetList.Sort(Function(a, b) (a.Width * a.Height).CompareTo(b.Width * b.Height))

            Dim minAreaMm2 As Double = (sheetList(0).Width * sheetList(0).Height) * 100.0
            Dim best As SheetFitCandidate = Nothing
            For Each sh As Sheet In sheetList
                Dim candidate As SheetFitCandidate = EvaluarPresetParaHoja(sh, profile, preset, item, frontWMm, frontHMm, depthMm, minAreaMm2)
                If best Is Nothing OrElse candidate.Score > best.Score Then
                    best = candidate
                End If
            Next

            Return If(best, EvaluarPresetParaHoja(tplDoc.Sheets.Item(1), profile, preset, item, frontWMm, frontHMm, depthMm, minAreaMm2))
        End Function

        Private Function SeleccionarMejorHojaYEscala(
            drwDoc As DrawingDocument,
            profile As DrawingLayoutProfile,
            preset As ViewLayoutPreset,
            item As ScannedComponentItem,
            frontWMm As Double,
            frontHMm As Double,
            depthMm As Double
        ) As SheetFitCandidate
            Dim isAutoMode As Boolean = String.IsNullOrWhiteSpace(profile.SheetFormatName) OrElse
                                        String.Equals(profile.SheetFormatName, "AUTO", StringComparison.OrdinalIgnoreCase)

            If Not isAutoMode Then
                Dim fixedSheet As Sheet = SeleccionarFormatoDePlantilla(drwDoc, profile.SheetFormatName)
                Return EvaluarPresetParaHoja(fixedSheet, profile, preset, item, frontWMm, frontHMm, depthMm, fixedSheet.Width * fixedSheet.Height * 100.0)
            End If

            Dim sheetList As New List(Of Sheet)()
            For Each sh As Sheet In drwDoc.Sheets
                sheetList.Add(sh)
            Next
            sheetList.Sort(Function(a, b) (a.Width * a.Height).CompareTo(b.Width * b.Height))

            Dim minAreaMm2 As Double = (sheetList(0).Width * sheetList(0).Height) * 100.0
            Dim best As SheetFitCandidate = Nothing
            For Each sh As Sheet In sheetList
                Dim candidate As SheetFitCandidate = EvaluarPresetParaHoja(sh, profile, preset, item, frontWMm, frontHMm, depthMm, minAreaMm2)
                If best Is Nothing OrElse candidate.Score > best.Score Then
                    best = candidate
                End If
            Next

            If best Is Nothing Then
                Return EvaluarPresetParaHoja(drwDoc.ActiveSheet, profile, preset, item, frontWMm, frontHMm, depthMm, minAreaMm2)
            End If

            best.SheetObj.Activate()
            If drwDoc.Sheets.Count > 1 Then
                For i As Integer = drwDoc.Sheets.Count To 1 Step -1
                    Dim candidate As Sheet = drwDoc.Sheets.Item(i)
                    If Not String.Equals(candidate.Name, best.SheetObj.Name, StringComparison.OrdinalIgnoreCase) Then
                        candidate.Delete()
                    End If
                Next
            End If
            best.SheetObj = drwDoc.ActiveSheet
            Return best
        End Function

        Private Function EvaluarPresetParaHoja(
            sh As Sheet,
            profile As DrawingLayoutProfile,
            preset As ViewLayoutPreset,
            item As ScannedComponentItem,
            frontWMm As Double,
            frontHMm As Double,
            depthMm As Double,
            minSheetAreaMm2 As Double
        ) As SheetFitCandidate
            Dim sheetWMm As Double = sh.Width * 10.0
            Dim sheetHMm As Double = sh.Height * 10.0
            Dim offsets As DrawingOffsetsConfig = If(item.Category = ComponentCategory.Assembly, preset.AssyOffsets, preset.PartOffsets)

            Dim areaW As Double = Math.Max(sheetWMm - Math.Min(offsets.X1Mm, sheetWMm * 0.14) - Math.Min(offsets.X2Mm, sheetWMm * 0.14), 40.0)
            Dim areaH As Double = Math.Max(sheetHMm - Math.Min(offsets.Y1Mm, sheetHMm * 0.22) - Math.Min(offsets.Y2Mm, sheetHMm * 0.14), 40.0)

            ' Calcular ancho y alto no escalado de filas y columnas activas en la cuadricula 3x3
            Dim colRaw(2) As Double
            Dim rowRaw(2) As Double
            Dim colHas(2) As Boolean
            Dim rowHas(2) As Boolean

            For Each sl As LayoutSlotConfig In preset.Slots
                If sl.ViewType = ViewSlotType.NoView Then Continue For
                If sl.ViewType = ViewSlotType.FlatPatternView AndAlso (item.Category <> ComponentCategory.SheetMetalPart OrElse Not profile.CreateFlatPatternView) Then
                    Continue For
                End If
                Dim c As Integer = (sl.SlotIndex - 1) Mod 3
                Dim r As Integer = (sl.SlotIndex - 1) \ 3
                colHas(c) = True
                rowHas(r) = True
                Dim raw As Double() = EstimarTamanoRawSlotMm(sl, frontWMm, frontHMm, depthMm, item)
                Dim factor As Double = If(sl.Orientation = ViewSlotOrientation.IsoTopRight OrElse sl.Orientation = ViewSlotOrientation.IsoTopLeft, 0.85, 1.0)
                colRaw(c) = Math.Max(colRaw(c), raw(0) * factor)
                rowRaw(r) = Math.Max(rowRaw(r), raw(1) * factor)
            Next

            Dim sumRawW As Double = 0.0
            Dim activeColCount As Integer = 0
            For c As Integer = 0 To 2
                If colHas(c) Then
                    sumRawW += colRaw(c)
                    activeColCount += 1
                End If
            Next

            Dim sumRawH As Double = 0.0
            Dim activeRowCount As Integer = 0
            For r As Integer = 0 To 2
                If rowHas(r) Then
                    sumRawH += rowRaw(r)
                    activeRowCount += 1
                End If
            Next

            Dim gapXTotal As Double = Math.Max(0, activeColCount - 1) * offsets.X3Mm
            Dim gapYTotal As Double = Math.Max(0, activeRowCount - 1) * offsets.Y3Mm

            Dim standardScales As Double() = {10.0, 5.0, 2.5, 2.0, 1.5, 1.0, 0.75, 0.5, 0.4, 0.25, 0.2, 0.125, 0.1, 0.05, 0.025, 0.02}
            Dim chosenScale As Double = standardScales(standardScales.Length - 1)
            Dim chosenOcc As Integer = 30
            Dim foundFit As Boolean = False

            If profile.UseScaleList Then
                For Each s As Double In standardScales
                    Dim reqW As Double = sumRawW * s + gapXTotal
                    Dim reqH As Double = sumRawH * s + gapYTotal
                    If reqW <= areaW AndAlso reqH <= areaH Then
                        chosenScale = s
                        chosenOcc = CInt(Math.Round(Math.Max(reqW / areaW, reqH / areaH) * 100.0))
                        foundFit = True
                        Exit For
                    End If
                Next
            Else
                Dim availW As Double = Math.Max(areaW - gapXTotal, 20.0)
                Dim availH As Double = Math.Max(areaH - gapYTotal, 20.0)
                Dim exact As Double = Math.Min(availW / Math.Max(sumRawW, 1.0), availH / Math.Max(sumRawH, 1.0))
                chosenScale = Math.Max(0.02, Math.Min(10.0, Math.Round(exact, 2)))
                Dim reqW As Double = sumRawW * chosenScale + gapXTotal
                Dim reqH As Double = sumRawH * chosenScale + gapYTotal
                chosenOcc = CInt(Math.Round(Math.Max(reqW / areaW, reqH / areaH) * 100.0))
                foundFit = (reqW <= areaW AndAlso reqH <= areaH)
            End If

            Dim maxOccRatio As Double = Math.Min(1.0, chosenOcc / 100.0)
            Dim fillScore As Double = 100.0 * (1.0 - Math.Abs(maxOccRatio - 0.74))
            If chosenOcc < 35 Then fillScore -= 35.0
            If Not foundFit Then fillScore -= 80.0

            Dim scalePref As Double = 14.0 * Math.Log10(chosenScale * 10.0 + 1.0)
            If chosenScale = 1.0 OrElse chosenScale = 0.5 OrElse chosenScale = 2.0 OrElse chosenScale = 0.2 OrElse chosenScale = 0.1 Then
                scalePref += 6.0
            End If

            Dim areaMm2 As Double = Math.Max(sheetWMm * sheetHMm, 1.0)
            Dim compactSheetBonus As Double = 24.0 * (minSheetAreaMm2 / areaMm2)

            Return New SheetFitCandidate With {
                .SheetObj = sh,
                .FormatName = sh.Name.Split(":"c)(0).Trim(),
                .WidthMm = sheetWMm,
                .HeightMm = sheetHMm,
                .ScaleRatio = chosenScale,
                .OccupancyPct = chosenOcc,
                .Score = fillScore + scalePref + compactSheetBonus
            }
        End Function

        Private Function EstimarTamanoRawSlotMm(
            sl As LayoutSlotConfig,
            frontWMm As Double,
            frontHMm As Double,
            depthMm As Double,
            item As ScannedComponentItem
        ) As Double()
            If sl.ViewType = ViewSlotType.FlatPatternView Then
                Return New Double() {Math.Max(frontWMm * 1.18, item.BoundingWidthMm * 1.15), Math.Max(frontHMm * 1.08, item.BoundingHeightMm * 1.08)}
            End If

            Select Case sl.Orientation
                Case ViewSlotOrientation.Top, ViewSlotOrientation.Bottom
                    Return New Double() {frontWMm, depthMm}
                Case ViewSlotOrientation.Left, ViewSlotOrientation.Right
                    Return New Double() {depthMm, frontHMm}
                Case ViewSlotOrientation.IsoTopRight, ViewSlotOrientation.IsoTopLeft
                    Dim diag As Double = Math.Max(frontWMm, Math.Max(frontHMm, depthMm)) * 0.95
                    Return New Double() {diag, diag * 0.85}
                Case Else
                    Return New Double() {frontWMm, frontHMm}
            End Select
        End Function

        Private Function MapOrientation(ori As ViewSlotOrientation) As ViewOrientationTypeEnum
            Select Case ori
                Case ViewSlotOrientation.Top : Return ViewOrientationTypeEnum.kTopViewOrientation
                Case ViewSlotOrientation.Bottom : Return ViewOrientationTypeEnum.kBottomViewOrientation
                Case ViewSlotOrientation.Left : Return ViewOrientationTypeEnum.kLeftViewOrientation
                Case ViewSlotOrientation.Right : Return ViewOrientationTypeEnum.kRightViewOrientation
                Case ViewSlotOrientation.Back : Return ViewOrientationTypeEnum.kBackViewOrientation
                Case ViewSlotOrientation.IsoTopLeft : Return ViewOrientationTypeEnum.kIsoTopLeftViewOrientation
                Case ViewSlotOrientation.IsoTopRight : Return ViewOrientationTypeEnum.kIsoTopRightViewOrientation
                Case Else : Return ViewOrientationTypeEnum.kFrontViewOrientation
            End Select
        End Function

        Private Function MapViewStyle(st As ViewSlotStyle, fallback As DrawingViewStyleEnum) As DrawingViewStyleEnum
            Select Case st
                Case ViewSlotStyle.HiddenLineRemoved : Return DrawingViewStyleEnum.kHiddenLineRemovedDrawingViewStyle
                Case ViewSlotStyle.HiddenLine : Return DrawingViewStyleEnum.kHiddenLineDrawingViewStyle
                Case ViewSlotStyle.Shaded : Return DrawingViewStyleEnum.kShadedDrawingViewStyle
                Case ViewSlotStyle.FromBase : Return DrawingViewStyleEnum.kFromBaseDrawingViewStyle
                Case Else : Return fallback
            End Select
        End Function

        Private Function BuscarHojaPorNombre(doc As DrawingDocument, formatName As String) As Sheet
            For Each sh As Sheet In doc.Sheets
                Dim cleanName As String = sh.Name.Split(":"c)(0).Trim()
                If String.Equals(sh.Name, formatName, StringComparison.OrdinalIgnoreCase) OrElse
                   String.Equals(cleanName, formatName, StringComparison.OrdinalIgnoreCase) Then
                    Return sh
                End If
            Next
            Return doc.Sheets.Item(1)
        End Function

        Private Function GenerarNombreHojaUnico(doc As DrawingDocument, rawName As String) As String
            Dim safeBase As String = If(String.IsNullOrWhiteSpace(rawName), "Hoja", rawName.Replace(":"c, "_"c).Trim())
            Dim candidate As String = safeBase
            Dim counter As Integer = 2
            While ExisteHojaConNombre(doc, candidate)
                candidate = $"{safeBase}_{counter}"
                counter += 1
            End While
            Return candidate
        End Function

        Private Function ExisteHojaConNombre(doc As DrawingDocument, sheetName As String) As Boolean
            For Each sh As Sheet In doc.Sheets
                Dim cleanName As String = sh.Name.Split(":"c)(0).Trim()
                If String.Equals(sh.Name, sheetName, StringComparison.OrdinalIgnoreCase) OrElse
                   String.Equals(cleanName, sheetName, StringComparison.OrdinalIgnoreCase) Then
                    Return True
                End If
            Next
            Return False
        End Function

        Private Sub CerrarDocumentoSiEstaAbierto(fullPath As String)
            If String.IsNullOrWhiteSpace(fullPath) Then Return
            For Each openDoc As Document In _app.Documents
                If String.Equals(openDoc.FullFileName, fullPath, StringComparison.OrdinalIgnoreCase) Then
                    Try : openDoc.Close(SkipSave:=True) : Catch : End Try
                    Exit For
                End If
            Next
        End Sub

        Private Function FormatearEscala(s As Double) As String
            If s >= 1.0 Then
                Return $"{Math.Round(s, 2)}:1"
            Else
                Dim inv As Double = Math.Round(1.0 / s, 2)
                Return $"1:{inv}"
            End If
        End Function

        Private Function SeleccionarFormatoDePlantilla(drwDoc As DrawingDocument, formatName As String) As Sheet
            If String.IsNullOrWhiteSpace(formatName) Then
                Return drwDoc.ActiveSheet
            End If

            Dim matchedSheet As Sheet = Nothing
            For Each sh As Sheet In drwDoc.Sheets
                Dim cleanName As String = sh.Name.Split(":"c)(0).Trim()
                If String.Equals(sh.Name, formatName, StringComparison.OrdinalIgnoreCase) OrElse
                   String.Equals(cleanName, formatName, StringComparison.OrdinalIgnoreCase) Then
                    matchedSheet = sh
                    Exit For
                End If
            Next

            If matchedSheet IsNot Nothing Then
                matchedSheet.Activate()
                If drwDoc.Sheets.Count > 1 Then
                    For i As Integer = drwDoc.Sheets.Count To 1 Step -1
                        Dim candidate As Sheet = drwDoc.Sheets.Item(i)
                        If Not String.Equals(candidate.Name, matchedSheet.Name, StringComparison.OrdinalIgnoreCase) Then
                            candidate.Delete()
                        End If
                    Next
                End If
                Return drwDoc.ActiveSheet
            End If

            For Each sf As SheetFormat In drwDoc.SheetFormats
                If String.Equals(sf.Name.Trim(), formatName, StringComparison.OrdinalIgnoreCase) Then
                    Dim newSheet As Sheet = drwDoc.Sheets.AddUsingSheetFormat(sf, , formatName)
                    newSheet.Activate()
                    If drwDoc.Sheets.Count > 1 Then
                        For i As Integer = drwDoc.Sheets.Count To 1 Step -1
                            Dim candidate As Sheet = drwDoc.Sheets.Item(i)
                            If Not String.Equals(candidate.Name, newSheet.Name, StringComparison.OrdinalIgnoreCase) Then
                                candidate.Delete()
                            End If
                        Next
                    End If
                    Return drwDoc.ActiveSheet
                End If
            Next

            Return drwDoc.ActiveSheet
        End Function

        Private Sub LimpiarVistasExistentes(sheet As Sheet)
            For i As Integer = sheet.DrawingViews.Count To 1 Step -1
                sheet.DrawingViews.Item(i).Delete()
            Next
        End Sub

    End Class

End Namespace

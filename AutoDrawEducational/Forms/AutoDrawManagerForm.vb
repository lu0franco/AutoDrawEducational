' ============================================================================
' ARCHIVO: Forms/AutoDrawManagerForm.vb
' ETAPA 2-5: Orquestador WinForms que conecta la interfaz de usuario con los
'            servicios de escaneo, diseno 3x3, hoja unica o individual, chapa y lote.
' ============================================================================
Option Explicit On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.ComponentModel
Imports System.Linq
Imports System.Windows.Forms
Imports Inventor
Imports AutoDrawEducational.Models
Imports AutoDrawEducational.Services

Namespace Forms

    Partial Public Class AutoDrawManagerForm

        Private ReadOnly _inventorApp As Inventor.Application
        Private ReadOnly _scanner As AssemblyScannerService
        Private ReadOnly _drawingGenerator As DrawingGeneratorService
        Private ReadOnly _sheetMetalQr As SheetMetalAndQrService
        Private ReadOnly _batchExporter As BatchExporterService

        Private _items As New BindingList(Of ScannedComponentItem)()
        Private _catalog As LayoutCatalogState
        Private _layoutCol As DataGridViewComboBoxColumn
        Private _activePresetName As String = "Default Part Drawing Layout"

        Public Sub New(inventorApp As Inventor.Application)
            InitializeComponent()
            _inventorApp = inventorApp

            _catalog = ProfileStorageHelper.LoadLayoutCatalog()
            _activePresetName = _catalog.DefaultPartLayoutName

            ' PASO 1: Instanciar los servicios modulares pasando la sesion de Inventor
            _scanner = New AssemblyScannerService(_inventorApp)
            _drawingGenerator = New DrawingGeneratorService(_inventorApp)
            _sheetMetalQr = New SheetMetalAndQrService(_inventorApp)
            _batchExporter = New BatchExporterService(_inventorApp)

            ConfigurarColumnasGrilla()
            CargarRutasPorDefecto()
        End Sub

        Private Sub ConfigurarColumnasGrilla()
            dgvComponents.AutoGenerateColumns = False
            dgvComponents.Columns.Clear()

            dgvComponents.Columns.Add(New DataGridViewCheckBoxColumn With {
                .DataPropertyName = "IncludeInBatch", .HeaderText = "Sel.", .Width = 42
            })
            dgvComponents.Columns.Add(New DataGridViewTextBoxColumn With {
                .DataPropertyName = "PartNumber", .HeaderText = "Codigo / Part No.", .ReadOnly = True
            })
            dgvComponents.Columns.Add(New DataGridViewTextBoxColumn With {
                .DataPropertyName = "FileNameOnly", .HeaderText = "Archivo CAD", .ReadOnly = True
            })
            dgvComponents.Columns.Add(New DataGridViewTextBoxColumn With {
                .DataPropertyName = "Category", .HeaderText = "Tipo", .ReadOnly = True, .Width = 105
            })

            _layoutCol = New DataGridViewComboBoxColumn With {
                .DataPropertyName = "AssignedLayoutName",
                .HeaderText = "View Layout",
                .Width = 185,
                .FlatStyle = FlatStyle.Flat
            }
            RefrescarOpcionesLayoutColumna()
            dgvComponents.Columns.Add(_layoutCol)

            dgvComponents.Columns.Add(New DataGridViewTextBoxColumn With {
                .DataPropertyName = "StatusLabel", .HeaderText = "Estado Plano", .ReadOnly = True, .Width = 105
            })

            AddHandler dgvComponents.DataError, Sub(s, ev) ev.ThrowException = False
            dgvComponents.DataSource = _items
        End Sub

        Private Sub RefrescarOpcionesLayoutColumna()
            If _layoutCol Is Nothing Then Return
            _layoutCol.Items.Clear()
            For Each p As ViewLayoutPreset In _catalog.Presets
                _layoutCol.Items.Add(p.Name)
            Next
        End Sub

        Private Sub CargarRutasPorDefecto()
            Dim metricDir As String = System.IO.Path.Combine(_inventorApp.FileLocations.TemplatesPath, "Metric")
            Dim defaultTpl As String = System.IO.Path.Combine(metricDir, "ISO.idw")

            If Not System.IO.File.Exists(defaultTpl) AndAlso System.IO.Directory.Exists(metricDir) Then
                Dim firstIdw As String = System.IO.Directory.GetFiles(metricDir, "*.idw").FirstOrDefault()
                If Not String.IsNullOrEmpty(firstIdw) Then defaultTpl = firstIdw
            End If

            txtTemplatePath.Text = defaultTpl
            If System.IO.File.Exists(defaultTpl) Then
                CargarFormatosDesdePlantilla(defaultTpl)
            End If

            txtOutputFolder.Text = System.IO.Path.Combine(
                System.Environment.GetFolderPath(System.Environment.SpecialFolder.MyDocuments),
                "AutoDRAW_Export"
            )
        End Sub

        Private Sub CargarFormatosDesdePlantilla(templatePath As String)
            Try
                Dim formatos As List(Of String) = _drawingGenerator.GetAvailableTemplateFormats(templatePath)
                If formatos.Count = 0 Then Return

                cboSheetFormat.Items.Clear()
                cboSheetFormat.Items.Add("Automatico (Mejor hoja y escala)")
                For Each fmt As String In formatos
                    cboSheetFormat.Items.Add(fmt)
                Next
                cboSheetFormat.SelectedIndex = 0
                RegistrarLog($"Formatos cargados ({formatos.Count}): {String.Join(", ", formatos)}.")
            Catch ex As Exception
                RegistrarLog("No se pudieron leer formatos de plantilla: " & ex.Message)
            End Try
        End Sub

        Private Sub btnScanAssembly_Click(sender As Object, e As EventArgs) Handles btnScanAssembly.Click
            Try
                RegistrarLog("Iniciando escaneo del documento activo...")
                Dim foundItems As List(Of ScannedComponentItem) = _scanner.ScanActiveDocument(".idw")

                _items.Clear()
                For Each item As ScannedComponentItem In foundItems
                    item.AssignedLayoutName = ProfileStorageHelper.DefaultLayoutNameForCategory(item.Category, _catalog)
                    _items.Add(item)
                Next

                Dim faltantes As Integer = foundItems.FindAll(Function(x) x.Status = DrawingSyncStatus.Missing).Count
                Dim desact As Integer = foundItems.FindAll(Function(x) x.Status = DrawingSyncStatus.Outdated).Count
                lblSummary.Text = $"Total: {foundItems.Count} | Faltantes: {faltantes} | Desactualizados: {desact}"
                RegistrarLog($"Escaneo completado: {foundItems.Count} documentos analizados con layouts 3x3 asignados.")
            Catch ex As Exception
                RegistrarLog("ERROR al escanear: " & ex.Message)
            End Try
        End Sub

        Private Sub btnSelectMissing_Click(sender As Object, e As EventArgs) Handles btnSelectMissing.Click
            For Each item As ScannedComponentItem In _items
                item.IncludeInBatch = (item.Status <> DrawingSyncStatus.UpToDate)
            Next
            dgvComponents.Refresh()
            RegistrarLog("Filtro aplicado: solo planos faltantes o desactualizados.")
        End Sub

        Private Sub btnOpenLayoutDesigner_Click(sender As Object, e As EventArgs) Handles btnOpenLayoutDesigner.Click
            Dim initialName As String = _activePresetName
            If dgvComponents.CurrentRow IsNot Nothing AndAlso TypeOf dgvComponents.CurrentRow.DataBoundItem Is ScannedComponentItem Then
                initialName = DirectCast(dgvComponents.CurrentRow.DataBoundItem, ScannedComponentItem).AssignedLayoutName
            End If

            Using dlg As New ViewLayoutDesignerForm(_catalog, initialName)
                If dlg.ShowDialog(Me) = DialogResult.OK Then
                    _activePresetName = dlg.SelectedLayoutName
                    ProfileStorageHelper.SaveLayoutCatalog(_catalog)
                    RefrescarOpcionesLayoutColumna()

                    Dim activePreset As ViewLayoutPreset = ProfileStorageHelper.FindPresetByName(_catalog, _activePresetName)
                    chkAutoScale.Checked = activePreset.AutoScale
                    chkUseScaleList.Checked = activePreset.UseScaleList

                    If dgvComponents.CurrentRow IsNot Nothing AndAlso TypeOf dgvComponents.CurrentRow.DataBoundItem Is ScannedComponentItem Then
                        DirectCast(dgvComponents.CurrentRow.DataBoundItem, ScannedComponentItem).AssignedLayoutName = _activePresetName
                        dgvComponents.Refresh()
                    End If
                    RegistrarLog($"Layout 3x3 '{_activePresetName}' actualizado.")
                End If
            End Using
        End Sub

        ''' <summary>
        ''' PASO 4: Genera un unico archivo .idw multi-hoja (si chkSingleDrawingFile=True)
        ''' o un plano individual por pieza usando el layout 3x3 asignado a cada fila.
        ''' </summary>
        Private Sub btnGenerateDrawings_Click(sender As Object, e As EventArgs) Handles btnGenerateDrawings.Click
            Dim seleccionados As List(Of ScannedComponentItem) = _items.Where(Function(x) x.IncludeInBatch).ToList()
            If seleccionados.Count = 0 Then
                MessageBox.Show("Selecciona al menos un componente en la tabla.", "AutoDRAW", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Return
            End If

            Dim profile As DrawingLayoutProfile = ConstruirPerfilActual()
            progressBatch.Maximum = seleccionados.Count
            progressBatch.Value = 0

            _inventorApp.SilentOperation = True
            Try
                If profile.SingleDrawingFileMode Then
                    Dim rootModelPath As String = If(_items.Count > 0, _items(0).FullFileName, seleccionados(0).FullFileName)
                    Dim masterPath As String = System.IO.Path.ChangeExtension(rootModelPath, profile.DrawingExtension)
                    RegistrarLog($"Modo UN SOLO ARCHIVO activo: {System.IO.Path.GetFileName(masterPath)} ({seleccionados.Count} hojas).")

                    Dim masterDoc As DrawingDocument = _drawingGenerator.GenerateMultiSheetDrawing(
                        seleccionados,
                        masterPath,
                        profile,
                        Sub(idx, comp, summary)
                            RegistrarLog($"  Hoja {idx}/{seleccionados.Count} [{comp.PartNumber}]: {summary}")
                            progressBatch.Value = Math.Min(progressBatch.Maximum, idx)
                            System.Windows.Forms.Application.DoEvents()
                        End Sub,
                        Sub(drwDocRef, comp)
                            If comp.Category = ComponentCategory.SheetMetalPart AndAlso profile.CreateFlatPatternView AndAlso Not _drawingGenerator.LastSheetPlacedFlatPattern Then
                                Try : _sheetMetalQr.AddFlatPatternViewIfValid(drwDocRef, comp) : Catch : End Try
                            End If
                            If profile.InsertQrTraceability Then
                                Try : _sheetMetalQr.InsertQrCodeSymbol(drwDocRef, comp) : Catch : End Try
                            End If
                            If profile.InsertRevisionTable Then
                                Try : _sheetMetalQr.InsertReferenceTable(drwDocRef, comp) : Catch : End Try
                            End If
                        End Sub
                    )

                    For Each comp As ScannedComponentItem In seleccionados
                        comp.ExistingDrawingPath = masterPath
                        comp.Status = DrawingSyncStatus.UpToDate
                    Next
                    RegistrarLog($"Archivo unico guardado con {masterDoc.Sheets.Count} hojas: {masterPath}")
                Else
                    For Each comp As ScannedComponentItem In seleccionados
                        Dim drwDoc As DrawingDocument = Nothing
                        Try
                            RegistrarLog($"Analizando mejor hoja y escala para {comp.FileNameOnly} ({comp.AssignedLayoutName})...")
                            drwDoc = _drawingGenerator.CreateOrOpenDrawing(comp, profile)
                            If Not String.IsNullOrEmpty(_drawingGenerator.LastDecisionSummary) Then
                                RegistrarLog($"  -> {_drawingGenerator.LastDecisionSummary}")
                            End If

                            If comp.Category = ComponentCategory.SheetMetalPart AndAlso profile.CreateFlatPatternView AndAlso Not _drawingGenerator.LastSheetPlacedFlatPattern Then
                                Try
                                    _sheetMetalQr.AddFlatPatternViewIfValid(drwDoc, comp)
                                Catch exFlat As Exception
                                    RegistrarLog($"Aviso Flat Pattern en {comp.PartNumber}: {exFlat.Message}")
                                End Try
                            End If

                            If profile.InsertQrTraceability Then
                                Try
                                    _sheetMetalQr.InsertQrCodeSymbol(drwDoc, comp)
                                Catch exQr As Exception
                                    RegistrarLog($"Aviso QR en {comp.PartNumber}: {exQr.Message}")
                                End Try
                            End If

                            If profile.InsertRevisionTable Then
                                Try
                                    _sheetMetalQr.InsertReferenceTable(drwDoc, comp)
                                Catch exTbl As Exception
                                    RegistrarLog($"Aviso Tabla en {comp.PartNumber}: {exTbl.Message}")
                                End Try
                            End If

                            drwDoc.Save()
                            comp.ExistingDrawingPath = drwDoc.FullFileName
                            comp.Status = DrawingSyncStatus.UpToDate
                            RegistrarLog($"Generado plano para {comp.FileNameOnly}.")
                        Catch exComp As Exception
                            RegistrarLog($"Error en {comp.PartNumber}: {exComp.Message}")
                        Finally
                            If drwDoc IsNot Nothing Then
                                Try : drwDoc.Close(SkipSave:=True) : Catch : End Try
                            End If
                        End Try

                        progressBatch.Value += 1
                        System.Windows.Forms.Application.DoEvents()
                    Next
                End If

                dgvComponents.Refresh()
                RegistrarLog("Generacion automatica de planos finalizada.")
            Catch ex As Exception
                RegistrarLog("ERROR al generar planos: " & ex.Message)
            Finally
                _inventorApp.SilentOperation = False
            End Try
        End Sub

        Private Function masterDocOrActive() As DrawingDocument
            Return TryCast(_inventorApp.ActiveDocument, DrawingDocument)
        End Function

        Private Sub btnExportBatch_Click(sender As Object, e As EventArgs) Handles btnExportBatch.Click
            Dim seleccionados As List(Of ScannedComponentItem) = _items.Where(Function(x) x.IncludeInBatch).ToList()
            If seleccionados.Count = 0 Then Return

            Dim exportCfg As New ExportJobConfig With {
                .OutputFolder = txtOutputFolder.Text.Trim(),
                .NamingRule = txtNamingRule.Text.Trim(),
                .ExportPdf = chkPdf.Checked,
                .ExportDwg = chkDwg.Checked,
                .ExportDxf = chkDxf.Checked,
                .ExportStep = chkStep.Checked
            }

            progressBatch.Maximum = seleccionados.Count
            progressBatch.Value = 0

            Dim results As List(Of BatchOperationResult) = _batchExporter.ExportBatchOutputs(seleccionados, exportCfg)
            For Each res As BatchOperationResult In results
                RegistrarLog(res.Message)
                If progressBatch.Value < progressBatch.Maximum Then
                    progressBatch.Value += 1
                End If
                System.Windows.Forms.Application.DoEvents()
            Next
            progressBatch.Value = progressBatch.Maximum

            RegistrarLog("Exportacion por lotes finalizada en: " & exportCfg.OutputFolder)
        End Sub

        Private Sub chkAutoScale_CheckedChanged(sender As Object, e As EventArgs) Handles chkAutoScale.CheckedChanged
            txtScale.Enabled = Not chkAutoScale.Checked
        End Sub

        Private Sub btnBrowseTemplate_Click(sender As Object, e As EventArgs) Handles btnBrowseTemplate.Click
            Using dlg As New OpenFileDialog With {.Filter = "Plantillas Inventor (*.idw;*.dwg)|*.idw;*.dwg"}
                If dlg.ShowDialog() = DialogResult.OK Then
                    txtTemplatePath.Text = dlg.FileName
                    CargarFormatosDesdePlantilla(dlg.FileName)
                End If
            End Using
        End Sub

        Private Sub btnReloadFormats_Click(sender As Object, e As EventArgs) Handles btnReloadFormats.Click
            If System.IO.File.Exists(txtTemplatePath.Text.Trim()) Then
                CargarFormatosDesdePlantilla(txtTemplatePath.Text.Trim())
            Else
                RegistrarLog("La ruta de plantilla especificada no existe en disco.")
            End If
        End Sub

        Private Sub btnBrowseOutput_Click(sender As Object, e As EventArgs) Handles btnBrowseOutput.Click
            Using dlg As New FolderBrowserDialog()
                If dlg.ShowDialog() = DialogResult.OK Then txtOutputFolder.Text = dlg.SelectedPath
            End Using
        End Sub

        Private Function ConstruirPerfilActual() As DrawingLayoutProfile
            Dim manualScale As Double = 1.0
            Double.TryParse(txtScale.Text, manualScale)
            Dim rawSelection As String = If(cboSheetFormat.SelectedItem IsNot Nothing, cboSheetFormat.SelectedItem.ToString(), "Automatico (Mejor hoja y escala)")
            Dim selectedFmt As String = If(rawSelection.StartsWith("Automatico", StringComparison.OrdinalIgnoreCase), "AUTO", rawSelection)

            Return New DrawingLayoutProfile With {
                .TemplatePath = txtTemplatePath.Text.Trim(),
                .DrawingExtension = ".idw",
                .SheetFormatName = selectedFmt,
                .SingleDrawingFileMode = chkSingleDrawingFile.Checked,
                .AutoComputeScale = chkAutoScale.Checked,
                .UseScaleList = chkUseScaleList.Checked,
                .FixedScaleRatio = If(manualScale > 0, manualScale, 1.0),
                .CreateFrontView = chkFront.Checked,
                .CreateTopView = chkTop.Checked,
                .CreateRightView = chkRight.Checked,
                .CreateIsoView = chkIso.Checked,
                .CreateFlatPatternView = chkFlatPattern.Checked,
                .AddGeneralDimensions = True,
                .InsertQrTraceability = chkQrCode.Checked,
                .InsertRevisionTable = chkRevTable.Checked,
                .LayoutCatalog = _catalog
            }
        End Function

        Private Sub RegistrarLog(mensaje As String)
            lstLog.Items.Insert(0, $"[{DateTime.Now:HH:mm:ss}] {mensaje}")
        End Sub

    End Class

End Namespace

' ============================================================================
' ARCHIVO: Services/BatchExporterService.vb
' ETAPA 5: Exportacion por lotes via TranslatorAddIn (PDF multi-hoja, DWG, DXF, STEP)
' ============================================================================
Option Explicit On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports Inventor
Imports AutoDrawEducational.Models

Namespace Services

    ''' <summary>
    ''' Invoca los TranslatorAddIn nativos de Autodesk Inventor 2027 para exportar
    ''' planos (.idw multi-hoja o individuales) a PDF/DWG/DXF y modelos 3D a STEP.
    ''' </summary>
    Public Class BatchExporterService

        Private Const PDF_TRANSLATOR_ID As String = "{0AC6FD96-2F4D-42CE-8BE0-8AEA580399E4}"
        Private Const DWG_TRANSLATOR_ID As String = "{C24E3AC2-122E-11D5-8E91-0010B541CD80}"
        Private Const DXF_TRANSLATOR_ID As String = "{C24E3AC4-122E-11D5-8E91-0010B541CD80}"
        Private Const STEP_TRANSLATOR_ID As String = "{90AF7F40-0C01-11D5-8E83-0010B541CD80}"

        Private ReadOnly _app As Inventor.Application

        Public Sub New(app As Inventor.Application)
            _app = app
        End Sub

        ''' <summary>
        ''' Exporta lotes completos deduplicando planos compartidos (modo archivo unico multi-hoja).
        ''' </summary>
        Public Function ExportBatchOutputs(items As List(Of ScannedComponentItem), cfg As ExportJobConfig) As List(Of BatchOperationResult)
            Dim results As New List(Of BatchOperationResult)()
            Dim exportedDrawings As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)

            System.IO.Directory.CreateDirectory(cfg.OutputFolder)

            For Each item As ScannedComponentItem In items
                Dim res As New BatchOperationResult With {.ComponentName = item.FileNameOnly}
                Try
                    If Not String.IsNullOrEmpty(item.ExistingDrawingPath) AndAlso System.IO.File.Exists(item.ExistingDrawingPath) Then
                        If Not exportedDrawings.Contains(item.ExistingDrawingPath) Then
                            exportedDrawings.Add(item.ExistingDrawingPath)
                            Dim sharedCount As Integer = items.FindAll(Function(x) String.Equals(x.ExistingDrawingPath, item.ExistingDrawingPath, StringComparison.OrdinalIgnoreCase)).Count
                            Dim drawBaseName As String = If(sharedCount > 1,
                                                            System.IO.Path.GetFileNameWithoutExtension(item.ExistingDrawingPath),
                                                            ConstruirNombreArchivo(cfg.NamingRule, item))

                            Dim drwDoc As Document = _app.Documents.Open(item.ExistingDrawingPath, OpenVisible:=False)
                            Try
                                If cfg.ExportPdf Then
                                    Dim pdfOut As String = System.IO.Path.Combine(cfg.OutputFolder, drawBaseName & ".pdf")
                                    ExportarConTraductor(drwDoc, PDF_TRANSLATOR_ID, pdfOut)
                                    res.ExportedFiles.Add(pdfOut)
                                End If
                                If cfg.ExportDwg Then
                                    Dim dwgOut As String = System.IO.Path.Combine(cfg.OutputFolder, drawBaseName & ".dwg")
                                    ExportarConTraductor(drwDoc, DWG_TRANSLATOR_ID, dwgOut)
                                    res.ExportedFiles.Add(dwgOut)
                                End If
                                If cfg.ExportDxf Then
                                    Dim dxfOut As String = System.IO.Path.Combine(cfg.OutputFolder, drawBaseName & ".dxf")
                                    ExportarConTraductor(drwDoc, DXF_TRANSLATOR_ID, dxfOut)
                                    res.ExportedFiles.Add(dxfOut)
                                End If
                            Finally
                                drwDoc.Close(SkipSave:=True)
                            End Try
                        End If
                    End If

                    If cfg.ExportStep AndAlso System.IO.File.Exists(item.FullFileName) Then
                        Dim stepBase As String = ConstruirNombreArchivo(cfg.NamingRule, item)
                        Dim modelDoc As Document = _app.Documents.Open(item.FullFileName, OpenVisible:=False)
                        Try
                            Dim stepOut As String = System.IO.Path.Combine(cfg.OutputFolder, stepBase & ".stp")
                            ExportarConTraductor(modelDoc, STEP_TRANSLATOR_ID, stepOut)
                            res.ExportedFiles.Add(stepOut)
                        Finally
                            modelDoc.Close(SkipSave:=True)
                        End Try
                    End If

                    res.Success = True
                    res.Message = If(res.ExportedFiles.Count > 0,
                                     $"Exportado {item.PartNumber}: {res.ExportedFiles.Count} archivo(s).",
                                     $"{item.PartNumber}: incluido en el PDF/DWG multi-hoja compartido.")
                Catch ex As Exception
                    res.Success = False
                    res.Message = $"Error exportando {item.PartNumber}: {ex.Message}"
                End Try

                results.Add(res)
            Next

            Return results
        End Function

        Public Function ExportComponentOutputs(item As ScannedComponentItem, cfg As ExportJobConfig) As BatchOperationResult
            Return ExportBatchOutputs(New List(Of ScannedComponentItem) From {item}, cfg)(0)
        End Function

        Private Sub ExportarConTraductor(sourceDoc As Document, translatorGuid As String, targetPath As String)
            Dim translator As TranslatorAddIn = DirectCast(_app.ApplicationAddIns.ItemById(translatorGuid), TranslatorAddIn)
            Dim context As TranslationContext = _app.TransientObjects.CreateTranslationContext()
            context.Type = IOMechanismEnum.kFileBrowseIOMechanism

            Dim options As NameValueMap = _app.TransientObjects.CreateNameValueMap()
            Dim dataMedium As DataMedium = _app.TransientObjects.CreateDataMedium()
            dataMedium.FileName = targetPath

            If translator.HasSaveCopyAsOptions(sourceDoc, context, options) Then
                If translatorGuid = PDF_TRANSLATOR_ID Then
                    options.Value("All_Color_AS_Black") = 0
                    options.Value("Vector_Resolution") = 600
                    options.Value("Sheet_Range") = PrintRangeEnum.kPrintAllSheets
                End If
            End If

            translator.SaveCopyAs(sourceDoc, context, options, dataMedium)
        End Sub

        Private Function ConstruirNombreArchivo(pattern As String, item As ScannedComponentItem) As String
            Dim rawName As String = pattern _
                .Replace("{PartNumber}", item.PartNumber) _
                .Replace("{Revision}", item.Revision) _
                .Replace("{Title}", item.Title)

            For Each invalidCh As Char In System.IO.Path.GetInvalidFileNameChars()
                rawName = rawName.Replace(invalidCh, "_"c)
            Next

            Return rawName.Trim()
        End Function

    End Class

End Namespace

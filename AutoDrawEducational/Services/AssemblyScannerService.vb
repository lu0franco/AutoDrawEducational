' ============================================================================
' ARCHIVO: Services/AssemblyScannerService.vb
' ETAPA 2: Escaneo recursivo del ensamble y deteccion de planos faltantes
' NOTA VB.NET: Usamos System.IO.Path y System.IO.File calificados para evitar
'              ambiguedad (BC30561) con Inventor.Path y Inventor.File.
' ============================================================================
Option Explicit On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports Inventor
Imports AutoDrawEducational.Models

Namespace Services

    ''' <summary>
    ''' Recorre el documento activo en Inventor 2027, clasifica piezas estandar,
    ''' piezas de chapa metalica y subensambles, y verifica el estado de su plano.
    ''' </summary>
    Public Class AssemblyScannerService

        Private ReadOnly _app As Inventor.Application

        Public Sub New(app As Inventor.Application)
            _app = app
        End Sub

        ''' <summary>
        ''' PASO 1: Escanea el ensamble o pieza activa y devuelve una lista lista para WinForms.
        ''' </summary>
        Public Function ScanActiveDocument(drawingExtension As String) As List(Of ScannedComponentItem)
            Dim results As New List(Of ScannedComponentItem)()
            Dim activeDoc As Document = _app.ActiveDocument

            If activeDoc Is Nothing Then
                Throw New InvalidOperationException("Abre un ensamble (.iam) o pieza (.ipt) antes de escanear.")
            End If

            results.Add(AnalizarDocumento(activeDoc, drawingExtension))

            ' PASO 2: Si es un ensamble, recorremos AllReferencedDocuments para obtener
            ' todas las piezas y subensambles unicos sin duplicar instancias repetidas.
            If activeDoc.DocumentType = DocumentTypeEnum.kAssemblyDocumentObject Then
                For Each refDoc As Document In activeDoc.AllReferencedDocuments
                    If EsPiezaContentCenter(refDoc) Then Continue For
                    If String.IsNullOrEmpty(refDoc.FullFileName) Then Continue For

                    results.Add(AnalizarDocumento(refDoc, drawingExtension))
                Next
            End If

            Return results
        End Function

        ''' <summary>
        ''' PASO 3: Lee iProperties, caja delimitadora (RangeBox) y busca el plano homonimo.
        ''' </summary>
        Private Function AnalizarDocumento(doc As Document, drawingExt As String) As ScannedComponentItem
            Dim item As New ScannedComponentItem With {
                .FullFileName = doc.FullFileName,
                .FileNameOnly = System.IO.Path.GetFileName(doc.FullFileName)
            }

            Dim designProps As PropertySet = doc.PropertySets.Item("Design Tracking Properties")
            item.PartNumber = ObtenerPropiedadSegura(designProps, "Part Number", System.IO.Path.GetFileNameWithoutExtension(doc.FullFileName))
            item.Material = ObtenerPropiedadSegura(designProps, "Material", "Generico")

            Dim summaryProps As PropertySet = doc.PropertySets.Item("Inventor Summary Information")
            item.Title = ObtenerPropiedadSegura(summaryProps, "Title", item.PartNumber)
            item.Revision = ObtenerPropiedadSegura(summaryProps, "Revision Number", "A")

            ' PASO 4: Clasificacion segun tipo de documento y definicion de componente
            If doc.DocumentType = DocumentTypeEnum.kAssemblyDocumentObject Then
                item.Category = ComponentCategory.Assembly
                Dim asmDoc As AssemblyDocument = DirectCast(doc, AssemblyDocument)
                ExtraerDimensionesCaja(asmDoc.ComponentDefinition.RangeBox, item)

            ElseIf doc.DocumentType = DocumentTypeEnum.kPartDocumentObject Then
                Dim partDoc As PartDocument = DirectCast(doc, PartDocument)

                If TypeOf partDoc.ComponentDefinition Is SheetMetalComponentDefinition Then
                    item.Category = ComponentCategory.SheetMetalPart
                    Dim smDef As SheetMetalComponentDefinition = DirectCast(partDoc.ComponentDefinition, SheetMetalComponentDefinition)
                    item.HasFlatPattern = smDef.HasFlatPattern
                    ' En la API de Inventor todas las longitudes internas estan en centimetros (x10 = mm)
                    item.SheetThicknessMm = Math.Round(CDbl(smDef.Thickness.Value) * 10.0, 2)
                Else
                    item.Category = ComponentCategory.StandardPart
                End If

                ExtraerDimensionesCaja(partDoc.ComponentDefinition.RangeBox, item)
            End If

            ' PASO 5: Detectar si existe plano (.idw o .dwg) junto al modelo y comparar fechas
            Dim expectedDrawing As String = System.IO.Path.ChangeExtension(doc.FullFileName, drawingExt)
            If System.IO.File.Exists(expectedDrawing) Then
                item.ExistingDrawingPath = expectedDrawing
                Dim modelTime As DateTime = System.IO.File.GetLastWriteTimeUtc(doc.FullFileName)
                Dim drawingTime As DateTime = System.IO.File.GetLastWriteTimeUtc(expectedDrawing)

                If modelTime > drawingTime.AddSeconds(2) Then
                    item.Status = DrawingSyncStatus.Outdated
                    item.IncludeInBatch = True
                Else
                    item.Status = DrawingSyncStatus.UpToDate
                    item.IncludeInBatch = False
                End If
            Else
                item.Status = DrawingSyncStatus.Missing
                item.IncludeInBatch = True
            End If

            Return item
        End Function

        Private Sub ExtraerDimensionesCaja(box As Box, item As ScannedComponentItem)
            If box Is Nothing Then Return
            item.BoundingWidthMm = Math.Round((box.MaxPoint.X - box.MinPoint.X) * 10.0, 1)
            item.BoundingHeightMm = Math.Round((box.MaxPoint.Y - box.MinPoint.Y) * 10.0, 1)
            item.BoundingDepthMm = Math.Round((box.MaxPoint.Z - box.MinPoint.Z) * 10.0, 1)
        End Sub

        Private Function EsPiezaContentCenter(doc As Document) As Boolean
            Try
                If doc.DocumentType <> DocumentTypeEnum.kPartDocumentObject Then Return False
                Dim partDoc As PartDocument = DirectCast(doc, PartDocument)
                Return partDoc.ComponentDefinition.IsContentMember
            Catch
                Return False
            End Try
        End Function

        Private Function ObtenerPropiedadSegura(propSet As PropertySet, propName As String, fallback As String) As String
            Try
                Dim val As String = Convert.ToString(propSet.Item(propName).Value)
                Return If(String.IsNullOrWhiteSpace(val), fallback, val.Trim())
            Catch
                Return fallback
            End Try
        End Function

    End Class

End Namespace

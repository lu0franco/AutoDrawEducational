' ============================================================================
' ARCHIVO: Models/AutoDrawModels.vb
' PROPOSITO: Estructuras de datos educativas compartidas entre todos los servicios.
'            En .NET moderno usamos System.Text.Json en lugar del obsoleto
'            BinaryFormatter para guardar perfiles de usuario.
' ============================================================================
Option Explicit On
Option Infer On

Imports System.Collections.Generic
Imports System.Text.Json

Namespace Models

    Public Enum DrawingSyncStatus
        Missing = 0      ' No existe archivo .idw / .dwg en disco
        Outdated = 1     ' El modelo 3D fue guardado despues que el plano
        UpToDate = 2     ' El plano esta al dia respecto al modelo 3D
    End Enum

    Public Enum ComponentCategory
        Assembly = 0
        StandardPart = 1
        SheetMetalPart = 2
        ContentCenterPart = 3
    End Enum

    Public Enum ViewSlotType
        NoView = 0
        BaseView = 1
        ProjectedView = 2
        FlatPatternView = 3
    End Enum

    Public Enum ViewSlotOrientation
        Front = 0
        Top = 1
        Bottom = 2
        Left = 3
        Right = 4
        Back = 5
        IsoTopRight = 6
        IsoTopLeft = 7
        FlatPattern = 8
    End Enum

    Public Enum ViewSlotStyle
        HiddenLineRemoved = 0
        HiddenLine = 1
        Shaded = 2
        FromBase = 3
    End Enum

    ''' <summary>
    ''' Celda individual dentro de la cuadricula 3x3 del Disenador de Vistas (1=abajo-izq .. 9=arriba-der).
    ''' </summary>
    Public Class LayoutSlotConfig
        Public Property SlotIndex As Integer = 1
        Public Property ViewType As ViewSlotType = ViewSlotType.NoView
        Public Property Orientation As ViewSlotOrientation = ViewSlotOrientation.Front
        Public Property LinkedSlotIndex As Integer = 0
        Public Property ViewStyle As ViewSlotStyle = ViewSlotStyle.HiddenLineRemoved
    End Class

    ''' <summary>
    ''' Margenes del area util de dibujo en milimetros (X1, X2, X3, Y1, Y2, Y3).
    ''' </summary>
    Public Class DrawingOffsetsConfig
        Public Property X1Mm As Double = 22.0
        Public Property X2Mm As Double = 14.0
        Public Property X3Mm As Double = 22.0
        Public Property Y1Mm As Double = 46.0
        Public Property Y2Mm As Double = 22.0
        Public Property Y3Mm As Double = 20.0
    End Class

    ''' <summary>
    ''' Plantilla completa de disposicion de vistas 3x3 guardable en JSON.
    ''' </summary>
    Public Class ViewLayoutPreset
        Public Property Id As String = "layout-part"
        Public Property Name As String = "Default Part Drawing Layout"
        Public Property Slots As New List(Of LayoutSlotConfig)()
        Public Property PartOffsets As New DrawingOffsetsConfig()
        Public Property AssyOffsets As New DrawingOffsetsConfig() With {
            .X1Mm = 24.0, .X2Mm = 16.0, .X3Mm = 26.0,
            .Y1Mm = 48.0, .Y2Mm = 24.0, .Y3Mm = 24.0
        }
        Public Property AutoScale As Boolean = True
        Public Property UseScaleList As Boolean = True
    End Class

    Public Class LayoutCatalogState
        Public Property Presets As New List(Of ViewLayoutPreset)()
        Public Property DefaultPartLayoutName As String = "Default Part Drawing Layout"
        Public Property DefaultSheetMetalLayoutName As String = "Default Sheet Metal Drawing Layout"
        Public Property DefaultAssyLayoutName As String = "Default Assembly Drawing Layout"
    End Class

    Public Class ScannedComponentItem
        Public Property IncludeInBatch As Boolean = True
        Public Property FullFileName As String = String.Empty
        Public Property FileNameOnly As String = String.Empty
        Public Property PartNumber As String = String.Empty
        Public Property Title As String = String.Empty
        Public Property Revision As String = "A"
        Public Property Material As String = "Acero"
        Public Property Category As ComponentCategory = ComponentCategory.StandardPart
        Public Property Status As DrawingSyncStatus = DrawingSyncStatus.Missing
        Public Property ExistingDrawingPath As String = String.Empty
        Public Property AssignedLayoutName As String = "Default Part Drawing Layout"
        Public Property HasFlatPattern As Boolean = False
        Public Property SheetThicknessMm As Double = 0.0
        Public Property BoundingWidthMm As Double = 0.0
        Public Property BoundingHeightMm As Double = 0.0
        Public Property BoundingDepthMm As Double = 0.0

        Public ReadOnly Property StatusLabel As String
            Get
                Select Case Status
                    Case DrawingSyncStatus.Missing
                        Return "Sin plano"
                    Case DrawingSyncStatus.Outdated
                        Return "Desactualizado"
                    Case Else
                        Return "Actualizado"
                End Select
            End Get
        End Property
    End Class

    Public Class DrawingLayoutProfile
        Public Property TemplatePath As String = String.Empty
        Public Property DrawingExtension As String = ".idw"
        Public Property SheetFormatName As String = "AUTO"
        Public Property SingleDrawingFileMode As Boolean = True
        Public Property SingleDrawingOutputPath As String = String.Empty
        Public Property AutoComputeScale As Boolean = True
        Public Property UseScaleList As Boolean = True
        Public Property FixedScaleRatio As Double = 1.0
        Public Property CreateFrontView As Boolean = True
        Public Property CreateTopView As Boolean = True
        Public Property CreateRightView As Boolean = True
        Public Property CreateIsoView As Boolean = True
        Public Property CreateFlatPatternView As Boolean = True
        Public Property AddGeneralDimensions As Boolean = True
        Public Property InsertQrTraceability As Boolean = False
        Public Property InsertRevisionTable As Boolean = False
        Public Property LayoutCatalog As LayoutCatalogState = ProfileStorageHelper.CreateDefaultCatalog()
    End Class

    Public Class ExportJobConfig
        Public Property OutputFolder As String = String.Empty
        Public Property NamingRule As String = "{PartNumber}_Rev{Revision}_{Title}"
        Public Property ExportPdf As Boolean = True
        Public Property ExportDwg As Boolean = False
        Public Property ExportDxf As Boolean = True
        Public Property ExportStep As Boolean = False
    End Class

    Public Class BatchOperationResult
        Public Property ComponentName As String = String.Empty
        Public Property DrawingPath As String = String.Empty
        Public Property ExportedFiles As New List(Of String)()
        Public Property Success As Boolean = True
        Public Property Message As String = String.Empty
    End Class

    Public NotInheritable Class ProfileStorageHelper
        Private Sub New()
        End Sub

        Public Shared Function CreateEmptySlots() As List(Of LayoutSlotConfig)
            Dim list As New List(Of LayoutSlotConfig)()
            For i As Integer = 1 To 9
                list.Add(New LayoutSlotConfig With {.SlotIndex = i})
            Next
            Return list
        End Function

        Public Shared Function CreateDefaultCatalog() As LayoutCatalogState
            Dim catalog As New LayoutCatalogState()

            ' 1. Default Part Drawing Layout: Vista 1=Front, 2=Right(1), 4=Top(1), 5=Iso(Shaded)
            Dim partSlots As List(Of LayoutSlotConfig) = CreateEmptySlots()
            partSlots(0) = New LayoutSlotConfig With {.SlotIndex = 1, .ViewType = ViewSlotType.BaseView, .Orientation = ViewSlotOrientation.Front, .ViewStyle = ViewSlotStyle.HiddenLineRemoved}
            partSlots(1) = New LayoutSlotConfig With {.SlotIndex = 2, .ViewType = ViewSlotType.ProjectedView, .Orientation = ViewSlotOrientation.Right, .LinkedSlotIndex = 1, .ViewStyle = ViewSlotStyle.FromBase}
            partSlots(3) = New LayoutSlotConfig With {.SlotIndex = 4, .ViewType = ViewSlotType.ProjectedView, .Orientation = ViewSlotOrientation.Top, .LinkedSlotIndex = 1, .ViewStyle = ViewSlotStyle.FromBase}
            partSlots(4) = New LayoutSlotConfig With {.SlotIndex = 5, .ViewType = ViewSlotType.BaseView, .Orientation = ViewSlotOrientation.IsoTopRight, .ViewStyle = ViewSlotStyle.Shaded}
            catalog.Presets.Add(New ViewLayoutPreset With {
                .Id = "layout-part",
                .Name = "Default Part Drawing Layout",
                .Slots = partSlots
            })

            ' 2. Default Sheet Metal Drawing Layout: incluye Flat Pattern en Slot 3
            Dim smSlots As List(Of LayoutSlotConfig) = CreateEmptySlots()
            smSlots(0) = New LayoutSlotConfig With {.SlotIndex = 1, .ViewType = ViewSlotType.BaseView, .Orientation = ViewSlotOrientation.Front, .ViewStyle = ViewSlotStyle.HiddenLineRemoved}
            smSlots(1) = New LayoutSlotConfig With {.SlotIndex = 2, .ViewType = ViewSlotType.ProjectedView, .Orientation = ViewSlotOrientation.Right, .LinkedSlotIndex = 1, .ViewStyle = ViewSlotStyle.FromBase}
            smSlots(2) = New LayoutSlotConfig With {.SlotIndex = 3, .ViewType = ViewSlotType.FlatPatternView, .Orientation = ViewSlotOrientation.FlatPattern, .ViewStyle = ViewSlotStyle.HiddenLineRemoved}
            smSlots(3) = New LayoutSlotConfig With {.SlotIndex = 4, .ViewType = ViewSlotType.ProjectedView, .Orientation = ViewSlotOrientation.Top, .LinkedSlotIndex = 1, .ViewStyle = ViewSlotStyle.FromBase}
            smSlots(5) = New LayoutSlotConfig With {.SlotIndex = 6, .ViewType = ViewSlotType.BaseView, .Orientation = ViewSlotOrientation.IsoTopRight, .ViewStyle = ViewSlotStyle.Shaded}
            catalog.Presets.Add(New ViewLayoutPreset With {
                .Id = "layout-sheetmetal",
                .Name = "Default Sheet Metal Drawing Layout",
                .Slots = smSlots
            })

            ' 3. Default Assembly Drawing Layout
            Dim assySlots As List(Of LayoutSlotConfig) = CreateEmptySlots()
            assySlots(0) = New LayoutSlotConfig With {.SlotIndex = 1, .ViewType = ViewSlotType.BaseView, .Orientation = ViewSlotOrientation.Front, .ViewStyle = ViewSlotStyle.HiddenLineRemoved}
            assySlots(1) = New LayoutSlotConfig With {.SlotIndex = 2, .ViewType = ViewSlotType.ProjectedView, .Orientation = ViewSlotOrientation.Right, .LinkedSlotIndex = 1, .ViewStyle = ViewSlotStyle.FromBase}
            assySlots(3) = New LayoutSlotConfig With {.SlotIndex = 4, .ViewType = ViewSlotType.ProjectedView, .Orientation = ViewSlotOrientation.Top, .LinkedSlotIndex = 1, .ViewStyle = ViewSlotStyle.FromBase}
            assySlots(4) = New LayoutSlotConfig With {.SlotIndex = 5, .ViewType = ViewSlotType.BaseView, .Orientation = ViewSlotOrientation.IsoTopRight, .ViewStyle = ViewSlotStyle.Shaded}
            catalog.Presets.Add(New ViewLayoutPreset With {
                .Id = "layout-assy",
                .Name = "Default Assembly Drawing Layout",
                .Slots = assySlots
            })

            Return catalog
        End Function

        Public Shared Function DefaultLayoutNameForCategory(cat As ComponentCategory, catalog As LayoutCatalogState) As String
            If catalog Is Nothing Then Return "Default Part Drawing Layout"
            Select Case cat
                Case ComponentCategory.SheetMetalPart
                    Return catalog.DefaultSheetMetalLayoutName
                Case ComponentCategory.Assembly
                    Return catalog.DefaultAssyLayoutName
                Case Else
                    Return catalog.DefaultPartLayoutName
            End Select
        End Function

        Public Shared Function FindPresetByName(catalog As LayoutCatalogState, layoutName As String) As ViewLayoutPreset
            If catalog Is Nothing OrElse catalog.Presets.Count = 0 Then
                catalog = CreateDefaultCatalog()
            End If
            Dim match As ViewLayoutPreset = catalog.Presets.Find(Function(p) String.Equals(p.Name, layoutName, StringComparison.OrdinalIgnoreCase))
            Return If(match, catalog.Presets(0))
        End Function

        Public Shared Function GetCatalogDefaultPath() As String
            Return System.IO.Path.Combine(
                System.Environment.GetFolderPath(System.Environment.SpecialFolder.ApplicationData),
                "AutoDrawEducational",
                "layout_catalog.json"
            )
        End Function

        Public Shared Sub SaveLayoutCatalog(catalog As LayoutCatalogState, Optional filePath As String = "")
            Dim pathToUse As String = If(String.IsNullOrWhiteSpace(filePath), GetCatalogDefaultPath(), filePath)
            Dim options As New JsonSerializerOptions With {.WriteIndented = True}
            Dim json As String = JsonSerializer.Serialize(catalog, options)
            System.IO.Directory.CreateDirectory(System.IO.Path.GetDirectoryName(pathToUse))
            System.IO.File.WriteAllText(pathToUse, json)
        End Sub

        Public Shared Function LoadLayoutCatalog(Optional filePath As String = "") As LayoutCatalogState
            Dim pathToUse As String = If(String.IsNullOrWhiteSpace(filePath), GetCatalogDefaultPath(), filePath)
            If Not System.IO.File.Exists(pathToUse) Then
                Return CreateDefaultCatalog()
            End If
            Try
                Dim json As String = System.IO.File.ReadAllText(pathToUse)
                Dim loaded As LayoutCatalogState = JsonSerializer.Deserialize(Of LayoutCatalogState)(json)
                If loaded Is Nothing OrElse loaded.Presets Is Nothing OrElse loaded.Presets.Count = 0 Then
                    Return CreateDefaultCatalog()
                End If
                Return loaded
            Catch
                Return CreateDefaultCatalog()
            End Try
        End Function

        Public Shared Sub SaveProfile(profile As DrawingLayoutProfile, filePath As String)
            Dim options As New JsonSerializerOptions With {.WriteIndented = True}
            Dim json As String = JsonSerializer.Serialize(profile, options)
            System.IO.Directory.CreateDirectory(System.IO.Path.GetDirectoryName(filePath))
            System.IO.File.WriteAllText(filePath, json)
        End Sub

        Public Shared Function LoadProfile(filePath As String) As DrawingLayoutProfile
            If Not System.IO.File.Exists(filePath) Then
                Return New DrawingLayoutProfile()
            End If
            Dim json As String = System.IO.File.ReadAllText(filePath)
            Return If(JsonSerializer.Deserialize(Of DrawingLayoutProfile)(json), New DrawingLayoutProfile())
        End Function
    End Class

End Namespace

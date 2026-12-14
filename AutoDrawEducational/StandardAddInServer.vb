' ============================================================================
' ARCHIVO: StandardAddInServer.vb
' ETAPA 1: Punto de entrada COM e integracion en la Cinta (Ribbon) de Inventor
' NOTA VB.NET: No envolvemos esta clase en "Namespace AutoDrawEducational"
'              porque <RootNamespace> en el .vbproj ya lo agrega automaticamente.
' ============================================================================
Option Explicit On
Option Infer On

Imports System
Imports System.Linq
Imports System.Reflection
Imports System.Runtime.InteropServices
Imports System.Windows.Forms
Imports Inventor
Imports AutoDrawEducational.Forms

''' <summary>
''' PASO 1: Toda extension de Inventor implementa Inventor.ApplicationAddInServer.
''' El Guid debe coincidir exactamente con ClassId y ClientId del archivo .addin.
''' </summary>
<GuidAttribute("A47F8E21-5B9C-4E1A-9D32-7C18B4F20E11")>
<ComVisible(True)>
<ProgIdAttribute("AutoDrawEducational.StandardAddInServer")>
Public Class StandardAddInServer
    Implements Inventor.ApplicationAddInServer

    ' Referencia global a la sesion activa de Autodesk Inventor 2027
    Private _inventorApp As Inventor.Application
    Private _clientId As String

    ' Definiciones de UI que debemos limpiar al cerrar Inventor
    Private _openManagerBtn As ButtonDefinition
    Private _uiEvents As UserInterfaceEvents

    ''' <summary>
    ''' PASO 2: Inventor llama a Activate() al cargar el Add-in.
    ''' Aqui creamos el boton en la pestaña personalizada del Ribbon con sus iconos.
    ''' </summary>
    Public Sub Activate(addInSiteObject As ApplicationAddInSite, firstTime As Boolean) Implements ApplicationAddInServer.Activate
        Try
            _inventorApp = addInSiteObject.Application
            _clientId = "{A47F8E21-5B9C-4E1A-9D32-7C18B4F20E11}"

            ' Suscribimos eventos de UI por si el usuario restablece el Ribbon
            _uiEvents = _inventorApp.UserInterfaceManager.UserInterfaceEvents

            ' PASO 3: Cargar los iconos 16x16 y 32x32 incrustados en Resources/
            Dim icon16 As Object = CargarIconoIncrustado("AutoDrawEducational_16.png")
            Dim icon32 As Object = CargarIconoIncrustado("AutoDrawEducational_32.png")

            ' PASO 4: Crear la definicion del comando (ButtonDefinition)
            Dim controlDefs As ControlDefinitions = _inventorApp.CommandManager.ControlDefinitions
            _openManagerBtn = controlDefs.AddButtonDefinition(
                DisplayName:="AutoDRAW" & vbCrLf & "Educativo",
                InternalName:="AutoDrawEducational:OpenAutoDrawManager",
                Classification:=CommandTypesEnum.kQueryOnlyCmdType,
                ClientId:=_clientId,
                DescriptionText:="Escanea ensambles, genera planos automaticos, Flat Patterns y exporta lotes.",
                ToolTipText:="Abrir gestor educativo AutoDRAW (VB.NET + WinForms)",
                StandardIcon:=icon16,
                LargeIcon:=icon32
            )

            ' Conectamos el evento OnExecute usando AddHandler
            AddHandler _openManagerBtn.OnExecute, AddressOf OnOpenManagerClicked

            ' PASO 5: Si es la primera vez (o al reiniciar UI), agregamos el boton a la Cinta
            If firstTime Then
                RegistrarBotonEnCinta()
            End If

        Catch ex As Exception
            MessageBox.Show(
                "Error al inicializar AutoDrawEducational: " & ex.Message,
                "AutoDRAW Educativo",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error
            )
        End Try
    End Sub

    ''' <summary>
    ''' Convierte un recurso PNG incrustado a IPictureDisp compatible con .NET 8/10
    ''' usando OleCreatePictureIndirect (sin depender de AxHost legado).
    ''' </summary>
    Private Function CargarIconoIncrustado(fileNameSuffix As String) As Object
        Try
            Dim asm As Assembly = Assembly.GetExecutingAssembly()
            Dim fullResName As String = asm.GetManifestResourceNames().
                FirstOrDefault(Function(n) n.EndsWith(fileNameSuffix, StringComparison.OrdinalIgnoreCase))

            If String.IsNullOrEmpty(fullResName) Then Return Nothing

            Using stream As System.IO.Stream = asm.GetManifestResourceStream(fullResName)
                If stream Is Nothing Then Return Nothing
                Using bmp As New System.Drawing.Bitmap(stream)
                    Return PictureDispConverter.ToIPictureDisp(bmp)
                End Using
            End Using
        Catch
            Return Nothing
        End Try
    End Function

    ''' <summary>
    ''' PASO 6: Ubica el boton en los entornos principales: Ensamble, Pieza y Plano.
    ''' </summary>
    Private Sub RegistrarBotonEnCinta()
        Dim uiMgr As UserInterfaceManager = _inventorApp.UserInterfaceManager
        Dim entornos As String() = {"Assembly", "Part", "Drawing"}

        For Each nombreEntorno As String In entornos
            Dim ribbon As Ribbon = uiMgr.Ribbons.Item(nombreEntorno)

            Dim tab As RibbonTab
            Try
                tab = ribbon.RibbonTabs.Item("AutoDrawEducational.Tab")
            Catch
                tab = ribbon.RibbonTabs.Add(
                    DisplayName:="AutoDRAW Edu",
                    InternalName:="AutoDrawEducational.Tab",
                    ClientId:=_clientId
                )
            End Try

            Dim panel As RibbonPanel
            Try
                panel = tab.RibbonPanels.Item("AutoDrawEducational.Panel")
            Catch
                panel = tab.RibbonPanels.Add(
                    DisplayName:="Automatizacion de Planos",
                    InternalName:="AutoDrawEducational.Panel",
                    ClientId:=_clientId
                )
            End Try

            panel.CommandControls.AddButton(_openManagerBtn, UseLargeIcon:=True)
        Next
    End Sub

    ''' <summary>
    ''' PASO 7: Manejador del clic en el Ribbon. Muestra el formulario WinForms
    ''' acoplado como ventana hija de la ventana principal de Inventor (MainFrameHWND).
    ''' </summary>
    Private Sub OnOpenManagerClicked(context As NameValueMap)
        Try
            Dim ownerWindow As New InventorWindowWrapper(New IntPtr(_inventorApp.MainFrameHWND))
            Using frm As New AutoDrawManagerForm(_inventorApp)
                frm.ShowDialog(ownerWindow)
            End Using
        Catch ex As Exception
            MessageBox.Show(
                "No se pudo abrir AutoDRAW Manager: " & ex.Message,
                "Error en ejecucion",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning
            )
        End Try
    End Sub

    ''' <summary>
    ''' PASO 8: Limpieza obligatoria de objetos COM al desactivar el Add-in.
    ''' </summary>
    Public Sub Deactivate() Implements ApplicationAddInServer.Deactivate
        If _openManagerBtn IsNot Nothing Then
            RemoveHandler _openManagerBtn.OnExecute, AddressOf OnOpenManagerClicked
            Marshal.ReleaseComObject(_openManagerBtn)
            _openManagerBtn = Nothing
        End If

        _uiEvents = Nothing
        _inventorApp = Nothing
        GC.Collect()
        GC.WaitForPendingFinalizers()
    End Sub

    Public ReadOnly Property Automation As Object Implements ApplicationAddInServer.Automation
        Get
            Return Nothing
        End Get
    End Property

    Public Sub ExecuteCommand(commandID As Integer) Implements ApplicationAddInServer.ExecuteCommand
        ' Metodo heredado de la interfaz COM (no usado en Ribbon moderno)
    End Sub

End Class

''' <summary>
''' Envoltorio ligero para pasar el HWND de Inventor como padre de WinForms.
''' </summary>
Friend Class InventorWindowWrapper
    Implements IWin32Window

    Private ReadOnly _hwnd As IntPtr

    Public Sub New(handle As IntPtr)
        _hwnd = handle
    End Sub

    Public ReadOnly Property Handle As IntPtr Implements IWin32Window.Handle
        Get
            Return _hwnd
        End Get
    End Property
End Class

''' <summary>
''' Convierte System.Drawing.Bitmap a IPictureDisp usando OleCreatePictureIndirect
''' (patron compatible con .NET 8/10 donde AxHost.GetIPictureDispFromPicture fue retirado).
''' </summary>
Friend NotInheritable Class PictureDispConverter
    <StructLayout(LayoutKind.Sequential)>
    Private Structure PICTDESC_BMP
        Public cbSizeOfStruct As Integer
        Public picType As Integer
        Public hbitmap As IntPtr
        Public hpal As IntPtr
        Public unused As Integer
    End Structure

    <DllImport("oleaut32.dll", PreserveSig:=False)>
    Private Shared Sub OleCreatePictureIndirect(
        ByRef lpPictDesc As PICTDESC_BMP,
        ByRef riid As Guid,
        <MarshalAs(UnmanagedType.Bool)> fOwn As Boolean,
        <MarshalAs(UnmanagedType.IUnknown)> ByRef ppvObj As Object)
    End Sub

    Public Shared Function ToIPictureDisp(bmp As System.Drawing.Bitmap) As Object
        Dim desc As New PICTDESC_BMP With {
            .cbSizeOfStruct = Marshal.SizeOf(GetType(PICTDESC_BMP)),
            .picType = 1, ' PICTYPE_BITMAP
            .hbitmap = bmp.GetHbitmap(),
            .hpal = IntPtr.Zero
        }
        Dim iidIPictureDisp As New Guid("7BF80981-BF32-101A-8BBB-00AA00300CAB")
        Dim pictureObj As Object = Nothing
        OleCreatePictureIndirect(desc, iidIPictureDisp, True, pictureObj)
        Return pictureObj
    End Function
End Class

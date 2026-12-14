# AutoDrawEducational — Réplica Educativa de AutoDRAW (VB.NET + Inventor 2027)

Proyecto educativo paso a paso en **Visual Basic .NET (net8.0-windows)** y **Windows Forms** con solución moderna **`.slnx`**, referencia **COMReference** directa a Inventor y despliegue automático hacia `Release\` y `C:\ProgramData\Autodesk\Inventor Addins\`.

## Requisitos de Desarrollo

1. **Autodesk Inventor 2027** instalado en Windows (x64).
2. **Visual Studio 2022 (v17.12+)** o **Visual Studio 2026** con soporte `.slnx` y carga de trabajo *Desarrollo de escritorio de .NET*.
3. SDK de **.NET 8.0** / **.NET 10.0**.

## Cómo abrir y depurar paso a paso

1. Descomprime este archivo ZIP en una carpeta local (por ejemplo `C:\Dev\AutoDrawEducational`).
2. Abre `AutoDrawEducational.slnx` con Visual Studio.
3. El proyecto usa `<COMReference Include="Inventor">` con `EmbedInteropTypes=true`, por lo que resuelve la API de Inventor automáticamente vía registro COM de Windows.
4. Compila la solución (**Ctrl + Shift + B**). El target `CopyBuildOutputs` copiará automáticamente la compilación en:
   - `Release\` (junto al archivo `.slnx`, sin archivos `.pdb`)
   - `C:\ProgramData\Autodesk\Inventor Addins\` (ejecuta Visual Studio como Administrador si deseas escritura directa en `ProgramData`).
5. Para depurar con puntos de interrupción, en Propiedades del Proyecto > Depurar, establece:
   - **Programa externo**: `C:\Program Files\Autodesk\Inventor 2027\Bin\Inventor.exe`
6. Inicia Inventor 2027, abre un ensamble (`.iam`), ve a la pestaña **AutoDRAW Edu** y haz clic en **AutoDRAW Educativo**.

## Estructura de la Solución

- `AutoDrawEducational.slnx`: Solución XML moderna sin GUIDs heredados.
- `AutoDrawEducational/AutoDrawEducational.vbproj`: Proyecto SDK-style con `COMReference`, `Resources\` incrustados y `CopyBuildOutputs`.
- `AutoDrawEducational/Resources/`: Iconos `AutoDrawEducational_32.png`, `AutoDrawEducational_16.png` e `AutoDrawEducational.ico`.
- `AutoDrawEducational/StandardAddInServer.vb`: Punto de entrada COM (`ApplicationAddInServer`) y carga de iconos del Ribbon.
- `AutoDrawEducational/Forms/AutoDrawManagerForm.vb`: Interfaz WinForms principal.
- `AutoDrawEducational/Services/`: Servicios modulares de escaneo, generación de planos, chapa metálica/QR y exportación por lotes.

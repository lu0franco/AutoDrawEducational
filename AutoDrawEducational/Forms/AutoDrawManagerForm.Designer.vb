' ============================================================================
' ARCHIVO: Forms/AutoDrawManagerForm.Designer.vb
' PROPOSITO: Construccion declarativa de controles WinForms sin depender de
'            archivos .resx binarios para facilitar la lectura educativa.
' ============================================================================
Option Explicit On
Option Infer On

Imports System.Drawing
Imports System.Windows.Forms

Namespace Forms

    Partial Public Class AutoDrawManagerForm
        Inherits Form

        Friend WithEvents btnScanAssembly As Button
        Friend WithEvents btnSelectMissing As Button
        Friend WithEvents btnOpenLayoutDesigner As Button
        Friend WithEvents btnGenerateDrawings As Button
        Friend WithEvents btnExportBatch As Button
        Friend WithEvents btnBrowseTemplate As Button
        Friend WithEvents btnReloadFormats As Button
        Friend WithEvents btnBrowseOutput As Button
        Friend WithEvents dgvComponents As DataGridView
        Friend WithEvents cboSheetFormat As ComboBox
        Friend WithEvents txtScale As TextBox
        Friend WithEvents chkSingleDrawingFile As CheckBox
        Friend WithEvents chkAutoScale As CheckBox
        Friend WithEvents chkUseScaleList As CheckBox
        Friend WithEvents chkFront As CheckBox
        Friend WithEvents chkTop As CheckBox
        Friend WithEvents chkRight As CheckBox
        Friend WithEvents chkIso As CheckBox
        Friend WithEvents chkFlatPattern As CheckBox
        Friend WithEvents chkQrCode As CheckBox
        Friend WithEvents chkRevTable As CheckBox
        Friend WithEvents txtTemplatePath As TextBox
        Friend WithEvents txtOutputFolder As TextBox
        Friend WithEvents txtNamingRule As TextBox
        Friend WithEvents chkPdf As CheckBox
        Friend WithEvents chkDwg As CheckBox
        Friend WithEvents chkDxf As CheckBox
        Friend WithEvents chkStep As CheckBox
        Friend WithEvents lstLog As ListBox
        Friend WithEvents progressBatch As ProgressBar
        Friend WithEvents lblSummary As Label

        Private Sub InitializeComponent()
            Me.Text = "AutoDrawEducational — Gestor AutoDRAW para Inventor 2027"
            Me.Size = New Size(1240, 810)
            Me.MinimumSize = New Size(1060, 740)
            Me.StartPosition = FormStartPosition.CenterParent
            Me.Font = New Font("Segoe UI", 9.0F, FontStyle.Regular)
            Me.BackColor = Color.FromArgb(248, 250, 252)

            ' --- Barra superior de acciones ---
            Dim pnlTop As New Panel With {
                .Dock = DockStyle.Top,
                .Height = 54,
                .Padding = New Padding(12, 10, 12, 10),
                .BackColor = Color.White
            }

            btnScanAssembly = New Button With {
                .Text = "1. Escanear Ensamble",
                .Location = New Point(12, 11),
                .Size = New Size(165, 32),
                .BackColor = Color.FromArgb(2, 132, 199),
                .ForeColor = Color.White,
                .FlatStyle = FlatStyle.Flat
            }

            btnSelectMissing = New Button With {
                .Text = "Seleccionar Faltantes",
                .Location = New Point(186, 11),
                .Size = New Size(155, 32),
                .FlatStyle = FlatStyle.Flat
            }

            btnOpenLayoutDesigner = New Button With {
                .Text = "Disenador Vistas (3x3)...",
                .Location = New Point(350, 11),
                .Size = New Size(176, 32),
                .BackColor = Color.FromArgb(30, 41, 59),
                .ForeColor = Color.White,
                .FlatStyle = FlatStyle.Flat
            }

            lblSummary = New Label With {
                .Text = "Listo para escanear el documento activo.",
                .Location = New Point(540, 18),
                .AutoSize = True,
                .ForeColor = Color.FromArgb(71, 85, 105)
            }

            pnlTop.Controls.AddRange(New Control() {btnScanAssembly, btnSelectMissing, btnOpenLayoutDesigner, lblSummary})

            ' --- Tabla central de componentes (DataGridView) ---
            dgvComponents = New DataGridView With {
                .Dock = DockStyle.Fill,
                .AllowUserToAddRows = False,
                .AllowUserToDeleteRows = False,
                .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                .BackgroundColor = Color.White,
                .BorderStyle = BorderStyle.FixedSingle,
                .RowHeadersVisible = False,
                .SelectionMode = DataGridViewSelectionMode.FullRowSelect
            }

            ' --- Panel derecho de configuracion de plano y exportacion ---
            Dim pnlRight As New Panel With {
                .Dock = DockStyle.Right,
                .Width = 382,
                .Padding = New Padding(10),
                .BackColor = Color.FromArgb(241, 245, 249),
                .AutoScroll = True
            }

            Dim grpLayout As New GroupBox With {
                .Text = "2. Archivo Unico, Plantilla y Vistas",
                .Location = New Point(10, 8),
                .Size = New Size(356, 372)
            }

            Dim lblTpl As New Label With {.Text = "Plantilla (.idw):", .Location = New Point(12, 22), .AutoSize = True}
            txtTemplatePath = New TextBox With {.Location = New Point(12, 42), .Size = New Size(236, 24)}
            btnBrowseTemplate = New Button With {.Text = "...", .Location = New Point(252, 41), .Size = New Size(36, 25)}
            btnReloadFormats = New Button With {.Text = "Leer", .Location = New Point(292, 41), .Size = New Size(50, 25)}

            chkSingleDrawingFile = New CheckBox With {
                .Text = "Un solo archivo .idw (varias hojas)",
                .Location = New Point(12, 72),
                .Checked = True,
                .AutoSize = True,
                .Font = New Font("Segoe UI", 9.0F, FontStyle.Bold),
                .ForeColor = Color.FromArgb(3, 105, 161)
            }

            Dim lblSheet As New Label With {.Text = "Formato de plantilla:", .Location = New Point(12, 98), .AutoSize = True}
            cboSheetFormat = New ComboBox With {
                .Location = New Point(12, 118),
                .Size = New Size(330, 24),
                .DropDownStyle = ComboBoxStyle.DropDownList
            }
            cboSheetFormat.Items.AddRange(New Object() {
                "Automatico (Mejor hoja y escala)",
                "Plantilla B3 ext-DB ULTRA WIDE",
                "Plantilla B3 ext-DB Final 1.2",
                "Formato B3",
                "plantilla A3",
                "Plantilla Legal"
            })
            cboSheetFormat.SelectedIndex = 0

            chkAutoScale = New CheckBox With {.Text = "Auto-Escala", .Location = New Point(12, 150), .Checked = True, .AutoSize = True}
            chkUseScaleList = New CheckBox With {.Text = "Lista escalas", .Location = New Point(108, 150), .Checked = True, .AutoSize = True}
            txtScale = New TextBox With {.Text = "1.0", .Location = New Point(214, 148), .Size = New Size(54, 24), .Enabled = False}

            chkFront = New CheckBox With {.Text = "Vista Base (Frontal)", .Location = New Point(12, 178), .Checked = True, .AutoSize = True}
            chkTop = New CheckBox With {.Text = "Proyeccion Superior", .Location = New Point(182, 178), .Checked = True, .AutoSize = True}
            chkRight = New CheckBox With {.Text = "Proyeccion Lateral", .Location = New Point(12, 202), .Checked = True, .AutoSize = True}
            chkIso = New CheckBox With {.Text = "Vista Isometrica", .Location = New Point(182, 202), .Checked = True, .AutoSize = True}
            chkFlatPattern = New CheckBox With {.Text = "Chapa Metalica (Flat Pattern)", .Location = New Point(12, 230), .Checked = True, .AutoSize = True}
            chkQrCode = New CheckBox With {.Text = "Insertar Codigo QR (Opcional)", .Location = New Point(12, 254), .Checked = False, .AutoSize = True}
            chkRevTable = New CheckBox With {.Text = "Insertar Tabla de Referencia (Opcional)", .Location = New Point(12, 278), .Checked = False, .AutoSize = True}

            btnGenerateDrawings = New Button With {
                .Text = "Generar Planos Seleccionados",
                .Location = New Point(12, 316),
                .Size = New Size(330, 36),
                .BackColor = Color.FromArgb(5, 150, 105),
                .ForeColor = Color.White,
                .FlatStyle = FlatStyle.Flat
            }

            grpLayout.Controls.AddRange(New Control() {
                lblTpl, txtTemplatePath, btnBrowseTemplate, btnReloadFormats, chkSingleDrawingFile,
                lblSheet, cboSheetFormat, chkAutoScale, chkUseScaleList, txtScale,
                chkFront, chkTop, chkRight, chkIso, chkFlatPattern, chkQrCode, chkRevTable, btnGenerateDrawings
            })

            Dim grpExport As New GroupBox With {
                .Text = "3. Exportacion por Lotes",
                .Location = New Point(10, 388),
                .Size = New Size(356, 208)
            }

            Dim lblOut As New Label With {.Text = "Carpeta salida:", .Location = New Point(12, 22), .AutoSize = True}
            txtOutputFolder = New TextBox With {.Location = New Point(12, 42), .Size = New Size(286, 24)}
            btnBrowseOutput = New Button With {.Text = "...", .Location = New Point(304, 41), .Size = New Size(38, 25)}

            Dim lblNaming As New Label With {.Text = "Regla de nombrado:", .Location = New Point(12, 74), .AutoSize = True}
            txtNamingRule = New TextBox With {.Text = "{PartNumber}_Rev{Revision}_{Title}", .Location = New Point(12, 94), .Size = New Size(330, 24)}

            chkPdf = New CheckBox With {.Text = "PDF", .Location = New Point(12, 128), .Checked = True, .AutoSize = True}
            chkDwg = New CheckBox With {.Text = "DWG", .Location = New Point(90, 128), .Checked = False, .AutoSize = True}
            chkDxf = New CheckBox With {.Text = "DXF", .Location = New Point(168, 128), .Checked = True, .AutoSize = True}
            chkStep = New CheckBox With {.Text = "STEP", .Location = New Point(246, 128), .Checked = False, .AutoSize = True}

            btnExportBatch = New Button With {
                .Text = "Exportar Lote Ahora",
                .Location = New Point(12, 160),
                .Size = New Size(330, 34),
                .BackColor = Color.FromArgb(15, 23, 42),
                .ForeColor = Color.White,
                .FlatStyle = FlatStyle.Flat
            }

            grpExport.Controls.AddRange(New Control() {
                lblOut, txtOutputFolder, btnBrowseOutput, lblNaming, txtNamingRule,
                chkPdf, chkDwg, chkDxf, chkStep, btnExportBatch
            })

            pnlRight.Controls.AddRange(New Control() {grpLayout, grpExport})

            ' --- Panel inferior de progreso y registro de pasos ---
            Dim pnlBottom As New Panel With {
                .Dock = DockStyle.Bottom,
                .Height = 116,
                .Padding = New Padding(12, 6, 12, 8),
                .BackColor = Color.White
            }

            progressBatch = New ProgressBar With {
                .Dock = DockStyle.Top,
                .Height = 14
            }

            lstLog = New ListBox With {
                .Dock = DockStyle.Fill,
                .Font = New Font("Consolas", 8.5F),
                .BorderStyle = BorderStyle.FixedSingle
            }

            pnlBottom.Controls.Add(lstLog)
            pnlBottom.Controls.Add(progressBatch)

            ' Orden de acoplamiento WinForms (Dock)
            Me.Controls.Add(dgvComponents)
            Me.Controls.Add(pnlRight)
            Me.Controls.Add(pnlBottom)
            Me.Controls.Add(pnlTop)
        End Sub

    End Class

End Namespace

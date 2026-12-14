' ============================================================================
' ARCHIVO: Forms/ViewLayoutDesignerForm.vb
' PROPOSITO: Replica educativa del Disenador de Vistas 3x3 de AutoDRAW
'            (Views 1..9 desde abajo-izquierda, Offsets X1..X3 / Y1..Y3 y Presets).
' ============================================================================
Option Explicit On
Option Infer On

Imports System
Imports System.Collections.Generic
Imports System.Drawing
Imports System.Linq
Imports System.Windows.Forms
Imports AutoDrawEducational.Models

Namespace Forms

    Public Class ViewLayoutDesignerForm
        Inherits Form

        Private ReadOnly _catalog As LayoutCatalogState
        Private _currentPreset As ViewLayoutPreset
        Private _isLoadingUi As Boolean = False

        Private cboSelectLayout As ComboBox
        Private btnNewLayout As Button
        Private btnSaveLayout As Button
        Private btnSetForPart As Button
        Private btnSetForSheetMetal As Button
        Private btnSetForAssy As Button
        Private chkAutoScale As CheckBox
        Private chkUseScaleList As CheckBox
        Private pnlDiagram As Panel
        Private btnOk As Button
        Private btnCancel As Button

        ' Controles por celda (indice 0..8 -> View 1..View 9)
        Private ReadOnly _cboType(8) As ComboBox
        Private ReadOnly _cboOrient(8) As ComboBox
        Private ReadOnly _cboLink(8) As ComboBox
        Private ReadOnly _cboStyle(8) As ComboBox

        ' Campos de Offsets (Part y Assy)
        Private numPartX1, numPartX2, numPartX3, numPartY1, numPartY2, numPartY3 As NumericUpDown
        Private numAssyX1, numAssyX2, numAssyX3, numAssyY1, numAssyY2, numAssyY3 As NumericUpDown

        Public ReadOnly Property SelectedLayoutName As String
            Get
                Return If(_currentPreset IsNot Nothing, _currentPreset.Name, "Default Part Drawing Layout")
            End Get
        End Property

        Public Sub New(catalog As LayoutCatalogState, Optional initialLayoutName As String = "")
            _catalog = If(catalog, ProfileStorageHelper.CreateDefaultCatalog())
            InitializeDesignerUi()
            PoblarSelectorLayouts(initialLayoutName)
        End Sub

        Private Sub InitializeDesignerUi()
            Me.Text = "Disenador de Layouts de Vistas (3x3) — AutoDRAW Educativo"
            Me.Size = New Size(1120, 740)
            Me.MinimumSize = New Size(1020, 680)
            Me.StartPosition = FormStartPosition.CenterParent
            Me.Font = New Font("Segoe UI", 8.5F)
            Me.BackColor = Color.FromArgb(241, 245, 249)

            ' --- Barra superior de presets ---
            Dim pnlTop As New Panel With {.Dock = DockStyle.Top, .Height = 48, .BackColor = Color.White, .Padding = New Padding(10, 9, 10, 9)}
            Dim lblSel As New Label With {.Text = "Layout:", .Location = New Point(12, 14), .AutoSize = True}
            cboSelectLayout = New ComboBox With {.Location = New Point(64, 11), .Size = New Size(245, 24), .DropDownStyle = ComboBoxStyle.DropDownList}
            btnNewLayout = New Button With {.Text = "Nuevo", .Location = New Point(316, 10), .Size = New Size(64, 26)}
            btnSaveLayout = New Button With {.Text = "Guardar", .Location = New Point(386, 10), .Size = New Size(72, 26), .BackColor = Color.FromArgb(2, 132, 199), .ForeColor = Color.White, .FlatStyle = FlatStyle.Flat}
            btnSetForPart = New Button With {.Text = "Usar para Part", .Location = New Point(470, 10), .Size = New Size(102, 26)}
            btnSetForSheetMetal = New Button With {.Text = "Usar para Chapa", .Location = New Point(578, 10), .Size = New Size(112, 26)}
            btnSetForAssy = New Button With {.Text = "Usar para Assy", .Location = New Point(696, 10), .Size = New Size(106, 26)}

            chkAutoScale = New CheckBox With {.Text = "Auto Scale", .Location = New Point(816, 14), .AutoSize = True}
            chkUseScaleList = New CheckBox With {.Text = "Use Scale List", .Location = New Point(906, 14), .AutoSize = True}

            AddHandler cboSelectLayout.SelectedIndexChanged, AddressOf OnLayoutSelectionChanged
            AddHandler btnNewLayout.Click, AddressOf OnNewLayoutClick
            AddHandler btnSaveLayout.Click, AddressOf OnSaveLayoutClick
            AddHandler btnSetForPart.Click, Sub() DefinirPorDefecto("Part")
            AddHandler btnSetForSheetMetal.Click, Sub() DefinirPorDefecto("SheetMetal")
            AddHandler btnSetForAssy.Click, Sub() DefinirPorDefecto("Assy")
            AddHandler chkAutoScale.CheckedChanged, Sub()
                                                        If Not _isLoadingUi AndAlso _currentPreset IsNot Nothing Then
                                                            _currentPreset.AutoScale = chkAutoScale.Checked
                                                        End If
                                                    End Sub
            AddHandler chkUseScaleList.CheckedChanged, Sub()
                                                           If Not _isLoadingUi AndAlso _currentPreset IsNot Nothing Then
                                                               _currentPreset.UseScaleList = chkUseScaleList.Checked
                                                           End If
                                                       End Sub

            pnlTop.Controls.AddRange(New Control() {
                lblSel, cboSelectLayout, btnNewLayout, btnSaveLayout,
                btnSetForPart, btnSetForSheetMetal, btnSetForAssy, chkAutoScale, chkUseScaleList
            })

            ' --- Barra inferior OK / Cancelar ---
            Dim pnlBottom As New Panel With {.Dock = DockStyle.Bottom, .Height = 46, .BackColor = Color.White}
            btnOk = New Button With {.Text = "Aplicar y Cerrar", .DialogResult = DialogResult.OK, .Size = New Size(132, 30), .Location = New Point(826, 8), .BackColor = Color.FromArgb(5, 150, 105), .ForeColor = Color.White, .FlatStyle = FlatStyle.Flat, .Anchor = AnchorStyles.Top Or AnchorStyles.Right}
            btnCancel = New Button With {.Text = "Cancelar", .DialogResult = DialogResult.Cancel, .Size = New Size(100, 30), .Location = New Point(968, 8), .Anchor = AnchorStyles.Top Or AnchorStyles.Right}
            pnlBottom.Controls.AddRange(New Control() {btnOk, btnCancel})

            ' --- Panel derecho: Esquema visual de Offsets + cajas Part y Assy ---
            Dim pnlRight As New Panel With {.Dock = DockStyle.Right, .Width = 340, .Padding = New Padding(8), .BackColor = Color.FromArgb(248, 250, 252)}

            pnlDiagram = New Panel With {
                .Location = New Point(10, 10),
                .Size = New Size(320, 225),
                .BackColor = Color.White,
                .BorderStyle = BorderStyle.FixedSingle
            }
            AddHandler pnlDiagram.Paint, AddressOf PaintOffsetsDiagram

            Dim grpPart As New GroupBox With {.Text = "Part Drawing Offsets (mm)", .Location = New Point(10, 244), .Size = New Size(320, 148)}
            numPartX1 = CrearNumericOffset(grpPart, "X1:", 14, 24)
            numPartX2 = CrearNumericOffset(grpPart, "X2:", 116, 24)
            numPartX3 = CrearNumericOffset(grpPart, "X3:", 218, 24)
            numPartY1 = CrearNumericOffset(grpPart, "Y1:", 14, 68)
            numPartY2 = CrearNumericOffset(grpPart, "Y2:", 116, 68)
            numPartY3 = CrearNumericOffset(grpPart, "Y3:", 218, 68)
            Dim lblPartHint As New Label With {.Text = "X1/X2=Margenes lat., X3=Sep. cols., Y1=Sobre rotulo", .Location = New Point(12, 118), .AutoSize = True, .ForeColor = Color.FromArgb(100, 116, 139), .Font = New Font("Segoe UI", 7.5F)}
            grpPart.Controls.Add(lblPartHint)

            Dim grpAssy As New GroupBox With {.Text = "Assy Drawing Offsets (mm)", .Location = New Point(10, 400), .Size = New Size(320, 148)}
            numAssyX1 = CrearNumericOffset(grpAssy, "X1:", 14, 24)
            numAssyX2 = CrearNumericOffset(grpAssy, "X2:", 116, 24)
            numAssyX3 = CrearNumericOffset(grpAssy, "X3:", 218, 24)
            numAssyY1 = CrearNumericOffset(grpAssy, "Y1:", 14, 68)
            numAssyY2 = CrearNumericOffset(grpAssy, "Y2:", 116, 68)
            numAssyY3 = CrearNumericOffset(grpAssy, "Y3:", 218, 68)
            Dim lblAssyHint As New Label With {.Text = "Aplicado a ensambles .iam para despejar cotas y listas", .Location = New Point(12, 118), .AutoSize = True, .ForeColor = Color.FromArgb(100, 116, 139), .Font = New Font("Segoe UI", 7.5F)}
            grpAssy.Controls.Add(lblAssyHint)

            pnlRight.Controls.AddRange(New Control() {pnlDiagram, grpPart, grpAssy})

            ' --- Cuadricula 3x3 de Vistas (View 1 abajo-izq -> View 9 arriba-der) ---
            Dim tblGrid As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 3,
                .RowCount = 3,
                .Padding = New Padding(10),
                .BackColor = Color.FromArgb(241, 245, 249)
            }
            For c As Integer = 0 To 2
                tblGrid.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 33.33F))
                tblGrid.RowStyles.Add(New RowStyle(SizeType.Percent, 33.33F))
            Next

            ' Fila visual 0=arriba (Vistas 7,8,9), Fila visual 1=medio (Vistas 4,5,6), Fila visual 2=abajo (Vistas 1,2,3)
            Dim slotMatrix As Integer(,) = {{7, 8, 9}, {4, 5, 6}, {1, 2, 3}}
            For visRow As Integer = 0 To 2
                For col As Integer = 0 To 2
                    Dim slotNum As Integer = slotMatrix(visRow, col)
                    Dim card As GroupBox = CrearTarjetaSlot(slotNum)
                    tblGrid.Controls.Add(card, col, visRow)
                Next
            Next

            Me.Controls.Add(tblGrid)
            Me.Controls.Add(pnlRight)
            Me.Controls.Add(pnlBottom)
            Me.Controls.Add(pnlTop)
        End Sub

        Private Function CrearTarjetaSlot(slotNum As Integer) As GroupBox
            Dim idx As Integer = slotNum - 1
            Dim grp As New GroupBox With {
                .Text = $"View {slotNum}",
                .Dock = DockStyle.Fill,
                .Margin = New Padding(5),
                .BackColor = Color.White,
                .Font = New Font("Segoe UI", 8.5F, FontStyle.Bold)
            }

            Dim lblT As New Label With {.Text = "View Type", .Location = New Point(10, 22), .Size = New Size(90, 18), .Font = New Font("Segoe UI", 8.0F)}
            Dim cboT As New ComboBox With {.Location = New Point(104, 19), .Size = New Size(132, 22), .DropDownStyle = ComboBoxStyle.DropDownList, .Font = New Font("Segoe UI", 8.0F)}
            cboT.Items.AddRange(New Object() {"No View", "Base View", "Projected View", "Flat Pattern View"})

            Dim lblO As New Label With {.Text = "Orientation", .Location = New Point(10, 50), .Size = New Size(90, 18), .Font = New Font("Segoe UI", 8.0F)}
            Dim cboO As New ComboBox With {.Location = New Point(104, 47), .Size = New Size(132, 22), .DropDownStyle = ComboBoxStyle.DropDownList, .Font = New Font("Segoe UI", 8.0F)}
            cboO.Items.AddRange(New Object() {"Front", "Top", "Bottom", "Left", "Right", "Back", "Iso Top Right", "Iso Top Left", "Flat Pattern"})

            Dim lblL As New Label With {.Text = "Linked View", .Location = New Point(10, 78), .Size = New Size(90, 18), .Font = New Font("Segoe UI", 8.0F)}
            Dim cboL As New ComboBox With {.Location = New Point(104, 75), .Size = New Size(132, 22), .DropDownStyle = ComboBoxStyle.DropDownList, .Font = New Font("Segoe UI", 8.0F)}
            cboL.Items.Add("None")
            For k As Integer = 1 To 9
                If k <> slotNum Then cboL.Items.Add($"View {k}")
            Next

            Dim lblS As New Label With {.Text = "View Style", .Location = New Point(10, 106), .Size = New Size(90, 18), .Font = New Font("Segoe UI", 8.0F)}
            Dim cboS As New ComboBox With {.Location = New Point(104, 103), .Size = New Size(132, 22), .DropDownStyle = ComboBoxStyle.DropDownList, .Font = New Font("Segoe UI", 8.0F)}
            cboS.Items.AddRange(New Object() {"Hidden Line Removed", "Hidden Line", "Shaded", "From Base"})

            _cboType(idx) = cboT
            _cboOrient(idx) = cboO
            _cboLink(idx) = cboL
            _cboStyle(idx) = cboS

            AddHandler cboT.SelectedIndexChanged, Sub() GuardarSlotDesdeUi(slotNum)
            AddHandler cboO.SelectedIndexChanged, Sub() GuardarSlotDesdeUi(slotNum)
            AddHandler cboL.SelectedIndexChanged, Sub() GuardarSlotDesdeUi(slotNum)
            AddHandler cboS.SelectedIndexChanged, Sub() GuardarSlotDesdeUi(slotNum)

            grp.Controls.AddRange(New Control() {lblT, cboT, lblO, cboO, lblL, cboL, lblS, cboS})
            Return grp
        End Function

        Private Function CrearNumericOffset(parent As Control, caption As String, x As Integer, y As Integer) As NumericUpDown
            Dim lbl As New Label With {.Text = caption, .Location = New Point(x, y), .AutoSize = True}
            Dim num As New NumericUpDown With {.Location = New Point(x, y + 18), .Size = New Size(84, 22), .Minimum = 0, .Maximum = 200, .DecimalPlaces = 0}
            AddHandler num.ValueChanged, AddressOf OnOffsetsChanged
            parent.Controls.Add(lbl)
            parent.Controls.Add(num)
            Return num
        End Function

        Private Sub PoblarSelectorLayouts(initialName As String)
            _isLoadingUi = True
            cboSelectLayout.Items.Clear()
            For Each p As ViewLayoutPreset In _catalog.Presets
                cboSelectLayout.Items.Add(p.Name)
            Next
            Dim targetIdx As Integer = 0
            If Not String.IsNullOrWhiteSpace(initialName) Then
                For i As Integer = 0 To _catalog.Presets.Count - 1
                    If String.Equals(_catalog.Presets(i).Name, initialName, StringComparison.OrdinalIgnoreCase) Then
                        targetIdx = i
                        Exit For
                    End If
                Next
            End If
            _isLoadingUi = False
            If cboSelectLayout.Items.Count > 0 Then
                cboSelectLayout.SelectedIndex = targetIdx
                CargarPresetEnUi(_catalog.Presets(targetIdx))
            End If
        End Sub

        Private Sub OnLayoutSelectionChanged(sender As Object, e As EventArgs)
            If _isLoadingUi OrElse cboSelectLayout.SelectedIndex < 0 Then Return
            CargarPresetEnUi(_catalog.Presets(cboSelectLayout.SelectedIndex))
        End Sub

        Private Sub CargarPresetEnUi(preset As ViewLayoutPreset)
            _isLoadingUi = True
            _currentPreset = preset
            If _currentPreset.Slots Is Nothing OrElse _currentPreset.Slots.Count < 9 Then
                _currentPreset.Slots = ProfileStorageHelper.CreateEmptySlots()
            End If

            chkAutoScale.Checked = preset.AutoScale
            chkUseScaleList.Checked = preset.UseScaleList

            For i As Integer = 0 To 8
                Dim s As LayoutSlotConfig = _currentPreset.Slots(i)
                _cboType(i).SelectedIndex = CInt(s.ViewType)
                _cboOrient(i).SelectedIndex = CInt(s.Orientation)
                _cboStyle(i).SelectedIndex = CInt(s.ViewStyle)
                If s.LinkedSlotIndex <= 0 OrElse s.LinkedSlotIndex = (i + 1) Then
                    _cboLink(i).SelectedIndex = 0
                Else
                    Dim targetText As String = $"View {s.LinkedSlotIndex}"
                    Dim foundIdx As Integer = _cboLink(i).Items.IndexOf(targetText)
                    _cboLink(i).SelectedIndex = If(foundIdx >= 0, foundIdx, 0)
                End If
                ActualizarEstadoHabilitadoSlot(i)
            Next

            numPartX1.Value = CDec(Math.Max(0, Math.Min(200, preset.PartOffsets.X1Mm)))
            numPartX2.Value = CDec(Math.Max(0, Math.Min(200, preset.PartOffsets.X2Mm)))
            numPartX3.Value = CDec(Math.Max(0, Math.Min(200, preset.PartOffsets.X3Mm)))
            numPartY1.Value = CDec(Math.Max(0, Math.Min(200, preset.PartOffsets.Y1Mm)))
            numPartY2.Value = CDec(Math.Max(0, Math.Min(200, preset.PartOffsets.Y2Mm)))
            numPartY3.Value = CDec(Math.Max(0, Math.Min(200, preset.PartOffsets.Y3Mm)))

            numAssyX1.Value = CDec(Math.Max(0, Math.Min(200, preset.AssyOffsets.X1Mm)))
            numAssyX2.Value = CDec(Math.Max(0, Math.Min(200, preset.AssyOffsets.X2Mm)))
            numAssyX3.Value = CDec(Math.Max(0, Math.Min(200, preset.AssyOffsets.X3Mm)))
            numAssyY1.Value = CDec(Math.Max(0, Math.Min(200, preset.AssyOffsets.Y1Mm)))
            numAssyY2.Value = CDec(Math.Max(0, Math.Min(200, preset.AssyOffsets.Y2Mm)))
            numAssyY3.Value = CDec(Math.Max(0, Math.Min(200, preset.AssyOffsets.Y3Mm)))

            _isLoadingUi = False
            pnlDiagram.Invalidate()
        End Sub

        Private Sub ActualizarEstadoHabilitadoSlot(idx As Integer)
            Dim vt As ViewSlotType = CType(_cboType(idx).SelectedIndex, ViewSlotType)
            Dim active As Boolean = (vt <> ViewSlotType.NoView)
            _cboOrient(idx).Enabled = active
            _cboStyle(idx).Enabled = active
            _cboLink(idx).Enabled = (vt = ViewSlotType.ProjectedView)
        End Sub

        Private Sub GuardarSlotDesdeUi(slotNum As Integer)
            If _isLoadingUi OrElse _currentPreset Is Nothing Then Return
            Dim idx As Integer = slotNum - 1
            Dim s As LayoutSlotConfig = _currentPreset.Slots(idx)
            s.ViewType = CType(Math.Max(0, _cboType(idx).SelectedIndex), ViewSlotType)
            s.Orientation = CType(Math.Max(0, _cboOrient(idx).SelectedIndex), ViewSlotOrientation)
            s.ViewStyle = CType(Math.Max(0, _cboStyle(idx).SelectedIndex), ViewSlotStyle)

            Dim linkText As String = If(_cboLink(idx).SelectedItem IsNot Nothing, _cboLink(idx).SelectedItem.ToString(), "None")
            If linkText.StartsWith("View ") Then
                Dim parsed As Integer = 0
                Integer.TryParse(linkText.Substring(5), parsed)
                s.LinkedSlotIndex = parsed
            Else
                s.LinkedSlotIndex = 0
            End If

            ActualizarEstadoHabilitadoSlot(idx)
            pnlDiagram.Invalidate()
        End Sub

        Private Sub OnOffsetsChanged(sender As Object, e As EventArgs)
            If _isLoadingUi OrElse _currentPreset Is Nothing Then Return
            _currentPreset.PartOffsets.X1Mm = CDbl(numPartX1.Value)
            _currentPreset.PartOffsets.X2Mm = CDbl(numPartX2.Value)
            _currentPreset.PartOffsets.X3Mm = CDbl(numPartX3.Value)
            _currentPreset.PartOffsets.Y1Mm = CDbl(numPartY1.Value)
            _currentPreset.PartOffsets.Y2Mm = CDbl(numPartY2.Value)
            _currentPreset.PartOffsets.Y3Mm = CDbl(numPartY3.Value)

            _currentPreset.AssyOffsets.X1Mm = CDbl(numAssyX1.Value)
            _currentPreset.AssyOffsets.X2Mm = CDbl(numAssyX2.Value)
            _currentPreset.AssyOffsets.X3Mm = CDbl(numAssyX3.Value)
            _currentPreset.AssyOffsets.Y1Mm = CDbl(numAssyY1.Value)
            _currentPreset.AssyOffsets.Y2Mm = CDbl(numAssyY2.Value)
            _currentPreset.AssyOffsets.Y3Mm = CDbl(numAssyY3.Value)
            pnlDiagram.Invalidate()
        End Sub

        Private Sub OnNewLayoutClick(sender As Object, e As EventArgs)
            Dim newName As String = $"Custom Layout {_catalog.Presets.Count + 1}"
            Dim clone As New ViewLayoutPreset With {
                .Id = "layout-" & Guid.NewGuid().ToString("N").Substring(0, 6),
                .Name = newName,
                .Slots = ProfileStorageHelper.CreateEmptySlots(),
                .AutoScale = True,
                .UseScaleList = True
            }
            clone.Slots(0) = New LayoutSlotConfig With {.SlotIndex = 1, .ViewType = ViewSlotType.BaseView, .Orientation = ViewSlotOrientation.Front}
            _catalog.Presets.Add(clone)
            PoblarSelectorLayouts(newName)
        End Sub

        Private Sub OnSaveLayoutClick(sender As Object, e As EventArgs)
            ProfileStorageHelper.SaveLayoutCatalog(_catalog)
            MessageBox.Show($"Layout '{SelectedLayoutName}' guardado en JSON.", "AutoDRAW", MessageBoxButtons.OK, MessageBoxIcon.Information)
        End Sub

        Private Sub DefinirPorDefecto(targetKind As String)
            If _currentPreset Is Nothing Then Return
            Select Case targetKind
                Case "Part" : _catalog.DefaultPartLayoutName = _currentPreset.Name
                Case "SheetMetal" : _catalog.DefaultSheetMetalLayoutName = _currentPreset.Name
                Case "Assy" : _catalog.DefaultAssyLayoutName = _currentPreset.Name
            End Select
            ProfileStorageHelper.SaveLayoutCatalog(_catalog)
            MessageBox.Show($"Asignado '{_currentPreset.Name}' como layout predeterminado para {targetKind}.", "AutoDRAW", MessageBoxButtons.OK, MessageBoxIcon.Information)
        End Sub

        Private Sub PaintOffsetsDiagram(sender As Object, e As PaintEventArgs)
            Dim g As Graphics = e.Graphics
            g.SmoothingMode = Drawing2D.SmoothingMode.AntiAlias
            g.Clear(Color.White)

            Dim outerRect As New Rectangle(14, 14, pnlDiagram.Width - 28, pnlDiagram.Height - 28)
            g.DrawRectangle(Pens.Black, outerRect)

            ' Area util simulada dentro del diagrama (X1, X2, Y1, Y2)
            Dim areaRect As New Rectangle(outerRect.Left + 34, outerRect.Top + 26, outerRect.Width - 62, outerRect.Height - 74)
            Using dashPen As New Pen(Color.FromArgb(2, 132, 199), 1.4F) With {.DashStyle = Drawing2D.DashStyle.Dash}
                g.DrawRectangle(dashPen, areaRect)
            End Using

            ' Rotulo inferior derecho
            g.FillRectangle(Brushes.Gainsboro, outerRect.Right - 96, outerRect.Bottom - 26, 94, 24)
            g.DrawRectangle(Pens.DimGray, outerRect.Right - 96, outerRect.Bottom - 26, 94, 24)

            ' Mini cuadricula 3x3 dentro de Drawing View Area
            Dim cellW As Integer = (areaRect.Width - 16) \ 3
            Dim cellH As Integer = (areaRect.Height - 16) \ 3
            Dim slotNums As Integer(,) = {{7, 8, 9}, {4, 5, 6}, {1, 2, 3}}

            Using f As New Font("Segoe UI", 7.0F, FontStyle.Bold)
                For r As Integer = 0 To 2
                    For c As Integer = 0 To 2
                        Dim cx As Integer = areaRect.Left + 4 + c * (cellW + 4)
                        Dim cy As Integer = areaRect.Top + 4 + r * (cellH + 4)
                        Dim sNum As Integer = slotNums(r, c)
                        Dim isActive As Boolean = (_currentPreset IsNot Nothing AndAlso _currentPreset.Slots(sNum - 1).ViewType <> ViewSlotType.NoView)
                        Dim fillBrush As Brush = If(isActive, Brushes.LightSkyBlue, Brushes.WhiteSmoke)
                        g.FillRectangle(fillBrush, cx, cy, cellW, cellH)
                        g.DrawRectangle(Pens.SlateGray, cx, cy, cellW, cellH)
                        g.DrawString($"V{sNum}", f, Brushes.Black, cx + 6, cy + 5)
                    Next
                Next

                ' Etiquetas X1, X2, X3, Y1, Y2, Y3
                g.DrawString("X1", f, Brushes.DarkBlue, outerRect.Left + 6, areaRect.Top + areaRect.Height \ 2 - 6)
                g.DrawString("X2", f, Brushes.DarkBlue, areaRect.Right + 4, areaRect.Top + areaRect.Height \ 2 - 6)
                g.DrawString("Y2", f, Brushes.DarkBlue, areaRect.Left + areaRect.Width \ 2 - 8, outerRect.Top + 6)
                g.DrawString("Y1", f, Brushes.DarkBlue, areaRect.Left + 18, areaRect.Bottom - 22)
                g.DrawString("Drawing View Area", f, Brushes.DimGray, areaRect.Left + 4, areaRect.Top - 13)
            End Using
        End Sub

    End Class

End Namespace

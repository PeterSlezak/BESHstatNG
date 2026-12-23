Imports BESHStatNG.Excel.Common
Imports BESHStatNG.Core.AppInfrastructure, BESHStatNG.AppInfrastructure

Public Class Ui12GlobalSettings

    Public Sub New(tagn As Integer)

        ' This call is required by the designer.
        InitializeComponent()
        Me.Tag = tagn
        Me.Text &= " — " & AppGlobals.PreferenceState.Persistence.ToString() & " / " & AppGlobals.PreferenceState.Status.ToString()
        ' Load current session settings into the form.
        Dim settings = AppGlobals.GetCurrentSettings()
        Me.ckLogging.Checked = settings.Diagnostics.TraceExecutionLoggingEnabled
        Me.spinBtnAlpha.Value = AppGlobals.GetDefaultAlphaDecimal(Me.spinBtnAlpha.Minimum, Me.spinBtnAlpha.Maximum)
        Me.tbDefaultRandomSeed.Text = AppGlobals.GetDefaultRandomSeedText()
        Me.spinBtnPvalueDP.Value = AppGlobals.GetPValueDecimalPlacesDecimal(Me.spinBtnPvalueDP.Minimum, Me.spinBtnPvalueDP.Maximum)

        Me.cbPvalueSmallValueDisplay.DropDownStyle = Windows.Forms.ComboBoxStyle.DropDownList
        If Me.cbPvalueSmallValueDisplay.Items.Count = 0 Then
            Me.cbPvalueSmallValueDisplay.Items.AddRange(New Object() {"< threshold", "Scientific notation", "Fixed decimal"})
        End If
        Me.cbPvalueSmallValueDisplay.SelectedIndex = CInt(AppGlobals.PValueSmallValueDisplay)
        Me.ckPvalueUpperBound.Checked = AppGlobals.PValueUseUpperBound
        Me.InputLimit.Text = If(settings.WorksheetInputCells?.ToString(Globalization.CultureInfo.InvariantCulture), "Unlimited")
        Me.OutputLimit.Text = If(settings.WorksheetOutputCells?.ToString(Globalization.CultureInfo.InvariantCulture), "Unlimited")

        Me.WireHelp(Me.btnHelp)
    End Sub

    Private Sub btnOK_Click(sender As Object, e As System.EventArgs) Handles btnOK.Click
        Dim settings = LegacyPreferenceStore.ToLegacy(LegacyPreferenceStore.FromLegacy(AppGlobals.GetCurrentSettings()).Snapshot)

        settings.Diagnostics.TraceExecutionLoggingEnabled = Me.ckLogging.Checked
        settings.DefaultAlpha = CDbl(Me.spinBtnAlpha.Value)
        settings.PValuePresentation.DecimalPlaces = Decimal.ToInt32(Me.spinBtnPvalueDP.Value)

        If Me.cbPvalueSmallValueDisplay.SelectedIndex < 0 Then
            settings.PValuePresentation.SmallValueDisplay = PValueSmallValueDisplay.LessThanThreshold
        Else
            settings.PValuePresentation.SmallValueDisplay = CType(Me.cbPvalueSmallValueDisplay.SelectedIndex, PValueSmallValueDisplay)
        End If

        settings.PValuePresentation.UseUpperBound = Me.ckPvalueUpperBound.Checked

        If Not ReadLimit(InputLimit, "Unlimited", settings.WorksheetInputCells) OrElse
           Not ReadLimit(OutputLimit, "Unlimited", settings.WorksheetOutputCells) Then Return

        Dim seedText = Me.tbDefaultRandomSeed.Text.Trim()
        If seedText = String.Empty Then
            settings.DefaultRandomSeed = Integer.MinValue
        Else
            Dim parsedSeed As Integer
            If Not Integer.TryParse(seedText, Globalization.NumberStyles.Integer, Globalization.CultureInfo.InvariantCulture, parsedSeed) Then
                Throw New ArgumentException("Default random seed must be a valid 32-bit integer or left blank.")
            End If
            settings.DefaultRandomSeed = parsedSeed
        End If

        Try
            If AppGlobals.gSettingsStore Is Nothing Then
                AppGlobals.gSettingsStore = New Global.BESHStatNG.Core.AppInfrastructure.BeshStatNgSettingsStore(AppGlobals.gXllPath)
            End If

            Dim saved = AppGlobals.SavePreferences(settings)
            If saved.Status <> Global.BESHStatNG.Excel.Common.PreferenceStatus.Saved Then
                Throw New InvalidOperationException("Preferences were not saved (" & saved.Status.ToString() & "). Existing session settings remain active.")
            End If
            CoreServices.Logger.Info("Global settings saved.")
            Me.Close()
        Catch ex As Exception
            CoreServices.Errors.LogAndThrow(ex, False, True, "Failed to save global settings")
        End Try
    End Sub

    Private Shared Function ReadLimit(control As Windows.Forms.TextBox, defaultText As String, ByRef count As Long?) As Boolean
        If String.Equals(control.Text.Trim(), defaultText, StringComparison.OrdinalIgnoreCase) Then
            count = Nothing
            Return True
        End If
        Dim parsed As Long
        If PreferenceSnapshot.TryParseCellLimit(control.Text, parsed) Then
            count = parsed
            Return True
        End If
        Windows.Forms.MessageBox.Show("Enter " & defaultText & " or a whole number between 1 and 17179869184.",
                                       control.AccessibleName, Windows.Forms.MessageBoxButtons.OK, Windows.Forms.MessageBoxIcon.Warning)
        control.Focus()
        Return False
    End Function

    Private Sub RestoreCellLimits(sender As Object, e As Global.System.EventArgs) Handles ResetLimits.Click
        InputLimit.Text = "Unlimited"
        OutputLimit.Text = "Unlimited"
    End Sub

End Class

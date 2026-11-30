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

End Class

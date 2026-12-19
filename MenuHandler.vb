Imports ExcelDna.Integration
Imports ExcelDna.Integration.CustomUI
Imports ExcelDna.Logging
Imports Microsoft.Office.Interop
Imports Microsoft.Vbe.Interop
Imports System.Configuration
Imports System.Runtime.InteropServices

''' <summary>Events from Ribbon</summary>
<ComVisible(True)>
Public Class MenuHandler
    Inherits ExcelRibbon

    ''' <summary>used to set important global variables</summary>
    Public Sub ribbonLoaded(myribbon As IRibbonUI)
        ScriptAddin.theRibbon = myribbon
        ScriptAddin.debugScript = CBool(ScriptAddin.fetchSetting("debugScript", "False"))
        ScriptAddin.selectedScriptExecutable = CInt(ScriptAddin.fetchSetting("selectedScriptExecutable", "0"))
        ScriptAddin.WarningIssued = False
    End Sub

    ''' <summary>creates the Ribbon</summary>
    ''' <returns></returns>
    Public Overrides Function GetCustomUI(RibbonID As String) As String
        Dim customUIXml As String = "<customUI xmlns='http://schemas.microsoft.com/office/2006/01/customui' onLoad='ribbonLoaded'>" +
        "<ribbon><tabs><tab id='ScriptaddinTab' label='Script Addin'>" +
            "<group id='ScriptaddinGroup' label='General settings'>" +
              "<dropDown id='scriptDropDown' label='ScriptDefinition:' sizeString='12345678901234567890' getItemCount='GetItemCount' getItemID='GetItemID' getItemLabel='GetItemLabel' getSelectedItemIndex='GetSelectedScript' onAction='selectItem'/>" +
              "<dropDown id='execDropDown' label='ScriptExecutable:' sizeString='12345678901234567890' getItemCount='GetItemCountExec' getItemID='GetItemIDExec' getItemLabel='GetItemLabelExec' getSelectedItemIndex='GetSelectedExec' onAction='selectItemExec'/>" +
              "<buttonGroup id='butGrp'>" +
                "<menu id='configMenu' label='Settings'>" +
                  "<button id='insExample' label='insert Example' tag='5' screentip='insert an Example Script Range' imageMso='SignatureLineInsert' onAction='insertExample'/>" +
                  "<button id='user' label='User settings' onAction='showAddinConfig' imageMso='ControlProperties' screentip='Show/edit user settings for Script Addin' />" +
                  "<button id='central' label='Central settings' onAction='showAddinConfig' imageMso='TablePropertiesDialog' screentip='Show/edit central settings for Script Addin' />" +
                  "<button id='addin' label='ScriptAddin settings' onAction='showAddinConfig' imageMso='ServerProperties' screentip='Show/edit standard Addin settings for Script Addin' />" +
                "</menu>" +
                "<toggleButton id='debug' getLabel='getDebugLabel' onAction='toggleButton' getImage='getImage' getPressed='getPressed' tag='3' getScreentip='getScreenTipText' supertip='toggles script output window visibility, with this the script output can be displayed for debugging' />" +
                "<button id='showLog' label='Log' tag='4' screentip='shows Scriptaddins Diagnostic Display' getImage='getLogsImage' onAction='clickShowLog'/>" +
              "</buttonGroup>" +
            "<dialogBoxLauncher><button id='dialog' label='About Scriptaddin' onAction='showAboutbox' tag='5' screentip='Show Aboutbox (and be able to refresh ScriptDefinitions from there)'/></dialogBoxLauncher></group>" +
            "<group id='ScriptsGroup' label='Run Scripts defined in Names of Workbook or Sheets'>"
        Dim presetSheetButtonsCount As Integer = Int16.Parse(ScriptAddin.fetchSetting("presetSheetButtonsCount", "15"))
        Dim thesize As String = IIf(presetSheetButtonsCount > 15, "normal", "large")
        For i As Integer = 0 To presetSheetButtonsCount
            customUIXml = customUIXml + "<dynamicMenu id='ID" + i.ToString() + "' " +
                                            "size='" + thesize + "' getLabel='getSheetLabel' imageMso='SignatureLineInsert' " +
                                            "screentip='Select script to run' " +
                                            "getContent='getDynMenContent' getVisible='getDynMenVisible'/>"
        Next
        customUIXml += "<dialogBoxLauncher><button id='namedialog' label='Open Name Manager' onAction='showNameMgr' tag='6' screentip='Show Name Manager to quickly redefine Script Definition Ranges'/></dialogBoxLauncher>"
        customUIXml += "</group></tab></tabs></ribbon></customUI>"
        Return customUIXml
    End Function


    ''' <summary>used to turn off button design mode after ribbon actions (turned on when adding control buttons with shift+click script)</summary>
    Sub turnOffDesignMode()
        Dim cbrs As Object = ExcelDnaUtil.Application.CommandBars
        If cbrs IsNot Nothing AndAlso cbrs.GetEnabledMso("DesignMode") AndAlso cbrs.GetPressedMso("DesignMode") Then
            cbrs.ExecuteMso("DesignMode")
        End If
    End Sub

#Disable Warning IDE0060 ' Hide not used Parameter warning as this is very often the case with the below callbacks from the ribbon

    ''' <summary>show xll standard config (AppSetting), central config (referenced by App Settings file attr) or user config (referenced by CustomSettings configSource attr)</summary>
    ''' <param name="control"></param>
    Public Sub showAddinConfig(control As IRibbonControl)
        ' if settings (addin, user, central) should not be displayed according to setting then exit...
        If InStr(ScriptAddin.fetchSetting("disableSettingsDisplay", ""), control.Id) > 0 Then
            ScriptAddin.UserMsg("Display of " + control.Id + " settings disabled !", True, True)
            Exit Sub
        End If

        Dim theSettingsDlg As New EditSettings With {
            .Tag = control.Id
        }
        theSettingsDlg.ShowDialog()
        If control.Id = "addin" Or control.Id = "central" Then
            ConfigurationManager.RefreshSection("appSettings")
        Else
            ConfigurationManager.RefreshSection("UserSettings")
        End If
        ' reflect changes in settings
        initScriptExecutables()
        ' also display in ribbon
        theRibbon.Invalidate()
        turnOffDesignMode()
    End Sub

    ''' <summary>after clicking on the script drop down button, the defined script definition is started</summary>
    Public Sub startScript(control As IRibbonControl)
        Dim errStr As String
        ' remove _ in front of control.Id to get to the real button name. need to add _ to also allow script names starting with numbers.
        Dim buttonName As String = Strings.Right(control.Id, Strings.Len(control.Id) - 1)
        ' set ScriptDefinition to callers range... invocating sheet is put into Tag
        ScriptAddin.ScriptDefinitionRange = ScriptAddin.ScriptDefsheetColl(control.Tag).Item(buttonName)
        If My.Computer.Keyboard.ShiftKeyDown Then
            createCButton(control.Tag, buttonName)
            Exit Sub
        End If
        ScriptAddin.SkipScriptAndPreparation = My.Computer.Keyboard.CtrlKeyDown
        errStr = ScriptAddin.startScriptprocess()
        If errStr <> "" Then ScriptAddin.UserMsg(errStr, True, True)
        turnOffDesignMode()
    End Sub

    ''' <summary>create a command-button for the currently activated script</summary>
    ''' <param name="sheetName"></param>
    ''' <param name="buttonName"></param>
    Private Sub createCButton(sheetName As String, buttonName As String)
        ' turn on design mode to be able to modify the created button
        Dim cbrs As Object = ExcelDnaUtil.Application.CommandBars
        If cbrs IsNot Nothing AndAlso cbrs.GetEnabledMso("DesignMode") Then
            If Not cbrs.GetPressedMso("DesignMode") Then cbrs.ExecuteMso("DesignMode")
        Else
            UserMsg("Couldn't toggle design mode, because Design mode command-bar button is not available (no button?)", True, True)
        End If

        Dim cbshp As Excel.OLEObject = Nothing
        Dim cb As Forms.CommandButton
        Try
            cbshp = ExcelDnaUtil.Application.ActiveSheet.OLEObjects.Add(ClassType:="Forms.CommandButton.1", Link:=False, DisplayAsIcon:=False, Left:=600, Top:=70, Width:=120, Height:=24)
            cb = cbshp.Object
        Catch ex As Exception
            UserMsg("Can't create command button: " + ex.Message, "CommandButton create Error")
            Try : cbshp.Delete() : Catch ex2 As Exception : End Try
            Exit Sub
        End Try
        Dim cbName As String = ""
        Try
            cbName = ScriptAddin.ScriptDefinitionRange.Name.Name
        Catch ex As Exception
        End Try
        If InStr(cbName, "!") > 0 And InStr(cbName, ExcelDnaUtil.Application.ActiveSheet.Name + "!") = 0 Then
            cbshp.Delete()
            UserMsg("Name of script definition range is not workbook-wide or is not on current sheet. Only workbook-wide names or names on the currently selected sheet are allowed for assigning a control button here.", True, True)
            Exit Sub
        ElseIf InStr(cbName, ExcelDnaUtil.Application.ActiveSheet.Name + "!") > 0 Then
            cbName = cbName.Replace(ExcelDnaUtil.Application.ActiveSheet.Name + "!", "")
        End If
        Try
            cb.Name = cbName
            cb.Caption = "Start " + buttonName + " on " + sheetName
        Catch ex As Exception
            cbshp.Delete()
            ' known failure when setting the cb name if there already exists a button with that name
            If ex.Message.Contains("0x8002802C") Then
                UserMsg("Can't name the new command button '" + cbName + "' as there already exists a button with that name: " + ex.Message, True, True)
            Else
                UserMsg("Can't name command button '" + cbName + "': " + ex.Message, True, True)
            End If
            Exit Sub
        End Try
        If Len(cbName) > excelNamesLengthLimit Then
            cbshp.Delete()
            UserMsg("Command button code-names cannot be longer than " + CStr(excelNamesLengthLimit) + " characters: '" + cbName + "', you need to rename the script definition range and create the command button again.", True, True)
            Exit Sub
        End If
        ' failed to assign a handler? remove command-button.
        Try
            AddInEvents.colCommandButtons.Add(New CommandbuttonClickHandler With {.cb = cb})
        Catch ex As Exception
            cbshp.Delete()
            UserMsg("Error assigning Script action commandbutton '" + cbName + "': " + ex.Message, "CommandButton create Error")
        End Try
    End Sub

    ''' <summary>reflect the change in the toggle buttons title</summary>
    ''' <returns></returns>
    Public Function getImage(control As IRibbonControl) As String
        If ScriptAddin.debugScript And control.Id = "debug" Then
            Return "AcceptTask"
        Else
            Return "DeclineTask"
        End If
    End Function

    ''' <summary>reflect the change in the toggle buttons title</summary>
    ''' <returns>True for the respective control if activated</returns>
    Public Function getPressed(control As IRibbonControl) As Boolean
        If control.Id = "debug" Then
            Return ScriptAddin.debugScript
        Else
            Return False
        End If
    End Function

    ''' <summary>reflect the change in the toggle buttons title</summary>
    ''' <returns>label, depending also on script running or not</returns>
    Public Function GetDebugLabel(control As IRibbonControl) As String
        Dim scriptRunning As Integer = -1
        For Each c As Integer In ScriptAddin.ScriptRunDic.Keys
            If ScriptAddin.ScriptRunDic(c) Then
                scriptRunning = c
                Exit For
            End If
        Next
        Dim runningName As String = ""
        Try : runningName = ScriptAddin.ScriptDefinitionRange.Name.Name.Replace("Script_", "") : Catch ex As Exception : End Try
        If Not IsNothing(ScriptAddin.theScriptOutput) Then
            If ScriptAddin.debugScript Then
                ' now show output window topmost
                ScriptAddin.theScriptOutput.Opacity = 1.0
                ScriptAddin.theScriptOutput.Refresh()
                ScriptAddin.theScriptOutput.ScrollControlIntoView(ScriptAddin.theScriptOutput.ScriptOutputTextbox)
                ScriptAddin.theScriptOutput.BringToFront()
                ' toggling taskbar visibility is not possible (winform bug)
                'ScriptAddin.theScriptOutput.ShowInTaskbar = True
            Else
                ScriptAddin.theScriptOutput.Opacity = 0.0
                ' toggling taskbar visibility is not possible (winform bug)
                'ScriptAddin.theScriptOutput.ShowInTaskbar = False
            End If
        End If
        Return IIf(scriptRunning < 0, "toggle script output", runningName + ": " + CStr(scriptRunning))
    End Function

    ''' <summary>screen tip for screen output button</summary>
    ''' <param name="control"></param>
    ''' <returns></returns>
    Public Function getScreenTipText(control As IRibbonControl) As String
        Return "Output " + IIf(ScriptAddin.debugScript, "active", "inactive")
    End Function

    ''' <summary>toggle screen output (debug) button</summary>
    ''' <param name="pressed"></param>
    Public Sub toggleButton(control As IRibbonControl, pressed As Boolean)
        If control.Id = "debug" Then
            ScriptAddin.debugScript = pressed
            ScriptAddin.setUserSetting("debugScript", pressed.ToString())
            ' invalidate to reflect the change in the toggle buttons image
            ScriptAddin.theRibbon.InvalidateControl(control.Id)
        End If
        turnOffDesignMode()
    End Sub

    ''' <summary>show the about box</summary>
    Public Sub showAboutbox(control As IRibbonControl)
        Dim myAbout As New AboutBox1
        myAbout.ShowDialog()
        turnOffDesignMode()
    End Sub

    ''' <summary>small helper button shows the Name Manager for quick redefinition of script def ranges</summary>
    Public Sub showNameMgr(control As IRibbonControl)
        Try
            ExcelDnaUtil.Application.Dialogs(Excel.XlBuiltInDialog.xlDialogNameManager).Show()
        Catch ex As Exception
            UserMsg("The name manager dialog can't be displayed, maybe you are in the formula/cell editor?", "Name manager dialog display")
        End Try
        turnOffDesignMode()
    End Sub

    ''' <summary>get number of all script definition ranges</summary>
    ''' <returns></returns>
    Public Function GetItemCount(control As IRibbonControl) As Integer
        Return (ScriptAddin.Scriptcalldefnames.Length)
    End Function

    ''' <summary>get current script definition</summary>
    ''' <returns></returns>
    Public Function GetItemLabel(control As IRibbonControl, index As Integer) As String
        Return ScriptAddin.Scriptcalldefnames(index)
    End Function

    ''' <summary>get current script definition</summary>
    ''' <returns></returns>
    Public Function GetItemID(control As IRibbonControl, index As Integer) As String
        Return ScriptAddin.Scriptcalldefnames(index)
    End Function

    ''' <summary>currently selected script (used for displaying in the script dropdown and for workbook save)</summary>
    Private selectedScript As Integer

    ''' <summary>after selection of script used to return the selected script</summary>
    ''' <returns></returns>
    Public Function GetSelectedScript(control As IRibbonControl) As Integer
        Return selectedScript
    End Function

    ''' <summary>select current script definition</summary>
    Public Sub selectItem(control As IRibbonControl, id As String, index As Integer)
        ' needed for workbook save (saves selected ScriptDefinition)
        selectedScript = index
        ScriptAddin.dropDownSelected = True
        ScriptAddin.ScriptDefinitionRange = Scriptcalldefs(index)
        ScriptAddin.ScriptDefinitionRange.Parent.Select()
        ScriptAddin.ScriptDefinitionRange.Select()
        turnOffDesignMode()
    End Sub

    ''' <summary>get number of all executables for scripts</summary>
    ''' <returns></returns>
    Public Function GetItemCountExec(control As IRibbonControl) As Integer
        Return ScriptExecutables.Count
    End Function

    ''' <summary>get current executable for scripts</summary>
    ''' <returns></returns>
    Public Function GetItemLabelExec(control As IRibbonControl, index As Integer) As String
        If ScriptExecutables.Count > 0 Then
            Return ScriptExecutables(index)
        Else
            Return ""
        End If
    End Function

    ''' <summary>get current executable for scripts</summary>
    ''' <returns></returns>
    Public Function GetItemIDExec(control As IRibbonControl, index As Integer) As String
        If ScriptExecutables.Count > 0 Then
            Return ScriptExecutables(index)
        Else
            Return ""
        End If
    End Function

    ''' <summary>after selection of executable used to return the selected executable for display</summary>
    ''' <returns></returns>
    Public Function GetSelectedExec(control As IRibbonControl) As Integer
        Return ScriptAddin.selectedScriptExecutable
    End Function

    ''' <summary>select a script executable from the ScriptExecutable dropdown</summary>
    Public Sub selectItemExec(control As IRibbonControl, id As String, index As Integer)
        ScriptAddin.selectedScriptExecutable = index
        ScriptAddin.setUserSetting("selectedScriptExecutable", index.ToString())
        turnOffDesignMode()
    End Sub

    ''' <summary>display warning icon on log button if warning has been logged...</summary>
    ''' <param name="control"></param>
    ''' <returns></returns>
    Public Function getLogsImage(control As IRibbonControl) As String
        If ScriptAddin.WarningIssued Then
            Return "IndexUpdate"
        Else
            Return "MailMergeStartLetters"
        End If
    End Function

    ''' <summary>insert an Script_Example</summary>
    ''' <param name="control"></param>
    Public Sub insertExample(control As IRibbonControl)
        ScriptAddin.insertScriptExample()
        turnOffDesignMode()
    End Sub

    ''' <summary>show the trace log</summary>
    ''' <param name="control"></param>
    Public Sub clickShowLog(control As IRibbonControl)
        LogDisplay.Show()
        ' reset warning flag
        ScriptAddin.WarningIssued = False
        theRibbon.InvalidateControl("showLog")
    End Sub

    ''' <summary>set the name of the WB/sheet dropdown to the sheet name (for the WB dropdown this is the WB name)</summary>
    ''' <returns></returns>
    Public Function getSheetLabel(control As IRibbonControl) As String
        getSheetLabel = vbNullString
        If ScriptAddin.ScriptDefsheetMap.ContainsKey(control.Id) Then getSheetLabel = ScriptAddin.ScriptDefsheetMap(control.Id)
    End Function

    ''' <summary>create the buttons in the WB/sheet dropdown</summary>
    ''' <returns></returns>
    Public Function getDynMenContent(control As IRibbonControl) As String
        Dim xmlString As String = "<menu xmlns='http://schemas.microsoft.com/office/2009/07/customui'>"
        Dim currentSheet As String = ScriptAddin.ScriptDefsheetMap(control.Id)
        For Each nodeName As String In ScriptAddin.ScriptDefsheetColl(currentSheet).Keys
            ' need to add _ to the id to also allow script names starting with numbers.
            xmlString = xmlString + "<button id='_" + nodeName + "' label='run " + nodeName + "' imageMso='SignatureLineInsert' onAction='startScript' tag ='" + currentSheet + "' screentip='run " + nodeName + " ScriptDefinition' supertip='runs script defined in " + nodeName + " ScriptAddin range on sheet " + currentSheet + " (keeping ctrl button pressed skips preparation and script execution, only fetching results; keeping shift button pressed adds a command button for the selected script))' />"
        Next
        xmlString += "</menu>"
        Return xmlString
    End Function

    ''' <summary>shows the sheet button only if it was collected...</summary>
    ''' <returns>visible or not</returns>
    Public Function getDynMenVisible(control As IRibbonControl) As Boolean
        Return ScriptAddin.ScriptDefsheetMap.ContainsKey(control.Id)
    End Function

#Enable Warning IDE0060

End Class
Imports System.Collections.Generic
Imports System.ComponentModel
Imports System.Diagnostics
Imports System.Windows.Forms


''' <summary>Dialog for script invocation and output of standard out and standard err, allowing standard input as well</summary>
Public Class ScriptOutput
    ''' <summary>the containing process running the script</summary>
    Public cmd As Process
    ''' <summary>any error messages passed by the script or arising when starting the process</summary>
    Public errMsg As String = ""

    ''' <summary>mapping for ANSI foreground colors (VT 100 terminal), taken and adapted from https://ss64.com/nt/syntax-ansi.html''' </summary>
    Private ReadOnly fgColDic As New Dictionary(Of String, System.Drawing.Color) From {
        {"30", System.Drawing.Color.Black},
        {"31", System.Drawing.Color.IndianRed},
        {"32", System.Drawing.Color.Green},
        {"33", System.Drawing.Color.Yellow},
        {"34", System.Drawing.Color.Blue},
        {"35", System.Drawing.Color.Magenta},
        {"36", System.Drawing.Color.Cyan},
        {"37", System.Drawing.Color.LightGray},
        {"90", System.Drawing.Color.DarkGray},
        {"91", System.Drawing.Color.Red},
        {"92", System.Drawing.Color.LightGreen},
        {"93", System.Drawing.Color.LightYellow},
        {"94", System.Drawing.Color.LightBlue},
        {"95", System.Drawing.Color.Magenta},
        {"96", System.Drawing.Color.LightCyan},
        {"97", System.Drawing.Color.White}
    }

    ''' <summary>mapping for ANSI background colors (VT 100 terminal), taken and adapted from https://ss64.com/nt/syntax-ansi.html''' </summary>
    Private ReadOnly bgColDic As New Dictionary(Of String, System.Drawing.Color) From {
        {"40", System.Drawing.Color.Black},
        {"41", System.Drawing.Color.DarkRed},
        {"42", System.Drawing.Color.DarkGreen},
        {"43", System.Drawing.Color.GreenYellow},
        {"44", System.Drawing.Color.DarkBlue},
        {"45", System.Drawing.Color.DarkMagenta},
        {"46", System.Drawing.Color.DarkCyan},
        {"47", System.Drawing.Color.LightGray},
        {"100", System.Drawing.Color.DarkGray},
        {"101", System.Drawing.Color.PaleVioletRed},
        {"102", System.Drawing.Color.LightSeaGreen},
        {"103", System.Drawing.Color.LightGoldenrodYellow},
        {"104", System.Drawing.Color.LightSkyBlue},
        {"105", System.Drawing.Color.Magenta},
        {"106", System.Drawing.Color.DarkCyan},
        {"107", System.Drawing.Color.White}
    }

    ''' <summary>form initialization and script starting</summary>
    Public Sub New(c As Integer)
        ' This call is required by the designer.
        InitializeComponent()
        Try
            Me.Opacity = 0.0
            Dim args As String = ScriptAddin.ScriptExecArgs + " """ + ScriptAddin.fullScriptPath + "\" + ScriptAddin.script + """ " + ScriptAddin.scriptarguments
            Dim runningName As String = ""
            Try : runningName = ScriptAddin.ScriptDefinitionRange.Name.Name.Replace("Script_", "") : Catch ex As Exception : End Try
            Me.Text = "Script Output: " + runningName + ":" + c.ToString()
            LogInfo("starting " + ScriptAddin.ScriptExec + args + " for definition " + runningName)

            System.IO.Directory.SetCurrentDirectory(ScriptAddin.fullScriptPath)
            Dim pstartInfo = New ProcessStartInfo With {
                .FileName = ScriptAddin.ScriptExec,
                .Arguments = args,
                .RedirectStandardOutput = True,
                .RedirectStandardError = True,
                .RedirectStandardInput = True,
                .CreateNoWindow = True,
                .UseShellExecute = False,
                .WorkingDirectory = ScriptAddin.fullScriptPath,
                .WindowStyle = ProcessWindowStyle.Hidden
            }
            pstartInfo.EnvironmentVariables.Item("PATH") = pstartInfo.EnvironmentVariables.Item("PATH") + ";" + ScriptAddin.ScriptExecAddPath
            For Each varKey As String In ScriptAddin.ScriptExecAddEnvironVars.Keys
                pstartInfo.EnvironmentVariables.Item(varKey) = ScriptAddin.ScriptExecAddEnvironVars(varKey)
            Next

            ' the append handler for the ScriptOutputTextbox
            Dim appendAction As Action(Of String, System.Drawing.Color, System.Drawing.Color) = AddressOf appendTxt
            appendAction.Invoke("starting " + ScriptAddin.ScriptExec + args + vbCrLf, System.Drawing.Color.Yellow, System.Drawing.Color.Black)

            cmd = New Process With {
                .StartInfo = pstartInfo,
                .EnableRaisingEvents = True
            }
            AddHandler cmd.OutputDataReceived, AddressOf myOutHandler
            AddHandler cmd.ErrorDataReceived, AddressOf myErrHandler
            AddHandler cmd.Exited, AddressOf myExitHandler

            Dim result As Boolean = cmd.Start()
            ScriptRunDic(c) = True
            cmd.BeginOutputReadLine()
            cmd.BeginErrorReadLine()
        Catch ex As Exception
            ScriptAddin.UserMsg("Error occurred when starting " + ScriptAddin.ScriptExec + ScriptAddin.ScriptExecArgs + " """ + ScriptAddin.fullScriptPath + "\" + ScriptAddin.script + """ " + ScriptAddin.scriptarguments + "': " + ex.Message + vbCrLf, True, True)
            Me.errMsg = ex.Message
        End Try
    End Sub

    ''' <summary>std out handler for cmd process</summary>
    ''' <param name="sender"></param>
    ''' <param name="e"></param>
    Private Sub myOutHandler(sender As Object, e As DataReceivedEventArgs)
        If IsNothing(e.Data) Then Exit Sub
        Dim msgtext As String = e.Data
        Dim fgCol As String = "" : Dim bgCol As String = ""
        Dim fgColWin As System.Drawing.Color = System.Drawing.Color.White : Dim bgColWin As System.Drawing.Color = System.Drawing.Color.Black
        ' special treatment of color terminal sequences, convert into foreground and background color
        If Strings.Left(e.Data, 1) = ChrW(27) Then
            fgCol = Strings.Mid(e.Data, 3, 2)
            If Strings.Mid(e.Data, 5, 1) = ";" Then
                bgCol = Strings.Mid(e.Data, 6, 3)
                bgCol = bgCol.Replace("m", "")
            End If
            msgtext = Strings.Mid(msgtext, Strings.InStr(msgtext, "m") + 1)
            msgtext = Strings.Left(msgtext, Strings.InStr(msgtext, ChrW(27)) - 1)
        End If
        Try
            fgColWin = fgColDic(fgCol)
            bgColWin = bgColDic(bgCol)
        Catch ex As Exception : End Try
        LogInfo(cmd.Id.ToString() + ": " + msgtext)
        ' the append handler for the ScriptOutputTextbox
        Dim appendAction As Action(Of String, System.Drawing.Color, System.Drawing.Color) = AddressOf appendTxt
        appendAction.Invoke(msgtext + vbCrLf, fgColWin, bgColWin)
    End Sub

    ''' <summary>std err handler for cmd process</summary>
    ''' <param name="sender"></param>
    ''' <param name="e"></param>
    Private Sub myErrHandler(sender As Object, e As DataReceivedEventArgs)
        If IsNothing(e.Data) Then Exit Sub
        If ScriptAddin.StdErrMeansError Then
            Me.errMsg += e.Data
            LogWarn(cmd.Id.ToString() + ": " + e.Data)
        Else
            ' need this, otherwise appendTxt has synchronisations problems for stderr...
            LogWarn(cmd.Id.ToString() + ": " + e.Data)
        End If
        ' the append handler for the ScriptOutputTextbox
        Dim appendAction As Action(Of String, System.Drawing.Color, System.Drawing.Color) = AddressOf appendTxt
        appendAction.Invoke(e.Data + vbCrLf, System.Drawing.Color.Red, System.Drawing.Color.Black)
    End Sub

    ''' <summary>exit handler for cmd process</summary>
    ''' <param name="sender"></param>
    ''' <param name="e"></param>
    Private Sub myExitHandler(sender As Object, e As System.EventArgs)
        LogInfo(cmd.Id.ToString() + ": finished " + ScriptAddin.fullScriptPath + "\" + ScriptAddin.script + "', using '" + ScriptAddin.ScriptExec + "'")
        ' need this line to wait for stdout/stderr to finish writing...
        Try : cmd.WaitForExit() : Catch ex As Exception
            LogWarn(cmd.Id.ToString() + ": cmd.WaitForExit exception " + ex.Message)
        End Try

        If ScriptAddin.debugScript Then
            ' the append handler for the ScriptOutputTextbox
            Dim appendAction As Action(Of String, System.Drawing.Color, System.Drawing.Color) = AddressOf appendTxt
            appendAction.Invoke("Finished script execution, exit code: " + cmd.ExitCode.ToString(), System.Drawing.Color.Yellow, System.Drawing.Color.Black)
        End If
        cmd = Nothing
        ' window not visible -> close the window
        If Not ScriptAddin.debugScript Then Me.Close()
    End Sub

    ''' <summary>handler for appending text to the ScriptOutputTextbox</summary>
    ''' <param name="theText">text to be appended</param>
    ''' <param name="textCol">text foreground color</param>
    ''' <param name="backCol">text background color</param>
    Private Sub appendTxt(theText As String, textCol As System.Drawing.Color, backCol As System.Drawing.Color)
        Try
            Dim pos As Integer = ScriptOutputTextbox.TextLength
            ScriptOutputTextbox.AppendText(theText)
            If textCol <> System.Drawing.Color.White Or backCol <> System.Drawing.Color.Black Then
                ' select text to be colored
                ScriptOutputTextbox.Select(pos, theText.Length)
                ScriptOutputTextbox.SelectionColor = textCol
                ScriptOutputTextbox.SelectionBackColor = backCol
                ' deselect the text
                ScriptOutputTextbox.Select(pos + theText.Length, 0)
                ScriptOutputTextbox.AppendText("")
            End If
            ScriptOutputTextbox.ScrollToCaret()
        Catch ex As Exception : End Try ' need to catch exceptions as excel crashes when closing form early
    End Sub

    ''' <summary>keyup handler, for handling escape and enter</summary>
    ''' <param name="sender"></param>
    ''' <param name="e"></param>
    Private Sub ScriptOutput_KeyUp(sender As Object, e As KeyEventArgs) Handles Me.KeyUp
        If Not IsNothing(cmd) Then
            If e.KeyCode = Keys.Escape Then
                Me.Close() ' cmd cleanup should be resolved in ScriptOutput_Closing
            ElseIf e.KeyCode = Keys.Enter Then
                cmd.StandardInput.WriteLine()
            End If
        End If
    End Sub

    ''' <summary>keypress handler, works in conjunction with KeyUp handler, only writes input characters to standard input of cmd</summary>
    ''' <param name="sender"></param>
    ''' <param name="e"></param>
    Private Sub ScriptOutput_KeyPress(sender As Object, e As KeyPressEventArgs) Handles Me.KeyPress
        If Not IsNothing(cmd) AndAlso Not IsNothing(cmd.StandardInput) Then
            cmd.StandardInput.Write(e.KeyChar)
        End If
    End Sub

    ''' <summary>form close handler</summary>
    ''' <param name="sender"></param>
    ''' <param name="e"></param>
    Private Sub ScriptOutput_Closing(sender As Object, e As CancelEventArgs) Handles Me.Closing
        If Not IsNothing(cmd) Then
            LogInfo(cmd.Id.ToString() + ": terminating " + ScriptAddin.fullScriptPath + "\" + ScriptAddin.script + "', using '" + ScriptAddin.ScriptExec + "'")
            ' check if process has not exited
            Dim procFinished As Boolean = False
            Try : procFinished = cmd.HasExited : Catch ex As Exception : End Try
            If Not procFinished Then
                If ScriptAddin.QuestionMsg("Script still running, terminate it (cancel leaves this window open)? This also ends the whole definition, no results/diags will be fetched.", MsgBoxStyle.OkCancel, "Script running", MsgBoxStyle.Exclamation) = MsgBoxResult.Ok Then
                    Try
                        Me.errMsg = "terminated"
                        cmd.Kill()
                    Catch ex As Exception
                        LogWarn("cmd.Kill exception: " + ex.Message)
                    End Try
                Else
                    e.Cancel = True
                End If
            End If
        End If
    End Sub

End Class
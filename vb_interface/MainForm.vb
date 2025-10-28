Imports System
Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.Drawing
Imports System.IO
Imports System.Text
Imports System.Windows.Forms

Namespace WebScraperInterface
    Public Class MainForm
        Inherits Form

        Private ReadOnly urlsLabel As Label
        Private ReadOnly urlsTextBox As TextBox
        Private ReadOnly keywordsLabel As Label
        Private ReadOnly keywordsTextBox As TextBox
        Private ReadOnly runButton As Button
        Private ReadOnly statusLabel As Label
        Private ReadOnly helperLabel As Label

        Public Sub New()
            Me.Text = "Article Synthesiser"
            Me.StartPosition = FormStartPosition.CenterScreen
            Me.Width = 720
            Me.Height = 520
            Me.MinimumSize = New Drawing.Size(640, 480)

            urlsLabel = New Label() With {
                .Text = "Source URLs (one per line):",
                .AutoSize = True
            }

            urlsTextBox = New TextBox() With {
                .Multiline = True,
                .ScrollBars = ScrollBars.Vertical,
                .AcceptsReturn = True,
                .AcceptsTab = False
            }

            keywordsLabel = New Label() With {
                .Text = "Extra SEO keywords (optional, comma or line separated):",
                .AutoSize = True
            }

            keywordsTextBox = New TextBox() With {
                .Multiline = True,
                .ScrollBars = ScrollBars.Vertical,
                .AcceptsReturn = True,
                .AcceptsTab = False
            }

            runButton = New Button() With {
                .Text = "Generate Article",
                .AutoSize = False
            }
            AddHandler runButton.Click, AddressOf RunButton_Click

            statusLabel = New Label() With {
                .Text = "Idle.",
                .AutoSize = True
            }

            helperLabel = New Label() With {
                .Text = "Tip: Keep the executable near scrape_and_generate.py so the script can be located automatically.",
                .AutoSize = True
            }

            Controls.Add(urlsLabel)
            Controls.Add(urlsTextBox)
            Controls.Add(keywordsLabel)
            Controls.Add(keywordsTextBox)
            Controls.Add(runButton)
            Controls.Add(statusLabel)
            Controls.Add(helperLabel)

            LayoutControls()
        End Sub

        Private Sub LayoutControls()
            Dim padding As Integer = 16
            Dim buttonHeight As Integer = 38

            urlsLabel.SetBounds(padding, padding, ClientSize.Width - padding * 2, urlsLabel.Height)
            urlsLabel.Anchor = AnchorStyles.Top Or AnchorStyles.Left

            urlsTextBox.SetBounds(
                padding,
                urlsLabel.Bottom + 6,
                ClientSize.Width - padding * 2,
                180
            )
            urlsTextBox.Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right

            keywordsLabel.SetBounds(padding, urlsTextBox.Bottom + 12, ClientSize.Width - padding * 2, keywordsLabel.Height)
            keywordsLabel.Anchor = AnchorStyles.Top Or AnchorStyles.Left

            keywordsTextBox.SetBounds(
                padding,
                keywordsLabel.Bottom + 6,
                ClientSize.Width - padding * 2,
                100
            )
            keywordsTextBox.Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right

            runButton.SetBounds(
                ClientSize.Width - padding - 200,
                keywordsTextBox.Bottom + 20,
                200,
                buttonHeight
            )
            runButton.Anchor = AnchorStyles.Top Or AnchorStyles.Right

            statusLabel.SetBounds(
                padding,
                runButton.Top + (buttonHeight - statusLabel.Height) \ 2,
                ClientSize.Width - padding * 3 - runButton.Width,
                statusLabel.Height
            )
            statusLabel.Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right

            helperLabel.SetBounds(padding, runButton.Bottom + 20, ClientSize.Width - padding * 2, helperLabel.Height)
            helperLabel.Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right
        End Sub

        Protected Overrides Sub OnResize(e As EventArgs)
            MyBase.OnResize(e)
            LayoutControls()
        End Sub

        Private Sub RunButton_Click(sender As Object, e As EventArgs)
            Dim urls As List(Of String) = CollectUrls(urlsTextBox.Lines)
            If urls.Count = 0 Then
                MessageBox.Show(Me, "Please enter at least one article URL.", "Missing URLs", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            Dim keywords As List(Of String) = CollectKeywords(keywordsTextBox.Text)

            Dim saveDialog As New SaveFileDialog() With {
                .Title = "Choose where to save the Word document",
                .Filter = "Word Document (*.docx)|*.docx",
                .FileName = "consolidated_article.docx"
            }

            If saveDialog.ShowDialog(Me) <> DialogResult.OK Then
                Return
            End If

            Dim scriptPath As String = FindScriptPath()
            If String.IsNullOrEmpty(scriptPath) Then
                MessageBox.Show(Me, "Could not locate scrape_and_generate.py. Place this application in the same directory as the script or update the code to point to it.", "Script not found", MessageBoxButtons.OK, MessageBoxIcon.Error)
                Return
            End If

            runButton.Enabled = False
            statusLabel.Text = "Working..."
            Cursor = Cursors.WaitCursor

            Try
                Dim outputPath As String = Path.GetFullPath(saveDialog.FileName)
                Dim psi As New ProcessStartInfo() With {
                    .FileName = "python",
                    .Arguments = BuildArguments(scriptPath, outputPath, urls, keywords),
                    .UseShellExecute = False,
                    .RedirectStandardOutput = True,
                    .RedirectStandardError = True,
                    .CreateNoWindow = True,
                    .WorkingDirectory = Path.GetDirectoryName(scriptPath)
                }

                Dim startedProcess As Process = Process.Start(psi)
                If startedProcess Is Nothing Then
                    Throw New InvalidOperationException("Unable to start the Python interpreter. Ensure it is available in PATH.")
                End If

                Using startedProcess
                    Dim stdout As String = startedProcess.StandardOutput.ReadToEnd()
                    Dim stderr As String = startedProcess.StandardError.ReadToEnd()
                    startedProcess.WaitForExit()

                    If startedProcess.ExitCode = 0 Then
                        statusLabel.Text = "Completed."
                        MessageBox.Show(Me, "Article saved to:" & Environment.NewLine & outputPath, "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
                    Else
                        statusLabel.Text = "Failed."
                        Dim message As String = "The generator returned an error." & Environment.NewLine & stderr
                        MessageBox.Show(Me, message, "Generation failed", MessageBoxButtons.OK, MessageBoxIcon.Error)
                    End If
                End Using
            Catch ex As Exception
                statusLabel.Text = "Failed."
                MessageBox.Show(Me, "An unexpected error occurred: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Finally
                runButton.Enabled = True
                Cursor = Cursors.Default
            End Try
        End Sub

        Private Shared Function CollectUrls(lines As String()) As List(Of String)
            Dim results As New List(Of String)()
            For Each line As String In lines
                If line Is Nothing Then
                    Continue For
                End If
                Dim trimmed As String = line.Trim()
                If trimmed.Length > 0 Then
                    results.Add(trimmed)
                End If
            Next
            Return results
        End Function

        Private Shared Function CollectKeywords(rawText As String) As List(Of String)
            Dim results As New List(Of String)()
            If String.IsNullOrWhiteSpace(rawText) Then
                Return results
            End If

            Dim separators As String() = {Environment.NewLine, ",", ";"}
            Dim fragments As String() = rawText.Split(separators, StringSplitOptions.RemoveEmptyEntries)
            For Each fragment As String In fragments
                Dim trimmed As String = fragment.Trim()
                If trimmed.Length > 0 AndAlso Not results.Contains(trimmed) Then
                    results.Add(trimmed)
                End If
            Next
            Return results
        End Function

        Private Shared Function BuildArguments(scriptPath As String, outputPath As String, urls As IEnumerable(Of String), keywords As IEnumerable(Of String)) As String
            Dim builder As New StringBuilder()
            builder.Append(QuoteArgument(scriptPath))
            builder.Append(" ")
            builder.Append(QuoteArgument(outputPath))

            For Each url As String In urls
                builder.Append(" ")
                builder.Append(QuoteArgument(url))
            Next

            For Each keyword As String In keywords
                builder.Append(" --extra-keyword ")
                builder.Append(QuoteArgument(keyword))
            Next

            Return builder.ToString()
        End Function

        Private Shared Function QuoteArgument(value As String) As String
            If value.Contains("\""c) Then
                value = value.Replace("\"", "\\\"")
            End If
            Return "\"" & value & "\""
        End Function

        Private Shared Function FindScriptPath() As String
            Dim basePath As String = AppDomain.CurrentDomain.BaseDirectory
            Dim current As DirectoryInfo = New DirectoryInfo(basePath)

            While current IsNot Nothing
                Dim candidate As String = Path.Combine(current.FullName, "scrape_and_generate.py")
                If File.Exists(candidate) Then
                    Return Path.GetFullPath(candidate)
                End If
                current = current.Parent
            End While

            Return String.Empty
        End Function
    End Class
End Namespace

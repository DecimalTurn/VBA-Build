# Create a function for Rubberduck testing
function Test-WithRubberduck {
    param (
        [Parameter(Mandatory=$true)]
        $officeApp
    )
    
    # Display the VBE to activate the Rubberduck COM add-in
    try {
        $officeApp.CommandBars.ExecuteMso("VisualBasic")
    }
    catch {
        Write-Host "Could not open the VBE from the ribbon, showing its main window instead: $($_.Exception.Message)"
        $officeApp.VBE.MainWindow.Visible = $true
    }

    # Wait for a moment to ensure the VBE is fully loaded
    Start-Sleep -Seconds 5

    $rubberduckAddin = $null
    $rubberduck = $null
    try {
        $rubberduckAddin = $officeApp.VBE.AddIns("Rubberduck.Extension")
        if ($null -eq $rubberduckAddin) {
            Write-Host "🔴 Error: Rubberduck add-in not found."
            return $false
        }
        Write-Host "Rubberduck add-in found."

        $rubberduck = $rubberduckAddin.Object
        if ($null -eq $rubberduck) {
            Write-Host "🔴 Error: Rubberduck object not found."
            return $false
        }
        Write-Host "Rubberduck object found."

        # Check if Rubberduck is actually ready
        try {
            $isConnected = $rubberduck.IsConnected
            Write-Host "Rubberduck connection status: $isConnected"
            if (-not $isConnected) {
                Write-Host "Waiting for Rubberduck to connect..."
                Start-Sleep -Seconds 5  # Give it more time to connect
            }
        }
        catch {
            Write-Host "⚠️ Warning: Unable to check Rubberduck connection status: $($_.Exception.Message)"
            # Let's try to refresh the object
            Start-Sleep -Seconds 3
            $rubberduck = $rubberduckAddin.Object
        }
        

        # Run all tests in the active VBA project
        $logPath = "${env:temp}\RubberduckTestLog.txt"
        # Remove any log left by a run that timed out, so that its results are not reported as ours
        Remove-Item -Path $logPath -ErrorAction SilentlyContinue
        # The call returns a status string. Discard it, or it becomes part of this function's return value
        $null = $rubberduck.RunAllTestsAndGetResults($logPath)
        
        # Wait for tests to complete with a timeout of 3 minutes
        $timeout = New-TimeSpan -Minutes 3
        $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
        $testCompleted = $false
        
        Write-Host "Waiting for tests to complete (timeout: 3 minutes)..."
        while ($stopwatch.Elapsed -lt $timeout -and -not $testCompleted) {
            if (Test-Path $logPath) {
                $content = Get-Content -Path $logPath -ErrorAction SilentlyContinue
                if ($null -ne $content -and $content.Count -gt 0) {
                    $testCompleted = $true
                    Write-Host "Tests completed in $([math]::Round($stopwatch.Elapsed.TotalSeconds, 2)) seconds."
                    break
                }
            }
            Start-Sleep -Seconds 2
        }
        
        $stopwatch.Stop()
        
        if (-not $testCompleted) {
            Write-Host "🔴 Error: Test execution timed out after 3 minutes."
            return $false
        }

        # Retrieve test results from the log file and display each line in the console
        # For each line if it starts with "Succeeded", add "✅" to the line, otherwise add "❌"
        if (Test-Path $logPath) {
            $results = Get-Content -Path $logPath
            Write-Host "Test results:"
            foreach ($line in $results) {
                if ($line -match "Succeeded") {
                    Write-Host "✅ $line"
                } elseif ($line -match "🟡 No tests were run") {
                    Write-Host "$line"
                } else {
                    Write-Host "❌ $line"
                }
            }
        } else {
            Write-Host "🔴 Error: Log file not found."
            return $false
        }

        # Delete the log file after processing
        Remove-Item -Path $logPath -ErrorAction SilentlyContinue
        Write-Host "Log file deleted."
        
        # Make sure to release the COM object
        if ($null -ne $rubberduck) {
            [System.Runtime.Interopservices.Marshal]::ReleaseComObject($rubberduck) | Out-Null
            Write-Host "Released Rubberduck COM object"
        }
        
        return $true
    }
    catch {
        Write-Host "🔴 Error while using Rubberduck add-in on line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"
        return $false
    }
}

# Run the Rubberduck tests of an Access database.
# Pass a disposable copy: Rubberduck can add a reference and a project ID to the VBA project.
function Test-AccessWithRubberduck {
    param (
        [Parameter(Mandatory=$true)]
        [string]$DatabasePath,
        [double]$TimeoutMinutes = 6
    )

    $access = $null
    $watchdog = $null
    $accessProcessIds = @()

    try {
        $existingIds = @(Get-Process -Name "MSACCESS" -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
        $access = New-Object -ComObject Access.Application
        $accessProcessIds = @(Get-Process -Name "MSACCESS" -ErrorAction SilentlyContinue |
            Where-Object { $_.Id -notin $existingIds } |
            Select-Object -ExpandProperty Id)

        # A MsgBox in a startup form or AutoExec macro blocks the COM call forever.
        # Stopping our Access process from another thread makes that call fail instead.
        $watchdog = Start-ThreadJob -ArgumentList $TimeoutMinutes, $accessProcessIds -ScriptBlock {
            param($Minutes, $ProcessIds)
            Start-Sleep -Seconds ($Minutes * 60)
            $ProcessIds | ForEach-Object { Stop-Process -Id $_ -Force -ErrorAction SilentlyContinue }
        }

        $access.Visible = $true
        $access.AutomationSecurity = 1 # msoAutomationSecurityLow, so that VBA code can run
        $access.OpenCurrentDatabase($DatabasePath)

        # Rubberduck only discovers tests in design mode, so close whatever opened at startup.
        # Read the names from CurrentProject: PowerShell gets an empty Name from open Form objects.
        try {
            foreach ($form in $access.CurrentProject.AllForms) {
                if ($form.IsLoaded) {
                    Write-Host "Closing form: $($form.Name)"
                    $access.DoCmd.Close(2, $form.Name, 2) # acForm, acSaveNo
                }
            }
            foreach ($report in $access.CurrentProject.AllReports) {
                if ($report.IsLoaded) {
                    Write-Host "Closing report: $($report.Name)"
                    $access.DoCmd.Close(3, $report.Name, 2) # acReport, acSaveNo
                }
            }
        }
        catch {
            Write-Host "⚠️ Warning: Could not close the objects opened at startup: $($_.Exception.Message)"
        }

        $completed = Test-WithRubberduck -officeApp $access
        return $completed
    }
    catch {
        if ($null -ne $watchdog -and $watchdog.State -eq "Completed") {
            Write-Host "🔴 Error: Access was stopped after $TimeoutMinutes minutes. A dialog may have been waiting for input."
        } else {
            Write-Host "🔴 Error while testing the Access database: $($_.Exception.Message)"
        }
        return $false
    }
    finally {
        if ($null -ne $access) {
            CleanUp-OfficeApp -officeApp $access | Out-Null
        }
        # Access often stays in memory after Quit. Only stop the process started here.
        foreach ($id in $accessProcessIds) {
            Wait-Process -Id $id -Timeout 10 -ErrorAction SilentlyContinue
            Stop-Process -Id $id -Force -ErrorAction SilentlyContinue
        }
        if ($null -ne $watchdog) {
            Remove-Job -Job $watchdog -Force
        }
    }
}
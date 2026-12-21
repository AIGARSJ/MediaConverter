#Requires -Version 7.4
# Runs the Python unit tests, so the toolkit quality gate (Pester) covers this Python project.

Describe 'MediaConverter Python unit tests' {
    It 'passes python -m unittest' {
        $python = Get-Command -Name python -CommandType Application -ErrorAction SilentlyContinue |
            Select-Object -First 1
        if (-not $python) {
            Set-ItResult -Skipped -Because 'Python is not installed'
            return
        }
        $root = Split-Path -Path $PSScriptRoot -Parent
        $output = & $python.Source -m unittest discover -s (Join-Path $root 'tests') 2>&1
        $LASTEXITCODE | Should -Be 0 -Because ($output -join [Environment]::NewLine)
    }
}

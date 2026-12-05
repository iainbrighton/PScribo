#requires -Version 4
#requires -Modules PSScriptAnalyzer

BeforeDiscovery {
    $repoRoot = (Resolve-Path "$PSScriptRoot\..\..").Path;
    $sourceFiles = Get-ChildItem -Path "$repoRoot\Src\*.ps*1" -Recurse -File |
        ForEach-Object { @{ FullName = $_.FullName; RelativeName = $_.FullName.Replace($repoRoot, '') } }
}

Describe 'Linting\PSScriptAnalyzer' {

    It "File '<RelativeName>' passes PSScriptAnalyzer rules" -ForEach $sourceFiles {
        $result = Invoke-ScriptAnalyzer -Path $FullName -Severity Warning | Select-Object -ExpandProperty Message
        $result | Should -BeNullOrEmpty
    }
}

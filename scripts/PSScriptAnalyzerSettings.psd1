# Instellingen voor PSScriptAnalyzer, de standaardlinter voor PowerShell.
# Draaien:  Invoke-ScriptAnalyzer -Path scripts -Recurse -Settings scripts/PSScriptAnalyzerSettings.psd1
# In CI faalt de build op elke fout of waarschuwing.
@{
    Severity     = @('Error', 'Warning')

    ExcludeRules = @(
        # De scripts zijn interactief: Write-Host met kleur is hier de bedoelde uitvoer naar de beheerder.
        'PSAvoidUsingWriteHost',
        # De scripts hebben hun eigen veiligheidsmodel (droogloop tenzij -Apply, plus een bevestigingsvraag);
        # -WhatIf/-Confirm per interne hulpfunctie zou dat dubbelop maken.
        'PSUseShouldProcessForStateChangingFunctions',
        # Functies die bewust een lijst teruggeven (Get-WikiWebPartIds, Get-LiberSubWebs, ...) heten meervoud.
        'PSUseSingularNouns'
    )
}

param([Parameter(Mandatory = $true)][string]$Pasta)
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
$confirmarConversao = $false
$somenteLeitura = $true
$adicionarRecentes = $false
$descartarAlteracoes = 0
try {
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3
    foreach ($arquivo in (Get-ChildItem -LiteralPath $Pasta -Recurse -File -Filter '*.docx')) {
        $pdf = [IO.Path]::ChangeExtension($arquivo.FullName, '.pdf')
        if (Test-Path -LiteralPath $pdf) {
            Remove-Item -LiteralPath $pdf
        }
        $doc = $null
        try {
            $caminho = $arquivo.FullName
            $doc = $word.Documents.Open(
                [ref]$caminho, [ref]$confirmarConversao,
                [ref]$somenteLeitura, [ref]$adicionarRecentes
            )
            $doc.ExportAsFixedFormat($pdf, 17)
        } finally {
            if ($null -ne $doc) {
                $doc.Close([ref]$descartarAlteracoes)
                [void][Runtime.InteropServices.Marshal]::ReleaseComObject($doc)
            }
        }
    }
} finally {
    $word.Quit([ref]$descartarAlteracoes)
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)
}

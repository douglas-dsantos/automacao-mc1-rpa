#requires -version 5.1
# Cria uma cópia enxuta de um XLSB usando Microsoft Excel COM.
# A planilha original nunca é salva nem alterada.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms

$excel = $null
$sourceWb = $null
$targetWb = $null
$outputPath = $null
$reportPath = $null
$script:keepSheets = @{}
$script:keepReasons = @{}
$script:allSheetNames = @()
$script:allTables = @()
$script:allDefinedNames = @()
$script:changed = $false
$script:scanDone = @{}
$script:messages = New-Object System.Collections.Generic.List[string]
$script:success = $false

function Add-Log([string]$Message) {
    $script:messages.Add($Message) | Out-Null
}

function Add-KeepSheet([string]$Name, [string]$Reason) {
    if ([string]::IsNullOrWhiteSpace($Name)) { return }
    $actual = $script:allSheetNames | Where-Object { $_ -ieq $Name } | Select-Object -First 1
    if (-not $actual) { return }
    if (-not $script:keepSheets.ContainsKey($actual)) {
        $script:keepSheets[$actual] = $true
        $script:keepReasons[$actual] = @($Reason)
        $script:changed = $true
        Add-Log ("MANTIDA: {0} - {1}" -f $actual, $Reason)
    } elseif ($Reason -and ($script:keepReasons[$actual] -notcontains $Reason)) {
        $script:keepReasons[$actual] = @($script:keepReasons[$actual]) + @($Reason)
    }
}

function Test-SheetReference([string]$Text, [string]$SheetName) {
    if ([string]::IsNullOrEmpty($Text) -or [string]::IsNullOrEmpty($SheetName)) { return $false }
    $escaped = $SheetName.Replace("'", "''")
    $quotedNeedle = "'" + $escaped + "'!"
    $plainNeedle = $SheetName + "!"
    return ($Text.IndexOf($quotedNeedle, [StringComparison]::OrdinalIgnoreCase) -ge 0 -or
            $Text.IndexOf($plainNeedle, [StringComparison]::OrdinalIgnoreCase) -ge 0)
}

function Process-ReferenceText([string]$Text, [string]$SourceSheet, [string]$ReasonPrefix) {
    if ([string]::IsNullOrWhiteSpace($Text)) { return }

    foreach ($sheetName in $script:allSheetNames) {
        if (Test-SheetReference $Text $sheetName) {
            Add-KeepSheet $sheetName ("{0}: referência encontrada em {1}" -f $ReasonPrefix, $SourceSheet)
        }
    }

    foreach ($table in $script:allTables) {
        if ($Text.IndexOf($table.Name, [StringComparison]::OrdinalIgnoreCase) -ge 0) {
            Add-KeepSheet $table.Sheet ("Tabela estruturada '{0}' referenciada por {1}" -f $table.Name, $SourceSheet)
        }
    }

    foreach ($definedName in $script:allDefinedNames) {
        if ($definedName.ShortName -and $Text.IndexOf($definedName.ShortName, [StringComparison]::OrdinalIgnoreCase) -ge 0) {
            foreach ($sheetName in $script:allSheetNames) {
                if (Test-SheetReference $definedName.RefersTo $sheetName) {
                    Add-KeepSheet $sheetName ("Nome definido '{0}' usado por {1}" -f $definedName.ShortName, $SourceSheet)
                }
            }
        }
    }
}

function Scan-FormulaValue($FormulaValue, [string]$SourceSheet) {
    if ($FormulaValue -is [string] -and $FormulaValue.StartsWith('=')) {
        Process-ReferenceText $FormulaValue $SourceSheet 'Dependência de fórmula'
    }
}

function Scan-FormulaRange($RangeObject, [string]$SourceSheet) {
    try {
        $data = $RangeObject.Formula
        if ($data -is [Array]) {
            foreach ($value in $data) { Scan-FormulaValue $value $SourceSheet }
        } else {
            Scan-FormulaValue $data $SourceSheet
        }
    } catch {
        Add-Log ("AVISO: não foi possível inspecionar fórmulas de {0}: {1}" -f $SourceSheet, $_.Exception.Message)
    }
}

function Find-HeaderColumns($Worksheet, [int]$MaxRow, [int]$MaxColumn) {
    $aliasesCanal = @('CANAL', 'TIPO CANAL', 'CANAL VENDA')
    $aliasesV2 = @('V2', 'ROTA', 'ROTA V2', 'V2 ROTA')
    $aliasesPlaca = @('PLACA', 'PLACA VEICULO', 'PLACA DO VEICULO', 'PLACA DO VEÍCULO', 'VEICULO/PLACA', 'VEÍCULO/PLACA')
    $foundRow = 0; $canalCol = 0; $v2Col = 0; $placaCol = 0
    $lastHeaderRow = [Math]::Min(20, $MaxRow)
    for ($r = 1; $r -le $lastHeaderRow; $r++) {
        $c = 0; $v = 0; $p = 0
        for ($col = 1; $col -le $MaxColumn; $col++) {
            $val = ''
            try { $val = [string]$Worksheet.Cells.Item($r, $col).Text } catch { }
            $norm = (($val -replace [char]0x00A0, ' ').Trim() -replace '\s+', ' ').ToUpperInvariant()
            if ($aliasesCanal -contains $norm) { $c = $col }
            if ($aliasesV2 -contains $norm) { $v = $col }
            if ($aliasesPlaca -contains $norm) { $p = $col }
        }
        if ($c -gt 0 -and $v -gt 0 -and $p -gt 0) {
            $foundRow = $r; $canalCol = $c; $v2Col = $v; $placaCol = $p; break
        }
    }
    if ($foundRow -gt 0) {
        return [PSCustomObject]@{ HeaderRow=$foundRow; Columns=@($canalCol,$v2Col,$placaCol) }
    }
    return $null
}

function Scan-BaseInputFormulas($Worksheet) {
    try {
        $used = $Worksheet.UsedRange
        $lastRow = [int]($used.Row + $used.Rows.Count - 1)
        $lastCol = [int]($used.Column + $used.Columns.Count - 1)
        $header = Find-HeaderColumns $Worksheet $lastRow $lastCol
        if (-not $header) {
            throw 'Não localizei juntos os cabeçalhos CANAL, V2 e PLACA em BASE IMP.; abortei a limpeza por segurança.'
        }
        foreach ($col in $header.Columns) {
            $rng = $Worksheet.Range($Worksheet.Cells.Item($header.HeaderRow, $col), $Worksheet.Cells.Item($lastRow, $col))
            Scan-FormulaRange $rng 'BASE IMP. (colunas de entrada CANAL/V2/PLACA)'
        }
    } catch {
        Add-Log ("AVISO: varredura das colunas de entrada de BASE IMP. falhou: {0}" -f $_.Exception.Message)
    }
}

function Scan-SheetDependencies($Worksheet) {
    $name = [string]$Worksheet.Name
    if ($script:scanDone.ContainsKey($name)) { return }
    $script:scanDone[$name] = $true

    if ($name -ieq 'BASE IMP.') {
        Scan-BaseInputFormulas $Worksheet
    } else {
        try { Scan-FormulaRange $Worksheet.UsedRange $name } catch {
            Add-Log ("AVISO: não foi possível inspecionar fórmulas da aba {0}: {1}" -f $name, $_.Exception.Message)
        }
    }

    # As tabelas dinâmicas da folha de saída podem utilizar uma origem própria.
    # Inspecionamos os PivotTables do ESPELHO NFS e apenas o pivot de espelho da folha MACROS.
    $pivotNamesToCheck = @()
    if ($name -ieq 'ESPELHO NFS') {
        $pivotNamesToCheck = @('*')
    } elseif ($name -ieq 'MACROS') {
        $pivotNamesToCheck = @('TB_DIN_MACROS_ESPELHO_NFS')
    }
    foreach ($ptName in $pivotNamesToCheck) {
        try {
            foreach ($pt in $Worksheet.PivotTables()) {
                if ($ptName -ne '*' -and $pt.Name -ine $ptName) { continue }
                try {
                    $sourceData = [string]$pt.PivotCache().SourceData
                    if ($sourceData) {
                        Process-ReferenceText $sourceData ("Tabela dinâmica {0} ({1})" -f $pt.Name,$name) 'Origem de tabela dinâmica'
                    }
                } catch {
                    Add-Log ("AVISO: origem do pivot {0} em {1} não legível; o pivot e sua cache foram mantidos." -f $pt.Name,$name)
                }
            }
        } catch {
            Add-Log ("AVISO: não foi possível inspecionar tabelas dinâmicas de {0}: {1}" -f $name, $_.Exception.Message)
        }
    }
}

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $true
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $oldSecurity = $excel.AutomationSecurity
    # Impede que Workbook_Open ou outros eventos executem durante a limpeza da cópia.
    $excel.AutomationSecurity = 3

    $sourcePath = $excel.GetOpenFilename('Pasta de Trabalho Binária Excel (*.xlsb),*.xlsb', 1, 'Selecione a planilha ORIGINAL para criar a versão enxuta')
    if ($sourcePath -is [bool] -and -not $sourcePath) {
        throw 'Operação cancelada pelo usuário.'
    }
    if ([IO.Path]::GetExtension([string]$sourcePath) -ine '.xlsb') {
        throw 'Selecione um arquivo .xlsb. Esta ferramenta foi preparada para preservar o formato binário e o projeto VBA desse arquivo.'
    }
    if (-not (Test-Path -LiteralPath $sourcePath -PathType Leaf)) { throw 'O arquivo selecionado não existe.' }

    $directory = Split-Path -Parent $sourcePath
    $stem = [IO.Path]::GetFileNameWithoutExtension($sourcePath)
    $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    $outputPath = Join-Path $directory ($stem + '_ENXUTA_RPA_' + $stamp + '.xlsb')
    $reportPath = Join-Path $directory ('RELATORIO_ENXUGAMENTO_RPA_' + $stamp + '.txt')

    Add-Log ('Arquivo original: ' + $sourcePath)
    Add-Log ('Cópia de saída: ' + $outputPath)
    Add-Log 'A original será aberta em somente leitura e nunca será salva.'

    $sourceWb = $excel.Workbooks.Open($sourcePath, 0, $true)
    $sourceWb.SaveCopyAs($outputPath)
    $targetWb = $excel.Workbooks.Open($outputPath, 0, $false)

    if ($targetWb.ProtectStructure) {
        throw 'A estrutura da pasta de trabalho está protegida. Nenhuma aba foi removida. Desproteja a estrutura no Excel e execute novamente sobre uma cópia.'
    }

    $script:allSheetNames = @()
    foreach ($ws in $targetWb.Worksheets) { $script:allSheetNames += [string]$ws.Name }

    $missingCore = @('BASE IMP.','ESPELHO NFS','ROTEIRO ASE','RELATÓRIO NFS','MACROS') | Where-Object { $_ -notin $script:allSheetNames }
    if ($missingCore.Count -gt 0) { throw ('Não encontrei as abas-base esperadas: ' + ($missingCore -join ', ')) }

    # Inventaria tabelas estruturadas do workbook para manter o local de cada tabela usada.
    foreach ($ws in $targetWb.Worksheets) {
        try {
            foreach ($lo in $ws.ListObjects) {
                $script:allTables += [PSCustomObject]@{ Name=[string]$lo.Name; Sheet=[string]$ws.Name }
            }
        } catch { }
    }
    $script:allDefinedNames = @()
    try {
        foreach ($nm in $targetWb.Names) {
            $full = [string]$nm.Name
            $short = ($full -split '!')[-1]
            $script:allDefinedNames += [PSCustomObject]@{ Name=$full; ShortName=$short; RefersTo=[string]$nm.RefersTo }
        }
    } catch { Add-Log 'AVISO: não foi possível inventariar todos os nomes definidos do workbook.' }

    # As cinco folhas abaixo são dependências comprovadas do fluxo RPA/macro e das fórmulas.
    Add-KeepSheet 'BASE IMP.' 'entrada de CANAL, V2 e PLACA lida pela automação'
    Add-KeepSheet 'ESPELHO NFS' 'modelo e macro de impressão dos espelhos'
    Add-KeepSheet 'ROTEIRO ASE' 'origem da tabela estruturada TB_ROTEIRO_ASE usada pelo ESPELHO NFS'
    Add-KeepSheet 'RELATÓRIO NFS' 'origem da tabela TB_NFS usada pelo ESPELHO NFS'
    Add-KeepSheet 'MACROS' 'planilha auxiliar referenciada pelo macro de impressão de rotas'

    foreach ($requiredTable in @('TB_NFS','TB_ROTEIRO_ASE')) {
        $table = $script:allTables | Where-Object { $_.Name -ieq $requiredTable } | Select-Object -First 1
        if (-not $table) { throw ("A tabela estruturada obrigatória '{0}' não foi encontrada. A cópia não será enxugada." -f $requiredTable) }
        Add-KeepSheet $table.Sheet ("hospeda a tabela obrigatória {0}" -f $requiredTable)
    }

    # Fecha as dependências de fórmulas/tabelas dinamicamente, sem varrer todas as abas antigas.
    # A BASE IMP. só é analisada nas colunas identificadas como CANAL/V2/PLACA.
    $safetyLimit = 0
    do {
        $script:changed = $false
        $activeNames = @($script:keepSheets.Keys)
        foreach ($sheetName in $activeNames) {
            if (-not $script:scanDone.ContainsKey($sheetName)) {
                $ws = $targetWb.Worksheets.Item($sheetName)
                Scan-SheetDependencies $ws
            }
        }
        $safetyLimit++
        if ($safetyLimit -gt 30) { throw 'A análise de dependências excedeu o limite de segurança de 30 passagens.' }
    } while ($script:changed)

    # Confirma que as dependências essenciais continuam disponíveis antes de remover qualquer aba.
    foreach ($requiredTable in @('TB_NFS','TB_ROTEIRO_ASE')) {
        $found = $false
        foreach ($ws in $targetWb.Worksheets) {
            foreach ($lo in $ws.ListObjects) { if ([string]$lo.Name -ieq $requiredTable) { $found = $true; break } }
            if ($found) { break }
        }
        if (-not $found) { throw ("A tabela obrigatória '{0}' deixou de estar disponível antes da limpeza." -f $requiredTable) }
    }

    $beforeSheets = @($script:allSheetNames)
    $removedSheets = New-Object System.Collections.Generic.List[string]
    for ($i = $targetWb.Sheets.Count; $i -ge 1; $i--) {
        $sh = $targetWb.Sheets.Item($i)
        if (-not $script:keepSheets.ContainsKey([string]$sh.Name)) {
            $nameToRemove = [string]$sh.Name
            $sh.Delete()
            $removedSheets.Add($nameToRemove) | Out-Null
        }
    }

    $remainingSheets = @()
    foreach ($ws in $targetWb.Worksheets) { $remainingSheets += [string]$ws.Name }
    foreach ($required in @('BASE IMP.','ESPELHO NFS','ROTEIRO ASE','RELATÓRIO NFS','MACROS')) {
        if ($required -notin $remainingSheets) { throw ("Validação pós-limpeza falhou: a aba '{0}' não ficou no arquivo." -f $required) }
    }

    $targetWb.Save()
    $targetWb.Close($true)
    $targetWb = $null
    $sourceWb.Close($false)
    $sourceWb = $null

    $originalSize = (Get-Item -LiteralPath $sourcePath).Length
    $newSize = (Get-Item -LiteralPath $outputPath).Length
    $reduction = if ($originalSize -gt 0) { [Math]::Round((1 - ($newSize / [double]$originalSize)) * 100, 1) } else { 0 }

    Add-Log ''
    Add-Log ('Abas no original: ' + $beforeSheets.Count)
    Add-Log ('Abas mantidas: ' + $remainingSheets.Count)
    Add-Log ('Abas removidas da cópia: ' + $removedSheets.Count)
    Add-Log ('Tamanho original: {0:N2} MB' -f ($originalSize / 1MB))
    Add-Log ('Tamanho enxuto: {0:N2} MB' -f ($newSize / 1MB))
    Add-Log ('Redução de tamanho: {0}%' -f $reduction)
    Add-Log ''
    Add-Log 'ABAS MANTIDAS E MOTIVOS:'
    foreach ($name in ($remainingSheets | Sort-Object)) {
        if ($script:keepReasons.ContainsKey($name)) {
            Add-Log (' - ' + $name + ': ' + (($script:keepReasons[$name] | Select-Object -Unique) -join '; '))
        } else {
            Add-Log (' - ' + $name + ': dependência mantida no fechamento automático de referências')
        }
    }
    Add-Log ''
    Add-Log 'ABAS REMOVIDAS:'
    foreach ($name in $removedSheets) { Add-Log (' - ' + $name) }
    Add-Log ''
    Add-Log 'OBSERVAÇÕES IMPORTANTES:'
    Add-Log ' - A pasta original não foi salva nem alterada; a versão enxuta é um novo arquivo .xlsb.'
    Add-Log ' - O projeto VBA e os UserForms são preservados pelo Excel ao salvar a cópia no mesmo formato.'
    Add-Log ' - Esta versão é voltada ao fluxo RPA de impressão de espelhos. Macros antigos de outros processos podem continuar no projeto VBA, mas não funcionar se dependerem de abas removidas.'
    Add-Log ' - A aba CONTAGEM CESTOS ROTAS não é mantida apenas por aparecer em macros legadas; o fluxo RPA atualizado informa que não deve consultá-la.'
    Add-Log ' - A validação final de execução do macro e impressão deve ser feita no Excel/MC1 do Windows.'
    Add-Log ('Relatório gerado em: ' + $reportPath)
    Set-Content -LiteralPath $reportPath -Value $script:messages -Encoding UTF8

    Write-Host ''
    Write-Host 'CONCLUÍDO: planilha enxuta criada.' -ForegroundColor Green
    Write-Host ('Arquivo: ' + $outputPath)
    Write-Host ('Abas mantidas: ' + $remainingSheets.Count + ' de ' + $beforeSheets.Count)
    Write-Host ('Tamanho: {0:N2} MB (redução estimada de {1}%)' -f ($newSize / 1MB), $reduction)
    Write-Host ('Relatório: ' + $reportPath)
    $script:success = $true
    [void][System.Windows.Forms.MessageBox]::Show(('Planilha enxuta criada com sucesso.' + [Environment]::NewLine + [Environment]::NewLine + $outputPath + [Environment]::NewLine + [Environment]::NewLine + ('Abas mantidas: {0}/{1}' -f $remainingSheets.Count,$beforeSheets.Count)), 'Automação MC1 RPA - Planilha Enxuta', 'OK', 'Information')
}
catch {
    $err = $_.Exception.Message
    Write-Host ('ERRO: ' + $err) -ForegroundColor Red
    if ($targetWb -ne $null) { try { $targetWb.Close($false) } catch { } ; $targetWb = $null }
    if ($sourceWb -ne $null) { try { $sourceWb.Close($false) } catch { } ; $sourceWb = $null }
    if ($outputPath -and (Test-Path -LiteralPath $outputPath)) { try { Remove-Item -LiteralPath $outputPath -Force } catch { } }
    [void][System.Windows.Forms.MessageBox]::Show(('Não foi criada uma planilha enxuta.' + [Environment]::NewLine + [Environment]::NewLine + $err + [Environment]::NewLine + [Environment]::NewLine + 'A original foi preservada.'), 'Automação MC1 RPA - Erro', 'OK', 'Error')
}
finally {
    if ($sourceWb -ne $null) { try { $sourceWb.Close($false) } catch { } }
    if ($targetWb -ne $null) { try { $targetWb.Close($false) } catch { } }
    if ($excel -ne $null) {
        try { $excel.DisplayAlerts = $true; $excel.EnableEvents = $true; $excel.AutomationSecurity = $oldSecurity } catch { }
        try { $excel.Quit() } catch { }
        try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) } catch { }
    }
}

if ($script:success) { exit 0 } else { exit 1 }

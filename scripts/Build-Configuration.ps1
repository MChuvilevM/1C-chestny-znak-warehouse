#requires -Version 5.1
param(
    [string]$PlatformExe = $env:ONEC_PLATFORM_BIN,
    [string]$RepositoryRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
)
$ErrorActionPreference = "Stop"
Set-StrictMode -Version Latest

function Invoke-OneC([string[]]$Arguments, [string]$LogPath) {
    & $script:PlatformExe @Arguments 2>&1 | Tee-Object -FilePath $LogPath
    if ($LASTEXITCODE -ne 0) { throw "Команда 1С завершилась с ошибкой. См. $LogPath" }
}

function Find-Platform {
    if ($PlatformExe) {
        if (-not (Test-Path -LiteralPath $PlatformExe -PathType Leaf)) { throw "Не найден 1cv8.exe: $PlatformExe" }
        return (Resolve-Path -LiteralPath $PlatformExe).Path
    }
    $roots = @((Join-Path $env:ProgramFiles "1cv8"),(Join-Path ${env:ProgramFiles(x86)} "1cv8")) | Where-Object { Test-Path $_ }
    $files = foreach ($root in $roots) { Get-ChildItem $root -Filter 1cv8.exe -Recurse -File -ErrorAction SilentlyContinue }
    $found = $files | Sort-Object { [version]$_.Directory.Parent.Name } -Descending | Select-Object -First 1
    if (-not $found) { throw "Установите 1С:Предприятие 8.3.27 или задайте ONEC_PLATFORM_BIN." }
    return $found.FullName
}

function Resolve-DumpFile([string]$Root, [string]$Suffix) {
    $tail = $Suffix.Replace("/", "\")
    $hits = Get-ChildItem $Root -Recurse -File | Where-Object {
        $_.FullName.Replace("/", "\").EndsWith("\" + $tail, [System.StringComparison]::OrdinalIgnoreCase)
    }
    if (@($hits).Count -ne 1) { throw "Не найден однозначный файл $Suffix (найдено: $(@($hits).Count))." }
    return $hits[0].FullName
}

function Copy-Module([string]$Source, [string]$Target, [string]$DumpRoot) {
    $sourcePath = Join-Path $RepositoryRoot $Source
    if (-not (Test-Path -LiteralPath $sourcePath -PathType Leaf)) { throw "Нет файла $Source" }
    Copy-Item -LiteralPath $sourcePath -Destination (Resolve-DumpFile $DumpRoot $Target) -Force
}

function Set-ReportQuery([string]$DumpRoot) {
    $sourcePath = Join-Path $RepositoryRoot "Конфигурация\Отчеты\ОстаткиИКодыМаркировки\ЗапросСКД.query"
    $reportRoot = Join-Path $DumpRoot "Reports\ОстаткиИКодыМаркировки"
    if (-not (Test-Path -LiteralPath $sourcePath -PathType Leaf)) { throw "Нет запроса СКД: $sourcePath" }
    $queryText = Get-Content -LiteralPath $sourcePath -Raw -Encoding UTF8
    $updatedFiles = @()
    foreach ($xmlFile in Get-ChildItem $reportRoot -Filter "*.xml" -Recurse -File) {
        $xml = New-Object System.Xml.XmlDocument
        $xml.PreserveWhitespace = $true
        try { $xml.Load($xmlFile.FullName) } catch { continue }
        $nodes = $xml.SelectNodes("//*[local-name()='query']")
        if ($nodes.Count -gt 0) {
            foreach ($node in $nodes) { $node.InnerText = $queryText }
            $xml.Save($xmlFile.FullName)
            $updatedFiles += $xmlFile.FullName
        }
    }
    if (@($updatedFiles | Select-Object -Unique).Count -ne 1) {
        throw "Не удалось однозначно обновить текст запроса СКД."
    }
}

$script:PlatformExe = Find-Platform
$releasePath = Join-Path $RepositoryRoot "Release\UchetMarkirovki.cf"
if (-not (Test-Path -LiteralPath $releasePath -PathType Leaf)) { throw "Не найден базовый CF: $releasePath" }

$work = Join-Path $env:TEMP ("warehouse-cf-" + [guid]::NewGuid().ToString("N"))
$db = Join-Path $work "db"
$dump = Join-Path $work "dump"
$logs = Join-Path $work "logs"
$outputCf = Join-Path $work "UchetMarkirovki.cf"
New-Item -ItemType Directory -Path $work,$logs -Force | Out-Null

try {
    $createResult = Join-Path $logs "create-result.txt"
    Invoke-OneC @("CREATEINFOBASE",('File="' + $db + '"'),"/UseTemplate",$releasePath,"/L","ru","/DumpResult",$createResult) (Join-Path $logs "create.log")
    if ((Get-Content $createResult -Raw).Trim() -ne "0") { throw "Не удалось создать временную базу из текущего CF." }

    Invoke-OneC @("DESIGNER","/F",$db,"/DumpConfigToFiles",$dump,"-Format","Hierarchical","/Out",(Join-Path $logs "dump.log")) (Join-Path $logs "dump.log")

    $mappings = @(
        @("Конфигурация\Документы\ПоступлениеТоваров\МодульОбъекта.bsl","Documents/ПоступлениеТоваров/Ext/ObjectModule.bsl"),
        @("Конфигурация\Документы\РеализацияТоваров\МодульОбъекта.bsl","Documents/РеализацияТоваров/Ext/ObjectModule.bsl"),
        @("Конфигурация\Документы\РеализацияТоваров\Формы\ФормаДокумента\Модуль.bsl","Documents/РеализацияТоваров/Forms/ФормаДокумента/Ext/Form/Module.bsl"),
        @("Конфигурация\Обработки\ПроверкаКодовМаркировки\Формы\Форма\Модуль.bsl","DataProcessors/ПроверкаКодовМаркировки/Forms/Форма/Ext/Form/Module.bsl"),
        @("Конфигурация\Обработки\ВыгрузкаВБухгалтериюБСП\МодульОбъекта.bsl","DataProcessors/ВыгрузкаВБухгалтериюБСП/Ext/ObjectModule.bsl"),
        @("Конфигурация\Обработки\ВыгрузкаВБухгалтериюБСП\Форма.bsl","DataProcessors/ВыгрузкаВБухгалтериюБСП/Forms/Форма/Ext/Form/Module.bsl"),
        @("Конфигурация\ОбщиеМодули\ЧЗ_ИнтеграцияTrueAPI\Модуль.bsl","CommonModules/ЧЗ_ИнтеграцияTrueAPI/Ext/Module.bsl"),
        @("Конфигурация\ОбщиеМодули\ЧЗ_Криптография\Модуль.bsl","CommonModules/ЧЗ_Криптография/Ext/Module.bsl"),
        @("Конфигурация\HTTPСервисы\ЧЗ_ЗаглушкаTrueAPI\Модуль.bsl","HTTPServices/ЧЗ_ЗаглушкаTrueAPI/Ext/Module.bsl")
    )
    foreach ($mapping in $mappings) { Copy-Module $mapping[0] $mapping[1] $dump }
    Set-ReportQuery $dump

    Invoke-OneC @("DESIGNER","/F",$db,"/LoadConfigFromFiles",$dump,"/Out",(Join-Path $logs "load.log")) (Join-Path $logs "load.log")
    Invoke-OneC @("DESIGNER","/F",$db,"/UpdateDBCfg","/Out",(Join-Path $logs "update-db.log")) (Join-Path $logs "update-db.log")
    Invoke-OneC @("DESIGNER","/F",$db,"/DumpCfg",$outputCf,"/Out",(Join-Path $logs "dump-cf.log")) (Join-Path $logs "dump-cf.log")
    if (-not (Test-Path $outputCf -PathType Leaf) -or (Get-Item $outputCf).Length -lt 1024) { throw "Итоговый CF не создан." }

    $verifyDb = Join-Path $work "verify"
    $verifyResult = Join-Path $logs "verify-result.txt"
    Invoke-OneC @("CREATEINFOBASE",('File="' + $verifyDb + '"'),"/UseTemplate",$outputCf,"/L","ru","/DumpResult",$verifyResult) (Join-Path $logs "verify.log")
    if ((Get-Content $verifyResult -Raw).Trim() -ne "0") { throw "Итоговый CF не прошёл повторную загрузку платформой." }

    Copy-Item -LiteralPath $outputCf -Destination $releasePath -Force
    Write-Host "CF собран и проверен: $releasePath" -ForegroundColor Green
}
finally {
    if (Test-Path $work) { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue }
}

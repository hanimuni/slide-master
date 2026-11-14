param([Parameter(Mandatory)][string]$Script, [string]$Root = $PSScriptRoot)
$ErrorActionPreference = 'Stop'
$code = [IO.File]::ReadAllText((Join-Path $Root $Script), [Text.Encoding]::UTF8)
$sb = [scriptblock]::Create($code)
& $sb -Root $Root

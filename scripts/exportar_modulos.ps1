# Exporta os modulos VBA de Sistema_Gestao_Frota.xlsm para a pasta codigo_vba (para versionar e ler no GitHub).
# Requer no Excel: Arquivo > Opcoes > Central de Confiabilidade > Configuracoes de Macro >
#                  "Confiar no acesso ao modelo de objeto do projeto do VBA".
# Uso: powershell -ExecutionPolicy Bypass -File scripts\exportar_modulos.ps1
$ErrorActionPreference = "Stop"
$raiz = Split-Path -Parent $PSScriptRoot
$planilha = Join-Path $raiz 'Sistema_Gestao_Frota.xlsm'
$destino = Join-Path $raiz 'codigo_vba'
New-Item -ItemType Directory -Force $destino | Out-Null

$xl = New-Object -ComObject Excel.Application
try {
    $xl.Visible = $false; $xl.DisplayAlerts = $false
    $xl.AutomationSecurity = 3      # abre sem rodar macros
    $wb = $xl.Workbooks.Open($planilha, 0, $true)
    foreach ($c in $wb.VBProject.VBComponents) {
        if ($c.Type -eq 1) {          # modulos padrao (.bas)
            $c.Export((Join-Path $destino "$($c.Name).bas"))
            "exportado: $($c.Name).bas ($($c.CodeModule.CountOfLines) linhas)"
        }
    }
    $wb.Close($false)
} finally {
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}

<# =====================================================================
 Script:  criar-vms.ps1
 Objetivo: Provisionar VMs no Hyper-V (HML/PROD) com IDs rápidos
 Compatível: Windows PowerShell 5.1
 ====================================================================== #>

[CmdletBinding()]
param(
  [Parameter(Mandatory=$false)]
  [Alias('Shop','Name')]
  [string]$ShopName,

  [Parameter(Mandatory=$false)]
  [ValidateSet('b2c','b2b','hub')]
  [string]$Product,

  [Parameter(Mandatory=$false)]
  [ValidateSet('prod','hml')]
  [string]$Environment,

  # se ligado, nunca pergunta: faltou param => erro
  [switch]$NoPrompt
)

# ==========================
# Configuração / Constantes
# ==========================
$ErrorActionPreference = 'Stop'

# Hosts por ambiente
$HMLHost        = 'hv-example-01'     # HML
$PRODCreateHost = 'hv-example-02'     # onde cria PROD
$PRODHosts      = @(
  'hv-example-02','hv-example-03','hv-example-04','hv-example-05',
  'hv-example-06','hv-example-07','hv-example-08','hv-example-09',
  'hv-example-10','hv-example-11','hv-example-12','hv-example-13','hv-example-14'
)

# Shares base (atenção: F$ SOMENTE no 01; demais C$)
$SrcRoot_ProdC = '\\hv-example-02\c$'  # origem dos templates
$DstRoot_HmlF  = '\\hv-example-01\f$'  # destino HML
$DstRoot_ProdC = '\\hv-example-02\c$'  # destino PROD (no 02)

# Discos-base (origem no hv-example-02)
$Base_App  = '\ClusterStorage\Volume1\templates-lojas\template-app.vhdx'
$Base_DB   = '\ClusterStorage\Volume1\templates-lojas\template-db-mysql8.vhdx'
$Base_Node = '\ClusterStorage\Volume1\templates-lojas\template-node.vhdx'

# Volumes destino (pastas das VMs em PROD)
$Vol_App_Prod  = '\ClusterStorage\Volume2'
$Vol_DB_Prod   = '\ClusterStorage\Volume1'
$Vol_Node_Prod = '\ClusterStorage\Volume2'
# Em HML usamos \\hv-example-01\f$\{ID-nome}\*.vhdx e no host local F:\{ID-nome}\*.vhdx

# Rede
$VSwitch = 'NicTeam_WMS'
$HMLVlan = 20  # VLAN 20 SOMENTE em HML

# ===== Memória por ambiente/tier (MB) =====
function Get-MemoryMB {
  param([string]$EnvKey,[string]$Tier) # Tier: app|db|node
  if ($EnvKey -eq 'HML') {
    if ($Tier -eq 'app')  { return 2048 }
    if ($Tier -eq 'node') { return 2048 }
    if ($Tier -eq 'db')   { return 4048 }
  } else {
    if ($Tier -eq 'app')  { return 5120 }
    if ($Tier -eq 'node') { return 5120 }
    if ($Tier -eq 'db')   { return 8192 }
  }
  return 4096
}

# =============
# Utilidades
# =============
function Is-Admin {
  $id = [Security.Principal.WindowsIdentity]::GetCurrent()
  $p  = New-Object Security.Principal.WindowsPrincipal($id)
  return $p.IsInRole([Security.Principal.WindowsBuiltinRole]::Administrator)
}

# Se os 3 parâmetros vierem preenchidos, ativamos NoPrompt automaticamente
if (-not [string]::IsNullOrWhiteSpace($ShopName) -and
    -not [string]::IsNullOrWhiteSpace($Product)  -and
    -not [string]::IsNullOrWhiteSpace($Environment)) {
  $NoPrompt = $true
}

# Elevação com repasse de parâmetros e -NoExit (janela permanece)
function Ensure-Admin {
  if (-not (Is-Admin)) {
    Write-Host 'Elevando para administrador...' -ForegroundColor Yellow
    $argsList = @(
      '-NoProfile','-ExecutionPolicy','Bypass','-NoExit',
      '-File', $PSCommandPath
    )
    if (-not [string]::IsNullOrWhiteSpace($ShopName))    { $argsList += @('-ShopName',    $ShopName) }
    if (-not [string]::IsNullOrWhiteSpace($Product))     { $argsList += @('-Product',     $Product) }
    if (-not [string]::IsNullOrWhiteSpace($Environment)) { $argsList += @('-Environment', $Environment) }
    if ($NoPrompt) { $argsList += '-NoPrompt' }

    foreach ($kv in $PSBoundParameters.GetEnumerator()) {
      $name = "$($kv.Key)".ToLower()
      if ($name -in @('shopname','product','environment','noprompt')) { continue }
      $argsList += "-$($kv.Key)"
      if ($kv.Value -isnot [switch]) { $argsList += "$($kv.Value)" }
    }

    Start-Process -FilePath 'powershell.exe' -Verb runas -ArgumentList $argsList -WindowStyle Normal | Out-Null
    Write-Host '➡ Uma nova janela ELEVADA foi aberta.' -ForegroundColor Yellow
    exit
  }
}

function Log([string]$msg) {
  $ts = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
  Write-Host ("{0} - {1}" -f $ts,$msg)
}

function Pause-End([string]$label='Pressione Enter para fechar esta janela...') {
  Write-Host ''
  Read-Host $label | Out-Null
}

# Pede valor se faltar e NoPrompt não estiver ligado
function Require-OrPrompt {
  param(
    [string]$Current,
    [string]$Prompt,
    [ValidateSet('shop','product','environment')]
    [string]$Kind
  )
  if ($NoPrompt) {
    if ([string]::IsNullOrWhiteSpace($Current)) {
      throw ("Parâmetro obrigatório ausente (-{0}) com -NoPrompt." -f $Kind)
    }
    return $Current
  }
  if ([string]::IsNullOrWhiteSpace($Current)) {
    $val = Read-Host $Prompt
  } else {
    $val = $Current
  }
  if ($Kind -eq 'product') {
    $val = ($val + '').ToLower()
    if (@('b2c','b2b','hub') -notcontains $val) { throw 'Tipo de produto inválido. Use b2c, b2b ou hub.' }
  }
  if ($Kind -eq 'environment') {
    $val = ($val + '').ToLower()
    if (@('prod','hml') -notcontains $val) { throw 'Ambiente inválido. Use prod ou hml.' }
  }
  return $val
}

# ==========
# Inventário rápido de IDs
# ==========
function Get-UsedIdsFromHost {
  param([string]$ComputerName)
  $names = Invoke-Command -ComputerName $ComputerName -ScriptBlock {
    Get-VM -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Name
  }
  $used = New-Object System.Collections.Generic.HashSet[int]
  foreach ($n in $names) {
    if ($null -ne $n) {
      if ($n -match '^\s*(\d+)\s*-') {
        [void]$used.Add([int]$matches[1])
      }
    }
  }
  return $used
}

function Get-NextFreeIds {
  param(
    [int]$StartFrom,
    [int]$HowMany,
    [System.Collections.Generic.HashSet[int]]$Used
  )
  $result = @()
  $id = [int]$StartFrom
  while ($result.Count -lt $HowMany) {
    if (-not $Used.Contains($id)) { $result += $id }
    $id++
  }
  return $result
}

# ==========
# Helpers SMB e cópia (Robocopy + rename)
# ==========
function Get-SmbRoot {
  param([string]$Path)
  if ($Path -match '^[A-Za-z]:') { return ($Path.Substring(0,3)) }
  if ($Path -match '^\\\\[^\\]+\\[^\\]+') { return $matches[0] }
  return $Path
}

function Test-SmbPath {
  param([string]$PathRoot)
  try {
    if ($PathRoot -match '^[A-Za-z]:\\?$') {
      return (Test-Path -Path $PathRoot)
    } else {
      return (Test-Path -Path ($PathRoot + '\'))
    }
  } catch { return $false }
}

function Copy-BaseThenRename {
  param(
    [string]$SrcUNC,
    [string]$DstUNC
  )
  $srcDir   = Split-Path -Path $SrcUNC -Parent
  $srcLeaf  = Split-Path -Path $SrcUNC -Leaf
  $dstDir   = Split-Path -Path $DstUNC -Parent
  $dstLeaf  = Split-Path -Path $DstUNC -Leaf
  $copied   = Join-Path $dstDir $srcLeaf

  if (-not (Test-Path -LiteralPath $dstDir)) {
    New-Item -ItemType Directory -Path $dstDir -Force | Out-Null
  }

  $null = & robocopy $srcDir $dstDir $srcLeaf /COPY:DAT /R:2 /W:2 /NFL /NDL /NP /NJH /NJS
  if (-not (Test-Path -LiteralPath $copied)) {
    throw ("Robocopy não copiou o arquivo base para: {0}" -f $copied)
  }

  if ($srcLeaf -ne $dstLeaf) {
    Rename-Item -LiteralPath $copied -NewName $dstLeaf -Force
  }

  if (-not (Test-Path -LiteralPath $DstUNC)) {
    throw ("Arquivo final não encontrado após rename: {0}" -f $DstUNC)
  }
}

# ==========
# Criação de VM remota (Gen1)
# ==========
function New-VMRemote {
  param(
    [string]$TargetHostName,
    [string]$VmName,
    [int]$CpuCount,
    [int]$MemoryMB,
    [string]$VSwitchName,
    [string]$VhdLocalFullPath,
    [string]$VmFolderLocal,
    [string]$EnvKey
  )

  Log ("=== Criando VM Gen1: {0} em {1} ===" -f $VmName,$TargetHostName)

  Invoke-Command -ComputerName $TargetHostName -ScriptBlock {
    param($VmName,$CpuCount,$MemoryMB,$VSwitchName,$VhdLocalFullPath,$VmFolderLocal,$EnvKey,$HMLVlan)

    if (-not (Test-Path -LiteralPath $VmFolderLocal)) {
      New-Item -ItemType Directory -Path $VmFolderLocal -Force | Out-Null
    }

    New-VM -Name $VmName -MemoryStartupBytes ($MemoryMB*1MB) -Generation 1 -VHDPath $VhdLocalFullPath -Path $VmFolderLocal -SwitchName $VSwitchName | Out-Null
    Set-VMProcessor -VMName $VmName -Count $CpuCount
    Enable-VMIntegrationService -VMName $VmName -Name 'Guest Service Interface' | Out-Null

    $adapters = Get-VMNetworkAdapter -VMName $VmName
    foreach ($ad in $adapters) {
      Set-VMNetworkAdapter -VMName $VmName -Name $ad.Name -VmqWeight 0
    }

    if ($EnvKey -eq 'HML') {
      Set-VMNetworkAdapterVlan -VMName $VmName -Access -VlanId $HMLVlan
    } else {
      Set-VMNetworkAdapterVlan -VMName $VmName -Untagged
    }

    Start-VM -Name $VmName | Out-Null
  } -ArgumentList $VmName,$CpuCount,$MemoryMB,$VSwitchName,$VhdLocalFullPath,$VmFolderLocal,$EnvKey,$HMLVlan

  Log ("VM criada em {0}: {1}" -f $TargetHostName,$VmName)
}

# =============
# MAIN
# =============
try {
  Ensure-Admin

  # Entrada (sem prompt se -NoPrompt ou se os 3 params já vierem)
  $ShopName    = Require-OrPrompt -Current $ShopName    -Prompt 'Pergunta 1: Qual é o shopname? (ex.: sanremo-hml, teste)' -Kind shop
  $Product     = Require-OrPrompt -Current $Product     -Prompt 'Pergunta 2: Qual é o tipo de produto? (b2c, b2b, hub)'   -Kind product
  $Environment = Require-OrPrompt -Current $Environment -Prompt 'Pergunta 3: Ambiente é PROD ou HML?'                     -Kind environment

  # Normaliza
  $Product     = $Product.ToLower()
  $Environment = $Environment.ToLower()

  $EnvKey = 'PROD'
  if ($Environment -match '^hml') { $EnvKey = 'HML' }

  # Host destino (onde a VM será criada/anexada)
  $TargetHost = $PRODCreateHost
  if ($EnvKey -eq 'HML') { $TargetHost = $HMLHost }

  # Quantidade de VMs por produto
  $NeedNode = $false
  if ($Product -eq 'b2c') { $NeedNode = $true }
  $VmCountNeeded = 2
  if ($NeedNode) { $VmCountNeeded = 3 }

  # Inventário rápido de IDs (somente a(s) máquina(s) necessárias)
  $HostsToCheck = @()
  if ($EnvKey -eq 'HML') {
    $HostsToCheck = @($HMLHost)
    Log ("Inventário (HML): {0}." -f $HMLHost)
  } else {
    $HostsToCheck = $PRODHosts
    Log 'Inventário (PROD): hv-example-02..14.'
  }

  $UsedIds = New-Object System.Collections.Generic.HashSet[int]
  $done  = 0
  $total = $HostsToCheck.Count
  foreach ($hn in $HostsToCheck) {
    $done = $done + 1
    Write-Progress -Activity 'Inventário de IDs' -Status ("Consultando {0} ({1}/{2})" -f $hn,$done,$total) -PercentComplete ([math]::Floor(($done/$total)*100))
    try {
      $u = Get-UsedIdsFromHost -ComputerName $hn
      foreach ($id in $u) { [void]$UsedIds.Add($id) }
    } catch {
      Log ("Falha no inventário de {0}: {1}" -f $hn,$_.Exception.Message)
    }
  }
  Write-Progress -Activity 'Inventário de IDs' -Completed

  # Determina IDs
  $StartId = 120
  if ($EnvKey -eq 'HML') { $StartId = 251 }
  $NextIds = Get-NextFreeIds -StartFrom $StartId -HowMany $VmCountNeeded -Used $UsedIds
  if ($NextIds.Count -lt $VmCountNeeded) { throw 'Não foi possível alocar IDs livres suficientes.' }

  # Monta definição das VMs (nome, caminhos UNC e locais)
  $VMs = @()

  # ---- APP ----
  $IdApp     = $NextIds[0]
  $VmNameApp = ("{0} - {1}.{2}.app.wms.host" -f $IdApp,$Product,$ShopName)
  $MemApp    = Get-MemoryMB -EnvKey $EnvKey -Tier 'app'
  if ($EnvKey -eq 'HML') {
    $SrcAppUNC       = $SrcRoot_ProdC + $Base_App
    $DstFolderAppUNC = $DstRoot_HmlF + "\" + ("{0}-{1}.{2}.app.wms.host" -f $IdApp,$Product,$ShopName)
    $DstVhdAppUNC    = $DstFolderAppUNC + "\" + ("{0}.{1}.app.wms.host.vhdx" -f $Product,$ShopName)
    $LocalVhdApp     = "F:\{0}-{1}.{2}.app.wms.host\{1}.{2}.app.wms.host.vhdx" -f $IdApp,$Product,$ShopName
  } else {
    $SrcAppUNC       = $SrcRoot_ProdC + $Base_App
    $DstFolderAppUNC = $DstRoot_ProdC + $Vol_App_Prod + "\" + ("{0}-{1}.{2}.app.wms.host" -f $IdApp,$Product,$ShopName)
    $DstVhdAppUNC    = $DstFolderAppUNC + "\" + ("{0}.{1}.app.wms.host.vhdx" -f $Product,$ShopName)
    $LocalVhdApp     = "C:\ClusterStorage\Volume2\{0}-{1}.{2}.app.wms.host\{1}.{2}.app.wms.host.vhdx" -f $IdApp,$Product,$ShopName
  }
  $VMs += [pscustomobject]@{
    Tier='app'; Id=$IdApp; Name=$VmNameApp; Cpu=4; MemMB=$MemApp;
    SrcUNC=$SrcAppUNC; DstFolderUNC=$DstFolderAppUNC; DstVhdUNC=$DstVhdAppUNC;
    TargetHost=$TargetHost; LocalVhd=$LocalVhdApp
  }

  # ---- DB ----
  $IdDb      = $NextIds[1]
  $VmNameDb  = ("{0} - {1}.{2}.db.wms.host" -f $IdDb,$Product,$ShopName)
  $MemDb     = Get-MemoryMB -EnvKey $EnvKey -Tier 'db'
  if ($EnvKey -eq 'HML') {
    $SrcDbUNC       = $SrcRoot_ProdC + $Base_DB
    $DstFolderDbUNC = $DstRoot_HmlF + "\" + ("{0}-{1}.{2}.db.wms.host" -f $IdDb,$Product,$ShopName)
    $DstVhdDbUNC    = $DstFolderDbUNC + "\" + ("{0}.{1}.db.wms.host.vhdx" -f $Product,$ShopName)
    $LocalVhdDb     = "F:\{0}-{1}.{2}.db.wms.host\{1}.{2}.db.wms.host.vhdx" -f $IdDb,$Product,$ShopName
  } else {
    $SrcDbUNC       = $SrcRoot_ProdC + $Base_DB
    $DstFolderDbUNC = $DstRoot_ProdC + $Vol_DB_Prod + "\" + ("{0}-{1}.{2}.db.wms.host" -f $IdDb,$Product,$ShopName)
    $DstVhdDbUNC    = $DstFolderDbUNC + "\" + ("{0}.{1}.db.wms.host.vhdx" -f $Product,$ShopName)
    $LocalVhdDb     = "C:\ClusterStorage\Volume1\{0}-{1}.{2}.db.wms.host\{1}.{2}.db.wms.host.vhdx" -f $IdDb,$Product,$ShopName
  }
  $VMs += [pscustomobject]@{
    Tier='db'; Id=$IdDb; Name=$VmNameDb; Cpu=4; MemMB=$MemDb;
    SrcUNC=$SrcDbUNC; DstFolderUNC=$DstFolderDbUNC; DstVhdUNC=$DstVhdDbUNC;
    TargetHost=$TargetHost; LocalVhd=$LocalVhdDb
  }

  # ---- NODE (apenas B2C) ----
  if ($Product -eq 'b2c') {
    $IdNode      = $NextIds[2]
    $VmNameNode  = ("{0} - {1}.{2}.node.wms.host" -f $IdNode,$Product,$ShopName)
    $MemNode     = Get-MemoryMB -EnvKey $EnvKey -Tier 'node'

    if ($EnvKey -eq 'HML') {
      $SrcNodeUNC       = $SrcRoot_ProdC + $Base_Node
      $DstFolderNodeUNC = $DstRoot_HmlF + "\" + ("{0}-{1}.{2}.node.wms.host" -f $IdNode,$Product,$ShopName)
      $DstVhdNodeUNC    = $DstFolderNodeUNC + "\" + ("{0}.{1}.node.wms.host.vhdx" -f $Product,$ShopName)
      $LocalVhdNode     = "F:\{0}-{1}.{2}.node.wms.host\{1}.{2}.node.wms.host.vhdx" -f $IdNode,$Product,$ShopName
    } else {
      $SrcNodeUNC       = $SrcRoot_ProdC + $Base_Node
      $DstFolderNodeUNC = $DstRoot_ProdC + $Vol_Node_Prod + "\" + ("{0}-{1}.{2}.node.wms.host" -f $IdNode,$Product,$ShopName)
      $DstVhdNodeUNC    = $DstFolderNodeUNC + "\" + ("{0}.{1}.node.wms.host.vhdx" -f $Product,$ShopName)
      $LocalVhdNode     = "C:\ClusterStorage\Volume2\{0}-{1}.{2}.node.wms.host\{1}.{2}.node.wms.host.vhdx" -f $IdNode,$Product,$ShopName
    }
    $VMs += [pscustomobject]@{
      Tier='node'; Id=$IdNode; Name=$VmNameNode; Cpu=4; MemMB=$MemNode;
      SrcUNC=$SrcNodeUNC; DstFolderUNC=$DstFolderNodeUNC; DstVhdUNC=$DstVhdNodeUNC;
      TargetHost=$TargetHost; LocalVhd=$LocalVhdNode
    }
  }

  Write-Host '==== PRÉ-VISUALIZAÇÃO ====' -ForegroundColor Cyan
  Write-Host ('Ambiente.....: {0}' -f $EnvKey)
  Write-Host ('Switch.......: {0}' -f $VSwitch)
  foreach ($vm in $VMs) {
    Write-Host ("{0,-7} VM Name.: {1}" -f ($vm.Tier.ToUpper()), $vm.Name)
    Write-Host ("         Source..: {0}" -f $vm.SrcUNC)
    Write-Host ("         Dest....: {0}" -f $vm.DstVhdUNC)
    Write-Host ("         vCPU/RAM: {0} / {1} MB" -f $vm.Cpu, $vm.MemMB)
    if ($EnvKey -eq 'HML') { Write-Host ("         VLAN....: {0}" -f $HMLVlan) }
  }
  Write-Host ('Boot wait....: 10s')
  Write-Host '==========================' -ForegroundColor Cyan

  Log 'Validando acesso SMB às shares necessárias...'
  $Roots = New-Object System.Collections.Generic.HashSet[string]
  foreach ($vm in $VMs) {
    [void]$Roots.Add( (Get-SmbRoot -Path $vm.SrcUNC) )
    [void]$Roots.Add( (Get-SmbRoot -Path $vm.DstFolderUNC) )
  }
  foreach ($r in $Roots) {
    Log ("  Testando {0}" -f $r)
    if (-not (Test-SmbPath $r)) { throw ("Sem acesso a {0}" -f $r) }
  }

  $i=0
  foreach ($vm in $VMs) {
    $i = $i + 1
    Write-Progress -Activity 'Copiando discos' -Status ("{0} de {1}: {2}" -f $i,$VMs.Count,$vm.Tier) -PercentComplete ([math]::Floor(($i/$VMs.Count)*100))
    Log ("Copiando: {0}  ==>  {1}" -f $vm.SrcUNC,$vm.DstVhdUNC)
    Copy-BaseThenRename -SrcUNC $vm.SrcUNC -DstUNC $vm.DstVhdUNC
  }
  Write-Progress -Activity 'Copiando discos' -Completed

  $j=0
  foreach ($vm in $VMs) {
    $j = $j + 1
    Write-Progress -Activity 'Criando VMs' -Status ("{0} de {1}: {2}" -f $j,$VMs.Count,$vm.Name) -PercentComplete ([math]::Floor(($j/$VMs.Count)*100))
    New-VMRemote `
      -TargetHostName $vm.TargetHost `
      -VmName         $vm.Name `
      -CpuCount       $vm.Cpu `
      -MemoryMB       $vm.MemMB `
      -VSwitchName    $VSwitch `
      -VhdLocalFullPath $vm.LocalVhd `
      -VmFolderLocal  (Split-Path $vm.LocalVhd -Parent) `
      -EnvKey         $EnvKey
  }
  Write-Progress -Activity 'Criando VMs' -Completed

  schtasks /run /tn "update-vms-list-template"

  Start-Sleep -Seconds 10
  $msg = "✅ PROVISIONAMENTO CONCLUÍDO — tudo finalizado."
  $line = ('=' * $msg.Length)
  Write-Host $line -ForegroundColor DarkGreen
  Write-Host $msg  -ForegroundColor Green
  Write-Host $line -ForegroundColor DarkGreen
  Pause-End
}
catch {
  Write-Host ''
  Write-Host ("❌ ERRO FATAL: {0}" -f $_.Exception.Message) -ForegroundColor Red
  if ($_.InvocationInfo) {
    Write-Host ("Arquivo.....: {0}" -f $_.InvocationInfo.ScriptName)
    Write-Host ("Linha/Coluna: {0}/{1}" -f $_.InvocationInfo.ScriptLineNumber, $_.InvocationInfo.OffsetInLine)
    if ($_.InvocationInfo.Line) {
      Write-Host ("Trecho..... : {0}" -f $_.InvocationInfo.Line.Trim())
    }
  }
  Pause-End
}

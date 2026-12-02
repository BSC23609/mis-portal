<#
  refresh_al_sales.ps1 - Ashok Leyland Sales MIS feed (replaces typing DISPATCH DETAILS by hand).
  Reads every A/R invoice line billed to ASHOK LEYLAND LIMITED (7206270) = BSC14489 from 1-Apr-2026
  and POSTs it to the portal (/api/alsales?fmt=sapsync). The portal adds new invoices, keeps the
  Excel history untouched, and removes invoices that were cancelled in SAP.
  Nothing is written to SAP. No git push, so no Vercel deploy.

  Run (PowerShell or cmd on the VM):
      powershell -ExecutionPolicy Bypass -File C:\scripts\refresh_al_sales.ps1
  Uses C:\scripts\config.ini: server/database/username/password (SAP) + base + cron_secret (portal),
  the same keys fleet_refresh.ps1 uses.
  build 2026-12-01c - also sends cancelled invoice nos (marker: ALSALES-PS-1201C)
#>
$ErrorActionPreference = "Stop"
$Cfg  = "C:\scripts\config.ini"
$Log  = "C:\scripts\refresh_al_sales.log"
$From = "2026-04-01"
$Card = "BSC14489"
function Log($m){ "$([DateTime]::Now.ToString('yyyy-MM-dd HH:mm:ss'))  $m" | Tee-Object -FilePath $Log -Append }

$ini=@{}; Get-Content $Cfg | ForEach-Object { if($_ -match '^\s*([^=;#\[]+)=(.*)$'){ $ini[$matches[1].Trim()]=$matches[2].Trim() } }
$dbUser = if($ini.username){$ini.username}else{$ini.user}
if(-not $ini.server -or -not $dbUser){ Log "ERROR: config.ini missing server/username"; exit 1 }
$base = if($ini.base){$ini.base}else{"https://mis.bharatsteels.in"}
if(-not $ini.cron_secret){ Log "ERROR: config.ini has no cron_secret= line (same value as Vercel CRON_SECRET)"; exit 1 }
$connStr="Server=$($ini.server);Database=$($ini.database);User Id=$dbUser;Password=$($ini.password);TrustServerCertificate=True;Connect Timeout=30"

Log "Start: reading AL invoices from SAP..."
$where = "h.CardCode = '$Card' AND h.CANCELED = 'N' AND h.DocDate >= '$From'"
$sqlLines = @"
SELECT h.DocEntry AS entry, l.LineNum AS line, h.DocNum AS inv_no,
       CONVERT(char(10), h.DocDate, 120) AS inv_date,
       ISNULL(NULLIF(LTRIM(RTRIM(h.NumAtCard)),''), l.BaseAtCard) AS po_no,
       ISNULL(l.ShipToCode, h.ShipToCode) AS shipto,
       h.U_Vechno AS vehicle,
       l.ItemCode AS item_code, l.Dscription AS [desc], l.Quantity AS qty,
       l.U_VSPLGRD AS grade,
       CAST(l.FreeTxt AS nvarchar(400)) AS freetxt
FROM OINV h
JOIN INV1 l ON l.DocEntry = h.DocEntry
WHERE $where
ORDER BY h.DocDate, h.DocNum, l.LineNum
"@
# batches of those invoices in ONE pass (a per-line lookup on IBT1 is far too slow)
$sqlBatch = @"
SELECT i.BaseEntry AS entry, i.BaseLinNum AS line, b.U_CoilNo AS coil, b.U_VendName AS vend
FROM OINV h
JOIN IBT1 i ON i.BaseType = 13 AND i.BaseEntry = h.DocEntry
JOIN OBTN b ON b.ItemCode = i.ItemCode AND b.DistNumber = i.BatchNum
WHERE $where
"@
function Q($q){
  $conn=New-Object System.Data.SqlClient.SqlConnection $connStr; $conn.Open()
  $cmd=$conn.CreateCommand(); $cmd.CommandText=$q; $cmd.CommandTimeout=300
  $da=New-Object System.Data.SqlClient.SqlDataAdapter $cmd
  $t=New-Object System.Data.DataTable; [void]$da.Fill($t); $conn.Close(); return ,$t
}
try{ $dt = Q $sqlLines; Log ("SAP: " + $dt.Rows.Count + " invoice line(s)") }catch{ Log ("ERROR SAP invoice query: " + $_.Exception.Message); exit 1 }
$heat=@{}; $make=@{}
try{
  $bt = Q $sqlBatch
  foreach($b in $bt.Rows){
    $k = "" + $b["entry"] + "-" + $b["line"]
    $c = if($b["coil"] -is [DBNull]){""}else{("" + $b["coil"]).Trim()}
    $v = if($b["vend"] -is [DBNull]){""}else{("" + $b["vend"]).Trim()}
    if($c){ if(-not $heat[$k]){ $heat[$k]=New-Object System.Collections.ArrayList }; if(-not $heat[$k].Contains($c)){ [void]$heat[$k].Add($c) } }
    if($v -and -not $make[$k]){ $make[$k]=$v }
  }
  Log ("SAP: " + $bt.Rows.Count + " batch row(s)")
}catch{ Log ("WARN batch query failed (heat no/make left blank): " + $_.Exception.Message) }

# materialise rows (a DataTable does not pipe as rows in PowerShell 5.1)
$lines = New-Object System.Collections.ArrayList
foreach($r in $dt.Rows){
  $o=[ordered]@{}
  foreach($c in $dt.Columns){ $v=$r[$c.ColumnName]; if($v -is [DBNull]){$v=$null}; $o[$c.ColumnName]=$v }
  $k = "" + $o.entry + "-" + $o.line
  $o["heat"] = if($heat[$k]){ ($heat[$k] -join ",") }else{ "" }
  $o["make"] = if($make[$k]){ $make[$k] }else{ "" }
  [void]$lines.Add([pscustomobject]$o)
}
Log ("Sending " + $lines.Count + " AL invoice line(s) since " + $From + " to the portal...")
if(-not $lines.Count){ Log "Nothing to send."; exit 0 }

# cancelled AL invoices (and their cancellation documents) - the portal leaves these out of every total
$cancelled = @()
try{
  $ct = Q "SELECT DISTINCT CAST(h.DocNum AS varchar(20)) AS n FROM OINV h WHERE h.CardCode = '$Card' AND h.CANCELED IN ('Y','C') AND h.DocDate >= '$From'"
  foreach($c in $ct.Rows){ $cancelled += [string]$c["n"] }
  Log ("SAP: " + $cancelled.Count + " cancelled invoice no(s)")
}catch{ Log ("WARN cancelled-invoice query failed: " + $_.Exception.Message) }

# month-wise AL sales from FY 25-26 (for the Pricing tab's previous-year sales and % growth)
$monthly = @()
try{
  $mt = Q "SELECT CONVERT(char(7), h.DocDate, 120) AS ym, SUM(l.Quantity) AS qty FROM OINV h JOIN INV1 l ON l.DocEntry = h.DocEntry WHERE h.CardCode = '$Card' AND h.CANCELED = 'N' AND h.DocDate >= '2025-04-01' GROUP BY CONVERT(char(7), h.DocDate, 120)"
  foreach($m in $mt.Rows){ $monthly += [pscustomobject]@{ ym = [string]$m["ym"]; qty = [double]$m["qty"] } }
  Log ("SAP: " + $monthly.Count + " month(s) of AL sales since Apr-2025")
}catch{ Log ("WARN monthly sales query failed: " + $_.Exception.Message) }

$payload = @{ from = $From; lines = $lines; cancelled = @($cancelled); monthly = @($monthly) }
$json = $payload | ConvertTo-Json -Depth 5 -Compress
$bytes = [System.Text.Encoding]::UTF8.GetBytes($json)
try{
  $resp = Invoke-RestMethod -Uri (($base.TrimEnd('/')) + '/api/alsales?fmt=sapsync') -Method Post `
          -Headers @{ Authorization = 'Bearer ' + $ini.cron_secret } -ContentType 'application/json; charset=utf-8' -Body $bytes -TimeoutSec 60
  Log ("Portal: " + ($resp | ConvertTo-Json -Compress))
  Log "Done."
}catch{ Log ("ERROR posting to portal: " + $_.Exception.Message); exit 1 }

<#
  discover_al_sales.ps1  -  READ-ONLY discovery for the Ashok Leyland Sales MIS automation.
  Finds where SAP keeps the fields of the manual "AL (FY26-28).xlsx" DISPATCH DETAILS / MIS sheets:
    AL vendor (ship-to), AL PO no (6080...), AL material no (R-code), vehicle no, heat no, make,
    and whether AL POs exist as Sales Orders (PO qty / open qty).
  Nothing is written to SAP. Output: C:\scripts\al_discovery.txt  (send this file back).

  Run in PowerShell on the VM:
      powershell -ExecutionPolicy Bypass -File C:\scripts\discover_al_sales.ps1
  Uses the same C:\scripts\config.ini as refresh_stock.ps1.
#>
$ErrorActionPreference = "Continue"
$Cfg = "C:\scripts\config.ini"
$Out = "C:\scripts\al_discovery.txt"
"AL Sales discovery  $([DateTime]::Now)" | Set-Content $Out -Encoding UTF8
function W($m){ $m | Add-Content $Out -Encoding UTF8; Write-Host $m }

$ini=@{}; Get-Content $Cfg | ForEach-Object { if($_ -match '^\s*([^=;#\[]+)=(.*)$'){ $ini[$matches[1].Trim()]=$matches[2].Trim() } }
$dbUser = if($ini.username){$ini.username}else{$ini.user}
$connStr="Server=$($ini.server);Database=$($ini.database);User Id=$dbUser;Password=$($ini.password);TrustServerCertificate=True;Connect Timeout=30"

function Q($sql){
  try{
    $conn=New-Object System.Data.SqlClient.SqlConnection $connStr; $conn.Open()
    $cmd=$conn.CreateCommand(); $cmd.CommandText=$sql; $cmd.CommandTimeout=180
    $da=New-Object System.Data.SqlClient.SqlDataAdapter $cmd
    $dt=New-Object System.Data.DataTable; [void]$da.Fill($dt); $conn.Close()
    $out=@(); foreach($r in $dt.Rows){ $o=[ordered]@{}; foreach($c in $dt.Columns){ $v=$r[$c.ColumnName]; if($v -is [DBNull]){$v=$null}; $o[$c.ColumnName]=$v }; $out+=[pscustomobject]$o }
    return ,$out
  }catch{ W ("   SQL ERROR: " + $_.Exception.Message); return ,@() }
}
# print rows as a table
function T($title,$sql){ W ""; W ("==== " + $title); $rows=Q $sql; W ("   rows: " + @($rows).Count); if(@($rows).Count){ ($rows | Format-Table -AutoSize | Out-String -Width 400).TrimEnd() | Add-Content $Out -Encoding UTF8 } }
# print ONE row vertically, only non-empty fields (shows every UDF that is filled)
function V($title,$sql){
  W ""; W ("==== " + $title); $rows=Q $sql
  if(-not @($rows).Count){ W "   (no row)"; return }
  foreach($r in $rows){
    W "   ---"
    foreach($p in $r.PSObject.Properties){ $v=$p.Value; if($null -ne $v){ $s=([string]$v).Trim(); if($s -ne "" -and $s -ne "0" -and $s -ne "0.000000"){ W ("   " + $p.Name + " = " + $s) } } }
  }
}

# ---------------------------------------------------------------- 1. AL customer cards
T "1. Ashok Leyland BP cards" "SELECT CardCode, CardName, CardType, ShipToDef FROM OCRD WHERE CardName LIKE '%LEYLAND%'"
T "1b. Ship-to addresses on AL cards (are these the AL vendors?)" "SELECT TOP 80 c.CardCode, a.Address, a.Street, a.City, a.GSTRegnNo FROM CRD1 a JOIN OCRD c ON c.CardCode=a.CardCode WHERE c.CardName LIKE '%LEYLAND%' AND a.AdresType='S' ORDER BY a.Address"

# ---------------------------------------------------------------- 2. sample invoices from the Excel
# 501011807 ALF (YS550) | 501013948 HEGDE (not in AL feed) | 501014999-ish latest -> use the newest AL invoice too
$samples = "501011807","501013948","501013499"
foreach($d in $samples){
  V ("2. OINV header, invoice " + $d + " (all filled fields incl. U_ UDFs)") "SELECT TOP 1 * FROM OINV WHERE DocNum=$d AND CANCELED='N'"
  V ("2b. INV1 lines, invoice " + $d) "SELECT l.* FROM INV1 l JOIN OINV h ON h.DocEntry=l.DocEntry WHERE h.DocNum=$d AND h.CANCELED='N'"
  V ("2c. INV12 tax/ship address, invoice " + $d) "SELECT x.* FROM INV12 x JOIN OINV h ON h.DocEntry=x.DocEntry WHERE h.DocNum=$d"
  V ("2d. Batches on invoice " + $d + " (OBTN - heat no / make?)") "SELECT b.* FROM IBT1 i JOIN OINV h ON h.DocEntry=i.BaseEntry AND i.BaseType=13 JOIN OBTN b ON b.ItemCode=i.ItemCode AND b.DistNumber=i.BatchNum WHERE h.DocNum=$d"
}
V "2e. Newest AL invoice header" "SELECT TOP 1 h.* FROM OINV h JOIN OCRD c ON c.CardCode=h.CardCode WHERE c.CardName LIKE '%LEYLAND%' AND h.CANCELED='N' ORDER BY h.DocEntry DESC"

# ---------------------------------------------------------------- 3. where is the AL PO number (6080026678) ?
T "3. AL PO 6080026678 - in Sales Orders (ORDR)?" "SELECT DocEntry, DocNum, DocDate, CardCode, NumAtCard, DocStatus, Comments FROM ORDR WHERE NumAtCard LIKE '%6080026678%' OR Comments LIKE '%6080026678%'"
T "3b. ... in invoices (OINV)?" "SELECT TOP 20 DocNum, DocDate, CardCode, NumAtCard, Comments FROM OINV WHERE NumAtCard LIKE '%6080026678%' OR Comments LIKE '%6080026678%'"
T "3c. ... in deliveries (ODLN)?" "SELECT TOP 20 DocNum, DocDate, CardCode, NumAtCard FROM ODLN WHERE NumAtCard LIKE '%6080026678%' OR Comments LIKE '%6080026678%'"
T "3d. ... in blanket agreements (OOAT)?" "SELECT TOP 20 AbsID, BpCode, NumAtCard, StartDate, EndDate, Status FROM OOAT WHERE NumAtCard LIKE '%6080026678%' OR Descript LIKE '%6080026678%'"
T "3e. AL Sales Orders, FY26-27 (if AL POs are SOs these should be ~6080... refs)" "SELECT h.DocNum, h.DocDate, h.NumAtCard, h.DocStatus, l.LineNum, l.ItemCode, l.Dscription, l.SubCatNum, l.Quantity, l.OpenQty, l.LineStatus, l.Price FROM ORDR h JOIN RDR1 l ON l.DocEntry=h.DocEntry JOIN OCRD c ON c.CardCode=h.CardCode WHERE c.CardName LIKE '%LEYLAND%' AND h.DocDate>='2026-01-01' AND h.CANCELED='N' ORDER BY h.DocDate DESC, h.DocNum, l.LineNum"
V "3f. One AL Sales Order line, all filled fields" "SELECT TOP 1 h.NumAtCard AS H_NumAtCard, h.DocDate AS H_DocDate, l.* FROM ORDR h JOIN RDR1 l ON l.DocEntry=h.DocEntry JOIN OCRD c ON c.CardCode=h.CardCode WHERE c.CardName LIKE '%LEYLAND%' AND h.CANCELED='N' ORDER BY h.DocEntry DESC"

# ---------------------------------------------------------------- 4. where is the AL material no (R7710118) ?
T "4. R-code in BP catalog numbers (OSCN)" "SELECT TOP 50 ItemCode, CardCode, Substitute, Description FROM OSCN WHERE Substitute LIKE 'R%' AND CardCode IN (SELECT CardCode FROM OCRD WHERE CardName LIKE '%LEYLAND%')"
T "4b. R-code on invoice lines (INV1.SubCatNum)" "SELECT TOP 20 h.DocNum, l.ItemCode, l.SubCatNum, l.Dscription FROM INV1 l JOIN OINV h ON h.DocEntry=l.DocEntry WHERE l.SubCatNum LIKE 'R%'"
T "4c. R-code in item master (name / foreign name / supplier cat no)" "SELECT TOP 20 ItemCode, ItemName, FrgnName, SuppCatNum FROM OITM WHERE FrgnName LIKE '%R7710118%' OR SuppCatNum LIKE '%R7710118%' OR ItemName LIKE '%R7710118%'"

# ---------------------------------------------------------------- 5. vehicle no / heat no lookups by value
T "5. Vehicle TN73AH3969 on invoice 501011807 - weighbridge pass?" "SELECT TOP 5 * FROM [@VSPLWB] WHERE U_VSPVHNO LIKE '%3969%'"
T "5b. Heat D101210203 in batch master" "SELECT TOP 5 ItemCode, DistNumber, MnfSerial, LotNumber, Notes FROM OBTN WHERE MnfSerial LIKE '%D101210203%' OR LotNumber LIKE '%D101210203%' OR DistNumber LIKE '%D101210203%' OR CAST(Notes AS nvarchar(4000)) LIKE '%D101210203%'"

# ---------------------------------------------------------------- 6. volumes
T "6. AL invoices per month (FY26-27), qty" "SELECT CONVERT(char(7),h.DocDate,120) AS Mon, COUNT(DISTINCT h.DocEntry) AS Invoices, SUM(l.Quantity) AS Qty FROM OINV h JOIN INV1 l ON l.DocEntry=h.DocEntry JOIN OCRD c ON c.CardCode=h.CardCode WHERE c.CardName LIKE '%LEYLAND%' AND h.CANCELED='N' AND h.DocDate>='2026-04-01' GROUP BY CONVERT(char(7),h.DocDate,120) ORDER BY 1"

W ""; W "DONE. Please send back: $Out"

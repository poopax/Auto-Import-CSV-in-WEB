Add-Type -AssemblyName System.Windows.Forms

Write-Host "Script started successfully" -ForegroundColor Green


# --- Select Excel File ---
###########################################################
$excelDialog = New-Object System.Windows.Forms.OpenFileDialog
$excelDialog.Filter = "Excel Files (*.xlsx;*.xls)|*.xlsx;*.xls"
$excelDialog.Title = "Select Excel file with passenger data"
if ($excelDialog.ShowDialog() -ne "OK") { Write-Host "No Excel file selected. Exiting..."; exit }

$excelFile = $excelDialog.FileName
$excelFolder = Split-Path $excelFile -Parent
$excelName = [System.IO.Path]::GetFileNameWithoutExtension($excelFile)






# --- Select CSV Template ---
###########################################################
$csvDialog = New-Object System.Windows.Forms.OpenFileDialog
$csvDialog.Filter = "CSV Files (*.csv)|*.csv"
$csvDialog.Title = "Select CSV template file"
if ($csvDialog.ShowDialog() -ne "OK") { Write-Host "No CSV template selected. Exiting..."; exit }

$csvTemplate = $csvDialog.FileName
$outputCSV = Join-Path $excelFolder ("Output_" + $excelName + ".csv")

Write-Host "`nExcel file:`t$excelFile"
Write-Host "CSV template:`t$csvTemplate"
Write-Host "Output file:`t$outputCSV`n"






# --- Read Excel data ---
###########################################################
Write-Host "Reading Excel data..."
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$workbook = $excel.Workbooks.Open($excelFile)
$sheet = $workbook.Sheets.Item(1)
$usedRange = $sheet.UsedRange
$data = @()

$rows = $usedRange.Rows.Count
$cols = $usedRange.Columns.Count





# --- Get and clean headers ---
###########################################################
$headers = @()
for ($c = 1; $c -le $cols; $c++) {
    $h = ($usedRange.Cells.Item(1, $c).Text).Trim()
    if (-not $h) { $h = "Column$c" }  # assign name if header empty
    if ($headers -contains $h) { $h = "$h`_$c" } # make duplicates unique
    $headers += $h
}





# --- Read rows ---
###########################################################
for ($r = 2; $r -le $rows; $r++) {
    $row = [ordered]@{}
    for ($c = 1; $c -le $cols; $c++) {
        $header = $headers[$c - 1]
        $value = ($usedRange.Cells.Item($r, $c).Text).Trim()
        $row[$header] = $value
    }

    # Add only if at least one useful field exists
    if ($row["SerialNO"] -or $row["Passport No."] -or $row["Passport No"]) {
        $data += New-Object PSObject -Property $row
    }
}

#$workbook.Close($false)
#$excel.Quit()
#[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null






# --- Read CSV template ---
###########################################################

# --- Load CSV Template Header ---
Write-Host "Loading CSV header..."
if (-not (Test-Path $csvTemplate))
{
	Write-Host "⚠ CSV template not found: $csvTemplate"
	exit
}

$headers = (Get-Content $csvTemplate -First 1).Split(',').Trim()
if (-not $headers -or $headers.Count -eq 0)
{
	Write-Host "⚠ Template appears empty or unreadable. Please check the file."
	exit
}

Write-Host "Template headers loaded: $($headers -join ', ')"



# --- Map Excel → CSV fields ---
###########################################################

# ---- Normalize rows and map to CSV headers (robust version) ----
# $data = collection of rows read from Excel (each could be hashtable or PSCustomObject)
# $headers = array of CSV header names (strings)

$mapped = @()
$firstMappedPrinted = $false

foreach ($row in $data)
{
	
	# skip null rows
	if ($null -eq $row) { continue }
	
	# Determine property names for this $row (works for hashtable OR PSCustomObject)
	if ($row -is [System.Collections.Hashtable])
	{
		$propNames = $row.Keys
	}
	else
	{
		# PSCustomObject or similar
		$propNames = $row.PSObject.Properties | ForEach-Object { $_.Name }
	}
	
	# if no properties, skip (empty row)
	if (-not $propNames -or $propNames.Count -eq 0) { continue }
	
	# Build a trimmed-key hashtable: $cleanRow['Passenger Type'] -> value
	$cleanRow = @{ }
	foreach ($k in $propNames)
	{
		# make sure key is string and trim invisible spaces
		$trimmedKey = ($k -as [string]).Trim()
		# Get the value safely
		$val = $null
		if ($row -is [System.Collections.Hashtable])
		{
			$val = $row[$k]
		}
		else
		{
			# PSCustomObject: get property value
			$prop = $row.PSObject.Properties[$k]
			if ($prop) { $val = $prop.Value }
		}
		# If the value is an array, join to a single string so export is clean
		if ($val -is [System.Array]) { $val = ($val | ForEach-Object { $_.ToString() }) -join ' ' }
		
		# store into cleanRow using trimmed key
		$cleanRow[$trimmedKey] = $val
	}
	
	# --- Now map CSV headers -> values from $cleanRow ---
	$newRow = [ordered]@{ }
	foreach ($csvCol in $headers)
	{
		$csvColTrim = ($csvCol -as [string]).Trim()
		
		# Try direct fetch from cleanRow (case-sensitive exact key after trim)
		$value = $null
		if ($cleanRow.ContainsKey($csvColTrim))
		{
			$value = $cleanRow[$csvColTrim]
		}
		else
		{
			# try case-insensitive match (in case some Excel header differs in case)
			$matchKey = $cleanRow.Keys | Where-Object { $_.Trim().ToLower() -eq $csvColTrim.ToLower() } | Select-Object -First 1
			if ($matchKey) { $value = $cleanRow[$matchKey] }
		}
		
		# Optional: add mapping for slightly different names (common variants)
		if ($null -eq $value)
		{
			switch ($csvColTrim.ToLower())
			{
				"passport no." {
					$alt = @("Passport No", "PassportNo", "Passport Number", "PassportNumber")
					foreach ($a in $alt)
					{
						if ($cleanRow.ContainsKey($a)) { $value = $cleanRow[$a]; break }
					}
				}
				"date of birth" {
					$alt = @("DOB", "Birth Date", "BirthDate", "DateOfBirth")
					foreach ($a in $alt) { if ($cleanRow.ContainsKey($a)) { $value = $cleanRow[$a]; break } }
				}
				default { }
			}
		}
		
		# final fallback: empty string
		if ($null -eq $value) { $value = "" }
		
		$newRow[$csvColTrim] = $value
	}
	
	# --- Basic validation per mapped row ---
	$valid = $true
	$required = @("Passenger Type","First Name","Last Name","Passport No.")
	foreach ($req in $required) {
		if (-not $newRow.Contains($req) -or -not $newRow[$req] -or $newRow[$req] -eq "") {
			Write-Warning "Missing '$req' for passenger $($cleanRow['First Name']) $($cleanRow['Last Name'])"
			$valid = $false
		}
	}

	if ($valid) {
		# add mapped row only when valid
		$mapped += [PSCustomObject]$newRow

		# optional diagnostic: print first mapped row keys/values once
		if (-not $firstMappedPrinted -and $mapped.Count -gt 0)
		{
			Write-Host "Sample mapped row (first):"
			$mapped[0].psobject.Properties | ForEach-Object { Write-Host "  $($_.Name) => '$($_.Value)'" }
			$firstMappedPrinted = $true
		}
	}
}

# After loop, $mapped contains PSCustomObjects ready to Export-Csv

# --- Export result (with optional splitting) ---
###########################################################
Write-Host "`nSaving output CSV..."

# initialize summary trackers
$filesWritten = 0
$outputFiles = @()

if (-not $mapped -or $mapped.Count -eq 0)
{
	Write-Host "⚠ No mapped rows found - exporting header only."
	# create an empty CSV with only headers from template
	# try to read template header and write as header-only CSV
	try {
		$templateHeader = (Get-Content $csvTemplate -First 1)
		Set-Content -Path $outputCSV -Value $templateHeader -Encoding UTF8
		Write-Host "Header-only CSV exported to:`n$outputCSV"
	}
	catch {
		Write-Warning "Could not write header-only CSV: $_"
	}
}
else {
	# Ask user if they'd like to split the output into multiple files
	Write-Host "Mapped rows found: $($mapped.Count)"
	$splitAnswer = Read-Host "Do you want to split the output into multiple files? (Y/N)"
	if ($splitAnswer -and $splitAnswer.Trim().ToUpper().StartsWith('Y')) {
		while ($true) {
			$rowsPerFileRaw = Read-Host "Enter rows per file (positive integer)"
			if ([int]::TryParse($rowsPerFileRaw, [ref]$null)) {
				$rowsPerFile = [int]$rowsPerFileRaw
				if ($rowsPerFile -gt 0) { break }
			}
			Write-Host "Please enter a positive integer."
		}

		$total = $mapped.Count
		$part = 1
		$filesWritten = 0
		$outputFiles = @()
		for ($i = 0; $i -lt $total; $i += $rowsPerFile) {
			$end = [math]::Min($i + $rowsPerFile - 1, $total - 1)
			$slice = $mapped[$i..$end]
			$partName = Join-Path $excelFolder ("Output_${excelName}_part$part.csv")
			$slice | Export-Csv -Path $partName -NoTypeInformation -Encoding UTF8
			Write-Host "Wrote $($slice.Count) rows to: $partName"
			$outputFiles += $partName
			$filesWritten++
			$part++
		}
		Write-Host "`n✅ Done! Split output saved to $filesWritten files in:`n$excelFolder"
	}
	else {
		# single output file
		$mapped | Export-Csv -Path $outputCSV -NoTypeInformation -Encoding UTF8
		Write-Host "`n✅ Done! Output saved to:`n$outputCSV"
		$filesWritten = 1
		$outputFiles += $outputCSV
	}
}

# === Cleanup Excel ===
if ($excel)
{
	try
	{
		$workbook.Close($false)
		$excel.Quit()
		[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
		Write-Host "EXCEL Object closed: $_"
	}
	catch
	{
		Write-Host "⚠ Could not release Excel COM object properly: $_"
	}
}


Write-Host ""
Write-Host "========================================="
Write-Host "✅ Script finished successfully."
Write-Host ""
Write-Host "--- Summary ---"
Write-Host "Excel rows (excluding header): $($rows - 1)"
Write-Host "Rows kept after initial filter: $($data.Count)"
Write-Host "Rows mapped & exported: $($mapped.Count)"
Write-Host "Rows skipped during mapping: $([math]::Max(0, $data.Count - $mapped.Count))"
Write-Host "Files written: $filesWritten"
if ($outputFiles -and $outputFiles.Count -gt 0) {
	Write-Host "Output files:" 
	foreach ($f in $outputFiles) { Write-Host "  $f" }
}
Write-Host "========================================="
Write-Host ""
Read-Host "Press ENTER to close..."

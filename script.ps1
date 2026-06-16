<#
.Synopsis
   Gather Computer Inventory Information from your network using AD
.DESCRIPTION
   Collects hardware info from AD-joined computers: hostname, serial number,
   make/model, CPU, RAM, storage, OS, IP, MAC, assigned user and more.
   Outputs a single dated CSV: adnext_MM_DD_YYYY.csv
.EXAMPLE
   .\script.ps1
.EXAMPLE
   Gather-ComputerInfo -SaveDirectory "C:\MyFolder"
.EXAMPLE
   Gather-ComputerInfo -SaveDirectory "C:\MyFolder" -SearchBase "OU=Classrooms,DC=school,DC=local"
#>
function Gather-ComputerInfo
{
    [CmdletBinding()]
    Param
    (
        [Parameter(Mandatory=$true, Position=0)]
        $SaveDirectory,

        # Optional: limit to a specific OU
        # Example: "OU=Classrooms,DC=school,DC=local"
        [string]$SearchBase = ""
    )

    Begin
    {
        Write-Host ""
        Write-Host "  IT Inventory Collector" -ForegroundColor Cyan
        Write-Host "  --------------------------------------" -ForegroundColor DarkGray

        # Create output folder if it doesn't exist
        if (!(Test-Path $SaveDirectory)) {
            New-Item -ItemType Directory -Path $SaveDirectory -Force | Out-Null
            Write-Host "  Created folder: $SaveDirectory" -ForegroundColor DarkGray
        }

        # Build AD query
        $adParams = @{
            Filter     = "*"
            Properties = "Name","Description","OperatingSystem","IPv4Address",
                         "Enabled","Location","DistinguishedName","LastLogonDate"
        }
        if ($SearchBase) { $adParams.SearchBase = $SearchBase }

        # Save base AD info — used as the master list
        $adFile = "$SaveDirectory\adcomp_$(Get-Date -Format 'MM_dd_yyyy').csv"
        Get-ADComputer @adParams |
            Select-Object Name, Description, OperatingSystem, IPv4Address,
                          Enabled, Location, DistinguishedName, LastLogonDate |
            Export-Csv $adFile -NoTypeInformation -Encoding UTF8

        $computers = Import-Csv $adFile
        Write-Host "  Found $($computers.Count) computers in AD" -ForegroundColor Green
        Write-Host ""
    }

    Process
    {
        $date     = Get-Date -Format 'MM_dd_yyyy'
        $throttle = 20

        # Each runspace collects all data and returns it as an object — no shared file writes
        $scanBlock = {
            param($c, $date)

            $result = [PSCustomObject]@{
                Computer = $c
                Status   = "Done"
                Drive    = $null
                Misc     = $null
                CPU      = $null
                BIOS     = $null
                MAC      = $null
            }

            # Test port 135 (WMI/DCOM) — works even when ICMP ping is blocked
            $reachable = (Test-NetConnection -ComputerName $c -Port 135 -WarningAction SilentlyContinue).TcpTestSucceeded
            if (!$reachable) {
                $result.Status = "Offline"
                return $result
            }

            try {
                $result.Drive = Get-WmiObject Win32_LogicalDisk -ComputerName $c -ErrorAction Stop |
                    Select-Object PSComputerName, FreeSpace, Size
            } catch { $result.Status = "PartialError" }

            try {
                $result.Misc = Get-WmiObject Win32_ComputerSystem -ComputerName $c -ErrorAction Stop |
                    Select-Object PSComputerName, Manufacturer, Model, SystemType, TotalPhysicalMemory, UserName
            } catch { $result.Status = "PartialError" }

            try {
                $result.CPU = Get-WmiObject Win32_Processor -ComputerName $c -ErrorAction Stop |
                    Select-Object -First 1 PSComputerName, Name, NumberOfCores
            } catch { $result.Status = "PartialError" }

            try {
                $result.BIOS = Get-WmiObject Win32_BIOS -ComputerName $c -ErrorAction Stop |
                    Select-Object PSComputerName, SerialNumber
            } catch { $result.Status = "PartialError" }

            try {
                $result.MAC = Get-WmiObject Win32_NetworkAdapterConfiguration -ComputerName $c -ErrorAction Stop |
                    Where-Object { $_.MACAddress -ne $null -and $_.IPEnabled -eq $true } |
                    Select-Object -First 1 PSComputerName, MACAddress
            } catch { $result.Status = "PartialError" }

            return $result
        }

        # Build runspace pool
        $pool = [RunspaceFactory]::CreateRunspacePool(1, $throttle)
        $pool.Open()
        $jobs = @()

        foreach ($c in $computers.Name) {
            Write-Host "  [queued]   $c" -ForegroundColor DarkGray
            $ps = [PowerShell]::Create()
            $ps.RunspacePool = $pool
            $ps.AddScript($scanBlock).AddArgument($c).AddArgument($date) | Out-Null
            $jobs += [PSCustomObject]@{ PS=$ps; Handle=$ps.BeginInvoke() }
        }

        Write-Host ""
        Write-Host "  Scanning $($computers.Count) machines in parallel (batch size $throttle)..." -ForegroundColor Cyan

        # Collect all results — no file writes happening in parallel anymore
        $allResults = @()
        foreach ($job in $jobs) {
            $result = $job.PS.EndInvoke($job.Handle)
            $allResults += $result
            switch ($result.Status) {
                "Offline"      { Write-Host "  [offline]  $($result.Computer)" -ForegroundColor DarkYellow }
                "PartialError" { Write-Host "  [partial]  $($result.Computer)" -ForegroundColor DarkYellow }
                default        { Write-Host "  [done]     $($result.Computer)" -ForegroundColor DarkGray }
            }
            $job.PS.Dispose()
        }
        $pool.Close()
        $pool.Dispose()

        # Write all CSVs at once — single threaded, no race condition possible
        $allResults | Where-Object { $_.Drive } | ForEach-Object { $_.Drive } |
            Export-Csv "$SaveDirectory\ADDrive_$date.csv"  -NoTypeInformation -Encoding UTF8

        $allResults | Where-Object { $_.Misc  } | ForEach-Object { $_.Misc  } |
            Export-Csv "$SaveDirectory\ADMisc_$date.csv"   -NoTypeInformation -Encoding UTF8

        $allResults | Where-Object { $_.CPU   } | ForEach-Object { $_.CPU   } |
            Export-Csv "$SaveDirectory\ADCPU_$date.csv"    -NoTypeInformation -Encoding UTF8

        $allResults | Where-Object { $_.BIOS  } | ForEach-Object { $_.BIOS  } |
            Export-Csv "$SaveDirectory\ADSerial_$date.csv" -NoTypeInformation -Encoding UTF8

        $allResults | Where-Object { $_.MAC   } | ForEach-Object { $_.MAC   } |
            Export-Csv "$SaveDirectory\ADMAC_$date.csv"    -NoTypeInformation -Encoding UTF8

        Write-Host ""
    }

    End
    {
        Write-Host ""
        Write-Host "  Merging results..." -ForegroundColor Cyan

        $date = Get-Date -Format 'MM_dd_yyyy'
        $a    = Import-Csv "$SaveDirectory\adcomp_$date.csv"

        # Helper — always returns a hashtable, never null
        function Make-Lookup($file, $key) {
            if (Test-Path $file) {
                $result = Import-Csv $file | Group-Object $key -AsHashTable -AsString
                if ($result) { return $result }
            }
            return @{}
        }

        # Hard drive
        $a | Add-Member -NotePropertyName "HD Size (GB)" -NotePropertyValue ""
        $a | Add-Member -NotePropertyName "HD Free (GB)" -NotePropertyValue ""
        $drives = Make-Lookup "$SaveDirectory\ADDrive_$date.csv" "PSComputerName"
        foreach ($row in $a) {
            $match = $drives[$row.Name]
            if ($match) {
                # Multiple drives per machine — pick the largest (likely C:)
                $allDrives = @($match)
                $m = $allDrives | Sort-Object { [long]$_.Size } -Descending | Select-Object -First 1
                $row."HD Size (GB)" = "{0:N0}" -f ([long]$m.Size      / 1GB)
                $row."HD Free (GB)" = "{0:N0}" -f ([long]$m.FreeSpace / 1GB)
            }
        }

        # Make / Model + RAM + Assigned User
        $a | Add-Member -NotePropertyName "Make / Model"  -NotePropertyValue ""
        $a | Add-Member -NotePropertyName "RAM (GB)"      -NotePropertyValue ""
        $a | Add-Member -NotePropertyName "SystemType"    -NotePropertyValue ""
        $a | Add-Member -NotePropertyName "Assigned User" -NotePropertyValue ""
        $misc = Make-Lookup "$SaveDirectory\ADMisc_$date.csv" "PSComputerName"
        foreach ($row in $a) {
            $match = $misc[$row.Name]
            if ($match) {
                $m = @($match)[0]
                $row."Make / Model"  = "$($m.Manufacturer) $($m.Model)".Trim()
                $row."RAM (GB)"      = "{0:N0}" -f ([long]$m.TotalPhysicalMemory / 1GB)
                $row."SystemType"    = $m.SystemType
                $row."Assigned User" = $m.UserName
            }
        }

        # CPU
        $a | Add-Member -NotePropertyName "CPU"   -NotePropertyValue ""
        $a | Add-Member -NotePropertyName "Cores" -NotePropertyValue ""
        $cpu = Make-Lookup "$SaveDirectory\ADCPU_$date.csv" "PSComputerName"
        foreach ($row in $a) {
            $match = $cpu[$row.Name]
            if ($match) {
                $m = @($match)[0]
                $row."CPU"   = ($m.Name -replace 'Intel\(R\)|Core\(TM\)|AMD|\s+', ' ').Trim()
                $row."Cores" = $m.NumberOfCores
            }
        }

        # Serial number
        $a | Add-Member -NotePropertyName "Serial Number" -NotePropertyValue ""
        $serial = Make-Lookup "$SaveDirectory\ADSerial_$date.csv" "PSComputerName"
        foreach ($row in $a) {
            $match = $serial[$row.Name]
            if ($match) {
                $m = @($match)[0]
                $row."Serial Number" = $m.SerialNumber
            }
        }

        # MAC address
        $a | Add-Member -NotePropertyName "MAC Address" -NotePropertyValue ""
        $mac = Make-Lookup "$SaveDirectory\ADMAC_$date.csv" "PSComputerName"
        foreach ($row in $a) {
            $match = $mac[$row.Name]
            if ($match) {
                $m = @($match)[0]
                $row."MAC Address" = $m.MACAddress
            }
        }

        # Final export — adnext only
        $outFile = "$SaveDirectory\adnext_$date.csv"
        $a | Select-Object Name, "Serial Number", "Make / Model", CPU, Cores,
                            "RAM (GB)", "HD Size (GB)", "HD Free (GB)",
                            OperatingSystem, IPv4Address, "MAC Address",
                            "Assigned User", Description, Location,
                            Enabled, LastLogonDate, SystemType,
                            DistinguishedName |
             Export-Csv $outFile -NoTypeInformation -Encoding UTF8

        # Clean up intermediate files — only adnext is needed
        @("ADDrive","ADMisc","ADCPU","ADSerial","ADMAC","adcomp") | ForEach-Object {
            Remove-Item "$SaveDirectory\${_}_$date.csv" -ErrorAction SilentlyContinue
        }

        Write-Host "  Done! Saved to: $outFile" -ForegroundColor Green
        Write-Host ""
    }
}

# Run it
#Gather-ComputerInfo -SaveDirectory "$env:USERPROFILE\Documents\Inventory"

# To limit to a specific OU uncomment and edit the line below instead:
Gather-ComputerInfo -SaveDirectory "$env:USERPROFILE\Documents\Inventory" -SearchBase "OU=YOUR_OU,DC=YOUR_DOMAIN_SECOND_LEVEL,DC=YOUR_DOMAIN_TLD"

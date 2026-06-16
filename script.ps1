<#
.Synopsis
   Gather Computer Inventory Information from your network using AD
.DESCRIPTION
   Collects hardware info from AD-joined computers including hostname, OS, RAM,
   CPU, serial number, make/model, storage, IP, MAC, and more.
   Outputs a single dated CSV: adnext_MM_DD_YYYY.csv
.EXAMPLE
   After dot-sourcing or adding a call at the bottom, run:
   Gather-ComputerInfo -SaveDirectory "C:\Inventory"
#>
function Gather-ComputerInfo
{
    [CmdletBinding()]
    Param
    (
        [Parameter(Mandatory=$true,
                   ValueFromPipelineByPropertyName=$true,
                   Position=0)]
        $SaveDirectory,

        # Optional: limit to a specific OU
        # Example: "OU=Classrooms,DC=school,DC=local"
        [string]$SearchBase = ""
    )

    Begin
    {
        Write-Host ""
        Write-Host "  IT Inventory Collector" -ForegroundColor Cyan
        Write-Host "  ──────────────────────────────────────" -ForegroundColor DarkGray

        # Build AD query params
        $adParams = @{
            Filter     = "*"
            Properties = "Name","Description","OperatingSystem","IPv4Address",
                         "Enabled","Location","DistinguishedName","LastLogonDate"
        }
        if ($SearchBase) { $adParams.SearchBase = $SearchBase }

        # Save base AD info and use as the master list
        $adFile = "$SaveDirectory\adcomp_$(Get-Date -Format 'MM_dd_yyyy').csv"
        Get-ADComputer @adParams |
            Select-Object Name,Description,OperatingSystem,IPv4Address,
                          Enabled,Location,DistinguishedName,LastLogonDate |
            Export-Csv $adFile -NoTypeInformation -Encoding UTF8

        $computers = Import-Csv $adFile
        Write-Host "  Found $($computers.Count) computers in AD" -ForegroundColor Green
        Write-Host ""
    }

    Process
    {
        foreach ($c in $computers.Name)
        {
            if (!(Test-Connection -ComputerName $c -Count 1 -Quiet -ErrorAction SilentlyContinue))
            {
                Write-Host "  [offline]  $c" -ForegroundColor DarkYellow
            }
            else
            {
                Write-Host "  [scanning] $c" -ForegroundColor DarkGray

                try
                {
                    # Hard drive
                    Get-WmiObject Win32_LogicalDisk -ComputerName $c -ErrorAction Stop |
                        Select-Object PSComputerName, FreeSpace, Size |
                        Export-Csv "$SaveDirectory\ADDrive_$(Get-Date -Format 'MM_dd_yyyy').csv" `
                            -Append -NoTypeInformation -Encoding UTF8
                }
                catch { Write-Host "    drive query failed: $_" -ForegroundColor DarkGray }

                try
                {
                    # System info — Manufacturer, Model, RAM, Username
                    Get-WmiObject Win32_ComputerSystem -ComputerName $c -ErrorAction Stop |
                        Select-Object PSComputerName, Manufacturer, Model,
                                      PrimaryOwnerName, SystemType,
                                      TotalPhysicalMemory, UserName |
                        Export-Csv "$SaveDirectory\ADMisc_$(Get-Date -Format 'MM_dd_yyyy').csv" `
                            -Append -NoTypeInformation -Encoding UTF8
                }
                catch { Write-Host "    system query failed: $_" -ForegroundColor DarkGray }

                try
                {
                    # ── CPU (new) ──
                    Get-WmiObject Win32_Processor -ComputerName $c -ErrorAction Stop |
                        Select-Object -First 1 PSComputerName, Name, NumberOfCores,
                                               NumberOfLogicalProcessors, AddressWidth |
                        Export-Csv "$SaveDirectory\ADCPU_$(Get-Date -Format 'MM_dd_yyyy').csv" `
                            -Append -NoTypeInformation -Encoding UTF8
                }
                catch { Write-Host "    CPU query failed: $_" -ForegroundColor DarkGray }

                try
                {
                    # ── Serial number (new) ──
                    Get-WmiObject Win32_BIOS -ComputerName $c -ErrorAction Stop |
                        Select-Object PSComputerName, SerialNumber |
                        Export-Csv "$SaveDirectory\ADSerial_$(Get-Date -Format 'MM_dd_yyyy').csv" `
                            -Append -NoTypeInformation -Encoding UTF8
                }
                catch { Write-Host "    serial query failed: $_" -ForegroundColor DarkGray }

                try
                {
                    # Java
                    Get-WmiObject Win32_InstalledWin32Program -ComputerName $c -ErrorAction Stop |
                        Where-Object { $_.Vendor -eq "Oracle" } |
                        Select-Object PSComputerName, Vendor, Version |
                        Export-Csv "$SaveDirectory\ADJAVA_$(Get-Date -Format 'MM_dd_yyyy').csv" `
                            -Append -NoTypeInformation -Encoding UTF8
                }
                catch { Write-Host "    Java query failed: $_" -ForegroundColor DarkGray }

                try
                {
                    # Office (extended to cover 2013, 2016, 2019, 2021, M365)
                    Get-WmiObject Win32_InstalledWin32Program -ComputerName $c -ErrorAction Stop |
                        Where-Object { $_.Name -like "Microsoft Office*" -and
                                       $_.Vendor -eq "Microsoft Corporation" } |
                        Select-Object -First 1 PSComputerName, Vendor, Version |
                        Export-Csv "$SaveDirectory\ADOffice_$(Get-Date -Format 'MM_dd_yyyy').csv" `
                            -Append -NoTypeInformation -Encoding UTF8
                }
                catch { Write-Host "    Office query failed: $_" -ForegroundColor DarkGray }

                try
                {
                    # MAC address — fixed: no hardcoded gateway
                    Get-WmiObject Win32_NetworkAdapterConfiguration -ComputerName $c -ErrorAction Stop |
                        Where-Object { $_.MACAddress -ne $null -and $_.IPEnabled -eq $true } |
                        Select-Object -First 1 PSComputerName, MACAddress |
                        Export-Csv "$SaveDirectory\ADMAC_$(Get-Date -Format 'MM_dd_yyyy').csv" `
                            -Append -NoTypeInformation -Encoding UTF8
                }
                catch { Write-Host "    MAC query failed: $_" -ForegroundColor DarkGray }
            }
        }
    }

    End
    {
        Write-Host ""
        Write-Host "  Merging results..." -ForegroundColor Cyan

        $date    = Get-Date -Format 'MM_dd_yyyy'
        $a       = Import-Csv "$SaveDirectory\adcomp_$date.csv"

        # Helper: build a hashtable keyed by PSComputerName for fast lookup
        function Make-Lookup($file, $key) {
            if (Test-Path $file) {
                Import-Csv $file | Group-Object $key -AsHashTable -AsString
            } else { @{} }
        }

        # ── Hard drive ──
        $a | Add-Member -NotePropertyName "HD Size (GB)"  -NotePropertyValue ""
        $a | Add-Member -NotePropertyName "HD Free (GB)"  -NotePropertyValue ""
        $drives = Make-Lookup "$SaveDirectory\ADDrive_$date.csv" "PSComputerName"
        foreach ($row in $a) {
            $match = $drives[$row.Name]
            if ($match) {
                $first = if ($match -is [array]) { $match[0] } else { $match }
                $row."HD Size (GB)" = "{0:N0}" -f ($first.Size     / 1GB)
                $row."HD Free (GB)" = "{0:N0}" -f ($first.FreeSpace / 1GB)
            }
        }

        # ── System info — combined Make/Model ──
        $a | Add-Member -NotePropertyName "Make / Model"        -NotePropertyValue ""
        $a | Add-Member -NotePropertyName "RAM (GB)"            -NotePropertyValue ""
        $a | Add-Member -NotePropertyName "SystemType"          -NotePropertyValue ""
        $a | Add-Member -NotePropertyName "Assigned User"       -NotePropertyValue ""
        $misc = Make-Lookup "$SaveDirectory\ADMisc_$date.csv" "PSComputerName"
        foreach ($row in $a) {
            $match = $misc[$row.Name]
            if ($match) {
                $m = if ($match -is [array]) { $match[0] } else { $match }
                # ── Combine Manufacturer + Model into one field ──
                $row."Make / Model"  = "$($m.Manufacturer) $($m.Model)".Trim()
                $row."RAM (GB)"      = "{0:N0}" -f ($m.TotalPhysicalMemory / 1GB)
                $row."SystemType"    = $m.SystemType
                $row."Assigned User" = $m.UserName
            }
        }

        # ── CPU (new) ──
        $a | Add-Member -NotePropertyName "CPU"    -NotePropertyValue ""
        $a | Add-Member -NotePropertyName "Cores"  -NotePropertyValue ""
        $cpu = Make-Lookup "$SaveDirectory\ADCPU_$date.csv" "PSComputerName"
        foreach ($row in $a) {
            $match = $cpu[$row.Name]
            if ($match) {
                $m = if ($match -is [array]) { $match[0] } else { $match }
                # Clean up CPU name (remove "Intel(R)", "AMD", "Core(TM)" clutter)
                $row."CPU"   = ($m.Name -replace 'Intel\(R\)|AMD|Core\(TM\)|\s+', ' ').Trim()
                $row."Cores" = $m.NumberOfCores
            }
        }

        # ── Serial number (new) ──
        $a | Add-Member -NotePropertyName "Serial Number" -NotePropertyValue ""
        $serial = Make-Lookup "$SaveDirectory\ADSerial_$date.csv" "PSComputerName"
        foreach ($row in $a) {
            $match = $serial[$row.Name]
            if ($match) {
                $m = if ($match -is [array]) { $match[0] } else { $match }
                $row."Serial Number" = $m.SerialNumber
            }
        }

        # ── Java ──
        $a | Add-Member -NotePropertyName "Java" -NotePropertyValue ""
        $java = Make-Lookup "$SaveDirectory\ADJAVA_$date.csv" "PSComputerName"
        foreach ($row in $a) {
            $match = $java[$row.Name]
            if ($match) {
                $m = if ($match -is [array]) { $match[0] } else { $match }
                $row."Java" = $m.Version
            }
        }

        # ── Office ──
        $a | Add-Member -NotePropertyName "Office" -NotePropertyValue ""
        $office = Make-Lookup "$SaveDirectory\ADOffice_$date.csv" "PSComputerName"
        $officeMap = @{
            "15" = "2013"; "16" = "2016"; "17" = "2019"
            "18" = "2021"; "19" = "M365"
        }
        foreach ($row in $a) {
            $match = $office[$row.Name]
            if ($match) {
                $m       = if ($match -is [array]) { $match[0] } else { $match }
                $major   = $m.Version.Split(".")[0]
                $row."Office" = if ($officeMap[$major]) { $officeMap[$major] } else { $m.Version }
            }
        }

        # ── MAC address ──
        $a | Add-Member -NotePropertyName "MAC Address" -NotePropertyValue ""
        $mac = Make-Lookup "$SaveDirectory\ADMAC_$date.csv" "PSComputerName"
        foreach ($row in $a) {
            $match = $mac[$row.Name]
            if ($match) {
                $m = if ($match -is [array]) { $match[0] } else { $match }
                $row."MAC Address" = $m.MACAddress
            }
        }

        # ── Final export — adnext file, columns ordered to match inventory sheet ──
        $outFile = "$SaveDirectory\adnext_$date.csv"
        $a | Select-Object Name, "Serial Number", "Make / Model", CPU, Cores,
                            "RAM (GB)", "HD Size (GB)", "HD Free (GB)",
                            OperatingSystem, IPv4Address, "MAC Address",
                            "Assigned User", Description, Location,
                            Enabled, LastLogonDate, Java, Office,
                            SystemType, DistinguishedName |
             Export-Csv $outFile -NoTypeInformation -Encoding UTF8

        Write-Host "  Done! Output saved to: $outFile" -ForegroundColor Green
        Write-Host ""
    }
}

# ── Run it ──
Gather-ComputerInfo -SaveDirectory "C:\Inventory"

# To limit to a specific OU, use:
# Gather-ComputerInfo -SaveDirectory "C:\Inventory" -SearchBase "OU=Classrooms,DC=school,DC=local"

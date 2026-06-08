<#
.SYNOPSIS
    Erstellt ein HTML-Dashboard mit einer Übersicht der Entra ID Umgebung.

.DESCRIPTION
    Das Skript prüft beim Start, ob die benötigten Microsoft Graph Module vorhanden sind,
    und installiert fehlende Module automatisch. Anschliessend öffnet sich ein
    Authentifizierungsfenster für den Browser-Login.

    Gesammelte Daten:
    - Benutzer & Lizenzen
    - Gruppen & privilegierte Rollen
    - Geräte (Entra/Intune)
    - Anwendungen & Enterprise Apps

    Das Ergebnis wird als HTML-Datei gespeichert und automatisch im Browser geöffnet.

.PARAMETER OutputPath
    Pfad für die HTML-Ausgabedatei. Standard: .\EntraID-Dashboard_<Datum>.html

.PARAMETER NoOpen
    Wenn gesetzt, wird die HTML-Datei nicht automatisch im Browser geöffnet.

.EXAMPLE
    .\Get-EntraIDDashboard.ps1

.EXAMPLE
    .\Get-EntraIDDashboard.ps1 -OutputPath "C:\Reports\dashboard.html"

.NOTES
    Benötigte Graph-Berechtigungen (mindestens Reader):
    - User.Read.All
    - Group.Read.All
    - Directory.Read.All
    - Device.Read.All
    - DeviceManagementManagedDevices.Read.All
    - Application.Read.All
    - RoleManagement.Read.Directory
    - Organization.Read.All
#>

[CmdletBinding()]
param(
    [string]$OutputPath = ".\EntraID-Dashboard_$(Get-Date -Format 'yyyyMMdd_HHmm').html",
    [switch]$NoOpen
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

#region Module Check & Install

$requiredModules = @(
    "Microsoft.Graph.Authentication",
    "Microsoft.Graph.Users",
    "Microsoft.Graph.Groups",
    "Microsoft.Graph.Identity.DirectoryManagement",
    "Microsoft.Graph.DeviceManagement",
    "Microsoft.Graph.Applications"
)

Write-Host "`n==========================================" -ForegroundColor Cyan
Write-Host "  Entra ID Dashboard Generator" -ForegroundColor White
Write-Host "==========================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "  Prüfe benötigte PowerShell-Module..." -ForegroundColor Cyan

$missingModules = @()
foreach ($mod in $requiredModules) {
    if (-not (Get-Module -ListAvailable -Name $mod)) {
        $missingModules += $mod
    }
}

if ($missingModules.Count -gt 0) {
    Write-Host ""
    Write-Host "  Folgende Module fehlen und werden installiert:" -ForegroundColor Yellow
    $missingModules | ForEach-Object { Write-Host "    - $_" -ForegroundColor Yellow }
    Write-Host ""

    # Prüfen ob NuGet-Provider vorhanden ist
    if (-not (Get-PackageProvider -Name NuGet -ErrorAction SilentlyContinue | Where-Object { $_.Version -ge "2.8.5.201" })) {
        Write-Host "  Installiere NuGet-Provider..." -ForegroundColor Cyan
        Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Force -Scope CurrentUser | Out-Null
    }

    # PSGallery als vertrauenswürdig setzen falls nötig
    $psGallery = Get-PSRepository -Name PSGallery -ErrorAction SilentlyContinue
    if ($psGallery -and $psGallery.InstallationPolicy -ne "Trusted") {
        Write-Host "  Setze PSGallery als vertrauenswürdig..." -ForegroundColor Cyan
        Set-PSRepository -Name PSGallery -InstallationPolicy Trusted
    }

    foreach ($mod in $missingModules) {
        Write-Host "  Installiere $mod ..." -ForegroundColor Cyan
        try {
            Install-Module -Name $mod -Scope CurrentUser -Force -AllowClobber -Repository PSGallery -ErrorAction Stop
            Write-Host "    ✔ $mod installiert" -ForegroundColor Green
        }
        catch {
            Write-Host "    ✘ Fehler bei $mod : $_" -ForegroundColor Red
            Write-Host "    Bitte manuell installieren: Install-Module $mod -Scope CurrentUser" -ForegroundColor Yellow
        }
    }
    Write-Host ""
}
else {
    Write-Host "  ✔ Alle Module vorhanden." -ForegroundColor Green
    Write-Host ""
}

# Module importieren
foreach ($mod in $requiredModules) {
    Import-Module $mod -ErrorAction SilentlyContinue
}

#endregion

#region Helpers

function Write-Step {
    param([string]$Message, [string]$Color = "Cyan")
    Write-Host "  >> $Message" -ForegroundColor $Color
}

function Get-SafeCount {
    param($Collection)
    if ($null -eq $Collection) { return 0 }
    if ($Collection -is [array]) { return $Collection.Count }
    return 1
}

function Format-Number {
    param([int]$Number)
    return $Number.ToString("N0")
}

#endregion

#region Connection

$scopes = @(
    "User.Read.All",
    "Group.Read.All",
    "Directory.Read.All",
    "Device.Read.All",
    "DeviceManagementManagedDevices.Read.All",
    "Application.Read.All",
    "RoleManagement.Read.Directory",
    "Organization.Read.All"
)

Write-Step "Öffne Authentifizierungsfenster — bitte im Browser einloggen..."
try {
    Connect-MgGraph -Scopes $scopes -NoWelcome | Out-Null
    $context = Get-MgContext
    Write-Step "Verbunden als: $($context.Account) | Tenant: $($context.TenantId)" -Color Green
}
catch {
    Write-Host "FEHLER beim Verbinden: $_" -ForegroundColor Red
    exit 1
}

#endregion

#region Data Collection

$data = @{
    GeneratedAt = Get-Date -Format "dd.MM.yyyy HH:mm:ss"
    TenantId    = $context.TenantId
    Account     = $context.Account
}

# --- Organisation ---
Write-Step "Lade Organisations-Informationen..."
try {
    $org = Get-MgOrganization | Select-Object -First 1
    $data["OrgName"]        = $org.DisplayName
    $data["OrgDomain"]      = ($org.VerifiedDomains | Where-Object { $_.IsDefault } | Select-Object -First 1).Name
    $data["OrgCreated"]     = $org.CreatedDateTime
    $data["LicensedSkus"]   = @(Get-MgSubscribedSku)
}
catch {
    Write-Step "Organisations-Info nicht vollständig abrufbar: $_" -Color Yellow
    $data["OrgName"]  = "Unbekannt"
    $data["OrgDomain"] = "-"
    $data["LicensedSkus"] = @()
}

# --- Benutzer ---
Write-Step "Lade Benutzerdaten..."
try {
    $allUsers = @(Get-MgUser -All -Property "Id,DisplayName,UserType,AccountEnabled,SignInActivity,AssignedLicenses,CreatedDateTime,UserPrincipalName" -ErrorAction Stop)

    $data["UserTotal"]    = $allUsers.Count
    $data["UserEnabled"]  = @($allUsers | Where-Object { $_.AccountEnabled -eq $true }).Count
    $data["UserDisabled"] = @($allUsers | Where-Object { $_.AccountEnabled -eq $false }).Count
    $data["UserGuest"]    = @($allUsers | Where-Object { $_.UserType -eq "Guest" }).Count
    $data["UserMember"]   = @($allUsers | Where-Object { $_.UserType -eq "Member" }).Count
    $data["UserLicensed"] = @($allUsers | Where-Object { $_.AssignedLicenses.Count -gt 0 }).Count

    # Inaktive Benutzer (kein Login seit 90 Tagen)
    $cutoff = (Get-Date).AddDays(-90)
    $data["UserInactive"] = @($allUsers | Where-Object {
        $_.UserType -eq "Member" -and
        $_.AccountEnabled -eq $true -and
        ($null -eq $_.SignInActivity -or
         ($null -ne $_.SignInActivity.LastSignInDateTime -and [datetime]$_.SignInActivity.LastSignInDateTime -lt $cutoff))
    }).Count

    # Neue Benutzer (letzten 30 Tage)
    $newCutoff = (Get-Date).AddDays(-30)
    $data["UserNew30d"] = @($allUsers | Where-Object {
        $null -ne $_.CreatedDateTime -and [datetime]$_.CreatedDateTime -gt $newCutoff
    }).Count
}
catch {
    Write-Step "Benutzerdaten nicht vollständig: $_" -Color Yellow
    $data["UserTotal"] = $data["UserEnabled"] = $data["UserDisabled"] = 0
    $data["UserGuest"] = $data["UserMember"] = $data["UserLicensed"] = 0
    $data["UserInactive"] = $data["UserNew30d"] = 0
}

# --- Lizenzen ---
Write-Step "Lade Lizenzdaten..."
$licenseRows = @()
foreach ($sku in $data["LicensedSkus"]) {
    $consumed = $sku.ConsumedUnits
    $total    = $sku.PrepaidUnits.Enabled
    $avail    = $total - $consumed
    $pct      = if ($total -gt 0) { [math]::Round(($consumed / $total) * 100) } else { 0 }
    $licenseRows += [PSCustomObject]@{
        Name      = $sku.SkuPartNumber
        Total     = $total
        Consumed  = $consumed
        Available = $avail
        PctUsed   = $pct
    }
}
$data["LicenseRows"] = $licenseRows | Sort-Object Consumed -Descending

# --- Gruppen ---
Write-Step "Lade Gruppendaten..."
try {
    $allGroups = @(Get-MgGroup -All -Property "Id,DisplayName,GroupTypes,SecurityEnabled,MailEnabled,MembershipRule,CreatedDateTime" -ErrorAction Stop)

    $data["GroupTotal"]    = $allGroups.Count
    $data["GroupSecurity"] = @($allGroups | Where-Object { $_.SecurityEnabled -eq $true -and $_.GroupTypes -notcontains "Unified" }).Count
    $data["GroupM365"]     = @($allGroups | Where-Object { $_.GroupTypes -contains "Unified" }).Count
    $data["GroupDynamic"]  = @($allGroups | Where-Object { $_.GroupTypes -contains "DynamicMembership" }).Count
    $data["GroupMail"]     = @($allGroups | Where-Object { $_.MailEnabled -eq $true }).Count
}
catch {
    Write-Step "Gruppendaten nicht vollständig: $_" -Color Yellow
    $data["GroupTotal"] = $data["GroupSecurity"] = $data["GroupM365"] = 0
    $data["GroupDynamic"] = $data["GroupMail"] = 0
}

# --- Privilegierte Rollen ---
Write-Step "Lade Rollenzuweisungen..."
try {
    $criticalRoles = @(
        "Global Administrator",
        "Privileged Role Administrator",
        "User Administrator",
        "Exchange Administrator",
        "SharePoint Administrator",
        "Intune Administrator",
        "Security Administrator",
        "Compliance Administrator",
        "Application Administrator",
        "Cloud Application Administrator",
        "Hybrid Identity Administrator",
        "Conditional Access Administrator"
    )

    $roles = @(Get-MgDirectoryRole -All -ErrorAction Stop)

    $roleRows      = @()
    $roleMembersMap = @{}   # key = safe role name, value = array of {Name, UPN}
    foreach ($role in ($roles | Where-Object { $criticalRoles -contains $_.DisplayName })) {
        $members = @(Get-MgDirectoryRoleMember -DirectoryRoleId $role.Id -ErrorAction SilentlyContinue)
        $roleRows += [PSCustomObject]@{
            RoleName    = $role.DisplayName
            MemberCount = $members.Count
            IsCritical  = ($role.DisplayName -eq "Global Administrator")
        }
        $safeKey = "Role" + ($role.DisplayName -replace "[^a-zA-Z0-9]", "")
        $roleMembersMap[$safeKey] = @($members | ForEach-Object {
            $mId = $_.Id
            $u   = if ($allUsers) { $allUsers | Where-Object { $_.Id -eq $mId } | Select-Object -First 1 } else { $null }
            if ($u) { [PSCustomObject]@{ Name = $u.DisplayName; UPN = $u.UserPrincipalName } }
            else    { [PSCustomObject]@{ Name = $mId; UPN = "-" } }
        } | Where-Object { $null -ne $_ })
    }
    $globalAdminMembers = if ($roleMembersMap.ContainsKey("RoleGlobalAdministrator")) { $roleMembersMap["RoleGlobalAdministrator"] } else { @() }
    $data["RoleRows"]            = $roleRows | Sort-Object MemberCount -Descending
    $data["RoleAssignmentsTotal"]= ($roleRows | Measure-Object MemberCount -Sum).Sum
    if ($null -eq $data["RoleAssignmentsTotal"]) { $data["RoleAssignmentsTotal"] = 0 }
    $data["GlobalAdminCount"] = (@($roleRows | Where-Object { $_.RoleName -eq "Global Administrator" }) | Select-Object -First 1).MemberCount
    if ($null -eq $data["GlobalAdminCount"]) { $data["GlobalAdminCount"] = 0 }
}
catch {
    Write-Step "Rollendaten nicht vollständig: $_" -Color Yellow
    $data["RoleAssignmentsTotal"] = 0
    $data["RoleRows"]             = @()
    $data["GlobalAdminCount"]     = 0
    $globalAdminMembers           = @()
    $roleMembersMap               = @{}
}

# --- Geräte ---
Write-Step "Lade Gerätedaten..."
try {
    $allDevices = @(Get-MgDevice -All -Property "Id,DisplayName,OperatingSystem,OperatingSystemVersion,TrustType,IsCompliant,IsManaged,ApproximateLastSignInDateTime,RegisteredDateTime" -ErrorAction Stop)

    $data["DeviceTotal"]    = $allDevices.Count
    $data["DeviceManaged"]  = @($allDevices | Where-Object { $_.IsManaged -eq $true }).Count
    $data["DeviceCompliant"]= @($allDevices | Where-Object { $_.IsCompliant -eq $true }).Count
    $data["DeviceWindows"]  = @($allDevices | Where-Object { $_.OperatingSystem -like "*Windows*" }).Count
    $data["DeviceMac"]      = @($allDevices | Where-Object { $_.OperatingSystem -like "*macOS*" -or $_.OperatingSystem -like "*Mac*" }).Count
    $data["DeviceIOS"]      = @($allDevices | Where-Object { $_.OperatingSystem -like "*iOS*" }).Count
    $data["DeviceAndroid"]  = @($allDevices | Where-Object { $_.OperatingSystem -like "*Android*" }).Count
    $data["DeviceOther"]    = $data["DeviceTotal"] - $data["DeviceWindows"] - $data["DeviceMac"] - $data["DeviceIOS"] - $data["DeviceAndroid"]
    if ($data["DeviceOther"] -lt 0) { $data["DeviceOther"] = 0 }

    # Join types
    $data["DeviceAADJoined"]     = @($allDevices | Where-Object { $_.TrustType -eq "AzureAd" }).Count
    $data["DeviceHybridJoined"]  = @($allDevices | Where-Object { $_.TrustType -eq "ServerAd" }).Count
    $data["DeviceRegistered"]    = @($allDevices | Where-Object { $_.TrustType -eq "Workplace" }).Count
}
catch {
    Write-Step "Gerätedaten nicht vollständig: $_" -Color Yellow
    "DeviceTotal","DeviceManaged","DeviceCompliant","DeviceWindows","DeviceMac","DeviceIOS","DeviceAndroid","DeviceOther","DeviceAADJoined","DeviceHybridJoined","DeviceRegistered" | ForEach-Object { $data[$_] = 0 }
}

# --- Anwendungen ---
Write-Step "Lade Anwendungsdaten..."
try {
    $appRegs       = @(Get-MgApplication -All -Property "Id,DisplayName,CreatedDateTime,SignInAudience" -ErrorAction Stop)
    $enterpriseApps= @(Get-MgServicePrincipal -All -Property "Id,DisplayName,ServicePrincipalType,AppId,AccountEnabled,Tags" -ErrorAction Stop)

    $data["AppRegTotal"]        = $appRegs.Count
    $data["AppRegSingleTenant"] = @($appRegs | Where-Object { $_.SignInAudience -eq "AzureADMyOrg" }).Count
    $data["AppRegMultiTenant"]  = @($appRegs | Where-Object { $_.SignInAudience -ne "AzureADMyOrg" }).Count

    $data["EntAppTotal"]        = $enterpriseApps.Count
    $data["EntAppEnabled"]      = @($enterpriseApps | Where-Object { $_.AccountEnabled -eq $true }).Count
    $data["EntAppMicrosoft"]    = @($enterpriseApps | Where-Object { $_.Tags -contains "WindowsAzureActiveDirectoryIntegratedApp" }).Count

    # Neue App-Registrierungen (letzten 30 Tage)
    $newAppCutoff = (Get-Date).AddDays(-30)
    $data["AppRegNew30d"] = @($appRegs | Where-Object {
        $null -ne $_.CreatedDateTime -and [datetime]$_.CreatedDateTime -gt $newAppCutoff
    }).Count
}
catch {
    Write-Step "App-Daten nicht vollständig: $_" -Color Yellow
    "AppRegTotal","AppRegSingleTenant","AppRegMultiTenant","EntAppTotal","EntAppEnabled","EntAppMicrosoft","AppRegNew30d" | ForEach-Object { $data[$_] = 0 }
}

Write-Step "Datensammlung abgeschlossen." -Color Green

#endregion

#region Detail HTML Builders

$DL = 20  # max rows per dropdown

function Esc([string]$s) { if (-not $s) { return "-" }; $s -replace '&','&amp;' -replace '<','&lt;' -replace '>','&gt;' }
function Fd([object]$d)  { if (-not $d)  { return "-" }; try { ([datetime]$d).ToString("dd.MM.yy") } catch { "-" } }

function New-Dtbl {
    param([string[]]$H, [object[]]$All, [scriptblock]$Rb, [int]$L = 20)
    if (-not $All -or $All.Count -eq 0) { return "<p class='no-data'>Keine Einträge vorhanden</p>" }
    $shown = @($All | Select-Object -First $L)
    $more  = $All.Count - $shown.Count
    $hdr   = ($H | ForEach-Object { "<th>$_</th>" }) -join ""
    $tbody = ($shown | ForEach-Object { $item = $_; & $Rb $item }) -join ""
    if ($more) { $tbody += "<tr class='more-row'><td colspan='$($H.Count)'>… und $more weitere</td></tr>" }
    "<table class='dtbl'><thead><tr>$hdr</tr></thead><tbody>$tbody</tbody></table>"
}

# Benutzer
$dUserTotal = if ($allUsers) {
    New-Dtbl -H @("Name","UPN","Erstellt") -All @($allUsers | Sort-Object CreatedDateTime -Descending) -L $DL -Rb {
        param($u) "<tr><td>$(Esc $u.DisplayName)</td><td>$(Esc $u.UserPrincipalName)</td><td>$(Fd $u.CreatedDateTime)</td></tr>"
    }
} else { "<p class='no-data'>Keine Daten</p>" }

$dUserDisabled = if ($allUsers) {
    New-Dtbl -H @("Name","UPN") -All @($allUsers | Where-Object { $_.AccountEnabled -eq $false }) -L $DL -Rb {
        param($u) "<tr><td>$(Esc $u.DisplayName)</td><td>$(Esc $u.UserPrincipalName)</td></tr>"
    }
} else { "<p class='no-data'>Keine Daten</p>" }

$dUserGuest = if ($allUsers) {
    New-Dtbl -H @("Name","UPN") -All @($allUsers | Where-Object { $_.UserType -eq "Guest" }) -L $DL -Rb {
        param($u) "<tr><td>$(Esc $u.DisplayName)</td><td>$(Esc $u.UserPrincipalName)</td></tr>"
    }
} else { "<p class='no-data'>Keine Daten</p>" }

$dUserInactive = if ($allUsers) {
    $cut90 = (Get-Date).AddDays(-90)
    New-Dtbl -H @("Name","UPN","Letzter Login") -L $DL -All @($allUsers | Where-Object {
        $_.UserType -eq "Member" -and $_.AccountEnabled -eq $true -and
        ($null -eq $_.SignInActivity -or ($_.SignInActivity.LastSignInDateTime -and [datetime]$_.SignInActivity.LastSignInDateTime -lt $cut90))
    }) -Rb {
        param($u)
        $last = if ($u.SignInActivity -and $u.SignInActivity.LastSignInDateTime) { Fd $u.SignInActivity.LastSignInDateTime } else { "Nie" }
        "<tr><td>$(Esc $u.DisplayName)</td><td>$(Esc $u.UserPrincipalName)</td><td>$last</td></tr>"
    }
} else { "<p class='no-data'>Keine Daten</p>" }

$dUserNew = if ($allUsers) {
    $cut30 = (Get-Date).AddDays(-30)
    New-Dtbl -H @("Name","UPN","Erstellt") -L $DL -All @($allUsers | Where-Object { $_.CreatedDateTime -and [datetime]$_.CreatedDateTime -gt $cut30 } | Sort-Object CreatedDateTime -Descending) -Rb {
        param($u) "<tr><td>$(Esc $u.DisplayName)</td><td>$(Esc $u.UserPrincipalName)</td><td>$(Fd $u.CreatedDateTime)</td></tr>"
    }
} else { "<p class='no-data'>Keine Daten</p>" }

# Gruppen
$dGroupSecurity = if ($allGroups) {
    New-Dtbl -H @("Name") -L $DL -All @($allGroups | Where-Object { $_.SecurityEnabled -eq $true -and $_.GroupTypes -notcontains "Unified" } | Sort-Object DisplayName) -Rb {
        param($g) "<tr><td>$(Esc $g.DisplayName)</td></tr>"
    }
} else { "<p class='no-data'>Keine Daten</p>" }

$dGroupM365 = if ($allGroups) {
    New-Dtbl -H @("Name") -L $DL -All @($allGroups | Where-Object { $_.GroupTypes -contains "Unified" } | Sort-Object DisplayName) -Rb {
        param($g) "<tr><td>$(Esc $g.DisplayName)</td></tr>"
    }
} else { "<p class='no-data'>Keine Daten</p>" }

$dGroupDynamic = if ($allGroups) {
    New-Dtbl -H @("Name","Regel") -L $DL -All @($allGroups | Where-Object { $_.GroupTypes -contains "DynamicMembership" } | Sort-Object DisplayName) -Rb {
        param($g)
        $rule = if ($g.MembershipRule) { $g.MembershipRule.Substring(0,[Math]::Min(55,$g.MembershipRule.Length)) + "…" } else { "-" }
        "<tr><td>$(Esc $g.DisplayName)</td><td title='$(Esc $g.MembershipRule)' style='font-family:monospace;font-size:10px'>$(Esc $rule)</td></tr>"
    }
} else { "<p class='no-data'>Keine Daten</p>" }

$dGroupMail = if ($allGroups) {
    New-Dtbl -H @("Name") -L $DL -All @($allGroups | Where-Object { $_.MailEnabled -eq $true } | Sort-Object DisplayName) -Rb {
        param($g) "<tr><td>$(Esc $g.DisplayName)</td></tr>"
    }
} else { "<p class='no-data'>Keine Daten</p>" }

$dGlobalAdmins = if ($globalAdminMembers -and $globalAdminMembers.Count -gt 0) {
    New-Dtbl -H @("Name","UPN") -L $DL -All $globalAdminMembers -Rb {
        param($m) "<tr><td>$(Esc $m.Name)</td><td>$(Esc $m.UPN)</td></tr>"
    }
} else { "<p class='no-data'>Keine Global Admins gefunden</p>" }

# Detailansicht pro privilegierter Rolle
$roleDetailHtml = @{}
foreach ($key in $roleMembersMap.Keys) {
    $members = $roleMembersMap[$key]
    $roleDetailHtml[$key] = if ($members -and $members.Count -gt 0) {
        New-Dtbl -H @("Name","UPN") -L $DL -All $members -Rb {
            param($m) "<tr><td>$(Esc $m.Name)</td><td>$(Esc $m.UPN)</td></tr>"
        }
    } else { "<p class='no-data'>Keine Mitglieder in dieser Rolle</p>" }
}

# Geräte
$dDeviceAll = if ($allDevices) {
    New-Dtbl -H @("Name","OS","Version","Mgd","OK") -L $DL -All @($allDevices | Sort-Object DisplayName) -Rb {
        param($d)
        $mgd = if ($d.IsManaged) { "✔" } else { "✘" }
        $cmp = if ($d.IsCompliant) { "✔" } else { "✘" }
        "<tr><td>$(Esc $d.DisplayName)</td><td>$(Esc $d.OperatingSystem)</td><td>$(Esc $d.OperatingSystemVersion)</td><td>$mgd</td><td>$cmp</td></tr>"
    }
} else { "<p class='no-data'>Keine Daten</p>" }

$dDeviceManaged = if ($allDevices) {
    New-Dtbl -H @("Name","OS","Konform") -L $DL -All @($allDevices | Where-Object { $_.IsManaged } | Sort-Object DisplayName) -Rb {
        param($d)
        $cmp = if ($d.IsCompliant) { "✔" } else { "✘" }
        "<tr><td>$(Esc $d.DisplayName)</td><td>$(Esc $d.OperatingSystem)</td><td>$cmp</td></tr>"
    }
} else { "<p class='no-data'>Keine Daten</p>" }

$dDeviceCompliant = if ($allDevices) {
    New-Dtbl -H @("Name","OS") -L $DL -All @($allDevices | Where-Object { $_.IsCompliant } | Sort-Object DisplayName) -Rb {
        param($d) "<tr><td>$(Esc $d.DisplayName)</td><td>$(Esc $d.OperatingSystem)</td></tr>"
    }
} else { "<p class='no-data'>Keine Daten</p>" }

$dDeviceWindows = if ($allDevices) {
    New-Dtbl -H @("Name","Version") -L $DL -All @($allDevices | Where-Object { $_.OperatingSystem -like "*Windows*" } | Sort-Object DisplayName) -Rb {
        param($d) "<tr><td>$(Esc $d.DisplayName)</td><td>$(Esc $d.OperatingSystemVersion)</td></tr>"
    }
} else { "<p class='no-data'>Keine Daten</p>" }

$dDeviceMac = if ($allDevices) {
    New-Dtbl -H @("Name","Version") -L $DL -All @($allDevices | Where-Object { $_.OperatingSystem -like "*macOS*" -or $_.OperatingSystem -like "*Mac*" } | Sort-Object DisplayName) -Rb {
        param($d) "<tr><td>$(Esc $d.DisplayName)</td><td>$(Esc $d.OperatingSystemVersion)</td></tr>"
    }
} else { "<p class='no-data'>Keine Daten</p>" }

$dDeviceIOS = if ($allDevices) {
    New-Dtbl -H @("Name","Version") -L $DL -All @($allDevices | Where-Object { $_.OperatingSystem -like "*iOS*" } | Sort-Object DisplayName) -Rb {
        param($d) "<tr><td>$(Esc $d.DisplayName)</td><td>$(Esc $d.OperatingSystemVersion)</td></tr>"
    }
} else { "<p class='no-data'>Keine Daten</p>" }

$dDeviceAndroid = if ($allDevices) {
    New-Dtbl -H @("Name","Version") -L $DL -All @($allDevices | Where-Object { $_.OperatingSystem -like "*Android*" } | Sort-Object DisplayName) -Rb {
        param($d) "<tr><td>$(Esc $d.DisplayName)</td><td>$(Esc $d.OperatingSystemVersion)</td></tr>"
    }
} else { "<p class='no-data'>Keine Daten</p>" }

# Apps
$dAppRegAll = if ($appRegs) {
    New-Dtbl -H @("Name","Audience","Erstellt") -L $DL -All @($appRegs | Sort-Object DisplayName) -Rb {
        param($a) "<tr><td>$(Esc $a.DisplayName)</td><td>$(Esc $a.SignInAudience)</td><td>$(Fd $a.CreatedDateTime)</td></tr>"
    }
} else { "<p class='no-data'>Keine Daten</p>" }

$dAppSingle = if ($appRegs) {
    New-Dtbl -H @("Name","Erstellt") -L $DL -All @($appRegs | Where-Object { $_.SignInAudience -eq "AzureADMyOrg" } | Sort-Object DisplayName) -Rb {
        param($a) "<tr><td>$(Esc $a.DisplayName)</td><td>$(Fd $a.CreatedDateTime)</td></tr>"
    }
} else { "<p class='no-data'>Keine Daten</p>" }

$dAppMulti = if ($appRegs) {
    New-Dtbl -H @("Name","Audience","Erstellt") -L $DL -All @($appRegs | Where-Object { $_.SignInAudience -ne "AzureADMyOrg" } | Sort-Object DisplayName) -Rb {
        param($a) "<tr><td>$(Esc $a.DisplayName)</td><td>$(Esc $a.SignInAudience)</td><td>$(Fd $a.CreatedDateTime)</td></tr>"
    }
} else { "<p class='no-data'>Keine Daten</p>" }

$dAppNew = if ($appRegs) {
    $cutApp = (Get-Date).AddDays(-30)
    New-Dtbl -H @("Name","Erstellt") -L $DL -All @($appRegs | Where-Object { $_.CreatedDateTime -and [datetime]$_.CreatedDateTime -gt $cutApp } | Sort-Object CreatedDateTime -Descending) -Rb {
        param($a) "<tr><td>$(Esc $a.DisplayName)</td><td>$(Fd $a.CreatedDateTime)</td></tr>"
    }
} else { "<p class='no-data'>Keine Daten</p>" }

$dEntApps = if ($enterpriseApps) {
    New-Dtbl -H @("Name","Aktiviert") -L $DL -All @($enterpriseApps | Sort-Object DisplayName) -Rb {
        param($a)
        $en = if ($a.AccountEnabled) { "✔" } else { "✘" }
        "<tr><td>$(Esc $a.DisplayName)</td><td>$en</td></tr>"
    }
} else { "<p class='no-data'>Keine Daten</p>" }

$dEntEnabled = if ($enterpriseApps) {
    New-Dtbl -H @("Name") -L $DL -All @($enterpriseApps | Where-Object { $_.AccountEnabled } | Sort-Object DisplayName) -Rb {
        param($a) "<tr><td>$(Esc $a.DisplayName)</td></tr>"
    }
} else { "<p class='no-data'>Keine Daten</p>" }

$dEntMicrosoft = if ($enterpriseApps) {
    New-Dtbl -H @("Name") -L $DL -All @($enterpriseApps | Where-Object { $_.Tags -contains "WindowsAzureActiveDirectoryIntegratedApp" } | Sort-Object DisplayName) -Rb {
        param($a) "<tr><td>$(Esc $a.DisplayName)</td></tr>"
    }
} else { "<p class='no-data'>Keine Daten</p>" }

#endregion

#region HTML Generation

function New-StatCard {
    param(
        [string]$Icon, [string]$Label, [string]$Value,
        [string]$Sub = "", [string]$Color = "#0078d4",
        [string]$Badge = "", [string]$BadgeColor = "#107c10",
        [string]$DetailKey = ""
    )
    $badgeHtml = if ($Badge) { "<span class='badge' style='background:$BadgeColor'>$Badge</span>" } else { "" }
    $subHtml   = if ($Sub)   { "<div class='stat-sub'>$Sub</div>" } else { "" }
    $safeLabel = $Label -replace "'", "&#39;"

    if ($DetailKey) {
        $arrow     = "<span class='expand-arrow'>›</span>"
        $cardClass = "stat-card expandable"
        $attrs     = "data-key=""$DetailKey"" onclick=""showPanel('$DetailKey','$safeLabel',$([char]39)$Icon$([char]39))"""
    } else {
        $arrow     = ""
        $cardClass = "stat-card"
        $attrs     = ""
    }
    return @"
<div class="$cardClass" $attrs>
  <div class="stat-header">
    <div class="stat-icon" style="background:${Color}20; color:$Color">$Icon</div>
    <div class="stat-body">
      <div class="stat-value">$Value $badgeHtml</div>
      <div class="stat-label">$Label$arrow</div>
      $subHtml
    </div>
  </div>
</div>
"@
}

function New-ProgressBar {
    param([string]$Label, [int]$Value, [int]$Total, [string]$Color = "#0078d4")
    $pct = if ($Total -gt 0) { [math]::Round(($Value / $Total) * 100) } else { 0 }
    $pctColor = if ($pct -gt 90) { "#d13438" } elseif ($pct -gt 75) { "#ff8c00" } else { $Color }
    return @"
<div class="progress-row">
    <div class="progress-label">
        <span>$Label</span>
        <span>$Value / $Total ($pct%)</span>
    </div>
    <div class="progress-bar-bg">
        <div class="progress-bar-fill" style="width:${pct}%; background:$pctColor"></div>
    </div>
</div>
"@
}

function New-TableRow {
    param([string[]]$Cells, [string]$RowClass = "")
    $cells = ($Cells | ForEach-Object { "<td>$_</td>" }) -join ""
    return "<tr class='$RowClass'>$cells</tr>"
}

# Templates für das Detail-Panel
$templates = [ordered]@{
    "UserTotal"      = $dUserTotal
    "UserDisabled"   = $dUserDisabled
    "UserGuest"      = $dUserGuest
    "UserInactive"   = $dUserInactive
    "UserNew"        = $dUserNew
    "GroupSecurity"  = $dGroupSecurity
    "GroupM365"      = $dGroupM365
    "GroupDynamic"   = $dGroupDynamic
    "GroupMail"      = $dGroupMail
    "GlobalAdmins"   = $dGlobalAdmins
    "DeviceAll"      = $dDeviceAll
    "DeviceManaged"  = $dDeviceManaged
    "DeviceCompliant"= $dDeviceCompliant
    "DeviceWin"      = $dDeviceWindows
    "DeviceMac"      = $dDeviceMac
    "DeviceIOS"      = $dDeviceIOS
    "DeviceAndroid"  = $dDeviceAndroid
    "AppRegAll"      = $dAppRegAll
    "AppSingle"      = $dAppSingle
    "AppMulti"       = $dAppMulti
    "AppNew"         = $dAppNew
    "EntApps"        = $dEntApps
    "EntEnabled"     = $dEntEnabled
    "EntMicrosoft"   = $dEntMicrosoft
}
# Rollen-Templates hinzufügen
foreach ($key in $roleDetailHtml.Keys) {
    $templates[$key] = $roleDetailHtml[$key]
}

$templateHtml = ($templates.GetEnumerator() | ForEach-Object {
    "<template id='d-$($_.Key)'>$($_.Value)</template>"
}) -join "`n"

# Rollen-Tabelle (Zeilen anklickbar wenn Mitglieder vorhanden)
$roleTableRows = ($data["RoleRows"] | ForEach-Object {
    $critClass = if ($_.IsCritical) { "critical-row" } else { "" }
    $warn      = if ($_.IsCritical -and $_.MemberCount -gt 3) { " ⚠️" } else { "" }
    $safeKey   = "Role" + ($_.RoleName -replace "[^a-zA-Z0-9]", "")
    $safeLabel = $_.RoleName -replace "'", "&#39;"
    if ($_.MemberCount -gt 0) {
        $arrow = "<span style='color:var(--blue);font-size:11px;margin-left:4px'>›</span>"
        "<tr class='$critClass role-clickable' onclick=""showPanel('$safeKey','$safeLabel','🔐')"" title='Mitglieder anzeigen'><td>$($_.RoleName)$arrow</td><td>$($_.MemberCount)$warn</td></tr>"
    } else {
        "<tr class='$critClass'><td>$($_.RoleName)</td><td>$($_.MemberCount)$warn</td></tr>"
    }
}) -join ""

# Lizenz-Tabelle
$licTableRows = ($data["LicenseRows"] | Select-Object -First 10 | ForEach-Object {
    $pctColor = if ($_.PctUsed -gt 90) { "color:#d13438; font-weight:600" } elseif ($_.PctUsed -gt 75) { "color:#ff8c00" } else { "" }
    "<tr><td>$($_.Name)</td><td>$(Format-Number $_.Total)</td><td>$(Format-Number $_.Consumed)</td><td>$(Format-Number $_.Available)</td><td style='$pctColor'>$($_.PctUsed)%</td></tr>"
}) -join ""

# OS Donut-Daten (JSON für Chart)
$osData = @{
    labels = @("Windows", "macOS", "iOS", "Android", "Sonstige")
    values = @($data["DeviceWindows"], $data["DeviceMac"], $data["DeviceIOS"], $data["DeviceAndroid"], $data["DeviceOther"])
    colors = @("#0078d4", "#555555", "#555555", "#3ddc84", "#888888")
} | ConvertTo-Json -Compress

# Benutzertyp-Donut
$userTypeData = @{
    labels = @("Mitglieder", "Gäste")
    values = @($data["UserMember"], $data["UserGuest"])
    colors = @("#0078d4", "#8764b8")
} | ConvertTo-Json -Compress

# Join-Typ-Donut
$joinTypeData = @{
    labels = @("Entra Joined", "Hybrid Joined", "Registered")
    values = @($data["DeviceAADJoined"], $data["DeviceHybridJoined"], $data["DeviceRegistered"])
    colors = @("#0078d4", "#107c10", "#8764b8")
} | ConvertTo-Json -Compress

$globalAdminWarn = if ($data["GlobalAdminCount"] -gt 3) {
    "<div class='alert alert-warn'>⚠️ <strong>$($data['GlobalAdminCount']) Global Administratoren</strong> — Microsoft empfiehlt maximal 2–4. Überprüfen Sie diese Konten regelmässig.</div>"
} else { "" }

$html = @"
<!DOCTYPE html>
<html lang="de">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Entra ID Dashboard — $($data['OrgName'])</title>
<style>
  :root {
    --bg: #f3f2f1;
    --surface: #ffffff;
    --border: #edebe9;
    --text: #201f1e;
    --text-muted: #605e5c;
    --blue: #0078d4;
    --green: #107c10;
    --orange: #ff8c00;
    --red: #d13438;
    --purple: #8764b8;
    --radius: 8px;
    --shadow: 0 1px 3px rgba(0,0,0,.1);
  }
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body { font-family: 'Segoe UI', system-ui, sans-serif; background: var(--bg); color: var(--text); font-size: 14px; }

  /* Header */
  .header { background: linear-gradient(135deg, #0078d4, #106ebe); color: white; padding: 28px 32px; }
  .header-top { display: flex; align-items: center; gap: 16px; margin-bottom: 8px; }
  .header-logo { font-size: 32px; }
  .header h1 { font-size: 24px; font-weight: 600; }
  .header-meta { font-size: 13px; opacity: .8; display: flex; gap: 24px; flex-wrap: wrap; }
  .header-meta span::before { content: "• "; }

  /* Layout */
  .container { max-width: 1400px; margin: 0 auto; padding: 24px 32px; }
  .section { margin-bottom: 32px; }
  .section-title { font-size: 16px; font-weight: 600; color: var(--text); margin-bottom: 16px; padding-bottom: 8px; border-bottom: 2px solid var(--blue); display: flex; align-items: center; gap: 8px; }
  .section-title span { font-size: 18px; }

  /* Stat Cards */
  .stat-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(190px, 1fr)); gap: 12px; }
  .stat-card { background: var(--surface); border-radius: var(--radius); padding: 16px; box-shadow: var(--shadow); border: 1px solid var(--border); display: flex; flex-direction: column; }
  .stat-header { display: flex; align-items: flex-start; gap: 12px; }
  .stat-card.expandable { cursor: pointer; transition: border-color .15s; }
  .stat-card.expandable:hover { border-color: var(--blue); }
  .stat-card.open { border-color: var(--blue); box-shadow: 0 0 0 2px rgba(0,120,212,.15); }
  .stat-icon { width: 40px; height: 40px; border-radius: 8px; display: flex; align-items: center; justify-content: center; font-size: 18px; flex-shrink: 0; }
  .stat-value { font-size: 22px; font-weight: 700; color: var(--text); line-height: 1; }
  .stat-label { font-size: 12px; color: var(--text-muted); margin-top: 3px; }
  .stat-sub { font-size: 11px; color: var(--text-muted); margin-top: 4px; }
  .badge { background: var(--green); color: white; font-size: 10px; font-weight: 600; padding: 2px 6px; border-radius: 10px; vertical-align: middle; margin-left: 4px; }
  .expand-arrow { display: inline-block; font-size: 13px; font-weight: 700; color: var(--blue); margin-left: 3px; transition: transform .2s; line-height: 1; vertical-align: middle; }
  .stat-card.open .expand-arrow { transform: rotate(90deg); }

  /* Detail Panel */
  .detail-panel { position: fixed; bottom: 0; left: 0; right: 0; background: #fff; border-top: 2px solid var(--blue); box-shadow: 0 -6px 28px rgba(0,0,0,.16); max-height: 360px; display: flex; flex-direction: column; transform: translateY(100%); transition: transform .25s cubic-bezier(.4,0,.2,1); z-index: 1000; }
  .detail-panel.open { transform: translateY(0); }
  .panel-header { display: flex; align-items: center; justify-content: space-between; padding: 10px 24px; background: #f8f7f6; border-bottom: 1px solid var(--border); flex-shrink: 0; }
  .panel-title-row { display: flex; align-items: center; gap: 10px; }
  .panel-icon { font-size: 18px; }
  .panel-title { font-weight: 600; font-size: 15px; color: var(--text); }
  .panel-count { font-size: 12px; color: var(--text-muted); margin-left: 6px; }
  .panel-close { background: none; border: 1px solid var(--border); cursor: pointer; font-size: 15px; color: var(--text-muted); padding: 4px 12px; border-radius: 6px; line-height: 1.4; transition: all .15s; font-family: inherit; }
  .panel-close:hover { background: #edebe9; color: var(--text); border-color: #c8c6c4; }
  .panel-body { overflow-y: auto; padding: 16px 24px 24px; flex: 1; }
  .dtbl { width: 100%; border-collapse: collapse; font-size: 13px; }
  .dtbl th { padding: 7px 10px; background: #f8f7f6; color: var(--text-muted); font-size: 11px; text-transform: uppercase; letter-spacing: .4px; border-bottom: 2px solid var(--border); text-align: left; white-space: nowrap; position: sticky; top: 0; }
  .dtbl td { padding: 7px 10px; border-bottom: 1px solid #f3f2f1; }
  .dtbl tr:last-child td { border-bottom: none; }
  .dtbl tr:hover td { background: #faf9f8; }
  .more-row td { color: var(--text-muted); font-style: italic; text-align: center; padding: 8px; }
  .no-data { color: var(--text-muted); font-size: 13px; font-style: italic; padding: 8px 0; margin: 0; }

  /* Two-column layout */
  .two-col { display: grid; grid-template-columns: 1fr 1fr; gap: 20px; }
  .three-col { display: grid; grid-template-columns: 1fr 1fr 1fr; gap: 20px; }

  /* Cards */
  .card { background: var(--surface); border-radius: var(--radius); padding: 20px; box-shadow: var(--shadow); border: 1px solid var(--border); }
  .card-title { font-size: 13px; font-weight: 600; color: var(--text-muted); text-transform: uppercase; letter-spacing: .5px; margin-bottom: 16px; }

  /* Tables */
  table { width: 100%; border-collapse: collapse; font-size: 13px; }
  th { text-align: left; padding: 8px 10px; background: #f8f7f6; color: var(--text-muted); font-weight: 600; font-size: 11px; text-transform: uppercase; letter-spacing: .4px; border-bottom: 2px solid var(--border); }
  td { padding: 9px 10px; border-bottom: 1px solid var(--border); }
  tr:last-child td { border-bottom: none; }
  tr:hover td { background: #faf9f8; }
  .critical-row td { background: #fff4ce; }
  .critical-row td:first-child { font-weight: 600; }
  .role-clickable { cursor: pointer; }
  .role-clickable:hover td { background: #eff6fc !important; }

  /* Progress bars */
  .progress-row { margin-bottom: 12px; }
  .progress-label { display: flex; justify-content: space-between; font-size: 12px; color: var(--text-muted); margin-bottom: 4px; }
  .progress-bar-bg { background: #f3f2f1; border-radius: 4px; height: 8px; overflow: hidden; }
  .progress-bar-fill { height: 100%; border-radius: 4px; transition: width .3s; }

  /* Donut chart container */
  .chart-wrap { display: flex; align-items: center; gap: 20px; }
  .chart-legend { flex: 1; }
  .legend-item { display: flex; align-items: center; gap: 8px; margin-bottom: 8px; font-size: 13px; }
  .legend-dot { width: 10px; height: 10px; border-radius: 50%; flex-shrink: 0; }
  .legend-val { margin-left: auto; font-weight: 600; color: var(--text); }

  /* Alerts */
  .alert { padding: 12px 16px; border-radius: var(--radius); margin-bottom: 16px; font-size: 13px; }
  .alert-warn { background: #fff4ce; border-left: 4px solid var(--orange); }
  .alert-info { background: #eff6fc; border-left: 4px solid var(--blue); }

  /* Footer */
  .footer { text-align: center; padding: 24px; color: var(--text-muted); font-size: 12px; }

  @media (max-width: 900px) {
    .two-col, .three-col { grid-template-columns: 1fr; }
    .container { padding: 16px; }
  }
</style>
</head>
<body>

<div class="header">
  <div class="header-top">
    <div class="header-logo">🛡️</div>
    <div>
      <h1>Entra ID Dashboard — $($data['OrgName'])</h1>
    </div>
  </div>
  <div class="header-meta">
    <span>$($data['OrgDomain'])</span>
    <span>Tenant: $($data['TenantId'])</span>
    <span>Erstellt: $($data['GeneratedAt'])</span>
    <span>Account: $($data['Account'])</span>
  </div>
</div>

<div class="container">

  <!-- Alerts -->
  $globalAdminWarn

  <!-- BENUTZER & LIZENZEN -->
  <div class="section">
    <div class="section-title"><span>👥</span> Benutzer &amp; Lizenzen</div>

    <div class="stat-grid" style="margin-bottom:20px">
      $(New-StatCard -Icon "👥" -Label "Benutzer gesamt" -Value (Format-Number $data['UserTotal']) -Color "#0078d4" -DetailKey "UserTotal")
      $(New-StatCard -Icon "✅" -Label "Aktiviert" -Value (Format-Number $data['UserEnabled']) -Color "#107c10")
      $(New-StatCard -Icon "🚫" -Label "Deaktiviert" -Value (Format-Number $data['UserDisabled']) -Color "#d13438" -DetailKey "UserDisabled")
      $(New-StatCard -Icon "📋" -Label "Lizenziert" -Value (Format-Number $data['UserLicensed']) -Color "#0078d4")
      $(New-StatCard -Icon "👤" -Label "Mitglieder" -Value (Format-Number $data['UserMember']) -Color "#0078d4")
      $(New-StatCard -Icon "🔗" -Label "Gäste" -Value (Format-Number $data['UserGuest']) -Color "#8764b8" -DetailKey "UserGuest")
      $(New-StatCard -Icon "😴" -Label "Inaktiv (90+ Tage)" -Value (Format-Number $data['UserInactive']) -Color "#ff8c00" -Sub "Aktivierte Mitglieder" -DetailKey "UserInactive")
      $(New-StatCard -Icon "🆕" -Label "Neu (30 Tage)" -Value (Format-Number $data['UserNew30d']) -Color "#107c10" -DetailKey "UserNew")
    </div>

    <div class="two-col">
      <div class="card">
        <div class="card-title">Lizenzen — Auslastung (Top 10)</div>
        $(if ($licTableRows) {
          "<table><thead><tr><th>SKU</th><th>Gesamt</th><th>Belegt</th><th>Frei</th><th>%</th></tr></thead><tbody>$licTableRows</tbody></table>"
        } else {
          "<p style='color:var(--text-muted);font-size:13px'>Keine Lizenzdaten verfügbar.</p>"
        })
      </div>
      <div class="card">
        <div class="card-title">Benutzertypen</div>
        <canvas id="userTypeChart" width="160" height="160"></canvas>
        <div id="userTypeLegend" class="chart-legend" style="margin-top:16px"></div>
      </div>
    </div>
  </div>

  <!-- GRUPPEN & ROLLEN -->
  <div class="section">
    <div class="section-title"><span>🔐</span> Gruppen &amp; Privilegierte Rollen</div>

    <div class="stat-grid" style="margin-bottom:20px">
      $(New-StatCard -Icon "📁" -Label "Gruppen gesamt" -Value (Format-Number $data['GroupTotal']) -Color "#0078d4")
      $(New-StatCard -Icon "🔒" -Label "Sicherheitsgruppen" -Value (Format-Number $data['GroupSecurity']) -Color "#0078d4" -DetailKey "GroupSecurity")
      $(New-StatCard -Icon "☁️" -Label "M365-Gruppen" -Value (Format-Number $data['GroupM365']) -Color "#107c10" -DetailKey "GroupM365")
      $(New-StatCard -Icon "⚡" -Label "Dynamische Gruppen" -Value (Format-Number $data['GroupDynamic']) -Color "#8764b8" -DetailKey "GroupDynamic")
      $(New-StatCard -Icon "📧" -Label "Mail-aktiviert" -Value (Format-Number $data['GroupMail']) -Color "#ff8c00" -DetailKey "GroupMail")
      $(New-StatCard -Icon "👑" -Label "Global Admins" -Value $data['GlobalAdminCount'].ToString() -Color $(if ($data['GlobalAdminCount'] -gt 3) {"#d13438"} else {"#107c10"}) -DetailKey "GlobalAdmins")
    </div>

    <div class="card">
      <div class="card-title">Privilegierte Rollen — Mitgliederzahlen</div>
      $(if ($roleTableRows) {
        "<table><thead><tr><th>Rolle</th><th>Mitglieder</th></tr></thead><tbody>$roleTableRows</tbody></table>"
      } else {
        "<p style='color:var(--text-muted);font-size:13px'>Keine Rollendaten verfügbar.</p>"
      })
    </div>
  </div>

  <!-- GERÄTE -->
  <div class="section">
    <div class="section-title"><span>💻</span> Geräte</div>

    <div class="stat-grid" style="margin-bottom:20px">
      $(New-StatCard -Icon "💻" -Label "Geräte gesamt" -Value (Format-Number $data['DeviceTotal']) -Color "#0078d4" -DetailKey "DeviceAll")
      $(New-StatCard -Icon "🔧" -Label "Verwaltet (Intune)" -Value (Format-Number $data['DeviceManaged']) -Color "#107c10" -DetailKey "DeviceManaged")
      $(New-StatCard -Icon "✅" -Label "Konform (Compliant)" -Value (Format-Number $data['DeviceCompliant']) -Color "#107c10" -DetailKey "DeviceCompliant")
      $(New-StatCard -Icon "🪟" -Label "Windows" -Value (Format-Number $data['DeviceWindows']) -Color "#0078d4" -DetailKey "DeviceWin")
      $(New-StatCard -Icon "🍎" -Label "macOS" -Value (Format-Number $data['DeviceMac']) -Color "#555555" -DetailKey "DeviceMac")
      $(New-StatCard -Icon "📱" -Label "iOS" -Value (Format-Number $data['DeviceIOS']) -Color "#555555" -DetailKey "DeviceIOS")
      $(New-StatCard -Icon "🤖" -Label "Android" -Value (Format-Number $data['DeviceAndroid']) -Color "#3ddc84" -DetailKey "DeviceAndroid")
    </div>

    <div class="two-col">
      <div class="card">
        <div class="card-title">Betriebssysteme</div>
        <div class="chart-wrap">
          <canvas id="osChart" width="160" height="160"></canvas>
          <div id="osLegend" class="chart-legend"></div>
        </div>
      </div>
      <div class="card">
        <div class="card-title">Beitrittstyp (Join Type)</div>
        <div class="chart-wrap">
          <canvas id="joinChart" width="160" height="160"></canvas>
          <div id="joinLegend" class="chart-legend"></div>
        </div>
        <div style="margin-top:16px">
          $(New-ProgressBar -Label "Entra Joined" -Value $data['DeviceAADJoined'] -Total $data['DeviceTotal'])
          $(New-ProgressBar -Label "Hybrid Joined" -Value $data['DeviceHybridJoined'] -Total $data['DeviceTotal'] -Color "#107c10")
          $(New-ProgressBar -Label "Registered" -Value $data['DeviceRegistered'] -Total $data['DeviceTotal'] -Color "#8764b8")
        </div>
      </div>
    </div>
  </div>

  <!-- ANWENDUNGEN -->
  <div class="section">
    <div class="section-title"><span>🔌</span> Anwendungen</div>

    <div class="stat-grid">
      $(New-StatCard -Icon "📝" -Label "App-Registrierungen" -Value (Format-Number $data['AppRegTotal']) -Color "#0078d4" -DetailKey "AppRegAll")
      $(New-StatCard -Icon "🏠" -Label "Single-Tenant" -Value (Format-Number $data['AppRegSingleTenant']) -Color "#0078d4" -DetailKey "AppSingle")
      $(New-StatCard -Icon "🌐" -Label "Multi-Tenant" -Value (Format-Number $data['AppRegMultiTenant']) -Color "#8764b8" -DetailKey "AppMulti")
      $(New-StatCard -Icon "🆕" -Label "Neu (30 Tage)" -Value (Format-Number $data['AppRegNew30d']) -Color "#107c10" -DetailKey "AppNew")
      $(New-StatCard -Icon "🔌" -Label "Enterprise Apps" -Value (Format-Number $data['EntAppTotal']) -Color "#0078d4" -DetailKey "EntApps")
      $(New-StatCard -Icon "✅" -Label "Apps aktiviert" -Value (Format-Number $data['EntAppEnabled']) -Color "#107c10" -DetailKey "EntEnabled")
      $(New-StatCard -Icon "☁️" -Label "Microsoft Apps" -Value (Format-Number $data['EntAppMicrosoft']) -Color "#0078d4" -DetailKey "EntMicrosoft")
    </div>
  </div>

</div>

<div class="footer">
  Erstellt am $($data['GeneratedAt']) · Tenant $($data['TenantId']) · Microsoft Graph API
</div>

<!-- Detail Templates (nicht gerendert) -->
$templateHtml

<!-- Detail Panel -->
<div id="detail-panel" class="detail-panel">
  <div class="panel-header">
    <div class="panel-title-row">
      <span class="panel-icon" id="panel-icon"></span>
      <span class="panel-title" id="panel-title">Details</span>
      <span class="panel-count" id="panel-count"></span>
    </div>
    <button class="panel-close" onclick="closePanel()">✕ Schliessen</button>
  </div>
  <div class="panel-body" id="panel-body"></div>
</div>

<script>
function showPanel(key, label, icon) {
  var tpl   = document.getElementById('d-' + key);
  var panel = document.getElementById('detail-panel');
  if (!tpl) return;
  document.getElementById('panel-icon').textContent  = icon || '';
  document.getElementById('panel-title').textContent = label;
  var body = document.getElementById('panel-body');
  body.innerHTML = tpl.innerHTML;
  var rows = body.querySelectorAll('.dtbl tbody tr:not(.more-row)').length;
  var more = body.querySelector('.more-row');
  var total = rows + (more ? parseInt((more.textContent.match(/\d+/) || [0])[0]) : 0);
  document.getElementById('panel-count').textContent = total > 0 ? total + ' Einträge' : '';
  document.querySelectorAll('.stat-card.open').forEach(function(c){ c.classList.remove('open'); });
  var card = document.querySelector('[data-key="' + key + '"]');
  if (card) card.classList.add('open');
  panel.classList.add('open');
}
function closePanel() {
  document.getElementById('detail-panel').classList.remove('open');
  document.querySelectorAll('.stat-card.open').forEach(function(c){ c.classList.remove('open'); });
}
document.addEventListener('keydown', function(e){ if (e.key === 'Escape') closePanel(); });

// Minimal Donut Chart (kein CDN nötig)
function drawDonut(canvasId, legendId, dataJson) {
  const d = JSON.parse(dataJson);
  const canvas = document.getElementById(canvasId);
  if (!canvas) return;
  const ctx = canvas.getContext('2d');
  const total = d.values.reduce((a, b) => a + b, 0);
  if (total === 0) { ctx.fillStyle = '#edebe9'; ctx.beginPath(); ctx.arc(80, 80, 60, 0, 2*Math.PI); ctx.fill(); return; }

  let startAngle = -Math.PI / 2;
  d.values.forEach((val, i) => {
    const slice = (val / total) * 2 * Math.PI;
    ctx.beginPath();
    ctx.moveTo(80, 80);
    ctx.arc(80, 80, 70, startAngle, startAngle + slice);
    ctx.closePath();
    ctx.fillStyle = d.colors[i];
    ctx.fill();
    startAngle += slice;
  });
  // Inner white circle
  ctx.beginPath(); ctx.arc(80, 80, 42, 0, 2*Math.PI); ctx.fillStyle = '#ffffff'; ctx.fill();
  // Center text
  ctx.fillStyle = '#201f1e'; ctx.font = 'bold 18px Segoe UI,sans-serif'; ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
  ctx.fillText(total.toLocaleString('de-CH'), 80, 80);

  // Legend
  const legend = document.getElementById(legendId);
  if (!legend) return;
  legend.innerHTML = d.labels.map((label, i) =>
    '<div class="legend-item">' +
    '<div class="legend-dot" style="background:' + d.colors[i] + '"></div>' +
    '<span>' + label + '</span>' +
    '<span class="legend-val">' + d.values[i].toLocaleString('de-CH') + '</span>' +
    '</div>'
  ).join('');
}

drawDonut('userTypeChart', 'userTypeLegend', '$($userTypeData -replace "'", "\\'")');
drawDonut('osChart',       'osLegend',       '$($osData -replace "'", "\\'")');
drawDonut('joinChart',     'joinLegend',     '$($joinTypeData -replace "'", "\\'")');
</script>
</body>
</html>
"@

#endregion

#region Output

$resolvedPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
$html | Out-File -FilePath $resolvedPath -Encoding UTF8 -Force

Write-Host "`n==========================================" -ForegroundColor Green
Write-Host "  Dashboard erstellt!" -ForegroundColor White
Write-Host "  $resolvedPath" -ForegroundColor Cyan
Write-Host "==========================================" -ForegroundColor Green

if (-not $NoOpen) {
    Write-Step "Öffne Dashboard im Browser..."
    if ($IsMacOS) {
        Start-Process "open" -ArgumentList $resolvedPath
    } elseif ($IsLinux) {
        Start-Process "xdg-open" -ArgumentList $resolvedPath
    } else {
        Start-Process $resolvedPath
    }
}

Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
Write-Step "Graph-Verbindung getrennt." -Color Gray

#endregion

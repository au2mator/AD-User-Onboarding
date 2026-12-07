#########
# au2mator PS Services
# Type: New Service
#
# Title: AD - User Onboarding
#
# v 1.0 Initial Release
# v 1.1 Added Stored Credentials
#       see for details: https://au2mator.com/documentation/powershell-credentials/?utm_source=github&utm_medium=social&utm_campaign=AD_UserOnboarding&utm_content=PS1
# v 1.1 Added SMTP Port
# v 1.2 applied v1.3 Template, code designs, Powershell 7 ready, au2mator 4.0
# v 2.0 Migrated to Code Template V 2.0 (au2mator Hook, a2m_ variables, KeyVault/Stored/Other authentication,
#       multi language mails via Graph API or SMTP, multi language end user texts, log levels)
# v 2.1 Bugfixes: log type of the phone error, typo in EN end user text
#
# Init Release: 22.08.2020
# Last Update: 07.12.2026
# Code Template V 2.0
#
# URL: 
# Github: https://github.com/au2mator/AD-User-Onboarding
#################

#region InputParamaters
##Question in au2mator

param (
    [parameter(Mandatory = $false)]
    [String]$c_Firstname,

    [parameter(Mandatory = $false)]
    [String]$c_LastName,

    [parameter(Mandatory = $false)]
    [String]$c_Description,

    [parameter(Mandatory = $false)]
    [String]$c_Office,

    [parameter(Mandatory = $false)]
    [String]$c_Telephone,


    [parameter(Mandatory = $false)]
    [String]$c_Mobile,

    [parameter(Mandatory = $false)]
    [String]$c_Fax,

    [parameter(Mandatory = $false)]
    [String]$c_JobTitle,

    [parameter(Mandatory = $false)]
    [String]$c_Department,

    [parameter(Mandatory = $false)]
    [String]$c_Location,

    [parameter(Mandatory = $false)]
    [String]$c_Manager,

    [parameter(Mandatory = $false)]
    [String]$c_Groups,


    # Office 365
    [parameter(Mandatory = $false)]
    [String]$c_MailboxLanguage,

    [parameter(Mandatory = $false)]
    [String]$c_Office365License,

    [parameter(Mandatory = $false)]
    [String]$c_MailDomain,


    ## au2mator Initialize Data
    [parameter(Mandatory = $true)]
    [String]$InitiatedBy,

    [parameter(Mandatory = $true)]
    [String]$RequestId,

    [parameter(Mandatory = $true)]
    [String]$Service,

    [parameter(Mandatory = $true)]
    [String]$TargetUserId,

    [parameter(Mandatory = $true)]
    [String]$au2matorHook
)

#region InputParamaters_au2matorhook
[bool]$a2m_useau2matorHook = $true #use au2mator Hook, only Version 5.0.8 or later
if ($a2m_useau2matorHook) {
    $a2m_hookjson = $au2matorhook | ConvertFrom-Json

    $InitiatedBy = $a2m_hookjson.Internal.InitiatedByUsers.InitiatedBy_Id
    $RequestId = $a2m_hookjson.Internal.RequestId
    $Service = $a2m_hookjson.Internal.Service
    $TargetUserId = $a2m_hookjson.Internal.TargetUsers[0].TargetUser_Id
}

#endregion InputParamaters_au2matorhook
#endregion  InputParamaters

#region BasicVariables
#region BasicVariables_LogSettings
### Log Settings
[string]$a2m_LogPath = "C:\_SCOworkingDir\TFS\PS-Services\AD - User Onboarding" #used when LogLocation is Local or Hybrid
[string]$a2m_LogfileName = "User Onboarding" #Logfile Name
[string]$a2m_LogLocation = "Hybrid" #Azure, Hybrid, Local
[string]$a2m_LogLevel = "DEBUG" #DEBUG, INFO, WARNING, ERROR # for INFO and DEBUG enable Verbose Mode in AA Runbook Settings
[int]$a2m_LogDeleteAfterDays = 30 #Delete Logfiles older than x days when LogLocation is Local or Hybrid
### Log Settings
#endregion BasicVariables_LogSettings

#region BasicVariables_au2matorSettings
### au2mator Settings
[string]$a2m_PortalURL = "https://avmsrv002.au2mator.local/"
[string]$a2m_au2matorDBServer = "AVMSRV002"
[string]$a2m_au2matorDBName = "PROD_DEMO"
[string]$a2m_FallbackLanguage = "EN" #en and de supported, rest need to be defined in Get-MailContent
[string]$a2m_MailEnd = "au2mator Self Service Team" #change to Cusotmer Name if needed, wil be placed in mail footer
### au2mator Settings
#endregion BasicVariables_au2matorSettings


#region BasicVariables_Authentication
### Authentication
# https://click.au2mator.com/PSCreds/?utm_source=github&utm_medium=social&utm_campaign=PS_Template&utm_content=PS1
[string]$a2m_Authentication = "Stored" #KeyVault, Stored, Other

### KeyVault Settings
if ($a2m_Authentication -eq "KeyVault") {
    $global:a2m_AZKeyVaultResponse = $null #do not Change
    [string]$a2m_AZKeyVaultName = "AA-Prod-au2matorInternal" #your KeyVault Name
    [string]$a2m_AZKeyVaultEnvironment = "Cloud" #Hybrid, Cloud
    [string]$a2m_AZKeyVaultEnvironmentHybrid = "AzureVM" #AzureArc, AzureVM
}

## Stored
if ($a2m_Authentication -eq "Stored") {
    [string]$a2m_CredentialStorePath = "C:\_SCOworkingDir\TFS\PS-Services\CredentialStore" 
}

## Other


### Authentication
#endregion BasicVariables_Authentication

#endregion BasicVariables



#region Functions
function Write-au2matorLog {
    [CmdletBinding()]
    param
    (
        [ValidateSet('DEBUG', 'INFO', 'WARNING', 'ERROR')]
        [string]$Type,
        [string]$Text
    )

    if ($a2m_LogLevel -eq "DEBUG" -and ($Type -eq "DEBUG" -or $Type -eq "INFO" -or $Type -eq "WARNING" -or $Type -eq "ERROR")) {
        $Logging = $true
    }
    elseif ($a2m_LogLevel -eq "INFO" -and ($Type -eq "INFO" -or $Type -eq "WARNING" -or $Type -eq "ERROR")) {
        $Logging = $true
    }
    elseif ($a2m_LogLevel -eq "WARNING" -and ($Type -eq "WARNING" -or $Type -eq "ERROR")) {
        $Logging = $true
    }
    elseif ($a2m_LogLevel -eq "ERROR" -and $Type -eq "ERROR") {
        $Logging = $true
    }
    else {
        $Logging = $false
    }



    if ($Logging) {
        # Set logging path
        if (($a2m_LogLocation -eq "Local" -or $a2m_LogLocation -eq "Hybrid")) {
            if (!(Test-Path -Path $a2m_LogPath)) {
                try {
                    $null = New-Item -Path $a2m_LogPath -ItemType Directory
                }
                catch {
                    #Write-Verbose ("Path: ""{0}"" couldn't be created." -f $a2m_LogPath)
                }
            }
            else {
            }
            [string]$logFile = '{0}\{1}_{2}.log' -f $a2m_LogPath, $(Get-Date -Format 'yyyyMMdd'), $a2m_LogfileName
            $logEntry = '{0}: <{1}> <{2}> <{3}> {4}' -f $(Get-Date -Format dd.MM.yyyy-HH:mm:ss), $Type, $RequestId, $Service, $Text
            Out-File -FilePath $logFile -Append -InputObject $logEntry -Encoding utf8
        }
        if (($a2m_LogLocation -eq "Hybrid" -or $a2m_LogLocation -eq "Azure")) {
            $logEntry = '{0}: <{1}> {2}' -f $(Get-Date -Format yyyyMMdd_HHmmss), $Type, $Text

            switch ($Type) {
                INFO { Write-Verbose $logEntry }
                WARNING { Write-Warning $logEntry }
                ERROR { Write-Error $logEntry }
                DEBUG { Write-Verbose $logEntry }
                Default { Write-Verbose $logEntry }
            }
        }
    }
}

function Get-AZKeyVaultSecret {
    param (
        [string]$SecretName
    )   

    $ResourceURL = "https://vault.azure.net/&api-version=2021-02-01"

    #Here we check if the global variable is set. If it is not, we authenticate and get the token from the endpoint
    if ($null -eq $global:a2m_AZKeyVaultResponse) {
        #Write-au2matorLog -Type DEBUG  -Text "Getting KeyVault Token"
        if ($a2m_AZKeyVaultEnvironment -eq "Hybrid") {
            if ($a2m_AZKeyVaultEnvironmentHybrid -eq "AzureArc") {
                $endpoint = "http://localhost:40342/metadata/identity/oauth2/token?resource=$ResourceURL" #Azure Arc
               
                try { Invoke-WebRequest -Method GET -Uri $endpoint -Headers @{Metadata = 'True' } -UseBasicParsing } 
                catch { $wwwAuthHeader = $_.Exception.Response.Headers["WWW-Authenticate"] }

                if ($wwwAuthHeader -match "Basic realm=.+") {         
                    $secretFile = ($wwwAuthHeader -split "Basic realm=")[1]     
                } 
                $secret = cat -Raw $secretFile 
                $global:a2m_AZKeyVaultResponse = [System.Text.Encoding]::Default.GetString((Invoke-WebRequest -Method GET -Uri $endpoint -Headers  @{Metadata = 'True'; Authorization = "Basic $secret" } -UseBasicParsing).RawContentStream.ToArray()) | ConvertFrom-Json
            }
            elseif ($a2m_AZKeyVaultEnvironmentHybrid -eq "AzureVM") {
                $endpoint = "http://169.254.169.254/metadata/identity/oauth2/token?resource=$ResourceURL" #AzureVM
                $global:a2m_AZKeyVaultResponse = [System.Text.Encoding]::Default.GetString((Invoke-WebRequest -Method GET -Uri $endpoint -Headers @{Metadata = 'True' } -UseBasicParsing).RawContentStream.ToArray()) | ConvertFrom-Json
            }
        }
        else {
            $global:a2m_AZKeyVaultResponse = [System.Text.Encoding]::Default.GetString((Invoke-WebRequest -UseBasicParsing -Uri "$($env:IDENTITY_ENDPOINT)?resource=$resourceURL" -Method 'GET' -Headers @{'X-IDENTITY-HEADER' = "$env:IDENTITY_HEADER"; 'Metadata' = 'True' }).RawContentStream.ToArray()) | ConvertFrom-Json
        }
    }
    else {
        #Token is already set, do nothing        
    }

    $token = $global:a2m_AZKeyVaultResponse.access_token
    $Return = Invoke-RestMethod -Uri "https://$($a2m_AZKeyVaultName).vault.azure.net/secrets/$($SecretName)?api-version=7.4" -Method GET -Headers @{Authorization = "Bearer $($token)" }
    return $return.value
}


function Connect-ToDB {
    # define parameters
    param(
        [string]
        $servername,
        [string]
        $database,
        [bool]
        $integratedSecurity = $true,
        [string]
        $username = $null,
        [string]
        $password = $null

    )
    Write-au2matorLog -Type DEBUG  -Text "Function Connect-ToDB"
    # create connection and save it as global variable
    $global:Connection = New-Object System.Data.SQLClient.SQLConnection
    if ($integratedSecurity -eq $true) {
        Write-au2matorLog -Type DEBUG  -Text "Using Integrated Security"
        $Connection.ConnectionString = "server='$servername';database='$database';trusted_connection=true; integrated security='true'"
    }
    else {
        Write-au2matorLog -Type DEBUG  -Text "Using Username and Password"
        if ($username -eq $null -or $password -eq $null) {
            Write-au2matorLog -Type ERROR  -Text "Username and Password must be provided when Integrated Security is false."
            return
        }
        $Connection.ConnectionString = "server='$servername';database='$database';user id='$username';password='$password';Encrypt=False;trusted_connection=true; integrated security='false'"
    }

    #$Connection.ConnectionString = "server='$servername';database='$database';trusted_connection=false; integrated security='true'"
    $Connection.Open()
    Write-au2matorLog -Type DEBUG  -Text 'Connection established'
}

function Execute-SqlQuery {
    # define parameters
    param(

        [string]
        $sqlquery

    )
    Write-au2matorLog -Type DEBUG  -Text "Function Execute-SqlQuery"
    #Begin {
    If (!$Connection) {
        Write-au2matorLog -Type WARNING -Text"No connection to the database detected. Run command Connect-ToDB first."
    }
    elseif ($Connection.State -eq 'Closed') {
        Write-au2matorLog -Type DEBUG  -Text 'Connection to the database is closed. Re-opening connection...'
        try {
            # if connection was closed (by an error in the previous script) then try reopen it for this query
            $Connection.Open()
        }
        catch {
            Write-au2matorLog -Type DEBUG  -Text "Error re-opening connection. Removing connection variable."
            Remove-Variable -Scope Global -Name Connection
            Write-au2matorLog -Type WARNING -Text "Unable to re-open connection to the database. Please reconnect using the Connect-ToDB commandlet. Error is $($_.exception)."
        }
    }
    #}

    #Process {
    #$Command = New-Object System.Data.SQLClient.SQLCommand
    $command = $Connection.CreateCommand()
    $command.CommandText = $sqlquery

    Write-au2matorLog -Type DEBUG  -Text "Running SQL query '$sqlquery'"
    try {
        $result = $command.ExecuteReader()
    }
    catch {
        $Connection.Close()
    }
    $Datatable = New-Object "System.Data.Datatable"
    $Datatable.Load($result)

    return $Datatable

    #}

    #End {
    Write-au2matorLog -Type DEBUG  -Text "Finished running SQL query."
    #}
}

function Get-UserInput ($RequestID) {
    [hashtable]$return = @{ }

    if ($a2m_useau2matorHook -eq $true) {
        Write-au2matorLog -Type DEBUG -Text "Function Get-UserInput via au2matorhook"
        Write-au2matorLog -Type DEBUG -Text "Hook JSON: $($a2m_hookjson)"
        Write-au2matorLog -Type DEBUG -Text "Hook JSON: $($a2m_hookjson.Answers)"

        $html = "<table>"
        foreach ($Entry in $a2m_hookjson.Answers) {  
            Write-au2matorLog -Type DEBUG -Text "Entry: $($Entry)"
            if ($entry.Name.length -gt 0) {
                $html += "<tr><td><b>" + $Entry.Name + ":</b></td><td> " + $Entry.Answer + "</td></tr>"
            }

        }
        $html += "</table>"
    

        $return.InitiatedBy = $a2m_hookjson.Internal.InitiatedByUsers.InitiatedBy_Id
        $return.MailInitiatedBy = $a2m_hookjson.Internal.InitiatedByUsers.InitiatedBy_Mail
        $return.UPNInitiatedBy = $a2m_hookjson.Internal.InitiatedByUsers.InitiatedBy_Upn
        $return.MailTarget = $a2m_hookjson.Internal.TargetUsers[0].TargetUser_Mail
        $return.TargetUserId = $a2m_hookjson.Internal.TargetUsers[0].TargetUser_Id
        $return.ApprovedBy = $a2m_hookjson.Internal.ApproverUsers.ApproverUser_Id



        #Format Date based on Language
        if ($a2m_hookjson.Internal.Language.length -eq 0 -or $a2m_hookjson.Internal.Language -eq $null) {
            $f_Language = $a2m_FallbackLanguage
        }
        else {
            $f_Language = $a2m_hookjson.Internal.Language
        }
        $culture = New-Object system.globalization.cultureinfo("de")
        $return.ApprovedTime = (get-date -format ($culture.DateTimeFormat.ShortDatePattern)) + " - " + (get-Date -Format ($culture.DateTimeFormat.ShortTimePattern))
        $return.Language = $f_Language

        $return.HTML = $HTML

    }
    else {
         


        Write-au2matorLog -Type DEBUG -Text "Function Get-UserInput old style"
        Connect-ToDB -servername $a2m_au2matorDBServer -database $a2m_au2matorDBName

        $Result = Execute-SqlQuery -sqlquery "SELECT        RPM.Text AS Question, RP.Value
    FROM            dbo.Requests AS R INNER JOIN
                             dbo.RunbookParameterMappings AS RPM ON R.ServiceId = RPM.ServiceId INNER JOIN
                             dbo.RequestParameters AS RP ON RPM.ParameterName = RP.[Key] AND R.ID = RP.RequestId
    where RP.RequestId = '$RequestID' and rpm.IsDeleted = '0' order by [Order]"

        $html = "<table>"
        foreach ($row in $Result) {
            #$row
            $html += "<tr><td><b>" + $row.Question + ":</b></td><td>" + $row.Value + "</td></tr>"
        }
        $html += "</table>"

        $f_RequestInfo = Execute-SqlQuery -sqlquery "select InitiatedBy, TargetUserId,[ApprovedBy], [ApprovedTime], Comment from Requests where Id =  '$RequestID'"

        $Connection.Close()
        Remove-Variable -Scope Global -Name Connection

        $f_SamInitiatedBy = $f_RequestInfo.InitiatedBy.Split("\")[1]
        $f_UserInitiatedBy = Get-ADUser -Identity $f_SamInitiatedBy -Properties Mail


        $f_SamTarget = $f_RequestInfo.TargetUserId.Split("\")[1]
        $f_UserTarget = Get-ADUser -Identity $f_SamTarget -Properties Mail

        $return.InitiatedBy = $f_RequestInfo.InitiatedBy.trim()
        $return.MailInitiatedBy = $f_UserInitiatedBy.mail.trim()
        $return.MailTarget = $f_UserTarget.mail.trim()
        $return.TargetUserId = $f_RequestInfo.TargetUserId.trim()
        $return.ApprovedBy = $f_RequestInfo.ApprovedBy.trim()
        $return.ApprovedTime = $f_RequestInfo.ApprovedTime
        $return.Comment = $f_RequestInfo.Comment
        $return.Language = $a2m_FallbackLanguage
        $return.HTML = $HTML
    }
    return $return
}

Function Get-MailContent {
    [CmdletBinding()]
    param
    (
        [string]$RequestID,
        [string]$RequestTitle,
        [string]$EndDate,
        [string]$TargetUserId,
        [string]$InitiatedBy,
        [string]$Status,
        [string]$PortalURL,
        [string]$RequestedBy,
        [string]$AdditionalHTML,
        [string]$InputHTML,
        [ValidateSet('EN', 'DE', 'HU', 'FR')]
        [string]$Language,
        [switch]$isSimple,
        [string]$isSimpleTargetDisplayName

    )


    #PHRASES
    $Phrases_EN = @{
        "EndDate"     = "End Date"
        "Status"      = "Status"
        "RequestedBy" = "Requested By"
        "RequestID"   = "au2mator Request ID"
        "Salutation"  = "Dear"
        "FirstLine"   = "We finished the Request"
        "Result"      = "Here are the Result of the Request"
        "SeeDetails"  = "See the details of the Request"
        "MailEnd1"    = "Kind regards"
        "MailEnd2"    = $a2m_MailEnd
        "Button"      = "View your Request"
    }
    $Phrases_DE = @{
        "EndDate"     = "Enddatum"
        "Status"      = "Status"
        "RequestedBy" = "Angefragt von"
        "RequestID"   = "au2mator Request ID"
        "Salutation"  = "Hallo"
        "FirstLine"   = "Wir haben den Request abgeschlossen"
        "Result"      = "Hier sind die Ergebnisse des Request"
        "SeeDetails"  = "Siehe die Details des Request"
        "MailEnd1"    = "Mit freundlichen Grüßen"
        "MailEnd2"    = $a2m_MailEnd
        "Button"      = "Zum Request"
    }
    $Phrases_HU = @{
        "EndDate"     = "Befejezés dátuma"
        "Status"      = "Állapot"
        "RequestedBy" = "Kérelmező"
        "RequestID"   = "au2mator Kérelem azonosító"
        "Salutation"  = "Tisztelt"
        "FirstLine"   = "Befejeztük a kérelmet"
        "Result"      = "Íme a kérelem eredményei"
        "SeeDetails"  = "Tekintse meg a kérelem részleteit"
        "MailEnd1"    = "Üdvözlettel"
        "MailEnd2"    = "au2mator Önkiszolgáló csapat"
        "Button"      = "Kérelem megtekintése"
    }
    $Phrases_FR = @{
        "EndDate"     = "Date de fin"
        "Status"      = "Statut"
        "RequestedBy" = "Demandé par"
        "RequestID"   = "ID de demande au2mator"
        "Salutation"  = "Cher/Chère"
        "FirstLine"   = "Nous avons terminé la demande"
        "Result"      = "Voici le résultat de la demande"
        "SeeDetails"  = "Voir les détails de la demande"
        "MailEnd1"    = "Cordialement"
        "MailEnd2"    = "Équipe de libre-service au2mator"
        "Button"      = "Voir votre demande"
    }
    



    $MailPhrases = Get-Variable "Phrases_$($Language)" -ValueOnly
    
    $LogoTag = '<img src="##IMG" alt="" width="##WIDTH" height="##HEIGHT" />'.Replace('##WIDTH', $a2m_LogoWidth).Replace('##HEIGHT', $a2m_Logoheight)


    if ($a2m_LogoType -eq 'URL') {
        $LogoTag = $LogoTag.Replace('##IMG', $a2m_LogoURL)
    }
    elseif ($a2m_LogoType -eq 'Base64') {
        $LogoTag = $LogoTag.Replace('##IMG', "data:image/png;base64,$a2m_LogoBase64")
    }


    $fullHTML = @'
    <table class="MsoNormalTable" style="width: 100.0%; mso-cellspacing: 1.5pt; background: #F7F8F3; mso-yfti-tbllook: 1184;" border="0" width="100%" cellpadding="0">
    <tbody>
    <tr style="mso-yfti-irow: 0; mso-yfti-firstrow: yes; mso-yfti-lastrow: yes;">
    <td style="padding: .75pt .75pt .75pt .75pt;" valign="top">&nbsp;</td>
    <td style="width: 450.0pt; padding: .75pt .75pt .75pt .75pt; box-sizing: border-box;" valign="top" width="600">
    <div style="box-sizing: border-box;">
    <table class="MsoNormalTable" style="width: 100.0%; mso-cellspacing: 0cm; background: white; border: solid #E9E9E9 1.0pt; mso-border-alt: solid #E9E9E9 .75pt; mso-yfti-tbllook: 1184; mso-padding-alt: 0cm 0cm 0cm 0cm;" border="1" width="100%" cellspacing="0" cellpadding="0">
    <tbody>
    <tr style="mso-yfti-irow: 0; mso-yfti-firstrow: yes;">
    <td style="border: none; background: ##MailBackgroundTableHeader; padding: 15.0pt 0cm 15.0pt 15.0pt;" valign="top">
    <p class="MsoNormal" style="line-height: 19.2pt;">##LOGOTAG</p>
    </td>
    </tr>
    <tr style="mso-yfti-irow: 1; box-sizing: border-box;">
    <td style="border: none; padding: 15.0pt 15.0pt 15.0pt 15.0pt; box-sizing: border-box;" valign="top">
    <table class="MsoNormalTable" style="width: 100.0%; mso-cellspacing: 0cm; mso-yfti-tbllook: 1184; mso-padding-alt: 0cm 0cm 0cm 0cm; box-sizing: border-box;" border="0" width="100%" cellspacing="0" cellpadding="0">
    <tbody>
    <tr style="mso-yfti-irow: 0; mso-yfti-firstrow: yes; mso-yfti-lastrow: yes; box-sizing: border-box;">
    <td style="padding: 0cm 0cm 15.0pt 0cm; box-sizing: border-box;" valign="top">
    <table class="MsoNormalTable" style="width: 100.0%; mso-cellspacing: 0cm; mso-yfti-tbllook: 1184; mso-padding-alt: 0cm 0cm 0cm 0cm; box-sizing: border-box;" border="0" width="100%" cellspacing="0" cellpadding="0">
    <tbody>
    <tr style="mso-yfti-irow: 0; mso-yfti-firstrow: yes; mso-yfti-lastrow: yes; box-sizing: border-box;">
    <td style="width: 55.0%; padding: 0cm 0cm 0cm 0cm; box-sizing: border-box;" valign="top" width="55%">
    <table class="MsoNormalTable" style="width: 100.0%; mso-cellspacing: 0cm; mso-yfti-tbllook: 1184; mso-padding-alt: 0cm 0cm 0cm 0cm;" border="0" width="100%" cellspacing="0" cellpadding="0">
    <tbody>
    <tr style="mso-yfti-irow: 0; mso-yfti-firstrow: yes;">
    <td style="width: 18.75pt; border-top: solid #E3E3E3 1.0pt; border-left: solid #E3E3E3 1.0pt; border-bottom: none; border-right: none; mso-border-top-alt: solid #E3E3E3 .75pt; mso-border-left-alt: solid #E3E3E3 .75pt; padding: 0cm 0cm 0cm 0cm; box-sizing: border-box;" width="25">
    <p class="MsoNormal" style="text-align: center; line-height: 19.2pt;" align="center">&nbsp;</p>
    </td>
    <td style="border-top: solid #E3E3E3 1.0pt; border-left: none; border-bottom: none; border-right: solid #E3E3E3 1.0pt; mso-border-top-alt: solid #E3E3E3 .75pt; mso-border-right-alt: solid #E3E3E3 .75pt; padding: 0cm 0cm 3.75pt 0cm; font-color: #0000;"><strong>##PhraseEndDate</strong>: ##EndDate</td>
    </tr>
    <tr style="mso-yfti-irow: 1;">
    <td style="border-top: solid #E3E3E3 1.0pt; border-left: solid #E3E3E3 1.0pt; border-bottom: none; border-right: none; mso-border-top-alt: solid #E3E3E3 .75pt; mso-border-left-alt: solid #E3E3E3 .75pt; padding: 0cm 0cm 0cm 0cm;">
    <p class="MsoNormal" style="text-align: center; line-height: 19.2pt;" align="center">&nbsp;</p>
    </td>
    <td style="border-top: solid #E3E3E3 1.0pt; border-left: none; border-bottom: none; border-right: solid #E3E3E3 1.0pt; mso-border-top-alt: solid #E3E3E3 .75pt; mso-border-right-alt: solid #E3E3E3 .75pt; padding: 0cm 0cm 3.75pt 0cm;"><strong>##PhraseStatus</strong>: ##Status</td>
    </tr>
    <tr style="mso-yfti-irow: 2; mso-yfti-lastrow: yes;">
    <td style="border: solid #E3E3E3 1.0pt; border-right: none; mso-border-top-alt: solid #E3E3E3 .75pt; mso-border-left-alt: solid #E3E3E3 .75pt; mso-border-bottom-alt: solid #E3E3E3 .75pt; padding: 0cm 0cm 3.75pt 0cm;">
    <p class="MsoNormal" style="text-align: center; line-height: 19.2pt;" align="center">&nbsp;</p>
    </td>
    <td style="border: solid #E3E3E3 1.0pt; border-left: none; mso-border-top-alt: solid #E3E3E3 .75pt; mso-border-bottom-alt: solid #E3E3E3 .75pt; mso-border-right-alt: solid #E3E3E3 .75pt; padding: 0cm 0cm 3.75pt 0cm;"><strong>##PhraseRequestedBy</strong>: ##RequestedBy</td>
    </tr>
    </tbody>
    </table>
    </td>
    <td style="width: 5.0%; padding: 0cm 0cm 0cm 0cm; box-sizing: border-box;" width="5%">
    <p class="MsoNormal" style="line-height: 19.2pt;"><span style="font-size: 9.0pt; font-family: 'Helvetica',sans-serif; mso-fareast-font-family: 'Times New Roman';">&nbsp;</span></p>
    </td>
    <td style="width: 40.0%; padding: 0cm 0cm 0cm 0cm; box-sizing: border-box;" valign="top" width="40%">
    <table class="MsoNormalTable" style="width: 100.0%; mso-cellspacing: 0cm; background: #FAFAFA; mso-yfti-tbllook: 1184; mso-padding-alt: 0cm 0cm 0cm 0cm;" border="0" width="100%" cellspacing="0" cellpadding="0">
    <tbody>
    <tr style="mso-yfti-irow: 0; mso-yfti-firstrow: yes; mso-yfti-lastrow: yes;">
    <td style="width: 100.0%; border: solid #E3E3E3 1.0pt; mso-border-alt: solid #E3E3E3 .75pt; padding: 7.5pt 0cm 1.5pt 3.75pt;" width="100%">
    <p style="text-align: center;" align="center"><span style="font-size: 10.5pt; color: ##MailBackgroundRequestID;">##PhraseRequestID</span></p>
    <p style="text-align: center;" align="center"><u><span style="font-size: 12.0pt; color: black;"><a href="##RequestLink"><span style="color: black;">##REQUESTID</span></a></span></u></p>
    <p class="MsoNormal" style="text-align: center;" align="center"><span style="mso-fareast-font-family: 'Times New Roman';">&nbsp;</span></p>
    </td>
    </tr>
    </tbody>
    </table>
    </td>
    </tr>
    </tbody>
    </table>
    </td>
    </tr>
    </tbody>
    </table>
    </td>
    </tr>
    <tr style="mso-yfti-irow: 2; box-sizing: border-box;">
    <td style="border: none; padding: 0cm 15.0pt 15.0pt 15.0pt; box-sizing: border-box;" valign="top">
    <table class="MsoNormalTable" style="width: 100.0%; mso-cellspacing: 0cm; mso-yfti-tbllook: 1184; mso-padding-alt: 0cm 0cm 0cm 0cm; box-sizing: border-box;" border="0" width="100%" cellspacing="0" cellpadding="0">
    <tbody>
    <tr style="mso-yfti-irow: 0; mso-yfti-firstrow: yes; box-sizing: border-box;">
    <td style="padding: 0cm 0cm 15.0pt 0cm; box-sizing: border-box;" valign="top">
    <p class="MsoNormal" style="line-height: 19.2pt;"><strong><span style="font-size: 10.5pt; font-family: 'Helvetica',sans-serif; mso-fareast-font-family: 'Times New Roman';">##PhraseSalutation ##UserDisplayname,</span></strong></p>
    </td>
    </tr>
    <tr style="mso-yfti-irow: 1; box-sizing: border-box;">
    <td style="padding: 0cm 0cm 15.0pt 0cm; box-sizing: border-box;" valign="top">
    <p class="MsoNormal" style="line-height: 19.2pt;"><span style="font-size: 10.5pt; font-family: 'Helvetica',sans-serif; mso-fareast-font-family: 'Times New Roman';">##PhraseFirstLine <strong>"##RequestTitle"</strong>!<br /> <br /> ##PhraseResult:<br />##HTMLINFO&nbsp;<br /></span></p>
    <div>&nbsp;</div>
    <div>##PhraseSeeDetails</div>
    <div>##InputHTML</div>
    <div>&nbsp;</div>
    <div>&nbsp;</div>
    ##PhraseMailEnd1<br /> ##PhraseMailEnd2
    <p>&nbsp;</p>
    </td>
    </tr>
    <tr style="mso-yfti-irow: 2; mso-yfti-lastrow: yes; box-sizing: border-box;">
    <td style="padding: 0cm 0cm 15.0pt 0cm; box-sizing: border-box;" valign="top">
    <p class="MsoNormal" style="text-align: center; line-height: 19.2pt;" align="center"><span style="font-size: 10.5pt; font-family: 'Helvetica',sans-serif; mso-fareast-font-family: 'Times New Roman';"><a style="border-radius: 3px; -webkit-border-radius: 3px; -moz-border-radius: 3px; display: inline-block;" href="##RequestLink"><strong><span style="color: white; border: solid ##MailBackgroundButton 6.0pt; padding: 0cm; background:##MailBackgroundButton; text-decoration: none; text-underline: none;">##PhraseButton</span></strong></a></span></p>
    </td>
    </tr>
    </tbody>
    </table>
    </td>
    </tr>
    <tr style="mso-yfti-irow: 3; mso-yfti-lastrow: yes; box-sizing: border-box;">
    <td style="border: none; padding: 0cm 0cm 0cm 0cm; box-sizing: border-box;" valign="top">
    <table class="MsoNormalTable" style="width: 100.0%; mso-cellspacing: 0cm; background: ##MailBackgroundTableFooter; mso-yfti-tbllook: 1184; mso-padding-alt: 0cm 0cm 0cm 0cm;" border="0" width="100%" cellspacing="0" cellpadding="0">
    <tbody>
    <tr style="mso-yfti-irow: 0; mso-yfti-firstrow: yes; mso-yfti-lastrow: yes; box-sizing: border-box;">
    <td style="width: 50.0%; border: none; border-right: solid lightgrey 1.0pt; mso-border-right-alt: solid lightgrey .75pt; padding: 22.5pt 15.0pt 22.5pt 15.0pt; box-sizing: border-box;" valign="top" width="50%">&nbsp;</td>
    <td style="width: 50.0%; padding: 22.5pt 15.0pt 22.5pt 15.0pt; box-sizing: border-box;" valign="top" width="50%">&nbsp;</td>
    </tr>
    </tbody>
    </table>
    </td>
    </tr>
    </tbody>
    </table>
    </div>
    </td>
    <td style="padding: .75pt .75pt .75pt .75pt; box-sizing: border-box;" valign="top">&nbsp;</td>
    </tr>
    </tbody>
    </table>
    <p class="MsoNormal"><span style="mso-fareast-font-family: 'Times New Roman';">&nbsp;</span></p>
'@


    $simpleHTML = @'
    <table class="MsoNormalTable" style="width: 100.0%; mso-cellspacing: 1.5pt; background: #F7F8F3; mso-yfti-tbllook: 1184;" border="0" width="100%" cellpadding="0">
    <tbody>
    <tr style="mso-yfti-irow: 0; mso-yfti-firstrow: yes; mso-yfti-lastrow: yes;">
    <td style="padding: .75pt .75pt .75pt .75pt;" valign="top">&nbsp;</td>
    <td style="width: 450.0pt; padding: .75pt .75pt .75pt .75pt; box-sizing: border-box;" valign="top" width="600">
    <div style="box-sizing: border-box;">
    <table class="MsoNormalTable" style="width: 100.0%; mso-cellspacing: 0cm; background: white; border: solid #E9E9E9 1.0pt; mso-border-alt: solid #E9E9E9 .75pt; mso-yfti-tbllook: 1184; mso-padding-alt: 0cm 0cm 0cm 0cm;" border="1" width="100%" cellspacing="0" cellpadding="0">
    <tbody>
    <tr style="mso-yfti-irow: 0; mso-yfti-firstrow: yes;">
    <td style="border: none; background: ##MailBackgroundTableHeader; padding: 15.0pt 0cm 15.0pt 15.0pt;" valign="top">
    <p class="MsoNormal" style="line-height: 19.2pt;">##LOGOTAG</p>
    </td>
    </tr>
    <tr style="mso-yfti-irow: 1; box-sizing: border-box;">
    <td style="border: none; padding: 15.0pt 15.0pt 15.0pt 15.0pt; box-sizing: border-box;" valign="top">

    </td>
    </tr>
    <tr style="mso-yfti-irow: 2; box-sizing: border-box;">
    <td style="border: none; padding: 0cm 15.0pt 15.0pt 15.0pt; box-sizing: border-box;" valign="top">
    <table class="MsoNormalTable" style="width: 100.0%; mso-cellspacing: 0cm; mso-yfti-tbllook: 1184; mso-padding-alt: 0cm 0cm 0cm 0cm; box-sizing: border-box;" border="0" width="100%" cellspacing="0" cellpadding="0">
    <tbody>
    <tr style="mso-yfti-irow: 0; mso-yfti-firstrow: yes; box-sizing: border-box;">
    <td style="padding: 0cm 0cm 15.0pt 0cm; box-sizing: border-box;" valign="top">
    <p class="MsoNormal" style="line-height: 19.2pt;"><strong><span style="font-size: 10.5pt; font-family: 'Helvetica',sans-serif; mso-fareast-font-family: 'Times New Roman';">##PhraseSalutation ##UserDisplayname,</span></strong></p>
    </td>
    </tr>
    <tr style="mso-yfti-irow: 1; box-sizing: border-box;">
    <td style="padding: 0cm 0cm 15.0pt 0cm; box-sizing: border-box;" valign="top">
    <p class="MsoNormal" style="line-height: 19.2pt;"><span style="font-size: 10.5pt; font-family: 'Helvetica',sans-serif; mso-fareast-font-family: 'Times New Roman';">##HTMLINFO <br /></span></p>
    <div>&nbsp;</div>
    <div>##InputHTML</div>
    <div>&nbsp;</div>
    <div>&nbsp;</div>
    ##PhraseMailEnd1<br/> ##PhraseMailEnd2
    <p>&nbsp;</p>
    </td>
    </tr>
    
    </tbody>
    </table>
    </td>
    </tr>
    <tr style="mso-yfti-irow: 3; mso-yfti-lastrow: yes; box-sizing: border-box;">
    <td style="border: none; padding: 0cm 0cm 0cm 0cm; box-sizing: border-box;" valign="top">
    <table class="MsoNormalTable" style="width: 100.0%; mso-cellspacing: 0cm; background: ##MailBackgroundTableFooter; mso-yfti-tbllook: 1184; mso-padding-alt: 0cm 0cm 0cm 0cm;" border="0" width="100%" cellspacing="0" cellpadding="0">
    <tbody>
    <tr style="mso-yfti-irow: 0; mso-yfti-firstrow: yes; mso-yfti-lastrow: yes; box-sizing: border-box;">
    <td style="width: 50.0%; border: none; border-right: solid lightgrey 1.0pt; mso-border-right-alt: solid lightgrey .75pt; padding: 22.5pt 15.0pt 22.5pt 15.0pt; box-sizing: border-box;" valign="top" width="50%">&nbsp;</td>
    <td style="width: 50.0%; padding: 22.5pt 15.0pt 22.5pt 15.0pt; box-sizing: border-box;" valign="top" width="50%">&nbsp;</td>
    </tr>
    </tbody>
    </table>
    </td>
    </tr>
    </tbody>
    </table>
    </div>
    </td>
    <td style="padding: .75pt .75pt .75pt .75pt; box-sizing: border-box;" valign="top">&nbsp;</td>
    </tr>
    </tbody>
    </table>
    <p class="MsoNormal"><span style="mso-fareast-font-family: 'Times New Roman';">&nbsp;</span></p>
'@


    if ($isSimple -eq $true) { 
        $html = $simpleHTML 
        $f_DisplaynameInitiatedBy = $isSimpleTargetDisplayName
        $f_HTMLINFO = $AdditionalHTML

    }
    else { 
        $html = $fullHTML 
        $f_endDate = $EndDate
        $f_RequestID = $RequestID
        $f_InitiatedBy = $InitiatedBy
        $f_HTMLINFO = $AdditionalHTML
        $f_RequestTitle = $RequestTitle

        $f_RequestStatus = $Status
        $f_RequestLink = "$a2m_PortalURL/Requests/SingleStatus?id=$RequestID"
    
        $f_InputHTML = $InputHTML

        if ($a2m_useau2matorHook -eq $true) {
            $f_DisplaynameInitiatedBy = $a2m_hookjson.internal.InitiatedByUsers.InitiatedBy_Displayname    
        }
        else {
            $f_SamInitiatedBy = $f_InitiatedBy.Split("\")[1]
            $f_UserInitiatedBy = Get-ADUser -Identity $f_SamInitiatedBy -Properties DisplayName
            $f_DisplaynameInitiatedBy = $f_UserInitiatedBy.DisplayName
        }

    }

    if ($a2m_AddRequestDetails -eq $false)
    { $html = $html.replace('##PhraseSeeDetails', '').replace('##InputHTML', '') }


    $html = $html.replace('##REQUESTID', $f_RequestID).replace('##UserDisplayname', $f_DisplaynameInitiatedBy).replace('##RequestTitle', $f_RequestTitle).replace('##EndDate', $f_EndDate).replace('##Status', $f_RequestStatus).replace('##RequestedBy', $f_InitiatedBy).replace('##HTMLINFO', $f_HTMLINFO).replace('##InputHTML', $f_InputHTML).replace('##RequestLink', $f_RequestLink)
    $html = $html.replace('##PhraseEndDate', $MailPhrases.EndDate).replace('##PhraseStatus', $MailPhrases.Status).replace('##PhraseRequestedBy', $MailPhrases.RequestedBy).replace('##PhraseRequestID', $MailPhrases.RequestID).replace('##PhraseSalutation', $MailPhrases.Salutation).replace('##PhraseFirstLine', $MailPhrases.FirstLine).replace('##PhraseResult', $MailPhrases.Result).replace('##PhraseSeeDetails', $MailPhrases.SeeDetails).replace('##PhraseMailEnd1', $MailPhrases.MailEnd1).replace('##PhraseMailEnd2', $MailPhrases.MailEnd2).replace('##PhraseButton', $MailPhrases.Button)
    $html = $html.replace('##MailBackgroundTableHeader', $a2m_MailBackgroundTableHeader).replace('##MailBackgroundButton', $a2m_MailBackgroundButton).replace('##MailBackgroundRequestID', $a2m_MailBackgroundRequestID).replace('##MailBackgroundTableFooter', $a2m_MailBackgroundTableFooter)
    $html = $html.replace('##LOGOTAG', $LogoTag)
    return $html
}

Function Send-ServiceMail ($HTMLBody, $ServiceName, $Recipient, $RequestID, $RequestStatus) {
    Write-au2matorLog -Type DEBUG  -Text "Function Send-ServiceMail"
    $f_Subject = "au2mator - $ServiceName Request [$RequestID] - $RequestStatus"
    Write-au2matorLog -Type DEBUG  -Text "Subject:  $f_Subject "
    Write-au2matorLog -Type DEBUG  -Text "Recipient: $Recipient"

    try {
        if ($a2m_MailMethod -eq "SMTP") {
            Write-au2matorLog -Type DEBUG  -Text "Send Mail with SMTP"
            if ($a2m_SMPTAuthentication) {

                if ($a2m_EnableSSLforSMTP) {
                    Write-au2matorLog -Type DEBUG  -Text "Run SMTP with Authentication and SSL"
                    Send-MailMessage -SmtpServer $a2m_SMTPServer -To $Recipient -From $a2m_SMTPSender -Subject $f_Subject -Body $HTMLBody -BodyAsHtml -Priority high -Credential $a2m_SMTPcredential -UseSsl -Port $a2m_SMTPPort -Encoding ([System.Text.Encoding]::UTF8)
                }
                else {
                    Write-au2matorLog -Type DEBUG  -Text "Run SMTP with Authentication and no SSL"
                    Send-MailMessage -SmtpServer $a2m_SMTPServer -To $Recipient -From $a2m_SMTPSender -Subject $f_Subject -Body $HTMLBody -BodyAsHtml -Priority high -Credential $a2m_SMTPcredential -Port $a2m_SMTPPort -Encoding ([System.Text.Encoding]::UTF8)
                }
            }
            else {

                if ($a2m_EnableSSLforSMTP) {
                    Write-au2matorLog -Type DEBUG  -Text "Run SMTP without Authentication and SSL"
                    Send-MailMessage -SmtpServer $a2m_SMTPServer -To $Recipient -From $a2m_SMTPSender -Subject $f_Subject -Body $HTMLBody -BodyAsHtml -Priority high -UseSsl -Port $a2m_SMTPPort -Encoding ([System.Text.Encoding]::UTF8)
                }
                else {
                    Write-au2matorLog -Type DEBUG  -Text "Run SMTP without Authentication and no SSL"
                    Send-MailMessage -SmtpServer $a2m_SMTPServer -To $Recipient -From $a2m_SMTPSender -Subject $f_Subject -Body $HTMLBody -BodyAsHtml -Priority high -Port $a2m_SMTPPort -Encoding ([System.Text.Encoding]::UTF8)
                }
            }
        }
        elseif ($a2m_MailMethod -eq "GRAPHAPI") {
            Write-au2matorLog -Type DEBUG  -Text "Send Mail with GRAPHAPI"
            
            Write-au2matorLog -Type DEBUG  -Text "Connect to GRAPH API and get Header"
            #Connect to GRAPH API
            $tokenBody = @{
                Grant_Type    = "client_credentials"
                Scope         = "https://graph.microsoft.com/.default"
                Client_Id     = $a2m_AzureGraphMailCred_clientID
                Client_Secret = $a2m_AzureGraphMailCred_Clientsecret
            }
            $tokenResponse = Invoke-RestMethod -Uri "https://login.microsoftonline.com/$a2m_AzureGraphMailCred_tenantID/oauth2/v2.0/token" -Method POST -Body $tokenBody
            $ENTRA_token_Header = @{
                "Authorization" = "Bearer $($tokenResponse.access_token)"
                "Content-type"  = "application/json"
            }


            #Send Mail    
            $URLsend = "https://graph.microsoft.com/v1.0/users/$a2m_SMTPSender/sendMail"
            Write-au2matorLog -Type DEBUG  -Text "URL: $URLsend"
            $BodyJsonsend = @"
                    {
                        "message": {
                          "subject": "$f_Subject",
                          "body": {
                            "contentType": "HTML",
                            "content": "$($HTMLBody.replace('"',"'").replace('\',"\\"))"
                          },
                          "toRecipients": [
                            {
                              "emailAddress": {
                                "address": "$Recipient"
                              }
                            }
                          ]
                        },
                        "saveToSentItems": "$a2m_saveToSentItems"
                      }
"@
            $Out = Invoke-RestMethod -Method POST -Uri $URLsend -Headers $ENTRA_token_Header -Body $BodyJsonsend -ContentType "application/json; charset=utf-8"



            #Write-au2matorLog -Type DEBUG -Text "Body: $BodyJsonsend"
            Write-au2matorLog -Type DEBUG -Text "Mail sent with GRAPH API"
        }
    }
    catch {
        Write-au2matorLog -Type WARNING -Text "Error on sending Mail"
        Write-au2matorLog -Type WARNING -Text $($_.Exception.Message)
    }

}

Function Get-EndUserText {
    [CmdletBinding()]
    Param(
        [ValidateSet('EN', 'DE', 'HU', 'FR')]
        [string]$Language,
        [ValidateSet('Created', 'Failed', 'CreateFailed', 'AddressFailed', 'PhoneFailed', 'AdvancedFailed', 'GroupFailed', 'SyncFailed', 'O365Failed')]   # add your own keys here
        [string]$Key,
        [hashtable]$Placeholders,
        [ValidateSet('au2matorReturn', 'AdditionalHTML', 'Subject')]
        [string]$Type
    )
    Write-au2matorLog -Type DEBUG -Text "Function Get-EndUserText"

    #Region Phrases
    #One hashtable per language, key = <Key>_<Type>, placeholders as {Name}
    $Phrases_DE = @{
        "Created_au2matorReturn"        = "Benutzer {DisplayName} wurde erstellt"
        "Created_AdditionalHTML"        = "<br>Benutzer {DisplayName} wurde erstellt<br>Benutzername: {UPN}<br>"
        "Failed_au2matorReturn"         = "Fehler bei der Erstellung des Benutzers, Fehler: {Error}"
        "CreateFailed_AdditionalHTML"   = "<br>Benutzer konnte nicht erstellt werden<br>Fehler: {Error}"
        "AddressFailed_AdditionalHTML"  = "<br>Adressdaten des Benutzers konnten nicht gesetzt werden<br>"
        "PhoneFailed_AdditionalHTML"    = "<br>Telefondaten des Benutzers konnten nicht gesetzt werden<br>"
        "AdvancedFailed_AdditionalHTML" = "<br>Erweiterte Benutzerdaten konnten nicht gesetzt werden<br>"
        "GroupFailed_AdditionalHTML"    = "<br>Benutzer konnte nicht zur Gruppe hinzugefügt werden: {Group}<br>"
        "SyncFailed_AdditionalHTML"     = "<br>Azure AD Sync konnte nicht ausgeführt werden: {UPN}<br>"
        "O365Failed_AdditionalHTML"     = "<br>Office 365 Eigenschaften konnten nicht gesetzt werden: {UPN}<br>"
    }
    $Phrases_EN = @{
        "Created_au2matorReturn"        = "User {DisplayName} has been created"
        "Created_AdditionalHTML"        = "<br>User {DisplayName} has been created<br>Username: {UPN}<br>"
        "Failed_au2matorReturn"         = "Failed to create the User, Error: {Error}"
        "CreateFailed_AdditionalHTML"   = "<br>Failed to create User<br>Error: {Error}"
        "AddressFailed_AdditionalHTML"  = "<br>Failed to update User Address Details<br>" # Fix v2.1: typo "Adresse"
        "PhoneFailed_AdditionalHTML"    = "<br>Failed to update Phone Details<br>"
        "AdvancedFailed_AdditionalHTML" = "<br>Failed to update Advanced Details<br>"
        "GroupFailed_AdditionalHTML"    = "<br>failed to add User to Group: {Group}<br>"
        "SyncFailed_AdditionalHTML"     = "<br>failed to run Azure AD Sync: {UPN}<br>"
        "O365Failed_AdditionalHTML"     = "<br>failed to set Office 365 Properties: {UPN}<br>"
    }
    #Endregion Phrases

    if (-not (Get-Variable "Phrases_$($Language)" -ErrorAction SilentlyContinue)) { $Language = "EN" }   # HU and FR fall back to EN unless defined
    $MailPhrases = Get-Variable "Phrases_$($Language)" -ValueOnly
    $f_Text = $MailPhrases["${Key}_$Type"]
    foreach ($placeholder in $Placeholders.GetEnumerator()) {
        $f_Text = $f_Text.replace("{$($placeholder.Key)}", [string]$placeholder.Value)
    }
    return $f_Text
}

#endregion Functions



#region AdvancedVariables
Write-au2matorLog -Type DEBUG -Text "Start AdvancedVariables"

#region AdvancedVariables_MailSettings
[bool]$a2m_SendMailToInitiatedByUser = $true # Send a Mail to InitiatedBy after Service is completed
[bool]$a2m_SendMailToTargetUser = $true # Send Mail to Target User after Service is completed
[bool]$a2m_SendGlobalMail = $false # set to true if you want to use the Mail Settings in the Automation Part, so auth gets initialized

[bool]$a2m_AddRequestDetails = $false #controle if the Questions and Answers are added to the Mail

[string]$a2m_MailMethod = "SMTP" #SMTP, GRAPHAPI
[string]$a2m_SMTPSender = "SelfService@au2mator.com"

#Mail Desing
#COLOR and LOGO
[string]$a2m_MailBackgroundTableHeader = "#6ddc36" ##MailBackgroundTableHeader
[string]$a2m_MailBackgroundButton = "#6ddc36" ##MailBackgroundButton
[string]$a2m_MailBackgroundRequestID = "#333333" ##MailBackgroundRequestID
[string]$a2m_MailBackgroundTableFooter = "#333333" ##MailBackgroundTableFooter

#Logo Settings
[string]$a2m_LogoType = "Base64" #URL, Base64
[string]$a2m_Logoheight = "43" #Logo Height
[string]$a2m_LogoWidth = "198" #Logo Width
[string]$a2m_LogoURL = "https://au2mator.com/wp-content/uploads/2018/02/HPLogoau2mator-1.png" #Logo URL

# base64 String 
# $base64string = [Convert]::ToBase64String([IO.File]::ReadAllBytes("C:\Temp\Logo.png"))
[string]$a2m_LogoBase64 = "iVBORw0KGgoAAAANSUhEUgAAAMYAAAArCAYAAAAjQfcBAAAACXBIWXMAAC4jAAAuIwF4pT92AAAF6GlUWHRYTUw6Y29tLmFkb2JlLnhtcAAAAAAAPD94cGFja2V0IGJlZ2luPSLvu78iIGlkPSJXNU0wTXBDZWhpSHpyZVN6TlRjemtjOWQiPz4gPHg6eG1wbWV0YSB4bWxuczp4PSJhZG9iZTpuczptZXRhLyIgeDp4bXB0az0iQWRvYmUgWE1QIENvcmUgNS42LWMxNDAgNzkuMTYwNDUxLCAyMDE3LzA1LzA2LTAxOjA4OjIxICAgICAgICAiPiA8cmRmOlJERiB4bWxuczpyZGY9Imh0dHA6Ly93d3cudzMub3JnLzE5OTkvMDIvMjItcmRmLXN5bnRheC1ucyMiPiA8cmRmOkRlc2NyaXB0aW9uIHJkZjphYm91dD0iIiB4bWxuczp4bXA9Imh0dHA6Ly9ucy5hZG9iZS5jb20veGFwLzEuMC8iIHhtbG5zOmRjPSJodHRwOi8vcHVybC5vcmcvZGMvZWxlbWVudHMvMS4xLyIgeG1sbnM6cGhvdG9zaG9wPSJodHRwOi8vbnMuYWRvYmUuY29tL3Bob3Rvc2hvcC8xLjAvIiB4bWxuczp4bXBNTT0iaHR0cDovL25zLmFkb2JlLmNvbS94YXAvMS4wL21tLyIgeG1sbnM6c3RFdnQ9Imh0dHA6Ly9ucy5hZG9iZS5jb20veGFwLzEuMC9zVHlwZS9SZXNvdXJjZUV2ZW50IyIgeG1wOkNyZWF0b3JUb29sPSJBZG9iZSBQaG90b3Nob3AgQ0MgKE1hY2ludG9zaCkiIHhtcDpDcmVhdGVEYXRlPSIyMDE4LTAyLTE0VDE3OjA2OjE4KzAxOjAwIiB4bXA6TW9kaWZ5RGF0ZT0iMjAxOC0wMi0yMVQyMDowMiswMTowMCIgeG1wOk1ldGFkYXRhRGF0ZT0iMjAxOC0wMi0yMVQyMDowMiswMTowMCIgZGM6Zm9ybWF0PSJpbWFnZS9wbmciIHBob3Rvc2hvcDpDb2xvck1vZGU9IjMiIHBob3Rvc2hvcDpJQ0NQcm9maWxlPSJzUkdCIElFQzYxOTY2LTIuMSIgeG1wTU06SW5zdGFuY2VJRD0ieG1wLmlpZDo2Y2IwOTE1Ni1mNDU4LTQwMzUtOThlMy0zMDZjODcxMDgyYTkiIHhtcE1NOkRvY3VtZW50SUQ9ImFkb2JlOmRvY2lkOnBob3Rvc2hvcDowZWE1YWNiZi0wMWI0LTUzNGMtOTM0MS04NTM2OGZiOWU1OGUiIHhtcE1NOk9yaWdpbmFsRG9jdW1lbnRJRD0ieG1wLmRpZDplZTgwMjE0NS05M2UyLTRkMTAtYmZiMi1mMWMyMDZlMDFkYTgiPiA8eG1wTU06SGlzdG9yeT4gPHJkZjpTZXE+IDxyZGY6bGkgc3RFdnQ6YWN0aW9uPSJjcmVhdGVkIiBzdEV2dDppbnN0YW5jZUlEPSJ4bXAuaWlkOmVlODAyMTQ1LTkzZTItNGQxMC1iZmIyLWYxYzIwNmUwMWRhOCIgc3RFdnQ6d2hlbj0iMjAxOC0wMi0xNFQxNzowNjoxOCswMTowMCIgc3RFdnQ6c29mdHdhcmVBZ2VudD0iQWRvYmUgUGhvdG9zaG9wIENDIChNYWNpbnRvc2gpIi8+IDxyZGY6bGkgc3RFdnQ6YWN0aW9uPSJzYXZlZCIgc3RFdnQ6aW5zdGFuY2VJRD0ieG1wLmlpZDo2Y2IwOTE1Ni1mNDU4LTQwMzUtOThlMy0zMDZjODcxMDgyYTkiIHN0RXZ0OndoZW49IjIwMTgtMDItMjFUMjA6MDIrMDE6MDAiIHN0RXZ0OnNvZnR3YXJlQWdlbnQ9IkFkb2JlIFBob3Rvc2hvcCBDQyAoTWFjaW50b3NoKSIgc3RFdnQ6Y2hhbmdlZD0iLyIvPiA8L3JkZjpTZXE+IDwveG1wTU06SGlzdG9yeT4gPC9yZGY6RGVzY3JpcHRpb24+IDwvcmRmOlJERj4gPC94OnhtcG1ldGE+IDw/eHBhY2tldCBlbmQ9InIiPz5fFtFdAAAafElEQVR4nO2debRnVXXnP/vc+/u9VwOvqAEKKIJhksEgLZpygEYmo5IEMaKlqI0rkWBcSkSFUjRJG4NDi9go0sZ0TCAEUaJGgoAaDUsUEWic4gIKQYoZC6qo8b33u/fs3X+cc3733N/7vZqkqOrVb6911/vde8898z577+/e5zzZd9+D2E6aCxwIHAW8GHg2sBgYAymBGmwd8ChwN3AL8FNgBbBpewsdJFWl2x1hv/0OBAwA5xzOFTjnEJF+2vTbzADDe52S5umiHZFnTqEN7fvpyvTe470HjLIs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"





if ($a2m_SendMailToInitiatedByUser -or $a2m_SendMailToTargetUser -or $a2m_SendGlobalMail) {
    Write-au2matorLog -Type DEBUG -Text "Send Mail to InitiatedBy or TargetUser or GlobalMail"

    #### SMTP Settings
    if ($a2m_MailMethod -eq "SMTP") {
        Write-au2matorLog -Type DEBUG -Text "MailMethod is SMTP"
    
        #Settings for SMTP
        $a2m_SMTPServer = "smtp.office365.com"
        $a2m_SMPTAuthentication = $true #When True, User and Password needed
        $a2m_EnableSSLforSMTP = $true  
        $a2m_SMTPPort = "587"

        if ($a2m_SMPTAuthentication) {
            if ($a2m_Authentication -eq "KeyVault") {
                Write-au2matorLog -Type DEBUG -Text "SMTP Mail: Authentication is KeyVault"

                $a2m_SMTPUser = Get-AZKeyVaultSecret -SecretName "SMTPUser"
                $a2m_SMTPPassword = Get-AZKeyVaultSecret -SecretName "SMTPUserPassword"
                $a2m_SMTPPasswordSEC = ConvertTo-SecureString $a2m_SMTPPassword -AsPlainText -Force
                $a2m_SMTPcredential = New-Object System.Management.Automation.PSCredential ($a2m_SMTPUser, $a2m_SMTPPasswordSEC)
            }

            if ($a2m_Authentication -eq "Stored") {
                Write-au2matorLog -Type DEBUG -Text "SMTP Mail: Authentication is Stored"

                $a2m_SMTPcredential_File = "SMTPCreds.xml"
                $a2m_SMTPcredential = Import-CliXml -Path (Get-ChildItem -Path $a2m_CredentialStorePath -Filter $a2m_SMTPcredential_File).FullName
            }

            if ($a2m_Authentication -eq "Other") {
                Write-au2matorLog -Type DEBUG -Text "SMTP Mail: Authentication is Other"

                $a2m_SMTPcredential = Get-AutomationPSCredential -Name "SMTPCredential"
            }
        }
    }

    #### GRAPH APi Settings
    if ($a2m_MailMethod -eq "GRAPHAPI") {
        Write-au2matorLog -Type DEBUG -Text "MailMethod is GRAPHAPI"
    
        #Settings for GRAPH API
        $a2m_saveToSentItems = "true"

        if ($a2m_Authentication -eq "KeyVault") {
            Write-au2matorLog -Type DEBUG -Text "GRAPHAPI Mail: Authentication is KeyVault"
    
            $a2m_AzureGraphMailCred_clientID = Get-AZKeyVaultSecret -SecretName  "SendMail-clientID"  #Change with your KeyVault Variable
            $a2m_AzureGraphMailCred_Clientsecret = Get-AZKeyVaultSecret -SecretName  "SendMail-Clientsecret"  #Change with your KeyVault Variable
            $a2m_AzureGraphMailCred_tenantID = Get-AZKeyVaultSecret -SecretName  "SendMail-tenantID"  #Change with your KeyVault Variable
        }

        if ($a2m_Authentication -eq "Stored") {
            Write-au2matorLog -Type DEBUG -Text "GRAPHAPI Mail: Authentication is Stored"
        
            $a2m_AzureGraphMailCred_File = "" #enter your File name
            $a2m_AzureGraphMailCred = Import-CliXml -Path (Get-ChildItem -Path $a2m_CredentialStorePath -Filter $a2m_AzureGraphMailCred_File).FullName
            $a2m_AzureGraphMailCred_clientID = $a2m_AzureGraphMailCred.clientid
            $a2m_AzureGraphMailCred_Clientsecret = $a2m_AzureGraphMailCred.clientsecret
            $a2m_AzureGraphMailCred_tenantID = $a2m_AzureGraphMailCred.tenantID
        }

        if ($a2m_Authentication -eq "Other") {
            Write-au2matorLog -Type DEBUG -Text "GRAPHAPI Mail: Authentication is Other"

            $a2m_AzureGraphMailCred_clientID = get-automationvariable -Name "SendMail-clientID" #Change with your Automation Variable
            $a2m_AzureGraphMailCred_Clientsecret = get-automationvariable -Name "SendMail-Clientsecret" #Change with your Automation Variable
            $a2m_AzureGraphMailCred_tenantID = get-automationvariable -Name "SendMail-tenantID" #Change with your Automation Variable
        }
    }
}
#endregion AdvancedVariables_MailSettings



#endregion AdvancedVariables

#region CustomVariables
# Service specific settings (environment, module list, Graph/KeyVault secret names, ...)
# Use a2m_Authentication (KeyVault, Stored, Other) like in the Mail settings above to load secrets
# No additional service credentials needed: the AD cmdlets run in the context of the au2mator service account

## Environment
[string]$DCServer = 'svdc01'
$Modules = @("ActiveDirectory") #$Modules = @("ActiveDirectory", "SharePointPnPPowerShellOnline")
$DoImportPSSession = $false   # $true to import the PSSession of $DCServer

## Script Handling
$ErrorCount = 0   # added in v 2.0: was not initialized in v 1.x, so "$ErrorCount -eq 0" was never true

## Office 365 / Azure AD Connect Credential (PSRemoting to the AD Sync Server + Exchange Online)
if ($a2m_Authentication -eq "KeyVault") {
    Write-au2matorLog -Type DEBUG -Text "O365 Credential: Authentication is KeyVault"
    $O365credentialUser = Get-AZKeyVaultSecret -SecretName "O365-User" #Change with your KeyVault Variable
    $O365credentialPassword = Get-AZKeyVaultSecret -SecretName "O365-Password" #Change with your KeyVault Variable
    $f_secpasswd = ConvertTo-SecureString $O365credentialPassword -AsPlainText -Force
    $O365credential = New-Object System.Management.Automation.PSCredential ($O365credentialUser, $f_secpasswd)
}

if ($a2m_Authentication -eq "Stored") {
    Write-au2matorLog -Type DEBUG -Text "O365 Credential: Authentication is Stored"
    $O365credential_File = "O365Creds.xml"
    $O365credential = Import-CliXml -Path (Get-ChildItem -Path $a2m_CredentialStorePath -Filter $O365credential_File).FullName
}

if ($a2m_Authentication -eq "Other") {
    Write-au2matorLog -Type DEBUG -Text "O365 Credential: Authentication is Other"
    $O365credential = Get-AutomationPSCredential -Name "O365Credential" #Change with your Automation Credential
}
#endregion CustomVariables

#region CustomFunctions
# Service specific functions
# (the original service had no custom functions)

#endregion CustomFunctions


#region Script
Write-au2matorLog -Type DEBUG -Text "Start Script"

#region Script_Prerequisites
# Install and import the Modules from $Modules (remove this region if not needed)
if ($DoImportPSSession) {
    Write-au2matorLog -Type DEBUG -Text "Import-Pssession"
    $PSSession = New-PSSession -ComputerName $DCServer
    Import-PSSession -Session $PSSession -DisableNameChecking -AllowClobber
}
foreach ($Module in $Modules) {
    if (-not (Get-Module -ListAvailable -Name $Module)) {
        Write-au2matorLog -Type DEBUG -Text "Module is not installed, try to install: $Module"
        try { Install-Module $Module -Force -Confirm:$false }
        catch {
            try {
                [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
                Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Force
                Install-Module $Module -Force -Confirm:$false
            }
            catch {
                Write-au2matorLog -Type ERROR -Text "could not install module: $Module"
                $a2m_au2matorReturn = "could not install module: $Module, Error: $($_.Exception.Message)"
                $a2m_AdditionalHTML = "could not install module: $Module<br>Error: $($_.Exception.Message)"
                $a2m_Status = "ERROR"
            }
        }
    }
    Import-Module $Module
}
#endregion Script_Prerequisites

#region Script_CustomCode
Write-au2matorLog -Type DEBUG -Text "Start Custom Code"
$error.Clear()

Write-au2matorLog -Type DEBUG -Text "Define TargetUserLanguage"
if ($a2m_hookjson.Internal.Language.length -gt 0) {
    $TargetUser_Language = $a2m_hookjson.Internal.Language.ToUpper()
}
else {
    $TargetUser_Language = $a2m_FallbackLanguage.ToUpper()
}
Write-au2matorLog -Type DEBUG -Text "TargetUserLanguage: $TargetUser_Language"

Write-au2matorLog -Type INFO -Text "Define all Values"

$ADPassword="<SET-INITIAL-PASSWORD>" #Placeholder - set your own initial password (or load it from KeyVault / Credential Store)
$AzureADSyncServer="AVMSRV002"

$ADFirstName = $c_Firstname
$ADLastName = $c_LastName
$ADName = "$c_LastName $c_Firstname"
$ADDisplayName = "$c_LastName $c_Firstname"
$ADDescription = "$c_Description"
$ADOffice = $c_Office
$ADTelephone = $c_Telephone

#MailFormat
$ADMail = "$c_Firstname.$c_LastName" + "@" + "$c_MailDomain"

$ADUPN = $ADMail

#Clean Username
$prestring = @'
ß;ö;ü;ä;à;á;é;è;ó;ò;ú;ù;í;ì;
'@;
$poststring = @'
ss;oe;ue;ae;a;a;e;e;o;o;u;u;i;i;
'@;
$delimeter = ';';
[array]$prestrings = $prestring -split $delimeter;
[array]$poststrings = $poststring -split $delimeter;
$ADUsername = $c_LastName.ToLower()
for ($i = 0; $i -le $prestrings.count; $i++) {
    $ADUsername = $ADUsername -replace ($prestrings[$i], $poststrings[$i]);
}
if ($ADUsername.Length -gt 10) {
    $ADUsername = $ADUsername.Substring(0, 10)
}

$ADHomePhone = $c_HomePhone
$ADPager = $c_Pager
$ADMobile = $c_Mobile
$ADFax = $c_Fax
$ADIPPhone = $c_IPPhone

$ADJobTitle = $c_JobTitle


$ADDepartment = $c_Department

$ADStreet=(Get-ADOrganizationalUnit -Identity $c_Location).StreetAddress
$ADZip=(Get-ADOrganizationalUnit -Identity $c_Location).Postalcode
$ADCity=(Get-ADOrganizationalUnit -Identity $c_Location).Name
$ADCountry=(Get-ADOrganizationalUnit -Identity $c_Location).country

#AD Creds
$ADActionUserName="User"
$ADActionPassword="Password"
$ADcredential = New-Object System.Management.Automation.PSCredential($ADActionUserName,(ConvertTo-SecureString $ADActionPassword -AsPlainText -Force))


$ADCompany = "au2mator.com"
$ADManager = $c_Manager
$ADGroups = $c_Groups.Split(";")
$ADDestOU = $DestOU

Write-au2matorLog -Type INFO -Text "Try to create the  User"

try {
    $NewUser = New-ADUser -UserPrincipalName $ADUPN -Path $c_Location -Country $ADCountry -GivenName $ADFirstName -Surname $ADLastName -SamAccountName $ADUsername -Name $ADName -DisplayName $ADDisplayName -Description $ADDescription -AccountPassword (ConvertTo-SecureString $ADPassword -AsPlainText -force) -Enabled $true -PassThru -Credential $ADcredential
    Write-au2matorLog -Type INFO -Text "New User created"

    try {
        $NewUser | Set-ADUser -Office $ADOffice -Credential $ADcredential
        $NewUser | Set-ADUser -StreetAddress $ADStreet -Credential $ADcredential
        $NewUser | Set-ADUser -PostalCode $ADZip -Credential $ADcredential
        $NewUser | Set-ADUser -City $ADCity -Credential $ADcredential
        $NewUser | Set-ADUser -Country $ADCountry -Credential $ADcredential

        Write-au2matorLog -Type INFO -Text "User updated with Adresse Details"


        try {
            $NewUser | Set-ADUser -fax $ADFax -Credential $ADcredential
            $NewUser | Set-ADUser -MobilePhone $ADMobile -Credential $ADcredential
            $NewUser | Set-ADUser -OfficePhone $ADTelephone -Credential $ADcredential

            Write-au2matorLog -Type INFO -Text "User updated with Phone Details"

            try {
                $NewUser | Set-ADUser -Title $ADJobTitle -Credential $ADcredential
                $NewUser | Set-ADUser -Department $ADDepartment -Credential $ADcredential
                $NewUser | Set-ADUser -Company $ADCompany -Credential $ADcredential
                $NewUser | Set-ADUser -Manager $ADManager -Credential $ADcredential
                $NewUser | Set-ADUser -EmailAddress $ADMail -Credential $ADcredential
                Write-au2matorLog -Type INFO -Text "User updated with Advanced Details"

                try {
                    foreach ($Adgroup in $ADGroups) {
                        Write-au2matorLog -Type INFO -Text "Try to add User to Group: $Adgroup"
                        Add-ADGroupMember -Identity $Adgroup -Members $NewUser -Credential $ADcredential
                    }



                    if ($c_Office365License -eq "Office 365 E3") {
                        Write-au2matorLog -Type INFO -Text "Try to add User to Group: LIC-O365_E3"
                        Add-ADGroupMember -Identity "LIC-O365_E3" -Members $NewUser -Credential $ADcredential
                    }

                    if ($c_Office365License -eq "Office 365 F3") {
                        Write-au2matorLog -Type INFO -Text "Try to add User to Group: LIC-O365_F3"
                        Add-ADGroupMember -Identity "LIC-O365_F3" -Members $NewUser -Credential $ADcredential
                    }



                    try {
                        Write-au2matorLog -Type INFO -Text "run Azure Sync"
                        $ADsession=New-PSSession -ComputerName $AzureADSyncServer -Credential $O365credential -Authentication kerberos

                        Import-PSSession -Session $ADsession -DisableNameChecking -CommandName Start-ADSyncSyncCycle

                        Start-ADSyncSyncCycle -PolicyType Delta

                        Write-au2matorLog -Type INFO -Text "Wait 60 Seconds"
                        Start-Sleep -Seconds 60

                        try {
                            Write-au2matorLog -Type INFO -Text "run Office 365 Commands"

                            #Import-Module AzureAd
                            #Connect-AzureAD -Credential $O365credential
                            $session = New-PSSession -ConfigurationName Microsoft.Exchange -ConnectionUri https://outlook.office365.com/powershell-liveid/ -Credential $O365credential -Authentication Basic -AllowRedirection
                            Import-PSSession $Session -DisableNameChecking

                            Write-au2matorLog -Type INFO -Text "Wait for the Mailbox"

                            $i = 0
                            do {
                                if (Get-Mailbox -Identity $ADUPN) {
                                    Write-au2matorLog -Type INFO -Text "Mailbox found and synced"

                                    Set-MailboxRegionalConfiguration -Identity $ADUPN -Language $c_MailboxLanguage  -LocalizeDefaultFolderName:$true -Confirm:$false -TimeFormat $null -DateFormat $Null


                                    $i = 31
                                }
                                else {
                                    Start-Sleep -Seconds 30
                                    Write-au2matorLog -Type INFO -Text "Sleep 30 seconds"
                                    $i++
                                }
                            } until ($i -gt 30)

                        }
                        catch {
                            Write-au2matorLog -Type ERROR -Text "failed to set Office 365 Properties: $ADUPN , Error: $_"
                            $ErrorCount = 1
                            $a2m_AdditionalHTML = Get-EndUserText -Language $TargetUser_Language -Key "O365Failed" -Type AdditionalHTML -Placeholders @{ UPN = $ADUPN }
                        }


                    }
                    catch {
                        Write-au2matorLog -Type ERROR -Text "failed to run Azure AD Sync: $ADUPN , Error: $_"
                        $ErrorCount = 1
                        $a2m_AdditionalHTML = Get-EndUserText -Language $TargetUser_Language -Key "SyncFailed" -Type AdditionalHTML -Placeholders @{ UPN = $ADUPN }
                    }


                }
                catch {
                    Write-au2matorLog -Type ERROR -Text "failed to add User to Group: $Adgroup , Error: $_"
                    $ErrorCount = 1
                    $a2m_AdditionalHTML = Get-EndUserText -Language $TargetUser_Language -Key "GroupFailed" -Type AdditionalHTML -Placeholders @{ Group = $Adgroup }
                }

            }
            catch {
                Write-au2matorLog -Type ERROR -Text "Failed to update Advanced Details, Error: $_"
                $ErrorCount = 1
                $a2m_AdditionalHTML = Get-EndUserText -Language $TargetUser_Language -Key "AdvancedFailed" -Type AdditionalHTML -Placeholders @{}
            }

        }
        catch {
            Write-au2matorLog -Type ERROR -Text "Failed to update Phone Details, Error: $_" # Fix v2.1: log type ERROR (was INFO)
            $ErrorCount = 1
            $a2m_AdditionalHTML = Get-EndUserText -Language $TargetUser_Language -Key "PhoneFailed" -Type AdditionalHTML -Placeholders @{}
        }

    }
    catch {
        Write-au2matorLog -Type ERROR -Text "Failed to update User Adresse Details, Error: $_"
        $ErrorCount = 1
        $a2m_AdditionalHTML = Get-EndUserText -Language $TargetUser_Language -Key "AddressFailed" -Type AdditionalHTML -Placeholders @{}
    }


}
catch {
    Write-au2matorLog -Type ERROR -Text "Failed to create User, Error: $_"
    $ErrorCount = 1
    $a2m_AdditionalHTML = Get-EndUserText -Language $TargetUser_Language -Key "CreateFailed" -Type AdditionalHTML -Placeholders @{ Error = $_.Exception.Message }
}



if ($ErrorCount -eq 0) {
    $Placeholders = @{ DisplayName = (Get-ADUser -identity $NewUser).DisplayName; UPN = (Get-ADUser -identity $NewUser).UserPrincipalName }
    $a2m_au2matorReturn = Get-EndUserText -Language $TargetUser_Language -Key "Created" -Type au2matorReturn -Placeholders $Placeholders
    $a2m_AdditionalHTML = Get-EndUserText -Language $TargetUser_Language -Key "Created" -Type AdditionalHTML -Placeholders $Placeholders
    $a2m_Status = "COMPLETED"
}
else {
    $a2m_au2matorReturn = Get-EndUserText -Language $TargetUser_Language -Key "Failed" -Type au2matorReturn -Placeholders @{ Error = "$Error" }
    $a2m_Status = "ERROR"
}
#endregion Script_CustomCode

#endregion Script

#region Return
Write-au2matorLog -Type DEBUG -Text "Service finished"

if ($a2m_SendMailToInitiatedByUser -or $a2m_SendMailToTargetUser) {
    Write-au2matorLog -Type DEBUG -Text "We need to Send Mail, so get all Infos"
    $UserInput = Get-UserInput -RequestID $RequestId
    $HTML = Get-MailContent -RequestID $RequestId -RequestTitle $Service -EndDate $UserInput.ApprovedTime -TargetUserId $UserInput.TargetUserId -InitiatedBy $UserInput.InitiatedBy -Status $a2m_Status -PortalURL $a2m_PortalURL -AdditionalHTML $a2m_AdditionalHTML -InputHTML $UserInput.html -Language $UserInput.Language
}

if ($a2m_SendMailToInitiatedByUser) {
    Write-au2matorLog -Type DEBUG -Text "Send Mail to Initiated By User"
    Send-ServiceMail -HTMLBody $HTML -RequestID $RequestId -Recipient $($UserInput.MailInitiatedBy) -RequestStatus $a2m_Status -ServiceName $Service
}

if ($a2m_SendMailToTargetUser) {
    Write-au2matorLog -Type DEBUG -Text "Send Mail to Target User"
    Send-ServiceMail -HTMLBody $HTML -RequestID $RequestId -Recipient $($UserInput.MailTarget) -RequestStatus $a2m_Status -ServiceName $Service
}

#region Cleanup
#Clean Logs (runs before the return value is sent)
if ($a2m_LogLocation -eq "Hybrid" -or $a2m_LogLocation -eq "Local") {
    Write-au2matorLog -Type DEBUG -Text "Clean Log Files"
    $limit = (Get-Date).AddDays(-$a2m_LogDeleteAfterDays)
    Get-ChildItem -Path $a2m_LogPath -Filter "*$a2m_LogfileName.log" -ErrorAction SilentlyContinue | Where-Object { !$_.PSIsContainer -and $_.CreationTime -lt $limit } | Remove-Item -Force -ErrorAction SilentlyContinue
}
#endregion Cleanup

return $a2m_au2matorReturn
#endregion Return
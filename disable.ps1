#################################################
# HelloID-Conn-Prov-Target-Key2Belastingen-Disable
# PowerShell V2
#################################################

# Enable TLS1.2
[System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12

#region functions
function New-OracleConnection {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory)]
        [string]
        $ConnectionString,

        [Parameter()]
        [string]
        $Username,

        [Parameter()]
        [string]
        $Password
    )
    try {
        $oracleAssembly = [Reflection.Assembly]::LoadWithPartialName('System.Data.OracleClient')
        if ($null -eq $oracleAssembly) {
            throw 'System.Data.OracleClient could not be loaded. Verify that the action runs in Windows PowerShell 5.1 and the Oracle Client matches the PowerShell architecture.'
        }
        if (-not [string]::IsNullOrEmpty($Username) -and -not [string]::IsNullOrEmpty($Password)) {
            $oracleConnectionString = "$ConnectionString;User Id=$Username;Password=$Password;"
        }
        elseif ([string]::IsNullOrEmpty($Username) -and [string]::IsNullOrEmpty($Password)) {
            if ($ConnectionString -notmatch '(?i)(^|;)\s*Integrated Security\s*=\s*(yes|true)\s*(;|$)') {
                throw "Configure both Username and Password, or add 'Integrated Security=yes' to the configured connection string to use the Windows account running the HelloID Agent."
            }
            $oracleConnectionString = $ConnectionString
        }
        else {
            throw "Configure both Username and Password, or leave both empty and add 'Integrated Security=yes' to the configured connection string."
        }
        $connection = [System.Data.OracleClient.OracleConnection]::new($oracleConnectionString)
        $connection.Open()
        Write-Verbose 'Successfully connected to Oracle database'
        Write-Output $connection
    }
    catch {
        $PSCmdlet.ThrowTerminatingError($_)
    }
}

function Invoke-OracleQuery {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory)]
        [System.Data.OracleClient.OracleConnection]
        $Connection,

        [Parameter(Mandatory)]
        [string]
        $Query,

        [Parameter(Mandatory)]
        [bool]
        $NonQuery
    )
    $command = $Connection.CreateCommand()
    $command.CommandText = $Query
    if ($NonQuery) {
        Write-Output $command.ExecuteNonQuery()
    }
    else {
        $adapter = [System.Data.OracleClient.OracleDataAdapter]::new($command)
        $dataSet = [System.Data.DataSet]::new()
        [void]$adapter.Fill($dataSet)
        Write-Output ($dataSet.Tables[0] | Select-Object -Property * -ExcludeProperty RowError, RowState, Table, ItemArray, HasErrors)
    }
}

function ConvertTo-OracleSqlLiteral {
    [CmdletBinding()]
    param (
        [Parameter()]
        [AllowNull()]
        $Value
    )

    if ($null -eq $Value -or [string]::IsNullOrEmpty([string]$Value)) {
        Write-Output 'NULL'
    }
    else {
        Write-Output "'$(([string]$Value).Replace("'", "''"))'"
    }
}

function Resolve-OracleError {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory)]
        [object]
        $ErrorObject
    )
    process {
        $oracleErrorObj = [PSCustomObject]@{
            ScriptLineNumber = $ErrorObject.InvocationInfo.ScriptLineNumber
            Line             = $ErrorObject.InvocationInfo.Line
            ErrorDetails     = $ErrorObject.Exception.Message
            FriendlyMessage  = $ErrorObject.Exception.Message
        }
        if ($ErrorObject.Exception.InnerException) {
            $oracleErrorObj.FriendlyMessage = $ErrorObject.Exception.InnerException.Message
        }
        Write-Output $oracleErrorObj
    }
}
#endregion functions

try {
    $actionMessage = 'verifying account reference'
    if ([string]::IsNullOrEmpty($($actionContext.References.Account))) {
        throw 'The account reference could not be found'
    }

    $connectionString = "Data Source=$($actionContext.Configuration.DataSource)"
    $splatNewOracleConnection = @{
        ConnectionString = $connectionString
        Username         = $actionContext.Configuration.Username
        Password         = $actionContext.Configuration.Password
    }
    $actionMessage = 'opening Oracle connection'
    $connection = New-OracleConnection @splatNewOracleConnection

    $outputFields = @($outputContext.Data.PSObject.Properties.Name | Where-Object { $_ })
    # Governance reconciliation resolutions run without person context, so the Disable field mapping is not available.
    # Apply the same value as the supplied field mapping: INDACTIEF = N. Keep these values in sync with the Disable field mapping.
    if ($actionContext.ReconciliationOrigin -eq 'reconciliation') {
        $actionContext.Data = [PSCustomObject]@{
            INDACTIEF = 'N'
        }
        $outputFields = @(@('GEBRCODE') + $outputFields + @($actionContext.Data.PSObject.Properties.Name | Where-Object { $_ }) | Select-Object -Unique)
        Write-Information "Reconciliation mode: disable ($(($actionContext.Data.PSObject.Properties | ForEach-Object { "$($_.Name)=$($_.Value)" }) -join ', '))"
    }
    $actionMessage = 'verifying mapped fields'
    $actionFields = @($actionContext.Data.PSObject.Properties.Name | Where-Object { $_ -and $_ -notin @('GEBRCODE', 'GEBR_ORA') })
    if (($actionFields | Measure-Object).Count -eq 0) {
        throw 'No fields are mapped for the Disable action. Map at least INDACTIEF with value N.'
    }
    $actionMessage = "querying WMS_GEBRCODE where GEBRCODE = [$($actionContext.References.Account)]"
    $queryGetAccount = "
    SELECT
        $((@('GEBRCODE') + $outputFields | Select-Object -Unique) -join ', ')
    FROM WMS_GEBRCODE
    WHERE GEBRCODE = '$($actionContext.References.Account)'
    "
    $splatQueryGetAccount = @{
        Connection = $connection
        Query      = $queryGetAccount
        NonQuery   = $false
    }
    $correlatedAccount = Invoke-OracleQuery @splatQueryGetAccount

    $actionMessage = 'determining action'
    if (($correlatedAccount | Measure-Object).Count -eq 1) {
        $outputContext.PreviousData = ($correlatedAccount | Select-Object -Property $outputFields | ConvertTo-Json -Depth 10 | ConvertFrom-Json)
        $outputContext.Data = ($correlatedAccount | Select-Object -Property $outputFields | ConvertTo-Json -Depth 10 | ConvertFrom-Json)

        $desiredProperties = foreach ($fieldName in $actionFields) {
            [PSCustomObject]@{
                Name  = $fieldName
                Value = if ([string]::IsNullOrEmpty([string]$actionContext.Data.$fieldName)) { '' } else { [string]$actionContext.Data.$fieldName }
            }
            $outputContext.Data.$fieldName = $actionContext.Data.$fieldName
        }
        $currentProperties = foreach ($fieldName in $actionFields) {
            [PSCustomObject]@{
                Name  = $fieldName
                Value = if ([string]::IsNullOrEmpty([string]$correlatedAccount.$fieldName)) { '' } else { [string]$correlatedAccount.$fieldName }
            }
        }
        $propertiesChanged = @(Compare-Object -CaseSensitive -ReferenceObject $currentProperties -DifferenceObject $desiredProperties -Property Name, Value -PassThru | Where-Object SideIndicator -eq '=>' | Select-Object -ExpandProperty Name)

        if (($propertiesChanged | Measure-Object).Count -gt 0) {
            $action = 'DisableAccount'
        }
        else {
            $action = 'NoChanges'
        }
    }
    elseif (($correlatedAccount | Measure-Object).Count -gt 1) {
        $action = 'MultipleFound'
    }
    else {
        $action = 'NotFound'
    }
    Write-Information "Determined action: [$action]"

    # DisableAccount: when switched off in the configuration the account is left unchanged and only an audit log is written, so a HelloID notification can inform functional management.
    # Only skipped when the account would actually change; an already disabled account stays NoChanges. Also applies to governance reconciliation resolutions.
    $disableAccountEnabled = $actionContext.Configuration.DisableAccount -ne $false
    if ($action -eq 'DisableAccount' -and -not $disableAccountEnabled) {
        $outputContext.Data = ($correlatedAccount | Select-Object -Property $outputFields | ConvertTo-Json -Depth 10 | ConvertFrom-Json)
        $action = 'SkipDisableAccount'
        Write-Information "Automatic disable is turned off. Determined action changed to: [$action]"
    }

    switch ($action) {
        'DisableAccount' {
            $actionMessage = "disabling WMS_GEBRCODE record [$($actionContext.References.Account)]. Properties changed: [$($propertiesChanged -join ', ')]"
            $setClauses = foreach ($fieldName in $propertiesChanged) {
                $sqlValue = ConvertTo-OracleSqlLiteral -Value $actionContext.Data.$fieldName
                "$fieldName = $sqlValue"
            }
            $queryDisableAccount = "
            UPDATE WMS_GEBRCODE
            SET $($setClauses -join ', ')
            WHERE GEBRCODE = '$($actionContext.References.Account)'
            "
            $splatQueryDisableAccount = @{
                Connection = $connection
                Query      = $queryDisableAccount
                NonQuery   = $true
            }

            if (-not ($actionContext.DryRun -eq $true)) {
                [void](Invoke-OracleQuery @splatQueryDisableAccount)

                $outputContext.AuditLogs.Add([PSCustomObject]@{
                        Action  = 'DisableAccount'
                        Message = "Disabled WMS_GEBRCODE record [$($actionContext.References.Account)]. Properties changed: [$($propertiesChanged -join ', ')]"
                        IsError = $false
                    })
            }
            else {
                Write-Information "[DryRun] Would disable WMS_GEBRCODE record [$($actionContext.References.Account)]. Properties changed: [$($propertiesChanged -join ', ')]"
            }
            break
        }

        'SkipDisableAccount' {
            if (-not ($actionContext.DryRun -eq $true)) {
                $outputContext.AuditLogs.Add([PSCustomObject]@{
                        Action  = 'DisableAccount'
                        Message = "Skipped disabling WMS_GEBRCODE record [$($actionContext.References.Account)]. Reason: automatic disable is turned off (DisableAccount). Functional management must review and disable the account manually."
                        IsError = $false
                    })
            }
            else {
                Write-Information "[DryRun] Would skip disabling WMS_GEBRCODE record [$($actionContext.References.Account)]. Reason: automatic disable is turned off (DisableAccount)"
            }
            break
        }

        'NoChanges' {
            $outputContext.AuditLogs.Add([PSCustomObject]@{
                    Message = "Skipped disabling WMS_GEBRCODE record [$($actionContext.References.Account)]. Reason: Already disabled."
                    IsError = $false
                })
            break
        }

        'MultipleFound' {
            throw "Multiple WMS_GEBRCODE records found with GEBRCODE: [$($actionContext.References.Account)]. Please correct this so the accounts are unique."
        }

        'NotFound' {
            throw "No WMS_GEBRCODE record found with GEBRCODE: [$($actionContext.References.Account)]."
        }
    }

    $outputContext.Success = $true
}
catch {
    $outputContext.Success = $false
    $ex = $PSItem
    if ($ex.Exception.GetBaseException().GetType().FullName -eq 'System.Data.OracleClient.OracleException') {
        $errorObj = Resolve-OracleError -ErrorObject $ex
        $warningMessage = "Error at Line '$($errorObj.ScriptLineNumber)': $($errorObj.Line). Error: $($errorObj.ErrorDetails)"
        $errorMessage = "Error $($actionMessage). Error: $($errorObj.FriendlyMessage)"
    }
    else {
        $warningMessage = "Error at Line '$($ex.InvocationInfo.ScriptLineNumber)': $($ex.InvocationInfo.Line). Error: $($ex.Exception.Message)"
        $errorMessage = "Error $($actionMessage). Error: $($ex.Exception.Message)"
    }
    Write-Warning $warningMessage

    $outputContext.AuditLogs.Add([PSCustomObject]@{
            Message = $errorMessage
            IsError = $true
        })
}
finally {
    if ($connection -and $connection.State -eq 'Open') {
        $connection.Close()
        Write-Verbose 'Successfully disconnected from Oracle database'
    }
    if ($connection) {
        $connection.Dispose()
    }
}

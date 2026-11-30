<#
.SYNOPSIS
    Commands of a test runner that has no Active Directory (dot-sourced by the test files).
.DESCRIPTION
    $global:PcmOfflineDirectoryStubs is the text of a New-Object command to paste into a runner script. A module that asks for a System.DirectoryServices entry or searcher
    gets a synthetic one (domain contoso.com, SID S-1-5-21-1000-2000-3000, no account with adminCount = 1) and NameTranslate is refused, so that no run of a test binds to
    LDAP or looks an account up.
.NOTES
    Author : Nicolas Fabert
#>
#Requires -Version 7.6

$global:PcmOfflineDirectoryStubs = @'
function global:New-Object {
    [CmdletBinding()]
    param([Parameter(Position = 0)][string]$TypeName, [Parameter(Position = 1)][object[]]$ArgumentList, [string]$ComObject, [hashtable]$Property)
    if ($ComObject -eq 'NameTranslate') { throw 'The server is not operational.' }
    if ($TypeName -eq 'System.DirectoryServices.DirectoryEntry') {
        $domainSid = [Security.Principal.SecurityIdentifier]::new('S-1-5-21-1000-2000-3000')
        $sidBytes = [byte[]]::new($domainSid.BinaryLength)
        $domainSid.GetBinaryForm($sidBytes, 0)
        $entry = [pscustomobject]@{ Properties = @{ defaultNamingContext = @('DC=contoso,DC=com'); objectSid = @(, $sidBytes) } }
        $entry | Add-Member -MemberType ScriptMethod -Name Dispose -Value { }
        $entry | Add-Member -MemberType NoteProperty -Name PSBase -Value $entry -Force
        return $entry
    }
    if ($TypeName -eq 'System.DirectoryServices.DirectorySearcher') {
        $searcher = [pscustomobject]@{ PageSize = 0 }
        $searcher | Add-Member -MemberType ScriptMethod -Name FindAll -Value { , @() }
        $searcher | Add-Member -MemberType ScriptMethod -Name Dispose -Value { }
        return $searcher
    }
    Microsoft.PowerShell.Utility\New-Object @PSBoundParameters
}
'@

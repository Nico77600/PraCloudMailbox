# The engine child of a run: the command line, the new console of the run (sign-in window of the Windows account broker),
# the redirected streams and their collectors. Dot-sourced by PRA.Gui.psm1.

$script:PraGuiNativeProcess = $null

function Add-PcmGuiNativeImport {
    <# One kernel32 import, emitted with Reflection.Emit: DllImport with SetLastError = true (the Win32 error is kept for Marshal.GetLastWin32Error / Get-PcmGuiWin32ErrorText). #>
    param([Parameter(Mandatory)][Reflection.Emit.TypeBuilder]$Type, [Parameter(Mandatory)][string]$Name, [string]$EntryPoint = '', [Parameter(Mandatory)][Type]$Return, [Parameter(Mandatory)][Type[]]$Parameters)
    if (-not $EntryPoint) { $EntryPoint = $Name }
    $method = $Type.DefineMethod($Name, 'Public,Static,PinvokeImpl,HideBySig', $Return, $Parameters)
    $method.SetImplementationFlags([Reflection.MethodImplAttributes]::PreserveSig)
    $import = [Runtime.InteropServices.DllImportAttribute]
    $attribute = New-Object Reflection.Emit.CustomAttributeBuilder($import.GetConstructor([Type[]]@([string])), [object[]]@('kernel32.dll'),
        [Reflection.FieldInfo[]]@($import.GetField('EntryPoint'), $import.GetField('CharSet'), $import.GetField('SetLastError')),
        [object[]]@($EntryPoint, [Runtime.InteropServices.CharSet]::Unicode, $true))
    $method.SetCustomAttribute($attribute)
}

function Get-PcmGuiWin32ErrorText {
    <# '<code>: <system message>' for a Win32 error code (Marshal.GetLastWin32Error after a native call). #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$Code)
    return ('{0}: {1}' -f $Code, (New-Object ComponentModel.Win32Exception($Code)).Message)
}

function Get-PcmGuiNativeProcessApi {
    <#
    CreateProcessW and its structures, bound in memory with Reflection.Emit in memory (no compiler, temporary file, DLL or cache). Used by the
    window to start the engine child with its own console while its three standard streams stay redirected. Every import keeps the Win32 error (SetLastError = true).
    Returns a table: Api (the static class), StartupInfo (STARTUPINFOW), StartupInfoEx (STARTUPINFOEXW: StartupInfo + lpAttributeList),
    ProcessInformation. Api methods: CreateProcessW (STARTUPINFOW), CreateProcessEx (the same native CreateProcessW with a STARTUPINFOEXW, for a handle list),
    InitializeProcThreadAttributeList, UpdateProcThreadAttribute, DeleteProcThreadAttributeList, GetExitCodeProcess, CloseHandle.
    #>
    if ($script:PraGuiNativeProcess) { return $script:PraGuiNativeProcess }
    $assembly = [Reflection.Emit.AssemblyBuilder]::DefineDynamicAssembly((New-Object Reflection.AssemblyName 'PraNativeProcess'), [Reflection.Emit.AssemblyBuilderAccess]::Run)
    $module = $assembly.DefineDynamicModule('PraNativeProcess')
    $startup = $module.DefineType('PraStartupInfo', 'Public,SequentialLayout,Sealed', [ValueType])
    foreach ($field in @(@('cb', [uint32]), @('lpReserved', [IntPtr]), @('lpDesktop', [IntPtr]), @('lpTitle', [IntPtr]), @('dwX', [uint32]), @('dwY', [uint32]),
            @('dwXSize', [uint32]), @('dwYSize', [uint32]), @('dwXCountChars', [uint32]), @('dwYCountChars', [uint32]), @('dwFillAttribute', [uint32]),
            @('dwFlags', [uint32]), @('wShowWindow', [uint16]), @('cbReserved2', [uint16]), @('lpReserved2', [IntPtr]),
            @('hStdInput', [IntPtr]), @('hStdOutput', [IntPtr]), @('hStdError', [IntPtr]))) { [void]$startup.DefineField($field[0], $field[1], 'Public') }
    $startupType = $startup.CreateType()
    $startupEx = $module.DefineType('PraStartupInfoEx', 'Public,SequentialLayout,Sealed', [ValueType])
    [void]$startupEx.DefineField('StartupInfo', $startupType, 'Public'); [void]$startupEx.DefineField('lpAttributeList', [IntPtr], 'Public')
    $startupExType = $startupEx.CreateType()
    $information = $module.DefineType('PraProcessInformation', 'Public,SequentialLayout,Sealed', [ValueType])
    foreach ($field in @(@('hProcess', [IntPtr]), @('hThread', [IntPtr]), @('dwProcessId', [uint32]), @('dwThreadId', [uint32]))) { [void]$information.DefineField($field[0], $field[1], 'Public') }
    $informationType = $information.CreateType()
    $type = $module.DefineType('Api', 'Public,Class,Sealed,Abstract')
    $createParameters = @([string], [Text.StringBuilder], [IntPtr], [IntPtr], [bool], [uint32], [IntPtr], [string])
    Add-PcmGuiNativeImport -Type $type -Name 'CreateProcessW' -Return ([bool]) -Parameters ([Type[]]($createParameters + @($startupType.MakeByRefType(), $informationType.MakeByRefType())))
    Add-PcmGuiNativeImport -Type $type -Name 'CreateProcessEx' -EntryPoint 'CreateProcessW' -Return ([bool]) -Parameters ([Type[]]($createParameters + @($startupExType.MakeByRefType(), $informationType.MakeByRefType())))
    Add-PcmGuiNativeImport -Type $type -Name 'InitializeProcThreadAttributeList' -Return ([bool]) -Parameters ([Type[]]@([IntPtr], [int], [int], [IntPtr].MakeByRefType()))
    Add-PcmGuiNativeImport -Type $type -Name 'UpdateProcThreadAttribute' -Return ([bool]) -Parameters ([Type[]]@([IntPtr], [uint32], [IntPtr], [IntPtr], [IntPtr], [IntPtr], [IntPtr]))
    Add-PcmGuiNativeImport -Type $type -Name 'DeleteProcThreadAttributeList' -Return ([void]) -Parameters ([Type[]]@([IntPtr]))
    Add-PcmGuiNativeImport -Type $type -Name 'GetExitCodeProcess' -Return ([bool]) -Parameters ([Type[]]@([IntPtr], [uint32].MakeByRefType()))
    Add-PcmGuiNativeImport -Type $type -Name 'CloseHandle' -Return ([bool]) -Parameters ([Type[]]@([IntPtr]))
    $script:PraGuiNativeProcess = @{ Api = $type.CreateType(); StartupInfo = $startupType; StartupInfoEx = $startupExType; ProcessInformation = $informationType }
    return $script:PraGuiNativeProcess
}

function ConvertTo-PcmGuiNativeArgument {
    <# CommandLineToArgvW: double backslashes before quotes and the closing quote. No shell is used. #>
    param([AllowEmptyString()][string]$Value)
    if ($Value.Contains([string][char]0)) { throw 'NUL is not a valid argument.' }
    $escaped = [regex]::Replace($Value, '(\\*)"', '$1$1\"')
    $escaped = [regex]::Replace($escaped, '(\\+)$', '$1$1')
    return '"' + $escaped + '"'
}

# The redirected output of the engine child goes straight to a file with pure .NET code: Stream.CopyToAsync (thread pool, no
# PowerShell code on a background thread, no compiler, no temporary DLL) copies the pipe to <base>.stdout.txt / .stderr.txt as the
# child writes, so a child that prints more than the pipe buffer never blocks whatever the window timer does. The window thread only
# reads what has been written so far, through a second FileStream, and decodes it with the console code page of the child.
function New-PcmGuiStreamCollector {
    <#
    .SYNOPSIS
        Collector of one redirected child stream: IsCompleted (end of stream), TakeText() (text received since the previous
        call) and Result (the whole text; waits for the end of the stream). The raw bytes are kept in -Path.
    #>
    param([Parameter(Mandatory)][IO.Stream]$Stream, [Parameter(Mandatory)][string]$Path, [Text.Encoding]$Encoding)
    # The child writes with the console code page; without a console in this host, UTF-8.
    if (-not $Encoding) { try { $Encoding = [Console]::OutputEncoding } catch { $Encoding = New-Object Text.UTF8Encoding($false) } }
    # Not buffered (bufferSize 1): each write reaches the file at once, so the window sees it.
    $file = New-Object IO.FileStream($Path, [IO.FileMode]::Create, [IO.FileAccess]::Write, [IO.FileShare]::ReadWrite, 1)
    $state = @{ Stream = $Stream; File = $file; Path = $Path; Task = $Stream.CopyToAsync($file); Offset = [long]0; Decoder = $Encoding.GetDecoder(); Encoding = $Encoding; Closed = $false }
    $collector = New-Object psobject -Property @{ State = $state }
    Add-Member -InputObject $collector -MemberType ScriptMethod -Name Close -Value {
        if (-not $this.State.Closed) {
            $this.State.Closed = $true
            try { $this.State.File.Flush() } catch { Write-Verbose $_.Exception.Message }
            $this.State.File.Dispose(); $this.State.Stream.Dispose()
        }
    }
    Add-Member -InputObject $collector -MemberType ScriptProperty -Name IsCompleted -Value {
        if (-not $this.State.Task.IsCompleted) { return $false }
        $this.Close()
        return $true
    }
    Add-Member -InputObject $collector -MemberType ScriptMethod -Name TakeText -Value {
        $reader = [IO.File]::Open($this.State.Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
        try {
            $count = [int][Math]::Min(1048576, $reader.Length - $this.State.Offset)
            if ($count -le 0) { return '' }
            [void]$reader.Seek($this.State.Offset, [IO.SeekOrigin]::Begin)
            $buffer = New-Object byte[] $count
            $read = $reader.Read($buffer, 0, $count)
            $this.State.Offset += $read
            $chars = New-Object char[] ($this.State.Encoding.GetMaxCharCount($read))
            $length = $this.State.Decoder.GetChars($buffer, 0, $read, $chars, 0)
            return [string]::new($chars, 0, $length)
        } finally { $reader.Dispose() }
    }
    Add-Member -InputObject $collector -MemberType ScriptProperty -Name Result -Value {
        try { $null = $this.State.Task.GetAwaiter().GetResult() } catch { Write-Verbose $_.Exception.Message }
        $this.Close()
        return $this.State.Encoding.GetString([IO.File]::ReadAllBytes($this.State.Path))
    }
    return $collector
}

function Start-PcmGuiNativeConsoleChild {
    <#
    .SYNOPSIS
        Starts the engine child of a cloud action in its OWN, new, visible console (CREATE_NEW_CONSOLE) with stdin, stdout and
        stderr still redirected to anonymous pipes. Returns the process and the three pipe streams.
    .DESCRIPTION
        .NET cannot ask for a new console together with redirected streams (ProcessStartInfo only inherits the console of the
        parent), so CreateProcessW is called directly through a Reflection.Emit binding (no compiler, no DLL).
        The child no longer shares the console of the terminal that started the window: closing or hiding that terminal does not
        reach the engine in the middle of an Apply, and the Windows account broker (WAM) of the interactive sign-in gets the
        window of this new console as its parent.
        Only the three pipe ends of the child are inherited: CreateProcess is given a STARTUPINFOEX with a PROC_THREAD_ATTRIBUTE_HANDLE_LIST
        naming them, so no other inheritable handle of the window process (a pipe end of another child, a file) reaches the engine - an
        extra copy of a pipe end held by the child would delay the end of the stream and the run would never complete. The window itself creates
        no inheritable handle but those three client ends, which it closes as soon as the child owns them.
        A child that dies before the window can attach to it (the process list no longer has it) is not silent: its error output is drained
        to the end of the stream, its exit code is read from the process handle, and both are in the error.
    #>
    param($Command, [string]$Root, [hashtable]$Environment)
    $native = Get-PcmGuiNativeProcessApi
    $out = New-Object IO.Pipes.AnonymousPipeServerStream([IO.Pipes.PipeDirection]::In, [IO.HandleInheritability]::Inheritable)
    $err = New-Object IO.Pipes.AnonymousPipeServerStream([IO.Pipes.PipeDirection]::In, [IO.HandleInheritability]::Inheritable)
    $in = New-Object IO.Pipes.AnonymousPipeServerStream([IO.Pipes.PipeDirection]::Out, [IO.HandleInheritability]::Inheritable)
    $title = [IntPtr]::Zero; $block = [IntPtr]::Zero; $attributeList = [IntPtr]::Zero; $handleList = [IntPtr]::Zero; $attributeListReady = $false
    $processHandle = $null; $threadHandle = $null
    try {
        $variables = [Environment]::GetEnvironmentVariables()
        $merged = @{}
        foreach ($key in $variables.Keys) { $merged[[string]$key] = [string]$variables[$key] }
        foreach ($key in $Environment.Keys) {
            if ($null -eq $Environment[$key]) { [void]$merged.Remove([string]$key) } else { $merged[[string]$key] = [string]$Environment[$key] }
        }
        # The environment block is sorted by upper-cased name, by UTF-16 code unit (never the culture collation).
        $names = [string[]]@($merged.Keys)
        $sortKeys = [string[]]@(foreach ($name in $names) { $name.ToUpperInvariant() })
        [Array]::Sort([Array]$sortKeys, [Array]$names, [Collections.IComparer][StringComparer]::Ordinal)
        $text = (@($names | ForEach-Object { $_ + '=' + $merged[$_] }) -join [string][char]0) + [string][char]0 + [string][char]0
        $block = [Runtime.InteropServices.Marshal]::StringToHGlobalUni($text)
        $title = [Runtime.InteropServices.Marshal]::StringToHGlobalUni('PRA Cloud Mailbox - cloud sign-in (keep this window open until the operation ends)')
        $api = $native.Api
        # The three client ends are the only handles the child may inherit.
        $clientHandles = @($in.ClientSafePipeHandle.DangerousGetHandle(), $out.ClientSafePipeHandle.DangerousGetHandle(), $err.ClientSafePipeHandle.DangerousGetHandle())
        $startupEx = [Activator]::CreateInstance($native.StartupInfoEx)
        $startup = $startupEx.GetType().GetField('StartupInfo').GetValue($startupEx)
        $startup.GetType().GetField('cb').SetValue($startup, [uint32][Runtime.InteropServices.Marshal]::SizeOf($startupEx))
        $startup.GetType().GetField('lpTitle').SetValue($startup, $title)
        $startup.GetType().GetField('dwFlags').SetValue($startup, [uint32]0x100)   # STARTF_USESTDHANDLES
        $startup.GetType().GetField('hStdInput').SetValue($startup, $clientHandles[0])
        $startup.GetType().GetField('hStdOutput').SetValue($startup, $clientHandles[1])
        $startup.GetType().GetField('hStdError').SetValue($startup, $clientHandles[2])
        $startupEx.GetType().GetField('StartupInfo').SetValue($startupEx, $startup)
        # Attribute list with PROC_THREAD_ATTRIBUTE_HANDLE_LIST (0x20002): first call asks the size, second one initialises the list.
        $initialize = New-Object object[] 4
        $initialize[0] = [IntPtr]::Zero; $initialize[1] = [int]1; $initialize[2] = [int]0; $initialize[3] = [IntPtr]::Zero
        [void]$api.GetMethod('InitializeProcThreadAttributeList').Invoke($null, $initialize)
        $size = [IntPtr]$initialize[3]
        if ($size -eq [IntPtr]::Zero) { throw ('The engine child process cannot start (attribute list size: {0}).' -f (Get-PcmGuiWin32ErrorText ([Runtime.InteropServices.Marshal]::GetLastWin32Error()))) }
        $attributeList = [Runtime.InteropServices.Marshal]::AllocHGlobal($size)
        $initialize[0] = $attributeList; $initialize[3] = $size
        if (-not [bool]$api.GetMethod('InitializeProcThreadAttributeList').Invoke($null, $initialize)) {
            throw ('The engine child process cannot start (InitializeProcThreadAttributeList failed: {0}).' -f (Get-PcmGuiWin32ErrorText ([Runtime.InteropServices.Marshal]::GetLastWin32Error())))
        }
        $attributeListReady = $true
        $handleList = [Runtime.InteropServices.Marshal]::AllocHGlobal([IntPtr]::Size * 3)
        for ($i = 0; $i -lt 3; $i++) { [Runtime.InteropServices.Marshal]::WriteIntPtr($handleList, $i * [IntPtr]::Size, [IntPtr]$clientHandles[$i]) }
        $update = New-Object object[] 7
        $update[0] = $attributeList; $update[1] = [uint32]0; $update[2] = [IntPtr]0x20002; $update[3] = $handleList; $update[4] = [IntPtr]([IntPtr]::Size * 3); $update[5] = [IntPtr]::Zero; $update[6] = [IntPtr]::Zero
        if (-not [bool]$api.GetMethod('UpdateProcThreadAttribute').Invoke($null, $update)) {
            throw ('The engine child process cannot start (UpdateProcThreadAttribute failed: {0}).' -f (Get-PcmGuiWin32ErrorText ([Runtime.InteropServices.Marshal]::GetLastWin32Error())))
        }
        $startupEx.GetType().GetField('lpAttributeList').SetValue($startupEx, $attributeList)
        $information = [Activator]::CreateInstance($native.ProcessInformation)
        $commandLine = New-Object Text.StringBuilder ('"' + $Command.FilePath + '" ' + $Command.Arguments)
        # CREATE_NEW_CONSOLE (0x10) | CREATE_UNICODE_ENVIRONMENT (0x400) | EXTENDED_STARTUPINFO_PRESENT (0x80000); bInheritHandles is true, but
        # only the three handles of the list are inherited.
        $arguments = New-Object object[] 10
        $arguments[1] = [Text.StringBuilder]$commandLine; $arguments[2] = [IntPtr]::Zero; $arguments[3] = [IntPtr]::Zero; $arguments[4] = $true
        $arguments[5] = [uint32](0x410 -bor 0x80000); $arguments[6] = [IntPtr]$block; $arguments[7] = [string]$Root; $arguments[8] = $startupEx.psobject.BaseObject; $arguments[9] = $information.psobject.BaseObject
        $created = [bool]$api.GetMethod('CreateProcessEx').Invoke($null, $arguments)
        $lastError = [Runtime.InteropServices.Marshal]::GetLastWin32Error()
        if (-not $created) { throw ('The engine child process cannot start (CreateProcess failed, Win32 error {0}).' -f (Get-PcmGuiWin32ErrorText $lastError)) }
        $information = $arguments[9]
        $processId = [int]$information.GetType().GetField('dwProcessId').GetValue($information)
        $processHandle = New-Object Microsoft.Win32.SafeHandles.SafeProcessHandle ($information.GetType().GetField('hProcess').GetValue($information), $true)
        $threadHandle = New-Object Microsoft.Win32.SafeHandles.SafeProcessHandle ($information.GetType().GetField('hThread').GetValue($information), $true)
        # The child owns its ends now: close ours. Closing the write end of its stdin gives it an end of file at once.
        $out.DisposeLocalCopyOfClientHandle(); $err.DisposeLocalCopyOfClientHandle(); $in.DisposeLocalCopyOfClientHandle()
        $in.Dispose()
        # Touching SafeHandle makes the Process object open and keep its own handle now, while ours still pins the process (its exit code stays readable).
        $process = $null
        try { $process = [Diagnostics.Process]::GetProcessById($processId); $null = $process.SafeHandle }
        catch {
            # The child is already gone (it died at start, before the window could attach): its error output and its exit code are not lost.
            $attachError = $_.Exception.Message
            $code = [uint32]0
            $codeArguments = New-Object object[] 2
            $codeArguments[0] = $processHandle.DangerousGetHandle(); $codeArguments[1] = $code
            [void]$api.GetMethod('GetExitCodeProcess').Invoke($null, $codeArguments)
            $exitCode = [uint32]$codeArguments[1]
            $errorText = ''
            if ($exitCode -ne 259) {   # 259 = STILL_ACTIVE: never wait for a child that has not ended
                $reader = New-Object IO.StreamReader($err)
                $task = $reader.ReadToEndAsync()
                if ($task.Wait(5000)) { $errorText = $task.Result.Trim() }
            }
            throw ('The engine child process ended before the window could attach to it (exit code {0}; {1}). Error output: {2}' -f $exitCode,$attachError,$(if ($errorText) { $errorText } else { '(none)' }))
        }
        return [pscustomobject]@{ Process = $process; Output = $out; Errors = $err }
    }
    catch {
        $out.Dispose(); $err.Dispose(); $in.Dispose()
        throw
    }
    finally {
        if ($threadHandle) { $threadHandle.Dispose() }
        if ($processHandle) { $processHandle.Dispose() }
        if ($attributeListReady) { try { $native.Api.GetMethod('DeleteProcThreadAttributeList').Invoke($null, @($attributeList)) | Out-Null } catch { Write-Verbose $_.Exception.Message } }
        if ($attributeList -ne [IntPtr]::Zero) { [Runtime.InteropServices.Marshal]::FreeHGlobal($attributeList) }
        if ($handleList -ne [IntPtr]::Zero) { [Runtime.InteropServices.Marshal]::FreeHGlobal($handleList) }
        if ($title -ne [IntPtr]::Zero) { [Runtime.InteropServices.Marshal]::FreeHGlobal($title) }
        if ($block -ne [IntPtr]::Zero) { [Runtime.InteropServices.Marshal]::FreeHGlobal($block) }
    }
}

function Start-PcmGuiChildProcess {
    <#
    .SYNOPSIS
        Starts the engine child of a run, every action in its own visible console (the Microsoft sign-in window and a prompt for credentials need one). Without a console only for the tests and the pictures (the hook NoConsole).
    .DESCRIPTION
        Never -NonInteractive (an interactive sign-in must be allowed to open its window); the child gets an end of file on its standard input instead, so a
        prompt nobody can answer fails at once instead of waiting for a keyboard. The events of the run are written to EventPath (PRA_EVENT_FILE), and
        StopPath names the file whose existence asks the run to stop after the current object (PRA_STOP_FILE).
    #>
    param($Command, [string]$Root, [string]$EventPath, [string]$StopPath = '', [string]$Nonce = '')
    if (-not (Test-Path -LiteralPath $Command.FilePath -PathType Leaf)) { throw ('{0} is unavailable for the engine child process.' -f [IO.Path]::GetFileName([string]$Command.FilePath)) }
    $needsWindow = ($null -ne $Command.PSObject.Properties['NeedsConsoleWindow']) -and [bool]$Command.NeedsConsoleWindow
    $environment = @{ PRA_EVENT_FILE = $EventPath; PRA_ICONS = 'Ascii'; PRA_STOP_FILE = $(if ($StopPath) { $StopPath } else { $null }); PRA_GUI_NONCE = $(if ($Nonce) { $Nonce } else { $null }); PCM_OWN_CONSOLE = $null }
    $base = $EventPath -replace '\.events\.jsonl$', ''
    # PCM_OWN_CONSOLE tells the engine that it runs in a console of its own, where it says that a sign-in is waiting (the standard streams of the engine are redirected to the window).
    if ($needsWindow) { $environment['PCM_OWN_CONSOLE'] = '1'; $child = Start-PcmGuiNativeConsoleChild $Command $Root $environment }
    else {
        $info = New-Object Diagnostics.ProcessStartInfo
        $info.FileName = $Command.FilePath; $info.Arguments = $Command.Arguments; $info.WorkingDirectory = $Root
        $info.UseShellExecute = $false; $info.CreateNoWindow = $true
        $info.RedirectStandardOutput = $true; $info.RedirectStandardError = $true; $info.RedirectStandardInput = $true
        foreach ($key in $environment.Keys) {
            if ($null -eq $environment[$key]) { [void]$info.EnvironmentVariables.Remove($key) } else { $info.EnvironmentVariables[$key] = [string]$environment[$key] }
        }
        $process = [Diagnostics.Process]::Start($info)
        $process.StandardInput.Close()
        $child = [pscustomobject]@{ Process = $process; Output = $process.StandardOutput.BaseStream; Errors = $process.StandardError.BaseStream }
    }
    return [pscustomobject]@{
        Process = $child.Process
        Output = (New-PcmGuiStreamCollector $child.Output ($base + '.stdout.txt'))
        Errors = (New-PcmGuiStreamCollector $child.Errors ($base + '.stderr.txt'))
    }
}

$ErrorActionPreference = 'Stop'
$marker = 'OFFICECLI_HTML_ISOLATION_FAILED'
try {
  $payload = [Environment]::GetEnvironmentVariable('OFFICECLI_HTML_GUARD_PAYLOAD')
  if ([string]::IsNullOrWhiteSpace($payload)) { throw 'missing payload' }
  $json = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($payload)) | ConvertFrom-Json
  $exe = [string]$json.exe
  if ([string]::IsNullOrWhiteSpace($exe)) { throw 'missing executable' }
  $argList = New-Object System.Collections.Generic.List[string]
  if ($null -ne $json.args) {
    foreach ($item in @($json.args)) { $argList.Add([string]$item) }
  }
  Add-Type -TypeDefinition @'
using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Text;

public static class OfficeCliHtmlGuard {
  const uint JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE = 0x2000;
  const int JobObjectExtendedLimitInformation = 9;
  const uint STARTF_USESTDHANDLES = 0x00000100;
  const uint CREATE_NO_WINDOW = 0x08000000;
  const uint INFINITE = 0xFFFFFFFF;
  static IntPtr jobHandle = IntPtr.Zero;

  [StructLayout(LayoutKind.Sequential)]
  struct JOBOBJECT_BASIC_LIMIT_INFORMATION {
    public long PerProcessUserTimeLimit;
    public long PerJobUserTimeLimit;
    public uint LimitFlags;
    public UIntPtr MinimumWorkingSetSize;
    public UIntPtr MaximumWorkingSetSize;
    public uint ActiveProcessLimit;
    public UIntPtr Affinity;
    public uint PriorityClass;
    public uint SchedulingClass;
  }

  [StructLayout(LayoutKind.Sequential)]
  struct IO_COUNTERS {
    public ulong ReadOperationCount;
    public ulong WriteOperationCount;
    public ulong OtherOperationCount;
    public ulong ReadTransferCount;
    public ulong WriteTransferCount;
    public ulong OtherTransferCount;
  }

  [StructLayout(LayoutKind.Sequential)]
  struct JOBOBJECT_EXTENDED_LIMIT_INFORMATION {
    public JOBOBJECT_BASIC_LIMIT_INFORMATION BasicLimitInformation;
    public IO_COUNTERS IoInfo;
    public UIntPtr ProcessMemoryLimit;
    public UIntPtr JobMemoryLimit;
    public UIntPtr PeakProcessMemoryUsed;
    public UIntPtr PeakJobMemoryUsed;
  }

  [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
  struct STARTUPINFO {
    public int cb;
    public string lpReserved;
    public string lpDesktop;
    public string lpTitle;
    public int dwX;
    public int dwY;
    public int dwXSize;
    public int dwYSize;
    public int dwXCountChars;
    public int dwYCountChars;
    public int dwFillAttribute;
    public uint dwFlags;
    public short wShowWindow;
    public short cbReserved2;
    public IntPtr lpReserved2;
    public IntPtr hStdInput;
    public IntPtr hStdOutput;
    public IntPtr hStdError;
  }

  [StructLayout(LayoutKind.Sequential)]
  struct PROCESS_INFORMATION {
    public IntPtr hProcess;
    public IntPtr hThread;
    public int dwProcessId;
    public int dwThreadId;
  }

  [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
  static extern IntPtr CreateJobObject(IntPtr lpJobAttributes, string lpName);

  [DllImport("kernel32.dll", SetLastError = true)]
  static extern bool SetInformationJobObject(
    IntPtr hJob,
    int infoClass,
    IntPtr lpJobObjectInfo,
    uint cbJobObjectInfoLength
  );

  [DllImport("kernel32.dll", SetLastError = true)]
  static extern bool AssignProcessToJobObject(IntPtr hJob, IntPtr hProcess);

  [DllImport("kernel32.dll")]
  static extern IntPtr GetCurrentProcess();

  [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
  static extern bool CreateProcessW(
    string lpApplicationName,
    StringBuilder lpCommandLine,
    IntPtr lpProcessAttributes,
    IntPtr lpThreadAttributes,
    bool bInheritHandles,
    uint dwCreationFlags,
    IntPtr lpEnvironment,
    string lpCurrentDirectory,
    ref STARTUPINFO lpStartupInfo,
    out PROCESS_INFORMATION lpProcessInformation
  );

  [DllImport("kernel32.dll", SetLastError = true)]
  static extern uint WaitForSingleObject(IntPtr hHandle, uint dwMilliseconds);

  [DllImport("kernel32.dll", SetLastError = true)]
  static extern bool GetExitCodeProcess(IntPtr hProcess, out uint lpExitCode);

  [DllImport("kernel32.dll", SetLastError = true)]
  static extern bool CloseHandle(IntPtr hObject);

  [DllImport("kernel32.dll")]
  static extern IntPtr GetStdHandle(int nStdHandle);

  static string Quote(string argument) {
    if (argument.Length == 0) return "\"\"";
    bool needsQuotes = false;
    foreach (char c in argument) {
      if (c == ' ' || c == '\t' || c == '\n' || c == '\r' || c == '\v' || c == '"') {
        needsQuotes = true;
        break;
      }
    }
    if (!needsQuotes) return argument;
    StringBuilder sb = new StringBuilder();
    sb.Append('"');
    int backslashes = 0;
    foreach (char c in argument) {
      if (c == '\\') {
        backslashes++;
        continue;
      }
      if (c == '"') {
        sb.Append('\\', backslashes * 2 + 1);
        sb.Append('"');
        backslashes = 0;
      } else {
        if (backslashes > 0) {
          sb.Append('\\', backslashes);
          backslashes = 0;
        }
        sb.Append(c);
      }
    }
    if (backslashes > 0) sb.Append('\\', backslashes * 2);
    sb.Append('"');
    return sb.ToString();
  }

  public static string Init() {
    if (jobHandle != IntPtr.Zero) return null;
    IntPtr h = CreateJobObject(IntPtr.Zero, null);
    if (h == IntPtr.Zero) {
      return "CreateJobObject failed: " + Marshal.GetLastWin32Error();
    }
    JOBOBJECT_EXTENDED_LIMIT_INFORMATION info = new JOBOBJECT_EXTENDED_LIMIT_INFORMATION();
    info.BasicLimitInformation.LimitFlags = JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE;
    int length = Marshal.SizeOf(typeof(JOBOBJECT_EXTENDED_LIMIT_INFORMATION));
    IntPtr ptr = Marshal.AllocHGlobal(length);
    try {
      Marshal.StructureToPtr(info, ptr, false);
      if (!SetInformationJobObject(h, JobObjectExtendedLimitInformation, ptr, (uint)length)) {
        int err = Marshal.GetLastWin32Error();
        CloseHandle(h);
        return "SetInformationJobObject failed: " + err;
      }
    } finally {
      Marshal.FreeHGlobal(ptr);
    }
    if (!AssignProcessToJobObject(h, GetCurrentProcess())) {
      int err = Marshal.GetLastWin32Error();
      CloseHandle(h);
      return "AssignProcessToJobObject failed: " + err;
    }
    jobHandle = h;
    return null;
  }

  public static int Run(string exe, string[] args) {
    StringBuilder commandLine = new StringBuilder();
    commandLine.Append(Quote(exe));
    foreach (string arg in args) {
      commandLine.Append(' ');
      commandLine.Append(Quote(arg));
    }
    STARTUPINFO si = new STARTUPINFO();
    si.cb = Marshal.SizeOf(typeof(STARTUPINFO));
    si.dwFlags = STARTF_USESTDHANDLES;
    si.hStdInput = GetStdHandle(-10);
    si.hStdOutput = GetStdHandle(-11);
    si.hStdError = GetStdHandle(-12);
    PROCESS_INFORMATION pi;
    bool hasPath =
      exe.IndexOf('\\') >= 0 ||
      exe.IndexOf('/') >= 0 ||
      (exe.Length >= 2 && exe[1] == ':');
    string applicationName = hasPath ? exe : null;
    bool ok = CreateProcessW(
      applicationName,
      commandLine,
      IntPtr.Zero,
      IntPtr.Zero,
      true,
      CREATE_NO_WINDOW,
      IntPtr.Zero,
      null,
      ref si,
      out pi
    );
    if (!ok) throw new Win32Exception(Marshal.GetLastWin32Error());
    try {
      WaitForSingleObject(pi.hProcess, INFINITE);
      uint code;
      if (!GetExitCodeProcess(pi.hProcess, out code)) {
        throw new Win32Exception(Marshal.GetLastWin32Error());
      }
      return unchecked((int)code);
    } finally {
      CloseHandle(pi.hThread);
      CloseHandle(pi.hProcess);
    }
  }
}
'@
  $initError = [OfficeCliHtmlGuard]::Init()
  if ($null -ne $initError) { throw $initError }
  $code = [OfficeCliHtmlGuard]::Run($exe, $argList.ToArray())
  exit $code
} catch {
  try { [Console]::Error.WriteLine($marker + ': ' + $_.Exception.Message) } catch {}
  exit 125
}

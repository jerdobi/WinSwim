Attribute VB_Name = "SysWowCheck"
Option Explicit

Private Declare Function GetProcAddress Lib "kernel32" _
    (ByVal hModule As Long, _
    ByVal lpProcName As String) As Long
    
Private Declare Function GetModuleHandle Lib "kernel32" _
    Alias "GetModuleHandleA" _
    (ByVal lpModuleName As String) As Long
    
Private Declare Function GetCurrentProcess Lib "kernel32" _
    () As Long

Private Declare Function IsWow64Process Lib "kernel32" _
    (ByVal hProc As Long, _
    bWow64Process As Boolean) As Long
    
Private Type SYSTEM_INFO
    wProcessorArchitecture        As Integer
    wReserved                     As Integer
    dwPageSize                    As Long
    lpMinimumApplicationAddress   As Long
    lpMaximumApplicationAddress   As Long
    dwActiveProcessorMask         As Long
    dwNumberOfProcessors          As Long
    dwProcessorType               As Long
    dwAllocationGranularity       As Long
    wProcessorLevel               As Integer
    wProcessorRevision            As Integer
End Type

Private Declare Sub GetNativeSystemInfo Lib "kernel32" (lpSystemInfo As SYSTEM_INFO)

'Constants for GetSystemInfo and GetNativeSystemInfo API functions (SYSTEM_INFO structure)
Private Const PROCESSOR_ARCHITECTURE_AMD64 As Long = 9      'x64 (AMD or Intel)
Private Const PROCESSOR_ARCHITECTURE_IA64  As Long = 6      'Intel Itanium Processor Family (IPF)
Private Const PROCESSOR_ARCHITECTURE_INTEL As Long = 0      'x86
Private Const PROCESSOR_ARCHITECTURE_UNKNOWN As Long = &HFFFF&  'Unknown architecture

Private Const PROCESSOR_INTEL_386  As Long = 386
Private Const PROCESSOR_INTEL_486  As Long = 486
Private Const PROCESSOR_INTEL_PENTIUM  As Long = 586
Private Const PROCESSOR_INTEL_IA64  As Long = 2200
Private Const PROCESSOR_AMD_X8664  As Long = 8664

Public Function IsOS64Bit() As Boolean

Dim si      As SYSTEM_INFO
Dim WIN As RGB_WINVER

Call GetWinVersion(WIN)
 
If WIN.VersionName = "Windows XP" Or WIN.VersionName = "Windows 7" Then
    Call GetNativeSystemInfo(si)
    If (si.wProcessorArchitecture = PROCESSOR_ARCHITECTURE_AMD64) Or (si.wProcessorArchitecture = PROCESSOR_ARCHITECTURE_IA64) Then
        IsOS64Bit = True
    Else
        IsOS64Bit = False
    End If
Else
    IsOS64Bit = False
End If

End Function


Public Function Is64bit() As Boolean
    Dim handle As Long, bolFunc As Boolean

    ' Assume initially that this is not a Wow64 process
    bolFunc = False

    ' Now check to see if IsWow64Process function exists
    handle = GetProcAddress(GetModuleHandle("kernel32"), _
                   "IsWow64Process")

    If handle > 0 Then ' IsWow64Process function exists
        ' Now use the function to determine if
        ' we are running under Wow64
        IsWow64Process GetCurrentProcess(), bolFunc
    End If

    Is64bit = bolFunc

End Function


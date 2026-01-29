Attribute VB_Name = "modComMemory"
Option Explicit

Public Type MEMORYSTATUS
    dwLength As Long
    dwMemoryLoad As Long
    dwTotalPhys As Long
    dwAvailPhys As Long
    dwTotalPageFile As Long
    dwAvailPageFile As Long
    dwTotalVirtual As Long
    dwAvailVirtual As Long
End Type

Public MemStat As MEMORYSTATUS


Public initMemory As Long
Public nowMemory As Long

Private Declare Sub GlobalMemoryStatus Lib "kernel32" (lpBuffer As MEMORYSTATUS)
Public Sub GetMemory()
On Error Resume Next
    'retrieve the memory status
    GlobalMemoryStatus MemStat
    
End Sub


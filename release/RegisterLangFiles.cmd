@echo on
Echo Erase Error Log
del /q winswim.log

Echo Register Language Support
regsvr32 /s winswim1033.dll
regsvr32 /s winswim3082.dll
regsvr32 /s winswim1046.dll
regsvr32 /s winswimcts.dll
%WINDIR%\Microsoft.NET\Framework\v2.0.50727\Regasm.exe /codebase WinswimMedleyClass.dll /tlb:WinswimMedleyClass.tlb
%WINDIR%\Microsoft.NET\Framework\v2.0.50727\Regasm.exe /codebase WinswimSeedClass.dll /tlb:WinswimSeedClass.tlb

@echo on
copy /Y crdesignerctrl.dll %SystemRoot%\System32
copy /Y tabctl32.ocx %SystemRoot%\System32
pushd %SystemRoot%\System32
regsvr32 /s crdesignerctrl.dll
regsvr32 /s tabctl32.ocx
popd
regsvr32 /s Wswimreport.dll

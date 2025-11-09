echo off 
for %%f in (*.ocx *.dll) do regsvr32 /s %%f
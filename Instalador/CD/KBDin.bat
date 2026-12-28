@echo off

copy dinvb\msvbvm60.dll %windir%\System

copy dinvb\msvbvm60.dll %windir%\System32

cls

start MDAC\sqlredis.exe

start Instalacao.exe
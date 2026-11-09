@echo off
cd /d "%~dp0"
del /s /q "animations\*cache.fcz"
del /s /q "categories\*cache.fcz"
del /s /q "objects\*cache.fcz"
del /s /q "sprites\*cache.fcz"
del /s /q "transitions\*cache.fcz"
del /s /q "sounds\*cache.fcz"
del /s /q "reverbCache\*cache.fcz"
pause

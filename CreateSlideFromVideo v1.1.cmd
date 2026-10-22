@echo off

set /a "secondsperframe=3"

if "%~1"=="" (
    echo Please drag a video file onto this script.
    pause
    exit /b 1
)

echo Input:  %1
echo Output: %~dpn1_slide%~x1

:: Use fps filter to extract one frame every N seconds (handles fractional frame rates correctly)
ffmpeg.exe -i %1 -vf "fps=1/%secondsperframe%" -y "%~dpn1_slide%~x1"

echo.
echo Done! Slides created: one frame every %secondsperframe% seconds.

pause

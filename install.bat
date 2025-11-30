@echo off
echo ================================================
echo Установка зависимостей для системы учёта материалов
echo ================================================
echo.

python --version
if errorlevel 1 (
    echo ОШИБКА: Python не установлен!
    echo Установите Python с https://www.python.org/downloads/
    pause
    exit /b 1
)

echo Установка библиотеки openpyxl...
python -m pip install --upgrade pip
python -m pip install openpyxl==3.1.2

if errorlevel 1 (
    echo.
    echo ОШИБКА: Не удалось установить зависимости!
    pause
    exit /b 1
)

echo.
echo ================================================
echo Установка завершена успешно!
echo ================================================
echo.
echo Для запуска приложения используйте: python main.py
echo Или запустите файл run.bat
echo.
pause

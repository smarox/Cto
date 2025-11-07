@echo off
REM Скрипт для запуска генератора курсовой работы на Windows

REM Проверяем наличие виртуального окружения
if not exist "venv" (
    echo Создание виртуального окружения...
    python -m venv venv
)

REM Активируем виртуальное окружение
call venv\Scripts\activate.bat

REM Проверяем установлены ли зависимости
python -c "import docx" 2>nul || (
    echo Установка зависимостей...
    pip install -r requirements.txt
)

REM Запускаем скрипт
echo Запуск генератора курсовой работы...
python generate_coursework.py

REM Деактивируем виртуальное окружение
call venv\Scripts\deactivate.bat

echo Завершено!
pause

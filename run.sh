#!/bin/bash
# Скрипт для запуска генератора курсовой работы

# Проверяем наличие виртуального окружения
if [ ! -d "venv" ]; then
    echo "Создание виртуального окружения..."
    python3 -m venv venv
fi

# Активируем виртуальное окружение и устанавливаем зависимости
source venv/bin/activate

# Проверяем установлены ли зависимости
python -c "import docx" 2>/dev/null || {
    echo "Установка зависимостей..."
    pip install -r requirements.txt
}

# Запускаем скрипт
echo "Запуск генератора курсовой работы..."
python generate_coursework.py

# Деактивируем виртуальное окружение
deactivate

echo "Завершено!"

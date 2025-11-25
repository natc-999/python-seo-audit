# python-seo-audit

Скрипт, который автоматически собирает технический SEO-аудит:
- парсит вывод Screaming Frog
- использует шаблоны ошибок из `audit_templates.yaml`
- формирует готовый документ Word с рекомендациями

⚡ Экономит 4–10 часов ручной работы на каждом аудите.

## Как использовать
1. Установить зависимости: pip install pandas openpyxl python-docx pyyaml pillow
2. Собрать отчёты Screaming Frog и экспортировать в Excel
3. Заполнить Excel-файл вкладками ошибок
4. Запустить скрипт:
python build_audit_doc.py --xlsx "Результаты проверок.xlsx" --out "Технический аудит.docx" --templates "audit_templates.yaml" --site САЙТ
5. На выходе получится Word-отчёт с оформлением и рекомендациями

## Обратная связь
Если хочешь получать обновления первым и забрать бесплатную коллекцию автоматизаций для SEO → подпишись:
👉 [https://kovtunseo.com/]
Ссылка на видео инструкцию: [https://www.youtube.com/watch?v=4VHx3lmBvfY]



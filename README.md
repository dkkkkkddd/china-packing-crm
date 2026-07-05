# China Packing CRM WEB v15

Версия для запуска как сайт.

## Бесплатная загрузка на Render

1. Создай аккаунт на GitHub.
2. Создай новый репозиторий, например `china-packing-crm`.
3. Загрузи туда все файлы из этой папки.
4. Открой Render: https://render.com
5. New → Web Service.
6. Подключи GitHub репозиторий.
7. Render сам увидит `render.yaml` и `Dockerfile`.
8. Нажми Deploy.

После запуска будет сайт вида:

```text
https://china-packing-crm.onrender.com
```

## Вход

```text
admin / admin
```

## Важно про бесплатный тариф

На бесплатном Render база SQLite может сбрасываться при пересборке/перезапуске сервера. Для теста это нормально.

Для реальной работы фабрики лучше:

- Render/Railway + PostgreSQL/Supabase;
- или Oracle Cloud Free VPS.

## Локальный запуск

```bash
pip install -r requirements.txt
uvicorn main:app --reload
```

Открыть:

```text
http://127.0.0.1:8000
```

## Что внутри

- генерация мешков;
- сборка товаров;
- отчеты;
- упаковочные листы Excel;
- отправки;
- поиск;
- склады;
- пользователи;
- бэкапы;
- RU / 中文;
- сканер в любой раскладке.

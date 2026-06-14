# UX Feedback Analyzer

Веб-приложение для автоматической классификации отзывов из Шоппера.

## Деплой на Streamlit Cloud (бесплатно)

1. Форкни/загрузи этот репозиторий на GitHub
2. Перейди на https://share.streamlit.io
3. Нажми **New app** → выбери репозиторий → `app.py`
4. В разделе **Advanced settings → Secrets** добавь:
   ```
   ANTHROPIC_API_KEY = "sk-ant-..."
   ```
5. Deploy — сайт будет доступен по ссылке вида `your-app.streamlit.app`

## Запуск локально

```bash
pip install -r requirements.txt
cp .streamlit/secrets.toml.example .streamlit/secrets.toml
# Отредактируй secrets.toml — вставь API ключ
streamlit run app.py
```

## Пайплайн

```
xlsx (выгрузка) → удаление uuid/ID → LLM-классификация → отчёт + CSV
```

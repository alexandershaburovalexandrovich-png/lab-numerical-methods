# Статический сайт SourceCraft Sites — шаблон страницы (выносится из SKILL.md)

`site/index.html` (UTF-8, `<html lang="ru">`): заголовок из `greeting`, подзаголовок `org/repo`. Минимальная структура:

```html
<!DOCTYPE html>
<html lang="ru">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Привет!</title>
  <style>
    body { font-family: system-ui, sans-serif; margin: 0; min-height: 100vh; display: grid; place-items: center; background: #f5f3ef; color: #1f1f1f; }
    main { text-align: center; padding: 2rem; }
    h1 { font-size: 2.5rem; margin: 0 0 .5rem; }
    p { font-size: 1.1rem; color: #555; }
  </style>
</head>
<body>
  <main>
    <h1>Привет!</h1>
    <p>Это статический сайт из репозитория org/repo</p>
  </main>
</body>
</html>
```

`.sourcecraft/sites.yaml`:
```yaml
site:
  root: site
  ref: main
```

Если агент работает в директории, где уже лежат файлы сайта — использовать эти файлы для наполнения `sites/<repo>` вместо приветственного `index.html`.

## Troubleshooting
- `src: command not found` — CLI не установлена; прервись и сообщи, как установить `src`.
- Ошибка авторизации — попроси выполнить `src auth setup`, затем повтори шаг.
- `git push` требует логин/пароль — попроси выполнить `src auth setup-git` и повтори пуш.
- Репозиторий уже существует — предложи другое имя и начни шаг 2 заново.
- Сайт отдаёт 404 — подожди несколько минут; проверь, что репозиторий/организация публичные, `.sourcecraft/sites.yaml` в ветке `main` и директория `site` с `index.html` существует.
- Организация приватная — Sites не публикует сайты из приватных организаций; сообщить пользователю.

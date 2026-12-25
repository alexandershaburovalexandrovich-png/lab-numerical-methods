---
name: sourcecraft-sites
description: "Создаёт и публикует простой статический сайт на SourceCraft Sites: создаёт публичный репозиторий через CLI src, наполняет его файлами site/index.html и .sourcecraft/sites.yaml, пушит и сообщает адрес сайта. Используй, когда нужно разместить статический сайт, страницу-приветствие или лендинг на SourceCraft Sites."
---

# SourceCraft Sites: опубликовать статический сайт

Скилл размещает простой статический сайт на бесплатном хостинге SourceCraft Sites из нового публичного репозитория. Работает только через локальный CLI `src` и `git`. Клонируется в `sites/<repo>` текущей директории (или `clone_dir`); вне этой директории ничего не создаётся.

## Вход / выход (цепочка стадий)
- **Вход:** `org` (обязателен), `repo` (по умолчанию `my-site`), `greeting` (`Привет!`), `description`, `clone_dir` (по умолчанию `sites/<repo>`); при наличии `site/index.html` в рабочей директории — использовать его вместо приветственной страницы.
- **Выход:** опубликованный адрес `https://<org-slug>.sourcecraft.site/<repo-slug>` + путь к клону.Отдельный от цепочки проверки: не потребляет выход `check-lab-work` (это деплой-стадия проекта — сайт приёма/блиц-демо, а не следующий аналитический шаг).

## Предусловия
- CLI `src` установлена. Проверка: `src auth status` → в ответе `Successfully authenticated`.
- Организация и репозиторий публичные (SourceCraft Sites публикует только из публичных репозиториев публичных организаций).
- Если `src` не установлена/не авторизована — остановиться и сказать пользователю выполнить `src auth setup` (или `src auth login`), дождаться подтверждения.

## Параметры
`org` (обязательный, слаг), `repo` (по умолчанию `my-site`, только ASCII: буквы/цифры/дефисы/подчёркивания; если занят — предложить другое), `greeting`, `description`, `clone_dir`.

## Шаги
1. Проверить предпосылки: `src auth status`; при ошибке — прерваться.
2. Создать публичный репозиторий: `src repo create <org> --slug <repo> --visibility public --default-branch main --description "<description>"`. Если занят — предложить другое имя, повторить.
3. Клонировать в `sites/<repo>` (создать `sites` при отсутствии); если задан `clone_dir` — использовать его. Пустой репозиторий — предупреждение допустимо.
4. Наполнить: `site/index.html` + `.sourcecraft/sites.yaml` (шаблон → `references/site-template.md`); если в рабочей директории уже есть `site/index.html` — использовать его.
5. Запушить в `main`: `git add -A; git commit -m "Add static site"; git push -u origin main`. Credential helper `src`; если git просит логин — `src auth setup-git`, повторить.
6. Сообщить: адрес `https://<org-slug>.sourcecraft.site/<repo-slug>` (станет доступен через несколько минут; обновляется авто-пушем в `main`; браузер не открывать, только адрес) + путь клона для правок/удаления.

## Troubleshooting
`src: command not found`, авторизация (`src auth setup`), `git push` логин (`src auth setup-git`), репозиторий занят, 404 (публичность/`main`/`site/index.html`), приватная организация — детали и тексты сообщений → `references/site-template.md`.

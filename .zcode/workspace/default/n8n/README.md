# n8n на Docker Compose

Локальный n8n для рабочей машины (Docker Desktop, бэкенд WSL2): редактор на <http://localhost:5678>.

| Сервис | Образ | Зачем |
| --- | --- | --- |
| `n8n` | `docker.io/n8nio/n8n:3.6.8` | Редактор, API, вебхуки. Единственный опубликованный порт — `127.0.0.1:5678` |
| `postgres` | `postgres:18` | База n8n: воркфлоу, креденшиалы, история запусков. Портов наружу нет |
| `runners` | `ghcr.io/n8n-io/runners:3.6.8` | Sidecar, который выполняет узлы Code (JavaScript и Python) вне процесса n8n |

Версии n8n зафиксированы в `compose.yml` (`${N8N_VERSION:-3.6.8}` в двух местах), секреты лежат в `.env`
и не попадают в git. Часовой пояс всех контейнеров и Schedule Trigger — `Europe/Minsk`.

## Первый запуск на новой машине

```bash
bash scripts/init-env.sh          # создаёт .env со сгенерированными секретами; существующий .env не трогает
docker compose up -d --wait       # поднимает стек и ждёт, пока все три сервиса станут healthy
```

Затем открыть <http://localhost:5678> и создать аккаунт владельца.

## Управление

```bash
docker compose ps                 # статус
docker compose logs -f n8n        # журнал
docker compose stop               # остановить; данные остаются в томах
docker compose up -d --wait       # запустить снова
docker compose restart n8n        # перезапустить один сервис
```

`restart: unless-stopped`: после перезагрузки Windows контейнеры поднимутся сами, как только запустится Docker Desktop.
У самого Docker Desktop автозапуск сейчас выключен — включи его в Settings → General → *Start Docker Desktop when you sign in to your computer*, если n8n нужен сразу после входа в систему.

## Обновление

1. Сделай бэкап: `bash scripts/backup.sh`.
2. Подними версию в `compose.yml` (обе строки `${N8N_VERSION:-…}`) или задай `N8N_VERSION` в `.env`.
3. `docker compose pull && docker compose up -d --wait` — n8n сама накатит миграции базы.

Миграции необратимы: откат на старую версию n8n — только через восстановление бэкапа, сделанного до обновления.
Мажорная версия Postgres простой сменой тега не обновляется — нужен `pg_dump` / `pg_restore`, как в `scripts/restore.sh`.

## Бэкап и восстановление

```bash
bash scripts/backup.sh                          # -> backups/n8n-<дата-время>.{dump,n8n-data.tgz,env}
bash scripts/restore.sh backups/n8n-20261220-223043
```

В комплекте три файла, и все три нужны вместе:

- `.dump` — база Postgres (`pg_dump`, custom format). Креденшиалы в ней **зашифрованы**.
- `.env` — здесь ключ `N8N_ENCRYPTION_KEY`, которым они зашифрованы. Без него база бесполезна.
- `.n8n-data.tgz` — каталог `/home/node/.n8n`: тот же ключ в `config`, журналы, бинарные данные запусков.

Каталог `backups/` исключён из git. Восстановление полностью заменяет базу и каталог n8n.

## Где лежат данные

| Что | Где |
| --- | --- |
| База | том Docker `n8n_postgres-data` |
| `/home/node/.n8n` | том Docker `n8n_n8n-data` |
| Секреты | `.env` в этом каталоге |

Тома живут внутри виртуального диска Docker Desktop. *Reset to factory defaults*, переустановка или удаление данных Docker Desktop уничтожают их — поэтому бэкапы держи вне Docker.

## Старый экземпляр (сентябрь 2026)

Экземпляр n8n 2.40.7 из `docker run` перенесён 20.12.2026 скриптом `scripts/import-legacy.sh`: воркфлоу `wf1-assistant`
(11 узлов; импортирован **деактивированным** — включи в редакторе, когда нужен) и креденшиалы `GLM bigmodel`, `Chat API Key`.
Новый экземпляр использует тот же ключ шифрования, поэтому перенесённые креденшиалы расшифровываются.

Старый контейнер `n8n` и том `n8n_data` не тронуты и лежат остановленными. Когда они станут не нужны:

```bash
docker rm n8n
docker volume rm n8n_data                 # необратимо; в томе лежит и файл .m6-key
docker rmi docker.n8n.io/n8nio/n8n:latest # образ 2.40.7
```

## Тесты

```bash
python -m unittest discover -s scripts/tests -v
```

- `test_compose.py` — статика: модель compose после подстановки `.env`, секреты, что git игнорирует `.env` и что секреты не попали в файлы проекта.
- `test_stack.py` — живой стек: все сервисы healthy, `/healthz`, версия, таблицы в Postgres, часовые пояса, sidecar зарегистрирован.
- `test_workflows.py` — сквозной: публикует воркфлоу «вебхук → Code (JS) → Code (Python) → Respond to Webhook», дёргает вебхук, сверяет ответ и удаляет воркфлоу.

Два теста пропускаются, пока не выполнены условия:

- «аккаунт владельца создан» — создай аккаунт в браузере.
- Сквозной тест требует API-ключ: Settings → n8n API → Create API key со scopes `workflow:create`, `workflow:read`, `workflow:delete`, `workflow:activate`, `workflow:deactivate`, затем

  ```bash
  N8N_API_KEY=<ключ> python -m unittest discover -s scripts/tests -v
  ```

## Ограничения и что сюда не входит

- **Только эта машина.** Порт привязан к `127.0.0.1`. Для вебхуков извне нужен туннель (cloudflared, ngrok); для доступа из LAN задай `N8N_BIND_ADDRESS=0.0.0.0` в `.env`.
- **n8n Assistant не установлен.** Ему нужен sandbox-стек из привилегированного контейнера с Docker-in-Docker — по докам n8n это только для dev/test. Как добавить: [Install using Docker Compose](https://docs.n8n.io/deploy/host-n8n/install-options/install-using-docker-compose).
- **Code (Python) по умолчанию** не импортирует модули stdlib (`Allowed stdlib modules: none`) и работает в UTC: конфиг лаунчера `/etc/n8n-task-runners.json` внутри образа `runners` не передаёт Python-процессу ни `TZ`, ни разрешение на импорт. Оба ограничения снимаются своим конфигом лаунчера — см. [Set up task runners](https://docs.n8n.io/deploy/host-n8n/configure-n8n/set-up-task-runners), раздел *Adding extra dependencies*. Узел Code (JavaScript) получает часовой пояс инстанса от n8n — это проверяет сквозной тест.
- **Вход в браузере** — через `http://localhost:5678`. n8n ставит куку с флагом `Secure`; если сессия не держится при заходе по другому адресу, задай `N8N_SECURE_COOKIE=false` в окружении сервиса `n8n`.

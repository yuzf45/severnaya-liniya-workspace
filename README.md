# Рабочий кабинет «Северная линия»

Кабинет координатора на Streamlit для задач, встреч, материалов, отчётов и резервных копий. Первый сеанс открывается пустым. Для начала работы загрузите рабочий план XLSX в разделе «Задачи» и подтвердите замену после проверки.

## Локальный запуск

Откройте PowerShell в корне этой папки. Приложение проверено на Python 3.12.9. Если команда `python --version` показывает другую версию, укажите в первой команде путь к своему Python 3.12.

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m streamlit run app.py --server.address=127.0.0.1
```

## GitHub

В форме создания репозитория укажите свой аккаунт в поле **Owner**.

| Поле | Значение |
|---|---|
| Repository name | `severnaya-liniya-workspace` |
| Description | Кабинет координатора «Северной линии» на Streamlit для задач, встреч, материалов, отчётов и резервных копий. |
| Visibility | **Private** для рабочего кабинета |
| Add README | **Off** |
| Add .gitignore | **None** |
| Add license | **None** |
| Ветка для публикации | `main` |

1. Создайте репозиторий и откройте ссылку загрузки существующих файлов на странице пустого репозитория.
2. Перетащите содержимое этой папки в форму загрузки. В корне должны быть `app.py`, `models.py`, `data_io.py`, `xlsx_input.py`, `styles.css`, `requirements.txt`, `README.md` и `.gitignore`. Перетащите также папку `.streamlit` целиком.
3. Сохраните изменения и проверьте пути `app.py` и `.streamlit/config.toml` в репозитории. Если загрузчик пропустил `.streamlit`, создайте файл через **Add file → Create new file** с полным именем `.streamlit/config.toml` и вставьте содержимое из этой папки. Если первая ветка получила другое имя, укажите её в Community Cloud вместо `main`.

[Создание репозитория](https://docs.github.com/en/repositories/creating-and-managing-repositories/creating-a-new-repository) · [Загрузка файлов](https://docs.github.com/en/repositories/working-with-files/managing-files/adding-a-file-to-a-repository)

## Streamlit Community Cloud

1. Войдите в Community Cloud и подключите свой аккаунт GitHub. Для **Private** включите доступ к приватным репозиториям в настройках подключения.
2. Нажмите **Create app → Yup, I have an app**. Укажите репозиторий `ВАШ_ЛОГИН/severnaya-liniya-workspace`, ветку `main` и путь **Main file path** `app.py`.
3. Откройте **Advanced settings**, выберите **Python 3.12** и оставьте **Secrets** пустым. Нажмите **Save**, затем **Deploy**.
4. Когда приложение откроется, проверьте, что на «Обзоре» три нулевых показателя.

[Настройка доступа к GitHub](https://docs.streamlit.io/deploy/streamlit-community-cloud/get-started/connect-your-github-account) · [Развёртывание Community Cloud](https://docs.streamlit.io/deploy/streamlit-community-cloud/deploy-your-app/deploy)

Перед выходом скачайте резервную копию. При следующем посещении загрузите её. Автосохранения между посещениями нет.

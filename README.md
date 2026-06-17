# SCCMCollectionsForCDApplication

PowerShell-модуль для автоматического создания иерархии коллекций устройств в **Microsoft SCCM / Configuration Manager** при развёртывании приложений. Модуль формирует стандартизированную структуру папок и коллекций, необходимую для поэтапной установки ПО (тест → продакшн, обычные пользователи → VIP, с разбивкой по доменам).

- **Версия:** 1.0
- **Автор:** Roman Prokhorov
- **Год:** 2020
- **GUID:** `9db42a03-b788-44b4-adc1-9ce9f6d8858c`

## Состав

| Файл | Назначение |
|------|------------|
| `SCCMCollectionsForCDApplication.psd1` | Манифест модуля. Экспортирует одну публичную функцию `Add-SCCMCollectionsForCDApplication`. |
| `SCCMCollectionsForCDApplication.psm1` | Код модуля: публичная функция и вспомогательные функции создания коллекций. |

## Требования

- Windows PowerShell с установленной консолью **Configuration Manager** (модуль `ConfigurationManager.psd1`, путь берётся из переменной окружения `$ENV:SMS_ADMIN_UI_PATH`).
- Права на создание коллекций и папок в SCCM.
- Запуск выполняется на машине с установленной админ-консолью SCCM.

## Что делает

При каждом запуске модуль сначала создаёт **базовую структуру** (если её ещё нет):

- Папки: `DeviceCollection\Inventory`, `…\Inventory\Applications`, `DeviceCollection\_Exclude`, `DeviceCollection\Deploy Apps`.
- Базовые коллекции: `ALL WKS`, `Exclude | DA | _Install Apps`, `DEP+VIP | ALL`, а также по каждому домену — `All WKS | <домен>` и `DEP+VIP | <домен> | ALL`.

Затем для конкретного приложения создаются коллекции:

- **Инвентаризация** (`INV | …`) — машины, на которых установлено ПО (через WQL-запрос к установленному ПО).
- **Исключения** (`Exclude | DA | …`) — машины, на которые ПО ставить не нужно.
- **Миграция** (`DA | … | Migration | Required`) — коллекция для тестовой версии ПО.
- **Продакшн** (`DA | … | Prod | Required`) — коллекция для боевой версии, со связанными правилами include/exclude.
- **VIP-варианты** перечисленных выше коллекций.

Коллекции создаются как глобально, так и по каждому домену; правила членства (include/exclude) настраиваются автоматически.

Соглашение об именовании коллекций — через разделитель `|`, например:
`DA | VIP | All WKS | <домен> | <приложение> | Prod | Required`.

> Почти каждый вызов командлета сопровождается выводом `Write-Host` с эквивалентной командой — это сделано для наглядности и контроля выполняемых действий администратором.

## Параметры функции `Add-SCCMCollectionsForCDApplication`

| Параметр | Обязательный | Значения | Описание |
|----------|:---:|----------|----------|
| `-f_AppName` | да | строка | Имя приложения. |
| `-f_sites` | да | массив | Список доменов/площадок. |
| `-sites_VIP` | нет | массив | Список доменов для VIP-коллекций. |
| `-AppType` | да | `Standard`, `Not standard` | Тип приложения. Влияет на ограничивающую коллекцию (для `Not standard` используется коллекция инвентаризации). |
| `-VIPInstallType` | нет | `Available`, `Required` | Тип установки для VIP. По умолчанию `Available`. |
| `-Action` | да | `Add new application`, `Add new domain to existing collections` | Режим работы. |
| `-psite` | да | строка | Код сайта SCCM (например, `PRV`). |
| `-Schedule` | нет | объект расписания | Расписание обновления коллекций. По умолчанию — еженедельно, по субботам в 21:00. |

## Установка

Скопируйте папку модуля в один из каталогов `$env:PSModulePath`, либо импортируйте по прямому пути:

```powershell
Import-Module "C:\Path\To\SCCMCollectionsForCDApplication\SCCMCollectionsForCDApplication.psd1"
```

## Примеры использования

### Пример 1. Добавление нового приложения

Создание всей иерархии коллекций для приложения `7-Zip` в двух доменах:

```powershell
Add-SCCMCollectionsForCDApplication `
    -f_AppName "7-Zip" `
    -f_sites "Domain1", "Domain2" `
    -AppType "Standard" `
    -Action "Add new application" `
    -psite "PRV"
```

### Пример 2. Приложение с VIP-доменами и обязательной установкой

```powershell
Add-SCCMCollectionsForCDApplication `
    -f_AppName "Google Chrome" `
    -f_sites "Domain1", "Domain2", "Domain3" `
    -sites_VIP "Domain1" `
    -AppType "Not standard" `
    -VIPInstallType "Required" `
    -Action "Add new application" `
    -psite "PRV"
```

### Пример 3. Добавление нового домена к существующим коллекциям

```powershell
Add-SCCMCollectionsForCDApplication `
    -f_AppName "7-Zip" `
    -f_sites "Domain3" `
    -AppType "Standard" `
    -Action "Add new domain to existing collections" `
    -psite "PRV"
```

### Пример 4. С собственным расписанием обновления

```powershell
$schedule = New-CMSchedule -Start "01/01/2020 9:00 PM" -DayOfWeek Sunday -RecurCount 1

Add-SCCMCollectionsForCDApplication `
    -f_AppName "Notepad++" `
    -f_sites "Domain1" `
    -AppType "Standard" `
    -Action "Add new application" `
    -psite "PRV" `
    -Schedule $schedule
```

## Лицензия

(c) 2020 Roman Prokhorov. All rights reserved.

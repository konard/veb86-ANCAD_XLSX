# Ручная установка ANCAD_XLSX

Поддерживаются AutoCAD 2020–2024 для 64-разрядной Windows с установленной
.NET Framework 4.8 или 4.8.1. Для копирования пакета в свой профиль права администратора не нужны.
Для AutoCAD 2020 проверьте наличие .NET Framework 4.8 или 4.8.1 заранее.
Для самой версии AutoCAD 2020 Autodesk указывает .NET Framework 4.7 в [таблице совместимости](https://help.autodesk.com/cloudhelp/2024/ENU/AutoCAD-Customization/files/GUID-A6C680F2-DE2E-418A-A182-E4884073338A.htm).

1. Закройте AutoCAD. Скачайте `ANCAD_XLSX-manual-install-v<версия>.zip` из [GitHub Releases](https://github.com/veb86/ANCAD_XLSX/releases).
2. Если в свойствах ZIP есть флажок «Разблокировать», установите его перед распаковкой.
3. Нажмите `Win+R`, введите `%APPDATA%\Autodesk` и откройте папку `ApplicationPlugins`. Если её ещё нет, создайте её. Скопируйте туда целиком папку `ANCAD_XLSX.bundle` из архива.
4. Проверьте, что файл описания находится по пути `%APPDATA%\Autodesk\ApplicationPlugins\ANCAD_XLSX.bundle\PackageContents.xml`. DLL находятся в подпапке `Contents` этого же пакета.
5. Запустите AutoCAD и откройте чертёж. Пакет загружается при запуске. Введите `ANCADXLSXCHECK`. Сообщение `ANCAD_XLSX: OK` подтверждает загрузку плагина и успешную проверку XLSX.

Если политика безопасности AutoCAD требует доверенный путь, добавьте папку
`%APPDATA%\Autodesk\ApplicationPlugins\ANCAD_XLSX.bundle\Contents`
(с раскрытым `%APPDATA%`) в доверенные папки через `OPTIONS` → «Файлы» → «Доверенные расположения»
и перезапустите AutoCAD. Проверьте также, что настройка `APPAUTOLOAD` разрешает загрузку пакетов
при запуске. Подробности приведены в [справке Autodesk по установке плагинов](https://help.autodesk.com/view/ACD/2024/ENU/?guid=GUID-5E50A846-C80B-4FFD-8DD3-C20B22098008).

Для обновления закройте AutoCAD и замените папку `ANCAD_XLSX.bundle` целиком.
Для удаления закройте AutoCAD и удалите эту папку из `%APPDATA%\Autodesk\ApplicationPlugins`.

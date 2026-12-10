# Third-party notices

The folder `lib\sqlite` contains two unmodified binaries, checked by SHA-256:

- **System.Data.SQLite 2.0.5** (`netstandard2.0`), taken from the nuget.org package `System.Data.SQLite` 2.0.5
  (https://www.nuget.org/packages/System.Data.SQLite/2.0.5; package SHA-256 `9D4AA5149A80D215FC2D1BEDFA7936E5AAFF96ECB9D55270D9C4D6109B0D7C90`).
- **SQLite 3.55.0**, the official Windows x64 library `sqlite3.dll` of `sqlite-dll-win-x64-3550000.zip` from https://www.sqlite.org/download.html
  (archive SHA3-256 `5f7a30b2c16df8173222e9f2d32713ee894c0b8bc71e378d5880043ed3820a14`, as published on that page), renamed `e_sqlite3.dll`,
  the name that System.Data.SQLite 2.x loads.

| File | Used by | SHA-256 |
|---|---|---|
| `netstandard2.0\System.Data.SQLite.dll` | PowerShell 7 (Collect, Check, Convert, Recover) | `9FFB8DB934C51DA4CD62645207A713D1C7BDC59DFCA39EE2583D80C48DF8BF27` |
| `netstandard2.0\x64\e_sqlite3.dll` | PowerShell 7 (Collect, Check, Convert, Recover) | `1F6993A4EB45403B6BF7145A1F08193634AEA21B69B84EE8CE5CE2861E7AC94D` |

**License**: System.Data.SQLite and SQLite are in the **public domain** — https://system.data.sqlite.org and
https://www.sqlite.org/copyright.html.

The project also uses the PowerShell modules `Microsoft.Graph.Authentication` and `ExchangeOnlineManagement`
(installed by the administrator from the PowerShell Gallery, not bundled), the Exchange Management Shell of the
Exchange servers, the ADSync module of the Entra Connect server, and Microsoft Edge (already installed with Windows)
only to render the images of the guides.
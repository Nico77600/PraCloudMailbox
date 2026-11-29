# Third-party notices

The folder `lib\sqlite` contains two unmodified binaries, checked by SHA-256:

- **System.Data.SQLite 2.0.4** (`netstandard2.0`), taken from the nuget.org package `System.Data.SQLite` 2.0.4
  (https://www.nuget.org/packages/System.Data.SQLite/2.0.4; package SHA-256 `5D5AA9ACF03599C0EDFCE25DE9B4D10B3C40A1F2D551F4A91DDDBCCCE58A2F59`).
- **SQLite 3.54.1**, the official Windows x64 library `sqlite3.dll` of `sqlite-dll-win-x64-3540100.zip` from https://www.sqlite.org/download.html
  (archive SHA3-256 `c2d09c8babb9399277055c057c97a53f1ffd7c5f11d0c1f2118ffdfa39f2daa4`, as published on that page), renamed `e_sqlite3.dll`,
  the name that System.Data.SQLite 2.x loads.

| File | Used by | SHA-256 |
|---|---|---|
| `netstandard2.0\System.Data.SQLite.dll` | PowerShell 7 (Collect, Check, Convert, Recover) | `C3F6F8F947B4834285A55A9A9C9F874895B14E41657B6E82AF7DDDCD7237E0F2` |
| `netstandard2.0\x64\e_sqlite3.dll` | PowerShell 7 (Collect, Check, Convert, Recover) | `4B59D3CDED9DC1608544160F3B4B10AC974C6AC0D6FFC23064E5F4C8DBD05AEA` |

**License**: System.Data.SQLite and SQLite are in the **public domain** — https://system.data.sqlite.org and
https://www.sqlite.org/copyright.html.

The project also uses the PowerShell modules `Microsoft.Graph.Authentication` and `ExchangeOnlineManagement`
(installed by the administrator from the PowerShell Gallery, not bundled), the Exchange Management Shell of the
Exchange servers, the ADSync module of the Entra Connect server, and Microsoft Edge (already installed with Windows)
only to render the images of the guides.
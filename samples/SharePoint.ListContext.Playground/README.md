# SharePoint.ListContext Playground

Try the library on Lists made for it. A script makes three small Sites on your tenant, from PnP templates, and the program has 16 examples to run on them.

1. If you do not use PnP PowerShell already, install it (`Install-Module PnP.PowerShell`), and make an app registration for it, which prints a client id. Put that in the
   environment variable `ENTRAID_APP_ID`:

   ```powershell
   Register-PnPEntraIDAppForInteractiveLogin -ApplicationName "Playground" -Tenant contoso.onmicrosoft.com
   ```

   This app registration asks for full control of every Site that you have access to, and more, since the script makes Sites. Use it for the Playground only, and delete it when you
   are done. One with `AllSites.Read`, which is enough for the scaffolding tool, is not enough here.

2. Run the script in this folder with the name of your tenant. It takes a few minutes:

   ```powershell
   ./Setup.ps1 -Tenant contoso
   ```

3. Start the Playground, which takes the .NET 10 SDK. The first example, `Examples.YourOwn`, is the place for a query of your own.

The Lists are those of [the documentation](../../README.md#documentation), so its samples work here too. The console says of each query how many requests it took, and what
SharePoint joined. To see all that is sent, set `SharePoint.Lists` to `Debug` in `appsettings.json`.

## When SharePoint is busy, slow or fails

[Dev Proxy](https://learn.microsoft.com/microsoft-cloud/dev/dev-proxy/overview) can make it seem so. Start it in the folder `DevProxy`, and then the Playground with the launch
profile **Playground through Dev Proxy**:

```powershell
devproxy --config-file throttling.json
```

| Configuration | What SharePoint seems to do | What you see |
|---|---|---|
| `throttling.json` | Refuses 30% of the requests, and asks for a wait | The same answers, later, and a warning in the console about each wait |
| `latency.json` | Takes up to 3 seconds more for each request | The same answers, later |
| `faults.json` | Fails 20% of the requests, with 500, 502, 503 or 504 | An example may throw, but none gives a wrong answer |

To test your own application like this, set its environment variable `HTTPS_PROXY` to `http://127.0.0.1:8000`.

## The Sites

| Site | List | Its columns | Items |
|---|---|---|---|
| `playground-hub` | `Lists/Products` | Title, Product number, Price | 10 |
| `playground-sales-denmark` and `playground-sales-sweden` | `Lists/Customers` | Title, City | 8, one of them without orders, and 3 |
| | `Lists/Orders` | Title, Due Date, Stage, Product number, Customer | 14 and 4 |
| | `Lists/Shipments` | Title, Orders (several) | 4 and 2 |
| | `Shared Documents` | OrderNumber, besides those of every library | none |

- Running the script again makes what is missing, and leaves alone what you changed. `-Prefix` gives the Sites other addresses, and `Get-Help ./Setup.ps1` tells of the rest,
  such as signing in with a certificate.
- The addresses, and how to sign in, are in `appsettings.local.json`, which git ignores.
- If you are not allowed to make Sites, have somebody make three communication Sites in English for you. Apply a template to each, with
  `Invoke-PnPSiteTemplate -Path Templates/hub.xml`, and write `appsettings.local.json` yourself, as the end of `Setup.ps1` does.

## The model

`Model/` was scaffolded with this command, from the root of the repository. Use it to try the tool, or after you changed the Lists:

```sh
dotnet run --project src/SharePoint.ListContext.Tool --framework net10.0 -- scaffold \
  --site Hub=https://contoso.sharepoint.com/sites/playground-hub \
  --site Sales=https://contoso.sharepoint.com/sites/playground-sales-denmark \
  --list Hub:Lists/Products=Product \
  --list Sales:Lists/Orders=Order \
  --list Sales:Lists/Customers=Customer \
  --list Sales:Lists/Shipments=Shipment \
  --context SalesContext \
  --namespace Contoso.Sales \
  --no-onconfiguring \
  --force \
  --output samples/SharePoint.ListContext.Playground/Model
```

(In PowerShell, end the lines with a backtick instead of `\`.) `Order.Own.cs` is written by hand, and the tool leaves it alone.

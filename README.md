# Client estate

A dashboard and client directory over your client workbook. One row per client, merged from several tabs: version and patch, MySQL, server disk and RAM, active and LCO counts, CAS and payment gateways, V2 migration status, owners and feedback. It opens on a dashboard (status, V2 migration progress, blockers, breakdowns), with a searchable client list, a data-health page and editing that writes back to the right tab.

- `index.html`: the app, hosted on GitHub Pages
- `Code.gs`: Google Apps Script, bound to your workbook

## Setup

1. Open the workbook, then Extensions > Apps Script, and paste in `Code.gs`
2. Project Settings > Script properties: add `VIEW_TOKEN` and `EDIT_TOKEN` (two different long random strings)
3. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone. Copy the URL.
4. Push this folder to GitHub, then Settings > Pages > deploy from `main`
5. Open the Pages link, paste the URL and a token

After changing `Code.gs`, use Deploy > Manage deployments > Edit > New version.

## Automatic connection

Near the top of `index.html`, fill in `CONFIG.url` with your Web app URL. The page then opens straight onto your clients with no connect screen. If the URL is blank, or the connection fails, the connect screen appears instead.

Only put the `VIEW_TOKEN` there. Anyone who can open the site can read the page source, so an edit token would let them change your data. People who need to edit click **Enable editing** and type the edit token, which is only kept until they refresh the page. For client data, consider a private repository too.

## How the tabs are used

The `Clients` tab is the master list. Other tabs are matched to it by client name (ignoring case, punctuation, Pvt/Ltd/LLP). The sources and their columns are listed at the top of `Code.gs` and are easy to change. Names that don't match show up on the Data health page. Fix the spelling in the tab, or add the pair to `ALIASES`.

Only the tabs listed in `SOURCES` are ever read. Tabs like `BMS info` (mso keys, IPs, emails, phone numbers) are never exposed.

## Client status

Status is worked out from the `Clients` tab. A client is **Deactive** if its name is crossed out (strikethrough) or it has no updated patch version (blank or NA). Everything else is **Active**. It is read-only in the app, so change it in the sheet.

**SMS usage** is also from the `Clients` tab: if the updated patch version is `NA`, the client shows as **Not Using**. A client with an updated patch shows **Using**, and a blank updated patch leaves it empty.

## Editing

Changing a field writes to the tab that owns it, for example Active count goes to `Client Base`. Only changed fields are written. A client's name can't be edited here, because the name links the tabs. There is no delete in the app, so removing a client stays a manual step in the sheet.

# KanzlerTrack

Stock overview and opname record for the 11 Kanzler Singles products.
Page: **https://operationkpi.github.io/kanzlertrack/**

- **Stock**: one card per product with the final stock in CTN / BOX / PCS.
- **Opname**: record a physical count. Saved to the `KanzlerOpname` tab as a record only; it never changes stock.
- **History**: past opname sessions, system vs physical, with the difference.

Data comes from the **StokPas Database** spreadsheet, tab `KanzlerTrack`.

## Sheet: `KanzlerTrack` tab
| Col | Field | Who fills it |
|---|---|---|
| A–D | Kode, Nama Barang, Nickname, Warna | you (Warna: White, Orange, Purple, Red, Blue, Green, Pink, Yellow, Black, Grey, or e.g. "White Black Stripes") |
| E | Photo URL | you, optional (a public image link replaces the colour block) |
| F | StokPas (PCS) | formula from the `Stock` tab |
| G | Adjustment (PCS) | you: + or − pieces, e.g. `-24` |
| H | Catatan Adjustment | you, optional |
| I | Stok Final (PCS) = F + G | formula; this is what the page shows |
| J–N | PCS/BOX, PCS/CTN, CTN, BOX, PCS | formulas (ratios from the `Units` tab) |

## Server setup (one time)
1. Go to https://script.google.com > **New project**, name it `KanzlerTrack`, and paste `apps-script/Code.gs`.
2. **Project Settings (gear) > Script properties > Add**: `OAUTH_CLIENT_ID` = the `CLIENT_ID` value in `index.html`.
3. Choose `testSetup`, click **Run**, allow access, and check the log.
4. **Deploy > New deployment > Web app**: Execute as **Me**, Who has access **Anyone**. Copy the URL ending in `/exec`.
5. Put that URL in `index.html` as `API_URL` (or send it to Claude).

Who can sign in: emails in column A of the `Users` tab (same list as StokPas), plus the script owner.

## Later code changes
- Server: paste the new `Code.gs`, then **Deploy > Manage deployments > Edit > Version: New version > Deploy**. The URL stays the same.
- Page: replace `index.html` here; GitHub Pages updates in a minute or two.

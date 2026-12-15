# Security

Pitview opens files from strangers, so it is built to assume a document may be hostile.

## How it is locked down

- **Writes only where you say.** The page can't name a path to write. It asks for a Save
  dialog, and Rust keeps the path you picked and only writes there, only Office and CSV
  types, through a temporary file.
- **Offline.** The app makes no network requests,
  and its content security policy blocks them.
- **No macros.** Macros in `.docm`, `.xlsm` and `.pptm` files never run.
- **Checked before parsing.** Files over 100 MB, zip bombs and oversized merged ranges or
  sheets get a plain message or a trimmed view.
- **The window cannot be navigated away** or open new windows. Links open in your browser
  only on `Ctrl+click`, limited to `http`, `https` and `mailto`.
- **Never the default app.** Installing only adds Pitview to the "Open with" list.

## Things to know

- Some Node-only dependencies of ExcelJS have `npm audit` reports. They are not in the browser build Pitview uses.
- Builds are not code-signed, so Windows SmartScreen will warn on install.

## Reporting a vulnerability

Please do not open a public issue for a security problem. Contact the maintainer
privately so it can be fixed first.

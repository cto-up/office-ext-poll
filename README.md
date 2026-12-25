# Poll

An extension of Office: ask a question in a meeting and see the votes live. It ships with Office, and it is made as anybody's extension is: a panel, no service.

| File | Holds |
| --- | --- |
| `extension.json` | What the extension is |
| `panel/` | The panel, in Vue, on [`office-app-sdk`](https://www.npmjs.com/package/office-app-sdk) |
| `apps/poll/` | The panel as Office takes it: `manifest.json`, and `index.html`, which `npm run build` writes |
| `test/made-with-1.0.0.json` | A poll made with 1.0.0, which each version must open the same |

## Work on it

1. Run `npm install`, then `npm test`.
   Check: the tests pass, and `apps/poll/index.html` is written.
2. In a test organization of an Office, remove **Poll** in **Organization › Extensions**. Then run `npm run dev`, give the address of that Office, and select **Allow** in the browser.
   Check: Poll is installed from your copy. Ctrl+C removes it.

> Note: `dev`, `check`, `pack` and `submit` need a version of `office-ext` after 0.1.0, which refuses the prefix `ctoup_` in `dev`, and the app key `poll`, older than prefixes.

## Release a version

1. Raise `version` in `extension.json`, `apps/poll/manifest.json` and `package.json`.
2. When a poll holds something new, add `test/made-with-<version>.json` and its test. Never edit an older one.
3. Push. Check: the tests pass on GitHub.
4. Run `npm run submit`, with the provider's key in `OFFICE_PROVIDER_KEY`.
   Check: it prints `Submitted:`. Once published, each organization gets it as an update.

## License

AGPLv3: see [LICENSE](LICENSE). Copyright (C) 2026 CTO UP.

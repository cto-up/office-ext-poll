# Poll

An extension of Office: ask a question in a meeting and see the votes live. It ships with Office, and it is made as anybody's extension is: a panel, no service.

| File | Holds |
| --- | --- |
| `extension.json` | What the extension is, and what a poll holds |
| `panel/` | The panel, in Vue, on [`office-ext-sdk`](https://www.npmjs.com/package/office-ext-sdk) |
| `apps/poll/index.html` | The panel as Office takes it, which `npm run build` writes |
| `test/made-with-1.0.0.json` | A poll made with 1.0.0, which each version must open the same |

## Work on it

1. Run `make install`, then `make test`. `make` alone lists every command.
   Check: the tests pass, and `apps/poll/index.html` is written.
2. In a test organization of an Office, remove **Poll** in **Organization › Extensions**. Then run `make dev OFFICE=<address>`, with the address of that Office, and select **Allow** in the browser.
   Check: Poll is installed from your copy. Ctrl+C removes it.

> Note: `dev`, `check`, `pack` and `submit` need `office-ext` 0.1.2 or later, for a panel in `extension.json`.

> Note: to give the address once for all: `git config office.address <address>`. Without `make`, as on Windows, `package.json` has the same commands: `npm run dev`.

## Release a version

1. Raise `version` in `extension.json` and `package.json`.
2. When a poll holds something new, add `test/made-with-<version>.json` and its test. Never edit an older one.
3. Push. Check: the tests pass on GitHub.
4. Run `make submit OFFICE=<address of your Office>`, and paste the provider's key, or have it in `OFFICE_PROVIDER_KEY`.
   Check: it prints `Submitted:`. Once published, each organization gets it as an update.

## License

AGPLv3: see [LICENSE](LICENSE). Copyright (C) 2026 CTO UP.

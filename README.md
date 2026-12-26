# WhatsApp Auto Print

A Node.js script for Windows that prints files received on WhatsApp. Send a file, then send `print please123`.

## Features

- Prints PDF, JPG, PNG, Word, Excel and CSV files
- Selects pages: a single page, a range, a list, or odd and even pages
- Prints multiple copies
- Replies on WhatsApp with the number of files sent to the printer

## Requirements

- Windows with a default printer
- [Node.js](https://nodejs.org) and Google Chrome
- Microsoft Word and Excel (only for Word, Excel and CSV files)

## Setup

```
npm install
npm start
```

On the first run, scan the QR code from WhatsApp > Linked devices. Wait for `Ready!`.

## Commands

Send the file first, then one of these as a separate message:

| Message | Result |
|---|---|
| `print please123` | All pages |
| `print please123(2)` | Two copies |
| `print please123 page 2` | Page 2 only |
| `print please123 page 3-6` | Pages 3 to 6 |
| `print please123 page 1,4` | Pages 1 and 4 |
| `print please123 odd pages` | Odd pages |
| `print please123 even pages` | Even pages |

Page selection does not apply to images.

## Settings

Edit the top of `whatsapp-print.js`. By default `ALLOW_ALL` is `true`, so **anyone who messages this number can print**. Set it to `false` and add trusted IDs (such as `91XXXXXXXXXX@c.us`) to `ALLOWED`. Depending on the WhatsApp account, a sender ID may end in `@lid`; the log shows it as `Not allowed: <id>`.

## Notes

- This uses `whatsapp-web.js`, an unofficial library. WhatsApp may block numbers that use automation.
- Never commit `.wwebjs_auth/`. It holds your WhatsApp login.
- Downloaded files stay in `files/` until you delete them.

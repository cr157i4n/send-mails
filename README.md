# send-mails

Web tool for sending the same message, with formatting and an image, to many recipients loaded from Excel/CSV or added manually. Built with Node.js, Express and Nodemailer.

## Features

- **Recipients**: add them one by one, paste a list (`email, name`, `name, email` or `Name <email>`), or upload an `.xlsx` / `.csv` file. Duplicates and invalid addresses are removed automatically.
- **Rich text editor**: headings, font size, bold, italic, underline, strikethrough, text and highlight color, alignment, lists, links and horizontal rules.
- **Image**: embedded above or below the text, or sent as an attachment.
- **Personalization**: `{{nombre}}`, `{{nombre|fallback}}` and `{{email}}` in the subject and body.
- **Live preview** of the email for each recipient.
- **Send tracking**: progress bar, per-recipient status, stop and retry failed sends.
- Each recipient gets an individual email (no one sees the other addresses).

## Getting started

Requires Node.js 22 or later.

```bash
npm install
cp .env.example .env   # fill in your SMTP settings
npm start              # open http://localhost:3000
```

If `SMTP_HOST` is empty the app runs in **test mode**: sends are simulated and nothing is delivered.

## Configuration

| Variable | Description |
|----------|-------------|
| `PORT` | App port (default `3000`) |
| `SMTP_HOST` | SMTP server host |
| `SMTP_PORT` | SMTP port (`465` for SSL, `587` / `2525` for STARTTLS) |
| `SMTP_SECURE` | `true` for port 465, `false` otherwise |
| `SMTP_USER` / `SMTP_PASS` | SMTP credentials |
| `FROM_NAME` / `FROM_EMAIL` | Sender shown to recipients |
| `SEND_DELAY_MS` | Pause between emails in milliseconds (default `1500`) |

## Recipient file format

`.xlsx` or `.csv` with headers in the first row:

| nombre | email |
|--------|-------|
| Ana    | ana@example.com |

Recognized headers: `email`, `e-mail`, `correo` for the address and `nombre`, `name`, `cliente`, `contacto`, `persona` for the name. If there is no name column, the first text column is used. Without headers, every cell is scanned for addresses.

## Notes

- The message HTML is sanitized on the server before sending; only email-safe formatting with inline styles is kept.
- Gmail allows roughly 500 emails per day. For larger volumes use a provider such as Brevo, Mailgun or Amazon SES, and set up SPF, DKIM and DMARC for your domain.
- Send history is kept in memory and is lost when the server restarts.

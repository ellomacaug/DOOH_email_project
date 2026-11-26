# DOOH_email_project
Mass mailing tool using .xlsx contact list


No longer hosted on: https://dooh-email-project.onrender.com/ 

## Docker

```powershell
docker-compose up --build
```

The app will be available at http://localhost:7860/

## Rename invoice PDFs

Open [http://localhost:7860/doc-name](http://localhost:7860/doc-name) to rename invoices without logging in. Add multiple PDFs to review them in a horizontal carousel with an embedded preview for each file. The page reads text from selectable PDFs in the browser; PDFs are not uploaded, and scanned PDFs are not supported. Confirmed files can be downloaded individually or together, with their original contents unchanged.

Set `LEGAL_ENTITIES` and `PHOVO_LIST` in `.env` to public Google Sheets URLs. The app reads each link's selected worksheet (the first worksheet when the URL has no `gid`) as CSV. In Docker Compose these settings are passed to the application container. Keep the spreadsheet links publicly readable.

The suggested filename uses fullwidth slash characters (`／／`) as the visual separator because literal `/` characters cannot be stored in a filename. The `.pdf` extension is preserved.
Docker Compose starts the web app and one background email worker. Both use a
shared named volume for the SQLite job database and uploaded files. Keep exactly
one `email-worker` service instance running so email jobs are processed by one
consumer.

For local development, start the web app and worker in separate terminals, with
the same `.env` configuration loaded in both:

```powershell
py run.py
py -m app.email_worker
```



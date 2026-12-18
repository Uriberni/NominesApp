# NominesApp

A Python desktop application that turns a combined payroll PDF into one encrypted document per recipient. The operator checks each recipient against the original page numbers before deciding whether to send anything. The interface is in Catalan.

In the synthetic example, pages **1 and 3** belong to one person and page **2** belongs to another. The result is two encrypted PDFs. A repeated identifier adds a page to the existing group.

![Review of two synthetic recipients and three original pages](docs/review.png)

## Run the offline example

Tested on Windows with Python 3.13. In PowerShell, from a fresh checkout, run

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe example.py
.\.venv\Scripts\python.exe principal_smtp.py
```

1. Select `sample/sample.pdf`, `sample/contacts.xlsx` and an existing local output folder. [See the initial screen](docs/start.png).
2. Choose **Només text** and click **Genera i verifica els PDF**. Text extraction needs no OCR installation or mail account.
3. Review the two rows. Open the numbered PDFs in the new batch folder using **Mostra la clau** to reveal each password. The example uses reserved email addresses and the UI blocks delivery to them.

**Save the passwords securely before closing or replacing a batch.** Each PDF has a separate random password. The app keeps passwords in memory for the active batch only. Distribute them through a separately verified channel. Regeneration creates new PDFs with new passwords.

## How a batch is processed

```mermaid
flowchart TD
    A["Combined PDF"] --> B["Read ID field"]
    B --> C{"Text available?"}
    C -->|Yes| D["Check identifier and letter"]
    C -->|No, auto mode| E["Tesseract OCR"]
    E --> D
    F["Excel contacts"] --> G["Validate unique recipients"]
    G --> H["Match each page"]
    D --> H
    H --> I["Group pages and encrypt"]
    I --> J["Verify PDFs and review recipients"]
    J -->|Explicit confirmation| K["Check file hashes and send over TLS"]
```

| Module | Responsibility |
| --- | --- |
| [identity.py](identity.py) | Check DNI/NIE letters, reject ambiguous matches and validate the contact sheet |
| [documents.py](documents.py) | Extract text or OCR a cropped field, render pages and verify AES-256 PDFs |
| [batch.py](batch.py) | Track page groups and compare SHA-256 digests of the source, workbook and outputs |
| [delivery.py](delivery.py) | Compose a separate email per recipient and require TLS before authentication |
| [principal_smtp.py](principal_smtp.py) | Present the review table and request confirmation |

## Inputs and limitations

- The active worksheet of a **.xlsx** file must have unique `DNI` and `Email` columns. Enter full identifiers as text, including leading zeros and the check letter. Each address and identifier must occur once.
- Every page must carry one readable ID in the expected region, 52.5–62.5% across and 9.7–11.3% down. The location is specific to the sample layout. Auto mode invokes OCR only for an empty text field. An invalid or ambiguous result stops the batch.
- For scans, install Tesseract with Spanish language data (`spa`) in the standard Windows location or on PATH. Set `TESSDATA_PREFIX` to the language data folder if needed. No OCR binaries are included.
- The output is a 200 dpi image of each visible page. This avoids copying hidden PDF content but removes searchable text, links and digital signatures. Keep the originals.
- Validate a new layout with synthetic documents first. An ID checksum cannot detect an incorrect contact list or every OCR mistake. Compare original pages, month, recipient addresses and generated PDFs before sending. Use a protected local folder. The source PDF and workbook remain unchanged and may contain sensitive data.

## Optional SMTP delivery

Only configure SMTP for an authorized deployment. The Windows application reads `%APPDATA%\NominesApp\smtp_config.json` when you confirm delivery. Restrict access to this plaintext file and keep it outside the repository. The following values are placeholders.

```json
{
  "smtp_host": "smtp.example.invalid",
  "smtp_port": 587,
  "smtp_user": "",
  "smtp_pass": "",
  "from_email": "sender@example.invalid",
  "use_starttls": true
}
```

Ports 587 and 25 require STARTTLS. Port 465 uses implicit TLS. The application checks every attachment before connecting and sends only the verified bytes from the current batch. If delivery stops, check the provider's records before regenerating anything. A server may accept a message even if its acknowledgement never reaches the client. The application does not retry automatically.

## Tests

```powershell
.\.venv\Scripts\python.exe -m unittest -v
# Include the scanned fixture when Spanish Tesseract is installed
$env:RUN_OCR_TESTS = "1"
.\.venv\Scripts\python.exe -m unittest -v
```

[The test suite](test_nomines.py) uses temporary files, synthetic documents and simulated SMTP. It covers duplicate contacts, ambiguous IDs, page grouping, encryption failures, stale files, changed inputs, TLS negotiation and partial delivery. Live SMTP and real payroll layouts require separate validation.

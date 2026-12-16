# VTU Result Automation

Local Node.js app to collect VTU result pages for a batch of USNs and export one consolidated Excel workbook.

> Adapted from [vikas-bhat-d/vtu-result-automation](https://github.com/vikas-bhat-d/vtu-result-automation). Preserve applicable upstream copyright and license notices.

## Features
- Exam setup with exam path and optional college, batch, exam and semester labels.
- Paste USNs and/or upload CSV; both inputs are combined, normalized, validated and deduplicated.
- Human-assisted CAPTCHA flow with refresh and skip support.
- Automatic subject-code/name discovery across fetched result pages.
- One consolidated workbook with student summary and detailed subject-wise sheets.
- Local result cache, logs and raw response files.

## Requirements
- Node.js 18 or newer
- Internet access to the official VTU results portal

## Run
```bash
npm install
npm start
```

Open http://localhost:4000.

## Workflow
1. **Exam setup:** enter the path segment from the official VTU result URL. Other labels are optional workbook metadata.
2. **Student list:** paste USNs and/or upload CSV. Valid USNs are 7–15 alphanumeric characters; duplicates are removed.
3. **CAPTCHA:** read and enter the CAPTCHA displayed by VTU. This app does not bypass or automatically solve CAPTCHA.
4. **Export:** generate and download one workbook for the processed batch.

## Workbook
- **Consolidated Results:** one row per student, with dynamic columns for every subject code detected in successful results. CIE/internal, SEE/external, total and result are aligned by subject code.
- **Subject Details:** one row per student-subject pair, including subject name, marks, result and date where present.
- **SGPA is not calculated:** result pages do not provide a trustworthy credit mapping. SGPA is marked unavailable rather than calculated with guessed credits.
- Blank marks mean the subject was not present in that student's parsed result page; they are not silently treated as zero.

## Local files and security
- `config.json` is created on first run; `system.config.json` controls port and runtime folders.
- `cache/`, `logs/` and `output/` hold local runtime data. Do not commit student records, raw HTML, personal data or secrets.
- HTTPS certificate verification uses Axios/Node defaults; validation is not disabled.
- Keep the server local. Do not expose it publicly without authentication and additional security controls.

## VTU certificate compatibility (temporary workaround)

HTTPS certificate verification is enabled by default. If the VTU results host presents an incomplete certificate chain on your machine, you can explicitly enable a compatibility mode for this app's VTU Axios client only:

**Windows PowerShell**

```powershell
$env:VTU_ALLOW_INSECURE_TLS="true"
npm start
```

Close that terminal or run `Remove-Item Env:VTU_ALLOW_INSECURE_TLS` to return to the secure default. Do not set this flag permanently or use it on untrusted networks: it disables certificate verification for requests made by this app to the VTU host, making those connections vulnerable to interception. Prefer fixing the machine's trusted CA store or the server's certificate chain when possible. This setting does not change Node.js global TLS behavior.

## CAPTCHA and responsible use
CAPTCHA remains human-assisted. Automated solving is not enabled; only consider a third-party service if VTU's terms and applicable rules expressly permit it. Do not defeat access controls, overload the portal or use results without authorization.

## Attribution
Adapted from the upstream project above. Changes include a simplified setup form, combined USN inputs, automatic subject discovery, consolidated Excel output, updated documentation and safer HTTPS defaults.

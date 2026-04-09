# Facial Recognition Auditor

This project audits a facial recognition system against a labeled spreadsheet of face images. The final submission artifact is a completed Excel workbook that preserves the original template and adds a quality rating from 1 to 10 plus notes for each face.

The audited software in the final run is `Amazon Rekognition`.

## Deliverables

- Clean submission workbook: [output/completed_audit.xlsx](/Users/arnm/WebstormProjects/Facial-Recognition-Auditor/output/completed_audit.xlsx)
- Audit script: [auditing_code.py](/Users/arnm/WebstormProjects/Facial-Recognition-Auditor/auditing_code.py)

## Template Preservation

The original spreadsheet template is preserved in the final submission workbook:

- Same sheet name: `extra credit labels`
- Same top rows and header layout
- Same visible submission columns
- Cell `C1` identifies the audited software

### Original Template

![Original template](assets/template_example.png)

### Completed Submission

![Completed submission](assets/completed_example.png)

## Rating Approach

The audit uses Amazon Rekognition outputs for:

- Age range
- Gender

Ratings are assigned with this logic:

- `10` if the predicted age range overlaps the validated age bucket and gender matches
- `8` if the age range is slightly off but gender matches
- Lower scores when age is more clearly off
- `5` point deduction for incorrect gender
- `1` if no face is detected

Notes are written for each row to explain why points were deducted or why the output was considered a close match.

## Files

- [labels.xlsx](/Users/arnm/WebstormProjects/Facial-Recognition-Auditor/labels.xlsx): original assignment spreadsheet
- [faces](/Users/arnm/WebstormProjects/Facial-Recognition-Auditor/faces): source images
- [output/completed_audit.xlsx](/Users/arnm/WebstormProjects/Facial-Recognition-Auditor/output/completed_audit.xlsx): clean workbook intended for submission
- [output/completed_audit_operational.xlsx](/Users/arnm/WebstormProjects/Facial-Recognition-Auditor/output/completed_audit_operational.xlsx): debug and resume workbook with extra columns

## Running The Audit

Create and activate a virtual environment:

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

Configure AWS credentials in `.env`:

```bash
AWS_ACCESS_KEY_ID=your_access_key_id
AWS_SECRET_ACCESS_KEY=your_secret_access_key
AWS_REGION=us-east-1
```

Load the environment and run:

```bash
set -a
source .env
set +a
python3 auditing_code.py
```

## Submission Recommendation

Submit:

- [output/completed_audit.xlsx](/Users/arnm/WebstormProjects/Facial-Recognition-Auditor/output/completed_audit.xlsx)

Only include the script or reasoning note if your instructor also asked for them.

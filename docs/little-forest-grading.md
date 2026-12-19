# Little Forest final grading

Little Forest is an optional external evaluation step for a PDF that has already
completed the remediation pipeline. It does not participate in inspection, OCR,
image review, semantic HTML generation, Chromium export, or verification.

## Workflow

1. The pipeline finishes and the rebuilt PDF becomes downloadable.
2. The user downloads that final PDF.
3. The user opens `https://leaf.littleforest.co.uk`, signs in through UW SSO,
   and uploads the rebuilt PDF to a new workflow.
4. The user records only Little Forest's **Score Before AI** on the submission
   details page.

The recorded number is labeled as an external grade. Little Forest's **Score
After AI**, confidence score, and corrected PDF are not used. This keeps Little
Forest in an evaluation-only role and prevents its remediation from replacing
the tags produced by this pipeline.

## Failure isolation

The score field appears only after a PDF reaches `done`. It is optional, and the
PDF remains downloadable whether Little Forest is unavailable, its workflow is
still processing, or no score is recorded. The application never sends a PDF to
Little Forest and never stores UW credentials.

## Data handling

The University of Washington says not to upload PHI, PII, or FERPA-protected
material to Little Forest. The details page repeats that warning before the user
leaves this application.

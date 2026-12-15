# Nawaloka Doctor Explorer — Vercel edition

This is a full-stack conversion of the original Streamlit Doctor Performance Explorer.

- `frontend/`: Next.js dashboard UI (green Nawaloka styling, responsive navigation, filters, charts, profiles, speciality analysis, comparison, exports).
- `backend/`: FastAPI + pandas workbook processing API.
- `vercel.json`: Vercel Services routing for the Next.js frontend and FastAPI backend.

## Deploy to Vercel

1. Push the contents of this folder to a new GitHub repository.
2. In Vercel, import that repository. Keep the repository root as the project root (do not set the root directory to `frontend` or `backend`).
3. Vercel will use the `services` configuration to build `frontend` as Next.js and `backend` as FastAPI, routing `/api/*` to FastAPI.
4. Deploy. Open the deployment URL and upload the monthly master `.xlsx` or `.xlsm` workbook.

## Local prerequisites

- Node.js 20+
- Python 3.12+
- npm and pip

## Local development

Frontend:

```bash
cd frontend
npm install
npm run dev
```

Backend (separate terminal):

```bash
cd backend
python -m venv .venv
# Activate the environment, then:
pip install -r requirements.txt
uvicorn main:app --reload --port 8000
```

For local combined routing, use Vercel CLI from the repository root after linking the project: `vercel dev`.

## Workbook and data handling

The app processes the workbook sent from the browser for each analysis/export request. The workbook is not written to a persistent server disk. Because Vercel Functions have request-size and execution limits, very large workbooks may need Vercel Blob or another object-storage integration. Refreshing the page requires uploading the workbook again.

## Important

- The original Streamlit file is retained in the `original/` folder for reference.
- This project has been statically assembled and source-checked in this workspace; deploy it to your Vercel account to run the real hosted build and verify with your actual monthly workbook.
- Add authentication and private data access controls before exposing hospital or patient information publicly. The frontend currently does not include the original optional APP_USER / APP_PASSWORD login gate.

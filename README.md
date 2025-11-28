# Expense Tracker Backend

Python FastAPI backend with Firestore database integration.

## Features
- User authentication (UUID-based)
- Transaction management
- Budget tracking
- Financial goals
- AI chat assistant (Google Gemini)
- Multi-currency support

## Tech Stack
- FastAPI
- Firebase Firestore
- Google Gemini AI
- Python 3.12

## Deployment
This backend is deployed on Render.com

## Environment Variables Required
- `GOOGLE_API_KEY` - Google Gemini API key
- `serviceAccountKey.json` - Firebase service account credentials

## Local Development
```bash
pip install -r requirements.txt
python main_firestore_uuid.py
```

Server runs on http://localhost:8000

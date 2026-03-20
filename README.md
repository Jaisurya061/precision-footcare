Node.js + Express + MongoDB backend scaffold for Precision Shop Management

Quick start

1. Install dependencies

```bash
npm install
```

2. Create a `.env` file from `.env.example` and set `MONGO_URI`.

3. Run MongoDB locally or provide a hosted MongoDB URI.

4. Start server

```bash
npm run start
# or for development with auto-reload (requires nodemon):
npm run dev
```

API endpoints

- GET /api/stock — list stock items
- POST /api/stock — add new stock (JSON: { model, colour, size, quantity })
- DELETE /api/stock/:id — delete stock item

Frontend

`a.html` in this repo has been updated to call the API at `http://localhost:3000/api/stock` by default. Open `a.html` in a browser after starting the server.

Run everything on Windows (quick steps)

1) Start MongoDB (helper script included):

Open PowerShell as Administrator and run:

```powershell
cd C:\precision\apllication
.\n+start-mongo.ps1
```

This script searches for `mongod.exe`, creates `C:\data\db` if needed, and launches the server.

2) Start backend server:

```powershell
npm install
npm run start
```

3) Open the app in your browser at:

http://localhost:3000/

Notes:
- If `start-mongo.ps1` cannot find `mongod.exe`, install MongoDB Community Server from https://www.mongodb.com/try/download/community and re-run the script.
- Alternatively use MongoDB Atlas and set `MONGO_URI` in `.env`.

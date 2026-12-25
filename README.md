# Personal Finance Dashboard

A Flask + Chart.js web dashboard for tracking monthly income, bills, credit cards, and loans.

---

## Project Structure

```
personal-finance/
├── app.py                  # Flask backend
├── templates/index.html    # Single-page frontend
├── static/                 # Static assets
├── data.json               # Monthly expense data
├── loans.json              # Loan records
├── paid_status.json        # CC/bill paid state
├── requirements.txt        # Python dependencies
└── Dockerfile
```

---

## Running Locally (without Docker)

### Prerequisites
- Python 3.9+
- pip

### Steps

```bash
# 1. Clone / navigate to the project folder
cd personal-finance

# 2. Install dependencies
pip install -r requirements.txt

# 3. Start the server
python app.py
```

Open http://localhost:5050 in your browser.

---

## Running with Docker

### Prerequisites
- [Docker Desktop](https://www.docker.com/products/docker-desktop/) installed and running

### 1. Build the image

```bash
docker build -t personal-finance .
```

### 2. Run the container

**Option A — data lives inside the container** (resets on every `docker run`):

```bash
docker run -p 5050:5050 personal-finance
```

**Option B — persist data on your Mac** (recommended):

```bash
docker run -p 5050:5050 \
  -v "$(pwd)/data.json:/app/data.json" \
  -v "$(pwd)/loans.json:/app/loans.json" \
  -v "$(pwd)/paid_status.json:/app/paid_status.json" \
  personal-finance
```

Open http://localhost:5050 in your browser.

### 3. Stop the container

```bash
# List running containers
docker ps

# Stop by container ID or name
docker stop <container_id>
```

---

## Useful Docker Commands

| Command | Description |
|---|---|
| `docker build -t personal-finance .` | Build the image |
| `docker run -p 5050:5050 personal-finance` | Run (ephemeral data) |
| `docker ps` | List running containers |
| `docker stop <id>` | Stop a container |
| `docker rm <id>` | Remove a stopped container |
| `docker rmi personal-finance` | Delete the image |
| `docker logs <id>` | View container logs |

---

## Data Files

| File | Purpose |
|---|---|
| `data.json` | Monthly income, bills, and credit card records |
| `loans.json` | Loan details and prepayment schedules |
| `paid_status.json` | Tracks which CC/bill reminders are marked paid |

> **Note:** On first run without `data.json`, the app will attempt to migrate from `MonthlyExpenses.xlsx` if present. After migration, the Excel file is no longer needed.

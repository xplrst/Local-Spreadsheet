# Full-Stack Collaborative Spreadsheet Application (React + UniverJS + Express + SQLite)

This is a professional full-stack web application featuring an interactive spreadsheet interface powered by **UniverJS**, persistent backend storage powered by **SQLite** (`better-sqlite3`), and integration with **Google Gemini AI**.

This guide provides step-by-step instructions for exporting the project from Google AI Studio and installing and running it locally on a Linux machine (such as Ubuntu, Debian, CentOS, RHEL, or Fedora).

---

## Prerequisites

Before setting up the application, ensure that your Linux environment is prepared with the necessary runtime and build tools.

### 1. Node.js and NPM
The application is compatible with modern Node.js LTS releases.
* **Recommended Version**: Node.js `20.x` or `18.x` LTS.
* To check if they are already installed, run:
  ```bash
  node -v
  npm -v
  ```

### 2. Linux C/C++ Compiler & Build Tools (Critical)
The database engine used in this project is `better-sqlite3`, which compiles native C++ bindings for SQLite directly on your machine during installation. Consequently, your Linux system **must** have a C++ compiler (`gcc`/`g++`), `make`, and `python3` installed.

* **On Debian / Ubuntu**:
  ```bash
  sudo apt update
  sudo apt install -y build-essential python3
  ```
* **On RHEL / CentOS / Rocky Linux**:
  ```bash
  sudo dnf groupinstall "Development Tools"
  sudo dnf install -y python3
  ```
* **On Arch Linux**:
  ```bash
  sudo pacman -Syu base-devel python
  ```

---

## Step 1: Export the Project from Google AI Studio

To move this project from AI Studio to your local machine:
1. In the Google AI Studio top navigation bar or settings menu, look for the **Export** button.
2. Choose **Download as ZIP** (or export to **GitHub** and clone the repository locally).
3. If downloaded as a ZIP file, extract it to your preferred workspace folder:
   ```bash
   unzip react-example.zip -d spreadsheet-app
   cd spreadsheet-app
   ```

---

## Step 2: Install Project Dependencies

With the C/C++ build tools ready, run the following command in the root of the project directory to install all frontend, backend, and development packages:

```bash
npm install
```

*Note: During this process, you may see compiler output from `better-sqlite3` being built. This is normal and expected.*

---

## Step 3: Configure Environment Variables

The application relies on key environment variables for API connections and URLs. 

1. Copy the example environment template to a local, untracked `.env` file:
   ```bash
   cp .env.example .env
   ```
2. Open `.env` in your favorite terminal editor (e.g., `nano .env` or `vim .env`):
   ```env
   # .env
   GEMINI_API_KEY="your_actual_gemini_api_key_here"
   APP_URL="http://localhost:3000"
   ```
3. Save and close the file.
   * *Note: You can obtain a free Gemini API key from Google AI Studio.*

---

## Step 4: Run the Application Locally

The codebase is built on a unified Express backend proxy that handles both API requests and serves the static React client. 

### Running in Development Mode
To start the application in development mode with hot-reloading for code changes:

```bash
npm run dev
```

* **Access URL**: Open your web browser and navigate to **`http://localhost:3000`**.
* In development mode, `tsx` runs the backend Express server, and Vite automatically manages dynamic HMR (Hot Module Replacement) asset compilation behind the Express server proxy.

### Running in Production Mode
For optimal performance, lower resource consumption, and offline-ready stability, build and run the compiled production bundle:

1. **Build the production client and server bundle**:
   ```bash
   npm run build
   ```
   *This compiles the React SPA bundle to static files in `dist/`, and uses `esbuild` to bundle `server.ts` into a fast, standalone CommonJS executable at `dist/server.cjs`.*

2. **Start the production server**:
   ```bash
   npm run start
   ```
* **Access URL**: Open **`http://localhost:3000`**.

---

## Core Technologies & Dependencies

Understanding the key libraries specified in `package.json`:

* **Spreadsheet Engine (`@univerjs/*`)**: 
  A highly extensible, high-performance web sheet component suite that renders a canvas-based grid. 
* **Database (`better-sqlite3`)**: 
  A synchronous, extremely fast SQLite library for Node.js. It manages local persistent workbooks and auto-saves directly into a local `.db` file, preventing data loss.
* **AI Engine (`@google/genai`)**:
  The official Google GenAI SDK used to proxy cell analytics, formulas, and summarizations server-side securely.
* **Bundler & Server (`vite` / `esbuild` / `express` / `tsx`)**:
  Express is configured to host API endpoints and serve React assets from Vite. The production build system packages this seamlessly to work inside single-port cloud containers or standalone local hosts.

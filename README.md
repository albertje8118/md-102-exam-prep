# MD-102 Exam Prep

Desktop Microsoft MD-102 Endpoint Administrator study app built with Electron. It supports two workflows:

- Practice mode: browse the full extracted bank, answer immediately, and review explanations.
- Exam simulator: generate a random timed exam using the official Microsoft MD-102 profile of up to 60 questions in 120 minutes.

## Download

| Package | Link |
|---------|------|
| Windows portable | [Download MD102ExamPrep-Portable.exe](https://github.com/albertje8118/md-102-exam-prep/releases/latest/download/MD102ExamPrep-Portable.exe) |
| Windows installer | [Download MD102ExamPrep-Setup.exe](https://github.com/albertje8118/md-102-exam-prep/releases/latest/download/MD102ExamPrep-Setup.exe) |
| macOS disk image | [Download MD102ExamPrep.dmg](https://github.com/albertje8118/md-102-exam-prep/releases/latest/download/MD102ExamPrep.dmg) |

End users do not need Node.js, Python, SQLite, or any other prerequisite. Both the portable build and the NSIS installer bundle the Electron runtime, the SQLite database, and extracted question images.

## Install

1. Open the latest GitHub Release.
2. Choose one package:
3. `MD102ExamPrep-Portable.exe` to run without installing.
4. `MD102ExamPrep-Setup.exe` to install with the NSIS wizard.
5. Launch `MD-102 Exam Prep`.

## Features

- Practice mode with instant answer checking and explanations.
- Timed exam simulator with random question selection, review flags, and hidden answers until submission.
- Support for image-based questions, options, and explanation assets.
- Local bundled SQLite-backed question bank with no online dependency.

## Official Exam Target

Microsoft MD-102: Endpoint Administrator exam details:

- Exam code: `MD-102`
- Number of questions: maximum of `60`
- Length of test: `120 minutes`

Source: https://learn.microsoft.com/en-us/credentials/certifications/exams/md-102/

## Development

```bash
npm install
npm start
```

## Build Windows Installer

```bash
npm run build:win
```

Output is written to `dist/` and includes:

- `MD102ExamPrep-Portable.exe`
- `MD102ExamPrep-Setup.exe`

## GitHub Actions

The workflow in `.github/workflows/build-release.yml` builds both Windows packages on GitHub Actions and publishes stable asset names to GitHub Releases, so the `releases/latest/download/...` links always point to the newest build.


# Adaptive Vocabulary Trainer

An offline desktop application for English vocabulary learning, developed as a personal project using Python and CustomTkinter.

The application was originally designed to support my daily English vocabulary practice by prioritizing difficult words and tracking learning progress across study sessions.

## Features

- English-to-Vietnamese and Vietnamese-to-English quizzes.
- English vocabulary typing practice.
- Vocabulary learning by individual lessons or combined lessons.
- Adaptive question selection based on learning history.
- Learning difficulty classification: Easy, Medium, and Hard.
- Persistent learning progress using JSON files.
- Learning statistics and progress monitoring.
- Customizable study sessions.
- Light and dark appearance modes.
- Offline operation.

## Screenshots

### Main Interface

![Main Interface](docs/images/home.png)

### Vocabulary Quiz

![Vocabulary Quiz](docs/images/quiz.png)

### Typing Practice

![Typing Practice](docs/images/typing.png)

### Learning Statistics

![Learning Statistics](docs/images/statistics.png)

## Technologies

| Technology | Purpose |
|---|---|
| Python | Application logic |
| Tkinter | Desktop GUI foundation |
| CustomTkinter | User interface |
| OpenPyXL | Excel vocabulary data processing |
| JSON | Local progress and settings storage |
| PyInstaller | Windows executable packaging |

## Adaptive Learning Mechanism

The application uses a rule-based priority mechanism to prioritize vocabulary based on:

- Number of incorrect answers.
- User-defined difficulty levels.
- Vocabulary mastery status.
- Time elapsed since previous study sessions.

Words that are frequently answered incorrectly or classified as difficult receive higher selection priorities.

This mechanism is rule-based and does not require machine learning models or an internet connection.

## Getting Started

### 1. Clone the repository

```bash
git clone https://github.com/buibob120404/adaptive-vocabulary-trainer.git
cd adaptive-vocabulary-trainer
```

### 2. Create a virtual environment

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

### 3. Install dependencies

```powershell
python -m pip install -r requirements.txt
```

### 4. Prepare vocabulary data

A sample vocabulary dataset is provided for demonstration purposes.

```powershell
Copy-Item examples\sample_vocabulary.xlsx tu_vung_theo_bai_da_dien.xlsx
```

The original personal vocabulary dataset is not included in this repository.

### 5. Run the application

```powershell
python quiz_app_ver2.py
```

## Project Structure

```text
adaptive-vocabulary-trainer/
├── docs/
│   └── images/
├── examples/
│   └── sample_vocabulary.xlsx
├── quiz_app_ver2.py
├── quiz_app_ver2.spec
├── requirements.txt
├── .gitignore
└── README.md
```

Learning progress and application settings are stored locally and excluded from version control.

## Development Background

This project was developed to address my personal vocabulary learning needs while practicing Python application development.

The main learning objectives were:

- Desktop application development.
- Excel data processing.
- Persistent local data management.
- Rule-based adaptive question selection.
- User interface design.
- Windows application packaging.

## Project Status

Personal learning project based on the original Ver_learn implementation.

The application has been locally tested on Windows with Python 3.13. Occasional Tkinter focus-related callback errors were observed during testing.

## Author

Bui Bob

GitHub: https://github.com/buibob120404

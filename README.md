# Sentiment Analysis of Expert Lecture Feedback

A Python-based sentiment analysis tool that collects feedback from students and faculty attending expert lectures, analyzes the sentiment of each response, and generates a detailed PDF/DOCX report with pie charts.

## Overview

This project has two parts:
1. **Data Collection** — Feedback is collected from attendees and stored in Firebase Realtime Database.
2. **Analysis & Reporting** — `finalanalysis.py` fetches the data, classifies each feedback as Positive, Negative, or Neutral using TextBlob, removes duplicate/similar feedback using spaCy similarity, and generates a final Word document report with charts.

## Features

- Fetches feedback data from Firebase Realtime Database
- Sentiment classification: Positive / Negative / Neutral
- Duplicate feedback removal using spaCy semantic similarity (threshold: 0.80)
- Per-question analysis (5 rating questions: Excellent / Good / Average / Poor)
- Pie chart generation for overall feedback and each question
- Auto-generated DOCX report with feedback lists and charts

## Project Structure

```
Sentiment-Analysis-of-Expert-Lecture-feedback/
├── finalanalysis.py          # Main analysis script
├── README.md                 # Project documentation
└── Report(summer_internship).pdf  # Sample internship report
```

## Prerequisites

- Python 3.6+
- Firebase Realtime Database with feedback data

## Installation

```bash
# Clone the repository
git clone https://github.com/shubhamdhameliya2808/Sentiment-Analysis-of-Expert-Lecture-feedback.git
cd Sentiment-Analysis-of-Expert-Lecture-feedback

# Install dependencies
pip install textblob spacy python-firebase python-docx matplotlib

# Download spaCy English model
python -m spacy download en_core_web_lg
```

## Configuration

In `finalanalysis.py`, update the Firebase URL to point to your database:

```python
firebase1 = firebase.FirebaseApplication('https://your-firebase-app.firebaseio.com/', None)
```

Also update the spaCy model path if needed:

```python
nlp = spacy.load("en_core_web_lg")
```

## Usage

```bash
python finalanalysis.py
```

The script will:
1. Connect to Firebase and fetch all feedback entries
2. Classify each feedback by sentiment
3. Remove similar/duplicate feedback using semantic similarity
4. Analyze each of the 5 rating questions
5. Generate pie charts (`finalchart.PNG`, `Queation1.PNG` – `Queation5.PNG`)
6. Save a DOCX report (`demo3.docx`) with the full analysis

## Dependencies

| Library | Purpose |
|---------|---------|
| `textblob` | Sentiment polarity analysis |
| `spacy` (`en_core_web_lg`) | Semantic similarity for deduplication |
| `python-firebase` | Firebase Realtime Database access |
| `python-docx` | DOCX report generation |
| `matplotlib` | Pie chart generation |

## Expected Output

- Console output with sentiment percentages (Positive / Negative / Neutral)
- Pie charts saved as PNG files
- `demo3.docx` — Full report with expert name, subject, date, categorized feedback, and charts

## Firebase Data Schema

```
/Expert_Name/
  <entryID>/
    Expert_Name: "John Doe"
    Subject_Name: "Machine Learning"
    Date: "2020-08-01"
    Feedback: "The lecture was very insightful..."
    Queation1: "Excelent"   # Content of talk
    Queation2: "Good"       # Method of presentation
    Queation3: "Average"    # Response to questions
    Queation4: "Excelent"   # Innovativeness
    Queation5: "Good"       # Overall impact
```

## Authors

Shubham Dhameliya

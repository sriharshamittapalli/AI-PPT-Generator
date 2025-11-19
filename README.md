# AI PowerPoint Generator 📊

A Python tool that automatically creates professional PowerPoint presentations from a simple text description.

## What it does
You enter a topic (e.g., "The Future of AI"), and this tool:
1.  **Generates Content**: Uses Google's Gemini AI to write the slide titles and bullet points.
2.  **Designs the Slides**: Automatically picks unique color themes for every slide.
3.  **Builds the PPT**: Uses Python to create a real `.pptx` file with proper formatting (no Markdown, clean layouts).

## Why I built this
To demonstrate **Prompt Engineering** and **Python Automation**:
*   **Strict Output Control**: The AI is prompted to return strict JSON data, ensuring the slides are always structured correctly (Title Slide vs. Content Slides).
*   **Automated Styling**: Instead of using templates, the code programmatically applies colors and fonts based on the AI's suggestions.
*   **Clean Formatting**: Logic is built in to handle text wrapping, font sizing, and alignment automatically.

## Tech Stack
*   **Python**: Core logic.
*   **Streamlit**: Web interface.
*   **Google Gemini API**: LLM for content generation.
*   **python-pptx**: Library for creating PowerPoint files.

## How to Run
1.  Clone the repo.
2.  Install dependencies: `pip install -r requirements.txt`
3.  Run the app: `streamlit run app.py`

---
*Built as a portfolio project for Prompt Engineering & Automation.*

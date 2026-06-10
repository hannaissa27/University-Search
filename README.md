College Tracker
A Python script that auto-generates a formatted Excel comparison sheet for US universities, with admissions data fetched from the Anthropic Claude API in a single batch call.
Features

Fetches admissions and financial-aid data for any list of universities via one Claude API call
Outputs a styled .xlsx with frozen headers, alternating row colors, and conditional color-coding (green/red/yellow) for aid-related columns
Tracks acceptance rates, SAT/ACT ranges, tuition, deadlines (ED/EA/RD), supplemental essay counts, international aid policies, QuestBridge partnership, and CS/AI program rankings
Includes a second "Legend & Notes" sheet explaining color codes and columns
Automatic retry with backoff on rate limits

Requirements

Python 3.8+
An Anthropic API key (console.anthropic.com)

Installation
bashpip install openpyxl anthropic
Setup

Get your API key from the Anthropic Console.
Set it as an environment variable (recommended over pasting into the file):

bash   export ANTHROPIC_API_KEY="your-key-here"

Edit the UNIVERSITIES list in college_tracker.py.

Usage
bashpython college_tracker.py
Output: college_tracker.xlsx
Notes
Data is AI-generated and may contain inaccuracies — verify critical figures (deadlines, tuition, aid policies) against official university sources before relying on them.
License
MIT

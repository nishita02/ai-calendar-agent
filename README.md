# AI Calendar Agent

An AI-powered personal productivity assistant that turns natural language notes into Google Calendar events or Google Tasks. The project was built to reduce the friction of repeatedly opening Google Calendar, choosing event/task settings, and manually entering reminders.

## Overview

I often forget small tasks and schedule-based commitments, so I wanted a lightweight system where I could quickly type what I need to remember and let an automation handle the rest.

The final system uses a Google Form as the input surface, a Google Sheet as the response and audit log, Google Apps Script as the automation layer, Gemini for natural language extraction, Google Calendar for timed events, and Google Tasks for date-only reminders.

## Problem

Manually creating calendar blocks and reminders is repetitive:

- Small reminders should become tasks.
- Time-specific reminders should appear at the exact time.
- Work shifts, study blocks, appointments, and bookings should become calendar events.
- The system should understand natural language instead of forcing a strict form format.

## Solution

The agent reads each form response, extracts structured scheduling information, decides whether the input should become a calendar event or a task, and writes the result back to the sheet.

Example:

```text
book 6-10 Stedman shift Moore Park tomorrow
```

The agent extracts:

- Type: calendar event
- Title: Stedman shift
- Start time: 6 PM
- End time: 10 PM
- Location: Moore Park
- Date: tomorrow

Then it creates the event in Google Calendar and logs the result in the sheet.

## Features

- Natural language input through Google Forms
- AI-based parsing using Gemini
- Rule-based fallback parser if AI parsing fails
- Google Calendar event creation
- Google Tasks creation for date-only reminders
- Timed reminder handling
- Calendar color selection
- Reminder offsets such as 5 minutes, 30 minutes, 1 hour, and 1 day before
- Location extraction for calendar events
- Google Sheet logging for status, parser type, title, start, end, notes, event ID, and task ID
- Error handling and fallback status messages
- No paid database or hosted backend required

## Task vs Event Logic

The agent uses practical rules:

- If the message has a specific time, it creates a Google Calendar event.
- If the message is a booking, shift, meeting, class, appointment, or work block, it creates a Google Calendar event.
- If the message is a simple date-only reminder, it creates a Google Task.

Examples:

```text
remind me to submit the form tomorrow
```

Creates a Google Task.

```text
remind me to call Alex at 6
```

Creates a small Google Calendar event at 6 PM, because exact time matters.

```text
book 2-4 tuition tomorrow
```

Creates a Google Calendar event from 2 PM to 4 PM.

## Tech Stack

- Google Forms: user input
- Google Sheets: response storage and execution log
- Google Apps Script: automation and API orchestration
- Gemini API: natural language extraction
- Google Calendar API / CalendarApp: calendar event creation
- Google Tasks API: task creation
- JavaScript: Apps Script implementation language

## Architecture

```mermaid
flowchart TD
    A["User submits Google Form"] --> B["Response stored in Google Sheet"]
    B --> C["Apps Script form-submit trigger"]
    C --> D["Gemini extracts structured intent"]
    D --> E{"Task or Calendar Event?"}
    E -->|Date-only reminder| F["Create Google Task"]
    E -->|Timed reminder or booking| G["Create Google Calendar Event"]
    F --> H["Write status back to Sheet"]
    G --> H["Write status back to Sheet"]
```

## Data Flow

1. User enters a natural language reminder or booking in the Google Form.
2. Google Forms writes the response into Google Sheets.
3. An Apps Script trigger runs automatically on form submission.
4. The script sends the message to Gemini for structured extraction.
5. The parser returns fields such as type, title, date, start time, end time, location, and notes.
6. The script decides whether to create a Calendar event or Google Task.
7. The result is written back to the sheet for debugging and transparency.

## Example Use Cases

```text
remind me to do laundry tomorrow
```

Creates a Google Task due tomorrow.

```text
remind me to send the email at 5
```

Creates a timed calendar reminder at 5 PM.

```text
book 6-10 Stedman shift Moore Park
```

Creates a calendar event with location set to Moore Park.

```text
block 1 hour for resume work tomorrow
```

Creates a calendar event for resume work.

```text
2-4 tuition
```

Creates a calendar event from 2 PM to 4 PM.

## Setup

### 1. Create the Google Form

Create a Google Form with fields such as:

- What do you want to remember?
- Calendar color
- Reminder timing

Connect the form to a Google Sheet.

### 2. Open Apps Script

From the Google Sheet:

```text
Extensions > Apps Script
```

Add the project code in `Code.gs`.

### 3. Enable Required Services

In Apps Script:

- Enable Google Calendar access.
- Enable Google Tasks advanced service.
- Add required OAuth scopes in `appsscript.json`.

### 4. Add Gemini API Key

Store the Gemini API key in Apps Script Script Properties.

Do not hard-code API keys in the source code.

Recommended property name:

```text
GEMINI_API_KEY
```

### 5. Create Trigger

Create an Apps Script trigger:

- Function: `onFormSubmit`
- Event source: spreadsheet
- Event type: on form submit

### 6. Test the Agent

Submit test inputs through the form and verify:

- Sheet status updates correctly
- Calendar events are created
- Google Tasks are created
- Parser type is logged
- Location, color, and reminder settings are applied where possible

## Privacy and Security

The system processes personal reminder text, dates, times, and possible locations. Since the Gemini API receives the natural language message for parsing, sensitive information should not be submitted unless the user is comfortable sending it to the model provider.

Security choices:

- API keys are stored in Script Properties.
- API keys are not committed to GitHub.
- The Google Sheet acts as a transparent audit log.
- The system only requests the Google permissions required for Calendar, Tasks, Sheets, and external API calls.

## Cost

The project was designed to be low-cost:

- Google Forms, Sheets, Calendar, Tasks, and Apps Script are free for normal personal usage.
- Gemini can be used through Google AI Studio, depending on available free quota and current pricing.
- No separate server or database is required.

## Challenges and Fixes

### WhatsApp Automation Limitation

The original idea was to send reminders through a personal WhatsApp chat. This was difficult because WhatsApp bot automation generally requires the WhatsApp Business Platform and a business setup.

Solution: use Google Forms as a simple input surface that works on phone and desktop.

### Task vs Event Confusion

Google Tasks are good for date-based tasks, but exact time handling is more reliable through Calendar events.

Solution: create Calendar events for exact-time reminders and bookings, while keeping date-only reminders as Google Tasks.

### AI Reliability

LLMs can misread ambiguous messages.

Solution: keep a rule-based fallback parser and log whether the result came from AI or fallback logic.

### Calendar Color Mapping

Google Calendar colors through Apps Script use a limited preset palette, so colors may not look exactly like the form option.

Solution: map user-friendly color names to the closest available CalendarApp event colors.

### Location Extraction

Bookings often include locations inside short natural language text.

Solution: include `location` in the AI extraction schema and pass it into the Calendar event creation options.

## Evaluation

The agent was tested manually with realistic inputs:

- date-only reminders
- exact-time reminders
- calendar bookings
- shifts with location
- color selections
- reminder timing selections
- ambiguous messages

Success was checked by verifying created Calendar events, created Google Tasks, and output rows in the Google Sheet.

## Future Improvements

- Add a mobile-friendly custom web app instead of Google Forms
- Add voice input and transcription
- Add better clarification flow for ambiguous times
- Add recurring events
- Add natural language cancellation or rescheduling
- Add automated test cases for parser outputs
- Add support for multiple calendars
- Add a dashboard for reviewing created tasks and events

## Summary

Built an AI Calendar Agent using Google Apps Script, Gemini, Google Forms, Google Sheets, Google Calendar, and Google Tasks. The system converts natural language reminders and bookings into structured calendar events or tasks, supports location extraction, reminder timing, color mapping, parser fallback logic, and status logging.



# Botly - AI Meeting Bot

## Product Requirements Document (PRD)

---

## 1. Overview

**Botly** is an AI-powered meeting bot that autonomously joins video conferencing meetings (Microsoft Teams, Zoom, Google Meet), captures audio in real-time, transcribes it, and generates structured Minutes of Meeting (MoM) using AI.

## 2. Problem Statement

Manually taking meeting notes is error-prone, distracting, and time-consuming. Participants miss key action items, decisions, and discussion points. There is no reliable way to capture everything said in a meeting and turn it into actionable documentation automatically.

## 3. Goals

- **Phase 1 (MVP):** Bot joins Microsoft Teams meetings, records audio, transcribes it, and saves raw transcription to a file.
- **Phase 2:** AI-generated Minutes of Meeting (MoM) with summaries, action items, and decisions.
- **Phase 3:** Extend support to Zoom and Google Meet.

## 4. Target Users

- Engineering teams
- Project managers
- Any team that runs frequent meetings and needs reliable documentation

## 5. Core Features

### 5.1 Meeting Joining
| Feature | Description |
|---------|-------------|
| Join via link | Bot joins a meeting when given a meeting URL |
| Teams support | First-class support for Microsoft Teams |
| Headless browser | Uses Playwright for browser-based meeting joining |
| Authentication | Handles meeting login/guest join flows |

### 5.2 Audio Capture
| Feature | Description |
|---------|-------------|
| Real-time capture | Captures audio stream from the meeting |
| Audio routing | Uses virtual audio sink (PulseAudio/BlackHole) |
| Chunk-based saving | Saves audio in chunks for streaming transcription |
| Format | WAV/WebM audio format |

### 5.3 Transcription
| Feature | Description |
|---------|-------------|
| Speech-to-text | Converts captured audio to text |
| Engine | OpenAI Whisper (local) or Deepgram API |
| Real-time mode | Near real-time transcription via chunked processing |
| Speaker diarization | Identify who is speaking (Phase 2) |

### 5.4 MoM Generation (Phase 2)
| Feature | Description |
|---------|-------------|
| AI summarization | Generate structured meeting minutes |
| Action items | Extract action items with assignees |
| Key decisions | Highlight decisions made |
| Export | Markdown / PDF / JSON export |

### 5.5 API & Dashboard
| Feature | Description |
|---------|-------------|
| REST API | FastAPI-based API to schedule/manage bots |
| Meeting history | List past meetings with transcriptions |
| Status tracking | Real-time bot status (joining, listening, done) |

## 6. Non-Functional Requirements

- **Latency:** Transcription should be near real-time (<30s delay)
- **Reliability:** Bot should handle meeting disconnects gracefully
- **Storage:** Audio files and transcriptions stored locally (S3 optional later)
- **Security:** Meeting credentials encrypted, audio files access-controlled

## 7. Out of Scope (for now)

- Video recording/processing
- Live meeting chat interaction
- Calendar integration (auto-join)
- Mobile app

# BhashaBridge

**Two People. Two Languages. One Conversation.**

BhashaBridge is a voice-first, static web prototype for everyday Hindi–Bengali conversations. Each person speaks in their own language; the app shows the transcription and translation, then reads the translation aloud.

## Run locally

Requirements: Node.js 18+ and npm.

```sh
npm install
npm run dev
```

Open the local URL Vite prints. Microphone access requires `localhost` or HTTPS and browser permission.

## Features

- Hindi ↔ Bengali conversation using browser speech recognition where available.
- Speech recognition interim text, listening state, stop control, and recoverable permission/network/empty-speech errors.
- MyMemory public translation endpoint, with a small, explicit Hindi–Bengali phrasebook fallback for matching common phrases.
- Spoken translation and replay using the browser SpeechSynthesis API.
- Demo scenario with a customer and shopkeeper. Its preloaded messages are labelled simulated and never presented as live audio or translation.
- Text fallback is shown when Web Speech recognition is unavailable.
- Responsive landing, language selection, conversation, and about sections.
- No account, API key, backend, database, or saved audio.

## Architecture

The React/Vite frontend calls browser `SpeechRecognition` for speech-to-text and `SpeechSynthesis` for playback. `translate()` isolates the provider boundary: it checks exact/keyword phrasebook matches for Hindi–Bengali first, then calls MyMemory for other text and language pairs. The UI labels results `PHRASEBOOK` or `LIVE TRANSLATION`. Replace this function to integrate another provider.

## Limitations and privacy

- Browser speech recognition support and language quality vary. Some browsers send audio to their own speech service; BhashaBridge does not retain recordings.
- MyMemory needs an internet connection and is a public service with rate limits, availability, and quality constraints. It may return awkward translations or fail.
- The phrasebook only recognizes a handful of predefined Hindi–Bengali expressions. It cannot translate arbitrary speech. Unmatched phrases require the online provider.
- Text fallback is only shown if speech recognition is unsupported. Translation still requires the network unless a phrasebook entry matches.
- Voice availability, pronunciation, and Bengali language support vary by device. Playback can be replayed or stopped with device/browser controls.
- Demo conversations are simulated examples; they are not evidence of live recognition or translation.
- Conversation history stays in page memory and disappears when cleared, ended, or the page is closed. No authentication or analytics are included.

## Build and deploy

```sh
npm run build
npm run preview
```

Deploy the generated `dist/` directory as a static site. No environment variables are required.

Vercel CLI (after `npx vercel login`):

```sh
npx vercel --prod
```

Netlify CLI (after `npx netlify login`):

```sh
npx netlify-cli deploy --prod --dir=dist
```

For GitHub Pages, the included workflow builds and publishes `dist/` on pushes to `main`. Create the public repository, then select **Settings → Pages → GitHub Actions** once. No base-path change is needed because Vite emits relative asset paths for this app.

Example GitHub publishing commands (create the public repository on GitHub first):

```sh
git init
git add .
git commit -m "Build BhashaBridge voice conversation prototype"
git branch -M main
git remote add origin https://github.com/YOUR_USERNAME/bhashabridge.git
git push -u origin main
```

See [DEMO_SCRIPT.md](DEMO_SCRIPT.md) and [pitch deck](pitch-deck.pptx).

Regenerate the editable PowerPoint deck with:

```sh
npm run build:deck
```

The bundled Artifact Tool runtime and LibreOffice are not available in this environment, so the deck is provided as an editable PPTX that can be opened in PowerPoint and exported to PDF there.
"# BhashaBridge" 

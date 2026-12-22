import express from 'express';
import path from 'path';
import fs from 'fs';
import { fileURLToPath } from 'url';
import dotenv from 'dotenv';
import { GoogleGenAI } from '@google/genai';

dotenv.config();

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const app = express();
app.use(express.json({ limit: '4mb' }));

const PORT = Number(process.env.PORT) || 3000;
const isProd = process.env.NODE_ENV === 'production';

function getGeminiClient() {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) {
    return null;
  }
  return new GoogleGenAI({
    apiKey,
    httpOptions: { headers: { 'User-Agent': 'aistudio-build' } },
  });
}

function formatAiError(err: unknown): { status: number; message: string } {
  const raw = err instanceof Error ? err.message : String(err);
  if (raw.includes('API_KEY_INVALID') || raw.includes('400')) {
    return {
      status: 400,
      message: 'The AI service rejected the request or API key. Check Settings > Secrets.',
    };
  }
  if (raw.includes('PERMISSION_DENIED') || raw.includes('403')) {
    return {
      status: 403,
      message: 'AI access was denied. Please verify your API key in Settings > Secrets.',
    };
  }
  if (raw.includes('RESOURCE_EXHAUSTED') || raw.includes('429')) {
    return {
      status: 429,
      message: 'AI rate limit reached. Please wait a moment and try again.',
    };
  }
  return {
    status: 500,
    message: 'IDRISI AI Assistant could not complete that request right now.',
  };
}

app.get('/api/health', (_req, res) => {
  res.json({
    ok: true,
    suite: 'IDRISI PACKAGE',
    aiConfigured: Boolean(process.env.GEMINI_API_KEY),
  });
});

app.post('/api/ai/assist', async (req, res) => {
  try {
    const ai = getGeminiClient();
    if (!ai) {
      res.status(503).json({
        error: 'AI Assistant is not configured on this server. Set GEMINI_API_KEY in Settings > Secrets.',
      });
      return;
    }

    const { prompt, context, appType, action } = req.body ?? {};
    if (typeof prompt !== 'string' || !prompt.trim()) {
      res.status(400).json({ error: 'Please enter a prompt or question.' });
      return;
    }

    const safePrompt = prompt.trim().slice(0, 8000);
    const safeContext = typeof context === 'string' ? context.slice(0, 16000) : '';
    const safeApp = typeof appType === 'string' ? appType.slice(0, 32) : 'suite';
    const safeAction = typeof action === 'string' ? action.slice(0, 48) : 'general';

    const systemInstruction = [
      'You are IDRISI AI Assistant, integrated directly inside IDRISI PACKAGE (an office productivity suite with IDRISI SHEET, IDRISI DOC, IDRISI PRESENT, IDRISI DATA, IDRISI PDF, and IDRISI NOTES).',
      `Active application: ${safeApp.toUpperCase()}. Task mode: ${safeAction}.`,
      'Be concise, practical, executive-ready, and accurate.',
      'For spreadsheet formulas, always return valid Excel-compatible formulas starting with "=" (supporting SUM, AVERAGE, COUNT, MIN, MAX, IF, AND, OR, VLOOKUP, XLOOKUP, ROUND, CONCAT) and briefly explain them.',
      'For document writing or text improvement, return clean prose ready to insert directly into the document.',
      'For data analysis, highlight concrete totals, outliers, trends, and next steps.',
      'Do not mention underlying AI models, API keys, or external providers.',
    ].join(' ');

    const combinedInput = safeContext
      ? `USER REQUEST:\n${safePrompt}\n\nACTIVE DOCUMENT CONTEXT:\n${safeContext}`
      : safePrompt;

    const interaction = await ai.interactions.create({
      model: 'gemini-helium',
      input: combinedInput,
      system_instruction: systemInstruction,
      generation_config: { thinking_level: 'low' },
      store: false,
    });

    const text = interaction.output_text?.trim();
    if (!text) {
      res.status(502).json({ error: 'Empty response received from the AI service.' });
      return;
    }

    res.json({ reply: text });
  } catch (err) {
    const formatted = formatAiError(err);
    res.status(formatted.status).json({ error: formatted.message });
  }
});

app.post('/api/ai/generate-slides', async (req, res) => {
  try {
    const ai = getGeminiClient();
    if (!ai) {
      res.status(503).json({
        error: 'AI Assistant is not configured on this server. Set GEMINI_API_KEY in Settings > Secrets.',
      });
      return;
    }

    const { topic, slideCount } = req.body ?? {};
    if (typeof topic !== 'string' || !topic.trim()) {
      res.status(400).json({ error: 'Please provide a presentation topic.' });
      return;
    }

    const count = Math.min(Math.max(Number(slideCount) || 5, 2), 8);
    const interaction = await ai.interactions.create({
      model: 'gemini-helium',
      input: `Create a professional ${count}-slide executive presentation about: "${topic.trim().slice(0, 500)}". Slide 1 should be a title slide.`,
      system_instruction:
        'You generate structured, executive-ready slide decks for IDRISI PRESENT. Keep bullet points sharp and concise (max 12 words each). Include helpful speaker notes.',
      response_format: {
        type: 'text',
        mime_type: 'application/json',
        schema: {
          type: 'object',
          properties: {
            deckTitle: { type: 'string' },
            slides: {
              type: 'array',
              items: {
                type: 'object',
                properties: {
                  title: { type: 'string' },
                  subtitle: { type: 'string' },
                  bullets: {
                    type: 'array',
                    items: { type: 'string' },
                  },
                  notes: { type: 'string' },
                  layout: {
                    type: 'string',
                    enum: ['title', 'content', 'two-column', 'section'],
                  },
                },
                required: ['title', 'subtitle', 'bullets', 'notes', 'layout'],
              },
            },
          },
          required: ['deckTitle', 'slides'],
        },
      },
      store: false,
    });

    const jsonText = interaction.output_text?.trim() || '{}';
    const parsed = JSON.parse(jsonText);
    res.json(parsed);
  } catch (err) {
    const formatted = formatAiError(err);
    res.status(formatted.status).json({ error: formatted.message });
  }
});

async function startServer() {
  if (!isProd) {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(__dirname, 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      const indexFile = path.join(distDir, 'index.html');
      if (fs.existsSync(indexFile)) {
        res.sendFile(indexFile);
      } else {
        res.status(404).send('Build output not found. Run npm run build first.');
      }
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`IDRISI PACKAGE server running at http://localhost:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('Failed to start server:', err);
  process.exit(1);
});

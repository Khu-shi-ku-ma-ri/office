import React, { useState, useRef, useEffect } from 'react';
import { X, Send, Copy, Check, ArrowDownToLine, Loader2, Bot, Trash2 } from 'lucide-react';
import { AppId } from '../types/office';

interface Message {
  id: string;
  role: 'user' | 'assistant' | 'error';
  text: string;
  timestamp: number;
}

interface AIAssistantPanelProps {
  open: boolean;
  onClose: () => void;
  activeApp: AppId;
  activeContext: string;
  onInsertText?: (text: string) => void;
  onGenerateSlides?: (deck: {
    deckTitle: string;
    slides: Array<{ title: string; subtitle: string; bullets: string[]; notes: string; layout: string }>;
  }) => void;
}

const QUICK_PROMPTS: Record<AppId, { label: string; prompt: string; action: string }[]> = {
  home: [
    { label: 'Draft Executive Summary', prompt: 'Write a concise quarterly executive summary template for a leadership meeting.', action: 'writing' },
    { label: 'Explain XLOOKUP vs VLOOKUP', prompt: 'Compare XLOOKUP and VLOOKUP with clear examples I can use in IDRISI SHEET.', action: 'formula' },
    { label: 'Plan a 5-Slide Deck', prompt: 'Outline a persuasive 5-slide product launch presentation structure.', action: 'presentation' },
  ],
  sheet: [
    { label: 'Analyze Active Sheet', prompt: 'Analyze the numbers in this worksheet. Summarize key totals, top performer, and notable variance.', action: 'analysis' },
    { label: 'Suggest Growth Formula', prompt: 'Write an Excel-compatible formula to compute quarter-over-quarter growth and label rows above 15% as Strong.', action: 'formula' },
    { label: 'XLOOKUP Example', prompt: 'Show an XLOOKUP formula that matches the active table structure to look up a region total.', action: 'formula' },
  ],
  doc: [
    { label: 'Summarize Document', prompt: 'Summarize the key points and action items of this document in 4 crisp bullets.', action: 'summarize' },
    { label: 'Improve Clarity & Tone', prompt: 'Rewrite the active document text with clearer, more polished executive tone while keeping facts intact.', action: 'improve' },
    { label: 'Draft Conclusion', prompt: 'Draft a decisive closing recommendation paragraph suitable for this document.', action: 'writing' },
  ],
  present: [
    { label: 'Generate 5-Slide Deck', prompt: 'Create a 5-slide executive presentation on Q4 Performance and Next Year Strategy.', action: 'deck' },
    { label: 'Tighten Slide Copy', prompt: 'Suggest punchier, shorter headline and bullet phrasing for the active presentation.', action: 'improve' },
    { label: 'Write Speaker Notes', prompt: 'Write concise presenter talking points for the current slide deck.', action: 'writing' },
  ],
  data: [
    { label: 'Suggest SQL Query', prompt: 'Write a SQL SELECT query to find top records ordered by value descending using the active table columns.', action: 'sql' },
    { label: 'Analyze Records', prompt: 'Summarize trends, averages, and distribution across the current database table.', action: 'analysis' },
  ],
  pdf: [
    { label: 'Summarize PDF Content', prompt: 'Summarize the extracted text from this PDF into key sections and takeaways.', action: 'summarize' },
    { label: 'Extract Action Items', prompt: 'List concrete action items, dates, or deliverables mentioned in this PDF.', action: 'analysis' },
  ],
  notes: [
    { label: 'Turn Into Action Plan', prompt: 'Organize these notes into prioritized action items with suggested next steps.', action: 'improve' },
    { label: 'Polish Note Prose', prompt: 'Clean up grammar and structure of this note while preserving every detail.', action: 'writing' },
  ],
};

export const AIAssistantPanel: React.FC<AIAssistantPanelProps> = ({
  open,
  onClose,
  activeApp,
  activeContext,
  onInsertText,
  onGenerateSlides,
}) => {
  const [messages, setMessages] = useState<Message[]>([]);
  const [input, setInput] = useState('');
  const [loading, setLoading] = useState(false);
  const [copiedId, setCopiedId] = useState<string | null>(null);
  const [slideTopic, setSlideTopic] = useState('');
  const endRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    endRef.current?.scrollIntoView({ behavior: 'smooth' });
  }, [messages, loading]);

  if (!open) return null;

  const sendPrompt = async (promptText: string, action = 'general') => {
    const trimmed = promptText.trim();
    if (!trimmed || loading) return;

    const userMsg: Message = {
      id: `u_${Date.now()}`,
      role: 'user',
      text: trimmed,
      timestamp: Date.now(),
    };
    setMessages((prev) => [...prev, userMsg]);
    setInput('');
    setLoading(true);

    try {
      const res = await fetch('/api/ai/assist', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          prompt: trimmed,
          context: activeContext,
          appType: activeApp,
          action,
        }),
      });
      const data = await res.json();
      if (!res.ok) {
        throw new Error(data.error || 'Could not reach IDRISI AI Assistant.');
      }
      setMessages((prev) => [
        ...prev,
        {
          id: `a_${Date.now()}`,
          role: 'assistant',
          text: data.reply,
          timestamp: Date.now(),
        },
      ]);
    } catch (err) {
      setMessages((prev) => [
        ...prev,
        {
          id: `e_${Date.now()}`,
          role: 'error',
          text: err instanceof Error ? err.message : 'Request failed. Please try again.',
          timestamp: Date.now(),
        },
      ]);
    } finally {
      setLoading(false);
    }
  };

  const handleBuildDeck = async (topicRaw: string) => {
    const topic = topicRaw.trim();
    if (!topic || loading || !onGenerateSlides) return;
    setLoading(true);
    setMessages((prev) => [
      ...prev,
      { id: `u_${Date.now()}`, role: 'user', text: `Generate presentation deck: ${topic}`, timestamp: Date.now() },
    ]);
    try {
      const res = await fetch('/api/ai/generate-slides', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ topic, slideCount: 5 }),
      });
      const data = await res.json();
      if (!res.ok) {
        throw new Error(data.error || 'Failed to generate slides.');
      }
      onGenerateSlides(data);
      setSlideTopic('');
      setMessages((prev) => [
        ...prev,
        {
          id: `a_${Date.now()}`,
          role: 'assistant',
          text: `Created ${Array.isArray(data.slides) ? data.slides.length : 0} slides for "${data.deckTitle || topic}" directly in IDRISI PRESENT.`,
          timestamp: Date.now(),
        },
      ]);
    } catch (err) {
      setMessages((prev) => [
        ...prev,
        {
          id: `e_${Date.now()}`,
          role: 'error',
          text: err instanceof Error ? err.message : 'Deck generation failed.',
          timestamp: Date.now(),
        },
      ]);
    } finally {
      setLoading(false);
    }
  };

  const handleCopy = async (id: string, text: string) => {
    try {
      await navigator.clipboard.writeText(text);
      setCopiedId(id);
      setTimeout(() => setCopiedId(null), 1500);
    } catch {
      // clipboard blocked
    }
  };

  const quickList = QUICK_PROMPTS[activeApp] || QUICK_PROMPTS.home;

  return (
    <aside
      aria-label="IDRISI AI Assistant"
      className="no-print w-80 lg:w-96 shrink-0 h-full border-l idrisi-border idrisi-surface flex flex-col select-text z-30"
    >
      <div className="h-11 px-3.5 flex items-center justify-between border-b idrisi-border idrisi-chrome">
        <div className="flex items-center gap-2 text-white">
          <Bot className="w-4 h-4 text-[#D4AF37]" />
          <span className="text-sm font-semibold tracking-wide font-display whitespace-nowrap">
            IDRISI Assistant
          </span>
        </div>
        <div className="flex items-center gap-1">
          {messages.length > 0 && (
            <button
              type="button"
              onClick={() => setMessages([])}
              title="Clear conversation"
              className="p-1.5 rounded text-slate-300 hover:text-white hover:bg-white/10 transition-colors"
            >
              <Trash2 className="w-3.5 h-3.5" />
            </button>
          )}
          <button
            type="button"
            onClick={onClose}
            title="Close Assistant"
            className="p-1.5 rounded text-slate-300 hover:text-white hover:bg-white/10 transition-colors"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
      </div>

      <div className="px-3.5 py-2 border-b idrisi-border text-xs idrisi-muted flex items-center justify-between">
        <span>Active context: {activeApp === 'home' ? 'Suite Home' : `IDRISI ${activeApp.toUpperCase()}`}</span>
        <span className="tabular-nums">{activeContext ? `${Math.min(activeContext.length, 16000)} chars` : 'No selection'}</span>
      </div>

      {activeApp === 'present' && onGenerateSlides && (
        <div className="p-3 border-b idrisi-border idrisi-surface-alt space-y-2">
          <label className="block text-xs font-medium">Generate full slide deck</label>
          <div className="flex gap-1.5">
            <input
              type="text"
              value={slideTopic}
              onChange={(e) => setSlideTopic(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter') handleBuildDeck(slideTopic);
              }}
              placeholder="e.g. Q4 Board Strategy"
              className="flex-1 min-w-0 px-2.5 py-1.5 text-xs rounded border idrisi-border idrisi-surface focus:outline-none focus:ring-1 focus:ring-[#D4AF37]"
            />
            <button
              type="button"
              disabled={loading || !slideTopic.trim()}
              onClick={() => handleBuildDeck(slideTopic)}
              className="px-2.5 py-1.5 text-xs font-semibold rounded idrisi-accent-bg disabled:opacity-50 whitespace-nowrap shrink-0"
            >
              Build
            </button>
          </div>
        </div>
      )}

      <div className="flex-1 overflow-y-auto p-3.5 space-y-3">
        {messages.length === 0 && (
          <div className="space-y-3">
            <p className="text-xs leading-relaxed idrisi-muted">
              Ask for writing edits, document summaries, spreadsheet formulas, SQL queries, or presentation outlines.
            </p>
            <div className="space-y-1.5">
              {quickList.map((item) => (
                <button
                  key={item.label}
                  type="button"
                  onClick={() =>
                    item.action === 'deck' && onGenerateSlides
                      ? handleBuildDeck(item.prompt)
                      : sendPrompt(item.prompt, item.action)
                  }
                  className="w-full text-left px-3 py-2 rounded border idrisi-border hover:border-[#D4AF37]/60 idrisi-surface-alt text-xs font-medium transition-colors"
                >
                  {item.label}
                </button>
              ))}
            </div>
          </div>
        )}

        {messages.map((msg) => (
          <div
            key={msg.id}
            className={`rounded-md px-3 py-2.5 text-xs leading-relaxed whitespace-pre-wrap break-words ${
              msg.role === 'user'
                ? 'idrisi-accent-soft border border-[#D4AF37]/30 ml-5'
                : msg.role === 'error'
                ? 'bg-red-500/10 border border-red-500/40 text-red-400'
                : 'idrisi-surface-alt border idrisi-border mr-2'
            }`}
          >
            {msg.text}
            {msg.role === 'assistant' && (
              <div className="mt-2 pt-2 border-t idrisi-border flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => handleCopy(msg.id, msg.text)}
                  className="inline-flex items-center gap-1 text-[11px] idrisi-muted hover:text-[#D4AF37] transition-colors"
                >
                  {copiedId === msg.id ? <Check className="w-3 h-3" /> : <Copy className="w-3 h-3" />}
                  {copiedId === msg.id ? 'Copied' : 'Copy'}
                </button>
                {onInsertText && (
                  <button
                    type="button"
                    onClick={() => onInsertText(msg.text)}
                    className="inline-flex items-center gap-1 text-[11px] font-medium idrisi-accent-text hover:underline"
                  >
                    <ArrowDownToLine className="w-3 h-3" />
                    Insert into app
                  </button>
                )}
              </div>
            )}
          </div>
        ))}

        {loading && (
          <div className="flex items-center gap-2 text-xs idrisi-muted px-2 py-1">
            <Loader2 className="w-3.5 h-3.5 animate-spin text-[#D4AF37]" />
            <span>Working on your request...</span>
          </div>
        )}
        <div ref={endRef} />
      </div>

      <form
        onSubmit={(e) => {
          e.preventDefault();
          sendPrompt(input);
        }}
        className="p-3 border-t idrisi-border space-y-2"
      >
        <div className="flex gap-1.5 items-end">
          <textarea
            value={input}
            onChange={(e) => setInput(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter' && !e.shiftKey) {
                e.preventDefault();
                sendPrompt(input);
              }
            }}
            rows={2}
            placeholder="Ask IDRISI Assistant..."
            className="flex-1 min-w-0 resize-none px-2.5 py-2 text-xs rounded border idrisi-border idrisi-surface focus:outline-none focus:ring-1 focus:ring-[#D4AF37]"
          />
          <button
            type="submit"
            disabled={loading || !input.trim()}
            aria-label="Send message"
            className="p-2.5 rounded idrisi-accent-bg disabled:opacity-40 transition-opacity shrink-0"
          >
            <Send className="w-4 h-4" />
          </button>
        </div>
      </form>
    </aside>
  );
};

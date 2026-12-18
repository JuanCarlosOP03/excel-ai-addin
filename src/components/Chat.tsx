import { forwardRef, useEffect, useImperativeHandle, useMemo, useRef, useState } from 'react';
import {
  Button,
  Popover,
  PopoverSurface,
  PopoverTrigger,
  ProgressBar,
  Textarea,
  makeStyles,
  mergeClasses,
  tokens,
} from '@fluentui/react-components';
import { MAX_FAVORITES, applyFavorite, loadSettings, saveSettings, activeModelLabel, type AppSettings } from '../utils/storage';
import {
  clearChatSessions,
  debounce,
  deleteChatSession,
  getWorkbookId,
  kvDelete,
  kvGet,
  kvSet,
  listChatSessions,
  loadArchivedChat,
  upsertChatSession,
  type ChatSession,
} from '../utils/persistence';
import { runAgentLoop, type AgentEvent, type ApprovalDecision, type ApprovalRequest } from '../agent/agentLoop';
import {
  canUndo,
  cleanupOrphanBackups,
  getSelectedRangeAddress,
  initUndo,
  selectReference,
  undoLastGroup,
  type UndoStep,
} from '../agent/excel';
import { readAttachment, type Attachment } from '../agent/attachments';
import { compactHistory, estimateTokens, getContextBudget, stripBinaryContent, trimOldContent } from '../agent/context';
import type { ChatMessage, TokenUsage } from '../agent/llmClient';
import { findSkill, getSkills, type Skill } from '../agent/skills';
import { HistoryPanel } from './HistoryPanel';
import { Markdown } from './Markdown';
import { ChangesCard, ToolCard } from './ToolCard';
import { AcceptAllButton, AttachButton, EffortMenu, ModelMenu, SkillsMenu } from './ComposerControls';
import { ArrowMinimize20Regular, ArrowUndo20Regular, ArrowUp24Filled, Stop24Filled } from '@fluentui/react-icons';
import type { ChangesItem, ChatItem, ToolItem } from './chatTypes';

const useStyles = makeStyles({
  container: {
    display: 'flex',
    flexDirection: 'column',
    height: '100%',
    padding: '12px',
    boxSizing: 'border-box',
    gap: '8px',
  },
  history: {
    flex: 1,
    overflowY: 'auto',
    display: 'flex',
    flexDirection: 'column',
    gap: '8px',
  },
  empty: {
    color: tokens.colorNeutralForeground3,
    fontSize: tokens.fontSizeBase200,
    lineHeight: tokens.lineHeightBase300,
  },
  bubble: {
    padding: '8px 12px',
    borderRadius: tokens.borderRadiusLarge,
    maxWidth: '92%',
    wordBreak: 'break-word',
    fontSize: tokens.fontSizeBase300,
  },
  user: {
    alignSelf: 'flex-end',
    whiteSpace: 'pre-wrap',
    backgroundColor: tokens.colorBrandBackground,
    color: tokens.colorNeutralForegroundOnBrand,
  },
  userAttachments: {
    fontSize: tokens.fontSizeBase200,
    opacity: 0.85,
    marginTop: '4px',
  },
  assistant: {
    alignSelf: 'flex-start',
    backgroundColor: tokens.colorNeutralBackground3,
    color: tokens.colorNeutralForeground1,
  },
  error: {
    alignSelf: 'stretch',
    whiteSpace: 'pre-wrap',
    backgroundColor: tokens.colorPaletteRedBackground1,
    color: tokens.colorPaletteRedForeground1,
    maxWidth: '100%',
  },
  info: {
    alignSelf: 'center',
    textAlign: 'center',
    color: tokens.colorNeutralForeground3,
    fontSize: tokens.fontSizeBase200,
  },
  actions: {
    display: 'flex',
    alignItems: 'center',
    flexWrap: 'wrap',
    gap: '6px',
  },
  contextButton: {
    display: 'inline-flex',
    alignItems: 'center',
    gap: '6px',
    padding: '3px 8px',
    borderRadius: tokens.borderRadiusMedium,
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    backgroundColor: tokens.colorNeutralBackground2,
    color: tokens.colorNeutralForeground2,
    fontSize: tokens.fontSizeBase100,
    fontVariantNumeric: 'tabular-nums',
    cursor: 'pointer',
    ':hover': {
      backgroundColor: tokens.colorNeutralBackground3,
    },
  },
  contextBarTrack: {
    width: '44px',
    height: '5px',
    borderRadius: tokens.borderRadiusCircular,
    backgroundColor: tokens.colorNeutralBackground4,
    overflow: 'hidden',
    flexShrink: 0,
  },
  contextBarFill: {
    display: 'block',
    height: '100%',
    borderRadius: tokens.borderRadiusCircular,
    backgroundColor: tokens.colorBrandBackground,
    transitionProperty: 'width',
    transitionDuration: '150ms',
  },
  contextBarWarn: {
    backgroundColor: tokens.colorPaletteDarkOrangeForeground1,
  },
  contextBarHigh: {
    backgroundColor: tokens.colorPaletteRedForeground1,
  },
  contextLabel: {
    whiteSpace: 'nowrap',
  },
  contextPopover: {
    display: 'flex',
    flexDirection: 'column',
    gap: '6px',
    minWidth: '220px',
    maxWidth: '280px',
    fontSize: tokens.fontSizeBase200,
  },
  contextPopoverTitle: {
    fontWeight: tokens.fontWeightSemibold,
    fontSize: tokens.fontSizeBase300,
  },
  contextRow: {
    display: 'flex',
    justifyContent: 'space-between',
    gap: '12px',
    fontVariantNumeric: 'tabular-nums',
  },
  contextHint: {
    color: tokens.colorNeutralForeground3,
    fontSize: tokens.fontSizeBase100,
    lineHeight: tokens.lineHeightBase200,
  },
  contextPopoverActions: {
    display: 'flex',
    justifyContent: 'flex-end',
    gap: '6px',
    paddingTop: '4px',
  },
  composer: {
    display: 'flex',
    flexDirection: 'column',
    border: `1px solid ${tokens.colorNeutralStroke1}`,
    borderRadius: tokens.borderRadiusXLarge,
    backgroundColor: tokens.colorNeutralBackground1,
    overflow: 'hidden',
  },
  chipRow: {
    display: 'flex',
    flexWrap: 'wrap',
    gap: '4px',
    padding: '6px 8px 0',
  },
  chip: {
    display: 'flex',
    alignItems: 'center',
    gap: '2px',
    maxWidth: '100%',
    padding: '0 2px 0 8px',
    borderRadius: tokens.borderRadiusMedium,
    backgroundColor: tokens.colorNeutralBackground3,
    fontSize: tokens.fontSizeBase200,
    color: tokens.colorNeutralForeground2,
  },
  chipLabel: {
    overflow: 'hidden',
    textOverflow: 'ellipsis',
    whiteSpace: 'nowrap',
  },
  warning: {
    padding: '4px 10px 0',
    fontSize: tokens.fontSizeBase200,
    color: tokens.colorPaletteDarkOrangeForeground1,
  },
  selectionChip: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'space-between',
    gap: '8px',
    padding: '4px 4px 4px 12px',
    backgroundColor: tokens.colorNeutralBackground3,
    borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
    fontSize: tokens.fontSizeBase200,
    color: tokens.colorNeutralForeground2,
  },
  input: {
    display: 'flex',
    width: '100%',
    maxWidth: '100%',
    padding: '8px 8px 2px',
  },
  toolbar: {
    display: 'flex',
    alignItems: 'center',
    flexWrap: 'wrap',
    gap: '4px',
    padding: '2px 8px 8px',
  },
  spacer: {
    flex: 1,
  },
  sendButton: {
    minWidth: '32px',
  },
  hiddenInput: {
    display: 'none',
  },
  activity: {
    display: 'flex',
    flexDirection: 'column',
    gap: '4px',
    padding: '6px 10px',
    borderRadius: tokens.borderRadiusLarge,
    backgroundColor: tokens.colorBrandBackground2,
    color: tokens.colorBrandForeground2,
    fontSize: tokens.fontSizeBase200,
  },
  activityAwaiting: {
    backgroundColor: tokens.colorPaletteMarigoldBackground1,
    color: tokens.colorPaletteMarigoldForeground2,
  },
  activityLine: {
    display: 'flex',
    alignItems: 'center',
    gap: '6px',
  },
  activityText: {
    flex: 1,
    overflow: 'hidden',
    textOverflow: 'ellipsis',
    whiteSpace: 'nowrap',
  },
  pulse: {
    width: '8px',
    height: '8px',
    borderRadius: '50%',
    flexShrink: 0,
    backgroundColor: 'currentColor',
    animationName: {
      '0%': { opacity: 1, transform: 'scale(1)' },
      '50%': { opacity: 0.3, transform: 'scale(0.7)' },
      '100%': { opacity: 1, transform: 'scale(1)' },
    },
    animationDuration: '1.2s',
    animationIterationCount: 'infinite',
  },
  elapsed: {
    fontVariantNumeric: 'tabular-nums',
    opacity: 0.8,
  },
  thinking: {
    alignSelf: 'stretch',
    fontSize: tokens.fontSizeBase200,
    color: tokens.colorNeutralForeground3,
    '& summary': { cursor: 'pointer' },
  },
  thinkingText: {
    whiteSpace: 'pre-wrap',
    maxHeight: '200px',
    overflowY: 'auto',
    margin: '4px 0 0',
    paddingLeft: '8px',
    borderLeft: `2px solid ${tokens.colorNeutralStroke2}`,
  },
});

/** Splits leading "/skill" commands off the message: "/dashboard sales by region". */
const parseSkillCommands = (text: string, settings: AppSettings): { text: string; skills: Skill[] } => {
  const skills: Skill[] = [];
  let rest = text;
  for (let match = /^\/(\S+)\s*/.exec(rest); match; match = /^\/(\S+)\s*/.exec(rest)) {
    const skill = findSkill(settings, match[1]);
    if (!skill) break;
    if (!skills.includes(skill)) skills.push(skill);
    rest = rest.slice(match[0].length);
  }
  return { text: rest.trim() || text, skills };
};

interface StoredChat {
  sessionId?: string;
  items: ChatItem[];
  history: ChatMessage[];
  lastPromptTokens?: number | null;
}

const ATTACH_ACCEPT = '.csv,.tsv,.txt,.json,.md,.pdf,image/*';

const saveChat = debounce(({ key, chat, session }: { key: string; chat: StoredChat; session?: ChatSession }) => {
  if (chat.items.length === 0) {
    void kvDelete(`chat:${key}`);
    return;
  }
  void kvSet(`chat:${key}`, chat);
  if (session) void upsertChatSession(key, session, chat);
});

let lastItemId = 0;
const newId = () => `${Date.now().toString(36)}-${++lastItemId}`;
const newSessionId = () => `${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;

const shortTokens = (n: number) => (n >= 1000 ? `${(n / 1000).toFixed(1)}k` : String(n));

const buildSessionMeta = (
  id: string,
  items: ChatItem[],
  history: ChatMessage[],
  lastPromptTokens: number | null
): ChatSession => {
  const title = items.find(i => i.kind === 'user')?.text ?? 'Chat';
  const lastText = [...items].reverse().find(i => i.kind === 'assistant' || i.kind === 'user');
  const preview =
    lastText && (lastText.kind === 'assistant' || lastText.kind === 'user')
      ? lastText.text.replace(/\s+/g, ' ').trim().slice(0, 120)
      : undefined;
  const messageCount = items.filter(i => i.kind === 'user' || i.kind === 'assistant').length;
  const tokens = lastPromptTokens ?? estimateTokens(trimOldContent(history));
  return { id, title, updatedAt: Date.now(), messageCount, preview, tokens };
};

/** "12.3k tokens in · 9.8k cached (80%) · 1.2k out" */
const describeUsage = (usage: TokenUsage) => {
  const parts: string[] = [];
  if (usage.promptTokens) parts.push(`${shortTokens(usage.promptTokens)} tokens in`);
  if (usage.cachedTokens) {
    const share = usage.promptTokens ? ` (${Math.round((usage.cachedTokens / usage.promptTokens) * 100)}% cached)` : ' (cached)';
    parts.push(`${shortTokens(usage.cachedTokens)}${share}`);
  }
  if (usage.completionTokens) parts.push(`${shortTokens(usage.completionTokens)} out`);
  return parts.join(' · ');
};

const formatElapsed = (ms: number) => {
  const seconds = Math.max(0, Math.floor(ms / 1000));
  return seconds < 60 ? `${seconds}s` : `${Math.floor(seconds / 60)}m ${String(seconds % 60).padStart(2, '0')}s`;
};

const errorText = (e: unknown) => (e instanceof Error ? e.message : String(e));

/** Items restored from storage can't still be running. */
const settleItems = (items: ChatItem[]): ChatItem[] =>
  items.map(item => {
    if ((item.kind === 'assistant' || item.kind === 'thinking') && item.streaming) return { ...item, streaming: false };
    if (item.kind === 'tool' && (item.status === 'running' || item.status === 'awaiting_approval')) {
      return { ...item, status: 'error', detail: 'Not executed.', args: undefined, preview: undefined };
    }
    return item;
  });

interface ChatProps {
  onOpenSettings: () => void;
}

/** Header controls (history, new chat, transcript) that live above the chat. */
export interface ChatHandle {
  newChat: () => void;
  downloadTranscript: () => void;
  listHistory: () => Promise<ChatSession[]>;
  openChat: (sessionId: string) => void;
  toggleHistory: () => void;
}

export const Chat = forwardRef<ChatHandle, ChatProps>(({ onOpenSettings }, ref) => {
  const styles = useStyles();
  const [settings, setSettings] = useState<AppSettings>(loadSettings);
  const [selectedSkills, setSelectedSkills] = useState<string[]>([]);
  // What the agent is doing right now, shown in the activity bar while it runs.
  const [activity, setActivity] = useState('');
  const [startedAt, setStartedAt] = useState(0);
  const [now, setNow] = useState(0);
  const [input, setInput] = useState('');
  const [items, setItems] = useState<ChatItem[]>([]);
  const [isRunning, setIsRunning] = useState(false);
  const [status, setStatus] = useState('');
  const [undoAvailable, setUndoAvailable] = useState(false);
  const [attachments, setAttachments] = useState<Attachment[]>([]);
  // Sheet-qualified address of the current selection, shown above the input and given to the agent.
  const [selection, setSelection] = useState<string | null>(null);
  const [selectionDismissed, setSelectionDismissed] = useState(false);
  const [lastPromptTokens, setLastPromptTokens] = useState<number | null>(null);
  const [historyVersion, setHistoryVersion] = useState(0);
  const [historyOpen, setHistoryOpen] = useState(false);
  const [sessions, setSessions] = useState<ChatSession[]>([]);
  // Conversation in API format, including tool calls and results. Kept apart from the
  // displayed items so UI-only messages never reach the model.
  const historyRef = useRef<ChatMessage[]>([]);
  const sessionIdRef = useRef<string>(newSessionId());
  const abortRef = useRef<AbortController | null>(null);
  const approvalsRef = useRef(new Map<string, (decision: ApprovalDecision) => void>());
  const bottomRef = useRef<HTMLDivElement>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const storageKeyRef = useRef<string | null>(null);

  // Restore this workbook's conversation and undo history.
  useEffect(() => {
    let active = true;
    void (async () => {
      const id = await getWorkbookId();
      const [chat, undo, savedSessions] = await Promise.all([
        kvGet<StoredChat>(`chat:${id}`),
        kvGet<UndoStep[][]>(`undo:${id}`),
        listChatSessions(id),
      ]);
      if (!active) return;
      storageKeyRef.current = id;
      setSessions(savedSessions);
      if (chat) {
        sessionIdRef.current = chat.sessionId ?? newSessionId();
        historyRef.current = chat.history ?? [];
        setLastPromptTokens(typeof chat.lastPromptTokens === 'number' ? chat.lastPromptTokens : null);
        setItems(settleItems(chat.items ?? []));
        setHistoryVersion(v => v + 1);
      }
      initUndo(undo ?? [], stack => void kvSet(`undo:${id}`, stack));
      setUndoAvailable(canUndo());
      if (typeof Excel !== 'undefined') void cleanupOrphanBackups();
    })();
    return () => {
      active = false;
    };
  }, []);

  useEffect(() => {
    // Nothing is saved until the stored conversation has been restored.
    const key = storageKeyRef.current;
    if (!key) return;
    const cleanHistory = stripBinaryContent(historyRef.current);
    const hasContent = items.some(i => i.kind !== 'info');
    const chat: StoredChat = {
      sessionId: sessionIdRef.current,
      items,
      history: cleanHistory,
      lastPromptTokens,
    };
    const session = hasContent ? buildSessionMeta(sessionIdRef.current, items, cleanHistory, lastPromptTokens) : undefined;
    saveChat({ key, chat, session });
  }, [items, lastPromptTokens, historyVersion]);

  useEffect(() => {
    bottomRef.current?.scrollIntoView({ block: 'end' });
  }, [items, status]);

  useEffect(() => {
    // Not running inside Excel (e.g. the page opened in a regular browser).
    if (!Office.context?.document) return;
    let active = true;
    const refresh = () => {
      getSelectedRangeAddress()
        .then(address => {
          if (!active) return;
          setSelection(address);
          // A new selection brings the chip back after it was dismissed.
          setSelectionDismissed(false);
        })
        .catch(e => console.error('Failed to read the selection', e));
    };
    refresh();
    Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, refresh);
    return () => {
      active = false;
      Office.context.document.removeHandlerAsync(Office.EventType.DocumentSelectionChanged, { handler: refresh });
    };
  }, []);

  // Ticks once per second while running so the elapsed time shows the agent is alive.
  useEffect(() => {
    if (!isRunning) return;
    const timer = setInterval(() => setNow(Date.now()), 1000);
    return () => clearInterval(timer);
  }, [isRunning]);

  const addItem = (item: ChatItem) => setItems(prev => [...prev, item]);
  const updateItem = (id: string | undefined | null, patch: Partial<ChatItem>) =>
    setItems(prev => prev.map(item => (item.id === id ? ({ ...item, ...patch } as ChatItem) : item)));

  const goToCell = (reference: string) => {
    selectReference(reference).catch(e => addItem({ kind: 'error', id: newId(), text: `Couldn't go to ${reference}: ${errorText(e)}` }));
  };

  const addFiles = async (files: File[]) => {
    for (const file of files) {
      try {
        const attachment = await readAttachment(file);
        setAttachments(prev => [...prev, attachment]);
      } catch (e) {
        addItem({ kind: 'error', id: newId(), text: `Couldn't attach ${file.name || 'the file'}: ${errorText(e)}` });
      }
    }
  };

  const updateSettings = (next: AppSettings) => {
    setSettings(next);
    saveSettings(next);
  };

  const addCurrentToFavorites = () => {
    const config = settings.providers[settings.provider];
    if (settings.favorites.length >= MAX_FAVORITES || !config.model) return;
    updateSettings({
      ...settings,
      favorites: [...settings.favorites, { provider: settings.provider, model: config.model, label: activeModelLabel(settings), modelInfo: config.modelInfo }],
    });
  };

  const handleSend = async () => {
    const raw = input.trim();
    if (!raw || isRunning) return;
    const command = parseSkillCommands(raw, settings);
    const text = command.text;
    const skills = [...new Map([
      ...selectedSkills.flatMap(id => findSkill(settings, id) ?? []),
      ...command.skills,
    ].map(s => [s.id, s])).values()];
    const sentAttachments = attachments;
    setInput('');
    setAttachments([]);
    setSelectedSkills([]);
    addItem({
      kind: 'user',
      id: newId(),
      text,
      ...(sentAttachments.length ? { attachments: sentAttachments.map(a => a.name) } : {}),
      ...(skills.length ? { skills: skills.map(s => s.name) } : {}),
    });
    setIsRunning(true);
    setActivity('Reading the workbook…');
    setStartedAt(Date.now());
    setNow(Date.now());

    const controller = new AbortController();
    abortRef.current = controller;
    // Providers may reuse tool call ids across runs, so they are mapped to item ids per run.
    const toolItems = new Map<string, string>();
    const toolInfo = new Map<string, { summary: string; mutating: boolean }>();
    const changes: ChangesItem['entries'] = [];
    let streamingId: string | null = null;
    let thinkingId: string | null = null;

    const onEvent = (event: AgentEvent) => {
      if (event.type !== 'status') setStatus('');
      // Any output other than more reasoning ends the current thinking block.
      if (event.type !== 'reasoning_delta' && event.type !== 'status' && thinkingId) {
        updateItem(thinkingId, { streaming: false });
        thinkingId = null;
      }
      if (event.type === 'reasoning_delta') setActivity('Thinking…');
      if (event.type === 'assistant_delta') setActivity('Writing the answer…');
      if (event.type === 'tool_call') setActivity(`${event.summary}…`);
      if (event.type === 'tool_result') setActivity('Thinking about the next step…');
      switch (event.type) {
        case 'reasoning_delta':
          if (thinkingId) {
            const id = thinkingId;
            setItems(prev => prev.map(item => (item.id === id && item.kind === 'thinking' ? { ...item, text: item.text + event.delta } : item)));
          } else {
            thinkingId = newId();
            addItem({ kind: 'thinking', id: thinkingId, text: event.delta, streaming: true });
          }
          break;
        case 'assistant_delta':
          if (streamingId) {
            const id = streamingId;
            setItems(prev => prev.map(item => (item.id === id && item.kind === 'assistant' ? { ...item, text: item.text + event.delta } : item)));
          } else {
            streamingId = newId();
            addItem({ kind: 'assistant', id: streamingId, text: event.delta, streaming: true });
          }
          break;
        case 'assistant_text':
          if (streamingId) updateItem(streamingId, { text: event.text, streaming: false });
          else addItem({ kind: 'assistant', id: newId(), text: event.text });
          streamingId = null;
          break;
        case 'tool_call': {
          const id = newId();
          toolItems.set(event.callId, id);
          toolInfo.set(event.callId, { summary: event.summary, mutating: event.mutating });
          addItem({ kind: 'tool', id, name: event.name, summary: event.summary, status: 'running', mutating: event.mutating });
          break;
        }
        case 'tool_result': {
          updateItem(toolItems.get(event.callId), { status: event.status, detail: event.detail || undefined, location: event.location, args: undefined, preview: undefined });
          const info = toolInfo.get(event.callId);
          if (event.status === 'ok' && info?.mutating) changes.push({ summary: info.summary, location: event.location });
          break;
        }
        case 'status':
          setStatus(event.text);
          break;
        case 'info':
          addItem({ kind: 'info', id: newId(), text: event.text });
          break;
        case 'usage':
          if (typeof event.lastPromptTokens === 'number') setLastPromptTokens(event.lastPromptTokens);
          addItem({ kind: 'info', id: newId(), text: describeUsage(event.usage) });
          break;
      }
    };

    const requestApproval = (request: ApprovalRequest) =>
      new Promise<ApprovalDecision>(resolve => {
        const id = toolItems.get(request.callId) ?? newId();
        updateItem(id, { status: 'awaiting_approval', args: request.args, preview: request.preview, irreversible: request.irreversible } as Partial<ToolItem>);
        setActivity('Waiting for your approval…');
        approvalsRef.current.set(id, resolve);
      });

    try {
      const result = await runAgentLoop({
        settings,
        history: historyRef.current,
        userInput: text,
        attachments: sentAttachments,
        skills,
        includeSelection: !selectionDismissed,
        onEvent,
        requestApproval,
        signal: controller.signal,
      });
      historyRef.current = result.history;
      setHistoryVersion(v => v + 1);
      if (changes.length > 1) addItem({ kind: 'changes', id: newId(), entries: changes });
      if (result.status === 'error') addItem({ kind: 'error', id: newId(), text: result.error ?? 'Unknown error' });
      if (result.status === 'aborted') addItem({ kind: 'info', id: newId(), text: 'Stopped.' });
    } finally {
      setItems(prev => settleItems(prev));
      approvalsRef.current.clear();
      abortRef.current = null;
      setStatus('');
      setIsRunning(false);
      setUndoAvailable(canUndo());
    }
  };

  const decide = (id: string, decision: ApprovalDecision) => {
    const resolve = approvalsRef.current.get(id);
    if (!resolve) return;
    approvalsRef.current.delete(id);
    updateItem(id, { status: decision === 'reject' ? 'rejected' : 'running' });
    setActivity(decision === 'reject' ? 'Thinking about the next step…' : 'Applying the change…');
    resolve(decision);
  };

  const handleStop = () => {
    abortRef.current?.abort();
    approvalsRef.current.forEach(resolve => resolve('reject'));
    approvalsRef.current.clear();
  };

  const handleUndo = async () => {
    try {
      await undoLastGroup();
      historyRef.current = [
        ...historyRef.current,
        { role: 'user', content: '[Note: the user undid the most recent set of workbook changes you made.]' },
        { role: 'assistant', content: 'Noted: those changes were undone.' },
      ];
      setHistoryVersion(v => v + 1);
      addItem({ kind: 'info', id: newId(), text: 'Last AI changes undone.' });
    } catch (e) {
      addItem({ kind: 'error', id: newId(), text: `Undo failed: ${errorText(e)}` });
    } finally {
      setUndoAvailable(canUndo());
    }
  };

  const handleCompact = async () => {
    if (isRunning || historyRef.current.length === 0) return;
    setIsRunning(true);
    setActivity('Compacting conversation…');
    setStartedAt(Date.now());
    setNow(Date.now());
    const controller = new AbortController();
    abortRef.current = controller;
    try {
      const result = await compactHistory(settings, historyRef.current, controller.signal);
      if (!result.compacted) {
        addItem({ kind: 'info', id: newId(), text: 'Conversation is already compact.' });
        return;
      }
      historyRef.current = result.history;
      setHistoryVersion(v => v + 1);
      setLastPromptTokens(prev =>
        prev === null ? null : Math.max(0, prev - result.beforeTokens) + result.afterTokens
      );
      addItem({
        kind: 'info',
        id: newId(),
        text: `Compacted conversation: ~${shortTokens(result.beforeTokens)} → ~${shortTokens(result.afterTokens)} tokens.`,
      });
    } catch (e) {
      if (controller.signal.aborted || (e instanceof DOMException && e.name === 'AbortError')) {
        addItem({ kind: 'info', id: newId(), text: 'Stopped.' });
      } else {
        addItem({ kind: 'error', id: newId(), text: `Couldn't compact conversation: ${errorText(e)}` });
      }
    } finally {
      abortRef.current = null;
      setStatus('');
      setIsRunning(false);
    }
  };

  /** Saves the current chat into the session archive and starts an empty one. */
  const newChat = async () => {
    if (isRunning) return;
    const workbookId = storageKeyRef.current;
    if (workbookId && items.some(i => i.kind !== 'info')) {
      const cleanHistory = stripBinaryContent(historyRef.current);
      const settled = settleItems(items);
      const chat: StoredChat = { sessionId: sessionIdRef.current, items: settled, history: cleanHistory, lastPromptTokens };
      const meta = buildSessionMeta(sessionIdRef.current, settled, cleanHistory, lastPromptTokens);
      try {
        setSessions(await upsertChatSession(workbookId, meta, chat));
      } catch (e) {
        console.error('Failed to archive the chat', e);
      }
    }
    sessionIdRef.current = newSessionId();
    historyRef.current = [];
    setLastPromptTokens(null);
    setItems([]);
    setSelectedSkills([]);
    setHistoryOpen(false);
    setHistoryVersion(v => v + 1);
    if (workbookId) void kvDelete(`chat:${workbookId}`);
  };

  /** Replaces the current chat with an archived one (saving the current chat under its own id first). */
  const openChat = async (sessionId: string) => {
    if (isRunning) return;
    if (sessionId === sessionIdRef.current) {
      setHistoryOpen(false);
      return;
    }
    const workbookId = storageKeyRef.current;
    if (!workbookId) return;
    const archived = await loadArchivedChat<StoredChat>(workbookId, sessionId);
    if (!archived) return;
    if (items.some(i => i.kind !== 'info')) {
      const cleanHistory = stripBinaryContent(historyRef.current);
      const settled = settleItems(items);
      const chat: StoredChat = { sessionId: sessionIdRef.current, items: settled, history: cleanHistory, lastPromptTokens };
      const meta = buildSessionMeta(sessionIdRef.current, settled, cleanHistory, lastPromptTokens);
      setSessions(await upsertChatSession(workbookId, meta, chat));
    }
    sessionIdRef.current = archived.sessionId ?? sessionId;
    historyRef.current = archived.history ?? [];
    setLastPromptTokens(typeof archived.lastPromptTokens === 'number' ? archived.lastPromptTokens : null);
    setItems(settleItems(archived.items ?? []));
    setHistoryOpen(false);
    setHistoryVersion(v => v + 1);
    void kvSet(`chat:${workbookId}`, { ...archived, sessionId: sessionIdRef.current });
    setUndoAvailable(canUndo());
  };

  const deleteChat = async (sessionId: string) => {
    if (isRunning) return;
    const workbookId = storageKeyRef.current;
    if (!workbookId) return;
    setSessions(await deleteChatSession(workbookId, sessionId));
    if (sessionId === sessionIdRef.current) {
      sessionIdRef.current = newSessionId();
      historyRef.current = [];
      setLastPromptTokens(null);
      setItems([]);
      setSelectedSkills([]);
      setHistoryVersion(v => v + 1);
      void kvDelete(`chat:${workbookId}`);
    }
  };

  const clearHistory = async () => {
    if (isRunning) return;
    const workbookId = storageKeyRef.current;
    if (!workbookId) return;
    await clearChatSessions(workbookId);
    setSessions([]);
    sessionIdRef.current = newSessionId();
    historyRef.current = [];
    setLastPromptTokens(null);
    setItems([]);
    setSelectedSkills([]);
    setHistoryVersion(v => v + 1);
  };

  const toggleHistory = async () => {
    if (historyOpen) {
      setHistoryOpen(false);
      return;
    }
    const workbookId = storageKeyRef.current;
    if (workbookId) {
      const existing = await listChatSessions(workbookId);
      if (items.some(i => i.kind !== 'info') && !existing.some(s => s.id === sessionIdRef.current)) {
        const cleanHistory = stripBinaryContent(historyRef.current);
        const settled = settleItems(items);
        const chat: StoredChat = { sessionId: sessionIdRef.current, items: settled, history: cleanHistory, lastPromptTokens };
        const meta = buildSessionMeta(sessionIdRef.current, settled, cleanHistory, lastPromptTokens);
        setSessions(await upsertChatSession(workbookId, meta, chat));
      } else {
        setSessions(existing);
      }
    }
    setHistoryOpen(true);
  };

  const downloadTranscript = () => {
    const lines: string[] = ['# Excel AI chat', ''];
    for (const item of items) {
      switch (item.kind) {
        case 'user':
          lines.push(`## You — ${new Date().toLocaleString()}`, '', item.text);
          if (item.skills?.length) lines.push(`*Skills: ${item.skills.join(', ')}*`);
          if (item.attachments?.length) lines.push(`*Attachments: ${item.attachments.join(', ')}*`);
          lines.push('');
          break;
        case 'assistant':
          lines.push(`**Assistant:**`, '', item.text, '');
          break;
        case 'thinking':
          break;
        case 'tool':
          lines.push(`- ${item.status === 'error' || item.status === 'rejected' ? '⚠' : '✓'} ${item.summary}${item.detail ? ` — ${item.detail}` : ''}`);
          break;
        case 'changes':
          lines.push('', '**Changes made:**', ...item.entries.map(e => `- ${e.summary}`), '');
          break;
        case 'error':
          lines.push(`> **Error:** ${item.text}`, '');
          break;
        case 'info':
          lines.push(`*${item.text}*`, '');
          break;
      }
    }
    const blob = new Blob([lines.join('\n')], { type: 'text/markdown;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `excel-ai-chat-${new Date().toISOString().slice(0, 16).replace(/[:T]/g, '-')}.md`;
    link.click();
    URL.revokeObjectURL(url);
  };

  useImperativeHandle(ref, () => ({
    newChat: () => void newChat(),
    downloadTranscript,
    listHistory: () => (storageKeyRef.current ? listChatSessions(storageKeyRef.current) : Promise.resolve([])),
    openChat: id => void openChat(id),
    toggleHistory: () => void toggleHistory(),
  }));

  const handlePaste = (e: React.ClipboardEvent) => {
    const images = [...e.clipboardData.files].filter(f => f.type.startsWith('image/'));
    if (images.length) {
      e.preventDefault();
      void addFiles(images);
    }
  };

  const awaitingApproval = items.some(item => item.kind === 'tool' && item.status === 'awaiting_approval');
  const keysLockedNotice = settings.protectKeys && settings.keysLocked
    ? '🔒 API keys are locked. Open Settings and enter your passphrase to unlock them.'
    : '';
  const activeConfig = settings.providers[settings.provider];
  const modelInfo = activeConfig.modelInfo?.id === activeConfig.model ? activeConfig.modelInfo : undefined;
  const allSkills = getSkills(settings);
  const attachmentWarning =
    attachments.some(a => a.kind === 'image') && modelInfo?.supportsImages === false ? 'The selected model does not accept images.'
    : attachments.some(a => a.kind === 'pdf') && modelInfo?.supportsFiles === false && modelInfo?.supportsImages === false ? 'The selected model may not accept PDF files.'
    : '';

  const contextStats = useMemo(() => {
    void historyVersion;
    const history = historyRef.current;
    const chatTokens = estimateTokens(trimOldContent(history));
    const budget = getContextBudget(settings);
    const autoCompactLimit = Number.isFinite(budget) ? budget : settings.maxContextTokens;
    const modelWindow = modelInfo?.contextLength;
    const contextLimit = modelWindow ?? settings.maxContextTokens;
    const contextUsed = lastPromptTokens ?? chatTokens;
    const overheadTokens = lastPromptTokens !== null ? Math.max(0, lastPromptTokens - chatTokens) : 0;
    const contextPercent = contextLimit > 0 ? Math.min(100, Math.round((contextUsed / contextLimit) * 100)) : 0;
    const budgetPercent = autoCompactLimit > 0 ? Math.round((chatTokens / autoCompactLimit) * 100) : 0;
    const peakPercent = Math.max(contextPercent, budgetPercent);
    const contextLevel = peakPercent >= 90 ? 'high' : peakPercent >= 75 ? 'warn' : 'ok';
    const alreadySummary =
      history.length <= 2 &&
      typeof history[0]?.content === 'string' &&
      history[0].content.startsWith('[Summary of the earlier conversation]');
    const canCompact = history.length > 0 && !alreadySummary;
    return {
      chatTokens,
      autoCompactLimit,
      modelWindow,
      contextLimit,
      contextUsed,
      overheadTokens,
      contextPercent,
      contextLevel,
      canCompact,
    };
  }, [historyVersion, lastPromptTokens, modelInfo?.contextLength, settings]);

  const renderItem = (item: ChatItem) => {
    switch (item.kind) {
      case 'tool':
        return <ToolCard key={item.id} item={item} onDecide={decide} onCellClick={goToCell} />;
      case 'changes':
        return <ChangesCard key={item.id} item={item} onCellClick={goToCell} />;
      case 'assistant':
        return (
          <div key={item.id} className={mergeClasses(styles.bubble, styles.assistant)}>
            <Markdown text={item.text} onCellClick={goToCell} />
          </div>
        );
      case 'thinking':
        return (
          <details key={item.id} className={styles.thinking} open={item.streaming}>
            <summary>{item.streaming ? '💭 Thinking…' : '💭 Thought process'}</summary>
            <div className={styles.thinkingText}>{item.text}</div>
          </details>
        );
      case 'user':
        return (
          <div key={item.id} className={mergeClasses(styles.bubble, styles.user)}>
            {item.text}
            {item.skills && <div className={styles.userAttachments}>🧩 {item.skills.join(', ')}</div>}
            {item.attachments && <div className={styles.userAttachments}>📎 {item.attachments.join(', ')}</div>}
          </div>
        );
      case 'error':
        return <div key={item.id} className={mergeClasses(styles.bubble, styles.error)}>{item.text}</div>;
      case 'info':
        return <div key={item.id} className={styles.info}>{item.text}</div>;
    }
  };


  return (
    <>
      {historyOpen && (
        <HistoryPanel
          sessions={sessions}
          activeSessionId={sessionIdRef.current}
          isRunning={isRunning}
          onOpenChat={id => void openChat(id)}
          onDeleteChat={id => void deleteChat(id)}
          onClearAll={() => void clearHistory()}
          onNewChat={() => void newChat()}
          onClose={() => setHistoryOpen(false)}
        />
      )}
      <div className={styles.container} style={{ display: historyOpen ? 'none' : 'flex' }}>
        <div className={styles.history}>
          {items.length === 0 && (
            <div className={styles.empty}>
              Ask the agent to analyze or change your workbook, for example:
              <br />• "Create a Summary sheet with total sales per region using SUMIFS"
              <br />• "Make a PivotTable and a chart of revenue by product"
              <br />• "Why does F20 show #N/A?"
              <br />• "Import the attached CSV as a table and highlight values over 1000"
            </div>
          )}
          {items.map(renderItem)}
          <div ref={bottomRef} />
        </div>

        <div className={styles.actions}>
          <Button
            size="small"
            icon={<ArrowUndo20Regular />}
            onClick={handleUndo}
            disabled={!undoAvailable || isRunning}
            title="Undo last AI changes"
          >
            Undo
          </Button>
          <div className={styles.spacer} />
          <Popover withArrow positioning="above">
            <PopoverTrigger disableButtonEnhancement>
              <button
                type="button"
                className={styles.contextButton}
                aria-label={`Context window usage: ${contextStats.contextPercent}%`}
                title="Context window usage — click for details"
              >
                <span className={styles.contextBarTrack} aria-hidden>
                  <span
                    className={mergeClasses(
                      styles.contextBarFill,
                      contextStats.contextLevel === 'warn' && styles.contextBarWarn,
                      contextStats.contextLevel === 'high' && styles.contextBarHigh
                    )}
                    style={{ width: `${Math.max(contextStats.contextUsed > 0 ? 4 : 0, contextStats.contextPercent)}%` }}
                  />
                </span>
                <span className={styles.contextLabel}>
                  {shortTokens(contextStats.contextUsed)} / {shortTokens(contextStats.contextLimit)} ({contextStats.contextPercent}%)
                </span>
              </button>
            </PopoverTrigger>
            <PopoverSurface>
              <div className={styles.contextPopover}>
                <div className={styles.contextPopoverTitle}>Context window</div>
                <div className={styles.contextRow}>
                  <span>Prompt usage{lastPromptTokens !== null ? '' : ' (est.)'}</span>
                  <b>{shortTokens(contextStats.contextUsed)} / {shortTokens(contextStats.contextLimit)} ({contextStats.contextPercent}%)</b>
                </div>
                <div className={styles.contextRow}>
                  <span>Conversation (est.)</span>
                  <span>~{shortTokens(contextStats.chatTokens)} / {shortTokens(contextStats.autoCompactLimit)}</span>
                </div>
                {contextStats.overheadTokens > 0 && (
                  <div className={styles.contextRow}>
                    <span>System prompt &amp; tools</span>
                    <span>~{shortTokens(contextStats.overheadTokens)}</span>
                  </div>
                )}
                <div className={styles.contextRow}>
                  <span>Model window</span>
                  <span>{contextStats.modelWindow ? shortTokens(contextStats.modelWindow) : 'Unknown (Settings limit)'}</span>
                </div>
                <div className={styles.contextHint}>
                  Earlier turns auto-summarize above {shortTokens(contextStats.autoCompactLimit)} conversation tokens.
                </div>
                <div className={styles.contextPopoverActions}>
                  <Button size="small" onClick={onOpenSettings}>Settings…</Button>
                  <Button
                    size="small"
                    appearance="primary"
                    icon={<ArrowMinimize20Regular />}
                    disabled={isRunning || !contextStats.canCompact}
                    onClick={() => void handleCompact()}
                  >
                    Compact
                  </Button>
                </div>
              </div>
            </PopoverSurface>
          </Popover>
          <Button
            size="small"
            appearance="subtle"
            icon={<ArrowMinimize20Regular />}
            disabled={isRunning || !contextStats.canCompact}
            title="Compact conversation: summarize earlier turns to free context window space"
            onClick={() => void handleCompact()}
          >
            Compact
          </Button>
        </div>

      {isRunning && (
        <div className={mergeClasses(styles.activity, awaitingApproval && styles.activityAwaiting)} role="status" aria-live="polite">
          <div className={styles.activityLine}>
            <span className={styles.pulse} aria-hidden />
            <span className={styles.activityText} title={status || activity}>{status || activity || 'Working…'}</span>
            <span className={styles.elapsed}>{formatElapsed(now - startedAt)}</span>
          </div>
          {!awaitingApproval && <ProgressBar thickness="medium" shape="rounded" />}
        </div>
      )}

      <div className={styles.composer}>
        {selection && !selectionDismissed && (
          <div className={styles.selectionChip}>
            <span className={styles.chipLabel} title={selection}>
              {selection.slice(selection.lastIndexOf('!') + 1)} selected
            </span>
            <Button
              size="small"
              appearance="transparent"
              icon={<span aria-hidden>✕</span>}
              aria-label="Don't include the selection"
              title="Don't include the selection"
              onClick={() => setSelectionDismissed(true)}
            />
          </div>
        )}
        {(attachments.length > 0 || selectedSkills.length > 0) && (
          <div className={styles.chipRow}>
            {selectedSkills.map(id => {
              const skill = allSkills.find(s => s.id === id);
              return (
                <span key={id} className={styles.chip}>
                  <span className={styles.chipLabel} title={skill?.description}>🧩 {skill?.name ?? id}</span>
                  <Button
                    size="small"
                    appearance="transparent"
                    icon={<span aria-hidden>✕</span>}
                    aria-label={`Remove skill ${skill?.name ?? id}`}
                    onClick={() => setSelectedSkills(prev => prev.filter(x => x !== id))}
                  />
                </span>
              );
            })}
            {attachments.map(a => (
              <span key={a.id} className={styles.chip}>
                <span className={styles.chipLabel} title={a.name}>📎 {a.name}</span>
                <Button
                  size="small"
                  appearance="transparent"
                  icon={<span aria-hidden>✕</span>}
                  aria-label={`Remove ${a.name}`}
                  onClick={() => setAttachments(prev => prev.filter(x => x.id !== a.id))}
                />
              </span>
            ))}
          </div>
        )}
        {keysLockedNotice && <div className={styles.warning}>{keysLockedNotice}</div>}
        {attachmentWarning && <div className={styles.warning}>{attachmentWarning}</div>}
        <input
          ref={fileInputRef}
          className={styles.hiddenInput}
          type="file"
          multiple
          accept={ATTACH_ACCEPT}
          onChange={e => {
            void addFiles([...(e.target.files ?? [])]);
            e.target.value = '';
          }}
        />
        <Textarea
          className={styles.input}
          appearance="filled-lighter"
          value={input}
          onChange={(_, data) => setInput(data.value)}
          onPaste={handlePaste}
          onKeyDown={e => {
            if (e.key === 'Enter' && !e.shiftKey && !e.nativeEvent.isComposing) {
              e.preventDefault();
              void handleSend();
            }
          }}
          placeholder="Ask the agent… (/skill to use a skill, Shift+Enter for a new line)"
          resize="vertical"
          disabled={isRunning}
        />
        <div className={styles.toolbar}>
          <AttachButton disabled={isRunning} onClick={() => fileInputRef.current?.click()} />
          <SkillsMenu skills={allSkills} selected={selectedSkills} disabled={isRunning} onChange={setSelectedSkills} onManage={onOpenSettings} />
          <div className={styles.spacer} />
          <AcceptAllButton active={settings.autoApprove} disabled={isRunning} onToggle={() => updateSettings({ ...settings, autoApprove: !settings.autoApprove })} />
          <EffortMenu settings={settings} disabled={isRunning} onChange={effort => updateSettings({ ...settings, reasoningEffort: effort })} />
          <ModelMenu
            settings={settings}
            disabled={isRunning}
            onSelect={favorite => updateSettings(applyFavorite(settings, favorite))}
            onAddCurrent={addCurrentToFavorites}
            onManage={onOpenSettings}
          />
          {isRunning
            ? <Button className={styles.sendButton} shape="circular" icon={<Stop24Filled />} aria-label="Stop" title="Stop" onClick={handleStop} />
            : (
              <Button
                className={styles.sendButton}
                appearance="primary"
                shape="circular"
                icon={<ArrowUp24Filled />}
                aria-label="Send"
                title="Send"
                disabled={!input.trim()}
                onClick={() => void handleSend()}
              />
            )}
        </div>
      </div>
      </div>
    </>
  );
});

Chat.displayName = 'Chat';

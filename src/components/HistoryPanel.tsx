import { useState } from 'react';
import {
  Badge,
  Button,
  Input,
  makeStyles,
  mergeClasses,
  tokens,
} from '@fluentui/react-components';
import {
  Add20Regular,
  Delete20Regular,
  Dismiss20Regular,
  Search20Regular,
} from '@fluentui/react-icons';
import type { ChatSession } from '../utils/persistence';

const useStyles = makeStyles({
  container: {
    display: 'flex',
    flexDirection: 'column',
    height: '100%',
    padding: '12px',
    boxSizing: 'border-box',
    gap: '10px',
  },
  header: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'space-between',
    gap: '8px',
  },
  title: {
    fontWeight: tokens.fontWeightSemibold,
    fontSize: tokens.fontSizeBase400,
  },
  headerActions: {
    display: 'flex',
    alignItems: 'center',
    gap: '4px',
  },
  list: {
    flex: 1,
    overflowY: 'auto',
    display: 'flex',
    flexDirection: 'column',
    gap: '6px',
  },
  empty: {
    color: tokens.colorNeutralForeground3,
    fontSize: tokens.fontSizeBase200,
    lineHeight: tokens.lineHeightBase300,
    padding: '12px 4px',
  },
  card: {
    display: 'flex',
    alignItems: 'flex-start',
    gap: '6px',
    padding: '8px 10px',
    borderRadius: tokens.borderRadiusLarge,
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    backgroundColor: tokens.colorNeutralBackground1,
    cursor: 'pointer',
    textAlign: 'left',
    ':hover': {
      backgroundColor: tokens.colorNeutralBackground2,
    },
  },
  cardActive: {
    border: `1px solid ${tokens.colorBrandStroke1}`,
    backgroundColor: tokens.colorBrandBackground2,
    ':hover': {
      backgroundColor: tokens.colorBrandBackground2Hover,
    },
  },
  cardDisabled: {
    cursor: 'default',
    opacity: 0.7,
  },
  cardBody: {
    flex: 1,
    minWidth: 0,
    display: 'flex',
    flexDirection: 'column',
    gap: '3px',
  },
  cardTop: {
    display: 'flex',
    alignItems: 'center',
    gap: '6px',
  },
  cardTitle: {
    flex: 1,
    minWidth: 0,
    fontWeight: tokens.fontWeightSemibold,
    fontSize: tokens.fontSizeBase300,
    overflow: 'hidden',
    textOverflow: 'ellipsis',
    whiteSpace: 'nowrap',
  },
  preview: {
    fontSize: tokens.fontSizeBase200,
    color: tokens.colorNeutralForeground2,
    overflow: 'hidden',
    textOverflow: 'ellipsis',
    whiteSpace: 'nowrap',
  },
  meta: {
    fontSize: tokens.fontSizeBase100,
    color: tokens.colorNeutralForeground3,
    display: 'flex',
    gap: '6px',
    flexWrap: 'wrap',
  },
  footer: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'space-between',
    gap: '8px',
    paddingTop: '4px',
    borderTop: `1px solid ${tokens.colorNeutralStroke2}`,
  },
  confirmRow: {
    display: 'flex',
    alignItems: 'center',
    gap: '6px',
  },
});

const formatTokens = (n: number) => (n >= 1000 ? `${(n / 1000).toFixed(1)}k` : String(n));

const formatTimestamp = (ms: number) => {
  const date = new Date(ms);
  const now = new Date();
  const sameDay =
    date.getFullYear() === now.getFullYear() &&
    date.getMonth() === now.getMonth() &&
    date.getDate() === now.getDate();
  if (sameDay) return date.toLocaleTimeString(undefined, { hour: '2-digit', minute: '2-digit' });
  return date.toLocaleDateString(undefined, { month: 'short', day: 'numeric' });
};

interface HistoryPanelProps {
  sessions: ChatSession[];
  activeSessionId: string;
  isRunning: boolean;
  onOpenChat: (sessionId: string) => void;
  onDeleteChat: (sessionId: string) => void;
  onClearAll: () => void;
  onNewChat: () => void;
  onClose: () => void;
}

export const HistoryPanel: React.FC<HistoryPanelProps> = ({
  sessions,
  activeSessionId,
  isRunning,
  onOpenChat,
  onDeleteChat,
  onClearAll,
  onNewChat,
  onClose,
}) => {
  const styles = useStyles();
  const [query, setQuery] = useState('');
  const [confirmClear, setConfirmClear] = useState(false);

  const normalized = query.trim().toLowerCase();
  const filtered = normalized
    ? sessions.filter(
        s =>
          s.title.toLowerCase().includes(normalized) ||
          (s.preview ?? '').toLowerCase().includes(normalized)
      )
    : sessions;

  return (
    <div className={styles.container}>
      <div className={styles.header}>
        <span className={styles.title}>Chat history</span>
        <div className={styles.headerActions}>
          <Button
            size="small"
            appearance="subtle"
            icon={<Add20Regular />}
            disabled={isRunning}
            onClick={onNewChat}
          >
            New chat
          </Button>
          <Button
            size="small"
            appearance="subtle"
            icon={<Dismiss20Regular />}
            aria-label="Back to chat"
            title="Back to chat"
            onClick={onClose}
          />
        </div>
      </div>

      {sessions.length > 0 && (
        <Input
          size="small"
          contentBefore={<Search20Regular />}
          placeholder="Search chats…"
          value={query}
          onChange={(_, data) => setQuery(data.value)}
        />
      )}

      <div className={styles.list}>
        {sessions.length === 0 && (
          <div className={styles.empty}>
            No saved chats for this workbook yet. Start a conversation and it will appear here automatically.
          </div>
        )}
        {sessions.length > 0 && filtered.length === 0 && (
          <div className={styles.empty}>No chats match "{query}".</div>
        )}
        {filtered.map(s => {
          const active = s.id === activeSessionId;
          const disabled = isRunning && !active;
          return (
            <div
              key={s.id}
              role="button"
              tabIndex={0}
              className={mergeClasses(styles.card, active && styles.cardActive, disabled && styles.cardDisabled)}
              onClick={() => {
                if (active) onClose();
                else if (!isRunning) onOpenChat(s.id);
              }}
              onKeyDown={e => {
                if (e.key === 'Enter' || e.key === ' ') {
                  e.preventDefault();
                  if (active) onClose();
                  else if (!isRunning) onOpenChat(s.id);
                }
              }}
            >
              <div className={styles.cardBody}>
                <div className={styles.cardTop}>
                  <span className={styles.cardTitle} title={s.title}>{s.title}</span>
                  {active && <Badge size="small" appearance="tint" color="brand">Active</Badge>}
                </div>
                {s.preview && <div className={styles.preview} title={s.preview}>{s.preview}</div>}
                <div className={styles.meta}>
                  <span>{formatTimestamp(s.updatedAt)}</span>
                  {typeof s.messageCount === 'number' && (
                    <span>· {s.messageCount} {s.messageCount === 1 ? 'message' : 'messages'}</span>
                  )}
                  {typeof s.tokens === 'number' && s.tokens > 0 && (
                    <span>· ~{formatTokens(s.tokens)} tokens</span>
                  )}
                </div>
              </div>
              <Button
                size="small"
                appearance="subtle"
                icon={<Delete20Regular />}
                disabled={isRunning}
                aria-label={`Delete chat "${s.title}"`}
                title="Delete chat"
                onClick={e => {
                  e.stopPropagation();
                  onDeleteChat(s.id);
                }}
              />
            </div>
          );
        })}
      </div>

      {sessions.length > 0 && (
        <div className={styles.footer}>
          <span className={styles.meta}>Stored per workbook ({sessions.length})</span>
          {confirmClear ? (
            <div className={styles.confirmRow}>
              <Button
                size="small"
                appearance="primary"
                disabled={isRunning}
                onClick={() => {
                  setConfirmClear(false);
                  onClearAll();
                }}
              >
                Confirm clear
              </Button>
              <Button size="small" appearance="subtle" onClick={() => setConfirmClear(false)}>
                Cancel
              </Button>
            </div>
          ) : (
            <Button
              size="small"
              appearance="subtle"
              disabled={isRunning}
              onClick={() => setConfirmClear(true)}
            >
              Clear history
            </Button>
          )}
        </div>
      )}
    </div>
  );
};

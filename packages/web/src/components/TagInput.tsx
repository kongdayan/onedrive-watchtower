import { useId, useRef, type ClipboardEvent, type KeyboardEvent } from 'react';
import { Check, Plus, Tag, X } from 'lucide-react';
import { cn } from '@/lib/utils';
import { useI18n } from '@/lib/i18n';
import {
  PRESET_TAG_SUGGESTIONS,
  mergeTags,
  parseTagTokens,
  type TagSuggestion,
} from '@/lib/tags';

interface TagInputProps {
  id?: string;
  value: string[];
  onChange: (next: string[]) => void;
  draft: string;
  onDraftChange: (next: string) => void;
  suggestions: TagSuggestion[];
  placeholder?: string;
  className?: string;
}

export function TagInput({
  id,
  value,
  onChange,
  draft,
  onDraftChange,
  suggestions,
  placeholder,
  className,
}: TagInputProps) {
  const { t, tf } = useI18n();
  const autoId = useId();
  const inputId = id ?? autoId;
  const inputRef = useRef<HTMLInputElement>(null);

  const hasExisting = suggestions.length > 0;
  const pool = hasExisting ? suggestions : PRESET_TAG_SUGGESTIONS;
  const knownNames = pool.map((s) => s.tag);
  const selectedKeys = new Set(value.map((t) => t.toLowerCase()));

  const trimmedDraft = draft.trim();
  const query = trimmedDraft.toLowerCase();
  const visibleSuggestions = query
    ? pool.filter((s) => s.tag.toLowerCase().includes(query))
    : pool;
  const exactPoolMatch = query ? pool.some((s) => s.tag.toLowerCase() === query) : false;
  const alreadySelected = query ? selectedKeys.has(query) : false;
  const showQuickCreate = Boolean(trimmedDraft && !exactPoolMatch && !alreadySelected);

  function commitRaw(raw: string) {
    const tokens = parseTagTokens(raw);
    if (!tokens.length) return;
    const next = mergeTags(value, tokens, knownNames);
    if (next.length !== value.length) onChange(next);
    onDraftChange('');
  }

  function removeTag(tag: string) {
    const key = tag.toLowerCase();
    onChange(value.filter((t) => t.toLowerCase() !== key));
  }

  function toggleSuggestion(tag: string) {
    const key = tag.toLowerCase();
    if (selectedKeys.has(key)) {
      removeTag(tag);
    } else {
      onChange(mergeTags(value, [tag], knownNames));
      if (query && tag.toLowerCase().includes(query)) onDraftChange('');
    }
    inputRef.current?.focus();
  }

  function handleChange(nextRaw: string) {
    if (/[,，]/.test(nextRaw)) {
      const parts = nextRaw.split(/[,，]/);
      const trailing = parts.pop() ?? '';
      const ready = parts.map((s) => s.trim()).filter(Boolean);
      if (ready.length) {
        onChange(mergeTags(value, ready, knownNames));
      }
      onDraftChange(trailing);
      return;
    }
    onDraftChange(nextRaw);
  }

  function handleKeyDown(e: KeyboardEvent<HTMLInputElement>) {
    // Never interrupt Chinese / Japanese / Korean IME composition on Enter or Tab
    if (e.nativeEvent.isComposing || e.keyCode === 229) return;

    if (e.key === 'Enter') {
      e.preventDefault();
      if (trimmedDraft) commitRaw(trimmedDraft);
      return;
    }

    if (e.key === 'Tab') {
      if (trimmedDraft) {
        e.preventDefault();
        commitRaw(trimmedDraft);
      }
      return;
    }

    if (e.key === 'Backspace' && !draft && value.length > 0) {
      e.preventDefault();
      onChange(value.slice(0, -1));
    }
  }

  function handlePaste(e: ClipboardEvent<HTMLInputElement>) {
    const pasted = e.clipboardData.getData('text');
    if (/[,，\n\r]/.test(pasted)) {
      e.preventDefault();
      commitRaw(draft ? `${draft},${pasted}` : pasted);
    }
  }

  function handleBlur() {
    if (trimmedDraft) commitRaw(trimmedDraft);
  }

  return (
    <div className={cn('space-y-2', className)}>
      <div
        className="flex min-h-10 w-full cursor-text flex-wrap items-center gap-1.5 rounded-md border border-input bg-background px-2.5 py-1.5 shadow-xs transition-colors focus-within:ring-2 focus-within:ring-ring"
        onClick={() => inputRef.current?.focus()}
      >
        {value.map((tag) => (
          <span
            key={tag}
            data-tag-capsule={tag}
            className="inline-flex max-w-full items-center gap-1 rounded-full border border-primary/20 bg-primary/10 py-0.5 pl-2.5 pr-1 text-xs font-medium text-primary"
          >
            <span className="truncate">{tag}</span>
            <button
              type="button"
              aria-label={tf('移除 Tag {tag}', 'Remove tag {tag}', { tag })}
              onMouseDown={(e) => e.preventDefault()}
              onClick={(e) => {
                e.stopPropagation();
                removeTag(tag);
                inputRef.current?.focus();
              }}
              className="inline-flex size-4 items-center justify-center rounded-full text-primary/75 transition-colors hover:bg-primary/15 hover:text-primary"
            >
              <X className="size-3" />
            </button>
          </span>
        ))}
        <input
          ref={inputRef}
          id={inputId}
          type="text"
          value={draft}
          onChange={(e) => handleChange(e.target.value)}
          onKeyDown={handleKeyDown}
          onPaste={handlePaste}
          onBlur={handleBlur}
          placeholder={
            placeholder ??
            (value.length
              ? t('继续输入新 Tag…', 'Add another tag…')
              : t('输入 Tag 按 Enter / Tab，或点选下方已有标签', 'Type tag and press Enter / Tab, or pick below'))
          }
          className="min-w-28 flex-1 bg-transparent py-0.5 text-sm outline-none placeholder:text-muted-foreground"
        />
      </div>

      <p className="flex flex-wrap items-center gap-x-1.5 gap-y-1 text-[11px] text-muted-foreground">
        <span>{t('按', 'Press')}</span>
        <kbd className="rounded border bg-muted px-1 py-px font-mono text-[10px] text-foreground/80">
          Enter
        </kbd>
        <span>/</span>
        <kbd className="rounded border bg-muted px-1 py-px font-mono text-[10px] text-foreground/80">
          Tab
        </kbd>
        <span>{t('或逗号确认成胶囊，退格可删最后一个', 'or comma to add pill; Backspace removes last')}</span>
      </p>

      <div className="space-y-1.5 pt-0.5">
        <div className="flex items-center gap-1 text-[11px] font-medium text-muted-foreground">
          <Tag className="size-3" />
          <span>
            {hasExisting
              ? t('已有 Tag（点击切换）', 'Existing Tags (click to toggle)')
              : t('常用推荐（点击添加）', 'Suggested Tags (click to add)')}
          </span>
        </div>
        <div className="flex flex-wrap gap-1.5">
          {visibleSuggestions.map(({ tag, count }) => {
            const active = selectedKeys.has(tag.toLowerCase());
            return (
              <button
                key={tag}
                type="button"
                aria-pressed={active}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => toggleSuggestion(tag)}
                className={cn(
                  'inline-flex max-w-full items-center gap-1 rounded-full border px-2.5 py-0.5 text-xs transition-colors',
                  active
                    ? 'border-primary/35 bg-primary/12 font-medium text-primary hover:bg-primary/18'
                    : 'border-border bg-muted/45 text-foreground/80 hover:border-primary/35 hover:bg-accent hover:text-foreground',
                )}
              >
                {active ? <Check className="size-3" /> : <Plus className="size-3 opacity-65" />}
                <span className="truncate">{tag}</span>
                {count != null && count > 1 && (
                  <span className="tabular-nums text-[10px] opacity-60">{count}</span>
                )}
              </button>
            );
          })}

          {showQuickCreate && (
            <button
              type="button"
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => {
                commitRaw(trimmedDraft);
                inputRef.current?.focus();
              }}
              className="inline-flex max-w-full items-center gap-1 rounded-full border border-dashed border-primary/50 bg-primary/5 px-2.5 py-0.5 text-xs font-medium text-primary transition-colors hover:bg-primary/12"
            >
              <Plus className="size-3" />
              <span className="truncate">
                {tf('创建「{name}」', 'Create "{name}"', { name: trimmedDraft })}
              </span>
            </button>
          )}

          {!visibleSuggestions.length && !showQuickCreate && (
            <span className="text-xs text-muted-foreground">
              {t('该 Tag 已选中', 'Tag already selected')}
            </span>
          )}
        </div>
      </div>
    </div>
  );
}

import { act, useState } from 'react';
import { createRoot } from 'react-dom/client';
import { describe, expect, it, vi } from 'vitest';
import { TagInput } from '@/components/TagInput';
import {
  collectTagSuggestions,
  mergeTags,
  parseTagTokens,
  type TagSuggestion,
} from '@/lib/tags';

function setInputValue(input: HTMLInputElement, value: string) {
  const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')?.set;
  setter?.call(input, value);
  input.dispatchEvent(new Event('input', { bubbles: true }));
}

function Harness({
  initial = [],
  suggestions = [
    { tag: '核心项目', count: 3 },
    { tag: 'Ontology', count: 2 },
  ],
  onSubmit = () => {},
}: {
  initial?: string[];
  suggestions?: TagSuggestion[];
  onSubmit?: (tags: string[]) => void;
}) {
  const [tags, setTags] = useState<string[]>(initial);
  const [draft, setDraft] = useState('');
  return (
    <form
      onSubmit={(e) => {
        e.preventDefault();
        onSubmit(tags);
      }}
    >
      <TagInput
        value={tags}
        onChange={setTags}
        draft={draft}
        onDraftChange={setDraft}
        suggestions={suggestions}
      />
      <button type="submit">提交</button>
    </form>
  );
}

describe('TagInput helpers', () => {
  it('splits mixed English/Chinese commas and newlines cleanly', () => {
    expect(parseTagTokens(' 核心项目 , 周会纪要，交付物\n架构 ')).toEqual([
      '核心项目',
      '周会纪要',
      '交付物',
      '架构',
    ]);
  });

  it('deduplicates case-insensitively and preserves canonical casing', () => {
    expect(mergeTags(['核心项目'], ['ontology', '核心项目', '新标签'], ['Ontology'])).toEqual([
      '核心项目',
      'Ontology',
      '新标签',
    ]);
  });

  it('collects existing tags sorted by usage count then locale name', () => {
    expect(
      collectTagSuggestions([
        { tags: ['Ontology', '核心项目'] },
        { tags: ['核心项目', 'Alpha'] },
      ]),
    ).toEqual([
      { tag: '核心项目', count: 2 },
      { tag: 'Alpha', count: 1 },
      { tag: 'Ontology', count: 1 },
    ]);
  });
});

describe('TagInput component', () => {
  it('toggles existing tag capsules and commits new tags via Enter, Tab, comma, and quick-create without unintended form submit', async () => {
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
    const onSubmit = vi.fn();
    const el = document.createElement('div');
    document.body.append(el);
    const root = createRoot(el);

    try {
      await act(async () => {
        root.render(<Harness onSubmit={onSubmit} />);
      });

      const getCapsules = () =>
        [...el.querySelectorAll<HTMLElement>('[data-tag-capsule]')].map(
          (node) => node.dataset.tagCapsule,
        );
      const input = el.querySelector<HTMLInputElement>('input[type="text"]')!;

      // 1. Click an existing tag capsule to toggle on, then off, then on
      const coreBtn = [...el.querySelectorAll('button')].find((b) =>
        b.textContent?.includes('核心项目'),
      )!;
      await act(async () => coreBtn.click());
      expect(getCapsules()).toEqual(['核心项目']);
      await act(async () => coreBtn.click());
      expect(getCapsules()).toEqual([]);
      await act(async () => coreBtn.click());
      expect(getCapsules()).toEqual(['核心项目']);

      // 2. IME composing Enter should NOT split or commit the draft
      await act(async () => setInputValue(input, '高优'));
      const composingEnter = new KeyboardEvent('keydown', {
        key: 'Enter',
        bubbles: true,
        cancelable: true,
        isComposing: true,
      });
      await act(async () => {
        input.dispatchEvent(composingEnter);
      });
      expect(getCapsules()).toEqual(['核心项目']);
      expect(input.value).toBe('高优');

      // 3. Normal Enter commits the draft as a capsule without submitting parent form
      await act(async () => setInputValue(input, '高优跟踪'));
      const enterEvent = new KeyboardEvent('keydown', {
        key: 'Enter',
        bubbles: true,
        cancelable: true,
      });
      await act(async () => {
        input.dispatchEvent(enterEvent);
      });
      expect(enterEvent.defaultPrevented).toBe(true);
      expect(onSubmit).not.toHaveBeenCalled();
      expect(getCapsules()).toEqual(['核心项目', '高优跟踪']);
      expect(input.value).toBe('');

      // 4. Tab with non-empty text commits capsule (preventing focus leave)
      await act(async () => setInputValue(input, 'ontology'));
      const tabWithText = new KeyboardEvent('keydown', {
        key: 'Tab',
        bubbles: true,
        cancelable: true,
      });
      await act(async () => {
        input.dispatchEvent(tabWithText);
      });
      expect(tabWithText.defaultPrevented).toBe(true);
      // Canonical casing from existing suggestion 'Ontology'
      expect(getCapsules()).toEqual(['核心项目', '高优跟踪', 'Ontology']);

      // 5. Tab on empty input lets focus move naturally
      const tabEmpty = new KeyboardEvent('keydown', {
        key: 'Tab',
        bubbles: true,
        cancelable: true,
      });
      await act(async () => {
        input.dispatchEvent(tabEmpty);
      });
      expect(tabEmpty.defaultPrevented).toBe(false);

      // 6. Chinese comma immediately splits text into a capsule
      await act(async () => setInputValue(input, '架构评审，'));
      expect(getCapsules()).toEqual(['核心项目', '高优跟踪', 'Ontology', '架构评审']);
      expect(input.value).toBe('');

      // 7. Backspace on empty input removes the last capsule
      await act(async () => {
        input.dispatchEvent(
          new KeyboardEvent('keydown', { key: 'Backspace', bubbles: true, cancelable: true }),
        );
      });
      expect(getCapsules()).toEqual(['核心项目', '高优跟踪', 'Ontology']);

      // 8. Clicking × removes a specific capsule
      const removeBtn = el.querySelector<HTMLButtonElement>('button[aria-label="移除 Tag 高优跟踪"]')!;
      await act(async () => removeBtn.click());
      expect(getCapsules()).toEqual(['核心项目', 'Ontology']);

      // 9. Typing a brand-new tag reveals the quick-create capsule button
      await act(async () => setInputValue(input, 'Q2交付'));
      const createBtn = [...el.querySelectorAll('button')].find((b) =>
        b.textContent?.includes('创建「Q2交付」'),
      )!;
      expect(createBtn).toBeTruthy();
      await act(async () => createBtn.click());
      expect(getCapsules()).toEqual(['核心项目', 'Ontology', 'Q2交付']);
    } finally {
      await act(async () => root.unmount());
      el.remove();
      vi.unstubAllGlobals();
    }
  });
});

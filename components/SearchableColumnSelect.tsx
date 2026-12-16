import React, { useState, useRef, useEffect, useMemo, useCallback } from 'react';
import { createPortal } from 'react-dom';
import { Check, ChevronDown, Search, X } from 'lucide-react';
import { IGNORE_COLUMN_TARGET, type MasterColumn } from '../types';

interface SearchableColumnSelectProps {
  value: string;
  masterColumns: MasterColumn[];
  usedTargetIds: Set<string>;
  triggerClassName: string;
  onChange: (nextValue: string) => void;
}

interface SelectOption {
  id: string;
  label: string;
  isIgnore?: boolean;
  alreadyUsedElsewhere?: boolean;
}

/**
 * Searchable combobox rendered in a body portal so it is never clipped by horizontally
 * scrollable tables. Preserves full keyboard navigation (ArrowUp, ArrowDown, Enter, Escape)
 * and instant field search.
 */
export const SearchableColumnSelect: React.FC<SearchableColumnSelectProps> = ({
  value,
  masterColumns,
  usedTargetIds,
  triggerClassName,
  onChange,
}) => {
  const [isOpen, setIsOpen] = useState(false);
  const [query, setQuery] = useState('');
  const [highlightedIndex, setHighlightedIndex] = useState(0);
  const [menuStyle, setMenuStyle] = useState<{
    top: number;
    left: number;
    width: number;
    openUpward: boolean;
  } | null>(null);

  const triggerRef = useRef<HTMLButtonElement>(null);
  const menuRef = useRef<HTMLDivElement>(null);
  const searchInputRef = useRef<HTMLInputElement>(null);
  const listRef = useRef<HTMLDivElement>(null);

  const selectedLabel = useMemo(() => {
    if (value === IGNORE_COLUMN_TARGET) {
      return 'Do not import (Ignore column)';
    }
    const found = masterColumns.find((mc) => mc.id === value);
    return found ? found.name : 'Do not import (Ignore column)';
  }, [value, masterColumns]);

  const filteredOptions = useMemo<SelectOption[]>(() => {
    const q = query.trim().toLowerCase();
    const options: SelectOption[] = [];

    const ignoreLabel = 'Do not import (Ignore column)';
    if (
      !q ||
      ignoreLabel.toLowerCase().includes(q) ||
      'skip'.includes(q) ||
      'none'.includes(q)
    ) {
      options.push({
        id: IGNORE_COLUMN_TARGET,
        label: ignoreLabel,
        isIgnore: true,
      });
    }

    const matchedMasters: SelectOption[] = [];
    for (const mc of masterColumns) {
      if (!q || mc.name.toLowerCase().includes(q)) {
        matchedMasters.push({
          id: mc.id,
          label: mc.name,
          alreadyUsedElsewhere: usedTargetIds.has(mc.id) && value !== mc.id,
        });
      }
    }

    // Prioritize starts-with matches when searching
    if (q) {
      matchedMasters.sort((a, b) => {
        const aStarts = a.label.toLowerCase().startsWith(q) ? 0 : 1;
        const bStarts = b.label.toLowerCase().startsWith(q) ? 0 : 1;
        return aStarts - bStarts;
      });
    }

    return [...options, ...matchedMasters];
  }, [query, masterColumns, usedTargetIds, value]);

  const computeMenuPosition = useCallback(() => {
    const trigger = triggerRef.current;
    if (!trigger) return;
    const rect = trigger.getBoundingClientRect();
    const estimatedHeight = 290;
    const spaceBelow = window.innerHeight - rect.bottom;
    const openUpward = spaceBelow < estimatedHeight && rect.top > estimatedHeight;
    const width = Math.min(Math.max(rect.width, 280), 420);
    const maxLeft = Math.max(8, window.innerWidth - width - 8);
    const left = Math.min(Math.max(8, rect.left), maxLeft);

    setMenuStyle({
      top: openUpward ? rect.top - 4 : rect.bottom + 4,
      left,
      width,
      openUpward,
    });
  }, []);

  const openMenu = useCallback(() => {
    computeMenuPosition();
    setQuery('');
    setIsOpen(true);
  }, [computeMenuPosition]);

  const closeMenu = useCallback(() => {
    setIsOpen(false);
    setQuery('');
  }, []);

  const selectOption = useCallback(
    (optionId: string) => {
      onChange(optionId);
      closeMenu();
      triggerRef.current?.focus();
    },
    [onChange, closeMenu]
  );

  // Focus search input and highlight currently selected option when opening
  useEffect(() => {
    if (!isOpen) return;
    const idx = filteredOptions.findIndex((o) => o.id === value);
    setHighlightedIndex(idx >= 0 ? idx : 0);
    const frame = requestAnimationFrame(() => {
      searchInputRef.current?.focus();
    });
    return () => cancelAnimationFrame(frame);
  }, [isOpen]);

  // Reset highlighted index when query changes
  useEffect(() => {
    if (!isOpen) return;
    setHighlightedIndex(0);
  }, [query, isOpen]);

  // Close on outside click, resize, or scroll outside the dropdown list
  useEffect(() => {
    if (!isOpen) return;

    const handleMouseDown = (e: MouseEvent) => {
      const target = e.target as Node;
      if (
        triggerRef.current?.contains(target) ||
        menuRef.current?.contains(target)
      ) {
        return;
      }
      closeMenu();
    };

    const handleScroll = (e: Event) => {
      const target = e.target as Node | null;
      if (target && menuRef.current?.contains(target)) {
        return;
      }
      computeMenuPosition();
    };

    const handleResize = () => computeMenuPosition();

    document.addEventListener('mousedown', handleMouseDown);
    window.addEventListener('scroll', handleScroll, true);
    window.addEventListener('resize', handleResize);
    return () => {
      document.removeEventListener('mousedown', handleMouseDown);
      window.removeEventListener('scroll', handleScroll, true);
      window.removeEventListener('resize', handleResize);
    };
  }, [isOpen, closeMenu, computeMenuPosition]);

  // Keep highlighted option visible when navigating via keyboard
  useEffect(() => {
    if (!isOpen || !listRef.current) return;
    const activeItem = listRef.current.querySelector<HTMLElement>(
      `[data-option-index="${highlightedIndex}"]`
    );
    activeItem?.scrollIntoView({ block: 'nearest' });
  }, [highlightedIndex, isOpen]);

  const handleSearchKeyDown = (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (e.key === 'ArrowDown') {
      e.preventDefault();
      setHighlightedIndex((prev) =>
        filteredOptions.length > 0 ? (prev + 1) % filteredOptions.length : 0
      );
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      setHighlightedIndex((prev) =>
        filteredOptions.length > 0
          ? (prev - 1 + filteredOptions.length) % filteredOptions.length
          : 0
      );
    } else if (e.key === 'Enter') {
      e.preventDefault();
      const target = filteredOptions[highlightedIndex];
      if (target) selectOption(target.id);
    } else if (e.key === 'Escape') {
      e.preventDefault();
      closeMenu();
      triggerRef.current?.focus();
    } else if (e.key === 'Tab') {
      closeMenu();
    }
  };

  return (
    <>
      <button
        ref={triggerRef}
        type="button"
        onClick={() => (isOpen ? closeMenu() : openMenu())}
        onKeyDown={(e) => {
          if (e.key === 'ArrowDown' || e.key === 'Enter' || e.key === ' ') {
            e.preventDefault();
            openMenu();
          }
        }}
        aria-haspopup="listbox"
        aria-expanded={isOpen}
        className={`w-full px-3 py-2 text-xs font-medium border rounded-lg focus:outline-none focus:ring-2 transition-colors flex items-center justify-between gap-2 text-left ${triggerClassName}`}
        title={selectedLabel}
      >
        <span className="truncate">{selectedLabel}</span>
        <ChevronDown
          className={`w-3.5 h-3.5 shrink-0 opacity-70 transition-transform ${
            isOpen ? 'rotate-180' : ''
          }`}
        />
      </button>

      {isOpen &&
        menuStyle &&
        createPortal(
          <div
            ref={menuRef}
            style={{
              position: 'fixed',
              top: menuStyle.openUpward ? undefined : menuStyle.top,
              bottom: menuStyle.openUpward ? window.innerHeight - menuStyle.top : undefined,
              left: menuStyle.left,
              width: menuStyle.width,
              zIndex: 9999,
            }}
            className="bg-white border border-gray-300 rounded-xl shadow-xl overflow-hidden flex flex-col"
          >
            {/* Search input */}
            <div className="p-2 border-b border-gray-200 bg-gray-50/80">
              <div className="relative">
                <Search className="w-3.5 h-3.5 text-gray-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  ref={searchInputRef}
                  type="text"
                  value={query}
                  onChange={(e) => setQuery(e.target.value)}
                  onKeyDown={handleSearchKeyDown}
                  placeholder="Search master fields..."
                  className="w-full pl-8 pr-7 py-1.5 text-xs border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                />
                {query && (
                  <button
                    type="button"
                    onClick={() => {
                      setQuery('');
                      searchInputRef.current?.focus();
                    }}
                    className="absolute right-2 top-1/2 -translate-y-1/2 text-gray-400 hover:text-gray-600"
                    aria-label="Clear search"
                  >
                    <X className="w-3.5 h-3.5" />
                  </button>
                )}
              </div>
            </div>

            {/* Option List */}
            <div
              ref={listRef}
              role="listbox"
              className="max-h-60 overflow-y-auto py-1 divide-y divide-gray-50"
            >
              {filteredOptions.length === 0 ? (
                <div className="px-3 py-4 text-center text-xs text-gray-400">
                  No master columns match &ldquo;{query}&rdquo;
                </div>
              ) : (
                filteredOptions.map((opt, idx) => {
                  const isSelected = opt.id === value;
                  const isHighlighted = idx === highlightedIndex;
                  return (
                    <button
                      key={opt.id}
                      type="button"
                      role="option"
                      aria-selected={isSelected}
                      data-option-index={idx}
                      onMouseEnter={() => setHighlightedIndex(idx)}
                      onClick={() => selectOption(opt.id)}
                      className={`w-full px-3 py-2 text-left text-xs flex items-center justify-between gap-2 transition-colors ${
                        isSelected
                          ? 'bg-blue-50 text-blue-900 font-semibold'
                          : isHighlighted
                            ? 'bg-gray-100 text-gray-900'
                            : 'text-gray-700 hover:bg-gray-50'
                      }`}
                    >
                      <span
                        className={`truncate ${
                          opt.isIgnore ? 'italic text-gray-500 font-normal' : ''
                        }`}
                      >
                        {opt.label}
                      </span>
                      <span className="flex items-center gap-1.5 shrink-0">
                        {opt.alreadyUsedElsewhere && (
                          <span className="text-[10px] font-medium text-amber-700 bg-amber-50 border border-amber-200 px-1.5 py-0.5 rounded">
                            Used
                          </span>
                        )}
                        {isSelected && <Check className="w-3.5 h-3.5 text-blue-600" />}
                      </span>
                    </button>
                  );
                })
              )}
            </div>
          </div>,
          document.body
        )}
    </>
  );
};

import React, { useRef, useState, useEffect, useCallback } from 'react';
import { ChevronLeft, ChevronRight } from 'lucide-react';

interface ScrollableTableContainerProps {
  children: React.ReactNode;
  maxHeightClass?: string;
  className?: string;
}

/**
 * Wraps data tables with guaranteed horizontal scrolling plus a synchronized range slider
 * that automatically appears whenever table content overflows horizontally (e.g. many columns or browser zoom).
 */
export const ScrollableTableContainer: React.FC<ScrollableTableContainerProps> = ({
  children,
  maxHeightClass = '',
  className = '',
}) => {
  const scrollRef = useRef<HTMLDivElement | null>(null);
  const [scrollState, setScrollState] = useState({
    scrollLeft: 0,
    maxScroll: 0,
    hasOverflow: false,
  });

  const measure = useCallback(() => {
    const el = scrollRef.current;
    if (!el) return;
    const maxScroll = Math.max(0, el.scrollWidth - el.clientWidth);
    const hasOverflow = maxScroll > 2;
    setScrollState((prev) => {
      if (
        prev.scrollLeft === el.scrollLeft &&
        prev.maxScroll === maxScroll &&
        prev.hasOverflow === hasOverflow
      ) {
        return prev;
      }
      return {
        scrollLeft: el.scrollLeft,
        maxScroll,
        hasOverflow,
      };
    });
  }, []);

  useEffect(() => {
    const el = scrollRef.current;
    if (!el) return;
    measure();

    const observer = new ResizeObserver(() => measure());
    observer.observe(el);
    if (el.firstElementChild) {
      observer.observe(el.firstElementChild);
    }
    window.addEventListener('resize', measure);
    return () => {
      observer.disconnect();
      window.removeEventListener('resize', measure);
    };
  }, [measure, children]);

  const handleScroll = () => {
    const el = scrollRef.current;
    if (!el) return;
    const maxScroll = Math.max(0, el.scrollWidth - el.clientWidth);
    setScrollState({
      scrollLeft: el.scrollLeft,
      maxScroll,
      hasOverflow: maxScroll > 2,
    });
  };

  const handleSliderChange = (nextVal: number) => {
    const el = scrollRef.current;
    if (!el) return;
    el.scrollLeft = nextVal;
    setScrollState((prev) => ({ ...prev, scrollLeft: nextVal }));
  };

  const nudge = (delta: number) => {
    const el = scrollRef.current;
    if (!el) return;
    const next = Math.min(scrollState.maxScroll, Math.max(0, el.scrollLeft + delta));
    el.scrollTo({ left: next, behavior: 'smooth' });
  };

  const pct =
    scrollState.maxScroll > 0
      ? Math.round((scrollState.scrollLeft / scrollState.maxScroll) * 100)
      : 0;

  return (
    <div className={className}>
      <div
        ref={scrollRef}
        onScroll={handleScroll}
        className={`table-scroll-x overflow-x-auto ${maxHeightClass}`}
      >
        {children}
      </div>

      {scrollState.hasOverflow && (
        <div className="px-3 py-2 bg-gray-50 border-t border-gray-200 flex items-center gap-2.5 text-xs text-gray-500">
          <button
            type="button"
            onClick={() => nudge(-220)}
            disabled={scrollState.scrollLeft <= 0}
            className="p-1 rounded border border-gray-300 bg-white text-gray-600 hover:bg-gray-100 disabled:opacity-40 disabled:cursor-not-allowed transition-colors"
            title="Scroll table left"
            aria-label="Scroll table left"
          >
            <ChevronLeft className="w-3.5 h-3.5" />
          </button>
          <input
            type="range"
            min={0}
            max={scrollState.maxScroll}
            value={Math.min(scrollState.scrollLeft, scrollState.maxScroll)}
            onChange={(e) => handleSliderChange(Number(e.target.value))}
            aria-label="Horizontal table scroll slider"
            className="table-h-slider flex-1 h-2 rounded-lg cursor-pointer accent-blue-600"
          />
          <button
            type="button"
            onClick={() => nudge(220)}
            disabled={scrollState.scrollLeft >= scrollState.maxScroll - 1}
            className="p-1 rounded border border-gray-300 bg-white text-gray-600 hover:bg-gray-100 disabled:opacity-40 disabled:cursor-not-allowed transition-colors"
            title="Scroll table right"
            aria-label="Scroll table right"
          >
            <ChevronRight className="w-3.5 h-3.5" />
          </button>
          <span className="text-[11px] font-mono tabular-nums text-gray-400 w-9 text-right shrink-0">
            {pct}%
          </span>
        </div>
      )}
    </div>
  );
};

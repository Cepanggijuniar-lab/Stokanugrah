import React, { useEffect, useMemo, useRef, useState } from 'react';
import { ChevronDown, Search, X } from 'lucide-react';
import { MasterItem, computeSisaStok, computeTotalGramasi, formatQty } from '../types/inventory';

interface SearchableItemSelectProps {
  items: MasterItem[];
  selectedId: string;
  onSelect: (item: MasterItem | null) => void;
  placeholder?: string;
}

export const SearchableItemSelect: React.FC<SearchableItemSelectProps> = ({
  items,
  selectedId,
  onSelect,
  placeholder = 'Ketik & pilih nama barang dari Master Stok...',
}) => {
  const [open, setOpen] = useState(false);
  const [query, setQuery] = useState('');
  const containerRef = useRef<HTMLDivElement>(null);

  const selectedItem = useMemo(
    () => items.find((i) => i.id === selectedId) || null,
    [items, selectedId]
  );

  useEffect(() => {
    function handleOutside(e: PointerEvent) {
      if (containerRef.current && !containerRef.current.contains(e.target as Node)) {
        setOpen(false);
      }
    }
    document.addEventListener('pointerdown', handleOutside);
    return () => document.removeEventListener('pointerdown', handleOutside);
  }, []);

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return items;
    return items.filter(
      (i) =>
        i.namaBarang.toLowerCase().includes(q) ||
        i.kategori.toLowerCase().includes(q) ||
        i.satHitung.toLowerCase().includes(q) ||
        String(i.no).includes(q)
    );
  }, [items, query]);

  return (
    <div ref={containerRef} className="relative w-full">
      <div
        className="flex items-center gap-2 w-full min-h-[44px] px-3 py-2 rounded-lg border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 text-slate-900 dark:text-slate-100 focus-within:ring-2 focus-within:ring-[#1B365D] dark:focus-within:ring-sky-500 transition-shadow cursor-text"
        onClick={() => setOpen(true)}
      >
        <Search className="w-4 h-4 text-slate-400 shrink-0" />
        <input
          type="text"
          value={
            open
              ? query
              : selectedItem
              ? `${selectedItem.namaBarang} (${selectedItem.isiPerSat} ${selectedItem.satHitung})`
              : query
          }
          onFocus={() => {
            setOpen(true);
            setQuery('');
          }}
          onChange={(e) => {
            setQuery(e.target.value);
            setOpen(true);
          }}
          placeholder={placeholder}
          className="w-full bg-transparent text-sm outline-none placeholder:text-slate-400 dark:placeholder:text-slate-500"
        />
        {selectedItem && (
          <button
            type="button"
            onClick={(e) => {
              e.stopPropagation();
              onSelect(null);
              setQuery('');
              setOpen(true);
            }}
            aria-label="Hapus pilihan barang"
            className="p-1 text-slate-400 hover:text-slate-700 dark:hover:text-slate-200 rounded"
          >
            <X className="w-4 h-4" />
          </button>
        )}
        <ChevronDown
          className={`w-4 h-4 text-slate-400 shrink-0 transition-transform ${open ? 'rotate-180' : ''}`}
        />
      </div>

      {open && (
        <div className="absolute z-40 mt-1.5 w-full max-h-72 overflow-y-auto rounded-lg border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-900 shadow-lg sheet-scroll">
          {filtered.length === 0 ? (
            <div className="px-4 py-6 text-center text-sm text-slate-500 dark:text-slate-400">
              Barang &ldquo;{query}&rdquo; tidak ditemukan di Master Stok.
            </div>
          ) : (
            <ul className="divide-y divide-slate-100 dark:divide-slate-800">
              {filtered.map((item) => {
                const sisa = computeSisaStok(item);
                const totalGram = computeTotalGramasi(item);
                const isSelected = item.id === selectedId;
                return (
                  <li key={item.id}>
                    <button
                      type="button"
                      onPointerDown={(e) => e.preventDefault()}
                      onClick={() => {
                        onSelect(item);
                        setQuery('');
                        setOpen(false);
                      }}
                      className={`w-full text-left px-3.5 py-2.5 flex items-center justify-between gap-3 transition-colors ${
                        isSelected
                          ? 'bg-sky-50 dark:bg-sky-950/60 text-slate-900 dark:text-white'
                          : 'hover:bg-slate-50 dark:hover:bg-slate-800/70'
                      }`}
                    >
                      <div className="min-w-0">
                        <div className="text-sm font-semibold text-slate-900 dark:text-slate-100 truncate">
                          {item.no}. {item.namaBarang}
                        </div>
                        <div className="text-xs text-slate-500 dark:text-slate-400 flex items-center gap-1.5 truncate">
                          <span>{item.kategori}</span>
                          <span aria-hidden="true">·</span>
                          <span>
                            Standar: {formatQty(item.isiPerSat)} {item.satHitung}/pack
                          </span>
                        </div>
                      </div>
                      <div className="text-right shrink-0">
                        <div
                          className={`text-xs font-mono-num font-semibold ${
                            sisa < 0
                              ? 'text-rose-600 dark:text-rose-400'
                              : sisa === 0
                              ? 'text-amber-600 dark:text-amber-400'
                              : 'text-slate-700 dark:text-slate-300'
                          }`}
                        >
                          Sisa: {formatQty(sisa)} sat
                        </div>
                        <div className="text-[11px] font-mono-num text-slate-500 dark:text-slate-400">
                          {formatQty(totalGram)} {item.satHitung}
                        </div>
                      </div>
                    </button>
                  </li>
                );
              })}
            </ul>
          )}
        </div>
      )}
    </div>
  );
};

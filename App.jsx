import React, { useState, useMemo, useCallback } from 'react';
import { Plus, Trash2, TrendingUp, Settings2, Package, Download } from 'lucide-react';
import * as XLSX from 'xlsx';

const PRICE_LIST = [{"name": "Avicenna® ОмеКап", "cost": 408.53, "rrc": 2990.0, "opt": 1790.0, "optDiscounted": 1790.0}, {"name": "Avicenna® ОмеМакс с витамином D3 (омега-3 в высокой концентрации + 600 МЕ Д3)", "cost": 601.26, "rrc": 5190.0, "opt": 3390.0, "optDiscounted": 3390.0}, {"name": "Avicenna® ОмеВип Кидс (сироп для детей с 3-х лет)", "cost": 267.32, "rrc": 2690.0, "opt": 1490.0, "optDiscounted": 1490.0}, {"name": "Avicenna® Омега-3 со вкусом апельсина (омега-3 в высокой концентрации для всей семьи с 3-х лет)", "cost": 457.26, "rrc": 3190.0, "opt": 1990.0, "optDiscounted": 1990.0}, {"name": "Avicenna® Гиносел (гинкго билоба, селен, омега-3 и комплекс витаминов В)", "cost": 413.74, "rrc": 4090.0, "opt": 2190.0, "optDiscounted": 2190.0}, {"name": "Avicenna® Момордика Харанция (экстракт горькой дыни, натуральное гипокликемическое средство)", "cost": 361.65, "rrc": 3290.0, "opt": 1790.0, "optDiscounted": 1790.0}, {"name": "Avicenna® Д МАКС 2", "cost": 189.76, "rrc": 2090.0, "opt": 1290.0, "optDiscounted": 1290.0}, {"name": "Avicenna® Д МАКС 5", "cost": 200.18, "rrc": 2990.0, "opt": 1890.0, "optDiscounted": 1890.0}, {"name": "Avicenna® Д МАКС 10", "cost": 215.8, "rrc": 3490.0, "opt": 2190.0, "optDiscounted": 2190.0}, {"name": "Avicenna® Витамин К2 MK-7 100 мгк", "cost": 349.59, "rrc": 2690.0, "opt": 1690.0, "optDiscounted": 1690.0}, {"name": "Avicenna® Кальций Магний Цинк с витамином Д3 и К2", "cost": 351.24, "rrc": 2590.0, "opt": 1690.0, "optDiscounted": 1690.0}, {"name": "Avicenna® Глюкозамин Хондроитин MSM и Гиаулороновая кислота", "cost": 372.07, "rrc": 2590.0, "opt": 1690.0, "optDiscounted": 1690.0}, {"name": "Avicenna® ПауМакс(красный женьшень, прополис, маточное молочко, плоды шиповника, витамин С)", "cost": 179.34, "rrc": 2690.0, "opt": 1590.0, "optDiscounted": 1590.0}, {"name": "Avicenna Curcumin Plus", "cost": 507.5, "rrc": 4890.0, "opt": 2490.0, "optDiscounted": 2490.0}, {"name": "Avicenna® АМД (артишок, молочный чертополох, одуванчик) здоровье печени", "cost": 372.07, "rrc": 2690.0, "opt": 1690.0, "optDiscounted": 1690.0}, {"name": "Avicenna® Пиколинат цинка 25 мг", "cost": 236.64, "rrc": 1990.0, "opt": 1190.0, "optDiscounted": 1190.0}, {"name": "Avicenna® Хелатное железо 27 мг", "cost": 293.94, "rrc": 2690.0, "opt": 1490.0, "optDiscounted": 1490.0}, {"name": "Avicenna® Масло черного тмина", "cost": 425.11, "rrc": 3390.0, "opt": 2090.0, "optDiscounted": 2090.0}, {"name": "Avicenna® Мелатонин 3 мг", "cost": 282.0, "rrc": 2190.0, "opt": 1290.0, "optDiscounted": 1290.0}, {"name": "Avicenna® ОмниТес витамины для глаз", "cost": 717.7, "rrc": 2890.0, "opt": 1990.0, "optDiscounted": 1990.0}, {"name": "Avicenna® Омега-3 с Коэнзимом OmeQ10", "cost": 517.92, "rrc": 4190.0, "opt": 3090.0, "optDiscounted": 3090.0}, {"name": "Avicenna® РемиФрау витамины для женщин", "cost": 265.59, "rrc": 1990.0, "opt": 1290.0, "optDiscounted": 1290.0}, {"name": "Avicenna® Форм с L-карнитином", "cost": 330.4, "rrc": 2290.0, "opt": 1390.0, "optDiscounted": 1390.0}, {"name": "Avicenna® MagneMax/Магний с витаминами В6 и D3", "cost": 455.41, "rrc": 3190.0, "opt": 2090.0, "optDiscounted": 2090.0}, {"name": "BE BRAVE® by DR. DAVIDIAN Пробиотики для женщин", "cost": 299.19, "rrc": 2390.0, "opt": 1590.0, "optDiscounted": 1590.0}, {"name": "BE BRAVE® by DR. DAVIDIAN Пробиотики для кишечника", "cost": 281.5, "rrc": 2290.0, "opt": 1490.0, "optDiscounted": 1490.0}, {"name": "BE BRAVE® by DR. DAVIDIAN пиколинат хрома 250 мкг", "cost": 174.13, "rrc": 1490.0, "opt": 990.0, "optDiscounted": 990.0}, {"name": "BE BRAVE® by DR. DAVIDIAN Vitamin C 500 мг", "cost": 330.4, "rrc": 2290.0, "opt": 1390.0, "optDiscounted": 1390.0}, {"name": "BE BRAVE® by DR. DAVIDIAN Vitamin B12 спрей", "cost": 134.73, "rrc": 2290.0, "opt": 1390.0, "optDiscounted": 1390.0}, {"name": "BE BRAVE® by DR. DAVIDIAN Vitamin D3 500 IU", "cost": 134.73, "rrc": 1390.0, "opt": 890.0, "optDiscounted": 890.0}, {"name": "BE BRAVE® by DR. DAVIDIAN Йод (Иодид калия) 150 мкг", "cost": 161.58, "rrc": 1390.0, "opt": 990.0, "optDiscounted": 990.0}, {"name": "BE BRAVE® by DR. DAVIDIAN Магний бисглицинат хелат 200 мг", "cost": 424.16, "rrc": 2890.0, "opt": 1790.0, "optDiscounted": 1790.0}, {"name": "BE BRAVE® BE BEAUTY Омолаживающий крем с комплексом пептидов дневной", "cost": 509.0, "rrc": 3390.0, "opt": 1850.0, "optDiscounted": 1850.0}, {"name": "BE BRAVE® BE BEAUTY Пептидная сыворотка с комплексом AHA-кислот витамином D и С ночная", "cost": 520.0, "rrc": 3590.0, "opt": 1900.0, "optDiscounted": 1900.0}, {"name": "BE BRAVE® BE BEAUTY Увлажняющий крем для тела", "cost": 473.0, "rrc": 2390.0, "opt": 1350.0, "optDiscounted": 1350.0}];

const DEFERRED_OPTIONS = [
  { days: 14, markup: 2 },
  { days: 30, markup: 4 },
  { days: 60, markup: 7 },
];

let uid = 0;
const nextId = () => `row-${Date.now()}-${uid++}`;

const fmt = (n) => {
  if (n === null || n === undefined || isNaN(n)) return '—';
  return new Intl.NumberFormat('ru-RU', { maximumFractionDigits: 0 }).format(n);
};
const fmtPct = (n) => {
  if (n === null || n === undefined || isNaN(n)) return '—';
  return `${n.toFixed(1)}%`;
};

function emptyRow() {
  return { id: nextId(), name: '', custom: true, qty: 1, rrc: 0, opt: 0, cost: 0, discountPct: 0 };
}

function rowFromPriceItem(item) {
  return {
    id: nextId(),
    name: item.name,
    custom: false,
    qty: 1,
    rrc: item.rrc ?? 0,
    opt: item.opt ?? 0,
    cost: item.cost ?? 0,
    discountPct: 0,
  };
}

function clampPct(v) {
  const n = Number(v);
  if (isNaN(n)) return 0;
  return Math.max(0, Math.min(100, n));
}

export default function MarginCalculator() {
  const [discountMode, setDiscountMode] = useState('single'); // 'single' | 'perItem'
  const [globalDiscountPct, setGlobalDiscountPct] = useState(0);

  const [paymentType, setPaymentType] = useState('prepay'); // 'prepay' | 'deferred'
  const [prepayDiscountPct, setPrepayDiscountPct] = useState(0);
  const [deferredDays, setDeferredDays] = useState(30);
  const [deferredOptions, setDeferredOptions] = useState(DEFERRED_OPTIONS);
  const [showSettings, setShowSettings] = useState(false);

  const [rows, setRows] = useState([]);
  const [search, setSearch] = useState('');

  const filteredCatalog = useMemo(() => {
    if (!search.trim()) return PRICE_LIST;
    const q = search.toLowerCase();
    return PRICE_LIST.filter((p) => p.name.toLowerCase().includes(q));
  }, [search]);

  const addFromCatalog = useCallback((item) => {
    setRows((prev) => {
      const existing = prev.find((r) => !r.custom && r.name === item.name);
      if (existing) {
        return prev.map((r) => (r.id === existing.id ? { ...r, qty: r.qty + 1 } : r));
      }
      return [...prev, rowFromPriceItem(item)];
    });
  }, []);

  const addCustomRow = useCallback(() => {
    setRows((prev) => [...prev, emptyRow()]);
  }, []);

  const updateRow = useCallback((id, patch) => {
    setRows((prev) => prev.map((r) => (r.id === id ? { ...r, ...patch } : r)));
  }, []);

  const removeRow = useCallback((id) => {
    setRows((prev) => prev.filter((r) => r.id !== id));
  }, []);

  const clearAll = useCallback(() => {
    if (rows.length === 0) return;
    if (window.confirm('Очистить весь расчёт?')) setRows([]);
  }, [rows.length]);

  const deferredMarkupPct = useMemo(() => {
    const opt = deferredOptions.find((d) => d.days === deferredDays);
    return opt ? opt.markup : 0;
  }, [deferredOptions, deferredDays]);

  const paymentAdjustmentPct = paymentType === 'prepay' ? -prepayDiscountPct : deferredMarkupPct;

  const computedRows = useMemo(() => {
    return rows.map((r) => {
      const volumeDiscount = discountMode === 'single' ? globalDiscountPct : r.discountPct;
      const individualPrice = r.opt * (1 - (volumeDiscount || 0) / 100);
      const finalPrice = individualPrice * (1 + paymentAdjustmentPct / 100);
      const sum = finalPrice * r.qty;
      const costSum = r.cost * r.qty;
      const marginRub = finalPrice - r.cost;
      const marginPct = finalPrice > 0 ? (marginRub / finalPrice) * 100 : 0;
      return { ...r, volumeDiscount: volumeDiscount || 0, individualPrice, finalPrice, sum, costSum, marginRub, marginPct };
    });
  }, [rows, discountMode, globalDiscountPct, paymentAdjustmentPct]);

  const totals = useMemo(() => {
    const totalQty = computedRows.reduce((a, r) => a + (Number(r.qty) || 0), 0);
    const totalSum = computedRows.reduce((a, r) => a + r.sum, 0);
    const totalCost = computedRows.reduce((a, r) => a + r.costSum, 0);
    const totalMargin = totalSum - totalCost;
    const avgMarginPct = totalSum > 0 ? (totalMargin / totalSum) * 100 : 0;
    return { totalQty, totalSum, totalCost, totalMargin, avgMarginPct };
  }, [computedRows]);

  const paymentLabel =
    paymentType === 'prepay'
      ? `Предоплата 100%${prepayDiscountPct ? ` (скидка ${prepayDiscountPct}%)` : ''}`
      : `Отсрочка платежа ${deferredDays} дней (+${deferredMarkupPct}%)`;

  const exportCalculation = useCallback(() => {
    const wb = XLSX.utils.book_new();
    const aoa = [];
    aoa.push(['Расчёт маржи']);
    aoa.push([`Условия оплаты: ${paymentLabel}`]);
    aoa.push([]);
    aoa.push(['№', 'Наименование', 'Кол-во', 'Опт', 'Скидка %', 'Индив. цена', 'Финал. цена', 'Сумма', 'Себестоимость', 'Маржа ₽', 'Маржа %']);
    computedRows.forEach((r, i) => {
      aoa.push([
        i + 1,
        r.name,
        r.qty,
        Math.round(r.opt),
        r.volumeDiscount,
        Math.round(r.individualPrice),
        Math.round(r.finalPrice),
        Math.round(r.sum),
        Math.round(r.costSum),
        Math.round(r.sum - r.costSum),
        Number(r.marginPct.toFixed(1)),
      ]);
    });
    aoa.push(['', 'Итого:', totals.totalQty, '', '', '', '', Math.round(totals.totalSum), Math.round(totals.totalCost), Math.round(totals.totalMargin), Number(totals.avgMarginPct.toFixed(1))]);

    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws['!cols'] = [{ wch: 5 }, { wch: 55 }, { wch: 8 }, { wch: 10 }, { wch: 9 }, { wch: 11 }, { wch: 11 }, { wch: 12 }, { wch: 13 }, { wch: 10 }, { wch: 9 }];
    XLSX.utils.book_append_sheet(wb, ws, 'Расчёт');
    XLSX.writeFile(wb, `Raschet_marzhi_${new Date().toISOString().slice(0, 10)}.xlsx`);
  }, [computedRows, totals, paymentLabel]);

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900">
      <div className="max-w-6xl mx-auto p-4 sm:p-6 space-y-5">
        {/* Header */}
        <header className="flex items-center justify-between flex-wrap gap-3">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 rounded-lg bg-emerald-600 flex items-center justify-center text-white">
              <Package size={20} />
            </div>
            <div>
              <h1 className="text-lg font-semibold leading-tight">Расчётчик маржи</h1>
              <p className="text-sm text-slate-500">Avicenna® / BE BRAVE® — быстрый внутренний расчёт</p>
            </div>
          </div>
          <button
            onClick={exportCalculation}
            disabled={rows.length === 0}
            className="inline-flex items-center gap-2 bg-slate-700 hover:bg-slate-800 disabled:opacity-40 disabled:cursor-not-allowed text-white px-4 py-2.5 rounded-lg font-medium text-sm transition-colors shadow-sm"
          >
            <Download size={16} /> Скачать расчёт (.xlsx)
          </button>
        </header>

        <div className="grid grid-cols-1 lg:grid-cols-3 gap-5">
          {/* Left: catalog */}
          <div className="lg:col-span-1 space-y-5">
            <section className="bg-white rounded-xl border border-slate-200 p-4">
              <h2 className="text-sm font-semibold text-slate-700 mb-3">Прайс-лист</h2>
              <input
                type="text"
                placeholder="Поиск товара..."
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                className="w-full text-sm border border-slate-200 rounded-md px-3 py-2 mb-2.5 focus:outline-none focus:ring-2 focus:ring-emerald-400"
              />
              <div className="max-h-[28rem] overflow-y-auto space-y-1 -mx-1 px-1">
                {filteredCatalog.map((item) => (
                  <button
                    key={item.name}
                    onClick={() => addFromCatalog(item)}
                    className="w-full text-left text-xs px-2.5 py-2 rounded-md hover:bg-emerald-50 border border-transparent hover:border-emerald-200 transition-colors flex items-center justify-between gap-2 group"
                  >
                    <span className="text-slate-700 line-clamp-2">{item.name}</span>
                    <Plus size={14} className="text-slate-300 group-hover:text-emerald-600 shrink-0" />
                  </button>
                ))}
                {filteredCatalog.length === 0 && (
                  <p className="text-xs text-slate-400 px-2 py-3 text-center">Ничего не найдено</p>
                )}
              </div>
              <button
                onClick={addCustomRow}
                className="w-full mt-3 text-xs font-medium text-emerald-700 border border-dashed border-emerald-300 rounded-md py-2 hover:bg-emerald-50 transition-colors flex items-center justify-center gap-1.5"
              >
                <Plus size={14} /> Добавить позицию вручную
              </button>
            </section>
          </div>

          {/* Right: table + totals + discount/payment settings */}
          <div className="lg:col-span-2 space-y-5">
            <section className="bg-white rounded-xl border border-slate-200 overflow-hidden">
              <div className="px-4 py-3 border-b border-slate-100 flex items-center justify-between">
                <h2 className="text-sm font-semibold text-slate-700">Состав расчёта</h2>
                <div className="flex items-center gap-3">
                  <span className="text-xs text-slate-400">{rows.length} позиций</span>
                  {rows.length > 0 && (
                    <button onClick={clearAll} className="text-xs text-red-500 hover:text-red-600 font-medium">
                      Очистить всё
                    </button>
                  )}
                </div>
              </div>

              {rows.length === 0 ? (
                <div className="p-10 text-center text-sm text-slate-400">
                  Добавьте товары из прайс-листа слева или вручную
                </div>
              ) : (
                <div className="overflow-x-auto">
                  <table className="w-full text-xs">
                    <thead className="bg-slate-50 text-slate-500 sticky top-0">
                      <tr>
                        <th className="text-left font-medium px-3 py-2 min-w-[200px]">Наименование</th>
                        <th className="text-right font-medium px-2 py-2 w-16">Кол-во</th>
                        <th className="text-right font-medium px-2 py-2 w-20">РРЦ</th>
                        <th className="text-right font-medium px-2 py-2 w-20">Опт</th>
                        {discountMode === 'perItem' && (
                          <th className="text-right font-medium px-2 py-2 w-20">Скидка %</th>
                        )}
                        <th className="text-right font-medium px-2 py-2 w-24">Индив. цена</th>
                        <th className="text-right font-medium px-2 py-2 w-24 bg-slate-100">Финал. цена</th>
                        <th className="text-right font-medium px-2 py-2 w-24">Сумма</th>
                        <th className="text-right font-medium px-2 py-2 w-22">Себест.</th>
                        <th className="text-right font-medium px-2 py-2 w-20 text-amber-700">Маржа %</th>
                        <th className="px-2 py-2 w-8"></th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {computedRows.map((row) => (
                        <RowEditor
                          key={row.id}
                          row={row}
                          discountMode={discountMode}
                          onUpdate={(patch) => updateRow(row.id, patch)}
                          onRemove={() => removeRow(row.id)}
                        />
                      ))}
                    </tbody>
                  </table>
                </div>
              )}
            </section>

            {/* Discount settings — moved below */}
            <section className="bg-white rounded-xl border border-slate-200 p-4">
              <h2 className="text-sm font-semibold text-slate-700 mb-3 flex items-center gap-2">
                <TrendingUp size={15} /> Скидка за объём
              </h2>
              <div className="flex gap-2 mb-3">
                <button
                  onClick={() => setDiscountMode('single')}
                  className={`flex-1 text-xs font-medium py-2 rounded-md border transition-colors ${
                    discountMode === 'single'
                      ? 'bg-emerald-600 text-white border-emerald-600'
                      : 'bg-white text-slate-600 border-slate-200 hover:border-slate-300'
                  }`}
                >
                  Единая на расчёт
                </button>
                <button
                  onClick={() => setDiscountMode('perItem')}
                  className={`flex-1 text-xs font-medium py-2 rounded-md border transition-colors ${
                    discountMode === 'perItem'
                      ? 'bg-emerald-600 text-white border-emerald-600'
                      : 'bg-white text-slate-600 border-slate-200 hover:border-slate-300'
                  }`}
                >
                  По позициям
                </button>
              </div>
              {discountMode === 'single' ? (
                <label className="block max-w-xs">
                  <span className="text-xs text-slate-500 font-medium block mb-1">Скидка от Оптовой цены, %</span>
                  <input
                    type="number"
                    value={globalDiscountPct}
                    onChange={(e) => setGlobalDiscountPct(clampPct(e.target.value))}
                    className="w-full text-sm border border-slate-200 rounded-md px-2.5 py-1.5 focus:outline-none focus:ring-2 focus:ring-emerald-400"
                  />
                </label>
              ) : (
                <p className="text-xs text-slate-500">Скидка задаётся отдельно для каждой позиции в таблице выше.</p>
              )}
            </section>

            <section className="bg-white rounded-xl border border-slate-200 p-4">
              <div className="flex items-center justify-between mb-3">
                <h2 className="text-sm font-semibold text-slate-700">Формат оплаты</h2>
                <button
                  onClick={() => setShowSettings((s) => !s)}
                  className="text-slate-400 hover:text-slate-600"
                  title="Настроить варианты отсрочки"
                >
                  <Settings2 size={15} />
                </button>
              </div>
              <div className="flex gap-2 mb-3 max-w-sm">
                <button
                  onClick={() => setPaymentType('prepay')}
                  className={`flex-1 text-xs font-medium py-2 rounded-md border transition-colors ${
                    paymentType === 'prepay'
                      ? 'bg-blue-600 text-white border-blue-600'
                      : 'bg-white text-slate-600 border-slate-200 hover:border-slate-300'
                  }`}
                >
                  Предоплата
                </button>
                <button
                  onClick={() => setPaymentType('deferred')}
                  className={`flex-1 text-xs font-medium py-2 rounded-md border transition-colors ${
                    paymentType === 'deferred'
                      ? 'bg-amber-600 text-white border-amber-600'
                      : 'bg-white text-slate-600 border-slate-200 hover:border-slate-300'
                  }`}
                >
                  Отсрочка
                </button>
              </div>

              {paymentType === 'prepay' ? (
                <label className="block max-w-xs">
                  <span className="text-xs text-slate-500 font-medium block mb-1">Скидка за предоплату, %</span>
                  <input
                    type="number"
                    value={prepayDiscountPct}
                    onChange={(e) => setPrepayDiscountPct(clampPct(e.target.value))}
                    className="w-full text-sm border border-slate-200 rounded-md px-2.5 py-1.5 focus:outline-none focus:ring-2 focus:ring-emerald-400"
                  />
                </label>
              ) : (
                <div className="space-y-2 max-w-sm">
                  <label className="text-xs text-slate-500 font-medium">Срок отсрочки</label>
                  <div className="flex gap-1.5">
                    {deferredOptions.map((opt) => (
                      <button
                        key={opt.days}
                        onClick={() => setDeferredDays(opt.days)}
                        className={`flex-1 text-xs py-2 rounded-md border transition-colors ${
                          deferredDays === opt.days
                            ? 'bg-amber-600 text-white border-amber-600'
                            : 'bg-white text-slate-600 border-slate-200 hover:border-slate-300'
                        }`}
                      >
                        {opt.days} дн.
                      </button>
                    ))}
                  </div>
                  <p className="text-xs text-slate-400">Надбавка: +{deferredMarkupPct}% к индивидуальной цене</p>
                </div>
              )}

              {showSettings && (
                <div className="mt-3 pt-3 border-t border-slate-100 space-y-2 max-w-sm">
                  <p className="text-xs font-medium text-slate-500 mb-1">Надбавки за отсрочку (редактируемые)</p>
                  {deferredOptions.map((opt, idx) => (
                    <div key={opt.days} className="flex items-center gap-2">
                      <span className="text-xs text-slate-500 w-16">{opt.days} дней</span>
                      <input
                        type="number"
                        value={opt.markup}
                        onChange={(e) => {
                          const v = Number(e.target.value);
                          setDeferredOptions((prev) => prev.map((o, i) => (i === idx ? { ...o, markup: v } : o)));
                        }}
                        className="w-full text-sm border border-slate-200 rounded px-2 py-1 focus:outline-none focus:ring-2 focus:ring-amber-400"
                      />
                      <span className="text-xs text-slate-400">%</span>
                    </div>
                  ))}
                </div>
              )}

              {rows.length > 0 && (
                <p className="text-xs text-slate-500 mt-3 pt-3 border-t border-slate-100">
                  Текущие условия: <span className="font-medium text-slate-700">{paymentLabel}</span>
                </p>
              )}
            </section>

            {/* Totals — moved to the very bottom */}
            {rows.length > 0 && (
              <section className="grid grid-cols-2 sm:grid-cols-4 gap-3">
                <StatCard label="Позиций / шт." value={`${rows.length} / ${fmt(totals.totalQty)}`} />
                <StatCard label="Сумма" value={`${fmt(totals.totalSum)} ₽`} accent />
                <StatCard label="Маржа, ₽" value={`${fmt(totals.totalMargin)} ₽`} muted />
                <StatCard label="Средняя маржа" value={fmtPct(totals.avgMarginPct)} muted />
              </section>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}

function StatCard({ label, value, accent, muted }) {
  return (
    <div
      className={`rounded-xl p-3.5 border ${
        accent ? 'bg-emerald-600 border-emerald-600 text-white' : 'bg-white border-slate-200'
      }`}
    >
      <p className={`text-[11px] font-medium mb-1 ${accent ? 'text-emerald-50' : 'text-slate-400'}`}>{label}</p>
      <p className={`text-base font-semibold ${accent ? 'text-white' : muted ? 'text-slate-600' : 'text-slate-900'}`}>
        {value}
      </p>
    </div>
  );
}

function RowEditor({ row, discountMode, onUpdate, onRemove }) {
  const marginColor = row.marginPct < 20 ? 'text-red-600' : row.marginPct < 40 ? 'text-amber-600' : 'text-emerald-600';

  return (
    <tr className="hover:bg-slate-50">
      <td className="px-3 py-2">
        {row.custom ? (
          <input
            type="text"
            value={row.name}
            placeholder="Название позиции"
            onChange={(e) => onUpdate({ name: e.target.value })}
            className="w-full text-xs border border-slate-200 rounded px-2 py-1 focus:outline-none focus:ring-1 focus:ring-emerald-400"
          />
        ) : (
          <span className="text-slate-700 line-clamp-2">{row.name}</span>
        )}
      </td>
      <td className="px-2 py-2">
        <input
          type="number"
          min="0"
          value={row.qty}
          onChange={(e) => onUpdate({ qty: Number(e.target.value) || 0 })}
          className="w-full text-right text-xs border border-slate-200 rounded px-1.5 py-1 focus:outline-none focus:ring-1 focus:ring-emerald-400"
        />
      </td>
      <td className="px-2 py-2">
        {row.custom ? (
          <input
            type="number"
            value={row.rrc}
            onChange={(e) => onUpdate({ rrc: Number(e.target.value) || 0 })}
            className="w-full text-right text-xs border border-slate-200 rounded px-1.5 py-1 focus:outline-none focus:ring-1 focus:ring-emerald-400"
          />
        ) : (
          <span className="block text-right text-slate-600">{fmt(row.rrc)}</span>
        )}
      </td>
      <td className="px-2 py-2">
        {row.custom ? (
          <input
            type="number"
            value={row.opt}
            onChange={(e) => onUpdate({ opt: Number(e.target.value) || 0 })}
            className="w-full text-right text-xs border border-slate-200 rounded px-1.5 py-1 focus:outline-none focus:ring-1 focus:ring-emerald-400"
          />
        ) : (
          <span className="block text-right text-slate-600">{fmt(row.opt)}</span>
        )}
      </td>
      {discountMode === 'perItem' && (
        <td className="px-2 py-2">
          <input
            type="number"
            min="0"
            max="100"
            value={row.discountPct}
            onChange={(e) => onUpdate({ discountPct: clampPct(e.target.value) })}
            className="w-full text-right text-xs border border-slate-200 rounded px-1.5 py-1 focus:outline-none focus:ring-1 focus:ring-emerald-400"
          />
        </td>
      )}
      <td className="px-2 py-2 text-right text-slate-600">{fmt(row.individualPrice)}</td>
      <td className="px-2 py-2 text-right font-medium text-slate-900 bg-slate-50">{fmt(row.finalPrice)}</td>
      <td className="px-2 py-2 text-right font-medium text-slate-900">{fmt(row.sum)}</td>
      <td className="px-2 py-2 text-right text-slate-500">{fmt(row.costSum)}</td>
      <td className={`px-2 py-2 text-right font-medium ${marginColor}`}>{fmtPct(row.marginPct)}</td>
      <td className="px-2 py-2 text-center">
        <button onClick={onRemove} className="text-slate-300 hover:text-red-500 transition-colors">
          <Trash2 size={14} />
        </button>
      </td>
    </tr>
  );
}

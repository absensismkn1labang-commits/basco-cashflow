import React, { useState, useMemo, useEffect } from 'react';
import { 
  TrendingUp, 
  TrendingDown, 
  Wallet, 
  Search, 
  Filter, 
  Calendar, 
  Plus, 
  Edit2, 
  Trash2, 
  Tag, 
  ChevronLeft, 
  ChevronRight, 
  ChevronUp,
  ChevronDown, 
  Download, 
  Printer,
  Sparkles,
  X,
  AlertTriangle,
  Info,
  Briefcase,
  BarChart2,
  LineChart as LineChartIcon,
  Send,
  MessageSquare,
  User,
  Bot,
  RefreshCw,
  Calculator,
  SlidersHorizontal,
  Check,
  Target,
  CheckCircle2,
  Award,
  Zap,
  CreditCard,
  Clock,
  ShieldCheck,
  ShieldAlert,
  ShoppingCart,
  FileText,
  Eye,
  Coffee,
  UserCheck,
  Users,
  ArrowRightLeft,
  ArrowRight
} from 'lucide-react';
import jsPDF from 'jspdf';
import html2canvas from 'html2canvas';
import {
  ResponsiveContainer,
  BarChart,
  Bar,
  PieChart as RechartsPieChart,
  Pie,
  Cell,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip as RechartsTooltip,
} from 'recharts';
import { Transaction, CATEGORIES, CafeRatioCategoryConfig } from '../types';
import WeeklyFinancialReportCard from './WeeklyFinancialReportCard';
import CafeRatioSettingsModal from './CafeRatioSettingsModal';
import { 
  computeCafeMetricsWithConfig, 
  DEFAULT_CAFE_RATIO_CONFIG,
  detectCategoryGroup
} from '../utils/cafeKpiUtils';
import { loadCloudSlot, saveCloudSlot, pullDailySalesFromCloud } from '../utils/cloudSync';

interface DashboardDailySaleRecord {
  id?: string;
  tanggal?: string;
  cups?: number;
  omset?: number;
  hppTotal?: number;
  menuSales?: { terjual?: number }[];
}

const getDashboardEffectiveCups = (rec?: DashboardDailySaleRecord | null): number => {
  if (!rec) return 0;
  if (Array.isArray(rec.menuSales) && rec.menuSales.length > 0) {
    const calc = rec.menuSales.reduce((s, ms) => s + (Number(ms?.terjual) || 0), 0);
    if (calc > 0) return calc;
  }
  const raw = Number(rec.cups) || 0;
  return raw > 0 && raw < 50000 ? raw : 0;
};
import { 
  formatRupiah, 
  formatLocalDate, 
  parseDateString,
  getFinancialSummary, 
  aggregateMonthlyData, 
  getCategorySpendDistribution,
  CategoryDistribution
} from '../utils';
import { 
  getStoredDebts, 
  calculateDebtFinancialMetrics, 
  getDueDateStatus 
} from '../utils/debtUtils';
import { 
  SHOPPING_LIST_STORAGE_KEY, 
  DEFAULT_SHOPPING_ITEMS, 
  computeShoppingMetrics 
} from '../utils/shoppingListData';
import {
  generateSmartCashflowSummary,
  generateSmartCashflowChatReply,
  getSavedAiProvider,
  setSavedAiProvider,
  type AiProvider,
} from '../utils/aiAssistantEngine';

const CustomRechartsTooltip = ({ active, payload }: any) => {
  if (active && payload && payload.length) {
    const data = payload[0].payload;
    return (
      <div className="bg-slate-900 text-white p-2.5 rounded shadow-xl border border-slate-800 text-[10px] space-y-1 select-none font-sans min-w-[150px]">
        <p className="font-bold border-b border-slate-800 pb-1 mb-1 text-slate-300">
          {data.monthLong}
        </p>
        <div className="flex justify-between space-x-4">
          <span className="text-slate-400 font-bold">Pemasukan (IN):</span>
          <span className="font-bold text-emerald-400 font-mono">{formatRupiah(data.debit)}</span>
        </div>
        <div className="flex justify-between space-x-4">
          <span className="text-slate-400 font-bold">Pengeluaran (OUT):</span>
          <span className="font-bold text-rose-400 font-mono">{formatRupiah(data.kredit)}</span>
        </div>
        <div className="flex justify-between space-x-4 border-t border-slate-800 pt-1 mt-1 font-semibold">
          <span className="text-slate-400 font-bold">Arus Bersih:</span>
          <span className={data.saldo >= 0 ? "text-emerald-400 font-mono" : "text-rose-400 font-mono"}>
            {formatRupiah(data.saldo)}
          </span>
        </div>
      </div>
    );
  }
  return null;
};

interface DashboardProps {
  transactions: Transaction[];
  onAddTransaction: () => void;
  onEditTransaction: (t: Transaction) => void;
  onDeleteTransaction: (id: string) => Promise<void>;
  spreadsheetUrl: string | null;
  categories: string[];
  onManageCategories: () => void;
  onNavigateToDebt?: () => void;
  onNavigateToShopping?: () => void;
  onRefresh?: () => Promise<void>;
  isLoadingData?: boolean;
  onSwitchRole?: (role: 'owner' | 'manager' | 'barista') => void;
}

export default function Dashboard({ 
  transactions, 
  onAddTransaction, 
  onEditTransaction, 
  onDeleteTransaction,
  spreadsheetUrl,
  categories,
  onManageCategories,
  onNavigateToDebt,
  onNavigateToShopping,
  onRefresh,
  isLoadingData,
  onSwitchRole
}: DashboardProps) {
  
  // Shopping items notification metrics from Sheet 4
  const shoppingMetrics = useMemo(() => {
    try {
      const saved = localStorage.getItem(SHOPPING_LIST_STORAGE_KEY);
      const items = saved ? JSON.parse(saved) : DEFAULT_SHOPPING_ITEMS;
      if (Array.isArray(items)) {
        return computeShoppingMetrics(items);
      }
    } catch {}
    return {
      totalItems: 0,
      needToBuyCount: 0,
      urgentCount: 0,
      purchasedCount: 0,
      totalEstimatedBudget: 0,
      lowStockItemsCount: 0
    };
  }, []);

  // States for filters
  const [searchTerm, setSearchTerm] = useState('');
  const [selectedCategory, setSelectedCategory] = useState<string>('all');
  const [startDate, setStartDate] = useState('');
  const [endDate, setEndDate] = useState('');
  const [filterType, setFilterType] = useState<'all' | 'debit' | 'kredit'>('all');
  const [quickFilter, setQuickFilter] = useState<'all' | 'this_month' | 'last_month' | 'this_year'>('all');
  const [filterOpMan, setFilterOpMan] = useState<'all' | 'Operasional' | 'Manajemen' | '-'>('all');
  const [selectedMonth, setSelectedMonth] = useState<string>(() => {
    return localStorage.getItem('aruskas_selected_dashboard_month') || 'all';
  });
  const [isPdfPreviewOpen, setIsPdfPreviewOpen] = useState(false);
  const [isGeneratingPdf, setIsGeneratingPdf] = useState(false);

  // AI Analyst State (Claude AI & Gemini AI)
  const [aiProvider, setAiProvider] = useState<AiProvider>(() => getSavedAiProvider());
  const [aiSummary, setAiSummary] = useState<string>(() => {
    return localStorage.getItem('aruskas_ai_summary') || '';
  });
  const [isGeneratingSummary, setIsGeneratingSummary] = useState(false);
  const [summaryError, setSummaryError] = useState<string | null>(null);
  const [isAiSummaryMinimized, setIsAiSummaryMinimized] = useState<boolean>(() => {
    return localStorage.getItem('aruskas_ai_minimized') === 'true';
  });

  const [customQuestion, setCustomQuestion] = useState('');
  const [chatLoading, setChatLoading] = useState(false);
  const [chatMessages, setChatMessages] = useState<{ role: 'user' | 'model'; content: string }[]>(() => {
    const saved = localStorage.getItem('aruskas_dashboard_chat_history');
    if (saved) {
      try {
        return JSON.parse(saved);
      } catch (e) {
        return [];
      }
    }
    return [];
  });

  const handleSelectAiProvider = (nextProvider: AiProvider) => {
    setAiProvider(nextProvider);
    setSavedAiProvider(nextProvider);
    setSummaryError(null);
  };

  const toggleAiSummaryMinimize = () => {
    setIsAiSummaryMinimized(prev => {
      const next = !prev;
      localStorage.setItem('aruskas_ai_minimized', String(next));
      return next;
    });
  };

  const buildAiPayloadData = () => {
    const periodLabel = selectedMonth === 'all' ? 'Semua Waktu (Kumulatif)' : selectedMonth;
    const normalizedMetrics = {
      totalSales: cafeMetrics.totalSales,
      totalHpp: cafeMetrics.totalCOGS,
      hppPercentage: cafeMetrics.cogsRatio,
      hppMinuman: cafeMetrics.totalCOGSDrink,
      hppFood: cafeMetrics.totalCOGSFood,
      hppSnack: cafeMetrics.totalCOGSSnack,
      totalSalary: cafeMetrics.totalWages,
      salaryPercentage: cafeMetrics.wagesRatio,
      totalOperational: cafeMetrics.totalOperasional,
      operationalPercentage: cafeMetrics.operasionalRatio,
      netProfit: filteredStats.saldo,
      netProfitPercentage: cafeMetrics.netProfitMargin,
      targetHppMax: targetCogsPct,
      targetSalaryMax: targetWagesPct,
      targetOpMax: targetOperasionalPct,
      targetNetProfitMin: targetNetProfitPct,
    };

    const topExpenses = categorySpend.slice(0, 6).map(c => ({
      category: c.category,
      amount: c.amount,
      pct: c.percentage,
    }));

    const unpaidExpenses = filteredTransactions
      .filter(t => Number(t.debit) === 0 && Number(t.kredit) === 0 && Number(t.kredit2) > 0)
      .map(t => ({
        tanggal: t.tanggal,
        keterangan: `${t.jenisPengeluaran2 || t.jenisPengeluaran || 'Tagihan'} (${t.keterangan || '-'})`,
        amount: Number(t.kredit2) || 0,
      }));

    return {
      periodName: periodLabel,
      normalizedMetrics,
      topExpenses,
      unpaidExpenses,
    };
  };

  const handleSendCustomQuestion = async (questionText: string) => {
    if (!questionText.trim()) return;
    setChatLoading(true);
    const newUserMessage = { role: 'user' as const, content: questionText };
    const updatedMessages = [...chatMessages, newUserMessage];
    setChatMessages(updatedMessages);
    setCustomQuestion('');
    setSummaryError(null);

    const { periodName, normalizedMetrics, topExpenses, unpaidExpenses } = buildAiPayloadData();

    try {
      const context = {
        totalDebit: filteredStats.totalDebit,
        totalKredit: filteredStats.totalKredit,
        saldo: filteredStats.saldo,
        netProfitMargin: cafeMetrics.netProfitMargin,
        cogsRatio: cafeMetrics.cogsRatio,
        totalCOGS: cafeMetrics.totalCOGS,
        totalCOGSDrink: cafeMetrics.totalCOGSDrink,
        cogsDrinkRatio: cafeMetrics.cogsDrinkRatio,
        totalCOGSFood: cafeMetrics.totalCOGSFood,
        cogsFoodRatio: cafeMetrics.cogsFoodRatio,
        totalCOGSSnack: cafeMetrics.totalCOGSSnack,
        cogsSnackRatio: cafeMetrics.cogsSnackRatio,
        totalWages: cafeMetrics.totalWages,
        wagesRatio: cafeMetrics.wagesRatio,
        totalOperasional: cafeMetrics.totalOperasional,
        operasionalRatio: cafeMetrics.operasionalRatio,
      };

      let replyText = '';
      try {
        const response = await fetch('/api/gemini/chat', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            provider: aiProvider,
            question: questionText,
            messages: updatedMessages,
            stats: filteredStats,
            cafeMetrics: normalizedMetrics,
            context,
            periodName,
            topExpenses,
            unpaidExpenses,
          }),
        });
        if (response.ok) {
          const data = await response.json();
          replyText = data.reply || data.answer || '';
        }
      } catch {
        // Fallback to client-side Claude/Gemini analytical engine
      }

      if (!replyText.trim()) {
        replyText = generateSmartCashflowChatReply({
          provider: aiProvider,
          question: questionText,
          stats: filteredStats,
          cafeMetrics: normalizedMetrics,
          periodName,
          topExpenses,
          unpaidExpenses,
        });
      }

      const newAiMessage = { role: 'model' as const, content: replyText };
      const finalMessages = [...updatedMessages, newAiMessage];
      setChatMessages(finalMessages);
      localStorage.setItem('aruskas_dashboard_chat_history', JSON.stringify(finalMessages));
    } catch (err: any) {
      console.error(err);
      const fallbackReply = generateSmartCashflowChatReply({
        provider: aiProvider,
        question: questionText,
        stats: filteredStats,
        cafeMetrics: normalizedMetrics,
        periodName,
        topExpenses,
        unpaidExpenses,
      });
      const finalMessages = [...updatedMessages, { role: 'model' as const, content: fallbackReply }];
      setChatMessages(finalMessages);
      localStorage.setItem('aruskas_dashboard_chat_history', JSON.stringify(finalMessages));
    } finally {
      setChatLoading(false);
    }
  };

  const handleClearDashboardChat = () => {
    if (window.confirm('Hapus seluruh riwayat obrolan analisis di dasbor?')) {
      setChatMessages([]);
      localStorage.removeItem('aruskas_dashboard_chat_history');
    }
  };

  const generateAISummary = async (overrideProvider?: AiProvider) => {
    const activeProvider = overrideProvider || aiProvider;
    setIsGeneratingSummary(true);
    setSummaryError(null);
    const { periodName, normalizedMetrics, topExpenses, unpaidExpenses } = buildAiPayloadData();

    try {
      let summaryText = '';
      try {
        const response = await fetch('/api/gemini/summary', {
          method: 'POST',
          headers: {
            'Content-Type': 'application/json',
          },
          body: JSON.stringify({
            provider: activeProvider,
            stats: filteredStats,
            cafeMetrics: normalizedMetrics,
            metrics: cafeMetrics,
            periodName,
            topExpenses,
            unpaidExpenses,
            categorySpend: categorySpend.slice(0, 5),
            monthlyData: monthlyData,
          }),
        });

        if (response.ok) {
          const data = await response.json();
          summaryText = data.summary || '';
        }
      } catch {
        // Fallback to client-side Claude/Gemini analytical engine
      }

      if (!summaryText.trim()) {
        summaryText = generateSmartCashflowSummary({
          provider: activeProvider,
          stats: filteredStats,
          cafeMetrics: normalizedMetrics,
          periodName,
          topExpenses,
          unpaidExpenses,
        });
      }

      setAiSummary(summaryText);
      localStorage.setItem('aruskas_ai_summary', summaryText);
    } catch (err: any) {
      console.error(err);
      const fallback = generateSmartCashflowSummary({
        provider: activeProvider,
        stats: filteredStats,
        cafeMetrics: normalizedMetrics,
        periodName,
        topExpenses,
        unpaidExpenses,
      });
      setAiSummary(fallback);
      localStorage.setItem('aruskas_ai_summary', fallback);
    } finally {
      setIsGeneratingSummary(false);
    }
  };

  const parseInlineStyles = (txt: string) => {
    const parts = txt.split(/(\*\*.*?\*\*)/g);
    return parts.map((part, i) => {
      if (part.startsWith('**') && part.endsWith('**')) {
        return <strong key={i} className="font-extrabold text-slate-900">{part.slice(2, -2)}</strong>;
      }
      return part;
    });
  };

  const renderFormattedSummary = (text: string) => {
    if (!text) return null;
    const lines = text.split('\n');
    return lines.map((line, idx) => {
      const trimmed = line.trim();
      if (trimmed.startsWith('-') || trimmed.startsWith('*')) {
        const cleanContent = trimmed.replace(/^[-*]\s*/, '');
        return (
          <li key={idx} className="ml-4 list-disc pl-1 mb-1 text-xs text-slate-700 leading-relaxed font-medium">
            {parseInlineStyles(cleanContent)}
          </li>
        );
      }
      const numMatch = trimmed.match(/^(\d+)\.\s*(.*)/);
      if (numMatch) {
        return (
          <li key={idx} className="ml-4 list-decimal pl-1 mb-1 text-xs text-slate-700 leading-relaxed font-medium">
            {parseInlineStyles(numMatch[2])}
          </li>
        );
      }
      if (trimmed.startsWith('#')) {
        const level = (trimmed.match(/^#+/) || ['#'])[0].length;
        const cleanHeading = trimmed.replace(/^#+\s*/, '');
        const headingClass = level === 1 ? "text-sm font-black text-slate-900 mt-4 mb-2 uppercase tracking-wide" :
                             level === 2 ? "text-xs font-black text-slate-900 mt-3 mb-1.5 border-b border-slate-100 pb-1" :
                             "text-[11px] font-bold text-slate-800 mt-2 mb-1";
        return (
          <p key={idx} className={headingClass}>
            {parseInlineStyles(cleanHeading)}
          </p>
        );
      }
      if (!trimmed) {
        return <div key={idx} className="h-1.5" />;
      }
      return (
        <p key={idx} className="text-xs text-slate-700 leading-relaxed mb-1.5 font-medium">
          {parseInlineStyles(trimmed)}
        </p>
      );
    });
  };

  // Chart interactivity state
  const [hoveredChartIndex, setHoveredChartIndex] = useState<number | null>(null);
  const [chartView, setChartView] = useState<'line' | 'bar'>('line');

  // States for expanding metric details
  const [showCogsDetail, setShowCogsDetail] = useState(false);
  const [showWagesDetail, setShowWagesDetail] = useState(false);
  const [showOperasionalDetail, setShowOperasionalDetail] = useState(false);
  const [showProfitabilityDetail, setShowProfitabilityDetail] = useState(false);

  // Cafe Business KPI & Ratio Category Configuration (Manual vs Auto)
  const [ratioConfig, setRatioConfig] = useState<CafeRatioCategoryConfig>(() => {
    const saved = localStorage.getItem('aruskas_cafe_kpi_ratio_config');
    if (saved) {
      try {
        return { ...DEFAULT_CAFE_RATIO_CONFIG, ...JSON.parse(saved) };
      } catch (e) {
        // fallback
      }
    }
    return DEFAULT_CAFE_RATIO_CONFIG;
  });
  const [isRatioSettingsModalOpen, setIsRatioSettingsModalOpen] = useState(false);
  const [ratioModalInitialTab, setRatioModalInitialTab] = useState<'all_table' | 'sales' | 'cogs' | 'wages' | 'operasional' | 'promo' | 'custom_ratios'>('all_table');
  const [expandedCustomRatios, setExpandedCustomRatios] = useState<Record<string, boolean>>({});
  const [editingTargetKey, setEditingTargetKey] = useState<string | null>(null);
  const [tempTargetValue, setTempTargetValue] = useState<string>('');

  const openRatioModalWithTab = (tab: 'all_table' | 'sales' | 'cogs' | 'wages' | 'operasional' | 'promo' | 'custom_ratios') => {
    setRatioModalInitialTab(tab);
    setIsRatioSettingsModalOpen(true);
  };

  const handleQuickSaveTargetPct = (key: string) => {
    const parsed = parseFloat(tempTargetValue.replace(',', '.'));
    if (!isNaN(parsed) && parsed > 0 && parsed <= 100) {
      const val = Math.round(parsed * 10) / 10;
      if (key === 'cogs') handleSaveRatioConfig({ ...ratioConfig, targetCogsPct: val });
      else if (key === 'wages') handleSaveRatioConfig({ ...ratioConfig, targetWagesPct: val });
      else if (key === 'operasional') handleSaveRatioConfig({ ...ratioConfig, targetOperasionalPct: val });
      else if (key === 'net_profit') handleSaveRatioConfig({ ...ratioConfig, targetNetProfitPct: val });
      else if (key.startsWith('custom:')) {
        const customId = key.slice('custom:'.length);
        handleSaveRatioConfig({
          ...ratioConfig,
          customRatios: (ratioConfig.customRatios || []).map(cr =>
            cr.id === customId ? { ...cr, targetPct: val } : cr
          )
        });
      }
    }
    setEditingTargetKey(null);
  };

  const targetCogsPct = ratioConfig.targetCogsPct ?? 35;
  const targetWagesPct = ratioConfig.targetWagesPct ?? 25;
  const targetOperasionalPct = ratioConfig.targetOperasionalPct ?? 20;
  const targetNetProfitPct = ratioConfig.targetNetProfitPct ?? 15;

  // Daily Menu Sales (from Pencatatan Harian / Cloud) for Total Menu Terjual & Margin card
  const [dailySalesRecords, setDailySalesRecords] = useState<DashboardDailySaleRecord[]>(() => {
    try {
      const raw = localStorage.getItem('aruskas_cogs_page_daily_sales');
      const parsed = raw ? JSON.parse(raw) : [];
      return Array.isArray(parsed) ? parsed : [];
    } catch {
      return [];
    }
  });

  useEffect(() => {
    let isMounted = true;
    const syncMenuSales = async () => {
      try {
        const remote = await pullDailySalesFromCloud();
        if (isMounted && remote?.recordsByDate && typeof remote.recordsByDate === 'object') {
          const remoteList = Object.values(remote.recordsByDate) as DashboardDailySaleRecord[];
          if (remoteList.length > 0) {
            setDailySalesRecords(remoteList);
          }
        }
      } catch {
        // ignore network errors
      }
    };
    syncMenuSales();
    window.addEventListener('focus', syncMenuSales);
    return () => {
      isMounted = false;
      window.removeEventListener('focus', syncMenuSales);
    };
  }, [transactions.length]);

  const monthlyMenuSalesStats = useMemo(() => {
    const monthNamesId = [
      'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
      'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'
    ];
    let targetYm = '';
    if (selectedMonth && selectedMonth !== 'all') {
      const [mName, yStr] = selectedMonth.split(' ');
      const mIdx = monthNamesId.indexOf(mName);
      if (mIdx >= 0 && yStr) {
        targetYm = `${yStr}-${String(mIdx + 1).padStart(2, '0')}`;
      }
    }

    const filtered = (dailySalesRecords || []).filter(rec => {
      if (!rec || !rec.tanggal || rec.id === 'ds-1' || rec.id === 'ds-2' || rec.id === 'ds-3') return false;
      const tgl = String(rec.tanggal).slice(0, 10);
      if (targetYm && !tgl.startsWith(targetYm)) return false;
      if (startDate && tgl < startDate) return false;
      if (endDate && tgl > endDate) return false;
      return true;
    });

    const totalCups = filtered.reduce((sum, rec) => sum + getDashboardEffectiveCups(rec), 0);
    const totalOmset = filtered.reduce((sum, rec) => sum + (Number(rec.omset) || 0), 0);
    const totalHpp = filtered.reduce((sum, rec) => sum + (Number(rec.hppTotal) || 0), 0);
    const grossMarginRp = totalOmset - totalHpp;
    const grossMarginPct = totalOmset > 0 ? (grossMarginRp / totalOmset) * 100 : 0;

    return {
      totalCups,
      totalOmset,
      totalHpp,
      grossMarginRp,
      grossMarginPct,
      daysCount: filtered.length,
    };
  }, [dailySalesRecords, selectedMonth, startDate, endDate]);

  // Target Omset Bulanan State (Persisted in localStorage & Cloud with editable input)
  const [targetOmsetBulanan, setTargetOmsetBulanan] = useState<number>(() => {
    const saved = localStorage.getItem('aruskas_target_omset_bulanan');
    if (saved) {
      const num = Number(saved);
      if (!isNaN(num) && num > 0) return num;
    }
    return 30000000; // Default Rp 30.000.000 / bulan
  });
  const [isEditingTargetOmset, setIsEditingTargetOmset] = useState(false);
  const [tempTargetOmset, setTempTargetOmset] = useState<string>(() => String(targetOmsetBulanan));

  const safeSetDashboardStorage = (key: string, value: string) => {
    try {
      localStorage.setItem(key, value);
    } catch {
      try {
        ['aruskas_activity_logs', 'aruskas_usage_history', 'aruskas_ai_chat_history'].forEach((k) => {
          if (k !== key) localStorage.removeItem(k);
        });
        localStorage.setItem(key, value);
      } catch {
        console.warn(`[Dashboard] localStorage quota full, skipped caching "${key}"`);
      }
    }
  };

  // Load synced ratio config & target omset from cloud on mount
  useEffect(() => {
    let mounted = true;
    loadCloudSlot<CafeRatioCategoryConfig>('ratio_config').then(cloudCfg => {
      if (mounted && cloudCfg && typeof cloudCfg === 'object') {
        setRatioConfig(prev => {
          const localUpdatedAt = prev?.updatedAt || 0;
          const cloudUpdatedAt = cloudCfg?.updatedAt || 0;
          if (localUpdatedAt > cloudUpdatedAt) {
            saveCloudSlot('ratio_config', prev).catch(() => {});
            return prev;
          }
          const merged = { ...DEFAULT_CAFE_RATIO_CONFIG, ...cloudCfg };
          safeSetDashboardStorage('aruskas_cafe_kpi_ratio_config', JSON.stringify(merged));
          return merged;
        });
      }
    }).catch(() => {});

    loadCloudSlot<{ targetOmsetBulanan?: number }>('target_omset').then(cloudTarget => {
      if (mounted && cloudTarget?.targetOmsetBulanan && cloudTarget.targetOmsetBulanan > 0) {
        setTargetOmsetBulanan(cloudTarget.targetOmsetBulanan);
        setTempTargetOmset(String(cloudTarget.targetOmsetBulanan));
        safeSetDashboardStorage('aruskas_target_omset_bulanan', String(cloudTarget.targetOmsetBulanan));
      }
    }).catch(() => {});

    return () => { mounted = false; };
  }, []);

  const handleSaveTargetOmset = () => {
    const parsed = Number(tempTargetOmset.replace(/\D/g, ''));
    if (!isNaN(parsed) && parsed > 0) {
      setTargetOmsetBulanan(parsed);
      safeSetDashboardStorage('aruskas_target_omset_bulanan', String(parsed));
      saveCloudSlot('target_omset', { targetOmsetBulanan: parsed }).catch(() => {});
    }
    setIsEditingTargetOmset(false);
  };

  const handleSaveRatioConfig = (newConfig: CafeRatioCategoryConfig) => {
    const merged: CafeRatioCategoryConfig = {
      ...DEFAULT_CAFE_RATIO_CONFIG,
      ...newConfig,
      updatedAt: Date.now()
    };
    setRatioConfig(merged);
    saveCloudSlot('ratio_config', merged).catch(() => {});
    safeSetDashboardStorage('aruskas_cafe_kpi_ratio_config', JSON.stringify(merged));
  };

  // Pagination state
  const [currentPage, setCurrentPage] = useState(1);
  const itemsPerPage = 8;

  // Quick preset filtering
  const today = new Date();
  const currentMonth = today.getMonth();
  const currentYear = today.getFullYear();

  // Reset page when filters change
  const handleFilterChange = (updater: () => void) => {
    updater();
    setCurrentPage(1);
  };

  const monthNamesList = useMemo(() => [
    'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
    'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'
  ], []);

  const thisMonthLabel = useMemo(() => {
    const now = new Date();
    return `${monthNamesList[now.getMonth()]} ${now.getFullYear()}`;
  }, [monthNamesList]);

  const lastMonthLabel = useMemo(() => {
    const now = new Date();
    const lM = now.getMonth() === 0 ? 11 : now.getMonth() - 1;
    const lY = now.getMonth() === 0 ? now.getFullYear() - 1 : now.getFullYear();
    return `${monthNamesList[lM]} ${lY}`;
  }, [monthNamesList]);

  // Transaction count per month
  const monthTransactionCounts = useMemo(() => {
    const counts: Record<string, number> = {};
    transactions.forEach(t => {
      if (t.tanggal) {
        const d = parseDateString(t.tanggal);
        if (d && !isNaN(d.getTime())) {
          const label = `${monthNamesList[d.getMonth()]} ${d.getFullYear()}`;
          counts[label] = (counts[label] || 0) + 1;
        }
      }
    });
    return counts;
  }, [transactions, monthNamesList]);

  // Extract list of unique months for the dashboard filter (including current active month)
  const uniqueMonths = useMemo(() => {
    const monthsSet = new Set<string>();
    
    // Ensure current month is always present in list
    monthsSet.add(thisMonthLabel);

    transactions.forEach(t => {
      if (t.tanggal) {
        const date = parseDateString(t.tanggal);
        if (date && !isNaN(date.getTime())) {
          const year = date.getFullYear();
          const monthNum = date.getMonth(); // 0-indexed
          const monthName = monthNamesList[monthNum];
          if (monthName) {
            monthsSet.add(`${monthName} ${year}`);
          }
        }
      }
    });

    // Sort chronologically descending (newest first)
    return Array.from(monthsSet).sort((a, b) => {
      const [mNameA, yStrA] = a.split(' ');
      const [mNameB, yStrB] = b.split(' ');
      const yearA = parseInt(yStrA, 10);
      const yearB = parseInt(yStrB, 10);
      if (yearA !== yearB) return yearB - yearA;
      const mIdxA = monthNamesList.indexOf(mNameA);
      const mIdxB = monthNamesList.indexOf(mNameB);
      return mIdxB - mIdxA;
    });
  }, [transactions, thisMonthLabel, monthNamesList]);

  const handleMonthSelect = (month: string) => {
    handleFilterChange(() => {
      setSelectedMonth(month);
      localStorage.setItem('aruskas_selected_dashboard_month', month);
      setQuickFilter('all');
      setStartDate('');
      setEndDate('');
    });
  };

  const navigateMonth = (direction: 'prev' | 'next') => {
    const now = new Date();
    let currentM = now.getMonth();
    let currentY = now.getFullYear();

    if (selectedMonth !== 'all') {
      const [mName, yStr] = selectedMonth.split(' ');
      const mIdx = monthNamesList.indexOf(mName);
      if (mIdx >= 0) currentM = mIdx;
      const parsedY = parseInt(yStr, 10);
      if (!isNaN(parsedY)) currentY = parsedY;
    }

    let targetM = direction === 'prev' ? currentM - 1 : currentM + 1;
    let targetY = currentY;
    if (targetM < 0) {
      targetM = 11;
      targetY -= 1;
    } else if (targetM > 11) {
      targetM = 0;
      targetY += 1;
    }

    const targetLabel = `${monthNamesList[targetM]} ${targetY}`;
    handleMonthSelect(targetLabel);
  };

  // Filtered transactions
  const filteredTransactions = useMemo(() => {
    return transactions.filter(t => {
      const transactionDate = parseDateString(t.tanggal);
      
      // Term Search filter
      const matchesSearch = t.keterangan.toLowerCase().includes(searchTerm.toLowerCase()) ||
                            t.jenisPengeluaran.toLowerCase().includes(searchTerm.toLowerCase()) ||
                            (t.jenisPengeluaran2 || '').toLowerCase().includes(searchTerm.toLowerCase());
      
      // Category filter
      const matchesCategory = selectedCategory === 'all' || 
                              t.jenisPengeluaran === selectedCategory || 
                              t.jenisPengeluaran2 === selectedCategory;

      // Type filter
      const matchesType = filterType === 'all' || 
                         (filterType === 'debit' && t.debit > 0) || 
                         (filterType === 'kredit' && (t.kredit > 0 || (t.kredit2 || 0) > 0));

      // Manual Date filter
      let matchesManualDate = true;
      if (startDate) {
        const startLimit = parseDateString(startDate);
        startLimit.setHours(0, 0, 0, 0);
        const tDate = new Date(transactionDate);
        tDate.setHours(0, 0, 0, 0);
        matchesManualDate = matchesManualDate && tDate.getTime() >= startLimit.getTime();
      }
      if (endDate) {
        const endLimit = parseDateString(endDate);
        endLimit.setHours(23, 59, 59, 999);
        const tDate = new Date(transactionDate);
        matchesManualDate = matchesManualDate && tDate.getTime() <= endLimit.getTime();
      }

      // Quick Preset date filter
      let matchesQuickPreset = true;
      if (quickFilter === 'this_month') {
        matchesQuickPreset = transactionDate.getMonth() === currentMonth && transactionDate.getFullYear() === currentYear;
      } else if (quickFilter === 'last_month') {
        const lastMonth = currentMonth === 0 ? 11 : currentMonth - 1;
        const lastMonthYear = currentMonth === 0 ? currentYear - 1 : currentYear;
        matchesQuickPreset = transactionDate.getMonth() === lastMonth && transactionDate.getFullYear() === lastMonthYear;
      } else if (quickFilter === 'this_year') {
        matchesQuickPreset = transactionDate.getFullYear() === currentYear;
      }

      // Operasional & Manajemen filter
      const matchesOpMan = filterOpMan === 'all' || t.operasionalDanManajemen === filterOpMan;

      // Selected Month filter
      let matchesSelectedMonth = true;
      if (selectedMonth !== 'all') {
        const monthNames = [
          'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
          'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'
        ];
        const tYear = transactionDate.getFullYear();
        const tMonthNum = transactionDate.getMonth();
        const tMonthName = monthNames[tMonthNum];
        const tMonthLabel = `${tMonthName} ${tYear}`;
        matchesSelectedMonth = tMonthLabel === selectedMonth;
      }

      return matchesSearch && matchesCategory && matchesType && matchesManualDate && matchesQuickPreset && matchesOpMan && matchesSelectedMonth;
    });
  }, [transactions, searchTerm, selectedCategory, filterType, startDate, endDate, quickFilter, filterOpMan, selectedMonth, currentMonth, currentYear]);

  // Statistics calculated purely on the filtered transactions to make the dashboard highly interactive
  const filteredStats = useMemo(() => getFinancialSummary(filteredTransactions), [filteredTransactions]);
  const filteredColumnBreakdown = useMemo(() => {
    const kreditColC = filteredTransactions.reduce((acc, t) => acc + (Number(t.kredit) || 0), 0);
    const kreditColE = filteredTransactions.reduce((acc, t) => acc + (Number(t.kredit2) || 0), 0);
    const saldoColCOnly = filteredStats.totalDebit - kreditColC;
    return { kreditColC, kreditColE, saldoColCOnly };
  }, [filteredTransactions, filteredStats.totalDebit]);
  // Statistics calculated on all transactions for global reference
  const globalStats = useMemo(() => getFinancialSummary(transactions), [transactions]);

  // Total Kas Besar / Saldo Keseluruhan (filterable by year or all years)
  const [kasBesarYear, setKasBesarYear] = useState<string>('all');
  const availableKasBesarYears = useMemo(() => {
    const yearsSet = new Set<number>();
    transactions.forEach(t => {
      const d = parseDateString(t.tanggal);
      const y = d.getFullYear();
      if (!isNaN(y) && y > 2000) yearsSet.add(y);
    });
    return Array.from(yearsSet).sort((a, b) => b - a);
  }, [transactions]);

  const kasBesarStats = useMemo(() => {
    const targetTx = kasBesarYear === 'all'
      ? transactions
      : transactions.filter(t => String(parseDateString(t.tanggal).getFullYear()) === kasBesarYear);
    return {
      ...getFinancialSummary(targetTx),
      count: targetTx.length
    };
  }, [transactions, kasBesarYear]);

  // Current Month / Active Filter Actual Omset & Target Achievement Metrics
  const monthlyOmsetMetrics = useMemo(() => {
    const now = new Date();
    const monthNames = [
      'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
      'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'
    ];
    
    let activeMonthLabel = `${monthNames[now.getMonth()]} ${now.getFullYear()}`;
    const hasCustomFilter = Boolean(
      searchTerm ||
      selectedCategory !== 'all' ||
      filterType !== 'all' ||
      startDate ||
      endDate ||
      filterOpMan !== 'all' ||
      quickFilter === 'this_year'
    );

    if (selectedMonth && selectedMonth !== 'all') {
      activeMonthLabel = selectedMonth;
    } else if (quickFilter === 'this_month') {
      activeMonthLabel = `${monthNames[now.getMonth()]} ${now.getFullYear()}`;
    } else if (quickFilter === 'last_month') {
      const lMonth = now.getMonth() === 0 ? 11 : now.getMonth() - 1;
      const lYear = now.getMonth() === 0 ? now.getFullYear() - 1 : now.getFullYear();
      activeMonthLabel = `${monthNames[lMonth]} ${lYear}`;
    } else if (hasCustomFilter) {
      activeMonthLabel = startDate || endDate
        ? `${startDate || 'Awal'} s/d ${endDate || 'Akhir'}`
        : 'Data Terfilter';
    } else {
      activeMonthLabel = 'Semua Bulan (Kumulatif)';
    }

    // Use filteredTransactions directly so Aliran Data & Filter and Pilihan Tampilan Bulan always sync with Target Omset %
    const sourceTransactions = filteredTransactions;

    const actualDebit = sourceTransactions.reduce((sum, t) => sum + (Number(t.debit) || 0), 0);
    const actualExpense = sourceTransactions.reduce((sum, t) => sum + ((Number(t.kredit) || 0) + (Number(t.kredit2) || 0)), 0);
    const netCashflow = actualDebit - actualExpense;

    const target = targetOmsetBulanan > 0 ? targetOmsetBulanan : 1;
    const progressPercent = Math.min(Math.round((actualDebit / target) * 1000) / 10, 999.9);
    const remaining = Math.max(target - actualDebit, 0);
    const isAchieved = actualDebit >= target;

    // Day progress in the target month (to assess pace)
    const [mName, yStr] = activeMonthLabel.split(' ');
    const mIndex = monthNames.indexOf(mName);
    const targetYear = parseInt(yStr, 10) || now.getFullYear();
    const totalDaysInMonth = mIndex >= 0
      ? new Date(targetYear, mIndex + 1, 0).getDate()
      : 30;
    
    const isCurrentActiveMonth = (mIndex === now.getMonth() && targetYear === now.getFullYear());
    const uniqueDatesCount = new Set(sourceTransactions.map(t => t.tanggal).filter(Boolean)).size;
    const currentDay = isCurrentActiveMonth ? now.getDate() : (uniqueDatesCount > 0 ? uniqueDatesCount : totalDaysInMonth);
    const daysRemaining = isCurrentActiveMonth ? Math.max(totalDaysInMonth - currentDay, 0) : 0;
    const dailyTargetNeeded = daysRemaining > 0 && remaining > 0 ? Math.ceil(remaining / daysRemaining) : 0;
    const currentDailyAverage = currentDay > 0 ? Math.round(actualDebit / currentDay) : 0;
    const projectedOmset = currentDailyAverage * totalDaysInMonth;

    return {
      monthLabel: activeMonthLabel,
      actualDebit,
      actualExpense,
      netCashflow,
      target,
      progressPercent,
      remaining,
      isAchieved,
      currentDay,
      totalDaysInMonth,
      daysRemaining,
      dailyTargetNeeded,
      currentDailyAverage,
      projectedOmset,
      isCurrentActiveMonth
    };
  }, [filteredTransactions, selectedMonth, quickFilter, targetOmsetBulanan, searchTerm, selectedCategory, filterType, startDate, endDate, filterOpMan]);

  // Debt & Liability Overview for Dashboard
  const debtDashboardSummary = useMemo(() => {
    try {
      const storedDebts = getStoredDebts();
      const metrics = calculateDebtFinancialMetrics(storedDebts, transactions);
      const now = new Date();
      
      const upcomingDebts = storedDebts
        .filter(d => d.status === 'active')
        .map(d => ({
          debt: d,
          dueStatus: getDueDateStatus(d, now)
        }))
        .sort((a, b) => a.dueStatus.daysUntilDue - b.dueStatus.daysUntilDue);

      const urgentAlerts = upcomingDebts.filter(u => 
        u.dueStatus.status === 'overdue' || u.dueStatus.status === 'due_today' || u.dueStatus.status === 'due_soon'
      );

      return {
        metrics,
        totalDebtsCount: storedDebts.length,
        activeDebtsCount: metrics.activeCount,
        upcomingDebts: upcomingDebts.slice(0, 3),
        urgentAlertsCount: urgentAlerts.length,
        urgentAlerts
      };
    } catch {
      return null;
    }
  }, [transactions]);

  // Spend Distribution
  const categorySpend = useMemo(() => getCategorySpendDistribution(filteredTransactions), [filteredTransactions]);

  // Monthly aggregated data for charts
  const monthlyData = useMemo(() => aggregateMonthlyData(filteredTransactions), [filteredTransactions]);

  // Grouped transactions for concise monthly print report
  const groupedPrintTransactions = useMemo(() => {
    interface GroupedItem {
      jenisKlas: string;
      kategori: string;
      debit: number;
      kredit: number;
      count: number;
      earliestDate: string;
      latestDate: string;
    }

    const groups: Record<string, GroupedItem> = {};

    filteredTransactions.forEach(t => {
      const isDebit = t.debit > 0;
      if (isDebit) {
        const jenisKlas = "PEMASUKAN";
        const rawKategori = (t.jenisPengeluaran && t.jenisPengeluaran !== '-') 
          ? t.jenisPengeluaran.trim() 
          : "Cafe Sales / Pendapatan";
        const cleanKategori = rawKategori.toUpperCase();
        const key = `${jenisKlas}::${cleanKategori}`;

        if (!groups[key]) {
          groups[key] = {
            jenisKlas,
            kategori: rawKategori,
            debit: 0,
            kredit: 0,
            count: 0,
            earliestDate: t.tanggal,
            latestDate: t.tanggal
          };
        }
        groups[key].debit += t.debit || 0;
        groups[key].count += 1;
        if (t.tanggal < groups[key].earliestDate) groups[key].earliestDate = t.tanggal;
        if (t.tanggal > groups[key].latestDate) groups[key].latestDate = t.tanggal;
      } else {
        // Primary credit
        if (t.kredit > 0) {
          const jenisKlas = t.operasionalDanManajemen || 'BIASA';
          const rawKategori = (t.jenisPengeluaran || '').trim() || 'Lain-lain';
          const cleanKategori = rawKategori.toUpperCase();
          const key = `${jenisKlas}::${cleanKategori}`;

          if (!groups[key]) {
            groups[key] = {
              jenisKlas,
              kategori: rawKategori,
              debit: 0,
              kredit: 0,
              count: 0,
              earliestDate: t.tanggal,
              latestDate: t.tanggal
            };
          }
          groups[key].kredit += t.kredit;
          groups[key].count += 1;
          if (t.tanggal < groups[key].earliestDate) groups[key].earliestDate = t.tanggal;
          if (t.tanggal > groups[key].latestDate) groups[key].latestDate = t.tanggal;
        }

        // Secondary credit
        if (t.kredit2 > 0) {
          const jenisKlas = t.operasionalDanManajemen || 'BIASA';
          const rawKategori = (t.jenisPengeluaran2 && t.jenisPengeluaran2 !== '-') 
            ? t.jenisPengeluaran2.trim() 
            : ((t.jenisPengeluaran || '').trim() || 'Lain-lain');
          const cleanKategori = rawKategori.toUpperCase();
          const key = `${jenisKlas}::${cleanKategori}`;

          if (!groups[key]) {
            groups[key] = {
              jenisKlas,
              kategori: rawKategori,
              debit: 0,
              kredit: 0,
              count: 0,
              earliestDate: t.tanggal,
              latestDate: t.tanggal
            };
          }
          groups[key].kredit += t.kredit2;
          if (cleanKategori !== (t.jenisPengeluaran || '').trim().toUpperCase() || t.kredit <= 0) {
            groups[key].count += 1;
          }
          if (t.tanggal < groups[key].earliestDate) groups[key].earliestDate = t.tanggal;
          if (t.tanggal > groups[key].latestDate) groups[key].latestDate = t.tanggal;
        }
      }
    });

    return Object.values(groups).sort((a, b) => {
      if (a.jenisKlas === "PEMASUKAN" && b.jenisKlas !== "PEMASUKAN") return -1;
      if (a.jenisKlas !== "PEMASUKAN" && b.jenisKlas === "PEMASUKAN") return 1;
      return b.kredit - a.kredit;
    });
  }, [filteredTransactions]);

  // Summary Pengeluaran, Pemasukan, and Unpaid (0-amount) for PDF Print
  const pdfPrintData = useMemo(() => {
    interface DateNoteEntry {
      sortKey: number;
      dateLabel: string;
      notes: string[];
    }

    interface AggItem {
      nama: string;
      frekuensi: number;
      total: number;
      presentase: number;
      klasifikasi: string;
      formattedDates: string;
      dateEntries: { dateLabel: string; notes: string[] }[];
      hasAnyNotes: boolean;
    }

    interface MapBucket {
      displayName: string;
      frekuensi: number;
      total: number;
      klasifikasiSet: Set<string>;
      dateMap: Map<string, DateNoteEntry>;
    }

    const getNormalizedDateInfo = (rawDate: string): { sortKey: number; label: string } => {
      const trimmed = (rawDate || '').trim();
      if (!trimmed) return { sortKey: Number.MAX_SAFE_INTEGER, label: '' };
      const dt = parseDateString(trimmed);
      if (!isNaN(dt.getTime())) {
        const dd = String(dt.getDate()).padStart(2, '0');
        const mm = String(dt.getMonth() + 1).padStart(2, '0');
        const yyyy = dt.getFullYear();
        return {
          sortKey: new Date(yyyy, dt.getMonth(), dt.getDate()).getTime(),
          label: `${dd}/${mm}/${yyyy}`,
        };
      }
      return { sortKey: Number.MAX_SAFE_INTEGER, label: trimmed };
    };

    const extractNoteText = (t: Transaction): string => {
      const parts: string[] = [];
      const p2 = (t.jenisPengeluaran2 || '').replace(/\s+/g, ' ').trim();
      const ket = (t.keterangan || '').replace(/\s+/g, ' ').trim();
      if (p2 && p2 !== '-') parts.push(p2);
      if (ket && ket !== '-') parts.push(ket);
      return parts.join(' - ');
    };

    const recordBucketEntry = (
      map: Record<string, MapBucket>,
      normKey: string,
      displayName: string,
      amount: number,
      t: Transaction
    ) => {
      if (!map[normKey]) {
        map[normKey] = {
          displayName,
          frekuensi: 0,
          total: 0,
          klasifikasiSet: new Set(),
          dateMap: new Map(),
        };
      }
      const bucket = map[normKey];
      bucket.frekuensi += 1;
      bucket.total += amount;
      if (t.operasionalDanManajemen && t.operasionalDanManajemen !== '-') {
        bucket.klasifikasiSet.add(t.operasionalDanManajemen);
      }

      const { sortKey, label } = getNormalizedDateInfo(t.tanggal || '');
      if (label) {
        if (!bucket.dateMap.has(label)) {
          bucket.dateMap.set(label, { sortKey, dateLabel: label, notes: [] });
        }
        const entry = bucket.dateMap.get(label)!;
        const noteText = extractNoteText(t);
        if (noteText && !entry.notes.some(n => n.toLowerCase() === noteText.toLowerCase())) {
          entry.notes.push(noteText);
        }
      }
    };

    // Map for Pengeluaran Terbayar (total > 0)
    const pengeluaranMap: Record<string, MapBucket> = {};
    // Map for Pengeluaran Belum Terbayar (total === 0)
    const unpaidMap: Record<string, MapBucket> = {};
    // Map for Pemasukan
    const pemasukanMap: Record<string, MapBucket> = {};

    filteredTransactions.forEach(t => {
      const debitVal = Number(t.debit) || 0;
      const k1 = Number(t.kredit) || 0;
      const k2 = Number(t.kredit2) || 0;
      const totKredit = k1 + k2;
      const isDebit = debitVal > 0;

      if (isDebit) {
        // Pemasukan: Hanya ambil dari jenisPengeluaran (atau default jika kosong)
        const rawName = (t.jenisPengeluaran && t.jenisPengeluaran.trim() !== '' && t.jenisPengeluaran.trim() !== '-')
          ? t.jenisPengeluaran.trim()
          : 'Pendapatan Kasir / Penjualan POS';
        recordBucketEntry(pemasukanMap, rawName.toUpperCase(), rawName, debitVal, t);
      } else {
        // PENGELUARAN: WAJIB MURNI DARI "PENGELUARAN 1" (t.jenisPengeluaran)!
        const rawName = (t.jenisPengeluaran && t.jenisPengeluaran.trim() !== '' && t.jenisPengeluaran.trim() !== '-')
          ? t.jenisPengeluaran.trim()
          : 'Lain-lain';
        const normKey = rawName.toUpperCase();

        // Jika jumlah nominal 0, masukkan ke tabel berbeda sebagai pengeluaran belum terbayar
        if (totKredit === 0) {
          recordBucketEntry(unpaidMap, normKey, rawName, 0, t);
        } else {
          recordBucketEntry(pengeluaranMap, normKey, rawName, totKredit, t);
        }
      }
    });

    const buildDateSummary = (dateMap: Map<string, DateNoteEntry>) => {
      const sorted = Array.from(dateMap.values()).sort((a, b) => a.sortKey - b.sortKey);
      const dateEntries = sorted.map(e => ({ dateLabel: e.dateLabel, notes: e.notes }));
      const hasAnyNotes = dateEntries.some(e => e.notes.length > 0);
      const formattedDates = dateEntries.length > 0 ? dateEntries.map(e => e.dateLabel).join(', ') : '-';
      return { dateEntries, hasAnyNotes, formattedDates };
    };

    const toAggList = (buckets: MapBucket[], grandTotal: number): AggItem[] =>
      buckets.map(item => {
        const { dateEntries, hasAnyNotes, formattedDates } = buildDateSummary(item.dateMap);
        return {
          nama: item.displayName,
          frekuensi: item.frekuensi,
          total: item.total,
          presentase: grandTotal > 0 ? parseFloat(((item.total / grandTotal) * 100).toFixed(1)) : 0,
          klasifikasi: Array.from(item.klasifikasiSet).join(', ') || '-',
          formattedDates,
          dateEntries,
          hasAnyNotes,
        };
      });

    // 1. Process Pengeluaran Terbayar
    const paidExpensesRaw = Object.values(pengeluaranMap);
    const grandTotalPengeluaran = paidExpensesRaw.reduce((sum, i) => sum + i.total, 0);
    const totalFrekuensiPengeluaran = paidExpensesRaw.reduce((sum, i) => sum + i.frekuensi, 0);
    paidExpensesRaw.sort((a, b) => b.total - a.total);
    const pengeluaranList: AggItem[] = toAggList(paidExpensesRaw, grandTotalPengeluaran);

    // 2. Process Pengeluaran Belum Terbayar (Nominal Rp 0)
    const unpaidExpensesRaw = Object.values(unpaidMap);
    unpaidExpensesRaw.sort((a, b) => b.frekuensi - a.frekuensi);
    const unpaidList: AggItem[] = toAggList(unpaidExpensesRaw, 0);

    // 3. Process Pemasukan
    const pemasukanRaw = Object.values(pemasukanMap);
    const grandTotalPemasukan = pemasukanRaw.reduce((sum, i) => sum + i.total, 0);
    const totalFrekuensiPemasukan = pemasukanRaw.reduce((sum, i) => sum + i.frekuensi, 0);
    pemasukanRaw.sort((a, b) => b.total - a.total);
    const pemasukanList: AggItem[] = toAggList(pemasukanRaw, grandTotalPemasukan);

    return {
      pengeluaranList,
      grandTotalPengeluaran,
      totalFrekuensiPengeluaran,
      unpaidList,
      totalFrekuensiUnpaid: unpaidList.reduce((sum, i) => sum + i.frekuensi, 0),
      pemasukanList,
      grandTotalPemasukan,
      totalFrekuensiPemasukan
    };
  }, [filteredTransactions]);

  const renderPdfDateAndNotes = (
    item: {
      formattedDates: string;
      dateEntries: { dateLabel: string; notes: string[] }[];
      hasAnyNotes: boolean;
    },
    isAmber = false
  ) => {
    if (!item.dateEntries || item.dateEntries.length === 0) return null;

    if (!item.hasAnyNotes) {
      return (
        <div
          className={`text-[9.5px] font-mono mt-0.5 leading-snug ${
            isAmber ? 'text-amber-800/80' : 'text-slate-500'
          }`}
        >
          <span className={`font-semibold ${isAmber ? 'text-amber-900' : 'text-slate-600'}`}>
            Tgl:
          </span>{' '}
          {item.formattedDates}
        </div>
      );
    }

    return (
      <div
        className={`text-[9.5px] mt-1 space-y-0.5 leading-snug ${
          isAmber ? 'text-amber-900/85' : 'text-slate-600'
        }`}
      >
        {item.dateEntries.map((entry, eIdx) => (
          <div key={eIdx} className="flex items-start gap-1">
            <span
              className={`font-mono font-semibold shrink-0 ${
                isAmber ? 'text-amber-900' : 'text-slate-700'
              }`}
            >
              {entry.dateLabel}
              {entry.notes.length > 0 ? ':' : ''}
            </span>
            {entry.notes.length > 0 && (
              <span className="font-sans break-words">{entry.notes.join(', ')}</span>
            )}
          </div>
        ))}
      </div>
    );
  };

  // Backward compatible alias
  const pengeluaran1Summary = useMemo(() => ({
    list: pdfPrintData.pengeluaranList,
    totalAllKredit: pdfPrintData.grandTotalPengeluaran,
    totalJenis: pdfPrintData.pengeluaranList.length
  }), [pdfPrintData]);

  // Cafe Business Metrics derived from filtered transactions and category configuration
  const cafeMetrics = useMemo(() => {
    return computeCafeMetricsWithConfig(filteredTransactions, ratioConfig);
  }, [filteredTransactions, ratioConfig]);

  // Sub-breakdown of expenses into HPP, Wages, Operasional, and Custom Ratios for PDF Report Table
  const pdfRatioBreakdown = useMemo(() => {
    const totalOmset = pdfPrintData.grandTotalPemasukan > 0 
      ? pdfPrintData.grandTotalPemasukan 
      : (filteredStats.totalDebit || 0);
    const totalAllExpenses = pdfPrintData.grandTotalPengeluaran || 0;

    const mapping = ratioConfig?.categoryMapping || {};
    const explicitOtherSet = new Set(ratioConfig?.explicitOtherCategories || []);
    const customRatiosList = ratioConfig?.customRatios || [];

    const hppList: typeof pdfPrintData.pengeluaranList = [];
    const wagesList: typeof pdfPrintData.pengeluaranList = [];
    const operasionalList: typeof pdfPrintData.pengeluaranList = [];
    const customBuckets: Record<string, typeof pdfPrintData.pengeluaranList> = {};
    customRatiosList.forEach(cr => {
      customBuckets[cr.id] = [];
    });

    pdfPrintData.pengeluaranList.forEach(item => {
      const matchedCustom = customRatiosList.find(cr => (cr.categories || []).includes(item.nama));
      if (matchedCustom) {
        customBuckets[matchedCustom.id].push(item);
        return;
      }

      const mapped = mapping[item.nama];
      let grp: string;
      if (mapped) {
        if (mapped === 'other' && explicitOtherSet.has(item.nama)) {
          grp = 'other';
        } else if (mapped !== 'other') {
          grp = mapped;
        } else {
          grp = detectCategoryGroup(item.nama);
        }
      } else {
        grp = detectCategoryGroup(item.nama);
      }

      if (grp.startsWith('cogs_')) {
        hppList.push(item);
      } else if (grp === 'wages') {
        wagesList.push(item);
      } else if (grp !== 'other') {
        operasionalList.push(item);
      }
    });

    const totalHpp = hppList.reduce((s, i) => s + i.total, 0);
    const totalWages = wagesList.reduce((s, i) => s + i.total, 0);
    const totalOperasional = operasionalList.reduce((s, i) => s + i.total, 0);

    const freqHpp = hppList.reduce((s, i) => s + i.frekuensi, 0);
    const freqWages = wagesList.reduce((s, i) => s + i.frekuensi, 0);
    const freqOperasional = operasionalList.reduce((s, i) => s + i.frekuensi, 0);

    const hppRatio = totalOmset > 0 ? (totalHpp / totalOmset) * 100 : 0;
    const wagesRatio = totalOmset > 0 ? (totalWages / totalOmset) * 100 : 0;
    const operasionalRatio = totalOmset > 0 ? (totalOperasional / totalOmset) * 100 : 0;

    const customSections = customRatiosList.map(cr => {
      const list = customBuckets[cr.id] || [];
      const total = list.reduce((s, i) => s + i.total, 0);
      const freq = list.reduce((s, i) => s + i.frekuensi, 0);
      const ratio = totalOmset > 0 ? (total / totalOmset) * 100 : 0;
      return {
        id: cr.id,
        name: cr.name,
        targetPct: cr.targetPct,
        comparison: cr.comparison,
        list,
        total,
        freq,
        ratio: parseFloat(ratio.toFixed(1))
      };
    });

    const grossProfit = totalOmset - totalHpp;
    const grossProfitMargin = totalOmset > 0 ? (grossProfit / totalOmset) * 100 : 0;

    const netProfit = totalOmset - totalAllExpenses;
    const netProfitMargin = totalOmset > 0 ? (netProfit / totalOmset) * 100 : 0;

    return {
      totalOmset,
      totalAllExpenses,
      hppList,
      totalHpp,
      freqHpp,
      hppRatio: parseFloat(hppRatio.toFixed(1)),
      wagesList,
      totalWages,
      freqWages,
      wagesRatio: parseFloat(wagesRatio.toFixed(1)),
      operasionalList,
      totalOperasional,
      freqOperasional,
      operasionalRatio: parseFloat(operasionalRatio.toFixed(1)),
      customSections,
      grossProfit,
      grossProfitMargin: parseFloat(grossProfitMargin.toFixed(1)),
      netProfit,
      netProfitMargin: parseFloat(netProfitMargin.toFixed(1)),
    };
  }, [pdfPrintData, filteredStats.totalDebit, ratioConfig]);

  // Dynamic AI Financial Condition Analysis for PDF & Dashboard
  const dynamicAiAnalysis = useMemo(() => {
    const netProfit = filteredStats.saldo;
    const isSurplus = netProfit >= 0;
    const npm = cafeMetrics.netProfitMargin;
    const cogs = cafeMetrics.cogsRatio;
    const wages = cafeMetrics.wagesRatio;
    const operasional = cafeMetrics.operasionalRatio;
    const fixedCost = cafeMetrics.totalWages + (cafeMetrics.totalOperasional * 0.6);
    const gpRatio = cafeMetrics.grossProfitMargin / 100;
    const bepTarget = gpRatio > 0 ? fixedCost / gpRatio : 0;
    const isBepAchieved = cafeMetrics.totalSales >= bepTarget;

    const topExpenses = pdfPrintData.pengeluaranList.slice(0, 3);

    return {
      isSurplus,
      netProfit,
      npm,
      cogs,
      wages,
      operasional,
      bepTarget,
      isBepAchieved,
      topExpenses,
      summaryParagraph: isSurplus
        ? `Kondisi keuangan periode ini berada dalam posisi SURPLUS sebesar ${formatRupiah(netProfit)} dengan Net Profit Margin (NPM) mencapai ${npm}%. Kinerja arus kas tergolong sehat dan mampu menopang kebutuhan operasional harian kafe secara mandiri.`
        : `Kondisi keuangan periode ini mengalami DEFISIT sebesar ${formatRupiah(Math.abs(netProfit))} (NPM ${npm}%). Diperlukan pengawasan ketat terhadap pengeluaran harian, pengetatan pos biaya variabel, serta akselerasi omset kasir.`,
      cogsDiagnosis: cogs > targetCogsPct
        ? `Rasio HPP (COGS) tercatat ${cogs}%, berada di atas batas target (${targetCogsPct}%). Penyumbang HPP terbesar adalah Minuman (${cafeMetrics.cogsDrinkRatio}%) dan Makanan (${cafeMetrics.cogsFoodRatio}%). Disarankan audit stok bahan baku dan standarisasi resep barista.`
        : `Rasio HPP (COGS) terjaga sangat aman di angka ${cogs}% (target: ≤${targetCogsPct}%), mencerminkan efisiensi penggunaan bahan baku yang optimal.`,
      fixedCostDiagnosis: wages > targetWagesPct
        ? `Biaya gaji staf (${wages}%) melampaui batas wajar ${targetWagesPct}% omset. Disarankan penyesuaian jadwal shift jam sibuk (peak hours) untuk efisiensi produktivitas.`
        : `Alokasi gaji staf (${wages}%) dan operasional (${operasional}%) terpantau proporsional dan terkendali.`,
      bepDiagnosis: isBepAchieved
        ? `Realisasi omset (${formatRupiah(cafeMetrics.totalSales)}) telah melampaui titik impas BEP (${formatRupiah(bepTarget)}). Setiap tambahan transaksi kasir saat ini langsung berkontribusi pada laba bersih kafe.`
        : `Realisasi omset (${formatRupiah(cafeMetrics.totalSales)}) masih berada di bawah target BEP (${formatRupiah(bepTarget)}). Diperlukan tambahan omset sekitar ${formatRupiah(bepTarget - cafeMetrics.totalSales)} untuk mencapai titik impas operasional.`,
      recommendations: [
        cogs > targetCogsPct 
          ? 'Terapkan SOP timbangan ketat pada bar barista dan dapur kitchen untuk mencegah waste/pemborosan bahan baku.'
          : 'Pertahankan margin bahan baku dan dorong promosi combo menu ber-margin tinggi (high gross profit).',
        !isBepAchieved
          ? 'Tingkatkan rata-rata nilai transaksi (Average Order Value) melalui program upselling kasir dan promo bundling jam sepi.'
          : 'Alokasikan sebagian surplus laba bersih untuk cadangan kas darurat (emergency fund) dan modal restock bahan baku.',
        pdfPrintData.unpaidList.length > 0
          ? `Terdapat ${pdfPrintData.unpaidList.length} jenis pengeluaran pending/belum terbayar. Segera jadwalkan pelunasan berkala agar tidak mengganggu likuiditas kas periode berikutnya.`
          : 'Disiplin pencatatan transaksi harian sudah sangat baik, pertahankan rekonsiliasi kas kasir setiap pergantian shift.'
      ]
    };
  }, [filteredStats, cafeMetrics, pdfPrintData]);
  // Paginated transactions
  const paginatedTransactions = useMemo(() => {
    const startIndex = (currentPage - 1) * itemsPerPage;
    return filteredTransactions.slice(startIndex, startIndex + itemsPerPage);
  }, [filteredTransactions, currentPage]);

  const totalPages = Math.ceil(filteredTransactions.length / itemsPerPage) || 1;

  // Clear all filters
  const handleClearFilters = () => {
    setSearchTerm('');
    setSelectedCategory('all');
    setStartDate('');
    setEndDate('');
    setFilterType('all');
    setQuickFilter('all');
    setFilterOpMan('all');
    setSelectedMonth('all');
    localStorage.setItem('aruskas_selected_dashboard_month', 'all');
    setCurrentPage(1);
  };

  const getFilterPeriodLabel = () => {
    if (selectedMonth !== 'all') return selectedMonth;
    if (quickFilter === 'this_month') return 'Bulan Ini';
    if (quickFilter === 'last_month') return 'Bulan Lalu';
    if (quickFilter === 'this_year') return 'Tahun Ini';
    if (startDate || endDate) {
      return `${startDate ? formatLocalDate(startDate) : 'Mulai'} s.d. ${endDate ? formatLocalDate(endDate) : 'Sekarang'}`;
    }
    return 'Semua Waktu';
  };

  // Quick Preset Handlers
  const handleQuickPreset = (preset: typeof quickFilter) => {
    handleFilterChange(() => {
      setQuickFilter(preset);
      // Clear manual dates if using quick preset
      setStartDate('');
      setEndDate('');
      setSelectedMonth('all');
    });
  };

  // Download filtered transactions summary to CSV
  const handleDownloadCSV = () => {
    let periodName = 'Semua_Waktu';
    if (selectedMonth !== 'all') {
      periodName = selectedMonth.replace(/\s+/g, '_');
    } else if (quickFilter === 'this_month') {
      periodName = 'Bulan_Ini';
    } else if (quickFilter === 'last_month') {
      periodName = 'Bulan_Lalu';
    } else if (quickFilter === 'this_year') {
      periodName = 'Tahun_Ini';
    } else if (startDate || endDate) {
      periodName = `${startDate || 'Mulai'}_sd_${endDate || 'Sampai'}`;
    }

    const timestamp = new Date().toISOString().replace(/[:.]/g, '-').slice(0, 19);
    const filename = `Rangkuman_Transaksi_${periodName}_${timestamp}.csv`;

    // Metadata header comments for easy bookkeeping reference
    const metaHeader = [
      `"LAPORAN REKAPITULASI BASCO CASHFLOW"`,
      `"Tanggal Unduh:","${new Date().toLocaleString('id-ID')}"`,
      `"Periode Filter:","${selectedMonth !== 'all' ? selectedMonth : quickFilter === 'all' ? 'Semua Waktu' : quickFilter === 'this_month' ? 'Bulan Ini' : quickFilter === 'last_month' ? 'Bulan Lalu' : 'Tahun Ini'}"`,
      `"Rentang Tanggal:","${startDate || '-'} s/d ${endDate || '-'}"`,
      `"Pencarian Keterangan/Kategori:","${searchTerm || '-'}"`,
      `"Filter Kategori:","${selectedCategory === 'all' ? 'Semua Kategori' : selectedCategory}"`,
      `"Filter Klasifikasi:","${filterOpMan === 'all' ? 'Semua Klasifikasi' : filterOpMan}"`,
      `"Filter Tipe:","${filterType === 'all' ? 'Semua Tipe' : filterType === 'debit' ? 'Pemasukan' : 'Pengeluaran'}"`,
      `"Total Debit (Pemasukan):","${filteredStats.totalDebit}"`,
      `"Total Kredit (Pengeluaran):","${filteredStats.totalKredit}"`,
      `"Saldo Bersih:","${filteredStats.saldo}"`,
      `""` // Spacer line
    ];

    const columnHeaders = [
      "No",
      "Tanggal",
      "Tipe",
      "Klasifikasi",
      "Pengeluaran 1",
      "Kredit 1 (IDR)",
      "Kategori Keterangan",
      "Kredit 2 (IDR)",
      "Keterangan Detail",
      "Debit (IDR)",
      "Total Transaksi (IDR)"
    ];

    const csvRows = [
      ...metaHeader,
      columnHeaders.map(col => `"${col.replace(/"/g, '""')}"`).join(',')
    ];

    filteredTransactions.forEach((t, index) => {
      const isDebit = t.debit > 0;
      const typeLabel = isDebit ? "Pemasukan" : "Pengeluaran";
      const totalAmount = isDebit ? t.debit : (t.kredit + (t.kredit2 || 0));
      
      const row = [
        index + 1,
        t.tanggal,
        typeLabel,
        t.operasionalDanManajemen || "-",
        t.jenisPengeluaran || "-",
        isDebit ? 0 : t.kredit,
        (t.jenisPengeluaran2 && t.jenisPengeluaran2 !== '-') ? t.jenisPengeluaran2 : "-",
        isDebit ? 0 : (t.kredit2 || 0),
        t.keterangan || "-",
        isDebit ? t.debit : 0,
        totalAmount
      ];

      const formattedRow = row.map(val => {
        const strVal = String(val === null || val === undefined ? '' : val);
        return `"${strVal.replace(/"/g, '""')}"`;
      }).join(',');

      csvRows.push(formattedRow);
    });

    const csvContent = "\uFEFF" + csvRows.join("\n");
    const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.setAttribute("href", url);
    link.setAttribute("download", filename);
    link.style.visibility = 'hidden';
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  };

  // Print handler with temporary document title update
  const handlePrintPDF = () => {
    let periodName = 'Semua_Waktu';
    if (selectedMonth !== 'all') {
      periodName = selectedMonth.replace(/\s+/g, '_');
    } else if (quickFilter === 'this_month') {
      periodName = 'Bulan_Ini';
    } else if (quickFilter === 'last_month') {
      periodName = 'Bulan_Lalu';
    } else if (quickFilter === 'this_year') {
      periodName = 'Tahun_Ini';
    } else if (startDate || endDate) {
      periodName = `${startDate || 'Mulai'}_sd_${endDate || 'Sampai'}`;
    }

    const originalTitle = document.title;
    document.title = `Laporan_Keuangan_Basco_${periodName}`;
    window.print();
    setTimeout(() => {
      document.title = originalTitle;
    }, 1500);
  };

  // Direct download PDF using html2canvas & jsPDF
  const handleDirectDownloadPDF = async () => {
    const reportElem = document.getElementById('print-report-container');
    if (!reportElem) return;

    setIsGeneratingPdf(true);
    try {
      let periodName = 'Semua_Waktu';
      if (selectedMonth !== 'all') {
        periodName = selectedMonth.replace(/\s+/g, '_');
      } else if (quickFilter === 'this_month') {
        periodName = 'Bulan_Ini';
      } else if (quickFilter === 'last_month') {
        periodName = 'Bulan_Lalu';
      } else if (quickFilter === 'this_year') {
        periodName = 'Tahun_Ini';
      }

      // Clone the printable report element to render off-screen with clean styles
      const clone = reportElem.cloneNode(true) as HTMLElement;
      clone.classList.remove('hidden');
      clone.style.display = 'block';
      clone.style.position = 'fixed';
      clone.style.top = '-99999px';
      clone.style.left = '0';
      clone.style.width = '800px';
      clone.style.maxWidth = '800px';
      clone.style.backgroundColor = '#ffffff';
      clone.style.color = '#0f172a';
      clone.style.zIndex = '-9999';
      clone.style.padding = '32px';
      document.body.appendChild(clone);

      const canvas = await html2canvas(clone, {
        scale: 2,
        useCORS: true,
        logging: false,
        backgroundColor: '#ffffff'
      });
      document.body.removeChild(clone);

      const imgData = canvas.toDataURL('image/jpeg', 0.95);
      const pdf = new jsPDF({
        orientation: 'portrait',
        unit: 'mm',
        format: 'a4'
      });

      const imgWidth = 210; // A4 width mm
      const pageHeight = 297; // A4 height mm
      const imgHeight = (canvas.height * imgWidth) / canvas.width;
      let heightLeft = imgHeight;
      let position = 0;

      pdf.addImage(imgData, 'JPEG', 0, position, imgWidth, imgHeight);
      heightLeft -= pageHeight;

      while (heightLeft > 0) {
        position = heightLeft - imgHeight;
        pdf.addPage();
        pdf.addImage(imgData, 'JPEG', 0, position, imgWidth, imgHeight);
        heightLeft -= pageHeight;
      }

      pdf.save(`Laporan_Keuangan_Basco_${periodName}.pdf`);
    } catch (err) {
      console.error("Gagal mengunduh PDF secara langsung, beralih ke print dialog:", err);
      handlePrintPDF();
    } finally {
      setIsGeneratingPdf(false);
    }
  };

  // Delete handler with custom confirmation window
  const handleDeleteClick = async (t: Transaction) => {
    const isDebit = t.debit > 0;
    const totalAmount = isDebit ? t.debit : (t.kredit + (t.kredit2 || 0));
    const confirmation = window.confirm(
      `Hapus transaksi ini?\n\nTanggal: ${formatLocalDate(t.tanggal)}\nKategori: ${t.jenisPengeluaran}${t.jenisPengeluaran2 && t.jenisPengeluaran2 !== '-' ? ` & ${t.jenisPengeluaran2}` : ''}\nJumlah: ${formatRupiah(totalAmount)}\nKeterangan: ${t.keterangan || '-'}\n\nTindakan ini akan menghapus baris data di Google Sheets Anda secara permanen.`
    );
    if (confirmation) {
      await onDeleteTransaction(t.id);
    }
  };

  // Custom SVG Bar Chart Calculation
  const chartHeight = 180;
  const paddingBottom = 25;
  const paddingTop = 15;
  
  const maxChartValue = useMemo(() => {
    const vals = monthlyData.flatMap(d => [d.debit, d.kredit]);
    const maxVal = Math.max(...vals);
    return maxVal > 0 ? maxVal * 1.15 : 100000; // 15% padding for peak, min height scale 100k
  }, [monthlyData]);

  return (
    <>
      <div className="space-y-6 w-full max-w-[1680px] mx-auto px-2 sm:px-3 lg:px-4 py-4 print:hidden" id="dashboard-root">
      
      {/* HEADER SECTION */}
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-4 bg-white p-6 rounded border border-slate-200">
        <div>
          <h2 className="text-xl font-bold text-slate-900 tracking-tight">
            Basco Cashflow
          </h2>
          <div className="flex items-center gap-2 mt-1 flex-wrap">
            <p className="text-[10px] text-amber-800 font-bold uppercase tracking-widest">
              Real-time Spreadsheet Dashboard
            </p>
            <span className="text-slate-300">•</span>
            <span className="text-[10px] font-bold text-slate-500">
              Periode: <strong className="text-slate-800">{selectedMonth === 'all' ? 'Semua Bulan' : selectedMonth}</strong>
            </span>
          </div>
        </div>
        <div className="flex flex-wrap items-center gap-3 shrink-0">
          <div className="flex items-center gap-3 px-4 py-2.5 rounded-xl bg-teal-50/90 border border-teal-200/90 shadow-2xs">
            <div className="flex flex-col">
              <div className="flex items-center gap-1.5">
                <span className="h-2 w-2 rounded-full bg-emerald-500 inline-block animate-pulse" />
                <span className="text-[10px] font-extrabold text-teal-800 uppercase tracking-widest">
                  Status Sinkronisasi
                </span>
              </div>
              <div className="flex items-center gap-2 mt-0.5">
                <span className="text-xs font-bold text-emerald-700">
                  Synced with Spreadsheet
                </span>
                <span className="text-teal-300">•</span>
                <span className="text-[11px] font-semibold text-teal-700">
                  {filteredTransactions.length} Transaksi tercatat
                </span>
              </div>
            </div>
          </div>
        </div>
      </div>

      {/* PILIHAN TAMPILAN BULAN / MONTH SELECTOR BAR */}
      <div className="bg-white rounded-xl border border-slate-200 p-4 shadow-2xs">
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
          
          {/* Left: Label & Month Selector Controls */}
          <div className="flex flex-col sm:flex-row sm:items-center gap-3">
            <div className="flex items-center gap-2.5">
              <div className="p-2 bg-amber-50 text-amber-800 rounded-lg border border-amber-200 shrink-0">
                <Calendar className="h-4 w-4" />
              </div>
              <div>
                <span className="text-[10px] font-black uppercase tracking-wider text-slate-400 block">
                  Pilihan Tampilan Bulan
                </span>
                <div className="flex items-center gap-2 mt-0.5">
                  <span className="text-sm font-black text-slate-900 tracking-tight">
                    {selectedMonth === 'all' ? 'Semua Bulan (Kumulatif)' : selectedMonth}
                  </span>
                  {selectedMonth === thisMonthLabel && (
                    <span className="px-1.5 py-0.5 rounded text-[9px] font-black uppercase bg-emerald-100 text-emerald-800 border border-emerald-200">
                      Bulan Ini
                    </span>
                  )}
                  {selectedMonth === lastMonthLabel && (
                    <span className="px-1.5 py-0.5 rounded text-[9px] font-black uppercase bg-sky-100 text-sky-800 border border-sky-200">
                      Bulan Lalu
                    </span>
                  )}
                </div>
              </div>
            </div>

            {/* Navigation Buttons & Dropdown */}
            <div className="flex items-center gap-1.5 sm:ml-2">
              <button
                type="button"
                onClick={() => navigateMonth('prev')}
                className="p-2 bg-slate-50 hover:bg-slate-100 border border-slate-200 text-slate-700 hover:text-slate-950 rounded-lg transition cursor-pointer"
                title="Pindah ke Bulan Sebelumnya"
              >
                <ChevronLeft className="h-4 w-4" />
              </button>

              <div className="relative min-w-[210px] sm:min-w-[245px]">
                <select
                  value={selectedMonth}
                  onChange={(e) => handleMonthSelect(e.target.value)}
                  className="w-full pl-3 pr-8 py-2 text-xs font-black rounded-lg border border-slate-300 text-slate-800 bg-white hover:border-slate-400 focus:border-amber-600 focus:outline-none focus:ring-2 focus:ring-amber-500/20 transition-all cursor-pointer shadow-2xs"
                >
                  <option value="all">🌐 Semua Bulan (Kumulatif)</option>
                  {uniqueMonths.map(month => {
                    const count = monthTransactionCounts[month] || 0;
                    const isCurrent = month === thisMonthLabel;
                    return (
                      <option key={month} value={month}>
                        {isCurrent ? `⭐ ${month} (Bulan Ini - ${count} data)` : `📅 ${month} (${count} data)`}
                      </option>
                    );
                  })}
                </select>
              </div>

              <button
                type="button"
                onClick={() => navigateMonth('next')}
                className="p-2 bg-slate-50 hover:bg-slate-100 border border-slate-200 text-slate-700 hover:text-slate-950 rounded-lg transition cursor-pointer"
                title="Pindah ke Bulan Berikutnya"
              >
                <ChevronRight className="h-4 w-4" />
              </button>
            </div>
          </div>

          {/* Right: Quick Presets */}
          <div className="flex items-center gap-2 flex-wrap border-t lg:border-t-0 pt-3 lg:pt-0 border-slate-100">
            <span className="text-[10px] font-black uppercase tracking-wider text-slate-400">
              Pintasan:
            </span>

            <button
              type="button"
              onClick={() => handleMonthSelect('all')}
              className={`px-3 py-1.5 text-xs font-bold rounded-lg transition cursor-pointer border ${
                selectedMonth === 'all'
                  ? 'bg-slate-900 text-white border-slate-900 shadow-xs'
                  : 'bg-slate-50 text-slate-700 hover:bg-slate-100 border-slate-200'
              }`}
            >
              Semua Bulan
            </button>

            <button
              type="button"
              onClick={() => handleMonthSelect(thisMonthLabel)}
              className={`px-3 py-1.5 text-xs font-bold rounded-lg transition cursor-pointer border ${
                selectedMonth === thisMonthLabel
                  ? 'bg-amber-800 text-white border-amber-800 shadow-xs'
                  : 'bg-slate-50 text-slate-700 hover:bg-slate-100 border-slate-200'
              }`}
            >
              Bulan Ini
            </button>

            <button
              type="button"
              onClick={() => handleMonthSelect(lastMonthLabel)}
              className={`px-3 py-1.5 text-xs font-bold rounded-lg transition cursor-pointer border ${
                selectedMonth === lastMonthLabel
                  ? 'bg-amber-800 text-white border-amber-800 shadow-xs'
                  : 'bg-slate-50 text-slate-700 hover:bg-slate-100 border-slate-200'
              }`}
            >
              Bulan Lalu
            </button>

            {selectedMonth !== 'all' && (
              <button
                type="button"
                onClick={() => handleMonthSelect('all')}
                className="px-2.5 py-1.5 text-rose-700 bg-rose-50 hover:bg-rose-100 border border-rose-200 text-xs font-bold rounded-lg transition cursor-pointer flex items-center gap-1"
                title="Kembalikan ke Semua Bulan"
              >
                <X className="h-3.5 w-3.5" />
                <span>Reset Bulan</span>
              </button>
            )}
          </div>

        </div>

        {/* Selected Month Summary Info */}
        <div className="mt-3 pt-2.5 border-t border-slate-100 flex items-center text-xs text-slate-500 gap-2 font-medium">
          <span className="inline-block w-2 h-2 rounded-full bg-amber-500"></span>
          <span>
            {selectedMonth === 'all' ? (
              <>Menampilkan data kas <strong>seluruh bulan (kumulatif)</strong> ({filteredTransactions.length} baris transaksi).</>
            ) : (
              <>Data kas difokuskan untuk periode <strong>{selectedMonth}</strong> ({filteredTransactions.length} transaksi).</>
            )}
          </span>
        </div>
      </div>

      {/* NOTIFIKASI BAHAN YANG HARUS DIBELANJAKAN (SHEET 4) */}
      {shoppingMetrics.urgentCount > 0 && (
        <div className="bg-linear-to-r from-rose-500/10 via-amber-500/10 to-rose-500/10 border border-rose-300 rounded-xl p-3.5 sm:p-4 flex flex-col sm:flex-row sm:items-center justify-between gap-3 shadow-2xs">
          <div className="flex items-center space-x-3 min-w-0">
            <div className="p-2.5 bg-rose-500 text-white rounded-xl shadow-xs shrink-0">
              <ShoppingCart className="h-5 w-5" />
            </div>
            <div className="min-w-0">
              <div className="flex flex-wrap items-center gap-2">
                <span className="text-xs sm:text-sm font-black text-slate-900 tracking-tight">
                  Notifikasi Belanja Bahan (Sheet 4): {shoppingMetrics.urgentCount} Bahan Mendesak Perlu Dibeli!
                </span>
                <span className="text-[10px] font-black bg-rose-100 text-rose-800 px-2 py-0.5 rounded-full border border-rose-300 animate-pulse">
                  Stok Kritis
                </span>
              </div>
              <p className="text-xs text-slate-600 font-medium mt-0.5">
                Total {shoppingMetrics.needToBuyCount} bahan menunggu pengadaan dengan estimasi anggaran Rp{shoppingMetrics.totalEstimatedBudget.toLocaleString('id-ID')}. Data tersinkron dari spreadsheet Sheet 4.
              </p>
            </div>
          </div>
          {onNavigateToShopping && (
            <button
              type="button"
              onClick={onNavigateToShopping}
              className="px-3.5 py-2 bg-rose-600 hover:bg-rose-700 text-white text-xs font-black rounded-xl transition cursor-pointer flex items-center justify-center space-x-1.5 shrink-0 shadow-2xs"
            >
              <span>Buka Laporan Belanja</span>
              <ChevronRight className="h-4 w-4" />
            </button>
          )}
        </div>
      )}

      {/* CORE FINANCIALS GRID (COLORED CARDS) */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-4 sm:gap-5">
        
        {/* TOTAL DEBIT (PEMASUKAN) */}
        <div className="bg-emerald-50/80 p-5 rounded-2xl border border-emerald-200/80 shadow-2xs flex flex-col justify-between min-h-[124px] transition-colors">
          <div className="flex items-center justify-between gap-2">
            <div>
              <span className="text-[10.5px] font-bold text-emerald-800/80 uppercase tracking-widest block">
                Total Debit
              </span>
              <span className="text-[10px] font-semibold text-emerald-700/80">
                (Uang Masuk)
              </span>
            </div>
            <span className="text-[10px] font-semibold text-emerald-800 bg-white/80 px-2 py-0.5 rounded-full border border-emerald-200/80 truncate max-w-[110px]" title={selectedMonth === 'all' ? 'Semua Waktu' : selectedMonth}>
              {selectedMonth === 'all' ? 'Semua Waktu' : selectedMonth}
            </span>
          </div>
          <h3 className="text-2xl font-black text-emerald-950 truncate mt-2">
            {formatRupiah(filteredStats.totalDebit)}
          </h3>
          <div className="w-full h-1.5 rounded-full bg-emerald-200/70 mt-3 overflow-hidden">
            <div className="w-3/4 h-full rounded-full bg-emerald-500"></div>
          </div>
        </div>

        {/* TOTAL KREDIT (PENGELUARAN) */}
        <div className="bg-rose-50/80 p-5 rounded-2xl border border-rose-200/80 shadow-2xs flex flex-col justify-between min-h-[124px] transition-colors">
          <div className="flex items-center justify-between gap-2">
            <div>
              <span className="text-[10.5px] font-bold text-rose-800/80 uppercase tracking-widest block">
                Total Kredit
              </span>
              <span className="text-[10px] font-semibold text-rose-700/80">
                (Uang Keluar)
              </span>
            </div>
            <span className="text-[10px] font-semibold text-rose-800 bg-white/80 px-2 py-0.5 rounded-full border border-rose-200/80 truncate max-w-[110px]" title={selectedMonth === 'all' ? 'Semua Waktu' : selectedMonth}>
              {selectedMonth === 'all' ? 'Semua Waktu' : selectedMonth}
            </span>
          </div>
          <h3 className="text-2xl font-black text-rose-700 truncate mt-2">
            {formatRupiah(filteredStats.totalKredit)}
          </h3>
          <div className="w-full h-1.5 rounded-full bg-rose-200/70 mt-3 overflow-hidden">
            <div className="w-1/2 h-full rounded-full bg-rose-500"></div>
          </div>
        </div>

        {/* SALDO BERSIH */}
        <div className="bg-sky-50/80 p-5 rounded-2xl border border-sky-200/80 shadow-2xs flex flex-col justify-between min-h-[124px] transition-colors">
          <div className="flex items-center justify-between gap-2">
            <div>
              <span className="text-[10.5px] font-bold text-sky-900/80 uppercase tracking-widest block">
                Saldo Bersih
              </span>
              <span className="text-[10px] font-semibold text-sky-700/80">
                (Selisih Kas)
              </span>
            </div>
            <span className="text-[10px] font-semibold text-sky-800 bg-white/80 px-2 py-0.5 rounded-full border border-sky-200/80 truncate max-w-[110px]" title={selectedMonth === 'all' ? 'Semua Waktu' : selectedMonth}>
              {selectedMonth === 'all' ? 'Semua Waktu' : selectedMonth}
            </span>
          </div>
          <h3 className={`text-2xl font-black truncate mt-2 ${filteredStats.saldo < 0 ? 'text-rose-700' : 'text-sky-950'}`}>
            {formatRupiah(filteredStats.saldo)}
          </h3>
          <div className="w-full h-1.5 rounded-full bg-sky-200/70 mt-3 overflow-hidden">
            <div className="w-1/2 h-full rounded-full bg-sky-500"></div>
          </div>
        </div>

        {/* TOTAL MENU TERJUAL & MARGIN */}
        <div className="bg-amber-50/80 p-5 rounded-2xl border border-amber-200/80 shadow-2xs flex flex-col justify-between min-h-[124px] transition-colors">
          <div className="flex items-center justify-between gap-2">
            <span className="text-[10.5px] font-bold text-amber-900/80 uppercase tracking-widest">
              Menu Terjual
            </span>
            <span className="text-[10px] font-semibold text-amber-900 bg-white/80 px-2 py-0.5 rounded-full border border-amber-200/80 truncate max-w-[110px]" title={selectedMonth === 'all' ? 'Semua Waktu' : selectedMonth}>
              {selectedMonth === 'all' ? 'Semua Waktu' : selectedMonth}
            </span>
          </div>
          <div className="mt-2">
            <h3 className="text-2xl font-black text-amber-950 truncate">
              {monthlyMenuSalesStats.totalCups.toLocaleString('id-ID')} <span className="text-sm font-bold text-amber-800/80">Porsi</span>
            </h3>
            <div className="mt-1 flex items-center justify-between gap-1.5 text-[11px]">
              <span className="text-amber-900/80 font-medium truncate">
                Margin: <strong className="text-emerald-700">{formatRupiah(monthlyMenuSalesStats.grossMarginRp)}</strong>
              </span>
              <span className={`px-1.5 py-0.5 rounded-full text-[10px] font-bold shrink-0 ${
                monthlyMenuSalesStats.grossMarginPct >= 50
                  ? 'bg-white/90 text-emerald-700 border border-emerald-200/80'
                  : 'bg-white/90 text-amber-800 border border-amber-200/80'
              }`}>
                {monthlyMenuSalesStats.grossMarginPct.toFixed(1)}%
              </span>
            </div>
          </div>
          <div className="w-full h-1.5 rounded-full bg-amber-200/70 mt-3 overflow-hidden">
            <div
              className="h-full rounded-full bg-amber-500 transition-all duration-300"
              style={{ width: `${Math.min(100, Math.max(0, monthlyMenuSalesStats.grossMarginPct))}%` }}
            />
          </div>
        </div>

        {/* TOTAL KAS BESAR / SALDO KESELURUHAN */}
        <div className="bg-indigo-50/85 p-5 rounded-2xl border border-indigo-200/90 shadow-2xs flex flex-col justify-between min-h-[124px] transition-colors">
          <div className="flex items-center justify-between gap-1.5">
            <span className="text-[10.5px] font-bold text-indigo-900/85 uppercase tracking-widest truncate">
              Total Kas Besar
            </span>
            <select
              value={kasBesarYear}
              onChange={(e) => setKasBesarYear(e.target.value)}
              aria-label="Pilih Tahun Total Kas Besar"
              className="text-[10px] font-bold text-indigo-900 bg-white/90 px-2 py-0.5 rounded-full border border-indigo-200 focus:outline-none focus:border-indigo-400 cursor-pointer shrink-0"
            >
              <option value="all">Semua Tahun</option>
              {availableKasBesarYears.map((yr) => (
                <option key={yr} value={String(yr)}>Tahun {yr}</option>
              ))}
            </select>
          </div>
          <div className="mt-2">
            <h3 className={`text-2xl font-black truncate ${kasBesarStats.saldo < 0 ? 'text-rose-700' : 'text-indigo-950'}`}>
              {formatRupiah(kasBesarStats.saldo)}
            </h3>
            <div className="mt-1 flex items-center justify-between gap-1 text-[10px] font-semibold text-indigo-900/80">
              <span className="truncate" title={`Total Debit: ${formatRupiah(kasBesarStats.totalDebit)}`}>
                D: <strong className="text-emerald-700">{formatRupiah(kasBesarStats.totalDebit)}</strong>
              </span>
              <span className="truncate" title={`Total Kredit: ${formatRupiah(kasBesarStats.totalKredit)}`}>
                K: <strong className="text-rose-700">{formatRupiah(kasBesarStats.totalKredit)}</strong>
              </span>
            </div>
          </div>
          <div className="mt-2 flex items-center justify-between text-[10px] text-indigo-700/90 font-semibold">
            <span>{kasBesarYear === 'all' ? 'Gabungan seluruh bulan' : `Gabungan bulan ${kasBesarYear}`}</span>
            <span>{kasBesarStats.count} trx</span>
          </div>
        </div>

      </div>

      {/* TARGET OMSET BULANAN & PROGRESS BAR CARD */}
      <div className="bg-white rounded-2xl border border-slate-200/80 p-5 md:p-6 shadow-2xs relative overflow-hidden">
        <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4 pb-4 border-b border-slate-100">
          <div className="flex items-start gap-3">
            <div className={`p-2.5 rounded-xl shrink-0 ${
              monthlyOmsetMetrics.isAchieved 
                ? 'bg-emerald-100 text-emerald-800' 
                : 'bg-indigo-50 text-indigo-700'
            }`}>
              <Target className="h-6 w-6" />
            </div>
            <div>
              <div className="flex items-center gap-2 flex-wrap">
                <h3 className="text-base font-black text-slate-900 tracking-tight">
                  Target Omset Bulanan: {monthlyOmsetMetrics.monthLabel}
                </h3>
                {selectedMonth === 'all' && (
                  <button
                    type="button"
                    onClick={() => handleMonthSelect(monthlyOmsetMetrics.monthLabel)}
                    className="text-[10px] font-bold text-indigo-700 hover:text-indigo-900 hover:underline cursor-pointer bg-indigo-50 px-2 py-0.5 rounded border border-indigo-100 transition"
                    title={`Klik untuk memfokuskan seluruh kartu dashboard ke bulan ${monthlyOmsetMetrics.monthLabel}`}
                  >
                    Fokuskan dashboard ke {monthlyOmsetMetrics.monthLabel} →
                  </button>
                )}
                <span className={`text-[10px] px-2.5 py-0.5 rounded-full font-black tracking-wider uppercase inline-flex items-center gap-1 ${
                  monthlyOmsetMetrics.isAchieved
                    ? 'bg-emerald-100 text-emerald-800 border border-emerald-300'
                    : monthlyOmsetMetrics.progressPercent >= 75
                      ? 'bg-amber-100 text-amber-900 border border-amber-300'
                      : 'bg-indigo-100 text-indigo-800 border border-indigo-200'
                }`}>
                  {monthlyOmsetMetrics.isAchieved ? (
                    <>
                      <Award className="h-3 w-3 text-emerald-700" />
                      Target Tercapai!
                    </>
                  ) : (
                    <>
                      <Zap className="h-3 w-3 text-indigo-600" />
                      Pencapaian {monthlyOmsetMetrics.progressPercent}%
                    </>
                  )}
                </span>
              </div>
              <p className="text-xs text-slate-500 mt-0.5 font-medium">
                Pencapaian penerimaan kas/penjualan kotor vs target penjualan yang ditetapkan untuk periode {monthlyOmsetMetrics.monthLabel}
              </p>
            </div>
          </div>

          {/* Quick Target Editor */}
          <div className="flex items-center gap-2 self-start lg:self-center">
            {isEditingTargetOmset ? (
              <div className="flex items-center gap-2 bg-slate-50 p-1.5 rounded-xl border border-slate-300">
                <span className="text-xs font-bold text-slate-500 pl-2">Rp</span>
                <input
                  type="text"
                  value={tempTargetOmset}
                  onChange={(e) => setTempTargetOmset(e.target.value)}
                  placeholder="Target (Rp)"
                  className="w-32 sm:w-36 text-xs font-extrabold text-slate-900 bg-white border border-slate-300 rounded-lg px-2.5 py-1 focus:outline-none focus:ring-2 focus:ring-indigo-500"
                  autoFocus
                />
                <button
                  type="button"
                  onClick={handleSaveTargetOmset}
                  className="px-2.5 py-1 bg-indigo-600 hover:bg-indigo-700 text-white font-black text-xs rounded-lg transition cursor-pointer flex items-center gap-1"
                >
                  <Check className="h-3.5 w-3.5" />
                  <span>Simpan</span>
                </button>
                <button
                  type="button"
                  onClick={() => setIsEditingTargetOmset(false)}
                  className="px-2 py-1 bg-slate-200 hover:bg-slate-300 text-slate-700 font-bold text-xs rounded-lg transition cursor-pointer"
                >
                  <X className="h-3.5 w-3.5" />
                </button>
              </div>
            ) : (
              <button
                type="button"
                onClick={() => {
                  setTempTargetOmset(String(targetOmsetBulanan));
                  setIsEditingTargetOmset(true);
                }}
                className="px-3 py-1.5 bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-bold rounded-xl border border-slate-200 transition cursor-pointer flex items-center gap-1.5"
                title="Klik untuk mengubah nilai target omset bulanan"
              >
                <Edit2 className="h-3 w-3 text-slate-500" />
                <span>Atur Target ({formatRupiah(targetOmsetBulanan)})</span>
              </button>
            )}
          </div>
        </div>

        {/* Big Progress Bar Visualization */}
        <div className="mt-5 space-y-2">
          <div className="flex justify-between items-baseline text-xs font-bold">
            <div className="flex items-baseline gap-2">
              <span className="text-slate-500 font-semibold">Omset Terkumpul:</span>
              <span className="text-xl font-black text-slate-900 font-mono tracking-tight">
                {formatRupiah(monthlyOmsetMetrics.actualDebit)}
              </span>
            </div>
            <div className="flex items-baseline gap-2 text-right">
              <span className="text-slate-500 font-semibold">Target:</span>
              <span className="text-lg font-black text-indigo-700 font-mono">
                {formatRupiah(monthlyOmsetMetrics.target)}
              </span>
            </div>
          </div>

          {/* Graphical Progress Track */}
          <div className="w-full h-4 bg-slate-200 rounded-full overflow-hidden p-0.5 relative shadow-inner">
            <div
              className={`h-full rounded-full transition-all duration-700 ease-out relative ${
                monthlyOmsetMetrics.isAchieved
                  ? 'bg-gradient-to-r from-emerald-500 to-teal-400'
                  : monthlyOmsetMetrics.progressPercent >= 75
                    ? 'bg-gradient-to-r from-amber-500 to-emerald-500'
                    : monthlyOmsetMetrics.progressPercent >= 40
                      ? 'bg-gradient-to-r from-indigo-500 to-amber-500'
                      : 'bg-gradient-to-r from-indigo-600 to-indigo-400'
              }`}
              style={{ width: `${Math.min(monthlyOmsetMetrics.progressPercent, 100)}%` }}
            />
          </div>

          {/* Sub-markers under progress bar */}
          <div className="flex justify-between text-[10px] text-slate-400 font-bold px-1">
            <span>0%</span>
            <span>25%</span>
            <span>50%</span>
            <span>75%</span>
            <span className="font-extrabold text-slate-600">100% (Target)</span>
          </div>
        </div>

        {/* 4 Informative Operational Metrics */}
        <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 mt-4 pt-4 border-t border-slate-100">
          <div className="bg-slate-50 p-3 rounded-xl border border-slate-200">
            <span className="text-[10px] uppercase font-bold text-slate-400 tracking-wider block">
              Persentase Capaian
            </span>
            <span className={`text-base font-black font-mono mt-0.5 block ${
              monthlyOmsetMetrics.isAchieved ? 'text-emerald-700' : 'text-indigo-700'
            }`}>
              {monthlyOmsetMetrics.progressPercent}%
            </span>
            <span className="text-[9px] text-slate-500 font-medium">
              {monthlyOmsetMetrics.isAchieved ? 'Melampaui target' : `${(100 - monthlyOmsetMetrics.progressPercent).toFixed(1)}% lagi menuju 100%`}
            </span>
          </div>

          <div className="bg-slate-50 p-3 rounded-xl border border-slate-200">
            <span className="text-[10px] uppercase font-bold text-slate-400 tracking-wider block">
              Kekurangan Omset
            </span>
            <span className={`text-base font-black font-mono mt-0.5 block ${
              monthlyOmsetMetrics.remaining === 0 ? 'text-emerald-700' : 'text-amber-700'
            }`}>
              {monthlyOmsetMetrics.remaining === 0 ? 'Lunas (0)' : formatRupiah(monthlyOmsetMetrics.remaining)}
            </span>
            <span className="text-[9px] text-slate-500 font-medium">
              {monthlyOmsetMetrics.remaining === 0 ? 'Target terpenuhi sempurna' : 'Nominal selisih target'}
            </span>
          </div>

          <div className="bg-slate-50 p-3 rounded-xl border border-slate-200">
            <span className="text-[10px] uppercase font-bold text-slate-400 tracking-wider block">
              Rata-rata Harian
            </span>
            <span className="text-base font-black font-mono text-slate-900 mt-0.5 block">
              {formatRupiah(monthlyOmsetMetrics.currentDailyAverage)}
            </span>
            <span className="text-[9px] text-slate-500 font-medium">
              Berjalan {monthlyOmsetMetrics.currentDay} dari {monthlyOmsetMetrics.totalDaysInMonth} hari
            </span>
          </div>

          <div className="bg-slate-50 p-3 rounded-xl border border-slate-200">
            <span className="text-[10px] uppercase font-bold text-slate-400 tracking-wider block">
              {monthlyOmsetMetrics.daysRemaining > 0 ? 'Target Harian Sisa' : 'Proyeksi Akhir Bulan'}
            </span>
            <span className={`text-base font-black font-mono mt-0.5 block ${
              monthlyOmsetMetrics.isAchieved ? 'text-emerald-700' : 'text-indigo-900'
            }`}>
              {monthlyOmsetMetrics.daysRemaining > 0 
                ? (monthlyOmsetMetrics.dailyTargetNeeded > 0 ? formatRupiah(monthlyOmsetMetrics.dailyTargetNeeded) : 'Tercapai')
                : formatRupiah(monthlyOmsetMetrics.projectedOmset)}
            </span>
            <span className="text-[9px] text-slate-500 font-medium">
              {monthlyOmsetMetrics.daysRemaining > 0 
                ? `Per hari s/d ${monthlyOmsetMetrics.daysRemaining} hari sisa` 
                : 'Berdasarkan ritme saat ini'}
            </span>
          </div>
        </div>
      </div>

      {/* RINGKASAN HUTANG & EVALUASI KELAYAKAN AI */}
      {debtDashboardSummary && (
        <div className="bg-white rounded-2xl border border-slate-200 p-5 md:p-6 shadow-xs relative overflow-hidden" id="dashboard-debt-overview-card">
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 pb-4 border-b border-slate-200">
            <div className="flex items-center gap-3">
              <div className="p-2.5 rounded-xl bg-amber-50 text-amber-700 border border-amber-200 shrink-0">
                <CreditCard className="h-6 w-6" />
              </div>
              <div>
                <div className="flex items-center gap-2 flex-wrap">
                  <h3 className="text-base font-black text-slate-900 tracking-tight">
                    Liabilitas & Kalkulasi Hutang Cafe
                  </h3>
                  {debtDashboardSummary.urgentAlertsCount > 0 ? (
                    <span className="text-[10px] px-2.5 py-0.5 rounded-full font-black tracking-wider uppercase bg-rose-100 text-rose-800 border border-rose-300 inline-flex items-center gap-1 animate-pulse">
                      <Clock className="h-3 w-3" />
                      {debtDashboardSummary.urgentAlertsCount} Jatuh Tempo
                    </span>
                  ) : (
                    <span className="text-[10px] px-2.5 py-0.5 rounded-full font-black tracking-wider uppercase bg-slate-100 text-slate-700 border border-slate-200">
                      {debtDashboardSummary.activeDebtsCount} Hutang Aktif
                    </span>
                  )}
                </div>
                <p className="text-xs text-slate-500 mt-0.5">
                  Pemantauan kewajiban cicilan bulanan, tanggal pembayaran & analisis kesehatan rasio berhutang
                </p>
              </div>
            </div>

            <div className="flex items-center gap-2">
              {debtDashboardSummary.metrics.safetyStatus === 'safe' ? (
                <div className="px-3 py-1.5 rounded-xl bg-emerald-50 border border-emerald-200 text-emerald-800 text-xs font-bold inline-flex items-center gap-1.5">
                  <ShieldCheck className="h-4 w-4 text-emerald-600" />
                  <span>AI: Aman Berhutang</span>
                </div>
              ) : debtDashboardSummary.metrics.safetyStatus === 'caution' ? (
                <div className="px-3 py-1.5 rounded-xl bg-amber-50 border border-amber-200 text-amber-800 text-xs font-bold inline-flex items-center gap-1.5">
                  <ShieldAlert className="h-4 w-4 text-amber-600" />
                  <span>AI: Waspada Cicilan</span>
                </div>
              ) : (
                <div className="px-3 py-1.5 rounded-xl bg-rose-50 border border-rose-200 text-rose-800 text-xs font-bold inline-flex items-center gap-1.5">
                  <ShieldAlert className="h-4 w-4 text-rose-600" />
                  <span>AI: Bahaya / Beban Berat</span>
                </div>
              )}

              {onNavigateToDebt && (
                <button
                  onClick={onNavigateToDebt}
                  className="px-3 py-1.5 bg-slate-900 hover:bg-slate-800 text-white rounded-xl text-xs font-bold tracking-tight transition-colors shadow-xs inline-flex items-center gap-1 cursor-pointer"
                  id="btn-goto-debt-tracker"
                >
                  <span>Kelola Hutang</span>
                  <ChevronRight className="h-3.5 w-3.5" />
                </button>
              )}
            </div>
          </div>

          {/* Metrics Grid */}
          <div className="grid grid-cols-2 md:grid-cols-4 gap-3 mt-4">
            <div className="bg-slate-50 p-3.5 rounded-xl border border-slate-200">
              <span className="text-[10px] uppercase font-bold text-slate-500 tracking-wider block">
                Cicilan Bulanan
              </span>
              <span className="text-base md:text-lg font-black font-mono text-slate-900 mt-1 block">
                {formatRupiah(debtDashboardSummary.metrics.totalMonthlyInstallment)}
              </span>
              <span className="text-[10px] text-slate-500 font-medium">
                {debtDashboardSummary.metrics.debtToRevenueRatio.toFixed(1)}% dari omset bulanan
              </span>
            </div>

            <div className="bg-slate-50 p-3.5 rounded-xl border border-slate-200">
              <span className="text-[10px] uppercase font-bold text-slate-500 tracking-wider block">
                Kewajiban Tahunan
              </span>
              <span className="text-base md:text-lg font-black font-mono text-slate-900 mt-1 block">
                {formatRupiah(debtDashboardSummary.metrics.totalAnnualInstallment)}
              </span>
              <span className="text-[10px] text-slate-500 font-medium">
                Proyeksi 12 bulan ke depan
              </span>
            </div>

            <div className="bg-slate-50 p-3.5 rounded-xl border border-slate-200">
              <span className="text-[10px] uppercase font-bold text-slate-500 tracking-wider block">
                Sisa Pokok Hutang
              </span>
              <span className="text-base md:text-lg font-black font-mono text-rose-600 mt-1 block">
                {formatRupiah(debtDashboardSummary.metrics.totalRemaining)}
              </span>
              <span className="text-[10px] text-slate-500 font-medium">
                Dari {debtDashboardSummary.activeDebtsCount} pos pinjaman aktif
              </span>
            </div>

            <div className="bg-slate-50 p-3.5 rounded-xl border border-slate-200">
              <span className="text-[10px] uppercase font-bold text-slate-500 tracking-wider block">
                Free Cash Flow / Sisa Laba
              </span>
              <span className={`text-base md:text-lg font-black font-mono mt-1 block ${
                debtDashboardSummary.metrics.freeCashFlowAfterDebt >= 0 ? 'text-emerald-600' : 'text-rose-600'
              }`}>
                {formatRupiah(debtDashboardSummary.metrics.freeCashFlowAfterDebt)}
              </span>
              <span className="text-[10px] text-slate-500 font-medium">
                Laba bersih setelah cicilan
              </span>
            </div>
          </div>

          {/* Urgent Payment Notification Banner if any */}
          {debtDashboardSummary.urgentAlerts.length > 0 && (
            <div className="mt-4 p-3 rounded-xl bg-amber-50 border border-amber-200 flex flex-col sm:flex-row items-start sm:items-center justify-between gap-2">
              <div className="flex items-center gap-2.5">
                <Clock className="h-4 w-4 text-amber-600 shrink-0" />
                <span className="text-xs text-amber-950 font-semibold">
                  <strong>Pengingat Tanggal Pembayaran:</strong> {debtDashboardSummary.urgentAlerts[0].debt.title} ({formatRupiah(debtDashboardSummary.urgentAlerts[0].debt.monthlyInstallment)}) – {debtDashboardSummary.urgentAlerts[0].dueStatus.label}
                </span>
              </div>
              {onNavigateToDebt && (
                <button
                  onClick={onNavigateToDebt}
                  className="text-xs font-bold text-amber-800 hover:text-amber-950 underline shrink-0 cursor-pointer"
                >
                  Bayar / Catat ➜
                </button>
              )}
            </div>
          )}
        </div>
      )}

      {/* LAPORAN KEUANGAN MINGGUAN (WEEKLY FINANCIAL SUMMARY & DEBIT VS KREDIT CHART) */}
      <WeeklyFinancialReportCard 
        transactions={transactions} 
        onOpenTransaction={onEditTransaction} 
      />

      {/* CAFE BUSINESS KPI & RATIO PANEL */}
      <div className="bg-amber-50 border border-amber-200 rounded p-6 shadow-sm">
        <div className="flex flex-col sm:flex-row justify-between sm:items-center gap-3 mb-4 border-b border-amber-200 pb-3">
          <div>
            <div className="flex items-center gap-2">
              <h3 className="text-sm font-black uppercase tracking-wider text-amber-900 flex items-center gap-1.5">
                <span>☕</span> Analisis Indikator Kinerja & Rasio Bisnis Cafe
              </h3>
              <span className={`text-[9px] px-2 py-0.5 rounded font-black uppercase tracking-wider border ${
                ratioConfig.mode === 'manual'
                  ? 'bg-amber-200/80 text-amber-900 border-amber-400'
                  : 'bg-white text-slate-600 border-slate-200'
              }`}>
                {ratioConfig.mode === 'manual' ? 'Mode Manual Aktif' : 'Mode Otomatis AI'}
              </span>
            </div>
            <p className="text-[10px] text-amber-800 font-medium mt-0.5">
              Analisis metrik keuangan standar industri F&amp;B berdasarkan kategori <strong>Pengeluaran 1</strong> pada data terfilter (Gaji, HPP, Operasional, Omset)
            </p>
          </div>

          <div className="flex items-center gap-2 flex-wrap self-start sm:self-auto">
            <button
              type="button"
              onClick={() => openRatioModalWithTab('custom_ratios')}
              className="px-3 py-1.5 bg-teal-600 hover:bg-teal-700 active:scale-98 text-white font-black text-xs uppercase tracking-wider rounded shadow-xs transition flex items-center space-x-1.5 cursor-pointer"
              title="Tambah rasio baru dan atur target persentasenya secara manual"
            >
              <Plus className="h-3.5 w-3.5" />
              <span>Edit &amp; Tambah Rasio (%)</span>
            </button>
            <button
              type="button"
              onClick={() => openRatioModalWithTab('all_table')}
              className="px-3 py-1.5 bg-amber-600 hover:bg-amber-700 active:scale-98 text-white font-black text-xs uppercase tracking-wider rounded shadow-xs transition flex items-center space-x-1.5 cursor-pointer"
              title="Atur pemilihan kategori rasio gaji, HPP, operasional, dll. secara manual"
            >
              <SlidersHorizontal className="h-3.5 w-3.5" />
              <span>Atur Kategori Rasio</span>
            </button>
          </div>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-6">
          {/* COGS CARD */}
          {!(ratioConfig.hiddenDefaultRatios || []).includes('cogs') && (
          <div className="bg-white p-4 rounded border border-amber-200 flex flex-col justify-between h-fit lg:col-span-1 md:col-span-2">
            <div>
              <div className="flex justify-between items-center text-[10px] font-black uppercase tracking-wider text-slate-400 mb-1">
                <div className="flex items-center gap-1.5">
                  <span>{ratioConfig.labelCogs || 'Rasio HPP (COGS)'}</span>
                  <button
                    type="button"
                    onClick={() => openRatioModalWithTab('cogs')}
                    className="text-amber-700 hover:text-amber-900 font-bold lowercase text-[10px] flex items-center gap-0.5 hover:underline cursor-pointer"
                    title="Atur pemilihan kategori HPP & target %"
                  >
                    <SlidersHorizontal className="h-2.5 w-2.5" />
                    <span>atur</span>
                  </button>
                </div>
                {editingTargetKey === 'cogs' ? (
                  <form onSubmit={(e) => { e.preventDefault(); handleQuickSaveTargetPct('cogs'); }} className="flex items-center gap-1">
                    <span className="font-mono text-slate-600">&lt;</span>
                    <input
                      type="number"
                      step="0.5"
                      min="1"
                      max="100"
                      autoFocus
                      value={tempTargetValue}
                      onChange={e => setTempTargetValue(e.target.value)}
                      onBlur={() => handleQuickSaveTargetPct('cogs')}
                      className="w-12 px-1 py-0.5 border border-amber-400 rounded text-[10px] font-mono text-slate-900 bg-white focus:outline-none"
                    />
                    <span className="font-mono text-slate-600">%</span>
                  </form>
                ) : (
                  <button
                    type="button"
                    onClick={() => { setEditingTargetKey('cogs'); setTempTargetValue(String(targetCogsPct)); }}
                    className="text-slate-500 hover:text-amber-700 font-mono hover:underline cursor-pointer"
                    title="Klik untuk ubah cepat Target HPP (%)"
                  >
                    Target: &lt;{targetCogsPct}% ✎
                  </button>
                )}
              </div>
              <div className="flex items-baseline space-x-2">
                <span className="text-2xl font-black text-slate-800">{cafeMetrics.cogsRatio}%</span>
                <span className={`text-[9px] px-1.5 py-0.5 rounded font-black uppercase tracking-wide ${
                  cafeMetrics.cogsRatio <= targetCogsPct ? 'bg-emerald-100 text-emerald-800' :
                  cafeMetrics.cogsRatio <= targetCogsPct + 10 ? 'bg-amber-100 text-amber-800' : 'bg-red-100 text-red-800'
                }`}>
                  {cafeMetrics.cogsRatio <= targetCogsPct ? 'Efisien' :
                   cafeMetrics.cogsRatio <= targetCogsPct + 10 ? 'Waspada' : 'Tinggi'}
                </span>
              </div>
              <div className="w-full bg-slate-100 h-2 rounded-full overflow-hidden mt-2">
                <div 
                  className={`h-full rounded-full transition-all duration-500 ${
                    cafeMetrics.cogsRatio <= targetCogsPct ? 'bg-emerald-500' :
                    cafeMetrics.cogsRatio <= targetCogsPct + 10 ? 'bg-amber-500' : 'bg-red-500'
                  }`}
                  style={{ width: `${Math.min(cafeMetrics.cogsRatio, 100)}%` }}
                ></div>
              </div>

              {/* Sub-categories breakdown */}
              <div className="mt-4 space-y-2 border-t border-slate-100 pt-3">
                <div>
                  <div className="flex justify-between text-[9px] text-slate-500 font-bold uppercase tracking-wider">
                    <span>🥤 HPP Minuman</span>
                    <div className="flex space-x-2 font-mono">
                      <span className="text-slate-400">{formatRupiah(cafeMetrics.totalCOGSDrink)}</span>
                      <span className="text-sky-700 font-black">{cafeMetrics.cogsDrinkRatio}%</span>
                    </div>
                  </div>
                  <div className="w-full bg-slate-100 h-1.5 rounded-full overflow-hidden mt-1">
                    <div className="bg-sky-500 h-full transition-all duration-500" style={{ width: `${Math.min(cafeMetrics.cogsDrinkRatio, 100)}%` }}></div>
                  </div>
                </div>
                <div>
                  <div className="flex justify-between text-[9px] text-slate-500 font-bold uppercase tracking-wider">
                    <span>🍔 HPP Food (Makanan)</span>
                    <div className="flex space-x-2 font-mono">
                      <span className="text-slate-400">{formatRupiah(cafeMetrics.totalCOGSFood)}</span>
                      <span className="text-amber-655 font-black">{cafeMetrics.cogsFoodRatio}%</span>
                    </div>
                  </div>
                  <div className="w-full bg-slate-100 h-1.5 rounded-full overflow-hidden mt-1">
                    <div className="bg-amber-500 h-full transition-all duration-500" style={{ width: `${Math.min(cafeMetrics.cogsFoodRatio, 100)}%` }}></div>
                  </div>
                </div>
                <div>
                  <div className="flex justify-between text-[9px] text-slate-500 font-bold uppercase tracking-wider">
                    <span>🍟 HPP Snack (Cemilan)</span>
                    <div className="flex space-x-2 font-mono">
                      <span className="text-slate-400">{formatRupiah(cafeMetrics.totalCOGSSnack)}</span>
                      <span className="text-orange-700 font-black">{cafeMetrics.cogsSnackRatio}%</span>
                    </div>
                  </div>
                  <div className="w-full bg-slate-100 h-1.5 rounded-full overflow-hidden mt-1">
                    <div className="bg-orange-500 h-full transition-all duration-500" style={{ width: `${Math.min(cafeMetrics.cogsSnackRatio, 100)}%` }}></div>
                  </div>
                </div>
              </div>
            </div>
            
            <div className="text-[10px] text-slate-500 font-bold mt-3 border-t border-slate-100 pt-2 flex justify-between items-center">
              <span>Total Bahan Baku:</span>
              <span className="font-mono text-slate-700">{formatRupiah(cafeMetrics.totalCOGS)}</span>
            </div>
            
            <button
              onClick={() => setShowCogsDetail(!showCogsDetail)}
              className="mt-2.5 text-[9px] text-amber-700 hover:text-amber-900 font-bold uppercase tracking-wider flex items-center gap-1 justify-center border border-amber-200/50 hover:border-amber-300 bg-amber-50/30 hover:bg-amber-50/80 py-1.5 px-2 rounded transition duration-200 w-full"
            >
              {showCogsDetail ? '▲ Sembunyikan Rincian' : '▼ Tampilkan Rincian'} ({cafeMetrics.cogsDetails.length})
            </button>

            {showCogsDetail && (
              <div className="mt-3 border-t border-slate-200 pt-2.5">
                <div className="text-[9px] font-black uppercase tracking-wider text-slate-400 mb-2.5 flex justify-between">
                  <span>Rincian HPP per Jenis</span>
                  <span className="text-slate-600 font-bold">Total: {formatRupiah(cafeMetrics.totalCOGS)}</span>
                </div>
                {cafeMetrics.cogsDetails.length === 0 ? (
                  <p className="text-[10px] text-slate-400 italic py-2 text-center">Tidak ada transaksi</p>
                ) : (
                  <div className="max-h-60 overflow-y-auto space-y-3.5 pr-1 font-sans">
                    {(['Minuman', 'Food', 'Snack'] as const).map((type) => {
                      const items = cafeMetrics.cogsDetails.filter(item => (item.subCategory || 'Minuman') === type);
                      const totalType = type === 'Minuman' ? cafeMetrics.totalCOGSDrink :
                                        type === 'Food' ? cafeMetrics.totalCOGSFood : cafeMetrics.totalCOGSSnack;
                      if (items.length === 0) return null;
                      
                      const icon = type === 'Minuman' ? '🥤' : type === 'Food' ? '🍔' : '🍟';
                      const badgeColor = type === 'Food' ? 'bg-amber-100 text-amber-800 border border-amber-200/50' :
                                         type === 'Snack' ? 'bg-orange-100 text-orange-800 border border-orange-200/50' :
                                         'bg-sky-100 text-sky-800 border border-sky-200/50';
                      return (
                        <div key={type} className="bg-slate-50/70 p-2 rounded border border-slate-200">
                          <div className="flex justify-between items-center border-b border-slate-200/60 pb-1 mb-2">
                            <span className={`text-[8.5px] px-1.5 py-0.5 rounded font-black uppercase ${badgeColor}`}>
                              {icon} {type} ({items.length})
                            </span>
                            <span className="font-mono font-extrabold text-slate-800 text-[9.5px] bg-white px-1.5 py-0.5 rounded border border-slate-200">
                              {formatRupiah(totalType)}
                            </span>
                          </div>
                          <div className="space-y-2">
                            {items.map((item, idx) => (
                              <div key={idx} className="text-[10px] flex justify-between items-start gap-1.5 pb-1.5 last:pb-0 border-b border-dashed border-slate-200/60 last:border-0">
                                <div className="min-w-0 flex-1">
                                  <div className="flex items-center gap-1.5 mb-0.5">
                                    <span className="text-[8px] font-semibold text-slate-400 font-mono">{formatLocalDate(item.tanggal)}</span>
                                    <span className="text-[8px] bg-white text-slate-500 border border-slate-200 px-1 rounded truncate max-w-[85px]" title={item.category}>
                                      {item.category}
                                    </span>
                                  </div>
                                  <p className="text-slate-500 font-medium truncate" title={item.keterangan}>
                                    {item.keterangan}
                                  </p>
                                </div>
                                <span className="font-mono font-bold text-slate-700 whitespace-nowrap text-[9px] mt-0.5">
                                  {formatRupiah(item.amount)}
                                </span>
                              </div>
                            ))}
                          </div>
                        </div>
                      );
                    })}
                  </div>
                )}
              </div>
            )}
          </div>
          )}

          {/* STAFF CARD */}
          {!(ratioConfig.hiddenDefaultRatios || []).includes('wages') && (
          <div className="bg-white p-4 rounded border border-amber-200 flex flex-col justify-between h-fit">
            <div>
              <div className="flex justify-between items-center text-[10px] font-black uppercase tracking-wider text-slate-400 mb-1">
                <div className="flex items-center gap-1.5">
                  <span>{ratioConfig.labelWages || 'Rasio Gaji & Staff'}</span>
                  <button
                    type="button"
                    onClick={() => openRatioModalWithTab('wages')}
                    className="text-indigo-700 hover:text-indigo-900 font-bold lowercase text-[10px] flex items-center gap-0.5 hover:underline cursor-pointer"
                    title="Atur pemilihan kategori Gaji & target %"
                  >
                    <SlidersHorizontal className="h-2.5 w-2.5" />
                    <span>atur</span>
                  </button>
                </div>
                {editingTargetKey === 'wages' ? (
                  <form onSubmit={(e) => { e.preventDefault(); handleQuickSaveTargetPct('wages'); }} className="flex items-center gap-1">
                    <span className="font-mono text-slate-600">&le;</span>
                    <input
                      type="number"
                      step="0.5"
                      min="1"
                      max="100"
                      autoFocus
                      value={tempTargetValue}
                      onChange={e => setTempTargetValue(e.target.value)}
                      onBlur={() => handleQuickSaveTargetPct('wages')}
                      className="w-12 px-1 py-0.5 border border-indigo-400 rounded text-[10px] font-mono text-slate-900 bg-white focus:outline-none"
                    />
                    <span className="font-mono text-slate-600">%</span>
                  </form>
                ) : (
                  <button
                    type="button"
                    onClick={() => { setEditingTargetKey('wages'); setTempTargetValue(String(targetWagesPct)); }}
                    className="text-slate-500 hover:text-indigo-700 font-mono hover:underline cursor-pointer"
                    title="Klik untuk ubah cepat Target (%)"
                  >
                    Target: &le;{targetWagesPct}% ✎
                  </button>
                )}
              </div>
              <div className="flex items-baseline space-x-2">
                <span className="text-2xl font-black text-slate-800">{cafeMetrics.wagesRatio}%</span>
                <span className={`text-[9px] px-1.5 py-0.5 rounded font-black uppercase tracking-wide ${
                  cafeMetrics.wagesRatio <= targetWagesPct ? 'bg-emerald-100 text-emerald-800' :
                  cafeMetrics.wagesRatio <= targetWagesPct + 10 ? 'bg-amber-100 text-amber-800' : 'bg-red-100 text-red-800'
                }`}>
                  {cafeMetrics.wagesRatio <= targetWagesPct ? 'Sehat' :
                   cafeMetrics.wagesRatio <= targetWagesPct + 10 ? 'Waspada' : 'Tinggi'}
                </span>
              </div>
              <div className="w-full bg-slate-100 h-2 rounded-full overflow-hidden mt-3">
                <div 
                  className={`h-full rounded-full transition-all duration-500 ${
                    cafeMetrics.wagesRatio <= targetWagesPct ? 'bg-emerald-500' :
                    cafeMetrics.wagesRatio <= targetWagesPct + 10 ? 'bg-amber-500' : 'bg-red-500'
                  }`}
                  style={{ width: `${Math.min(cafeMetrics.wagesRatio, 100)}%` }}
                ></div>
              </div>
            </div>
            <div className="text-[10px] text-slate-500 font-bold mt-3 border-t border-slate-100 pt-2 flex justify-between items-center">
              <span>Total {ratioConfig.labelWages || 'Gaji & Staff'}:</span>
              <span className="font-mono text-slate-700">{formatRupiah(cafeMetrics.totalWages)}</span>
            </div>

            <button
              onClick={() => setShowWagesDetail(!showWagesDetail)}
              className="mt-2.5 text-[9px] text-amber-700 hover:text-amber-900 font-bold uppercase tracking-wider flex items-center gap-1 justify-center border border-amber-200/50 hover:border-amber-300 bg-amber-50/30 hover:bg-amber-50/80 py-1.5 px-2 rounded transition duration-200 w-full"
            >
              {showWagesDetail ? '▲ Sembunyikan Rincian' : '▼ Tampilkan Rincian'} ({cafeMetrics.wagesDetails.length})
            </button>

            {showWagesDetail && (
              <div className="mt-3 border-t border-slate-200 pt-2.5">
                <div className="text-[9px] font-black uppercase tracking-wider text-slate-400 mb-2.5 flex justify-between">
                  <span>Rincian Gaji per Jenis</span>
                  <span className="text-slate-600 font-bold">Total: {formatRupiah(cafeMetrics.totalWages)}</span>
                </div>
                {cafeMetrics.wagesDetails.length === 0 ? (
                  <p className="text-[10px] text-slate-400 italic py-2 text-center">Tidak ada transaksi</p>
                ) : (
                  <div className="max-h-60 overflow-y-auto space-y-3.5 pr-1 font-sans">
                    {(() => {
                      const groups: Record<string, { total: number; items: typeof cafeMetrics.wagesDetails }> = {};
                      cafeMetrics.wagesDetails.forEach(item => {
                        const key = item.category || 'Gaji Karyawan';
                        if (!groups[key]) groups[key] = { total: 0, items: [] };
                        groups[key].items.push(item);
                        groups[key].total += item.amount;
                      });
                      
                      return Object.entries(groups).map(([cat, group]) => (
                        <div key={cat} className="bg-slate-50/70 p-2 rounded border border-slate-200">
                          <div className="flex justify-between items-center border-b border-slate-200/60 pb-1 mb-2">
                            <span className="text-[8.5px] px-1.5 py-0.5 rounded font-black uppercase bg-emerald-100 text-emerald-800 border border-emerald-200/50">
                              💼 {cat} ({group.items.length})
                            </span>
                            <span className="font-mono font-extrabold text-slate-800 text-[9.5px] bg-white px-1.5 py-0.5 rounded border border-slate-200">
                              {formatRupiah(group.total)}
                            </span>
                          </div>
                          <div className="space-y-2">
                            {group.items.map((item, idx) => (
                              <div key={idx} className="text-[10px] flex justify-between items-start gap-1.5 pb-1.5 last:pb-0 border-b border-dashed border-slate-200/60 last:border-0">
                                <div className="min-w-0 flex-1">
                                  <span className="text-[8px] font-semibold text-slate-400 font-mono mb-0.5 block">{formatLocalDate(item.tanggal)}</span>
                                  <p className="text-slate-500 font-medium truncate" title={item.keterangan}>
                                    {item.keterangan}
                                  </p>
                                </div>
                                <span className="font-mono font-bold text-slate-700 whitespace-nowrap text-[9px] mt-0.5">
                                  {formatRupiah(item.amount)}
                                </span>
                              </div>
                            ))}
                          </div>
                        </div>
                      ));
                    })()}
                  </div>
                )}
              </div>
            )}
          </div>
          )}

          {/* OPERATIONAL CARD */}
          {!(ratioConfig.hiddenDefaultRatios || []).includes('operasional') && (
          <div className="bg-white p-4 rounded border border-amber-200 flex flex-col justify-between h-fit">
            <div>
              <div className="flex justify-between items-center text-[10px] font-black uppercase tracking-wider text-slate-400 mb-1">
                <div className="flex items-center gap-1.5">
                  <span>{ratioConfig.labelOperasional || 'Operasional & Sewa'}</span>
                  <button
                    type="button"
                    onClick={() => openRatioModalWithTab('operasional')}
                    className="text-rose-700 hover:text-rose-900 font-bold lowercase text-[10px] flex items-center gap-0.5 hover:underline cursor-pointer"
                    title="Atur pemilihan kategori Operasional & target %"
                  >
                    <SlidersHorizontal className="h-2.5 w-2.5" />
                    <span>atur</span>
                  </button>
                </div>
                {editingTargetKey === 'operasional' ? (
                  <form onSubmit={(e) => { e.preventDefault(); handleQuickSaveTargetPct('operasional'); }} className="flex items-center gap-1">
                    <span className="font-mono text-slate-600">&lt;</span>
                    <input
                      type="number"
                      step="0.5"
                      min="1"
                      max="100"
                      autoFocus
                      value={tempTargetValue}
                      onChange={e => setTempTargetValue(e.target.value)}
                      onBlur={() => handleQuickSaveTargetPct('operasional')}
                      className="w-12 px-1 py-0.5 border border-rose-400 rounded text-[10px] font-mono text-slate-900 bg-white focus:outline-none"
                    />
                    <span className="font-mono text-slate-600">%</span>
                  </form>
                ) : (
                  <button
                    type="button"
                    onClick={() => { setEditingTargetKey('operasional'); setTempTargetValue(String(targetOperasionalPct)); }}
                    className="text-slate-500 hover:text-rose-700 font-mono hover:underline cursor-pointer"
                    title="Klik untuk ubah cepat Target (%)"
                  >
                    Target: &lt;{targetOperasionalPct}% ✎
                  </button>
                )}
              </div>
              <div className="flex items-baseline space-x-2">
                <span className="text-2xl font-black text-slate-800">{cafeMetrics.operasionalRatio}%</span>
                <span className={`text-[9px] px-1.5 py-0.5 rounded font-black uppercase tracking-wide ${
                  cafeMetrics.operasionalRatio <= targetOperasionalPct ? 'bg-emerald-100 text-emerald-800' :
                  cafeMetrics.operasionalRatio <= targetOperasionalPct + 10 ? 'bg-amber-100 text-amber-800' : 'bg-red-100 text-red-800'
                }`}>
                  {cafeMetrics.operasionalRatio <= targetOperasionalPct ? 'Sehat' :
                   cafeMetrics.operasionalRatio <= targetOperasionalPct + 10 ? 'Sedang' : 'Tinggi'}
                </span>
              </div>
              <div className="w-full bg-slate-100 h-2 rounded-full overflow-hidden mt-3">
                <div 
                  className={`h-full rounded-full transition-all duration-500 ${
                    cafeMetrics.operasionalRatio <= targetOperasionalPct ? 'bg-emerald-500' :
                    cafeMetrics.operasionalRatio <= targetOperasionalPct + 10 ? 'bg-amber-500' : 'bg-red-500'
                  }`}
                  style={{ width: `${Math.min(cafeMetrics.operasionalRatio, 100)}%` }}
                ></div>
              </div>
            </div>
            <div className="text-[10px] text-slate-500 font-bold mt-3 border-t border-slate-100 pt-2 flex justify-between items-center">
              <span>Total {ratioConfig.labelOperasional || 'Operasional & Sewa'}:</span>
              <span className="font-mono text-slate-700">{formatRupiah(cafeMetrics.totalOperasional)}</span>
            </div>

            <button
              onClick={() => setShowOperasionalDetail(!showOperasionalDetail)}
              className="mt-2.5 text-[9px] text-amber-700 hover:text-amber-900 font-bold uppercase tracking-wider flex items-center gap-1 justify-center border border-amber-200/50 hover:border-amber-300 bg-amber-50/30 hover:bg-amber-50/80 py-1.5 px-2 rounded transition duration-200 w-full"
            >
              {showOperasionalDetail ? '▲ Sembunyikan Rincian' : '▼ Tampilkan Rincian'} ({cafeMetrics.operasionalDetails.length})
            </button>

            {showOperasionalDetail && (
              <div className="mt-3 border-t border-slate-200 pt-2.5">
                <div className="text-[9px] font-black uppercase tracking-wider text-slate-400 mb-2.5 flex justify-between">
                  <span>Rincian Operasional per Jenis</span>
                  <span className="text-slate-600 font-bold">Total: {formatRupiah(cafeMetrics.totalOperasional)}</span>
                </div>
                {cafeMetrics.operasionalDetails.length === 0 ? (
                  <p className="text-[10px] text-slate-400 italic py-2 text-center">Tidak ada transaksi</p>
                ) : (
                  <div className="max-h-60 overflow-y-auto space-y-3.5 pr-1 font-sans">
                    {(() => {
                      const groups: Record<string, { total: number; items: typeof cafeMetrics.operasionalDetails }> = {};
                      cafeMetrics.operasionalDetails.forEach(item => {
                        const key = item.category || 'Operasional';
                        if (!groups[key]) groups[key] = { total: 0, items: [] };
                        groups[key].items.push(item);
                        groups[key].total += item.amount;
                      });
                      
                      return Object.entries(groups).map(([cat, group]) => (
                        <div key={cat} className="bg-slate-50/70 p-2 rounded border border-slate-200">
                          <div className="flex justify-between items-center border-b border-slate-200/60 pb-1 mb-2">
                            <span className="text-[8.5px] px-1.5 py-0.5 rounded font-black uppercase bg-emerald-100 text-emerald-800 border border-emerald-200/50">
                              🛠️ {cat} ({group.items.length})
                            </span>
                            <span className="font-mono font-extrabold text-slate-800 text-[9.5px] bg-white px-1.5 py-0.5 rounded border border-slate-200">
                              {formatRupiah(group.total)}
                            </span>
                          </div>
                          <div className="space-y-2">
                            {group.items.map((item, idx) => (
                              <div key={idx} className="text-[10px] flex justify-between items-start gap-1.5 pb-1.5 last:pb-0 border-b border-dashed border-slate-200/60 last:border-0">
                                <div className="min-w-0 flex-1">
                                  <span className="text-[8px] font-semibold text-slate-400 font-mono mb-0.5 block">{formatLocalDate(item.tanggal)}</span>
                                  <p className="text-slate-500 font-medium truncate" title={item.keterangan}>
                                    {item.keterangan}
                                  </p>
                                </div>
                                <span className="font-mono font-bold text-slate-700 whitespace-nowrap text-[9px] mt-0.5">
                                  {formatRupiah(item.amount)}
                                </span>
                              </div>
                            ))}
                          </div>
                        </div>
                      ));
                    })()}
                  </div>
                )}
              </div>
            )}
          </div>
          )}

          {/* NET PROFIT CARD */}
          {!(ratioConfig.hiddenDefaultRatios || []).includes('net_profit') && (
          <div className="bg-white p-4 rounded border border-amber-200 flex flex-col justify-between">
            <div>
              <div className="flex justify-between items-center text-[10px] font-black uppercase tracking-wider text-slate-400 mb-1">
                <div className="flex items-center gap-1.5">
                  <span>{ratioConfig.labelNetProfit || 'Nett Profit Margin'}</span>
                  <button
                    type="button"
                    onClick={() => openRatioModalWithTab('sales')}
                    className="text-emerald-700 hover:text-emerald-900 font-bold lowercase text-[10px] flex items-center gap-0.5 hover:underline cursor-pointer"
                    title="Atur pemilihan kategori Omset & target Nett Profit %"
                  >
                    <SlidersHorizontal className="h-2.5 w-2.5" />
                    <span>atur</span>
                  </button>
                </div>
                {editingTargetKey === 'net_profit' ? (
                  <form onSubmit={(e) => { e.preventDefault(); handleQuickSaveTargetPct('net_profit'); }} className="flex items-center gap-1">
                    <span className="font-mono text-slate-600">&gt;</span>
                    <input
                      type="number"
                      step="0.5"
                      min="1"
                      max="100"
                      autoFocus
                      value={tempTargetValue}
                      onChange={e => setTempTargetValue(e.target.value)}
                      onBlur={() => handleQuickSaveTargetPct('net_profit')}
                      className="w-12 px-1 py-0.5 border border-emerald-400 rounded text-[10px] font-mono text-slate-900 bg-white focus:outline-none"
                    />
                    <span className="font-mono text-slate-600">%</span>
                  </form>
                ) : (
                  <button
                    type="button"
                    onClick={() => { setEditingTargetKey('net_profit'); setTempTargetValue(String(targetNetProfitPct)); }}
                    className="text-slate-500 hover:text-emerald-700 font-mono hover:underline cursor-pointer"
                    title="Klik untuk ubah cepat Target (%)"
                  >
                    Target: &gt;{targetNetProfitPct}% ✎
                  </button>
                )}
              </div>
              <div className="flex items-baseline space-x-2">
                <span className={`text-2xl font-black ${cafeMetrics.netProfitMargin >= 0 ? 'text-slate-800' : 'text-red-600'}`}>
                  {cafeMetrics.netProfitMargin}%
                </span>
                <span className={`text-[9px] px-1.5 py-0.5 rounded font-black uppercase tracking-wide ${
                  cafeMetrics.netProfitMargin >= targetNetProfitPct ? 'bg-emerald-100 text-emerald-800' :
                  cafeMetrics.netProfitMargin >= 0 ? 'bg-amber-100 text-amber-800' : 'bg-red-100 text-red-800'
                }`}>
                  {cafeMetrics.netProfitMargin >= targetNetProfitPct ? 'Sangat Baik' :
                   cafeMetrics.netProfitMargin >= 0 ? 'Moderat' : 'Rugi'}
                </span>
              </div>
              <div className="w-full bg-slate-100 h-2 rounded-full overflow-hidden mt-3">
                <div 
                  className={`h-full rounded-full transition-all duration-500 ${
                    cafeMetrics.netProfitMargin >= targetNetProfitPct ? 'bg-emerald-500' :
                    cafeMetrics.netProfitMargin >= 0 ? 'bg-amber-500' : 'bg-red-500'
                  }`}
                  style={{ width: `${Math.max(0, Math.min(cafeMetrics.netProfitMargin, 100))}%` }}
                ></div>
              </div>
            </div>
            <div className="text-[10px] text-slate-500 font-bold mt-3 border-t border-slate-100 pt-2 flex justify-between items-center">
              <span>Total Omset (Sales):</span>
              <span className="font-mono text-slate-700">{formatRupiah(cafeMetrics.totalSales)}</span>
            </div>

            <button
              onClick={() => setShowProfitabilityDetail(!showProfitabilityDetail)}
              className="mt-2.5 text-[9px] text-amber-700 hover:text-amber-900 font-bold uppercase tracking-wider flex items-center gap-1 justify-center border border-amber-200/50 hover:border-amber-300 bg-amber-50/30 hover:bg-amber-50/80 py-1.5 px-2 rounded transition duration-200 w-full cursor-pointer"
            >
              {showProfitabilityDetail ? '▲ Sembunyikan Analisis' : '▼ Analisis Profitabilitas'}
            </button>

            {showProfitabilityDetail && (
              <div className="mt-3 border-t border-slate-200 pt-2.5 text-left space-y-3 font-sans">
                <div className="text-[9px] font-black uppercase tracking-wider text-slate-400 flex justify-between">
                  <span>Metrik Profitabilitas Detail</span>
                  <span className="text-slate-600 font-bold">Hasil Filter</span>
                </div>

                {/* 1. Gross Profit */}
                <div className="bg-slate-50/70 p-2 rounded border border-slate-200 space-y-1">
                  <div className="flex justify-between items-center">
                    <span className="text-[10px] font-extrabold text-slate-600 uppercase tracking-wide">Laba Kotor (GP)</span>
                    <span className={`text-[8px] font-bold px-1.5 py-0.2 rounded uppercase ${
                      cafeMetrics.grossProfitMargin >= 65 ? 'bg-emerald-100 text-emerald-800' :
                      cafeMetrics.grossProfitMargin >= 50 ? 'bg-amber-100 text-amber-800' : 'bg-red-100 text-red-800'
                    }`}>
                      {cafeMetrics.grossProfitMargin >= 65 ? 'Sangat Sehat' : 'Cukup' }
                    </span>
                  </div>
                  <div className="flex justify-between items-baseline">
                    <span className="font-mono text-[11px] font-bold text-slate-800">{formatRupiah(cafeMetrics.grossProfit)}</span>
                    <span className="text-[10.5px] font-black text-indigo-700">{cafeMetrics.grossProfitMargin}%</span>
                  </div>
                  <div className="text-[8px] text-slate-400 font-medium">Standar F&B: 60% - 70% dari Omset</div>
                </div>

                {/* 2. Operating Profit */}
                <div className="bg-slate-50/70 p-2 rounded border border-slate-200 space-y-1">
                  <div className="flex justify-between items-center">
                    <span className="text-[10px] font-extrabold text-slate-600 uppercase tracking-wide">Laba Operasional</span>
                    <span className={`text-[8px] font-bold px-1.5 py-0.2 rounded uppercase ${
                      cafeMetrics.operatingProfitMargin >= 20 ? 'bg-emerald-100 text-emerald-800' :
                      cafeMetrics.operatingProfitMargin >= 10 ? 'bg-amber-100 text-amber-800' : 'bg-red-100 text-red-800'
                    }`}>
                      {cafeMetrics.operatingProfitMargin >= 20 ? 'Efisien' : 'Waspada'}
                    </span>
                  </div>
                  <div className="flex justify-between items-baseline">
                    <span className="font-mono text-[11px] font-bold text-slate-800">{formatRupiah(cafeMetrics.operatingProfit)}</span>
                    <span className="text-[10.5px] font-black text-indigo-700">{cafeMetrics.operatingProfitMargin}%</span>
                  </div>
                  <div className="text-[8px] text-slate-400 font-medium">EBITDA (Sebelum Promosi & Pajak)</div>
                </div>

                {/* 3. Break-Even Point (BEP) Analysis */}
                {(() => {
                  const fixedCost = cafeMetrics.totalWages + (cafeMetrics.totalOperasional * 0.6); // Gaji + 60% operasional dianggap fixed cost
                  const gpRatio = cafeMetrics.grossProfitMargin / 100;
                  const bepSales = gpRatio > 0 ? fixedCost / gpRatio : 0;
                  
                  return (
                    <div className="bg-indigo-50/60 p-2.5 rounded border border-indigo-100 space-y-1.5">
                      <div className="text-[9.5px] font-black text-indigo-900 uppercase tracking-wider flex items-center gap-1">
                        <span>📊</span> Analisis Titik Impas (BEP)
                      </div>
                      <div className="space-y-1 text-[10px] text-slate-600 font-medium">
                        <div className="flex justify-between">
                          <span>Biaya Tetap Estimasi:</span>
                          <span className="font-mono font-bold text-slate-700">{formatRupiah(fixedCost)}</span>
                        </div>
                        <div className="flex justify-between border-t border-indigo-100/50 pt-1 mt-1">
                          <span className="font-semibold text-indigo-900">Target Omset BEP:</span>
                          <span className="font-mono font-extrabold text-indigo-900">{formatRupiah(bepSales)}</span>
                        </div>
                      </div>
                      <p className="text-[8px] text-indigo-700 font-medium leading-relaxed">
                        {cafeMetrics.totalSales >= bepSales ? (
                          <span className="text-emerald-700 font-bold">✓ Selamat! Omset Anda saat ini telah melampaui Titik Impas (BEP).</span>
                        ) : (
                          <span className="text-red-700 font-bold">✗ Omset saat ini masih berada di bawah target BEP untuk menutup biaya tetap.</span>
                        )}
                      </p>
                    </div>
                  );
                })()}

                {/* 4. Rekomendasi Taktis */}
                <div className="bg-amber-50/60 p-2.5 rounded border border-amber-200 space-y-1">
                  <span className="text-[9px] font-black text-amber-900 uppercase tracking-wider block">⚡ Rekomendasi Profitabilitas</span>
                  <p className="text-[9px] text-slate-600 font-medium leading-relaxed">
                    {cafeMetrics.cogsRatio > targetCogsPct ? (
                      `Rasio HPP Anda tinggi (>${targetCogsPct}%). Direkomendasikan melakukan standardisasi resep minuman (recipe costing), negosiasi ke agen supplier besar, atau meluncurkan menu bundling combo hemat.`
                    ) : cafeMetrics.wagesRatio > targetWagesPct ? (
                      `Biaya karyawan di atas target ${targetWagesPct}%. Pertimbangkan penjadwalan shift barista secara dinamis berdasarkan jam ramai (peak hours) atau skema part-time di akhir pekan.`
                    ) : cafeMetrics.netProfitMargin < targetNetProfitPct ? (
                      "Margin laba tipis. Coba naikkan volume penjualan lewat program loyalitas pelanggan atau optimalkan promo agar tidak terlalu mendepresiasi margin dasar."
                    ) : (
                      "Kinerja luar biasa! Pertahankan rasio pengeluaran saat ini dan pertimbangkan untuk mereinvestasikan laba guna ekspansi menu atau pemasaran digital."
                    )}
                  </p>
                </div>
              </div>
            )}
          </div>
          )}

          {/* CUSTOM USER-DEFINED RATIO CARDS */}
          {(cafeMetrics.customRatios || []).map((cr) => {
            const isHealthy = cr.comparison === 'min'
              ? cr.ratio >= cr.targetPct
              : cr.ratio <= cr.targetPct;
            const isWarning = cr.comparison === 'min'
              ? cr.ratio >= cr.targetPct - 5
              : cr.ratio <= cr.targetPct + 5;
            const isExpanded = !!expandedCustomRatios[cr.id];

            return (
              <div key={cr.id} className="bg-white p-4 rounded border border-teal-200 flex flex-col justify-between h-fit">
                <div>
                  <div className="flex justify-between items-center text-[10px] font-black uppercase tracking-wider text-slate-400 mb-1 gap-1">
                    <div className="flex items-center gap-1.5 min-w-0">
                      <span className="truncate text-teal-900">{cr.name}</span>
                      <button
                        type="button"
                        onClick={() => openRatioModalWithTab('custom_ratios')}
                        className="text-teal-700 hover:text-teal-900 font-bold lowercase text-[10px] flex items-center gap-0.5 hover:underline cursor-pointer shrink-0"
                        title="Ubah nama, kategori, atau target %"
                      >
                        <SlidersHorizontal className="h-2.5 w-2.5" />
                        <span>atur</span>
                      </button>
                    </div>
                    {editingTargetKey === `custom:${cr.id}` ? (
                      <form onSubmit={(e) => { e.preventDefault(); handleQuickSaveTargetPct(`custom:${cr.id}`); }} className="flex items-center gap-1 shrink-0">
                        <span className="font-mono text-slate-600">{cr.comparison === 'min' ? '>' : '<'}</span>
                        <input
                          type="number"
                          step="0.5"
                          min="0.1"
                          max="100"
                          autoFocus
                          value={tempTargetValue}
                          onChange={e => setTempTargetValue(e.target.value)}
                          onBlur={() => handleQuickSaveTargetPct(`custom:${cr.id}`)}
                          className="w-12 px-1 py-0.5 border border-teal-400 rounded text-[10px] font-mono text-slate-900 bg-white focus:outline-none"
                        />
                        <span className="font-mono text-slate-600">%</span>
                      </form>
                    ) : (
                      <button
                        type="button"
                        onClick={() => { setEditingTargetKey(`custom:${cr.id}`); setTempTargetValue(String(cr.targetPct)); }}
                        className="text-slate-500 hover:text-teal-700 font-mono hover:underline cursor-pointer shrink-0"
                        title="Klik untuk ubah cepat Target (%)"
                      >
                        Target: {cr.comparison === 'min' ? '>' : '<'}{cr.targetPct}% ✎
                      </button>
                    )}
                  </div>

                  <div className="flex items-baseline space-x-2">
                    <span className="text-2xl font-black text-slate-800">{cr.ratio}%</span>
                    <span className={`text-[9px] px-1.5 py-0.5 rounded font-black uppercase tracking-wide ${
                      isHealthy
                        ? 'bg-emerald-100 text-emerald-800'
                        : isWarning
                        ? 'bg-amber-100 text-amber-800'
                        : 'bg-red-100 text-red-800'
                    }`}>
                      {isHealthy ? 'Sehat' : isWarning ? 'Waspada' : 'Tinggi'}
                    </span>
                  </div>

                  <div className="w-full bg-slate-100 h-2 rounded-full overflow-hidden mt-3">
                    <div
                      className={`h-full rounded-full transition-all duration-500 ${
                        isHealthy ? 'bg-emerald-500' : isWarning ? 'bg-amber-500' : 'bg-red-500'
                      }`}
                      style={{ width: `${Math.min(Math.max(cr.ratio, 0), 100)}%` }}
                    />
                  </div>
                </div>

                <div className="text-[10px] text-slate-500 font-bold mt-3 border-t border-slate-100 pt-2 flex justify-between items-center">
                  <span>Total ({cr.categories.length} kategori):</span>
                  <span className="font-mono text-slate-700">{formatRupiah(cr.totalAmount)}</span>
                </div>

                <button
                  type="button"
                  onClick={() => setExpandedCustomRatios(prev => ({ ...prev, [cr.id]: !prev[cr.id] }))}
                  className="mt-2.5 text-[9px] text-teal-700 hover:text-teal-900 font-bold uppercase tracking-wider flex items-center gap-1 justify-center border border-teal-200/70 hover:border-teal-300 bg-teal-50/40 hover:bg-teal-50 py-1.5 px-2 rounded transition duration-200 w-full cursor-pointer"
                >
                  {isExpanded ? '▲ Sembunyikan Rincian' : '▼ Tampilkan Rincian'} ({cr.details.length})
                </button>

                {isExpanded && (
                  <div className="mt-3 pt-3 border-t border-slate-100 space-y-2 max-h-52 overflow-y-auto pr-1">
                    {cr.details.length === 0 ? (
                      <div className="text-[10px] text-slate-400 italic text-center py-2">
                        Belum ada transaksi pada kategori terpilih.
                      </div>
                    ) : (
                      cr.details.map((d, idx) => (
                        <div key={idx} className="bg-slate-50 p-2 rounded border border-slate-100 text-[10px] flex justify-between items-start gap-2">
                          <div className="min-w-0">
                            <div className="font-bold text-slate-700 truncate">{d.category}</div>
                            <div className="text-[9px] text-slate-400">{d.tanggal} • {d.keterangan}</div>
                          </div>
                          <span className="font-mono font-bold text-slate-800 shrink-0">
                            {formatRupiah(d.amount)}
                          </span>
                        </div>
                      ))
                    )}
                  </div>
                )}
              </div>
            );
          })}
        </div>

        {/* RATIO EXCEEDANCE ACTIONABLE ALERTS */}
        {(() => {
          const hiddenSet = new Set(ratioConfig.hiddenDefaultRatios || []);
          const alerts: { id: string; title: string; detail: string; action: string; severity: 'rose' | 'amber' }[] = [];
          if (!hiddenSet.has('cogs') && cafeMetrics.cogsRatio > targetCogsPct) {
            const label = ratioConfig.labelCogs || 'Rasio HPP (COGS)';
            const excessCogs = cafeMetrics.totalSales > 0
              ? Math.max(0, Math.round(cafeMetrics.totalCOGS - (cafeMetrics.totalSales * targetCogsPct) / 100))
              : 0;
            alerts.push({
              id: 'cogs',
              title: `${label} ${cafeMetrics.cogsRatio.toFixed(1)}% — melebihi batas ${targetCogsPct}%`,
              detail: excessCogs > 0 ? `Kelebihan belanja/COGS sekitar ${formatRupiah(excessCogs)} dari target.` : 'Penggunaan/pembelian bahan baku melebihi porsi ideal.',
              action: 'Saran: Kurangi belanja bahan baku minggu ini, habiskan stok gudang terlebih dahulu, dan cek ulang takaran resep.',
              severity: cafeMetrics.cogsRatio > targetCogsPct + 5 ? 'rose' : 'amber',
            });
          }
          if (!hiddenSet.has('wages') && cafeMetrics.wagesRatio > targetWagesPct) {
            const label = ratioConfig.labelWages || 'Rasio Gaji & Staff';
            alerts.push({
              id: 'wages',
              title: `${label} ${cafeMetrics.wagesRatio.toFixed(1)}% — melebihi batas ${targetWagesPct}%`,
              detail: 'Beban terlalu tinggi dibanding omset periode ini.',
              action: 'Saran: Kurangi jam lembur dan rapikan jadwal shift barista di jam sepi.',
              severity: cafeMetrics.wagesRatio > targetWagesPct + 5 ? 'rose' : 'amber',
            });
          }
          if (!hiddenSet.has('operasional') && cafeMetrics.operasionalRatio > targetOperasionalPct) {
            const label = ratioConfig.labelOperasional || 'Rasio Operasional & Sewa';
            alerts.push({
              id: 'opex',
              title: `${label} ${cafeMetrics.operasionalRatio.toFixed(1)}% — melebihi batas ${targetOperasionalPct}%`,
              detail: 'Biaya operasional & utilitas melebihi ambang batas target.',
              action: 'Saran: Tunda pembelian perlengkapan non-mendesak minggu ini dan kontrol biaya listrik/air/maintenance.',
              severity: cafeMetrics.operasionalRatio > targetOperasionalPct + 5 ? 'rose' : 'amber',
            });
          }
          if (!hiddenSet.has('net_profit') && cafeMetrics.totalSales > 0 && cafeMetrics.netProfitMargin < targetNetProfitPct) {
            const label = ratioConfig.labelNetProfit || 'Nett Profit Margin';
            alerts.push({
              id: 'netprofit',
              title: `${label} ${cafeMetrics.netProfitMargin.toFixed(1)}% — di bawah target ${targetNetProfitPct}%`,
              detail: cafeMetrics.netProfitMargin < 0 ? 'Saat ini kondisi rugi bersih.' : 'Laba bersih masih tipis.',
              action: 'Saran: Tahan belanja bahan & biaya tambahan minggu ini, fokuskan promo pada menu margin tinggi.',
              severity: cafeMetrics.netProfitMargin < 0 ? 'rose' : 'amber',
            });
          }
          (cafeMetrics.customRatios || []).forEach(cr => {
            const exceeded = cr.comparison === 'min'
              ? (cafeMetrics.totalSales > 0 && cr.ratio < cr.targetPct)
              : cr.ratio > cr.targetPct;
            if (exceeded) {
              alerts.push({
                id: `custom-${cr.id}`,
                title: `${cr.name} ${cr.ratio.toFixed(1)}% — ${cr.comparison === 'min' ? `di bawah target ${cr.targetPct}%` : `melebihi batas ${cr.targetPct}%`}`,
                detail: `Total pengeluaran kategori ini mencapai ${formatRupiah(cr.totalAmount)}.`,
                action: 'Saran: Tinjau rincian transaksi pada card rasio ini dan kendalikan pengeluaran terkait.',
                severity: Math.abs(cr.ratio - cr.targetPct) > 5 ? 'rose' : 'amber',
              });
            }
          });

          if (alerts.length === 0) return null;
          return (
            <div className="mt-4 bg-rose-50/90 border border-rose-200 rounded-xl p-3.5 space-y-2.5">
              <div className="flex items-center justify-between gap-2">
                <div className="flex items-center gap-2 text-rose-900 text-xs font-black uppercase tracking-wider">
                  <AlertTriangle className="h-4 w-4 text-rose-600 shrink-0" />
                  <span>Notifikasi Peringatan Rasio ({alerts.length} Melebihi Target)</span>
                </div>
              </div>
              <div className="grid grid-cols-1 md:grid-cols-2 gap-2">
                {alerts.map(a => (
                  <div
                    key={a.id}
                    className={`rounded-lg border p-2.5 text-[11px] ${
                      a.severity === 'rose'
                        ? 'bg-white/90 border-rose-200 text-rose-950'
                        : 'bg-amber-50/90 border-amber-200 text-amber-950'
                    }`}
                  >
                    <p className="font-bold">{a.title}</p>
                    <p className="text-slate-600 mt-0.5">{a.detail}</p>
                    <p className="font-semibold text-amber-800 mt-1">{a.action}</p>
                  </div>
                ))}
              </div>
            </div>
          );
        })()}

        {/* FINANCIAL HEALTH NOTICE */}
        <div className="mt-4 bg-amber-100/50 rounded border border-amber-200/50 p-3 text-[11px] text-amber-900 flex items-start space-x-2">
          <span className="text-sm mt-0.5">💡</span>
          <div>
            <p className="font-bold">Tips Manajemen Basco Cashflow:</p>
            <p className="text-amber-800 mt-0.5 leading-relaxed">
              Jaga Rasio HPP (COGS) maksimal <span className="font-bold">{targetCogsPct}%</span> dan Gaji Staff maksimal <span className="font-bold">{targetWagesPct}%</span> dari total omset untuk mengamankan Nett Profit Margin yang ideal di atas <span className="font-bold">{targetNetProfitPct}%</span>. Gunakan filter jangka waktu di bawah untuk melihat profitabilitas bulanan atau tahunan secara berkala.
            </p>
          </div>
        </div>
      </div>



      {/* CHARTS & CATEGORY ANALYTICS GRID */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-6">
        
        {/* CHART: EXPENSE DIAGRAM (8 Cols) */}
        <div className="lg:col-span-8 bg-white p-6 rounded-2xl border border-slate-200/80 shadow-2xs flex flex-col">
          <div className="flex flex-col sm:flex-row justify-between sm:items-center gap-3 mb-4">
            <div>
              <h3 className="text-xs font-black uppercase tracking-widest text-slate-900">
                Diagram Pengeluaran
              </h3>
              <p className="text-[10px] text-slate-400 font-bold uppercase tracking-widest mt-1">
                Distribusi pengeluaran per kategori ({selectedMonth === 'all' ? 'Semua Waktu' : selectedMonth})
              </p>
            </div>
            
            <div className="flex flex-wrap items-center gap-3">
              {/* Chart Toggle */}
              <div className="flex bg-slate-100 p-0.5 rounded-lg border border-slate-200/80">
                <button
                  type="button"
                  onClick={() => setChartView('bar')}
                  className={`px-2.5 py-1 text-[10px] font-bold uppercase tracking-wider rounded-md flex items-center gap-1 transition-all cursor-pointer ${
                    chartView === 'bar'
                      ? 'bg-white text-slate-900 shadow-2xs'
                      : 'text-slate-500 hover:text-slate-900'
                  }`}
                >
                  <BarChart2 className="h-3 w-3" />
                  <span>Batang</span>
                </button>
                <button
                  type="button"
                  onClick={() => setChartView('line')}
                  className={`px-2.5 py-1 text-[10px] font-bold uppercase tracking-wider rounded-md flex items-center gap-1 transition-all cursor-pointer ${
                    chartView === 'line'
                      ? 'bg-white text-slate-900 shadow-2xs'
                      : 'text-slate-500 hover:text-slate-900'
                  }`}
                >
                  <LineChartIcon className="h-3 w-3" />
                  <span>Lingkaran</span>
                </button>
              </div>
            </div>
          </div>

          {/* Expense Diagram (Recharts Bar / Donut) */}
          <div className="relative flex-grow h-[210px] mt-1 select-none">
            {categorySpend.length === 0 ? (
              <div className="h-full w-full flex items-center justify-center text-xs text-slate-400 italic">
                Tidak ada data pengeluaran (kredit) untuk ditampilkan.
              </div>
            ) : chartView === 'bar' ? (
              <div className="w-full h-full text-[10px]">
                <ResponsiveContainer width="100%" height="100%">
                  <BarChart
                    data={categorySpend.slice(0, 10)}
                    margin={{ top: 10, right: 10, left: 0, bottom: 20 }}
                  >
                    <CartesianGrid strokeDasharray="3 3" stroke="#f1f5f9" vertical={false} />
                    <XAxis
                      dataKey="category"
                      tickLine={false}
                      axisLine={false}
                      interval={0}
                      angle={-20}
                      textAnchor="end"
                      height={45}
                      tick={{ fill: '#64748b', fontSize: 9, fontWeight: 600 }}
                      tickFormatter={(val: string) => (val.length > 13 ? val.slice(0, 12) + '…' : val)}
                    />
                    <YAxis
                      tickLine={false}
                      axisLine={false}
                      width={52}
                      tick={{ fill: '#94a3b8', fontSize: 9, fontWeight: 600 }}
                      tickFormatter={(val: number) => {
                        if (val === 0) return '0';
                        if (val >= 1000000) return `${(val / 1000000).toFixed(1)}jt`;
                        if (val >= 1000) return `${Math.round(val / 1000)}rb`;
                        return String(val);
                      }}
                    />
                    <RechartsTooltip
                      cursor={{ fill: '#f8fafc' }}
                      formatter={(value: any) => [formatRupiah(Number(value) || 0), 'Pengeluaran']}
                      contentStyle={{
                        borderRadius: '12px',
                        border: '1px solid #e2e8f0',
                        fontSize: '11px',
                        boxShadow: '0 4px 12px rgba(15, 23, 42, 0.08)',
                      }}
                    />
                    <Bar
                      dataKey="amount"
                      radius={[6, 6, 0, 0]}
                      className="cursor-pointer"
                      onClick={(data: any) => {
                        if (data?.category) {
                          handleFilterChange(() => setSelectedCategory(data.category));
                        }
                      }}
                    >
                      {categorySpend.slice(0, 10).map((entry, idx) => {
                        const palette = ['#f59e0b', '#fb7185', '#6366f1', '#14b8a6', '#f97316', '#8b5cf6', '#ec4899', '#0ea5e9', '#84cc16', '#64748b'];
                        return <Cell key={entry.category} fill={palette[idx % palette.length]} />;
                      })}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              </div>
            ) : (
              <div className="w-full h-full flex flex-col sm:flex-row items-center gap-4">
                <div className="w-full sm:w-1/2 h-full">
                  <ResponsiveContainer width="100%" height="100%">
                    <RechartsPieChart>
                      <Pie
                        data={categorySpend.slice(0, 8)}
                        dataKey="amount"
                        nameKey="category"
                        cx="50%"
                        cy="50%"
                        innerRadius={48}
                        outerRadius={78}
                        paddingAngle={2}
                      >
                        {categorySpend.slice(0, 8).map((entry, idx) => {
                          const palette = ['#f59e0b', '#fb7185', '#6366f1', '#14b8a6', '#f97316', '#8b5cf6', '#ec4899', '#0ea5e9'];
                          return <Cell key={entry.category} fill={palette[idx % palette.length]} />;
                        })}
                      </Pie>
                      <RechartsTooltip
                        formatter={(value: any) => [formatRupiah(Number(value) || 0), 'Pengeluaran']}
                        contentStyle={{
                          borderRadius: '12px',
                          border: '1px solid #e2e8f0',
                          fontSize: '11px',
                        }}
                      />
                    </RechartsPieChart>
                  </ResponsiveContainer>
                </div>
                <div className="w-full sm:w-1/2 grid grid-cols-1 gap-1.5 max-h-[190px] overflow-y-auto pr-1 text-[11px]">
                  {categorySpend.slice(0, 8).map((entry, idx) => {
                    const palette = ['#f59e0b', '#fb7185', '#6366f1', '#14b8a6', '#f97316', '#8b5cf6', '#ec4899', '#0ea5e9'];
                    return (
                      <button
                        key={entry.category}
                        type="button"
                        onClick={() => handleFilterChange(() => setSelectedCategory(entry.category))}
                        className="flex items-center justify-between gap-2 px-2 py-1 rounded-lg hover:bg-slate-50 text-left cursor-pointer"
                      >
                        <span className="flex items-center gap-2 min-w-0">
                          <span className="w-2.5 h-2.5 rounded-full shrink-0" style={{ backgroundColor: palette[idx % palette.length] }} />
                          <span className="truncate font-semibold text-slate-700">{entry.category}</span>
                        </span>
                        <span className="font-mono font-bold text-slate-800 shrink-0">
                          {entry.percentage}%
                        </span>
                      </button>
                    );
                  })}
                </div>
              </div>
            )}
          </div>
        </div>

        {/* CATEGORIES: SPEND ANALYSIS (4 Cols) */}
        <div className="lg:col-span-4 bg-white p-6 rounded-2xl border border-slate-200/80 shadow-2xs flex flex-col justify-between">
          <div>
            <h3 className="text-xs font-black uppercase tracking-widest text-slate-900">
              Pengeluaran 1 (Kategori Biaya)
            </h3>
            <p className="text-[10px] text-slate-400 font-bold uppercase tracking-widest mt-1 mb-6">
              Proporsi pengeluaran per jenis Pengeluaran 1
            </p>
          </div>

          <div className="space-y-4 flex-grow overflow-y-auto max-h-[160px] pr-1 scrollbar-thin">
            {categorySpend.length === 0 ? (
              <div className="h-full flex items-center justify-center text-xs text-slate-400 italic py-8">
                Tidak ada data pengeluaran (kredit) dalam filter ini.
              </div>
            ) : (
              categorySpend.map((cat) => {
                return (
                  <div 
                    key={cat.category} 
                    className={`group cursor-pointer p-1.5 -mx-1.5 transition hover:bg-slate-50 rounded`}
                    onClick={() => handleFilterChange(() => setSelectedCategory(cat.category))}
                    title={`Klik untuk filter kategori: ${cat.category}`}
                  >
                    <div className="flex justify-between text-xs mb-1 font-medium">
                      <span className="text-slate-700 flex items-center space-x-1.5 group-hover:text-slate-900 transition">
                        <Tag className="h-3 w-3 text-slate-400" />
                        <span className="truncate max-w-[120px] sm:max-w-none">{cat.category}</span>
                      </span>
                      <div className="font-mono text-[11px] font-bold text-slate-800">
                        <span>{formatRupiah(cat.amount)}</span>
                        <span className="text-slate-400 font-normal text-[9.5px] ml-1.5">({cat.percentage}%)</span>
                      </div>
                    </div>
                    {/* Progress Bar - Geometric Flat Style (Slate color as requested in theme!) */}
                    <div className="w-full bg-slate-100 h-1.5 overflow-hidden">
                      <div 
                        className="h-full bg-slate-800 transition-all duration-500"
                        style={{ width: `${cat.percentage}%` }}
                      />
                    </div>
                  </div>
                );
              })
            )}
          </div>
          
          {categorySpend.length > 0 && (
            <div className="text-[9px] font-bold text-slate-400 uppercase tracking-wider text-center pt-2.5 border-t border-slate-100 mt-2">
              💡 Klik kategori untuk memfilter riwayat secara instan.
            </div>
          )}
        </div>

      </div>

      {/* SEARCH, DATE FILTERS & LIST MODULE */}
      <div className="bg-white rounded border border-slate-200 overflow-hidden" id="transactions-log-card">
        
        {/* FILTER BAR ACTIONS */}
        <div className="p-5 border-b border-slate-200 bg-slate-50 space-y-4">
          
          <div className="flex flex-col xl:flex-row xl:items-center xl:justify-between gap-4">
            <div>
              <div className="flex items-center gap-2 flex-wrap">
                <h3 className="text-xs font-black uppercase tracking-widest text-slate-900">
                  Aliran Data & Filter
                </h3>
                {transactions.length > 0 && (
                  <span className="text-[10px] font-bold text-emerald-800 bg-emerald-50 px-2 py-0.5 rounded-full border border-emerald-200">
                    {filteredTransactions.length} ditampilkan ({transactions.length} total baris)
                  </span>
                )}
              </div>
              <p className="text-[10px] text-slate-400 font-bold uppercase tracking-widest mt-1">Filter, urutkan, dan cari transaksi keuangan Anda</p>
            </div>

            {/* Quick Filter presets & Actions */}
            <div className="flex flex-wrap items-center gap-1.5">
              <button
                type="button"
                onClick={() => handleQuickPreset('this_year')}
                className={`px-3 py-1.5 rounded-lg text-xs font-bold border transition cursor-pointer ${
                  quickFilter === 'this_year'
                    ? 'bg-slate-900 text-white border-slate-900 shadow-sm'
                    : 'bg-white text-slate-600 hover:bg-slate-100 border-slate-200'
                }`}
              >
                Tahun Ini
              </button>

              <button
                type="button"
                onClick={() => setIsPdfPreviewOpen(true)}
                className="px-3 py-1.5 bg-slate-800 hover:bg-slate-900 text-white rounded text-xs font-bold transition flex items-center space-x-1.5 shadow-sm cursor-pointer animate-fade-in"
                title="Lihat pratinjau hasil cetak & ekspor PDF langsung di layar"
              >
                <Eye className="h-3.5 w-3.5 text-indigo-400" />
                <span>Pratinjau PDF</span>
              </button>

              <button
                type="button"
                onClick={handleDirectDownloadPDF}
                disabled={isGeneratingPdf}
                className="px-3 py-1.5 bg-teal-600 hover:bg-teal-700 disabled:opacity-50 text-white rounded text-xs font-bold transition flex items-center space-x-1.5 shadow-sm cursor-pointer animate-fade-in"
                title="Unduh file PDF (.pdf) langsung ke perangkat Anda"
              >
                <Download className={`h-3.5 w-3.5 ${isGeneratingPdf ? 'animate-spin' : ''}`} />
                <span>{isGeneratingPdf ? 'Membuat...' : 'Unduh PDF'}</span>
              </button>
            </div>
          </div>

          {/* Interactive filter options */}
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 xl:grid-cols-12 gap-3">
            
            {/* Search Input */}
            <div className="relative rounded-lg shadow-2xs xl:col-span-3">
              <div className="absolute inset-y-0 left-0 pl-3 flex items-center pointer-events-none">
                <Search className="h-4 w-4 text-slate-400" />
              </div>
              <input
                type="text"
                value={searchTerm}
                onChange={(e) => handleFilterChange(() => setSearchTerm(e.target.value))}
                placeholder="Cari keterangan / kategori..."
                className="block w-full pl-9 pr-3 py-2 text-xs font-bold rounded border border-slate-200 text-slate-800 bg-white placeholder-slate-400 focus:border-slate-950 focus:outline-none focus:ring-1 focus:ring-slate-950 transition-colors"
              />
              {searchTerm && (
                <button 
                  onClick={() => setSearchTerm('')} 
                  className="absolute inset-y-0 right-0 pr-3 flex items-center text-slate-400 hover:text-slate-600"
                >
                  <X className="h-3.5 w-3.5" />
                </button>
              )}
            </div>

            {/* Category select */}
            <div className="relative rounded-lg shadow-2xs xl:col-span-3">
              <div className="absolute inset-y-0 left-0 pl-3 flex items-center pointer-events-none">
                <Tag className="h-4 w-4 text-slate-400" />
              </div>
              <select
                value={selectedCategory}
                onChange={(e) => handleFilterChange(() => setSelectedCategory(e.target.value))}
                className="block w-full pl-9 pr-3 py-2 text-xs font-bold rounded border border-slate-200 text-slate-800 bg-white focus:border-slate-950 focus:outline-none focus:ring-1 focus:ring-slate-950 transition-colors cursor-pointer"
              >
                <option value="all">Semua Kategori</option>
                {categories.map(cat => (
                  <option key={cat} value={cat}>{cat}</option>
                ))}
              </select>
            </div>

            {/* Month Select dropdown */}
            <div className="relative rounded-lg shadow-2xs xl:col-span-3">
              <div className="absolute inset-y-0 left-0 pl-3 flex items-center pointer-events-none">
                <Calendar className="h-4 w-4 text-slate-400" />
              </div>
              <select
                value={selectedMonth}
                onChange={(e) => handleMonthSelect(e.target.value)}
                className="block w-full pl-9 pr-3 py-2 text-xs font-bold rounded border border-slate-200 text-slate-800 bg-white focus:border-slate-950 focus:outline-none focus:ring-1 focus:ring-slate-950 transition-colors cursor-pointer"
              >
                <option value="all">Semua Bulan</option>
                {uniqueMonths.map(month => (
                  <option key={month} value={month}>{month}</option>
                ))}
              </select>
            </div>

            {/* Operasional & Manajemen select */}
            <div className="relative rounded-lg shadow-2xs xl:col-span-3">
              <div className="absolute inset-y-0 left-0 pl-3 flex items-center pointer-events-none">
                <Briefcase className="h-4 w-4 text-slate-400" />
              </div>
              <select
                value={filterOpMan}
                onChange={(e) => handleFilterChange(() => setFilterOpMan(e.target.value as any))}
                className="block w-full pl-9 pr-3 py-2 text-xs font-bold rounded border border-slate-200 text-slate-800 bg-white focus:border-slate-950 focus:outline-none focus:ring-1 focus:ring-slate-950 transition-colors cursor-pointer"
              >
                <option value="all">Semua Klasifikasi</option>
                <option value="Operasional">Operasional Only</option>
                <option value="Manajemen">Manajemen Only</option>
                <option value="-">Tanpa Klasifikasi (-)</option>
              </select>
            </div>

            {/* Type selector */}
            <div className="grid grid-cols-3 gap-1 bg-slate-100 p-1 rounded-lg xl:col-span-4">
              {(['all', 'debit', 'kredit'] as const).map(type => (
                <button
                  key={type}
                  type="button"
                  onClick={() => handleFilterChange(() => setFilterType(type))}
                  className={`py-1.5 px-2 rounded-md text-[10px] font-black text-center uppercase tracking-wider transition-all ${
                    filterType === type
                      ? 'bg-slate-900 text-white shadow-sm'
                      : 'text-slate-500 hover:text-slate-855'
                  }`}
                >
                  {type === 'all' ? 'Semua' : type === 'debit' ? 'Debit' : 'Kredit'}
                </button>
              ))}
            </div>

            {/* Date Inputs Toggle/Inputs */}
            <div className="flex flex-wrap sm:flex-nowrap items-center gap-2 sm:col-span-2 lg:col-span-3 xl:col-span-5">
              <input
                type="date"
                value={startDate}
                onChange={(e) => handleFilterChange(() => {
                  setStartDate(e.target.value);
                  setQuickFilter('all'); // Clear quick filter if manual date used
                })}
                className="block w-full min-w-[130px] px-2.5 py-1.5 text-[11px] font-bold rounded-lg border border-slate-200 text-slate-800 bg-white focus:border-slate-950 focus:outline-none focus:ring-1 focus:ring-slate-950"
                title="Mulai Tanggal"
              />
              <span className="text-slate-400 text-xs font-bold shrink-0">s/d</span>
              <input
                type="date"
                value={endDate}
                onChange={(e) => handleFilterChange(() => {
                  setEndDate(e.target.value);
                  setQuickFilter('all'); // Clear quick filter if manual date used
                })}
                className="block w-full min-w-[130px] px-2.5 py-1.5 text-[11px] font-bold rounded-lg border border-slate-200 text-slate-800 bg-white focus:border-slate-950 focus:outline-none focus:ring-1 focus:ring-slate-950"
                title="Sampai Tanggal"
              />
            </div>

          </div>

          {/* Active filter badges display */}
          {(searchTerm || selectedCategory !== 'all' || filterType !== 'all' || startDate || endDate || quickFilter !== 'all' || filterOpMan !== 'all' || selectedMonth !== 'all') && (
            <div className="flex flex-wrap items-center gap-2 pt-1">
              <span className="text-[10px] font-bold uppercase tracking-widest text-slate-400">Aktif:</span>
              
              {filterOpMan !== 'all' && (
                <span className="bg-slate-100 text-slate-800 px-2 py-0.5 rounded text-[10px] font-bold border border-slate-200 flex items-center space-x-1">
                  <span>Klasifikasi: {filterOpMan === '-' ? 'Tanpa Klasifikasi' : filterOpMan}</span>
                  <X className="h-3 w-3 cursor-pointer" onClick={() => setFilterOpMan('all')} />
                </span>
              )}

              {searchTerm && (
                <span className="bg-slate-100 text-slate-800 px-2 py-0.5 rounded text-[10px] font-bold border border-slate-200 flex items-center space-x-1">
                  <span>Kata: "{searchTerm}"</span>
                  <X className="h-3 w-3 cursor-pointer" onClick={() => setSearchTerm('')} />
                </span>
              )}

              {selectedCategory !== 'all' && (
                <span className="bg-slate-100 text-slate-800 px-2 py-0.5 rounded text-[10px] font-bold border border-slate-200 flex items-center space-x-1">
                  <span>Kategori: {selectedCategory}</span>
                  <X className="h-3 w-3 cursor-pointer" onClick={() => setSelectedCategory('all')} />
                </span>
              )}

              {selectedMonth !== 'all' && (
                <span className="bg-slate-100 text-slate-800 px-2 py-0.5 rounded text-[10px] font-bold border border-slate-200 flex items-center space-x-1">
                  <span>Bulan: {selectedMonth}</span>
                  <X className="h-3 w-3 cursor-pointer" onClick={() => setSelectedMonth('all')} />
                </span>
              )}

              {filterType !== 'all' && (
                <span className="bg-slate-100 text-slate-800 px-2 py-0.5 rounded text-[10px] font-bold border border-slate-200 flex items-center space-x-1">
                  <span>Tipe: {filterType === 'debit' ? 'Pemasukan' : 'Pengeluaran'}</span>
                  <X className="h-3 w-3 cursor-pointer" onClick={() => setFilterType('all')} />
                </span>
              )}

              {quickFilter !== 'all' && (
                <span className="bg-slate-100 text-slate-800 px-2 py-0.5 rounded text-[10px] font-bold border border-slate-200 flex items-center space-x-1">
                  <span>Waktu: {quickFilter === 'this_month' ? 'Bulan Ini' : quickFilter === 'last_month' ? 'Bulan Lalu' : 'Tahun Ini'}</span>
                  <X className="h-3 w-3 cursor-pointer" onClick={() => setQuickFilter('all')} />
                </span>
              )}

              {(startDate || endDate) && (
                <span className="bg-slate-100 text-slate-800 px-2 py-0.5 rounded text-[10px] font-bold border border-slate-200 flex items-center space-x-1">
                  <span>Rentang: {startDate ? formatLocalDate(startDate) : '*'} - {endDate ? formatLocalDate(endDate) : '*'}</span>
                  <X className="h-3 w-3 cursor-pointer" onClick={() => { setStartDate(''); setEndDate(''); }} />
                </span>
              )}

              <button
                onClick={handleClearFilters}
                className="text-[10px] font-bold text-red-700 hover:underline transition ml-1 uppercase tracking-wider"
              >
                Reset Semua Filter
              </button>
            </div>
          )}

        </div>

        {/* LOG DATA TABLE (DESKTOP) & LIST (MOBILE) */}
        {filteredTransactions.length === 0 ? (
          <div className="p-12 text-center flex flex-col items-center justify-center space-y-3">
            <div className="p-3 bg-slate-50 border border-slate-100 rounded-full text-slate-400">
              <Search className="h-8 w-8" />
            </div>
            <div>
              <p className="text-xs font-bold text-slate-800">Tidak ada transaksi yang cocok</p>
              <p className="text-[11px] text-slate-500 mt-0.5">Coba ubah kata kunci pencarian atau bersihkan filter yang aktif</p>
            </div>
            <button
              onClick={handleClearFilters}
              className="px-4 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 font-semibold text-xs rounded-xl transition"
            >
              Bersihkan Filter
            </button>
          </div>
        ) : (
          <div>
            {/* Desktop Table View */}
            <div className="hidden md:block overflow-x-auto">
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="bg-slate-50 border-b border-slate-200 text-[10px] font-bold uppercase tracking-widest text-slate-400">
                    <th className="py-3 px-5">Tanggal</th>
                    <th className="py-3 px-5">Tipe</th>
                    <th className="py-3 px-5">Pengeluaran 1</th>
                    <th className="py-3 px-5">Keterangan</th>
                    <th className="py-3 px-5">Klasifikasi</th>
                    <th className="py-3 px-5">Keterangan Detail</th>
                    <th className="py-3 px-5 text-right">Jumlah (IDR)</th>
                    <th className="py-3 px-5 text-center">Aksi</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-xs font-bold text-slate-700">
                  {paginatedTransactions.map((t) => {
                    const isDebit = t.debit > 0;
                    return (
                      <tr key={t.id} className="hover:bg-slate-50 transition">
                        <td className="py-3 px-5 whitespace-nowrap font-mono text-slate-500">
                          {formatLocalDate(t.tanggal)}
                        </td>
                        <td className="py-3 px-5 whitespace-nowrap">
                          {isDebit ? (
                            <span className="inline-flex items-center space-x-1 px-2 py-0.5 rounded text-[9px] font-black tracking-wider bg-emerald-100 text-emerald-800 uppercase border border-emerald-200">
                              <span>Pemasukan</span>
                            </span>
                          ) : (
                            <span className="inline-flex items-center space-x-1 px-2 py-0.5 rounded text-[9px] font-black tracking-wider bg-red-100 text-red-800 uppercase border border-red-200">
                              <span>Pengeluaran</span>
                            </span>
                          )}
                        </td>
                        <td className="py-3 px-5 whitespace-nowrap uppercase tracking-wider text-[10px]">
                          <span className="flex items-center space-x-1 text-slate-900">
                            <Tag className="h-3 w-3 text-slate-400" />
                            <span>{t.jenisPengeluaran}</span>
                          </span>
                        </td>
                        <td className="py-3 px-5 whitespace-nowrap uppercase tracking-wider text-[10px]">
                          {t.jenisPengeluaran2 && t.jenisPengeluaran2 !== '-' ? (
                            <span className="flex items-center space-x-1 text-slate-900">
                              <Tag className="h-3 w-3 text-slate-400" />
                              <span>{t.jenisPengeluaran2}</span>
                            </span>
                          ) : (
                            <span className="text-slate-400 font-bold font-mono text-[10px]">-</span>
                          )}
                        </td>
                        <td className="py-3 px-5 whitespace-nowrap">
                          {t.operasionalDanManajemen === 'Operasional' ? (
                            <span className="inline-flex items-center px-2 py-0.5 rounded text-[9px] font-bold tracking-wide bg-blue-50 text-blue-700 border border-blue-100 uppercase">
                              Operasional
                            </span>
                          ) : t.operasionalDanManajemen === 'Manajemen' ? (
                            <span className="inline-flex items-center px-2 py-0.5 rounded text-[9px] font-bold tracking-wide bg-purple-50 text-purple-700 border border-purple-100 uppercase">
                              Manajemen
                            </span>
                          ) : (
                            <span className="text-slate-400 font-bold font-mono text-[10px]">-</span>
                          )}
                        </td>
                        <td className="py-3 px-5 max-w-[240px] truncate text-slate-400 font-medium italic" title={t.keterangan}>
                          {t.keterangan || '-'}
                        </td>
                        <td className="py-3 px-5 text-right font-mono whitespace-nowrap">
                          {isDebit ? (
                            <span className="text-emerald-600 font-bold text-sm">+{formatRupiah(t.debit)}</span>
                          ) : (
                            <div className="flex flex-col items-end">
                              <span className="text-slate-900 font-bold text-sm">
                                {formatRupiah(t.kredit + (t.kredit2 || 0))}
                              </span>
                              {t.kredit2 > 0 && (
                                <span className="text-[9px] text-slate-400 font-semibold font-sans uppercase tracking-wider mt-0.5">
                                  {formatRupiah(t.kredit)} + {formatRupiah(t.kredit2)}
                                </span>
                              )}
                            </div>
                          )}
                        </td>
                        <td className="py-3 px-5 text-center whitespace-nowrap">
                          <div className="flex items-center justify-center space-x-1.5">
                            <button
                              onClick={() => onEditTransaction(t)}
                              className="p-1.5 rounded border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 transition"
                              title="Edit Transaksi"
                            >
                              <Edit2 className="h-3 w-3" />
                            </button>
                            <button
                              onClick={() => handleDeleteClick(t)}
                              className="p-1.5 rounded border border-slate-200 bg-white hover:bg-red-50 hover:text-red-600 text-slate-500 transition"
                              title="Hapus Transaksi"
                            >
                              <Trash2 className="h-3 w-3" />
                            </button>
                          </div>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>

            {/* Mobile Cards View */}
            <div className="md:hidden divide-y divide-slate-200">
              {paginatedTransactions.map((t) => {
                const isDebit = t.debit > 0;
                return (
                  <div key={t.id} className="p-4 space-y-3 hover:bg-slate-50 transition">
                    <div className="flex justify-between items-center">
                      <span className="font-mono text-[10px] font-bold text-slate-400">
                        {formatLocalDate(t.tanggal)}
                      </span>
                      {isDebit ? (
                        <span className="inline-flex items-center px-2 py-0.5 rounded text-[9px] font-black tracking-wider bg-emerald-100 text-emerald-800 uppercase border border-emerald-200">
                          Pemasukan
                        </span>
                      ) : (
                        <span className="inline-flex items-center px-2 py-0.5 rounded text-[9px] font-black tracking-wider bg-red-100 text-red-800 uppercase border border-red-200">
                          Pengeluaran
                        </span>
                      )}
                    </div>

                    <div className="flex justify-between items-start">
                      <div className="space-y-1">
                        <div className="text-xs font-black uppercase tracking-widest text-slate-900 flex items-center flex-wrap gap-1.5">
                          <span className="flex items-center space-x-1">
                            <Tag className="h-3 w-3 text-slate-400" />
                            <span>{t.jenisPengeluaran}</span>
                          </span>
                          {t.jenisPengeluaran2 && t.jenisPengeluaran2 !== '-' && (
                            <span className="flex items-center space-x-1 text-slate-500">
                              <span className="text-slate-300">/</span>
                              <Tag className="h-3 w-3 text-slate-300" />
                              <span className="text-[10px] text-slate-500">{t.jenisPengeluaran2}</span>
                            </span>
                          )}
                          {t.operasionalDanManajemen && t.operasionalDanManajemen !== '-' && (
                            <span className={`px-1.5 py-0.5 rounded text-[8px] font-black uppercase border tracking-wide ${
                              t.operasionalDanManajemen === 'Operasional' 
                                ? 'bg-blue-50 text-blue-800 border-blue-100' 
                                : 'bg-purple-50 text-purple-800 border-purple-100'
                            }`}>
                              {t.operasionalDanManajemen}
                            </span>
                          )}
                        </div>
                        <p className="text-xs text-slate-400 font-medium italic max-w-[200px] truncate">
                          {t.keterangan || '-'}
                        </p>
                      </div>
                      <div className="text-right">
                        <p className="text-sm font-black font-mono">
                          {isDebit ? (
                            <span className="text-emerald-600">+{formatRupiah(t.debit)}</span>
                          ) : (
                            <span className="text-slate-900">{formatRupiah(t.kredit + (t.kredit2 || 0))}</span>
                          )}
                        </p>
                        {!isDebit && t.kredit2 > 0 && (
                          <p className="text-[9px] text-slate-400 font-bold tracking-wider mt-0.5">
                            P1: {formatRupiah(t.kredit)} | Ket: {formatRupiah(t.kredit2)}
                          </p>
                        )}
                      </div>
                    </div>

                    <div className="flex justify-end space-x-2 pt-2 border-t border-slate-100">
                      <button
                        onClick={() => onEditTransaction(t)}
                        className="px-3 py-1.5 bg-white border border-slate-200 hover:bg-slate-50 text-slate-700 rounded text-[10px] font-bold flex items-center space-x-1"
                      >
                        <Edit2 className="h-3 w-3" />
                        <span>Edit</span>
                      </button>
                      <button
                        onClick={() => handleDeleteClick(t)}
                        className="px-3 py-1.5 bg-white border border-slate-200 hover:bg-red-50 hover:text-red-700 text-slate-600 rounded text-[10px] font-bold flex items-center space-x-1"
                      >
                        <Trash2 className="h-3 w-3" />
                        <span>Hapus</span>
                      </button>
                    </div>
                  </div>
                );
              })}
            </div>

            {/* Pagination Controls */}
            <div className="p-4 border-t border-slate-200 flex items-center justify-between bg-slate-50 text-[10px] font-bold uppercase tracking-widest text-slate-400">
              <div className="text-slate-400 normal-case font-medium">
                Menampilkan <span className="text-slate-800 font-bold">{paginatedTransactions.length}</span> dari <span className="text-slate-800 font-bold">{filteredTransactions.length}</span> transaksi
              </div>
              <div className="flex items-center space-x-1.5">
                <button
                  onClick={() => setCurrentPage(p => Math.max(1, p - 1))}
                  disabled={currentPage === 1}
                  className="p-1.5 rounded border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-40 transition"
                >
                  <ChevronLeft className="h-3.5 w-3.5 text-slate-600" />
                </button>
                <div className="px-2 text-slate-500 normal-case font-bold">
                  Halaman <span className="font-black text-slate-900">{currentPage}</span> dari <span className="font-bold text-slate-950">{totalPages}</span>
                </div>
                <button
                  onClick={() => setCurrentPage(p => Math.min(totalPages, p + 1))}
                  disabled={currentPage === totalPages}
                  className="p-1.5 rounded border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-40 transition"
                >
                  <ChevronRight className="h-3.5 w-3.5 text-slate-600" />
                </button>
              </div>
            </div>

          </div>
        )}

      </div>

      {/* CLAUDE & GEMINI AI ANALYST SUMMARY CARD */}
      <div className="bg-white rounded border border-indigo-200 p-6 shadow-xs relative overflow-hidden" id="ai-analyst-panel">
        <div className="absolute top-0 right-0 w-32 h-32 bg-indigo-50 rounded-full blur-2xl opacity-40 -mr-10 -mt-10 pointer-events-none"></div>
        
        <div className={`flex flex-col md:flex-row md:items-center justify-between gap-4 ${isAiSummaryMinimized ? '' : 'border-b border-indigo-50 pb-4 mb-4'}`}>
          <div className="flex items-start space-x-3">
            <div className="h-10 w-10 rounded-xl bg-indigo-50 border border-indigo-100 flex items-center justify-center text-indigo-600 shrink-0">
              <Sparkles className="h-5 w-5 text-indigo-600 animate-pulse" />
            </div>
            <div>
              <h3 className="text-sm font-black uppercase tracking-wider text-slate-900 flex items-center gap-2 flex-wrap">
                <span>ArusKas AI Analyst</span>
                <span className={`text-[9px] px-2 py-0.5 rounded font-bold uppercase tracking-widest border ${
                  aiProvider === 'claude'
                    ? 'bg-amber-100 text-amber-900 border-amber-300'
                    : 'bg-indigo-100 text-indigo-800 border-indigo-200'
                }`}>
                  {aiProvider === 'claude' ? 'Powered by Claude 3.7 AI' : 'Powered by Gemini 2.5 AI'}
                </span>
              </h3>
              <p className="text-[10px] text-slate-500 font-bold uppercase tracking-wide mt-0.5">
                Ringkasan naratif otomatis mengenai performa kas bulanan & rekomendasi taktis berbasis Claude / Gemini
              </p>
            </div>
          </div>
          <div className="flex items-center gap-2 flex-wrap shrink-0">
            <div className="inline-flex items-center bg-slate-100 p-1 rounded-lg border border-slate-200">
              <button
                type="button"
                onClick={() => {
                  handleSelectAiProvider('claude');
                  generateAISummary('claude');
                }}
                className={`px-2.5 py-1 rounded-md text-[10px] font-black uppercase tracking-wider transition cursor-pointer ${
                  aiProvider === 'claude'
                    ? 'bg-amber-700 text-white shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
                title="Gunakan Engine Analisis Claude AI (Anthropic)"
              >
                Claude AI
              </button>
              <button
                type="button"
                onClick={() => {
                  handleSelectAiProvider('gemini');
                  generateAISummary('gemini');
                }}
                className={`px-2.5 py-1 rounded-md text-[10px] font-black uppercase tracking-wider transition cursor-pointer ${
                  aiProvider === 'gemini'
                    ? 'bg-indigo-600 text-white shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
                title="Gunakan Engine Analisis Gemini AI (Google)"
              >
                Gemini AI
              </button>
            </div>
            <button
              onClick={() => generateAISummary()}
              disabled={isGeneratingSummary}
              className="px-4 py-2 bg-indigo-600 hover:bg-indigo-700 text-white font-bold text-xs rounded shadow-sm flex items-center justify-center space-x-2 transition cursor-pointer disabled:opacity-60"
              id="ai-generate-btn"
            >
              {isGeneratingSummary ? (
                <>
                  <svg className="animate-spin -ml-1 mr-2 h-4 w-4 text-white" fill="none" viewBox="0 0 24 24">
                    <circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4" />
                    <path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4zm2 5.291A7.962 7.962 0 014 12H0c0 3.042 1.135 5.824 3 7.938l3-2.647z" />
                  </svg>
                  <span>Menganalisis Transaksi...</span>
                </>
              ) : (
                <>
                  <Sparkles className="h-3.5 w-3.5" />
                  <span>{aiSummary ? "Perbarui Analisis AI" : "Hasilkan Analisis AI"}</span>
                </>
              )}
            </button>
            <button
              onClick={toggleAiSummaryMinimize}
              className="p-2 border border-slate-200 hover:border-slate-300 text-slate-500 hover:text-slate-800 hover:bg-slate-50 rounded transition cursor-pointer flex items-center justify-center shrink-0"
              title={isAiSummaryMinimized ? "Tampilkan Selengkapnya" : "Sembunyikan"}
            >
              {isAiSummaryMinimized ? <ChevronDown className="h-4 w-4" /> : <ChevronUp className="h-4 w-4" />}
            </button>
          </div>
        </div>

        {!isAiSummaryMinimized && (
          <>
            {summaryError && (
              <div className="p-4 bg-rose-50 border border-rose-100 text-rose-800 rounded-xl text-xs font-semibold flex items-start space-x-2.5">
                <span className="text-sm mt-0.5">⚠️</span>
                <div>
                  <p className="font-bold">Gagal Membuat Analisis AI</p>
                  <p className="text-rose-700 mt-0.5">{summaryError}</p>
                  <p className="text-[10.5px] text-slate-500 mt-1.5">Harap pastikan GEMINI_API_KEY telah dikonfigurasi dengan benar di menu Settings &gt; Secrets.</p>
                </div>
              </div>
            )}

            {!summaryError && !aiSummary && !isGeneratingSummary && (
              <div className="py-8 text-center max-w-lg mx-auto">
                <div className="h-12 w-12 bg-slate-50 border border-slate-100 rounded-2xl flex items-center justify-center text-slate-400 mx-auto mb-3 shadow-xs">
                  <Sparkles className="h-5 w-5 text-indigo-400" />
                </div>
                <h4 className="text-xs font-black text-slate-800 uppercase tracking-wider">Belum Ada Analisis Terpasang</h4>
                <p className="text-[11px] text-slate-400 font-bold uppercase tracking-widest mt-1 px-4 leading-relaxed">
                  Klik tombol <strong className="text-indigo-600">Hasilkan Analisis AI</strong> di atas untuk menganalisis profitabilitas, rasio bahan baku (COGS), dan rincian pengeluaran tertinggi Anda.
                </p>
              </div>
            )}

            {isGeneratingSummary && (
              <div className="space-y-3 py-4 animate-pulse">
                <div className="h-3.5 bg-slate-100 rounded w-1/4"></div>
                <div className="h-2.5 bg-slate-100 rounded w-full"></div>
                <div className="h-2.5 bg-slate-100 rounded w-5/6"></div>
                <div className="h-2.5 bg-slate-100 rounded w-11/12"></div>
                <div className="h-3 bg-slate-100 rounded w-1/3 mt-6"></div>
                <div className="h-2.5 bg-slate-100 rounded w-full"></div>
                <div className="h-2.5 bg-slate-100 rounded w-4/5"></div>
              </div>
            )}

            {!isGeneratingSummary && aiSummary && (
              <div className="bg-slate-50 border border-slate-200 rounded p-5 relative">
                <div className="prose prose-sm max-w-none prose-slate">
                  {renderFormattedSummary(aiSummary)}
                </div>
                
                <div className="mt-4 border-t border-slate-200 pt-3 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2.5 text-[9.5px] text-slate-400 font-bold uppercase tracking-wider">
                  <span>💡 Rekomendasi di atas disesuaikan dengan transaksi terfilter saat ini secara real-time.</span>
                  <span>Terakhir Diperbarui: Baru saja</span>
                </div>
              </div>
            )}

            {/* Interactive Q&A Section */}
            <div className="mt-6 border-t border-slate-200/85 pt-6" id="dashboard-ai-qa">
              <div className="flex items-center justify-between mb-4">
                <div className="flex items-center space-x-2">
                  <MessageSquare className="h-4 w-4 text-indigo-500 animate-pulse" />
                  <h4 className="text-xs font-black uppercase tracking-wider text-slate-800">Tanya AI Secara Interaktif (Q&A)</h4>
                </div>
                {chatMessages.length > 0 && (
                  <button
                    onClick={handleClearDashboardChat}
                    className="text-[9.5px] font-bold text-red-500 hover:text-red-700 hover:underline transition uppercase tracking-wider cursor-pointer"
                  >
                    Hapus Obrolan
                  </button>
                )}
              </div>

              {/* Chat history bubbles */}
              {chatMessages.length > 0 && (
                <div className="space-y-4 mb-4 max-h-[350px] overflow-y-auto p-3.5 bg-slate-50 border border-slate-200/60 rounded-xl">
                  {chatMessages.map((msg, index) => (
                    <div
                      key={index}
                      className={`flex gap-3 max-w-[90%] ${msg.role === 'user' ? 'ml-auto flex-row-reverse' : 'mr-auto'}`}
                    >
                      <div className={`p-1.5 rounded h-7 w-7 flex items-center justify-center shrink-0 border ${
                        msg.role === 'user' 
                          ? 'bg-slate-200 border-slate-300 text-slate-700' 
                          : 'bg-indigo-50 border-indigo-100 text-indigo-600'
                      }`}>
                        {msg.role === 'user' ? <User className="h-3.5 w-3.5" /> : <Bot className="h-3.5 w-3.5" />}
                      </div>
                      <div className={`rounded-xl px-3 py-2 text-xs font-medium shadow-xs border ${
                        msg.role === 'user'
                          ? 'bg-indigo-600 border-indigo-700 text-white font-semibold'
                          : 'bg-white border-slate-200 text-slate-800'
                      }`}>
                        {msg.role === 'user' ? (
                          <p className="leading-relaxed whitespace-pre-wrap">{msg.content}</p>
                        ) : (
                          <div className="prose prose-sm max-w-none leading-relaxed">
                            {renderFormattedSummary(msg.content)}
                          </div>
                        )}
                      </div>
                    </div>
                  ))}
                  
                  {chatLoading && (
                    <div className="flex gap-3 max-w-[80%] mr-auto">
                      <div className="p-1.5 rounded h-7 w-7 flex items-center justify-center shrink-0 border bg-indigo-50 border-indigo-100 text-indigo-600">
                        <Bot className="h-3.5 w-3.5 animate-spin" />
                      </div>
                      <div className="bg-white border border-slate-200 rounded-xl px-3 py-2 text-xs text-slate-500 flex items-center gap-1.5 font-bold shadow-xs">
                        <RefreshCw className="h-3.5 w-3.5 text-indigo-500 animate-spin" />
                        <span>AI sedang memformulasikan analisis kas...</span>
                      </div>
                    </div>
                  )}
                </div>
              )}

              {/* Quick suggestion chips */}
              <div className="mb-3.5">
                <span className="text-[9.5px] text-slate-400 font-bold uppercase tracking-wider block mb-1.5">Saran Analisis Kas:</span>
                <div className="flex flex-wrap gap-2">
                  {[
                    "Bagaimana kondisi keuangan Basco saat ini?",
                    "Kenapa profit margin Basco tipis?",
                    "Solusi efisiensi gaji staff",
                    "Apakah rasio HPP (COGS) Basco aman?"
                  ].map((preset, idx) => (
                    <button
                      key={idx}
                      type="button"
                      disabled={chatLoading}
                      onClick={() => handleSendCustomQuestion(preset)}
                      className="px-2.5 py-1 bg-slate-100 hover:bg-slate-200 disabled:opacity-50 text-[10px] font-bold text-slate-700 hover:text-slate-800 rounded-lg border border-slate-200 transition cursor-pointer"
                    >
                      💡 {preset}
                    </button>
                  ))}
                </div>
              </div>

              {/* Input Form */}
              <form
                onSubmit={(e) => {
                  e.preventDefault();
                  handleSendCustomQuestion(customQuestion);
                }}
                className="flex items-center gap-2.5"
              >
                <input
                  type="text"
                  value={customQuestion}
                  onChange={(e) => setCustomQuestion(e.target.value)}
                  disabled={chatLoading}
                  placeholder="Ketik pertanyaan untuk menganalisis arus kas Basco di sini..."
                  className="flex-grow px-3.5 py-2.5 bg-slate-50 hover:bg-slate-100/50 focus:bg-white border border-slate-200 focus:border-slate-400 focus:outline-none rounded-xl text-xs font-semibold transition"
                />
                <button
                  type="submit"
                  disabled={chatLoading || !customQuestion.trim()}
                  className="px-4 py-2.5 bg-indigo-600 hover:bg-indigo-700 disabled:bg-slate-200 disabled:text-slate-300 text-white font-bold text-xs rounded-xl flex items-center gap-1.5 transition shrink-0 cursor-pointer shadow-sm"
                >
                  <span>Kirim</span>
                  <Send className="h-3.5 w-3.5" />
                </button>
              </form>
            </div>
          </>
        )}
      </div>

    </div>

      {/* PRINT REPORT TEMPLATE & INTERACTIVE PREVIEW MODAL */}
      <div 
        id="print-report-container" 
        className={`${isPdfPreviewOpen ? 'fixed inset-0 z-50 overflow-y-auto bg-slate-950/80 backdrop-blur-xs p-3 sm:p-6 flex flex-col items-center' : 'hidden'} print:block print:static print:p-0 bg-white font-sans text-slate-900 leading-relaxed max-w-4xl mx-auto`}
      >
        {isPdfPreviewOpen && (
          <div className="w-full max-w-4xl bg-slate-900 text-white p-4 rounded-t-2xl flex flex-col sm:flex-row sm:items-center justify-between gap-3 shadow-2xl border border-slate-700 no-print shrink-0 mb-3 sticky top-0 z-20">
            <div className="flex items-center space-x-2.5">
              <div className="p-2 bg-indigo-500/20 text-indigo-300 rounded-xl">
                <FileText className="h-5 w-5" />
              </div>
              <div>
                <h3 className="text-sm font-black uppercase tracking-wider text-white">
                  Pratinjau Laporan Keuangan PDF
                </h3>
                <p className="text-[11px] text-slate-400 font-medium">
                  Periode: <strong className="text-amber-400">{getFilterPeriodLabel()}</strong> • {pdfPrintData.pengeluaranList.length} Pengeluaran • {ratioConfig.labelCogs || 'Rasio HPP'}: <strong className="text-amber-300">{pdfRatioBreakdown.hppRatio}%</strong> • {ratioConfig.labelWages || 'Gaji'}: <strong className="text-indigo-300">{pdfRatioBreakdown.wagesRatio}%</strong> • {ratioConfig.labelOperasional || 'Operasional'}: <strong className="text-rose-300">{pdfRatioBreakdown.operasionalRatio}%</strong>{pdfRatioBreakdown.customSections.map(cs => ` • ${cs.name}: ${cs.ratio}%`).join('')} • {ratioConfig.labelNetProfit || 'Nett Profit'}: <strong className={pdfRatioBreakdown.netProfit >= 0 ? 'text-emerald-300' : 'text-rose-300'}>{pdfRatioBreakdown.netProfitMargin}%</strong>
                </p>
              </div>
            </div>

            <div className="flex items-center space-x-2 self-end sm:self-auto">
              <button
                type="button"
                onClick={handleDirectDownloadPDF}
                disabled={isGeneratingPdf}
                className="px-3.5 py-1.5 bg-teal-600 hover:bg-teal-700 disabled:opacity-50 text-white rounded-xl text-xs font-black transition flex items-center space-x-1.5 shadow-sm cursor-pointer"
              >
                <Download className={`h-3.5 w-3.5 ${isGeneratingPdf ? 'animate-spin' : ''}`} />
                <span>{isGeneratingPdf ? 'Membuat PDF...' : 'Unduh PDF'}</span>
              </button>

              <button
                type="button"
                onClick={handlePrintPDF}
                className="px-3.5 py-1.5 bg-blue-600 hover:bg-blue-700 text-white rounded-xl text-xs font-black transition flex items-center space-x-1.5 shadow-sm cursor-pointer"
              >
                <Printer className="h-3.5 w-3.5" />
                <span>Cetak / Simpan PDF</span>
              </button>

              <button
                type="button"
                onClick={() => setIsPdfPreviewOpen(false)}
                className="p-1.5 text-slate-400 hover:text-white hover:bg-slate-800 rounded-xl transition cursor-pointer"
                title="Tutup Pratinjau"
              >
                <X className="h-5 w-5" />
              </button>
            </div>
          </div>
        )}

        {/* Paper Sheet Content */}
        <div className="bg-white w-full rounded-2xl shadow-xl print:shadow-none p-6 sm:p-10 border border-slate-200 print:border-none print:p-0">
          {/* HEADER KOP LAPORAN */}
        <div className="flex justify-between items-start border-b-2 border-slate-900 pb-5 mb-6">
          <div>
            <h1 className="text-2xl font-black uppercase tracking-tight text-slate-900">Basco Cashflow</h1>
            <p className="text-[10px] text-slate-500 font-bold uppercase tracking-widest mt-1">Sistem Laporan Performa Keuangan Terintegrasi</p>
            <div className="text-[11px] text-slate-600 mt-3 space-y-0.5">
              <p><strong>Sumber Database:</strong> Google Sheets Sync Engine</p>
              {spreadsheetUrl && <p className="truncate max-w-md"><strong>ID Spreadsheet:</strong> {spreadsheetUrl.split('/d/')[1]?.split('/')[0] || 'Tersambung'}</p>}
            </div>
          </div>
          <div className="text-right">
            <div className="inline-block bg-slate-900 text-white text-[10px] font-black uppercase tracking-widest px-3 py-1.5 rounded mb-2">
              LAPORAN BULANAN
            </div>
            <p className="text-xs text-slate-600"><strong>Waktu Cetak:</strong> {new Date().toLocaleDateString('id-ID', { weekday: 'long', year: 'numeric', month: 'long', day: 'numeric' })}</p>
            <p className="text-xs text-slate-600"><strong>Periode Analisis:</strong> <span className="font-bold text-slate-800">{getFilterPeriodLabel()}</span></p>
          </div>
        </div>

        {/* METAGROUP & RINGKASAN UTAMA */}
        <div className="mb-8">
          <h3 className="text-sm font-black uppercase tracking-wider text-slate-800 border-b border-slate-200 pb-1.5 mb-4">
            I. Ringkasan Kinerja Keuangan
          </h3>
          
          <div className="grid grid-cols-3 gap-4 mb-6">
            <div className="p-4 border border-slate-300 rounded bg-slate-50/50">
              <p className="text-[9px] font-black uppercase tracking-wider text-slate-500">Total Pemasukan (IN)</p>
              <p className="text-lg font-extrabold text-emerald-800 font-mono mt-1">{formatRupiah(filteredStats.totalDebit)}</p>
              <p className="text-[9px] text-slate-400 mt-1 font-bold">Penerimaan dari Penjualan / Cafe</p>
            </div>
            <div className="p-4 border border-slate-300 rounded bg-slate-50/50">
              <p className="text-[9px] font-black uppercase tracking-wider text-slate-500">Total Pengeluaran (OUT)</p>
              <p className="text-lg font-extrabold text-rose-800 font-mono mt-1">{formatRupiah(filteredStats.totalKredit)}</p>
              <p className="text-[9px] text-slate-400 mt-1 font-bold">HPP, Gaji, Operasional, dll</p>
            </div>
            <div className="p-4 border border-slate-300 rounded bg-slate-50/50">
              <p className="text-[9px] font-black uppercase tracking-wider text-slate-500">Arus Kas Bersih (Profit)</p>
              <p className={`text-lg font-extrabold font-mono mt-1 ${filteredStats.saldo >= 0 ? 'text-emerald-800' : 'text-rose-800'}`}>
                {formatRupiah(filteredStats.saldo)}
              </p>
              <p className="text-[9px] text-slate-400 mt-1 font-bold">
                Status: <span className="font-extrabold uppercase tracking-wider">{filteredStats.saldo >= 0 ? 'SURPLUS' : 'DEFISIT'}</span>
              </p>
            </div>
          </div>

          <div className="grid grid-cols-4 gap-3">
            <div className="p-3 border border-slate-200 rounded text-center">
              <p className="text-[8px] font-black uppercase tracking-wider text-slate-400">Margin Laba Bersih</p>
              <p className="text-sm font-extrabold text-slate-800 mt-0.5">{cafeMetrics.netProfitMargin}%</p>
            </div>
            <div className="p-3 border border-slate-200 rounded text-center flex flex-col justify-between">
              <div>
                <p className="text-[8px] font-black uppercase tracking-wider text-slate-400">Rasio Bahan Baku (COGS)</p>
                <p className="text-sm font-extrabold text-slate-800 mt-0.5">{cafeMetrics.cogsRatio}%</p>
              </div>
              <div className="text-[7.5px] text-slate-500 font-bold border-t border-slate-200 pt-1 mt-1 space-y-0.5 text-left">
                <div className="flex justify-between"><span>🥤 Minuman:</span><span>{cafeMetrics.cogsDrinkRatio}%</span></div>
                <div className="flex justify-between"><span>🍔 Makanan:</span><span>{cafeMetrics.cogsFoodRatio}%</span></div>
                <div className="flex justify-between"><span>🍟 Snack:</span><span>{cafeMetrics.cogsSnackRatio}%</span></div>
              </div>
            </div>
            <div className="p-3 border border-slate-200 rounded text-center">
              <p className="text-[8px] font-black uppercase tracking-wider text-slate-400">Rasio Gaji Staff</p>
              <p className="text-sm font-extrabold text-slate-800 mt-0.5">{cafeMetrics.wagesRatio}%</p>
            </div>
            <div className="p-3 border border-slate-200 rounded text-center">
              <p className="text-[8px] font-black uppercase tracking-wider text-slate-400">Rasio Operasional</p>
              <p className="text-sm font-extrabold text-slate-800 mt-0.5">{cafeMetrics.operasionalRatio}%</p>
            </div>
          </div>

          {/* Kartu Ringkasan Estimasi Laba Bersih Bulanan (Automated Calculation) */}
          <div className="mt-4 p-5 bg-gradient-to-r from-slate-900 via-slate-800 to-indigo-950 print:bg-none print:bg-slate-50 text-white print:text-slate-900 rounded-2xl border border-slate-800 print:border-slate-300 shadow-sm space-y-4">
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 border-b border-slate-800/80 print:border-slate-300 pb-3">
              <div className="flex items-center space-x-3">
                <div className="p-2 bg-indigo-500/20 text-indigo-400 print:text-indigo-800 print:bg-indigo-100 rounded-xl border border-indigo-500/30 print:border-indigo-200">
                  <Calculator className="h-5 w-5" />
                </div>
                <div>
                  <h4 className="text-xs font-black uppercase tracking-wider text-white print:text-slate-900 flex items-center gap-2">
                    Kartu Ringkasan Estimasi Laba Bersih Bulanan
                    <span className="px-2 py-0.5 bg-emerald-500/20 print:bg-emerald-100 text-emerald-300 print:text-emerald-800 font-extrabold text-[9px] rounded-full uppercase tracking-wider border border-emerald-500/30 print:border-emerald-200">
                      Otomatis
                    </span>
                  </h4>
                  <p className="text-[10px] text-slate-400 print:text-slate-600 font-medium mt-0.5">
                    Kalkulasi Otomatis: Reducing Total Operasional (Fixed Cost) from Margin Laba Kotor
                  </p>
                </div>
              </div>
              <div className="text-[10px] font-mono text-emerald-300 print:text-emerald-800 bg-emerald-950/60 print:bg-emerald-50 px-3 py-1 rounded-lg border border-emerald-800/50 print:border-emerald-200 self-start sm:self-auto font-black">
                Formula: Laba Kotor - Fixed Cost = Laba Bersih
              </div>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-3 gap-3 text-xs">
              <div className="bg-slate-800/60 print:bg-white p-3.5 rounded-xl border border-slate-700/60 print:border-slate-200 space-y-1">
                <span className="text-[9px] font-black uppercase tracking-wider text-slate-400 print:text-slate-600 block">1. Total Margin Laba Kotor (GP)</span>
                <p className="font-mono text-lg font-black text-indigo-300 print:text-indigo-800">{formatRupiah(cafeMetrics.grossProfit)}</p>
                <div className="text-[9px] text-slate-400 print:text-slate-600 font-medium flex justify-between pt-1 border-t border-slate-700/50 print:border-slate-200">
                  <span>Gross Margin:</span>
                  <strong className="text-indigo-400 print:text-indigo-800">{cafeMetrics.grossProfitMargin}%</strong>
                </div>
              </div>

              <div className="bg-slate-800/60 print:bg-white p-3.5 rounded-xl border border-slate-700/60 print:border-slate-200 space-y-1">
                <span className="text-[9px] font-black uppercase tracking-wider text-slate-400 print:text-slate-600 block">2. Total Operasional (Fixed Cost)</span>
                <p className="font-mono text-lg font-black text-amber-300 print:text-amber-800">{formatRupiah(cafeMetrics.totalWages + cafeMetrics.totalOperasional)}</p>
                <div className="text-[9px] text-slate-400 print:text-slate-600 font-medium flex justify-between pt-1 border-t border-slate-700/50 print:border-slate-200">
                  <span>Gaji: {formatRupiah(cafeMetrics.totalWages)}</span>
                  <span>Operasional: {formatRupiah(cafeMetrics.totalOperasional)}</span>
                </div>
              </div>

              <div className={`p-3.5 rounded-xl border space-y-1 ${
                cafeMetrics.operatingProfit >= 0 ? 'bg-emerald-950/50 print:bg-emerald-50 border-emerald-500/40 print:border-emerald-300' : 'bg-rose-950/50 print:bg-rose-50 border-rose-500/40 print:border-rose-300'
              }`}>
                <span className="text-[9px] font-black uppercase tracking-wider text-slate-300 print:text-slate-700 block">3. Estimasi Laba Bersih (Net Profit)</span>
                <p className={`font-mono text-xl font-black ${
                  cafeMetrics.operatingProfit >= 0 ? 'text-emerald-400 print:text-emerald-800' : 'text-rose-400 print:text-rose-800'
                }`}>
                  {formatRupiah(cafeMetrics.operatingProfit)}
                </p>
                <div className="text-[9px] text-slate-300 print:text-slate-700 font-semibold flex justify-between pt-1 border-t border-slate-700/50 print:border-slate-200">
                  <span>Net Profit Margin (NPM):</span>
                  <strong className="text-emerald-300 print:text-emerald-800 font-mono">{cafeMetrics.netProfitMargin}%</strong>
                </div>
              </div>
            </div>
          </div>

          {/* Analisis Profitabilitas Detail & BEP */}
          <div className="mt-4 p-4 border border-indigo-200 rounded bg-indigo-50/20">
            <h4 className="text-xs font-black uppercase tracking-wider text-indigo-900 mb-2.5 flex items-center gap-1">
              <span>📊</span> Analisis Profitabilitas & Titik Impas (Break-Even Point)
            </h4>
            <div className="grid grid-cols-3 gap-4 text-xs">
              <div>
                <p className="text-[9px] font-black uppercase text-slate-500">Laba Kotor (Gross Profit)</p>
                <p className="font-mono font-bold text-slate-800 mt-0.5">{formatRupiah(cafeMetrics.grossProfit)}</p>
                <p className="text-[8px] text-slate-400 font-medium">Margin: <strong className="text-indigo-700">{cafeMetrics.grossProfitMargin}%</strong> (Standar: 60-70%)</p>
              </div>
              <div>
                <p className="text-[9px] font-black uppercase text-slate-500">Laba Operasional (EBITDA)</p>
                <p className="font-mono font-bold text-slate-800 mt-0.5">{formatRupiah(cafeMetrics.operatingProfit)}</p>
                <p className="text-[8px] text-slate-400 font-medium">Margin: <strong className="text-indigo-700">{cafeMetrics.operatingProfitMargin}%</strong> (Standar: 15-25%)</p>
              </div>
              <div>
                {(() => {
                  const fixedCost = cafeMetrics.totalWages + (cafeMetrics.totalOperasional * 0.6);
                  const gpRatio = cafeMetrics.grossProfitMargin / 100;
                  const bepSales = gpRatio > 0 ? fixedCost / gpRatio : 0;
                  return (
                    <>
                      <p className="text-[9px] font-black uppercase text-indigo-900">Target Omset BEP</p>
                      <p className="font-mono font-black text-indigo-900 mt-0.5">{formatRupiah(bepSales)}</p>
                      <p className="text-[8px] text-slate-500 font-semibold">
                        Status: {cafeMetrics.totalSales >= bepSales ? (
                          <span className="text-emerald-700 font-black uppercase tracking-wider">MENCAPAI BEP</span>
                        ) : (
                          <span className="text-rose-700 font-black uppercase tracking-wider">DI BAWAH BEP</span>
                        )}
                      </p>
                    </>
                  );
                })()}
              </div>
            </div>
          </div>
        </div>

        {/* TABEL 1: PENGELUARAN (PENGELUARAN 1 TERGABUNG & TERKONSOLIDASI) */}
        <div className="mb-8 page-break-inside-avoid">
          <div className="flex justify-between items-baseline border-b-2 border-slate-900 pb-1.5 mb-3">
            <div>
              <h3 className="text-sm font-black uppercase tracking-wider text-slate-900 flex items-center gap-2">
                <span>1. Tabel Pengeluaran</span>
                <span className="text-[10px] font-bold text-slate-500 normal-case">(Terkonsolidasi Pengeluaran 1)</span>
              </h3>
              <p className="text-[10px] text-slate-500 font-medium mt-0.5">
                Akumulasi seluruh biaya terbayar yang otomatis digabungkan berdasarkan kesamaan jenis Pengeluaran 1
              </p>
            </div>
            <div className="text-right">
              <span className="text-[11px] bg-rose-50 text-rose-800 font-mono font-black px-2.5 py-0.5 rounded border border-rose-200">
                Total: {formatRupiah(pdfPrintData.grandTotalPengeluaran)}
              </span>
            </div>
          </div>
          
          <table className="w-full text-xs text-left border-collapse border border-slate-300">
            <thead>
              <tr className="bg-slate-100 text-slate-800 font-bold uppercase tracking-wider border-b border-slate-300 text-[10px]">
                <th className="p-2 border border-slate-300 text-center w-[40px]">No</th>
                <th className="p-2 border border-slate-300">Pengeluaran 1</th>
                <th className="p-2 border border-slate-300 text-center w-[110px]">FREKUENSI</th>
                <th className="p-2 border border-slate-300 text-right w-[160px]">total pengeluaran</th>
                <th className="p-2 border border-slate-300 text-right w-[110px]">presentase</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {pdfPrintData.pengeluaranList.length === 0 ? (
                <tr>
                  <td colSpan={5} className="p-4 text-center text-slate-400 italic">
                    Tidak ada data pengeluaran (kredit) dalam filter periode ini.
                  </td>
                </tr>
              ) : (
                pdfPrintData.pengeluaranList.map((item, idx) => (
                  <tr key={idx} className={idx % 2 === 0 ? 'bg-white' : 'bg-slate-50/60'}>
                    <td className="p-2 border border-slate-300 text-center text-slate-500 font-semibold">{idx + 1}</td>
                    <td className="p-2 border border-slate-300">
                      <div className="font-bold text-slate-900 uppercase">
                        {item.nama}
                      </div>
                      {renderPdfDateAndNotes(item, false)}
                    </td>
                    <td className="p-2 border border-slate-300 text-center font-mono text-slate-700 font-semibold">
                      {item.frekuensi}
                    </td>
                    <td className="p-2 border border-slate-300 text-right font-mono font-bold text-rose-700">
                      {formatRupiah(item.total)}
                    </td>
                    <td className="p-2 border border-slate-300 text-right font-mono font-bold text-slate-700">
                      {item.presentase}%
                    </td>
                  </tr>
                ))
              )}
            </tbody>
            {pdfPrintData.pengeluaranList.length > 0 && (
              <tfoot>
                <tr className="bg-slate-200 font-black border-t-2 border-slate-400 text-slate-900">
                  <td colSpan={2} className="p-2 border border-slate-300 uppercase tracking-wider text-right font-black">
                    Total Pengeluaran:
                  </td>
                  <td className="p-2 border border-slate-300 text-center font-mono font-black">
                    {pdfPrintData.totalFrekuensiPengeluaran}
                  </td>
                  <td className="p-2 border border-slate-300 text-right font-mono text-rose-800 text-sm font-black">
                    {formatRupiah(pdfPrintData.grandTotalPengeluaran)}
                  </td>
                  <td className="p-2 border border-slate-300 text-right font-mono font-black">
                    100.0%
                  </td>
                </tr>
              </tfoot>
            )}
          </table>
        </div>

        {/* TABEL 2: PEMASUKAN */}
        <div className="mb-8 page-break-inside-avoid">
          <div className="flex justify-between items-baseline border-b-2 border-slate-900 pb-1.5 mb-3">
            <div>
              <h3 className="text-sm font-black uppercase tracking-wider text-slate-900 flex items-center gap-2">
                <span>2. Tabel Pemasukan</span>
                <span className="text-[10px] font-bold text-slate-500 normal-case">(Terkonsolidasi Sumber Pemasukan)</span>
              </h3>
              <p className="text-[10px] text-slate-500 font-medium mt-0.5">
                Akumulasi seluruh penerimaan kas masuk yang otomatis digabungkan berdasarkan jenis transaksi
              </p>
            </div>
            <div className="text-right">
              <span className="text-[11px] bg-emerald-50 text-emerald-800 font-mono font-black px-2.5 py-0.5 rounded border border-emerald-200">
                Total: {formatRupiah(pdfPrintData.grandTotalPemasukan)}
              </span>
            </div>
          </div>
          
          <table className="w-full text-xs text-left border-collapse border border-slate-300">
            <thead>
              <tr className="bg-slate-100 text-slate-800 font-bold uppercase tracking-wider border-b border-slate-300 text-[10px]">
                <th className="p-2 border border-slate-300 text-center w-[40px]">No</th>
                <th className="p-2 border border-slate-300">Pengeluaran 1</th>
                <th className="p-2 border border-slate-300 text-center w-[110px]">FREKUENSI</th>
                <th className="p-2 border border-slate-300 text-right w-[160px]">total pemasukan</th>
                <th className="p-2 border border-slate-300 text-right w-[110px]">presentase</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {pdfPrintData.pemasukanList.length === 0 ? (
                <tr>
                  <td colSpan={5} className="p-4 text-center text-slate-400 italic">
                    Tidak ada data pemasukan (debit) dalam filter periode ini.
                  </td>
                </tr>
              ) : (
                pdfPrintData.pemasukanList.map((item, idx) => (
                  <tr key={idx} className={idx % 2 === 0 ? 'bg-white' : 'bg-slate-50/60'}>
                    <td className="p-2 border border-slate-300 text-center text-slate-500 font-semibold">{idx + 1}</td>
                    <td className="p-2 border border-slate-300">
                      <div className="font-bold text-slate-900 uppercase">
                        {item.nama}
                      </div>
                      {renderPdfDateAndNotes(item, false)}
                    </td>
                    <td className="p-2 border border-slate-300 text-center font-mono text-slate-700 font-semibold">
                      {item.frekuensi}
                    </td>
                    <td className="p-2 border border-slate-300 text-right font-mono font-bold text-emerald-700">
                      {formatRupiah(item.total)}
                    </td>
                    <td className="p-2 border border-slate-300 text-right font-mono font-bold text-slate-700">
                      {item.presentase}%
                    </td>
                  </tr>
                ))
              )}
            </tbody>
            {pdfPrintData.pemasukanList.length > 0 && (
              <tfoot>
                <tr className="bg-slate-200 font-black border-t-2 border-slate-400 text-slate-900">
                  <td colSpan={2} className="p-2 border border-slate-300 uppercase tracking-wider text-right font-black">
                    Total Pemasukan:
                  </td>
                  <td className="p-2 border border-slate-300 text-center font-mono font-black">
                    {pdfPrintData.totalFrekuensiPemasukan}
                  </td>
                  <td className="p-2 border border-slate-300 text-right font-mono text-emerald-800 text-sm font-black">
                    {formatRupiah(pdfPrintData.grandTotalPemasukan)}
                  </td>
                  <td className="p-2 border border-slate-300 text-right font-mono font-black">
                    100.0%
                  </td>
                </tr>
              </tfoot>
            )}
          </table>
        </div>

        {/* TABEL 3: RINCIAN ALOKASI BEBAN BERDASARKAN RASIO BISNIS KAFE & REKAPITULASI NETT PROFIT */}
        <div className="mb-8 page-break-inside-avoid">
          <div className="flex justify-between items-baseline border-b-2 border-slate-900 pb-1.5 mb-3">
            <div>
              <h3 className="text-sm font-black uppercase tracking-wider text-slate-900 flex items-center gap-2">
                <span>3. Tabel Rincian Beban Berdasarkan Rasio Bisnis & Nett Profit</span>
                <span className="text-[10px] font-bold text-slate-500 normal-case">(Sub HPP, Gaji & Staff, Operasional, serta Nett Profit)</span>
              </h3>
              <p className="text-[10px] text-slate-500 font-medium mt-0.5">
                Pengelompokan analitis seluruh biaya terbayar ke dalam 3 pilar beban operasional kafe beserta kalkulasi laba bersih final
              </p>
            </div>
            <div className="text-right">
              <span className={`text-[11px] font-mono font-black px-2.5 py-0.5 rounded border ${
                pdfRatioBreakdown.netProfit >= 0
                  ? 'bg-emerald-50 text-emerald-800 border-emerald-200'
                  : 'bg-rose-50 text-rose-800 border-rose-200'
              }`}>
                Nett Profit: {formatRupiah(pdfRatioBreakdown.netProfit)} ({pdfRatioBreakdown.netProfitMargin}%)
              </span>
            </div>
          </div>

          <table className="w-full text-xs text-left border-collapse border border-slate-300">
            <thead>
              <tr className="bg-slate-100 text-slate-800 font-bold uppercase tracking-wider border-b border-slate-300 text-[10px]">
                <th className="p-2 border border-slate-300 text-center w-[40px]">No</th>
                <th className="p-2 border border-slate-300">Rincian Pengeluaran 1</th>
                <th className="p-2 border border-slate-300 text-center w-[100px]">FREKUENSI</th>
                <th className="p-2 border border-slate-300 text-right w-[150px]">TOTAL PENGELUARAN</th>
                <th className="p-2 border border-slate-300 text-right w-[120px]">RASIO THD OMSET</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {/* SUB A: HPP / BIAYA BAHAN BAKU (COGS) */}
              <tr className="bg-amber-500/15 border-y-2 border-amber-600/40 text-amber-950 font-black">
                <td colSpan={5} className="p-2.5">
                  <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-1">
                    <div className="flex items-center space-x-2">
                      <span className="px-1.5 py-0.5 bg-amber-600 text-white rounded text-[10px] font-black">A</span>
                      <span className="text-xs uppercase tracking-wider font-black text-amber-950">
                        SUB {ratioConfig.labelCogs || 'HPP (HARGA POKOK PENJUALAN / BAHAN BAKU COGS)'}
                      </span>
                    </div>
                    <div className="flex items-center space-x-2 text-[10px] font-bold">
                      <span className="bg-amber-100 text-amber-900 px-2 py-0.5 rounded border border-amber-300">
                        Target: &lt;{targetCogsPct}%
                      </span>
                      <span className="font-mono text-slate-700">
                        Realisasi: <strong className="text-amber-900">{pdfRatioBreakdown.hppRatio}%</strong>
                      </span>
                    </div>
                  </div>
                </td>
              </tr>
              {pdfRatioBreakdown.hppList.length === 0 ? (
                <tr>
                  <td colSpan={5} className="p-3 text-center text-slate-400 italic">
                    Tidak ada transaksi kategori HPP pada periode ini.
                  </td>
                </tr>
              ) : (
                pdfRatioBreakdown.hppList.map((item, idx) => {
                  const itemRatio = pdfRatioBreakdown.totalOmset > 0 
                    ? ((item.total / pdfRatioBreakdown.totalOmset) * 100).toFixed(1)
                    : '0.0';
                  return (
                    <tr key={`hpp-${idx}`} className={idx % 2 === 0 ? 'bg-white' : 'bg-amber-50/20'}>
                      <td className="p-2 border border-slate-300 text-center text-slate-500 font-semibold">{idx + 1}</td>
                      <td className="p-2 border border-slate-300">
                        <div className="font-bold text-slate-900 uppercase">
                          {item.nama}
                        </div>
                        {renderPdfDateAndNotes(item, false)}
                      </td>
                      <td className="p-2 border border-slate-300 text-center font-mono text-slate-700 font-semibold">
                        {item.frekuensi}
                      </td>
                      <td className="p-2 border border-slate-300 text-right font-mono font-bold text-amber-900">
                        {formatRupiah(item.total)}
                      </td>
                      <td className="p-2 border border-slate-300 text-right font-mono font-bold text-slate-700">
                        {itemRatio}%
                      </td>
                    </tr>
                  );
                })
              )}
              {/* SUBTOTAL HPP */}
              <tr className="bg-amber-100/70 font-black border-t-2 border-amber-400 text-amber-950">
                <td colSpan={2} className="p-2 border border-slate-300 uppercase tracking-wider text-right font-black">
                  Subtotal HPP (Bahan Baku):
                </td>
                <td className="p-2 border border-slate-300 text-center font-mono font-black">
                  {pdfRatioBreakdown.freqHpp}
                </td>
                <td className="p-2 border border-slate-300 text-right font-mono text-amber-900 font-black text-xs">
                  {formatRupiah(pdfRatioBreakdown.totalHpp)}
                </td>
                <td className="p-2 border border-slate-300 text-right font-mono font-black text-amber-900 text-xs">
                  {pdfRatioBreakdown.hppRatio}%
                </td>
              </tr>

              {/* SUB B: BEBAN GAJI & STAFF (LABOR COST) */}
              <tr className="bg-indigo-500/15 border-y-2 border-indigo-600/40 text-indigo-950 font-black">
                <td colSpan={5} className="p-2.5">
                  <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-1">
                    <div className="flex items-center space-x-2">
                      <span className="px-1.5 py-0.5 bg-indigo-600 text-white rounded text-[10px] font-black">B</span>
                      <span className="text-xs uppercase tracking-wider font-black text-indigo-950">
                        SUB {ratioConfig.labelWages || 'RASIO GAJI DAN STAFF (LABOR COST & BARISTA)'}
                      </span>
                    </div>
                    <div className="flex items-center space-x-2 text-[10px] font-bold">
                      <span className="bg-indigo-100 text-indigo-900 px-2 py-0.5 rounded border border-indigo-300">
                        Target: &le;{targetWagesPct}%
                      </span>
                      <span className="font-mono text-slate-700">
                        Realisasi: <strong className="text-indigo-900">{pdfRatioBreakdown.wagesRatio}%</strong>
                      </span>
                    </div>
                  </div>
                </td>
              </tr>
              {pdfRatioBreakdown.wagesList.length === 0 ? (
                <tr>
                  <td colSpan={5} className="p-3 text-center text-slate-400 italic">
                    Tidak ada transaksi kategori Gaji & Staff pada periode ini.
                  </td>
                </tr>
              ) : (
                pdfRatioBreakdown.wagesList.map((item, idx) => {
                  const itemRatio = pdfRatioBreakdown.totalOmset > 0 
                    ? ((item.total / pdfRatioBreakdown.totalOmset) * 100).toFixed(1)
                    : '0.0';
                  return (
                    <tr key={`wages-${idx}`} className={idx % 2 === 0 ? 'bg-white' : 'bg-indigo-50/20'}>
                      <td className="p-2 border border-slate-300 text-center text-slate-500 font-semibold">{idx + 1}</td>
                      <td className="p-2 border border-slate-300">
                        <div className="font-bold text-slate-900 uppercase">
                          {item.nama}
                        </div>
                        {renderPdfDateAndNotes(item, false)}
                      </td>
                      <td className="p-2 border border-slate-300 text-center font-mono text-slate-700 font-semibold">
                        {item.frekuensi}
                      </td>
                      <td className="p-2 border border-slate-300 text-right font-mono font-bold text-indigo-900">
                        {formatRupiah(item.total)}
                      </td>
                      <td className="p-2 border border-slate-300 text-right font-mono font-bold text-slate-700">
                        {itemRatio}%
                      </td>
                    </tr>
                  );
                })
              )}
              {/* SUBTOTAL GAJI & STAFF */}
              <tr className="bg-indigo-100/70 font-black border-t-2 border-indigo-400 text-indigo-950">
                <td colSpan={2} className="p-2 border border-slate-300 uppercase tracking-wider text-right font-black">
                  Subtotal Beban Gaji & Staff:
                </td>
                <td className="p-2 border border-slate-300 text-center font-mono font-black">
                  {pdfRatioBreakdown.freqWages}
                </td>
                <td className="p-2 border border-slate-300 text-right font-mono text-indigo-900 font-black text-xs">
                  {formatRupiah(pdfRatioBreakdown.totalWages)}
                </td>
                <td className="p-2 border border-slate-300 text-right font-mono font-black text-indigo-900 text-xs">
                  {pdfRatioBreakdown.wagesRatio}%
                </td>
              </tr>

              {/* SUB C: BIAYA OPERASIONAL (OPEX) */}
              <tr className="bg-rose-500/15 border-y-2 border-rose-600/40 text-rose-950 font-black">
                <td colSpan={5} className="p-2.5">
                  <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-1">
                    <div className="flex items-center space-x-2">
                      <span className="px-1.5 py-0.5 bg-rose-600 text-white rounded text-[10px] font-black">C</span>
                      <span className="text-xs uppercase tracking-wider font-black text-rose-950">
                        SUB {ratioConfig.labelOperasional || 'BIAYA OPERASIONAL, SEWA & UTILITAS (OPEX)'}
                      </span>
                    </div>
                    <div className="flex items-center space-x-2 text-[10px] font-bold">
                      <span className="bg-rose-100 text-rose-900 px-2 py-0.5 rounded border border-rose-300">
                        Target: &lt;{targetOperasionalPct}%
                      </span>
                      <span className="font-mono text-slate-700">
                        Realisasi: <strong className="text-rose-900">{pdfRatioBreakdown.operasionalRatio}%</strong>
                      </span>
                    </div>
                  </div>
                </td>
              </tr>
              {pdfRatioBreakdown.operasionalList.length === 0 ? (
                <tr>
                  <td colSpan={5} className="p-3 text-center text-slate-400 italic">
                    Tidak ada transaksi kategori Operasional pada periode ini.
                  </td>
                </tr>
              ) : (
                pdfRatioBreakdown.operasionalList.map((item, idx) => {
                  const itemRatio = pdfRatioBreakdown.totalOmset > 0 
                    ? ((item.total / pdfRatioBreakdown.totalOmset) * 100).toFixed(1)
                    : '0.0';
                  return (
                    <tr key={`opex-${idx}`} className={idx % 2 === 0 ? 'bg-white' : 'bg-rose-50/20'}>
                      <td className="p-2 border border-slate-300 text-center text-slate-500 font-semibold">{idx + 1}</td>
                      <td className="p-2 border border-slate-300">
                        <div className="font-bold text-slate-900 uppercase">
                          {item.nama}
                        </div>
                        {renderPdfDateAndNotes(item, false)}
                      </td>
                      <td className="p-2 border border-slate-300 text-center font-mono text-slate-700 font-semibold">
                        {item.frekuensi}
                      </td>
                      <td className="p-2 border border-slate-300 text-right font-mono font-bold text-rose-800">
                        {formatRupiah(item.total)}
                      </td>
                      <td className="p-2 border border-slate-300 text-right font-mono font-bold text-slate-700">
                        {itemRatio}%
                      </td>
                    </tr>
                  );
                })
              )}
              {/* SUBTOTAL OPERASIONAL */}
              <tr className="bg-rose-100/70 font-black border-t-2 border-rose-400 text-rose-950">
                <td colSpan={2} className="p-2 border border-slate-300 uppercase tracking-wider text-right font-black">
                  Subtotal Biaya Operasional:
                </td>
                <td className="p-2 border border-slate-300 text-center font-mono font-black">
                  {pdfRatioBreakdown.freqOperasional}
                </td>
                <td className="p-2 border border-slate-300 text-right font-mono text-rose-900 font-black text-xs">
                  {formatRupiah(pdfRatioBreakdown.totalOperasional)}
                </td>
                <td className="p-2 border border-slate-300 text-right font-mono font-black text-rose-900 text-xs">
                  {pdfRatioBreakdown.operasionalRatio}%
                </td>
              </tr>

              {/* CUSTOM RATIO SECTIONS (D, E, ...) */}
              {pdfRatioBreakdown.customSections.map((cs, csIdx) => {
                const sectionLetter = String.fromCharCode(68 + csIdx);
                return (
                  <React.Fragment key={cs.id}>
                    <tr className="bg-teal-500/15 border-y-2 border-teal-600/40 text-teal-950 font-black">
                      <td colSpan={5} className="p-2.5">
                        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-1">
                          <div className="flex items-center space-x-2">
                            <span className="px-1.5 py-0.5 bg-teal-600 text-white rounded text-[10px] font-black">{sectionLetter}</span>
                            <span className="text-xs uppercase tracking-wider font-black text-teal-950">
                              SUB {cs.name}
                            </span>
                          </div>
                          <div className="flex items-center space-x-2 text-[10px] font-bold">
                            <span className="bg-teal-100 text-teal-900 px-2 py-0.5 rounded border border-teal-300">
                              Target: {cs.comparison === 'min' ? '>' : '<'}{cs.targetPct}%
                            </span>
                            <span className="font-mono text-slate-700">
                              Realisasi: <strong className="text-teal-900">{cs.ratio}%</strong>
                            </span>
                          </div>
                        </div>
                      </td>
                    </tr>
                    {cs.list.length === 0 ? (
                      <tr>
                        <td colSpan={5} className="p-3 text-center text-slate-400 italic">
                          Tidak ada transaksi kategori {cs.name} pada periode ini.
                        </td>
                      </tr>
                    ) : (
                      cs.list.map((item, idx) => {
                        const itemRatio = pdfRatioBreakdown.totalOmset > 0
                          ? ((item.total / pdfRatioBreakdown.totalOmset) * 100).toFixed(1)
                          : '0.0';
                        return (
                          <tr key={`custom-${cs.id}-${idx}`} className="bg-white hover:bg-teal-50/20">
                            <td className="p-2 border border-slate-300 text-center text-slate-500 font-medium">{idx + 1}</td>
                            <td className="p-2 border border-slate-300">
                              <div className="font-bold text-slate-900">{item.nama}</div>
                              {item.keterangan && item.keterangan !== '-' && (
                                <div className="text-[9.5px] text-slate-500 mt-0.5">{item.keterangan}</div>
                              )}
                            </td>
                            <td className="p-2 border border-slate-300 text-center font-mono text-slate-600">{item.frekuensi}</td>
                            <td className="p-2 border border-slate-300 text-right font-mono font-bold text-teal-900">
                              {formatRupiah(item.total)}
                            </td>
                            <td className="p-2 border border-slate-300 text-right font-mono font-bold text-teal-800">
                              {itemRatio}%
                            </td>
                          </tr>
                        );
                      })
                    )}
                    <tr className="bg-teal-50 font-black text-teal-950 border-t border-teal-300">
                      <td colSpan={2} className="p-2 border border-slate-300 text-right uppercase text-[10px] tracking-wider">
                        SUBTOTAL {cs.name}:
                      </td>
                      <td className="p-2 border border-slate-300 text-center font-mono text-xs">{cs.freq}</td>
                      <td className="p-2 border border-slate-300 text-right font-mono text-xs">{formatRupiah(cs.total)}</td>
                      <td className="p-2 border border-slate-300 text-right font-mono text-xs">{cs.ratio}%</td>
                    </tr>
                  </React.Fragment>
                );
              })}

              {/* SUB REKAPITULASI NETT PROFIT */}
              <tr className="bg-emerald-500/20 border-y-2 border-emerald-600/50 text-emerald-950 font-black">
                <td colSpan={5} className="p-2.5">
                  <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-1">
                    <div className="flex items-center space-x-2">
                      <span className="px-1.5 py-0.5 bg-emerald-700 text-white rounded text-[10px] font-black">
                        {String.fromCharCode(68 + pdfRatioBreakdown.customSections.length)}
                      </span>
                      <span className="text-xs uppercase tracking-wider font-black text-emerald-950">
                        SUB REKAPITULASI {ratioConfig.labelNetProfit || 'NETT PROFIT (LABA BERSIH & MARGIN AKHIR)'}
                      </span>
                    </div>
                    <div className="flex items-center space-x-2 text-[10px] font-bold">
                      <span className="bg-emerald-100 text-emerald-900 px-2 py-0.5 rounded border border-emerald-300">
                        Target: &gt;{targetNetProfitPct}%
                      </span>
                      <span className="font-mono text-slate-700">
                        Realisasi: <strong className="text-emerald-900">{pdfRatioBreakdown.netProfitMargin}%</strong>
                      </span>
                    </div>
                  </div>
                </td>
              </tr>
              {/* 1. Omset */}
              <tr className="bg-slate-50/60 font-semibold">
                <td className="p-2 border border-slate-300 text-center text-slate-500 font-bold">1</td>
                <td className="p-2 border border-slate-300 font-bold text-slate-900">
                  Total Pemasukan / Omset Cafe (IN)
                </td>
                <td className="p-2 border border-slate-300 text-center font-mono">
                  {pdfPrintData.totalFrekuensiPemasukan}
                </td>
                <td className="p-2 border border-slate-300 text-right font-mono font-bold text-emerald-700">
                  {formatRupiah(pdfRatioBreakdown.totalOmset)}
                </td>
                <td className="p-2 border border-slate-300 text-right font-mono font-bold text-emerald-700">
                  100.0%
                </td>
              </tr>
              {/* 2. Dikurangi HPP */}
              <tr className="bg-white font-medium text-slate-700">
                <td className="p-2 border border-slate-300 text-center text-slate-400">2</td>
                <td className="p-2 border border-slate-300 text-amber-900 font-semibold">
                  (-) Beban HPP (Bahan Baku / COGS)
                </td>
                <td className="p-2 border border-slate-300 text-center font-mono">
                  {pdfRatioBreakdown.freqHpp}
                </td>
                <td className="p-2 border border-slate-300 text-right font-mono font-bold text-amber-900">
                  - {formatRupiah(pdfRatioBreakdown.totalHpp)}
                </td>
                <td className="p-2 border border-slate-300 text-right font-mono font-bold text-amber-900">
                  - {pdfRatioBreakdown.hppRatio}%
                </td>
              </tr>
              {/* 3. Laba Kotor */}
              <tr className="bg-indigo-50/40 font-bold text-indigo-950">
                <td className="p-2 border border-slate-300 text-center text-indigo-700 font-black">=</td>
                <td className="p-2 border border-slate-300 uppercase tracking-wide">
                  (=) Laba Kotor (Gross Profit / Margin Kontribusi)
                </td>
                <td className="p-2 border border-slate-300 text-center font-mono">-</td>
                <td className="p-2 border border-slate-300 text-right font-mono font-black text-indigo-900">
                  {formatRupiah(pdfRatioBreakdown.grossProfit)}
                </td>
                <td className="p-2 border border-slate-300 text-right font-mono font-black text-indigo-900">
                  {pdfRatioBreakdown.grossProfitMargin}%
                </td>
              </tr>
              {/* 4. Dikurangi Gaji */}
              <tr className="bg-white font-medium text-slate-700">
                <td className="p-2 border border-slate-300 text-center text-slate-400">3</td>
                <td className="p-2 border border-slate-300 text-indigo-900 font-semibold">
                  (-) {ratioConfig.labelWages || 'Beban Gaji & Staff (Labor Cost)'}
                </td>
                <td className="p-2 border border-slate-300 text-center font-mono">
                  {pdfRatioBreakdown.freqWages}
                </td>
                <td className="p-2 border border-slate-300 text-right font-mono font-bold text-indigo-900">
                  - {formatRupiah(pdfRatioBreakdown.totalWages)}
                </td>
                <td className="p-2 border border-slate-300 text-right font-mono font-bold text-indigo-900">
                  - {pdfRatioBreakdown.wagesRatio}%
                </td>
              </tr>
              {/* 5. Dikurangi Operasional */}
              <tr className="bg-white font-medium text-slate-700">
                <td className="p-2 border border-slate-300 text-center text-slate-400">4</td>
                <td className="p-2 border border-slate-300 text-rose-900 font-semibold">
                  (-) {ratioConfig.labelOperasional || 'Biaya Operasional, Sewa & Utilitas (Opex)'}
                </td>
                <td className="p-2 border border-slate-300 text-center font-mono">
                  {pdfRatioBreakdown.freqOperasional}
                </td>
                <td className="p-2 border border-slate-300 text-right font-mono font-bold text-rose-900">
                  - {formatRupiah(pdfRatioBreakdown.totalOperasional)}
                </td>
                <td className="p-2 border border-slate-300 text-right font-mono font-bold text-rose-900">
                  - {pdfRatioBreakdown.operasionalRatio}%
                </td>
              </tr>
              {/* Custom Ratios Deductions */}
              {pdfRatioBreakdown.customSections.map((cs, idx) => (
                <tr key={`deduct-${cs.id}`} className="bg-white font-medium text-slate-700">
                  <td className="p-2 border border-slate-300 text-center text-slate-400">{5 + idx}</td>
                  <td className="p-2 border border-slate-300 text-teal-900 font-semibold">
                    (-) {cs.name}
                  </td>
                  <td className="p-2 border border-slate-300 text-center font-mono">
                    {cs.freq}
                  </td>
                  <td className="p-2 border border-slate-300 text-right font-mono font-bold text-teal-900">
                    - {formatRupiah(cs.total)}
                  </td>
                  <td className="p-2 border border-slate-300 text-right font-mono font-bold text-teal-900">
                    - {cs.ratio}%
                  </td>
                </tr>
              ))}
              {/* 6. NETT PROFIT FINAL */}
              <tr className={`border-t-2 border-b-2 font-black ${
                pdfRatioBreakdown.netProfit >= 0 
                  ? 'bg-emerald-100/90 text-emerald-950 border-emerald-500' 
                  : 'bg-rose-100/90 text-rose-950 border-rose-500'
              }`}>
                <td colSpan={2} className="p-3 border border-slate-300 uppercase tracking-wider text-right font-black">
                  <div className="flex items-center justify-between">
                    <span className={`text-[10px] px-2.5 py-0.5 rounded-full font-black uppercase tracking-wider ${
                      pdfRatioBreakdown.netProfit >= 0 
                        ? 'bg-emerald-700 text-white' 
                        : 'bg-rose-700 text-white'
                    }`}>
                      {pdfRatioBreakdown.netProfit >= 0 ? '✓ SURPLUS (PROFIT)' : '⚠️ DEFISIT (RUGI)'}
                    </span>
                    <span className="text-xs sm:text-sm">(=) Estimasi Laba Bersih (NETT PROFIT):</span>
                  </div>
                </td>
                <td className="p-3 border border-slate-300 text-center font-mono font-black text-xs">
                  {pdfPrintData.totalFrekuensiPengeluaran}
                </td>
                <td className="p-3 border border-slate-300 text-right font-mono font-black text-sm sm:text-base">
                  {formatRupiah(pdfRatioBreakdown.netProfit)}
                </td>
                <td className="p-3 border border-slate-300 text-right font-mono font-black text-sm sm:text-base">
                  {pdfRatioBreakdown.netProfitMargin}%
                </td>
              </tr>
            </tbody>
          </table>
        </div>

        {/* TABEL PENGELUARAN BELUM TERBAYAR (JIKA TOTAL 0) */}
        {pdfPrintData.unpaidList.length > 0 && (
          <div className="mb-8 page-break-inside-avoid">
            <div className="flex justify-between items-baseline border-b-2 border-amber-600 pb-1.5 mb-3">
              <div>
                <h3 className="text-sm font-black uppercase tracking-wider text-amber-900 flex items-center gap-2">
                  <span>4. Tabel Pengeluaran Belum Terbayar</span>
                  <span className="text-[10px] bg-amber-100 text-amber-900 px-2 py-0.5 rounded font-black border border-amber-300 uppercase">
                    Jumlah Total Rp 0 / Pending
                  </span>
                </h3>
                <p className="text-[10px] text-amber-800 font-medium mt-0.5">
                  Daftar transaksi pengeluaran tercatat yang belum memiliki nominal pembayaran / belum terbayar
                </p>
              </div>
              <div className="text-right">
                <span className="text-[10px] font-mono font-black text-amber-900 bg-amber-50 px-2 py-0.5 rounded border border-amber-200">
                  {pdfPrintData.unpaidList.length} Item Belum Terbayar
                </span>
              </div>
            </div>
            
            <table className="w-full text-xs text-left border-collapse border border-amber-300">
              <thead>
                <tr className="bg-amber-100/70 text-amber-950 font-bold uppercase tracking-wider border-b border-amber-300 text-[10px]">
                  <th className="p-2 border border-amber-300 text-center w-[40px]">No</th>
                  <th className="p-2 border border-amber-300">Pengeluaran 1</th>
                  <th className="p-2 border border-amber-300 text-center w-[110px]">FREKUENSI</th>
                  <th className="p-2 border border-amber-300 text-right w-[160px]">total pengeluaran</th>
                  <th className="p-2 border border-amber-300 text-right w-[110px]">presentase</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-amber-200">
                {pdfPrintData.unpaidList.map((item, idx) => (
                  <tr key={idx} className={idx % 2 === 0 ? 'bg-white' : 'bg-amber-50/40'}>
                    <td className="p-2 border border-amber-300 text-center text-slate-500 font-semibold">{idx + 1}</td>
                    <td className="p-2 border border-amber-300">
                      <div className="font-bold text-slate-900 uppercase">
                        {item.nama}
                      </div>
                      {renderPdfDateAndNotes(item, true)}
                    </td>
                    <td className="p-2 border border-amber-300 text-center font-mono text-slate-700 font-semibold">
                      {item.frekuensi}
                    </td>
                    <td className="p-2 border border-amber-300 text-right font-mono font-bold text-amber-700">
                      Rp 0
                    </td>
                    <td className="p-2 border border-amber-300 text-right font-mono font-bold text-amber-800">
                      0.0% <span className="text-[9px] font-sans font-semibold text-amber-700 block uppercase">(Belum Terbayar)</span>
                    </td>
                  </tr>
                ))}
              </tbody>
              <tfoot>
                <tr className="bg-amber-100/80 font-black border-t-2 border-amber-400 text-amber-950">
                  <td colSpan={2} className="p-2 border border-amber-300 uppercase tracking-wider text-right font-black">
                    Total Pengeluaran Belum Terbayar:
                  </td>
                  <td className="p-2 border border-amber-300 text-center font-mono font-black">
                    {pdfPrintData.totalFrekuensiUnpaid}
                  </td>
                  <td className="p-2 border border-amber-300 text-right font-mono text-amber-800 text-sm font-black">
                    Rp 0
                  </td>
                  <td className="p-2 border border-amber-300 text-right font-mono font-black">
                    0.0%
                  </td>
                </tr>
              </tfoot>
            </table>
          </div>
        )}

        {/* REKAPITULASI AKHIR: TOTAL JUMLAH PENGELUARAN SESUAI PENGELUARAN 1 (PENGELOMPOKAN & PENGGABUNGAN) */}
        <div className="mb-8 p-5 bg-slate-50 rounded-xl border-2 border-slate-300 page-break-inside-avoid">
          <div className="border-b border-slate-300 pb-3 mb-4 flex flex-col sm:flex-row sm:items-center justify-between gap-2">
            <div>
              <h4 className="text-sm font-black uppercase tracking-wider text-slate-900 flex items-center gap-2">
                <span>📋</span> 5. Rekapitulasi Akhir Total Pengeluaran Sesuai Pengeluaran 1
              </h4>
              <p className="text-[10px] text-slate-600 font-medium mt-0.5">
                Pengelompokan dan penggabungan menyeluruh seluruh jenis Pengeluaran 1 beserta akumulasi biaya final
              </p>
            </div>
            <div className="text-right">
              <span className="text-[9px] font-black uppercase text-slate-500 block">Total Pengeluaran Terbayar</span>
              <span className="text-lg font-black text-rose-700 font-mono">
                {formatRupiah(pdfPrintData.grandTotalPengeluaran)}
              </span>
            </div>
          </div>

          <div className="grid grid-cols-1 md:grid-cols-2 gap-3 text-xs mb-4">
            <div className="bg-white p-3 rounded-lg border border-slate-200">
              <span className="text-[9px] font-black uppercase tracking-wider text-slate-500 block">
                Ringkasan Penggabungan Pengeluaran 1
              </span>
              <div className="mt-1.5 space-y-1 font-mono text-[11px]">
                <div className="flex justify-between text-slate-700">
                  <span>Jumlah Jenis Pengeluaran Terbayar:</span>
                  <strong className="text-slate-900">{pdfPrintData.pengeluaranList.length} Jenis</strong>
                </div>
                <div className="flex justify-between text-slate-700">
                  <span>Total Frekuensi Transaksi Terbayar:</span>
                  <strong className="text-slate-900">{pdfPrintData.totalFrekuensiPengeluaran} Transaksi</strong>
                </div>
                {pdfPrintData.unpaidList.length > 0 && (
                  <div className="flex justify-between text-amber-800 border-t border-slate-100 pt-1 mt-1">
                    <span>Pengeluaran Belum Terbayar (Rp 0):</span>
                    <strong>{pdfPrintData.unpaidList.length} Jenis ({pdfPrintData.totalFrekuensiUnpaid} Transaksi)</strong>
                  </div>
                )}
              </div>
            </div>

            <div className="bg-white p-3 rounded-lg border border-slate-200">
              <span className="text-[9px] font-black uppercase tracking-wider text-slate-500 block">
                Top 3 Pengeluaran Terbesar
              </span>
              <div className="mt-1.5 space-y-1 text-[11px]">
                {pdfPrintData.pengeluaranList.slice(0, 3).map((item, i) => (
                  <div key={i} className="flex justify-between items-center">
                    <span className="text-slate-700 font-bold truncate max-w-[180px]">{i + 1}. {item.nama}</span>
                    <span className="font-mono font-black text-rose-700">{formatRupiah(item.total)} ({item.presentase}%)</span>
                  </div>
                ))}
                {pdfPrintData.pengeluaranList.length === 0 && (
                  <span className="text-slate-400 italic text-[10px]">Tidak ada data pengeluaran</span>
                )}
              </div>
            </div>
          </div>

          <div className="text-[10px] text-slate-600 bg-white p-2.5 rounded-lg border border-slate-200 flex justify-between items-center">
            <span><strong>Status Verifikasi Data:</strong> Seluruh item Pengeluaran 1 telah terverifikasi dan digabungkan secara otomatis.</span>
            <span className="font-mono font-bold text-slate-800">100.0% Terkonsolidasi</span>
          </div>
        </div>

        {/* BAGIAN 5: ANALISIS AI KONDISI KEUANGAN & REKOMENDASI TAKTIS */}
        <div className="mb-8 p-5 bg-indigo-50/40 rounded-xl border-2 border-indigo-200 page-break-inside-avoid">
          <div className="flex flex-col sm:flex-row sm:items-center justify-between border-b-2 border-indigo-200 pb-2.5 mb-3.5 gap-2">
            <div className="flex items-center space-x-2">
              <div className="p-1.5 bg-indigo-600 text-white rounded-lg">
                <Sparkles className="h-4 w-4" />
              </div>
              <div>
                <h4 className="text-xs font-black uppercase tracking-wider text-slate-900 flex items-center gap-2">
                  <span>6. Analisis AI Kondisi Keuangan & Rekomendasi Taktis</span>
                  <span className="text-[8.5px] bg-indigo-100 text-indigo-800 px-2 py-0.5 rounded-full font-bold border border-indigo-200 uppercase">
                    AI Financial Diagnosis
                  </span>
                </h4>
                <p className="text-[10px] text-slate-500 font-medium mt-0.5">
                  Evaluasi pintar kondisi kas, batas aman rasio bisnis kafe, dan rekomendasi strategis manajemen
                </p>
              </div>
            </div>
            <div className="text-right">
              <span className="text-[9px] font-mono font-black text-indigo-950 bg-white px-2 py-0.5 rounded border border-indigo-200">
                Basco AI Intelligence
              </span>
            </div>
          </div>

          {dynamicAiAnalysis ? (
            <div className="space-y-3 text-xs">
              {/* Highlight Diagnosis Banner */}
              <div className={`p-3 rounded-lg border flex items-start gap-3 ${
                dynamicAiAnalysis.isSurplus 
                  ? 'bg-emerald-50 border-emerald-300 text-emerald-950' 
                  : 'bg-rose-50 border-rose-300 text-rose-950'
              }`}>
                <div className={`p-1.5 rounded-md mt-0.5 ${dynamicAiAnalysis.isSurplus ? 'bg-emerald-600 text-white' : 'bg-rose-600 text-white'}`}>
                  {dynamicAiAnalysis.isSurplus ? <TrendingUp className="h-3.5 w-3.5" /> : <AlertTriangle className="h-3.5 w-3.5" />}
                </div>
                <div>
                  <h5 className="font-black text-[11px] uppercase tracking-wide">
                    {dynamicAiAnalysis.isSurplus ? 'Status Arus Kas: SURPLUS (Sehat & Likuid)' : 'Status Arus Kas: DEFISIT (Perlu Efisiensi Biaya)'}
                  </h5>
                  <p className="text-[10.5px] mt-0.5 leading-relaxed font-medium">
                    {dynamicAiAnalysis.summaryParagraph}
                  </p>
                </div>
              </div>

              {/* Grid 3 Kolom Analisis Detail */}
              <div className="grid grid-cols-1 md:grid-cols-3 gap-2.5">
                <div className="p-3 bg-white rounded-lg border border-slate-200 space-y-1">
                  <div className="flex justify-between items-center text-[9.5px] font-black uppercase text-slate-500">
                    <span>1. Audit Rasio HPP</span>
                    <span className={`px-1.5 py-0.2 rounded font-bold ${dynamicAiAnalysis.cogs <= 35 ? 'bg-emerald-100 text-emerald-800' : 'bg-rose-100 text-rose-800'}`}>
                      {dynamicAiAnalysis.cogs}%
                    </span>
                  </div>
                  <p className="text-[9.5px] text-slate-600 leading-relaxed pt-0.5">
                    {dynamicAiAnalysis.cogsDiagnosis}
                  </p>
                </div>

                <div className="p-3 bg-white rounded-lg border border-slate-200 space-y-1">
                  <div className="flex justify-between items-center text-[9.5px] font-black uppercase text-slate-500">
                    <span>2. Biaya Tetap & Gaji</span>
                    <span className={`px-1.5 py-0.2 rounded font-bold ${dynamicAiAnalysis.wages <= 25 ? 'bg-emerald-100 text-emerald-800' : 'bg-amber-100 text-amber-800'}`}>
                      {dynamicAiAnalysis.wages}% Gaji
                    </span>
                  </div>
                  <p className="text-[9.5px] text-slate-600 leading-relaxed pt-0.5">
                    {dynamicAiAnalysis.fixedCostDiagnosis}
                  </p>
                </div>

                <div className="p-3 bg-white rounded-lg border border-slate-200 space-y-1">
                  <div className="flex justify-between items-center text-[9.5px] font-black uppercase text-slate-500">
                    <span>3. Titik Impas BEP</span>
                    <span className={`px-1.5 py-0.2 rounded font-bold ${dynamicAiAnalysis.isBepAchieved ? 'bg-emerald-100 text-emerald-800' : 'bg-rose-100 text-rose-800'}`}>
                      {dynamicAiAnalysis.isBepAchieved ? 'Mencapai BEP' : 'Di Bawah BEP'}
                    </span>
                  </div>
                  <p className="text-[9.5px] text-slate-600 leading-relaxed pt-0.5">
                    {dynamicAiAnalysis.bepDiagnosis}
                  </p>
                </div>
              </div>

              {/* Rekomendasi Taktis AI */}
              <div className="p-3.5 bg-white rounded-lg border border-indigo-200 space-y-1.5">
                <h5 className="text-[10.5px] font-black uppercase tracking-wider text-indigo-900 flex items-center gap-1.5">
                  <Sparkles className="h-3 w-3 text-indigo-600" />
                  Rekomendasi Taktis & Rencana Aksi Manajemen (AI Suggestions):
                </h5>
                <ol className="space-y-1 pl-4 list-decimal text-[10px] text-slate-700 font-medium leading-relaxed">
                  {dynamicAiAnalysis.recommendations.map((rec, rIdx) => (
                    <li key={rIdx}>{rec}</li>
                  ))}
                </ol>
              </div>

              {/* Ulasan Naratif AI Tambahan (Jika sudah digenerate via Gemini) */}
              {aiSummary && (
                <div className="mt-3 p-3.5 bg-white rounded-lg border border-indigo-200 space-y-1.5">
                  <h5 className="text-[10.5px] font-black uppercase tracking-wider text-indigo-900 flex items-center gap-1.5">
                    <Sparkles className="h-3 w-3 text-indigo-600" />
                    Ulasan Naratif AI Khusus (Gemini Financial Intelligence):
                  </h5>
                  <div className="text-[10px] text-slate-700 leading-relaxed">
                    {renderFormattedSummary(aiSummary)}
                  </div>
                </div>
              )}
            </div>
          ) : null}
        </div>

        {/* SIGNATURE BLOCK */}
        <div className="mt-12 pt-8 border-t border-slate-200 page-break-inside-avoid">
          <div className="grid grid-cols-2 gap-20">
            <div className="text-center">
              <p className="text-xs text-slate-500">Prepared and Reported by,</p>
              <div className="h-16"></div>
              <p className="text-xs font-bold text-slate-800 underline">Staff Administrasi Keuangan</p>
              <p className="text-[9px] text-slate-400 mt-0.5 uppercase tracking-wider font-bold">Finance Admin & Cashier</p>
            </div>
            <div className="text-center">
              <p className="text-xs text-slate-500">Reviewed and Approved by,</p>
              <div className="h-16"></div>
              <p className="text-xs font-bold text-slate-800 underline">Owner / Cafe Manager</p>
              <p className="text-[9px] text-slate-400 mt-0.5 uppercase tracking-wider font-bold">General Management</p>
            </div>
          </div>
        </div>
        {/* End Paper Sheet Content */}
        </div>
      {/* End #print-report-container */}
      </div>

      {/* MODAL PENGATURAN KATEGORI RASIO BISNIS CAFE SECARA MANUAL */}
      <CafeRatioSettingsModal
        isOpen={isRatioSettingsModalOpen}
        onClose={() => setIsRatioSettingsModalOpen(false)}
        config={ratioConfig}
        onSaveConfig={handleSaveRatioConfig}
        transactions={transactions}
        filteredTransactions={filteredTransactions}
        masterCategories={CATEGORIES as unknown as string[]}
        initialTab={ratioModalInitialTab}
      />
    </>
  );
}

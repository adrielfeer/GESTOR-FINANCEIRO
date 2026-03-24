/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useEffect, useMemo } from 'react';
import { 
  Wallet, 
  TrendingUp, 
  TrendingDown, 
  Target, 
  Plus, 
  X, 
  Search, 
  LayoutDashboard, 
  ListTodo, 
  Trash2, 
  MoreHorizontal,
  CreditCard,
  Infinity as InfinityIcon,
  Plane,
  Car,
  Home,
  PiggyBank,
  Users,
  FileDown,
  Mic,
  MicOff,
  Settings
} from 'lucide-react';
import * as XLSX from 'xlsx';
import { 
  BarChart, 
  Bar, 
  XAxis, 
  YAxis, 
  CartesianGrid, 
  Tooltip as RechartsTooltip, 
  ResponsiveContainer,
  PieChart,
  Pie,
  Cell,
  LineChart,
  Line,
  AreaChart,
  Area,
  Radar,
  RadarChart,
  PolarGrid,
  PolarAngleAxis,
  PolarRadiusAxis
} from 'recharts';
import { motion, AnimatePresence } from 'motion/react';
import { clsx, type ClassValue } from 'clsx';
import { twMerge } from 'tailwind-merge';

// --- UTILS ---
function cn(...inputs: ClassValue[]) {
  return twMerge(clsx(inputs));
}

const formatBRL = (value: number) => 
  new Intl.NumberFormat('pt-BR', { style: 'currency', currency: 'BRL' }).format(value);

const formatDate = (dateString: string) => 
  new Intl.DateTimeFormat('pt-BR', { day: '2-digit', month: 'short', year: 'numeric' }).format(new Date(dateString));

const getMonthName = (dateString: string) => 
  new Intl.DateTimeFormat('pt-BR', { month: 'short' }).format(new Date(dateString));

const generateId = () => crypto.randomUUID();

const exportToExcel = (data: any[], fileName: string, sheetName: string) => {
  const worksheet = XLSX.utils.json_to_sheet(data);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, sheetName);
  XLSX.writeFile(workbook, `${fileName}.xlsx`);
};

import { textToSpeech, parseCommandWithAI } from './services/geminiService';

// --- TYPES ---
type TransactionType = 'INCOME' | 'EXPENSE';

interface Transaction {
  id: string;
  description: string;
  amount: number;
  type: TransactionType;
  category: string;
  date: string;
}

interface Goal {
  id: string;
  name: string;
  icon: string;
  target: number;
  current: number;
}

interface VoiceCommands {
  NAV_DASHBOARD: string[];
  NAV_TRANSACTIONS: string[];
  NAV_GOALS: string[];
  NAV_CLIENTS: string[];
  NAV_INVESTMENTS: string[];
  NAV_COMMANDS: string[];
  ADD_TRANSACTION: string[];
  ADD_GOAL: string[];
  ADD_CLIENT: string[];
  ADD_INVESTMENT: string[];
  CONFIRM: string[];
  CANCEL: string[];
}

interface Client {
  id: string;
  name: string;
  description: string;
  value: number;
  service: string;
  date: string;
}

interface Investment {
  id: string;
  name: string;
  type: string;
  amount: number;
  currentValue: number;
  date: string;
}

// --- COMPONENTS ---

const BalanceCard = ({ title, amount, icon: Icon, iconBg, valueColor = "text-slate-800", onClick }: any) => (
  <motion.div 
    initial={{ opacity: 0, y: 20 }}
    animate={{ opacity: 1, y: 0 }}
    onClick={onClick}
    className={cn(
      "bg-white p-5 rounded-3xl shadow-soft border border-slate-100 flex flex-col justify-between h-40 transition-all",
      onClick && "cursor-pointer hover:shadow-lg hover:scale-[1.02]"
    )}
  >
    <div className="flex justify-between items-start">
      <div className="flex items-center gap-3">
        <div className={cn("w-10 h-10 rounded-2xl flex items-center justify-center", iconBg)}>
          <Icon className="w-5 h-5" />
        </div>
        <span className="text-slate-500 font-medium text-sm">{title}</span>
      </div>
    </div>
    <h2 className={cn("text-3xl font-semibold tracking-tight mt-4", valueColor)}>{amount}</h2>
  </motion.div>
);

const MonthlySummary = ({ income, expense, balance }: { income: number, expense: number, balance: number }) => {
  const currentMonthName = new Intl.DateTimeFormat('pt-BR', { month: 'long' }).format(new Date());
  
  return (
    <motion.div 
      initial={{ opacity: 0, y: -10 }}
      animate={{ opacity: 1, y: 0 }}
      className="bg-slate-900 text-white px-6 py-4 rounded-[2rem] shadow-xl border border-slate-800 flex flex-col md:flex-row items-center justify-between gap-4 relative overflow-hidden"
    >
      <div className="absolute top-0 right-0 -translate-y-1/2 translate-x-1/4 w-64 h-64 bg-brand-500/5 rounded-full blur-3xl pointer-events-none" />
      
      <div className="flex items-center gap-4 relative z-10">
        <div className="bg-brand-500/20 p-2.5 rounded-2xl">
          <PiggyBank className="w-5 h-5 text-brand-400" />
        </div>
        <div>
          <h3 className="text-slate-400 text-[10px] font-bold uppercase tracking-widest">Resumo de {currentMonthName}</h3>
          <p className="text-xl font-bold tracking-tight">{formatBRL(balance)}</p>
        </div>
      </div>
      
      <div className="flex items-center gap-8 relative z-10">
        <div className="flex flex-col items-end">
          <div className="flex items-center gap-2 mb-0.5">
            <TrendingUp className="w-3.5 h-3.5 text-emerald-400" />
            <span className="text-[10px] text-slate-400 font-bold uppercase tracking-wider">Receitas</span>
          </div>
          <p className="text-base font-bold text-emerald-400">{formatBRL(income)}</p>
        </div>
        
        <div className="w-px h-10 bg-slate-800 hidden md:block" />
        
        <div className="flex flex-col items-end">
          <div className="flex items-center gap-2 mb-0.5">
            <TrendingDown className="w-3.5 h-3.5 text-rose-400" />
            <span className="text-[10px] text-slate-400 font-bold uppercase tracking-wider">Despesas</span>
          </div>
          <p className="text-base font-bold text-rose-400">{formatBRL(expense)}</p>
        </div>
      </div>
    </motion.div>
  );
};

const GoalProgressBar = ({ name, current, target, icon: iconName }: any) => {
  const percent = Math.min(100, Math.round((current / target) * 100));
  
  const getIcon = (name: string) => {
    switch(name) {
      case 'plane': return <Plane className="w-5 h-5" />;
      case 'car': return <Car className="w-5 h-5" />;
      case 'home': return <Home className="w-5 h-5" />;
      case 'piggy': return <PiggyBank className="w-5 h-5" />;
      default: return <Target className="w-5 h-5" />;
    }
  };

  return (
    <div className="bg-slate-50 p-4 rounded-2xl border border-slate-100 mb-3">
      <div className="flex justify-between items-center mb-2">
        <div className="flex items-center gap-2">
          <div className="w-8 h-8 rounded-full bg-brand-100 text-brand-600 flex items-center justify-center">
            {getIcon(iconName)}
          </div>
          <div>
            <h4 className="text-sm font-semibold text-slate-700">{name}</h4>
            <p className="text-xs text-slate-400">{formatBRL(current)} / {formatBRL(target)}</p>
          </div>
        </div>
        <span className="text-sm font-bold text-brand-500">{percent}%</span>
      </div>
      <div className="w-full bg-slate-200 rounded-full h-2 mt-2 overflow-hidden">
        <motion.div 
          initial={{ width: 0 }}
          animate={{ width: `${percent}%` }}
          transition={{ duration: 1, ease: "easeOut" }}
          className="bg-brand-500 h-2 rounded-full"
        />
      </div>
    </div>
  );
};

export default function App() {
  // --- PERSISTENCE ---
  const [transactions, setTransactions] = useState<Transaction[]>(() => {
    const saved = localStorage.getItem('valora_txs');
    return saved ? JSON.parse(saved) : [];
  });

  const [goals, setGoals] = useState<Goal[]>(() => {
    const saved = localStorage.getItem('valora_goals');
    return saved ? JSON.parse(saved) : [
      { id: '1', name: 'Viagem Europa', icon: 'plane', target: 15000, current: 4500 },
      { id: '2', name: 'Novo Carro', icon: 'car', target: 80000, current: 12000 }
    ];
  });

  const [userName, setUserName] = useState(() => {
    return localStorage.getItem('valora_user_name') || 'João Silva';
  });

  const [clients, setClients] = useState<Client[]>(() => {
    const saved = localStorage.getItem('valora_clients');
    return saved ? JSON.parse(saved) : [
      { id: '1', name: 'Empresa Alfa', description: 'Consultoria Mensal', value: 2500, service: 'Consultoria TI', date: '2024-03-20' },
      { id: '2', name: 'João Silva', description: 'Projeto Website', value: 4500, service: 'Desenvolvimento Web', date: '2024-03-22' }
    ];
  });

  const [investments, setInvestments] = useState<Investment[]>(() => {
    const saved = localStorage.getItem('valora_investments');
    return saved ? JSON.parse(saved) : [
      { id: '1', name: 'Tesouro Direto', type: 'Renda Fixa', amount: 5000, currentValue: 5200, date: '2024-01-10' },
      { id: '2', name: 'Ações PETR4', type: 'Ações', amount: 3000, currentValue: 3450, date: '2024-02-15' }
    ];
  });

  const [voiceCommands, setVoiceCommands] = useState<VoiceCommands>(() => {
    const saved = localStorage.getItem('valora_voice_commands');
    return saved ? JSON.parse(saved) : {
      NAV_DASHBOARD: ['dashboard', 'início', 'home'],
      NAV_TRANSACTIONS: ['transações', 'extrato', 'movimentações'],
      NAV_GOALS: ['metas', 'objetivos', 'sonhos'],
      NAV_CLIENTS: ['clientes', 'contatos'],
      NAV_INVESTMENTS: ['investimentos', 'carteira', 'bolsa'],
      NAV_COMMANDS: ['comandos', 'ajuda de voz', 'configurações de voz'],
      ADD_TRANSACTION: ['nova transação', 'adicionar transação', 'lançar gasto', 'lançar ganho'],
      ADD_GOAL: ['nova meta', 'adicionar meta', 'criar objetivo'],
      ADD_CLIENT: ['novo cliente', 'adicionar cliente', 'cadastrar cliente'],
      ADD_INVESTMENT: ['novo investimento', 'adicionar investimento', 'comprar ativo'],
      CONFIRM: ['sim', 'pode', 'salvar', 'confirmar', 'ok'],
      CANCEL: ['não', 'cancelar', 'parar', 'fechar']
    };
  });

  useEffect(() => {
    localStorage.setItem('valora_voice_commands', JSON.stringify(voiceCommands));
  }, [voiceCommands]);

  useEffect(() => {
    localStorage.setItem('valora_txs', JSON.stringify(transactions));
  }, [transactions]);

  useEffect(() => {
    localStorage.setItem('valora_goals', JSON.stringify(goals));
  }, [goals]);

  useEffect(() => {
    localStorage.setItem('valora_user_name', userName);
  }, [userName]);

  useEffect(() => {
    localStorage.setItem('valora_clients', JSON.stringify(clients));
  }, [clients]);

  useEffect(() => {
    localStorage.setItem('valora_investments', JSON.stringify(investments));
  }, [investments]);

  // --- UI STATE ---
  const [activeTab, setActiveTab] = useState<'dashboard' | 'transactions' | 'goals' | 'clients' | 'investments' | 'commands'>('dashboard');
  const [isTxModalOpen, setIsTxModalOpen] = useState(false);
  const [isGoalModalOpen, setIsGoalModalOpen] = useState(false);
  const [isClientModalOpen, setIsClientModalOpen] = useState(false);
  const [isInvestmentModalOpen, setIsInvestmentModalOpen] = useState(false);
  const [isListening, setIsListening] = useState(false);
  const [voiceFeedback, setVoiceFeedback] = useState<string | null>(null);
  const [voiceData, setVoiceData] = useState<{
    amount?: number;
    description?: string;
    name?: string;
    target?: number;
    isInstallment?: boolean;
    installmentsCount?: number;
    category?: string;
  }>({});
  
  const txFormRef = React.useRef<HTMLFormElement>(null);
  const goalFormRef = React.useRef<HTMLFormElement>(null);
  const clientFormRef = React.useRef<HTMLFormElement>(null);
  const invFormRef = React.useRef<HTMLFormElement>(null);

  const [isEditingName, setIsEditingName] = useState(false);
  const [selectedTransaction, setSelectedTransaction] = useState<Transaction | null>(null);
  const [txType, setTxType] = useState<TransactionType>('EXPENSE');
  const [isInstallment, setIsInstallment] = useState(false);
  const [installmentsCount, setInstallmentsCount] = useState(2);
  const [frequency, setFrequency] = useState<'monthly' | 'weekly' | 'daily'>('monthly');
  const [conversationStep, setConversationStep] = useState<'idle' | 'tx_type' | 'tx_amount' | 'tx_description' | 'tx_category' | 'tx_confirm' | 'goal_name' | 'goal_target' | 'goal_confirm' | 'client_name' | 'client_service' | 'client_value' | 'client_confirm' | 'inv_name' | 'inv_type' | 'inv_amount' | 'inv_confirm'>('idle');
  const [isSpeaking, setIsSpeaking] = useState(false);

  const speak = async (text: string) => {
    setIsSpeaking(true);
    const audioUrl = await textToSpeech(text);
    if (audioUrl) {
      const audio = new Audio(audioUrl);
      audio.onended = () => setIsSpeaking(false);
      audio.play();
    } else {
      setIsSpeaking(false);
    }
  };

  const matchesCommand = (input: string, key: string) => {
    return voiceCommands[key]?.some(trigger => input.includes(trigger.toLowerCase()));
  };

  // --- FILTERS STATE ---
  const [filterType, setFilterType] = useState<'ALL' | TransactionType>('ALL');
  const [filterCategory, setFilterCategory] = useState<string>('ALL');
  const [filterPeriod, setFilterPeriod] = useState<string>('all');

  // --- CALCULATIONS ---
  const stats = useMemo(() => {
    let income = 0;
    let expense = 0;
    transactions.forEach(t => {
      if (t.type === 'INCOME') income += Number(t.amount);
      if (t.type === 'EXPENSE') expense += Number(t.amount);
    });
    return { balance: income - expense, income, expense };
  }, [transactions]);

  const monthlyStats = useMemo(() => {
    const now = new Date();
    const currentMonth = now.getMonth();
    const currentYear = now.getFullYear();
    
    let income = 0;
    let expense = 0;
    
    transactions.forEach(t => {
      const tDate = new Date(t.date);
      if (tDate.getMonth() === currentMonth && tDate.getFullYear() === currentYear) {
        if (t.type === 'INCOME') income += Number(t.amount);
        if (t.type === 'EXPENSE') expense += Number(t.amount);
      }
    });
    
    return { balance: income - expense, income, expense };
  }, [transactions]);

  const filteredTransactions = useMemo(() => {
    return transactions.filter(tx => {
      const matchesType = filterType === 'ALL' || tx.type === filterType;
      const matchesCategory = filterCategory === 'ALL' || tx.category === filterCategory;
      
      let matchesPeriod = true;
      const txDate = new Date(tx.date);
      const now = new Date();
      
      if (filterPeriod === 'today') {
        matchesPeriod = txDate.toDateString() === now.toDateString();
      } else if (filterPeriod === 'week') {
        const weekAgo = new Date();
        weekAgo.setDate(now.getDate() - 7);
        matchesPeriod = txDate >= weekAgo;
      } else if (filterPeriod === 'month') {
        matchesPeriod = txDate.getMonth() === now.getMonth() && txDate.getFullYear() === now.getFullYear();
      } else if (filterPeriod === 'last30') {
        const thirtyDaysAgo = new Date();
        thirtyDaysAgo.setDate(now.getDate() - 30);
        matchesPeriod = txDate >= thirtyDaysAgo;
      }
      
      return matchesType && matchesCategory && matchesPeriod;
    });
  }, [transactions, filterType, filterCategory, filterPeriod]);

  const chartData = useMemo(() => {
    if (transactions.length === 0) return [];
    const grouped: Record<string, any> = {};
    
    // Last 6 months logic could be more robust, but this is a good start
    transactions.forEach(t => {
      const month = getMonthName(t.date).substring(0, 3).toUpperCase();
      if (!grouped[month]) {
        grouped[month] = { 
          name: month, 
          Receitas: 0, 
          Despesas: 0, 
          sortDate: new Date(t.date).getTime() 
        };
      }
      if (t.type === 'INCOME') grouped[month].Receitas += Number(t.amount);
      if (t.type === 'EXPENSE') grouped[month].Despesas += Number(t.amount);
    });

    return Object.values(grouped)
      .sort((a, b) => a.sortDate - b.sortDate)
      .slice(-6);
  }, [transactions]);

  const categoryData = useMemo(() => {
    const grouped: Record<string, number> = {};
    transactions.filter(t => t.type === 'EXPENSE').forEach(t => {
      grouped[t.category] = (grouped[t.category] || 0) + Number(t.amount);
    });
    
    const COLORS = ['#14b8a6', '#f43f5e', '#3b82f6', '#8b5cf6', '#f59e0b', '#10b981', '#6366f1', '#ec4899'];
    
    return Object.entries(grouped)
      .map(([name, value], index) => ({
        name,
        value,
        color: COLORS[index % COLORS.length]
      }))
      .sort((a, b) => b.value - a.value);
  }, [transactions]);

  const balanceEvolutionData = useMemo(() => {
    if (transactions.length === 0) return [];
    
    // Sort transactions by date
    const sorted = [...transactions].sort((a, b) => new Date(a.date).getTime() - new Date(b.date).getTime());
    
    let runningBalance = 0;
    const data = sorted.map(t => {
      if (t.type === 'INCOME') runningBalance += Number(t.amount);
      else runningBalance -= Number(t.amount);
      
      return {
        date: new Date(t.date).toLocaleDateString('pt-BR', { day: '2-digit', month: 'short' }),
        balance: runningBalance,
        timestamp: new Date(t.date).getTime()
      };
    });

    // Group by date to avoid too many points if many transactions on same day
    const groupedByDate: Record<string, any> = {};
    data.forEach(d => {
      groupedByDate[d.date] = d;
    });

    return Object.values(groupedByDate).sort((a, b) => a.timestamp - b.timestamp).slice(-10);
  }, [transactions]);

  const radarData = useMemo(() => {
    const grouped: Record<string, number> = {};
    const categories = ['Alimentação', 'Transporte', 'Lazer', 'Saúde', 'Educação', 'Geral'];
    
    categories.forEach(cat => grouped[cat] = 0);
    
    transactions.filter(t => t.type === 'EXPENSE').forEach(t => {
      if (categories.includes(t.category)) {
        grouped[t.category] += Number(t.amount);
      } else {
        grouped['Geral'] += Number(t.amount);
      }
    });

    return categories.map(cat => ({
      subject: cat,
      A: grouped[cat],
      fullMark: Math.max(...Object.values(grouped), 1000)
    }));
  }, [transactions]);

  const totalClientsValue = useMemo(() => {
    return clients.reduce((acc, client) => acc + Number(client.value), 0);
  }, [clients]);

  const totalInvestmentsValue = useMemo(() => {
    return investments.reduce((acc, inv) => acc + Number(inv.amount), 0);
  }, [investments]);

  const totalInvestmentsCurrentValue = useMemo(() => {
    return investments.reduce((acc, inv) => acc + Number(inv.currentValue), 0);
  }, [investments]);

  const totalInvestmentsReturn = useMemo(() => {
    return totalInvestmentsCurrentValue - totalInvestmentsValue;
  }, [totalInvestmentsValue, totalInvestmentsCurrentValue]);

  const totalInvestmentsReturnPercent = useMemo(() => {
    if (totalInvestmentsValue === 0) return 0;
    return (totalInvestmentsReturn / totalInvestmentsValue) * 100;
  }, [totalInvestmentsValue, totalInvestmentsReturn]);

  // --- VOICE CONTROL ---
  useEffect(() => {
    const SpeechRecognition = (window as any).SpeechRecognition || (window as any).webkitSpeechRecognition;
    if (!SpeechRecognition) return;

    const recognition = new SpeechRecognition();
    recognition.lang = 'pt-BR';
    recognition.continuous = true;
    recognition.interimResults = false;

    recognition.onstart = () => setIsListening(true);
    recognition.onend = () => {
      if (isListening) {
        try {
          recognition.start();
        } catch (e) {
          console.error('Failed to restart recognition:', e);
        }
      }
    };

    recognition.onresult = async (event: any) => {
      if (isSpeaking) return; // Don't listen while speaking

      const results = event.results;
      const lastResult = results[results.length - 1];
      if (!lastResult.isFinal) return;

      const command = lastResult[0].transcript.toLowerCase().trim();
      console.log('Voice Command:', command);
      setVoiceFeedback(command);

      // --- AI SMART PARSER ---
      if (conversationStep === 'idle') {
        setVoiceFeedback("Processando comando...");
        const parsed = await parseCommandWithAI(command);
        setVoiceFeedback(command);
        setTimeout(() => setVoiceFeedback(null), 3000);

        if (parsed && parsed.intent !== 'UNKNOWN') {
          if (parsed.intent === 'ADD_TRANSACTION') {
            const type = parsed.transactionType || 'EXPENSE';
            setTxType(type as TransactionType);
            setVoiceData({ amount: parsed.amount || 0, description: parsed.description || '' });
            setIsTxModalOpen(true);
            
            if (parsed.description && parsed.amount) {
              speak(`Entendido. Salvando ${type === 'INCOME' ? 'receita' : 'despesa'} de ${parsed.amount} reais para ${parsed.description}.`);
              setTimeout(() => {
                if (txFormRef.current) txFormRef.current.requestSubmit();
              }, 1200);
            } else if (!parsed.amount && !parsed.description) {
              setConversationStep('tx_amount');
              speak(`Certo. É uma ${type === 'INCOME' ? 'entrada' : 'saída'}. Qual o valor?`);
            } else if (!parsed.amount) {
              setConversationStep('tx_amount');
              speak(`Certo, uma ${type === 'INCOME' ? 'entrada' : 'saída'} para ${parsed.description}. Qual o valor?`);
            } else {
              setConversationStep('tx_description');
              speak(`Anotado ${parsed.amount} reais. Qual a descrição dessa ${type === 'INCOME' ? 'entrada' : 'saída'}?`);
            }
            return;
          }

          if (parsed.intent === 'ADD_GOAL') {
            setVoiceData({ target: parsed.amount || 0, name: parsed.description || '' });
            setIsGoalModalOpen(true);
            
            if (parsed.description && parsed.amount) {
              speak(`Certo! Criando meta ${parsed.description} com alvo de ${parsed.amount} reais.`);
              setTimeout(() => {
                if (goalFormRef.current) goalFormRef.current.requestSubmit();
              }, 1200);
            } else if (!parsed.amount && !parsed.description) {
              setConversationStep('goal_amount');
              speak(`Certo. Qual o valor alvo da meta?`);
            } else if (!parsed.amount) {
              setConversationStep('goal_amount');
              speak(`Meta ${parsed.description}. Qual o valor alvo?`);
            } else {
              setConversationStep('goal_name');
              speak(`Meta de ${parsed.amount} reais. Qual o nome desse objetivo?`);
            }
            return;
          }

          if (parsed.intent === 'ADD_INVESTMENT') {
            setVoiceData({ amount: parsed.amount || 0, name: parsed.description || '', category: parsed.category || 'Outros' });
            setIsInvestmentModalOpen(true);
            
            if (parsed.description && parsed.amount) {
              speak(`Registrando investimento de ${parsed.amount} reais em ${parsed.description}.`);
              setTimeout(() => {
                if (invFormRef.current) invFormRef.current.requestSubmit();
              }, 1200);
            } else if (!parsed.amount && !parsed.description) {
              setConversationStep('inv_amount');
              speak(`Certo. Qual o valor do investimento?`);
            } else if (!parsed.amount) {
              setConversationStep('inv_amount');
              speak(`Investimento em ${parsed.description}. Qual o valor?`);
            } else {
              setConversationStep('inv_name');
              speak(`Investimento de ${parsed.amount} reais. Qual o nome do ativo?`);
            }
            return;
          }

          if (parsed.intent === 'ADD_CLIENT') {
            setVoiceData({ name: parsed.description || '', amount: parsed.amount || 0 });
            setIsClientModalOpen(true);
            
            if (parsed.description && parsed.amount) {
              speak(`Cadastrando cliente ${parsed.description} com valor de contrato de ${parsed.amount} reais.`);
              setTimeout(() => {
                if (clientFormRef.current) clientFormRef.current.requestSubmit();
              }, 1200);
            } else if (!parsed.description) {
              setConversationStep('client_name');
              speak(`Qual o nome do cliente?`);
            } else {
              setConversationStep('client_service');
              speak(`Cliente ${parsed.description}. Qual o serviço prestado?`);
            }
            return;
          }
        }
      } else {
        setTimeout(() => setVoiceFeedback(null), 3000);
      }

      // Conversational Flow
      const isIncome = command.includes('receita') || command.includes('ganho') || command.includes('entrada') || command.includes('recebi') || command.includes('receber') || command.includes('faturamento') || command.includes('venda') || command.includes('ganhei');
      const isExpense = command.includes('despesa') || command.includes('gasto') || command.includes('saída') || command.includes('pagamento') || command.includes('paguei') || command.includes('pagar') || command.includes('conta') || command.includes('boleto') || command.includes('custo') || command.includes('compro') || command.includes('comprei');

      if (conversationStep === 'tx_type') {
        const hasAmount = command.match(/(\d+[,.]?\d*)/);
        if (isIncome) {
          setTxType('INCOME');
          if (hasAmount) {
            const val = parseFloat(hasAmount[1].replace(',', '.'));
            setVoiceData(prev => ({ ...prev, amount: val }));
            setConversationStep('tx_description');
            speak(`Entrada de ${val} reais. Qual a descrição?`);
          } else {
            setConversationStep('tx_amount');
            speak('Entendido. Qual o valor da entrada?');
          }
        } else if (isExpense) {
          setTxType('EXPENSE');
          if (hasAmount) {
            const val = parseFloat(hasAmount[1].replace(',', '.'));
            setVoiceData(prev => ({ ...prev, amount: val }));
            setConversationStep('tx_description');
            speak(`Saída de ${val} reais. Qual a descrição?`);
          } else {
            setConversationStep('tx_amount');
            speak('Certo. Qual o valor da saída?');
          }
        } else {
          speak('Desculpe, não entendi. É uma entrada ou uma saída?');
        }
        return;
      }

      if (conversationStep === 'tx_amount') {
        const amountMatch = command.match(/(\d+[,.]?\d*)/);
        if (amountMatch) {
          const amount = parseFloat(amountMatch[1].replace(',', '.'));
          setVoiceData(prev => ({ ...prev, amount }));
          setConversationStep('tx_description');
          speak(`Valor de ${amount} reais anotado. Qual a descrição ou nome para essa transação?`);
        } else {
          speak('Não consegui identificar o valor. Pode repetir o valor em reais?');
        }
        return;
      }

      if (conversationStep === 'tx_description') {
        setVoiceData(prev => ({ ...prev, description: command }));
        setConversationStep('tx_category');
        speak('Ótimo. Em qual categoria devo colocar? Por exemplo: Alimentação, Lazer ou Geral.');
        return;
      }

      if (conversationStep === 'tx_category') {
        // Simple category matching
        const cats = ['Alimentação', 'Transporte', 'Lazer', 'Saúde', 'Educação', 'Salário', 'Investimentos', 'Geral'];
        const matched = cats.find(c => command.includes(c.toLowerCase()));
        const category = matched || 'Geral';
        
        setVoiceData(prev => ({ ...prev, category })); // Note: category isn't in voiceData type yet, I should add it or just use it in the form
        setConversationStep('tx_confirm');
        speak(`Tudo pronto. Uma transação de ${voiceData.amount} reais para ${voiceData.description} na categoria ${category}. Posso salvar?`);
        return;
      }

      if (conversationStep === 'tx_confirm') {
        if (matchesCommand(command, 'CONFIRM')) {
          if (txFormRef.current) txFormRef.current.requestSubmit();
          setConversationStep('idle');
          speak('Transação salva com sucesso!');
        } else if (matchesCommand(command, 'CANCEL')) {
          setIsTxModalOpen(false);
          setConversationStep('idle');
          setVoiceData({});
          speak('Tudo bem, transação cancelada.');
        } else {
          speak('Não entendi. Posso salvar a transação?');
        }
        return;
      }

      // Goal Flow
      if (conversationStep === 'goal_name') {
        setVoiceData(prev => ({ ...prev, name: command }));
        setConversationStep('goal_target');
        speak(`Meta ${command} anotada. Qual o valor alvo para essa meta?`);
        return;
      }

      if (conversationStep === 'goal_target') {
        const amountMatch = command.match(/(\d+[,.]?\d*)/);
        if (amountMatch) {
          const target = parseFloat(amountMatch[1].replace(',', '.'));
          setVoiceData(prev => ({ ...prev, target }));
          setConversationStep('goal_confirm');
          speak(`Valor de ${target} reais para a meta ${voiceData.name}. Posso salvar?`);
        } else {
          speak('Não entendi o valor. Qual o valor alvo em reais?');
        }
        return;
      }

      if (conversationStep === 'goal_confirm') {
        if (matchesCommand(command, 'CONFIRM')) {
          if (goalFormRef.current) goalFormRef.current.requestSubmit();
          setConversationStep('idle');
          speak('Meta salva com sucesso!');
        } else if (matchesCommand(command, 'CANCEL')) {
          setIsGoalModalOpen(false);
          setConversationStep('idle');
          setVoiceData({});
          speak('Meta cancelada.');
        } else {
          speak('Não entendi. Posso salvar a meta?');
        }
        return;
      }

      // Client Flow
      if (conversationStep === 'client_name') {
        setVoiceData(prev => ({ ...prev, name: command }));
        setConversationStep('client_service');
        speak(`Cliente ${command}. Qual o serviço prestado?`);
        return;
      }

      if (conversationStep === 'client_service') {
        setVoiceData(prev => ({ ...prev, description: command }));
        setConversationStep('client_value');
        speak('Entendido. Qual o valor do contrato?');
        return;
      }

      if (conversationStep === 'client_value') {
        const amountMatch = command.match(/(\d+[,.]?\d*)/);
        if (amountMatch) {
          const amount = parseFloat(amountMatch[1].replace(',', '.'));
          setVoiceData(prev => ({ ...prev, amount }));
          setConversationStep('client_confirm');
          speak(`Cliente ${voiceData.name}, serviço ${voiceData.description}, valor ${amount} reais. Posso salvar?`);
        } else {
          speak('Qual o valor do contrato em reais?');
        }
        return;
      }

      if (conversationStep === 'client_confirm') {
        if (matchesCommand(command, 'CONFIRM')) {
          if (clientFormRef.current) clientFormRef.current.requestSubmit();
          setConversationStep('idle');
          speak('Cliente cadastrado com sucesso!');
        } else if (matchesCommand(command, 'CANCEL')) {
          setIsClientModalOpen(false);
          setConversationStep('idle');
          setVoiceData({});
          speak('Cadastro cancelado.');
        } else {
          speak('Não entendi. Posso salvar o cliente?');
        }
        return;
      }

      // Investment Flow
      if (conversationStep === 'inv_name') {
        setVoiceData(prev => ({ ...prev, name: command }));
        setConversationStep('inv_type');
        speak(`Ativo ${command}. Qual o tipo? Renda Fixa, Ações, FIIs ou Cripto?`);
        return;
      }

      if (conversationStep === 'inv_type') {
        const types = ['Renda Fixa', 'Ações', 'FIIs', 'Cripto', 'Exterior', 'Outros'];
        const matched = types.find(t => command.includes(t.toLowerCase()));
        const type = matched || 'Outros';
        setVoiceData(prev => ({ ...prev, category: type })); // Using category field for type in voiceData
        setConversationStep('inv_amount');
        speak(`Tipo ${type}. Qual o valor investido?`);
        return;
      }

      if (conversationStep === 'inv_amount') {
        const amountMatch = command.match(/(\d+[,.]?\d*)/);
        if (amountMatch) {
          const amount = parseFloat(amountMatch[1].replace(',', '.'));
          setVoiceData(prev => ({ ...prev, amount }));
          setConversationStep('inv_confirm');
          speak(`Investimento de ${amount} reais em ${voiceData.name}. Posso salvar?`);
        } else {
          speak('Qual o valor investido em reais?');
        }
        return;
      }

      if (conversationStep === 'inv_confirm') {
        if (matchesCommand(command, 'CONFIRM')) {
          if (invFormRef.current) invFormRef.current.requestSubmit();
          setConversationStep('idle');
          speak('Investimento adicionado com sucesso!');
        } else if (matchesCommand(command, 'CANCEL')) {
          setIsInvestmentModalOpen(false);
          setConversationStep('idle');
          setVoiceData({});
          speak('Investimento cancelado.');
        } else {
          speak('Não entendi. Posso salvar o investimento?');
        }
        return;
      }

      // Navigation
      if (matchesCommand(command, 'NAV_DASHBOARD')) setActiveTab('dashboard');
      else if (matchesCommand(command, 'NAV_TRANSACTIONS')) setActiveTab('transactions');
      else if (matchesCommand(command, 'NAV_GOALS')) setActiveTab('goals');
      else if (matchesCommand(command, 'NAV_CLIENTS')) setActiveTab('clients');
      else if (matchesCommand(command, 'NAV_INVESTMENTS')) setActiveTab('investments');
      else if (matchesCommand(command, 'NAV_COMMANDS')) setActiveTab('commands');
      
      // Simple triggers
      if (matchesCommand(command, 'ADD_TRANSACTION')) {
        setVoiceData({});
        setIsTxModalOpen(true);
        setConversationStep('tx_type');
        speak('Olá! Vamos adicionar uma nova transação. É uma entrada ou uma saída?');
      }
      else if (matchesCommand(command, 'ADD_CLIENT')) {
        setVoiceData({});
        setIsClientModalOpen(true);
        setConversationStep('client_name');
        speak('Vamos cadastrar um novo cliente. Qual o nome dele?');
      }
      else if (matchesCommand(command, 'ADD_GOAL')) {
        setVoiceData({});
        setIsGoalModalOpen(true);
        setConversationStep('goal_name');
        speak('Vamos criar uma nova meta. Qual o nome dessa meta?');
      }
      else if (matchesCommand(command, 'ADD_INVESTMENT')) {
        setVoiceData({});
        setIsInvestmentModalOpen(true);
        setConversationStep('inv_name');
        speak('Vamos registrar um novo investimento. Qual o nome do ativo?');
      }
      else if (matchesCommand(command, 'CANCEL')) {
        setIsTxModalOpen(false);
        setIsGoalModalOpen(false);
        setIsClientModalOpen(false);
        setIsInvestmentModalOpen(false);
        setSelectedTransaction(null);
        setConversationStep('idle');
        setVoiceData({});
      }
      else if (matchesCommand(command, 'CONFIRM')) {
        if (isTxModalOpen && txFormRef.current) txFormRef.current.requestSubmit();
        else if (isGoalModalOpen && goalFormRef.current) goalFormRef.current.requestSubmit();
        else if (isClientModalOpen && clientFormRef.current) clientFormRef.current.requestSubmit();
        else if (isInvestmentModalOpen && invFormRef.current) invFormRef.current.requestSubmit();
      }
      else if (command.includes('exportar') || command.includes('baixar excel')) {
        exportToExcel(transactions, 'Transacoes_Valora', 'Transações');
      }
      else if (command.includes('excluir') || command.includes('deletar')) {
        if (selectedTransaction) {
          deleteTransaction(selectedTransaction.id);
          setSelectedTransaction(null);
        }
      }
      else if (command.includes('desativar voz') || command.includes('parar voz')) {
        setIsListening(false);
      }
    };

    if (isListening) {
      try {
        recognition.start();
      } catch (e) {
        console.error('Recognition already started');
      }
    } else {
      recognition.stop();
    }

    return () => {
      recognition.onend = null;
      recognition.stop();
    };
  }, [isListening]);

  const toggleVoice = () => setIsListening(!isListening);

  // --- ACTIONS ---
  const handleAddTransaction = (e: React.FormEvent<HTMLFormElement>) => {
    e.preventDefault();
    const formData = new FormData(e.currentTarget);
    const amount = parseFloat(formData.get('amount') as string);
    const description = formData.get('description') as string;
    const category = formData.get('category') as string;
    const dateInput = formData.get('date') as string;
    const baseDate = dateInput ? new Date(dateInput) : new Date();

    if (isInstallment && installmentsCount > 1) {
      const newTransactions: Transaction[] = [];
      for (let i = 0; i < installmentsCount; i++) {
        const installmentDate = new Date(baseDate);
        if (frequency === 'monthly') {
          installmentDate.setMonth(baseDate.getMonth() + i);
        } else if (frequency === 'weekly') {
          installmentDate.setDate(baseDate.getDate() + (i * 7));
        } else if (frequency === 'daily') {
          installmentDate.setDate(baseDate.getDate() + i);
        }

        newTransactions.push({
          id: generateId(),
          description: `${description} (${i + 1}/${installmentsCount})`,
          amount: amount / installmentsCount,
          type: txType,
          category,
          date: installmentDate.toISOString()
        });
      }
      setTransactions([...newTransactions, ...transactions]);
    } else {
      const newTx: Transaction = {
        id: generateId(),
        description,
        amount,
        type: txType,
        category,
        date: baseDate.toISOString()
      };
      setTransactions([newTx, ...transactions]);
    }

    setIsTxModalOpen(false);
    setIsInstallment(false);
    setInstallmentsCount(2);
    setFrequency('monthly');
  };

  const handleAddGoal = (e: React.FormEvent<HTMLFormElement>) => {
    e.preventDefault();
    const formData = new FormData(e.currentTarget);
    
    const newGoal: Goal = {
      id: generateId(),
      name: formData.get('name') as string,
      icon: formData.get('icon') as string,
      target: parseFloat(formData.get('target') as string),
      current: parseFloat(formData.get('current') as string || '0')
    };

    setGoals([...goals, newGoal]);
    setIsGoalModalOpen(false);
  };

  const handleAddClient = (e: React.FormEvent<HTMLFormElement>) => {
    e.preventDefault();
    const formData = new FormData(e.currentTarget);
    
    const newClient: Client = {
      id: generateId(),
      name: formData.get('name') as string,
      description: formData.get('description') as string,
      value: parseFloat(formData.get('value') as string),
      service: formData.get('service') as string,
      date: new Date().toISOString()
    };

    setClients([newClient, ...clients]);
    setIsClientModalOpen(false);
  };

  const handleAddInvestment = (e: React.FormEvent<HTMLFormElement>) => {
    e.preventDefault();
    const formData = new FormData(e.currentTarget);
    
    const newInvestment: Investment = {
      id: generateId(),
      name: formData.get('name') as string,
      type: formData.get('type') as string,
      amount: parseFloat(formData.get('amount') as string),
      currentValue: parseFloat(formData.get('currentValue') as string),
      date: new Date().toISOString()
    };

    setInvestments([newInvestment, ...investments]);
    setIsInvestmentModalOpen(false);
  };

  const deleteInvestment = (id: string) => {
    setInvestments(investments.filter(i => i.id !== id));
  };

  const deleteClient = (id: string) => {
    setClients(clients.filter(c => c.id !== id));
  };

  const deleteTransaction = (id: string) => {
    setTransactions(transactions.filter(t => t.id !== id));
  };

  const exportTransactions = () => {
    const data = filteredTransactions.map(tx => ({
      'Data': formatDate(tx.date),
      'Descrição': tx.description,
      'Categoria': tx.category,
      'Tipo': tx.type === 'INCOME' ? 'Entrada' : 'Saída',
      'Valor': tx.amount
    }));
    exportToExcel(data, 'Transacoes_Valora', 'Transações');
  };

  const exportClients = () => {
    const data = clients.map(c => ({
      'Nome': c.name,
      'Serviço': c.service,
      'Valor': c.value,
      'Descrição': c.description,
      'Data de Cadastro': formatDate(c.date)
    }));
    exportToExcel(data, 'Clientes_Valora', 'Clientes');
  };

  const exportInvestments = () => {
    const data = investments.map(inv => ({
      'Ativo': inv.name,
      'Tipo': inv.type,
      'Valor Investido': inv.amount,
      'Valor Atual': inv.currentValue,
      'Retorno (%)': (((inv.currentValue - inv.amount) / inv.amount) * 100).toFixed(2)
    }));
    exportToExcel(data, 'Investimentos_Valora', 'Investimentos');
  };

  const getUserInitials = (name: string) => {
    const parts = name.trim().split(' ');
    if (parts.length >= 2) {
      return (parts[0][0] + parts[parts.length - 1][0]).toUpperCase();
    }
    return name.substring(0, 2).toUpperCase();
  };

  return (
    <div className="flex h-screen overflow-hidden bg-surface text-slate-900 w-full">
      
      {/* --- SIDEBAR --- */}
      <aside className="w-64 glass-sidebar flex flex-col hidden lg:flex shrink-0">
        <div className="h-24 px-8 flex items-center justify-center border-b border-slate-100/50">
          <div className="w-12 h-12 bg-slate-800 rounded-2xl flex items-center justify-center shadow-lg">
            <InfinityIcon className="text-white w-7 h-7" />
          </div>
        </div>
        
        <nav className="flex-1 py-6 px-4 space-y-2">
          <button 
            onClick={() => setActiveTab('dashboard')}
            className={cn(
              "w-full flex items-center gap-3 px-4 py-3.5 rounded-2xl font-medium transition-all",
              activeTab === 'dashboard' ? "bg-slate-800 text-white shadow-md" : "text-slate-400 hover:bg-slate-100 hover:text-slate-700"
            )}
          >
            <LayoutDashboard className="w-5 h-5" /> Dashboard
          </button>
          <button 
            onClick={() => setActiveTab('transactions')}
            className={cn(
              "w-full flex items-center gap-3 px-4 py-3.5 rounded-2xl font-medium transition-all",
              activeTab === 'transactions' ? "bg-slate-800 text-white shadow-md" : "text-slate-400 hover:bg-slate-100 hover:text-slate-700"
            )}
          >
            <ListTodo className="w-5 h-5" /> Transações
          </button>
          <button 
            onClick={() => setActiveTab('goals')}
            className={cn(
              "w-full flex items-center gap-3 px-4 py-3.5 rounded-2xl font-medium transition-all",
              activeTab === 'goals' ? "bg-slate-800 text-white shadow-md" : "text-slate-400 hover:bg-slate-100 hover:text-slate-700"
            )}
          >
            <Target className="w-5 h-5" /> Metas
          </button>
          <button 
            onClick={() => setActiveTab('clients')}
            className={cn(
              "w-full flex items-center gap-3 px-4 py-3.5 rounded-2xl font-medium transition-all",
              activeTab === 'clients' ? "bg-slate-800 text-white shadow-md" : "text-slate-400 hover:bg-slate-100 hover:text-slate-700"
            )}
          >
            <Users className="w-5 h-5" /> Clientes
          </button>
          <button 
            onClick={() => setActiveTab('investments')}
            className={cn(
              "w-full flex items-center gap-3 px-4 py-3.5 rounded-2xl font-medium transition-all",
              activeTab === 'investments' ? "bg-slate-800 text-white shadow-md" : "text-slate-400 hover:bg-slate-100 hover:text-slate-700"
            )}
          >
            <TrendingUp className="w-5 h-5" /> Investimentos
          </button>
          <button 
            onClick={() => setActiveTab('commands')}
            className={cn(
              "w-full flex items-center gap-3 px-4 py-3.5 rounded-2xl font-medium transition-all",
              activeTab === 'commands' ? "bg-slate-800 text-white shadow-md" : "text-slate-400 hover:bg-slate-100 hover:text-slate-700"
            )}
          >
            <Mic className="w-5 h-5" /> Comandos
          </button>
        </nav>

        <div className="p-4 border-t border-slate-100">
          <div className="bg-brand-50 p-4 rounded-2xl border border-brand-100">
            <p className="text-xs font-bold text-brand-600 uppercase tracking-wider mb-1">Dica do Dia</p>
            <p className="text-xs text-brand-700">Economize 10% do seu salário este mês para atingir sua meta mais rápido!</p>
          </div>
        </div>
      </aside>

      {/* --- MAIN CONTENT --- */}
      <main className="flex-1 flex flex-col h-screen overflow-hidden relative">
        
        {/* Header */}
        <header className="h-24 px-8 flex items-center justify-between z-20 sticky top-0 bg-surface/80 backdrop-blur-md">
          <div className="relative w-96 hidden md:block">
            <Search className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-400 w-5 h-5" />
            <input 
              type="text" 
              placeholder="Pesquisar transações..." 
              className="w-full bg-white border border-slate-200 rounded-full pl-12 pr-4 py-3 text-sm text-slate-700 focus:outline-none focus:border-brand-400 transition-all shadow-sm"
            />
          </div>
          
          <div className="flex items-center gap-4 ml-auto">
            <div className="flex items-center gap-3">
              <div className="text-right hidden sm:block">
                {isEditingName ? (
                  <input
                    autoFocus
                    type="text"
                    value={userName}
                    onChange={(e) => setUserName(e.target.value)}
                    onBlur={() => setIsEditingName(false)}
                    onKeyDown={(e) => e.key === 'Enter' && setIsEditingName(false)}
                    className="text-sm font-semibold text-slate-700 bg-slate-100 border-none rounded px-2 py-0.5 focus:ring-2 focus:ring-brand-400 outline-none w-32"
                  />
                ) : (
                  <p 
                    onClick={() => setIsEditingName(true)}
                    className="text-sm font-semibold text-slate-700 cursor-pointer hover:text-brand-600 transition-colors"
                  >
                    {userName}
                  </p>
                )}
                <p className="text-xs text-slate-400">Premium Member</p>
              </div>
              <div className="w-10 h-10 rounded-full bg-brand-100 text-brand-600 flex items-center justify-center font-bold text-sm">
                {getUserInitials(userName)}
              </div>
            </div>
          </div>
        </header>

        {/* Scrollable Area */}
        <div className="flex-1 overflow-y-auto px-4 md:px-8 pb-8">
          
          <AnimatePresence mode="wait">
            {activeTab === 'dashboard' && (
              <motion.div 
                key="dashboard"
                initial={{ opacity: 0, x: -20 }}
                animate={{ opacity: 1, x: 0 }}
                exit={{ opacity: 0, x: 20 }}
                className="space-y-6"
              >
                <div className="flex justify-between items-end">
                  <div>
                    <h1 className="text-2xl font-semibold text-slate-800">Bem-vindo de volta!</h1>
                    <p className="text-slate-400 text-sm">Aqui está o resumo das suas finanças hoje.</p>
                  </div>
                  <div className="flex gap-3">
                    <button 
                      onClick={exportTransactions}
                      className="bg-white text-slate-700 border border-slate-200 px-6 py-3 rounded-2xl font-semibold transition-all hover:bg-slate-50 flex items-center gap-2"
                    >
                      <FileDown className="w-5 h-5" /> Exportar XLS
                    </button>
                    <button 
                      onClick={() => setIsTxModalOpen(true)}
                      className="bg-brand-500 hover:bg-brand-600 text-white px-6 py-3 rounded-2xl font-semibold transition-all shadow-lg shadow-brand-500/20 flex items-center gap-2"
                    >
                      <Plus className="w-5 h-5" /> Novo Registro
                    </button>
                  </div>
                </div>

                <MonthlySummary 
                  income={monthlyStats.income} 
                  expense={monthlyStats.expense} 
                  balance={monthlyStats.balance} 
                />

                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-5 gap-4">
                  <BalanceCard 
                    title="Saldo Atual" 
                    amount={formatBRL(stats.balance)} 
                    icon={Wallet} 
                    iconBg="bg-blue-50 text-blue-500" 
                    valueColor={stats.balance >= 0 ? 'text-slate-800' : 'text-rose-500'}
                  />
                  <BalanceCard 
                    title="Metas Ativas" 
                    amount={goals.length.toString()} 
                    icon={Target} 
                    iconBg="bg-purple-50 text-purple-500" 
                  />
                  <BalanceCard 
                    title="Clientes" 
                    amount={clients.length.toString()} 
                    icon={Users} 
                    iconBg="bg-amber-50 text-amber-500" 
                    onClick={() => setActiveTab('clients')}
                  />
                  <BalanceCard 
                    title="Entradas Totais" 
                    amount={formatBRL(stats.income)} 
                    icon={TrendingUp} 
                    iconBg="bg-emerald-50 text-emerald-500" 
                    valueColor="text-emerald-500"
                  />
                  <BalanceCard 
                    title="Saídas Totais" 
                    amount={formatBRL(stats.expense)} 
                    icon={TrendingDown} 
                    iconBg="bg-rose-50 text-rose-500" 
                    valueColor="text-rose-500"
                  />
                </div>

                <div className="grid grid-cols-1 xl:grid-cols-3 gap-6">
                  {/* Main Charts Section */}
                  <div className="xl:col-span-2 space-y-6">
                    {/* Bar Chart */}
                    <div className="bg-white p-6 rounded-3xl shadow-soft border border-slate-100">
                      <div className="flex justify-between items-center mb-6">
                        <h2 className="text-lg font-semibold text-slate-800">Fluxo de Caixa Mensal</h2>
                        <div className="flex gap-2">
                          <div className="flex items-center gap-1.5">
                            <div className="w-3 h-3 rounded-full bg-brand-500" />
                            <span className="text-xs text-slate-400">Receitas</span>
                          </div>
                          <div className="flex items-center gap-1.5">
                            <div className="w-3 h-3 rounded-full bg-rose-500" />
                            <span className="text-xs text-slate-400">Despesas</span>
                          </div>
                        </div>
                      </div>
                      <div className="h-64 w-full">
                        {transactions.length === 0 ? (
                          <div className="h-full flex flex-col items-center justify-center text-slate-400 text-sm italic">
                            Adicione transações para ver o gráfico.
                          </div>
                        ) : (
                          <ResponsiveContainer width="100%" height="100%">
                            <BarChart data={chartData} margin={{ top: 0, right: 0, left: -20, bottom: 0 }} barSize={24} barGap={8}>
                              <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                              <XAxis 
                                dataKey="name" 
                                axisLine={false} 
                                tickLine={false} 
                                tick={{fill: '#94a3b8', fontSize: 12}} 
                                dy={10} 
                              />
                              <YAxis 
                                axisLine={false} 
                                tickLine={false} 
                                tick={{fill: '#94a3b8', fontSize: 12}} 
                                tickFormatter={(val) => `R$ ${val/1000}k`} 
                              />
                              <RechartsTooltip 
                                cursor={{fill: '#f8fafc'}} 
                                contentStyle={{borderRadius: '16px', border: 'none', boxShadow: '0 10px 25px -5px rgba(0,0,0,0.1)'}} 
                              />
                              <Bar dataKey="Receitas" fill="#14b8a6" radius={[6, 6, 6, 6]} />
                              <Bar dataKey="Despesas" fill="#f43f5e" radius={[6, 6, 6, 6]} />
                            </BarChart>
                          </ResponsiveContainer>
                        )}
                      </div>
                    </div>

                    {/* Line Chart */}
                    <div className="bg-white p-6 rounded-3xl shadow-soft border border-slate-100">
                      <div className="flex justify-between items-center mb-6">
                        <h2 className="text-lg font-semibold text-slate-800">Evolução do Saldo</h2>
                        <span className="text-xs text-slate-400">Últimas 10 movimentações</span>
                      </div>
                      <div className="h-64 w-full">
                        {balanceEvolutionData.length === 0 ? (
                          <div className="h-full flex flex-col items-center justify-center text-slate-400 text-sm italic">
                            Dados insuficientes para gerar o gráfico.
                          </div>
                        ) : (
                          <ResponsiveContainer width="100%" height="100%">
                            <AreaChart data={balanceEvolutionData} margin={{ top: 5, right: 5, left: -20, bottom: 5 }}>
                              <defs>
                                <linearGradient id="colorBalance" x1="0" y1="0" x2="0" y2="1">
                                  <stop offset="5%" stopColor="#3b82f6" stopOpacity={0.1}/>
                                  <stop offset="95%" stopColor="#3b82f6" stopOpacity={0}/>
                                </linearGradient>
                              </defs>
                              <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                              <XAxis 
                                dataKey="date" 
                                axisLine={false} 
                                tickLine={false} 
                                tick={{fill: '#94a3b8', fontSize: 10}} 
                              />
                              <YAxis 
                                axisLine={false} 
                                tickLine={false} 
                                tick={{fill: '#94a3b8', fontSize: 10}} 
                                tickFormatter={(val) => `R$ ${val}`}
                              />
                              <RechartsTooltip 
                                contentStyle={{borderRadius: '16px', border: 'none', boxShadow: '0 10px 25px -5px rgba(0,0,0,0.1)'}} 
                                formatter={(value: number) => formatBRL(value)}
                              />
                              <Area 
                                type="monotone" 
                                dataKey="balance" 
                                stroke="#3b82f6" 
                                strokeWidth={3} 
                                fillOpacity={1} 
                                fill="url(#colorBalance)"
                                dot={{ r: 4, fill: '#3b82f6', strokeWidth: 2, stroke: '#fff' }}
                                activeDot={{ r: 6, strokeWidth: 0 }}
                              />
                            </AreaChart>
                          </ResponsiveContainer>
                        )}
                      </div>
                    </div>

                    {/* Radar Chart Section */}
                    <div className="bg-white p-6 rounded-3xl shadow-soft border border-slate-100">
                      <div className="flex justify-between items-center mb-6">
                        <h2 className="text-lg font-semibold text-slate-800">Perfil de Gastos</h2>
                        <span className="text-xs text-slate-400">Distribuição por Categoria</span>
                      </div>
                      <div className="h-64 w-full">
                        {transactions.length === 0 ? (
                          <div className="h-full flex flex-col items-center justify-center text-slate-400 text-sm italic">
                            Adicione transações para ver o perfil.
                          </div>
                        ) : (
                          <ResponsiveContainer width="100%" height="100%">
                            <RadarChart cx="50%" cy="50%" outerRadius="80%" data={radarData}>
                              <PolarGrid stroke="#f1f5f9" />
                              <PolarAngleAxis dataKey="subject" tick={{fill: '#94a3b8', fontSize: 10}} />
                              <PolarRadiusAxis angle={30} domain={[0, 'auto']} tick={false} axisLine={false} />
                              <Radar
                                name="Gastos"
                                dataKey="A"
                                stroke="#8b5cf6"
                                fill="#8b5cf6"
                                fillOpacity={0.6}
                              />
                              <RechartsTooltip 
                                contentStyle={{borderRadius: '12px', border: 'none', boxShadow: '0 4px 12px rgba(0,0,0,0.1)'}} 
                                formatter={(value: number) => formatBRL(value)}
                              />
                            </RadarChart>
                          </ResponsiveContainer>
                        )}
                      </div>
                    </div>
                  </div>

                  {/* Goals Widget */}
                  <div className="bg-white p-6 rounded-3xl shadow-soft border border-slate-100">
                    <div className="flex justify-between items-center mb-6">
                      <h2 className="text-lg font-semibold text-slate-800">Metas</h2>
                      <button 
                        onClick={() => setActiveTab('goals')}
                        className="text-brand-500 text-xs font-bold hover:underline"
                      >
                        Ver todas
                      </button>
                    </div>
                    <div className="space-y-1">
                      {goals.length === 0 ? (
                        <p className="text-sm text-slate-400 text-center py-8">Nenhuma meta definida.</p>
                      ) : (
                        goals.slice(0, 3).map(g => (
                          <GoalProgressBar 
                            key={g.id} 
                            name={g.name} 
                            current={g.current} 
                            target={g.target} 
                            icon={g.icon} 
                          />
                        ))
                      )}
                    </div>
                    
                    <div className="mt-6 pt-6 border-t border-slate-50">
                      <h3 className="text-sm font-semibold text-slate-700 mb-4">Distribuição de Gastos</h3>
                      <div className="h-48 w-full">
                        {categoryData.length === 0 ? (
                          <div className="h-full flex items-center justify-center text-slate-400 text-xs italic">
                            Sem dados de despesas.
                          </div>
                        ) : (
                          <ResponsiveContainer width="100%" height="100%">
                            <PieChart>
                              <Pie
                                data={categoryData}
                                cx="50%"
                                cy="50%"
                                innerRadius={40}
                                outerRadius={60}
                                paddingAngle={5}
                                dataKey="value"
                              >
                                {categoryData.map((entry, index) => (
                                  <Cell key={`cell-${index}`} fill={entry.color} />
                                ))}
                              </Pie>
                              <RechartsTooltip 
                                contentStyle={{borderRadius: '12px', border: 'none', boxShadow: '0 4px 12px rgba(0,0,0,0.1)'}} 
                                formatter={(value: number) => formatBRL(value)}
                              />
                            </PieChart>
                          </ResponsiveContainer>
                        )}
                      </div>
                      <div className="grid grid-cols-2 gap-2 mt-2">
                        {categoryData.slice(0, 4).map((cat, i) => (
                          <div key={i} className="flex items-center gap-2">
                            <div className="w-2 h-2 rounded-full" style={{ backgroundColor: cat.color }} />
                            <span className="text-[10px] text-slate-500 truncate">{cat.name}</span>
                          </div>
                        ))}
                      </div>
                    </div>
                  </div>

                  {/* Investments Widget */}
                  <div className="bg-white p-6 rounded-3xl shadow-soft border border-slate-100">
                    <div className="flex justify-between items-center mb-6">
                      <h2 className="text-lg font-semibold text-slate-800">Investimentos</h2>
                      <button 
                        onClick={() => setActiveTab('investments')}
                        className="text-brand-500 text-xs font-bold hover:underline"
                      >
                        Ver detalhes
                      </button>
                    </div>
                    
                    <div className="space-y-4">
                      {investments.length === 0 ? (
                        <p className="text-sm text-slate-400 text-center py-8">Nenhum investimento cadastrado.</p>
                      ) : (
                        <>
                          <div className="p-4 bg-emerald-50 rounded-2xl border border-emerald-100">
                            <p className="text-[10px] uppercase tracking-wider font-bold text-emerald-600 opacity-70">Patrimônio Atual</p>
                            <p className="text-2xl font-bold text-emerald-900 leading-tight">
                              {formatBRL(totalInvestmentsCurrentValue)}
                            </p>
                            <div className="flex items-center gap-1 mt-1">
                              <TrendingUp className="w-3 h-3 text-emerald-500" />
                              <span className="text-[10px] font-bold text-emerald-600">
                                {totalInvestmentsReturnPercent.toFixed(1)}% de retorno total
                              </span>
                            </div>
                          </div>

                          <div className="space-y-3">
                            <h3 className="text-xs font-bold text-slate-400 uppercase tracking-widest">Principais Ativos</h3>
                            {investments.slice(0, 3).map(inv => (
                              <div key={inv.id} className="flex justify-between items-center p-3 bg-slate-50 rounded-xl border border-slate-100">
                                <div>
                                  <p className="text-xs font-bold text-slate-700">{inv.name}</p>
                                  <p className="text-[10px] text-slate-400">{inv.type}</p>
                                </div>
                                <div className="text-right">
                                  <p className="text-xs font-bold text-slate-800">{formatBRL(inv.currentValue)}</p>
                                  <p className={cn(
                                    "text-[10px] font-bold",
                                    inv.currentValue >= inv.amount ? "text-emerald-500" : "text-rose-500"
                                  )}>
                                    {inv.currentValue >= inv.amount ? '+' : ''}{(((inv.currentValue - inv.amount) / inv.amount) * 100).toFixed(1)}%
                                  </p>
                                </div>
                              </div>
                            ))}
                          </div>
                        </>
                      )}
                    </div>
                  </div>
                </div>

                {/* Recent Transactions */}
                <div className="bg-white p-6 rounded-3xl shadow-soft border border-slate-100">
                  <div className="flex justify-between items-center mb-6">
                    <h2 className="text-lg font-semibold text-slate-800">Transações Recentes</h2>
                    <button 
                      onClick={() => setActiveTab('transactions')}
                      className="text-brand-500 text-xs font-bold hover:underline"
                    >
                      Ver histórico completo
                    </button>
                  </div>
                  <div className="overflow-x-auto">
                    <table className="w-full text-left">
                      <thead>
                        <tr className="text-slate-400 text-xs uppercase border-b border-slate-50">
                          <th className="pb-4 font-medium">Descrição</th>
                          <th className="pb-4 font-medium">Categoria</th>
                          <th className="pb-4 font-medium">Data</th>
                          <th className="pb-4 font-medium text-right">Valor</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-50">
                        {transactions.length === 0 ? (
                          <tr>
                            <td colSpan={4} className="py-8 text-center text-slate-400 text-sm italic">
                              Nenhuma transação registrada.
                            </td>
                          </tr>
                        ) : (
                          transactions.slice(0, 5).map(tx => (
                            <tr key={tx.id} className="group hover:bg-slate-50/50 transition-colors">
                              <td className="py-4 font-medium text-slate-700">{tx.description}</td>
                              <td className="py-4">
                                <span className="bg-slate-100 text-slate-500 px-2.5 py-1 rounded-lg text-[10px] font-bold uppercase tracking-wider">
                                  {tx.category}
                                </span>
                              </td>
                              <td className="py-4 text-sm text-slate-400">{formatDate(tx.date)}</td>
                              <td className={cn(
                                "py-4 text-right font-bold",
                                tx.type === 'INCOME' ? "text-emerald-500" : "text-slate-700"
                              )}>
                                {tx.type === 'INCOME' ? '+' : '-'}{formatBRL(tx.amount)}
                              </td>
                            </tr>
                          ))
                        )}
                      </tbody>
                    </table>
                  </div>
                </div>
              </motion.div>
            )}

            {activeTab === 'transactions' && (
              <motion.div 
                key="transactions"
                initial={{ opacity: 0, x: -20 }}
                animate={{ opacity: 1, x: 0 }}
                exit={{ opacity: 0, x: 20 }}
                className="bg-white p-8 rounded-4xl shadow-soft border border-slate-100"
              >
                <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4 mb-8">
                  <div>
                    <h2 className="text-2xl font-bold text-slate-800">Histórico de Transações</h2>
                    <p className="text-slate-400 text-sm">Gerencie todos os seus registros financeiros.</p>
                  </div>
                  <div className="flex gap-3">
                    <button 
                      onClick={exportTransactions}
                      className="bg-white text-slate-700 border border-slate-200 px-5 py-2.5 rounded-2xl text-sm font-semibold flex items-center gap-2 hover:bg-slate-50 transition-colors"
                    >
                      <FileDown className="w-4 h-4" /> Exportar XLS
                    </button>
                    <button 
                      onClick={() => setIsTxModalOpen(true)}
                      className="bg-slate-800 text-white px-5 py-2.5 rounded-2xl text-sm font-semibold flex items-center gap-2 shadow-lg shadow-slate-800/20"
                    >
                      <Plus className="w-4 h-4" /> Adicionar
                    </button>
                  </div>
                </div>

                {/* Filters Bar */}
                <div className="grid grid-cols-1 sm:grid-cols-3 gap-4 mb-8 p-4 bg-slate-50 rounded-3xl border border-slate-100">
                  <div className="space-y-1.5">
                    <label className="text-[10px] font-bold text-slate-400 uppercase tracking-widest ml-1">Tipo</label>
                    <select 
                      value={filterType}
                      onChange={(e) => setFilterType(e.target.value as any)}
                      className="w-full bg-white border border-slate-200 rounded-xl px-4 py-2 text-sm outline-none focus:border-brand-400 transition-all"
                    >
                      <option value="ALL">Todos os Tipos</option>
                      <option value="INCOME">Entradas</option>
                      <option value="EXPENSE">Saídas</option>
                    </select>
                  </div>

                  <div className="space-y-1.5">
                    <label className="text-[10px] font-bold text-slate-400 uppercase tracking-widest ml-1">Categoria</label>
                    <select 
                      value={filterCategory}
                      onChange={(e) => setFilterCategory(e.target.value)}
                      className="w-full bg-white border border-slate-200 rounded-xl px-4 py-2 text-sm outline-none focus:border-brand-400 transition-all"
                    >
                      <option value="ALL">Todas as Categorias</option>
                      <option value="Geral">Geral</option>
                      <option value="Alimentação">Alimentação</option>
                      <option value="Transporte">Transporte</option>
                      <option value="Lazer">Lazer</option>
                      <option value="Saúde">Saúde</option>
                      <option value="Educação">Educação</option>
                      <option value="Salário">Salário</option>
                      <option value="Investimentos">Investimentos</option>
                    </select>
                  </div>

                  <div className="space-y-1.5">
                    <label className="text-[10px] font-bold text-slate-400 uppercase tracking-widest ml-1">Período</label>
                    <select 
                      value={filterPeriod}
                      onChange={(e) => setFilterPeriod(e.target.value)}
                      className="w-full bg-white border border-slate-200 rounded-xl px-4 py-2 text-sm outline-none focus:border-brand-400 transition-all"
                    >
                      <option value="all">Todo o Período</option>
                      <option value="today">Hoje</option>
                      <option value="week">Últimos 7 dias</option>
                      <option value="month">Este Mês</option>
                      <option value="last30">Últimos 30 dias</option>
                    </select>
                  </div>
                </div>
                
                <div className="overflow-x-auto">
                  <table className="w-full text-left">
                    <thead>
                      <tr className="text-slate-400 text-xs uppercase border-b border-slate-100">
                        <th className="pb-4 font-bold tracking-widest">Data</th>
                        <th className="pb-4 font-bold tracking-widest">Descrição</th>
                        <th className="pb-4 font-bold tracking-widest">Categoria</th>
                        <th className="pb-4 font-bold tracking-widest text-right">Valor</th>
                        <th className="pb-4 font-bold tracking-widest text-center">Ações</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-50">
                      {filteredTransactions.length === 0 ? (
                        <tr><td colSpan={5} className="py-12 text-center text-slate-400">Nenhum registro encontrado com os filtros aplicados.</td></tr>
                      ) : (
                        filteredTransactions.map(tx => (
                          <tr 
                            key={tx.id} 
                            onClick={() => setSelectedTransaction(tx)}
                            className="hover:bg-slate-50/50 transition-colors cursor-pointer group"
                          >
                            <td className="py-5 text-sm text-slate-500">{formatDate(tx.date)}</td>
                            <td className="py-5 font-semibold text-slate-700">{tx.description}</td>
                            <td className="py-5">
                              <span className="bg-slate-100 text-slate-600 px-3 py-1 rounded-full text-xs font-medium">
                                {tx.category}
                              </span>
                            </td>
                            <td className={cn(
                              "py-5 text-right font-bold",
                              tx.type === 'INCOME' ? "text-emerald-500" : "text-slate-700"
                            )}>
                              {tx.type === 'INCOME' ? '+' : '-'}{formatBRL(tx.amount)}
                            </td>
                            <td className="py-5 text-center">
                              <button 
                                onClick={(e) => {
                                  e.stopPropagation();
                                  deleteTransaction(tx.id);
                                }}
                                className="text-slate-300 hover:text-rose-500 transition-colors p-2"
                              >
                                <Trash2 className="w-5 h-5" />
                              </button>
                            </td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              </motion.div>
            )}

            {activeTab === 'clients' && (
              <motion.div 
                key="clients"
                initial={{ opacity: 0, x: -20 }}
                animate={{ opacity: 1, x: 0 }}
                exit={{ opacity: 0, x: 20 }}
                className="bg-white p-8 rounded-4xl shadow-soft border border-slate-100"
              >
                <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4 mb-8">
                  <div className="flex items-center gap-6">
                    <div>
                      <h2 className="text-2xl font-bold text-slate-800">Seus Clientes</h2>
                      <p className="text-slate-400 text-sm">Gerencie sua base de clientes e serviços prestados.</p>
                    </div>
                    <div className="hidden sm:flex items-center gap-3 bg-brand-50 border border-brand-100 px-4 py-2 rounded-2xl">
                      <div className="bg-brand-500 p-2 rounded-xl text-white">
                        <Users className="w-4 h-4" />
                      </div>
                      <div>
                        <p className="text-[10px] uppercase tracking-wider font-bold text-brand-600 opacity-70">Saldo Total de Clientes</p>
                        <p className="text-lg font-bold text-brand-900 leading-tight">{formatBRL(totalClientsValue)}</p>
                      </div>
                    </div>
                  </div>
                  <div className="flex gap-3">
                    <button 
                      onClick={exportClients}
                      className="bg-white text-slate-700 border border-slate-200 px-5 py-2.5 rounded-2xl text-sm font-semibold flex items-center gap-2 hover:bg-slate-50 transition-colors"
                    >
                      <FileDown className="w-4 h-4" /> Exportar XLS
                    </button>
                    <button 
                      onClick={() => setIsClientModalOpen(true)}
                      className="bg-brand-500 text-white px-6 py-3 rounded-2xl font-semibold shadow-lg shadow-brand-500/20 flex items-center gap-2"
                    >
                      <Plus className="w-5 h-5" /> Novo Cliente
                    </button>
                  </div>
                </div>

                <div className="overflow-x-auto">
                  <table className="w-full text-left">
                    <thead>
                      <tr className="text-slate-400 text-xs uppercase border-b border-slate-100">
                        <th className="pb-4 font-bold tracking-widest">Nome</th>
                        <th className="pb-4 font-bold tracking-widest">Serviço</th>
                        <th className="pb-4 font-bold tracking-widest">Descrição</th>
                        <th className="pb-4 font-bold tracking-widest text-right">Valor</th>
                        <th className="pb-4 font-bold tracking-widest text-center">Ações</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-50">
                      {clients.length === 0 ? (
                        <tr><td colSpan={5} className="py-12 text-center text-slate-400">Nenhum cliente cadastrado ainda.</td></tr>
                      ) : (
                        clients.map(client => (
                          <tr key={client.id} className="hover:bg-slate-50/50 transition-colors group">
                            <td className="py-5 font-semibold text-slate-700">{client.name}</td>
                            <td className="py-5">
                              <span className="bg-amber-100 text-amber-700 px-3 py-1 rounded-full text-xs font-medium">
                                {client.service}
                              </span>
                            </td>
                            <td className="py-5 text-sm text-slate-500 max-w-xs truncate">{client.description}</td>
                            <td className="py-5 text-right font-bold text-slate-700">
                              {formatBRL(client.value)}
                            </td>
                            <td className="py-5 text-center">
                              <button 
                                onClick={() => deleteClient(client.id)}
                                className="text-slate-300 hover:text-rose-500 transition-colors p-2"
                              >
                                <Trash2 className="w-5 h-5" />
                              </button>
                            </td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              </motion.div>
            )}

            {activeTab === 'goals' && (
              <motion.div 
                key="goals"
                initial={{ opacity: 0, x: -20 }}
                animate={{ opacity: 1, x: 0 }}
                exit={{ opacity: 0, x: 20 }}
              >
                <div className="flex justify-between items-center mb-8">
                  <div>
                    <h2 className="text-2xl font-bold text-slate-800">Suas Metas</h2>
                    <p className="text-slate-400 text-sm">Acompanhe seu progresso e realize seus sonhos.</p>
                  </div>
                  <button 
                    onClick={() => setIsGoalModalOpen(true)}
                    className="bg-brand-500 text-white px-6 py-3 rounded-2xl font-semibold shadow-lg shadow-brand-500/20"
                  >
                    Nova Meta
                  </button>
                </div>

                <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-6">
                  {goals.length === 0 && (
                    <div className="col-span-full py-20 text-center">
                      <Target className="w-12 h-12 text-slate-200 mx-auto mb-4" />
                      <p className="text-slate-400">Você ainda não definiu nenhuma meta.</p>
                    </div>
                  )}
                  {goals.map(g => (
                    <motion.div 
                      layout
                      key={g.id} 
                      className="bg-white p-6 rounded-4xl shadow-soft border border-slate-100"
                    >
                      <GoalProgressBar 
                        name={g.name} 
                        current={g.current} 
                        target={g.target} 
                        icon={g.icon} 
                      />
                      <div className="flex gap-2 mt-4">
                        <button 
                          onClick={() => setGoals(goals.filter(goal => goal.id !== g.id))}
                          className="flex-1 py-2.5 text-xs font-bold text-rose-500 hover:bg-rose-50 rounded-xl transition-colors"
                        >
                          Excluir
                        </button>
                      </div>
                    </motion.div>
                  ))}
                </div>
              </motion.div>
            )}

            {activeTab === 'investments' && (
              <motion.div 
                key="investments"
                initial={{ opacity: 0, x: -20 }}
                animate={{ opacity: 1, x: 0 }}
                exit={{ opacity: 0, x: 20 }}
                className="bg-white p-8 rounded-4xl shadow-soft border border-slate-100"
              >
                <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4 mb-8">
                  <div className="flex items-center gap-6">
                    <div>
                      <h2 className="text-2xl font-bold text-slate-800">Sua Carteira</h2>
                      <p className="text-slate-400 text-sm">Acompanhe a evolução do seu patrimônio.</p>
                    </div>
                    <div className="hidden sm:flex items-center gap-3 bg-emerald-50 border border-emerald-100 px-4 py-2 rounded-2xl">
                      <div className="bg-emerald-500 p-2 rounded-xl text-white">
                        <TrendingUp className="w-4 h-4" />
                      </div>
                      <div>
                        <p className="text-[10px] uppercase tracking-wider font-bold text-emerald-600 opacity-70">Patrimônio Total</p>
                        <p className="text-lg font-bold text-emerald-900 leading-tight">{formatBRL(totalInvestmentsCurrentValue)}</p>
                      </div>
                    </div>
                  </div>
                  <div className="flex gap-3">
                    <button 
                      onClick={exportInvestments}
                      className="bg-white text-slate-700 border border-slate-200 px-5 py-2.5 rounded-2xl text-sm font-semibold flex items-center gap-2 hover:bg-slate-50 transition-colors"
                    >
                      <FileDown className="w-4 h-4" /> Exportar XLS
                    </button>
                    <button 
                      onClick={() => setIsInvestmentModalOpen(true)}
                      className="bg-emerald-500 text-white px-6 py-3 rounded-2xl font-semibold shadow-lg shadow-emerald-500/20 flex items-center gap-2"
                    >
                      <Plus className="w-5 h-5" /> Novo Ativo
                    </button>
                  </div>
                </div>

                <div className="overflow-x-auto">
                  <table className="w-full text-left">
                    <thead>
                      <tr className="text-slate-400 text-xs uppercase border-b border-slate-100">
                        <th className="pb-4 font-bold tracking-widest">Ativo</th>
                        <th className="pb-4 font-bold tracking-widest">Tipo</th>
                        <th className="pb-4 font-bold tracking-widest text-right">Investido</th>
                        <th className="pb-4 font-bold tracking-widest text-right">Atual</th>
                        <th className="pb-4 font-bold tracking-widest text-right">Retorno</th>
                        <th className="pb-4 font-bold tracking-widest text-center">Ações</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-50">
                      {investments.length === 0 ? (
                        <tr><td colSpan={6} className="py-12 text-center text-slate-400">Nenhum investimento cadastrado ainda.</td></tr>
                      ) : (
                        investments.map(inv => {
                          const profit = inv.currentValue - inv.amount;
                          const profitPercent = (profit / inv.amount) * 100;
                          return (
                            <tr key={inv.id} className="hover:bg-slate-50/50 transition-colors group">
                              <td className="py-5 font-semibold text-slate-700">{inv.name}</td>
                              <td className="py-5">
                                <span className="bg-slate-100 text-slate-600 px-3 py-1 rounded-full text-xs font-medium">
                                  {inv.type}
                                </span>
                              </td>
                              <td className="py-5 text-right text-slate-500">{formatBRL(inv.amount)}</td>
                              <td className="py-5 text-right font-bold text-slate-700">{formatBRL(inv.currentValue)}</td>
                              <td className="py-5 text-right">
                                <div className={cn(
                                  "flex items-center justify-end gap-1 font-bold",
                                  profit >= 0 ? "text-emerald-500" : "text-rose-500"
                                )}>
                                  {profit >= 0 ? <TrendingUp className="w-3 h-3" /> : <TrendingDown className="w-3 h-3" />}
                                  {profitPercent.toFixed(1)}%
                                </div>
                              </td>
                              <td className="py-5 text-center">
                                <button 
                                  onClick={() => deleteInvestment(inv.id)}
                                  className="text-slate-300 hover:text-rose-500 transition-colors p-2"
                                >
                                  <Trash2 className="w-5 h-5" />
                                </button>
                              </td>
                            </tr>
                          );
                        })
                      )}
                    </tbody>
                  </table>
                </div>
              </motion.div>
            )}

            {activeTab === 'commands' && (
              <motion.div 
                key="commands"
                initial={{ opacity: 0, x: -20 }}
                animate={{ opacity: 1, x: 0 }}
                exit={{ opacity: 0, x: 20 }}
                className="space-y-8"
              >
                <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4">
                  <div>
                    <h2 className="text-2xl font-bold text-slate-800">Guia de Comandos de Voz</h2>
                    <p className="text-slate-400 text-sm">Aprenda a controlar o Valora Finance usando apenas a sua voz.</p>
                  </div>
                  <div className={cn(
                    "px-4 py-2 rounded-2xl flex items-center gap-2 font-bold text-sm",
                    isListening ? "bg-rose-50 text-rose-500 animate-pulse" : "bg-brand-50 text-brand-500"
                  )}>
                    <Mic className="w-4 h-4" />
                    {isListening ? "Microfone Ativo" : "Microfone Desativado"}
                  </div>
                </div>

                <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6">
                  <div className="bg-white p-8 rounded-4xl shadow-soft border border-slate-100 space-y-6">
                    <div className="w-12 h-12 bg-blue-50 text-blue-500 rounded-2xl flex items-center justify-center">
                      <LayoutDashboard className="w-6 h-6" />
                    </div>
                    <h3 className="text-lg font-bold text-slate-800">Navegação</h3>
                    <ul className="space-y-3">
                      <li className="flex items-center gap-3 text-slate-600 text-sm">
                        <span className="bg-slate-100 px-2 py-1 rounded-lg font-mono text-xs">"Dashboard"</span>
                        <span>Ir para o Início</span>
                      </li>
                      <li className="flex items-center gap-3 text-slate-600 text-sm">
                        <span className="bg-slate-100 px-2 py-1 rounded-lg font-mono text-xs">"Transações"</span>
                        <span>Ver extrato completo</span>
                      </li>
                      <li className="flex items-center gap-3 text-slate-600 text-sm">
                        <span className="bg-slate-100 px-2 py-1 rounded-lg font-mono text-xs">"Metas"</span>
                        <span>Ver seus objetivos</span>
                      </li>
                      <li className="flex items-center gap-3 text-slate-600 text-sm">
                        <span className="bg-slate-100 px-2 py-1 rounded-lg font-mono text-xs">"Investimentos"</span>
                        <span>Ver sua carteira</span>
                      </li>
                      <li className="flex items-center gap-3 text-slate-600 text-sm">
                        <span className="bg-slate-100 px-2 py-1 rounded-lg font-mono text-xs">"Clientes"</span>
                        <span>Gestão de clientes</span>
                      </li>
                    </ul>
                  </div>

                  <div className="bg-white p-8 rounded-4xl shadow-soft border border-slate-100 space-y-6">
                    <div className="w-12 h-12 bg-emerald-50 text-emerald-500 rounded-2xl flex items-center justify-center">
                      <Plus className="w-6 h-6" />
                    </div>
                    <h3 className="text-lg font-bold text-slate-800">Criação Rápida</h3>
                    <ul className="space-y-4">
                      <li className="space-y-2">
                        <p className="text-xs font-bold text-slate-400 uppercase tracking-widest">Transações</p>
                        <p className="text-sm text-slate-600 italic leading-relaxed">
                          "Adicionar transação de <span className="text-brand-500 font-bold">50 reais</span> para <span className="text-brand-500 font-bold">almoço</span>"
                        </p>
                      </li>
                      <li className="space-y-2">
                        <p className="text-xs font-bold text-slate-400 uppercase tracking-widest">Metas</p>
                        <p className="text-sm text-slate-600 italic leading-relaxed">
                          "Nova meta de <span className="text-brand-500 font-bold">5000 reais</span> para <span className="text-brand-500 font-bold">viagem</span>"
                        </p>
                      </li>
                      <li className="space-y-2">
                        <p className="text-xs font-bold text-slate-400 uppercase tracking-widest">Investimentos</p>
                        <p className="text-sm text-slate-600 italic leading-relaxed">
                          "Novo investimento de <span className="text-brand-500 font-bold">1000 reais</span> em <span className="text-brand-500 font-bold">Tesouro</span>"
                        </p>
                      </li>
                      <li className="space-y-2">
                        <p className="text-xs font-bold text-slate-400 uppercase tracking-widest">Parcelamento</p>
                        <p className="text-sm text-slate-600 italic leading-relaxed">
                          "Transação de <span className="text-brand-500 font-bold">100 reais</span> para <span className="text-brand-500 font-bold">mercado</span> em <span className="text-brand-500 font-bold">3 parcelas</span>"
                        </p>
                      </li>
                      <li className="space-y-2">
                        <p className="text-xs font-bold text-slate-400 uppercase tracking-widest">Assistente Conversacional</p>
                        <p className="text-sm text-slate-600 italic leading-relaxed">
                          Diga <span className="text-brand-500 font-bold">"Nova transação"</span> e a assistente irá te guiar passo a passo para preencher o valor, descrição e categoria.
                        </p>
                      </li>
                    </ul>
                  </div>

                  <div className="bg-white p-8 rounded-4xl shadow-soft border border-slate-100 space-y-6">
                    <div className="w-12 h-12 bg-amber-50 text-amber-500 rounded-2xl flex items-center justify-center">
                      <Mic className="w-6 h-6" />
                    </div>
                    <h3 className="text-lg font-bold text-slate-800">Ações do Sistema</h3>
                    <ul className="space-y-3">
                      <li className="flex items-center gap-3 text-slate-600 text-sm">
                        <span className="bg-slate-100 px-2 py-1 rounded-lg font-mono text-xs">"Salvar"</span>
                        <span>Confirma qualquer formulário</span>
                      </li>
                      <li className="flex items-center gap-3 text-slate-600 text-sm">
                        <span className="bg-slate-100 px-2 py-1 rounded-lg font-mono text-xs">"Fechar"</span>
                        <span>Cancela ou fecha modais</span>
                      </li>
                      <li className="flex items-center gap-3 text-slate-600 text-sm">
                        <span className="bg-slate-100 px-2 py-1 rounded-lg font-mono text-xs">"Exportar"</span>
                        <span>Baixa relatório em Excel</span>
                      </li>
                      <li className="flex items-center gap-3 text-slate-600 text-sm">
                        <span className="bg-slate-100 px-2 py-1 rounded-lg font-mono text-xs">"Excluir"</span>
                        <span>Remove o item selecionado</span>
                      </li>
                      <li className="flex items-center gap-3 text-slate-600 text-sm">
                        <span className="bg-slate-100 px-2 py-1 rounded-lg font-mono text-xs">"Desativar voz"</span>
                        <span>Desliga o microfone</span>
                      </li>
                    </ul>
                  </div>
                </div>

                <div className="bg-white p-8 rounded-4xl shadow-soft border border-slate-100">
                  <div className="flex items-center gap-4 mb-8">
                    <div className="w-12 h-12 bg-brand-50 text-brand-500 rounded-2xl flex items-center justify-center">
                      <Settings className="w-6 h-6" />
                    </div>
                    <div>
                      <h3 className="text-xl font-bold text-slate-800">Personalizar Comandos</h3>
                      <p className="text-slate-400 text-sm">Edite as palavras-chave que ativam cada ação.</p>
                    </div>
                  </div>

                  <div className="grid grid-cols-1 md:grid-cols-2 gap-8">
                    {(Object.keys(voiceCommands) as Array<keyof VoiceCommands>).map((key) => (
                      <div key={key} className="space-y-3 p-6 rounded-3xl bg-slate-50/50 border border-slate-100 hover:border-brand-200 transition-colors">
                        <div className="flex justify-between items-center">
                          <label className="text-sm font-bold text-slate-700 uppercase tracking-wider">
                            {key === 'NAV_DASHBOARD' ? 'Ir para Dashboard' :
                             key === 'NAV_TRANSACTIONS' ? 'Ir para Transações' :
                             key === 'NAV_GOALS' ? 'Ir para Metas' :
                             key === 'NAV_CLIENTS' ? 'Ir para Clientes' :
                             key === 'NAV_INVESTMENTS' ? 'Ir para Investimentos' :
                             key === 'NAV_COMMANDS' ? 'Ir para Comandos' :
                             key === 'CONFIRM' ? 'Confirmar/Salvar' :
                             key === 'CANCEL' ? 'Cancelar/Fechar' :
                             key === 'ADD_TRANSACTION' ? 'Nova Transação' :
                             key === 'ADD_GOAL' ? 'Nova Meta' :
                             key === 'ADD_CLIENT' ? 'Novo Cliente' :
                             key === 'ADD_INVESTMENT' ? 'Novo Investimento' : key}
                          </label>
                        </div>
                        <div className="flex flex-wrap gap-2">
                          {voiceCommands[key].map((trigger, index) => (
                            <span 
                              key={index} 
                              className="bg-white border border-slate-200 text-slate-600 px-3 py-1.5 rounded-xl text-xs font-medium flex items-center gap-2 group shadow-sm"
                            >
                              {trigger}
                              <button 
                                onClick={() => {
                                  const newTriggers = voiceCommands[key].filter((_, i) => i !== index);
                                  setVoiceCommands({ ...voiceCommands, [key]: newTriggers });
                                }}
                                className="text-slate-300 hover:text-rose-500 transition-colors"
                              >
                                <X className="w-3 h-3" />
                              </button>
                            </span>
                          ))}
                          <button 
                            onClick={() => {
                              const newTrigger = prompt('Digite a nova palavra-chave:');
                              if (newTrigger && !voiceCommands[key].includes(newTrigger.toLowerCase())) {
                                setVoiceCommands({ 
                                  ...voiceCommands, 
                                  [key]: [...voiceCommands[key], newTrigger.toLowerCase()] 
                                });
                              }
                            }}
                            className="bg-brand-500 text-white px-3 py-1.5 rounded-xl text-xs font-bold hover:bg-brand-600 transition-colors flex items-center gap-1 shadow-sm shadow-brand-200"
                          >
                            <Plus className="w-3 h-3" /> Adicionar
                          </button>
                        </div>
                      </div>
                    ))}
                  </div>
                  
                  <div className="mt-8 pt-8 border-t border-slate-100 flex justify-end">
                    <button 
                      onClick={() => {
                        if (confirm('Deseja restaurar todos os comandos para o padrão?')) {
                          const defaultCommands: VoiceCommands = {
                            NAV_DASHBOARD: ['dashboard', 'início', 'home'],
                            NAV_TRANSACTIONS: ['transações', 'extrato', 'histórico'],
                            NAV_GOALS: ['metas', 'objetivos', 'planos'],
                            NAV_CLIENTS: ['clientes', 'contatos'],
                            NAV_INVESTMENTS: ['investimentos', 'carteira', 'ativos'],
                            NAV_COMMANDS: ['comandos', 'ajuda', 'voz'],
                            CONFIRM: ['confirmar', 'salvar', 'concluir', 'ok', 'pode salvar', 'está certo'],
                            CANCEL: ['cancelar', 'fechar', 'parar', 'esquece', 'não'],
                            ADD_TRANSACTION: ['nova transação', 'adicionar transação', 'novo gasto', 'novo ganho'],
                            ADD_GOAL: ['nova meta', 'adicionar meta', 'novo objetivo'],
                            ADD_CLIENT: ['novo cliente', 'adicionar cliente', 'cadastrar cliente'],
                            ADD_INVESTMENT: ['novo investimento', 'adicionar investimento', 'registrar investimento'],
                          };
                          setVoiceCommands(defaultCommands);
                        }
                      }}
                      className="text-slate-400 hover:text-slate-600 text-sm font-medium transition-colors"
                    >
                      Restaurar Padrões
                    </button>
                  </div>
                </div>

                <div className="bg-brand-500 p-10 rounded-4xl text-white relative overflow-hidden">
                  <div className="relative z-10 max-w-2xl">
                    <h3 className="text-2xl font-bold mb-4">Dica de Especialista</h3>
                    <p className="text-brand-100 leading-relaxed">
                      Você pode falar naturalmente. O sistema está treinado para identificar valores e descrições mesmo em frases longas. Tente ser direto para melhores resultados, como: "Nova transação de 30 reais para café".
                    </p>
                  </div>
                  <Mic className="absolute -right-10 -bottom-10 w-64 h-64 text-brand-400/20 rotate-12" />
                </div>
              </motion.div>
            )}
          </AnimatePresence>

        </div>
      </main>

      {/* --- MODALS --- */}
      
      {/* Client Registration Side Panel */}
      <AnimatePresence>
        {isClientModalOpen && (
          <div className="fixed inset-0 z-50 flex justify-end">
            <motion.div 
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              onClick={() => {
                setIsClientModalOpen(false);
                setVoiceData({});
                setConversationStep('idle');
              }}
              className="absolute inset-0 bg-slate-900/40 backdrop-blur-sm"
            />
            <motion.div 
              initial={{ x: '100%' }}
              animate={{ x: 0 }}
              exit={{ x: '100%' }}
              transition={{ type: 'spring', damping: 25, stiffness: 200 }}
              className="bg-white w-full max-w-md h-full shadow-2xl relative z-10 flex flex-col"
            >
              <div className="p-8 border-b border-slate-100 flex justify-between items-center">
                <h3 className="text-xl font-bold text-slate-800">Cadastrar Cliente</h3>
                <button 
                  onClick={() => {
                    setIsClientModalOpen(false);
                    setVoiceData({});
                    setConversationStep('idle');
                  }}
                  className="text-slate-400 hover:text-slate-700 p-2 rounded-full hover:bg-slate-50 transition-colors"
                >
                  <X className="w-6 h-6" />
                </button>
              </div>

              <div className="flex-1 overflow-y-auto p-8">
                <form ref={clientFormRef} onSubmit={handleAddClient} className="space-y-6">
                  <div className="space-y-1.5">
                    <label className="text-xs font-bold text-slate-400 uppercase tracking-widest ml-1">Nome do Cliente</label>
                    <input 
                      required 
                      name="name" 
                      type="text" 
                      defaultValue={voiceData.name || ""}
                      placeholder="Ex: João Silva ou Empresa S.A." 
                      className="w-full bg-slate-50 border border-slate-100 rounded-2xl px-4 py-4 outline-none focus:border-brand-400 transition-all"
                    />
                  </div>

                  <div className="space-y-1.5">
                    <label className="text-xs font-bold text-slate-400 uppercase tracking-widest ml-1">Serviço Prestado</label>
                    <input 
                      required 
                      name="service" 
                      type="text" 
                      defaultValue={voiceData.description || ""}
                      placeholder="Ex: Consultoria, Design, Desenvolvimento..." 
                      className="w-full bg-slate-50 border border-slate-100 rounded-2xl px-4 py-4 outline-none focus:border-brand-400 transition-all"
                    />
                  </div>

                  <div className="space-y-1.5">
                    <label className="text-xs font-bold text-slate-400 uppercase tracking-widest ml-1">Valor do Contrato/Serviço</label>
                    <div className="relative">
                      <span className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-400 font-bold">R$</span>
                      <input 
                        required 
                        name="value" 
                        type="number" 
                        step="0.01" 
                        defaultValue={voiceData.amount || ""}
                        placeholder="0,00" 
                        className="w-full bg-slate-50 border border-slate-100 rounded-2xl pl-12 pr-4 py-4 text-xl font-bold outline-none focus:border-brand-400 transition-all"
                      />
                    </div>
                  </div>

                  <div className="space-y-1.5">
                    <label className="text-xs font-bold text-slate-400 uppercase tracking-widest ml-1">Descrição</label>
                    <textarea 
                      required 
                      name="description" 
                      rows={4}
                      placeholder="Descreva os detalhes do serviço ou contrato..." 
                      className="w-full bg-slate-50 border border-slate-100 rounded-2xl px-4 py-4 outline-none focus:border-brand-400 transition-all resize-none"
                    />
                  </div>

                  <button 
                    type="submit" 
                    className="w-full bg-brand-500 hover:bg-brand-600 text-white py-4 rounded-2xl font-bold text-lg shadow-lg shadow-brand-500/20 transition-all mt-4"
                  >
                    Cadastrar Cliente
                  </button>
                </form>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Investment Modal */}
      <AnimatePresence>
        {isInvestmentModalOpen && (
          <div className="fixed inset-0 z-50 flex items-center justify-center p-4">
            <motion.div 
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              onClick={() => {
                setIsInvestmentModalOpen(false);
                setVoiceData({});
                setConversationStep('idle');
              }}
              className="absolute inset-0 bg-slate-900/40 backdrop-blur-sm"
            />
            <motion.div 
              initial={{ opacity: 0, scale: 0.95, y: 20 }}
              animate={{ opacity: 1, scale: 1, y: 0 }}
              exit={{ opacity: 0, scale: 0.95, y: 20 }}
              className="bg-white rounded-4xl shadow-2xl w-full max-w-md p-8 relative z-10"
            >
              <div className="flex justify-between items-center mb-8">
                <h3 className="text-xl font-bold text-slate-800">Novo Ativo</h3>
                <button 
                  onClick={() => {
                    setIsInvestmentModalOpen(false);
                    setVoiceData({});
                    setConversationStep('idle');
                  }}
                  className="text-slate-400 hover:text-slate-700 p-2"
                >
                  <X className="w-6 h-6" />
                </button>
              </div>
              
              <form ref={invFormRef} onSubmit={handleAddInvestment} className="space-y-5">
                <div className="space-y-1.5">
                  <label className="text-xs font-bold text-slate-400 uppercase tracking-widest ml-1">Nome do Ativo</label>
                  <input 
                    required 
                    name="name" 
                    type="text" 
                    defaultValue={voiceData.name || ""}
                    placeholder="Ex: Tesouro Direto, Ações PETR4..." 
                    className="w-full bg-slate-50 border border-slate-100 rounded-2xl px-4 py-4 outline-none focus:border-brand-400 transition-all"
                  />
                </div>

                <div className="space-y-1.5">
                  <label className="text-xs font-bold text-slate-400 uppercase tracking-widest ml-1">Tipo de Ativo</label>
                  <select 
                    name="type" 
                    className="w-full bg-slate-50 border border-slate-100 rounded-2xl px-4 py-4 outline-none focus:border-brand-400 transition-all appearance-none"
                  >
                    <option value="Renda Fixa">Renda Fixa</option>
                    <option value="Ações">Ações</option>
                    <option value="FIIs">FIIs</option>
                    <option value="Cripto">Cripto</option>
                    <option value="Exterior">Exterior</option>
                    <option value="Outros">Outros</option>
                  </select>
                </div>

                <div className="grid grid-cols-2 gap-4">
                  <div className="space-y-1.5">
                    <label className="text-xs font-bold text-slate-400 uppercase tracking-widest ml-1">Valor Investido</label>
                    <div className="relative">
                      <span className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-400 font-bold text-xs">R$</span>
                      <input 
                        required 
                        name="amount" 
                        type="number" 
                        step="0.01" 
                        defaultValue={voiceData.amount || ""}
                        placeholder="0,00" 
                        className="w-full bg-slate-50 border border-slate-100 rounded-2xl pl-10 pr-4 py-4 font-bold outline-none focus:border-brand-400 transition-all"
                      />
                    </div>
                  </div>
                  <div className="space-y-1.5">
                    <label className="text-xs font-bold text-slate-400 uppercase tracking-widest ml-1">Valor Atual</label>
                    <div className="relative">
                      <span className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-400 font-bold text-xs">R$</span>
                      <input 
                        required 
                        name="currentValue" 
                        type="number" 
                        step="0.01" 
                        placeholder="0,00" 
                        className="w-full bg-slate-50 border border-slate-100 rounded-2xl pl-10 pr-4 py-4 font-bold outline-none focus:border-brand-400 transition-all"
                      />
                    </div>
                  </div>
                </div>

                <button 
                  type="submit" 
                  className="w-full bg-brand-500 hover:bg-brand-600 text-white py-4 rounded-2xl font-bold text-lg shadow-lg shadow-brand-500/20 transition-all mt-4"
                >
                  Adicionar Ativo
                </button>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Transaction Modal */}
      <AnimatePresence>
        {isTxModalOpen && (
          <div className="fixed inset-0 z-50 flex items-center justify-center p-4">
            <motion.div 
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              onClick={() => {
                setIsTxModalOpen(false);
                setIsInstallment(false);
                setInstallmentsCount(2);
                setFrequency('monthly');
                setVoiceData({});
                setConversationStep('idle');
              }}
              className="absolute inset-0 bg-slate-900/40 backdrop-blur-sm"
            />
            <motion.div 
              initial={{ opacity: 0, scale: 0.95, y: 20 }}
              animate={{ opacity: 1, scale: 1, y: 0 }}
              exit={{ opacity: 0, scale: 0.95, y: 20 }}
              className="bg-white rounded-4xl shadow-2xl w-full max-w-md p-8 relative z-10"
            >
              <div className="flex justify-between items-center mb-8">
                <h3 className="text-xl font-bold text-slate-800">Nova Transação</h3>
                <button 
                  onClick={() => {
                    setIsTxModalOpen(false);
                    setIsInstallment(false);
                    setInstallmentsCount(2);
                    setFrequency('monthly');
                    setVoiceData({});
                    setConversationStep('idle');
                  }}
                  className="text-slate-400 hover:text-slate-700 p-2"
                >
                  <X className="w-6 h-6" />
                </button>
              </div>
              
              <form ref={txFormRef} onSubmit={handleAddTransaction} className="space-y-5">
                <div className="flex bg-slate-100 p-1.5 rounded-2xl">
                  <button 
                    type="button" 
                    onClick={() => setTxType('EXPENSE')}
                    className={cn(
                      "flex-1 py-2.5 rounded-xl text-sm font-bold transition-all",
                      txType === 'EXPENSE' ? "bg-white text-slate-800 shadow-sm" : "text-slate-500"
                    )}
                  >
                    Saída
                  </button>
                  <button 
                    type="button" 
                    onClick={() => setTxType('INCOME')}
                    className={cn(
                      "flex-1 py-2.5 rounded-xl text-sm font-bold transition-all",
                      txType === 'INCOME' ? "bg-white text-emerald-600 shadow-sm" : "text-slate-500"
                    )}
                  >
                    Entrada
                  </button>
                </div>

                <div className="space-y-1.5">
                  <label className="text-xs font-bold text-slate-400 uppercase tracking-widest ml-1">Valor</label>
                  <div className="relative">
                    <span className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-400 font-bold">R$</span>
                    <input 
                      required 
                      name="amount" 
                      type="number" 
                      step="0.01" 
                      defaultValue={voiceData.amount || ""}
                      placeholder="0,00" 
                      className="w-full bg-slate-50 border border-slate-100 rounded-2xl pl-12 pr-4 py-4 text-xl font-bold outline-none focus:border-brand-400 transition-all"
                    />
                  </div>
                </div>

                <div className="space-y-1.5">
                  <label className="text-xs font-bold text-slate-400 uppercase tracking-widest ml-1">Descrição</label>
                  <input 
                    required 
                    name="description" 
                    type="text" 
                    defaultValue={voiceData.description || ""}
                    placeholder="Ex: Aluguel, Supermercado..." 
                    className="w-full bg-slate-50 border border-slate-100 rounded-2xl px-4 py-4 outline-none focus:border-brand-400 transition-all"
                  />
                </div>

                <div className="space-y-4 bg-slate-50 p-4 rounded-2xl border border-slate-100">
                  <div className="flex items-center justify-between">
                    <div className="flex items-center gap-2">
                      <CreditCard className="w-4 h-4 text-slate-400" />
                      <span className="text-xs font-bold text-slate-600 uppercase tracking-wider">Parcelar transação?</span>
                    </div>
                    <button
                      type="button"
                      onClick={() => setIsInstallment(!isInstallment)}
                      className={cn(
                        "w-10 h-6 rounded-full transition-all relative",
                        isInstallment ? "bg-brand-500" : "bg-slate-300"
                      )}
                    >
                      <motion.div 
                        animate={{ x: isInstallment ? 18 : 2 }}
                        className="absolute top-1 w-4 h-4 bg-white rounded-full shadow-sm"
                      />
                    </button>
                  </div>

                  {isInstallment && (
                    <motion.div 
                      initial={{ opacity: 0, height: 0 }}
                      animate={{ opacity: 1, height: 'auto' }}
                      className="grid grid-cols-2 gap-4 pt-2 border-t border-slate-200"
                    >
                      <div className="space-y-1.5">
                        <label className="text-[10px] font-bold text-slate-400 uppercase tracking-widest ml-1">Nº de Parcelas</label>
                        <input 
                          type="number" 
                          min="2" 
                          max="48"
                          value={installmentsCount}
                          onChange={(e) => setInstallmentsCount(parseInt(e.target.value))}
                          className="w-full bg-white border border-slate-200 rounded-xl px-3 py-2 text-sm outline-none focus:border-brand-400 transition-all"
                        />
                      </div>
                      <div className="space-y-1.5">
                        <label className="text-[10px] font-bold text-slate-400 uppercase tracking-widest ml-1">Frequência</label>
                        <select 
                          value={frequency}
                          onChange={(e) => setFrequency(e.target.value as any)}
                          className="w-full bg-white border border-slate-200 rounded-xl px-3 py-2 text-sm outline-none focus:border-brand-400 transition-all"
                        >
                          <option value="monthly">Mensal</option>
                          <option value="weekly">Semanal</option>
                          <option value="daily">Diário</option>
                        </select>
                      </div>
                    </motion.div>
                  )}
                </div>

                <div className="grid grid-cols-2 gap-4">
                  <div className="space-y-1.5">
                    <label className="text-xs font-bold text-slate-400 uppercase tracking-widest ml-1">Categoria</label>
                    <select 
                      name="category" 
                      defaultValue={voiceData.category || "Geral"}
                      className="w-full bg-slate-50 border border-slate-100 rounded-2xl px-4 py-4 outline-none focus:border-brand-400 transition-all appearance-none"
                    >
                      <option value="Geral">Geral</option>
                      <option value="Alimentação">Alimentação</option>
                      <option value="Transporte">Transporte</option>
                      <option value="Lazer">Lazer</option>
                      <option value="Saúde">Saúde</option>
                      <option value="Educação">Educação</option>
                      <option value="Salário">Salário</option>
                      <option value="Investimentos">Investimentos</option>
                    </select>
                  </div>
                  <div className="space-y-1.5">
                    <label className="text-xs font-bold text-slate-400 uppercase tracking-widest ml-1">Data</label>
                    <input 
                      required 
                      name="date" 
                      type="date" 
                      defaultValue={new Date().toISOString().split('T')[0]}
                      className="w-full bg-slate-50 border border-slate-100 rounded-2xl px-4 py-4 outline-none focus:border-brand-400 transition-all"
                    />
                  </div>
                </div>

                <button 
                  type="submit" 
                  className="w-full bg-brand-500 hover:bg-brand-600 text-white py-4 rounded-2xl font-bold text-lg shadow-lg shadow-brand-500/20 transition-all mt-4"
                >
                  Salvar Registro
                </button>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Voice Control Floating Button */}
      <div className="fixed bottom-8 right-8 z-50 flex flex-col items-end gap-3">
        <AnimatePresence>
          {voiceFeedback && (
            <motion.div
              initial={{ opacity: 0, y: 10, scale: 0.9 }}
              animate={{ opacity: 1, y: 0, scale: 1 }}
              exit={{ opacity: 0, scale: 0.9 }}
              className="bg-slate-800 text-white px-4 py-2 rounded-2xl text-sm font-medium shadow-xl border border-slate-700 mb-2"
            >
              Comando: "{voiceFeedback}"
            </motion.div>
          )}
        </AnimatePresence>
        
        <motion.button
          whileHover={{ scale: 1.05 }}
          whileTap={{ scale: 0.95 }}
          onClick={toggleVoice}
          className={cn(
            "w-14 h-14 rounded-full flex items-center justify-center shadow-2xl transition-all duration-300",
            isListening 
              ? "bg-rose-500 text-white animate-pulse shadow-rose-500/40" 
              : "bg-brand-500 text-white shadow-brand-500/40"
          )}
        >
          {isListening ? <Mic className="w-6 h-6" /> : <MicOff className="w-6 h-6" />}
        </motion.button>
      </div>

      {/* Goal Modal */}
      <AnimatePresence>
        {isGoalModalOpen && (
          <div className="fixed inset-0 z-50 flex items-center justify-center p-4">
            <motion.div 
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              onClick={() => {
                setIsGoalModalOpen(false);
                setVoiceData({});
                setConversationStep('idle');
              }}
              className="absolute inset-0 bg-slate-900/40 backdrop-blur-sm"
            />
            <motion.div 
              initial={{ opacity: 0, scale: 0.95, y: 20 }}
              animate={{ opacity: 1, scale: 1, y: 0 }}
              exit={{ opacity: 0, scale: 0.95, y: 20 }}
              className="bg-white rounded-4xl shadow-2xl w-full max-w-md p-8 relative z-10"
            >
              <div className="flex justify-between items-center mb-8">
                <h3 className="text-xl font-bold text-slate-800">Nova Meta</h3>
                <button 
                  onClick={() => {
                    setIsGoalModalOpen(false);
                    setVoiceData({});
                    setConversationStep('idle');
                  }}
                  className="text-slate-400 hover:text-slate-700 p-2"
                >
                  <X className="w-6 h-6" />
                </button>
              </div>
              
              <form ref={goalFormRef} onSubmit={handleAddGoal} className="space-y-5">
                <div className="space-y-1.5">
                  <label className="text-xs font-bold text-slate-400 uppercase tracking-widest ml-1">Nome da Meta</label>
                  <input 
                    required 
                    name="name" 
                    type="text" 
                    defaultValue={voiceData.name || ""}
                    placeholder="Ex: Viagem para o Japão" 
                    className="w-full bg-slate-50 border border-slate-100 rounded-2xl px-4 py-4 outline-none focus:border-brand-400 transition-all"
                  />
                </div>

                <div className="grid grid-cols-2 gap-4">
                  <div className="space-y-1.5">
                    <label className="text-xs font-bold text-slate-400 uppercase tracking-widest ml-1">Valor Alvo</label>
                    <input 
                      required 
                      name="target" 
                      type="number" 
                      step="0.01" 
                      defaultValue={voiceData.target || ""}
                      placeholder="R$ 0,00" 
                      className="w-full bg-slate-50 border border-slate-100 rounded-2xl px-4 py-4 font-bold outline-none focus:border-brand-400 transition-all"
                    />
                  </div>
                  <div className="space-y-1.5">
                    <label className="text-xs font-bold text-slate-400 uppercase tracking-widest ml-1">Já Guardado</label>
                    <input 
                      name="current" 
                      type="number" 
                      step="0.01" 
                      placeholder="R$ 0,00" 
                      className="w-full bg-slate-50 border border-slate-100 rounded-2xl px-4 py-4 font-bold outline-none focus:border-brand-400 transition-all"
                    />
                  </div>
                </div>

                <div className="space-y-1.5">
                  <label className="text-xs font-bold text-slate-400 uppercase tracking-widest ml-1">Ícone</label>
                  <select 
                    name="icon" 
                    className="w-full bg-slate-50 border border-slate-100 rounded-2xl px-4 py-4 outline-none focus:border-brand-400 transition-all appearance-none"
                  >
                    <option value="plane">Viagem (Avião)</option>
                    <option value="car">Carro</option>
                    <option value="home">Casa</option>
                    <option value="piggy">Reserva (Porquinho)</option>
                    <option value="target">Objetivo Geral</option>
                  </select>
                </div>

                <button 
                  type="submit" 
                  className="w-full bg-brand-500 hover:bg-brand-600 text-white py-4 rounded-2xl font-bold text-lg shadow-lg shadow-brand-500/20 transition-all mt-4"
                >
                  Criar Meta
                </button>
              </form>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Transaction Details Side Panel */}
      <AnimatePresence>
        {selectedTransaction && (
          <div className="fixed inset-0 z-50 flex justify-end">
            <motion.div 
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              onClick={() => setSelectedTransaction(null)}
              className="absolute inset-0 bg-slate-900/40 backdrop-blur-sm"
            />
            <motion.div 
              initial={{ x: '100%' }}
              animate={{ x: 0 }}
              exit={{ x: '100%' }}
              transition={{ type: 'spring', damping: 25, stiffness: 200 }}
              className="bg-white w-full max-w-md h-full shadow-2xl relative z-10 flex flex-col"
            >
              <div className="p-8 border-b border-slate-100 flex justify-between items-center">
                <h3 className="text-xl font-bold text-slate-800">Detalhes da Transação</h3>
                <button 
                  onClick={() => setSelectedTransaction(null)}
                  className="text-slate-400 hover:text-slate-700 p-2 rounded-full hover:bg-slate-50 transition-colors"
                >
                  <X className="w-6 h-6" />
                </button>
              </div>

              <div className="flex-1 overflow-y-auto p-8 space-y-8">
                <div className="text-center space-y-2">
                  <div className={cn(
                    "w-16 h-16 rounded-3xl mx-auto flex items-center justify-center mb-4",
                    selectedTransaction.type === 'INCOME' ? "bg-emerald-50 text-emerald-500" : "bg-rose-50 text-rose-500"
                  )}>
                    {selectedTransaction.type === 'INCOME' ? <TrendingUp className="w-8 h-8" /> : <TrendingDown className="w-8 h-8" />}
                  </div>
                  <h4 className="text-3xl font-bold text-slate-800">
                    {selectedTransaction.type === 'INCOME' ? '+' : '-'}{formatBRL(selectedTransaction.amount)}
                  </h4>
                  <p className="text-slate-400 font-medium">{selectedTransaction.description}</p>
                </div>

                <div className="grid grid-cols-1 gap-6">
                  <div className="bg-slate-50 p-6 rounded-3xl space-y-4">
                    <div className="flex justify-between items-center">
                      <span className="text-xs font-bold text-slate-400 uppercase tracking-widest">Status</span>
                      <span className="bg-emerald-100 text-emerald-600 px-3 py-1 rounded-full text-[10px] font-bold uppercase tracking-wider">Concluído</span>
                    </div>
                    <div className="flex justify-between items-center">
                      <span className="text-xs font-bold text-slate-400 uppercase tracking-widest">Categoria</span>
                      <span className="text-sm font-bold text-slate-700">{selectedTransaction.category}</span>
                    </div>
                    <div className="flex justify-between items-center">
                      <span className="text-xs font-bold text-slate-400 uppercase tracking-widest">Data</span>
                      <span className="text-sm font-bold text-slate-700">{formatDate(selectedTransaction.date)}</span>
                    </div>
                    <div className="flex justify-between items-center">
                      <span className="text-xs font-bold text-slate-400 uppercase tracking-widest">Tipo</span>
                      <span className={cn(
                        "text-sm font-bold",
                        selectedTransaction.type === 'INCOME' ? "text-emerald-500" : "text-rose-500"
                      )}>
                        {selectedTransaction.type === 'INCOME' ? 'Entrada' : 'Saída'}
                      </span>
                    </div>
                  </div>

                  <div className="space-y-4">
                    <h5 className="text-xs font-bold text-slate-400 uppercase tracking-widest ml-1">Informações Adicionais</h5>
                    <div className="bg-slate-50 p-6 rounded-3xl space-y-4">
                      <div className="flex justify-between items-center">
                        <span className="text-xs font-bold text-slate-400 uppercase tracking-widest">ID da Transação</span>
                        <span className="text-[10px] font-mono text-slate-400">{selectedTransaction.id}</span>
                      </div>
                      <div className="flex justify-between items-center">
                        <span className="text-xs font-bold text-slate-400 uppercase tracking-widest">Método</span>
                        <span className="text-sm font-bold text-slate-700">Saldo em Conta</span>
                      </div>
                    </div>
                  </div>
                </div>
              </div>

              <div className="p-8 border-t border-slate-100">
                <button 
                  onClick={() => {
                    deleteTransaction(selectedTransaction.id);
                    setSelectedTransaction(null);
                  }}
                  className="w-full bg-rose-50 text-rose-500 py-4 rounded-2xl font-bold hover:bg-rose-100 transition-colors flex items-center justify-center gap-2"
                >
                  <Trash2 className="w-5 h-5" /> Excluir Transação
                </button>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

    </div>
  );
}

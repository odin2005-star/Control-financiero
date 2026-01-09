import React, { useState, useEffect, useMemo } from 'react';
import { createClient } from '@supabase/supabase-js';
import { PieChart, Pie, Cell, BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer, AreaChart, Area } from 'recharts';
import * as XLSX from 'xlsx';

// ==================== SUPABASE CONFIG ====================
const supabaseUrl = 'https://qeqkebrhwnnzpwxqbgxk.supabase.co';
const supabaseKey = 'eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6InFlcWtlYnJod25uenB3eHFiZ3hrIiwicm9sZSI6ImFub24iLCJpYXQiOjE3Njc5ODE4NDEsImV4cCI6MjA4MzU1Nzg0MX0.KThdXgQoaKp3jVqI04j_GpOiAtesz4WtmrTRWPXwOsg';
const supabase = createClient(supabaseUrl, supabaseKey);

// ==================== CATEGORÍAS ====================
const INCOME_CATEGORIES = {
  '1': { name: 'Venta de Materiales', icon: '📦' },
  '2': {
    name: 'Servicios', icon: '🔧',
    children: {
      '1': { name: 'Ablandadores de Agua', icon: '💧', children: { '1': { name: 'Instalación Nueva', children: { '1': { name: 'Mano de Obra' }, '2': { name: 'Materiales' } } }, '2': { name: 'Reestructuración', children: { '1': { name: 'Mano de Obra' }, '2': { name: 'Materiales' } } }, '3': { name: 'Servicio Técnico', children: { '1': { name: 'Mano de Obra' }, '2': { name: 'Materiales' } } } } },
      '2': { name: 'Riego', icon: '🌱', children: { '1': { name: 'Instalación Nueva', children: { '1': { name: 'Mano de Obra' }, '2': { name: 'Materiales' } } }, '2': { name: 'Reestructuración', children: { '1': { name: 'Mano de Obra' }, '2': { name: 'Materiales' } } }, '3': { name: 'Servicio Técnico', children: { '1': { name: 'Mano de Obra' }, '2': { name: 'Materiales' } } } } },
      '3': { name: 'Pileta', icon: '🏊', children: { '1': { name: 'Hidráulica', children: { '1': { name: 'Mano de Obra' }, '2': { name: 'Materiales' } } }, '2': { name: 'Mantenimiento', children: { '1': { name: 'Mano de Obra' }, '2': { name: 'Materiales' } } } } },
      '4': { name: 'Bombas', icon: '⚙️', children: { '1': { name: 'Instalación', children: { '1': { name: 'Mano de Obra' }, '2': { name: 'Materiales' } } }, '2': { name: 'Mantenimiento', children: { '1': { name: 'Mano de Obra' }, '2': { name: 'Materiales' } } } } },
      '5': { name: 'Parquizado', icon: '🌳', children: { '1': { name: 'Nuevo', children: { '1': { name: 'Mano de Obra' }, '2': { name: 'Materiales' } } }, '2': { name: 'Reestructuración', children: { '1': { name: 'Mano de Obra' }, '2': { name: 'Materiales' } } } } },
      '6': { name: 'Presurización', icon: '🔌', children: { '1': { name: 'Instalación Nueva', children: { '1': { name: 'Mano de Obra' }, '2': { name: 'Materiales' } } }, '2': { name: 'Reestructuración', children: { '1': { name: 'Mano de Obra' }, '2': { name: 'Materiales' } } }, '3': { name: 'Servicio Técnico', children: { '1': { name: 'Mano de Obra' }, '2': { name: 'Materiales' } } } } }
    }
  }
};

const EXPENSE_CATEGORIES = {
  '1': {
    name: 'Empresa', icon: '🏢',
    children: {
      '1': { name: 'Monotributo' },
      '2': { name: 'Sueldos', children: { '1': { name: 'Empleados' }, '2': { name: 'Contador' } } },
      '3': { name: 'Seguros', children: { '1': { name: 'Empleados' }, '2': { name: 'Vehículos' } } },
      '4': { name: 'Telefonía' }, '5': { name: 'Internet' }, '6': { name: 'Proveedores' },
      '7': { name: 'Vehículos', children: { '1': { name: 'Combustible' }, '2': { name: 'Mantenimiento' }, '3': { name: 'Patentes' } } },
      '8': { name: 'Indumentaria' }, '9': { name: 'Herramientas' }, '10': { name: 'Maquinarias' },
      '11': { name: 'Digitales', children: { '1': { name: 'AirCloud' }, '2': { name: 'Capcut' }, '3': { name: 'Canva' } } },
      '12': { name: 'Viáticos' }, '13': { name: 'Varios' }, '14': { name: 'Tarjetas de Crédito' }
    }
  },
  '2': {
    name: 'Familiares', icon: '🏠',
    children: {
      '1': { name: 'Alquiler' },
      '2': { name: 'Impuestos', children: { '1': { name: 'Luz' }, '2': { name: 'Gas' }, '3': { name: 'Agua' }, '4': { name: 'Municipales' } } },
      '3': { name: 'Casa', children: { '1': { name: 'Supermercado' }, '2': { name: 'Limpieza' }, '3': { name: 'Sodero' }, '4': { name: 'Mascota', children: { '1': { name: 'Comida' }, '2': { name: 'Cuidados' }, '3': { name: 'Veterinario' } } }, '5': { name: 'Obra Social' }, '6': { name: 'Entretenimiento', children: { '1': { name: 'YouTube Premium' }, '2': { name: 'Netflix' }, '3': { name: 'Spotify' }, '4': { name: 'HBO Max' }, '5': { name: 'Amazon Prime' } } }, '7': { name: 'Mantenimiento' }, '8': { name: 'Varios' } } },
      '4': { name: 'Ofrendas', children: { '1': { name: 'Donaciones' }, '2': { name: 'Ofrenda Iglesia' }, '3': { name: 'Diezmo' } } },
      '5': { name: 'Ocio y Salidas', children: { '1': { name: 'Vacaciones' }, '2': { name: 'Salidas' }, '3': { name: 'Restoranes' } } },
      '6': { name: 'Ahorro e Inversiones' }, '7': { name: 'Varios' }
    }
  },
  '3': {
    name: 'Personales', icon: '👤',
    children: {
      '1': { name: 'Janet', icon: '👩', children: { '1': { name: 'Belleza', children: { '1': { name: 'Cejas' }, '2': { name: 'Pestañas' }, '3': { name: 'Rostro' }, '4': { name: 'Peluquería' }, '5': { name: 'Depilación' }, '6': { name: 'Uñas' } } }, '2': { name: 'Salud y Bienestar', children: { '1': { name: 'Gym' }, '2': { name: 'Danza' }, '3': { name: 'Pilates' }, '4': { name: 'Nutricionista' } } }, '3': { name: 'Salidas' }, '4': { name: 'Vestimenta' }, '5': { name: 'Varios' } } },
      '2': { name: 'Pablo', icon: '👨', children: { '1': { name: 'Belleza', children: { '1': { name: 'Peluquería' } } }, '2': { name: 'Salud y Bienestar', children: { '1': { name: 'Gym' }, '2': { name: 'Nutricionista' } } }, '3': { name: 'Salidas' }, '4': { name: 'Vestimenta' }, '5': { name: 'Varios' } } }
    }
  }
};

// ==================== UTILIDADES ====================
const getCategoryPath = (categories, code) => {
  if (!code) return [];
  const parts = code.split('-');
  let path = [], current = categories;
  for (let i = 0; i < parts.length; i++) {
    if (current[parts[i]]) { path.push(current[parts[i]].name); current = current[parts[i]].children || {}; }
  }
  return path;
};

const getChildren = (categories, code) => {
  if (!code) return categories;
  const parts = code.split('-');
  let current = categories[parts[0]];
  for (let i = 1; i < parts.length && current; i++) current = current.children?.[parts[i]];
  return current?.children || null;
};

const COLORS = ['#10B981', '#3B82F6', '#8B5CF6', '#F59E0B', '#EF4444', '#EC4899', '#06B6D4', '#84CC16'];
const formatCurrency = (n) => new Intl.NumberFormat('es-AR', { style: 'currency', currency: 'ARS', minimumFractionDigits: 0 }).format(n || 0);
const formatDate = (d) => new Date(d + 'T12:00:00').toLocaleDateString('es-AR', { day: '2-digit', month: 'short', year: 'numeric' });
const getMonthName = (m) => { const [y, mo] = m.split('-'); return new Date(y, parseInt(mo) - 1).toLocaleDateString('es-AR', { month: 'long', year: 'numeric' }); };
const getMonthKey = (dateStr) => dateStr.substring(0, 7);

// ==================== COMPONENTES ====================
const HierarchicalSelector = ({ categories, value, onChange, label }) => {
  const [selections, setSelections] = useState([]);
  
  useEffect(() => {
    if (value) {
      const parts = value.split('-'), newSel = [];
      for (let i = 0; i < parts.length; i++) newSel.push(parts.slice(0, i + 1).join('-'));
      setSelections(newSel);
    }
  }, [value]);

  const handleSelect = (level, code) => {
    const newSel = selections.slice(0, level);
    if (code) newSel.push(code);
    setSelections(newSel);
    const children = getChildren(categories, code);
    if (!children && code) onChange(code);
    else onChange('');
  };

  const renderLevel = (level) => {
    const parentCode = level === 0 ? null : selections[level - 1];
    const items = level === 0 ? categories : getChildren(categories, parentCode);
    if (!items) return null;
    return (
      <div key={level} style={{ marginBottom: 12 }}>
        <div style={{ fontSize: 11, color: '#94a3b8', marginBottom: 6, textTransform: 'uppercase' }}>{level === 0 ? label : `Nivel ${level + 1}`}</div>
        <div style={{ display: 'flex', flexWrap: 'wrap', gap: 6 }}>
          {Object.entries(items).map(([key, item]) => {
            const fullCode = parentCode ? `${parentCode}-${key}` : key;
            const isSelected = selections[level] === fullCode;
            const hasChildren = !!item.children;
            return (
              <button key={key} type="button" onClick={() => handleSelect(level, fullCode)} style={{
                padding: '8px 12px', borderRadius: 8, fontSize: 13, cursor: 'pointer', display: 'flex', alignItems: 'center', gap: 6, transition: 'all 0.2s',
                background: isSelected ? (hasChildren ? 'rgba(59,130,246,0.2)' : 'rgba(16,185,129,0.2)') : 'rgba(255,255,255,0.05)',
                border: isSelected ? `2px solid ${hasChildren ? '#3B82F6' : '#10B981'}` : '1px solid rgba(255,255,255,0.1)',
                color: isSelected ? (hasChildren ? '#3B82F6' : '#10B981') : '#e2e8f0'
              }}>
                {item.icon && <span>{item.icon}</span>}
                {item.name}
                {hasChildren && <span style={{ fontSize: 10, opacity: 0.7 }}>▼</span>}
                {!hasChildren && isSelected && <span style={{ fontSize: 12 }}>✓</span>}
              </button>
            );
          })}
        </div>
      </div>
    );
  };

  const levels = [renderLevel(0)];
  for (let i = 0; i < selections.length; i++) if (getChildren(categories, selections[i])) levels.push(renderLevel(i + 1));
  const selectedPath = value ? getCategoryPath(categories, value) : [];

  return (
    <div>
      {levels}
      {selectedPath.length > 0 && (
        <div style={{ marginTop: 12, padding: 12, background: 'rgba(16,185,129,0.1)', border: '1px solid rgba(16,185,129,0.2)', borderRadius: 8 }}>
          <div style={{ fontSize: 10, color: '#64748b', textTransform: 'uppercase', marginBottom: 4 }}>✓ Categoría seleccionada</div>
          <div style={{ fontSize: 13, color: '#10B981' }}>{selectedPath.join(' → ')}</div>
        </div>
      )}
    </div>
  );
};

const ProgressBar = ({ spent, budget, showLabels = true }) => {
  const pct = budget > 0 ? (spent / budget) * 100 : 0;
  const remaining = budget - spent;
  const color = pct > 100 ? '#EF4444' : pct > 75 ? '#F59E0B' : '#10B981';
  return (
    <div>
      <div style={{ height: 8, background: 'rgba(255,255,255,0.1)', borderRadius: 4, overflow: 'hidden' }}>
        <div style={{ height: '100%', width: `${Math.min(pct, 100)}%`, background: color, borderRadius: 4, transition: 'all 0.5s' }} />
      </div>
      {showLabels && (
        <div style={{ display: 'flex', justifyContent: 'space-between', marginTop: 4, fontSize: 11 }}>
          <span style={{ color }}>{pct.toFixed(0)}% usado</span>
          <span style={{ color: remaining >= 0 ? '#10B981' : '#EF4444' }}>{remaining >= 0 ? 'Disponible: ' : 'Excedido: '}{formatCurrency(Math.abs(remaining))}</span>
        </div>
      )}
    </div>
  );
};

// ==================== COMPONENTE AUTH ====================
const AuthScreen = ({ onLogin }) => {
  const [isLogin, setIsLogin] = useState(true);
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState('');
  const [message, setMessage] = useState('');

  const handleSubmit = async (e) => {
    e.preventDefault();
    setLoading(true);
    setError('');
    setMessage('');

    try {
      if (isLogin) {
        const { data, error } = await supabase.auth.signInWithPassword({ email, password });
        if (error) throw error;
        onLogin(data.user);
      } else {
        const { data, error } = await supabase.auth.signUp({ email, password });
        if (error) throw error;
        if (data.user && !data.user.confirmed_at) {
          setMessage('¡Registro exitoso! Revisá tu email para confirmar la cuenta.');
        } else {
          onLogin(data.user);
        }
      }
    } catch (err) {
      setError(err.message === 'Invalid login credentials' ? 'Email o contraseña incorrectos' : err.message);
    } finally {
      setLoading(false);
    }
  };

  const styles = {
    container: { minHeight: '100vh', background: 'linear-gradient(135deg, #0f172a 0%, #1e293b 50%, #0f172a 100%)', display: 'flex', alignItems: 'center', justifyContent: 'center', padding: 20 },
    card: { background: 'rgba(255,255,255,0.05)', border: '1px solid rgba(255,255,255,0.1)', borderRadius: 20, padding: 32, width: '100%', maxWidth: 400 },
    input: { width: '100%', padding: '14px 16px', background: 'rgba(0,0,0,0.3)', border: '1px solid rgba(255,255,255,0.1)', borderRadius: 10, color: '#f1f5f9', fontSize: 15, outline: 'none', marginBottom: 16 },
    btn: { width: '100%', padding: '14px', borderRadius: 10, border: 'none', cursor: 'pointer', fontWeight: 600, fontSize: 15, background: 'linear-gradient(135deg, #10B981, #059669)', color: 'white' }
  };

  return (
    <div style={styles.container}>
      <div style={styles.card}>
        <div style={{ textAlign: 'center', marginBottom: 32 }}>
          <div style={{ fontSize: 48, marginBottom: 12 }}>💰</div>
          <h1 style={{ fontSize: 24, fontWeight: 600, color: '#f1f5f9', marginBottom: 8 }}>Control Financiero</h1>
          <p style={{ color: '#64748b', fontSize: 14 }}>{isLogin ? 'Iniciá sesión para continuar' : 'Creá tu cuenta gratis'}</p>
        </div>

        <form onSubmit={handleSubmit}>
          <input type="email" placeholder="Email" value={email} onChange={e => setEmail(e.target.value)} style={styles.input} required />
          <input type="password" placeholder="Contraseña" value={password} onChange={e => setPassword(e.target.value)} style={styles.input} required minLength={6} />
          
          {error && <div style={{ padding: 12, background: 'rgba(239,68,68,0.1)', border: '1px solid rgba(239,68,68,0.3)', borderRadius: 8, color: '#EF4444', fontSize: 13, marginBottom: 16 }}>{error}</div>}
          {message && <div style={{ padding: 12, background: 'rgba(16,185,129,0.1)', border: '1px solid rgba(16,185,129,0.3)', borderRadius: 8, color: '#10B981', fontSize: 13, marginBottom: 16 }}>{message}</div>}
          
          <button type="submit" disabled={loading} style={{ ...styles.btn, opacity: loading ? 0.7 : 1 }}>
            {loading ? 'Cargando...' : (isLogin ? 'Iniciar Sesión' : 'Crear Cuenta')}
          </button>
        </form>

        <div style={{ marginTop: 20, textAlign: 'center' }}>
          <button onClick={() => { setIsLogin(!isLogin); setError(''); setMessage(''); }} style={{ background: 'none', border: 'none', color: '#3B82F6', cursor: 'pointer', fontSize: 14 }}>
            {isLogin ? '¿No tenés cuenta? Registrate' : '¿Ya tenés cuenta? Iniciá sesión'}
          </button>
        </div>
      </div>
    </div>
  );
};

// ==================== APP PRINCIPAL ====================
export default function App() {
  const [user, setUser] = useState(null);
  const [authLoading, setAuthLoading] = useState(true);
  const [syncing, setSyncing] = useState(false);
  
  const [view, setView] = useState('dashboard');
  const [transactions, setTransactions] = useState([]);
  const [budgets, setBudgets] = useState({});
  const [savingsGoal, setSavingsGoal] = useState(0);
  const [showModal, setShowModal] = useState(false);
  const [modalType, setModalType] = useState('income');
  const [editing, setEditing] = useState(null);
  const [selectedMonth, setSelectedMonth] = useState(new Date().toISOString().slice(0, 7));
  const [dateFilter, setDateFilter] = useState({ start: new Date(new Date().getFullYear(), new Date().getMonth(), 1).toISOString().split('T')[0], end: new Date().toISOString().split('T')[0] });
  const [showExport, setShowExport] = useState(false);
  const [form, setForm] = useState({ date: new Date().toISOString().split('T')[0], amount: '', category: '', description: '', client: '' });
  const [deleteConfirm, setDeleteConfirm] = useState(null);
  
  const [creditCards, setCreditCards] = useState([]);
  const [cardPurchases, setCardPurchases] = useState([]);
  const [suppliers, setSuppliers] = useState([]);
  const [supplierMovements, setSupplierMovements] = useState([]);
  const [debtModal, setDebtModal] = useState(null);
  const [debtForm, setDebtForm] = useState({});
  const [editingDebt, setEditingDebt] = useState(null);
  const [debtSubView, setDebtSubView] = useState('cards');

  // Auth check
  useEffect(() => {
    supabase.auth.getSession().then(({ data: { session } }) => {
      setUser(session?.user || null);
      setAuthLoading(false);
    });
    const { data: { subscription } } = supabase.auth.onAuthStateChange((_event, session) => {
      setUser(session?.user || null);
    });
    return () => subscription.unsubscribe();
  }, []);

  // Cargar datos de Supabase
  useEffect(() => {
    if (!user) return;
    loadAllData();
  }, [user]);

  const loadAllData = async () => {
    setSyncing(true);
    try {
      // Transacciones
      const { data: trans } = await supabase.from('transactions').select('*').eq('user_id', user.id);
      if (trans) setTransactions(trans.map(t => ({ ...t, amount: parseFloat(t.amount) })));

      // Presupuestos
      const { data: budg } = await supabase.from('budgets').select('*').eq('user_id', user.id);
      if (budg) {
        const budgetObj = {};
        budg.forEach(b => {
          if (!budgetObj[b.month]) budgetObj[b.month] = {};
          budgetObj[b.month][b.category] = parseFloat(b.amount);
        });
        setBudgets(budgetObj);
      }

      // Settings
      const { data: settings } = await supabase.from('user_settings').select('*').eq('user_id', user.id).single();
      if (settings) setSavingsGoal(parseFloat(settings.savings_goal) || 0);

      // Tarjetas
      const { data: cards } = await supabase.from('credit_cards').select('*').eq('user_id', user.id);
      if (cards) setCreditCards(cards);

      // Compras tarjeta
      const { data: purchases } = await supabase.from('card_purchases').select('*').eq('user_id', user.id);
      if (purchases) setCardPurchases(purchases.map(p => ({ ...p, amount: parseFloat(p.amount), cardId: p.card_id, paidInstallments: p.paid_installments })));

      // Proveedores
      const { data: supps } = await supabase.from('suppliers').select('*').eq('user_id', user.id);
      if (supps) setSuppliers(supps);

      // Movimientos proveedor
      const { data: moves } = await supabase.from('supplier_movements').select('*').eq('user_id', user.id);
      if (moves) setSupplierMovements(moves.map(m => ({ ...m, amount: parseFloat(m.amount), supplierId: m.supplier_id })));
    } catch (err) {
      console.error('Error loading data:', err);
    }
    setSyncing(false);
  };

  // Sincronizar al cambiar filtros
  useEffect(() => {
    if (view === 'budget') {
      const [y, m] = selectedMonth.split('-');
      setDateFilter({ start: new Date(y, parseInt(m) - 1, 1).toISOString().split('T')[0], end: new Date(y, parseInt(m), 0).toISOString().split('T')[0] });
    }
  }, [selectedMonth, view]);

  // Datos calculados
  const filterMonthKey = useMemo(() => getMonthKey(dateFilter.start), [dateFilter.start]);
  const filtered = useMemo(() => transactions.filter(t => t.date >= dateFilter.start && t.date <= dateFilter.end), [transactions, dateFilter]);
  const incomes = filtered.filter(t => t.type === 'income');
  const expenses = filtered.filter(t => t.type === 'expense');
  const totalIncome = incomes.reduce((s, t) => s + t.amount, 0);
  const totalExpense = expenses.reduce((s, t) => s + t.amount, 0);
  const balance = totalIncome - totalExpense;
  
  const dashboardBudget = budgets[filterMonthKey] || {};
  const budgetViewBudget = budgets[selectedMonth] || {};
  const currentBudget = view === 'budget' ? budgetViewBudget : dashboardBudget;
  const totalBudgeted = Object.values(currentBudget).reduce((s, v) => s + (v || 0), 0);

  const expByMain = useMemo(() => { const g = {}; expenses.forEach(t => { const m = t.category.split('-')[0]; g[m] = (g[m] || 0) + t.amount; }); return g; }, [expenses]);
  const expBySub = useMemo(() => { const g = {}; expenses.forEach(t => { const p = t.category.split('-'); const s = p.length >= 2 ? `${p[0]}-${p[1]}` : p[0]; g[s] = (g[s] || 0) + t.amount; }); return g; }, [expenses]);
  const expByMainChart = useMemo(() => { const g = {}; expenses.forEach(t => { const m = t.category.split('-')[0]; const n = EXPENSE_CATEGORIES[m]?.name || 'Otros'; g[n] = (g[n] || 0) + t.amount; }); return Object.entries(g).map(([name, value]) => ({ name, value })); }, [expenses]);

  const budgetComparison = useMemo(() => ['1', '2', '3'].map(code => {
    const cat = EXPENSE_CATEGORIES[code];
    const directBudget = currentBudget[code] || 0;
    const subBudgetTotal = cat.children ? Object.keys(cat.children).reduce((sum, subCode) => sum + (currentBudget[code + '-' + subCode] || 0), 0) : 0;
    return { name: cat.name, icon: cat.icon, code, budgeted: directBudget + subBudgetTotal, spent: expByMain[code] || 0 };
  }), [currentBudget, expByMain]);

  const monthlyHistory = useMemo(() => {
    const m = {};
    transactions.forEach(t => { const mo = t.date.substring(0, 7); if (!m[mo]) m[mo] = { month: mo, ingresos: 0, gastos: 0 }; if (t.type === 'income') m[mo].ingresos += t.amount; else m[mo].gastos += t.amount; });
    return Object.values(m).sort((a, b) => a.month.localeCompare(b.month)).slice(-6).map(x => ({ ...x, ahorro: x.ingresos - x.gastos }));
  }, [transactions]);

  // Cálculos de deuda
  const cardDebts = useMemo(() => {
    return creditCards.map(card => {
      const purchases = cardPurchases.filter(p => p.cardId === card.id && !p.paid);
      const totalDebt = purchases.reduce((sum, p) => {
        if (p.installments > 1) {
          const remaining = p.installments - (p.paidInstallments || 0);
          return sum + ((p.amount / p.installments) * remaining);
        }
        return sum + p.amount;
      }, 0);
      const nextPayment = purchases.reduce((sum, p) => sum + (p.installments > 1 ? p.amount / p.installments : p.amount), 0);
      return { ...card, totalDebt, nextPayment, purchaseCount: purchases.length };
    });
  }, [creditCards, cardPurchases]);

  const totalCardDebt = cardDebts.reduce((sum, c) => sum + c.totalDebt, 0);

  const supplierDebts = useMemo(() => {
    return suppliers.map(supplier => {
      const movements = supplierMovements.filter(m => m.supplierId === supplier.id);
      const totalPurchases = movements.filter(m => m.type === 'purchase').reduce((sum, m) => sum + m.amount, 0);
      const totalPayments = movements.filter(m => m.type === 'payment').reduce((sum, m) => sum + m.amount, 0);
      return { ...supplier, balance: totalPurchases - totalPayments, movementCount: movements.length };
    });
  }, [suppliers, supplierMovements]);

  const totalSupplierDebt = supplierDebts.reduce((sum, s) => sum + Math.max(0, s.balance), 0);
  const totalDebt = totalCardDebt + totalSupplierDebt;
  const savingsProgress = savingsGoal > 0 ? (balance / savingsGoal) * 100 : 0;

  // ==================== FUNCIONES CRUD CON SUPABASE ====================
  const handleSave = async () => {
    if (!form.amount || !form.category) return alert('Completá monto y categoría');
    setSyncing(true);
    
    const transData = {
      user_id: user.id,
      type: modalType,
      date: form.date,
      amount: parseFloat(form.amount),
      category: form.category,
      description: form.description || null,
      client: form.client || null
    };

    try {
      if (editing) {
        await supabase.from('transactions').update(transData).eq('id', editing.id);
        setTransactions(p => p.map(x => x.id === editing.id ? { ...x, ...transData, id: editing.id } : x));
      } else {
        const { data } = await supabase.from('transactions').insert(transData).select().single();
        if (data) setTransactions(p => [...p, { ...data, amount: parseFloat(data.amount) }]);
      }
    } catch (err) { console.error(err); }
    
    resetForm();
    setSyncing(false);
  };

  const resetForm = () => { setForm({ date: new Date().toISOString().split('T')[0], amount: '', category: '', description: '', client: '' }); setShowModal(false); setEditing(null); };
  const handleEdit = (t) => { setEditing(t); setModalType(t.type); setForm({ date: t.date, amount: t.amount.toString(), category: t.category, description: t.description || '', client: t.client || '' }); setShowModal(true); };
  
  const confirmDelete = async () => {
    setSyncing(true);
    await supabase.from('transactions').delete().eq('id', deleteConfirm);
    setTransactions(p => p.filter(t => t.id !== deleteConfirm));
    setDeleteConfirm(null);
    setSyncing(false);
  };

  const openModal = (type) => { setModalType(type); setEditing(null); setForm({ date: new Date().toISOString().split('T')[0], amount: '', category: '', description: '', client: '' }); setShowModal(true); };

  const saveBudget = async (code, amt) => {
    const amount = parseFloat(amt) || 0;
    setBudgets(p => ({ ...p, [selectedMonth]: { ...p[selectedMonth], [code]: amount } }));
    
    await supabase.from('budgets').upsert({
      user_id: user.id,
      month: selectedMonth,
      category: code,
      amount: amount
    }, { onConflict: 'user_id,month,category' });
  };

  const saveSavingsGoal = async (goal) => {
    setSavingsGoal(goal);
    await supabase.from('user_settings').upsert({
      user_id: user.id,
      savings_goal: goal
    }, { onConflict: 'user_id' });
  };

  const copyPrevBudget = async () => {
    const [y, m] = selectedMonth.split('-');
    const prev = new Date(y, parseInt(m) - 2, 1).toISOString().slice(0, 7);
    if (budgets[prev]) {
      setBudgets(p => ({ ...p, [selectedMonth]: { ...budgets[prev] } }));
      for (const [code, amount] of Object.entries(budgets[prev])) {
        await supabase.from('budgets').upsert({
          user_id: user.id,
          month: selectedMonth,
          category: code,
          amount: amount
        }, { onConflict: 'user_id,month,category' });
      }
    } else {
      alert('No hay presupuesto del mes anterior');
    }
  };

  // Funciones de deudas
  const openDebtModal = (type, data = null) => {
    setEditingDebt(data);
    setDebtModal(type);
    if (type === 'card') setDebtForm(data || { name: '', bank: '', close_day: '15', due_day: '5', color: '#3B82F6' });
    else if (type === 'purchase') setDebtForm({ cardId: data?.cardId || creditCards[0]?.id || '', date: new Date().toISOString().split('T')[0], amount: '', description: '', installments: '1' });
    else if (type === 'supplier') setDebtForm(data || { name: '', phone: '', notes: '' });
    else if (type === 'supplier-movement') setDebtForm({ supplierId: data?.supplierId || suppliers[0]?.id || '', date: new Date().toISOString().split('T')[0], type: data?.type || 'purchase', amount: '', description: '' });
    else if (type === 'pay-card') setDebtForm({ cardId: data?.id || '', amount: data?.nextPayment || 0, date: new Date().toISOString().split('T')[0] });
  };

  const saveCard = async () => {
    if (!debtForm.name) return alert('Ingresá el nombre de la tarjeta');
    setSyncing(true);
    const cardData = { user_id: user.id, name: debtForm.name, bank: debtForm.bank, close_day: parseInt(debtForm.close_day), due_day: parseInt(debtForm.due_day), color: debtForm.color };
    
    if (editingDebt?.id) {
      await supabase.from('credit_cards').update(cardData).eq('id', editingDebt.id);
      setCreditCards(p => p.map(c => c.id === editingDebt.id ? { ...c, ...cardData, id: editingDebt.id } : c));
    } else {
      const { data } = await supabase.from('credit_cards').insert(cardData).select().single();
      if (data) setCreditCards(p => [...p, data]);
    }
    setDebtModal(null);
    setSyncing(false);
  };

  const savePurchase = async () => {
    if (!debtForm.cardId || !debtForm.amount) return alert('Completá tarjeta y monto');
    setSyncing(true);
    const purchaseData = {
      user_id: user.id,
      card_id: parseInt(debtForm.cardId),
      date: debtForm.date,
      amount: parseFloat(debtForm.amount),
      description: debtForm.description,
      installments: parseInt(debtForm.installments) || 1,
      paid_installments: 0,
      paid: false
    };
    const { data } = await supabase.from('card_purchases').insert(purchaseData).select().single();
    if (data) setCardPurchases(p => [...p, { ...data, cardId: data.card_id, paidInstallments: data.paid_installments, amount: parseFloat(data.amount) }]);
    setDebtModal(null);
    setSyncing(false);
  };

  const payCard = async () => {
    const card = creditCards.find(c => c.id === parseInt(debtForm.cardId));
    if (!card) return;
    setSyncing(true);

    // Crear transacción de gasto
    const transData = { user_id: user.id, type: 'expense', date: debtForm.date, amount: parseFloat(debtForm.amount), category: '1-14', description: 'Pago tarjeta ' + card.name, client: null };
    const { data: newTrans } = await supabase.from('transactions').insert(transData).select().single();
    if (newTrans) setTransactions(p => [...p, { ...newTrans, amount: parseFloat(newTrans.amount) }]);

    // Actualizar compras
    const updated = cardPurchases.map(p => {
      if (p.cardId !== card.id || p.paid) return p;
      if (p.installments > 1) {
        const newPaid = (p.paidInstallments || 0) + 1;
        return newPaid >= p.installments ? { ...p, paid: true, paidInstallments: newPaid } : { ...p, paidInstallments: newPaid };
      }
      return { ...p, paid: true };
    });

    for (const p of updated.filter(x => x.cardId === card.id)) {
      await supabase.from('card_purchases').update({ paid: p.paid, paid_installments: p.paidInstallments || 0 }).eq('id', p.id);
    }
    setCardPurchases(updated);
    setDebtModal(null);
    setSyncing(false);
  };

  const saveSupplier = async () => {
    if (!debtForm.name) return alert('Ingresá el nombre del proveedor');
    setSyncing(true);
    const suppData = { user_id: user.id, name: debtForm.name, phone: debtForm.phone, notes: debtForm.notes };
    
    if (editingDebt?.id) {
      await supabase.from('suppliers').update(suppData).eq('id', editingDebt.id);
      setSuppliers(p => p.map(s => s.id === editingDebt.id ? { ...s, ...suppData, id: editingDebt.id } : s));
    } else {
      const { data } = await supabase.from('suppliers').insert(suppData).select().single();
      if (data) setSuppliers(p => [...p, data]);
    }
    setDebtModal(null);
    setSyncing(false);
  };

  const saveSupplierMovement = async () => {
    if (!debtForm.supplierId || !debtForm.amount) return alert('Completá proveedor y monto');
    setSyncing(true);
    
    const moveData = { user_id: user.id, supplier_id: parseInt(debtForm.supplierId), type: debtForm.type, date: debtForm.date, amount: parseFloat(debtForm.amount), description: debtForm.description };
    
    if (debtForm.type === 'payment') {
      const supplier = suppliers.find(s => s.id === parseInt(debtForm.supplierId));
      const transData = { user_id: user.id, type: 'expense', date: debtForm.date, amount: parseFloat(debtForm.amount), category: '1-6', description: 'Pago a ' + (supplier?.name || 'proveedor'), client: null };
      const { data: newTrans } = await supabase.from('transactions').insert(transData).select().single();
      if (newTrans) setTransactions(p => [...p, { ...newTrans, amount: parseFloat(newTrans.amount) }]);
    }
    
    const { data } = await supabase.from('supplier_movements').insert(moveData).select().single();
    if (data) setSupplierMovements(p => [...p, { ...data, supplierId: data.supplier_id, amount: parseFloat(data.amount) }]);
    setDebtModal(null);
    setSyncing(false);
  };

  const deleteCard = async (id) => {
    setSyncing(true);
    await supabase.from('card_purchases').delete().eq('card_id', id);
    await supabase.from('credit_cards').delete().eq('id', id);
    setCreditCards(p => p.filter(c => c.id !== id));
    setCardPurchases(p => p.filter(cp => cp.cardId !== id));
    setSyncing(false);
  };

  const deleteSupplier = async (id) => {
    setSyncing(true);
    await supabase.from('supplier_movements').delete().eq('supplier_id', id);
    await supabase.from('suppliers').delete().eq('id', id);
    setSuppliers(p => p.filter(s => s.id !== id));
    setSupplierMovements(p => p.filter(m => m.supplierId !== id));
    setSyncing(false);
  };

  // Exportaciones
  const exportExcel = () => {
    try {
      const transData = [['Fecha', 'Tipo', 'Categoría', 'Monto', 'Descripción', 'Cliente']];
      filtered.forEach(t => transData.push([t.date, t.type === 'income' ? 'Ingreso' : 'Gasto', getCategoryPath(t.type === 'income' ? INCOME_CATEGORIES : EXPENSE_CATEGORIES, t.category).join(' > '), t.amount, t.description || '', t.client || '']));
      
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(transData), 'Transacciones');
      XLSX.writeFile(wb, 'Control_Financiero.xlsx');
      setShowExport(false);
    } catch (err) { alert('Error: ' + err.message); }
  };

  const exportPDF = () => {
    const html = `<!DOCTYPE html><html><head><meta charset="UTF-8"><title>Reporte</title><style>body{font-family:system-ui;padding:20px}table{width:100%;border-collapse:collapse;margin:20px 0}th,td{border:1px solid #e2e8f0;padding:8px}th{background:#f1f5f9}.green{color:#16a34a}.red{color:#dc2626}</style></head><body><h1>Reporte Financiero</h1><p>Período: ${dateFilter.start} a ${dateFilter.end}</p><h2>Resumen</h2><p>Ingresos: ${formatCurrency(totalIncome)} | Gastos: ${formatCurrency(totalExpense)} | Balance: ${formatCurrency(balance)}</p></body></html>`;
    const blob = new Blob([html], { type: 'text/html' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = 'Reporte.html';
    a.click();
    setShowExport(false);
  };

  const handleLogout = async () => {
    await supabase.auth.signOut();
    setUser(null);
  };

  const categories = modalType === 'income' ? INCOME_CATEGORIES : EXPENSE_CATEGORIES;

  // Estilos
  const styles = {
    app: { minHeight: '100vh', background: 'linear-gradient(135deg, #0f172a 0%, #1e293b 50%, #0f172a 100%)', color: '#f1f5f9', fontFamily: 'system-ui, sans-serif' },
    header: { padding: '16px 20px', borderBottom: '1px solid rgba(255,255,255,0.1)', display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 12 },
    btn: { padding: '10px 18px', borderRadius: 10, border: 'none', cursor: 'pointer', fontWeight: 500, fontSize: 13, display: 'inline-flex', alignItems: 'center', gap: 6, transition: 'all 0.2s' },
    btnGreen: { background: 'linear-gradient(135deg, #10B981, #059669)', color: 'white' },
    btnRed: { background: 'linear-gradient(135deg, #EF4444, #DC2626)', color: 'white' },
    btnGhost: { background: 'rgba(255,255,255,0.1)', color: '#f1f5f9', border: '1px solid rgba(255,255,255,0.15)' },
    nav: { display: 'flex', gap: 4, padding: '8px 12px', background: 'rgba(0,0,0,0.2)', overflowX: 'auto' },
    navBtn: { padding: '10px 16px', borderRadius: 10, border: 'none', cursor: 'pointer', fontSize: 13, whiteSpace: 'nowrap', transition: 'all 0.2s' },
    main: { padding: 20, maxWidth: 1200, margin: '0 auto' },
    card: { background: 'rgba(255,255,255,0.05)', border: '1px solid rgba(255,255,255,0.1)', borderRadius: 16, padding: 20, marginBottom: 16 },
    statCard: { background: 'rgba(255,255,255,0.05)', borderRadius: 16, padding: 20 },
    input: { width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.3)', border: '1px solid rgba(255,255,255,0.1)', borderRadius: 10, color: '#f1f5f9', fontSize: 14, outline: 'none' },
    modal: { position: 'fixed', inset: 0, background: 'rgba(0,0,0,0.8)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 1000, padding: 16 },
    modalContent: { background: 'linear-gradient(135deg, #1e293b, #0f172a)', border: '1px solid rgba(255,255,255,0.1)', borderRadius: 20, padding: 24, width: '100%', maxWidth: 500, maxHeight: '90vh', overflowY: 'auto' }
  };

  // Loading auth
  if (authLoading) {
    return (
      <div style={{ ...styles.app, display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
        <div style={{ textAlign: 'center' }}>
          <div style={{ fontSize: 48, marginBottom: 16 }}>💰</div>
          <div style={{ color: '#64748b' }}>Cargando...</div>
        </div>
      </div>
    );
  }

  // No user = show auth
  if (!user) {
    return <AuthScreen onLogin={setUser} />;
  }

  return (
    <div style={styles.app}>
      {/* Sync indicator */}
      {syncing && (
        <div style={{ position: 'fixed', top: 12, left: '50%', transform: 'translateX(-50%)', background: 'rgba(59,130,246,0.9)', padding: '8px 16px', borderRadius: 20, fontSize: 12, zIndex: 1001, display: 'flex', alignItems: 'center', gap: 8 }}>
          <span style={{ animation: 'spin 1s linear infinite' }}>⟳</span> Sincronizando...
        </div>
      )}

      {/* Header */}
      <header style={styles.header}>
        <div style={{ display: 'flex', alignItems: 'center', gap: 12 }}>
          <div style={{ width: 40, height: 40, borderRadius: 12, background: 'linear-gradient(135deg, #10B981, #059669)', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: 20 }}>💰</div>
          <div><h1 style={{ fontSize: 18, fontWeight: 600 }}>Control Financiero</h1><p style={{ fontSize: 11, color: '#64748b' }}>{user.email}</p></div>
        </div>
        <div style={{ display: 'flex', gap: 10, alignItems: 'center', flexWrap: 'wrap' }}>
          <div style={{ position: 'relative' }}>
            <button onClick={() => setShowExport(!showExport)} style={{ ...styles.btn, ...styles.btnGhost }}>📥</button>
            {showExport && (
              <div style={{ position: 'absolute', top: '100%', right: 0, marginTop: 8, background: '#1e293b', border: '1px solid rgba(255,255,255,0.1)', borderRadius: 12, padding: 8, minWidth: 150, zIndex: 50 }}>
                <div onClick={exportExcel} style={{ padding: 10, borderRadius: 8, cursor: 'pointer', color: '#f1f5f9' }}>📊 Excel</div>
                <div onClick={exportPDF} style={{ padding: 10, borderRadius: 8, cursor: 'pointer', color: '#f1f5f9' }}>📄 PDF</div>
              </div>
            )}
          </div>
          <button onClick={() => openModal('income')} style={{ ...styles.btn, ...styles.btnGreen }}>+ Ingreso</button>
          <button onClick={() => openModal('expense')} style={{ ...styles.btn, ...styles.btnRed }}>− Gasto</button>
          <button onClick={handleLogout} style={{ ...styles.btn, ...styles.btnGhost, padding: '10px' }}>🚪</button>
        </div>
      </header>

      {/* Nav */}
      <nav style={styles.nav}>
        {[['dashboard', '📊'], ['budget', '🎯'], ['income', '📈'], ['expenses', '📉'], ['debts', '💳'], ['savings', '🐷'], ['all', '📋']].map(([v, icon]) => (
          <button key={v} onClick={() => setView(v)} style={{ ...styles.navBtn, background: view === v ? 'rgba(16,185,129,0.2)' : 'transparent', color: view === v ? '#10B981' : '#94a3b8' }}>{icon}</button>
        ))}
      </nav>

      <main style={styles.main}>
        {/* Filtros */}
        {!['budget', 'savings', 'debts'].includes(view) && (
          <div style={{ ...styles.card, display: 'flex', gap: 12, alignItems: 'center', flexWrap: 'wrap', padding: 12 }}>
            <input type="date" value={dateFilter.start} onChange={e => setDateFilter(p => ({ ...p, start: e.target.value }))} style={{ ...styles.input, width: 'auto', padding: 8 }} />
            <span style={{ color: '#64748b' }}>a</span>
            <input type="date" value={dateFilter.end} onChange={e => setDateFilter(p => ({ ...p, end: e.target.value }))} style={{ ...styles.input, width: 'auto', padding: 8 }} />
            <button onClick={() => { const n = new Date(); setDateFilter({ start: new Date(n.getFullYear(), n.getMonth(), 1).toISOString().split('T')[0], end: n.toISOString().split('T')[0] }); }} style={{ ...styles.btn, ...styles.btnGhost, padding: '8px 12px' }}>Este mes</button>
          </div>
        )}

        {/* DASHBOARD */}
        {view === 'dashboard' && (
          <>
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(140px, 1fr))', gap: 12, marginBottom: 20 }}>
              <div style={{ ...styles.statCard, borderTop: '3px solid #10B981' }}><div style={{ fontSize: 11, color: '#64748b' }}>Ingresos</div><div style={{ fontSize: 20, fontWeight: 700, color: '#10B981' }}>{formatCurrency(totalIncome)}</div></div>
              <div style={{ ...styles.statCard, borderTop: '3px solid #EF4444' }}><div style={{ fontSize: 11, color: '#64748b' }}>Gastos</div><div style={{ fontSize: 20, fontWeight: 700, color: '#EF4444' }}>{formatCurrency(totalExpense)}</div></div>
              <div style={{ ...styles.statCard, borderTop: '3px solid #3B82F6' }}><div style={{ fontSize: 11, color: '#64748b' }}>Balance</div><div style={{ fontSize: 20, fontWeight: 700, color: balance >= 0 ? '#3B82F6' : '#EF4444' }}>{formatCurrency(balance)}</div></div>
              <div style={{ ...styles.statCard, borderTop: '3px solid #F59E0B' }}><div style={{ fontSize: 11, color: '#64748b' }}>Deuda</div><div style={{ fontSize: 20, fontWeight: 700, color: '#F59E0B' }}>{formatCurrency(totalDebt)}</div></div>
            </div>

            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(280px, 1fr))', gap: 16 }}>
              <div style={styles.card}>
                <h3 style={{ marginBottom: 12, fontWeight: 500, fontSize: 14 }}>📈 Evolución</h3>
                <ResponsiveContainer width="100%" height={180}>
                  <AreaChart data={monthlyHistory}>
                    <XAxis dataKey="month" stroke="#64748b" fontSize={10} />
                    <YAxis stroke="#64748b" fontSize={10} tickFormatter={v => `${(v/1000).toFixed(0)}k`} />
                    <Tooltip contentStyle={{ background: '#1e293b', border: 'none', borderRadius: 8, fontSize: 11 }} formatter={v => formatCurrency(v)} />
                    <Area type="monotone" dataKey="ingresos" stroke="#10B981" fill="rgba(16,185,129,0.2)" />
                    <Area type="monotone" dataKey="gastos" stroke="#EF4444" fill="rgba(239,68,68,0.2)" />
                  </AreaChart>
                </ResponsiveContainer>
              </div>

              <div style={styles.card}>
                <h3 style={{ marginBottom: 12, fontWeight: 500, fontSize: 14 }}>🎯 Presupuesto vs Real</h3>
                {budgetComparison.map(cat => (
                  <div key={cat.code} style={{ marginBottom: 12 }}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: 12, marginBottom: 4 }}>
                      <span>{cat.icon} {cat.name}</span>
                      <span style={{ color: cat.spent <= cat.budgeted ? '#10B981' : '#EF4444' }}>{formatCurrency(cat.spent)}/{formatCurrency(cat.budgeted)}</span>
                    </div>
                    <ProgressBar spent={cat.spent} budget={cat.budgeted} showLabels={false} />
                  </div>
                ))}
              </div>
            </div>
          </>
        )}

        {/* PRESUPUESTO */}
        {view === 'budget' && (
          <>
            <div style={{ ...styles.card, display: 'flex', gap: 12, alignItems: 'center', flexWrap: 'wrap', padding: 12 }}>
              <input type="month" value={selectedMonth} onChange={e => setSelectedMonth(e.target.value)} style={{ ...styles.input, width: 'auto' }} />
              <button onClick={copyPrevBudget} style={{ ...styles.btn, ...styles.btnGhost }}>📋 Copiar anterior</button>
              <span style={{ marginLeft: 'auto', color: '#8B5CF6', fontWeight: 600 }}>Total: {formatCurrency(totalBudgeted)}</span>
            </div>

            <div style={styles.card}>
              {Object.entries(EXPENSE_CATEGORIES).map(([code, cat]) => {
                const budgeted = budgetViewBudget[code] || 0;
                const spent = expByMain[code] || 0;
                return (
                  <div key={code} style={{ marginBottom: 20 }}>
                    <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', padding: 12, background: 'rgba(0,0,0,0.2)', borderRadius: 10, marginBottom: 8 }}>
                      <span>{cat.icon} {cat.name} <span style={{ fontSize: 11, color: '#64748b' }}>({formatCurrency(spent)} gastado)</span></span>
                      <input type="number" value={budgeted || ''} onChange={e => saveBudget(code, e.target.value)} placeholder="0" style={{ ...styles.input, width: 100, padding: 8, textAlign: 'right' }} />
                    </div>
                    {budgeted > 0 && <ProgressBar spent={spent} budget={budgeted} />}
                  </div>
                );
              })}
            </div>
          </>
        )}

        {/* DEUDAS */}
        {view === 'debts' && (
          <>
            <div style={{ ...styles.card, padding: 8, marginBottom: 16, display: 'flex', gap: 8 }}>
              <button onClick={() => setDebtSubView('cards')} style={{ ...styles.btn, flex: 1, justifyContent: 'center', ...(debtSubView === 'cards' ? styles.btnGreen : styles.btnGhost) }}>💳 Tarjetas</button>
              <button onClick={() => setDebtSubView('suppliers')} style={{ ...styles.btn, flex: 1, justifyContent: 'center', ...(debtSubView === 'suppliers' ? styles.btnGreen : styles.btnGhost) }}>🏪 Proveedores</button>
            </div>

            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(140px, 1fr))', gap: 12, marginBottom: 16 }}>
              <div style={{ ...styles.statCard, borderTop: '3px solid #F59E0B' }}><div style={{ fontSize: 11, color: '#64748b' }}>Total</div><div style={{ fontSize: 20, fontWeight: 700, color: '#F59E0B' }}>{formatCurrency(totalDebt)}</div></div>
              <div style={{ ...styles.statCard, borderTop: '3px solid #3B82F6' }}><div style={{ fontSize: 11, color: '#64748b' }}>Tarjetas</div><div style={{ fontSize: 20, fontWeight: 700, color: '#3B82F6' }}>{formatCurrency(totalCardDebt)}</div></div>
              <div style={{ ...styles.statCard, borderTop: '3px solid #8B5CF6' }}><div style={{ fontSize: 11, color: '#64748b' }}>Proveedores</div><div style={{ fontSize: 20, fontWeight: 700, color: '#8B5CF6' }}>{formatCurrency(totalSupplierDebt)}</div></div>
            </div>

            {debtSubView === 'cards' && (
              <>
                <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: 12 }}>
                  <h3 style={{ fontWeight: 500 }}>💳 Tarjetas</h3>
                  <div style={{ display: 'flex', gap: 8 }}>
                    <button onClick={() => openDebtModal('card')} style={{ ...styles.btn, ...styles.btnGhost, padding: '8px 12px' }}>+ Tarjeta</button>
                    {creditCards.length > 0 && <button onClick={() => openDebtModal('purchase')} style={{ ...styles.btn, ...styles.btnGreen, padding: '8px 12px' }}>+ Consumo</button>}
                  </div>
                </div>

                {cardDebts.map(card => (
                  <div key={card.id} style={{ ...styles.card, marginBottom: 12 }}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 8 }}>
                      <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
                        <div style={{ width: 36, height: 24, borderRadius: 4, background: card.color || '#3B82F6' }} />
                        <div><div style={{ fontWeight: 600, fontSize: 14 }}>{card.name}</div><div style={{ fontSize: 11, color: '#64748b' }}>{card.bank}</div></div>
                      </div>
                      <div style={{ fontSize: 18, fontWeight: 700, color: card.totalDebt > 0 ? '#F59E0B' : '#10B981' }}>{formatCurrency(card.totalDebt)}</div>
                    </div>
                    <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
                      <button onClick={() => openDebtModal('purchase', { cardId: card.id })} style={{ ...styles.btn, ...styles.btnGhost, padding: '6px 10px', fontSize: 11 }}>+ Consumo</button>
                      {card.nextPayment > 0 && <button onClick={() => openDebtModal('pay-card', card)} style={{ ...styles.btn, ...styles.btnGreen, padding: '6px 10px', fontSize: 11 }}>Pagar</button>}
                      <button onClick={() => deleteCard(card.id)} style={{ ...styles.btn, ...styles.btnGhost, padding: '6px 10px', fontSize: 11, color: '#EF4444' }}>🗑️</button>
                    </div>
                  </div>
                ))}
              </>
            )}

            {debtSubView === 'suppliers' && (
              <>
                <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: 12 }}>
                  <h3 style={{ fontWeight: 500 }}>🏪 Proveedores</h3>
                  <div style={{ display: 'flex', gap: 8 }}>
                    <button onClick={() => openDebtModal('supplier')} style={{ ...styles.btn, ...styles.btnGhost, padding: '8px 12px' }}>+ Proveedor</button>
                    {suppliers.length > 0 && <button onClick={() => openDebtModal('supplier-movement')} style={{ ...styles.btn, ...styles.btnGreen, padding: '8px 12px' }}>+ Movimiento</button>}
                  </div>
                </div>

                {supplierDebts.map(s => (
                  <div key={s.id} style={{ ...styles.card, marginBottom: 12 }}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 8 }}>
                      <div><div style={{ fontWeight: 600, fontSize: 14 }}>{s.name}</div>{s.phone && <div style={{ fontSize: 11, color: '#64748b' }}>{s.phone}</div>}</div>
                      <div style={{ fontSize: 18, fontWeight: 700, color: s.balance > 0 ? '#F59E0B' : '#10B981' }}>{formatCurrency(Math.abs(s.balance))}</div>
                    </div>
                    <div style={{ display: 'flex', gap: 6 }}>
                      <button onClick={() => openDebtModal('supplier-movement', { supplierId: s.id, type: 'purchase' })} style={{ ...styles.btn, ...styles.btnGhost, padding: '6px 10px', fontSize: 11 }}>+ Compra</button>
                      <button onClick={() => openDebtModal('supplier-movement', { supplierId: s.id, type: 'payment' })} style={{ ...styles.btn, ...styles.btnGreen, padding: '6px 10px', fontSize: 11 }}>Pagar</button>
                      <button onClick={() => deleteSupplier(s.id)} style={{ ...styles.btn, ...styles.btnGhost, padding: '6px 10px', fontSize: 11, color: '#EF4444' }}>🗑️</button>
                    </div>
                  </div>
                ))}
              </>
            )}
          </>
        )}

        {/* AHORRO */}
        {view === 'savings' && (
          <div style={styles.card}>
            <div style={{ display: 'flex', alignItems: 'center', gap: 12, marginBottom: 20 }}>
              <span style={{ fontSize: 40 }}>🐷</span>
              <h2 style={{ fontSize: 20, fontWeight: 600 }}>Meta de Ahorro</h2>
            </div>
            <div style={{ marginBottom: 20 }}>
              <label style={{ display: 'block', marginBottom: 6, color: '#94a3b8', fontSize: 13 }}>Meta mensual</label>
              <input type="number" value={savingsGoal || ''} onChange={e => saveSavingsGoal(parseFloat(e.target.value) || 0)} placeholder="100000" style={{ ...styles.input, fontSize: 18 }} />
            </div>
            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12, marginBottom: 20 }}>
              <div style={{ padding: 16, background: 'rgba(16,185,129,0.1)', borderRadius: 12, textAlign: 'center' }}>
                <div style={{ fontSize: 11, color: '#64748b' }}>Ahorro actual</div>
                <div style={{ fontSize: 24, fontWeight: 700, color: balance >= 0 ? '#10B981' : '#EF4444' }}>{formatCurrency(balance)}</div>
              </div>
              <div style={{ padding: 16, background: 'rgba(59,130,246,0.1)', borderRadius: 12, textAlign: 'center' }}>
                <div style={{ fontSize: 11, color: '#64748b' }}>Meta</div>
                <div style={{ fontSize: 24, fontWeight: 700, color: '#3B82F6' }}>{formatCurrency(savingsGoal)}</div>
              </div>
            </div>
            {savingsGoal > 0 && (
              <>
                <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: 6, fontSize: 13 }}>
                  <span style={{ color: '#64748b' }}>Progreso</span>
                  <span style={{ color: savingsProgress >= 100 ? '#10B981' : '#F59E0B', fontWeight: 600 }}>{savingsProgress.toFixed(0)}%</span>
                </div>
                <div style={{ height: 20, background: 'rgba(255,255,255,0.1)', borderRadius: 10, overflow: 'hidden' }}>
                  <div style={{ height: '100%', width: `${Math.min(Math.max(savingsProgress, 0), 100)}%`, background: savingsProgress >= 100 ? '#10B981' : '#F59E0B', borderRadius: 10 }} />
                </div>
              </>
            )}
          </div>
        )}

        {/* TRANSACCIONES */}
        {['income', 'expenses', 'all'].includes(view) && (
          <div style={styles.card}>
            <h3 style={{ marginBottom: 12, fontWeight: 500 }}>{view === 'income' ? '📈 Ingresos' : view === 'expenses' ? '📉 Gastos' : '📋 Historial'}</h3>
            {(view === 'income' ? incomes : view === 'expenses' ? expenses : filtered).sort((a, b) => b.date.localeCompare(a.date)).map(t => (
              <div key={t.id} style={{ padding: 12, marginBottom: 8, background: 'rgba(0,0,0,0.2)', borderRadius: 10, display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 12, flexWrap: 'wrap' }}>
                <div style={{ flex: 1, minWidth: 150 }}>
                  <div style={{ fontSize: 11, color: '#64748b' }}>{formatDate(t.date)}</div>
                  <div style={{ fontSize: 13 }}>{getCategoryPath(t.type === 'income' ? INCOME_CATEGORIES : EXPENSE_CATEGORIES, t.category).join(' → ')}</div>
                  {t.description && <div style={{ fontSize: 11, color: '#94a3b8' }}>{t.description}</div>}
                </div>
                <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
                  <span style={{ fontSize: 16, fontWeight: 700, color: t.type === 'income' ? '#10B981' : '#EF4444' }}>{t.type === 'income' ? '+' : '-'}{formatCurrency(t.amount)}</span>
                  <button onClick={() => handleEdit(t)} style={{ background: 'none', border: 'none', cursor: 'pointer' }}>✏️</button>
                  <button onClick={() => setDeleteConfirm(t.id)} style={{ background: 'none', border: 'none', cursor: 'pointer', color: '#EF4444' }}>🗑️</button>
                </div>
              </div>
            ))}
            {(view === 'income' ? incomes : view === 'expenses' ? expenses : filtered).length === 0 && (
              <div style={{ padding: 40, textAlign: 'center', color: '#64748b' }}>Sin datos</div>
            )}
          </div>
        )}
      </main>

      {/* MODAL TRANSACCIÓN */}
      {showModal && (
        <div style={styles.modal} onClick={() => setShowModal(false)}>
          <div style={styles.modalContent} onClick={e => e.stopPropagation()}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 16 }}>
              <h2 style={{ fontSize: 16, fontWeight: 600 }}>{editing ? 'Editar' : 'Nuevo'} {modalType === 'income' ? 'Ingreso' : 'Gasto'}</h2>
              <button onClick={() => setShowModal(false)} style={{ background: 'none', border: 'none', color: '#94a3b8', fontSize: 20, cursor: 'pointer' }}>×</button>
            </div>

            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12, marginBottom: 12 }}>
              <div><label style={{ display: 'block', marginBottom: 4, color: '#94a3b8', fontSize: 11 }}>Fecha</label><input type="date" value={form.date} onChange={e => setForm(p => ({ ...p, date: e.target.value }))} style={styles.input} /></div>
              <div><label style={{ display: 'block', marginBottom: 4, color: '#94a3b8', fontSize: 11 }}>Monto</label><input type="number" value={form.amount} onChange={e => setForm(p => ({ ...p, amount: e.target.value }))} placeholder="0" style={styles.input} /></div>
            </div>

            <div style={{ marginBottom: 12 }}>
              <label style={{ display: 'block', marginBottom: 4, color: '#94a3b8', fontSize: 11 }}>Categoría</label>
              <div style={{ background: 'rgba(0,0,0,0.2)', padding: 12, borderRadius: 10, maxHeight: 200, overflowY: 'auto' }}>
                <HierarchicalSelector categories={categories} value={form.category} onChange={c => setForm(p => ({ ...p, category: c }))} label="Seleccionar" />
              </div>
            </div>

            <div style={{ marginBottom: 16 }}><label style={{ display: 'block', marginBottom: 4, color: '#94a3b8', fontSize: 11 }}>Descripción</label><input type="text" value={form.description} onChange={e => setForm(p => ({ ...p, description: e.target.value }))} placeholder="Opcional" style={styles.input} /></div>

            <div style={{ display: 'flex', gap: 12 }}>
              <button onClick={resetForm} style={{ ...styles.btn, ...styles.btnGhost, flex: 1, justifyContent: 'center' }}>Cancelar</button>
              <button onClick={handleSave} style={{ ...styles.btn, ...(modalType === 'income' ? styles.btnGreen : styles.btnRed), flex: 1, justifyContent: 'center' }}>Guardar</button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL ELIMINAR */}
      {deleteConfirm && (
        <div style={styles.modal} onClick={() => setDeleteConfirm(null)}>
          <div style={{ ...styles.modalContent, maxWidth: 320, textAlign: 'center' }} onClick={e => e.stopPropagation()}>
            <div style={{ fontSize: 40, marginBottom: 12 }}>🗑️</div>
            <h3 style={{ marginBottom: 16 }}>¿Eliminar?</h3>
            <div style={{ display: 'flex', gap: 12 }}>
              <button onClick={() => setDeleteConfirm(null)} style={{ ...styles.btn, ...styles.btnGhost, flex: 1, justifyContent: 'center' }}>No</button>
              <button onClick={confirmDelete} style={{ ...styles.btn, ...styles.btnRed, flex: 1, justifyContent: 'center' }}>Sí</button>
            </div>
          </div>
        </div>
      )}

      {/* MODALES DEUDAS */}
      {debtModal && (
        <div style={styles.modal} onClick={() => setDebtModal(null)}>
          <div style={styles.modalContent} onClick={e => e.stopPropagation()}>
            
            {debtModal === 'card' && (
              <>
                <h2 style={{ fontSize: 16, marginBottom: 16 }}>{editingDebt ? 'Editar' : 'Nueva'} Tarjeta</h2>
                <div style={{ marginBottom: 12 }}><input type="text" value={debtForm.name || ''} onChange={e => setDebtForm(p => ({ ...p, name: e.target.value }))} placeholder="Nombre (Visa Gold)" style={styles.input} /></div>
                <div style={{ marginBottom: 12 }}><input type="text" value={debtForm.bank || ''} onChange={e => setDebtForm(p => ({ ...p, bank: e.target.value }))} placeholder="Banco" style={styles.input} /></div>
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12, marginBottom: 12 }}>
                  <input type="number" value={debtForm.close_day || ''} onChange={e => setDebtForm(p => ({ ...p, close_day: e.target.value }))} placeholder="Día cierre" style={styles.input} />
                  <input type="number" value={debtForm.due_day || ''} onChange={e => setDebtForm(p => ({ ...p, due_day: e.target.value }))} placeholder="Día vence" style={styles.input} />
                </div>
                <div style={{ display: 'flex', gap: 8, marginBottom: 16 }}>
                  {['#3B82F6', '#10B981', '#F59E0B', '#EF4444', '#8B5CF6'].map(c => (
                    <button key={c} onClick={() => setDebtForm(p => ({ ...p, color: c }))} style={{ width: 32, height: 32, borderRadius: 6, background: c, border: debtForm.color === c ? '2px solid white' : 'none', cursor: 'pointer' }} />
                  ))}
                </div>
                <div style={{ display: 'flex', gap: 12 }}>
                  <button onClick={() => setDebtModal(null)} style={{ ...styles.btn, ...styles.btnGhost, flex: 1, justifyContent: 'center' }}>Cancelar</button>
                  <button onClick={saveCard} style={{ ...styles.btn, ...styles.btnGreen, flex: 1, justifyContent: 'center' }}>Guardar</button>
                </div>
              </>
            )}

            {debtModal === 'purchase' && (
              <>
                <h2 style={{ fontSize: 16, marginBottom: 16 }}>Registrar Consumo</h2>
                <div style={{ marginBottom: 12 }}>
                  <select value={debtForm.cardId || ''} onChange={e => setDebtForm(p => ({ ...p, cardId: e.target.value }))} style={styles.input}>
                    <option value="">Seleccionar tarjeta</option>
                    {creditCards.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}
                  </select>
                </div>
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12, marginBottom: 12 }}>
                  <input type="date" value={debtForm.date || ''} onChange={e => setDebtForm(p => ({ ...p, date: e.target.value }))} style={styles.input} />
                  <input type="number" value={debtForm.amount || ''} onChange={e => setDebtForm(p => ({ ...p, amount: e.target.value }))} placeholder="Monto" style={styles.input} />
                </div>
                <div style={{ marginBottom: 12 }}>
                  <select value={debtForm.installments || '1'} onChange={e => setDebtForm(p => ({ ...p, installments: e.target.value }))} style={styles.input}>
                    {[1, 2, 3, 6, 12, 18, 24].map(n => <option key={n} value={n}>{n === 1 ? 'Un pago' : `${n} cuotas`}</option>)}
                  </select>
                </div>
                <div style={{ marginBottom: 16 }}><input type="text" value={debtForm.description || ''} onChange={e => setDebtForm(p => ({ ...p, description: e.target.value }))} placeholder="Descripción" style={styles.input} /></div>
                <div style={{ display: 'flex', gap: 12 }}>
                  <button onClick={() => setDebtModal(null)} style={{ ...styles.btn, ...styles.btnGhost, flex: 1, justifyContent: 'center' }}>Cancelar</button>
                  <button onClick={savePurchase} style={{ ...styles.btn, ...styles.btnGreen, flex: 1, justifyContent: 'center' }}>Guardar</button>
                </div>
              </>
            )}

            {debtModal === 'pay-card' && (
              <>
                <h2 style={{ fontSize: 16, marginBottom: 16 }}>Pagar Tarjeta</h2>
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12, marginBottom: 16 }}>
                  <input type="date" value={debtForm.date || ''} onChange={e => setDebtForm(p => ({ ...p, date: e.target.value }))} style={styles.input} />
                  <input type="number" value={debtForm.amount || ''} onChange={e => setDebtForm(p => ({ ...p, amount: e.target.value }))} placeholder="Monto" style={styles.input} />
                </div>
                <div style={{ display: 'flex', gap: 12 }}>
                  <button onClick={() => setDebtModal(null)} style={{ ...styles.btn, ...styles.btnGhost, flex: 1, justifyContent: 'center' }}>Cancelar</button>
                  <button onClick={payCard} style={{ ...styles.btn, ...styles.btnGreen, flex: 1, justifyContent: 'center' }}>Pagar</button>
                </div>
              </>
            )}

            {debtModal === 'supplier' && (
              <>
                <h2 style={{ fontSize: 16, marginBottom: 16 }}>{editingDebt ? 'Editar' : 'Nuevo'} Proveedor</h2>
                <div style={{ marginBottom: 12 }}><input type="text" value={debtForm.name || ''} onChange={e => setDebtForm(p => ({ ...p, name: e.target.value }))} placeholder="Nombre" style={styles.input} /></div>
                <div style={{ marginBottom: 12 }}><input type="text" value={debtForm.phone || ''} onChange={e => setDebtForm(p => ({ ...p, phone: e.target.value }))} placeholder="Teléfono" style={styles.input} /></div>
                <div style={{ marginBottom: 16 }}><input type="text" value={debtForm.notes || ''} onChange={e => setDebtForm(p => ({ ...p, notes: e.target.value }))} placeholder="Notas" style={styles.input} /></div>
                <div style={{ display: 'flex', gap: 12 }}>
                  <button onClick={() => setDebtModal(null)} style={{ ...styles.btn, ...styles.btnGhost, flex: 1, justifyContent: 'center' }}>Cancelar</button>
                  <button onClick={saveSupplier} style={{ ...styles.btn, ...styles.btnGreen, flex: 1, justifyContent: 'center' }}>Guardar</button>
                </div>
              </>
            )}

            {debtModal === 'supplier-movement' && (
              <>
                <h2 style={{ fontSize: 16, marginBottom: 16 }}>{debtForm.type === 'purchase' ? 'Compra' : 'Pago'}</h2>
                <div style={{ marginBottom: 12 }}>
                  <select value={debtForm.supplierId || ''} onChange={e => setDebtForm(p => ({ ...p, supplierId: e.target.value }))} style={styles.input}>
                    <option value="">Seleccionar proveedor</option>
                    {suppliers.map(s => <option key={s.id} value={s.id}>{s.name}</option>)}
                  </select>
                </div>
                <div style={{ display: 'flex', gap: 8, marginBottom: 12 }}>
                  <button onClick={() => setDebtForm(p => ({ ...p, type: 'purchase' }))} style={{ ...styles.btn, flex: 1, justifyContent: 'center', ...(debtForm.type === 'purchase' ? styles.btnRed : styles.btnGhost) }}>Compra</button>
                  <button onClick={() => setDebtForm(p => ({ ...p, type: 'payment' }))} style={{ ...styles.btn, flex: 1, justifyContent: 'center', ...(debtForm.type === 'payment' ? styles.btnGreen : styles.btnGhost) }}>Pago</button>
                </div>
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12, marginBottom: 12 }}>
                  <input type="date" value={debtForm.date || ''} onChange={e => setDebtForm(p => ({ ...p, date: e.target.value }))} style={styles.input} />
                  <input type="number" value={debtForm.amount || ''} onChange={e => setDebtForm(p => ({ ...p, amount: e.target.value }))} placeholder="Monto" style={styles.input} />
                </div>
                <div style={{ marginBottom: 16 }}><input type="text" value={debtForm.description || ''} onChange={e => setDebtForm(p => ({ ...p, description: e.target.value }))} placeholder="Descripción" style={styles.input} /></div>
                <div style={{ display: 'flex', gap: 12 }}>
                  <button onClick={() => setDebtModal(null)} style={{ ...styles.btn, ...styles.btnGhost, flex: 1, justifyContent: 'center' }}>Cancelar</button>
                  <button onClick={saveSupplierMovement} style={{ ...styles.btn, ...styles.btnGreen, flex: 1, justifyContent: 'center' }}>Guardar</button>
                </div>
              </>
            )}
          </div>
        </div>
      )}

      <style>{`@keyframes spin { from { transform: rotate(0deg); } to { transform: rotate(360deg); } }`}</style>
    </div>
  );
}

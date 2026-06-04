/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useEffect, useMemo } from 'react';
import * as XLSX from 'xlsx';
import { 
  Package, 
  AlertTriangle, 
  XCircle, 
  Plus, 
  FileSpreadsheet, 
  Moon, 
  Sun, 
  Search, 
  Filter, 
  Trash2, 
  Edit, 
  TrendingUp, 
  Download, 
  CheckCircle2, 
  User, 
  MapPin, 
  Calendar, 
  FileText, 
  ChevronRight,
  ClipboardList,
  PlusCircle,
  MinusCircle,
  RefreshCw,
  Info,
  Database,
  Cloud,
  Check,
  Zap,
  Copy,
  AlertCircle
} from 'lucide-react';

import { 
  BarChart, 
  Bar, 
  XAxis, 
  YAxis, 
  Tooltip, 
  ResponsiveContainer, 
  Cell,
  PieChart, 
  Pie
} from 'recharts';

// Import our new Supabase client setup
import { supabase, isSupabaseConfigured } from './supabaseClient';

interface InventoryItem {
  id: string;
  category: string;
  name: string;
  description: string;
  quantity: number;
  criticalLevel: number;
}

interface IssuanceLog {
  id: string;
  date: string;
  category: string;
  name: string;
  qtyIssued: number;
  location: string;
  purpose: string;
  requestedBy: string;
}

const DEFAULT_CATEGORIES = [
  "Office Supplies",
  "Construction Supplies",
  "Janitorial Supplies",
  "Electrical Supplies",
  "I.T. Supplies"
];

const INITIAL_INVENTORY: InventoryItem[] = [
  {
    id: "inv-1",
    category: "Electrical Supplies",
    name: "LED Bulb 12W",
    description: "Warm White, energy efficient E27 base led lamps",
    quantity: 12,
    criticalLevel: 5
  },
  {
    id: "inv-2",
    category: "Office Supplies",
    name: "A4 Copy Paper (Hard Copy)",
    description: "Premium grade 80gsm multi-purpose paper sheets",
    quantity: 3,
    criticalLevel: 10
  },
  {
    id: "inv-3",
    category: "Construction Supplies",
    name: "Safety Helmet Shell",
    description: "High-density yellow protective helmets for field engineers",
    quantity: 8,
    criticalLevel: 4
  },
  {
    id: "inv-4",
    category: "Janitorial Supplies",
    name: "Heavy Duty Cobweb Broom",
    description: "Extendable fiber bristles with lightweight steel post handle",
    quantity: 0,
    criticalLevel: 2
  },
  {
    id: "inv-5",
    category: "I.T. Supplies",
    name: "CAT6 Gigabit Ethernet Cable",
    description: "Solid copper conductors, fluke tested, 305m roll",
    quantity: 2,
    criticalLevel: 2
  },
  {
    id: "inv-6",
    category: "Office Supplies",
    name: "Gel Ink Rollerball Pens (Black)",
    description: "Retractable 0.5mm ultra fine tip pens package of 12",
    quantity: 25,
    criticalLevel: 8
  },
  {
    id: "inv-7",
    category: "I.T. Supplies",
    name: "Wireless Optical Mouse",
    description: "Ergonomic design, high-precision tracking with nano USB receiver",
    quantity: 1,
    criticalLevel: 3
  }
];

const INITIAL_ISSUANCE: IssuanceLog[] = [
  {
    id: "log-1",
    date: "2026-06-01",
    category: "Electrical Supplies",
    name: "LED Bulb 12W",
    qtyIssued: 4,
    location: "Engineering Office, 2nd Floor",
    purpose: "Replacing burnt hallway lighting elements",
    requestedBy: "Mark Dela Cruz"
  },
  {
    id: "log-2",
    date: "2026-06-02",
    category: "Office Supplies",
    name: "A4 Copy Paper (Hard Copy)",
    qtyIssued: 15,
    location: "HR & Legal Office",
    purpose: "Printing compliance filings and contract templates",
    requestedBy: "Sarah Almodovar"
  },
  {
    id: "log-3",
    date: "2026-06-03",
    category: "I.T. Supplies",
    name: "Wireless Optical Mouse",
    qtyIssued: 2,
    location: "Support Operations Desk",
    purpose: "Replacing malfunctioning employee pointing device peripherals",
    requestedBy: "James Carter"
  }
];

// Supabase Mapping Utility Helpers
function mapDBItemToUI(item: any): InventoryItem {
  return {
    id: item.id,
    category: item.category,
    name: item.name,
    description: item.description || '',
    quantity: Number(item.quantity ?? 0),
    criticalLevel: Number(item.critical_level ?? item.criticalLevel ?? 5)
  };
}

function mapUIItemToDB(item: InventoryItem): any {
  return {
    id: item.id,
    category: item.category,
    name: item.name,
    description: item.description,
    quantity: item.quantity,
    critical_level: item.criticalLevel
  };
}

function mapDBLogToUI(log: any): IssuanceLog {
  return {
    id: log.id,
    date: log.date,
    category: log.category,
    name: log.name,
    qtyIssued: Number(log.qty_issued ?? log.qtyIssued ?? 0),
    location: log.location || '',
    purpose: log.purpose || '',
    requestedBy: log.requested_by || log.requestedBy || ''
  };
}

function mapUILogToDB(log: IssuanceLog): any {
  return {
    id: log.id,
    date: log.date,
    category: log.category,
    name: log.name,
    qty_issued: log.qtyIssued,
    location: log.location,
    purpose: log.purpose,
    requested_by: log.requestedBy
  };
}

export default function App() {
  // Theme state
  const [theme, setTheme] = useState<'light' | 'dark'>(() => {
    const saved = localStorage.getItem('supply_theme');
    if (saved === 'dark' || saved === 'light') return saved;
    return 'light';
  });

  // DB Sync state
  const [supabaseStatus, setSupabaseStatus] = useState<'connected' | 'error' | 'unconfigured'>(
    isSupabaseConfigured ? 'unconfigured' : 'unconfigured'
  );
  const [isSyncing, setIsSyncing] = useState(false);
  const [supabaseErrorDetail, setSupabaseErrorDetail] = useState<string | null>(null);
  const [copiedIndicator, setCopiedIndicator] = useState(false);

  // Main Inventory Data
  const [inventory, setInventory] = useState<InventoryItem[]>(() => {
    const saved = localStorage.getItem('supply_data_custom_crit_react');
    if (saved) {
      try { return JSON.parse(saved); } catch (e) { console.error(e); }
    }
    return INITIAL_INVENTORY;
  });

  // Issuance Logs Data
  const [issuanceLogs, setIssuanceLogs] = useState<IssuanceLog[]>(() => {
    const saved = localStorage.getItem('supply_issuance_log_react');
    if (saved) {
      try { return JSON.parse(saved); } catch (e) { console.error(e); }
    }
    return INITIAL_ISSUANCE;
  });

  // Last Updated track
  const [lastUpdated, setLastUpdated] = useState<string>(() => {
    return new Date().toLocaleTimeString();
  });

  // App UI Navigation tab (Inventory list vs Issuance History vs Analytics dashboard)
  const [activeTab, setActiveTab] = useState<'inventory' | 'issuances' | 'analytics' | 'supabase'>('inventory');

  // Search and Category filters
  const [searchTerm, setSearchTerm] = useState('');
  const [categoryFilter, setCategoryFilter] = useState('All');

  // Modal control states
  const [isItemModalOpen, setIsItemModalOpen] = useState(false);
  const [itemModalMode, setItemModalMode] = useState<'add' | 'edit'>('add');
  const [editingItemId, setEditingItemId] = useState<string | null>(null);

  // Stock update modal states
  const [isStockModalOpen, setIsStockModalOpen] = useState(false);
  const [stockActionType, setStockActionType] = useState<'add' | 'subtract'>('add');
  const [stockItemTarget, setStockItemTarget] = useState<InventoryItem | null>(null);
  
  // Stock process fields
  const [stockAmount, setStockAmount] = useState<number>(1);
  const [issueDate, setIssueDate] = useState<string>('');
  const [issueLocation, setIssueLocation] = useState<string>('');
  const [issuePurpose, setIssuePurpose] = useState<string>('');
  const [issueRequestedBy, setIssueRequestedBy] = useState<string>('');

  // Item Modal fields
  const [itemCategory, setItemCategory] = useState('Office Supplies');
  const [itemName, setItemName] = useState('');
  const [itemDescription, setItemDescription] = useState('');
  const [itemQty, setItemQty] = useState<number>(0);
  const [itemCritLevel, setItemCritLevel] = useState<number>(5);

  // Sync to LS & Update timestamp
  const persistData = (newInv: InventoryItem[], newLogs: IssuanceLog[]) => {
    localStorage.setItem('supply_data_custom_crit_react', JSON.stringify(newInv));
    localStorage.setItem('supply_issuance_log_react', JSON.stringify(newLogs));
    setLastUpdated(new Date().toLocaleTimeString());
  };

  // Fetch from Supabase
  const fetchSupabaseData = async () => {
    if (!isSupabaseConfigured) {
      setSupabaseStatus('unconfigured');
      return;
    }
    
    setIsSyncing(true);
    setSupabaseErrorDetail(null);
    try {
      // Test select query on inventory
      const { data: invData, error: invError } = await supabase
        .from('ceo_inventory')
        .select('*');
      
      if (invError) throw invError;

      // Test select query on issuance logs
      const { data: logData, error: logError } = await supabase
        .from('ceo_issuance_logs')
        .select('*');
      
      if (logError) throw logError;

      // Map DB to UI model
      const uiInv = (invData || []).map(mapDBItemToUI);
      const uiLogs = (logData || []).map(mapDBLogToUI);

      setInventory(uiInv);
      setIssuanceLogs(uiLogs);
      setSupabaseStatus('connected');
      persistData(uiInv, uiLogs);
    } catch (err: any) {
      console.warn("Supabase fetch failed, continuing with LocalCache fallback.", err);
      setSupabaseStatus('error');
      setSupabaseErrorDetail(err.message || String(err));
    } finally {
      setIsSyncing(false);
    }
  };

  // Push Local Data to Supabase
  const handlePushToSupabase = async () => {
    if (!isSupabaseConfigured) {
      alert("Supabase credentials are not configured yet inside your environment.");
      return;
    }
    
    setIsSyncing(true);
    setSupabaseErrorDetail(null);
    try {
      // Create updates
      const dbInv = inventory.map(mapUIItemToDB);
      const dbLogs = issuanceLogs.map(mapUILogToDB);

      // Push Inventory
      if (dbInv.length > 0) {
        const { error: invErr } = await supabase
          .from('ceo_inventory')
          .upsert(dbInv);
        if (invErr) throw invErr;
      }

      // Push Logs
      if (dbLogs.length > 0) {
        const { error: logErr } = await supabase
          .from('ceo_issuance_logs')
          .upsert(dbLogs);
        if (logErr) throw logErr;
      }

      setSupabaseStatus('connected');
      alert("Synchronization successful! All physical templates & transactions have been safely uploaded to your cloud Supabase database.");
      fetchSupabaseData();
    } catch (err: any) {
      console.error("Supabase push failed:", err);
      setSupabaseStatus('error');
      setSupabaseErrorDetail(err.message || String(err));
      alert(`Push Failed: ${err.message}. Please double check that you have created the correct database tables in Supabase.`);
    } finally {
      setIsSyncing(false);
    }
  };

  // Fetch on mount
  useEffect(() => {
    if (isSupabaseConfigured) {
      fetchSupabaseData();
    } else {
      setSupabaseStatus('unconfigured');
    }
  }, []);

  // Theme effect
  useEffect(() => {
    const root = document.documentElement;
    if (theme === 'dark') {
      root.classList.add('dark');
      root.setAttribute('data-theme', 'dark');
    } else {
      root.classList.remove('dark');
      root.setAttribute('data-theme', 'light');
    }
    localStorage.setItem('supply_theme', theme);
  }, [theme]);

  const toggleTheme = () => {
    setTheme(prev => prev === 'dark' ? 'light' : 'dark');
  };

  // KPIs
  const kpis = useMemo(() => {
    const totalItems = inventory.length;
    let criticalItems = 0;
    let outOfStockItems = 0;
    let totalQty = 0;

    inventory.forEach(item => {
      totalQty += item.quantity;
      if (item.quantity === 0) {
        outOfStockItems++;
      } else if (item.quantity <= item.criticalLevel) {
        criticalItems++;
      }
    });

    return {
      totalItems,
      totalQty,
      criticalItems,
      outOfStockItems,
      totalTransactions: issuanceLogs.length
    };
  }, [inventory, issuanceLogs]);

  // Filtered inventory items
  const filteredInventory = useMemo(() => {
    return inventory.filter(item => {
      const matchesSearch = 
        item.name.toLowerCase().includes(searchTerm.toLowerCase()) || 
        item.description.toLowerCase().includes(searchTerm.toLowerCase());
      const matchesCategory = categoryFilter === 'All' || item.category === categoryFilter;
      return matchesSearch && matchesCategory;
    });
  }, [inventory, searchTerm, categoryFilter]);

  // Download Excel Report
  const downloadExcel = () => {
    if (inventory.length === 0 && issuanceLogs.length === 0) {
      alert("No data available to export.");
      return;
    }

    const wb = XLSX.utils.book_new();

    // 1. Current Inventory Tab
    const reportData = inventory.map(item => ({
      'Category': item.category,
      'Item Name': item.name,
      'Description': item.description || '',
      'Current Quantity': item.quantity,
      'Critical Level Limit': item.criticalLevel,
      'Status': item.quantity <= 0 ? 'OUT OF STOCK' : (item.quantity <= item.criticalLevel ? 'CRITICAL LEVEL' : 'IN STOCK')
    }));
    const wsInventory = XLSX.utils.json_to_sheet(reportData);
    XLSX.utils.book_append_sheet(wb, wsInventory, "Inventory Position");

    // 2. Issuance History Log Tab
    const mappedIssuanceData = issuanceLogs.map(log => ({
      'Date Issued': log.date,
      'Category': log.category,
      'Item Name': log.name,
      'Quantity Issued': log.qtyIssued,
      'Location / Destination Office': log.location,
      'Purpose of Release': log.purpose,
      'Requested & Received By': log.requestedBy
    }));
    const wsIssuance = XLSX.utils.json_to_sheet(mappedIssuanceData);
    XLSX.utils.book_append_sheet(wb, wsIssuance, "Issuance Trails");

    const todayStr = new Date().toISOString().split('T')[0];
    XLSX.writeFile(wb, `CEO_Supply_Log_${todayStr}.xlsx`);
  };

  const handleOpenStockModal = (item: InventoryItem, action: 'add' | 'subtract') => {
    setStockItemTarget(item);
    setStockActionType(action);
    setStockAmount(1);
    
    if (action === 'subtract') {
      const today = new Date().toISOString().split('T')[0];
      setIssueDate(today);
      setIssueLocation('');
      setIssuePurpose('');
      setIssueRequestedBy('');
    }
    setIsStockModalOpen(true);
  };

  const handleProcessStockUpdate = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!stockItemTarget) return;

    if (stockAmount <= 0) {
      alert("Please provide a positive amount greater than zero.");
      return;
    }

    let updatedItem: InventoryItem | null = null;
    const updatedInventory = inventory.map(item => {
      if (item.id === stockItemTarget.id) {
        if (stockActionType === 'subtract') {
          if (item.quantity < stockAmount) {
            alert(`Unable to complete issue transaction: Requested amount (${stockAmount}) exceeds current active stock (${item.quantity}).`);
            throw new Error("Insufficient Stock");
          }
          updatedItem = { ...item, quantity: item.quantity - stockAmount };
          return updatedItem;
        } else {
          updatedItem = { ...item, quantity: item.quantity + stockAmount };
          return updatedItem;
        }
      }
      return item;
    });

    let updatedLogs = [...issuanceLogs];
    let freshLog: IssuanceLog | null = null;

    if (stockActionType === 'subtract') {
      if (!issueDate || !issueLocation.trim() || !issuePurpose.trim() || !issueRequestedBy.trim()) {
        alert("Please fill out all release details: Issued Date, Release Location, Intended Purpose, and Signee Name to ensure strict tracking.");
        return;
      }

      freshLog = {
        id: `log-${Date.now()}`,
        date: issueDate,
        category: stockItemTarget.category,
        name: stockItemTarget.name,
        qtyIssued: stockAmount,
        location: issueLocation.trim(),
        purpose: issuePurpose.trim(),
        requestedBy: issueRequestedBy.trim()
      };
      updatedLogs = [freshLog, ...updatedLogs];
    }

    try {
      setInventory(updatedInventory);
      setIssuanceLogs(updatedLogs);
      persistData(updatedInventory, updatedLogs);
      setIsStockModalOpen(false);

      // Async Sync to Supabase cloud
      if (supabaseStatus === 'connected' && updatedItem) {
        const dbItem = mapUIItemToDB(updatedItem);
        await supabase
          .from('ceo_inventory')
          .upsert(dbItem);

        if (stockActionType === 'subtract' && freshLog) {
          const dbLog = mapUILogToDB(freshLog);
          await supabase
            .from('ceo_issuance_logs')
            .insert(dbLog);
        }
        setLastUpdated(new Date().toLocaleTimeString());
      }
    } catch (err: any) {
      console.error("Offline execution successful, cloud synchronization pending:", err);
    }
  };

  const handleOpenAddModal = () => {
    setItemModalMode('add');
    setEditingItemId(null);
    setItemCategory(DEFAULT_CATEGORIES[0]);
    setItemName('');
    setItemDescription('');
    setItemQty(10);
    setItemCritLevel(5);
    setIsItemModalOpen(true);
  };

  const handleOpenEditModal = (item: InventoryItem) => {
    setItemModalMode('edit');
    setEditingItemId(item.id);
    setItemCategory(item.category);
    setItemName(item.name);
    setItemDescription(item.description);
    setItemQty(item.quantity);
    setItemCritLevel(item.criticalLevel);
    setIsItemModalOpen(true);
  };

  const handleSaveItem = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!itemName.trim()) {
      alert("Item Name is highly required.");
      return;
    }

    let nextInventory = [];
    let itemToSave: InventoryItem;

    if (itemModalMode === 'add') {
      itemToSave = {
        id: `inv-${Date.now()}`,
        category: itemCategory,
        name: itemName.trim(),
        description: itemDescription.trim(),
        quantity: Math.max(0, itemQty),
        criticalLevel: Math.max(0, itemCritLevel)
      };
      nextInventory = [...inventory, itemToSave];
    } else {
      nextInventory = inventory.map(item => {
        if (item.id === editingItemId) {
          itemToSave = {
            ...item,
            category: itemCategory,
            name: itemName.trim(),
            description: itemDescription.trim(),
            quantity: Math.max(0, itemQty),
            criticalLevel: Math.max(0, itemCritLevel)
          };
          return itemToSave;
        }
        return item;
      });
      // Fallback in case editingItemId wasn't matched properly (impossible edgecase)
      itemToSave = nextInventory.find(i => i.id === editingItemId) || {
        id: editingItemId!,
        category: itemCategory,
        name: itemName.trim(),
        description: itemDescription.trim(),
        quantity: Math.max(0, itemQty),
        criticalLevel: Math.max(0, itemCritLevel)
      };
    }

    setInventory(nextInventory);
    persistData(nextInventory, issuanceLogs);
    setIsItemModalOpen(false);

    // Sync to Supabase Cloud
    if (supabaseStatus === 'connected' && itemToSave) {
      try {
        const { error } = await supabase
          .from('ceo_inventory')
          .upsert(mapUIItemToDB(itemToSave));
        if (error) throw error;
        setLastUpdated(new Date().toLocaleTimeString());
      } catch (err: any) {
        console.error("Saved locally. Supabase write postponed:", err);
      }
    }
  };

  const handleDeleteItem = async (id: string, name: string) => {
    if (confirm(`Are you absolutely certain you wish to delete the item "${name}" from your tracking roster? This action is irreversible.`)) {
      const filtered = inventory.filter(item => item.id !== id);
      setInventory(filtered);
      persistData(filtered, issuanceLogs);

      if (supabaseStatus === 'connected') {
        try {
          const { error } = await supabase
            .from('ceo_inventory')
            .delete()
            .eq('id', id);
          if (error) throw error;
          setLastUpdated(new Date().toLocaleTimeString());
        } catch (err: any) {
          console.error("Purged locally. Supabase removal pending:", err);
        }
      }
    }
  };

  const handleDeleteLog = async (id: string) => {
    if (confirm("Permanently purge this recorded issuance from the transaction register?")) {
      const filtered = issuanceLogs.filter(log => log.id !== id);
      setIssuanceLogs(filtered);
      persistData(inventory, filtered);

      if (supabaseStatus === 'connected') {
        try {
          const { error } = await supabase
            .from('ceo_issuance_logs')
            .delete()
            .eq('id', id);
          if (error) throw error;
          setLastUpdated(new Date().toLocaleTimeString());
        } catch (err: any) {
          console.error("Purged log locally. Supabase removal pending:", err);
        }
      }
    }
  };

  // SQL code to copy
  const dbSqlScript = `-- Setup Tables for CEO Supply Monitoring
-- RUN THIS IN YOUR SUPABASE SQL EDITOR PANEL:

-- 1. Create inventory table
CREATE TABLE IF NOT EXISTS ceo_inventory (
  id TEXT PRIMARY KEY,
  category TEXT NOT NULL,
  name TEXT NOT NULL,
  description TEXT,
  quantity INTEGER NOT NULL DEFAULT 0,
  critical_level INTEGER NOT NULL DEFAULT 5,
  created_at TIMESTAMP WITH TIME ZONE DEFAULT TIMEZONE('utc'::text, NOW()) NOT NULL
);

-- 2. Create issuance logs table
CREATE TABLE IF NOT EXISTS ceo_issuance_logs (
  id TEXT PRIMARY KEY,
  date TEXT NOT NULL,
  category TEXT NOT NULL,
  name TEXT NOT NULL,
  qty_issued INTEGER NOT NULL,
  location TEXT NOT NULL,
  purpose TEXT NOT NULL,
  requested_by TEXT NOT NULL,
  created_at TIMESTAMP WITH TIME ZONE DEFAULT TIMEZONE('utc'::text, NOW()) NOT NULL
);

-- Optional: Enable full Row Level Security Policies
ALTER TABLE ceo_inventory ENABLE ROW LEVEL SECURITY;
ALTER TABLE ceo_issuance_logs ENABLE ROW LEVEL SECURITY;

CREATE POLICY "Allow anonymous read" ON ceo_inventory FOR SELECT USING (true);
CREATE POLICY "Allow anonymous insert" ON ceo_inventory FOR INSERT WITH CHECK (true);
CREATE POLICY "Allow anonymous update" ON ceo_inventory FOR UPDATE USING (true) WITH CHECK (true);
CREATE POLICY "Allow anonymous delete" ON ceo_inventory FOR DELETE USING (true);

CREATE POLICY "Allow anonymous log read" ON ceo_issuance_logs FOR SELECT USING (true);
CREATE POLICY "Allow anonymous log insert" ON ceo_issuance_logs FOR INSERT WITH CHECK (true);
CREATE POLICY "Allow anonymous log delete" ON ceo_issuance_logs FOR DELETE USING (true);`;

  const copySqlCode = () => {
    navigator.clipboard.writeText(dbSqlScript);
    setCopiedIndicator(true);
    setTimeout(() => setCopiedIndicator(false), 3000);
  };

  // Recharts calculations
  const categoryChartData = useMemo(() => {
    const counts: { [category: string]: number } = {};
    DEFAULT_CATEGORIES.forEach(cat => { counts[cat] = 0; });
    
    inventory.forEach(item => {
      if (counts[item.category] !== undefined) {
        counts[item.category] += item.quantity;
      } else {
        counts[item.category] = item.quantity;
      }
    });

    return Object.keys(counts).map(key => ({
      name: key,
      stockValue: counts[key]
    }));
  }, [inventory]);

  const statusDistributionData = useMemo(() => {
    let perfect = 0;
    let danger = 0;
    let deadStock = 0;

    inventory.forEach(item => {
      if (item.quantity === 0) {
        deadStock++;
      } else if (item.quantity <= item.criticalLevel) {
        danger++;
      } else {
        perfect++;
      }
    });

    return [
      { name: 'Healthy Supply', value: perfect, color: '#10B981' },
      { name: 'Critical Level Warning', value: danger, color: '#F59E0B' },
      { name: 'Depleted/Out of Stock', value: deadStock, color: '#EF4444' }
    ].filter(data => data.value > 0);
  }, [inventory]);

  return (
    <div className="min-h-screen bg-slate-50 text-slate-800 dark:bg-slate-950 dark:text-slate-100 transition-colors duration-200">
      
      {/* HEADER SECTION */}
      <header className="border-b border-slate-200 dark:border-slate-850 bg-white dark:bg-slate-900 shadow-sm sticky top-0 z-30 transition-colors duration-200">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-4 flex flex-col md:flex-row justify-between items-center gap-4">
          
          <div className="flex items-center gap-3">
            <div className="h-10 w-10 rounded-lg bg-emerald-600 dark:bg-emerald-500 flex items-center justify-center text-white shadow-md">
              <ClipboardList className="h-5 w-5" />
            </div>
            <div>
              <h1 className="text-xl sm:text-2xl font-black tracking-tight text-slate-900 dark:text-emerald-400">
                CEO SUPPLY MONITORING
              </h1>
              <p className="text-xs text-slate-500 dark:text-slate-400 font-medium">
                Cloud-Integrated Supply Tracking, Live Ledgers, and Warehouse Audit Trails
              </p>
            </div>
          </div>

          <div className="flex items-center gap-3 w-full md:w-auto justify-end">
            <div className="hidden sm:flex items-center gap-1.5 px-3 py-1.5 rounded-full text-xs font-semibold bg-slate-100 dark:bg-slate-800 text-slate-600 dark:text-slate-300">
              <span className="h-2 w-2 rounded-full bg-emerald-500 animate-pulse"></span>
              Live Synced | Updated at <strong className="ml-1 text-slate-900 dark:text-white">{lastUpdated}</strong>
            </div>

            {/* Supabase Status Pill Indicator */}
            <button 
              onClick={() => setActiveTab('supabase')}
              className={`flex items-center gap-1.5 px-3 py-1.5 rounded-full text-xs font-bold transition-all cursor-pointer ${
                supabaseStatus === 'connected' 
                  ? 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950/40 dark:text-emerald-400 border border-emerald-300/30'
                  : supabaseStatus === 'error'
                  ? 'bg-amber-100 text-amber-800 dark:bg-amber-950/40 dark:text-amber-400 border border-amber-300/30'
                  : 'bg-slate-200 text-slate-700 dark:bg-slate-800 dark:text-slate-400'
              }`}
            >
              <Database className="h-3.5 w-3.5" />
              <span>
                {supabaseStatus === 'connected' 
                  ? 'DB: On Cloud' 
                  : supabaseStatus === 'error' 
                  ? 'DB: Setup Required' 
                  : 'DB: Off-line'}
              </span>
            </button>

            {/* Night mode switcher */}
            <button
              id="themeToggleBtn"
              onClick={toggleTheme}
              className="p-2.5 rounded-lg border border-slate-200 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 transition-all text-slate-700 dark:text-slate-200"
              title="Toggle Night / Day Theme Mode"
            >
              {theme === 'light' ? <Moon className="h-4.5 w-4.5 text-indigo-600" /> : <Sun className="h-4.5 w-4.5 text-yellow-500" />}
            </button>
          </div>

        </div>
      </header>

      {/* DETAILED ROOT CONTAINER */}
      <main className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-8">
        
        {/* UPPER KPI BLOCKS */}
        <section className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-5 mb-8" id="kpiGrid">
          
          <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-5 shadow-sm hover:shadow-md transition-shadow">
            <div className="flex justify-between items-start">
              <div>
                <p className="text-xs uppercase tracking-wider text-slate-500 dark:text-slate-400 font-bold mb-1">
                  Active Supply Items
                </p>
                <h3 className="text-2xl font-black text-slate-900 dark:text-white">
                  {kpis.totalItems} <span className="text-sm font-medium text-slate-400">on list</span>
                </h3>
                <p className="text-xs text-slate-400 dark:text-slate-500 mt-2 flex items-center gap-1">
                  Total item templates registered and loaded represent <strong className="text-emerald-500 dark:text-emerald-400">{kpis.totalQty} total units</strong>.
                </p>
              </div>
              <div className="p-3 rounded-lg bg-emerald-50 dark:bg-emerald-950/50 text-emerald-600 dark:text-emerald-400">
                <Package className="h-6 w-6" />
              </div>
            </div>
          </div>

          <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-5 shadow-sm hover:shadow-md transition-shadow">
            <div className="flex justify-between items-start">
              <div>
                <p className="text-xs uppercase tracking-wider text-slate-500 dark:text-slate-400 font-bold mb-1">
                  Critical Warning Units
                </p>
                <h3 className={`text-2xl font-black ${kpis.criticalItems > 0 ? 'text-amber-600 dark:text-amber-400' : 'text-slate-900 dark:text-white'}`}>
                  {kpis.criticalItems} <span className="text-sm font-medium text-slate-400">at risk</span>
                </h3>
                <p className="text-xs text-slate-400 dark:text-slate-500 mt-2">
                  {kpis.criticalItems > 0 
                    ? `Requires rapid replenishment. Stock is at or below designated limits!`
                    : "Excellent. All current non-empty items are sitting safely above threshold levels."}
                </p>
              </div>
              <div className={`p-3 rounded-lg ${kpis.criticalItems > 0 ? 'bg-amber-100 dark:bg-amber-950 text-amber-600 dark:text-amber-400' : 'bg-slate-100 dark:bg-slate-800 text-slate-500'}`}>
                <AlertTriangle className="h-6 w-6" />
              </div>
            </div>
          </div>

          <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-5 shadow-sm hover:shadow-md transition-shadow">
            <div className="flex justify-between items-start">
              <div>
                <p className="text-xs uppercase tracking-wider text-slate-500 dark:text-slate-400 font-bold mb-1">
                  Out-of-Stock / Empty
                </p>
                <h3 className={`text-2xl font-black ${kpis.outOfStockItems > 0 ? 'text-red-600 dark:text-red-400' : 'text-slate-900 dark:text-white'}`}>
                  {kpis.outOfStockItems} <span className="text-sm font-medium text-slate-400 font-sans">depleted</span>
                </h3>
                <p className="text-xs text-slate-400 dark:text-slate-500 mt-2">
                  {kpis.outOfStockItems > 0
                    ? `Crucial: Zero quantities remaining for ${kpis.outOfStockItems} active item categories.`
                    : "Zero items have run completely out. Terrific logistics handling."}
                </p>
              </div>
              <div className={`p-3 rounded-lg ${kpis.outOfStockItems > 0 ? 'bg-red-100 dark:bg-red-950 text-red-600 dark:text-red-400' : 'bg-slate-100 dark:bg-slate-800 text-slate-500'}`}>
                <XCircle className="h-6 w-6" />
              </div>
            </div>
          </div>

          <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-5 shadow-sm hover:shadow-md transition-shadow">
            <div className="flex justify-between items-start">
              <div>
                <p className="text-xs uppercase tracking-wider text-slate-500 dark:text-slate-400 font-bold mb-1">
                  Logged Releases
                </p>
                <h3 className="text-2xl font-black text-indigo-600 dark:text-indigo-400">
                  {kpis.totalTransactions} <span className="text-sm font-medium text-slate-400 font-sans">recorded</span>
                </h3>
                <p className="text-xs text-slate-400 dark:text-slate-500 mt-2">
                  Material logs verifying dates, distribution targets, requested offices, and release quantities.
                </p>
              </div>
              <div className="p-3 rounded-lg bg-indigo-50 dark:bg-indigo-950/50 text-indigo-600 dark:text-indigo-400">
                <TrendingUp className="h-6 w-6" />
              </div>
            </div>
          </div>

        </section>

        {/* SUB NAVIGATION TAB RAIL */}
        <div className="border-b border-slate-200 dark:border-slate-800 mb-6 flex flex-col sm:flex-row sm:items-center justify-between gap-4">
          <div className="flex flex-wrap gap-2 p-1 bg-slate-100 dark:bg-slate-900 rounded-xl max-w-lg">
            <button
              onClick={() => setActiveTab('inventory')}
              className={`py-2 px-3 sm:px-4 rounded-lg text-xs font-bold transition-all cursor-pointer ${
                activeTab === 'inventory' 
                  ? 'bg-white dark:bg-slate-800 text-slate-900 dark:text-white shadow-sm'
                  : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white'
              }`}
            >
              📊 Storage Roster
            </button>
            <button
              onClick={() => setActiveTab('issuances')}
              className={`py-2 px-3 sm:px-4 rounded-lg text-xs font-bold transition-all cursor-pointer ${
                activeTab === 'issuances' 
                  ? 'bg-white dark:bg-slate-800 text-slate-900 dark:text-white shadow-sm'
                  : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white'
              }`}
            >
              📋 Release Trails ({issuanceLogs.length})
            </button>
            <button
              onClick={() => setActiveTab('analytics')}
              className={`py-2 px-3 sm:px-4 rounded-lg text-xs font-bold transition-all cursor-pointer ${
                activeTab === 'analytics' 
                  ? 'bg-white dark:bg-slate-800 text-slate-900 dark:text-white shadow-sm'
                  : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white'
              }`}
            >
              📈 Distribution Charts
            </button>
            <button
              onClick={() => setActiveTab('supabase')}
              className={`py-2 px-3 sm:px-4 rounded-lg text-xs font-bold transition-all cursor-pointer flex items-center gap-1 ${
                activeTab === 'supabase' 
                  ? 'bg-emerald-600 text-white shadow-sm'
                  : 'text-slate-600 dark:text-slate-450 hover:text-slate-900 dark:hover:text-white'
              }`}
            >
              <Database className="h-3 w-3" />
              Supabase Panel
            </button>
          </div>

          <div className="flex gap-2 items-center self-end sm:self-auto">
            {isSyncing && (
              <span className="text-xs text-slate-400 font-medium flex items-center gap-1 mr-2">
                <RefreshCw className="h-3 w-3 animate-spin text-emerald-500" />
                Updating Database...
              </span>
            )}

            <button
              onClick={downloadExcel}
              className="flex items-center gap-2 bg-emerald-700 hover:bg-emerald-600 text-white font-bold py-2.5 px-4 rounded-lg text-xs cursor-pointer shadow-sm transition-all"
            >
              <FileSpreadsheet className="h-4 w-4" />
              Download Excel Report
            </button>
          </div>
        </div>

        {/* ======================================= */}
        {/* TAB 1: INVENTORY ROSTER VIEW            */}
        {/* ======================================= */}
        {activeTab === 'inventory' && (
          <div className="space-y-6">
            
            {/* SEARCH AND FILTERS TOOLBAR */}
            <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-4 shadow-sm flex flex-col md:flex-row gap-4 justify-between items-center">
              
              <div className="relative w-full md:w-3/5">
                <span className="absolute inset-y-0 left-0 flex items-center pl-3 text-slate-400">
                  <Search className="h-4 w-4" />
                </span>
                <input
                  type="text"
                  placeholder="Search item name or detailed asset description..."
                  value={searchTerm}
                  onChange={(e) => setSearchTerm(e.target.value)}
                  className="w-full pl-9 pr-4 py-2 border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-white rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-500 focus:border-transparent text-sm transition-all"
                />
              </div>

              <div className="flex w-full md:w-auto items-center gap-3 font-sans">
                <div className="relative w-full md:w-56">
                  <span className="absolute inset-y-0 left-0 flex items-center pl-3 text-slate-400">
                    <Filter className="h-4 w-4" />
                  </span>
                  <select
                    value={categoryFilter}
                    onChange={(e) => setCategoryFilter(e.target.value)}
                    className="w-full pl-9 pr-4 py-2 border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-white rounded-lg focus:ring-2 focus:ring-emerald-500 focus:border-transparent text-sm outline-none transition-all cursor-pointer font-sans"
                  >
                    <option value="All">All Categories</option>
                    {DEFAULT_CATEGORIES.map(cat => (
                      <option key={cat} value={cat}>{cat}</option>
                    ))}
                  </select>
                </div>

                <button
                  onClick={handleOpenAddModal}
                  className="bg-emerald-600 hover:bg-emerald-500 text-white font-bold py-2 px-4 rounded-lg text-sm cursor-pointer shadow-sm transition-all flex items-center gap-1.5 shrink-0"
                >
                  <Plus className="h-4 w-4" />
                  New Item
                </button>
              </div>

            </div>

            {/* MAIN INVENTORY ROSTER TABLE */}
            <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl shadow-sm overflow-hidden transition-all">
              <div className="overflow-x-auto">
                <table className="w-full border-collapse text-left text-sm text-slate-600 dark:text-slate-300">
                  <thead className="bg-slate-50 dark:bg-slate-850 border-b border-slate-200 dark:border-slate-800 font-semibold text-slate-700 dark:text-slate-200">
                    <tr>
                      <th scope="col" className="px-6 py-4">Category</th>
                      <th scope="col" className="px-6 py-4">Item Name</th>
                      <th scope="col" className="px-6 py-4 font-sans">Specifications / Description</th>
                      <th scope="col" className="px-6 py-4 text-center">Remaining Stock</th>
                      <th scope="col" className="px-6 py-4 text-center font-sans" title="Alert Level thresholds">Critical At</th>
                      <th scope="col" className="px-6 py-4 text-center">Warning State</th>
                      <th scope="col" className="px-6 py-4 text-right">Administrative Actions</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 dark:divide-slate-850">
                    {filteredInventory.length === 0 ? (
                      <tr>
                        <td colSpan={7} className="px-6 py-12 text-center text-slate-400 dark:text-slate-500">
                          <Package className="h-10 w-10 mx-auto opacity-40 mb-3" />
                          <p className="font-bold">No registered items fit these filter constraints.</p>
                          <p className="text-xs">Adjust search keys or create a new supply registration.</p>
                        </td>
                      </tr>
                    ) : (
                      filteredInventory.map((item) => {
                        const isDepleted = item.quantity === 0;
                        const isCritical = !isDepleted && item.quantity <= item.criticalLevel;

                        return (
                          <tr key={item.id} className="hover:bg-slate-50/50 dark:hover:bg-slate-850/30 transition-colors">
                            <td className="px-6 py-4 whitespace-nowrap">
                              <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full text-xs font-bold bg-slate-100 text-slate-600 dark:bg-slate-800 dark:text-slate-300 border border-slate-200/50 dark:border-slate-700/50">
                                <span className={`h-1.5 w-1.5 rounded-full ${
                                  item.category === "Office Supplies" ? "bg-blue-500" :
                                  item.category === "Construction Supplies" ? "bg-orange-500" :
                                  item.category === "Janitorial Supplies" ? "bg-teal-500" :
                                  item.category === "Electrical Supplies" ? "bg-yellow-500" : "bg-purple-500"
                                }`}></span>
                                {item.category}
                              </span>
                            </td>
                            <td className="px-6 py-4 font-bold text-slate-900 dark:text-white">
                              {item.name}
                            </td>
                            <td className="px-6 py-4 text-slate-500 dark:text-slate-400 max-w-sm truncate" title={item.description}>
                              {item.description || <em className="text-slate-400 dark:text-slate-600">No specifications declared</em>}
                            </td>
                            <td className="px-6 py-4 text-center font-extrabold text-slate-950 dark:text-slate-100">
                              <div className="flex items-center justify-center gap-2">
                                <span className="text-base font-sans">{item.quantity}</span>
                                <span className="text-xs text-slate-400 font-semibold font-sans">units</span>
                              </div>
                            </td>
                            <td className="px-6 py-4 text-center font-bold text-slate-500 dark:text-slate-400 font-sans">
                              {item.criticalLevel}
                            </td>
                            <td className="px-6 py-4 whitespace-nowrap text-center">
                              {isDepleted ? (
                                <span className="inline-flex items-center gap-1 px-3 py-1 bg-red-50 text-red-700 dark:bg-red-950/20 dark:text-red-400 font-extrabold text-xs rounded-full border border-red-200 dark:border-red-950 font-sans">
                                  <XCircle className="h-3.5 w-3.5" />
                                  DEPLETED
                                </span>
                              ) : isCritical ? (
                                <span className="inline-flex items-center gap-1 px-3 py-1 bg-amber-50 text-amber-700 dark:bg-amber-950/20 dark:text-amber-400 font-extrabold text-xs rounded-full border border-amber-200 dark:border-amber-950 font-sans">
                                  <AlertTriangle className="h-3.5 w-3.5 animate-bounce" />
                                  CRITICAL
                                </span>
                              ) : (
                                <span className="inline-flex items-center gap-1 px-3 py-1 bg-emerald-50 text-emerald-700 dark:bg-emerald-950/20 dark:text-emerald-400 font-extrabold text-xs rounded-full border border-emerald-200 dark:border-emerald-950 font-sans">
                                  <CheckCircle2 className="h-3.5 w-3.5" />
                                  IN STOCK
                                </span>
                              )}
                            </td>
                            <td className="px-6 py-4 whitespace-nowrap text-right">
                              <div className="flex justify-end items-center gap-2">
                                
                                <button
                                  onClick={() => handleOpenStockModal(item, 'add')}
                                  className="px-2.5 py-1.5 rounded-md text-xs font-bold bg-emerald-50 text-emerald-700 hover:bg-emerald-100 dark:bg-emerald-950/30 dark:text-emerald-300 dark:hover:bg-emerald-900/40 transition-colors flex items-center gap-1 cursor-pointer"
                                  title="Add stock / restock item"
                                >
                                  <PlusCircle className="h-3.5 w-3.5" />
                                  Add
                                </button>

                                <button
                                  onClick={() => handleOpenStockModal(item, 'subtract')}
                                  disabled={item.quantity === 0}
                                  className={`px-2.5 py-1.5 rounded-md text-xs font-bold transition-colors flex items-center gap-1 cursor-pointer ${
                                    item.quantity === 0
                                      ? 'bg-slate-100 text-slate-350 dark:bg-slate-800 dark:text-slate-650 cursor-not-allowed opacity-40'
                                      : 'bg-amber-50 text-amber-700 hover:bg-amber-100 dark:bg-amber-950/30 dark:text-amber-300 dark:hover:bg-amber-900/40'
                                  }`}
                                  title="Deduct stock / issue logs release"
                                >
                                  <MinusCircle className="h-3.5 w-3.5" />
                                  Issue
                                </button>

                                <button
                                  onClick={() => handleOpenEditModal(item)}
                                  className="p-1.5 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-500 hover:text-slate-800 dark:text-slate-400 dark:hover:text-slate-200 transition-colors cursor-pointer"
                                  title="Modify structural parameters"
                                >
                                  <Edit className="h-3.5 w-3.5" />
                                </button>

                                <button
                                  onClick={() => handleDeleteItem(item.id, item.name)}
                                  className="p-1.5 rounded hover:bg-red-50 hover:text-red-600 dark:hover:bg-red-950/40 text-slate-400 dark:text-slate-500 transition-colors cursor-pointer"
                                  title="Purge template"
                                >
                                  <Trash2 className="h-3.5 w-3.5" />
                                </button>

                              </div>
                            </td>
                          </tr>
                        );
                      })
                    )}
                  </tbody>
                </table>
              </div>
            </div>

            {/* UPSTREAM DATABASE NOTICE FOR PROMPT CLARITY */}
            {supabaseStatus !== 'connected' && isSupabaseConfigured && (
              <div className="bg-amber-50 dark:bg-amber-950/20 border border-amber-200 dark:border-amber-900/40 rounded-xl p-4 flex gap-3 text-sm text-amber-800 dark:text-amber-300">
                <AlertCircle className="h-5 w-5 mt-0.5 shrink-0" />
                <div>
                  <h4 className="font-extrabold mb-0.5 text-xs">Cloud Database Tables Setup Pending</h4>
                  <p className="text-xs">
                    Your Supabase keys are active, but database queries returned an error. This typically happens because your Supabase tables do not exist yet. Ensure you copy the database schema SQL from the <strong className="underline transition-all hover:text-emerald-500 cursor-pointer" onClick={() => setActiveTab('supabase')}>Supabase setup tab</strong> and run it inside your Supabase SQL editor workspace to enable complete cloud integration!
                  </p>
                </div>
              </div>
            )}

          </div>
        )}

        {/* ======================================= */}
        {/* TAB 2: ISSUANCE HISTORY LOG VIEW        */}
        {/* ======================================= */}
        {activeTab === 'issuances' && (
          <div className="space-y-6">
            
            <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-6 shadow-sm">
              <div className="flex flex-col md:flex-row justify-between items-center gap-4 mb-4">
                <div>
                  <h2 className="text-lg font-bold text-slate-900 dark:text-white flex items-center gap-2">
                    <ClipboardList className="h-5 w-5 text-indigo-500" />
                    Supplies Issuance Registry Trails
                  </h2>
                  <p className="text-xs text-slate-400 dark:text-slate-500">
                    Historical record logs of verified outward supply transmittals.
                  </p>
                </div>

                <div className="px-3 py-1 bg-indigo-50 dark:bg-indigo-950 text-indigo-600 dark:text-indigo-400 text-xs font-bold rounded-lg border border-indigo-100 dark:border-indigo-900">
                  Total Items Dispatched: {issuanceLogs.reduce((sum, current) => sum + current.qtyIssued, 0)} Units
                </div>
              </div>

              {/* TABLE LIST LOGS */}
              <div className="overflow-x-auto border border-slate-100 dark:border-slate-850 rounded-lg">
                <table className="w-full border-collapse text-left text-xs">
                  <thead className="bg-slate-50 dark:bg-slate-850 border-b border-slate-200 dark:border-slate-850 font-bold text-slate-700 dark:text-slate-300">
                    <tr>
                      <th scope="col" className="px-4 py-3">Date Released</th>
                      <th scope="col" className="px-4 py-3">Asset Classification</th>
                      <th scope="col" className="px-4 py-3">Material Name</th>
                      <th scope="col" className="px-4 py-3 text-center">Released Quantity</th>
                      <th scope="col" className="px-4 py-3">Destination Dept / Location</th>
                      <th scope="col" className="px-4 py-3">Allocated Purpose</th>
                      <th scope="col" className="px-4 py-3">Requested & Received By</th>
                      <th scope="col" className="px-4 py-3 text-right">Action</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 dark:divide-slate-850 text-slate-600 dark:text-slate-400">
                    {issuanceLogs.length === 0 ? (
                      <tr>
                        <td colSpan={8} className="px-4 py-10 text-center text-slate-450 dark:text-slate-550">
                          <FileText className="h-8 w-8 mx-auto opacity-30 mb-2" />
                          No issuance audit logs present in this container session.
                        </td>
                      </tr>
                    ) : (
                      issuanceLogs.map(log => (
                        <tr key={log.id} className="hover:bg-slate-50/50 dark:hover:bg-slate-850/20 transition-colors">
                          <td className="px-4 py-3 whitespace-nowrap font-medium text-slate-900 dark:text-white flex items-center gap-1.5">
                            <Calendar className="h-3.5 w-3.5 text-slate-400" />
                            {log.date}
                          </td>
                          <td className="px-4 py-3">
                            <span className="px-2 py-0.5 rounded text-[10px] font-black bg-slate-100 text-slate-600 dark:bg-slate-800 dark:text-slate-300 uppercase">
                              {log.category}
                            </span>
                          </td>
                          <td className="px-4 py-3 font-semibold text-slate-900 dark:text-white">
                            {log.name}
                          </td>
                          <td className="px-4 py-3 text-center font-extrabold text-indigo-600 dark:text-indigo-400">
                            {log.qtyIssued} pcs
                          </td>
                          <td className="px-4 py-3 text-slate-500 dark:text-slate-400 font-medium">
                            <div className="flex items-center gap-1">
                              <MapPin className="h-3.5 w-3.5 shrink-0 text-slate-400" />
                              {log.location}
                            </div>
                          </td>
                          <td className="px-4 py-3 max-w-xs truncate" title={log.purpose}>
                            {log.purpose}
                          </td>
                          <td className="px-4 py-3 whitespace-nowrap text-slate-700 dark:text-slate-300 font-medium">
                            <div className="flex items-center gap-1">
                              <User className="h-3.5 w-3.5 shrink-0 text-slate-400" />
                              {log.requestedBy}
                            </div>
                          </td>
                          <td className="px-4 py-3 text-right">
                            <button
                              onClick={() => handleDeleteLog(log.id)}
                              className="p-1 text-slate-400 hover:text-red-500 hover:bg-slate-100 dark:hover:bg-slate-800 rounded transition-colors cursor-pointer"
                              title="Delete individual audit track entry"
                            >
                              <Trash2 className="h-3 w-3" />
                            </button>
                          </td>
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              </div>

            </div>

          </div>
        )}

        {/* ======================================= */}
        {/* TAB 3: ANALYTICS GRAPHS VIEW            */}
        {/* ======================================= */}
        {activeTab === 'analytics' && (
          <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
            
            {/* BAR CHART CATEGORY QUANTITIES */}
            <div className="lg:col-span-2 bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-5 shadow-sm">
              <div className="mb-4">
                <h3 className="font-bold text-slate-900 dark:text-white text-base">
                  Available Quantity Levels by Classification
                </h3>
                <p className="text-xs text-slate-400">
                  Shows combined physical units currently stocked across key categories.
                </p>
              </div>

              <div className="h-72 w-full">
                <ResponsiveContainer width="100%" height="100%">
                  <BarChart data={categoryChartData} margin={{ top: 10, right: 10, left: -20, bottom: 5 }}>
                    <XAxis 
                      dataKey="name" 
                      tick={{ fill: theme === 'dark' ? '#94A3B8' : '#64748B', fontSize: 10 }}
                      axisLine={false}
                      tickLine={false}
                    />
                    <YAxis 
                      tick={{ fill: theme === 'dark' ? '#94A3B8' : '#64748B', fontSize: 10 }}
                      axisLine={false}
                      tickLine={false}
                    />
                    <Tooltip 
                      contentStyle={{ 
                        backgroundColor: theme === 'dark' ? '#0F172A' : '#FFFFFF', 
                        borderColor: theme === 'dark' ? '#334155' : '#E2E8F0',
                        color: theme === 'dark' ? '#F8FAFC' : '#0F172A',
                        borderRadius: '8px',
                        fontSize: '12px'
                      }}
                    />
                    <Bar dataKey="stockValue" radius={[4, 4, 0, 0]}>
                      {categoryChartData.map((entry, index) => {
                        const colors = ['#3B82F6', '#F97316', '#14B8A6', '#EAB308', '#A855F7'];
                        return <Cell key={`cell-${index}`} fill={colors[index % colors.length]} />;
                      })}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>

            {/* STATUS DONUT PIE CHART */}
            <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-5 shadow-sm flex flex-col justify-between">
              <div className="mb-2">
                <h3 className="font-bold text-slate-900 dark:text-white text-base">
                  Inventory State Overview
                </h3>
                <p className="text-xs text-slate-400">
                  Proportional representation of critical level vs healthy products.
                </p>
              </div>

              {statusDistributionData.length === 0 ? (
                <div className="h-56 flex items-center justify-center text-xs text-slate-450 dark:text-slate-550">
                  No active materials templates mapped to diagram.
                </div>
              ) : (
                <div className="h-52 w-full relative">
                  <ResponsiveContainer width="100%" height="100%">
                    <PieChart>
                      <Pie
                        data={statusDistributionData}
                        cx="50%"
                        cy="50%"
                        innerRadius={50}
                        outerRadius={75}
                        paddingAngle={5}
                        dataKey="value"
                      >
                        {statusDistributionData.map((entry, index) => (
                          <Cell key={`cell-${index}`} fill={entry.color} />
                        ))}
                      </Pie>
                      <Tooltip 
                        contentStyle={{ 
                          backgroundColor: theme === 'dark' ? '#0F172A' : '#FFFFFF', 
                          borderColor: theme === 'dark' ? '#334155' : '#E2E8F0',
                          borderRadius: '6px',
                          fontSize: '11px'
                        }}
                      />
                    </PieChart>
                  </ResponsiveContainer>
                  <div className="absolute inset-x-0 bottom-0 text-center font-black text-xl text-slate-800 dark:text-white">
                    {inventory.length} <span className="text-xs text-slate-400 font-medium font-sans">Products</span>
                  </div>
                </div>
              )}

              <div className="mt-4 space-y-2 border-t border-slate-100 dark:border-slate-850 pt-3">
                <div className="flex justify-between text-xs font-semibold">
                  <span className="flex items-center gap-1.5 text-emerald-600">
                    <span className="h-2 w-2 rounded-full bg-emerald-500"></span> Healthy Items
                  </span>
                  <span>{inventory.filter(i => i.quantity > i.criticalLevel).length} units</span>
                </div>
                <div className="flex justify-between text-xs font-semibold">
                  <span className="flex items-center gap-1.5 text-amber-600">
                    <span className="h-2 w-2 rounded-full bg-amber-500 animate-pulse"></span> Critical Risk Level
                  </span>
                  <span>{inventory.filter(i => i.quantity > 0 && i.quantity <= i.criticalLevel).length} units</span>
                </div>
                <div className="flex justify-between text-xs font-semibold">
                  <span className="flex items-center gap-1.5 text-red-600">
                    <span className="h-2 w-2 rounded-full bg-red-500"></span> Completely Empty
                  </span>
                  <span>{inventory.filter(i => i.quantity === 0).length} units</span>
                </div>
              </div>

            </div>

          </div>
        )}

        {/* ======================================= */}
        {/* TAB 4: SUPABASE SETUP CONTROL PANEL     */}
        {/* ======================================= */}
        {activeTab === 'supabase' && (
          <div className="grid grid-cols-1 lg:grid-cols-3 gap-8">
            
            {/* STATUS & CONTROL */}
            <div className="lg:col-span-1 space-y-6">
              <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-5 shadow-sm">
                <h3 className="font-extrabold text-slate-900 dark:text-white text-base mb-2">
                  Supabase Live Connection State
                </h3>
                <p className="text-xs text-slate-400 mb-4 font-medium leading-relaxed">
                  Toggle database synchronizers, push static local stockpiles, or fetch live cloud updates.
                </p>

                <div className="space-y-4 pt-2">
                  <div className="flex items-center justify-between p-3.5 bg-slate-50 dark:bg-slate-950 rounded-xl border border-slate-100 dark:border-slate-800">
                    <span className="text-xs font-extrabold text-slate-500 dark:text-slate-450 uppercase">Config Variables</span>
                    <span className={`text-[10px] font-black px-2 py-0.5 rounded ${
                      isSupabaseConfigured 
                        ? 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950/40 dark:text-emerald-400' 
                        : 'bg-red-100 text-red-800'
                    }`}>
                      {isSupabaseConfigured ? 'READY IN ENV' : 'MISSING'}
                    </span>
                  </div>

                  <div className="flex items-center justify-between p-3.5 bg-slate-50 dark:bg-slate-950 rounded-xl border border-slate-100 dark:border-slate-800">
                    <span className="text-xs font-extrabold text-slate-500 dark:text-slate-450 uppercase">Queries Handshake</span>
                    <span className={`text-[10px] font-black px-2 py-0.5 rounded ${
                      supabaseStatus === 'connected' 
                        ? 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950/40 dark:text-emerald-400' 
                        : supabaseStatus === 'error'
                        ? 'bg-amber-100 text-amber-800 dark:bg-amber-950/40 dark:text-amber-400'
                        : 'bg-slate-200 text-slate-700'
                    }`}>
                      {supabaseStatus === 'connected' ? 'CONNECTED' : supabaseStatus === 'error' ? 'TABLES PENDING' : 'DISCONNECTED'}
                    </span>
                  </div>
                </div>

                <div className="mt-6 space-y-2 border-t border-slate-100 dark:border-slate-850 pt-5">
                  <button
                    onClick={fetchSupabaseData}
                    disabled={isSyncing || !isSupabaseConfigured}
                    className="w-full bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 text-slate-700 dark:text-slate-200 text-xs font-bold py-2.5 rounded-lg flex items-center justify-center gap-2 cursor-pointer transition-all disabled:opacity-40"
                  >
                    <RefreshCw className={`h-3 w-3 ${isSyncing ? 'animate-spin' : ''}`} />
                    Refresh Cloud Data
                  </button>

                  <button
                    onClick={handlePushToSupabase}
                    disabled={isSyncing || !isSupabaseConfigured}
                    className="w-full bg-emerald-600 hover:bg-emerald-500 text-white text-xs font-bold py-2.5 rounded-lg flex items-center justify-center gap-2 cursor-pointer transition-all disabled:opacity-40"
                  >
                    <Cloud className="h-3 w-3" />
                    Upload Local Cache to Supabase
                  </button>
                </div>
              </div>

              {/* OFFLINE BACKUP ADVISORY CARD */}
              <div className="bg-slate-100 dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-5 shadow-sm text-xs leading-relaxed text-slate-500 dark:text-slate-400">
                <div className="flex gap-2 items-center mb-2 font-bold text-slate-800 dark:text-slate-200">
                  <Zap className="h-4 w-4 text-emerald-500" />
                  Dual Sync Offline Core
                </div>
                This tracking roster features a <strong className="text-slate-800 dark:text-white">Dual-Persistence Database Core System</strong>. When your Supabase tables are up and active, CRUD modifications sync instantly. In case of offline sessions or tables setup pending status, it gracefully falls back to your local environment caching storage so operations never stall.
              </div>
            </div>

            {/* SQL SCHEMAS BOOTSTRAPPING GUIDE */}
            <div className="lg:col-span-2 bg-slate-900 text-slate-100 border border-slate-800 rounded-xl p-6 shadow-2xl space-y-4">
              <div className="flex flex-col sm:flex-row justify-between sm:items-center gap-2 border-b border-slate-800 pb-3">
                <div>
                  <h3 className="font-extrabold text-white text-base flex items-center gap-1.5">
                    <Database className="h-5 w-5 text-emerald-400" />
                    SQL DDL Tabular Schemas
                  </h3>
                  <p className="text-[11px] text-slate-400">
                    Paste this directly inside your Supabase SQL Editor panel to bootstrap database tables.
                  </p>
                </div>

                <button
                  onClick={copySqlCode}
                  className="bg-emerald-600 hover:bg-emerald-500 text-white text-[11px] font-bold py-1.5 px-3 rounded flex items-center gap-1 cursor-pointer transition-colors self-start sm:self-auto"
                >
                  {copiedIndicator ? <Check className="h-3 w-3" /> : <Copy className="h-3 w-3" />}
                  {copiedIndicator ? "Copied SQL DDL!" : "Copy SQL Code"}
                </button>
              </div>

              <div className="relative overflow-hidden rounded bg-slate-950 border border-slate-850 p-4">
                <pre className="text-[10px] font-mono leading-relaxed text-emerald-400 select-all overflow-x-auto whitespace-pre">
                  {dbSqlScript}
                </pre>
              </div>
            </div>

          </div>
        )}

      </main>

      {/* ======================================= */}
      {/* MODAL 1: ADD / REDUCE STOCK             */}
      {/* ======================================= */}
      {isStockModalOpen && stockItemTarget && (
        <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-xs flex items-center justify-center p-4 z-50 animate-fade-in">
          <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-6 w-full max-w-md shadow-2xl">
            
            <div className="mb-4">
              <h2 className="text-lg font-black text-slate-900 dark:text-white flex items-center gap-2">
                {stockActionType === 'subtract' ? (
                  <>
                    <MinusCircle className="h-5 w-5 text-amber-500" />
                    Issue & Allocate Supplies Release
                  </>
                ) : (
                  <>
                    <PlusCircle className="h-5 w-5 text-emerald-500" />
                    Restock Inward Supplies Quantity
                  </>
                )}
              </h2>
              <p className="text-xs text-slate-450 dark:text-slate-450 mt-1 mb-2 font-medium">
                Adjusting Stock level for Product: <strong className="text-slate-900 dark:text-white underline">{stockItemTarget.name}</strong> 
                <span className="block text-[10px] text-slate-400 mt-0.5 font-sans">Current Stock available: {stockItemTarget.quantity} units</span>
              </p>
            </div>

            <form onSubmit={handleProcessStockUpdate} className="space-y-4">
              
              <div>
                <label className="block text-xs font-bold text-slate-700 dark:text-slate-300 mb-1">
                  {stockActionType === 'subtract' ? 'Transaction Quantity to Take/Subtract' : 'Restock Quantity to Add'}
                </label>
                <input
                  type="number"
                  min={1}
                  max={stockActionType === 'subtract' ? stockItemTarget.quantity : undefined}
                  value={stockAmount}
                  onChange={(e) => setStockAmount(Math.max(1, parseInt(e.target.value) || 1))}
                  className="w-full px-3 py-2 border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-white rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-500 text-sm font-sans"
                  required
                />
                {stockActionType === 'subtract' && (
                  <p className="text-[10px] text-slate-450 mt-1 font-sans">
                    Remaining post-release: <strong className="text-indigo-550">{stockItemTarget.quantity - stockAmount}</strong>
                  </p>
                )}
              </div>

              {/* OUTWARD ONLY CONTROLS */}
              {stockActionType === 'subtract' && (
                <div className="border-t border-dashed border-slate-200 dark:border-slate-800 pt-4 mt-2 space-y-3">
                  <div>
                    <label className="block text-xs font-bold text-slate-700 dark:text-slate-300 mb-1 font-sans">
                      Date Issued
                    </label>
                    <input
                      type="date"
                      value={issueDate}
                      onChange={(e) => setIssueDate(e.target.value)}
                      className="w-full px-3 py-2 border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-white rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-500 text-sm font-sans"
                      required
                    />
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-slate-700 dark:text-slate-300 mb-1">
                      Target Location / Requesting Office
                    </label>
                    <input
                      type="text"
                      placeholder="e.g. Planning Division, 3rd Floor"
                      value={issueLocation}
                      onChange={(e) => setIssueLocation(e.target.value)}
                      className="w-full px-3 py-2 border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-white rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-500 text-sm"
                      required
                    />
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-slate-700 dark:text-slate-300 mb-1">
                      Detailed Purpose
                    </label>
                    <input
                      type="text"
                      placeholder="e.g. Annual infrastructure project blueprint printing"
                      value={issuePurpose}
                      onChange={(e) => setIssuePurpose(e.target.value)}
                      className="w-full px-3 py-2 border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-white rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-500 text-sm"
                      required
                    />
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-slate-700 dark:text-slate-300 mb-1">
                      Requested & Received By (Signee)
                    </label>
                    <input
                      type="text"
                      placeholder="Name of authorized employee"
                      value={issueRequestedBy}
                      onChange={(e) => setIssueRequestedBy(e.target.value)}
                      className="w-full px-3 py-2 border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-white rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-500 text-sm"
                      required
                    />
                  </div>
                </div>
              )}

              <div className="flex gap-2 justify-end pt-3">
                <button
                  type="button"
                  onClick={() => setIsStockModalOpen(false)}
                  className="px-4 py-2 text-xs font-bold text-slate-500 hover:text-slate-700 dark:hover:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 rounded-lg cursor-pointer transition-all"
                >
                  Cancel
                </button>
                <button
                  id="confirmStockBtn"
                  type="submit"
                  className="px-4 py-2 text-xs font-bold text-white bg-emerald-600 hover:bg-emerald-500 rounded-lg shadow-sm cursor-pointer transition-all"
                >
                  Confirm Process
                </button>
              </div>

            </form>

          </div>
        </div>
      )}

      {/* ======================================= */}
      {/* MODAL 2: ADD / EDIT STRUCTURAL ITEM      */}
      {/* ======================================= */}
      {isItemModalOpen && (
        <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-xs flex items-center justify-center p-4 z-50">
          <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-xl p-6 w-full max-w-md shadow-2xl">
            
            <div className="mb-4">
              <h2 className="text-lg font-black text-slate-900 dark:text-white flex items-center gap-2" id="itemModalTitle">
                {itemModalMode === 'add' ? (
                  <>
                    <PlusCircle className="h-5 w-5 text-emerald-500" />
                    Register New Supply Template
                  </>
                ) : (
                  <>
                    <Edit className="h-5 w-5 text-indigo-500" />
                    Edit Template Specifications
                  </>
                )}
              </h2>
              <p className="text-xs text-slate-450 dark:text-slate-450">
                Setup Category, name details, stock registers, and critical trigger limits.
              </p>
            </div>

            <form onSubmit={handleSaveItem} className="space-y-4">
              
              <div>
                <label className="block text-xs font-bold text-slate-700 dark:text-slate-300 mb-1">
                  Item Category Category
                </label>
                <select
                  id="itemCategory"
                  value={itemCategory}
                  onChange={(e) => setItemCategory(e.target.value)}
                  className="w-full px-3 py-2 border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-white rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-500 text-sm cursor-pointer"
                >
                  {DEFAULT_CATEGORIES.map(categoryName => (
                    <option key={categoryName} value={categoryName}>{categoryName}</option>
                  ))}
                </select>
              </div>

              <div>
                <label className="block text-xs font-bold text-slate-700 dark:text-slate-300 mb-1">
                  Item Name
                </label>
                <input
                  type="text"
                  id="name"
                  value={itemName}
                  onChange={(e) => setItemName(e.target.value)}
                  placeholder="e.g. Sharpie Permanent Markers (Blue)"
                  className="w-full px-3 py-2 border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-white rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-500 text-sm"
                  required
                />
              </div>

              <div>
                <label className="block text-xs font-bold text-slate-700 dark:text-slate-300 mb-1">
                  Specification Details & Short Description
                </label>
                <textarea
                  id="description"
                  value={itemDescription}
                  onChange={(e) => setItemDescription(e.target.value)}
                  placeholder="Thickness, manufacturer details, color variants, package information..."
                  rows={3}
                  className="w-full px-3 py-2 border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-white rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-500 text-sm"
                />
              </div>

              {/* QUANTITY INPUT ALWAYS ALLOWED ON REGISTER / EDIT TEMPLATE SPLIT */}
              <div className="grid grid-cols-2 gap-4">
                <div>
                  <label className="block text-xs font-bold text-slate-700 dark:text-slate-300 mb-1">
                    Current Quantity
                  </label>
                  <input
                    type="number"
                    id="qty"
                    min={0}
                    value={itemQty}
                    onChange={(e) => setItemQty(Math.max(0, parseInt(e.target.value) || 0))}
                    className="w-full px-3 py-2 border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-white rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-500 text-sm font-sans"
                    required
                  />
                </div>

                <div>
                  <label className="block text-xs font-bold text-slate-700 dark:text-slate-300 mb-1">
                    Critical Alert Limit At
                  </label>
                  <input
                    type="number"
                    id="critLevel"
                    min={0}
                    value={itemCritLevel}
                    onChange={(e) => setItemCritLevel(Math.max(0, parseInt(e.target.value) || 0))}
                    className="w-full px-3 py-2 border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-white rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-500 text-sm font-sans"
                    required
                  />
                </div>
              </div>
              <p className="text-[10px] text-slate-400 mt-1">
                You will be flagged with a <strong className="text-amber-500 text-xs">CRITICAL</strong> alert badge on the list once stock drops at or below this value.
              </p>

              <div className="flex gap-2 justify-end pt-3">
                <button
                  type="button"
                  onClick={() => setIsItemModalOpen(false)}
                  className="px-4 py-2 text-xs font-bold text-slate-500 hover:text-slate-700 dark:hover:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 rounded-lg cursor-pointer transition-all"
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  className="px-4 py-2 text-xs font-bold text-white bg-emerald-600 hover:bg-emerald-500 rounded-lg shadow-sm cursor-pointer transition-all"
                >
                  Save Entry
                </button>
              </div>

            </form>

          </div>
        </div>
      )}

      {/* FOOTER SECTION */}
      <footer className="border-t border-slate-200 dark:border-slate-850 mt-16 bg-white dark:bg-slate-900/40 py-6 text-center text-xs text-slate-400 dark:text-slate-550 transition-colors">
        <div className="max-w-7xl mx-auto px-4">
          <p>© 2026 Office of the CEO. Supply Monitoring and Quality Control Logistics Ledger.</p>
          <p className="mt-1 font-mono text-[10px] text-slate-450 opacity-60">Persistent Storage Engine via Supabase Cloud Database + Client Cache Sync</p>
        </div>
      </footer>

    </div>
  );
}

"use client";

import { useEffect, useState } from "react";
import * as XLSX from "xlsx";

// ================================================================
// TYPES
// ================================================================
type Product = {
  id: string;
  name: string;
  barcode: string;
  price: number;
  cost: number;
  qty: number;
  expiry: string;
  group: string;
  groupManual: boolean;
  batch: string;
  image?: string | null;
};

type CartItem = {
  productId: string;
  name: string;
  price: number;
  qty: number;
  stockAtSale: number;
  group: string;
  expiry: string;
  batch: string;
};

type Sale = {
  id: string;
  receiptNo: string;
  date: string;
  customer: string;
  phone: string;
  doctor: string;
  items: CartItem[];
  extraCharges: { label: string; amount: number }[];
  subtotal: number;
  extraTotal: number;
  discount: number;
  discountPct: number;
  taxPct: number;
  taxAmount: number;
  total: number;
  received: number;
  balance: number;
  change: number;
  status: string;
};

type Supplier = { id: string; name: string; phone: string; address: string };
type PurchaseItem = { productId: string; name: string; qty: number; cost: number; expiry: string };
type Purchase = {
  id: string; date: string; supplierId: string; supplierName: string;
  invoice: string; items: PurchaseItem[]; total: number; paid: number; balance: number;
};
type ReturnRecord = { id: string; date: string; receiptNo: string; customer: string; items: any[]; refund: number };
type ArrearsPayment = { id: string; date: string; customer: string; amount: number; note: string };
type ClosingRecord = { id: string; date: string; salesCount: number; cash: number; returns: number; purchases: number; net: number; closedAt: string };
type UserRec = { username: string; password: string; role: string };
type HoldBill = { id: string; date: string; items: CartItem[]; extras: { label: string; amount: number }[]; customer: string; phone: string };
type Settings = { storeName: string; address: string; phone: string; lastReceiptNo: number; receiptSize: string; logo: string };

const DEFAULT_AI: Record<string, string[]> = {
  "Pain Killer": ["panadol", "brufen", "disprin", "paracetamol", "aspirin", "diclofenac", "ponstan", "voltral", "tramadol", "ibuprofen"],
  Antibiotic: ["amoxil", "augmentin", "azomax", "cipro", "flagyl", "azithromycin", "cefixime", "levofloxacin"],
  "Cough & Cold": ["cough", "flu", "cold", "sudafed", "benylin"],
  Gastric: ["omeprazole", "nexium", "risek", "gaviscon", "antacid"],
  Diabetes: ["glucophage", "metformin", "insulin", "januvia"],
  "Heart / BP": ["concor", "tenormin", "amlodipine", "losartan", "ramipril", "lipitor"],
  Vitamins: ["vitamin", "calcium", "iron", "zinc", "centrum", "surbex"],
  Dermatology: ["cream", "ointment", "lotion", "betnovate", "fucidin", "candid"],
  Baby: ["baby", "pediatric", "infant", "cerelac", "nan", "diaper"],
  "First Aid": ["bandage", "cotton", "dettol", "savlon", "gauze", "plaster"],
};

const DEFAULT_SETTINGS: Settings = {
  storeName: "XYZ MEDICAL STORE",
  address: "Main Road, Your City",
  phone: "0300-0000000",
  lastReceiptNo: 1000,
  receiptSize: "80",
  logo: "",
};

const NAV = [
  { page: "dashboard", icon: "📊", label: "Dashboard" },
  { page: "billing", icon: "🧾", label: "POS / Sale" },
  { page: "products", icon: "📦", label: "Products" },
  { page: "purchases", icon: "🛒", label: "Purchases" },
  { page: "suppliers", icon: "🏭", label: "Suppliers" },
  { page: "sales", icon: "📜", label: "Sales History" },
  { page: "returns", icon: "↩️", label: "Returns" },
  { page: "customers", icon: "👤", label: "Customers" },
  { page: "arrears", icon: "💰", label: "Arrears" },
  { page: "expiry", icon: "⏰", label: "Expiry" },
  { page: "lowstock", icon: "📉", label: "Low Stock" },
  { page: "reports", icon: "📈", label: "Reports" },
  { page: "closing", icon: "🌙", label: "Daily Closing" },
  { page: "groups", icon: "🏷️", label: "Groups" },
  { page: "users", icon: "🔐", label: "Users" },
  { page: "backup", icon: "💾", label: "Backup" },
  { page: "settings", icon: "⚙️", label: "Settings" },
];

const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const fmt = (n: any) => "Rs " + (Number(n) || 0).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ",");
const today = () => new Date().toISOString().slice(0, 10);
const daysUntil = (d: string) => (d ? Math.floor((new Date(d).getTime() - Date.now()) / 86400000) : null);

// ================================================================
// MAIN COMPONENT
// ================================================================
export default function Home() {
  const [session, setSession] = useState<UserRec | null>(null);
  const [loginUser, setLoginUser] = useState("admin");
  const [loginPass, setLoginPass] = useState("admin123");

  const [products, setProducts] = useState<Product[]>([]);
  const [sales, setSales] = useState<Sale[]>([]);
  const [suppliers, setSuppliers] = useState<Supplier[]>([]);
  const [purchases, setPurchases] = useState<Purchase[]>([]);
  const [returns, setReturns] = useState<ReturnRecord[]>([]);
  const [arrearsPay, setArrearsPay] = useState<ArrearsPayment[]>([]);
  const [closings, setClosings] = useState<ClosingRecord[]>([]);
  const [holds, setHolds] = useState<HoldBill[]>([]);
  const [groups, setGroups] = useState<string[]>([]);
  const [users, setUsers] = useState<UserRec[]>([{ username: "admin", password: "admin123", role: "owner" }]);
  const [settings, setSettings] = useState<Settings>(DEFAULT_SETTINGS);
  const [aiRules, setAiRules] = useState<Record<string, string[]>>(DEFAULT_AI);

  const [page, setPage] = useState("dashboard");
  const [toast, setToast] = useState<{ msg: string; type: string } | null>(null);

  const showToast = (msg: string, type = "ok") => {
    setToast({ msg, type });
    setTimeout(() => setToast(null), 2500);
  };

  useEffect(() => {
    try {
      const raw = localStorage.getItem("xyz_v4_db");
      if (raw) {
        const d = JSON.parse(raw);
        setProducts(d.products || []);
        setSales(d.sales || []);
        setSuppliers(d.suppliers || []);
        setPurchases(d.purchases || []);
        setReturns(d.returns || []);
        setArrearsPay(d.arrears_payments || []);
        setClosings(d.closings || []);
        setHolds(d.holds || []);
        setGroups(d.groups || []);
        if (d.settings) setSettings({ ...DEFAULT_SETTINGS, ...d.settings });
        if (d.aiRules) setAiRules(d.aiRules);
      }
      const u = localStorage.getItem("xyz_v4_users");
      if (u) setUsers(JSON.parse(u));
      const s = localStorage.getItem("xyz_v4_session");
      if (s) setSession(JSON.parse(s));
    } catch {}
  }, []);

  useEffect(() => {
    localStorage.setItem(
      "xyz_v4_db",
      JSON.stringify({ products, sales, suppliers, purchases, returns, arrears_payments: arrearsPay, closings, holds, groups, settings, aiRules })
    );
    localStorage.setItem("xyz_v4_users", JSON.stringify(users));
    if (session) localStorage.setItem("xyz_v4_session", JSON.stringify(session));
  }, [products, sales, suppliers, purchases, returns, arrearsPay, closings, holds, groups, settings, aiRules, users, session]);

  const doLogin = () => {
    const user = users.find((u) => u.username === loginUser.trim() && u.password === loginPass);
    if (!user) { showToast("Wrong username/password", "err"); return; }
    setSession(user);
    showToast(`✅ Welcome ${user.username}!`);
  };

  const doLogout = () => {
    if (!confirm("Logout?")) return;
    setSession(null);
    localStorage.removeItem("xyz_v4_session");
  };

  if (!session) {
    return (
      <div className="fixed inset-0 bg-gradient-to-br from-[#0a3d2a] to-[#0a6e4f] flex items-center justify-center p-5">
        <div className="bg-white p-8 rounded-2xl w-full max-w-sm shadow-2xl">
          <h1 className="text-center text-[#0a6e4f] text-xl font-black mb-1">💊 XYZ MEDICAL STORE</h1>
          <p className="text-center text-gray-500 text-xs font-bold mb-5">v4.0 Complete POS System</p>
          <input value={loginUser} onChange={(e) => setLoginUser(e.target.value)} placeholder="Username" className="w-full px-3 py-2.5 border-2 border-gray-300 rounded-lg text-sm font-semibold mb-3 focus:border-[#0a6e4f] outline-none" />
          <input type="password" value={loginPass} onChange={(e) => setLoginPass(e.target.value)} onKeyDown={(e) => e.key === "Enter" && doLogin()} placeholder="Password" className="w-full px-3 py-2.5 border-2 border-gray-300 rounded-lg text-sm font-semibold mb-3 focus:border-[#0a6e4f] outline-none" />
          <button onClick={doLogin} className="w-full py-3 bg-[#0a6e4f] hover:bg-[#0d8a63] text-white font-black rounded-lg">🔐 Login</button>
          <div className="text-center text-[11px] text-gray-400 font-bold mt-3">Default: admin / admin123</div>
        </div>
      </div>
    );
  }

  return (
    <div className="h-screen flex bg-[#f0f4f8] overflow-hidden">
      <aside className="w-56 bg-gradient-to-b from-[#0a3d2a] to-[#0a6e4f] text-white flex flex-col shrink-0">
        <div className="p-3 text-center border-b border-white/15 bg-black/10"><h1 className="text-sm font-black">💊 XYZ MEDICAL</h1></div>
        <div className="px-3 py-2 text-[10.5px] bg-black/20 flex justify-between items-center border-b border-white/10 font-bold">
          <span>👤 {session.username} ({session.role})</span>
          <button onClick={doLogout} className="bg-red-700 hover:bg-red-800 px-2 py-1 rounded text-[9px] font-black">Logout</button>
        </div>
        <nav className="flex-1 overflow-y-auto py-1">
          {NAV.map((item) => (
            <button key={item.page} onClick={() => setPage(item.page)} className={`w-full flex items-center gap-2 px-3 py-2 text-xs font-bold text-left border-l-[3px] transition ${page === item.page ? "bg-white/15 text-white border-[#ffd166]" : "text-[#d8f0e5] border-transparent hover:bg-white/10 hover:text-white"}`}>
              <span className="w-4 text-center">{item.icon}</span>{item.label}
            </button>
          ))}
        </nav>
        <div className="p-1 text-[9px] opacity-70 text-center border-t border-white/15 font-bold">v4.0</div>
      </aside>

      <main className="flex-1 flex flex-col overflow-hidden">
        <div className="bg-white px-4 py-2.5 flex justify-between items-center border-b shrink-0">
          <div className="text-[15px] font-black text-[#0a3d2a] capitalize">{NAV.find((n) => n.page === page)?.icon} {NAV.find((n) => n.page === page)?.label}</div>
          <div className="text-[11px] font-bold text-[#0a6e4f] bg-green-50 px-3 py-1 rounded-full">{new Date().toLocaleString("en-GB")}</div>
        </div>
        <div className="flex-1 overflow-y-auto p-3">
          {page === "dashboard" && <Dashboard products={products} sales={sales} arrearsPay={arrearsPay} />}
          {page === "billing" && <Billing products={products} setProducts={setProducts} sales={sales} setSales={setSales} settings={settings} setSettings={setSettings} holds={holds} setHolds={setHolds} showToast={showToast} />}
          {page === "products" && <Products products={products} setProducts={setProducts} groups={groups} aiRules={aiRules} showToast={showToast} />}
          {page === "purchases" && <Purchases products={products} setProducts={setProducts} suppliers={suppliers} purchases={purchases} setPurchases={setPurchases} showToast={showToast} />}
          {page === "suppliers" && <Suppliers suppliers={suppliers} setSuppliers={setSuppliers} purchases={purchases} showToast={showToast} />}
          {page === "sales" && <SalesHistory sales={sales} settings={settings} showToast={showToast} />}
          {page === "returns" && <Returns sales={sales} products={products} setProducts={setProducts} returns={returns} setReturns={setReturns} showToast={showToast} />}
          {page === "customers" && <Customers sales={sales} arrearsPay={arrearsPay} settings={settings} showToast={showToast} />}
          {page === "arrears" && <Arrears sales={sales} arrearsPay={arrearsPay} setArrearsPay={setArrearsPay} showToast={showToast} />}
          {page === "expiry" && <Expiry products={products} />}
          {page === "lowstock" && <LowStock products={products} />}
          {page === "reports" && <Reports sales={sales} products={products} purchases={purchases} arrearsPay={arrearsPay} showToast={showToast} />}
          {page === "closing" && <DailyClosing sales={sales} returns={returns} purchases={purchases} closings={closings} setClosings={setClosings} showToast={showToast} />}
          {page === "groups" && <Groups groups={groups} setGroups={setGroups} products={products} setProducts={setProducts} aiRules={aiRules} showToast={showToast} />}
          {page === "users" && <Users users={users} setUsers={setUsers} showToast={showToast} />}
          {page === "backup" && <Backup data={{ products, sales, purchases, returns, suppliers, arrearsPay }} setData={{ setProducts, setSales, setPurchases, setReturns, setSuppliers, setArrearsPay }} showToast={showToast} />}
          {page === "settings" && <SettingsPage settings={settings} setSettings={setSettings} showToast={showToast} />}
        </div>
      </main>

      {toast && <div className={`fixed bottom-4 right-4 px-4 py-2.5 rounded-md text-white text-xs font-bold z-[3000] ${toast.type === "err" ? "bg-red-700" : toast.type === "info" ? "bg-blue-700" : "bg-[#0a6e4f]"}`}>{toast.msg}</div>}
    </div>
  );
}

// ================================================================
// DASHBOARD
// ================================================================
function Dashboard({ products, sales, arrearsPay }: any) {
  const tdy = sales.filter((s: Sale) => s.date.slice(0, 10) === today());
  const tdyTotal = tdy.reduce((s: number, x: Sale) => s + x.total, 0);
  const totalSales = sales.reduce((s: number, x: Sale) => s + x.total, 0);
  const arr = sales.reduce((s: number, x: Sale) => s + Math.max(0, x.total - x.received), 0) - arrearsPay.reduce((s: number, x: ArrearsPayment) => s + x.amount, 0);
  const expired = products.filter((p: Product) => p.expiry && (daysUntil(p.expiry) ?? 0) < 0).length;
  const low = products.filter((p: Product) => (p.qty || 0) <= 10).length;
  const stats = [
    { label: "Products", value: products.length, color: "from-[#0a6e4f] to-[#12926b]" },
    { label: "Stock", value: products.reduce((s: number, p: Product) => s + (p.qty || 0), 0), color: "from-[#1a6fb5] to-[#2c8dd1]" },
    { label: "Today", value: fmt(tdyTotal), color: "from-[#0a6e4f] to-[#12926b]" },
    { label: "Total Sales", value: fmt(totalSales), color: "from-[#1a6fb5] to-[#2c8dd1]" },
    { label: "Arrears", value: fmt(arr), color: "from-[#a93226] to-[#c0392b]" },
    { label: "Expired", value: expired, color: "from-[#b8860b] to-[#d4a017]" },
    { label: "Low Stock", value: low, color: "from-[#a93226] to-[#c0392b]" },
  ];
  return (
    <>
      <div className="grid grid-cols-2 md:grid-cols-4 gap-2">
        {stats.map((s) => (
          <div key={s.label} className={`bg-gradient-to-br ${s.color} text-white p-3 rounded-lg text-center text-[11px] font-bold`}>
            <div>{s.label}</div><div className="text-lg font-black mt-1">{s.value}</div>
          </div>
        ))}
      </div>
      <div className="bg-white rounded-lg p-3 mt-3 shadow-sm border">
        <h3 className="text-[13px] font-black text-[#0a6e4f] border-b border-green-100 pb-1 mb-2">⏰ Expiring Soon</h3>
        {products.filter((p: Product) => p.expiry && (daysUntil(p.expiry) ?? 0) <= 90).length === 0 ? (
          <p className="text-xs text-gray-400 font-bold">No expiring items</p>
        ) : (
          <table className="w-full text-xs">
            <thead><tr className="bg-green-50 text-[#0a6e4f] text-[10px] uppercase font-black"><th className="p-1 text-left">Product</th><th className="p-1 text-left">Expiry</th><th className="p-1 text-left">Days</th></tr></thead>
            <tbody>
              {products.filter((p: Product) => p.expiry && (daysUntil(p.expiry) ?? 0) <= 90).slice(0, 8).map((p: Product) => {
                const d = daysUntil(p.expiry) ?? 0;
                return (
                  <tr key={p.id} className="border-b">
                    <td className="p-1 font-bold">{p.name}</td><td className="p-1">{p.expiry}</td>
                    <td className="p-1"><span className={`text-[9px] px-2 py-0.5 rounded-full font-black ${d < 0 ? "bg-red-100 text-red-700" : d <= 30 ? "bg-yellow-100 text-yellow-700" : "bg-green-100 text-green-700"}`}>{d < 0 ? "Expired" : `${d}d`}</span></td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        )}
      </div>
    </>
  );
}

// ================================================================
// BILLING
// ================================================================
function Billing({ products, setProducts, sales, setSales, settings, setSettings, holds, setHolds, showToast }: any) {
  const [cart, setCart] = useState<CartItem[]>([]);
  const [extras, setExtras] = useState<{ label: string; amount: number }[]>([]);
  const [search, setSearch] = useState("");
  const [discountPct, setDiscountPct] = useState(0);
  const [discountFlat, setDiscountFlat] = useState(0);
  const [taxPct, setTaxPct] = useState(0);
  const [received, setReceived] = useState(0);
  const [customer, setCustomer] = useState("");
  const [phone, setPhone] = useState("");
  const [doctor, setDoctor] = useState("");
  const [extraLabel, setExtraLabel] = useState("");
  const [extraAmount, setExtraAmount] = useState(0);
  const [showReceipt, setShowReceipt] = useState<Sale | null>(null);

  const list = products.filter((p: Product) => !search || p.name.toLowerCase().includes(search.toLowerCase()) || (p.barcode || "").includes(search));

  const tapAdd = (id: string) => {
    const p = products.find((x: Product) => x.id === id);
    if (!p || (p.qty || 0) <= 0) { showToast("❌ Out of stock", "err"); return; }
    const ex = cart.find((c) => c.productId === id);
    if (ex) {
      if (ex.qty + 1 > p.qty) { showToast("❌ Stock limit", "err"); return; }
      setCart(cart.map((c) => (c.productId === id ? { ...c, qty: c.qty + 1 } : c)));
    } else {
      setCart([...cart, { productId: id, name: p.name, price: p.price, qty: 1, stockAtSale: p.qty, group: p.group, expiry: p.expiry, batch: p.batch }]);
    }
    showToast("✅ Added");
  };

  const changeQty = (i: number, d: number) => {
    const c = cart[i];
    const p = products.find((x: Product) => x.id === c.productId);
    const n = c.qty + d;
    if (n <= 0) { setCart(cart.filter((_, idx) => idx !== i)); return; }
    if (p && n > p.qty) { showToast("❌ Stock limit", "err"); return; }
    setCart(cart.map((cc, idx) => (idx === i ? { ...cc, qty: n } : cc)));
  };

  const sub = cart.reduce((s, c) => s + c.price * c.qty, 0);
  const extraTotal = extras.reduce((s, e) => s + e.amount, 0);
  const discAmount = discountFlat + (sub * discountPct) / 100;
  const afterDisc = Math.max(0, sub - discAmount);
  const taxAmount = (afterDisc * taxPct) / 100;
  const grand = afterDisc + extraTotal + taxAmount;
  const change = Math.max(0, received - grand);

  const finalizeSale = () => {
    if (!cart.length) { showToast("Cart khali", "err"); return; }
    const lastReceipt = settings.lastReceiptNo + 1;
    const receiptNo = `XYZ-${lastReceipt}`;
    const balance = Math.max(0, grand - received);
    const sale: Sale = {
      id: uid(), receiptNo, date: new Date().toISOString(),
      customer: customer.trim() || "Walk-in Customer", phone: phone.trim(), doctor: doctor.trim(),
      items: JSON.parse(JSON.stringify(cart)), extraCharges: JSON.parse(JSON.stringify(extras)),
      subtotal: sub, extraTotal, discount: discAmount, discountPct, taxPct, taxAmount,
      total: grand, received, balance, change, status: balance > 0 ? "credit" : "paid",
    };
    setProducts(products.map((p: Product) => {
      const it = cart.find((c) => c.productId === p.id);
      return it ? { ...p, qty: Math.max(0, (p.qty || 0) - it.qty) } : p;
    }));
    setSales([...sales, sale]);
    setSettings({ ...settings, lastReceiptNo: lastReceipt });
    setShowReceipt(sale);
    setCart([]); setExtras([]); setDiscountPct(0); setDiscountFlat(0); setTaxPct(0);
    setReceived(0); setCustomer(""); setPhone(""); setDoctor("");
    showToast(`✅ Sale ${receiptNo}`);
  };

  const holdBill = () => {
    if (!cart.length) { showToast("Cart khali", "err"); return; }
    setHolds([...holds, { id: uid(), date: new Date().toISOString(), items: [...cart], extras: [...extras], customer, phone }]);
    setCart([]); setExtras([]); setCustomer(""); setPhone("");
    showToast("Bill held");
  };

  const resumeBill = (h: HoldBill) => {
    setCart(h.items); setExtras(h.extras); setCustomer(h.customer); setPhone(h.phone);
    setHolds(holds.filter((x: HoldBill) => x.id !== h.id));
    showToast("Bill resumed");
  };

  return (
    <>
      <div className="flex gap-2 h-[calc(100vh-110px)]">
        <div className="flex-1 flex flex-col bg-white rounded-lg shadow-sm border overflow-hidden">
          <div className="p-2 border-b flex gap-2">
            <input value={search} onChange={(e) => setSearch(e.target.value)} placeholder="🔍 Search / scan barcode..." className="flex-1 px-3 py-2 border-2 border-[#0a6e4f] rounded-md text-xs font-bold outline-none" />
          </div>
          <div className="flex-1 overflow-y-auto p-2 grid grid-cols-[repeat(auto-fill,minmax(120px,1fr))] gap-2 content-start">
            {list.map((p: Product) => {
              const out = (p.qty || 0) <= 0;
              return (
                <div key={p.id} onClick={() => tapAdd(p.id)} className={`border-2 rounded-md p-1.5 text-center cursor-pointer select-none transition ${out ? "opacity-40 bg-red-50 border-red-200 cursor-not-allowed" : "border-gray-300 hover:border-[#0a6e4f] hover:bg-green-50"}`}>
                  <div className="w-full h-11 bg-gray-100 rounded flex items-center justify-center text-2xl mb-1">💊</div>
                  <div className="text-[10.5px] font-black leading-tight min-h-[24px] flex items-center justify-center">{p.name}</div>
                  <div className="text-[11px] font-black text-[#0a6e4f]">{fmt(p.price)}</div>
                  <div className="text-[9px] text-gray-500 font-bold">Stock: {p.qty || 0}</div>
                </div>
              );
            })}
          </div>
        </div>

        <div className="w-80 flex flex-col bg-white rounded-lg shadow-sm border overflow-hidden shrink-0">
          <div className="px-3 py-2 bg-[#0a6e4f] text-white font-black text-xs flex justify-between">
            <span>🛒 Checkout</span><span>{cart.reduce((s, c) => s + c.qty, 0)} items</span>
          </div>
          <div className="flex-1 overflow-y-auto p-1.5">
            {cart.length === 0 && <div className="text-center text-gray-400 font-bold text-[11px] p-4">Cart khali</div>}
            {cart.map((c, i) => (
              <div key={i} className="flex justify-between items-center text-[10.5px] font-bold py-1 border-b">
                <div className="flex-1">{c.name}<br /><span className="text-gray-400">{fmt(c.price)}</span></div>
                <div className="flex items-center gap-1">
                  <button onClick={() => changeQty(i, -1)} className="w-4 h-4 bg-[#0a6e4f] text-white rounded text-[10px] font-black">−</button>
                  <b>{c.qty}</b>
                  <button onClick={() => changeQty(i, 1)} className="w-4 h-4 bg-[#0a6e4f] text-white rounded text-[10px] font-black">+</button>
                </div>
                <div className="w-14 text-right text-[#0a6e4f]">{fmt(c.price * c.qty)}</div>
                <button onClick={() => setCart(cart.filter((_, idx) => idx !== i))} className="text-red-700 text-xs">✕</button>
              </div>
            ))}
          </div>
          <div className="p-2 border-t-2 border-[#0a6e4f] bg-green-50 space-y-1">
            <div className="flex justify-between text-[11px] font-bold"><span>Subtotal</span><span>{fmt(sub)}</span></div>
            <div className="flex items-center gap-1 text-[11px] font-bold">
              <span>Extra:</span>
              <input value={extraLabel} onChange={(e) => setExtraLabel(e.target.value)} placeholder="Delivery" className="flex-1 max-w-[80px] px-1 py-0.5 border rounded text-[10px]" />
              <input type="number" value={extraAmount || ""} onChange={(e) => setExtraAmount(Number(e.target.value) || 0)} placeholder="0" className="w-12 px-1 py-0.5 border rounded text-[10px]" />
              <button onClick={() => { if (extraAmount <= 0) return; setExtras([...extras, { label: extraLabel || "Extra", amount: extraAmount }]); setExtraLabel(""); setExtraAmount(0); }} className="bg-purple-700 text-white px-2 rounded text-[10px] font-black">+</button>
            </div>
            {extras.map((e, i) => (
              <div key={i} className="flex justify-between text-[11px] font-bold text-purple-700">
                <span>{e.label} <button onClick={() => setExtras(extras.filter((_, idx) => idx !== i))} className="text-red-600">✕</button></span>
                <span>+{fmt(e.amount)}</span>
              </div>
            ))}
            <div className="flex items-center gap-1 text-[11px] font-bold">
              <span>Disc %</span>
              <input type="number" value={discountPct} onChange={(e) => setDiscountPct(Number(e.target.value) || 0)} className="w-10 px-1 py-0.5 border rounded text-[10px]" />
              <span>or Rs</span>
              <input type="number" value={discountFlat} onChange={(e) => setDiscountFlat(Number(e.target.value) || 0)} className="w-12 px-1 py-0.5 border rounded text-[10px]" />
            </div>
            <div className="flex items-center gap-1 text-[11px] font-bold">
              <span>Tax %</span>
              <input type="number" value={taxPct} onChange={(e) => setTaxPct(Number(e.target.value) || 0)} className="w-10 px-1 py-0.5 border rounded text-[10px]" />
            </div>
            <div className="flex justify-between text-sm font-black text-[#0a6e4f] border-t pt-1"><span>TOTAL</span><span>{fmt(grand)}</span></div>
            <div className="flex justify-between items-center text-[11px] font-bold">
              <span>Received</span>
              <input type="number" value={received || ""} onChange={(e) => setReceived(Number(e.target.value) || 0)} className="w-20 px-1 py-0.5 border rounded text-[10px]" />
            </div>
            <div className="flex justify-between text-[11px] font-bold"><span>Change</span><span>{fmt(change)}</span></div>
            <div className="flex gap-1">
              <input value={customer} onChange={(e) => setCustomer(e.target.value)} placeholder="Customer name" className="flex-1 px-1 py-1 border rounded text-[10px] font-bold" />
              <input value={phone} onChange={(e) => setPhone(e.target.value)} placeholder="Phone" className="flex-1 px-1 py-1 border rounded text-[10px] font-bold" />
            </div>
            <div className="flex gap-1">
              <input value={doctor} onChange={(e) => setDoctor(e.target.value)} placeholder="Doctor (optional)" className="flex-1 px-1 py-1 border rounded text-[10px] font-bold" />
              <button onClick={holdBill} className="bg-blue-700 text-white px-2 rounded text-[10px] font-black">⏸️ Hold</button>
            </div>
            {holds.length > 0 && (
              <div className="text-[10px] font-bold">
                Held bills: {holds.map((h: HoldBill) => (
                  <button key={h.id} onClick={() => resumeBill(h)} className="bg-blue-100 text-blue-800 px-1.5 py-0.5 rounded mr-1">{h.customer || "Walk-in"} ({h.items.length})</button>
                ))}
              </div>
            )}
            <button onClick={finalizeSale} className="w-full py-2.5 bg-[#d4a017] hover:bg-[#b8860b] text-white font-black rounded-md text-xs mt-1">✅ Finalize & Print</button>
          </div>
        </div>
      </div>

      {showReceipt && (
        <div className="fixed inset-0 bg-black/60 flex items-center justify-center z-50 p-3">
          <div className="bg-white rounded-lg p-3 max-w-sm w-full max-h-[92vh] overflow-auto">
            <div className="flex justify-end gap-1 mb-2">
              <button onClick={() => window.print()} className="bg-[#0a6e4f] text-white px-2 py-1 rounded text-[10px] font-black">🖨️ Print</button>
              <button onClick={() => setShowReceipt(null)} className="bg-red-700 text-white px-2 py-1 rounded text-[10px] font-black">✖</button>
            </div>
            <Receipt sale={showReceipt} settings={settings} />
          </div>
        </div>
      )}
    </>
  );
}

// ================================================================
// RECEIPT
// ================================================================
function Receipt({ sale, settings }: { sale: Sale; settings: Settings }) {
  return (
    <div className="font-mono text-[10.5px] bg-white text-black p-2 border border-black max-w-[280px] mx-auto font-black leading-tight">
      {settings.logo && <img src={settings.logo} className="max-w-[60px] block mx-auto mb-1" />}
      <h2 className="text-center text-sm font-black">{settings.storeName}</h2>
      <div className="text-center text-[9px]">{settings.address}<br />{settings.phone}</div>
      <hr className="border-dashed my-1" />
      <div className="text-[9px]"><b>Receipt:</b> {sale.receiptNo} <b>Date:</b> {new Date(sale.date).toLocaleString("en-GB")}</div>
      <div className="text-[9px]"><b>Customer:</b> {sale.customer}{sale.phone ? ` • ${sale.phone}` : ""}</div>
      {sale.doctor && <div className="text-[9px]"><b>Doctor:</b> {sale.doctor}</div>}
      <hr className="border-dashed my-1" />
      <table className="w-full text-[9px]">
        <thead><tr><th className="text-left border-b border-black">Item</th><th className="text-center border-b border-black">Qty</th><th className="text-right border-b border-black">Amt</th></tr></thead>
        <tbody>{sale.items.map((it, i) => (<tr key={i}><td>{it.name}</td><td className="text-center">{it.qty}</td><td className="text-right">{fmt(it.price * it.qty)}</td></tr>))}</tbody>
      </table>
      <hr className="border-dashed my-1" />
      <div className="text-[10px]">
        <div className="flex justify-between"><span>Subtotal</span><span>{fmt(sale.subtotal)}</span></div>
        {sale.extraCharges.map((e, i) => (<div key={i} className="flex justify-between"><span>{e.label}</span><span>+{fmt(e.amount)}</span></div>))}
        {sale.discount > 0 && <div className="flex justify-between"><span>Discount</span><span>-{fmt(sale.discount)}</span></div>}
        {sale.taxAmount > 0 && <div className="flex justify-between"><span>Tax ({sale.taxPct}%)</span><span>+{fmt(sale.taxAmount)}</span></div>}
        <div className="flex justify-between border-y-2 border-black my-1 py-1 text-[11.5px]"><span>TOTAL</span><span>{fmt(sale.total)}</span></div>
        <div className="flex justify-between"><span>Received</span><span>{fmt(sale.received)}</span></div>
        <div className="flex justify-between"><span>Change</span><span>{fmt(sale.change)}</span></div>
        {sale.balance > 0 && <div className="flex justify-between border-2 border-black p-1 mt-1"><span>BALANCE DUE</span><span>{fmt(sale.balance)}</span></div>}
      </div>
      <hr className="border-dashed my-1" />
      <div className="text-center text-[9px]">Thank you! Get well soon</div>
    </div>
  );
}

// ================================================================
// PRODUCTS
// ================================================================
function Products({ products, setProducts, groups, aiRules, showToast }: any) {
  const [form, setForm] = useState({ name: "", barcode: "", price: 0, cost: 0, qty: 0, expiry: "", group: "", batch: "" });
  const [search, setSearch] = useState("");
  const [editId, setEditId] = useState("");

  const aiDetect = (name: string) => {
    const n = (name || "").toLowerCase();
    let best = "Uncategorized", score = 0;
    for (const [g, kws] of Object.entries(aiRules)) {
      for (const kw of kws as string[]) {
        if (n.includes(kw.toLowerCase()) && kw.length > score) { score = kw.length; best = g; }
      }
    }
    return best;
  };

  const save = () => {
    if (!form.name.trim() || form.price <= 0) { showToast("Name aur price zaroori", "err"); return; }
    if (editId) {
      setProducts(products.map((p: Product) => p.id === editId ? { ...p, ...form, group: form.group || aiDetect(form.name) } : p));
      showToast("Updated");
    } else {
      setProducts([...products, { id: uid(), ...form, group: form.group || aiDetect(form.name), groupManual: !!form.group, image: null }]);
      showToast("Added");
    }
    setForm({ name: "", barcode: "", price: 0, cost: 0, qty: 0, expiry: "", group: "", batch: "" });
    setEditId("");
  };

  const edit = (p: Product) => {
    setForm({ name: p.name, barcode: p.barcode, price: p.price, cost: p.cost, qty: p.qty, expiry: p.expiry, group: p.group, batch: p.batch });
    setEditId(p.id);
  };

  const del = (id: string) => { if (!confirm("Delete?")) return; setProducts(products.filter((p: Product) => p.id !== id)); showToast("Deleted"); };

  const importExcel = (e: any) => {
    const f = e.target.files?.[0];
    if (!f) return;
    const r = new FileReader();
    r.onload = (ev: any) => {
      try {
        const wb = XLSX.read(ev.target.result, { type: "array" });
        const rows: any[] = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]);
        const added: Product[] = [];
        rows.forEach((row: any) => {
          const name = (row.Name || row.name || "").toString().trim();
          const price = parseFloat(row.Price || row.price) || 0;
          if (!name || price <= 0) return;
          added.push({ id: uid(), name, price, barcode: (row.Barcode || "").toString(), cost: parseFloat(row.Cost || 0) || 0, qty: parseInt(row.Stock || 0) || 0, expiry: (row.Expiry || "").toString(), group: (row.Group || "").toString() || aiDetect(name), groupManual: false, batch: (row.Batch || "").toString(), image: null });
        });
        setProducts([...products, ...added]);
        showToast(`✅ ${added.length} products imported`);
      } catch (err: any) { showToast("Import error: " + err.message, "err"); }
    };
    r.readAsArrayBuffer(f);
  };

  const exportExcel = () => {
    const rows = products.map((p: Product) => ({ Name: p.name, Barcode: p.barcode, Group: p.group, Price: p.price, Cost: p.cost, Stock: p.qty, Expiry: p.expiry, Batch: p.batch }));
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Products");
    XLSX.writeFile(wb, `products_${today()}.xlsx`);
  };

  const filtered = products.filter((p: Product) => !search || p.name.toLowerCase().includes(search.toLowerCase()) || (p.barcode || "").includes(search));

  return (
    <>
      <div className="bg-white rounded-lg p-3 mb-2 shadow-sm border">
        <h3 className="text-[13px] font-black text-[#0a6e4f] border-b border-green-100 pb-1 mb-2">➕ Add / Edit Product</h3>
        <div className="grid grid-cols-2 md:grid-cols-6 gap-1.5">
          {[
            { k: "name", label: "Name *", type: "text", span: "md:col-span-2" },
            { k: "barcode", label: "Barcode", type: "text" },
            { k: "price", label: "Price *", type: "number" },
            { k: "cost", label: "Cost", type: "number" },
            { k: "qty", label: "Stock", type: "number" },
            { k: "expiry", label: "Expiry", type: "date" },
            { k: "group", label: "Group", type: "text" },
            { k: "batch", label: "Batch No", type: "text" },
          ].map((f) => (
            <div key={f.k} className={`flex flex-col ${f.span || ""}`}>
              <label className="text-[10.5px] font-bold text-gray-500">{f.label}</label>
              <input type={f.type} value={(form as any)[f.k]} onChange={(e) => setForm({ ...form, [f.k]: f.type === "number" ? Number(e.target.value) || 0 : e.target.value })} className="px-1.5 py-1 border rounded text-xs font-semibold" />
            </div>
          ))}
        </div>
        <div className="flex gap-2 mt-2">
          <button onClick={save} className="bg-[#0a6e4f] text-white px-3 py-1.5 rounded text-xs font-black">💾 Save</button>
          <button onClick={() => { setForm({ name: "", barcode: "", price: 0, cost: 0, qty: 0, expiry: "", group: "", batch: "" }); setEditId(""); }} className="bg-red-700 text-white px-3 py-1.5 rounded text-xs font-black">✖</button>
        </div>
      </div>

      <div className="bg-white rounded-lg p-3 shadow-sm border">
        <div className="flex justify-between items-center mb-2">
          <h3 className="text-[13px] font-black text-[#0a6e4f]">📦 Products ({filtered.length})</h3>
          <div className="flex gap-1">
            <label className="bg-blue-700 text-white px-2 py-1 rounded text-[10px] font-black cursor-pointer">📥 Import<input type="file" accept=".xlsx,.xls" className="hidden" onChange={importExcel} /></label>
            <button onClick={exportExcel} className="bg-blue-700 text-white px-2 py-1 rounded text-[10px] font-black">📤 Export</button>
          </div>
        </div>
        <input value={search} onChange={(e) => setSearch(e.target.value)} placeholder="🔍 Search..." className="w-full px-2 py-1 border rounded text-xs mb-2 font-semibold" />
        <div className="overflow-auto max-h-[calc(100vh-400px)]">
          <table className="w-full text-xs">
            <thead><tr className="bg-green-50 text-[#0a6e4f] text-[10px] uppercase font-black"><th className="p-1 text-left">Name</th><th className="p-1 text-left">Barcode</th><th className="p-1 text-left">Group</th><th className="p-1 text-left">Price</th><th className="p-1 text-left">Stock</th><th className="p-1 text-left">Expiry</th><th className="p-1 text-left">Actions</th></tr></thead>
            <tbody>
              {filtered.map((p: Product) => {
                const d = daysUntil(p.expiry);
                const exp = p.expiry ? (d! < 0 ? <span className="text-[9px] bg-red-100 text-red-700 px-1.5 py-0.5 rounded font-black">Expired</span> : d! <= 90 ? <span className="text-[9px] bg-yellow-100 text-yellow-700 px-1.5 py-0.5 rounded font-black">{d}d</span> : <span className="text-[9px] bg-green-100 text-green-700 px-1.5 py-0.5 rounded font-black">{p.expiry}</span>) : "—";
                return (
                  <tr key={p.id} className="border-b hover:bg-green-50">
                    <td className="p-1 font-bold">{p.name}</td><td className="p-1">{p.barcode || "—"}</td>
                    <td className="p-1"><span className="text-[9px] bg-blue-100 text-blue-800 px-1.5 py-0.5 rounded font-black">{p.group}</span></td>
                    <td className="p-1">{fmt(p.price)}</td>
                    <td className="p-1"><span className={`text-[9px] px-1.5 py-0.5 rounded font-black ${p.qty <= 0 ? "bg-red-100 text-red-700" : p.qty < 10 ? "bg-yellow-100 text-yellow-700" : "bg-green-100 text-green-700"}`}>{p.qty}</span></td>
                    <td className="p-1">{exp}</td>
                    <td className="p-1 flex gap-1">
                      <button onClick={() => edit(p)} className="bg-[#0a6e4f] text-white px-1.5 py-0.5 rounded text-[10px] font-black">✏️</button>
                      <button onClick={() => del(p.id)} className="bg-red-700 text-white px-1.5 py-0.5 rounded text-[10px] font-black">🗑️</button>
                    </td>
                  </tr>
                );
              })}
              {filtered.length === 0 && <tr><td colSpan={7} className="p-4 text-center text-gray-400">No products</td></tr>}
            </tbody>
          </table>
        </div>
      </div>
    </>
  );
}

// ================================================================
// PURCHASES
// ================================================================
function Purchases({ products, setProducts, suppliers, purchases, setPurchases, showToast }: any) {
  const [supId, setSupId] = useState("");
  const [invoice, setInvoice] = useState("");
  const [date, setDate] = useState(today());
  const [paid, setPaid] = useState(0);
  const [items, setItems] = useState<PurchaseItem[]>([]);
  const [prodId, setProdId] = useState("");
  const [qty, setQty] = useState(1);
  const [cost, setCost] = useState(0);
  const [expiry, setExpiry] = useState("");

  const addItem = () => {
    const p = products.find((x: Product) => x.id === prodId);
    if (!p) return showToast("Select product", "err");
    if (qty <= 0 || cost <= 0) return showToast("Qty and cost required", "err");
    setItems([...items, { productId: prodId, name: p.name, qty, cost, expiry }]);
    setQty(1); setCost(0); setExpiry("");
  };

  const total = items.reduce((s, x) => s + x.qty * x.cost, 0);

  const save = () => {
    if (!items.length) return showToast("No items", "err");
    if (!supId) return showToast("Select supplier", "err");
    const sup = suppliers.find((s: Supplier) => s.id === supId);
    const purchase: Purchase = { id: uid(), date, supplierId: supId, supplierName: sup.name, invoice, items, total, paid, balance: Math.max(0, total - paid) };
    setProducts(products.map((p: Product) => {
      const it = items.find((i) => i.productId === p.id);
      return it ? { ...p, qty: (p.qty || 0) + it.qty, cost: it.cost, expiry: it.expiry || p.expiry } : p;
    }));
    setPurchases([...purchases, purchase]);
    setItems([]); setInvoice(""); setPaid(0);
    showToast("✅ Purchase saved");
  };

  return (
    <>
      <div className="bg-white rounded-lg p-3 mb-2 shadow-sm border">
        <h3 className="text-[13px] font-black text-[#0a6e4f] border-b pb-1 mb-2">🛒 New Purchase Entry</h3>
        <div className="grid grid-cols-2 md:grid-cols-4 gap-1.5 mb-2">
          <select value={supId} onChange={(e) => setSupId(e.target.value)} className="px-1.5 py-1 border rounded text-xs"><option value="">-- Supplier --</option>{suppliers.map((s: Supplier) => <option key={s.id} value={s.id}>{s.name}</option>)}</select>
          <input value={invoice} onChange={(e) => setInvoice(e.target.value)} placeholder="Invoice #" className="px-1.5 py-1 border rounded text-xs" />
          <input type="date" value={date} onChange={(e) => setDate(e.target.value)} className="px-1.5 py-1 border rounded text-xs" />
          <input type="number" value={paid || ""} onChange={(e) => setPaid(Number(e.target.value) || 0)} placeholder="Paid" className="px-1.5 py-1 border rounded text-xs" />
        </div>
        <div className="grid grid-cols-2 md:grid-cols-5 gap-1.5">
          <select value={prodId} onChange={(e) => setProdId(e.target.value)} className="px-1.5 py-1 border rounded text-xs col-span-2"><option value="">-- Product --</option>{products.map((p: Product) => <option key={p.id} value={p.id}>{p.name} (stock {p.qty})</option>)}</select>
          <input type="number" value={qty} onChange={(e) => setQty(Number(e.target.value) || 1)} placeholder="Qty" className="px-1.5 py-1 border rounded text-xs" />
          <input type="number" value={cost || ""} onChange={(e) => setCost(Number(e.target.value) || 0)} placeholder="Cost" className="px-1.5 py-1 border rounded text-xs" />
          <input type="date" value={expiry} onChange={(e) => setExpiry(e.target.value)} className="px-1.5 py-1 border rounded text-xs" />
          <button onClick={addItem} className="bg-blue-700 text-white rounded text-xs font-black">➕ Add</button>
        </div>
        <div className="overflow-auto mt-2">
          <table className="w-full text-xs">
            <thead><tr className="bg-green-50 text-[#0a6e4f] text-[10px] uppercase font-black"><th className="p-1 text-left">#</th><th className="p-1 text-left">Product</th><th className="p-1">Qty</th><th className="p-1">Cost</th><th className="p-1">Total</th><th></th></tr></thead>
            <tbody>
              {items.map((it: any, i: number) => (
                <tr key={i} className="border-b"><td className="p-1">{i + 1}</td><td className="p-1">{it.name}</td><td className="p-1 text-center">{it.qty}</td><td className="p-1 text-center">{fmt(it.cost)}</td><td className="p-1 text-center">{fmt(it.qty * it.cost)}</td><td className="p-1"><button onClick={() => setItems(items.filter((_, idx) => idx !== i))} className="bg-red-700 text-white px-1.5 rounded text-[10px]">✖</button></td></tr>
              ))}
              {items.length === 0 && <tr><td colSpan={6} className="text-center text-gray-400 p-2">No items</td></tr>}
            </tbody>
          </table>
        </div>
        <div className="text-right mt-2">
          <div className="font-black text-sm">Total: {fmt(total)}</div>
          <button onClick={save} className="bg-[#0a6e4f] text-white px-3 py-1.5 rounded text-xs font-black mt-1">💾 Save Purchase</button>
        </div>
      </div>

      <div className="bg-white rounded-lg p-3 shadow-sm border">
        <h3 className="text-[13px] font-black text-[#0a6e4f] border-b pb-1 mb-2">📜 Purchase History</h3>
        <div className="overflow-auto max-h-72">
          <table className="w-full text-xs">
            <thead><tr className="bg-green-50 text-[#0a6e4f] text-[10px] uppercase font-black"><th className="p-1 text-left">Date</th><th className="p-1 text-left">Supplier</th><th className="p-1 text-left">Invoice</th><th className="p-1">Total</th><th className="p-1">Paid</th><th className="p-1">Balance</th></tr></thead>
            <tbody>
              {purchases.slice().reverse().map((p: Purchase) => (
                <tr key={p.id} className="border-b"><td className="p-1">{p.date}</td><td className="p-1">{p.supplierName}</td><td className="p-1">{p.invoice || "—"}</td><td className="p-1 text-right">{fmt(p.total)}</td><td className="p-1 text-right">{fmt(p.paid)}</td><td className="p-1 text-right text-red-700 font-black">{p.balance > 0 ? fmt(p.balance) : "—"}</td></tr>
              ))}
              {purchases.length === 0 && <tr><td colSpan={6} className="text-center text-gray-400 p-2">No purchases</td></tr>}
            </tbody>
          </table>
        </div>
      </div>
    </>
  );
}

// ================================================================
// SUPPLIERS
// ================================================================
function Suppliers({ suppliers, setSuppliers, purchases, showToast }: any) {
  const [name, setName] = useState("");
  const [phone, setPhone] = useState("");
  const [address, setAddress] = useState("");

  const add = () => {
    if (!name.trim()) return showToast("Name required", "err");
    setSuppliers([...suppliers, { id: uid(), name, phone, address }]);
    setName(""); setPhone(""); setAddress("");
    showToast("Added");
  };

  const map: Record<string, { total: number; paid: number }> = {};
  purchases.forEach((p: Purchase) => {
    if (!map[p.supplierId]) map[p.supplierId] = { total: 0, paid: 0 };
    map[p.supplierId].total += p.total;
    map[p.supplierId].paid += p.paid;
  });

  return (
    <>
      <div className="bg-white rounded-lg p-3 mb-2 shadow-sm border">
        <h3 className="text-[13px] font-black text-[#0a6e4f] border-b pb-1 mb-2">🏭 Add Supplier</h3>
        <div className="grid grid-cols-2 md:grid-cols-4 gap-1.5">
          <input value={name} onChange={(e) => setName(e.target.value)} placeholder="Name *" className="px-1.5 py-1 border rounded text-xs" />
          <input value={phone} onChange={(e) => setPhone(e.target.value)} placeholder="Phone" className="px-1.5 py-1 border rounded text-xs" />
          <input value={address} onChange={(e) => setAddress(e.target.value)} placeholder="Address" className="px-1.5 py-1 border rounded text-xs" />
          <button onClick={add} className="bg-[#0a6e4f] text-white rounded text-xs font-black">➕ Add</button>
        </div>
      </div>
      <div className="bg-white rounded-lg p-3 shadow-sm border">
        <h3 className="text-[13px] font-black text-[#0a6e4f] border-b pb-1 mb-2">Suppliers List</h3>
        <table className="w-full text-xs">
          <thead><tr className="bg-green-50 text-[#0a6e4f] text-[10px] uppercase font-black"><th className="p-1 text-left">Name</th><th className="p-1 text-left">Phone</th><th className="p-1">Total</th><th className="p-1">Paid</th><th className="p-1">Balance</th><th></th></tr></thead>
          <tbody>
            {suppliers.map((s: Supplier) => {
              const m = map[s.id] || { total: 0, paid: 0 };
              return (
                <tr key={s.id} className="border-b"><td className="p-1 font-bold">{s.name}</td><td className="p-1">{s.phone || "—"}</td><td className="p-1 text-right">{fmt(m.total)}</td><td className="p-1 text-right">{fmt(m.paid)}</td><td className="p-1 text-right">{fmt(m.total - m.paid)}</td><td className="p-1"><button onClick={() => { if (confirm("Delete?")) setSuppliers(suppliers.filter((x: Supplier) => x.id !== s.id)); }} className="bg-red-700 text-white px-1.5 rounded text-[10px]">🗑️</button></td></tr>
              );
            })}
            {suppliers.length === 0 && <tr><td colSpan={6} className="text-center text-gray-400 p-2">No suppliers</td></tr>}
          </tbody>
        </table>
      </div>
    </>
  );
}

// ================================================================
// SALES HISTORY
// ================================================================
function SalesHistory({ sales, settings, showToast }: any) {
  const [from, setFrom] = useState("");
  const [to, setTo] = useState("");
  const [viewing, setViewing] = useState<Sale | null>(null);

  let list = sales.slice().reverse();
  if (from) list = list.filter((s: Sale) => s.date.slice(0, 10) >= from);
  if (to) list = list.filter((s: Sale) => s.date.slice(0, 10) <= to);

  const exportExcel = () => {
    const rows = list.map((s: Sale) => ({ Receipt: s.receiptNo, Date: new Date(s.date).toLocaleString(), Customer: s.customer, Total: s.total, Received: s.received, Balance: s.balance, Status: s.status }));
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Sales");
    XLSX.writeFile(wb, `sales_${today()}.xlsx`);
  };

  return (
    <>
      <div className="bg-white rounded-lg p-3 shadow-sm border">
        <div className="grid grid-cols-2 md:grid-cols-4 gap-1.5 mb-2">
          <input type="date" value={from} onChange={(e) => setFrom(e.target.value)} className="px-1.5 py-1 border rounded text-xs" />
          <input type="date" value={to} onChange={(e) => setTo(e.target.value)} className="px-1.5 py-1 border rounded text-xs" />
          <button onClick={exportExcel} className="bg-blue-700 text-white px-2 py-1 rounded text-xs font-black">📥 Excel</button>
        </div>
        <div className="overflow-auto max-h-[calc(100vh-230px)]">
          <table className="w-full text-xs">
            <thead><tr className="bg-green-50 text-[#0a6e4f] text-[10px] uppercase font-black"><th className="p-1 text-left">Receipt</th><th className="p-1 text-left">Date</th><th className="p-1 text-left">Customer</th><th className="p-1">Total</th><th className="p-1">Received</th><th className="p-1">Balance</th><th className="p-1">Status</th><th className="p-1"></th></tr></thead>
            <tbody>
              {list.map((s: Sale) => (
                <tr key={s.id} className="border-b hover:bg-green-50">
                  <td className="p-1 font-bold">{s.receiptNo}</td><td className="p-1">{new Date(s.date).toLocaleString("en-GB", { day: "2-digit", month: "short", hour: "2-digit", minute: "2-digit" })}</td><td className="p-1">{s.customer}</td><td className="p-1 text-right">{fmt(s.total)}</td><td className="p-1 text-right">{fmt(s.received)}</td><td className="p-1 text-right text-red-700">{s.balance > 0 ? fmt(s.balance) : "—"}</td>
                  <td className="p-1"><span className={`text-[9px] px-1.5 py-0.5 rounded font-black ${s.status === "paid" ? "bg-green-100 text-green-700" : "bg-yellow-100 text-yellow-700"}`}>{s.status}</span></td>
                  <td className="p-1"><button onClick={() => setViewing(s)} className="bg-blue-700 text-white px-1.5 rounded text-[10px]">👁️</button></td>
                </tr>
              ))}
              {list.length === 0 && <tr><td colSpan={8} className="text-center text-gray-400 p-2">No sales</td></tr>}
            </tbody>
          </table>
        </div>
      </div>
      {viewing && (
        <div className="fixed inset-0 bg-black/60 flex items-center justify-center z-50 p-3" onClick={() => setViewing(null)}>
          <div className="bg-white rounded-lg p-3 max-w-sm w-full max-h-[92vh] overflow-auto" onClick={(e) => e.stopPropagation()}>
            <div className="flex justify-end mb-2"><button onClick={() => setViewing(null)} className="bg-red-700 text-white px-2 py-1 rounded text-[10px] font-black">✖</button></div>
            <Receipt sale={viewing} settings={settings} />
          </div>
        </div>
      )}
    </>
  );
}

// ================================================================
// RETURNS
// ================================================================
function Returns({ sales, products, setProducts, returns, setReturns, showToast }: any) {
  const [receipt, setReceipt] = useState("");
  const [sale, setSale] = useState<Sale | null>(null);
  const [items, setItems] = useState<any[]>([]);

  const load = () => {
    const s = sales.find((x: Sale) => x.receiptNo === receipt.trim());
    if (!s) return showToast("Receipt not found", "err");
    setSale(s);
    setItems(s.items.map((it: any) => ({ ...it, returnQty: 0, soldQty: it.qty })));
  };

  const total = items.reduce((s, i) => s + i.price * i.returnQty, 0);

  const process = () => {
    if (!sale) return;
    const toReturn = items.filter((i) => i.returnQty > 0);
    if (!toReturn.length) return showToast("No items to return", "err");
    if (!confirm(`Refund ${fmt(total)}?`)) return;
    setProducts(products.map((p: Product) => {
      const it = toReturn.find((i) => i.productId === p.id);
      return it ? { ...p, qty: (p.qty || 0) + it.returnQty } : p;
    }));
    setReturns([...returns, { id: uid(), date: new Date().toISOString(), receiptNo: sale.receiptNo, customer: sale.customer, items: toReturn, refund: total }]);
    setReceipt(""); setSale(null); setItems([]);
    showToast("✅ Return processed");
  };

  return (
    <>
      <div className="bg-white rounded-lg p-3 mb-2 shadow-sm border">
        <h3 className="text-[13px] font-black text-[#0a6e4f] border-b pb-1 mb-2">↩️ Process Return</h3>
        <div className="flex gap-1.5 mb-2">
          <input value={receipt} onChange={(e) => setReceipt(e.target.value)} placeholder="XYZ-1001" className="flex-1 px-1.5 py-1 border rounded text-xs" />
          <button onClick={load} className="bg-blue-700 text-white px-3 rounded text-xs font-black">🔍 Load</button>
        </div>
        {sale && (
          <>
            <div className="text-[11px] font-bold mb-2">✅ {sale.receiptNo} - {sale.customer} - {fmt(sale.total)}</div>
            <table className="w-full text-xs mb-2">
              <thead><tr className="bg-green-50 text-[#0a6e4f] text-[10px] uppercase font-black"><th className="p-1 text-left">Product</th><th className="p-1">Sold</th><th className="p-1">Return</th><th className="p-1">Price</th></tr></thead>
              <tbody>
                {items.map((it: any, i: number) => (
                  <tr key={i} className="border-b">
                    <td className="p-1">{it.name}</td><td className="p-1 text-center">{it.soldQty}</td>
                    <td className="p-1 text-center"><input type="number" min={0} max={it.soldQty} value={it.returnQty || ""} onChange={(e) => { const v = Math.max(0, Math.min(it.soldQty, Number(e.target.value) || 0)); setItems(items.map((x, idx) => idx === i ? { ...x, returnQty: v } : x)); }} className="w-12 px-1 border rounded text-xs" /></td>
                    <td className="p-1 text-center">{fmt(it.price)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
            <div className="text-right">
              <div className="font-black text-sm">Refund: {fmt(total)}</div>
              <button onClick={process} className="bg-red-700 text-white px-3 py-1.5 rounded text-xs font-black mt-1">↩️ Process</button>
            </div>
          </>
        )}
      </div>
      <div className="bg-white rounded-lg p-3 shadow-sm border">
        <h3 className="text-[13px] font-black text-[#0a6e4f] border-b pb-1 mb-2">📋 Return History</h3>
        <table className="w-full text-xs">
          <thead><tr className="bg-green-50 text-[#0a6e4f] text-[10px] uppercase font-black"><th className="p-1 text-left">Date</th><th className="p-1 text-left">Receipt</th><th className="p-1 text-left">Customer</th><th className="p-1">Refund</th></tr></thead>
          <tbody>
            {returns.slice().reverse().map((r: ReturnRecord) => (
              <tr key={r.id} className="border-b"><td className="p-1">{new Date(r.date).toLocaleDateString()}</td><td className="p-1">{r.receiptNo}</td><td className="p-1">{r.customer}</td><td className="p-1 text-right">{fmt(r.refund)}</td></tr>
            ))}
            {returns.length === 0 && <tr><td colSpan={4} className="text-center text-gray-400 p-2">No returns</td></tr>}
          </tbody>
        </table>
      </div>
    </>
  );
}

// ================================================================
// CUSTOMERS
// ================================================================
function Customers({ sales, arrearsPay, settings, showToast }: any) {
  const [search, setSearch] = useState("");
  const map: Record<string, any> = {};
  sales.forEach((s: Sale) => {
    if (s.customer !== "Walk-in Customer") {
      const k = s.customer.toLowerCase();
      if (!map[k]) map[k] = { name: s.customer, phone: s.phone, billed: 0, paid: 0 };
      map[k].billed += s.total;
      map[k].paid += Math.min(s.received, s.total);
    }
  });
  const arr: Record<string, number> = {};
  arrearsPay.forEach((a: ArrearsPayment) => { arr[a.customer.toLowerCase()] = (arr[a.customer.toLowerCase()] || 0) + a.amount; });
  const list = Object.values(map).filter((c: any) => !search || c.name.toLowerCase().includes(search.toLowerCase()));

  return (
    <div className="bg-white rounded-lg p-3 shadow-sm border">
      <input value={search} onChange={(e) => setSearch(e.target.value)} placeholder="🔍 Search customer..." className="w-full px-2 py-1 border rounded text-xs mb-2" />
      <table className="w-full text-xs">
        <thead><tr className="bg-green-50 text-[#0a6e4f] text-[10px] uppercase font-black"><th className="p-1 text-left">Name</th><th className="p-1 text-left">Phone</th><th className="p-1">Billed</th><th className="p-1">Paid</th><th className="p-1">Arrears</th></tr></thead>
        <tbody>
          {list.map((c: any) => {
            const paidExtra = arr[c.name.toLowerCase()] || 0;
            const arrAmt = Math.max(0, c.billed - c.paid - paidExtra);
            return (
              <tr key={c.name} className="border-b">
                <td className="p-1 font-bold">{c.name}</td><td className="p-1">{c.phone || "—"}</td><td className="p-1 text-right">{fmt(c.billed)}</td><td className="p-1 text-right">{fmt(c.paid + paidExtra)}</td>
                <td className="p-1 text-right">{arrAmt > 0 ? <b className="text-red-700">{fmt(arrAmt)}</b> : <span className="text-[9px] bg-green-100 text-green-700 px-1.5 rounded font-black">Clear</span>}</td>
              </tr>
            );
          })}
          {list.length === 0 && <tr><td colSpan={5} className="text-center text-gray-400 p-2">No customers</td></tr>}
        </tbody>
      </table>
    </div>
  );
}

// ================================================================
// ARREARS
// ================================================================
function Arrears({ sales, arrearsPay, setArrearsPay, showToast }: any) {
  const [cust, setCust] = useState("");
  const [amount, setAmount] = useState(0);
  const [note, setNote] = useState("");

  const map: Record<string, any> = {};
  sales.forEach((s: Sale) => {
    if (s.customer !== "Walk-in Customer") {
      const k = s.customer.toLowerCase();
      if (!map[k]) map[k] = { name: s.customer, billed: 0, paid: 0 };
      map[k].billed += s.total;
      map[k].paid += Math.min(s.received, s.total);
    }
  });
  const arr: Record<string, number> = {};
  arrearsPay.forEach((a: ArrearsPayment) => { arr[a.customer.toLowerCase()] = (arr[a.customer.toLowerCase()] || 0) + a.amount; });
  const list = Object.values(map).filter((c: any) => c.billed - c.paid - (arr[c.name.toLowerCase()] || 0) > 0);

  const receive = () => {
    if (!cust || amount <= 0) return showToast("Select customer and amount", "err");
    setArrearsPay([...arrearsPay, { id: uid(), date: new Date().toISOString(), customer: cust, amount, note }]);
    setAmount(0); setNote(""); setCust("");
    showToast(`✅ Received ${fmt(amount)}`);
  };

  return (
    <>
      <div className="bg-white rounded-lg p-3 mb-2 shadow-sm border">
        <h3 className="text-[13px] font-black text-[#0a6e4f] border-b pb-1 mb-2">💰 Receive Arrears</h3>
        <div className="grid grid-cols-2 md:grid-cols-4 gap-1.5">
          <select value={cust} onChange={(e) => setCust(e.target.value)} className="px-1.5 py-1 border rounded text-xs"><option value="">-- Select --</option>{list.map((c: any) => <option key={c.name} value={c.name}>{c.name} - {fmt(c.billed - c.paid - (arr[c.name.toLowerCase()] || 0))}</option>)}</select>
          <input type="number" value={amount || ""} onChange={(e) => setAmount(Number(e.target.value) || 0)} placeholder="Amount" className="px-1.5 py-1 border rounded text-xs" />
          <input value={note} onChange={(e) => setNote(e.target.value)} placeholder="Note" className="px-1.5 py-1 border rounded text-xs" />
          <button onClick={receive} className="bg-[#0a6e4f] text-white rounded text-xs font-black">💵 Receive</button>
        </div>
      </div>
      <div className="bg-white rounded-lg p-3 shadow-sm border">
        <h3 className="text-[13px] font-black text-[#0a6e4f] border-b pb-1 mb-2">📋 Payment History</h3>
        <table className="w-full text-xs">
          <thead><tr className="bg-green-50 text-[#0a6e4f] text-[10px] uppercase font-black"><th className="p-1 text-left">Date</th><th className="p-1 text-left">Customer</th><th className="p-1">Amount</th><th className="p-1 text-left">Note</th></tr></thead>
          <tbody>
            {arrearsPay.slice().reverse().map((a: ArrearsPayment) => (
              <tr key={a.id} className="border-b"><td className="p-1">{new Date(a.date).toLocaleString()}</td><td className="p-1">{a.customer}</td><td className="p-1 text-right">{fmt(a.amount)}</td><td className="p-1">{a.note || "—"}</td></tr>
            ))}
            {arrearsPay.length === 0 && <tr><td colSpan={4} className="text-center text-gray-400 p-2">No payments</td></tr>}
          </tbody>
        </table>
      </div>
    </>
  );
}

// ================================================================
// EXPIRY
// ================================================================
function Expiry({ products }: any) {
  const [days, setDays] = useState(90);
  const list = products.filter((p: Product) => p.expiry && (daysUntil(p.expiry) ?? 999) <= days).sort((a: Product, b: Product) => new Date(a.expiry).getTime() - new Date(b.expiry).getTime());
  return (
    <div className="bg-white rounded-lg p-3 shadow-sm border">
      <div className="flex items-center gap-2 mb-2"><label className="text-xs font-bold">Within days:</label><input type="number" value={days} onChange={(e) => setDays(Number(e.target.value) || 90)} className="px-1.5 py-1 border rounded text-xs w-20" /></div>
      <table className="w-full text-xs">
        <thead><tr className="bg-green-50 text-[#0a6e4f] text-[10px] uppercase font-black"><th className="p-1 text-left">Product</th><th className="p-1 text-left">Batch</th><th className="p-1 text-left">Expiry</th><th className="p-1">Days</th><th className="p-1">Stock</th></tr></thead>
        <tbody>
          {list.map((p: Product) => {
            const d = daysUntil(p.expiry) ?? 0;
            return (<tr key={p.id} className="border-b"><td className="p-1 font-bold">{p.name}</td><td className="p-1">{p.batch || "—"}</td><td className="p-1">{p.expiry}</td><td className="p-1 text-center">{d}</td><td className="p-1 text-center">{p.qty}</td></tr>);
          })}
          {list.length === 0 && <tr><td colSpan={5} className="text-center text-gray-400 p-2">None</td></tr>}
        </tbody>
      </table>
    </div>
  );
}

// ================================================================
// LOW STOCK
// ================================================================
function LowStock({ products }: any) {
  const [th, setTh] = useState(10);
  const list = products.filter((p: Product) => (p.qty || 0) <= th).sort((a: Product, b: Product) => a.qty - b.qty);
  return (
    <div className="bg-white rounded-lg p-3 shadow-sm border">
      <div className="flex items-center gap-2 mb-2"><label className="text-xs font-bold">Threshold:</label><input type="number" value={th} onChange={(e) => setTh(Number(e.target.value) || 10)} className="px-1.5 py-1 border rounded text-xs w-20" /></div>
      <table className="w-full text-xs">
        <thead><tr className="bg-green-50 text-[#0a6e4f] text-[10px] uppercase font-black"><th className="p-1 text-left">Product</th><th className="p-1">Stock</th><th className="p-1 text-left">Group</th></tr></thead>
        <tbody>
          {list.map((p: Product) => (
            <tr key={p.id} className="border-b"><td className="p-1 font-bold">{p.name}</td><td className="p-1 text-center"><span className={`text-[9px] px-1.5 py-0.5 rounded font-black ${p.qty <= 0 ? "bg-red-100 text-red-700" : "bg-yellow-100 text-yellow-700"}`}>{p.qty}</span></td><td className="p-1">{p.group}</td></tr>
          ))}
          {list.length === 0 && <tr><td colSpan={3} className="text-center text-gray-400 p-2">All good!</td></tr>}
        </tbody>
      </table>
    </div>
  );
}

// ================================================================
// REPORTS
// ================================================================
function Reports({ sales, products, purchases, arrearsPay, showToast }: any) {
  const [type, setType] = useState("sales");
  const [from, setFrom] = useState("");
  const [to, setTo] = useState("");

  return (
    <div className="bg-white rounded-lg p-3 shadow-sm border">
      <div className="flex flex-wrap gap-1 mb-2">
        {["sales", "stock", "arrears", "purchases"].map((t) => (
          <button key={t} onClick={() => setType(t)} className={`px-2 py-1 rounded text-xs font-black ${type === t ? "bg-[#0a6e4f] text-white" : "bg-blue-100 text-blue-800"}`}>{t}</button>
        ))}
      </div>
      <div className="flex gap-2 mb-2">
        <input type="date" value={from} onChange={(e) => setFrom(e.target.value)} className="px-1.5 py-1 border rounded text-xs" />
        <input type="date" value={to} onChange={(e) => setTo(e.target.value)} className="px-1.5 py-1 border rounded text-xs" />
      </div>
      {type === "sales" && (() => {
        let list = sales.slice();
        if (from) list = list.filter((s: Sale) => s.date.slice(0, 10) >= from);
        if (to) list = list.filter((s: Sale) => s.date.slice(0, 10) <= to);
        const t = list.reduce((s: number, x: Sale) => s + x.total, 0);
        const p = list.reduce((s: number, x: Sale) => s + Math.min(x.received, x.total), 0);
        return (
          <div>
            <div className="text-xs font-bold mb-2">Count: {list.length} • Total: {fmt(t)} • Received: {fmt(p)}</div>
            <table className="w-full text-xs">
              <thead><tr className="bg-green-50 text-[#0a6e4f] text-[10px] uppercase font-black"><th className="p-1 text-left">Receipt</th><th className="p-1">Total</th><th className="p-1">Received</th></tr></thead>
              <tbody>{list.map((s: Sale) => <tr key={s.id} className="border-b"><td className="p-1">{s.receiptNo}</td><td className="p-1 text-right">{fmt(s.total)}</td><td className="p-1 text-right">{fmt(s.received)}</td></tr>)}</tbody>
            </table>
          </div>
        );
      })()}
      {type === "stock" && (
        <table className="w-full text-xs">
          <thead><tr className="bg-green-50 text-[#0a6e4f] text-[10px] uppercase font-black"><th className="p-1 text-left">Name</th><th className="p-1">Price</th><th className="p-1">Stock</th></tr></thead>
          <tbody>{products.map((p: Product) => <tr key={p.id} className="border-b"><td className="p-1">{p.name}</td><td className="p-1 text-right">{fmt(p.price)}</td><td className="p-1 text-right">{p.qty}</td></tr>)}</tbody>
        </table>
      )}
      {type === "arrears" && (() => {
        const map: Record<string, any> = {};
        sales.forEach((s: Sale) => { if (s.customer !== "Walk-in Customer") { const k = s.customer; if (!map[k]) map[k] = { name: k, billed: 0, paid: 0 }; map[k].billed += s.total; map[k].paid += Math.min(s.received, s.total); } });
        const arr: Record<string, number> = {};
        arrearsPay.forEach((a: ArrearsPayment) => { arr[a.customer] = (arr[a.customer] || 0) + a.amount; });
        const list = Object.values(map).map((c: any) => ({ ...c, paid: c.paid + (arr[c.name] || 0) })).filter((c: any) => c.billed - c.paid > 0);
        return (
          <table className="w-full text-xs">
            <thead><tr className="bg-green-50 text-[#0a6e4f] text-[10px] uppercase font-black"><th className="p-1 text-left">Name</th><th className="p-1">Billed</th><th className="p-1">Paid</th><th className="p-1">Arrears</th></tr></thead>
            <tbody>{list.map((c: any) => <tr key={c.name} className="border-b"><td className="p-1">{c.name}</td><td className="p-1 text-right">{fmt(c.billed)}</td><td className="p-1 text-right">{fmt(c.paid)}</td><td className="p-1 text-right text-red-700 font-black">{fmt(c.billed - c.paid)}</td></tr>)}</tbody>
          </table>
        );
      })()}
      {type === "purchases" && (
        <table className="w-full text-xs">
          <thead><tr className="bg-green-50 text-[#0a6e4f] text-[10px] uppercase font-black"><th className="p-1 text-left">Date</th><th className="p-1 text-left">Supplier</th><th className="p-1">Total</th><th className="p-1">Paid</th></tr></thead>
          <tbody>{purchases.map((p: Purchase) => <tr key={p.id} className="border-b"><td className="p-1">{p.date}</td><td className="p-1">{p.supplierName}</td><td className="p-1 text-right">{fmt(p.total)}</td><td className="p-1 text-right">{fmt(p.paid)}</td></tr>)}</tbody>
        </table>
      )}
    </div>
  );
}

// ================================================================
// DAILY CLOSING
// ================================================================
function DailyClosing({ sales, returns, purchases, closings, setClosings, showToast }: any) {
  const td = today();
  const todaySales = sales.filter((s: Sale) => s.date.slice(0, 10) === td);
  const cash = todaySales.reduce((s: number, x: Sale) => s + Math.min(x.received, x.total), 0);
  const rets = returns.filter((r: ReturnRecord) => r.date.slice(0, 10) === td).reduce((s: number, r: ReturnRecord) => s + r.refund, 0);
  const purs = purchases.filter((p: Purchase) => p.date === td).reduce((s: number, p: Purchase) => s + p.paid, 0);
  const net = cash - rets - purs;

  const save = () => {
    if (closings.find((c: ClosingRecord) => c.date === td) && !confirm("Already saved. Update?")) return;
    const rec: ClosingRecord = { id: uid(), date: td, salesCount: todaySales.length, cash, returns: rets, purchases: purs, net, closedAt: new Date().toISOString() };
    setClosings([...closings.filter((c: ClosingRecord) => c.date !== td), rec]);
    showToast("✅ Closing saved");
  };

  return (
    <>
      <div className="bg-white rounded-lg p-3 mb-2 shadow-sm border">
        <h3 className="text-[13px] font-black text-[#0a6e4f] border-b pb-1 mb-2">🌙 Daily Closing - {td}</h3>
        <div className="grid grid-cols-2 md:grid-cols-4 gap-2 mb-2">
          {[{ label: "Sales", v: todaySales.length }, { label: "Cash In", v: fmt(cash) }, { label: "Returns", v: fmt(rets) }, { label: "Net", v: fmt(net) }].map((s) => (
            <div key={s.label} className="bg-gradient-to-br from-[#0a6e4f] to-[#12926b] text-white p-3 rounded-lg text-center text-[11px] font-bold"><div>{s.label}</div><div className="text-lg font-black mt-1">{s.v}</div></div>
          ))}
        </div>
        <button onClick={save} className="bg-[#0a6e4f] text-white px-3 py-1.5 rounded text-xs font-black">💾 Save Closing</button>
      </div>
      <div className="bg-white rounded-lg p-3 shadow-sm border">
        <h3 className="text-[13px] font-black text-[#0a6e4f] border-b pb-1 mb-2">📋 History</h3>
        <table className="w-full text-xs">
          <thead><tr className="bg-green-50 text-[#0a6e4f] text-[10px] uppercase font-black"><th className="p-1 text-left">Date</th><th className="p-1">Sales</th><th className="p-1">Cash</th><th className="p-1">Purchases</th><th className="p-1">Net</th></tr></thead>
          <tbody>
            {closings.slice().reverse().map((c: ClosingRecord) => (
              <tr key={c.id} className="border-b"><td className="p-1">{c.date}</td><td className="p-1 text-center">{c.salesCount}</td><td className="p-1 text-right">{fmt(c.cash)}</td><td className="p-1 text-right">{fmt(c.purchases)}</td><td className="p-1 text-right font-black">{fmt(c.net)}</td></tr>
            ))}
            {closings.length === 0 && <tr><td colSpan={5} className="text-center text-gray-400 p-2">No records</td></tr>}
          </tbody>
        </table>
      </div>
    </>
  );
}

// ================================================================
// GROUPS
// ================================================================
function Groups({ groups, setGroups, products, setProducts, aiRules, showToast }: any) {
  const [name, setName] = useState("");
  const counts: Record<string, number> = {};
  products.forEach((p: Product) => { counts[p.group || "Uncategorized"] = (counts[p.group || "Uncategorized"] || 0) + 1; });
  const all = Array.from(new Set([...groups, ...Object.keys(counts)]));

  return (
    <div className="bg-white rounded-lg p-3 shadow-sm border">
      <div className="flex gap-2 mb-2">
        <input value={name} onChange={(e) => setName(e.target.value)} placeholder="New Group" className="flex-1 px-2 py-1 border rounded text-xs" />
        <button onClick={() => { if (!name.trim() || groups.includes(name)) return showToast("Invalid/exists", "err"); setGroups([...groups, name]); setName(""); showToast("Added"); }} className="bg-[#0a6e4f] text-white px-3 rounded text-xs font-black">➕</button>
      </div>
      <div className="flex flex-wrap gap-1">
        {all.map((g) => (
          <div key={g} className="bg-green-50 px-2 py-1 rounded text-xs font-bold flex items-center gap-1">
            <b>{g}</b><span className="bg-green-200 text-green-800 px-1 rounded text-[9px]">{counts[g] || 0}</span>
            <button onClick={() => { if (confirm("Delete?")) { setGroups(groups.filter((x: string) => x !== g)); setProducts(products.map((p: Product) => p.group === g ? { ...p, group: "Uncategorized" } : p)); } }} className="text-red-700 text-[10px]">🗑️</button>
          </div>
        ))}
      </div>
    </div>
  );
}

// ================================================================
// USERS
// ================================================================
function Users({ users, setUsers, showToast }: any) {
  const [u, setU] = useState("");
  const [p, setP] = useState("");
  const [r, setR] = useState("owner");
  return (
    <>
      <div className="bg-white rounded-lg p-3 mb-2 shadow-sm border">
        <h3 className="text-[13px] font-black text-[#0a6e4f] border-b pb-1 mb-2">🔐 Add User</h3>
        <div className="grid grid-cols-2 md:grid-cols-4 gap-1.5">
          <input value={u} onChange={(e) => setU(e.target.value)} placeholder="Username" className="px-1.5 py-1 border rounded text-xs" />
          <input type="password" value={p} onChange={(e) => setP(e.target.value)} placeholder="Password" className="px-1.5 py-1 border rounded text-xs" />
          <select value={r} onChange={(e) => setR(e.target.value)} className="px-1.5 py-1 border rounded text-xs"><option value="owner">Owner</option><option value="manager">Manager</option><option value="cashier">Cashier</option></select>
          <button onClick={() => { if (!u.trim() || !p) return showToast("Required", "err"); if (users.find((x: UserRec) => x.username === u)) return showToast("Exists", "err"); setUsers([...users, { username: u, password: p, role: r }]); setU(""); setP(""); showToast("Added"); }} className="bg-[#0a6e4f] text-white rounded text-xs font-black">➕ Add</button>
        </div>
      </div>
      <div className="bg-white rounded-lg p-3 shadow-sm border">
        <table className="w-full text-xs">
          <thead><tr className="bg-green-50 text-[#0a6e4f] text-[10px] uppercase font-black"><th className="p-1 text-left">Username</th><th className="p-1 text-left">Role</th><th></th></tr></thead>
          <tbody>{users.map((u: UserRec) => <tr key={u.username} className="border-b"><td className="p-1">{u.username}</td><td className="p-1"><span className="text-[9px] bg-blue-100 text-blue-800 px-1.5 py-0.5 rounded font-black">{u.role}</span></td><td className="p-1"><button onClick={() => { if (u.username === "admin") return showToast("Cannot delete admin", "err"); if (confirm("Delete?")) setUsers(users.filter((x: UserRec) => x.username !== u.username)); }} className="bg-red-700 text-white px-1.5 rounded text-[10px]">🗑️</button></td></tr>)}</tbody>
        </table>
      </div>
    </>
  );
}

// ================================================================
// BACKUP
// ================================================================
function Backup({ data, setData, showToast }: any) {
  const exportBackup = () => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(data.products.map((p: Product) => ({ Name: p.name, Price: p.price, Stock: p.qty }))), "Products");
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(data.sales.map((s: Sale) => ({ Receipt: s.receiptNo, Total: s.total }))), "Sales");
    XLSX.writeFile(wb, `backup_${today()}.xlsx`);
    showToast("Downloaded");
  };

  const restore = (e: any) => {
    const f = e.target.files?.[0];
    if (!f) return;
    const r = new FileReader();
    r.onload = (ev: any) => {
      try {
        const d = JSON.parse(ev.target.result);
        if (d.products) setData.setProducts(d.products);
        if (d.sales) setData.setSales(d.sales);
        if (d.purchases) setData.setPurchases(d.purchases);
        if (d.returns) setData.setReturns(d.returns);
        if (d.suppliers) setData.setSuppliers(d.suppliers);
        if (d.arrears_payments) setData.setArrearsPay(d.arrears_payments);
        showToast("✅ Restored");
      } catch { showToast("Invalid JSON", "err"); }
    };
    r.readAsText(f);
  };

  return (
    <div className="bg-white rounded-lg p-3 shadow-sm border">
      <button onClick={exportBackup} className="bg-[#0a6e4f] text-white px-3 py-1.5 rounded text-xs font-black mb-2">📥 Full Backup (Excel)</button>
      <div className="bg-yellow-50 text-yellow-800 p-2 rounded text-[11px] font-bold mb-2">⚠️ Browser data clear karne se pehle backup lein</div>
      <label className="block">
        <span className="text-xs font-bold">Restore JSON:</span>
        <input type="file" accept=".json" onChange={restore} className="block mt-1 text-xs" />
      </label>
    </div>
  );
}

// ================================================================
// SETTINGS
// ================================================================
function SettingsPage({ settings, setSettings, showToast }: any) {
  const [form, setForm] = useState(settings);
  return (
    <div className="bg-white rounded-lg p-3 shadow-sm border">
      <h3 className="text-[13px] font-black text-[#0a6e4f] border-b pb-1 mb-2">🏪 Store Settings</h3>
      <div className="grid grid-cols-2 md:grid-cols-4 gap-1.5 mb-2">
        <input value={form.storeName} onChange={(e) => setForm({ ...form, storeName: e.target.value })} placeholder="Store Name" className="px-1.5 py-1 border rounded text-xs col-span-2" />
        <input value={form.address} onChange={(e) => setForm({ ...form, address: e.target.value })} placeholder="Address" className="px-1.5 py-1 border rounded text-xs col-span-2" />
        <input value={form.phone} onChange={(e) => setForm({ ...form, phone: e.target.value })} placeholder="Phone" className="px-1.5 py-1 border rounded text-xs" />
        <select value={form.receiptSize} onChange={(e) => setForm({ ...form, receiptSize: e.target.value })} className="px-1.5 py-1 border rounded text-xs">
          <option value="58">58mm</option><option value="80">80mm</option><option value="A4">A4</option>
        </select>
      </div>
      <button onClick={() => { setSettings(form); showToast("Saved"); }} className="bg-[#0a6e4f] text-white px-3 py-1.5 rounded text-xs font-black">💾 Save</button>
    </div>
  );
}
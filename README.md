<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Branch Confirmation & Forex Reconciliation ERP v10.0 Executive</title>
  <!-- Tailwind CSS CDN -->
  <script src="https://cdn.tailwindcss.com"></script>
  <!-- FontAwesome Icons -->
  <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css" />
  <!-- Google Fonts -->
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800;900&family=JetBrains+Mono:wght@400;600;700;800&family=Plus+Jakarta+Sans:wght@400;600;700;800&family=Poppins:wght@400;500;600;700;800&family=Roboto:wght@400;500;700;900&display=swap" rel="stylesheet">
  <!-- SheetJS for Excel Export -->
  <script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
  <!-- jsPDF & AutoTable for PDF Export -->
  <script src="https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js"></script>
  <script src="https://cdnjs.cloudflare.com/ajax/libs/jspdf-autotable/3.5.31/jspdf.plugin.autotable.min.js"></script>
  <!-- Chart.js -->
  <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
  <style>
    /* THEME SYSTEM & HIGH CONTRAST VARIABLES */
    :root {
      --bg-body: #0a192f;
      --bg-card: #112240;
      --bg-card-sub: #1b2d52;
      --bg-input: #0d1d3a;
      --border-color: #233554;
      --text-main: #f1f5f9;
      --text-muted: #94a3b8;
      --accent-color: #38bdf8;
      --accent-glow: rgba(56, 189, 248, 0.2);
      --color-remit: #fb7185;
      --color-conf: #60a5fa;
      --color-close: #f59e0b;
      --color-profit: #10b981;
      --color-loss: #f43f5e;
      --table-header-bg: linear-gradient(135deg, #09152b 0%, #172a4d 50%, #09152b 100%);
      --table-header-text: #ffffff;
    }
    /* 1. Royal Navy */
    body.theme-royal-navy {
      --bg-body: #0a192f;
      --bg-card: #112240;
      --bg-card-sub: #1a2f55;
      --bg-input: #0c1b35;
      --border-color: #23395d;
      --text-main: #f8fafc;
      --text-muted: #94a3b8;
      --accent-color: #38bdf8;
      --accent-glow: rgba(56, 189, 248, 0.25);
      --color-remit: #f87171;
      --color-conf: #60a5fa;
      --color-close: #fbbf24;
      --color-profit: #34d399;
      --color-loss: #f87171;
      --table-header-bg: linear-gradient(135deg, #071326 0%, #15294a 100%);
      --table-header-text: #ffffff;
    }
    /* 2. Bloomberg Terminal */
    body.theme-bloomberg {
      --bg-body: #08090d;
      --bg-card: #10121a;
      --bg-card-sub: #181c28;
      --bg-input: #0a0c12;
      --border-color: #22293a;
      --text-main: #f1f5f9;
      --text-muted: #9ca3af;
      --accent-color: #f59e0b;
      --accent-glow: rgba(245, 158, 11, 0.2);
      --color-remit: #fb7185;
      --color-conf: #38bdf8;
      --color-close: #fbbf24;
      --color-profit: #10b981;
      --color-loss: #ef4444;
      --table-header-bg: linear-gradient(135deg, #050608 0%, #1a1e2b 100%);
      --table-header-text: #fbbf24;
    }
    /* 3. Nordic Corporate (Light) */
    body.theme-nordic-light {
      --bg-body: #f1f5f9;
      --bg-card: #ffffff;
      --bg-card-sub: #f8fafc;
      --bg-input: #ffffff;
      --border-color: #cbd5e1;
      --text-main: #0f172a;
      --text-muted: #475569;
      --accent-color: #1d4ed8;
      --accent-glow: rgba(29, 78, 216, 0.15);
      --color-remit: #be123c;
      --color-conf: #1d4ed8;
      --color-close: #b45309;
      --color-profit: #047857;
      --color-loss: #b91c1c;
      --table-header-bg: linear-gradient(135deg, #0f172a 0%, #1e293b 100%);
      --table-header-text: #ffffff;
    }
    /* 4. Emerald Vault */
    body.theme-emerald-vault {
      --bg-body: #02231c;
      --bg-card: #053b30;
      --bg-card-sub: #084c3e;
      --bg-input: #022820;
      --border-color: #0d5f4f;
      --text-main: #ecfdf5;
      --text-muted: #a7f3d0;
      --accent-color: #10b981;
      --accent-glow: rgba(16, 185, 129, 0.25);
      --color-remit: #f87171;
      --color-conf: #38bdf8;
      --color-close: #fbbf24;
      --color-profit: #34d399;
      --color-loss: #f87171;
      --table-header-bg: linear-gradient(135deg, #011914 0%, #06493c 100%);
      --table-header-text: #ecfdf5;
    }
    /* 5. Titanium Slate */
    body.theme-titanium-slate {
      --bg-body: #0f172a;
      --bg-card: #1e293b;
      --bg-card-sub: #273549;
      --bg-input: #0b1120;
      --border-color: #334155;
      --text-main: #f8fafc;
      --text-muted: #94a3b8;
      --accent-color: #6366f1;
      --accent-glow: rgba(99, 102, 241, 0.2);
      --color-remit: #f43f5e;
      --color-conf: #60a5fa;
      --color-close: #fbbf24;
      --color-profit: #10b981;
      --color-loss: #f43f5e;
      --table-header-bg: linear-gradient(135deg, #080d1a 0%, #1a2436 100%);
      --table-header-text: #ffffff;
    }
    /* 6. Classic Parchment (Light) */
    body.theme-parchment-warm {
      --bg-body: #f7f3ec;
      --bg-card: #ffffff;
      --bg-card-sub: #f3ece0;
      --bg-input: #ffffff;
      --border-color: #d7cbba;
      --text-main: #1c1917;
      --text-muted: #57534e;
      --accent-color: #92400e;
      --accent-glow: rgba(146, 64, 14, 0.15);
      --color-remit: #9f1239;
      --color-conf: #1e40af;
      --color-close: #92400e;
      --color-profit: #065f46;
      --color-loss: #991b1b;
      --table-header-bg: linear-gradient(135deg, #292524 0%, #44403c 100%);
      --table-header-text: #f5f5f4;
    }
    /* FONT FAMILIES */
    body.font-inter { font-family: 'Inter', sans-serif; }
    body.font-poppins { font-family: 'Poppins', sans-serif; }
    body.font-jakarta { font-family: 'Plus Jakarta Sans', sans-serif; }
    body.font-jetbrains { font-family: 'JetBrains Mono', monospace; }
    body.font-roboto { font-family: 'Roboto', sans-serif; }
    /* Dynamic CSS */
    body {
      background-color: var(--bg-body);
      color: var(--text-main);
      transition: background-color 0.25s ease, color 0.25s ease;
    }
    .erp-card {
      background-color: var(--bg-card);
      border: 1px solid var(--border-color);
      transition: transform 0.2s ease, box-shadow 0.2s ease, border-color 0.2s ease;
    }
    .erp-card-hover:hover {
      transform: translateY(-2px);
      box-shadow: 0 12px 28px -8px var(--accent-glow);
      border-color: var(--accent-color);
    }
    .erp-card-sub { background-color: var(--bg-card-sub); }
    .erp-card-sub\/30 { background-color: color-mix(in srgb, var(--bg-card-sub) 30%, transparent); }
    .erp-card-sub\/40 { background-color: color-mix(in srgb, var(--bg-card-sub) 40%, transparent); }
    .erp-card-sub\/70 { background-color: color-mix(in srgb, var(--bg-card-sub) 70%, transparent); }
    .erp-input {
      background-color: var(--bg-input);
      border: 1px solid var(--border-color);
      color: var(--text-main);
    }
    .erp-input:focus {
      border-color: var(--accent-color);
      box-shadow: 0 0 0 2px var(--accent-glow);
      outline: none;
    }
    .erp-input:disabled { opacity: 0.6; cursor: not-allowed; }
    .erp-border { border-color: var(--border-color); }
    .erp-muted { color: var(--text-muted); }
    .txt-remit { color: var(--color-remit) !important; font-weight: 700; }
    .txt-conf { color: var(--color-conf) !important; font-weight: 700; }
    .txt-close { color: var(--color-close) !important; font-weight: 700; }
    .txt-profit { color: var(--color-profit) !important; font-weight: 800; }
    .txt-loss { color: var(--color-loss) !important; font-weight: 800; }
    .erp-table-head {
      background: var(--table-header-bg) !important;
      color: var(--table-header-text) !important;
      box-shadow: 0 4px 10px rgba(0, 0, 0, 0.15);
    }
    .erp-table-head th {
      color: var(--table-header-text) !important;
      text-transform: uppercase;
      letter-spacing: 0.05em;
      font-size: 0.72rem;
    }
    @keyframes pulseGlow {
      0%, 100% { opacity: 1; transform: scale(1); }
      50% { opacity: 0.65; transform: scale(1.08); }
    }
    .live-dot { animation: pulseGlow 2s infinite ease-in-out; }
    ::-webkit-scrollbar { width: 7px; height: 7px; }
    ::-webkit-scrollbar-track { background: var(--bg-body); }
    ::-webkit-scrollbar-thumb { background: var(--border-color); border-radius: 4px; }
    ::-webkit-scrollbar-thumb:hover { background: var(--accent-color); }
    input[type=number]::-webkit-inner-spin-button,
    input[type=number]::-webkit-outer-spin-button { -webkit-appearance: none; margin: 0; }
    input[type=number] { -moz-appearance: textfield; }
  </style>
</head>
<body id="appBody" class="theme-royal-navy font-inter min-h-screen antialiased selection:bg-blue-600 selection:text-white">
  <!-- 0. ANIMATED WELCOME SCREEN -->
  <div id="welcomeScreen" class="hidden fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-950/85 backdrop-blur-xl transition-opacity duration-500">
    <div class="relative max-w-lg w-full erp-card rounded-3xl p-8 text-center shadow-2xl border erp-border overflow-hidden transform scale-95 transition-all duration-500" id="welcomeBox">
      <div class="absolute -top-24 -left-24 w-48 h-48 bg-blue-500/30 rounded-full blur-3xl pointer-events-none"></div>
      <div class="absolute -bottom-24 -right-24 w-48 h-48 bg-emerald-500/30 rounded-full blur-3xl pointer-events-none"></div>
      <div class="relative inline-flex items-center justify-center mb-5">
        <div class="w-20 h-20 rounded-2xl bg-gradient-to-tr from-blue-600 via-indigo-600 to-cyan-500 flex items-center justify-center text-white shadow-2xl text-3xl animate-bounce">
          <i class="fa-solid fa-hand-peace"></i>
        </div>
        <div class="absolute -inset-2 rounded-3xl border-2 border-blue-400/40 animate-ping pointer-events-none"></div>
      </div>
      <div class="space-y-2">
        <span class="inline-flex items-center gap-1.5 px-3 py-1 rounded-full text-[11px] font-black uppercase tracking-wider bg-blue-500/20 text-blue-400 border border-blue-500/30">
          <i class="fa-solid fa-shield-halved"></i>
          <span id="welcomeRoleBadge">ADMIN ACCESS</span>
        </span>
        <h2 class="text-2xl md:text-3xl font-black tracking-tight text-white mt-1">
          Welcome, <span id="welcomeUserName" class="text-transparent bg-clip-text bg-gradient-to-r from-blue-400 via-cyan-300 to-emerald-400">Finance Executive</span>!
        </h2>
        <p class="text-xs erp-muted max-w-sm mx-auto">
          Branch Confirmation & Multi-Group Forex Reconciliation System v10.0 Pro. Syncing your ledger workspace...
        </p>
      </div>
      <div class="mt-6 w-full bg-slate-800 rounded-full h-1.5 overflow-hidden">
        <div id="welcomeProgress" class="h-full bg-gradient-to-r from-blue-500 via-cyan-400 to-emerald-400 rounded-full w-0 transition-all duration-1000"></div>
      </div>
      <button type="button" onclick="dismissWelcomeScreen()" class="mt-6 px-6 py-2.5 rounded-xl bg-gradient-to-r from-blue-600 to-indigo-600 hover:from-blue-500 hover:to-indigo-500 text-white font-bold text-xs shadow-lg shadow-blue-600/30 transition flex items-center justify-center gap-2 mx-auto">
        <span>Enter Dashboard Now</span>
        <i class="fa-solid fa-arrow-right"></i>
      </button>
    </div>
  </div>
  <!-- 1. LOGIN SCREEN -->
  <div id="loginScreen" class="min-h-screen flex items-center justify-center p-4 relative z-10">
    <div class="max-w-md w-full erp-card rounded-2xl shadow-2xl p-8 relative overflow-hidden backdrop-blur-xl">
      <div class="absolute top-0 left-0 right-0 h-1.5 bg-gradient-to-r from-blue-500 via-indigo-500 to-amber-500"></div>
      <div class="text-center mb-6 pt-2">
        <div class="inline-flex items-center justify-center w-16 h-16 rounded-2xl bg-gradient-to-tr from-blue-600 to-indigo-600 text-white shadow-xl mb-3">
          <i class="fa-solid fa-scale-balanced text-2xl"></i>
        </div>
        <h1 class="text-2xl font-black tracking-tight">Branch Reconciliation ERP</h1>
        <p class="text-xs uppercase tracking-widest erp-muted mt-1 font-semibold">Multi-Group Forex System v10.0 Executive</p>
      </div>
      <div class="grid grid-cols-2 gap-2 mb-5 text-xs">
        <button type="button" onclick="fillQuickLogin('admin')" class="p-2.5 rounded-xl erp-card-sub border erp-border text-left hover:border-blue-500 transition">
          <div class="font-bold flex items-center gap-1.5 text-blue-400"><i class="fa-solid fa-user-shield"></i> Admin Access</div>
          <div class="text-[10px] erp-muted mt-0.5">Full Data Entry & Save</div>
        </button>
        <button type="button" onclick="fillQuickLogin('viewer')" class="p-2.5 rounded-xl erp-card-sub border erp-border text-left hover:border-purple-500 transition">
          <div class="font-bold flex items-center gap-1.5 text-purple-400"><i class="fa-solid fa-eye"></i> Viewer Access</div>
          <div class="text-[10px] erp-muted mt-0.5">Read-Only Analytics & PDF</div>
        </button>
      </div>
      <form id="loginForm" onsubmit="handleLoginSubmit(event)" class="space-y-4">
        <div>
          <label for="loginUsername" class="block text-xs font-semibold uppercase tracking-wider erp-muted mb-1">Username</label>
          <div class="relative">
            <i class="fa-solid fa-user absolute left-3.5 top-3 erp-muted text-sm"></i>
            <input type="text" id="loginUsername" required autocomplete="username" class="w-full pl-10 pr-3 py-2.5 erp-input rounded-xl text-sm font-semibold" placeholder="Enter username" />
          </div>
        </div>
        <div>
          <div class="flex items-center justify-between mb-1">
            <label for="loginPassword" class="text-xs font-semibold uppercase tracking-wider erp-muted">Password</label>
            <button type="button" onclick="openForgotPasswordModal()" class="text-xs text-blue-400 hover:underline font-medium">Forgot Password?</button>
          </div>
          <div class="relative">
            <i class="fa-solid fa-lock absolute left-3.5 top-3 erp-muted text-sm"></i>
            <input type="password" id="loginPassword" required autocomplete="current-password" class="w-full pl-10 pr-10 py-2.5 erp-input rounded-xl text-sm font-semibold" placeholder="Enter password" />
            <button type="button" onclick="togglePasswordVisibility('loginPassword', 'eyeIconLogin')" class="absolute right-3.5 top-2.5 erp-muted hover:text-white">
              <i id="eyeIconLogin" class="fa-solid fa-eye text-sm"></i>
            </button>
          </div>
        </div>
        <div class="grid grid-cols-2 gap-2">
          <div>
            <label for="loginThemeSelect" class="block text-[11px] font-semibold erp-muted mb-1">Workspace Theme</label>
            <select id="loginThemeSelect" onchange="applyTheme(this.value)" class="w-full px-2.5 py-2 erp-input rounded-xl text-xs font-bold">
              <option value="royal-navy">Royal Navy</option>
              <option value="bloomberg">Bloomberg</option>
              <option value="nordic-light">Nordic Light</option>
              <option value="emerald-vault">Emerald Vault</option>
              <option value="titanium-slate">Titanium Slate</option>
              <option value="parchment-warm">Classic Parchment</option>
            </select>
          </div>
          <div>
            <label for="loginFontSelect" class="block text-[11px] font-semibold erp-muted mb-1">Font Style</label>
            <select id="loginFontSelect" onchange="applyFont(this.value)" class="w-full px-2.5 py-2 erp-input rounded-xl text-xs font-bold">
              <option value="inter">Inter (Clean)</option>
              <option value="poppins">Poppins (Executive)</option>
              <option value="jakarta">Plus Jakarta Sans</option>
              <option value="jetbrains">JetBrains Mono</option>
              <option value="roboto">Roboto</option>
            </select>
          </div>
        </div>
        <button type="submit" class="w-full py-2.5 mt-2 rounded-xl bg-gradient-to-r from-blue-600 to-indigo-600 hover:from-blue-500 hover:to-indigo-500 text-white font-bold text-sm shadow-lg shadow-blue-600/30 transition">
          <i class="fa-solid fa-right-to-bracket mr-2"></i> Log In to Portal
        </button>
      </form>
    </div>
  </div>
  <!-- 2. FORGOT PASSWORD MODAL -->
  <div id="forgotPasswordModal" class="hidden fixed inset-0 z-50 flex items-center justify-center p-4 bg-black/80 backdrop-blur-sm">
    <div class="erp-card rounded-2xl max-w-sm w-full p-6 shadow-2xl relative border erp-border">
      <button type="button" onclick="closeForgotPasswordModal()" class="absolute top-4 right-4 erp-muted hover:text-white">
        <i class="fa-solid fa-xmark text-lg"></i>
      </button>
      <div class="text-center mb-4">
        <div class="w-12 h-12 rounded-xl bg-amber-500/20 text-amber-400 inline-flex items-center justify-center text-xl mb-2">
          <i class="fa-solid fa-key"></i>
        </div>
        <h3 class="text-base font-bold">Reset Password</h3>
        <p class="text-xs erp-muted">Enter the master security PIN to set a new password</p>
      </div>
      <form onsubmit="handleResetPassword(event)" class="space-y-3">
        <div>
          <label for="resetUserSelect" class="block text-xs font-semibold erp-muted mb-1">Select User Account</label>
          <select id="resetUserSelect" class="w-full px-3 py-2 erp-input rounded-xl text-xs font-bold"></select>
        </div>
        <div>
          <label for="resetPinInput" class="block text-xs font-semibold erp-muted mb-1">Master Security PIN</label>
          <input type="password" id="resetPinInput" required autocomplete="off" placeholder="Enter Master Security PIN" class="w-full px-3 py-2 erp-input rounded-xl text-xs font-bold" />
        </div>
        <div>
          <label for="resetNewPassword" class="block text-xs font-semibold erp-muted mb-1">New Password</label>
          <input type="password" id="resetNewPassword" required autocomplete="new-password" placeholder="Enter new password" class="w-full px-3 py-2 erp-input rounded-xl text-xs font-bold" />
        </div>
        <div class="pt-2 flex gap-2">
          <button type="button" onclick="closeForgotPasswordModal()" class="w-1/2 py-2 rounded-xl erp-card-sub border erp-border text-xs font-bold">Cancel</button>
          <button type="submit" class="w-1/2 py-2 rounded-xl bg-amber-600 hover:bg-amber-500 text-white text-xs font-bold shadow">Save Password</button>
        </div>
      </form>
    </div>
  </div>
  <!-- 3. PROFILE MODAL -->
  <div id="profileModal" class="hidden fixed inset-0 z-50 flex items-center justify-center p-4 bg-black/80 backdrop-blur-sm">
    <div class="erp-card rounded-2xl max-w-sm w-full p-6 shadow-2xl relative border erp-border">
      <button type="button" onclick="closeProfileModal()" class="absolute top-4 right-4 erp-muted hover:text-white">
        <i class="fa-solid fa-xmark text-lg"></i>
      </button>
      <div class="text-center mb-4">
        <div class="w-12 h-12 rounded-xl bg-blue-500/20 text-blue-400 inline-flex items-center justify-center text-xl mb-2">
          <i class="fa-solid fa-user-pen"></i>
        </div>
        <h3 class="text-base font-bold">Update Account Profile</h3>
        <p class="text-xs erp-muted">Change your display name and login username</p>
      </div>
      <form onsubmit="handleProfileUpdate(event)" class="space-y-3">
        <div>
          <label for="profRoleInput" class="block text-xs font-semibold erp-muted mb-1">Access Role</label>
          <input type="text" id="profRoleInput" readonly class="w-full px-3 py-2 erp-input rounded-xl text-xs font-bold opacity-60 cursor-not-allowed" />
        </div>
        <div>
          <label for="profNameInput" class="block text-xs font-semibold erp-muted mb-1">Full / Display Name</label>
          <input type="text" id="profNameInput" required maxlength="60" placeholder="e.g. Finance Admin" class="w-full px-3 py-2 erp-input rounded-xl text-xs font-bold" />
        </div>
        <div>
          <label for="profUsernameInput" class="block text-xs font-semibold erp-muted mb-1">Login Username (User ID)</label>
          <input type="text" id="profUsernameInput" required maxlength="30" placeholder="e.g. admin_hq" class="w-full px-3 py-2 erp-input rounded-xl text-xs font-bold" />
          <p class="text-[10px] text-blue-400 mt-1">Use 3-30 characters: letters, numbers, dot, underscore or hyphen.</p>
        </div>
        <div class="pt-2 flex gap-2">
          <button type="button" onclick="closeProfileModal()" class="w-1/2 py-2 rounded-xl erp-card-sub border erp-border text-xs font-bold">Cancel</button>
          <button type="submit" class="w-1/2 py-2 rounded-xl bg-blue-600 hover:bg-blue-500 text-white text-xs font-bold shadow">Save Changes</button>
        </div>
      </form>
    </div>
  </div>
  <!-- 4. MAIN APPLICATION -->
  <div id="appContainer" class="hidden min-h-screen flex flex-col">
    <header class="erp-card border-b sticky top-0 z-30 px-4 py-2.5 backdrop-blur-md">
      <div class="max-w-7xl mx-auto flex flex-wrap items-center justify-between gap-3">
        <div class="flex items-center gap-3">
          <div class="w-10 h-10 rounded-xl bg-gradient-to-tr from-blue-600 to-indigo-600 flex items-center justify-center text-white shadow-md">
            <i class="fa-solid fa-landmark text-lg"></i>
          </div>
          <div>
            <div class="flex items-center gap-2">
              <span class="font-black text-base tracking-tight">Branch Forex ERP</span>
              <span class="text-[10px] uppercase font-bold px-2 py-0.5 rounded-md bg-blue-500/20 text-blue-400 border border-blue-500/30">v10.0 Executive</span>
            </div>
            <p id="headerSubTitle" class="text-xs erp-muted">Executive Dashboard & Analytics</p>
          </div>
        </div>
        <div class="flex flex-wrap items-center gap-2">
          <button type="button" onclick="openProfileModal()" title="Click to Change Username / Profile" class="px-2.5 py-1.5 rounded-xl text-xs font-bold flex items-center gap-1.5 erp-card-sub border erp-border hover:border-blue-400 transition">
            <i class="fa-solid fa-circle-user text-blue-400"></i>
            <span id="userRoleText">ADMIN</span>
            <i class="fa-solid fa-pen text-[10px] erp-muted ml-1"></i>
          </button>
          <div class="erp-card-sub p-1 rounded-xl border erp-border flex text-xs">
            <button type="button" id="navDashboardBtn" onclick="switchToDashboard()" class="px-3 py-1.5 rounded-lg font-bold transition flex items-center gap-1.5 bg-blue-600 text-white">
              <i class="fa-solid fa-chart-pie"></i><span>Dashboard</span>
            </button>
            <button type="button" id="navMonthlyBtn" onclick="switchToMonthlyLauncher()" class="px-3 py-1.5 rounded-lg font-bold transition flex items-center gap-1.5 text-slate-400 hover:text-white">
              <i class="fa-solid fa-calendar-check"></i><span>Monthly Entry</span>
            </button>
          </div>
          <div title="Select Typography / Font Family">
            <select id="appFontSelect" onchange="applyFont(this.value)" class="erp-input text-xs font-bold py-1.5 px-2 rounded-xl">
              <option value="inter">Font: Inter</option>
              <option value="poppins">Font: Poppins</option>
              <option value="jakarta">Font: Jakarta</option>
              <option value="jetbrains">Font: Mono</option>
              <option value="roboto">Font: Roboto</option>
            </select>
          </div>
          <div>
            <select id="appThemeSelect" onchange="applyTheme(this.value)" class="erp-input text-xs font-bold py-1.5 px-2 rounded-xl">
              <option value="royal-navy">Theme: Royal Navy</option>
              <option value="bloomberg">Theme: Bloomberg</option>
              <option value="nordic-light">Theme: Nordic Light</option>
              <option value="emerald-vault">Theme: Emerald Vault</option>
              <option value="titanium-slate">Theme: Titanium Slate</option>
              <option value="parchment-warm">Theme: Parchment</option>
            </select>
          </div>
          <button type="button" onclick="handleLogout()" class="px-3 py-1.5 rounded-xl bg-rose-600/20 hover:bg-rose-600/30 text-rose-300 border border-rose-500/30 text-xs font-bold flex items-center gap-1.5 transition">
            <i class="fa-solid fa-power-off"></i><span>Logout</span>
          </button>
        </div>
      </div>
    </header>
    <main class="flex-1 max-w-7xl w-full mx-auto p-4 md:p-6 space-y-6">
      <!-- VIEW 1: DASHBOARD -->
      <div id="viewDashboard" class="space-y-6">
        <div class="erp-card rounded-2xl p-4 shadow-xl flex flex-wrap items-center justify-between gap-4 relative overflow-hidden border-t-2 border-t-blue-500">
          <div class="flex flex-wrap items-center gap-3">
            <div>
              <label for="dashGroupSelect" class="block text-[10px] uppercase font-bold erp-muted mb-0.5">Active Confirmation Group</label>
              <div class="flex items-center gap-1.5">
                <select id="dashGroupSelect" onchange="onDashFilterChange()" class="erp-input text-xs font-bold py-1.5 px-3 rounded-xl"></select>
                <div id="adminGroupActions" class="flex items-center gap-1">
                  <button type="button" onclick="openAddGroupModal()" title="Add New Group" class="p-1.5 px-2 bg-emerald-600/20 hover:bg-emerald-600/40 text-emerald-400 border border-emerald-500/30 rounded-lg text-xs font-bold transition">
                    <i class="fa-solid fa-plus"></i>
                  </button>
                  <button type="button" onclick="deleteCurrentGroup()" title="Delete Selected Group" class="p-1.5 px-2 bg-rose-600/20 hover:bg-rose-600/40 text-rose-400 border border-rose-500/30 rounded-lg text-xs font-bold transition">
                    <i class="fa-solid fa-trash-can"></i>
                  </button>
                </div>
              </div>
            </div>
            <div>
              <label for="dashYearSelect" class="block text-[10px] uppercase font-bold erp-muted mb-0.5">Financial Year</label>
              <select id="dashYearSelect" onchange="onDashFilterChange()" class="erp-input text-xs font-bold py-1.5 px-3 rounded-xl">
                <option value="2023">FY 2023</option>
                <option value="2024">FY 2024</option>
                <option value="2025">FY 2025</option>
                <option value="2026">FY 2026</option>
              </select>
            </div>
          </div>
          <div class="flex flex-wrap items-center gap-2">
            <button type="button" onclick="replayDashboardAnimations()" title="Replay Chart Animations" class="px-3 py-1.5 erp-card-sub hover:border-cyan-400 border erp-border text-cyan-400 text-xs font-bold rounded-xl flex items-center gap-1.5 transition">
              <i class="fa-solid fa-wand-magic-sparkles"></i><span>Animate</span>
            </button>
            <button type="button" onclick="exportYearlyExcel()" class="px-3 py-1.5 bg-emerald-700 hover:bg-emerald-600 text-white text-xs font-bold rounded-xl flex items-center gap-1.5 shadow transition">
              <i class="fa-solid fa-file-excel"></i><span>Excel Export</span>
            </button>
            <button type="button" onclick="exportYearlyPDF()" class="px-3 py-1.5 bg-gradient-to-r from-rose-600 to-red-700 hover:from-rose-500 hover:to-red-600 text-white text-xs font-bold rounded-xl flex items-center gap-1.5 shadow-lg shadow-red-600/20 transition">
              <i class="fa-solid fa-file-pdf"></i><span>Executive PDF</span>
            </button>
            <button type="button" onclick="switchToMonthlyLauncher()" class="px-3.5 py-1.5 bg-gradient-to-r from-blue-600 to-indigo-600 hover:from-blue-500 hover:to-indigo-500 text-white text-xs font-bold rounded-xl flex items-center gap-1.5 shadow-lg shadow-blue-600/20 transition">
              <i class="fa-solid fa-calendar-plus"></i><span>Monthly Entry</span>
            </button>
          </div>
        </div>
        <!-- KPI Cards -->
        <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
          <div class="erp-card erp-card-hover rounded-2xl p-4 shadow-lg relative overflow-hidden">
            <div class="flex items-center justify-between erp-muted mb-2">
              <span class="text-xs font-bold uppercase tracking-wider">Total Remittances (YTD)</span>
              <span class="w-9 h-9 rounded-xl bg-rose-500/20 text-rose-400 flex items-center justify-center text-sm shadow-inner"><i class="fa-solid fa-money-bill-transfer"></i></span>
            </div>
            <div id="kpiRemitINR" class="text-xl font-black tracking-tight txt-remit">₹ 0.00</div>
            <div class="flex items-center justify-between mt-1.5">
              <span id="kpiRemitFX" class="text-xs txt-remit font-bold">0.00</span>
              <span class="text-[10px] px-2 py-0.5 rounded-full bg-rose-500/15 text-rose-400 font-semibold">Outflow / Less</span>
            </div>
          </div>
          <div class="erp-card erp-card-hover rounded-2xl p-4 shadow-lg relative overflow-hidden">
            <div class="flex items-center justify-between erp-muted mb-2">
              <span class="text-xs font-bold uppercase tracking-wider">Confirmations (YTD)</span>
              <span class="w-9 h-9 rounded-xl bg-blue-500/20 text-blue-400 flex items-center justify-center text-sm shadow-inner"><i class="fa-solid fa-circle-check"></i></span>
            </div>
            <div id="kpiConfINR" class="text-xl font-black tracking-tight txt-conf">₹ 0.00</div>
            <div class="flex items-center justify-between mt-1.5">
              <span id="kpiConfFX" class="text-xs txt-conf font-bold">0.00</span>
              <span class="text-[10px] px-2 py-0.5 rounded-full bg-blue-500/15 text-blue-400 font-semibold">Verified Total</span>
            </div>
          </div>
          <div class="erp-card erp-card-hover rounded-2xl p-4 shadow-lg relative overflow-hidden">
            <div class="flex items-center justify-between erp-muted mb-2">
              <span class="text-xs font-bold uppercase tracking-wider">Net Forex P&L (YTD)</span>
              <span class="w-9 h-9 rounded-xl bg-emerald-500/20 text-emerald-400 flex items-center justify-center text-sm shadow-inner"><i class="fa-solid fa-chart-line"></i></span>
            </div>
            <div id="kpiForexINR" class="text-xl font-black tracking-tight txt-profit">₹ 0.00</div>
            <div class="flex items-center justify-between mt-1.5">
              <span id="kpiForexStatus" class="text-xs erp-muted font-bold">Net Realization</span>
              <span id="kpiForexBadge" class="text-[10px] px-2 py-0.5 rounded-full bg-emerald-500/15 text-emerald-400 font-semibold">Profit</span>
            </div>
          </div>
          <div class="erp-card erp-card-hover rounded-2xl p-4 shadow-lg relative overflow-hidden">
            <div class="flex items-center justify-between erp-muted mb-2">
              <span class="text-xs font-bold uppercase tracking-wider">Latest Closing Balance</span>
              <span class="w-9 h-9 rounded-xl bg-amber-500/20 text-amber-400 flex items-center justify-center text-sm shadow-inner"><i class="fa-solid fa-vault"></i></span>
            </div>
            <div id="kpiClosingINR" class="text-xl font-black tracking-tight txt-close">₹ 0.00</div>
            <div class="flex items-center justify-between mt-1.5">
              <span id="kpiClosingFX" class="text-xs txt-close font-bold">0.00</span>
              <span class="text-[10px] px-2 py-0.5 rounded-full bg-amber-500/15 text-amber-400 font-semibold">Carry Forward</span>
            </div>
          </div>
        </div>
        <!-- Quick Insights -->
        <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
          <div class="erp-card-sub rounded-xl p-3 border erp-border flex items-center justify-between">
            <div>
              <div class="text-[10px] uppercase font-bold erp-muted">Reconciled Months</div>
              <div id="insightActiveMonths" class="text-sm font-black text-cyan-400 mt-0.5">0 / 12 Months</div>
              <div class="w-28 h-1.5 bg-slate-700/50 rounded-full mt-1.5 overflow-hidden">
                <div id="insightProgressBar" class="h-full bg-gradient-to-r from-blue-500 to-cyan-400 rounded-full transition-all duration-700" style="width: 0%"></div>
              </div>
            </div>
            <i class="fa-solid fa-calendar-check text-xl text-cyan-400/60"></i>
          </div>
          <div class="erp-card-sub rounded-xl p-3 border erp-border flex items-center justify-between">
            <div>
              <div class="text-[10px] uppercase font-bold erp-muted">Annual Avg Effective XE</div>
              <div id="insightAvgXE" class="text-sm font-black txt-close mt-0.5">0.0000</div>
              <div class="text-[10px] erp-muted mt-0.5">Mean Realized Rate</div>
            </div>
            <i class="fa-solid fa-coins text-xl text-amber-400/60"></i>
          </div>
          <div class="erp-card-sub rounded-xl p-3 border erp-border flex items-center justify-between">
            <div>
              <div class="text-[10px] uppercase font-bold erp-muted">Peak Activity Month</div>
              <div id="insightPeakMonth" class="text-sm font-black text-indigo-400 mt-0.5">N/A</div>
              <div id="insightPeakVal" class="text-[10px] erp-muted mt-0.5">Highest Volume</div>
            </div>
            <i class="fa-solid fa-fire-flame-curved text-xl text-indigo-400/60"></i>
          </div>
          <div class="erp-card-sub rounded-xl p-3 border erp-border flex items-center justify-between">
            <div>
              <div class="text-[10px] uppercase font-bold erp-muted">Ledger Audit Status</div>
              <div class="text-sm font-black text-emerald-400 mt-0.5 flex items-center gap-1.5">
                <span class="w-2 h-2 rounded-full bg-emerald-400 live-dot"></span>
                <span id="insightAuditStatus">Auto-Synced</span>
              </div>
              <div class="text-[10px] erp-muted mt-0.5">B/F Roll-Over Active</div>
            </div>
            <i class="fa-solid fa-shield-halved text-xl text-emerald-400/60"></i>
          </div>
        </div>
        <!-- ROW 1 CHARTS -->
        <div class="grid grid-cols-1 lg:grid-cols-2 gap-6">
          <div class="erp-card rounded-2xl p-4 shadow-xl flex flex-col">
            <div class="flex items-center justify-between mb-3">
              <div>
                <h3 class="text-sm font-bold flex items-center gap-2">
                  <i class="fa-solid fa-chart-column text-blue-400"></i><span>12-Month Remittances vs Confirmations</span>
                </h3>
                <p class="text-[11px] erp-muted">Volume Comparison in Foreign Currency</p>
              </div>
              <span class="text-[10px] font-bold px-2.5 py-1 rounded-lg bg-blue-500/20 text-blue-400 border border-blue-500/30">FX Volume</span>
            </div>
            <div class="relative flex-1 min-h-[250px]"><canvas id="chartRemitConf"></canvas></div>
          </div>
          <div class="erp-card rounded-2xl p-4 shadow-xl flex flex-col">
            <div class="flex items-center justify-between mb-3">
              <div>
                <h3 class="text-sm font-bold flex items-center gap-2">
                  <i class="fa-solid fa-arrow-trend-up text-emerald-400"></i><span>Monthly Forex Realization (INR ₹)</span>
                </h3>
                <p class="text-[11px] erp-muted">Green = Profit (-) | Red = Loss (+)</p>
              </div>
              <span class="text-[10px] font-bold px-2.5 py-1 rounded-lg bg-emerald-500/20 text-emerald-400 border border-emerald-500/30">P&L Variance</span>
            </div>
            <div class="relative flex-1 min-h-[250px]"><canvas id="chartForexPL"></canvas></div>
          </div>
        </div>
        <!-- ROW 2 CHARTS -->
        <div class="grid grid-cols-1 lg:grid-cols-3 gap-6">
          <div class="erp-card rounded-2xl p-4 shadow-xl flex flex-col">
            <div class="flex items-center justify-between mb-3">
              <div>
                <h3 class="text-sm font-bold flex items-center gap-2">
                  <i class="fa-solid fa-chart-pie text-purple-400"></i><span>Annual Volume Breakdown (INR)</span>
                </h3>
                <p class="text-[11px] erp-muted">Proportional Mix</p>
              </div>
              <span class="text-[10px] font-bold px-2 py-0.5 rounded bg-purple-500/20 text-purple-300">Share</span>
            </div>
            <div class="relative flex-1 min-h-[230px] flex items-center justify-center"><canvas id="chartVolumeMix"></canvas></div>
          </div>
          <div class="erp-card rounded-2xl p-4 shadow-xl flex flex-col lg:col-span-2">
            <div class="flex items-center justify-between mb-3">
              <div>
                <h3 class="text-sm font-bold flex items-center gap-2">
                  <i class="fa-solid fa-sterling-sign text-cyan-400"></i><span>12-Month Exchange Rate (XE) Volatility Curve</span>
                </h3>
                <p class="text-[11px] erp-muted">Tracking Confirmation & Closing XE</p>
              </div>
              <span class="text-[10px] font-bold px-2.5 py-1 rounded-lg bg-cyan-500/20 text-cyan-300 border border-cyan-500/30">XE Analytics</span>
            </div>
            <div class="relative flex-1 min-h-[230px]"><canvas id="chartXeTrend"></canvas></div>
          </div>
        </div>
        <!-- ROW 3 -->
        <div class="erp-card rounded-2xl p-4 shadow-xl">
          <div class="flex items-center justify-between mb-3">
            <div>
              <h3 class="text-sm font-bold flex items-center gap-2">
                <i class="fa-solid fa-wave-square text-amber-400"></i><span>Closing Balance Progression (FX & INR)</span>
              </h3>
              <p class="text-[11px] erp-muted">Cumulative carry-forward trajectory</p>
            </div>
            <span class="text-[10px] font-bold px-2.5 py-1 rounded-lg bg-amber-500/20 text-amber-400 border border-amber-500/30">Exposure</span>
          </div>
          <div class="relative min-h-[220px]"><canvas id="chartBalanceCurve"></canvas></div>
        </div>
        <!-- Yearly Table -->
        <div class="erp-card rounded-2xl p-4 shadow-xl overflow-hidden border-t-2 border-t-indigo-500">
          <div class="flex items-center justify-between mb-3">
            <div class="flex items-center gap-2">
              <span class="w-8 h-8 rounded-lg bg-gradient-to-tr from-blue-600 to-indigo-600 text-white flex items-center justify-center text-sm shadow">
                <i class="fa-solid fa-table"></i>
              </span>
              <div>
                <h3 class="text-sm font-black tracking-wide">12-Month Yearly Reconciliation Audit Table</h3>
                <p class="text-[11px] erp-muted">Click any month to inspect or update figures</p>
              </div>
            </div>
            <span class="text-[11px] erp-muted font-bold">Base Currency Filter: Active</span>
          </div>
          <div class="overflow-x-auto rounded-xl border erp-border shadow-inner">
            <table class="w-full text-left text-xs border-collapse">
              <thead>
                <tr class="erp-table-head border-b erp-border">
                  <th class="p-3 font-extrabold tracking-wider">Month</th>
                  <th class="p-3 font-extrabold text-right">Opening B/F (FX)</th>
                  <th class="p-3 font-extrabold text-right">Opening (₹)</th>
                  <th class="p-3 font-extrabold text-right text-rose-300">Remittances (FX)</th>
                  <th class="p-3 font-extrabold text-right text-rose-300">Remittances (₹)</th>
                  <th class="p-3 font-extrabold text-right text-blue-300">Confirmation (FX)</th>
                  <th class="p-3 font-extrabold text-right text-blue-300">Confirmation (₹)</th>
                  <th class="p-3 font-extrabold text-right text-amber-300">Ledger Close (FX)</th>
                  <th class="p-3 font-extrabold text-right text-amber-300">Ledger Close (₹)</th>
                  <th class="p-3 font-extrabold text-right">Forex P/L (₹)</th>
                  <th class="p-3 font-extrabold text-center">Action</th>
                </tr>
              </thead>
              <tbody id="yearlyTableBody" class="divide-y erp-border font-semibold"></tbody>
              <tfoot id="yearlyTableFoot" class="erp-card-sub font-black border-t-2 erp-border"></tfoot>
            </table>
          </div>
        </div>
      </div>
      <!-- VIEW 2: MONTHLY LAUNCHER -->
      <div id="viewMonthlyLauncher" class="hidden min-h-[65vh] flex items-center justify-center py-6">
        <div class="max-w-xl w-full erp-card rounded-3xl p-8 shadow-2xl border erp-border relative overflow-hidden">
          <div class="absolute top-0 left-0 right-0 h-1.5 bg-gradient-to-r from-blue-500 via-indigo-500 to-emerald-500"></div>
          <div class="text-center mb-6">
            <div class="w-14 h-14 rounded-2xl bg-blue-500/20 text-blue-400 inline-flex items-center justify-center text-2xl mb-3 shadow">
              <i class="fa-solid fa-calendar-days"></i>
            </div>
            <h2 class="text-xl font-black">Monthly Entry Worksheet Launcher</h2>
            <p class="text-xs erp-muted mt-1">Select Confirmation Group and Period to proceed</p>
          </div>
          <form onsubmit="handleProceedToWorksheet(event)" class="space-y-4">
            <div>
              <label for="launchGroupSelect" class="block text-xs font-bold uppercase tracking-wider erp-muted mb-1.5">
                <i class="fa-solid fa-network-wired mr-1.5 text-blue-400"></i>Confirmation Group
              </label>
              <select id="launchGroupSelect" onchange="onLauncherGroupChange()" class="w-full px-3.5 py-3 erp-input rounded-xl text-sm font-bold"></select>
            </div>
            <div class="grid grid-cols-1 sm:grid-cols-2 gap-4">
              <div>
                <label for="launchYearSelect" class="block text-xs font-bold uppercase tracking-wider erp-muted mb-1.5">
                  <i class="fa-regular fa-calendar mr-1.5 text-indigo-400"></i>Financial Year
                </label>
                <select id="launchYearSelect" class="w-full px-3.5 py-3 erp-input rounded-xl text-sm font-bold">
                  <option value="2023">FY 2023</option>
                  <option value="2024">FY 2024</option>
                  <option value="2025">FY 2025</option>
                  <option value="2026">FY 2026</option>
                </select>
              </div>
              <div>
                <label for="launchMonthSelect" class="block text-xs font-bold uppercase tracking-wider erp-muted mb-1.5">
                  <i class="fa-solid fa-clock-rotate-left mr-1.5 text-emerald-400"></i>Accounting Month
                </label>
                <select id="launchMonthSelect" class="w-full px-3.5 py-3 erp-input rounded-xl text-sm font-bold"></select>
              </div>
            </div>
            <div class="p-3.5 rounded-xl erp-card-sub border erp-border text-xs flex items-center justify-between">
              <div class="flex items-center gap-2">
                <i class="fa-solid fa-circle-info text-blue-400 text-sm"></i>
                <span id="launcherBadgeInfo">Currency: <b>AED</b></span>
              </div>
              <span class="px-2 py-0.5 rounded bg-blue-500/20 text-blue-300 font-bold text-[10px] uppercase">Worksheet Ready</span>
            </div>
            <div class="pt-2 flex gap-3">
              <button type="button" onclick="switchToDashboard()" class="w-1/3 py-3 erp-card-sub border erp-border rounded-xl font-bold text-xs hover:border-slate-400 transition">
                <i class="fa-solid fa-arrow-left mr-1.5"></i> Back
              </button>
              <button type="submit" class="w-2/3 py-3 bg-gradient-to-r from-blue-600 to-indigo-600 hover:from-blue-500 hover:to-indigo-500 text-white rounded-xl font-black text-xs shadow-lg shadow-blue-600/30 flex items-center justify-center gap-2 transition">
                <span>Open Reconciliation Sheet</span>
                <i class="fa-solid fa-arrow-right"></i>
              </button>
            </div>
          </form>
        </div>
      </div>
      <!-- VIEW 3: MONTHLY WORKSHEET -->
      <div id="viewMonthlyWorksheet" class="hidden space-y-6">
        <div class="erp-card rounded-2xl p-4 shadow-xl flex flex-wrap items-center justify-between gap-4">
          <div class="flex items-center gap-3">
            <button type="button" onclick="switchToMonthlyLauncher()" class="px-3 py-1.5 erp-card-sub hover:border-blue-500 border erp-border rounded-xl text-xs font-bold transition flex items-center gap-1.5">
              <i class="fa-solid fa-arrow-left"></i><span>Change Period / Group</span>
            </button>
            <div class="flex items-center gap-2 px-3 py-1.5 rounded-xl erp-card-sub border erp-border text-xs font-bold">
              <i class="fa-solid fa-folder-open text-blue-400"></i>
              <span id="sheetActiveGroupLabel">Dubai Group</span>
              <span class="text-slate-500">•</span>
              <span id="sheetActivePeriodLabel" class="txt-close">January 2025</span>
            </div>
          </div>
          <div class="flex flex-wrap items-center gap-2">
            <div class="flex items-center gap-1.5 px-3 py-1 erp-card-sub border border-amber-500/40 rounded-xl">
              <label for="sheetAvgXeInput" class="text-[10px] uppercase font-bold text-amber-400 flex items-center gap-1">
                <i class="fa-solid fa-calculator"></i> Monthly Avg XE:
              </label>
              <input type="number" step="any" id="sheetAvgXeInput" oninput="onAvgXeInput(this.value)" placeholder="0.0000" class="w-24 bg-transparent border-none txt-close text-xs font-bold focus:outline-none" />
            </div>
            <button type="button" onclick="exportMonthlyExcel()" class="px-3 py-1.5 bg-emerald-700 hover:bg-emerald-600 text-white text-xs font-bold rounded-xl flex items-center gap-1.5 shadow transition">
              <i class="fa-solid fa-file-excel"></i><span>Excel</span>
            </button>
            <button type="button" onclick="exportMonthlyPDF()" class="px-3 py-1.5 bg-gradient-to-r from-rose-600 to-red-700 hover:from-rose-500 hover:to-red-600 text-white text-xs font-bold rounded-xl flex items-center gap-1.5 shadow-lg shadow-red-600/20 transition">
              <i class="fa-solid fa-file-pdf"></i><span>Executive PDF</span>
            </button>
          </div>
        </div>
        <div id="viewerNoticeBanner" class="hidden p-3 rounded-xl bg-purple-900/30 border border-purple-500/40 text-purple-200 text-xs flex items-center justify-between">
          <div class="flex items-center gap-2">
            <i class="fa-solid fa-eye text-base text-purple-400"></i>
            <span><b>VIEWER MODE ACTIVE:</b> Read-only access. You can view figures and export reports, but data changes are disabled.</span>
          </div>
          <span class="px-2 py-0.5 rounded bg-purple-500/20 text-purple-300 text-[10px] uppercase font-bold">Read-Only</span>
        </div>
        <!-- SECTION 1: OPENING B/F -->
        <div class="erp-card rounded-2xl p-4 shadow-xl">
          <div class="flex flex-wrap items-center justify-between gap-2 mb-3 border-b erp-border pb-2.5">
            <div class="flex items-center gap-2">
              <span class="w-6 h-6 rounded-lg bg-blue-500/20 text-blue-400 flex items-center justify-center text-xs font-bold">1</span>
              <h3 class="text-sm font-bold uppercase tracking-wider">Opening Balance Brought Forward (B/F)</h3>
              <span class="text-[10px] px-2 py-0.5 rounded bg-blue-500/10 text-blue-400 font-bold">Supports + / - Values</span>
            </div>
            <button type="button" id="btnRePullOpening" onclick="rePullPreviousMonthClosing()" class="text-xs px-2.5 py-1 rounded-lg bg-blue-600/20 hover:bg-blue-600/30 text-blue-300 border border-blue-500/30 font-semibold transition">
              <i class="fa-solid fa-rotate mr-1"></i> Re-Pull from Prev Month Closing
            </button>
          </div>
          <div class="grid grid-cols-1 md:grid-cols-3 gap-3">
            <div>
              <label id="lblBfFx" for="inputBfFX" class="block text-[11px] font-bold erp-muted mb-1">Opening B/F (FX)</label>
              <input type="number" step="any" id="inputBfFX" oninput="onSectionInput('bf','fx',this.value)" class="w-full erp-input rounded-xl p-2.5 text-sm font-black font-mono" placeholder="0.00" />
            </div>
            <div>
              <label for="inputBfINR" class="block text-[11px] font-bold erp-muted mb-1">Opening B/F (INR ₹)</label>
              <input type="number" step="any" id="inputBfINR" oninput="onSectionInput('bf','inr',this.value)" class="w-full erp-input rounded-xl p-2.5 text-sm font-black font-mono" placeholder="0.00" />
            </div>
            <div>
              <label for="inputBfXE" class="block text-[11px] font-bold erp-muted mb-1">Auto XE Rate</label>
              <input type="number" step="any" id="inputBfXE" oninput="onSectionInput('bf','xe',this.value)" class="w-full erp-input rounded-xl p-2.5 text-sm txt-close font-black font-mono" placeholder="0.0000" />
            </div>
          </div>
        </div>
        <!-- SECTION 2: REMITTANCES -->
        <div class="erp-card rounded-2xl p-4 shadow-xl">
          <div class="flex flex-wrap items-center justify-between gap-2 mb-3 border-b erp-border pb-2.5">
            <div class="flex items-center gap-2">
              <span class="w-6 h-6 rounded-lg bg-rose-500/20 text-rose-400 flex items-center justify-center text-xs font-bold">2</span>
              <h3 class="text-sm font-bold uppercase tracking-wider">Remittances (Subtracted from Balance)</h3>
            </div>
            <div id="adminRemitControls" class="flex items-center gap-1.5">
              <button type="button" onclick="addRemittanceRow(1)" class="text-xs px-2.5 py-1 rounded-lg erp-card-sub border erp-border hover:border-slate-400 font-bold transition">
                <i class="fa-solid fa-plus mr-1"></i> Add 1 Row
              </button>
              <button type="button" onclick="addRemittanceRow(5)" class="text-xs px-2.5 py-1 rounded-lg erp-card-sub border erp-border hover:border-slate-400 font-bold transition">
                <i class="fa-solid fa-plus-minus mr-1"></i> Add 5 Rows
              </button>
            </div>
          </div>
          <div class="overflow-x-auto rounded-xl border erp-border">
            <table class="w-full text-left text-xs border-collapse">
              <thead>
                <tr class="erp-table-head border-b erp-border">
                  <th class="p-2.5 w-10 text-center">#</th>
                  <th class="p-2.5 w-28">Date</th>
                  <th class="p-2.5 w-48">Description / Particulars</th>
                  <th id="thRemitFx" class="p-2.5 text-right">FX Amount</th>
                  <th class="p-2.5 text-right">INR Amount (₹)</th>
                  <th class="p-2.5 text-right">Auto XE Rate</th>
                  <th class="p-2.5 w-12 text-center">Del</th>
                </tr>
              </thead>
              <tbody id="remittanceTableBody" class="divide-y erp-border"></tbody>
              <tfoot class="erp-card-sub font-black border-t erp-border">
                <tr>
                  <td colspan="3" class="p-2.5 text-right uppercase erp-muted">Total Remittances (Less):</td>
                  <td id="subtotalRemitFX" class="p-2.5 text-right txt-remit font-mono">0.00</td>
                  <td id="subtotalRemitINR" class="p-2.5 text-right txt-remit font-mono">₹ 0.00</td>
                  <td id="subtotalRemitXE" class="p-2.5 text-right erp-muted font-mono">-</td>
                  <td></td>
                </tr>
              </tfoot>
            </table>
          </div>
        </div>
        <!-- SECTION 3: GROUP CONFIRMATION -->
        <div class="erp-card rounded-2xl p-4 shadow-xl">
          <div class="flex items-center justify-between gap-2 mb-3 border-b erp-border pb-2.5">
            <div class="flex items-center gap-2">
              <span class="w-6 h-6 rounded-lg bg-emerald-500/20 text-emerald-400 flex items-center justify-center text-xs font-bold">3</span>
              <h3 id="sec3Title" class="text-sm font-bold uppercase tracking-wider">Group Confirmation</h3>
            </div>
            <span class="text-[10px] px-2 py-0.5 rounded bg-emerald-500/10 text-emerald-400 font-bold">Auto XE Realization Active</span>
          </div>
          <div class="grid grid-cols-1 sm:grid-cols-4 gap-3">
            <div>
              <label for="inputConfDate" class="block text-[11px] font-bold erp-muted mb-1">Confirmation Date</label>
              <input type="date" id="inputConfDate" oninput="onSectionInput('conf','date',this.value)" class="w-full erp-input rounded-xl p-2.5 text-sm font-black" />
            </div>
            <div>
              <label id="lblConfFx" for="inputConfFX" class="block text-[11px] font-bold erp-muted mb-1">Confirmation FX</label>
              <input type="number" step="any" id="inputConfFX" oninput="onSectionInput('conf','fx',this.value)" class="w-full erp-input rounded-xl p-2.5 text-sm font-black font-mono" placeholder="0.00" />
            </div>
            <div>
              <label for="inputConfINR" class="block text-[11px] font-bold erp-muted mb-1">Confirmation INR (₹)</label>
              <input type="number" step="any" id="inputConfINR" oninput="onSectionInput('conf','inr',this.value)" class="w-full erp-input rounded-xl p-2.5 text-sm font-black font-mono" placeholder="0.00" />
            </div>
            <div>
              <label for="inputConfXE" class="block text-[11px] font-bold erp-muted mb-1">Confirmation XE Rate</label>
              <input type="number" step="any" id="inputConfXE" oninput="onSectionInput('conf','xe',this.value)" class="w-full erp-input rounded-xl p-2.5 text-sm txt-close font-black font-mono" placeholder="0.0000" />
            </div>
          </div>
        </div>
        <!-- SECTION 4: SUMMARY -->
        <div class="erp-card rounded-2xl p-4 shadow-xl overflow-hidden border-t-2 border-t-amber-500">
          <div class="flex items-center gap-2 mb-3 border-b erp-border pb-2.5">
            <span class="w-6 h-6 rounded-lg bg-indigo-500/20 text-indigo-400 flex items-center justify-center text-xs font-bold">4</span>
            <h3 class="text-sm font-bold uppercase tracking-wider">Summary, Ledger Closing & Forex Realization</h3>
          </div>
          <div class="overflow-x-auto rounded-xl border erp-border">
            <table class="w-full text-left text-xs border-collapse">
              <thead>
                <tr class="erp-table-head border-b erp-border font-extrabold">
                  <th class="p-3 w-1/3">Reconciliation Item</th>
                  <th id="thSummFx" class="p-3 text-right w-1/5">Foreign Currency (FX)</th>
                  <th class="p-3 text-right w-1/5">Amount in INR (₹)</th>
                  <th class="p-3 text-right w-1/5">Effective XE Rate</th>
                </tr>
              </thead>
              <tbody class="divide-y erp-border text-sm font-semibold">
                <tr class="erp-card-sub/40 font-bold">
                  <td class="p-3 font-extrabold">
                    <div class="flex items-center gap-2">
                      <i class="fa-solid fa-calculator text-blue-400"></i>
                      <span>TOTAL AMOUNT (B/F - Remittances + Confirmation)</span>
                    </div>
                  </td>
                  <td id="sec4TotalFX" class="p-3 text-right font-black font-mono txt-conf">0.00</td>
                  <td id="sec4TotalINR" class="p-3 text-right font-black font-mono txt-conf">₹ 0.00</td>
                  <td id="sec4TotalXE" class="p-3 text-right font-bold font-mono txt-close">0.0000</td>
                </tr>
                <tr class="erp-card-sub/70 border-t border-b border-amber-500/40">
                  <td class="p-3 font-extrabold txt-close">
                    <div class="flex items-center gap-2">
                      <i class="fa-solid fa-vault"></i><span>LEDGER CLOSING BALANCE</span>
                    </div>
                    <span class="text-[10px] font-normal erp-muted block ml-6">Auto carry-forwarded to next month on save</span>
                  </td>
                  <td id="sec4LedgerFX" class="p-3 text-right font-black font-mono txt-close">0.00</td>
                  <td id="sec4LedgerINR" class="p-3 text-right font-black font-mono txt-close">₹ 0.00</td>
                  <td id="sec4LedgerXE" class="p-3 text-right font-bold font-mono txt-close">0.0000</td>
                </tr>
                <tr id="sec4ForexRow" class="erp-card-sub/30 font-black">
                  <td class="p-3">
                    <div class="flex items-center gap-2">
                      <i id="sec4ForexIcon" class="fa-solid fa-circle-dollar-to-slot text-emerald-400"></i>
                      <span id="sec4ForexLabel" class="txt-profit font-extrabold">FOREX PROFIT</span>
                    </div>
                    <span class="text-[10px] font-normal erp-muted block ml-6">Variance between Ledger Closing Value and Total INR</span>
                  </td>
                  <td class="p-3 text-right erp-muted font-mono">-</td>
                  <td id="sec4ForexINR" class="p-3 text-right text-base font-black font-mono txt-profit">- ₹ 0.00</td>
                  <td class="p-3 text-right erp-muted font-mono">-</td>
                </tr>
              </tbody>
            </table>
          </div>
          <div class="mt-6 pt-4 border-t erp-border flex flex-wrap items-center justify-between gap-3">
            <div class="text-xs erp-muted flex items-center gap-2">
              <i class="fa-solid fa-shield-check text-emerald-400"></i>
              <span>Values in minus (-) auto-calculate XE. Changes are saved only when you click Save.</span>
            </div>
            <div class="flex items-center gap-2">
              <button type="button" onclick="switchToMonthlyLauncher()" class="px-4 py-2.5 rounded-xl erp-card-sub border erp-border hover:border-slate-400 font-bold text-xs transition">
                Back to Selector
              </button>
              <button type="button" id="btnSaveData" onclick="saveDataAndGoToDashboard()" class="px-6 py-2.5 rounded-xl bg-gradient-to-r from-emerald-600 to-teal-600 hover:from-emerald-500 hover:to-teal-500 text-white font-black text-xs shadow-lg shadow-emerald-600/30 flex items-center gap-2 transition">
                <i class="fa-solid fa-floppy-disk text-sm"></i>
                <span>SAVE DATA & GO TO DASHBOARD</span>
              </button>
            </div>
          </div>
        </div>
      </div>
    </main>
  </div>
  <!-- ADD GROUP MODAL (ADMIN ONLY) -->
  <div id="addGroupModal" class="hidden fixed inset-0 z-50 flex items-center justify-center p-4 bg-black/80 backdrop-blur-sm">
    <div class="erp-card rounded-2xl max-w-sm w-full p-6 shadow-2xl relative border erp-border">
      <button type="button" onclick="closeAddGroupModal()" class="absolute top-4 right-4 erp-muted hover:text-white">
        <i class="fa-solid fa-xmark text-lg"></i>
      </button>
      <div class="text-center mb-4">
        <div class="w-12 h-12 rounded-xl bg-blue-500/20 text-blue-400 inline-flex items-center justify-center text-xl mb-2">
          <i class="fa-solid fa-folder-plus"></i>
        </div>
        <h3 class="text-base font-bold">Add Confirmation Group</h3>
        <p class="text-xs erp-muted">Register a new branch or sister entity</p>
      </div>
      <form onsubmit="handleAddGroupSubmit(event)" class="space-y-3">
        <div>
          <label for="newGroupName" class="block text-xs font-semibold erp-muted mb-1">Group Name</label>
          <input type="text" id="newGroupName" required maxlength="60" placeholder="e.g. London Group Confirmation" class="w-full px-3 py-2 erp-input rounded-xl text-xs font-bold" />
        </div>
        <div>
          <label for="newGroupCurr" class="block text-xs font-semibold erp-muted mb-1">Base Currency Code</label>
          <select id="newGroupCurr" class="w-full px-3 py-2 erp-input rounded-xl text-xs font-bold">
            <option value="AED">AED (UAE Dirham)</option>
            <option value="USD">USD (US Dollar)</option>
            <option value="XOF">XOF (West African Franc)</option>
            <option value="EUR">EUR (Euro)</option>
            <option value="GBP">GBP (British Pound)</option>
            <option value="SAR">SAR (Saudi Riyal)</option>
            <option value="INR">INR (Indian Rupee)</option>
          </select>
        </div>
        <div class="pt-2 flex gap-2">
          <button type="button" onclick="closeAddGroupModal()" class="w-1/2 py-2 rounded-xl erp-card-sub border erp-border text-xs font-bold">Cancel</button>
          <button type="submit" class="w-1/2 py-2 rounded-xl bg-blue-600 hover:bg-blue-500 text-white text-xs font-bold shadow">Create Group</button>
        </div>
      </form>
    </div>
  </div>
  <div id="toastContainer" class="fixed bottom-4 right-4 z-50 flex flex-col gap-2 pointer-events-none"></div>
  <!-- ========================================== -->
  <!-- JAVASCRIPT APPLICATION LOGIC               -->
  <!-- ========================================== -->
  <script>
    // ==========================================================
    // CONSTANTS
    // ==========================================================
    const DB_USERS_KEY   = 'branch_erp_users_v96';
    const DB_SESSION_KEY = 'branch_erp_session_v96';
    const DB_THEME_KEY   = 'branch_erp_theme_v96';
    const DB_FONT_KEY    = 'branch_erp_font_v10';
    const DB_GROUPS_KEY  = 'branch_groups_v96';
    const DB_GROUP_CURR  = 'branch_group_curr_v96';
    const DB_REMIT_KEY   = 'branch_remittances_v96';
    const DB_CONF_KEY    = 'branch_confirmations_v96';
    const DB_BF_KEY      = 'branch_top_bf_v96';
    const DB_AVG_XE_KEY  = 'branch_avg_xe_v96';
    const MASTER_RESET_PIN    = '8888';
    const MIN_PASSWORD_LENGTH = 6;
    const MAX_LOGIN_ATTEMPTS  = 5;
    const LOGIN_LOCK_MS       = 30000;
    const MONTHS = ['January','February','March','April','May','June','July','August','September','October','November','December'];
    const THEMES = ['royal-navy','bloomberg','nordic-light','emerald-vault','titanium-slate','parchment-warm'];
    const FONTS  = ['inter','poppins','jakarta','jetbrains','roboto'];
    const DEFAULT_USERS = [
      { username: 'admin',  password: '123', name: 'System Administrator', role: 'admin' },
      { username: 'viewer', password: '123', name: 'Auditor / Viewer',     role: 'viewer' }
    ];
    const DEFAULT_GROUPS = ['Dubai Group Confirmation', 'Niamey Group Confirmation', 'India Group Confirmation'];
    const DEFAULT_CURRENCIES = {
      'Dubai Group Confirmation': 'AED',
      'Niamey Group Confirmation': 'XOF',
      'India Group Confirmation': 'INR'
    };
    // ==========================================================
    // STATE
    // ==========================================================
    let currentUser = null;
    let currentGroup = DEFAULT_GROUPS[0];
    let currentYear = 2025;
    let currentMonthIndex = 0;
    let welcomeTimeout = null;
    let welcomeActive = false;
    let loginFailures = 0;
    let loginLockedUntil = 0;
    let usersDB = [], groupsDB = [], groupCurrDB = {};
    let remitDB = {}, confDB = {}, topBfDB = {}, avgXeDB = {};
    let liveSheet = {
      bf:   { fx: '0', inr: '0', xe: '0' },
      conf: { date: '', fx: '0', inr: '0', xe: '0' },
      remittances: [],
      monthlyAvgXE: '',
      totalFX: 0, totalINR: 0, totalXE: 0,
      ledgerCloseFX: 0, ledgerCloseINR: 0, ledgerCloseXE: 0,
      forexDiffINR: 0
    };
    const charts = {};
    // ==========================================================
    // HELPERS
    // ==========================================================
    const clone = obj => JSON.parse(JSON.stringify(obj));
    const num = v => { const n = parseFloat(v); return Number.isFinite(n) ? n : 0; };
    const numOrBlank = v => (v === '' || v === null || v === undefined) ? '' : num(v);
    const round2 = v => (Number((Number.isFinite(v) ? v : 0).toFixed(2)) || 0);
    const round4 = v => (Number((Number.isFinite(v) ? v : 0).toFixed(4)) || 0);
    const monthKey = (g, y, m) => `${g}_${y}_${m}`;
    const getCurr = g => groupCurrDB[g] || 'AED';
    const isViewer = () => !!currentUser && currentUser.role === 'viewer';
    const isAppVisible = () => !document.getElementById('appContainer').classList.contains('hidden');
    const isDashVisible = () => isAppVisible() && !document.getElementById('viewDashboard').classList.contains('hidden');
    function formatNumber(val) {
      let n = parseFloat(val);
      if (!Number.isFinite(n)) return '0.00';
      if (Math.abs(n) < 0.005) n = 0;
      return n.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    }
    function escapeHtml(str) {
      if (str === null || str === undefined) return '';
      return String(str)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
    }
    function sanitizeFileName(s) {
      return String(s).replace(/[\\/:*?"<>|]+/g, '_').trim();
    }
    function setText(id, text) {
      const el = document.getElementById(id);
      if (el) el.textContent = text;
    }
    function setInputValue(id, value, force = false) {
      const el = document.getElementById(id);
      if (!el) return;
      if (!force && el === document.activeElement) return;
      el.value = value ?? '';
    }
    function requireLib(name, obj) {
      if (typeof obj === 'undefined') {
        showToast(`${name} library could not load. Check your internet connection.`, 'error');
        return false;
      }
      return true;
    }
    // ==========================================================
    // STORAGE
    // ==========================================================
    function readStore(key, legacyKey, fallback) {
      try {
        let raw = localStorage.getItem(key);
        if (raw === null && legacyKey) raw = localStorage.getItem(legacyKey);
        if (raw === null) return fallback;
        const parsed = JSON.parse(raw);
        return parsed ?? fallback;
      } catch (err) {
        console.warn('Storage read failed for', key, err);
        return fallback;
      }
    }
    function writeStore(key, value) {
      try {
        localStorage.setItem(key, JSON.stringify(value));
        return true;
      } catch (err) {
        showToast('Could not save to browser storage (it may be full).', 'error');
        return false;
      }
    }
    function persistReconciliationData() {
      const results = [
        writeStore(DB_BF_KEY, topBfDB),
        writeStore(DB_REMIT_KEY, remitDB),
        writeStore(DB_CONF_KEY, confDB),
        writeStore(DB_AVG_XE_KEY, avgXeDB)
      ];
      return results.every(Boolean);
    }
    function initDatabase() {
      usersDB = readStore(DB_USERS_KEY, 'branch_erp_users_v95', clone(DEFAULT_USERS));
      if (!Array.isArray(usersDB) || usersDB.length === 0) usersDB = clone(DEFAULT_USERS);
      groupsDB = readStore(DB_GROUPS_KEY, 'branch_groups_v95', clone(DEFAULT_GROUPS));
      if (!Array.isArray(groupsDB) || groupsDB.length === 0) groupsDB = clone(DEFAULT_GROUPS);
      groupCurrDB = readStore(DB_GROUP_CURR, 'branch_group_curr_v95', clone(DEFAULT_CURRENCIES));
      if (typeof groupCurrDB !== 'object' || groupCurrDB === null) groupCurrDB = clone(DEFAULT_CURRENCIES);
      remitDB = readStore(DB_REMIT_KEY, 'branch_remittances_v95', {});
      confDB  = readStore(DB_CONF_KEY,  'branch_confirmations_v95', {});
      topBfDB = readStore(DB_BF_KEY,    'branch_top_bf_v95', {});
      avgXeDB = readStore(DB_AVG_XE_KEY,'branch_avg_xe_v95', {});
      writeStore(DB_USERS_KEY, usersDB);
      if (!groupsDB.includes(currentGroup)) currentGroup = groupsDB[0];
    }
    // ==========================================================
    // INIT
    // ==========================================================
    document.addEventListener('DOMContentLoaded', () => {
      initDatabase();
      populateDropdowns();
      loadThemeAndFont();
      checkActiveSession();
    });
    document.addEventListener('wheel', e => {
      const t = e.target;
      if (t instanceof HTMLInputElement && t.type === 'number' && document.activeElement === t) {
        t.blur();
      }
    }, { passive: true });
    document.addEventListener('keydown', e => {
      if (e.key === 'Escape') {
        closeForgotPasswordModal();
        closeProfileModal();
        closeAddGroupModal();
      }
    });
    function populateDropdowns() {
      document.getElementById('launchMonthSelect').innerHTML =
        MONTHS.map((m, idx) => `<option value="${idx}">${m}</option>`).join('');
      syncGroupDropdowns();
    }
    function syncGroupDropdowns() {
      const dashSel = document.getElementById('dashGroupSelect');
      const launchSel = document.getElementById('launchGroupSelect');
      const optionsHtml = groupsDB.map(g =>
        `<option value="${escapeHtml(g)}">${escapeHtml(g)} (${escapeHtml(getCurr(g))})</option>`
      ).join('');
      dashSel.innerHTML = optionsHtml;
      launchSel.innerHTML = optionsHtml;
      if (!groupsDB.includes(currentGroup)) currentGroup = groupsDB[0];
      dashSel.value = currentGroup;
      launchSel.value = currentGroup;
      updateLauncherBadge();
    }
    function updateLauncherBadge() {
      const grp = document.getElementById('launchGroupSelect').value;
      document.getElementById('launcherBadgeInfo').innerHTML =
        `Currency: <b>${escapeHtml(getCurr(grp))}</b> | Entity: <b>${escapeHtml(grp)}</b>`;
    }
    function onLauncherGroupChange() {
      updateLauncherBadge();
    }
    function updateHeaderSubtitle(text) {
      setText('headerSubTitle', text);
    }
    // ==========================================================
    // THEME & FONT
    // ==========================================================
    function loadThemeAndFont() {
      const savedTheme = localStorage.getItem(DB_THEME_KEY);
      const savedFont = localStorage.getItem(DB_FONT_KEY);
      applyTheme(THEMES.includes(savedTheme) ? savedTheme : 'royal-navy');
      applyFont(FONTS.includes(savedFont) ? savedFont : 'inter');
    }
    function applyTheme(themeKey) {
      if (!THEMES.includes(themeKey)) return;
      localStorage.setItem(DB_THEME_KEY, themeKey);
      const body = document.getElementById('appBody');
      body.className = body.className.replace(/\btheme-[a-z0-9-]+/g, '').trim() + ` theme-${themeKey}`;
      document.getElementById('loginThemeSelect').value = themeKey;
      document.getElementById('appThemeSelect').value = themeKey;
      if (isDashVisible()) refreshDashboard();
    }
    function applyFont(fontKey) {
      if (!FONTS.includes(fontKey)) return;
      localStorage.setItem(DB_FONT_KEY, fontKey);
      const body = document.getElementById('appBody');
      body.className = body.className.replace(/\bfont-(inter|poppins|jakarta|jetbrains|roboto)\b/g, '').trim() + ` font-${fontKey}`;
      document.getElementById('loginFontSelect').value = fontKey;
      document.getElementById('appFontSelect').value = fontKey;
      if (isDashVisible()) refreshDashboard();
    }
    // ==========================================================
    // WELCOME SCREEN, SESSION & LOGIN
    // ==========================================================
    function triggerAnimatedWelcome(userName, userRole) {
      if (welcomeActive) return;
      welcomeActive = true;
      const ws = document.getElementById('welcomeScreen');
      const box = document.getElementById('welcomeBox');
      const progress = document.getElementById('welcomeProgress');
      document.getElementById('welcomeUserName').textContent = userName;
      document.getElementById('welcomeRoleBadge').textContent = `${String(userRole).toUpperCase()} ACCESS`;
      progress.style.transition = 'none';
      progress.style.width = '0%';
      box.classList.remove('scale-100');
      box.classList.add('scale-95');
      ws.classList.remove('hidden', 'opacity-0');
      setTimeout(() => {
        box.classList.remove('scale-95');
        box.classList.add('scale-100');
        progress.style.transition = '';
        progress.style.width = '100%';
      }, 50);
      welcomeTimeout = setTimeout(dismissWelcomeScreen, 2300);
    }
    function dismissWelcomeScreen() {
      if (!welcomeActive) return;
      welcomeActive = false;
      clearTimeout(welcomeTimeout);
      const ws = document.getElementById('welcomeScreen');
      const box = document.getElementById('welcomeBox');
      box.classList.remove('scale-100');
      box.classList.add('scale-95');
      ws.classList.add('opacity-0');
      setTimeout(() => {
        ws.classList.add('hidden');
        ws.classList.remove('opacity-0');
        showApp();
      }, 350);
    }
    function saveSession(user) {
      currentUser = { username: user.username, name: user.name, role: user.role };
      sessionStorage.setItem(DB_SESSION_KEY, JSON.stringify(currentUser));
    }
    function checkActiveSession() {
      try {
        const sess = JSON.parse(sessionStorage.getItem(DB_SESSION_KEY) || 'null');
        const user = sess && usersDB.find(u => u.username === sess.username);
        if (user) {
          saveSession(user);
          showApp();
          return;
        }
      } catch (err) { /* ignore broken session */ }
      sessionStorage.removeItem(DB_SESSION_KEY);
      showLogin();
    }
    function showLogin() {
      document.getElementById('loginScreen').classList.remove('hidden');
      document.getElementById('appContainer').classList.add('hidden');
    }
    function showApp() {
      document.getElementById('loginScreen').classList.add('hidden');
      document.getElementById('appContainer').classList.remove('hidden');
      updateRoleHeaderUI();
      switchToDashboard();
    }
    function updateRoleHeaderUI() {
      if (!currentUser) return;
      const uname = currentUser.username.toUpperCase();
      document.getElementById('userRoleText').textContent =
        isViewer() ? `${uname} (VIEWER)` : `${uname} (ADMIN)`;
      document.getElementById('adminGroupActions').classList.toggle('hidden', isViewer());
    }
    function handleLoginSubmit(e) {
      e.preventDefault();
      const now = Date.now();
      if (now < loginLockedUntil) {
        const secs = Math.ceil((loginLockedUntil - now) / 1000);
        showToast(`Too many failed attempts. Try again in ${secs} seconds.`, 'error');
        return;
      }
      const u = document.getElementById('loginUsername').value.trim().toLowerCase();
      const p = document.getElementById('loginPassword').value;
      const user = usersDB.find(x => String(x.username).toLowerCase() === u);
      if (!user || user.password !== p) {
        loginFailures++;
        if (loginFailures >= MAX_LOGIN_ATTEMPTS) {
          loginFailures = 0;
          loginLockedUntil = now + LOGIN_LOCK_MS;
          showToast('Too many failed attempts. Locked for 30 seconds.', 'error');
        } else {
          showToast('Invalid username or password.', 'error');
        }
        document.getElementById('loginPassword').value = '';
        return;
      }
      loginFailures = 0;
      saveSession(user);
      triggerAnimatedWelcome(user.name || user.username, user.role);
    }
    function fillQuickLogin(role) {
      const targetUser = usersDB.find(u => u.role === role);
      if (targetUser) {
        document.getElementById('loginUsername').value = targetUser.username;
        document.getElementById('loginPassword').value = '';
        document.getElementById('loginPassword').focus();
      }
    }
    function togglePasswordVisibility(fieldId, iconId) {
      const field = document.getElementById(fieldId);
      const icon = document.getElementById(iconId);
      if (field.type === 'password') {
        field.type = 'text';
        icon.classList.replace('fa-eye', 'fa-eye-slash');
      } else {
        field.type = 'password';
        icon.classList.replace('fa-eye-slash', 'fa-eye');
      }
    }
    function handleLogout() {
      sessionStorage.removeItem(DB_SESSION_KEY);
      currentUser = null;
      document.getElementById('loginUsername').value = '';
      document.getElementById('loginPassword').value = '';
      showLogin();
      showToast('Logged out successfully.', 'info');
    }
    // ==========================================================
    // PROFILE & PASSWORD
    // ==========================================================
    function openProfileModal() {
      if (!currentUser) return;
      document.getElementById('profRoleInput').value = currentUser.role.toUpperCase();
      document.getElementById('profNameInput').value = currentUser.name || '';
      document.getElementById('profUsernameInput').value = currentUser.username || '';
      document.getElementById('profileModal').classList.remove('hidden');
    }
    function closeProfileModal() {
      document.getElementById('profileModal').classList.add('hidden');
    }
    function handleProfileUpdate(e) {
      e.preventDefault();
      const newName = document.getElementById('profNameInput').value.trim();
      const newUsername = document.getElementById('profUsernameInput').value.trim().toLowerCase();
      if (!newName || !newUsername) {
        showToast('Name and Username are required.', 'error');
        return;
      }
      if (!/^[a-z0-9._-]{3,30}$/.test(newUsername)) {
        showToast('Username must be 3-30 characters: letters, numbers, dot, underscore or hyphen.', 'error');
        return;
      }
      const conflict = usersDB.find(u => u.username.toLowerCase() === newUsername && u.role !== currentUser.role);
      if (conflict) {
        showToast(`Username "${newUsername}" is already taken. Choose another.`, 'error');
        return;
      }
      const idx = usersDB.findIndex(u => u.role === currentUser.role);
      if (idx === -1) {
        showToast('User not found.', 'error');
        return;
      }
      usersDB[idx].name = newName;
      usersDB[idx].username = newUsername;
      if (!writeStore(DB_USERS_KEY, usersDB)) return;
      saveSession(usersDB[idx]);
      updateRoleHeaderUI();
      closeProfileModal();
      showToast(`Profile updated! Your new username is: ${newUsername}`, 'success');
    }
    function openForgotPasswordModal() {
      document.getElementById('resetPinInput').value = '';
      document.getElementById('resetNewPassword').value = '';
      document.getElementById('resetUserSelect').innerHTML = usersDB.map(u =>
        `<option value="${escapeHtml(u.username)}">${escapeHtml(u.name)} (${escapeHtml(u.username)} - ${escapeHtml(String(u.role).toUpperCase())})</option>`
      ).join('');
      document.getElementById('forgotPasswordModal').classList.remove('hidden');
    }
    function closeForgotPasswordModal() {
      document.getElementById('forgotPasswordModal').classList.add('hidden');
    }
    function handleResetPassword(e) {
      e.preventDefault();
      const username = document.getElementById('resetUserSelect').value;
      const pin = document.getElementById('resetPinInput').value.trim();
      const newPass = document.getElementById('resetNewPassword').value;
      if (pin !== MASTER_RESET_PIN) {
        showToast('Invalid Security PIN! Please check.', 'error');
        return;
      }
      if (newPass.length < MIN_PASSWORD_LENGTH) {
        showToast(`New password must be at least ${MIN_PASSWORD_LENGTH} characters.`, 'error');
        return;
      }
      const idx = usersDB.findIndex(u => u.username === username);
      if (idx === -1) {
        showToast('User not found.', 'error');
        return;
      }
      usersDB[idx].password = newPass;
      if (!writeStore(DB_USERS_KEY, usersDB)) return;
      loginFailures = 0;
      loginLockedUntil = 0;
      showToast(`Password updated for ${username}. Please log in.`, 'success');
      closeForgotPasswordModal();
      document.getElementById('resetPinInput').value = '';
      document.getElementById('resetNewPassword').value = '';
      document.getElementById('loginUsername').value = username;
      document.getElementById('loginPassword').value = '';
      document.getElementById('loginPassword').focus();
    }
    // ==========================================================
    // GROUP MANAGEMENT
    // ==========================================================
    function openAddGroupModal() {
      if (isViewer()) return;
      document.getElementById('newGroupName').value = '';
      document.getElementById('addGroupModal').classList.remove('hidden');
    }
    function closeAddGroupModal() {
      document.getElementById('addGroupModal').classList.add('hidden');
    }
    function handleAddGroupSubmit(e) {
      e.preventDefault();
      if (isViewer()) return;
      const name = document.getElementById('newGroupName').value.trim().replace(/\s+/g, ' ');
      const curr = document.getElementById('newGroupCurr').value;
      if (!name) return;
      if (groupsDB.some(g => g.toLowerCase() === name.toLowerCase())) {
        showToast('Group name already exists!', 'error');
        return;
      }
      groupsDB.push(name);
      groupCurrDB[name] = curr;
      const ok = writeStore(DB_GROUPS_KEY, groupsDB) && writeStore(DB_GROUP_CURR, groupCurrDB);
      if (!ok) return;
      currentGroup = name;
      syncGroupDropdowns();
      closeAddGroupModal();
      showToast(`Group "${name}" created with currency ${curr}`, 'success');
      refreshDashboard();
    }
    function deleteCurrentGroup() {
      if (isViewer()) return;
      if (groupsDB.length <= 1) {
        showToast('At least one group must remain.', 'error');
        return;
      }
      if (!confirm(`Delete group "${currentGroup}" AND all its saved monthly data? This cannot be undone.`)) return;
      const deleted = currentGroup;
      const prefix = `${deleted}_`;
      const isOwnKey = k => k.startsWith(prefix) && /^\d{4}_\d{1,2}$/.test(k.slice(prefix.length));
      [topBfDB, remitDB, confDB, avgXeDB].forEach(db => {
        Object.keys(db).forEach(k => { if (isOwnKey(k)) delete db[k]; });
      });
      groupsDB = groupsDB.filter(g => g !== deleted);
      delete groupCurrDB[deleted];
      const ok = writeStore(DB_GROUPS_KEY, groupsDB)
        && writeStore(DB_GROUP_CURR, groupCurrDB)
        && persistReconciliationData();
      if (!ok) return;
      currentGroup = groupsDB[0];
      syncGroupDropdowns();
      showToast(`Group "${deleted}" and its data deleted.`, 'info');
      refreshDashboard();
    }
    // ==========================================================
    // VIEW SWITCHING
    // ==========================================================
    function setNavActive(mode) {
      const activeCls = 'px-3 py-1.5 rounded-lg font-bold transition flex items-center gap-1.5 bg-blue-600 text-white';
      const idleCls = 'px-3 py-1.5 rounded-lg font-bold transition flex items-center gap-1.5 text-slate-400 hover:text-white';
      document.getElementById('navDashboardBtn').className = mode === 'dashboard' ? activeCls : idleCls;
      document.getElementById('navMonthlyBtn').className = mode === 'dashboard' ? idleCls : activeCls;
    }
    function switchToDashboard() {
      document.getElementById('viewDashboard').classList.remove('hidden');
      document.getElementById('viewMonthlyLauncher').classList.add('hidden');
      document.getElementById('viewMonthlyWorksheet').classList.add('hidden');
      setNavActive('dashboard');
      document.getElementById('dashGroupSelect').value = currentGroup;
      document.getElementById('dashYearSelect').value = String(currentYear);
      updateHeaderSubtitle(`Executive Dashboard: ${currentGroup} - FY ${currentYear}`);
      refreshDashboard();
    }
    function switchToMonthlyLauncher() {
      document.getElementById('viewDashboard').classList.add('hidden');
      document.getElementById('viewMonthlyLauncher').classList.remove('hidden');
      document.getElementById('viewMonthlyWorksheet').classList.add('hidden');
      setNavActive('monthly');
      updateHeaderSubtitle('Period Selection - Monthly Entry Worksheet');
      document.getElementById('launchGroupSelect').value = currentGroup;
      document.getElementById('launchYearSelect').value = String(currentYear);
      document.getElementById('launchMonthSelect').value = String(currentMonthIndex);
      updateLauncherBadge();
    }
    function handleProceedToWorksheet(e) {
      e.preventDefault();
      openDirectWorksheet(
        document.getElementById('launchGroupSelect').value,
        parseInt(document.getElementById('launchYearSelect').value, 10),
        parseInt(document.getElementById('launchMonthSelect').value, 10)
      );
    }
    function openDirectWorksheet(group, year, monthIdx) {
      currentGroup = group;
      currentYear = year;
      currentMonthIndex = monthIdx;
      document.getElementById('viewDashboard').classList.add('hidden');
      document.getElementById('viewMonthlyLauncher').classList.add('hidden');
      document.getElementById('viewMonthlyWorksheet').classList.remove('hidden');
      setNavActive('monthly');
      setText('sheetActiveGroupLabel', currentGroup);
      setText('sheetActivePeriodLabel', `${MONTHS[currentMonthIndex]} ${currentYear}`);
      updateHeaderSubtitle(`Worksheet: ${currentGroup} - ${MONTHS[currentMonthIndex]} ${currentYear}`);
      loadMonthlySheetData();
    }
    function openMonthFromDashboard(monthIdx) {
      openDirectWorksheet(currentGroup, currentYear, monthIdx);
    }
    // ==========================================================
    // RECONCILIATION MATH
    // ==========================================================
    function reconcile({ bfFX, bfINR, remitFX, remitINR, confFX, confINR, confXE, avgXE }) {
      const totalFX = round2(bfFX - remitFX + confFX);
      const totalINR = round2(bfINR - remitINR + confINR);
      const totalXE = totalFX !== 0 ? round4(Math.abs(totalINR / totalFX)) : 0;
      const cXE = Math.abs(confXE);
      const aXE = Math.abs(avgXE);
      const effectiveXE = cXE > 0 ? cXE : (aXE > 0 ? aXE : totalXE);
      const ledgerCloseFX = totalFX;
      const ledgerCloseINR = round2(ledgerCloseFX * effectiveXE);
      const ledgerCloseXE = effectiveXE;
      const forexDiffINR = round2(ledgerCloseINR - totalINR);
      return { totalFX, totalINR, totalXE, ledgerCloseFX, ledgerCloseINR, ledgerCloseXE, forexDiffINR };
    }
    function computeMonth(group, year, month) {
      const key = monthKey(group, year, month);
      const bf = topBfDB[key] || {};
      const bfFX = num(bf.fx);
      const bfINR = num(bf.inr);
      const bfXE = Math.abs(num(bf.xe)) || (bfFX !== 0 ? Math.abs(bfINR / bfFX) : 0);
      const remits = Array.isArray(remitDB[key]) ? remitDB[key] : [];
      let remitFX = 0, remitINR = 0;
      remits.forEach(r => { remitFX += num(r.fx); remitINR += num(r.inr); });
      const cf = confDB[key] || {};
      const confFX = num(cf.fx);
      const confINR = num(cf.inr);
      const confXE = Math.abs(num(cf.xe)) || (confFX !== 0 ? Math.abs(confINR / confFX) : 0);
      const avgXE = num(avgXeDB[key]);
      const calc = reconcile({ bfFX, bfINR, remitFX, remitINR, confFX, confINR, confXE, avgXE });
      const hasData = remits.some(r => num(r.fx) !== 0 || num(r.inr) !== 0) || confFX !== 0 || confINR !== 0;
      return {
        bfFX, bfINR, bfXE,
        remitFX, remitINR,
        confFX, confINR, confXE,
        ...calc,
        hasData
      };
    }
    function getYearSummary(group, year) {
      const rows = [];
      for (let m = 0; m < 12; m++) rows.push(computeMonth(group, year, m));
      const t = { remitFX: 0, remitINR: 0, confFX: 0, confINR: 0, forexINR: 0 };
      let latest = rows[0];
      let activeCount = 0, xeSum = 0, xeCount = 0;
      let peakName = 'None', peakVol = 0;
      rows.forEach((c, m) => {
        t.remitFX += c.remitFX;
        t.remitINR += c.remitINR;
        t.confFX += c.confFX;
        t.confINR += c.confINR;
        t.forexINR += c.forexDiffINR;
        if (c.hasData) {
          activeCount++;
          latest = c;
          if (c.ledgerCloseXE > 0) { xeSum += c.ledgerCloseXE; xeCount++; }
        }
        const vol = Math.abs(c.remitINR) + Math.abs(c.confINR);
        if (vol > peakVol) { peakVol = vol; peakName = MONTHS[m]; }
      });
      return {
        rows, t, latest, activeCount,
        avgXE: xeCount > 0 ? xeSum / xeCount : 0,
        peakName, peakVol
      };
    }
    // ==========================================================
    // DASHBOARD
    // ==========================================================
    function onDashFilterChange() {
      currentGroup = document.getElementById('dashGroupSelect').value;
      currentYear = parseInt(document.getElementById('dashYearSelect').value, 10);
      updateHeaderSubtitle(`Executive Dashboard: ${currentGroup} - FY ${currentYear}`);
      refreshDashboard();
    }
    function replayDashboardAnimations() {
      refreshDashboard();
      showToast('Dashboard charts animated!', 'info');
    }
    function refreshDashboard() {
      if (!isDashVisible()) return;
      const curr = getCurr(currentGroup);
      const s = getYearSummary(currentGroup, currentYear);
      const t = s.t;
      const latest = s.latest;
      setText('kpiRemitINR', `₹ ${formatNumber(t.remitINR)}`);
      setText('kpiRemitFX', `${formatNumber(t.remitFX)} ${curr}`);
      setText('kpiConfINR', `₹ ${formatNumber(t.confINR)}`);
      setText('kpiConfFX', `${formatNumber(t.confFX)} ${curr}`);
      const fxElem = document.getElementById('kpiForexINR');
      const fxBadge = document.getElementById('kpiForexBadge');
      fxElem.textContent = `${t.forexINR < 0 ? '-' : '+'} ₹ ${formatNumber(Math.abs(t.forexINR))}`;
      if (t.forexINR <= 0) {
        fxElem.className = 'text-xl font-black txt-profit tracking-tight';
        setText('kpiForexStatus', 'Net Realized Profit');
        fxBadge.textContent = 'Gain (-)';
        fxBadge.className = 'text-[10px] px-2 py-0.5 rounded-full bg-emerald-500/15 text-emerald-400 font-semibold';
      } else {
        fxElem.className = 'text-xl font-black txt-loss tracking-tight';
        setText('kpiForexStatus', 'Net Realized Loss');
        fxBadge.textContent = 'Loss (+)';
        fxBadge.className = 'text-[10px] px-2 py-0.5 rounded-full bg-rose-500/15 text-rose-400 font-semibold';
      }
      setText('kpiClosingINR', `₹ ${formatNumber(latest.ledgerCloseINR)}`);
      setText('kpiClosingFX', `${formatNumber(latest.ledgerCloseFX)} ${curr}`);
      const pct = Math.round((s.activeCount / 12) * 100);
      setText('insightActiveMonths', `${s.activeCount} / 12 Months (${pct}%)`);
      document.getElementById('insightProgressBar').style.width = `${pct}%`;
      setText('insightAvgXE', s.avgXE > 0 ? s.avgXE.toFixed(4) : '0.0000');
      setText('insightPeakMonth', s.peakName);
      setText('insightPeakVal', s.peakVol > 0 ? `Vol: ₹ ${formatNumber(s.peakVol)}` : 'No activity');
      renderYearlyTable(s.rows);
      renderDashboardCharts(s, curr);
    }
    function renderYearlyTable(rows) {
      const tbody = document.getElementById('yearlyTableBody');
      const tfoot = document.getElementById('yearlyTableFoot');
      let totRemFX = 0, totRemINR = 0, totConfFX = 0, totConfINR = 0, totForex = 0;
      tbody.innerHTML = rows.map((r, idx) => {
        totRemFX += r.remitFX;
        totRemINR += r.remitINR;
        totConfFX += r.confFX;
        totConfINR += r.confINR;
        totForex += r.forexDiffINR;
        const forexClass = r.forexDiffINR <= 0 ? 'txt-profit' : 'txt-loss';
        const forexText = `${r.forexDiffINR < 0 ? '-' : '+'} ₹ ${formatNumber(Math.abs(r.forexDiffINR))}`;
        return `
          <tr class="hover:bg-blue-600/10 transition cursor-pointer" onclick="openMonthFromDashboard(${idx})">
            <td class="p-3 font-bold flex items-center gap-2">
              <span class="w-2.5 h-2.5 rounded-full ${r.hasData ? 'bg-emerald-400 live-dot' : 'bg-slate-400'}"></span>
              <span class="font-bold">${MONTHS[idx]}</span>
            </td>
            <td class="p-3 text-right font-mono font-bold">${formatNumber(r.bfFX)}</td>
            <td class="p-3 text-right font-mono font-bold">₹ ${formatNumber(r.bfINR)}</td>
            <td class="p-3 text-right font-mono font-bold txt-remit">${formatNumber(r.remitFX)}</td>
            <td class="p-3 text-right font-mono font-bold txt-remit">₹ ${formatNumber(r.remitINR)}</td>
            <td class="p-3 text-right font-mono font-bold txt-conf">${formatNumber(r.confFX)}</td>
            <td class="p-3 text-right font-mono font-bold txt-conf">₹ ${formatNumber(r.confINR)}</td>
            <td class="p-3 text-right font-mono font-black txt-close">${formatNumber(r.ledgerCloseFX)}</td>
            <td class="p-3 text-right font-mono font-black txt-close">₹ ${formatNumber(r.ledgerCloseINR)}</td>
            <td class="p-3 text-right font-mono font-black ${forexClass}">${forexText}</td>
            <td class="p-3 text-center">
              <button type="button" onclick="event.stopPropagation(); openMonthFromDashboard(${idx})" class="p-1 px-3 rounded-lg bg-blue-600 hover:bg-blue-500 text-white text-[10px] font-black shadow transition">Open</button>
            </td>
          </tr>`;
      }).join('');
      tfoot.innerHTML = `
        <tr class="erp-table-head">
          <td class="p-3 text-left uppercase text-amber-300 font-black">YTD TOTALS:</td>
          <td class="p-3 text-right font-mono">-</td>
          <td class="p-3 text-right font-mono">-</td>
          <td class="p-3 text-right font-mono font-black text-rose-300">${formatNumber(totRemFX)}</td>
          <td class="p-3 text-right font-mono font-black text-rose-300">₹ ${formatNumber(totRemINR)}</td>
          <td class="p-3 text-right font-mono font-black text-cyan-300">${formatNumber(totConfFX)}</td>
          <td class="p-3 text-right font-mono font-black text-cyan-300">₹ ${formatNumber(totConfINR)}</td>
          <td class="p-3 text-right font-mono font-black text-amber-300">-</td>
          <td class="p-3 text-right font-mono font-black text-amber-300">-</td>
          <td class="p-3 text-right font-mono font-black ${totForex <= 0 ? 'text-emerald-300' : 'text-rose-300'}">
            ${totForex < 0 ? '-' : '+'} ₹ ${formatNumber(Math.abs(totForex))}
          </td>
          <td></td>
        </tr>`;
    }
    function drawChart(id, config) {
      if (typeof Chart === 'undefined') return;
      const canvas = document.getElementById(id);
      if (!canvas) return;
      if (charts[id]) charts[id].destroy();
      charts[id] = new Chart(canvas, config);
    }
    function renderDashboardCharts(s, curr) {
      if (typeof Chart === 'undefined') return;
      const rows = s.rows;
      const isLight = ['nordic-light', 'parchment-warm'].includes(currentTheme());
      const textColor = isLight ? '#0f172a' : '#cbd5e1';
      const gridColor = isLight ? 'rgba(0,0,0,0.08)' : 'rgba(255,255,255,0.07)';
      const anim = { duration: 1200, easing: 'easeOutQuart' };
      const labels = MONTHS.map(m => m.substring(0, 3));
      const legend = { labels: { color: textColor, font: { size: 11, weight: 'bold' } } };
      const axes = () => ({
        x: { grid: { color: gridColor }, ticks: { color: textColor, font: { weight: 'bold' } } },
        y: { grid: { color: gridColor }, ticks: { color: textColor, font: { weight: 'bold' } } }
      });
      drawChart('chartRemitConf', {
        type: 'bar',
        data: {
          labels,
          datasets: [
            {
              label: `Remittances (${curr})`,
              data: rows.map(r => r.remitFX),
              backgroundColor: isLight ? 'rgba(190, 18, 60, 0.85)' : 'rgba(244, 63, 94, 0.85)',
              borderColor: isLight ? 'rgb(190, 18, 60)' : 'rgb(244, 63, 94)',
              borderWidth: 1.5, borderRadius: 6
            },
            {
              label: `Confirmations (${curr})`,
              data: rows.map(r => r.confFX),
              backgroundColor: isLight ? 'rgba(29, 78, 216, 0.85)' : 'rgba(56, 189, 248, 0.85)',
              borderColor: isLight ? 'rgb(29, 78, 216)' : 'rgb(56, 189, 248)',
              borderWidth: 1.5, borderRadius: 6
            }
          ]
        },
        options: { responsive: true, maintainAspectRatio: false, animation: anim, plugins: { legend }, scales: axes() }
      });
      drawChart('chartForexPL', {
        type: 'bar',
        data: {
          labels,
          datasets: [{
            label: 'Forex Realization (INR ₹)',
            data: rows.map(r => r.forexDiffINR),
            backgroundColor: rows.map(r => r.forexDiffINR <= 0
              ? (isLight ? 'rgba(4, 120, 87, 0.9)' : 'rgba(16, 185, 129, 0.85)')
              : (isLight ? 'rgba(185, 28, 28, 0.9)' : 'rgba(239, 68, 68, 0.85)')),
            borderRadius: 6
          }]
        },
        options: { responsive: true, maintainAspectRatio: false, animation: anim, plugins: { legend: { display: false } }, scales: axes() }
      });
      const mix = [Math.abs(s.t.remitINR), Math.abs(s.t.confINR), Math.abs(s.latest.ledgerCloseINR), Math.abs(s.t.forexINR)];
      const hasAny = mix.some(v => v > 0);
      drawChart('chartVolumeMix', {
        type: 'doughnut',
        data: {
          labels: ['Remittances', 'Confirmations', 'Closing Bal', 'Forex Realized'],
          datasets: [{
            data: hasAny ? mix : [1, 1, 1, 1],
            backgroundColor: ['#e11d48', '#2563eb', '#f59e0b', '#10b981'],
            borderWidth: 2,
            borderColor: isLight ? '#ffffff' : '#112240'
          }]
        },
        options: {
          responsive: true, maintainAspectRatio: false, cutout: '62%',
          plugins: { legend: { position: 'bottom', labels: { color: textColor, font: { size: 10, weight: 'bold' } } } }
        }
      });
      drawChart('chartXeTrend', {
        type: 'line',
        data: {
          labels,
          datasets: [
            {
              label: 'Confirmation XE',
              data: rows.map(r => r.confXE > 0 ? r.confXE : null),
              borderColor: '#2563eb',
              backgroundColor: 'rgba(37, 99, 235, 0.12)',
              fill: true, tension: 0.35, pointRadius: 4, spanGaps: true
            },
            {
              label: 'Closing XE',
              data: rows.map(r => (r.hasData && r.ledgerCloseXE > 0) ? r.ledgerCloseXE : null),
              borderColor: '#d97706', borderDash: [4, 4],
              tension: 0.35, pointRadius: 3, spanGaps: true
            }
          ]
        },
        options: { responsive: true, maintainAspectRatio: false, animation: anim, plugins: { legend }, scales: axes() }
      });
      drawChart('chartBalanceCurve', {
        type: 'line',
        data: {
          labels,
          datasets: [
            {
              label: `Closing FX (${curr})`,
              data: rows.map(r => r.ledgerCloseFX),
              borderColor: '#f59e0b', backgroundColor: 'rgba(245, 158, 11, 0.1)',
              fill: true, tension: 0.3, yAxisID: 'y'
            },
            {
              label: 'Closing INR (₹)',
              data: rows.map(r => r.ledgerCloseINR),
              borderColor: '#6366f1', borderDash: [5, 5],
              tension: 0.3, yAxisID: 'y1'
            }
          ]
        },
        options: {
          responsive: true, maintainAspectRatio: false, animation: anim,
          plugins: { legend },
          scales: {
            x: axes().x,
            y: { type: 'linear', position: 'left', grid: { color: gridColor }, ticks: { color: textColor, font: { weight: 'bold' } } },
            y1: { type: 'linear', position: 'right', grid: { drawOnChartArea: false }, ticks: { color: textColor, font: { weight: 'bold' } } }
          }
        }
      });
    }
    function currentTheme() {
      return document.getElementById('appBody').className.match(/\btheme-([a-z0-9-]+)/)?.[1] || 'royal-navy';
    }
    // ==========================================================
    // WORKSHEET (MONTHLY ENTRY)
    // ==========================================================
    const SECTION_IDS = {
      bf:   { fx: 'inputBfFX', inr: 'inputBfINR', xe: 'inputBfXE' },
      conf: { date: 'inputConfDate', fx: 'inputConfFX', inr: 'inputConfINR', xe: 'inputConfXE' }
    };
    function syncSectionInputs(section, force = false) {
      Object.entries(SECTION_IDS[section]).forEach(([field, id]) => {
        setInputValue(id, liveSheet[section][field], force);
      });
    }
    function autoLink(row, field) {
      const fx = num(row.fx);
      const inr = num(row.inr);
      const xe = Math.abs(num(row.xe));
      if (field === 'fx') {
        if (fx === 0) return;
        if (inr !== 0) row.xe = Math.abs(inr / fx).toFixed(4);
        else if (xe !== 0) row.inr = (fx * xe).toFixed(2);
      } else if (field === 'inr') {
        if (fx !== 0 && inr !== 0) row.xe = Math.abs(inr / fx).toFixed(4);
      } else if (field === 'xe') {
        if (fx !== 0 && xe !== 0) row.inr = (fx * xe).toFixed(2);
      }
    }
    function loadMonthlySheetData() {
      const key = monthKey(currentGroup, currentYear, currentMonthIndex);
      const curr = getCurr(currentGroup);
      setText('lblBfFx', `Opening B/F (${curr})`);
      setText('thRemitFx', `FX Amount (${curr})`);
      setText('lblConfFx', `Confirmation (${curr})`);
      setText('sec3Title', `${currentGroup} - ${MONTHS[currentMonthIndex]} ${currentYear}`);
      setText('thSummFx', `Foreign Currency (${curr})`);
      liveSheet.monthlyAvgXE = avgXeDB[key] ? String(avgXeDB[key]) : '';
      document.getElementById('sheetAvgXeInput').value = liveSheet.monthlyAvgXE;
      const bf = topBfDB[key] || {};
      liveSheet.bf = { fx: String(bf.fx || '0'), inr: String(bf.inr || '0'), xe: String(bf.xe || '0') };
      syncSectionInputs('bf', true);
      const storedRemits = Array.isArray(remitDB[key]) ? remitDB[key] : [];
      if (storedRemits.length === 0) {
        liveSheet.remittances = ['1', '2', '3', '4'].map(n => ({ date: '', desc: `Remittance Trf ${n}`, fx: '', inr: '', xe: '' }));
      } else {
        liveSheet.remittances = storedRemits.map(r => ({
          date: r.date || '',
          desc: r.desc || '',
          fx: String(r.fx ?? ''),
          inr: String(r.inr ?? ''),
          xe: String(r.xe ?? '')
        }));
      }
      renderRemittanceTableRows();
      const cf = confDB[key] || {};
      liveSheet.conf = {
        date: cf.date || '',
        fx: String(cf.fx || '0'),
        inr: String(cf.inr || '0'),
        xe: String(cf.xe || '0')
      };
      syncSectionInputs('conf', true);
      enforceViewerPermissions();
      recalcLiveSheet();
    }
    function enforceViewerPermissions() {
      const viewer = isViewer();
      document.getElementById('viewerNoticeBanner').classList.toggle('hidden', !viewer);
      document.getElementById('btnSaveData').classList.toggle('hidden', viewer);
      document.getElementById('btnRePullOpening').classList.toggle('hidden', viewer);
      document.getElementById('adminRemitControls').classList.toggle('hidden', viewer);
      document.querySelectorAll('#viewMonthlyWorksheet input').forEach(inp => {
        inp.disabled = viewer;
        inp.classList.toggle('cursor-not-allowed', viewer);
      });
    }
    function onAvgXeInput(val) {
      liveSheet.monthlyAvgXE = val;
      recalcLiveSheet();
    }
    function onSectionInput(section, field, val) {
      if (isViewer()) return;
      liveSheet[section][field] = val;
      if (field !== 'date') autoLink(liveSheet[section], field);
      syncSectionInputs(section);
      recalcLiveSheet();
    }
    function renderRemittanceTableRows() {
      const tbody = document.getElementById('remittanceTableBody');
      const viewer = isViewer();
      const dis = viewer ? 'disabled' : '';
      tbody.innerHTML = liveSheet.remittances.map((row, idx) => `
        <tr class="hover:bg-blue-600/5">
          <td class="p-2 text-center erp-muted font-bold">${idx + 1}</td>
          <td class="p-1.5">
            <input type="date" value="${escapeHtml(row.date)}" oninput="onRemitCellChange(${idx}, 'date', this.value)" ${dis} class="w-full erp-input rounded px-2 py-1 text-xs font-bold" />
          </td>
          <td class="p-1.5">
            <input type="text" value="${escapeHtml(row.desc)}" oninput="onRemitCellChange(${idx}, 'desc', this.value)" ${dis} placeholder="Particulars" class="w-full erp-input rounded px-2 py-1 text-xs font-bold" />
          </td>
          <td class="p-1.5">
            <input type="number" step="any" id="remit_fx_${idx}" value="${escapeHtml(row.fx)}" oninput="onRemitCellChange(${idx}, 'fx', this.value)" ${dis} placeholder="0.00" class="w-full text-right erp-input rounded px-2 py-1 text-xs font-black font-mono txt-remit" />
          </td>
          <td class="p-1.5">
            <input type="number" step="any" id="remit_inr_${idx}" value="${escapeHtml(row.inr)}" oninput="onRemitCellChange(${idx}, 'inr', this.value)" ${dis} placeholder="0.00" class="w-full text-right erp-input rounded px-2 py-1 text-xs font-black font-mono txt-remit" />
          </td>
          <td class="p-1.5">
            <input type="number" step="any" id="remit_xe_${idx}" value="${escapeHtml(row.xe)}" oninput="onRemitCellChange(${idx}, 'xe', this.value)" ${dis} placeholder="0.0000" class="w-full text-right erp-input rounded px-2 py-1 text-xs font-black font-mono txt-close" />
          </td>
          <td class="p-1.5 text-center">
            ${viewer ? '<span class="erp-muted">-</span>' : `
              <button type="button" onclick="deleteRemittanceRow(${idx})" class="p-1 text-rose-500 hover:text-rose-400 transition">
                <i class="fa-solid fa-trash-can"></i>
              </button>`}
          </td>
        </tr>
      `).join('');
    }
    function syncRemitRow(idx) {
      const row = liveSheet.remittances[idx];
      if (!row) return;
      setInputValue(`remit_fx_${idx}`, row.fx);
      setInputValue(`remit_inr_${idx}`, row.inr);
      setInputValue(`remit_xe_${idx}`, row.xe);
    }
    function onRemitCellChange(idx, field, val) {
      if (isViewer()) return;
      const row = liveSheet.remittances[idx];
      if (!row) return;
      row[field] = val;
      if (field === 'fx' || field === 'inr' || field === 'xe') {
        autoLink(row, field);
        syncRemitRow(idx);
      }
      recalcLiveSheet();
    }
    function addRemittanceRow(count = 1) {
      if (isViewer()) return;
      for (let i = 0; i < count; i++) {
        liveSheet.remittances.push({
          date: '',
          desc: `Remittance Trf ${liveSheet.remittances.length + 1}`,
          fx: '', inr: '', xe: ''
        });
      }
      renderRemittanceTableRows();
      recalcLiveSheet();
    }
    function deleteRemittanceRow(idx) {
      if (isViewer()) return;
      liveSheet.remittances.splice(idx, 1);
      renderRemittanceTableRows();
      recalcLiveSheet();
    }
    function recalcLiveSheet() {
      let sumRemitFX = 0, sumRemitINR = 0;
      liveSheet.remittances.forEach(r => { sumRemitFX += num(r.fx); sumRemitINR += num(r.inr); });
      const c = reconcile({
        bfFX: num(liveSheet.bf.fx),
        bfINR: num(liveSheet.bf.inr),
        remitFX: sumRemitFX,
        remitINR: sumRemitINR,
        confFX: num(liveSheet.conf.fx),
        confINR: num(liveSheet.conf.inr),
        confXE: num(liveSheet.conf.xe),
        avgXE: num(liveSheet.monthlyAvgXE)
      });
      Object.assign(liveSheet, c);
      setText('subtotalRemitFX', formatNumber(sumRemitFX));
      setText('subtotalRemitINR', `₹ ${formatNumber(sumRemitINR)}`);
      setText('subtotalRemitXE', sumRemitFX !== 0 ? Math.abs(sumRemitINR / sumRemitFX).toFixed(4) : '-');
      setText('sec4TotalFX', formatNumber(c.totalFX));
      setText('sec4TotalINR', `₹ ${formatNumber(c.totalINR)}`);
      setText('sec4TotalXE', c.totalXE.toFixed(4));
      setText('sec4LedgerFX', formatNumber(c.ledgerCloseFX));
      setText('sec4LedgerINR', `₹ ${formatNumber(c.ledgerCloseINR)}`);
      setText('sec4LedgerXE', c.ledgerCloseXE.toFixed(4));
      const isProfit = c.forexDiffINR <= 0;
      const colorCls = isProfit ? 'txt-profit' : 'txt-loss';
      const lbl = document.getElementById('sec4ForexLabel');
      const val = document.getElementById('sec4ForexINR');
      const icon = document.getElementById('sec4ForexIcon');
      setText('sec4ForexLabel', isProfit ? 'FOREX PROFIT' : 'FOREX LOSS');
      lbl.className = `${colorCls} font-extrabold`;
      val.className = `p-3 text-right text-base font-black font-mono ${colorCls}`;
      val.textContent = `${isProfit ? '-' : '+'} ₹ ${formatNumber(Math.abs(c.forexDiffINR))}`;
      icon.className = `fa-solid ${isProfit ? 'fa-arrow-trend-up text-emerald-400' : 'fa-arrow-trend-down text-rose-400'}`;
    }
    function rePullPreviousMonthClosing() {
      if (isViewer()) return;
      let prevMonth = currentMonthIndex - 1;
      let prevYear = currentYear;
      if (prevMonth < 0) { prevMonth = 11; prevYear -= 1; }
      const p = computeMonth(currentGroup, prevYear, prevMonth);
      liveSheet.bf = {
        fx: String(p.ledgerCloseFX),
        inr: String(p.ledgerCloseINR),
        xe: p.ledgerCloseXE.toFixed(4)
      };
      syncSectionInputs('bf', true);
      recalcLiveSheet();
      showToast(`Opening B/F re-pulled from ${MONTHS[prevMonth]} ${prevYear} closing!`, 'success');
    }
    function saveDataAndGoToDashboard() {
      if (isViewer()) {
        showToast('Viewer Mode: Saving is restricted.', 'error');
        return;
      }
      const key = monthKey(currentGroup, currentYear, currentMonthIndex);
      let nextMonth = currentMonthIndex + 1;
      let nextYear = currentYear;
      if (nextMonth > 11) { nextMonth = 0; nextYear += 1; }
      const nextKey = monthKey(currentGroup, nextYear, nextMonth);
      topBfDB[key] = { ...liveSheet.bf };
      remitDB[key] = liveSheet.remittances
        .filter(r => r.desc || r.fx || r.inr)
        .map(r => ({ ...r }));
      confDB[key] = { ...liveSheet.conf };
      if (liveSheet.monthlyAvgXE) avgXeDB[key] = liveSheet.monthlyAvgXE;
      else delete avgXeDB[key];
      topBfDB[nextKey] = {
        fx: String(liveSheet.ledgerCloseFX),
        inr: String(liveSheet.ledgerCloseINR),
        xe: liveSheet.ledgerCloseXE.toFixed(4)
      };
      if (!persistReconciliationData()) return;
      showToast(`Data saved! Closing forwarded to ${MONTHS[nextMonth]} ${nextYear}`, 'success');
      switchToDashboard();
    }
    // ==========================================================
    // EXCEL EXPORTS
    // ==========================================================
    function exportYearlyExcel() {
      if (!requireLib('Excel', typeof XLSX !== 'undefined' ? XLSX : undefined)) return;
      const group = currentGroup, year = currentYear, curr = getCurr(group);
      const s = getYearSummary(group, year);
      const data = [
        [`BRANCH RECONCILIATION AUDIT REPORT - FY ${year}`],
        [`Group: ${group}`, `Currency: ${curr}`],
        [],
        ['Month', `Opening (${curr})`, 'Opening (INR)', `Remittance (${curr})`, 'Remittance (INR)',
         `Confirmation (${curr})`, 'Confirmation (INR)', `Ledger Close (${curr})`, 'Ledger Close (INR)', 'Forex P&L (INR)']
      ];
      s.rows.forEach((c, m) => {
        data.push([MONTHS[m], c.bfFX, c.bfINR, c.remitFX, c.remitINR, c.confFX, c.confINR,
                   c.ledgerCloseFX, c.ledgerCloseINR, c.forexDiffINR]);
      });
      data.push([]);
      data.push(['TOTALS', '', '', s.t.remitFX, s.t.remitINR, s.t.confFX, s.t.confINR, '', '', s.t.forexINR]);
      const ws = XLSX.utils.aoa_to_sheet(data);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Audit Summary');
      XLSX.writeFile(wb, `Reconciliation_${sanitizeFileName(group)}_FY${year}.xlsx`);
      showToast('Yearly Excel Export Downloaded!', 'success');
    }
    function exportMonthlyExcel() {
      if (!requireLib('Excel', typeof XLSX !== 'undefined' ? XLSX : undefined)) return;
      const group = currentGroup, year = currentYear;
      const month = MONTHS[currentMonthIndex];
      const curr = getCurr(group);
      const data = [];
      data.push(['MONTHLY BRANCH RECONCILIATION WORKSHEET']);
      data.push([`Group: ${group}`, `Period: ${month} ${year}`, `Currency: ${curr}`]);
      data.push([]);
      data.push(['SECTION 1: OPENING BALANCE B/F']);
      data.push([`Opening FX (${curr})`, numOrBlank(liveSheet.bf.fx), 'Opening INR', numOrBlank(liveSheet.bf.inr), 'Opening XE', numOrBlank(liveSheet.bf.xe)]);
      data.push([]);
      data.push(['SECTION 2: REMITTANCES (LESS)']);
      data.push(['#', 'Date', 'Description', `FX Amount (${curr})`, 'INR Amount (Rs.)', 'XE Rate']);
      liveSheet.remittances.forEach((r, idx) => {
        data.push([idx + 1, r.date, r.desc, numOrBlank(r.fx), numOrBlank(r.inr), numOrBlank(r.xe)]);
      });
      data.push([]);
      data.push(['SECTION 3: GROUP CONFIRMATION']);
      data.push(['Date', liveSheet.conf.date, `Confirmation FX (${curr})`, numOrBlank(liveSheet.conf.fx), 'Confirmation INR', numOrBlank(liveSheet.conf.inr), 'Conf XE Rate', numOrBlank(liveSheet.conf.xe)]);
      data.push([]);
      data.push(['SECTION 4: RECONCILIATION SUMMARY']);
      data.push(['Row 1: TOTAL AMOUNT', liveSheet.totalFX, liveSheet.totalINR, liveSheet.totalXE]);
      data.push(['Row 2: LEDGER CLOSING BALANCE', liveSheet.ledgerCloseFX, liveSheet.ledgerCloseINR, liveSheet.ledgerCloseXE]);
      data.push(['Row 3: FOREX PROFIT / LOSS', '-', liveSheet.forexDiffINR, '-']);
      const ws = XLSX.utils.aoa_to_sheet(data);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, `${month}_${year}`);
      XLSX.writeFile(wb, `Reconciliation_${sanitizeFileName(group)}_${month}_${year}.xlsx`);
      showToast('Monthly Excel Downloaded!', 'success');
    }
    // ==========================================================
    // PDF EXPORTS (Monthly & Annual certificate style)
    // ==========================================================
    // Shared PDF helpers
    function pdfDateStamp() {
      return new Date().toLocaleString('en-GB', {
        day: '2-digit', month: '2-digit', year: 'numeric',
        hour: 'numeric', minute: '2-digit', second: '2-digit', hour12: true
      });
    }
    function pdfFmtDate(s) {
      if (!s) return '-';
      const p = String(s).split('-');
      return p.length === 3 ? `${p[2]}/${p[1]}/${p[0]}` : s;
    }
    function pdfFmtXe(v) {
      return (Number.isFinite(v) && v !== 0) ? Math.abs(v).toFixed(4) : '-';
    }
    function pdfAvgXe(inr, fx) {
      return fx !== 0 ? Math.abs(inr / fx) : 0;
    }
    function pdfDrawHeader(doc, { title, leftLine1, leftLine2, boxLabel, boxValue }) {
      const NAVY = [15, 31, 61];
      doc.setFillColor(...NAVY);
      doc.rect(0, 0, 210, 30, 'F');
      doc.setTextColor(255, 255, 255);
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(13);
      doc.text(title, 10, 12);
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(8);
      doc.setTextColor(203, 213, 225);
      doc.text(leftLine1, 10, 18);
      doc.text(leftLine2, 10, 23);
      doc.setFillColor(30, 58, 110);
      doc.roundedRect(148, 7, 52, 16, 2, 2, 'F');
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(6.5);
      doc.setTextColor(96, 165, 250);
      doc.text(boxLabel, 174, 12.5, { align: 'center' });
      doc.setFontSize(10.5);
      doc.setTextColor(251, 191, 36);
      doc.text(boxValue, 174, 18.5, { align: 'center' });
      doc.setFillColor(59, 130, 246);
      doc.rect(0, 30, 137, 1.2, 'F');
      doc.setFillColor(245, 158, 11);
      doc.rect(137, 30, 73, 1.2, 'F');
    }
    function pdfDrawKpiCards(doc, cards, curr, startY) {
      const GREY = [100, 116, 139];
      const cw = 45.25, cg = 3, ch = 22;
      cards.forEach((c, i) => {
        const x = 10 + i * (cw + cg);
        doc.setFillColor(248, 250, 252);
        doc.setDrawColor(226, 232, 240);
        doc.rect(x, startY, cw, ch, 'FD');
        doc.setFillColor(...c.bar);
        doc.rect(x, startY, cw, 1, 'F');
        doc.setFont('helvetica', 'bold');
        doc.setFontSize(6.5);
        doc.setTextColor(...GREY);
        doc.text(c.label, x + 3, startY + 6);
        doc.setFontSize(10);
        doc.setTextColor(...c.val);
        doc.text(`Rs. ${formatNumber(c.inr)}`, x + 3, startY + 12.5);
        doc.setFont('helvetica', 'normal');
        doc.setFontSize(6.5);
        doc.setTextColor(...GREY);
        doc.text(`${formatNumber(c.fx)} ${curr}`, x + 3, startY + 17.5);
      });
    }
    function pdfSummaryHead(curr) {
      const H = (t, align = 'right') => ({ content: t, styles: { halign: align } });
      return [[
        H('Reconciliation Particulars', 'left'),
        H(`Foreign Currency (${curr})`),
        H('INR Amount (Rs.)'),
        H('Effective XE Rate')
      ]];
    }
    function pdfRow(cells, st = {}) {
      return cells.map((c, i) => ({
        content: c,
        styles: { ...st, halign: i === 0 ? 'left' : 'right' }
      }));
    }
    function pdfDiffRowStyle(diff) {
      return diff > 0
        ? { fillColor: [254, 226, 226], textColor: [185, 28, 28], fontStyle: 'bold' }
        : { fillColor: [209, 250, 229], textColor: [6, 95, 70], fontStyle: 'bold' };
    }
    function pdfDiffLabels(diff, prefix) {
      const isZero = Math.abs(diff) < 0.005;
      const isLoss = diff > 0;
      return {
        label: isZero ? `${prefix}: NET FOREX REALIZED (NIL)`
             : isLoss ? `${prefix}: NET FOREX REALIZED LOSS`
             : `${prefix}: NET FOREX REALIZED PROFIT`,
        inr: isZero ? 'Rs. 0.00' : `${isLoss ? '+' : '-'} Rs. ${formatNumber(Math.abs(diff))}`,
        xe: isZero ? '-' : isLoss ? 'LOSS (+)' : 'PROFIT (-)',
        isZero, isLoss
      };
    }
    function pdfSignatures(doc, y) {
      const sigs = ['Prepared By', 'Checked & Audited By', 'Authorized Signatory'];
      sigs.forEach((label, i) => {
        const x = 10 + i * 65;
        doc.setDrawColor(148, 163, 184);
        doc.setLineWidth(0.3);
        doc.line(x, y, x + 60, y);
        doc.setFont('helvetica', 'bold');
        doc.setFontSize(7.5);
        doc.setTextColor(71, 85, 105);
        doc.text(label, x + 30, y + 5, { align: 'center' });
      });
    }
    function pdfFooterPages(doc, text) {
      const total = doc.internal.getNumberOfPages();
      for (let p = 1; p <= total; p++) {
        doc.setPage(p);
        doc.setFont('helvetica', 'normal');
        doc.setFontSize(7);
        doc.setTextColor(148, 163, 184);
        doc.text(`${text} | Page ${p} of ${total}`, 105, 288, { align: 'center' });
      }
    }
    // ----------------------------------------------------------
    // MONTHLY CERTIFICATE PDF
    // ----------------------------------------------------------
    function exportMonthlyPDF() {
      if (!requireLib('jsPDF', window.jspdf)) return;
      const { jsPDF } = window.jspdf;
      const doc = new jsPDF({ unit: 'mm', format: 'a4', orientation: 'portrait' });
      if (typeof doc.autoTable !== 'function') {
        showToast('PDF table plugin load nahi hua. Internet check karein.', 'error');
        return;
      }
      const group      = currentGroup;
      const curr       = getCurr(group);
      const period     = `${MONTHS[currentMonthIndex]} ${currentYear}`;
      const preparedBy = currentUser?.name || currentUser?.username || '-';
      const exportDate = pdfDateStamp();
      const fmt = v => formatNumber(v);

      const remits = Array.isArray(liveSheet.remittances) ? liveSheet.remittances : [];
      const remitFx  = remits.reduce((s, r) => s + num(r.fx), 0);
      const remitInr = remits.reduce((s, r) => s + num(r.inr), 0);
      const bfFx = num(liveSheet.bf.fx),   bfInr = num(liveSheet.bf.inr),   bfXe = num(liveSheet.bf.xe);
      const cfFx = num(liveSheet.conf.fx), cfInr = num(liveSheet.conf.inr), cfXe = num(liveSheet.conf.xe);
      const totFx = num(liveSheet.totalFX), totInr = num(liveSheet.totalINR), totXe = num(liveSheet.totalXE);
      const ledFx = num(liveSheet.ledgerCloseFX), ledInr = num(liveSheet.ledgerCloseINR), ledXe = num(liveSheet.ledgerCloseXE);
      const diff = num(liveSheet.forexDiffINR);
      const dl = pdfDiffLabels(diff, 'Row 3');

      pdfDrawHeader(doc, {
        title: 'MONTHLY FOREX RECONCILIATION CERTIFICATE',
        leftLine1: `Group: ${group}   |   Accounting Period: ${period}   |   Currency: ${curr}`,
        leftLine2: `Prepared By: ${preparedBy}   |   Export Date: ${exportDate}`,
        boxLabel: 'ACCOUNTING PERIOD',
        boxValue: period.toUpperCase()
      });
      pdfDrawKpiCards(doc, [
        { label: 'OPENING B/F',        inr: bfInr,    fx: bfFx,    bar: [59, 130, 246], val: [37, 99, 235] },
        { label: 'REMITTANCES (LESS)', inr: remitInr, fx: remitFx, bar: [244, 63, 94],  val: [225, 29, 72] },
        { label: 'CONFIRMATION',       inr: cfInr,    fx: cfFx,    bar: [16, 185, 129], val: [5, 150, 105] },
        { label: 'LEDGER CLOSING',     inr: ledInr,   fx: ledFx,   bar: [245, 158, 11], val: [217, 119, 6] }
      ], curr, 36);

      doc.setFont('helvetica', 'bold');
      doc.setFontSize(9);
      doc.setTextColor(30, 41, 59);
      doc.text('PART A: EXECUTIVE RECONCILIATION & FOREX REALIZATION SUMMARY', 10, 64);

      doc.autoTable({
        startY: 67,
        margin: { left: 10, right: 10 },
        theme: 'grid',
        styles: { fontSize: 7.5, cellPadding: 2.2, textColor: [30, 41, 59], lineColor: [226, 232, 240], lineWidth: 0.1 },
        head: pdfSummaryHead(curr),
        headStyles: { fillColor: [15, 31, 61], textColor: 255, fontStyle: 'bold' },
        body: [
          pdfRow(['1. Opening Balance Brought Forward (B/F)', fmt(bfFx), `Rs. ${fmt(bfInr)}`, pdfFmtXe(bfXe)]),
          pdfRow(['2. Less: Total Monthly Remittances', fmt(remitFx), `Rs. ${fmt(remitInr)}`, '-']),
          pdfRow(['3. Add: Group Confirmation (Current Month)', fmt(cfFx), `Rs. ${fmt(cfInr)}`, pdfFmtXe(cfXe)]),
          pdfRow(['Row 1: TOTAL AMOUNT (B/F - Remittances + Confirmation)', fmt(totFx), `Rs. ${fmt(totInr)}`, pdfFmtXe(totXe)],
            { fillColor: [219, 234, 254], textColor: [29, 78, 216], fontStyle: 'bold' }),
          pdfRow(['Row 2: LEDGER CLOSING BALANCE (Carried Forward)', fmt(ledFx), `Rs. ${fmt(ledInr)}`, pdfFmtXe(ledXe)],
            { fillColor: [254, 243, 199], textColor: [180, 83, 9], fontStyle: 'bold' }),
          pdfRow([dl.label, '-', dl.inr, dl.xe], pdfDiffRowStyle(diff))
        ]
      });

      let yB = doc.lastAutoTable.finalY + 8;
      if (yB > 250) { doc.addPage(); yB = 15; }
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(9);
      doc.setTextColor(30, 41, 59);
      doc.text('PART B: ITEMIZED REMITTANCE TRANSACTIONS SCHEDULE', 10, yB);

      const rowCount = Math.max(4, remits.length);
      const remitBody = [];
      for (let i = 0; i < rowCount; i++) {
        const r = remits[i] || {};
        remitBody.push([
          { content: String(i + 1), styles: { halign: 'center' } },
          { content: pdfFmtDate(r.date), styles: { halign: 'center' } },
          { content: r.desc || r.particulars || `Remittance Trf ${i + 1}`, styles: { halign: 'left' } },
          { content: fmt(num(r.fx)), styles: { halign: 'right' } },
          { content: `Rs. ${fmt(num(r.inr))}`, styles: { halign: 'right' } },
          { content: pdfFmtXe(num(r.xe)), styles: { halign: 'right' } }
        ]);
      }
      const redTotal = { halign: 'right', fontStyle: 'bold', textColor: [225, 29, 72] };
      remitBody.push([
        { content: 'TOTAL REMITTANCES (LESS):', colSpan: 3, styles: redTotal },
        { content: fmt(remitFx), styles: redTotal },
        { content: `Rs. ${fmt(remitInr)}`, styles: redTotal },
        { content: '-', styles: redTotal }
      ]);

      doc.autoTable({
        startY: yB + 3,
        margin: { left: 10, right: 10 },
        theme: 'striped',
        styles: { fontSize: 7.5, cellPadding: 2.2, textColor: [30, 41, 59], lineColor: [226, 232, 240], lineWidth: 0.1 },
        head: [[
          { content: '#', styles: { halign: 'center' } },
          { content: 'Date', styles: { halign: 'center' } },
          { content: 'Particulars / Description', styles: { halign: 'left' } },
          { content: `FX Amount (${curr})`, styles: { halign: 'right' } },
          { content: 'INR Amount (Rs.)', styles: { halign: 'right' } },
          { content: 'XE Rate', styles: { halign: 'right' } }
        ]],
        headStyles: { fillColor: [30, 58, 138], textColor: 255, fontStyle: 'bold' },
        alternateRowStyles: { fillColor: [248, 250, 252] },
        body: remitBody
      });

      let ySig = doc.lastAutoTable.finalY + 25;
      if (ySig > 265) { doc.addPage(); ySig = 40; }
      pdfSignatures(doc, ySig);

      doc.save(`Certificate_${sanitizeFileName(group)}_${MONTHS[currentMonthIndex]}_${currentYear}.pdf`);
      showToast('Certificate PDF download ho gaya.', 'success');
    }
    // ----------------------------------------------------------
    // ANNUAL CERTIFICATE PDF (same layout as monthly)
    // ----------------------------------------------------------
    function exportYearlyPDF() {
      if (!requireLib('jsPDF', window.jspdf)) return;
      const { jsPDF } = window.jspdf;
      const doc = new jsPDF({ unit: 'mm', format: 'a4', orientation: 'portrait' });
      if (typeof doc.autoTable !== 'function') {
        showToast('PDF table plugin load nahi hua. Internet check karein.', 'error');
        return;
      }
      const group      = currentGroup;
      const year       = currentYear;
      const curr       = getCurr(group);
      const period     = `FY ${year}`;
      const preparedBy = currentUser?.name || currentUser?.username || '-';
      const exportDate = pdfDateStamp();
      const fmt = v => formatNumber(v);

      const s = getYearSummary(group, year);
      const t = s.t;
      const rows = s.rows;
      const first = rows[0];
      const latest = s.latest;

      // Annual figures
      const bfFx  = first.bfFX,   bfInr  = first.bfINR,   bfXe = first.bfXE;
      const remitFx  = t.remitFX, remitInr = t.remitINR;
      const cfFx     = t.confFX,  cfInr    = t.confINR;
      const totFx  = round2(bfFx - remitFx + cfFx);
      const totInr = round2(bfInr - remitInr + cfInr);
      const totXe  = pdfAvgXe(totInr, totFx);
      const ledFx  = latest.ledgerCloseFX, ledInr = latest.ledgerCloseINR, ledXe = latest.ledgerCloseXE;
      const diff   = t.forexINR;
      const dl = pdfDiffLabels(diff, 'Row 3');

      pdfDrawHeader(doc, {
        title: 'ANNUAL FOREX RECONCILIATION CERTIFICATE',
        leftLine1: `Group: ${group}   |   Financial Year: ${period}   |   Currency: ${curr}`,
        leftLine2: `Prepared By: ${preparedBy}   |   Export Date: ${exportDate}`,
        boxLabel: 'FINANCIAL YEAR',
        boxValue: period.toUpperCase()
      });
      pdfDrawKpiCards(doc, [
        { label: 'OPENING B/F (JAN)',       inr: bfInr,    fx: bfFx,    bar: [59, 130, 246], val: [37, 99, 235] },
        { label: 'TOTAL REMITTANCES (YTD)', inr: remitInr, fx: remitFx, bar: [244, 63, 94],  val: [225, 29, 72] },
        { label: 'TOTAL CONFIRMATIONS (YTD)', inr: cfInr,  fx: cfFx,    bar: [16, 185, 129], val: [5, 150, 105] },
        { label: 'LATEST LEDGER CLOSING',   inr: ledInr,   fx: ledFx,   bar: [245, 158, 11], val: [217, 119, 6] }
      ], curr, 36);

      // ---------- PART A ----------
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(9);
      doc.setTextColor(30, 41, 59);
      doc.text('PART A: ANNUAL RECONCILIATION & FOREX REALIZATION SUMMARY', 10, 64);

      doc.autoTable({
        startY: 67,
        margin: { left: 10, right: 10 },
        theme: 'grid',
        styles: { fontSize: 7.5, cellPadding: 2.2, textColor: [30, 41, 59], lineColor: [226, 232, 240], lineWidth: 0.1 },
        head: pdfSummaryHead(curr),
        headStyles: { fillColor: [15, 31, 61], textColor: 255, fontStyle: 'bold' },
        body: [
          pdfRow(['1. Opening Balance Brought Forward (Jan)', fmt(bfFx), `Rs. ${fmt(bfInr)}`, pdfFmtXe(bfXe)]),
          pdfRow(['2. Less: Total Remittances (Year To Date)', fmt(remitFx), `Rs. ${fmt(remitInr)}`, pdfFmtXe(pdfAvgXe(remitInr, remitFx))]),
          pdfRow(['3. Add: Total Confirmations (Year To Date)', fmt(cfFx), `Rs. ${fmt(cfInr)}`, pdfFmtXe(pdfAvgXe(cfInr, cfFx))]),
          pdfRow(['Row 1: TOTAL AMOUNT (B/F - Remittances + Confirmation)', fmt(totFx), `Rs. ${fmt(totInr)}`, pdfFmtXe(totXe)],
            { fillColor: [219, 234, 254], textColor: [29, 78, 216], fontStyle: 'bold' }),
          pdfRow(['Row 2: LEDGER CLOSING BALANCE (Latest Month)', fmt(ledFx), `Rs. ${fmt(ledInr)}`, pdfFmtXe(ledXe)],
            { fillColor: [254, 243, 199], textColor: [180, 83, 9], fontStyle: 'bold' }),
          pdfRow([dl.label, '-', dl.inr, dl.xe], pdfDiffRowStyle(diff))
        ]
      });

      // ---------- PART B: MONTH-WISE SCHEDULE ----------
      let yB = doc.lastAutoTable.finalY + 8;
      if (yB > 240) { doc.addPage(); yB = 15; }
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(9);
      doc.setTextColor(30, 41, 59);
      doc.text(`PART B: MONTH-WISE RECONCILIATION SCHEDULE (${period})`, 10, yB);

      const right = v => ({ content: v, styles: { halign: 'right' } });
      const monthBody = rows.map((c, m) => [
        { content: MONTHS[m], styles: { halign: 'left', fontStyle: 'bold' } },
        right(fmt(c.bfFX)),
        right(fmt(c.remitFX)),
        right(fmt(c.confFX)),
        right(fmt(c.ledgerCloseFX)),
        right(`Rs. ${fmt(c.remitINR)}`),
        right(`Rs. ${fmt(c.confINR)}`),
        right(`Rs. ${fmt(c.ledgerCloseINR)}`),
        right(`${c.forexDiffINR < 0 ? '-' : '+'} Rs. ${fmt(Math.abs(c.forexDiffINR))}`)
      ]);

      const redB = { halign: 'right', fontStyle: 'bold', textColor: [225, 29, 72] };
      const blueB = { halign: 'right', fontStyle: 'bold', textColor: [29, 78, 216] };
      const amberB = { halign: 'right', fontStyle: 'bold', textColor: [180, 83, 9] };
      const monthFoot = [[
        { content: 'YTD TOTAL / CLOSING', styles: { halign: 'left' } },
        { content: '-', styles: { halign: 'right' } },
        { content: fmt(remitFx), styles: redB },
        { content: fmt(cfFx), styles: blueB },
        { content: fmt(ledFx), styles: amberB },
        { content: `Rs. ${fmt(remitInr)}`, styles: redB },
        { content: `Rs. ${fmt(cfInr)}`, styles: blueB },
        { content: `Rs. ${fmt(ledInr)}`, styles: amberB },
        { content: `${diff < 0 ? '-' : '+'} Rs. ${fmt(Math.abs(diff))}`, styles: { halign: 'right', fontStyle: 'bold' } }
      ]];

      doc.autoTable({
        startY: yB + 3,
        margin: { left: 10, right: 10 },
        theme: 'striped',
        styles: { fontSize: 6.8, cellPadding: 1.8, textColor: [30, 41, 59], lineColor: [226, 232, 240], lineWidth: 0.1 },
        head: [[
          { content: 'Month', styles: { halign: 'left' } },
          { content: `Opening (${curr})`, styles: { halign: 'right' } },
          { content: `Remit (${curr})`, styles: { halign: 'right' } },
          { content: `Conf (${curr})`, styles: { halign: 'right' } },
          { content: `Close (${curr})`, styles: { halign: 'right' } },
          { content: 'Remit (Rs.)', styles: { halign: 'right' } },
          { content: 'Conf (Rs.)', styles: { halign: 'right' } },
          { content: 'Close (Rs.)', styles: { halign: 'right' } },
          { content: 'Forex P/L (Rs.)', styles: { halign: 'right' } }
        ]],
        headStyles: { fillColor: [15, 31, 61], textColor: 255, fontStyle: 'bold' },
        alternateRowStyles: { fillColor: [248, 250, 252] },
        columnStyles: {
          0: { cellWidth: 24 },
          1: { cellWidth: 19 }, 2: { cellWidth: 19 }, 3: { cellWidth: 19 }, 4: { cellWidth: 19 },
          5: { cellWidth: 21 }, 6: { cellWidth: 21 }, 7: { cellWidth: 21 }, 8: { cellWidth: 27 }
        },
        body: monthBody,
        foot: monthFoot,
        footStyles: { fillColor: [241, 245, 249], textColor: [30, 41, 59] },
        didParseCell: function (data) {
          if (data.section === 'body' && data.column.index === 8) {
            const v = rows[data.row.index]?.forexDiffINR || 0;
            data.cell.styles.textColor = v > 0 ? [185, 28, 28] : [6, 95, 70];
            data.cell.styles.fontStyle = 'bold';
          }
        }
      });

      // ---------- CONCLUSION ----------
      let yC = doc.lastAutoTable.finalY + 10;
      if (yC > 262) { doc.addPage(); yC = 20; }
      const isProfitYTD = diff <= 0;
      doc.setFillColor(...(isProfitYTD ? [236, 253, 245] : [254, 242, 242]));
      doc.setDrawColor(...(isProfitYTD ? [16, 185, 129] : [244, 63, 94]));
      doc.setLineWidth(0.4);
      doc.roundedRect(10, yC, 190, 14, 2, 2, 'FD');
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(8);
      doc.setTextColor(...(isProfitYTD ? [6, 95, 70] : [153, 27, 27]));
      doc.text(
        `ANNUAL CONCLUSION: ${isProfitYTD ? 'NET FOREX PROFIT' : 'NET FOREX LOSS'} of Rs. ${fmt(Math.abs(diff))} for ${period}`,
        14, yC + 6
      );
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(7);
      doc.setTextColor(51, 65, 85);
      doc.text(
        `Closing balance of ${fmt(ledFx)} ${curr} (Rs. ${fmt(ledInr)} @ XE ${pdfFmtXe(ledXe)}) carried as the latest position.`,
        14, yC + 11
      );

      // ---------- SIGNATURES ----------
      let ySig = yC + 36;
      if (ySig > 265) { doc.addPage(); ySig = 40; }
      pdfSignatures(doc, ySig);

      pdfFooterPages(doc, `Branch Forex ERP v10.0 Executive | ${group} | ${period} | System generated annual certificate`);

      doc.save(`Annual_Certificate_${sanitizeFileName(group)}_FY${year}.pdf`);
      showToast('Annual certificate PDF download ho gaya.', 'success');
    }
    // ==========================================================
    // TOAST
    // ==========================================================
    function showToast(message, type = 'info') {
      const container = document.getElementById('toastContainer');
      const toast = document.createElement('div');
      let colorClass = 'erp-card border erp-border text-white';
      let iconClass = 'fa-circle-info text-blue-400';
      if (type === 'success') {
        colorClass = 'bg-emerald-950 text-emerald-100 border border-emerald-600';
        iconClass = 'fa-circle-check text-emerald-400';
      } else if (type === 'error') {
        colorClass = 'bg-rose-950 text-rose-100 border border-rose-600';
        iconClass = 'fa-circle-exclamation text-rose-400';
      }
      toast.className = `p-3 rounded-xl shadow-2xl flex items-center gap-2.5 text-xs font-bold transition transform duration-300 pointer-events-auto ${colorClass}`;
      const icon = document.createElement('i');
      icon.className = `fa-solid ${iconClass} text-sm`;
      const text = document.createElement('span');
      text.textContent = message;
      toast.append(icon, text);
      container.appendChild(toast);
      setTimeout(() => {
        toast.style.opacity = '0';
        toast.style.transform = 'translateY(10px)';
        setTimeout(() => toast.remove(), 300);
      }, 3500);
    }
  </script>
</body>
</html>
```

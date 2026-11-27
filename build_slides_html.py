# -*- coding: utf-8 -*-
"""
Generate a modern, responsive, interactive PPT slide presentation webpage:
index.html with bulletproof CSS for slide isolation, full-width presentation, and smooth layout.
"""
import os

HTML_PATH = "index.html"

html_content = r"""<!DOCTYPE html>
<html lang="zh-TW">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>國軍生成式 AI 影像生成與大型文宣海報實戰教學 ｜ 互動式簡報投影片</title>
  <!-- Tailwind CSS -->
  <script src="https://cdn.tailwindcss.com"></script>
  <script>
    tailwind.config = {
      theme: {
        extend: {
          colors: {
            milNavy: '#0c1b33',
            milDeep: '#06101e',
            milCard: '#112240',
            milBorder: '#233554',
            milGold: '#c5a059',
            milCyan: '#64ffda',
            milGreen: '#2e7d32',
            milRed: '#e53935',
            milText: '#ccd6f6',
            milMuted: '#8892b0'
          },
          fontFamily: {
            sans: ['"Microsoft JhengHei"', '微軟正黑體', 'system-ui', 'sans-serif'],
            mono: ['Consolas', 'Courier New', 'monospace']
          }
        }
      }
    }
  </script>
  <style>
    /* Custom Scrollbar */
    ::-webkit-scrollbar {
      width: 6px;
      height: 6px;
    }
    ::-webkit-scrollbar-track {
      background: #06101e;
    }
    ::-webkit-scrollbar-thumb {
      background: #233554;
      border-radius: 3px;
    }
    ::-webkit-scrollbar-thumb:hover {
      background: #c5a059;
    }

    /* Bulletproof Slide Transition & Visibility */
    .slide-item {
      display: none !important;
      opacity: 0;
      width: 100% !important;
      max-width: 100% !important;
      flex-shrink: 0 !important;
      transition: opacity 0.3s ease-in-out;
    }
    .slide-item.active {
      display: flex !important;
      flex-direction: column !important;
      opacity: 1;
      animation: fadeIn 0.35s ease-out forwards;
    }

    @keyframes fadeIn {
      from { opacity: 0; transform: translateY(8px); }
      to { opacity: 1; transform: translateY(0); }
    }

    /* Glowing badge */
    .glow-gold {
      box-shadow: 0 0 15px rgba(197, 160, 89, 0.25);
    }
    .glow-cyan {
      box-shadow: 0 0 15px rgba(100, 255, 218, 0.25);
    }
    .glow-card {
      box-shadow: 0 10px 30px -15px rgba(2, 12, 27, 0.7);
    }
  </style>
</head>
<body class="bg-milDeep text-milText font-sans select-none overflow-hidden h-screen flex flex-col justify-between">

  <!-- TOP BAR: Navigation & Metadata -->
  <header class="h-14 bg-milNavy/90 backdrop-blur border-b border-milBorder px-4 md:px-8 flex items-center justify-between z-30 shrink-0">
    <div class="flex items-center gap-3">
      <span class="inline-flex items-center justify-center w-7 h-7 rounded bg-milGold/20 text-milGold border border-milGold/40 font-bold text-xs">
        ★
      </span>
      <div>
        <h1 class="text-sm md:text-base font-bold text-white tracking-wide flex items-center gap-2">
          <span>國軍生成式 AI 影像生成與文宣海報實戰</span>
          <span class="hidden md:inline-block px-2 py-0.5 text-[10px] bg-milBorder text-milGold rounded uppercase font-mono">Ver 3.0</span>
        </h1>
        <p class="text-[11px] text-milMuted hidden sm:block">政治作戰局 文宣心戰處 ｜ 內部教育訓練簡報</p>
      </div>
    </div>

    <!-- Slide Indicators & Tools -->
    <div class="flex items-center gap-3 sm:gap-4">
      <div class="flex items-center gap-2 bg-milDeep/80 px-3 py-1 rounded-full border border-milBorder text-xs font-mono">
        <span class="text-milMuted">SLIDE</span>
        <span id="currentSlideNum" class="text-milGold font-bold text-sm">01</span>
        <span class="text-milMuted">/</span>
        <span id="totalSlidesNum" class="text-white">25</span>
      </div>

      <!-- Quick Nav Menu Button -->
      <button id="menuBtn" class="flex items-center gap-1.5 px-3 py-1.5 rounded bg-milCard hover:bg-milBorder border border-milBorder text-xs text-milText transition" title="目錄總覽 (M)">
        <svg class="w-4 h-4 text-milGold" fill="none" stroke="currentColor" viewBox="0 0 24 24">
          <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M4 6h16M4 12h16M4 18h7"/>
        </svg>
        <span class="hidden sm:inline">目錄</span>
      </button>

      <!-- Fullscreen Button -->
      <button id="fullscreenBtn" class="p-1.5 rounded bg-milCard hover:bg-milBorder border border-milBorder text-milText transition" title="全螢幕 (F)">
        <svg class="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24">
          <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M4 8V4m0 0h4M4 4l5 5m11-1V4m0 0h-4m4 0l-5 5M4 16v4m0 0h4m-4 0l5-5m11 5l-5-5m5 5v-4m0 4h-4"/>
        </svg>
      </button>
    </div>
  </header>

  <!-- PROGRESS BAR -->
  <div class="w-full bg-milBorder/50 h-1 shrink-0">
    <div id="progressBar" class="bg-gradient-to-r from-milGold via-milCyan to-milGold h-1 w-0 transition-all duration-300"></div>
  </div>

  <!-- MAIN SLIDES CONTAINER (Full width, centered slide deck) -->
  <main class="flex-1 w-full max-w-7xl mx-auto p-3 md:p-6 overflow-y-auto flex items-stretch justify-center">

    <!-- ==================== SLIDE 01: 封面 ==================== -->
    <div class="slide-item active w-full h-full justify-center items-center text-center p-6 md:p-12 bg-milCard/80 rounded-2xl border border-milBorder glow-card relative overflow-hidden">
      <div class="absolute -top-24 -right-24 w-96 h-96 bg-milGold/5 rounded-full blur-3xl pointer-events-none"></div>
      <div class="absolute -bottom-24 -left-24 w-96 h-96 bg-milCyan/5 rounded-full blur-3xl pointer-events-none"></div>

      <div class="inline-flex items-center gap-2 px-3.5 py-1 rounded-full bg-milNavy/80 border border-milGold/40 text-milGold text-xs font-semibold tracking-wider mb-6">
        <span>★ 國軍基層行政與政戰文宣進階實戰教材 ★</span>
      </div>

      <h1 class="text-3xl md:text-5xl lg:text-6xl font-black text-white tracking-wider leading-tight mb-4">
        生成式 AI 影像生成與<br>
        <span class="text-transparent bg-clip-text bg-gradient-to-r from-milGold via-yellow-200 to-milGold">
          國軍大型文宣海報實戰攻略
        </span>
      </h1>

      <p class="text-base md:text-xl text-milMuted max-w-3xl mb-8 leading-relaxed break-keep">
        從美工視覺理論、精準提示詞工程、11 大國軍實務案例到 300 DPI 實體大圖輸出全解析
      </p>

      <div class="grid grid-cols-2 sm:grid-cols-4 gap-3 max-w-2xl w-full mb-10 text-xs font-mono">
        <div class="bg-milDeep/60 p-2.5 rounded border border-milBorder">
          <div class="text-milMuted">適用對象</div>
          <div class="text-white font-bold mt-0.5">基層行政與文宣人員</div>
        </div>
        <div class="bg-milDeep/60 p-2.5 rounded border border-milBorder">
          <div class="text-milCyan font-bold mt-0.5">核心技能</div>
          <div class="text-white font-bold mt-0.5">AI 生圖 / 海報排版</div>
        </div>
        <div class="bg-milDeep/60 p-2.5 rounded border border-milBorder">
          <div class="text-milGold font-bold mt-0.5">實務案例</div>
          <div class="text-white font-bold mt-0.5">11 組三軍典型情境</div>
        </div>
        <div class="bg-milDeep/60 p-2.5 rounded border border-milBorder">
          <div class="text-green-400 font-bold mt-0.5">機密等級</div>
          <div class="text-white font-bold mt-0.5">公開 / 教育訓練</div>
        </div>
      </div>

      <div class="flex items-center gap-3 text-xs text-milMuted">
        <span class="px-2 py-1 bg-milNavy rounded border border-milBorder">按鍵操作：← / → 換頁</span>
        <span class="px-2 py-1 bg-milNavy rounded border border-milBorder">F 全螢幕</span>
        <span class="px-2 py-1 bg-milNavy rounded border border-milBorder">M 開啟目錄</span>
      </div>
    </div>

    <!-- ==================== SLIDE 02: 痛點與價值 ==================== -->
    <div class="slide-item w-full h-full justify-center p-6 md:p-10 bg-milCard/80 rounded-2xl border border-milBorder glow-card">
      <div class="mb-4">
        <span class="text-xs font-mono text-milGold tracking-widest uppercase">Chapter 01 ｜ 緒論與現代化思維</span>
        <h2 class="text-2xl md:text-3xl font-bold text-white mt-1">基層文宣痛點 vs. 生成式 AI 賦能價值</h2>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-2 gap-6 my-auto">
        <!-- 過去痛點 -->
        <div class="bg-milDeep/60 p-5 rounded-xl border border-red-900/40 relative overflow-hidden">
          <div class="flex items-center gap-2 text-milRed font-bold text-base mb-3">
            <span class="text-lg">✕</span> 傳統基層文宣四大行政困境
          </div>
          <ul class="space-y-3 text-sm text-milMuted leading-relaxed">
            <li class="flex items-start gap-2">
              <span class="text-milRed font-bold">•</span>
              <span><strong>缺乏專業美編人力</strong>：基層連營鮮少編配美工專才，公務繁忙難以投入數日精細修圖。</span>
            </li>
            <li class="flex items-start gap-2">
              <span class="text-milRed font-bold">•</span>
              <span><strong>公文與素材死板陳舊</strong>：受限於過時剪貼圖庫，宣導品容易流於「俗套呆板、應付差事」。</span>
            </li>
            <li class="flex items-start gap-2">
              <span class="text-milRed font-bold">•</span>
              <span><strong>溝通往返耗時費工</strong>：文字企劃抽象，長官與業管單位難以具體想像最終成效。</span>
            </li>
            <li class="flex items-start gap-2">
              <span class="text-milRed font-bold">•</span>
              <span><strong>委外廠商成本與涉密風險</strong>：發包外部廣告商費用昂貴，且涉及裝備機敏細節外流隱憂。</span>
            </li>
          </ul>
        </div>

        <!-- AI 賦能 -->
        <div class="bg-milDeep/60 p-5 rounded-xl border border-milCyan/40 relative overflow-hidden">
          <div class="flex items-center gap-2 text-milCyan font-bold text-base mb-3">
            <span class="text-lg">✔</span> 生成式 AI 賦能的四大飛躍
          </div>
          <ul class="space-y-3 text-sm text-milText leading-relaxed">
            <li class="flex items-start gap-2">
              <span class="text-milCyan font-bold">•</span>
              <span><strong>視覺發想極速成型</strong>：數分鐘內生成多種構圖、色調與情境的雛形，迅速確認主視覺方向。</span>
            </li>
            <li class="flex items-start gap-2">
              <span class="text-milCyan font-bold">•</span>
              <span><strong>頂級電影質感提振軍心</strong>：高解析光影與現代戰術美感，迅速點燃官兵榮譽感與全民認同。</span>
            </li>
            <li class="flex items-start gap-2">
              <span class="text-milCyan font-bold">•</span>
              <span><strong>零美術基礎專注提示詞</strong>：無需掌握複雜鋼筆或 3D 建模，只需掌握精確提示詞架構即可創作。</span>
            </li>
            <li class="flex items-start gap-2">
              <span class="text-milCyan font-bold">•</span>
              <span><strong>無損超解析度直連印刷</strong>：配合離線 Upscaling 技術放大至 300 DPI，直接輸出全開大文宣。</span>
            </li>
          </ul>
        </div>
      </div>
    </div>

    <!-- ==================== SLIDE 03: 保防五大鐵律 ==================== -->
    <div class="slide-item w-full h-full justify-center p-6 md:p-10 bg-milCard/80 rounded-2xl border border-milBorder glow-card overflow-y-auto">
      <div class="mb-3">
        <span class="text-xs font-mono text-milRed tracking-widest uppercase">Security & Compliance ｜ 保防與法規紀律</span>
        <h2 class="text-2xl md:text-3xl font-bold text-white mt-1">國軍行政人員應用生成式 AI 之「五大保防鐵律」</h2>
      </div>

      <p class="text-xs md:text-sm text-milMuted mb-3">
        依據國防部《國軍保防工作手冊》與行政院《政府機關使用生成式AI參考指引》，軍職同仁在使用雲端 AI 平台時必須恪遵以下紀律：
      </p>

      <div class="grid grid-cols-1 md:grid-cols-3 gap-3.5 my-auto">
        <div class="bg-milDeep/70 p-3.5 rounded-xl border-l-4 border-milRed">
          <div class="text-milRed font-bold text-sm mb-1.5 flex items-center gap-1.5 whitespace-nowrap">
            <span>🛡️ 鐵律一</span> <span>禁止輸入涉密公文</span>
          </div>
          <p class="text-xs text-milMuted leading-relaxed">
            嚴禁將真實作戰計畫代號、真實受校番號、戰備兵力部署座標、加密頻率與未公開公文輸入雲端 AI 平台，防範機敏外流。
          </p>
        </div>

        <div class="bg-milDeep/70 p-3.5 rounded-xl border-l-4 border-milRed">
          <div class="text-milRed font-bold text-sm mb-1.5 flex items-center gap-1.5 whitespace-nowrap">
            <span>🛡️ 鐵律二</span> <span>嚴禁生成裝備內部構造</span>
          </div>
          <p class="text-xs text-milMuted leading-relaxed">
            我國現役主力裝備（如飛彈導引段、雷達內部電路、潛艦管路），嚴禁嘗試藉由 AI 描繪內部技術；文宣以公開大部外觀為主。
          </p>
        </div>

        <div class="bg-milDeep/70 p-3.5 rounded-xl border-l-4 border-milRed">
          <div class="text-milRed font-bold text-sm mb-1.5 flex items-center gap-1.5 whitespace-nowrap">
            <span>🛡️ 鐵律三</span> <span>杜絕偽冒混淆真實照片</span>
          </div>
          <p class="text-xs text-milMuted leading-relaxed">
            AI 生成圖屬藝術文宣創作，嚴禁在官方發言場合將其偽稱為「實兵操演現場真實照片」，維護國軍新聞紀實之崇高公信力。
          </p>
        </div>

        <div class="bg-milDeep/70 p-3.5 rounded-xl border-l-4 border-milGold md:col-span-1">
          <div class="text-milGold font-bold text-sm mb-1.5 flex items-center gap-1.5 whitespace-nowrap">
            <span>🛡️ 鐵律四</span> <span>離線與封閉環境優先</span>
          </div>
          <p class="text-xs text-milMuted leading-relaxed">
            高畫質超解析度放大與排版，優先使用手冊推薦之開源離線工具（如 Upscayl），確保內部公務資料與外部網路實體隔離。
          </p>
        </div>

        <div class="bg-milDeep/70 p-3.5 rounded-xl border-l-4 border-milGold md:col-span-2">
          <div class="text-milGold font-bold text-sm mb-1.5 flex items-center gap-1.5 whitespace-nowrap">
            <span>🛡️ 鐵律五</span> <span>文宣品出刊前雙重權限審查機制</span>
          </div>
          <p class="text-xs text-milMuted leading-relaxed">
            所有以 AI 輔助製作之大型海報、展版或文宣摺頁，送印公開前均須循政戰作業程序逐級呈報單位政戰主管及權責主官核定。
          </p>
        </div>
      </div>
    </div>

    <!-- ==================== SLIDE 04: SOP 標準流程 ==================== -->
    <div class="slide-item w-full h-full justify-center p-6 md:p-10 bg-milCard/80 rounded-2xl border border-milBorder glow-card">
      <div class="mb-4">
        <span class="text-xs font-mono text-milGold tracking-widest uppercase">Workflow & SOP ｜ 標準作業程序</span>
        <h2 class="text-2xl md:text-3xl font-bold text-white mt-1">國軍 AI 文宣大海報標準製作流程 (SOP)</h2>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-5 gap-3 my-auto">
        <div class="bg-milDeep/70 p-4 rounded-xl border border-milBorder flex flex-col justify-between">
          <div>
            <div class="text-xs font-bold text-blue-400 mb-1">STEP 01</div>
            <div class="text-white font-bold text-sm mb-2">企劃與法規審查</div>
            <p class="text-xs text-milMuted leading-relaxed">
              確認文宣受眾與宣傳目的，比對涉密管制清單，確定海報直式或橫幅規格。
            </p>
          </div>
          <div class="mt-3 text-[11px] text-blue-300 font-mono">法遵確認</div>
        </div>

        <div class="bg-milDeep/70 p-4 rounded-xl border border-milBorder flex flex-col justify-between">
          <div>
            <div class="text-xs font-bold text-green-400 mb-1">STEP 02</div>
            <div class="text-white font-bold text-sm mb-2">提示詞工程建構</div>
            <p class="text-xs text-milMuted leading-relaxed">
              確立構圖與光影理論，套入五大支柱語法，加入預留留白詞組與負面過濾詞。
            </p>
          </div>
          <div class="mt-3 text-[11px] text-green-300 font-mono">Prompt Engineering</div>
        </div>

        <div class="bg-milDeep/70 p-4 rounded-xl border border-milBorder flex flex-col justify-between">
          <div>
            <div class="text-xs font-bold text-yellow-400 mb-1">STEP 03</div>
            <div class="text-white font-bold text-sm mb-2">AI 生圖與局部重繪</div>
            <p class="text-xs text-milMuted leading-relaxed">
              Midjourney/SD 生成四格預覽，利用 Inpainting 修復多指與裝備細微瑕疵。
            </p>
          </div>
          <div class="mt-3 text-[11px] text-yellow-300 font-mono">Inpainting Fix</div>
        </div>

        <div class="bg-milDeep/70 p-4 rounded-xl border border-milBorder flex flex-col justify-between">
          <div>
            <div class="text-xs font-bold text-purple-400 mb-1">STEP 04</div>
            <div class="text-white font-bold text-sm mb-2">超解析度無損放大</div>
            <p class="text-xs text-milMuted leading-relaxed">
              使用離線開源軟體 Upscayl 執行 4X~8X 神經放大，達到 300 DPI 實體印刷解析度。
            </p>
          </div>
          <div class="mt-3 text-[11px] text-purple-300 font-mono">300 DPI Upscaling</div>
        </div>

        <div class="bg-milDeep/70 p-4 rounded-xl border border-milBorder flex flex-col justify-between">
          <div>
            <div class="text-xs font-bold text-red-400 mb-1">STEP 05</div>
            <div class="text-white font-bold text-sm mb-2">排版校色與審查</div>
            <p class="text-xs text-milMuted leading-relaxed">
              Photopea/PS 套印標準軍徽與標題，RGB 轉 CMYK 校色，執行五道安全審查。
            </p>
          </div>
          <div class="mt-3 text-[11px] text-red-300 font-mono">Prepress & QA</div>
        </div>
      </div>

      <div class="mt-6 p-3 bg-milNavy/50 rounded-lg border border-milBorder text-xs text-milMuted flex items-center justify-between">
        <span>💡 <strong>行政要領</strong>：每一個步驟緊扣上一階段成果，絕不可直接拿未經放大的 72 DPI 圖片直接送印！</span>
        <span class="text-milGold font-mono">國軍文宣心戰處 規範流程</span>
      </div>
    </div>

    <!-- ==================== SLIDE 05: 構圖理論 ==================== -->
    <div class="slide-item w-full h-full justify-center p-6 md:p-10 bg-milCard/80 rounded-2xl border border-milBorder glow-card">
      <div class="mb-4">
        <span class="text-xs font-mono text-milGold tracking-widest uppercase">Aesthetics 01 ｜ 美工構圖理論</span>
        <h2 class="text-2xl md:text-3xl font-bold text-white mt-1">三大視覺構圖法則在軍事文宣中的應用</h2>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-3 gap-6 my-auto">
        <div class="bg-milDeep/60 p-5 rounded-xl border border-milBorder">
          <div class="flex items-center justify-between mb-2">
            <span class="text-sm font-bold text-milCyan">三分法則構圖</span>
            <span class="text-[10px] font-mono text-milMuted">Rule of Thirds</span>
          </div>
          <div class="h-28 bg-milNavy/50 rounded-lg border border-dashed border-milBorder flex items-center justify-center relative mb-3">
            <div class="absolute inset-0 grid grid-cols-3 grid-rows-3 pointer-events-none">
              <div class="border-r border-b border-white/10"></div>
              <div class="border-r border-b border-white/10"></div>
              <div class="border-b border-white/10"></div>
              <div class="border-r border-b border-white/10"></div>
              <div class="border-r border-b border-white/10"></div>
              <div class="border-b border-white/10"></div>
            </div>
            <div class="w-4 h-4 rounded-full bg-milGold animate-ping"></div>
            <div class="w-3 h-3 rounded-full bg-milGold absolute left-1/3 top-1/3 -ml-1.5 -mt-1.5"></div>
          </div>
          <p class="text-xs text-milMuted leading-relaxed mb-2">
            將主角置於九宮格四個交會點上，賦予畫面自然的呼吸感與視覺流動，避免死板呆立。
          </p>
          <div class="text-[11px] text-milCyan font-mono bg-milNavy/80 p-1.5 rounded">
            rule of thirds composition
          </div>
        </div>

        <div class="bg-milDeep/60 p-5 rounded-xl border border-milBorder">
          <div class="flex items-center justify-between mb-2">
            <span class="text-sm font-bold text-milGold">中央對稱與紀念碑式</span>
            <span class="text-[10px] font-mono text-milMuted">Symmetry</span>
          </div>
          <div class="h-28 bg-milNavy/50 rounded-lg border border-dashed border-milBorder flex items-center justify-center relative mb-3">
            <div class="w-0.5 h-full bg-milGold/40 absolute"></div>
            <div class="w-12 h-16 border-2 border-milGold rounded-sm flex items-center justify-center text-xs font-bold text-milGold">
              勳章
            </div>
          </div>
          <p class="text-xs text-milMuted leading-relaxed mb-2">
            用於九三軍人節向烈士致敬、大型表揚勳章主視覺，傳達無可撼動的神聖莊嚴與鐵血紀律。
          </p>
          <div class="text-[11px] text-milGold font-mono bg-milNavy/80 p-1.5 rounded">
            perfect symmetry, monumental
          </div>
        </div>

        <div class="bg-milDeep/60 p-5 rounded-xl border border-milBorder">
          <div class="flex items-center justify-between mb-2">
            <span class="text-sm font-bold text-blue-400">對角線與引導線</span>
            <span class="text-[10px] font-mono text-milMuted">Leading Lines</span>
          </div>
          <div class="h-28 bg-milNavy/50 rounded-lg border border-dashed border-milBorder flex items-center justify-center relative mb-3 overflow-hidden">
            <div class="w-40 h-0.5 bg-blue-400 transform -rotate-45 absolute"></div>
            <div class="w-40 h-0.5 bg-blue-400/40 transform -rotate-30 absolute"></div>
            <div class="w-5 h-5 rounded-sm bg-blue-400 absolute right-6 top-4"></div>
          </div>
          <p class="text-xs text-milMuted leading-relaxed mb-2">
            利用戰車履帶車轍、戰機穿雲航跡牽引觀眾視線直達核心主體，營造兵貴神速的動態張力。
          </p>
          <div class="text-[11px] text-blue-300 font-mono bg-milNavy/80 p-1.5 rounded">
            dynamic diagonal leading lines
          </div>
        </div>
      </div>
    </div>

    <!-- ==================== SLIDE 06: 預留留白 ==================== -->
    <div class="slide-item w-full h-full justify-center p-6 md:p-10 bg-milCard/80 rounded-2xl border border-milBorder glow-card">
      <div class="mb-4">
        <span class="text-xs font-mono text-milGold tracking-widest uppercase">Aesthetics 02 ｜ 海報生命線</span>
        <h2 class="text-2xl md:text-3xl font-bold text-white mt-1">預留留白 (Negative Space / Copy Space) 核心觀念</h2>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-2 gap-6 my-auto">
        <div class="bg-milDeep/60 p-5 rounded-xl border border-red-900/40">
          <div class="text-milRed font-bold text-sm mb-2 flex items-center gap-1.5">
            <span>✕ 初學者最常犯的致命錯誤</span> 背景雜亂無章
          </div>
          <p class="text-xs text-milMuted leading-relaxed mb-3">
            若只在提示詞寫「勇猛震撼海報」，AI 會在畫面上方填滿火光、繁雜山脈、飛鳥與碎雲。當後製打上白色大標題時，文字會完全與背景雜訊混雜，完全無法閱讀，海報徹底失去宣傳功能。
          </p>
          <div class="p-3 bg-red-950/30 rounded border border-red-900/40 text-xs text-red-300">
            結果：文字被吞沒，不得不花費數小時手動去背或加厚黑底框，破壞美感。
          </div>
        </div>

        <div class="bg-milDeep/60 p-5 rounded-xl border border-milCyan/40">
          <div class="text-milCyan font-bold text-sm mb-2 flex items-center gap-1.5">
            <span>✔ 專業美編的提示詞習慣</span> 預先保留文字安全區
          </div>
          <p class="text-xs text-milText leading-relaxed mb-3">
            在提示詞中主動約束 AI，要求在畫面上方或側邊保留 25%~35% 的純淨天空漸層或暗調背景，為後續套印招募標題與電話提供天然純淨的版面空間。
          </p>
          <div class="p-3 bg-milNavy/80 rounded border border-milBorder text-xs font-mono text-milCyan">
            generous clean negative copy space at top for typography overlay, minimalist sky
          </div>
        </div>
      </div>

      <div class="mt-4 p-3 bg-milNavy/50 rounded-lg border border-milBorder text-xs text-milGold">
        📌 <strong>重要法則</strong>：文字在「高對比且低紋理雜訊」的區域最容易被閱讀。請在所有直式海報提示詞中強制加入 Copy Space 詞組！
      </div>
    </div>

    <!-- ==================== SLIDE 07: 光影理論 ==================== -->
    <div class="slide-item w-full h-full justify-center p-6 md:p-10 bg-milCard/80 rounded-2xl border border-milBorder glow-card">
      <div class="mb-4">
        <span class="text-xs font-mono text-milGold tracking-widest uppercase">Aesthetics 03 ｜ 光影理論</span>
        <h2 class="text-2xl md:text-3xl font-bold text-white mt-1">光影賦予鋼鐵軍魂：四大光學修飾策略</h2>
      </div>

      <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4 my-auto">
        <div class="bg-milDeep/70 p-4 rounded-xl border border-milBorder">
          <div class="text-milGold font-bold text-sm mb-1">邊緣光 / 輪廓光</div>
          <div class="text-[10px] font-mono text-milMuted mb-2">Rim Light / Edge Light</div>
          <p class="text-xs text-milMuted leading-relaxed mb-3">
            強光源從後側照射，在鋼盔、迷彩肩部勾勒出金黃或白銀色銳利光邊，將主角從昏暗戰場中分離出來。
          </p>
          <div class="text-[10px] font-mono text-milCyan bg-milNavy p-1 rounded">
            dramatic golden rim lighting
          </div>
        </div>

        <div class="bg-milDeep/70 p-4 rounded-xl border border-milBorder">
          <div class="text-milCyan font-bold text-sm mb-1">體積光 / 耶穌光</div>
          <div class="text-[10px] font-mono text-milMuted mb-2">Volumetric God Rays</div>
          <p class="text-xs text-milMuted leading-relaxed mb-3">
            晨光穿透演習戰場煙塵或救災晨霧，形成一束束清晰可見的聖潔光柱，營造正義、希望與崇高使命感。
          </p>
          <div class="text-[10px] font-mono text-milCyan bg-milNavy p-1 rounded">
            volumetric rays piercing smoke
          </div>
        </div>

        <div class="bg-milDeep/70 p-4 rounded-xl border border-milBorder">
          <div class="text-blue-400 font-bold text-sm mb-1">戲劇性明暗對比</div>
          <div class="text-[10px] font-mono text-milMuted mb-2">Dramatic Chiaroscuro</div>
          <p class="text-xs text-milMuted leading-relaxed mb-3">
            大面積深黑陰影與雷達儀表、戰術手電筒微光形成強烈對抗，專用於夜間警戒、坑道與資安作戰題材。
          </p>
          <div class="text-[10px] font-mono text-milCyan bg-milNavy p-1 rounded">
            high contrast chiaroscuro
          </div>
        </div>

        <div class="bg-milDeep/70 p-4 rounded-xl border border-milBorder">
          <div class="text-yellow-400 font-bold text-sm mb-1">金黃時刻與藍調</div>
          <div class="text-[10px] font-mono text-milMuted mb-2">Golden & Blue Hour</div>
          <p class="text-xs text-milMuted leading-relaxed mb-3">
            日出日落前後 30 分鐘的天然自然光學。金黃暖光代表保衛鄉里；深邃冷藍代表三軍不分晝夜戰備巡弋。
          </p>
          <div class="text-[10px] font-mono text-milCyan bg-milNavy p-1 rounded">
            warm golden hour sunlight
          </div>
        </div>
      </div>
    </div>

    <!-- ==================== SLIDE 08: 色彩學與字體 ==================== -->
    <div class="slide-item w-full h-full justify-center p-6 md:p-10 bg-milCard/80 rounded-2xl border border-milBorder glow-card">
      <div class="mb-4">
        <span class="text-xs font-mono text-milGold tracking-widest uppercase">Aesthetics 04 ｜ 色彩學與字體層級</span>
        <h2 class="text-2xl md:text-3xl font-bold text-white mt-1">三軍標準色碼心理學與海報視覺層級</h2>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-2 gap-6 my-auto">
        <!-- 色彩 -->
        <div class="bg-milDeep/60 p-4 rounded-xl border border-milBorder">
          <div class="text-sm font-bold text-white mb-2 flex items-center gap-2">
            <span>🎨</span> 三軍標準色系與心理情緒
          </div>
          <div class="space-y-2 text-xs">
            <div class="p-2 rounded bg-milNavy/50 border-l-4 border-green-600 flex justify-between">
              <span><strong>陸軍 ROCA</strong>：大地叢林綠、戰術泥灰</span>
              <span class="text-milMuted">堅韌不拔、厚重守土</span>
            </div>
            <div class="p-2 rounded bg-milNavy/50 border-l-4 border-blue-600 flex justify-between">
              <span><strong>海軍 ROCN</strong>：深海海軍藍、浪花白</span>
              <span class="text-milMuted">浩瀚深邃、克服巨浪</span>
            </div>
            <div class="p-2 rounded bg-milNavy/50 border-l-4 border-cyan-400 flex justify-between">
              <span><strong>空軍 ROCAF</strong>：高空天青藍、金屬銀灰</span>
              <span class="text-milMuted">精準卓越、超越極限</span>
            </div>
            <div class="p-2 rounded bg-milNavy/50 border-l-4 border-slate-700 flex justify-between">
              <span><strong>保防安全</strong>：科技曜石黑、警示緋紅</span>
              <span class="text-milMuted">鐵壁防禦、高度警覺</span>
            </div>
          </div>
        </div>

        <!-- 字體層級 -->
        <div class="bg-milDeep/60 p-4 rounded-xl border border-milBorder">
          <div class="text-sm font-bold text-white mb-2 flex items-center gap-2">
            <span>🔤</span> 大海報三大視覺文字層級
          </div>
          <div class="space-y-3 text-xs text-milMuted">
            <div class="p-2.5 rounded bg-milNavy/60 border border-milBorder">
              <div class="text-milGold font-bold text-xs mb-1">第一層級：Hero 大標題 (4~8 字)</div>
              <p>選用筆畫粗壯厚重的蒙納剛黑、思源黑體 Heavy 或魏碑體（如「堅若磐石」）。</p>
            </div>
            <div class="p-2.5 rounded bg-milNavy/60 border border-milBorder">
              <div class="text-milCyan font-bold text-xs mb-1">第二層級：副標題與活動宣傳語</div>
              <p>字級為主標題 40%~50%，解釋背景（如「115年國軍志願役專業預備軍官招募」）。</p>
            </div>
            <div class="p-2.5 rounded bg-milNavy/60 border border-milBorder">
              <div class="text-white font-bold text-xs mb-1">第三層級：行動呼籲與聯絡資訊</div>
              <p>免付費專線 0800、QR Code。字體必須設定為<strong>單色黑 (K:100%)</strong> 防重影！</p>
            </div>
          </div>
        </div>
      </div>
    </div>

    <!-- ==================== SLIDE 09: 提示詞五大支柱語法 ==================== -->
    <div class="slide-item w-full h-full justify-center p-6 md:p-10 bg-milCard/80 rounded-2xl border border-milBorder glow-card">
      <div class="mb-4">
        <span class="text-xs font-mono text-milGold tracking-widest uppercase">Prompt Engineering ｜ 提示詞工程</span>
        <h2 class="text-2xl md:text-3xl font-bold text-white mt-1">軍事文宣提示詞五大支柱公式</h2>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-5 gap-3 my-auto">
        <div class="bg-milDeep/80 p-3.5 rounded-xl border-t-2 border-milGold">
          <div class="text-milGold font-bold text-xs mb-1">支柱 01</div>
          <div class="text-white font-bold text-sm mb-2">主體對象 (Subject)</div>
          <p class="text-xs text-milMuted leading-relaxed">
            明確指定兵種、數位迷彩個裝、頭盔與動作。<br>
            <span class="text-milCyan font-mono text-[10px]">Taiwanese soldier, ballistic helmet</span>
          </p>
        </div>

        <div class="bg-milDeep/80 p-3.5 rounded-xl border-t-2 border-milCyan">
          <div class="text-milCyan font-bold text-xs mb-1">支柱 02</div>
          <div class="text-white font-bold text-sm mb-2">環境場域 (Environment)</div>
          <p class="text-xs text-milMuted leading-relaxed">
            定義台灣戰術地形、灘岸、雲霧或大洋。<br>
            <span class="text-milCyan font-mono text-[10px]">coastal defense, Pacific waves</span>
          </p>
        </div>

        <div class="bg-milDeep/80 p-3.5 rounded-xl border-t-2 border-yellow-400">
          <div class="text-yellow-400 font-bold text-xs mb-1">支柱 03</div>
          <div class="text-white font-bold text-sm mb-2">光影色彩 (Lighting)</div>
          <p class="text-xs text-milMuted leading-relaxed">
            邊緣輪廓光、曙光穿透、高對比冷暖調。<br>
            <span class="text-milCyan font-mono text-[10px]">dramatic rim light, volumetric sun</span>
          </p>
        </div>

        <div class="bg-milDeep/80 p-3.5 rounded-xl border-t-2 border-purple-400">
          <div class="text-purple-400 font-bold text-xs mb-1">支柱 04</div>
          <div class="text-white font-bold text-sm mb-2">風格與留白 (Style)</div>
          <p class="text-xs text-milMuted leading-relaxed">
            低角度仰視、真實紀實、上方預留留白。<br>
            <span class="text-milCyan font-mono text-[10px]">low-angle, copy space at top</span>
          </p>
        </div>

        <div class="bg-milDeep/80 p-3.5 rounded-xl border-t-2 border-red-400">
          <div class="text-red-400 font-bold text-xs mb-1">支柱 05</div>
          <div class="text-white font-bold text-sm mb-2">相機參數 (Params)</div>
          <p class="text-xs text-milMuted leading-relaxed">
            哈蘇鏡頭、直式海報畫幅、8k 解析度。<br>
            <span class="text-milCyan font-mono text-[10px]">Hasselblad 8k --ar 2:3 --v 6.1</span>
          </p>
        </div>
      </div>

      <!-- 萬用負面提示詞快捷卡片 -->
      <div class="mt-4 p-3 bg-milNavy/70 rounded-xl border border-milBorder flex flex-col sm:flex-row sm:items-center justify-between gap-3">
        <div>
          <span class="text-xs font-bold text-milRed uppercase tracking-wider">萬用負面提示詞 (Universal Negative Prompts)：</span>
          <div class="text-[11px] text-milMuted font-mono mt-0.5">
            deformed hands, extra fingers, missing fingers, malformed limbs, distorted face, plastic skin, blurry, watermark
          </div>
        </div>
        <button onclick="copyToClipboard('deformed hands, extra fingers, missing fingers, malformed limbs, distorted face, mutated anatomy, bad proportions, distorted firearms, extra gun barrels, plastic skin, blurry, watermark, low resolution, poorly drawn face', this)" class="shrink-0 px-3 py-1.5 rounded bg-milCard hover:bg-milBorder border border-milBorder text-xs text-milCyan transition flex items-center gap-1">
          <svg class="w-3.5 h-3.5" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M8 16H6a2 2 0 01-2-2V6a2 2 0 012-2h8a2 2 0 012 2v2m-6 12h8a2 2 0 002-2v-8a2 2 0 00-2-2h-8a2 2 0 00-2 2v8a2 2 0 002 2z"/></svg>
          一鍵複製負面詞
        </button>
      </div>
    </div>

    <!-- ==================== SLIDES 10 ~ 20: 11 大軍事案例情境 ==================== -->
    <!-- CASE 1 -->
    <div class="slide-item w-full h-full justify-center p-4 md:p-8 bg-milCard/80 rounded-2xl border border-milBorder glow-card">
      <div class="flex items-center justify-between mb-3 border-b border-milBorder pb-2">
        <div>
          <span class="text-xs font-mono text-milGold">Case Study 01 ｜ 招募行政業務</span>
          <h2 class="text-xl md:text-2xl font-bold text-white">國軍志願役專業人才招募形象海報（三軍聯合）</h2>
        </div>
        <span class="px-2.5 py-1 bg-milNavy rounded text-xs text-milCyan font-mono">--ar 2:3</span>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-12 gap-5 flex-1 overflow-hidden items-center">
        <!-- Poster Graphic -->
        <div class="md:col-span-5 h-full max-h-[460px] flex items-center justify-center bg-milDeep/50 p-2 rounded-xl border border-milBorder">
          <img src="assets/fig_case1_recruitment.png" alt="招募海報示意圖" class="max-h-full rounded-lg shadow-2xl cursor-pointer hover:scale-[1.02] transition" onclick="openLightbox(this.src)">
        </div>

        <!-- Prompt & Info -->
        <div class="md:col-span-7 flex flex-col justify-between h-full space-y-3">
          <div class="bg-milDeep/60 p-3 rounded-xl border border-milBorder text-xs space-y-1.5">
            <div class="text-milGold font-bold">【業務情境與美學重點】</div>
            <p class="text-milMuted leading-relaxed">
              年度基層招募核心任務。採用仰視英雄視角 (Low-angle)，晨曦金黃輪廓光勾勒三軍挺拔身姿，頂端預留 30% 天空留白套印「加入國軍 成就非凡」大標與免付費專線 0800。
            </p>
          </div>

          <div class="bg-milDeep/80 p-3 rounded-xl border border-milBorder flex-1 flex flex-col justify-between">
            <div>
              <div class="flex items-center justify-between mb-1">
                <span class="text-xs font-bold text-green-400">◆ 正向提示詞 (Positive Prompt)：</span>
                <button onclick="copyPrompt('c1_pos', this)" class="text-[11px] text-milCyan hover:underline flex items-center gap-1 font-mono">
                  [複製提示詞]
                </button>
              </div>
              <pre id="c1_pos" class="text-[11px] text-milText font-mono whitespace-pre-wrap leading-tight max-h-36 overflow-y-auto bg-milNavy/60 p-2 rounded border border-milBorder/50">Cinematic heroic recruitment poster for the Republic of China Taiwan Armed Forces. Three diverse elite Taiwanese soldiers standing shoulder to shoulder in the foreground: an Army special forces operator in modern digital green camouflage, a Navy officer in white naval uniform, and an Air Force fighter pilot holding flight helmet. Gaze determinedly toward rising sun horizon. Low-angle hero perspective, sharp focus, warm golden hour rim lighting. Atmospheric haze, mountain ranges in distance. Generous clean minimalist gradient sky at top one-third reserved for typography. Photorealistic documentary, Hasselblad H6D-100c, 8k resolution, majestic --ar 2:3 --v 6.1 --style raw</pre>
            </div>
            <div class="mt-2 text-[11px] text-milMuted flex items-center justify-between">
              <span><strong>推薦輸出尺寸</strong>：全開海報 (B1: 728 × 1030 mm) 300 DPI</span>
              <span class="text-milGold font-mono">Midjourney / SDXL</span>
            </div>
          </div>
        </div>
      </div>
    </div>

    <!-- CASE 2 -->
    <div class="slide-item w-full h-full justify-center p-4 md:p-8 bg-milCard/80 rounded-2xl border border-milBorder glow-card">
      <div class="flex items-center justify-between mb-3 border-b border-milBorder pb-2">
        <div>
          <span class="text-xs font-mono text-milGold">Case Study 02 ｜ 作戰演訓紀實</span>
          <h2 class="text-xl md:text-2xl font-bold text-white">漢光演習實兵操演紀實風動員海報（雲豹八輪甲車）</h2>
        </div>
        <span class="px-2.5 py-1 bg-milNavy rounded text-xs text-milCyan font-mono">--ar 3:4</span>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-12 gap-5 flex-1 overflow-hidden items-center">
        <div class="md:col-span-5 h-full max-h-[460px] flex items-center justify-center bg-milDeep/50 p-2 rounded-xl border border-milBorder">
          <img src="assets/fig_case2_hankuaug.png" alt="漢光演習示意圖" class="max-h-full rounded-lg shadow-2xl cursor-pointer hover:scale-[1.02] transition" onclick="openLightbox(this.src)">
        </div>

        <div class="md:col-span-7 flex flex-col justify-between h-full space-y-3">
          <div class="bg-milDeep/60 p-3 rounded-xl border border-milBorder text-xs space-y-1.5">
            <div class="text-milGold font-bold">【業務情境與美學重點】</div>
            <p class="text-milMuted leading-relaxed">
              灘岸反擊動態紀實。對角線構圖引導視線，甲車疾馳揚起厚重泥沙粒子；晨光體積光穿透硝煙，營造國家地理雜誌戰地紀實質感，展現「堅若磐石」鋼鐵防禦決心。
            </p>
          </div>

          <div class="bg-milDeep/80 p-3 rounded-xl border border-milBorder flex-1 flex flex-col justify-between">
            <div>
              <div class="flex items-center justify-between mb-1">
                <span class="text-xs font-bold text-green-400">◆ 正向提示詞 (Positive Prompt)：</span>
                <button onclick="copyPrompt('c2_pos', this)" class="text-[11px] text-milCyan hover:underline flex items-center gap-1 font-mono">
                  [複製提示詞]
                </button>
              </div>
              <pre id="c2_pos" class="text-[11px] text-milText font-mono whitespace-pre-wrap leading-tight max-h-36 overflow-y-auto bg-milNavy/60 p-2 rounded border border-milBorder/50">Action-packed military documentary poster of Taiwanese mechanized infantry exercise. Modern Taiwanese 8x8 wheeled armored infantry fighting vehicle with 30mm autocannon maneuvering aggressively through rugged sandy terrain along coastal defense position. Thick dust and sand particles kicking up dynamically behind off-road tires. Early dawn atmosphere, dramatic volumetric sunbeams cutting through battlefield smoke. Dynamic diagonal composition moving from bottom-right towards center-left. Matte military camouflage paint, mud splatters. Deep solemn cinematic tones, muted earth greens and sandy grays. Upper overcast sky with ample copy space for title typography. Sony A1, 70-200mm f/2.8 GM lens, photorealistic war photography, 8k --ar 3:4 --v 6.1</pre>
            </div>
            <div class="mt-2 text-[11px] text-milMuted flex items-center justify-between">
              <span><strong>推薦輸出材質</strong>：戶外抗候大圖輸出帆布 (120 × 160 cm)</span>
              <span class="text-milGold font-mono">Midjourney v6.1</span>
            </div>
          </div>
        </div>
      </div>
    </div>

    <!-- CASE 3 -->
    <div class="slide-item w-full h-full justify-center p-4 md:p-8 bg-milCard/80 rounded-2xl border border-milBorder glow-card">
      <div class="flex items-center justify-between mb-3 border-b border-milBorder pb-2">
        <div>
          <span class="text-xs font-mono text-milGold">Case Study 03 ｜ 海疆守護遠航</span>
          <h2 class="text-xl md:text-2xl font-bold text-white">海軍艦隊遠航巡弋與捍衛海疆主題海報（乘風破浪）</h2>
        </div>
        <span class="px-2.5 py-1 bg-milNavy rounded text-xs text-milCyan font-mono">--ar 2:3</span>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-12 gap-5 flex-1 overflow-hidden items-center">
        <div class="md:col-span-5 h-full max-h-[460px] flex items-center justify-center bg-milDeep/50 p-2 rounded-xl border border-milBorder">
          <img src="assets/fig_case3_navy.png" alt="海軍艦隊海報示意圖" class="max-h-full rounded-lg shadow-2xl cursor-pointer hover:scale-[1.02] transition" onclick="openLightbox(this.src)">
        </div>

        <div class="md:col-span-7 flex flex-col justify-between h-full space-y-3">
          <div class="bg-milDeep/60 p-3 rounded-xl border border-milBorder text-xs space-y-1.5">
            <div class="text-milGold font-bold">【業務情境與美學重點】</div>
            <p class="text-milMuted leading-relaxed">
              海軍常態戰備巡弋與主權護衛。海平面壓在畫面下三分之一，艦艏劈開白色巨浪激起水霧，深海冷藍與白沫形成強烈色彩反差，右上留白天空放置海軍軍徽與大標題。
            </p>
          </div>

          <div class="bg-milDeep/80 p-3 rounded-xl border border-milBorder flex-1 flex flex-col justify-between">
            <div>
              <div class="flex items-center justify-between mb-1">
                <span class="text-xs font-bold text-green-400">◆ 正向提示詞 (Positive Prompt)：</span>
                <button onclick="copyPrompt('c3_pos', this)" class="text-[11px] text-milCyan hover:underline flex items-center gap-1 font-mono">
                  [複製提示詞]
                </button>
              </div>
              <pre id="c3_pos" class="text-[11px] text-milText font-mono whitespace-pre-wrap leading-tight max-h-36 overflow-y-auto bg-milNavy/60 p-2 rounded border border-milBorder/50">Breathtaking wide-angle military poster honoring Republic of China Navy. Modern stealth guided-missile frigate cutting fiercely through massive turbulent deep blue ocean waves in open Pacific. Sharp naval bow cleaves through towering white swells, dramatic spray and mist glistening in sunlight. Stormy yet majestic maritime sky above, silver-lined clouds and sunlight breaking through. Angular stealth superstructure, phased array radar panels. High contrast between deep abyssal ultramarine sea and dazzling white wave crests. Horizon line placed at lower third. Top half provides vast dramatic sky with clean space for official naval slogans. Cinematic marine photography, crystal clear droplets, 8k, heroic atmosphere --ar 2:3 --v 6.1 --style raw</pre>
            </div>
            <div class="mt-2 text-[11px] text-milMuted flex items-center justify-between">
              <span><strong>字體建議</strong>：大氣磅礴之蒙納剛黑體「同舟共濟・乘風破浪」</span>
              <span class="text-milGold font-mono">海軍艦隊指揮部</span>
            </div>
          </div>
        </div>
      </div>
    </div>

    <!-- CASE 4 -->
    <div class="slide-item w-full h-full justify-center p-4 md:p-8 bg-milCard/80 rounded-2xl border border-milBorder glow-card">
      <div class="flex items-center justify-between mb-3 border-b border-milBorder pb-2">
        <div>
          <span class="text-xs font-mono text-milGold">Case Study 04 ｜ 空防主權威懾</span>
          <h2 class="text-xl md:text-2xl font-bold text-white">空軍戰機穿雲破霧捍衛領空海報（音爆蒸氣環）</h2>
        </div>
        <span class="px-2.5 py-1 bg-milNavy rounded text-xs text-milCyan font-mono">--ar 2:3</span>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-12 gap-5 flex-1 overflow-hidden items-center">
        <div class="md:col-span-5 h-full max-h-[460px] flex items-center justify-center bg-milDeep/50 p-2 rounded-xl border border-milBorder">
          <img src="assets/fig_case4_airforce.png" alt="空軍戰機示意圖" class="max-h-full rounded-lg shadow-2xl cursor-pointer hover:scale-[1.02] transition" onclick="openLightbox(this.src)">
        </div>

        <div class="md:col-span-7 flex flex-col justify-between h-full space-y-3">
          <div class="bg-milDeep/60 p-3 rounded-xl border border-milBorder text-xs space-y-1.5">
            <div class="text-milGold font-bold">【業務情境與美學重點】</div>
            <p class="text-milMuted leading-relaxed">
              八一四空軍節與聯隊成軍特刊。45 度仰角穿音速拉升，後燃器橘紅尾焰與冰藍高空形成極致冷暖互補，機身凝結之白色音爆蒸氣錐帶來無可匹敵的速度震撼。
            </p>
          </div>

          <div class="bg-milDeep/80 p-3 rounded-xl border border-milBorder flex-1 flex flex-col justify-between">
            <div>
              <div class="flex items-center justify-between mb-1">
                <span class="text-xs font-bold text-green-400">◆ 正向提示詞 (Positive Prompt)：</span>
                <button onclick="copyPrompt('c4_pos', this)" class="text-[11px] text-milCyan hover:underline flex items-center gap-1 font-mono">
                  [複製提示詞]
                </button>
              </div>
              <pre id="c4_pos" class="text-[11px] text-milText font-mono whitespace-pre-wrap leading-tight max-h-36 overflow-y-auto bg-milNavy/60 p-2 rounded border border-milBorder/50">Dynamic aviation art poster celebrating ROC Air Force. Modern supersonic multirole fighter jet roaring upwards at dramatic 45-degree angle, piercing through atmospheric clouds into clear high-altitude skies. Aircraft executing high-G transonic pull, iconic white aerodynamic condensation vapor cone around fuselage and wingtips. Dual afterburners blazing with intense glowing orange-blue thermal exhaust rings. Gleaming metallic gray airframe catching brilliant sunset backlighting, sharp edge highlight along delta wings. Deep blue stratosphere above contrasting with golden cloud tops below. Upper-left quadrant has clean smooth deep sky for Air Force badge and bold typography title. 1/4000s shutter speed, photorealistic, 8k --ar 2:3 --v 6.1</pre>
            </div>
            <div class="mt-2 text-[11px] text-milMuted flex items-center justify-between">
              <span><strong>適用規格</strong>：聯隊大門大型垂直燈箱背板</span>
              <span class="text-milGold font-mono">空軍防空部隊</span>
            </div>
          </div>
        </div>
      </div>
    </div>

    <!-- CASE 5 -->
    <div class="slide-item w-full h-full justify-center p-4 md:p-8 bg-milCard/80 rounded-2xl border border-milBorder glow-card">
      <div class="flex items-center justify-between mb-3 border-b border-milBorder pb-2">
        <div>
          <span class="text-xs font-mono text-milGold">Case Study 05 ｜ 愛民救災紀實</span>
          <h2 class="text-xl md:text-2xl font-bold text-white">國軍軍民一心、防救災愛民紀實海報（工兵馳援）</h2>
        </div>
        <span class="px-2.5 py-1 bg-milNavy rounded text-xs text-milCyan font-mono">--ar 3:4</span>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-12 gap-5 flex-1 overflow-hidden items-center">
        <div class="md:col-span-5 h-full max-h-[460px] flex items-center justify-center bg-milDeep/50 p-2 rounded-xl border border-milBorder">
          <img src="assets/fig_case5_disaster_relief.png" alt="防救災海報示意圖" class="max-h-full rounded-lg shadow-2xl cursor-pointer hover:scale-[1.02] transition" onclick="openLightbox(this.src)">
        </div>

        <div class="md:col-span-7 flex flex-col justify-between h-full space-y-3">
          <div class="bg-milDeep/60 p-3 rounded-xl border border-milBorder text-xs space-y-1.5">
            <div class="text-milGold font-bold">【業務情境與美學重點】</div>
            <p class="text-milMuted leading-relaxed">
              風災後工兵深入鄉里清淤扶老。採用溫暖大地色與晨光暖調，特寫官兵沾滿泥濘卻充滿關懷的雙手攙扶受災長者，淺景深虛化後方工程車，傳達「軍愛民、民敬軍」溫情。
            </p>
          </div>

          <div class="bg-milDeep/80 p-3 rounded-xl border border-milBorder flex-1 flex flex-col justify-between">
            <div>
              <div class="flex items-center justify-between mb-1">
                <span class="text-xs font-bold text-green-400">◆ 正向提示詞 (Positive Prompt)：</span>
                <button onclick="copyPrompt('c5_pos', this)" class="text-[11px] text-milCyan hover:underline flex items-center gap-1 font-mono">
                  [複製提示詞]
                </button>
              </div>
              <pre id="c5_pos" class="text-[11px] text-milText font-mono whitespace-pre-wrap leading-tight max-h-36 overflow-y-auto bg-milNavy/60 p-2 rounded border border-milBorder/50">Heartwarming and touching documentary style humanitarian poster for Armed Forces disaster relief operations. Compassionate Taiwanese Army combat engineer soldier wearing rolled-up digital camouflage uniform, muddy tactical boots, gently assisting and supporting elderly rural grandmother walking safely across cleared village road after storm. Mud splatters showing hard work, warm reassuring smile, deep gratitude in grandmother's eyes. In blurred background, Army engineering vehicles clearing fallen debris. Gentle comforting morning sunlight breaking through clouds with warm golden hope. Earthy greens and warm timber tones. Upper quarter provides clean pale sky suitable for civilian-military solidarity headlines. Leica SL2, 50mm f/1.4 Summilux, Pulitzer prize winning composition --ar 3:4 --v 6.1 --style raw</pre>
            </div>
            <div class="mt-2 text-[11px] text-milMuted flex items-center justify-between">
              <span><strong>情感標語</strong>：「軍民同心・守護家園每一刻」</span>
              <span class="text-milGold font-mono">十軍團 / 八軍團</span>
            </div>
          </div>
        </div>
      </div>
    </div>

    <!-- CASE 6 -->
    <div class="slide-item w-full h-full justify-center p-4 md:p-8 bg-milCard/80 rounded-2xl border border-milBorder glow-card">
      <div class="flex items-center justify-between mb-3 border-b border-milBorder pb-2">
        <div>
          <span class="text-xs font-mono text-milGold">Case Study 06 ｜ 榮譽慶典主視覺</span>
          <h2 class="text-xl md:text-2xl font-bold text-white">九三軍人節官兵楷模榮譽表揚主視覺（大禮服勳章）</h2>
        </div>
        <span class="px-2.5 py-1 bg-milNavy rounded text-xs text-milCyan font-mono">--ar 2:3</span>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-12 gap-5 flex-1 overflow-hidden items-center">
        <div class="md:col-span-5 h-full max-h-[460px] flex items-center justify-center bg-milDeep/50 p-2 rounded-xl border border-milBorder">
          <img src="assets/fig_case6_armed_forces_day.png" alt="軍人節主視覺示意圖" class="max-h-full rounded-lg shadow-2xl cursor-pointer hover:scale-[1.02] transition" onclick="openLightbox(this.src)">
        </div>

        <div class="md:col-span-7 flex flex-col justify-between h-full space-y-3">
          <div class="bg-milDeep/60 p-3 rounded-xl border border-milBorder text-xs space-y-1.5">
            <div class="text-milGold font-bold">【業務情境與美學重點】</div>
            <p class="text-milMuted leading-relaxed">
              國軍楷模慶祝大會會場主視覺。嚴謹中央垂直軸心對稱，特寫大禮服胸前佩掛之金質勳獎章，微距聚焦金屬雕花反光；暗紅與海軍藍漸層背景，散發崇高尊嚴。
            </p>
          </div>

          <div class="bg-milDeep/80 p-3 rounded-xl border border-milBorder flex-1 flex flex-col justify-between">
            <div>
              <div class="flex items-center justify-between mb-1">
                <span class="text-xs font-bold text-green-400">◆ 正向提示詞 (Positive Prompt)：</span>
                <button onclick="copyPrompt('c6_pos', this)" class="text-[11px] text-milCyan hover:underline flex items-center gap-1 font-mono">
                  [複製提示詞]
                </button>
              </div>
              <pre id="c6_pos" class="text-[11px] text-milText font-mono whitespace-pre-wrap leading-tight max-h-36 overflow-y-auto bg-milNavy/60 p-2 rounded border border-milBorder/50">Prestigious and solemn keynote visual poster celebrating ROC Armed Forces Day (September 3rd). Stately close-up of distinguished Taiwanese military officer standing at rigorous attention in pristine dark navy formal dress uniform. On chest, prestigious military medals, gold braided aiguillette, and honorable ribbon bars meticulously pinned, catching brilliant theatrical spotlight gleam. Flawless symmetry, heroic vertical posture, chin held high with unwavering dignity. Rich backdrop of ceremonial crimson transitioning into royal navy blue, subtle golden embossed national emblem watermark. Golden light flare crossing medals. Upper half maintains immaculate dark negative space designed for formal event title. Masterpiece studio lighting, Hasselblad 120mm macro, 8k --ar 2:3 --v 6.1</pre>
            </div>
            <div class="mt-2 text-[11px] text-milMuted flex items-center justify-between">
              <span><strong>實體尺寸</strong>：國軍文藝中心簽到主看板 (寬 3m × 高 4.5m)</span>
              <span class="text-milGold font-mono">政治作戰局</span>
            </div>
          </div>
        </div>
      </div>
    </div>

    <!-- CASE 7 -->
    <div class="slide-item w-full h-full justify-center p-4 md:p-8 bg-milCard/80 rounded-2xl border border-milBorder glow-card">
      <div class="flex items-center justify-between mb-3 border-b border-milBorder pb-2">
        <div>
          <span class="text-xs font-mono text-milGold">Case Study 07 ｜ 保防資安警戒</span>
          <h2 class="text-xl md:text-2xl font-bold text-white">國軍保防安全宣導與防諜肅諜海報（數位資訊盾牌）</h2>
        </div>
        <span class="px-2.5 py-1 bg-milNavy rounded text-xs text-milCyan font-mono">--ar 2:3</span>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-12 gap-5 flex-1 overflow-hidden items-center">
        <div class="md:col-span-5 h-full max-h-[460px] flex items-center justify-center bg-milDeep/50 p-2 rounded-xl border border-milBorder">
          <img src="assets/fig_case7_security.png" alt="保防安全示意圖" class="max-h-full rounded-lg shadow-2xl cursor-pointer hover:scale-[1.02] transition" onclick="openLightbox(this.src)">
        </div>

        <div class="md:col-span-7 flex flex-col justify-between h-full space-y-3">
          <div class="bg-milDeep/60 p-3 rounded-xl border border-milBorder text-xs space-y-1.5">
            <div class="text-milGold font-bold">【業務情境與美學重點】</div>
            <p class="text-milMuted leading-relaxed">
              保防教育月走廊常態宣傳。新黑白科技冷調 (Cyber-Noir)，曜石黑底色對比鈷藍數位護盾，警示紅與高警戒黃撞色突刺，將抽象保防化為「鐵壁防禦」視覺符號。
            </p>
          </div>

          <div class="bg-milDeep/80 p-3 rounded-xl border border-milBorder flex-1 flex flex-col justify-between">
            <div>
              <div class="flex items-center justify-between mb-1">
                <span class="text-xs font-bold text-green-400">◆ 正向提示詞 (Positive Prompt)：</span>
                <button onclick="copyPrompt('c7_pos', this)" class="text-[11px] text-milCyan hover:underline flex items-center gap-1 font-mono">
                  [複製提示詞]
                </button>
              </div>
              <pre id="c7_pos" class="text-[11px] text-milText font-mono whitespace-pre-wrap leading-tight max-h-36 overflow-y-auto bg-milNavy/60 p-2 rounded border border-milBorder/50">Striking high-contrast modern counter-espionage and cybersecurity awareness poster for Armed Forces. Conceptual composition: formidable glowing crystalline digital energy shield engraved with geometric national crest, creating impenetrable barrier against crimson data corruption streams. In dark background, resolute silhouette of vigilant soldier standing guard before advanced radar network. Cyber-noir aesthetic: deep obsidian blacks, slate grays, cold cobalt cyan with stark warning crimson accents. Taut suspenseful atmosphere emphasizing loyalty and secrecy. Minimalist design with vast dark negative space across upper half for hotline and bold security slogan. Octane 3D render meets conceptual graphic design, hyper-clean vector contours, 8k --ar 2:3 --v 6.1</pre>
            </div>
            <div class="mt-2 text-[11px] text-milMuted flex items-center justify-between">
              <span><strong>檢舉專線標記</strong>：底部醒目植入「保防檢舉專線 0800-000-078」</span>
              <span class="text-milGold font-mono">保防安全處</span>
            </div>
          </div>
        </div>
      </div>
    </div>

    <!-- CASE 8 -->
    <div class="slide-item w-full h-full justify-center p-4 md:p-8 bg-milCard/80 rounded-2xl border border-milBorder glow-card">
      <div class="flex items-center justify-between mb-3 border-b border-milBorder pb-2">
        <div>
          <span class="text-xs font-mono text-milGold">Case Study 08 ｜ 全民後備動員</span>
          <h2 class="text-xl md:text-2xl font-bold text-white">後備軍人教育召集精實訓練海報（就地動員保家邦）</h2>
        </div>
        <span class="px-2.5 py-1 bg-milNavy rounded text-xs text-milCyan font-mono">--ar 3:4</span>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-12 gap-5 flex-1 overflow-hidden items-center">
        <div class="md:col-span-5 h-full max-h-[460px] flex items-center justify-center bg-milDeep/50 p-2 rounded-xl border border-milBorder">
          <img src="assets/fig_case8_reservist.png" alt="後備教召示意圖" class="max-h-full rounded-lg shadow-2xl cursor-pointer hover:scale-[1.02] transition" onclick="openLightbox(this.src)">
        </div>

        <div class="md:col-span-7 flex flex-col justify-between h-full space-y-3">
          <div class="bg-milDeep/60 p-3 rounded-xl border border-milBorder text-xs space-y-1.5">
            <div class="text-milGold font-bold">【業務情境與美學重點】</div>
            <p class="text-milMuted leading-relaxed">
              新制 14 天教召動員紀實。特寫成熟堅毅的後備戰士臉龐滾落之真實汗珠與迷彩汗斑，眼神透過準星凝視前方，背景為農村田野防禦陣地，凸顯保鄉保土決心。
            </p>
          </div>

          <div class="bg-milDeep/80 p-3 rounded-xl border border-milBorder flex-1 flex flex-col justify-between">
            <div>
              <div class="flex items-center justify-between mb-1">
                <span class="text-xs font-bold text-green-400">◆ 正向提示詞 (Positive Prompt)：</span>
                <button onclick="copyPrompt('c8_pos', this)" class="text-[11px] text-milCyan hover:underline flex items-center gap-1 font-mono">
                  [複製提示詞]
                </button>
              </div>
              <pre id="c8_pos" class="text-[11px] text-milText font-mono whitespace-pre-wrap leading-tight max-h-36 overflow-y-auto bg-milNavy/60 p-2 rounded border border-milBorder/50">Authentic gritty documentary military poster honoring Taiwanese army reservist mobilization training. Intense macro portrait of mature, determined Taiwanese reservist soldier in modern digital camouflage gear and tactical vest, participating in tactical drills. Real beads of sweat rolling down weathered cheek, dirt smudges on jawline showing honest dedication, focused gaze peering through iron sights. In background, squad mates advancing across rural farmland defense perimeter under overcast skies. Desaturated tactical greens, earthy clay tones, high dynamic range capturing uniform weave. Ample quiet space at top for slogans. Canon EOS R5, RF 85mm f/1.2L at f/2.0, razor-sharp focus on eye, cinematic realism, 8k --ar 3:4 --v 6.1 --style raw</pre>
            </div>
            <div class="mt-2 text-[11px] text-milMuted flex items-center justify-between">
              <span><strong>標語設計</strong>：魏碑體「召之即來・來之能戰——就地動員保家邦」</span>
              <span class="text-milGold font-mono">全民防衛動員署</span>
            </div>
          </div>
        </div>
      </div>
    </div>

    <!-- CASE 9 -->
    <div class="slide-item w-full h-full justify-center p-4 md:p-8 bg-milCard/80 rounded-2xl border border-milBorder glow-card">
      <div class="flex items-center justify-between mb-3 border-b border-milBorder pb-2">
        <div>
          <span class="text-xs font-mono text-milGold">Case Study 09 ｜ 官兵身心守護</span>
          <h2 class="text-xl md:text-2xl font-bold text-white">國軍心理衛生心輔關懷宣導海報（溫馨手繪心連心）</h2>
        </div>
        <span class="px-2.5 py-1 bg-milNavy rounded text-xs text-milCyan font-mono">--ar 3:4</span>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-12 gap-5 flex-1 overflow-hidden items-center">
        <div class="md:col-span-5 h-full max-h-[460px] flex items-center justify-center bg-milDeep/50 p-2 rounded-xl border border-milBorder">
          <img src="assets/fig_case9_mental_health.png" alt="心輔關懷示意圖" class="max-h-full rounded-lg shadow-2xl cursor-pointer hover:scale-[1.02] transition" onclick="openLightbox(this.src)">
        </div>

        <div class="md:col-span-7 flex flex-col justify-between h-full space-y-3">
          <div class="bg-milDeep/60 p-3 rounded-xl border border-milBorder text-xs space-y-1.5">
            <div class="text-milGold font-bold">【業務情境與美學重點】</div>
            <p class="text-milMuted leading-relaxed">
              營區防自我傷害與心輔推廣。顛覆冷硬武器，改採溫暖水彩插畫風 (Watercolor)，以迷彩雙手捧護綠色嫩芽，粉綠與溫暖米黃配色，散發療癒與傾聽同行的關懷力量。
            </p>
          </div>

          <div class="bg-milDeep/80 p-3 rounded-xl border border-milBorder flex-1 flex flex-col justify-between">
            <div>
              <div class="flex items-center justify-between mb-1">
                <span class="text-xs font-bold text-green-400">◆ 正向提示詞 (Positive Prompt)：</span>
                <button onclick="copyPrompt('c9_pos', this)" class="text-[11px] text-milCyan hover:underline flex items-center gap-1 font-mono">
                  [複製提示詞]
                </button>
              </div>
              <pre id="c9_pos" class="text-[11px] text-milText font-mono whitespace-pre-wrap leading-tight max-h-36 overflow-y-auto bg-milNavy/60 p-2 rounded border border-milBorder/50">Gentle, uplifting, soothing mental health awareness poster designed for military community. Warm artistic watercolor illustration depicting soldier's hands wearing soft camo cuffs, gently cupping and nurturing tender green sprouting seedling of hope. Soft golden morning sun rays filtering through peaceful clouds, delicate warm glow. Tranquil rolling green hills and gentle flying dove symbolizing healing. Calming pastel color palette: soft sage green, warm cream yellow, serene sky blue. Minimalist and spacious composition with abundant airy space at top and bottom for supportive mental wellness helpline typography. Clean vector meets organic watercolor textures, therapeutic, comforting mood, high res --ar 3:4 --v 6.1</pre>
            </div>
            <div class="mt-2 text-[11px] text-milMuted flex items-center justify-between">
              <span><strong>心輔專線</strong>：心理衛生中心 24 小時諮詢專線 1985</span>
              <span class="text-milGold font-mono">各軍種心輔中心</span>
            </div>
          </div>
        </div>
      </div>
    </div>

    <!-- CASE 10 -->
    <div class="slide-item w-full h-full justify-center p-4 md:p-8 bg-milCard/80 rounded-2xl border border-milBorder glow-card">
      <div class="flex items-center justify-between mb-3 border-b border-milBorder pb-2">
        <div>
          <span class="text-xs font-mono text-milGold">Case Study 10 ｜ 全民同樂嘉年華</span>
          <h2 class="text-xl md:text-2xl font-bold text-white">全民國防教育「營區開放日」嘉年華海報（彩煙衝場）</h2>
        </div>
        <span class="px-2.5 py-1 bg-milNavy rounded text-xs text-milCyan font-mono">--ar 2:3</span>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-12 gap-5 flex-1 overflow-hidden items-center">
        <div class="md:col-span-5 h-full max-h-[460px] flex items-center justify-center bg-milDeep/50 p-2 rounded-xl border border-milBorder">
          <img src="assets/fig_case10_open_day.png" alt="營區開放日海報示意圖" class="max-h-full rounded-lg shadow-2xl cursor-pointer hover:scale-[1.02] transition" onclick="openLightbox(this.src)">
        </div>

        <div class="md:col-span-7 flex flex-col justify-between h-full space-y-3">
          <div class="bg-milDeep/60 p-3 rounded-xl border border-milBorder text-xs space-y-1.5">
            <div class="text-milGold font-bold">【業務情境與美學重點】</div>
            <p class="text-milMuted leading-relaxed">
              年度知性之旅大盛會。高飽和嘉年華構圖，雷虎小組藍白紅三色彩煙橫貫天際形成優美弧線框，孩童揮舞國旗笑臉，營造全民同樂與軍民一家親的歡樂節慶感。
            </p>
          </div>

          <div class="bg-milDeep/80 p-3 rounded-xl border border-milBorder flex-1 flex flex-col justify-between">
            <div>
              <div class="flex items-center justify-between mb-1">
                <span class="text-xs font-bold text-green-400">◆ 正向提示詞 (Positive Prompt)：</span>
                <button onclick="copyPrompt('c10_pos', this)" class="text-[11px] text-milCyan hover:underline flex items-center gap-1 font-mono">
                  [複製提示詞]
                </button>
              </div>
              <pre id="c10_pos" class="text-[11px] text-milText font-mono whitespace-pre-wrap leading-tight max-h-36 overflow-y-auto bg-milNavy/60 p-2 rounded border border-milBorder/50">Vibrant, joyful, festive grand poster for National Defense Education Open Camp Day carnival. High in dazzling sunny blue sky, aerobatic demonstration team performs precision flyover, trailing spectacular vivid red, white, blue colored smoke trails curving gracefully across horizon. On airfield tarmac in lower foreground, excited Taiwanese children and happy families holding small national flags wave enthusiastically toward sky. Static displays of helicopters and modern tanks with colorful banners. Bright daylight, grand panoramic perspective capturing lively harmony between military and civilian. Upper third maintains clean open blue sky framed by smoke arches for event headline and schedule details. 8k --ar 2:3 --v 6.1</pre>
            </div>
            <div class="mt-2 text-[11px] text-milMuted flex items-center justify-between">
              <span><strong>刊登通路</strong>：捷運/高鐵燈箱、接駁專車車體廣告</span>
              <span class="text-milGold font-mono">國防部政戰局</span>
            </div>
          </div>
        </div>
      </div>
    </div>

    <!-- CASE 11 -->
    <div class="slide-item w-full h-full justify-center p-4 md:p-8 bg-milCard/80 rounded-2xl border border-milBorder glow-card">
      <div class="flex items-center justify-between mb-3 border-b border-milBorder pb-2">
        <div>
          <span class="text-xs font-mono text-milGold">Case Study 11 ｜ 國防科技自主</span>
          <h2 class="text-xl md:text-2xl font-bold text-white">國防自主科技研發與軍事特展海報（先進無人機）</h2>
        </div>
        <span class="px-2.5 py-1 bg-milNavy rounded text-xs text-milCyan font-mono">--ar 2:3</span>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-12 gap-5 flex-1 overflow-hidden items-center">
        <div class="md:col-span-5 h-full max-h-[460px] flex items-center justify-center bg-milDeep/50 p-2 rounded-xl border border-milBorder">
          <img src="assets/fig_case11_defense_tech.png" alt="國防自主特展示意圖" class="max-h-full rounded-lg shadow-2xl cursor-pointer hover:scale-[1.02] transition" onclick="openLightbox(this.src)">
        </div>

        <div class="md:col-span-7 flex flex-col justify-between h-full space-y-3">
          <div class="bg-milDeep/60 p-3 rounded-xl border border-milBorder text-xs space-y-1.5">
            <div class="text-milGold font-bold">【業務情境與美學重點】</div>
            <p class="text-milMuted leading-relaxed">
              中科院與國防自主研發成果大展。極致未來感，流線型匿蹤無人機滑翔於深夜星空，周圍環繞全息三維雷達脈衝波紋與數據鏈網格，彰顯「科技強軍」戰略視野。
            </p>
          </div>

          <div class="bg-milDeep/80 p-3 rounded-xl border border-milBorder flex-1 flex flex-col justify-between">
            <div>
              <div class="flex items-center justify-between mb-1">
                <span class="text-xs font-bold text-green-400">◆ 正向提示詞 (Positive Prompt)：</span>
                <button onclick="copyPrompt('c11_pos', this)" class="text-[11px] text-milCyan hover:underline flex items-center gap-1 font-mono">
                  [複製提示詞]
                </button>
              </div>
              <pre id="c11_pos" class="text-[11px] text-milText font-mono whitespace-pre-wrap leading-tight max-h-36 overflow-y-auto bg-milNavy/60 p-2 rounded border border-milBorder/50">Futuristic high-tech keynote exhibition poster showcasing indigenous defense technology and defense autonomy. Sleek stealthy unmanned combat aerial vehicle (UCAV) soaring gracefully through deep midnight blue cybernetic sky. Drone surrounded by glowing holographic tactical telemetry interfaces, 3D radar wireframes, and luminous digital data link nodes connecting defense networks. Clean aerodynamic composite carbon-fiber body reflecting subtle neon cyan accents. High-tech radar domes on distant mountain crests. Imposing minimalist aesthetic, deep abyss blue and graphite black canvas with crisp typography copy space. Cinema 4D and Octane sci-fi visualization style, 8k --ar 2:3 --v 6.1</pre>
            </div>
            <div class="mt-2 text-[11px] text-milMuted flex items-center justify-between">
              <span><strong>應用場景</strong>：世貿航太軍事展覽入口巨型迎賓背板</span>
              <span class="text-milGold font-mono">國家中山科學研究院</span>
            </div>
          </div>
        </div>
      </div>
    </div>

    <!-- ==================== SLIDE 21: 電腦操作與局部重繪 ==================== -->
    <div class="slide-item w-full h-full justify-center p-6 md:p-10 bg-milCard/80 rounded-2xl border border-milBorder glow-card">
      <div class="mb-4">
        <span class="text-xs font-mono text-milGold tracking-widest uppercase">Computer Operations 01 ｜ 電腦實機操作</span>
        <h2 class="text-2xl md:text-3xl font-bold text-white mt-1">生圖操作與局部重繪 (Inpainting) 瑕疵修復</h2>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-3 gap-5 my-auto">
        <div class="bg-milDeep/60 p-4 rounded-xl border border-milBorder">
          <div class="text-milCyan font-bold text-sm mb-2 flex items-center gap-1.5">
            <span>💻 步驟一</span> /imagine 指令輸入
          </div>
          <p class="text-xs text-milMuted leading-relaxed mb-3">
            在對話框輸入 `/imagine`，貼入包含「五大支柱語法」的提示詞，確認已加上直式海報參數 `--ar 2:3` 或 `--ar 3:4`。
          </p>
          <div class="p-2 bg-milNavy rounded font-mono text-[10px] text-milGold">
            /imagine prompt: [英文字串] --ar 2:3
          </div>
        </div>

        <div class="bg-milDeep/60 p-4 rounded-xl border border-milBorder">
          <div class="text-milCyan font-bold text-sm mb-2 flex items-center gap-1.5">
            <span>🔍 步驟二</span> 四格預覽選拔
          </div>
          <p class="text-xs text-milMuted leading-relaxed mb-3">
            約 45 秒後生成四格預覽。滿意該張構圖但細節需調整時點選 `V1~V4`；完全符合預期直接點擊 `U1~U4` 提取高畫質原圖。
          </p>
          <div class="flex gap-2 text-[11px] font-mono">
            <span class="px-2 py-1 bg-milNavy rounded text-white">U = Upscale</span>
            <span class="px-2 py-1 bg-milNavy rounded text-white">V = Variation</span>
          </div>
        </div>

        <div class="bg-milDeep/60 p-4 rounded-xl border border-milCyan/40">
          <div class="text-milCyan font-bold text-sm mb-2 flex items-center gap-1.5">
            <span>🖌️ 步驟三</span> Inpainting 瑕疵修復
          </div>
          <p class="text-xs text-milMuted leading-relaxed mb-3">
            點擊 `Vary (Region)`，用筆刷塗抹出問題的手指或雙槍管，清空原提示詞，單獨輸入手部解剖詞即可瞬間修復！
          </p>
          <div class="p-2 bg-milNavy rounded font-mono text-[10px] text-green-300">
            natural hand, 5 fingers, gripping rifle
          </div>
        </div>
      </div>

      <div class="mt-4 p-3 bg-milNavy/50 rounded-lg border border-milBorder text-xs text-milMuted">
        💡 <strong>行政小撇步</strong>：切勿因為官兵多了一根手指就直接刪除整張優秀構圖，善用局部重繪可在 20 秒內完美修正！
      </div>
    </div>

    <!-- ==================== SLIDE 22: 超解析度放大 300 DPI ==================== -->
    <div class="slide-item w-full h-full justify-center p-6 md:p-10 bg-milCard/80 rounded-2xl border border-milBorder glow-card">
      <div class="mb-4">
        <span class="text-xs font-mono text-milGold tracking-widest uppercase">Computer Operations 02 ｜ 印刷解析度管理</span>
        <h2 class="text-2xl md:text-3xl font-bold text-white mt-1">AI 圖片超解析度無損放大（從 72 跳躍至 300 DPI）</h2>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-2 gap-6 my-auto items-center">
        <!-- 對比表 -->
        <div class="bg-milDeep/60 p-4 rounded-xl border border-milBorder text-xs space-y-3">
          <div class="text-sm font-bold text-white flex items-center gap-2">
            <span>📊</span> 實體印刷解析度生死線
          </div>
          <div class="p-2.5 rounded bg-red-950/30 border border-red-900/40">
            <div class="text-milRed font-bold mb-1">❌ 原生 AI 生成圖 (1024 × 1536 像素)</div>
            <p class="text-milMuted">若直接拉大印製全開 (B1) 海報，實體解析度僅剩 35 DPI。人物面孔模糊成團，迷彩顆粒布滿馬賽克鋸齒！</p>
          </div>
          <div class="p-2.5 rounded bg-green-950/30 border border-green-800/40">
            <div class="text-green-400 font-bold mb-1">✔ 經 Upscayl / ESRGAN 放大後 (8192 × 12288 像素)</div>
            <p class="text-milText">神經網路補插值放大 8 倍，突破 1 億畫素，實體精準達到 <strong>300 DPI</strong> 頂級印刷標準，纖毫畢現！</p>
          </div>
        </div>

        <!-- 軟體介紹 -->
        <div class="bg-milDeep/60 p-4 rounded-xl border border-milGold/40 text-xs space-y-3">
          <div class="text-sm font-bold text-milGold flex items-center gap-2">
            <span>🛡️</span> 推薦離線開源工具：Upscayl
          </div>
          <ul class="space-y-2 text-milMuted">
            <li class="flex items-start gap-2">
              <span class="text-milGold">•</span>
              <span><strong>完全斷網離線運行</strong>：符合國軍資安規範，機敏營區電腦亦可安心運行。</span>
            </li>
            <li class="flex items-start gap-2">
              <span class="text-milGold">•</span>
              <span><strong>開源免費無版權爭議</strong>：支援 Windows/Mac，操作直覺只需拖入圖檔。</span>
            </li>
            <li class="flex items-start gap-2">
              <span class="text-milGold">•</span>
              <span><strong>推薦核心模型</strong>：選擇 `Digital Art` 或 `General Photo (Fast)`，勾選 4X~8X。</span>
            </li>
          </ul>
          <div class="p-2 bg-milNavy/80 rounded border border-milBorder font-mono text-[11px] text-milCyan">
            全開 (B1: 728×1030mm) 印刷標準：8598 × 12165 像素
          </div>
        </div>
      </div>
    </div>

    <!-- ==================== SLIDE 23: 後期排版與 CMYK 色彩 ==================== -->
    <div class="slide-item w-full h-full justify-center p-6 md:p-10 bg-milCard/80 rounded-2xl border border-milBorder glow-card">
      <div class="mb-4">
        <span class="text-xs font-mono text-milGold tracking-widest uppercase">Computer Operations 03 ｜ 排版與印刷校色</span>
        <h2 class="text-2xl md:text-3xl font-bold text-white mt-1">海報後期排版合成與 RGB 轉 CMYK 校色指引</h2>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-3 gap-5 my-auto">
        <div class="bg-milDeep/60 p-4 rounded-xl border border-milBorder">
          <div class="text-milGold font-bold text-sm mb-2 flex items-center gap-1.5">
            <span>📐 工序一</span> 建立 3mm 出血邊
          </div>
          <p class="text-xs text-milMuted leading-relaxed">
            新建海報畫布時，四邊必須各加 3mm 出血（例如 A1 尺寸 594×841mm，畫布設為 600×847mm），防止印刷廠裁刀裁切時偏差露白。
          </p>
        </div>

        <div class="bg-milDeep/60 p-4 rounded-xl border border-milBorder">
          <div class="text-milCyan font-bold text-sm mb-2 flex items-center gap-1.5">
            <span>🖋️ 工序二</span> 向量軍徽與文字樣式
          </div>
          <p class="text-xs text-milMuted leading-relaxed">
            在 Photopea 或 Photoshop 頂端留白處套入大標題，加入 5px 柔和陰影與 1px 描邊脫離背景；植入官方透明軍徽向量檔。
          </p>
        </div>

        <div class="bg-milDeep/60 p-4 rounded-xl border border-milRed">
          <div class="text-milRed font-bold text-sm mb-2 flex items-center gap-1.5">
            <span>🎨 工序三</span> 文字強制單色黑 (K100)
          </div>
          <p class="text-xs text-milMuted leading-relaxed">
            印刷色彩切換為 `Japan Color 2001 Coated`。小字電話號碼務必設為單色黑（C:0, M:0, Y:0, K:100），杜絕四色黑套印模糊重影！
          </p>
        </div>
      </div>

      <div class="mt-4 p-3 bg-milNavy/50 rounded-lg border border-milBorder text-xs text-white flex items-center justify-between">
        <span>🌐 <strong>免安裝網頁工具推薦</strong>：公務電腦無 PS 授權時，可直接使用瀏覽器開啟免安裝之 <strong>Photopea</strong> (www.photopea.com) 進行排版！</span>
      </div>
    </div>

    <!-- ==================== SLIDE 24: 互動式出刊自我審查 ==================== -->
    <div class="slide-item w-full h-full justify-center p-6 md:p-10 bg-milCard/80 rounded-2xl border border-milBorder glow-card overflow-y-auto">
      <div class="flex items-center justify-between mb-3 border-b border-milBorder pb-2">
        <div>
          <span class="text-xs font-mono text-milRed uppercase tracking-wider">Quality Assurance ｜ 互動式安全審查</span>
          <h2 class="text-xl md:text-2xl font-bold text-white">國軍文宣品出刊前「五道保防與法規安全檢查表」</h2>
        </div>
        <!-- Progress Gauge -->
        <div class="flex items-center gap-2 bg-milDeep px-3 py-1 rounded-full border border-milBorder">
          <span class="text-xs text-milMuted">審查合格率：</span>
          <span id="qaPercent" class="text-sm font-bold text-milRed font-mono">0%</span>
        </div>
      </div>

      <p class="text-xs text-milMuted mb-3">請點擊以下複選框，模擬執行送印前的逐項安全核對：</p>

      <div class="space-y-2.5 my-auto">
        <label class="flex items-start gap-3 p-3 rounded-xl bg-milDeep/60 border border-milBorder hover:border-milGold/40 cursor-pointer transition">
          <input type="checkbox" class="qa-checkbox mt-0.5 w-4 h-4 rounded text-milGold bg-milNavy border-milBorder focus:ring-0" onchange="updateQAGauge()">
          <div class="text-xs">
            <span class="font-bold text-white">【第一道：保密安全審查】</span>
            <span class="text-milMuted">畫面未出現任何涉密雷達天線、未公開軍品內部構造、通信密碼機及戰備陣地精確座標。</span>
            <span class="text-milGold font-mono ml-2">(保防官核簽)</span>
          </div>
        </label>

        <label class="flex items-start gap-3 p-3 rounded-xl bg-milDeep/60 border border-milBorder hover:border-milGold/40 cursor-pointer transition">
          <input type="checkbox" class="qa-checkbox mt-0.5 w-4 h-4 rounded text-milGold bg-milNavy border-milBorder focus:ring-0" onchange="updateQAGauge()">
          <div class="text-xs">
            <span class="font-bold text-white">【第二道：軍紀禮節形象審查】</span>
            <span class="text-milMuted">官兵鋼盔繫帶扣合確實、軍服徽章縫製位置與階級正確、無多餘手指或穿幫儀態。</span>
            <span class="text-milGold font-mono ml-2">(輔導長核簽)</span>
          </div>
        </label>

        <label class="flex items-start gap-3 p-3 rounded-xl bg-milDeep/60 border border-milBorder hover:border-milGold/40 cursor-pointer transition">
          <input type="checkbox" class="qa-checkbox mt-0.5 w-4 h-4 rounded text-milGold bg-milNavy border-milBorder focus:ring-0" onchange="updateQAGauge()">
          <div class="text-xs">
            <span class="font-bold text-white">【第三道：著作權與法規審查】</span>
            <span class="text-milMuted">提示詞未侵犯特定藝術家風格版權、海報所用字體具備公務商業合法授權。</span>
            <span class="text-milGold font-mono ml-2">(政戰官核簽)</span>
          </div>
        </label>

        <label class="flex items-start gap-3 p-3 rounded-xl bg-milDeep/60 border border-milBorder hover:border-milGold/40 cursor-pointer transition">
          <input type="checkbox" class="qa-checkbox mt-0.5 w-4 h-4 rounded text-milGold bg-milNavy border-milBorder focus:ring-0" onchange="updateQAGauge()">
          <div class="text-xs">
            <span class="font-bold text-white">【第四道：標語文案精確審查】</span>
            <span class="text-milMuted">招募電話 0800、心輔專線 1985、活動日期民國年份與部隊正式全銜無錯別字。</span>
            <span class="text-milGold font-mono ml-2">(行政承辦核簽)</span>
          </div>
        </label>

        <label class="flex items-start gap-3 p-3 rounded-xl bg-milDeep/60 border border-milBorder hover:border-milGold/40 cursor-pointer transition">
          <input type="checkbox" class="qa-checkbox mt-0.5 w-4 h-4 rounded text-milGold bg-milNavy border-milBorder focus:ring-0" onchange="updateQAGauge()">
          <div class="text-xs">
            <span class="font-bold text-white">【第五道：印刷品質規格審查】</span>
            <span class="text-milMuted">實體尺寸精確、四邊保留 3mm 出血邊、解析度達 300 DPI、公務小字設為單色黑 (K100)。</span>
            <span class="text-milGold font-mono ml-2">(美編承辦核簽)</span>
          </div>
        </label>
      </div>

      <div id="qaNotice" class="p-2.5 bg-milNavy/50 rounded-lg border border-milBorder text-xs text-milMuted flex items-center justify-between">
        <span>狀態：尚未完成全數查驗，依規嚴禁直接交付印刷。</span>
        <span class="text-milRed font-mono font-bold">待審查</span>
      </div>
    </div>

    <!-- ==================== SLIDE 25: 參考文獻與結語 ==================== -->
    <div class="slide-item w-full h-full justify-center p-6 md:p-10 bg-milCard/80 rounded-2xl border border-milBorder glow-card">
      <div class="mb-4">
        <span class="text-xs font-mono text-milGold tracking-widest uppercase">References & Conclusion ｜ 文獻與結語</span>
        <h2 class="text-2xl md:text-3xl font-bold text-white mt-1">參考文獻、法規來源與結語</h2>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-2 gap-4 my-auto text-xs">
        <div class="bg-milDeep/60 p-4 rounded-xl border border-milBorder space-y-2">
          <div class="text-sm font-bold text-milGold mb-1">軍方官方依據規範</div>
          <p class="text-milMuted">• 國防部政治作戰局《國軍政治作戰教範（文宣心戰篇）》</p>
          <p class="text-milMuted">• 國防部保防安全處《國軍保防工作手冊》</p>
          <p class="text-milMuted">• 政治作戰局文宣心戰處《國軍各級部隊文宣品編印與發行審查作業要領》</p>
          <p class="text-milMuted">• 青年日報社《國軍軍事新聞傳播與平面視覺設計工作手冊》</p>
          <p class="text-milMuted">• 國防部全民防衛動員署《全民國防教育宣導規劃與文宣教材編製指引》</p>
        </div>

        <div class="bg-milDeep/60 p-4 rounded-xl border border-milBorder space-y-2">
          <div class="text-sm font-bold text-milCyan mb-1">政府與技術國際規範</div>
          <p class="text-milMuted">• 行政院《政府機關使用生成式AI參考指引》</p>
          <p class="text-milMuted">• Stability AI Technical Report (SDXL High-Resolution Synthesis)</p>
          <p class="text-milMuted">• Midjourney Documentation & Style Reference System v6.1</p>
          <p class="text-milMuted">• ISO 12647-2 國際印刷標準與色彩分離規範</p>
          <p class="text-milMuted">• The Non-Designer's Design Book 四大設計核心原則</p>
        </div>
      </div>

      <div class="mt-6 p-4 bg-gradient-to-r from-milNavy via-milDeep to-milNavy rounded-xl border border-milGold/40 text-center">
        <h3 class="text-base font-bold text-white mb-1">
          掌握現代生成式 AI 武器，共築堅定國防文宣心戰戰力！
        </h3>
        <p class="text-xs text-milMuted mb-3">
          歡迎基層同仁結合本簡報與完整 Word 指南手冊，在確保機密安全的前提下，大膽實踐美學創意。
        </p>
        <a href="國軍生成式AI文宣大海報製作教學手冊.docx" class="inline-flex items-center gap-2 px-4 py-2 rounded-lg bg-milGold text-milDeep font-bold text-xs hover:bg-yellow-400 transition" download>
          <svg class="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-4l-4 4m0 0l-4-4m4 4V4"/></svg>
          下載完整 Word 版教學手冊 (.docx)
        </a>
      </div>
    </div>

  </main>

  <!-- BOTTOM BAR: Controls & Presentation Navigation -->
  <footer class="h-16 bg-milNavy/90 backdrop-blur border-t border-milBorder px-4 md:px-8 flex items-center justify-between shrink-0 z-30">
    <div class="flex items-center gap-2 text-xs text-milMuted hidden sm:flex">
      <span class="inline-block w-2 h-2 rounded-full bg-milGold animate-pulse"></span>
      <span id="slideTitleDisplay" class="font-medium text-white truncate max-w-xs md:max-w-md">封面</span>
    </div>

    <!-- Center Navigation Controls -->
    <div class="flex items-center gap-3 mx-auto sm:mx-0">
      <button id="prevBtn" class="flex items-center gap-1.5 px-4 py-2 rounded-lg bg-milCard hover:bg-milBorder border border-milBorder text-sm font-bold text-white transition active:scale-95 disabled:opacity-40 disabled:pointer-events-none">
        <svg class="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M15 19l-7-7 7-7"/></svg>
        <span>上一頁</span>
      </button>

      <!-- Jump dropdown -->
      <select id="slideSelect" class="bg-milDeep border border-milBorder text-xs text-milText rounded-lg px-2 py-2 focus:outline-none focus:border-milGold">
        <!-- populated dynamically -->
      </select>

      <button id="nextBtn" class="flex items-center gap-1.5 px-4 py-2 rounded-lg bg-milGold hover:bg-yellow-400 text-milDeep text-sm font-bold transition active:scale-95 disabled:opacity-40 disabled:pointer-events-none">
        <span>下一頁</span>
        <svg class="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M9 5l7 7-7 7"/></svg>
      </button>
    </div>

    <!-- Hotkeys help -->
    <div class="text-xs text-milMuted hidden lg:block font-mono">
      [Space / →] 下一頁 ｜ [←] 上一頁 ｜ [F] 全螢幕
    </div>
  </footer>

  <!-- ==================== SLIDE OVERVIEW MODAL ==================== -->
  <div id="menuModal" class="fixed inset-0 bg-milDeep/90 backdrop-blur-md z-50 hidden flex flex-col p-6 md:p-12 overflow-y-auto">
    <div class="flex items-center justify-between max-w-6xl w-full mx-auto mb-6 border-b border-milBorder pb-4">
      <div>
        <h2 class="text-2xl font-bold text-white flex items-center gap-2">
          <span class="text-milGold">★</span> 投影片全覽目錄 (Slide Index)
        </h2>
        <p class="text-xs text-milMuted mt-1">點擊任意卡片可直接切換跳轉至該投影片</p>
      </div>
      <button id="closeMenuBtn" class="p-2 rounded-lg bg-milCard hover:bg-milBorder border border-milBorder text-white text-sm">
        ✕ 關閉
      </button>
    </div>

    <div id="gridIndexContainer" class="grid grid-cols-2 sm:grid-cols-3 md:grid-cols-4 lg:grid-cols-5 gap-3.5 max-w-6xl w-full mx-auto">
      <!-- Generated via JS -->
    </div>
  </div>

  <!-- ==================== IMAGE LIGHTBOX MODAL ==================== -->
  <div id="lightboxModal" class="fixed inset-0 bg-black/95 z-50 hidden flex flex-col items-center justify-center p-4 cursor-zoom-out" onclick="closeLightbox()">
    <div class="relative max-w-4xl max-h-full flex flex-col items-center">
      <img id="lightboxImg" src="" alt="放大預覽" class="max-h-[85vh] max-w-full rounded-lg shadow-2xl border border-milBorder">
      <p class="text-xs text-milMuted mt-3 font-mono">點擊任意處關閉燈箱</p>
    </div>
  </div>

  <!-- ==================== COPY NOTIFICATION TOAST ==================== -->
  <div id="toast" class="fixed bottom-20 right-8 bg-milCyan text-milDeep px-4 py-2 rounded-lg font-bold text-xs shadow-2xl flex items-center gap-2 transform translate-y-10 opacity-0 transition-all duration-300 pointer-events-none z-50">
    <svg class="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M5 13l4 4L19 7"/></svg>
    <span>提示詞已成功複製到剪貼簿！</span>
  </div>

  <!-- SCRIPT -->
  <script>
    const slides = Array.from(document.querySelectorAll('.slide-item'));
    const totalSlides = slides.length;
    let currentSlide = 0;

    const slideTitles = [
      "封面：國軍生成式 AI 影像生成與海報攻略",
      "緒論：基層文宣痛點 vs. AI 賦能價值",
      "保防：國軍生成式 AI 應用五大保防鐵律",
      "流程：國軍 AI 文宣海報標準作業流程 (SOP)",
      "美學：三大視覺構圖法則（三分/對稱/引導線）",
      "美學：海報排版生命線——預留留白 (Copy Space)",
      "美學：光影塑造英雄感（輪廓光/體積光/明暗）",
      "美學：三軍色彩心理學與三大視覺字體層級",
      "語法：提示詞工程五大支柱公式與負面詞",
      "案例01：國軍年度志願役專業人才招募海報",
      "案例02：漢光演習八輪甲車操演紀實風動員海報",
      "案例03：海軍艦隊遠航巡弋與捍衛海疆海報",
      "案例04：空軍戰機穿雲破霧捍衛領空精神海報",
      "案例05：國軍軍民一心、防救災愛民紀實海報",
      "案例06：九三軍人節官兵楷模表揚大會主視覺",
      "案例07：國軍保防安全宣導與防諜肅諜海報",
      "案例08：後備軍人教育召集精實訓練海報",
      "案例09：國軍心理衛生推廣與心輔關懷海報",
      "案例10：全民國防教育「營區開放日」嘉年華海報",
      "案例11：國防自主科技研發與軍事特展海報",
      "操作：Midjourney 指令輸入與 Inpainting 局部重繪",
      "操作：開源離線 Upscayl 躍升 300 DPI 印刷標準",
      "操作：後期海報排版合成與 RGB 轉 CMYK 校色",
      "審查：國軍文宣出刊前五道保防安全自我檢查表",
      "結語：參考文獻來源與完整手冊 Word 檔下載"
    ];

    // Elements
    const currentNumEl = document.getElementById('currentSlideNum');
    const totalNumEl = document.getElementById('totalSlidesNum');
    const progressEl = document.getElementById('progressBar');
    const titleDisplayEl = document.getElementById('slideTitleDisplay');
    const slideSelectEl = document.getElementById('slideSelect');
    const prevBtn = document.getElementById('prevBtn');
    const nextBtn = document.getElementById('nextBtn');

    // Populate Slide Selector
    totalNumEl.textContent = totalSlides < 10 ? `0${totalSlides}` : totalSlides;
    slideTitles.forEach((t, i) => {
      const opt = document.createElement('option');
      opt.value = i;
      opt.textContent = `${i + 1 < 10 ? '0' + (i + 1) : i + 1}. ${t}`;
      slideSelectEl.appendChild(opt);
    });

    slideSelectEl.addEventListener('change', (e) => {
      goToSlide(parseInt(e.target.value));
    });

    function goToSlide(index) {
      if (index < 0 || index >= totalSlides) return;
      slides[currentSlide].classList.remove('active');
      currentSlide = index;
      slides[currentSlide].classList.add('active');

      // Update counters
      currentNumEl.textContent = currentSlide + 1 < 10 ? `0${currentSlide + 1}` : currentSlide + 1;
      slideSelectEl.value = currentSlide;
      titleDisplayEl.textContent = slideTitles[currentSlide] || `Slide ${currentSlide + 1}`;

      // Progress bar
      const pct = ((currentSlide + 1) / totalSlides) * 100;
      progressEl.style.width = `${pct}%`;

      // Buttons state
      prevBtn.disabled = currentSlide === 0;
      nextBtn.disabled = currentSlide === totalSlides - 1;
    }

    prevBtn.addEventListener('click', () => goToSlide(currentSlide - 1));
    nextBtn.addEventListener('click', () => goToSlide(currentSlide + 1));

    // Keyboard navigation
    window.addEventListener('keydown', (e) => {
      if (e.target.tagName === 'INPUT' || e.target.tagName === 'TEXTAREA') return;
      if (e.key === 'ArrowRight' || e.key === ' ' || e.key === 'PageDown') {
        e.preventDefault();
        goToSlide(currentSlide + 1);
      } else if (e.key === 'ArrowLeft' || e.key === 'Backspace' || e.key === 'PageUp') {
        e.preventDefault();
        goToSlide(currentSlide - 1);
      } else if (e.key === 'Home') {
        goToSlide(0);
      } else if (e.key === 'End') {
        goToSlide(totalSlides - 1);
      } else if (e.key.toLowerCase() === 'f') {
        toggleFullscreen();
      } else if (e.key.toLowerCase() === 'm') {
        toggleMenu();
      } else if (e.key === 'Escape') {
        closeMenu();
        closeLightbox();
      }
    });

    // Fullscreen toggle
    function toggleFullscreen() {
      if (!document.fullscreenElement) {
        document.documentElement.requestFullscreen().catch(() => {});
      } else {
        document.exitFullscreen().catch(() => {});
      }
    }
    document.getElementById('fullscreenBtn').addEventListener('click', toggleFullscreen);

    // Menu Modal
    const menuModal = document.getElementById('menuModal');
    const gridIndexContainer = document.getElementById('gridIndexContainer');

    function buildMenuGrid() {
      gridIndexContainer.innerHTML = '';
      slideTitles.forEach((title, idx) => {
        const item = document.createElement('div');
        item.className = `p-3 rounded-xl border text-xs cursor-pointer transition flex flex-col justify-between ${
          idx === currentSlide 
            ? 'bg-milNavy border-milGold text-milGold glow-gold font-bold' 
            : 'bg-milCard/80 border-milBorder text-milText hover:border-milCyan/50'
        }`;
        item.innerHTML = `
          <div class="text-[10px] font-mono text-milMuted mb-1">SLIDE ${idx + 1 < 10 ? '0' + (idx + 1) : idx + 1}</div>
          <div class="line-clamp-2 leading-relaxed">${title}</div>
        `;
        item.addEventListener('click', () => {
          goToSlide(idx);
          closeMenu();
        });
        gridIndexContainer.appendChild(item);
      });
    }

    function toggleMenu() {
      if (menuModal.classList.contains('hidden')) {
        buildMenuGrid();
        menuModal.classList.remove('hidden');
      } else {
        closeMenu();
      }
    }
    function closeMenu() {
      menuModal.classList.add('hidden');
    }
    document.getElementById('menuBtn').addEventListener('click', toggleMenu);
    document.getElementById('closeMenuBtn').addEventListener('click', closeMenu);

    // Lightbox
    const lightboxModal = document.getElementById('lightboxModal');
    const lightboxImg = document.getElementById('lightboxImg');
    function openLightbox(src) {
      lightboxImg.src = src;
      lightboxModal.classList.remove('hidden');
    }
    function closeLightbox() {
      lightboxModal.classList.add('hidden');
    }

    // Clipboard Copy
    function copyPrompt(elementId, btn) {
      const text = document.getElementById(elementId).innerText;
      copyToClipboard(text, btn);
    }

    function copyToClipboard(text, btn) {
      navigator.clipboard.writeText(text).then(() => {
        showToast();
        if (btn) {
          const orig = btn.innerHTML;
          btn.innerHTML = `<span class="text-green-400 font-bold">✔ 已複製!</span>`;
          setTimeout(() => { btn.innerHTML = orig; }, 2000);
        }
      });
    }

    function showToast() {
      const toast = document.getElementById('toast');
      toast.classList.remove('translate-y-10', 'opacity-0');
      setTimeout(() => {
        toast.classList.add('translate-y-10', 'opacity-0');
      }, 2500);
    }

    // QA Gauge
    function updateQAGauge() {
      const boxes = document.querySelectorAll('.qa-checkbox');
      const checked = Array.from(boxes).filter(b => b.checked).length;
      const pct = Math.round((checked / boxes.length) * 100);
      const gauge = document.getElementById('qaPercent');
      const notice = document.getElementById('qaNotice');

      gauge.textContent = `${pct}%`;
      if (pct === 100) {
        gauge.className = "text-sm font-bold text-green-400 font-mono";
        notice.innerHTML = `<span class="text-green-400 font-bold">✔ 恭喜！五道防線查驗全數合格，符合國軍文宣品出刊送印標準！</span><span class="text-green-400 font-mono font-bold">核准出刊</span>`;
        notice.className = "p-2.5 bg-green-950/40 rounded-lg border border-green-700 text-xs text-green-200 flex items-center justify-between";
      } else {
        gauge.className = "text-sm font-bold text-milRed font-mono";
        notice.innerHTML = `<span>狀態：已通過 ${checked} / 5 項查驗，依規仍需全數核章完竣始得送印。</span><span class="text-milRed font-mono font-bold">審查中 (${pct}%)</span>`;
        notice.className = "p-2.5 bg-milNavy/50 rounded-lg border border-milBorder text-xs text-milMuted flex items-center justify-between";
      }
    }

    // Initial setup
    goToSlide(0);
  </script>
</body>
</html>
"""

with open(HTML_PATH, "w", encoding="utf-8") as f:
    f.write(html_content)

print("Updated index.html successfully!")

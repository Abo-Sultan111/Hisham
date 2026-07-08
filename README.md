<!DOCTYPE html>
<html class="dark" lang="en">
<head>
<meta charset="utf-8"/>
<meta content="width=device-width, initial-scale=1.0" name="viewport"/>
<title>Convertly | Precision File Processing</title>
<script src="https://cdn.tailwindcss.com?plugins=forms,container-queries"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/mammoth/1.6.0/mammoth.browser.min.js" defer></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js" defer></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js" defer></script>
<script src="https://cdn.jsdelivr.net/npm/pdf-lib@1.17.1/dist/pdf-lib.min.js" defer></script>
<script src="https://cdn.sheetjs.com/xlsx-0.20.1/package/dist/xlsx.full.min.js" defer></script>
<script src="https://cdn.jsdelivr.net/npm/pptxgenjs@3.12.0/dist/pptxgen.bundle.js" defer></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/js-yaml/4.1.0/js-yaml.min.js" defer></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/docx/8.5.0/docx.umd.min.js" defer></script>
<link href="https://fonts.googleapis.com/css2?family=Montserrat:wght@600;700&family=Inter:wght@400;500;600&display=swap" rel="stylesheet"/>
<link href="https://fonts.googleapis.com/css2?family=Material+Symbols+Outlined:wght,FILL@100..700,0..1&display=swap" rel="stylesheet"/>
<script id="tailwind-config">tailwind.config = {darkMode: "class", theme: {extend: {colors: {"error-container": "#93000a", "surface-container": "#221f1b", "surface-variant": "#38342f", "on-surface-variant": "#cec6b5", "surface-dim": "#16130f", primary: "#ddc57d", secondary: "#d3c5a4", "secondary-container": "#4f462c", "on-background": "#e9e1da", "on-primary": "#3c2f00", "on-surface": "#e9e1da", "surface-container-high": "#2d2925", "surface-container-lowest": "#100e0a", outline: "#979080", background: "#16130f", "surface-container-highest": "#38342f", surface: "#16130f", "surface-container-low": "#1e1b17", error: "#ffb4ab", success: "#7ddd8f", "on-primary-container": "#ffffff", "primary-container": "#897536", "outline-variant": "#4c4639"}, borderRadius: {DEFAULT: "1rem", lg: "2rem", xl: "3rem", full: "9999px"}, spacing: {"container-max": "1200px", "stack-lg": "48px", "margin-desktop": "40px", "margin-mobile": "16px", base: "8px", "stack-md": "24px", gutter: "24px", "stack-sm": "12px"}, fontFamily: {display: ["Montserrat"], headline: ["Montserrat"], body: ["Inter"], label: ["Inter"]}, fontSize: {"title-md": ["20px", {lineHeight: "1.4", fontWeight: "600"}], "label-sm": ["12px", {lineHeight: "1.0", letterSpacing: "0.05em", fontWeight: "500"}], "body-md": ["16px", {lineHeight: "1.6", fontWeight: "400"}], "display-lg": ["28px", {lineHeight: "1.1", letterSpacing: "-0.02em", fontWeight: "700"}], "headline-lg": ["32px", {lineHeight: "1.2", fontWeight: "600"}], "headline-lg-mobile": ["24px", {lineHeight: "1.2", fontWeight: "600"}]}}}};</script>
<style>
    body { background-color: #16130f; color: #e9e1da; -webkit-font-smoothing: antialiased; font-family: 'Inter', sans-serif; }
    .material-symbols-outlined { font-variation-settings: 'FILL' 0, 'wght' 300, 'GRAD' 0, 'opsz' 24; vertical-align: middle; }
    .icon-fill { font-variation-settings: 'FILL' 1, 'wght' 400, 'GRAD' 0, 'opsz' 24; }
    .gold-glow:hover { box-shadow: 0 0 20px rgba(221, 197, 125, 0.25); }
    .glass-panel { background: rgba(34, 31, 27, 0.6); backdrop-filter: blur(12px); }
    .success-check-glow { filter: drop-shadow(0 0 15px rgba(221, 197, 125, 0.4)); }
    .premium-card { background: linear-gradient(145deg, #221f1b, #16130f); border: 1px solid rgba(221, 197, 125, 0.12); }
    .phase { display: none; }
    .phase.active { display: flex; animation: fadeUp .5s ease; }
    @keyframes fadeUp { from { opacity: 0; transform: translateY(16px); } to { opacity: 1; transform: translateY(0); } }
    @keyframes scaleIn { from { opacity: 0; transform: scale(.8); } to { opacity: 1; transform: scale(1); } }
    .scale-in { animation: scaleIn .4s ease; }
    @keyframes spin { to { transform: rotate(360deg); } }
    .animate-spin { animation: spin 1s linear infinite; }
    select option { background-color: #2d2925; color: #e9e1da; }
    .tab-active { color: #ddc57d !important; border-color: #ddc57d !important; }
    .cat-tab { border-bottom: 2px solid transparent; }
    @media (prefers-reduced-motion: reduce) { *, *::before, *::after { animation: none !important; transition: none !important; } }
    ::-webkit-scrollbar { height: 6px; width: 6px; }
    ::-webkit-scrollbar-thumb { background: #4c4639; border-radius: 3px; }
</style>
</head>
<body class="min-h-screen flex flex-col overflow-x-hidden">

<header class="bg-surface sticky top-0 z-50 border-b border-outline-variant/30">
  <nav class="flex justify-between items-center w-full px-margin-mobile md:px-margin-desktop py-base max-w-container-max mx-auto h-20">
    <div class="flex items-center gap-stack-md">
      <span class="font-display text-display-lg font-bold text-primary tracking-tighter cursor-pointer" onclick="resetFlow()">Convertly</span>
      <div class="hidden md:flex items-center gap-stack-md ml-stack-lg">
        <a class="font-label text-label-sm text-primary font-bold border-b-2 border-primary pb-1" href="#">Dashboard</a>
        <a class="font-label text-label-sm text-on-surface-variant hover:text-primary transition-colors duration-200" href="#">History</a>
        <a class="font-label text-label-sm text-on-surface-variant hover:text-primary transition-colors duration-200" href="#">API</a>
      </div>
    </div>
    <div class="flex items-center gap-stack-sm">
      <button class="text-on-surface-variant hover:text-primary p-2 transition-all active:scale-95" title="Settings"><span class="material-symbols-outlined">settings</span></button>
      <button class="text-on-surface-variant hover:text-primary p-2 transition-all active:scale-95" title="Help"><span class="material-symbols-outlined">help</span></button>
      <button onclick="resetFlow()" class="bg-primary text-on-primary px-stack-md py-stack-sm rounded-lg font-label text-label-sm font-bold uppercase gold-glow transition-all active:scale-95">Get Started</button>
    </div>
  </nav>
</header>

<main class="flex-grow flex flex-col justify-center items-center px-margin-mobile md:px-margin-desktop py-12 relative overflow-hidden">
  <div class="absolute bottom-10 left-10 opacity-10 pointer-events-none"><div class="w-64 h-64 border border-primary rounded-full blur-3xl"></div></div>
  <div class="absolute top-10 right-10 opacity-10 pointer-events-none"><div class="w-96 h-96 border border-primary rounded-full blur-[100px]"></div></div>
  <div class="absolute inset-0 bg-[radial-gradient(circle_at_50%_50%,#ddc57d0d_0%,transparent_50%)] pointer-events-none"></div>

  <!-- PHASE 1: UPLOAD -->
  <section id="phase-upload" class="phase active max-w-[900px] w-full text-center flex-col gap-stack-md relative z-10">
    <div class="space-y-base">
      <h1 class="font-headline text-headline-lg-mobile md:text-headline-lg text-on-surface">Premium File Conversion</h1>
      <p class="font-body text-body-md text-on-surface-variant max-w-[620px] mx-auto">
        Transform documents, images, PDFs, spreadsheets, data and presentations with surgical precision — all locally in your browser.
      </p>
    </div>

    <div class="flex gap-1 md:gap-stack-sm justify-start md:justify-center overflow-x-auto pb-1 -mx-2 px-2" id="cat-tabs">
      <button data-cat="documents" class="cat-tab tab-active whitespace-nowrap px-4 py-2 font-label text-label-sm text-on-surface-variant hover:text-primary transition-all flex items-center gap-1.5"><span class="material-symbols-outlined text-lg">description</span> Documents</button>
      <button data-cat="images" class="cat-tab whitespace-nowrap px-4 py-2 font-label text-label-sm text-on-surface-variant hover:text-primary transition-all flex items-center gap-1.5"><span class="material-symbols-outlined text-lg">image</span> Images</button>
      <button data-cat="pdf" class="cat-tab whitespace-nowrap px-4 py-2 font-label text-label-sm text-on-surface-variant hover:text-primary transition-all flex items-center gap-1.5"><span class="material-symbols-outlined text-lg">picture_as_pdf</span> PDF</button>
      <button data-cat="data" class="cat-tab whitespace-nowrap px-4 py-2 font-label text-label-sm text-on-surface-variant hover:text-primary transition-all flex items-center gap-1.5"><span class="material-symbols-outlined text-lg">table_chart</span> Data</button>
      <button data-cat="presentations" class="cat-tab whitespace-nowrap px-4 py-2 font-label text-label-sm text-on-surface-variant hover:text-primary transition-all flex items-center gap-1.5"><span class="material-symbols-outlined text-lg">co_present</span> Slides</button>
      <button data-cat="dev" class="cat-tab whitespace-nowrap px-4 py-2 font-label text-label-sm text-on-surface-variant hover:text-primary transition-all flex items-center gap-1.5"><span class="material-symbols-outlined text-lg">data_object</span> Dev Tools</button>
    </div>

    <div id="drop-zone" class="glass-panel border-2 border-dashed border-outline-variant rounded-xl p-stack-lg flex flex-col items-center justify-center transition-all duration-300 group cursor-pointer hover:border-primary">
      <div class="w-16 h-16 rounded-full bg-surface-variant flex items-center justify-center mb-stack-md group-hover:bg-primary-container transition-all">
        <span class="material-symbols-outlined text-primary text-4xl">upload</span>
      </div>
      <div class="space-y-base">
        <p class="font-body text-title-md text-on-surface">Drop your file here or <span class="text-primary underline">click to browse</span></p>
        <p id="cat-hint" class="font-label text-label-sm text-on-surface-variant uppercase tracking-widest">Documents · MD, DOCX, HTML, TXT</p>
      </div>
      <input class="hidden" id="file-input" type="file"/>
    </div>

    <p id="upload-error" class="text-error text-sm hidden"></p>
    <div id="format-chips" class="flex flex-wrap justify-center gap-stack-sm"></div>

    <div class="grid grid-cols-1 md:grid-cols-3 gap-stack-md pt-stack-md">
      <div class="p-stack-md bg-surface-container rounded-lg border border-outline-variant/30 text-left">
        <span class="material-symbols-outlined text-primary mb-2">shield</span>
        <h3 class="font-body text-label-sm text-on-surface uppercase mb-1 font-semibold tracking-widest">Encrypted</h3>
        <p class="font-body text-sm text-on-surface-variant">Your file never leaves your device — all processing happens locally in your browser.</p>
      </div>
      <div class="p-stack-md bg-surface-container rounded-lg border border-outline-variant/30 text-left">
        <span class="material-symbols-outlined text-primary mb-2">bolt</span>
        <h3 class="font-body text-label-sm text-on-surface uppercase mb-1 font-semibold tracking-widest">Fast</h3>
        <p class="font-body text-sm text-on-surface-variant">In-browser processing ensures sub-second conversion times.</p>
      </div>
      <div class="p-stack-md bg-surface-container rounded-lg border border-outline-variant/30 text-left">
        <span class="material-symbols-outlined text-primary mb-2">cloud_off</span>
        <h3 class="font-body text-label-sm text-on-surface uppercase mb-1 font-semibold tracking-widest">Zero Logs</h3>
        <p class="font-body text-sm text-on-surface-variant">Nothing is uploaded or stored. Close the tab and everything is gone.</p>
      </div>
    </div>
  </section>

  <!-- PHASE 2: CONVERT -->
  <section id="phase-convert" class="phase w-full max-w-3xl flex-col gap-stack-md relative z-10">
    <div class="text-center mb-stack-md">
      <h1 class="font-headline text-headline-lg-mobile md:text-headline-lg text-on-surface mb-base">Conversion Ready</h1>
      <p class="text-on-surface-variant max-w-md mx-auto font-body text-body-md">Review your file and select a destination format for high-precision processing.</p>
    </div>

    <div class="bg-surface-container rounded-xl p-stack-md border border-outline-variant shadow-2xl">
      <div class="flex flex-col md:flex-row items-center gap-stack-md">
        <div class="flex-grow w-full">
          <div class="flex items-center gap-stack-sm p-stack-sm bg-surface-container-high rounded-lg border border-outline-variant/30">
            <div class="w-12 h-12 bg-surface-variant rounded-lg flex items-center justify-center text-primary flex-shrink-0">
              <span id="file-icon" class="material-symbols-outlined icon-fill text-3xl">description</span>
            </div>
            <div class="flex-grow min-w-0">
              <h3 id="file-name" class="font-body text-title-md text-on-surface truncate">document.md</h3>
              <p id="file-size" class="font-label text-label-sm text-on-surface-variant uppercase tracking-widest">0 KB</p>
            </div>
            <button onclick="resetFlow()" class="material-symbols-outlined text-on-surface-variant hover:text-error transition-colors" title="Remove file">close</button>
          </div>
          <div id="convert-options" class="mt-3"></div>
          <div id="progress-wrap" class="mt-4 px-1 opacity-0 transition-opacity duration-300">
            <div class="w-full h-1 bg-surface-container-highest rounded-full overflow-hidden">
              <div id="progressFill" class="h-full bg-primary transition-all duration-500 ease-out" style="width:0%"></div>
            </div>
            <div class="flex justify-between mt-2">
              <span id="progress-label" class="font-label text-label-sm text-primary">Ready</span>
              <span id="progress-pct" class="font-label text-label-sm text-on-surface-variant">0%</span>
            </div>
          </div>
        </div>
        <div class="hidden md:block w-px h-24 bg-outline-variant/50 self-center mx-base"></div>
        <div class="w-full md:w-auto flex flex-col md:flex-row gap-stack-sm items-stretch md:items-center">
          <div class="w-full md:w-48">
            <label for="format-select" class="block font-label text-label-sm text-on-surface-variant mb-2 uppercase">Convert to</label>
            <div class="relative group">
              <select id="format-select" class="w-full appearance-none bg-surface-container-high border border-outline-variant rounded-lg px-stack-sm py-3 text-on-surface focus:outline-none focus:border-primary transition-all cursor-pointer"></select>
              <span class="material-symbols-outlined absolute right-3 top-1/2 -translate-y-1/2 pointer-events-none text-on-surface-variant group-focus-within:text-primary">expand_more</span>
            </div>
          </div>
          <button id="convertBtn" class="w-full md:w-auto md:self-end bg-primary-container text-on-primary-container px-10 py-3.5 rounded-lg font-bold uppercase font-label text-label-sm transition-all hover:brightness-110 active:scale-95 gold-glow flex items-center justify-center gap-2">
            Convert <span class="material-symbols-outlined text-lg">arrow_forward</span>
          </button>
        </div>
      </div>
      <p id="convert-error" class="text-error text-sm mt-3 hidden"></p>
    </div>

    <div id="multi-file-area" class="hidden bg-surface-container-low rounded-lg border border-outline-variant/30 p-stack-sm">
      <div class="flex items-center justify-between mb-2">
        <span class="font-label text-label-sm text-on-surface-variant uppercase tracking-widest">Files to combine</span>
        <button id="add-more-btn" class="text-primary font-label text-label-sm flex items-center gap-1 hover:brightness-110"><span class="material-symbols-outlined text-base">add</span> Add more</button>
      </div>
      <ul id="multi-file-list" class="space-y-1"></ul>
    </div>

    <div class="grid grid-cols-1 md:grid-cols-3 gap-stack-sm">
      <div class="bg-surface-container-low p-stack-sm rounded-lg border border-outline-variant/20 flex items-center gap-3"><span class="material-symbols-outlined text-primary icon-fill">verified_user</span><span class="font-label text-label-sm text-on-surface-variant">Local-Only Processing</span></div>
      <div class="bg-surface-container-low p-stack-sm rounded-lg border border-outline-variant/20 flex items-center gap-3"><span class="material-symbols-outlined text-primary icon-fill">speed</span><span class="font-label text-label-sm text-on-surface-variant">Instant In-Browser Conversion</span></div>
      <div class="bg-surface-container-low p-stack-sm rounded-lg border border-outline-variant/20 flex items-center gap-3"><span class="material-symbols-outlined text-primary icon-fill">cloud_off</span><span class="font-label text-label-sm text-on-surface-variant">Nothing Uploaded, Ever</span></div>
    </div>
  </section>

  <!-- PHASE 3: SUCCESS -->
  <section id="phase-success" class="phase w-full max-w-[560px] flex-col relative z-10">
    <div class="premium-card rounded-xl p-stack-lg flex flex-col items-center text-center shadow-2xl scale-in">
      <div class="mb-stack-md relative">
        <div class="success-check-glow bg-primary-container/20 p-stack-md rounded-full mb-stack-sm inline-block">
          <span class="material-symbols-outlined icon-fill text-[64px] text-primary">check_circle</span>
        </div>
        <h1 class="font-headline text-headline-lg-mobile md:text-headline-lg text-on-surface mb-base">Conversion Successful</h1>
        <p class="text-on-surface-variant font-body text-body-md">Your professional file is ready for use.</p>
      </div>
      <div class="w-full bg-surface-container-high rounded-lg p-stack-md mb-stack-md border border-outline-variant/30 flex items-center justify-between">
        <div class="flex items-center gap-stack-sm text-left min-w-0">
          <span id="result-icon" class="material-symbols-outlined text-primary flex-shrink-0">description</span>
          <div class="min-w-0">
            <p id="result-name" class="font-body text-title-md text-on-surface truncate">converted.html</p>
            <p id="result-type" class="font-label text-label-sm text-on-surface-variant uppercase tracking-widest">HTML Document</p>
          </div>
        </div>
        <div class="hidden sm:block flex-shrink-0 ml-3"><span id="result-size" class="border border-outline px-base py-1 rounded-full text-on-surface-variant font-label text-label-sm">0 KB</span></div>
      </div>
      <button id="downloadBtn" class="w-full bg-primary text-on-primary font-label text-label-sm py-stack-sm rounded-lg mb-stack-md flex items-center justify-center gap-base hover:brightness-110 active:scale-[0.98] transition-all uppercase font-bold tracking-widest shadow-lg shadow-primary/10">
        <span class="material-symbols-outlined">download</span> Download File
      </button>
      <a href="#" onclick="resetFlow(); return false;" class="text-on-surface-variant hover:text-primary transition-all duration-200 flex items-center gap-base font-label text-label-sm group">
        <span class="material-symbols-outlined group-hover:-translate-x-1 transition-transform">arrow_back</span> Convert another file
      </a>
    </div>
    <div class="mt-stack-md flex justify-center">
      <div class="bg-surface-container-highest px-stack-md py-base rounded-full flex items-center gap-base"><span class="material-symbols-outlined text-primary text-sm">auto_awesome</span><span class="font-label text-label-sm text-on-surface-variant">Precision Processing Completed</span></div>
    </div>
  </section>
</main>

<footer class="bg-surface-dim border-t border-outline-variant w-full">
  <div class="flex flex-col md:flex-row justify-between items-center w-full px-margin-mobile md:px-margin-desktop py-stack-md max-w-container-max mx-auto gap-stack-sm">
    <div class="flex flex-col items-center md:items-start gap-1">
      <span class="font-headline text-title-md text-primary font-bold">Convertly</span>
      <p class="font-label text-label-sm text-on-surface-variant">© 2026 Convertly. Precision Processing.</p>
    </div>
    <div class="flex gap-stack-md">
      <a class="font-label text-label-sm text-on-surface-variant hover:text-primary underline transition-all" href="#">Privacy Policy</a>
      <a class="font-label text-label-sm text-on-surface-variant hover:text-primary underline transition-all" href="#">Terms of Service</a>
      <a class="font-label text-label-sm text-on-surface-variant hover:text-primary underline transition-all" href="#">Contact</a>
    </div>
  </div>
</footer>

<script>
const CATEGORIES = {
  documents:    { hint: "Documents · MD, DOCX, HTML, TXT", accept: ".md,.markdown,.txt,.html,.htm,.docx", chips: ["MD","DOCX","HTML","TXT","PDF"] },
  images:       { hint: "Images · PNG, JPG, WEBP, GIF, BMP", accept: ".png,.jpg,.jpeg,.webp,.gif,.bmp", chips: ["PNG","JPG","WEBP","+ resize","+ compress"] },
  pdf:          { hint: "PDF · convert, merge, split", accept: ".pdf,.md,.txt,.html,.htm,.png,.jpg,.jpeg", chips: ["MERGE","SPLIT","MD→PDF","IMG→PDF"] },
  data:         { hint: "Data · CSV, JSON, XLSX, YAML", accept: ".csv,.json,.xlsx,.xls,.yaml,.yml,.tsv", chips: ["CSV","JSON","XLSX","YAML","TSV"] },
  presentations:{ hint: "Slides · MD→PPTX, PPTX→TXT", accept: ".pptx,.md,.txt,.png,.jpg,.jpeg", chips: ["MD→PPTX","PPTX→TXT","IMG→PPTX"] },
  dev:          { hint: "Dev Tools · Base64, JSON, YAML", accept: ".json,.yaml,.yml,.txt,.csv,.png,.jpg,.jpeg", chips: ["Base64","JSON fmt","JSON min","YAML"] },
};
const CONVERSIONS = {
  documents: { md:["html","txt","pdf","docx"], txt:["html","md","pdf"], html:["txt","md","pdf"], docx:["html","txt","md"] },
  images:    { png:["jpg","webp","bmp","resize","compress"], jpg:["png","webp","bmp","resize","compress"], jpeg:["png","webp","bmp","resize","compress"], webp:["png","jpg","bmp","resize","compress"], gif:["png","jpg","webp"], bmp:["png","jpg","webp"] },
  pdf:       { pdf:["split","merge"], md:["pdf"], txt:["pdf"], html:["pdf"], png:["pdf"], jpg:["pdf"], jpeg:["pdf"] },
  data:      { csv:["json","xlsx","html","tsv"], tsv:["json","csv","xlsx"], json:["csv","xlsx","yaml","txt"], xlsx:["csv","json","html"], xls:["csv","json","html"], yaml:["json","txt"], yml:["json","txt"] },
  presentations: { md:["pptx"], txt:["pptx"], pptx:["txt"], png:["pptx"], jpg:["pptx"], jpeg:["pptx"] },
  dev:       { json:["json-pretty","json-min","yaml","base64-enc"], yaml:["json","base64-enc"], yml:["json","base64-enc"], txt:["base64-enc","base64-dec"], csv:["json","base64-enc"], png:["base64-enc"], jpg:["base64-enc"], jpeg:["base64-enc"] },
};
const OP_LABELS = { html:"HTML", txt:"Plain Text", md:"Markdown", pdf:"PDF", docx:"Word (DOCX)", png:"PNG Image", jpg:"JPG Image", jpeg:"JPG Image", webp:"WEBP Image", bmp:"BMP Image", gif:"GIF Image", resize:"Resized Image", compress:"Compressed Image", json:"JSON", xlsx:"Excel (XLSX)", csv:"CSV", tsv:"TSV", yaml:"YAML", split:"Split PDF (ZIP)", merge:"Merged PDF", pptx:"PowerPoint (PPTX)", "json-pretty":"Pretty JSON", "json-min":"Minified JSON", "base64-enc":"Base64", "base64-dec":"Decoded Text" };
const OUT_EXT = { html:"html", txt:"txt", md:"md", pdf:"pdf", docx:"docx", png:"png", jpg:"jpg", jpeg:"jpg", webp:"webp", bmp:"bmp", gif:"gif", resize:"png", compress:"jpg", json:"json", xlsx:"xlsx", csv:"csv", tsv:"tsv", yaml:"yaml", split:"zip", merge:"pdf", pptx:"pptx", "json-pretty":"json", "json-min":"json", "base64-enc":"txt", "base64-dec":"txt" };
const FILE_ICONS = { md:"article", txt:"notes", html:"code", csv:"table_chart", tsv:"table_chart", json:"data_object", docx:"description", pdf:"picture_as_pdf", xlsx:"table", xls:"table", yaml:"data_object", png:"image", jpg:"image", jpeg:"image", webp:"image", gif:"gif_box", bmp:"image", pptx:"co_present" };

let currentCat="documents", currentFile=null, currentContent="", currentArrayBuffer=null, extraFiles=[], convertedBlob=null, convertedName="", convertedExt="", isConverting=false;
const $=(id)=>document.getElementById(id);
function ext(name){ let e=(name.split(".").pop()||"").toLowerCase(); if(e==="markdown")e="md"; if(e==="htm")e="html"; if(e==="jpeg")e="jpg"; if(e==="yml")e="yaml"; return e; }
function fmtSize(b){ return b<1024?b+" B":b<1048576?(b/1024).toFixed(1)+" KB":(b/1048576).toFixed(1)+" MB"; }
function esc(s){ return s.replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;"); }
function showPhase(n){ document.querySelectorAll(".phase").forEach(p=>p.classList.remove("active")); $("phase-"+n).classList.add("active"); }
function resetFlow(){ currentFile=null;currentContent="";currentArrayBuffer=null;extraFiles=[];convertedBlob=null;convertedName="";convertedExt="";isConverting=false; $("file-input").value="";$("upload-error").classList.add("hidden");$("convert-error").classList.add("hidden");$("progress-wrap").style.opacity="0";$("progressFill").style.width="0%";$("convert-options").innerHTML="";$("multi-file-area").classList.add("hidden");$("multi-file-list").innerHTML=""; const b=$("convertBtn");b.disabled=false;b.innerHTML='Convert <span class="material-symbols-outlined text-lg">arrow_forward</span>'; showPhase("upload"); }

function renderChips(){ $("format-chips").innerHTML=CATEGORIES[currentCat].chips.map(c=>`<span class="font-label text-label-sm text-on-surface-variant border border-outline-variant px-4 py-1.5 rounded-full hover:border-primary hover:text-primary transition-all cursor-default">${c}</span>`).join(""); }
function selectCat(cat){ currentCat=cat; document.querySelectorAll(".cat-tab").forEach(t=>t.classList.toggle("tab-active",t.dataset.cat===cat)); $("cat-hint").textContent=CATEGORIES[cat].hint; $("file-input").setAttribute("accept",CATEGORIES[cat].accept); renderChips(); $("upload-error").classList.add("hidden"); }
document.querySelectorAll(".cat-tab").forEach(t=>t.addEventListener("click",()=>selectCat(t.dataset.cat)));

function waitFor(check,name){ return new Promise((res,rej)=>{ let tries=0; (function poll(){ if(check())return res(); if(++tries>120)return rej(new Error(name+" failed to load — check your connection")); setTimeout(poll,100); })(); }); }

/* Text/doc */
function mdToHtml(md){ let h=esc(md);
  h=h.replace(/^###### (.+)$/gm,"<h6>$1</h6>").replace(/^##### (.+)$/gm,"<h5>$1</h5>").replace(/^#### (.+)$/gm,"<h4>$1</h4>").replace(/^### (.+)$/gm,"<h3>$1</h3>").replace(/^## (.+)$/gm,"<h2>$1</h2>").replace(/^# (.+)$/gm,"<h1>$1</h1>");
  h=h.replace(/```([\s\S]*?)```/g,(m,c)=>"<pre><code>"+c.trim()+"</code></pre>");
  h=h.replace(/\*\*(.+?)\*\*/g,"<strong>$1</strong>").replace(/\*(.+?)\*/g,"<em>$1</em>").replace(/`([^`]+)`/g,"<code>$1</code>");
  h=h.replace(/^[-*] (.+)$/gm,"<li>$1</li>").replace(/(<li>[\s\S]*?<\/li>\n?)+/g,m=>"<ul>"+m+"</ul>");
  h=h.replace(/\[([^\]]+)\]\(([^)]+)\)/g,'<a href="$2">$1</a>').replace(/^&gt; (.+)$/gm,"<blockquote>$1</blockquote>").replace(/^---$/gm,"<hr>");
  h=h.replace(/^(?!<[hupbol])(.*\S.*)$/gm,"<p>$1</p>");
  return '<!DOCTYPE html>\n<html lang="en"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Document</title><style>body{font-family:system-ui,sans-serif;max-width:720px;margin:40px auto;padding:0 20px;line-height:1.7;color:#222}code{background:#f4f4f4;padding:2px 6px;border-radius:4px}pre{background:#f4f4f4;padding:16px;border-radius:8px;overflow-x:auto}blockquote{border-left:4px solid #ddd;margin:0;padding-left:16px;color:#666}</style></head><body>\n'+h+'\n</body></html>'; }
function htmlToText(html){ const d=new DOMParser().parseFromString(html,"text/html"); d.querySelectorAll("script,style").forEach(e=>e.remove()); return (d.body.innerText||d.body.textContent||"").replace(/\n{3,}/g,"\n\n").trim(); }
function htmlToMd(html){ const d=new DOMParser().parseFromString(html,"text/html"); d.querySelectorAll("script,style").forEach(e=>e.remove());
  function walk(node){ let o=""; node.childNodes.forEach(n=>{ if(n.nodeType===3){o+=n.textContent;return;} if(n.nodeType!==1)return; const t=n.tagName.toLowerCase(),inner=walk(n);
    switch(t){case"h1":o+="\n# "+inner.trim()+"\n\n";break;case"h2":o+="\n## "+inner.trim()+"\n\n";break;case"h3":o+="\n### "+inner.trim()+"\n\n";break;case"h4":o+="\n#### "+inner.trim()+"\n\n";break;case"strong":case"b":o+="**"+inner+"**";break;case"em":case"i":o+="*"+inner+"*";break;case"code":o+="`"+inner+"`";break;case"li":o+="- "+inner.trim()+"\n";break;case"a":o+="["+inner+"]("+(n.getAttribute("href")||"")+")";break;case"br":o+="\n";break;case"hr":o+="\n---\n";break;case"p":case"div":o+=inner.trim()+"\n\n";break;case"blockquote":o+="> "+inner.trim()+"\n\n";break;default:o+=inner;} }); return o; }
  return walk(d.body).replace(/\n{3,}/g,"\n\n").trim(); }
async function textToPdf(text){ await waitFor(()=>window.jspdf,"jsPDF"); const {jsPDF}=window.jspdf; const doc=new jsPDF({unit:"pt",format:"a4"}); const margin=48,width=doc.internal.pageSize.getWidth()-margin*2,lh=16; let y=margin; doc.setFont("helvetica");doc.setFontSize(11); doc.splitTextToSize(text,width).forEach(line=>{ if(y>doc.internal.pageSize.getHeight()-margin){doc.addPage();y=margin;} doc.text(line,margin,y);y+=lh; }); return doc.output("blob"); }
async function mdToDocx(md){ await waitFor(()=>window.docx,"docx"); const D=window.docx; const paras=[]; md.split("\n").forEach(line=>{ let m; if((m=line.match(/^# (.+)/)))paras.push(new D.Paragraph({text:m[1],heading:D.HeadingLevel.HEADING_1})); else if((m=line.match(/^## (.+)/)))paras.push(new D.Paragraph({text:m[1],heading:D.HeadingLevel.HEADING_2})); else if((m=line.match(/^### (.+)/)))paras.push(new D.Paragraph({text:m[1],heading:D.HeadingLevel.HEADING_3})); else if((m=line.match(/^[-*] (.+)/)))paras.push(new D.Paragraph({text:m[1],bullet:{level:0}})); else if(line.trim()==="")paras.push(new D.Paragraph({text:""})); else paras.push(new D.Paragraph({children:[new D.TextRun(line)]})); }); return await D.Packer.toBlob(new D.Document({sections:[{children:paras}]})); }

/* Images */
function loadImage(src){ return new Promise((res,rej)=>{ const i=new Image(); i.onload=()=>res(i); i.onerror=rej; i.src=src; }); }
async function convertImage(to,opts){ const url=URL.createObjectURL(currentFile); const img=await loadImage(url); let w=img.width,h=img.height; if(opts&&opts.maxW&&w>opts.maxW){h=Math.round(h*opts.maxW/w);w=opts.maxW;} const canvas=document.createElement("canvas");canvas.width=w;canvas.height=h; const ctx=canvas.getContext("2d"); if(to==="jpg"||to==="bmp"||to==="compress"){ctx.fillStyle="#fff";ctx.fillRect(0,0,w,h);} ctx.drawImage(img,0,0,w,h); URL.revokeObjectURL(url); const mime={jpg:"image/jpeg",png:"image/png",webp:"image/webp",bmp:"image/bmp",resize:"image/png",compress:"image/jpeg"}[to]||"image/png"; const quality=to==="compress"?(opts&&opts.quality||0.6):(to==="jpg"||to==="webp"?0.92:undefined); return await new Promise(res=>canvas.toBlob(res,mime,quality)); }

/* Data */
function parseCsv(text,delim){ delim=delim||","; const rows=[];let row=[],cur="",inQ=false; for(let i=0;i<text.length;i++){const c=text[i]; if(inQ){if(c==='"'){if(text[i+1]==='"'){cur+='"';i++;}else inQ=false;}else cur+=c;} else {if(c==='"')inQ=true;else if(c===delim){row.push(cur);cur="";}else if(c==='\n'||c==='\r'){if(c==='\r'&&text[i+1]==='\n')i++;row.push(cur);rows.push(row);row=[];cur="";}else cur+=c;}} if(cur!==""||row.length){row.push(cur);rows.push(row);} return rows.filter(r=>r.some(c=>c.trim()!=="")); }
function csvToJson(csv,delim){ const rows=parseCsv(csv,delim); if(!rows.length)return"[]"; const h=rows[0].map(x=>x.trim()); return JSON.stringify(rows.slice(1).map(r=>{const o={};h.forEach((k,i)=>o[k]=r[i]??"");return o;}),null,2); }
function csvToHtml(csv){ const rows=parseCsv(csv); const t=rows.map((r,i)=>{const tag=i===0?"th":"td";return "<tr>"+r.map(c=>"<"+tag+">"+esc(c)+"</"+tag+">").join("")+"</tr>";}).join("\n"); return '<!DOCTYPE html><html><head><meta charset="UTF-8"><style>body{font-family:system-ui,sans-serif;padding:24px}table{border-collapse:collapse;width:100%}th,td{border:1px solid #ddd;padding:8px 12px;text-align:left}th{background:#f4f4f4}tr:nth-child(even){background:#fafafa}</style></head><body><table>\n'+t+'\n</table></body></html>'; }
function jsonToCsv(json,delim){ delim=delim||","; const arr=JSON.parse(json); if(!Array.isArray(arr)||!arr.length)throw new Error("JSON must be a non-empty array of objects"); const h=[...new Set(arr.flatMap(o=>Object.keys(o)))]; const q=v=>{const s=v==null?"":typeof v==="object"?JSON.stringify(v):String(v);return new RegExp('["'+delim+'\\n]').test(s)?'"'+s.replace(/"/g,'""')+'"':s;}; return [h.join(delim),...arr.map(o=>h.map(k=>q(o[k])).join(delim))].join("\n"); }
async function dataConvert(from,to){ const c=currentContent;
  if(from==="csv"&&to==="json")return{text:csvToJson(c)}; if(from==="csv"&&to==="html")return{text:csvToHtml(c)}; if(from==="csv"&&to==="tsv")return{text:parseCsv(c).map(r=>r.join("\t")).join("\n")};
  if(from==="tsv"&&to==="csv")return{text:parseCsv(c,"\t").map(r=>r.map(x=>/[",\n]/.test(x)?'"'+x.replace(/"/g,'""')+'"':x).join(",")).join("\n")}; if(from==="tsv"&&to==="json")return{text:csvToJson(c,"\t")};
  if(from==="json"&&to==="csv")return{text:jsonToCsv(c)}; if(from==="json"&&to==="yaml"){await waitFor(()=>window.jsyaml,"js-yaml");return{text:window.jsyaml.dump(JSON.parse(c))};} if(from==="json"&&to==="txt")return{text:JSON.stringify(JSON.parse(c),null,2)};
  if(from==="yaml"&&(to==="json"||to==="txt")){await waitFor(()=>window.jsyaml,"js-yaml");return{text:JSON.stringify(window.jsyaml.load(c),null,2)};}
  await waitFor(()=>window.XLSX,"SheetJS"); const X=window.XLSX;
  if((from==="csv"||from==="tsv")&&to==="xlsx"){const wb=X.read(c,{type:"string"});return{blob:new Blob([X.write(wb,{bookType:"xlsx",type:"array"})])};}
  if(from==="json"&&to==="xlsx"){const ws=X.utils.json_to_sheet(JSON.parse(c));const wb=X.utils.book_new();X.utils.book_append_sheet(wb,ws,"Sheet1");return{blob:new Blob([X.write(wb,{bookType:"xlsx",type:"array"})])};}
  if(from==="xlsx"||from==="xls"){const wb=X.read(currentArrayBuffer,{type:"array"});const ws=wb.Sheets[wb.SheetNames[0]]; if(to==="csv")return{text:X.utils.sheet_to_csv(ws)}; if(to==="json")return{text:JSON.stringify(X.utils.sheet_to_json(ws),null,2)}; if(to==="html")return{text:X.utils.sheet_to_html(ws)};}
  throw new Error("Unsupported data conversion"); }

/* PDF */
async function pdfMerge(){ await waitFor(()=>window.PDFLib,"pdf-lib"); const {PDFDocument}=window.PDFLib; const out=await PDFDocument.create(); for(const f of [currentFile,...extraFiles]){const src=await PDFDocument.load(await f.arrayBuffer(),{ignoreEncryption:true});const pages=await out.copyPages(src,src.getPageIndices());pages.forEach(p=>out.addPage(p));} return new Blob([await out.save()],{type:"application/pdf"}); }
async function imagesToPdf(){ await waitFor(()=>window.PDFLib,"pdf-lib"); const {PDFDocument}=window.PDFLib; const out=await PDFDocument.create(); for(const f of [currentFile,...extraFiles]){const bytes=await f.arrayBuffer();const e=ext(f.name);const img=e==="png"?await out.embedPng(bytes):await out.embedJpg(bytes);const page=out.addPage([img.width,img.height]);page.drawImage(img,{x:0,y:0,width:img.width,height:img.height});} return new Blob([await out.save()],{type:"application/pdf"}); }
async function pdfSplit(){ await waitFor(()=>window.PDFLib,"pdf-lib"); await waitFor(()=>window.JSZip,"JSZip"); const {PDFDocument}=window.PDFLib; const src=await PDFDocument.load(await currentFile.arrayBuffer(),{ignoreEncryption:true}); const zip=new JSZip(); const n=src.getPageCount(); for(let i=0;i<n;i++){const one=await PDFDocument.create();const [pg]=await one.copyPages(src,[i]);one.addPage(pg);zip.file(`page-${String(i+1).padStart(2,"0")}.pdf`,await one.save());} return await zip.generateAsync({type:"blob"}); }

/* Slides */
async function mdToPptx(md){ await waitFor(()=>window.PptxGenJS,"PptxGenJS"); const P=new PptxGenJS(); let blocks=md.split(/\n(?=# )/); if(blocks.length<2)blocks=md.split(/\n(?=## )/); (blocks.length?blocks:[md]).forEach(block=>{ const lines=block.split("\n").filter(l=>l.trim()); if(!lines.length)return; const s=P.addSlide(); s.background={color:"16130F"}; s.addText(lines[0].replace(/^#+\s*/,""),{x:0.5,y:0.4,w:9,h:1,fontSize:30,bold:true,color:"DDC57D",fontFace:"Arial"}); const bullets=lines.slice(1).map(l=>l.replace(/^[-*]\s*/,"")); if(bullets.length)s.addText(bullets.map(b=>({text:b,options:{bullet:true}})),{x:0.7,y:1.5,w:8.6,h:4.5,fontSize:18,color:"E9E1DA",fontFace:"Arial"}); }); return await P.write({outputType:"blob"}); }
async function pptxToText(){ await waitFor(()=>window.JSZip,"JSZip"); const zip=await JSZip.loadAsync(await currentFile.arrayBuffer()); const slideFiles=Object.keys(zip.files).filter(n=>/ppt\/slides\/slide\d+\.xml$/.test(n)).sort((a,b)=>(+a.match(/slide(\d+)/)[1])-(+b.match(/slide(\d+)/)[1])); let out=""; for(let i=0;i<slideFiles.length;i++){const xml=await zip.files[slideFiles[i]].async("string");const texts=[...xml.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map(m=>m[1]);out+=`--- Slide ${i+1} ---\n`+texts.join("\n")+"\n\n";} return out.trim()||"(no text found)"; }
async function imageToPptx(){ await waitFor(()=>window.PptxGenJS,"PptxGenJS"); const P=new PptxGenJS(); for(const f of [currentFile,...extraFiles]){const dataUrl=await new Promise(res=>{const r=new FileReader();r.onload=e=>res(e.target.result);r.readAsDataURL(f);});const s=P.addSlide();s.background={color:"16130F"};s.addImage({data:dataUrl,x:0.5,y:0.5,w:9,h:5.25,sizing:{type:"contain",w:9,h:5.25}});} return await P.write({outputType:"blob"}); }

/* Dev */
async function devConvert(from,to){ const c=currentContent;
  if(to==="json-pretty")return{text:JSON.stringify(JSON.parse(c),null,2)}; if(to==="json-min")return{text:JSON.stringify(JSON.parse(c))};
  if(to==="yaml"){await waitFor(()=>window.jsyaml,"js-yaml");return{text:window.jsyaml.dump(JSON.parse(c))};} if(from==="yaml"&&to==="json"){await waitFor(()=>window.jsyaml,"js-yaml");return{text:JSON.stringify(window.jsyaml.load(c),null,2)};}
  if(from==="csv"&&to==="json")return{text:csvToJson(c)};
  if(to==="base64-enc"){ if(currentArrayBuffer){const bytes=new Uint8Array(currentArrayBuffer);let bin="";bytes.forEach(b=>bin+=String.fromCharCode(b));return{text:btoa(bin)};} return{text:btoa(unescape(encodeURIComponent(c)))}; }
  if(to==="base64-dec")return{text:decodeURIComponent(escape(atob(c.trim())))};
  throw new Error("Unsupported dev operation"); }

/* Dispatcher */
async function runConversion(){ const from=ext(currentFile.name); const to=$("format-select").value;
  if(currentCat==="documents"){
    if(from==="docx"){await waitFor(()=>window.mammoth,"mammoth");const r=await window.mammoth.convertToHtml({arrayBuffer:currentArrayBuffer});const html=r.value;
      if(to==="html")return{blob:new Blob(['<!DOCTYPE html><html><head><meta charset="UTF-8"><style>body{font-family:system-ui;max-width:720px;margin:40px auto;padding:0 20px;line-height:1.7}</style></head><body>'+html+'</body></html>'],{type:"text/html"})};
      if(to==="txt")return{blob:new Blob([htmlToText(html)],{type:"text/plain"})}; if(to==="md")return{blob:new Blob([htmlToMd(html)],{type:"text/markdown"})};}
    const c=currentContent;
    if(to==="pdf"){const src=from==="md"?htmlToText(mdToHtml(c)):from==="html"?htmlToText(c):c;return{blob:await textToPdf(src)};}
    if(to==="docx")return{blob:await mdToDocx(from==="html"?htmlToMd(c):c)};
    if(from==="md"&&to==="html")return{blob:new Blob([mdToHtml(c)],{type:"text/html"})};
    if(from==="md"&&to==="txt")return{blob:new Blob([htmlToText(mdToHtml(c))],{type:"text/plain"})};
    if(from==="txt"&&to==="html")return{blob:new Blob(['<!DOCTYPE html><html><head><meta charset="UTF-8"></head><body><pre style="white-space:pre-wrap;font-family:system-ui;line-height:1.7">'+esc(c)+'</pre></body></html>'],{type:"text/html"})};
    if(from==="txt"&&to==="md")return{blob:new Blob([c],{type:"text/markdown"})};
    if(from==="html"&&to==="txt")return{blob:new Blob([htmlToText(c)],{type:"text/plain"})};
    if(from==="html"&&to==="md")return{blob:new Blob([htmlToMd(c)],{type:"text/markdown"})};
  }
  if(currentCat==="images"){ const q=$("opt-quality"),mw=$("opt-maxw"); return{blob:await convertImage(to,{quality:q?parseFloat(q.value):0.6,maxW:mw&&mw.value?parseInt(mw.value):null})}; }
  if(currentCat==="pdf"){ if(to==="merge")return{blob:await pdfMerge()}; if(to==="split")return{blob:await pdfSplit()}; if(to==="pdf"){if(from==="png"||from==="jpg")return{blob:await imagesToPdf()};const c=currentContent;const src=from==="md"?htmlToText(mdToHtml(c)):from==="html"?htmlToText(c):c;return{blob:await textToPdf(src)};} }
  if(currentCat==="data"){ const r=await dataConvert(from,to); return r.blob?{blob:r.blob}:{blob:new Blob([r.text],{type:"text/plain;charset=utf-8"})}; }
  if(currentCat==="presentations"){ if(to==="pptx"){if(from==="png"||from==="jpg")return{blob:await imageToPptx()};return{blob:await mdToPptx(currentContent)};} if(to==="txt")return{blob:new Blob([await pptxToText()],{type:"text/plain"})}; }
  if(currentCat==="dev"){ const r=await devConvert(from,to); return{blob:new Blob([r.text],{type:"text/plain;charset=utf-8"})}; }
  throw new Error("Unsupported conversion"); }

/* Options */
function renderOptions(){ const from=ext(currentFile.name),box=$("convert-options");box.innerHTML="";
  if(currentCat==="images"){ box.innerHTML=`<div class="flex flex-col sm:flex-row gap-3 text-left"><div class="flex-1"><label class="block font-label text-label-sm text-on-surface-variant mb-1 uppercase">Max width (px, optional)</label><input id="opt-maxw" type="number" placeholder="e.g. 1920" class="w-full bg-surface-container-high border border-outline-variant rounded-lg px-3 py-2 text-on-surface focus:outline-none focus:border-primary"></div><div class="flex-1"><label class="block font-label text-label-sm text-on-surface-variant mb-1 uppercase">Compress quality</label><input id="opt-quality" type="range" min="0.3" max="0.95" step="0.05" value="0.6" class="w-full accent-primary mt-3"></div></div>`; }
  if(currentCat==="pdf"&&(from==="pdf"||from==="png"||from==="jpg")){$("multi-file-area").classList.remove("hidden");renderMultiList();}else $("multi-file-area").classList.add("hidden"); }
function renderMultiList(){ const list=$("multi-file-list");const all=[currentFile,...extraFiles];list.innerHTML=all.map((f,i)=>`<li class="flex items-center justify-between text-sm py-1"><span class="text-on-surface truncate">${i+1}. ${f.name}</span>${i>0?`<button onclick="removeExtra(${i-1})" class="material-symbols-outlined text-on-surface-variant hover:text-error text-base">close</button>`:'<span class="font-label text-label-sm text-primary">primary</span>'}</li>`).join(""); }
function removeExtra(i){ extraFiles.splice(i,1); renderMultiList(); }
$("add-more-btn").addEventListener("click",()=>{const inp=document.createElement("input");inp.type="file";inp.accept=CATEGORIES[currentCat].accept;inp.onchange=e=>{if(e.target.files[0]){extraFiles.push(e.target.files[0]);renderMultiList();}};inp.click();});

/* File handling */
function handleFile(f){ if(!f)return; const e=ext(f.name),errEl=$("upload-error"),map=CONVERSIONS[currentCat];
  if(!map[e]){errEl.textContent=`Format .${e} isn't supported in "${currentCat}". Switch tabs or pick another file.`;errEl.classList.remove("hidden");return;}
  if(f.size>100*1048576){errEl.textContent="File exceeds the 100MB limit.";errEl.classList.remove("hidden");return;}
  errEl.classList.add("hidden"); currentFile=f;extraFiles=[];
  $("file-name").textContent=f.name;$("file-size").textContent=fmtSize(f.size);$("file-icon").textContent=FILE_ICONS[e]||"description";
  $("format-select").innerHTML=map[e].map(t=>`<option value="${t}">${OP_LABELS[t]||t.toUpperCase()}</option>`).join("");
  const isBinaryFrom=["docx","xlsx","xls","pptx","png","jpg","jpeg","webp","gif","bmp","pdf"].includes(e);
  const needsText=["documents","data","presentations","dev"].includes(currentCat)&&!isBinaryFrom;
  const needsBuffer=["docx","xlsx","xls","pptx"].includes(e)||(currentCat==="dev"&&["png","jpg","jpeg"].includes(e));
  const proceed=()=>{renderOptions();showPhase("convert");};
  if(needsText){const r=new FileReader();r.onload=ev=>{currentContent=ev.target.result;proceed();};r.onerror=()=>{errEl.textContent="Could not read file.";errEl.classList.remove("hidden");};r.readAsText(f);}
  else if(needsBuffer){const r=new FileReader();r.onload=ev=>{currentArrayBuffer=ev.target.result;proceed();};r.onerror=()=>{errEl.textContent="Could not read file.";errEl.classList.remove("hidden");};r.readAsArrayBuffer(f);}
  else proceed(); }

/* Convert flow */
async function convert(){ if(isConverting||!currentFile)return; isConverting=true; const btn=$("convertBtn"),errEl=$("convert-error"); errEl.classList.add("hidden");btn.disabled=true;btn.innerHTML='<span class="animate-spin material-symbols-outlined text-lg">sync</span> Processing';$("progress-wrap").style.opacity="1";
  for(const s of [{p:25,l:"Reading file..."},{p:55,l:"Scanning..."},{p:85,l:"Converting..."}]){await new Promise(r=>setTimeout(r,300+Math.random()*220));$("progressFill").style.width=s.p+"%";$("progress-label").textContent=s.l;$("progress-pct").textContent=s.p+"%";}
  try{ const to=$("format-select").value; const {blob}=await runConversion(); convertedBlob=blob;convertedExt=OUT_EXT[to]||"dat";convertedName=currentFile.name.replace(/\.[^.]+$/,"")+"."+convertedExt;
    $("progressFill").style.width="100%";$("progress-label").textContent="Complete";$("progress-pct").textContent="100%"; await new Promise(r=>setTimeout(r,300));
    $("result-name").textContent=convertedName;$("result-type").textContent=OP_LABELS[to]||to.toUpperCase();$("result-size").textContent=fmtSize(blob.size);$("result-icon").textContent=FILE_ICONS[convertedExt]||"description"; showPhase("success");
  }catch(err){ errEl.textContent="Conversion failed: "+err.message; errEl.classList.remove("hidden"); $("progress-label").textContent="Error"; }
  btn.disabled=false;btn.innerHTML='Convert <span class="material-symbols-outlined text-lg">arrow_forward</span>';isConverting=false; }

/* Wiring */
const dropZone=$("drop-zone"),fileInput=$("file-input");
dropZone.addEventListener("click",()=>fileInput.click());
dropZone.addEventListener("dragover",e=>{e.preventDefault();dropZone.classList.add("border-primary");dropZone.style.background="rgba(221,197,125,0.05)";});
dropZone.addEventListener("dragleave",()=>{dropZone.classList.remove("border-primary");dropZone.style.background="";});
dropZone.addEventListener("drop",e=>{e.preventDefault();dropZone.classList.remove("border-primary");dropZone.style.background="";handleFile(e.dataTransfer.files[0]);});
fileInput.addEventListener("change",e=>handleFile(e.target.files[0]));
$("convertBtn").addEventListener("click",convert);
$("downloadBtn").addEventListener("click",()=>{if(!convertedBlob)return;const u=URL.createObjectURL(convertedBlob);const a=document.createElement("a");a.href=u;a.download=convertedName;a.click();setTimeout(()=>URL.revokeObjectURL(u),1000);});
selectCat("documents");
</script>
</body>
</html>
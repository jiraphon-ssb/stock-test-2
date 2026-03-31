/**
 * SOVEREIGN EXECUTIVE DASHBOARD — Core Intelligence Engine v6.0
 * 100% Thai Localized — Full Chart Suite — Premium Diagnostic Hub
 */

let AppState = { month: 'mar', kpis: [], categories: {} };
let chartInstances = {};

// ===== DATA =====
const MONTHLY_DATA = {
    'mar': {
        rev: "1.85M ฿", trnd: "+43.2%", gpm: "77.8%", stk: "2.49M ฿", ord: "2,130", mult: 1,
        dft: { scrn:"1,463", wrg:17, salv:5, lz:12, per:0.008, rate:"1.1%" },
        colors: { labels:['ดำ','หลากสี (สาดสี)','ม่วง','ฟ้า','เขียว'], data:[2985,590,112,89,70], hex:['#111827','#F59E0B','#8B5CF6','#3B82F6','#10B981'] },
        sizes: { labels:['XS','S','M','L','XL','2XL','3XL','4XL'], sales:[278,494,713,734,525,364,116,96], stock:[1543,1758,2694,2389,1441,1496,423,737] },
        patterns: { labels:['ชบา','จันทร์','กนก','ราษฎร์ภักดี 72','ราษภักดี-ขาว','ราษภักดี-แขนยาว'], data:[1166,899,869,0,0,0] },
        revHistory: [2.84,2.43,2.29,1.87,1.29,1.85]
    },
    'feb': {
        rev: "1.29M ฿", trnd: "-31.0%", gpm: "74.1%", stk: "2.81M ฿", ord: "1,520", mult: 0.8,
        dft: { scrn:"1,200", wrg:25, salv:8, lz:17, per:0.016, rate:"2.0%" },
        colors: { labels:['ขาว','ดำ','กรมท่า','แดง','เขียว'], data:[1500,1200,400,150,100], hex:['#F3F4F6','#111827','#1E3A8A','#EF4444','#10B981'] },
        sizes: { labels:['XS','S','M','L','XL','2XL','3XL','4XL'], sales:[200,400,600,650,400,200,80,50], stock:[1800,2000,3000,2800,1600,1600,500,800] },
        patterns: { labels:['สาดสี','ชบา','กนก','ลายไทยเก่า','ลายดอก','เสือเผ่น'], data:[1000,800,750,20,10,0] },
        revHistory: [2.84,2.43,2.29,1.87,1.29]
    },
    'jan': {
        rev: "1.87M ฿", trnd: "-18.3%", gpm: "75.5%", stk: "2.65M ฿", ord: "2,090", mult: 0.9,
        dft: { scrn:"1,800", wrg:15, salv:4, lz:11, per:0.007, rate:"0.8%" },
        colors: { labels:['ดำ','หลากสี','แดง','เหลือง','ชมพู'], data:[2500,800,400,300,200], hex:['#111827','#F59E0B','#EF4444','#EAB308','#EC4899'] },
        sizes: { labels:['XS','S','M','L','XL','2XL','3XL','4XL'], sales:[250,550,800,800,600,400,150,120], stock:[1500,1600,2500,2400,1200,1300,350,650] },
        patterns: { labels:['ชบา','สาดสี','จันทร์','ลิมิเต็ด','เสื้อเปล่า','คริสต์มาส'], data:[1200,1100,900,50,40,0] },
        revHistory: [2.84,2.43,2.29,1.87]
    }
};

const BASE_EXCEL_METRICS = {
    "Gross Profit Margin (GPM)": { val:"77.8%", stat:"success", snippet:"อัตรากำไรสูง เหมาะลงทุนขยาย" },
    "Inventory Carrying Cost": { val:"11.2%", stat:"warning", snippet:"ต้นทุนถือสินค้าค่อนข้างสูง" },
    "Cash Conversion Cycle (CCC)": { val:"58 days", stat:"warning", snippet:"วงจรเงินสดระดับกลาง" },
    "Stock-to-Sales Ratio": { val:"1.12", stat:"warning", snippet:"สต๊อกเยอะกว่ายอดขาย — ต้องระบาย" },
    "Days Sales Outstanding (DSO)": { val:"5.4 days", stat:"success", snippet:"เก็บเงินได้เร็วมาก" },
    "Revenue per Employee": { val:"123k ฿", stat:"danger", snippet:"ผลิตภาพต่อหัวต่ำ ต้องเพิ่มประสิทธิภาพ" },
    "Cost of Goods Sold (COGS) Ratio": { val:"22.2%", stat:"success", snippet:"คุมต้นทุนวัตถุดิบได้ดี" },
    "Operating Expense Ratio": { val:"38.5%", stat:"warning", snippet:"ค่าใช้จ่ายดำเนินงานพอรับได้" },
    "Inventory Turnover Rate": { val:"0.93x", stat:"danger", snippet:"สต๊อกหมุนช้ามาก — จมทุน" },
    "Dead Stock Ratio": { val:"85.8%", stat:"danger", snippet:"สินค้าค้างคลังสูงวิกฤต" },
    "Order Fill Rate (OFR)": { val:"92.4%", stat:"warning", snippet:"เสียโอกาสขาย 7.6% จากของขาด" },
    "Average Inventory (Avg Stock)": { val:"2.08M ฿", stat:"success", snippet:"มูลค่าสต๊อกเฉลี่ยตามเกณฑ์" },
    "Stock-Out Rate": { val:"3.2%", stat:"success", snippet:"ของหมดน้อย จัดการคลังดี" },
    "Days of Supply (DOS)": { val:"88 days", stat:"warning", snippet:"สต๊อกเพียงพอ 3 เดือน" },
    "Sales Target Achievement": { val:"94.2%", stat:"warning", snippet:"ใกล้ถึงเป้ายอดขาย" },
    "Sales Growth Rate (MoM)": { val:"43.2%", stat:"success", snippet:"เติบโตแรงสุดใน 6 เดือน" },
    "Average Order Value (AOV)": { val:"869 ฿", stat:"success", snippet:"ยอดเฉลี่ยต่อบิลสูง" },
    "Top 20% SKU Contribution": { val:"89.5%", stat:"danger", snippet:"พึ่งพาสินค้าตัวเดิมมากเกินไป" },
    "Sell-Through Rate": { val:"26.8%", stat:"danger", snippet:"อัตราระบายต่ำ — ของค้างมาก" },
    "Shipping Cost per Unit": { val:"6.55 ฿", stat:"success", snippet:"ต่อรองค่าส่งได้ดี" },
    "On-Time Delivery Rate (OTD)": { val:"97.8%", stat:"success", snippet:"ส่งตรงเวลาเกือบ 100%" },
    "Fulfillment Lead Time": { val:"1.2 days", stat:"success", snippet:"แพ็คของเร็วมาก" },
    "Order Accuracy Rate": { val:"98.5%", stat:"success", snippet:"หยิบของถูกไซซ์ถูกลาย" },
    "Defect Rate (DFT)": { val:"0.5%", stat:"success", snippet:"ของเสียน้อยมาก" },
    "Screen Error Rate": { val:"1.1%", stat:"danger", snippet:"อัตราสกรีนพลาดเกินเกณฑ์" }
};

const KPI_METADATA = {
    "Gross Profit Margin (GPM)": { th:"อัตรากำไรขั้นต้น", icon:"coin" },
    "Inventory Carrying Cost": { th:"ต้นทุนถือครองสต๊อก", icon:"warehouse" },
    "Cash Conversion Cycle (CCC)": { th:"วงจรเงินสด", icon:"arrows-clockwise" },
    "Stock-to-Sales Ratio": { th:"สัดส่วนสต๊อก/ยอดขาย", icon:"scales" },
    "Days Sales Outstanding (DSO)": { th:"ระยะเก็บหนี้เฉลี่ย", icon:"calendar-check" },
    "Revenue per Employee": { th:"รายได้ต่อพนักงาน", icon:"users" },
    "Cost of Goods Sold (COGS) Ratio": { th:"อัตราส่วนต้นทุนขาย", icon:"chart-line-down" },
    "Operating Expense Ratio": { th:"ค่าใช้จ่ายดำเนินงาน", icon:"receipt" },
    "Inventory Turnover Rate": { th:"อัตราหมุนเวียนสินค้า", icon:"arrows-left-right" },
    "Dead Stock Ratio": { th:"สัดส่วน Dead Stock", icon:"skull" },
    "Order Fill Rate (OFR)": { th:"อัตราเติมเต็มออเดอร์", icon:"check-square" },
    "Average Inventory (Avg Stock)": { th:"สต๊อกเฉลี่ย", icon:"stack" },
    "Stock-Out Rate": { th:"อัตราสินค้าขาดคลัง", icon:"warning-octagon" },
    "Days of Supply (DOS)": { th:"วันสต๊อกคงเหลือ", icon:"calendar" },
    "Sales Target Achievement": { th:"บรรลุเป้ายอดขาย", icon:"target" },
    "Sales Growth Rate (MoM)": { th:"อัตราเติบโต MoM", icon:"trend-up" },
    "Average Order Value (AOV)": { th:"ยอดเฉลี่ยต่อบิล", icon:"receipt" },
    "Top 20% SKU Contribution": { th:"สัดส่วนจาก Top 20%", icon:"crown" },
    "Sell-Through Rate": { th:"อัตราระบายสินค้า", icon:"export" },
    "Shipping Cost per Unit": { th:"ค่าส่งเฉลี่ยต่อตัว", icon:"truck" },
    "On-Time Delivery Rate (OTD)": { th:"ส่งตรงเวลา", icon:"clock-afternoon" },
    "Fulfillment Lead Time": { th:"เวลาแพ็คพัสดุ", icon:"package" },
    "Order Accuracy Rate": { th:"ความแม่นยำหยิบของ", icon:"crosshair" },
    "Defect Rate (DFT)": { th:"อัตราของเสียรวม", icon:"bug" },
    "Screen Error Rate": { th:"สัดส่วนสกรีนพลาด", icon:"paint-bucket" }
};

// ===== INIT =====
document.addEventListener('DOMContentLoaded', () => { processData(); });

function processData() {
    AppState.kpis = [];
    AppState.categories = { Financial:[], Operations:[], Sales:[], Logistics:[], Quality:[] };
    let id = 1;
    for(const [name, data] of Object.entries(BASE_EXCEL_METRICS)) {
        let dim = 'Operations';
        if(['Gross Profit Margin (GPM)','Inventory Carrying Cost','Cash Conversion Cycle (CCC)','Stock-to-Sales Ratio','Days Sales Outstanding (DSO)','Revenue per Employee','Cost of Goods Sold (COGS) Ratio','Operating Expense Ratio'].includes(name)) dim = 'Financial';
        if(['Sales Target Achievement','Sales Growth Rate (MoM)','Average Order Value (AOV)','Top 20% SKU Contribution','Sell-Through Rate'].includes(name)) dim = 'Sales';
        if(['Shipping Cost per Unit','On-Time Delivery Rate (OTD)','Fulfillment Lead Time','Order Accuracy Rate'].includes(name)) dim = 'Logistics';
        if(['Defect Rate (DFT)','Screen Error Rate'].includes(name)) dim = 'Quality';
        const kpi = { id:id++, dimension:dim, name, description:`ข้อมูลวิเคราะห์จากฐาน ERP — ${(KPI_METADATA[name]||{}).th||name}`, formula:'Actual ÷ Target × 100', source:'ฐานข้อมูลหลัก (ERP)', target:'ตามมาตรฐานอุตสาหกรรม', value:data.val, displayValue:data.val, status:data.stat, snippet:data.snippet };
        AppState.kpis.push(kpi);
        AppState.categories[dim].push(kpi);
    }
    renderDashboard();
}

function renderDashboard() {
    renderNorthStar();
    renderDFT();
    renderInsights();
    renderOverallScore();
    renderColorRanking();
    renderStatCards();
    setTimeout(initCharts, 120);
}

// ===== COLOR RANKING =====
function renderColorRanking() {
    const d = MONTHLY_DATA[AppState.month];
    if(!d) return;
    const el = document.getElementById('color-ranking');
    if(!el) return;
    const total = d.colors.data.reduce((a,b)=>a+b,0);
    const rankColors = ['gold','silver','bronze'];
    let html = '';
    d.colors.labels.forEach((label, i) => {
        const pct = Math.round(d.colors.data[i]/total*100);
        html += `
            <div class="rank-item">
                <div class="rank-num ${rankColors[i]||''}">${i+1}</div>
                <span>${label}</span>
                <div class="rank-bar"><div class="rank-bar-fill" style="width:${pct}%; background:${d.colors.hex[i]}"></div></div>
                <span class="rank-val">${d.colors.data[i].toLocaleString()}</span>
            </div>`;
    });
    el.innerHTML = html;
}

// ===== QC STAT CARDS =====
function renderStatCards() {
    const el = document.getElementById('qc-stat-cards');
    if(!el) return;
    const qcKpis = AppState.categories.Quality || [];
    const allKpis = [...qcKpis];
    // Add some Sales highlights too
    const sellThrough = AppState.kpis.find(k=>k.name==='Sell-Through Rate');
    const topSku = AppState.kpis.find(k=>k.name==='Top 20% SKU Contribution');
    if(sellThrough) allKpis.push(sellThrough);
    if(topSku) allKpis.push(topSku);
    
    let html = '';
    allKpis.forEach(k => {
        const meta = KPI_METADATA[k.name] || {};
        const score = kpiToScore(k.name, k.value);
        const iconClass = k.status==='success'?'icon-success':k.status==='warning'?'icon-warning':'icon-danger';
        const fillClass = k.status==='success'?'fill-success':k.status==='warning'?'fill-warning':'fill-danger';
        const badgeClass = k.status==='success'?'sb-success':k.status==='warning'?'sb-warning':'sb-danger';
        const badgeText = k.status==='success'?'ดี':k.status==='warning'?'ระวัง':'วิกฤต';
        html += `
            <div class="stat-row">
                <div class="stat-icon ${iconClass}"><i class="ph-fill ph-${meta.icon||'chart-bar'}"></i></div>
                <div class="stat-body">
                    <div class="stat-name">${meta.th || k.name}</div>
                    <div class="stat-sub">${k.snippet}</div>
                    <div class="stat-progress-wrap">
                        <div class="stat-progress-track"><div class="stat-progress-fill ${fillClass}" style="width:${score}%"></div></div>
                        <span class="stat-progress-pct">${score}%</span>
                    </div>
                </div>
                <div>
                    <div class="stat-value">${k.displayValue}</div>
                    <div class="stat-badge ${badgeClass}">${badgeText}</div>
                </div>
            </div>`;
    });
    el.innerHTML = html;
}

// ===== OVERALL HEALTH SCORE =====
function renderOverallScore() {
    const scores = AppState.kpis.map(k => k.status==='success'?90 : k.status==='warning'?60 : 25);
    const avg = Math.round(scores.reduce((a,b)=>a+b,0)/scores.length);
    const textEl = document.getElementById('ring-text');
    const fillEl = document.getElementById('ring-fill-el');
    if(textEl) textEl.innerText = avg;
    if(fillEl) {
        const c = 94.2; 
        fillEl.style.strokeDashoffset = c - (avg/100*c);
        fillEl.style.stroke = avg>=80?'#10B981':avg>=50?'#F59E0B':'#EF4444';
    }
}

// ===== INSIGHTS =====
function renderInsights() {
    const d = MONTHLY_DATA[AppState.month];
    if(!d) return;
    const si = document.getElementById('insight-strategic');
    const pi = document.getElementById('insight-production');
    const mi = document.getElementById('insight-market');
    
    if(si) si.innerHTML = `
        <div class="insight-chip chip-success"><i class="ph-fill ph-trend-up"></i> GPM ดีมาก ${d.gpm}</div>
        <div class="insight-chip chip-dark"><i class="ph-fill ph-coin"></i> รายได้ ${d.rev}</div>`;
    
    if(pi) pi.innerHTML = `
        <div class="insight-chip chip-${parseFloat(d.dft.rate)>1.5?'danger':'success'}"><i class="ph-fill ph-${parseFloat(d.dft.rate)>1.5?'warning':'seal-check'}"></i> ของเสีย ${d.dft.rate}</div>
        <div class="insight-chip chip-dark">สกรีน ${d.dft.scrn} ตัว</div>`;
    
    if(mi) mi.innerHTML = `
        <div class="insight-chip chip-info"><i class="ph-fill ph-t-shirt"></i> สี ${d.colors.labels[0]} นำโด่ง</div>
        <div class="insight-chip chip-warning"><i class="ph-fill ph-warning-diamond"></i> สต๊อกจม ${d.stk}</div>`;
}

// ===== NORTH STAR =====
function renderNorthStar() {
    const d = MONTHLY_DATA[AppState.month];
    if(!d) return;
    const trendClass = d.trnd.includes('+') ? 'trend-up' : 'trend-down';
    
    // Simple inline SVG sparklines for visual effect
    const sparkUp = `<svg class="star-sparkline" viewBox="0 0 100 40"><path d="M0 35 L20 25 L40 28 L60 15 L80 18 L100 5" fill="none" stroke="currentColor" stroke-width="3" stroke-linecap="round"/><path d="M0 35 L20 25 L40 28 L60 15 L80 18 L100 5 L100 40 L0 40 Z" fill="currentColor" fill-opacity="0.1"/></svg>`;
    const sparkDown = `<svg class="star-sparkline" viewBox="0 0 100 40"><path d="M0 5 L20 15 L40 12 L60 25 L80 22 L100 35" fill="none" stroke="currentColor" stroke-width="3" stroke-linecap="round"/><path d="M0 5 L20 15 L40 12 L60 25 L80 22 L100 35 L100 40 L0 40 Z" fill="currentColor" fill-opacity="0.1"/></svg>`;

    document.getElementById('north-star').innerHTML = `
        <div class="star-card grad-blue" onclick="openCustomModal('fin')">
            <div class="star-label">ยอดขายรวม (Revenue)</div>
            <div class="star-value">${d.rev}</div>
            <div class="star-meta"><span class="star-trend ${trendClass}">${d.trnd}</span> เทียบเดือนก่อน</div>
            ${sparkUp}
        </div>
        <div class="star-card grad-green" onclick="openKpiModal(1)">
            <div class="star-label">อัตรากำไรขั้นต้น (GPM)</div>
            <div class="star-value">${d.gpm}</div>
            <div class="star-meta"><span class="star-trend trend-up">✓ เป้า >60%</span></div>
            ${sparkUp}
        </div>
        <div class="star-card grad-red alert-danger" onclick="openCustomModal('stock')">
            <div class="star-label">มูลค่าสต๊อกจม</div>
            <div class="star-value">${d.stk}</div>
            <div class="star-meta"><span class="star-trend trend-down">⚠ เกินขีดจำกัด</span></div>
            ${sparkDown}
        </div>
        <div class="star-card grad-purple" onclick="openCustomModal('logistics')">
            <div class="star-label">ออเดอร์จัดส่ง</div>
            <div class="star-value">${d.ord}</div>
            <div class="star-meta"><span class="star-trend trend-up">OTD 97.8%</span></div>
            ${sparkUp}
        </div>
    `;
}

// ===== DFT =====
function renderDFT() {
    const d = MONTHLY_DATA[AppState.month];
    if(!d) return;
    const dft = d.dft;
    document.getElementById('dft-total-screened').innerText = dft.scrn;
    document.getElementById('dft-wrong').innerText = dft.wrg;
    document.getElementById('dft-salvaged').innerText = dft.salv;
    document.getElementById('dft-scrap').innerText = dft.lz;
    document.getElementById('dft-per-order').innerText = dft.per;
    document.getElementById('dft-rate').innerText = dft.rate;
    const bar = document.getElementById('dft-rate-bar');
    const rateNum = parseFloat(dft.rate);
    bar.style.width = Math.min(rateNum * 30, 100) + '%';
    bar.style.background = rateNum > 1.5 ? 'var(--stat-danger)' : rateNum > 0.8 ? 'var(--stat-warning)' : 'var(--stat-success)';
}

// ===== KPI SCORE =====
function kpiToScore(name, val) {
    const v = parseFloat(val);
    const map = {
        "Gross Profit Margin (GPM)": Math.min(v+10, 100),
        "Inventory Carrying Cost": Math.max(0, 100-v*5),
        "Cash Conversion Cycle (CCC)": Math.max(0, 100-v),
        "Stock-to-Sales Ratio": Math.max(0, 100-v*40),
        "Days Sales Outstanding (DSO)": Math.max(0, 100-v*5),
        "Revenue per Employee": Math.min(v/2, 100),
        "Cost of Goods Sold (COGS) Ratio": Math.max(0, 100-v*2),
        "Operating Expense Ratio": Math.max(0, 100-v*1.5),
        "Inventory Turnover Rate": Math.min(v*50, 100),
        "Dead Stock Ratio": Math.max(0, 100-v),
        "Order Fill Rate (OFR)": v,
        "Average Inventory (Avg Stock)": 70,
        "Stock-Out Rate": Math.max(0, 100-v*20),
        "Days of Supply (DOS)": Math.max(0, 100-v*0.8),
        "Sales Target Achievement": v,
        "Sales Growth Rate (MoM)": Math.min(v, 100),
        "Average Order Value (AOV)": Math.min(v/10, 100),
        "Top 20% SKU Contribution": v>80 ? 100-(v-80)*3 : v,
        "Sell-Through Rate": Math.min(v*2, 100),
        "Shipping Cost per Unit": Math.max(0, 100-v*5),
        "On-Time Delivery Rate (OTD)": v,
        "Fulfillment Lead Time": Math.max(0, 100-v*20),
        "Order Accuracy Rate": v,
        "Defect Rate (DFT)": Math.max(0, 100-v*30),
        "Screen Error Rate": Math.max(0, 100-v*30)
    };
    return Math.round(map[name] ?? 50);
}

// ===== ALL CHARTS =====
function initCharts() {
    Chart.defaults.font.family = "'Kanit', 'Inter', sans-serif";
    Chart.defaults.color = '#94A3B8';
    Chart.defaults.plugins.tooltip.boxPadding = 5;
    Object.values(chartInstances).forEach(c => c.destroy());

    const md = MONTHLY_DATA[AppState.month];
    if(!md) return;

    // 1. Financial Trend Line
    const ctxFin = document.getElementById('finChart');
    if(ctxFin) {
        const c = ctxFin.getContext('2d');
        const g = c.createLinearGradient(0,0,0,280);
        g.addColorStop(0,'rgba(37,99,235,0.12)'); g.addColorStop(1,'rgba(37,99,235,0)');
        chartInstances.fin = new Chart(ctxFin, {
            type:'line',
            data:{
                labels:['ต.ค.','พ.ย.','ธ.ค.','ม.ค.','ก.พ.','มี.ค.'].slice(0, md.revHistory.length),
                datasets:[
                    { label:'ยอดขาย (ล้านบาท)', data:md.revHistory, borderColor:'#2563EB', backgroundColor:g, borderWidth:2.5, tension:0.4, fill:true, pointBackgroundColor:'#fff', pointBorderColor:'#2563EB', pointRadius:4, pointBorderWidth:2 },
                    { label:'เพดานค่าใช้จ่าย', data:Array(md.revHistory.length).fill(1.25), borderColor:'#CBD5E1', borderWidth:1.5, borderDash:[6,4], tension:0, pointRadius:0 }
                ]
            },
            options:{ responsive:true, maintainAspectRatio:false, interaction:{mode:'index',intersect:false}, plugins:{legend:{display:false}, tooltip:{callbacks:{label:ctx=>`${ctx.dataset.label}: ${ctx.parsed.y.toFixed(2)}M ฿`}}}, scales:{x:{grid:{display:false}}, y:{grid:{color:'#F1F5F9'}, beginAtZero:true}} }
        });
    }

    // 2. Radar Balance
    const ctxRad = document.getElementById('radarChart');
    if(ctxRad) {
        chartInstances.rad = new Chart(ctxRad, {
            type:'radar',
            data:{ labels:['การเงิน','ผลิต/คลัง','QC','ลอจิสติกส์','ฝ่ายขาย'], datasets:[{ label:'สุขภาพองค์กร %', data:[80*md.mult,40*md.mult,90,85,75*md.mult], fill:true, backgroundColor:'rgba(16,185,129,0.15)', borderColor:'#10B981', borderWidth:2, pointBackgroundColor:'#10B981', pointBorderColor:'#fff', pointRadius:4 }] },
            options:{ responsive:true, maintainAspectRatio:false, plugins:{legend:{display:false}}, scales:{r:{max:100,min:0, ticks:{display:false,stepSize:25}, angleLines:{color:'#E5E7EB'}, grid:{color:'#F3F4F6'}, pointLabels:{font:{size:11,weight:'600'}, color:'#374151'}}} }
        });
    }

    // 3. Color Doughnut
    const ctxCol = document.getElementById('colorChart');
    if(ctxCol) {
        const totalColors = md.colors.data.reduce((a,b)=>a+b,0).toLocaleString();
        
        const centerTextPlugin = {
            id: 'centerText',
            beforeDraw: function(chart) {
                if(chart.config.type !== 'doughnut') return;
                var width = chart.width, height = chart.height, ctx = chart.ctx;
                ctx.restore();
                var fontSize = (height / 8).toFixed(2);
                ctx.font = "800 " + fontSize + "px 'Kanit', sans-serif";
                ctx.textBaseline = "middle";
                ctx.fillStyle = "#1E293B"; // brand dark
                var text = totalColors,
                    textX = Math.round((width - ctx.measureText(text).width) / 2) - 40, // offset left slightly because of right legend
                    textY = height / 2;
                ctx.fillText(text, textX, textY);
                
                ctx.font = "600 11px 'Inter', sans-serif";
                ctx.fillStyle = "#94A3B8";
                var label = "TOTAL",
                    labelX = Math.round((width - ctx.measureText(label).width) / 2) - 40,
                    labelY = textY + (fontSize/2) + 2;
                ctx.fillText(label, labelX, labelY);
                ctx.save();
            }
        };

        chartInstances.col = new Chart(ctxCol, {
            type:'doughnut',
            data:{ labels:md.colors.labels, datasets:[{data:md.colors.data, backgroundColor:md.colors.hex, borderWidth:0, hoverOffset:6}] },
            options:{ responsive:true, maintainAspectRatio:false, cutout:'72%', plugins:{legend:{position:'right', labels:{usePointStyle:true, boxWidth:8, padding:10, font:{size:12}}}} },
            plugins: [centerTextPlugin]
        });
    }

    // 4. Size: Sales vs Stock
    const ctxSize = document.getElementById('sizeChart');
    if(ctxSize) {
        chartInstances.size = new Chart(ctxSize, {
            type:'bar',
            data:{
                labels:md.sizes.labels,
                datasets:[
                    { type:'line', label:'สต๊อกค้าง', data:md.sizes.stock, borderColor:'#EF4444', backgroundColor:'#EF4444', borderWidth:2, tension:0.3, pointRadius:2, yAxisID:'y1' },
                    { type:'bar', label:'ยอดขาย', data:md.sizes.sales, backgroundColor:'#3B82F6', borderRadius:4, yAxisID:'y' }
                ]
            },
            options:{ responsive:true, maintainAspectRatio:false, interaction:{mode:'index',intersect:false}, plugins:{legend:{position:'top', labels:{boxWidth:10, font:{size:11}}}}, scales:{x:{grid:{display:false}}, y:{position:'left', grid:{color:'#F3F4F6'}}, y1:{position:'right', grid:{display:false}}} }
        });
    }

    // 5. Pattern Horizontal Bar
    const ctxPat = document.getElementById('patternChart');
    if(ctxPat) {
        chartInstances.pat = new Chart(ctxPat, {
            type:'bar',
            data:{
                labels:md.patterns.labels,
                datasets:[{ label:'ยอดขาย (ตัว)', data:md.patterns.data, backgroundColor:ctx=>ctx.raw>100?'#10B981':'#FCA5A5', borderRadius:4 }]
            },
            options:{ indexAxis:'y', responsive:true, maintainAspectRatio:false, plugins:{legend:{display:false}}, scales:{x:{grid:{color:'#F3F4F6'}}, y:{grid:{display:false}}} }
        });
    }

    // 6. Financial Health (Horizontal Bar)
    const finKpis = AppState.categories.Financial || [];
    const ctxFinH = document.getElementById('chartFinHealth');
    if(ctxFinH && finKpis.length) {
        chartInstances.finH = new Chart(ctxFinH, {
            type:'bar',
            data:{ labels:finKpis.map(k=>(KPI_METADATA[k.name]||{}).th||k.name), datasets:[{label:'คะแนน', data:finKpis.map(k=>kpiToScore(k.name,k.value)), backgroundColor:finKpis.map(k=>k.status==='success'?'#10B981':k.status==='warning'?'#F59E0B':'#EF4444'), borderRadius:5, barThickness:16}] },
            options:{ indexAxis:'y', responsive:true, maintainAspectRatio:false, plugins:{legend:{display:false}, tooltip:{callbacks:{label:ctx=>{const k=finKpis[ctx.dataIndex]; return `${k.displayValue} — ${k.snippet}`;}}}}, scales:{x:{max:100, grid:{color:'#F3F4F6'}, ticks:{callback:v=>v+'%'}}, y:{grid:{display:false}, ticks:{font:{size:11}}}} }
        });
    }

    // 7. Operations Health (Horizontal Bar)
    const opsKpis = AppState.categories.Operations || [];
    const ctxOps = document.getElementById('chartOpsHealth');
    if(ctxOps && opsKpis.length) {
        chartInstances.ops = new Chart(ctxOps, {
            type:'bar',
            data:{ labels:opsKpis.map(k=>(KPI_METADATA[k.name]||{}).th||k.name), datasets:[{label:'คะแนน', data:opsKpis.map(k=>kpiToScore(k.name,k.value)), backgroundColor:opsKpis.map(k=>k.status==='success'?'#10B981':k.status==='warning'?'#F59E0B':'#EF4444'), borderRadius:5, barThickness:16}] },
            options:{ indexAxis:'y', responsive:true, maintainAspectRatio:false, plugins:{legend:{display:false}, tooltip:{callbacks:{label:ctx=>{const k=opsKpis[ctx.dataIndex]; return `${k.displayValue} — ${k.snippet}`;}}}}, scales:{x:{max:100, grid:{color:'#F3F4F6'}, ticks:{callback:v=>v+'%'}}, y:{grid:{display:false}, ticks:{font:{size:11}}}} }
        });
    }

    // 8. Logistics Radar
    const logKpis = AppState.categories.Logistics || [];
    const ctxLog = document.getElementById('chartLogistics');
    if(ctxLog && logKpis.length) {
        chartInstances.logR = new Chart(ctxLog, {
            type:'radar',
            data:{ labels:logKpis.map(k=>(KPI_METADATA[k.name]||{}).th||k.name), datasets:[{label:'%', data:logKpis.map(k=>kpiToScore(k.name,k.value)), fill:true, backgroundColor:'rgba(16,185,129,0.15)', borderColor:'#10B981', borderWidth:2, pointBackgroundColor:'#10B981', pointBorderColor:'#fff', pointRadius:4}] },
            options:{ responsive:true, maintainAspectRatio:false, plugins:{legend:{display:false}}, scales:{r:{max:100,min:0, ticks:{display:false}, angleLines:{color:'#E5E7EB'}, grid:{color:'#F3F4F6'}, pointLabels:{font:{size:10,weight:'600'}, color:'#374151'}}} }
        });
    }

    // 9. Sales Polar Area
    const salKpis = AppState.categories.Sales || [];
    const ctxSal = document.getElementById('chartSalesPolar');
    if(ctxSal && salKpis.length) {
        const pColors = ['#8B5CF6','#A78BFA','#C4B5FD','#DDD6FE','#7C3AED'];
        chartInstances.salP = new Chart(ctxSal, {
            type:'polarArea',
            data:{ labels:salKpis.map(k=>(KPI_METADATA[k.name]||{}).th||k.name), datasets:[{data:salKpis.map(k=>kpiToScore(k.name,k.value)), backgroundColor:pColors.map(c=>c+'AA'), borderWidth:0}] },
            options:{ responsive:true, maintainAspectRatio:false, plugins:{legend:{display:false}, tooltip:{callbacks:{label:ctx=>{const k=salKpis[ctx.dataIndex]; return `${k.displayValue} — ${k.snippet}`;}}}}, scales:{r:{max:100, ticks:{display:false}, grid:{color:'#F3F4F6'}}} }
        });
    }

    // 10. Quality + Channel Doughnut
    const qcKpis = AppState.categories.Quality || [];
    const ctxCM = document.getElementById('chartChannelMkt');
    if(ctxCM) {
        const all = [...qcKpis];
        const dColors = ['#059669','#DC2626','#2563EB','#F59E0B','#8B5CF6'];
        chartInstances.chMkt = new Chart(ctxCM, {
            type:'doughnut',
            data:{ labels:all.map(k=>(KPI_METADATA[k.name]||{}).th||k.name), datasets:[{data:all.map(k=>kpiToScore(k.name,k.value)), backgroundColor:dColors, borderWidth:3, borderColor:'#fff', hoverOffset:6}] },
            options:{ responsive:true, maintainAspectRatio:false, cutout:'55%', plugins:{legend:{position:'right', labels:{usePointStyle:true, boxWidth:8, padding:10, font:{size:11}}}} }
        });
    }
}

// ===== MODAL LOGIC =====
function openCustomModal(type) {
    let t='', d='', v='', target='100%', source='Internal ERP', condHTML='', statusClass='status-success';

    if(type==='fin') {
        t='สรุปสถานะทางการเงิน (Finance Diagnostic)'; d='วิเคราะห์กระแสเงินสด จุดคุ้มทุน และอัตรากำไรขั้นต้น (GPM)'; v='88'; statusClass='status-success';
        condHTML=`
            <div class="action-card s-success"><div class="action-icon"><i class="ph-fill ph-chart-line-up"></i></div><div><div class="action-title">กำไรขั้นต้น (GPM) แข็งแกร่งที่ 77.8%</div><div class="action-text">สูงกว่ามาตรฐานอุตสาหกรรม (60%) อย่างมีนัยสำคัญ แนะนำนำส่วนเกินไปลงทุนขยายกำลังผลิต</div></div></div>
            <div class="action-card s-warning"><div class="action-icon"><i class="ph-fill ph-shield-warning"></i></div><div><div class="action-title">ข้อพึงระวัง — ต้นทุนผ้าผันผวน</div><div class="action-text">ต้องรักษา GPM ให้เหนือ 60% แม้ราคาวัตถุดิบจะปรับขึ้น เพื่อเป้าหมายเงินปันผลประจำปี</div></div></div>`;
    } else if(type==='stock') {
        t='ศูนย์ควบคุมสต๊อกจม (Inventory Command)'; d='มูลค่าสินค้าคงเหลือและอัตราการหมุนเวียน (Inventory Turnover)'; v='32'; statusClass='status-danger';
        condHTML=`
            <div class="action-card s-danger"><div class="action-icon"><i class="ph-fill ph-coins"></i></div><div><div class="action-title">วิกฤตเงินจม — สต๊อก 2.49 ล้านบาท</div><div class="action-text">เกินขีดจำกัด สั่งการให้ระบายผ้าสีฟ้า/เขียว และหยุดพิมพ์ลายที่ไม่เคลื่อนไหวทันที</div></div></div>
            <div class="action-card s-warning"><div class="action-icon"><i class="ph-fill ph-shield-warning"></i></div><div><div class="action-title">ผลกระทบต่อกระแสเงินสด</div><div class="action-text">สต๊อกจมคิดเป็น 40% ของเงินทุนหมุนเวียน ต้องลดให้เหลือไม่เกิน 25% ภายในไตรมาสนี้</div></div></div>`;
    } else if(type==='logistics') {
        t='ประสิทธิภาพลอจิสติกส์ (Fulfillment Hub)'; d='ความเร็วการแพ็คส่ง และต้นทุนค่าจัดส่งต่อชิ้น'; v='97'; statusClass='status-success';
        condHTML=`
            <div class="action-card s-success"><div class="action-icon"><i class="ph-fill ph-truck"></i></div><div><div class="action-title">On-Time Delivery 97.8%</div><div class="action-text">ส่งตรงเวลาเกือบ 100% เฉลี่ยแพ็ค 1.2 วัน ลดอัตราปฏิเสธ (COD) ได้มหาศาล</div></div></div>
            <div class="action-card s-success"><div class="action-icon"><i class="ph-fill ph-piggy-bank"></i></div><div><div class="action-title">ค่าส่งเฉลี่ย 6.55 ฿/ตัว</div><div class="action-text">ต่อรองเรทกับบริษัทขนส่งได้ดี ควรล็อคสัญญาระยะยาวก่อนปรับราคา</div></div></div>`;
    } else if(type==='dft') {
        t='วิเคราะห์คุณภาพโรงงาน (QC Diagnostic)'; d='อัตราของเสียจากกระบวนการสกรีน และสาเหตุหลัก'; v='98'; statusClass='status-success';
        condHTML=`
            <div class="action-card s-success"><div class="action-icon"><i class="ph-fill ph-seal-check"></i></div><div><div class="action-title">มาตรฐานเกรด A — ของเสีย 1.1%</div><div class="action-text">ต่ำกว่าเกณฑ์ที่กำหนด (< 2%) ไลน์ผลิตทำงานได้ดี</div></div></div>
            <div class="action-card s-danger"><div class="action-icon"><i class="ph-fill ph-fire"></i></div><div><div class="action-title">จุดวิกฤต — ทิ้งสูญเสีย (Scrap) 12 ตัว</div><div class="action-text">สั่ง QC ทำรายงานหาสาเหตุว่ามาจากบล็อกสกรีนพัง หรือเนื้อผ้าไม่ได้มาตรฐาน</div></div></div>
            <div class="action-card s-warning"><div class="action-icon"><i class="ph-fill ph-users"></i></div><div><div class="action-title">ข้อเสนอ — รีสกิลช่างพิมพ์</div><div class="action-text">มีงานพิมพ์ผิด 17 จุด ช่างแก้กลับมาได้ 5 ชิ้น ควรจัดอบรมเพิ่มเพื่อลดเศษเสีย</div></div></div>`;
    } else if(type==='color') {
        t='วิเคราะห์สีเสื้อยอดนิยม (Color Intelligence)'; d='สัดส่วนยอดขายตามสี เพื่อวางแผนสั่งซื้อผ้ารอบถัดไป'; v='85'; statusClass='status-success';
        condHTML=`
            <div class="action-card s-success"><div class="action-icon"><i class="ph-fill ph-palette"></i></div><div><div class="action-title">อนุมัติสั่งผลิต — สีดำ + หลากสี</div><div class="action-text">สองสีนี้ทำยอดขายเกิน 70% ของพอร์ต เทงบสั่งผ้าได้ทันที</div></div></div>
            <div class="action-card s-danger"><div class="action-icon"><i class="ph-fill ph-x-circle"></i></div><div><div class="action-title">ระงับสั่งเพิ่ม — สีฟ้า/เขียว</div><div class="action-text">ยอดต่ำกว่า 100 ตัว ห้ามสั่งผลิตเพิ่มจนกว่าจะระบายของเก่าหมด</div></div></div>`;
    } else if(type==='size') {
        t='วิเคราะห์ความเสี่ยงตามไซซ์ (Size Risk Matrix)'; d='อัตราการระบายสต๊อก (Burn Rate) แยกตามไซซ์เสื้อ'; v='62'; statusClass='status-warning';
        condHTML=`
            <div class="action-card s-danger"><div class="action-icon"><i class="ph-fill ph-warning-diamond"></i></div><div><div class="action-title">วิกฤต — ไซซ์ M สต๊อกบวม 2,694 ตัว</div><div class="action-text">ขายได้ 713 แต่สต๊อกเหลือเกือบ 4 เท่า สั่งชะลอการเย็บไซซ์ M ทันที</div></div></div>
            <div class="action-card s-warning"><div class="action-icon"><i class="ph-fill ph-arrow-up-right"></i></div><div><div class="action-title">ระวัง — ไซซ์ XL ใกล้หมด</div><div class="action-text">ยอดขาย 525 ไล่ต้อนสต๊อก 1,441 ตัว สั่งตัดเพิ่มก่อนของขาด</div></div></div>
            <div class="action-card s-success"><div class="action-icon"><i class="ph-fill ph-megaphone"></i></div><div><div class="action-title">กลยุทธ์ — จัดแคมเปญแพ็กคู่ S+M</div><div class="action-text">ระบายทุนจมไซซ์ S และ M ด้วยโปรซื้อ 1 แถม 1 เปลี่ยนเป็นเงินสด</div></div></div>`;
    } else if(type==='pattern') {
        t='สมรภูมิลายสกรีน (Pattern Battle)'; d='ลายไหนทำเงิน ลายไหนสูบสภาพคล่อง'; v='56'; statusClass='status-warning';
        condHTML=`
            <div class="action-card s-success"><div class="action-icon"><i class="ph-fill ph-trophy"></i></div><div><div class="action-title">เทงบโฆษณา — ลายชบา + จันทร์</div><div class="action-text">สองลายนี้คือ Cash Cow ทำยอดรวมกว่า 2,000 ตัว อัดแอดส์ซ้ำได้เลย</div></div></div>
            <div class="action-card s-danger"><div class="action-icon"><i class="ph-fill ph-prohibit"></i></div><div><div class="action-title">หยุดพิมพ์ถาวร — ลายราษฎร์ภักดีทุกรุ่น</div><div class="action-text">ยอดขายเป็น 0 ทั้ง 3 รุ่น ตลาดไม่ตอบรับ สั่งเคลียร์สต๊อกด้วย Flash Sale</div></div></div>`;
    } else if(type==='radar') {
        t='เรดาร์สมดุลองค์กร (Corporate Balance)'; d='ตรวจจุดแข็ง-จุดอ่อนทั้ง 5 มิติของบริษัท'; v='72'; statusClass='status-warning';
        condHTML=`
            <div class="action-card s-danger"><div class="action-icon"><i class="ph-fill ph-warning-diamond"></i></div><div><div class="action-title">จุดอ่อนร้ายแรง — ฝ่ายผลิต/คลัง</div><div class="action-text">กราฟฝั่ง Operations ยุบตัว เพราะ Dead Stock จมคลังมูลค่าสูงเกินไป</div></div></div>
            <div class="action-card s-success"><div class="action-icon"><i class="ph-fill ph-shield-check"></i></div><div><div class="action-title">จุดแข็ง — QC และลอจิสติกส์</div><div class="action-text">ชดเชยจุดอ่อนได้ดีมาก ควรให้รางวัลแผนก QC และคลังสินค้า</div></div></div>`;
    }

    // Populate
    document.getElementById('panel-super').innerText = 'DIAGNOSTIC HUB';
    document.getElementById('panel-title').innerText = t;
    document.getElementById('panel-desc').innerText = d;
    document.getElementById('panel-value').innerText = v;
    document.getElementById('panel-target').innerText = target;
    document.getElementById('panel-source').innerText = source;
    document.getElementById('panel-conditions').innerHTML = condHTML;
    document.getElementById('panel-visual-formula').innerHTML = `<span class="formula-var">Score</span> <span class="formula-op">=</span> <span class="formula-var">Actual</span> <span class="formula-op">÷</span> <span class="formula-var">Target</span> <span class="formula-op">×</span> <span class="formula-var">100</span>`;

    const heroCard = document.querySelector('.panel-hero-card');
    heroCard.className = 'panel-hero-card ' + statusClass;
    const sv = parseFloat(v);
    document.getElementById('panel-value').style.color = sv>=80?'var(--stat-success)':sv>=50?'var(--stat-warning)':'var(--stat-danger)';

    const topBar = document.getElementById('modal-status-bar');
    if(topBar) topBar.className = 'modal-status-bar ' + (sv>=80?'bar-success':sv>=50?'bar-warning':'bar-danger');

    document.getElementById('modal-overlay').classList.add('active');
}

function openKpiModal(id) {
    const kpi = AppState.kpis.find(k => k.id == id);
    if(!kpi) return;
    const score = kpiToScore(kpi.name, kpi.value);
    const statusClass = kpi.status==='success'?'status-success':kpi.status==='warning'?'status-warning':'status-danger';

    document.getElementById('panel-super').innerText = 'KPI DIAGNOSTIC — ' + kpi.dimension;
    document.getElementById('panel-title').innerText = (KPI_METADATA[kpi.name]||{}).th || kpi.name;
    document.getElementById('panel-value').innerText = score;
    document.getElementById('panel-desc').innerText = kpi.description;
    document.getElementById('panel-target').innerText = kpi.target;
    document.getElementById('panel-source').innerText = kpi.source;

    document.getElementById('panel-visual-formula').innerHTML = `<span class="formula-var">${kpi.name}</span> <span class="formula-op">=</span> <span class="formula-var">${kpi.displayValue}</span>`;

    const iconMap = { success:'shield-check', warning:'warning-circle', danger:'warning-octagon' };
    const titleMap = { success:'ผลงานยอดเยี่ยม', warning:'เฝ้าระวัง', danger:'วิกฤต — ต้องดำเนินการ' };
    document.getElementById('panel-conditions').innerHTML = `
        <div class="action-card s-${kpi.status}">
            <div class="action-icon"><i class="ph-fill ph-${iconMap[kpi.status]}"></i></div>
            <div>
                <div class="action-title">${titleMap[kpi.status]}</div>
                <div class="action-text">${kpi.snippet}</div>
            </div>
        </div>`;

    const heroCard = document.querySelector('.panel-hero-card');
    heroCard.className = 'panel-hero-card ' + statusClass;
    document.getElementById('panel-value').style.color = kpi.status==='success'?'var(--stat-success)':kpi.status==='warning'?'var(--stat-warning)':'var(--stat-danger)';
    
    const topBar = document.getElementById('modal-status-bar');
    if(topBar) topBar.className = 'modal-status-bar ' + (kpi.status==='success'?'bar-success':kpi.status==='warning'?'bar-warning':'bar-danger');

    document.getElementById('modal-overlay').classList.add('active');
}

function closePanel() {
    document.getElementById('modal-overlay').classList.remove('active');
}

function changeMonth(v) {
    if(v === 'current') v = 'mar';
    AppState.month = v;
    renderDashboard();
}

function handleFileUpload(e) {
    alert('ระบบฐานข้อมูลกำลังประมวลผลไฟล์... (Mockup)');
}

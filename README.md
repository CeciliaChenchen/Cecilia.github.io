# Cecilia.github.io
A Salary Calculator
<!DOCTYPE html>
<html lang="zh">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no, viewport-fit=cover">
  <title>💰 工位工资计 · 港币实时</title>

  <!-- PWA Manifest (内嵌) -->
  <link rel="manifest" href="data:application/manifest+json,{name:'工位工资计',short_name:'工资计',icons:[{src:'icon-512.png',sizes:'512x512',type:'image/png'}],start_url:'.',display:'standalone',background_color:'#1a1e2a',theme_color:'#1a1e2a'}">

  <!-- iOS PWA 专属配置 -->
  <meta name="apple-mobile-web-app-capable" content="yes">
  <meta name="apple-mobile-web-app-status-bar-style" content="black-translucent">
  <meta name="apple-mobile-web-app-title" content="工资计">
  <link rel="apple-touch-icon" href="icon-512.png">

  <!-- 图标备选尺寸（可选） -->
  <link rel="icon" type="image/png" sizes="512x512" href="icon-512.png">

  <!-- SheetJS 用于导出 Excel -->
  <script src="https://cdn.sheetjs.com/xlsx-0.20.2/package/dist/xlsx.full.min.js"></script>

  <style>
    /* 保持原有样式，添加安全区域适配 */
    * {
      margin: 0;
      padding: 0;
      box-sizing: border-box;
      font-family: 'Segoe UI', 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
      user-select: none;
    }

    body {
      min-height: 100vh;
      display: flex;
      align-items: center;
      justify-content: center;
      background: #1a1e2a;
      padding: env(safe-area-inset-top) env(safe-area-inset-right) env(safe-area-inset-bottom) env(safe-area-inset-left);
      padding: 16px;
    }

    /* 主窗口 —— 60% 毛玻璃灰色 */
    .glass-panel {
      width: 520px;
      max-width: 100%;
      background: rgba(60, 70, 90, 0.35);
      backdrop-filter: blur(16px) saturate(180%);
      -webkit-backdrop-filter: blur(16px) saturate(180%);
      border-radius: 36px;
      border: 1px solid rgba(220, 230, 255, 0.2);
      box-shadow: 0 20px 40px rgba(0, 0, 0, 0.4), 0 0 0 1px rgba(255, 255, 255, 0.05) inset;
      padding: 28px 24px;
      color: #f0f4ff;
      transition: all 0.2s ease;
      position: relative;
      overflow: hidden;
    }

    /* 暂停覆盖层 */
    .pause-overlay {
      position: absolute;
      top: 0;
      left: 0;
      right: 0;
      bottom: 0;
      background: rgba(20, 25, 35, 0.65);
      backdrop-filter: blur(6px);
      -webkit-backdrop-filter: blur(6px);
      border-radius: 36px;
      display: flex;
      align-items: center;
      justify-content: center;
      z-index: 10;
      opacity: 0;
      pointer-events: none;
      transition: opacity 0.25s;
      font-size: 2.4rem;
      font-weight: 600;
      letter-spacing: 4px;
      color: #cbd5ff;
      text-shadow: 0 4px 12px #00000040;
    }

    .glass-panel.paused .pause-overlay {
      opacity: 1;
    }

    /* 当前时间 */
    .current-time {
      font-size: 2.6rem;
      font-weight: 500;
      font-variant-numeric: tabular-nums;
      letter-spacing: 3px;
      text-align: center;
      margin-bottom: 16px;
      text-shadow: 0 2px 8px #00000030;
      border-bottom: 1px dashed rgba(255, 255, 255, 0.2);
      padding-bottom: 16px;
    }

    /* 数据卡片网格 */
    .stats-grid {
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 18px 20px;
      margin: 20px 0 24px;
    }

    .stat-item {
      background: rgba(10, 15, 25, 0.3);
      border-radius: 24px;
      padding: 16px 10px;
      backdrop-filter: blur(4px);
      -webkit-backdrop-filter: blur(4px);
      border: 1px solid rgba(255, 255, 255, 0.08);
    }

    .stat-label {
      font-size: 0.8rem;
      text-transform: uppercase;
      letter-spacing: 2px;
      opacity: 0.7;
      margin-bottom: 8px;
    }

    .stat-value {
      font-size: 2.1rem;
      font-weight: 600;
      font-variant-numeric: tabular-nums;
      line-height: 1.2;
      word-break: break-word;
    }

    .stat-unit {
      font-size: 1rem;
      opacity: 0.6;
      margin-left: 4px;
      font-weight: 400;
    }

    /* 发薪日祝福横幅 */
    .salary-banner {
      background: linear-gradient(135deg, #f5b042, #f57c00);
      color: #1a1e2a;
      font-weight: 700;
      text-align: center;
      padding: 12px;
      border-radius: 60px;
      margin-bottom: 20px;
      font-size: 1.5rem;
      letter-spacing: 2px;
      box-shadow: 0 0 20px #ffb34780;
      display: none;
    }

    .salary-banner.show {
      display: block;
    }

    /* 按钮组 */
    .button-group {
      display: flex;
      gap: 12px;
      justify-content: center;
      margin-top: 8px;
      flex-wrap: wrap;
    }

    .btn {
      background: rgba(255, 255, 255, 0.08);
      border: 1px solid rgba(255, 255, 255, 0.15);
      backdrop-filter: blur(8px);
      -webkit-backdrop-filter: blur(8px);
      border-radius: 60px;
      padding: 14px 24px;
      font-size: 1.2rem;
      font-weight: 500;
      color: #f0f4ff;
      cursor: pointer;
      transition: 0.15s;
      flex: 1;
      text-align: center;
      box-shadow: 0 6px 12px #00000020;
      letter-spacing: 1px;
      min-width: 100px;
    }

    .btn:active {
      background: rgba(255, 255, 255, 0.2);
      transform: scale(0.97);
    }

    .btn.primary {
      background: #2b5f8a;
      border-color: #6da5d3;
    }

    .btn.warning {
      background: #8a6e2b;
      border-color: #d3b06d;
    }

    .export-btn {
      position: absolute;
      top: 20px;
      right: 20px;
      background: rgba(255, 255, 255, 0.1);
      border-radius: 30px;
      padding: 8px 16px;
      font-size: 1rem;
      border: 1px solid rgba(255, 255, 255, 0.2);
      color: #f0f4ff;
      cursor: pointer;
      backdrop-filter: blur(8px);
      z-index: 5;
    }

    /* 结算模态框 */
    .modal {
      position: fixed;
      top: 0; left: 0; right: 0; bottom: 0;
      background: rgba(0,0,0,0.6);
      backdrop-filter: blur(8px);
      display: flex;
      align-items: center;
      justify-content: center;
      z-index: 100;
      visibility: hidden;
    }

    .modal.show {
      visibility: visible;
    }

    .modal-card {
      background: #2a3344;
      border-radius: 32px;
      padding: 32px 24px;
      max-width: 400px;
      width: 90%;
      color: #f0f4ff;
      border: 1px solid #5f7a9f;
    }

    .modal-card h2 {
      margin-bottom: 20px;
    }

    .modal-actions {
      display: flex;
      gap: 12px;
      margin-top: 24px;
    }
  </style>
</head>
<body>

<div class="glass-panel" id="appPanel">
  <button class="export-btn" id="exportExcelBtn">📊 导出Excel</button>

  <div class="salary-banner" id="salaryBanner">💰 SALARY COME! 💰</div>

  <div class="current-time" id="currentTimeDisplay">--:--:--</div>

  <div class="stats-grid">
    <div class="stat-item">
      <div class="stat-label">本月工时</div>
      <div class="stat-value" id="monthHours">0.0<span class="stat-unit">h</span></div>
    </div>
    <div class="stat-item">
      <div class="stat-label">本日工时</div>
      <div class="stat-value" id="todayHours">0.0<span class="stat-unit">h</span></div>
    </div>
    <div class="stat-item">
      <div class="stat-label">本月工资</div>
      <div class="stat-value" id="monthSalary">0.00<span class="stat-unit">¥</span></div>
    </div>
    <div class="stat-item">
      <div class="stat-label">本日工资</div>
      <div class="stat-value" id="todaySalary">0.00<span class="stat-unit">¥</span></div>
    </div>
  </div>

  <div class="button-group">
    <button class="btn primary" id="startBtn">开始</button>
    <button class="btn" id="pauseBtn">暂停</button>
    <button class="btn warning" id="offBtn">下班</button>
  </div>

  <div class="pause-overlay">⏸ 暂停中</div>
</div>

<!-- 下班结算模态框 -->
<div class="modal" id="settleModal">
  <div class="modal-card">
    <h2>📋 下班结算</h2>
    <p>本日工时: <strong id="settleHours">0.0</strong> h</p>
    <p>本日收入: <strong id="settleSalary">0.00</strong> ¥</p>
    <p style="margin-top:12px; opacity:0.8;">确认后将保存记录并重置今日计时。</p>
    <div class="modal-actions">
      <button class="btn" id="cancelSettleBtn">取消</button>
      <button class="btn primary" id="confirmSettleBtn">确认下班</button>
    </div>
  </div>
</div>

<script>
  (function(){
    "use strict";

    // ---------- 固定配置 ----------
    const MONTHLY_SALARY_HKD = 18000;          // 固定月薪 18000 港币
    const DEFAULT_EXCHANGE_RATE = 0.88;         // 默认汇率（API失败时使用）
    
    // ---------- 全局状态 ----------
    let exchangeRate = DEFAULT_EXCHANGE_RATE;   // HKD -> CNY
    
    // 计时状态
    let isWorking = false;          // 是否正在计时（开始后、未暂停、未下班）
    let isPaused = false;           // 是否暂停中
    let workStartTime = null;       // 本次上班的时间戳 (Date.now())
    let accumulatedSeconds = 0;     // 今日已累计的工作秒数（不含当前进行中的时段）
    let pauseStartTime = null;      // 暂停开始时间戳
    let totalPauseSecondsToday = 0; // 今日累计暂停秒数
    
    // 累计数据（持久化）
    let monthTotalSeconds = 0;      // 本月累计工时（秒）
    let monthTotalSalary = 0;       // 本月累计工资（人民币）
    
    // 今日日期追踪（用于跨天）
    let currentDateStr = new Date().toLocaleDateString('zh-CN');
    
    // 发薪日标记（是否已触发过发薪）
    let salaryTriggered = false;
    
    // 定时器ID
    let timerInterval = null;
    let clockInterval = null;
    
    // DOM 元素
    const panel = document.getElementById('appPanel');
    const timeDisplay = document.getElementById('currentTimeDisplay');
    const monthHoursEl = document.getElementById('monthHours');
    const todayHoursEl = document.getElementById('todayHours');
    const monthSalaryEl = document.getElementById('monthSalary');
    const todaySalaryEl = document.getElementById('todaySalary');
    const startBtn = document.getElementById('startBtn');
    const pauseBtn = document.getElementById('pauseBtn');
    const offBtn = document.getElementById('offBtn');
    const exportBtn = document.getElementById('exportExcelBtn');
    const salaryBanner = document.getElementById('salaryBanner');
    
    // 模态框
    const modal = document.getElementById('settleModal');
    const settleHours = document.getElementById('settleHours');
    const settleSalary = document.getElementById('settleSalary');
    const cancelSettleBtn = document.getElementById('cancelSettleBtn');
    const confirmSettleBtn = document.getElementById('confirmSettleBtn');
    
    // ---------- 工具函数 ----------
    function formatTime(date) {
      return date.toLocaleTimeString('zh-CN', { hour12: false });
    }
    
    function formatHours(seconds) {
      return (seconds / 3600).toFixed(1);
    }
    
    function formatMoney(amount) {
      return amount.toFixed(2);
    }
    
    // 更新界面显示
    function updateUI() {
      // 当前时间
      const now = new Date();
      timeDisplay.textContent = formatTime(now);
      
      // 计算今日总工时（已累计 + 当前进行中）
      let todaySeconds = accumulatedSeconds;
      if (isWorking && !isPaused && workStartTime) {
        todaySeconds += (Date.now() - workStartTime) / 1000;
      }
      
      const todayHours = todaySeconds / 3600;
      const monthHours = monthTotalSeconds / 3600;
      
      // 实时工资计算
      const hourlyRateHKD = MONTHLY_SALARY_HKD / 174; // 按174小时/月换算
      const hourlyRateCNY = hourlyRateHKD * exchangeRate;
      const secondRate = hourlyRateCNY / 3600;
      
      const todaySalary = todaySeconds * secondRate;
      const monthSalary = monthTotalSalary + todaySalary;
      
      // 发薪日特殊处理：如果今日是发薪日且已触发，显示固定18000 HKD换算值
      let displayMonthSalary = monthSalary;
      if (salaryTriggered && isPayday(new Date())) {
        displayMonthSalary = MONTHLY_SALARY_HKD * exchangeRate;
      }
      
      monthHoursEl.textContent = formatHours(monthTotalSeconds + todaySeconds);
      todayHoursEl.textContent = formatHours(todaySeconds);
      monthSalaryEl.textContent = formatMoney(displayMonthSalary);
      todaySalaryEl.textContent = formatMoney(todaySalary);
      
      // 发薪日横幅
      if (salaryTriggered && isPayday(new Date())) {
        salaryBanner.classList.add('show');
      } else {
        salaryBanner.classList.remove('show');
      }
      
      // 暂停样式
      if (isPaused) {
        panel.classList.add('paused');
        pauseBtn.textContent = '继续';
      } else {
        panel.classList.remove('paused');
        pauseBtn.textContent = '暂停';
      }
      
      // 按钮状态
      startBtn.disabled = isWorking;
      pauseBtn.disabled = !isWorking;
      offBtn.disabled = !isWorking;
    }
    
    // 计时器心跳（每秒更新UI）
    function tick() {
      updateUI();
    }
    
    // 时钟更新（每秒刷新当前时间）
    function updateClock() {
      timeDisplay.textContent = formatTime(new Date());
    }
    
    // ---------- 汇率获取 ----------
    async function fetchExchangeRate() {
      try {
        const response = await fetch('https://api.frankfurter.app/latest?from=HKD&to=CNY');
        const data = await response.json();
        if (data.rates && data.rates.CNY) {
          exchangeRate = data.rates.CNY;
          console.log(`汇率更新: 1 HKD = ${exchangeRate} CNY`);
        }
      } catch (e) {
        console.warn('汇率获取失败，使用默认值', e);
        exchangeRate = DEFAULT_EXCHANGE_RATE;
      }
      // 汇率更新后刷新界面
      updateUI();
    }
    
    // ---------- 判断是否为发薪日（倒数第二个工作日，仅排除周六日） ----------
    function isPayday(date) {
      const year = date.getFullYear();
      const month = date.getMonth();
      // 获取当月最后一天
      const lastDay = new Date(year, month + 1, 0);
      let day = lastDay.getDate();
      let count = 0;
      let payDate = null;
      
      // 从最后一天往前数工作日（排除周六0和周日6）
      while (count < 2) {
        const d = new Date(year, month, day);
        const dayOfWeek = d.getDay();
        if (dayOfWeek !== 0 && dayOfWeek !== 6) { // 工作日
          count++;
          if (count === 2) payDate = d;
        }
        day--;
      }
      
      return payDate && date.toDateString() === payDate.toDateString();
    }
    
    // 检查并触发发薪日逻辑
    function checkAndTriggerPayday() {
      const today = new Date();
      if (!salaryTriggered && isPayday(today)) {
        // 触发发薪日
        salaryTriggered = true;
        // 本月工资显示强制为月薪
        // 不清零本月工时（按需求继续累计）
        // 写入一条发薪记录到Excel（在导出时处理，或存储到localStorage）
        const record = {
          date: today.toLocaleDateString('zh-CN'),
          startTime: '发薪日',
          endTime: '—',
          workHours: 0,
          income: MONTHLY_SALARY_HKD * exchangeRate,
          pauseMinutes: 0,
          note: 'SALARY COME!'
        };
        saveRecordToLocal(record);
        updateUI();
      }
    }
    
    // ---------- 本地存储 ----------
    const STORAGE_KEY = 'salary_tracker_pwa';
    
    function loadState() {
      const saved = localStorage.getItem(STORAGE_KEY);
      if (!saved) return;
      
      try {
        const data = JSON.parse(saved);
        monthTotalSeconds = data.monthTotalSeconds || 0;
        monthTotalSalary = data.monthTotalSalary || 0;
        totalPauseSecondsToday = data.totalPauseSecondsToday || 0;
        accumulatedSeconds = data.accumulatedSeconds || 0;
        
        // 跨日检查
        const savedDate = data.date;
        const todayDate = new Date().toLocaleDateString('zh-CN');
        if (savedDate !== todayDate) {
          // 跨天：自动结算昨日（如果当时正在工作中）
          if (data.isWorking && data.workStartTime) {
            // 模拟昨日下班结算
            const endTime = new Date(data.workStartTime);
            endTime.setHours(23,59,59); // 简化：算到当天结束
            // 实际应用中更严谨的跨天结算可在此处理
          }
          // 重置今日数据
          accumulatedSeconds = 0;
          totalPauseSecondsToday = 0;
          isWorking = false;
          isPaused = false;
          workStartTime = null;
        } else {
          // 同一天，恢复状态
          if (data.isWorking) {
            // 注意：workStartTime 需要重建时间戳，使用保存的起始时间点
            // 但为了简单，我们只恢复累计秒数，不自动开始计时（需要用户手动开始）
            // 根据之前需求：同自然日打开恢复上次计时状态（但需手动点击开始）
            // 我们恢复 accumulatedSeconds 即可
          }
        }
        
        salaryTriggered = data.salaryTriggered || false;
        
        // 汇率稍后拉取
      } catch (e) {
        console.error('加载状态失败', e);
      }
    }
    
    function saveState() {
      const state = {
        monthTotalSeconds,
        monthTotalSalary,
        accumulatedSeconds,
        totalPauseSecondsToday,
        isWorking,
        isPaused,
        workStartTime: workStartTime ? workStartTime : null,
        date: new Date().toLocaleDateString('zh-CN'),
        salaryTriggered
      };
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    }
    
    // 保存一条记录（用于发薪日记录或导出）
    function saveRecordToLocal(record) {
      let records = [];
      const savedRecords = localStorage.getItem('salary_records');
      if (savedRecords) {
        try { records = JSON.parse(savedRecords); } catch(e) {}
      }
      records.push(record);
      localStorage.setItem('salary_records', JSON.stringify(records));
    }
    
    // 保存每日工作记录
    function saveDailyRecord(endTime, workSeconds, income) {
      const today = new Date();
      const record = {
        date: today.toLocaleDateString('zh-CN'),
        startTime: workStartTime ? new Date(workStartTime).toLocaleTimeString('zh-CN') : '—',
        endTime: endTime.toLocaleTimeString('zh-CN'),
        workHours: workSeconds / 3600,
        income: income,
        pauseMinutes: totalPauseSecondsToday / 60,
        note: ''
      };
      saveRecordToLocal(record);
    }
    
    // ---------- 核心操作 ----------
    function startWorking() {
      if (isWorking) return;
      
      const now = Date.now();
      workStartTime = now;
      isWorking = true;
      isPaused = false;
      
      // 检查发薪日
      checkAndTriggerPayday();
      
      saveState();
      updateUI();
      
      // 启动计时器
      if (timerInterval) clearInterval(timerInterval);
      timerInterval = setInterval(tick, 1000);
    }
    
    function togglePause() {
      if (!isWorking) return;
      
      const now = Date.now();
      if (isPaused) {
        // 继续
        workStartTime = now;
        isPaused = false;
        pauseBtn.textContent = '暂停';
      } else {
        // 暂停
        if (workStartTime) {
          accumulatedSeconds += (now - workStartTime) / 1000;
        }
        workStartTime = null;
        isPaused = true;
        pauseStartTime = now;
        pauseBtn.textContent = '继续';
      }
      saveState();
      updateUI();
    }
    
    function offWork() {
      if (!isWorking) return;
      
      // 计算最终数据
      const now = Date.now();
      let finalWorkSeconds = accumulatedSeconds;
      if (!isPaused && workStartTime) {
        finalWorkSeconds += (now - workStartTime) / 1000;
      }
      
      const hourlyRateHKD = MONTHLY_SALARY_HKD / 174;
      const hourlyRateCNY = hourlyRateHKD * exchangeRate;
      const secondRate = hourlyRateCNY / 3600;
      const todayIncome = finalWorkSeconds * secondRate;
      
      // 显示结算模态框
      settleHours.textContent = formatHours(finalWorkSeconds);
      settleSalary.textContent = formatMoney(todayIncome);
      modal.classList.add('show');
      
      // 暂存结算数据
      window._pendingSettle = { finalWorkSeconds, todayIncome };
    }
    
    function confirmOffWork() {
      const { finalWorkSeconds, todayIncome } = window._pendingSettle || {};
      if (!window._pendingSettle) return;
      
      // 更新本月累计
      monthTotalSeconds += finalWorkSeconds;
      monthTotalSalary += todayIncome;
      
      // 保存记录
      saveDailyRecord(new Date(), finalWorkSeconds, todayIncome);
      
      // 重置今日状态
      isWorking = false;
      isPaused = false;
      workStartTime = null;
      accumulatedSeconds = 0;
      totalPauseSecondsToday = 0;
      
      if (timerInterval) clearInterval(timerInterval);
      timerInterval = null;
      
      saveState();
      updateUI();
      
      modal.classList.remove('show');
      window._pendingSettle = null;
    }
    
    // ---------- Excel 导出 ----------
    function exportToExcel() {
      const saved = localStorage.getItem('salary_records');
      if (!saved) {
        alert('暂无记录可导出');
        return;
      }
      try {
        const records = JSON.parse(saved);
        const ws = XLSX.utils.json_to_sheet(records);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, '工资记录');
        XLSX.writeFile(wb, `工资记录_${new Date().toISOString().slice(0,10)}.xlsx`);
      } catch (e) {
        alert('导出失败');
      }
    }
    
    // ---------- 初始化 ----------
    async function init() {
      loadState();
      await fetchExchangeRate();
      
      // 启动时钟
      updateClock();
      clockInterval = setInterval(updateClock, 1000);
      
      // 绑定事件
      startBtn.addEventListener('click', startWorking);
      pauseBtn.addEventListener('click', togglePause);
      offBtn.addEventListener('click', offWork);
      exportBtn.addEventListener('click', exportToExcel);
      
      cancelSettleBtn.addEventListener('click', () => {
        modal.classList.remove('show');
        window._pendingSettle = null;
      });
      confirmSettleBtn.addEventListener('click', confirmOffWork);
      
      // 检查发薪日
      checkAndTriggerPayday();
      
      updateUI();
    }
    
    init();
    
    // 注册 Service Worker 实现离线基础缓存
    if ('serviceWorker' in navigator) {
      window.addEventListener('load', () => {
        navigator.serviceWorker.register('/sw.js').catch(() => {});
      });
    }
  })();
</script>
<!-- 独立的 Service Worker 文件内容将通过内联 Blob 方式创建，避免额外文件 -->
<script>
  (function() {
    if ('serviceWorker' in navigator) {
      const swContent = `
        const CACHE_NAME = 'salary-pwa-v1';
        const urlsToCache = ['./', 'icon-512.png'];
        self.addEventListener('install', event => {
          event.waitUntil(caches.open(CACHE_NAME).then(cache => cache.addAll(urlsToCache)));
        });
        self.addEventListener('fetch', event => {
          event.respondWith(
            caches.match(event.request).then(resp => resp || fetch(event.request))
          );
        });
      `;
      const blob = new Blob([swContent], { type: 'application/javascript' });
      const swUrl = URL.createObjectURL(blob);
      navigator.serviceWorker.register(swUrl);
    }
  })();
</script>

</body>
</html>

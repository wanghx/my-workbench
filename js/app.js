const { createApp, ref, reactive, computed, onMounted, nextTick } = Vue;

// ========== IndexedDB Helpers ==========
const DB_NAME = 'DataAnalysisDB';
const DB_VERSION = 1;
const STORE_NAME = 'cache';

function openDB() {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = (e) => {
      e.target.result.createObjectStore(STORE_NAME);
    };
    req.onsuccess = (e) => resolve(e.target.result);
    req.onerror = (e) => reject(e.target.error);
  });
}

function dbGet(key) {
  return openDB().then(db => new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, 'readonly');
    const req = tx.objectStore(STORE_NAME).get(key);
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  }));
}

function dbPut(key, value) {
  return openDB().then(db => new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, 'readwrite');
    const req = tx.objectStore(STORE_NAME).put(value, key);
    req.onsuccess = () => resolve();
    req.onerror = () => reject(req.error);
  }));
}

function dbDelete(key) {
  return openDB().then(db => new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, 'readwrite');
    const req = tx.objectStore(STORE_NAME).delete(key);
    req.onsuccess = () => resolve();
    req.onerror = () => reject(req.error);
  }));
}

// ========== App ==========
createApp({
  setup() {
    const activeMenu = ref('analysis');
    const isDragOver = ref(false);
    const uploadedFiles = ref([]);
    const loading = ref(false);
    const analyzed = ref(false);
    const cacheInfo = ref('');

    let rawData = [];
    let filteredData = [];

    const filters = reactive({ dateRange: 'all', role: 'all', module: 'all', shop: '' });

    // Chart refs
    const weekTrendChart = ref(null);
    let trendChartInstance = null;

    // ========== File Handling ==========
    function handleFileSelect(e) {
      Array.from(e.target.files).forEach(readFile);
      e.target.value = '';
    }

    function handleDrop(e) {
      isDragOver.value = false;
      Array.from(e.dataTransfer.files).forEach(readFile);
    }

    function readFile(file) {
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const wb = XLSX.read(e.target.result, { type: 'array' });
          const data = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: '' });
          uploadedFiles.value.push({ name: file.name, data, rows: data.length });
        } catch (err) {
          alert('文件解析失败: ' + file.name);
        }
      };
      reader.readAsArrayBuffer(file);
    }

    function removeFile(i) { uploadedFiles.value.splice(i, 1); }

    function clearAll() {
      uploadedFiles.value = [];
      rawData = [];
      analyzed.value = false;
      cacheInfo.value = '';
      if (trendChartInstance) { trendChartInstance.dispose(); trendChartInstance = null; }
      dbDelete('lastAnalysis').catch(() => {});
    }

    // ========== Analysis Trigger ==========
    function analyzeData() {
      if (!uploadedFiles.value.length) return;
      loading.value = true;
      rawData = uploadedFiles.value.flatMap(f => f.data);
      setTimeout(() => {
        applyFilters();
        loading.value = false;
        analyzed.value = true;
        // Persist to IndexedDB
        const cacheData = {
          rawData,
          uploadedFiles: uploadedFiles.value.map(f => ({ name: f.name, rows: f.rows })),
          timestamp: new Date().toISOString(),
        };
        dbPut('lastAnalysis', cacheData).catch(() => {});
      }, 100);
    }

    function applyFilters() {
      filteredData = rawData.filter(r => {
        if (filters.dateRange !== 'all' && String(r.date_str || r.ds || '') !== filters.dateRange) return false;
        if (filters.role !== 'all' && String(r.role_name || '') !== filters.role) return false;
        if (filters.module !== 'all' && String(r.module || '') !== filters.module) return false;
        if (filters.shop && !String(r.shop_name || '').includes(filters.shop)) return false;
        return true;
      });
      computeStats();
      computeAnalysis1();
      computeAnalysis2();
      computeAnalysis3();
      computeWeekTrend();
      generateSuggestions();
    }

    function resetFilters() {
      filters.dateRange = 'all';
      filters.role = 'all';
      filters.module = 'all';
      filters.shop = '';
      applyFilters();
    }

    // ========== Filter Options ==========
    const dateOptions = computed(() => {
      const s = new Set();
      rawData.forEach(r => {
        if (r.date_str) s.add(String(r.date_str));
        else if (r.ds) s.add(String(r.ds));
      });
      return Array.from(s).sort();
    });

    const roleOptions = computed(() => {
      const s = new Set();
      rawData.forEach(r => { if (r.role_name) s.add(String(r.role_name)); });
      return Array.from(s).sort();
    });

    const moduleOptions = computed(() => {
      const s = new Set();
      rawData.forEach(r => { if (r.module) s.add(String(r.module)); });
      return Array.from(s).sort();
    });

    // ========== Stats ==========
    const stats = reactive({ totalRows: 0, totalUV: 0, activeShops: 0, dateRange: '-', lastDate: '-' });

    function computeStats() {
      const d = filteredData;
      stats.totalRows = d.length;
      stats.totalUV = new Set(d.map(r => r.iid).filter(Boolean)).size;
      stats.activeShops = new Set(d.map(r => r.shop_name).filter(Boolean)).size;
      const dates = d.map(r => r.date_str || r.ds || '').filter(Boolean).sort();
      if (dates.length) {
        stats.dateRange = dates[0] + ' ~ ' + dates[dates.length - 1];
        stats.lastDate = dates[dates.length - 1];
      } else {
        stats.dateRange = '-';
        stats.lastDate = '-';
      }
    }

    // ========== Helper ==========
    function getUserIds(arr) {
      return new Set(arr.map(r => r.iid).filter(Boolean));
    }

    function getWeekStart(dateStr) {
      const d = new Date(dateStr);
      const day = d.getDay();
      const diff = day === 0 ? 6 : day - 1;
      d.setDate(d.getDate() - diff);
      return d.toISOString().slice(0, 10);
    }

    function getNextWeekStart(weekStart) {
      const d = new Date(weekStart);
      d.setDate(d.getDate() + 7);
      return d.toISOString().slice(0, 10);
    }

    function formatNumber(n) {
      if (n >= 10000) return (n / 10000).toFixed(1) + '万';
      return n.toLocaleString('zh-CN');
    }

    function formatTime(ts) {
      if (!ts) return '';
      const d = new Date(ts);
      return d.toLocaleString('zh-CN', { month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit' });
    }

    // ========== Analysis 1: 话术助理 → 各操作模块 ==========
    const analysis1 = reactive({ rows: [] });

    function computeAnalysis1() {
      const data = filteredData;
      const ROLE_ORDER = ['销售', '老板', '销售经理', '基础角色', '评估师', '评估师经理', '客服', '财务'];

      const byRole = {};
      data.forEach(r => {
        const role = r.role_name || '未设置';
        if (!byRole[role]) byRole[role] = [];
        byRole[role].push(r);
      });

      const allRoles = [...new Set([...ROLE_ORDER, ...Object.keys(byRole)])].filter(r => byRole[r]);

      function calcRow(rows) {
        const homeUsers = getUserIds(rows.filter(r => r.module === '首页'));
        const totalHome = homeUsers.size;

        const vehicleUsers = getUserIds(rows.filter(r =>
          r.module === '首页' && (
            String(r.track_name || '').includes('车辆') ||
            String(r.typeid || '') === 'SCRIPT_HOME_VEHICLE_SCRIPT' ||
            String(r.typeid || '') === 'SCRIPT_HOME_VEHICLE'
          )
        ));

        const recordingUsers = getUserIds(rows.filter(r =>
          r.module === '录音分析' ||
          String(r.track_name || '').includes('录音分析') ||
          String(r.typeid || '') === 'SCRIPT_HOME_REC_GANALYSIS'
        ));

        const scriptCardUsers = getUserIds(rows.filter(r =>
          String(r.track_name || '').includes('话术卡片') ||
          String(r.typeid || '') === 'SCRIPT_HOME_SCRIPT_CARD'
        ));

        const wechatUsers = getUserIds(rows.filter(r =>
          r.module === '微信分析' ||
          String(r.track_name || '').includes('微信分析') ||
          String(r.typeid || '') === 'SCRIPT_HOME_WECHATA_NALYSIS'
        ));

        function pct(count) {
          return totalHome ? ((count / totalHome) * 100).toFixed(2) : '0.00';
        }

        return {
          homeUsers: totalHome,
          vehicleUsers: vehicleUsers.size, vehiclePct: pct(vehicleUsers.size),
          recordingUsers: recordingUsers.size, recordingPct: pct(recordingUsers.size),
          scriptCardUsers: scriptCardUsers.size, scriptCardPct: pct(scriptCardUsers.size),
          wechatUsers: wechatUsers.size, wechatPct: pct(wechatUsers.size),
        };
      }

      const rows = allRoles.map(role => ({ role, ...calcRow(byRole[role] || []) }));
      rows.push({ role: '合计', ...calcRow(data) });
      analysis1.rows = rows;
    }

    // ========== Analysis 2: AI跟进 → 具体操作 ==========
    const analysis2 = reactive({ rows: [] });

    function computeAnalysis2() {
      const data = filteredData;
      const ROLE_ORDER = ['基础角色', '客服', '老板', '评估师', '评估师经理', '财务', '销售', '销售经理'];

      const byRole = {};
      data.forEach(r => {
        const role = r.role_name || '未设置';
        if (!byRole[role]) byRole[role] = [];
        byRole[role].push(r);
      });

      const allRoles = [...new Set([...ROLE_ORDER, ...Object.keys(byRole)])].filter(r => byRole[r]);

      function calcRow(rows) {
        const exposedUsers = getUserIds(rows.filter(r =>
          String(r.track_name || '').includes('AI跟进-曝光') ||
          String(r.typeid || '').includes('AI_TRACK_POPUP_EXPOSE') ||
          String(r.typeid || '').includes('AI_ANALYSIS_POPUP_EXPOSE')
        ));
        const exposedCount = exposedUsers.size;

        const startRecordUsers = getUserIds(rows.filter(r =>
          String(r.track_name || '').includes('按住开始录音') ||
          String(r.typeid || '') === 'SCRIPT_RECORDING_START' ||
          String(r.typeid || '') === 'XDFC_APP_CUSTOMER_AI_TRACK_POPUP_RECORD_START'
        ));

        const uploadRecordUsers = getUserIds(rows.filter(r =>
          String(r.track_name || '').includes('上传录音文件') ||
          String(r.typeid || '') === 'SCRIPT_RECORDING_UPLOAD' ||
          String(r.typeid || '') === 'XDFC_APP_CUSTOMER_AI_TRACK_POPUP_RECORD_UPLOAD'
        ));

        const uploadWxUsers = getUserIds(rows.filter(r =>
          String(r.track_name || '').includes('上传微信截图') ||
          String(r.typeid || '') === 'XDFC_APP_CUSTOMER_AI_TRACK_POPUP_WX_SCREEN_UPLOAD'
        ));

        function pct(count) {
          return exposedCount ? ((count / exposedCount) * 100).toFixed(2) : '0.00';
        }

        return {
          exposedUsers: exposedCount,
          startRecordUsers: startRecordUsers.size, startRecordPct: pct(startRecordUsers.size),
          uploadRecordUsers: uploadRecordUsers.size, uploadRecordPct: pct(uploadRecordUsers.size),
          uploadWxUsers: uploadWxUsers.size, uploadWxPct: pct(uploadWxUsers.size),
        };
      }

      const rows = allRoles.map(role => ({ role, ...calcRow(byRole[role] || []) }));
      rows.push({ role: '合计', ...calcRow(data) });
      analysis2.rows = rows;
    }

    // ========== Analysis 3: 截止日留存分析 ==========
    const analysis3 = reactive({ rows: [], total: null });

    function computeAnalysis3() {
      const data = filteredData;
      if (!data.length) { analysis3.rows = []; analysis3.total = null; return; }

      const allDates = data.map(r => r.date_str || r.ds || '').filter(Boolean);
      const weekStarts = new Set();
      allDates.forEach(d => weekStarts.add(getWeekStart(d)));
      const sortedWeeks = Array.from(weekStarts).sort();
      const lastDate = allDates.sort().pop();

      const cutoffWeekStart = sortedWeeks[sortedWeeks.length - 1] || lastDate;
      const cutoffWeekEnd = getNextWeekStart(cutoffWeekStart);

      const MODULES = [
        { name: '按住开始录音', match: r => String(r.track_name || '').includes('按住开始录音') || String(r.typeid || '') === 'SCRIPT_RECORDING_START' },
        { name: '上传录音文件', match: r => String(r.track_name || '').includes('上传录音文件') || String(r.typeid || '') === 'SCRIPT_RECORDING_UPLOAD' },
        { name: '上传微信截图', match: r => String(r.track_name || '').includes('上传微信截图') || String(r.typeid || '').includes('WX_SCREEN_UPLOAD') },
        { name: '车辆话术/车辆', match: r => String(r.track_name || '').includes('车辆') || String(r.typeid || '').includes('VEHICLE') },
        { name: '录音分析', match: r => r.module === '录音分析' || String(r.track_name || '').includes('录音分析') || String(r.typeid || '').includes('REC_GANALYSIS') },
        { name: '话术卡片', match: r => String(r.track_name || '').includes('话术卡片') || String(r.typeid || '') === 'SCRIPT_HOME_SCRIPT_CARD' },
        { name: '微信分析', match: r => r.module === '微信分析' || String(r.track_name || '').includes('微信分析') || String(r.typeid || '').includes('WECHATA_NALYSIS') },
      ];

      analysis3.rows = MODULES.map(m => {
        const matched = data.filter(m.match);
        const totalUsers = getUserIds(matched).size;
        const cutoffWeekUserIds = new Set(
          matched.filter(r => {
            const d = String(r.date_str || r.ds || '');
            return d >= cutoffWeekStart && d < cutoffWeekEnd;
          }).map(r => r.iid).filter(Boolean)
        );
        const activeUsers = cutoffWeekUserIds.size;

        return {
          module: m.name,
          totalUsers,
          activeUsers,
          retentionRate: totalUsers ? ((activeUsers / totalUsers) * 100).toFixed(2) : '0.00',
        };
      });

      // 合计：7个模块涉及的所有用户去重
      const allModuleUsers = new Set();
      analysis3.rows.forEach(r => {
        const m = MODULES.find(m => m.name === r.module);
        if (m) {
          data.filter(m.match).forEach(row => {
            if (row.iid) allModuleUsers.add(row.iid);
          });
        }
      });
      const cutoffAll = new Set();
      MODULES.forEach(m => {
        data.filter(m.match).filter(r => {
          const d = String(r.date_str || r.ds || '');
          return d >= cutoffWeekStart && d < cutoffWeekEnd;
        }).forEach(r => { if (r.iid) cutoffAll.add(r.iid); });
      });

      analysis3.total = {
        totalUsers: allModuleUsers.size,
        activeUsers: cutoffAll.size,
        retentionRate: allModuleUsers.size ? ((cutoffAll.size / allModuleUsers.size) * 100).toFixed(2) : '0.00',
      };
    }

    // ========== AI Suggestions ==========
    const suggestions = ref([]);

    function generateSuggestions() {
      const list = [];
      const a1 = analysis1.rows;
      const a2 = analysis2.rows;
      const a3 = analysis3.rows;

      const total = a1.find(r => r.role === '合计');
      if (!total) return [];

      if (parseFloat(total.vehiclePct) < 60) {
        list.push({
          priority: 1,
          title: '首页到车辆话术的转化偏低，建议优先优化',
          desc: `当前首页用户仅 ${total.vehiclePct}% 进入车辆话术模块，作为核心功能，转化提升空间大。建议排查首页入口可见性、车辆话术引导文案及操作路径。`,
          data: `首页用户 ${total.homeUsers} 人 → 车辆话术 ${total.vehicleUsers} 人 (${total.vehiclePct}%)`,
        });
      } else {
        list.push({
          priority: 3,
          title: '首页到车辆话术转化良好，可继续深耕',
          desc: `当前 ${total.vehiclePct}% 的首页用户进入了车辆话术，属于健康水平。建议关注该路径下的细分行为，挖掘更多优化空间。`,
          data: `首页用户 ${total.homeUsers} 人 → 车辆话术 ${total.vehicleUsers} 人 (${total.vehiclePct}%)`,
        });
      }

      if (parseFloat(total.recordingPct) < 5) {
        list.push({
          priority: 1,
          title: '录音分析功能使用率极低，需重点关注',
          desc: `仅 ${total.recordingPct}% 的首页用户使用了录音分析，可能存在入口不显眼、功能认知不足或使用门槛高等问题。建议加强引导和推广。`,
          data: `首页用户 ${total.homeUsers} 人 → 录音分析 ${total.recordingUsers} 人 (${total.recordingPct}%)`,
        });
      } else {
        list.push({
          priority: 3,
          title: '录音分析功能有一定使用基础',
          desc: `${total.recordingPct}% 的用户使用了录音分析，建议结合用户反馈持续优化体验。`,
          data: `首页用户 ${total.homeUsers} 人 → 录音分析 ${total.recordingUsers} 人 (${total.recordingPct}%)`,
        });
      }

      if (a2.length > 0) {
        const a2Total = a2.find(r => r.role === '合计');
        if (a2Total) {
          const startPct = parseFloat(a2Total.startRecordPct);
          if (startPct < 20) {
            list.push({
              priority: 1,
              title: 'AI跟进曝光到实际操作转化率偏低',
              desc: `AI跟进功能曝光后，仅 ${startPct}% 的用户按住开始录音，${a2Total.uploadRecordPct}% 上传录音文件。说明 AI 跟进的实际使用意愿不足，建议优化曝光时机和引导流程。`,
              data: `曝光 ${a2Total.exposedUsers} 人 → 录音 ${a2Total.startRecordUsers} 人 (${a2Total.startRecordPct}%) / 上传录音 ${a2Total.uploadRecordUsers} 人 (${a2Total.uploadRecordPct}%)`,
            });
          }
        }
      }

      const lowRetention = a3.filter(r => parseFloat(r.retentionRate) < 15);
      if (lowRetention.length > 0) {
        const worst = lowRetention.reduce((a, b) => parseFloat(a.retentionRate) < parseFloat(b.retentionRate) ? a : b);
        list.push({
          priority: 2,
          title: `${lowRetention.length} 个功能模块周留存率低于 15%，存在流失风险`,
          desc: `其中「${worst.module}」留存率最低，仅 ${worst.retentionRate}%。建议分析这些功能的用户流失原因，考虑功能优化、用户教育或激励策略。`,
          data: lowRetention.map(r => `${r.module} ${r.retentionRate}%`).join('  |  '),
        });
      }

      const salesRole = a1.find(r => r.role === '销售');
      const bossRole = a1.find(r => r.role === '老板');
      if (salesRole && bossRole) {
        const salesConv = parseFloat(salesRole.vehiclePct);
        const bossConv = parseFloat(bossRole.vehiclePct);
        if (Math.abs(salesConv - bossConv) > 10) {
          const higher = salesConv > bossConv ? '销售' : '老板';
          list.push({
            priority: 2,
            title: `不同角色功能使用存在明显差异，建议差异化运营`,
            desc: `「${higher}」角色到车辆话术的转化率(${salesConv > bossConv ? salesRole.vehiclePct : bossRole.vehiclePct}%)显著高于另一角色，说明不同角色对功能的需求不同。建议针对不同角色制定差异化的引导策略。`,
            data: `销售转化 ${salesRole.vehiclePct}% vs 老板转化 ${bossRole.vehiclePct}%`,
          });
        }
      }

      const highRetention = a3.filter(r => parseFloat(r.retentionRate) >= 15);
      if (highRetention.length > 0) {
        const best = highRetention.reduce((a, b) => parseFloat(a.retentionRate) > parseFloat(b.retentionRate) ? a : b);
        list.push({
          priority: 3,
          title: `「${best.module}」功能留存表现最优，可作为核心功能打造`,
          desc: `该功能周留存率达 ${best.retentionRate}%，用户粘性较好。建议围绕此功能做更深度的场景挖掘和体验升级，形成产品的核心竞争力。`,
          data: `${best.module} 留存率 ${best.retentionRate}%（历史 ${best.totalUsers} 人，当周活跃 ${best.activeUsers} 人）`,
        });
      }

      if (parseFloat(total.scriptCardPct) < 25) {
        list.push({
          priority: 2,
          title: '话术卡片功能渗透率可进一步提升',
          desc: `当前仅 ${total.scriptCardPct}% 的首页用户使用了话术卡片，建议优化首页推荐话术的展示形式和推荐质量，提升用户点击意愿。`,
          data: `首页用户 ${total.homeUsers} 人 → 话术卡片 ${total.scriptCardUsers} 人 (${total.scriptCardPct}%)`,
        });
      }

      if (parseFloat(total.wechatPct) < 10) {
        list.push({
          priority: 2,
          title: '微信分析功能使用率较低，建议加强推广',
          desc: `仅 ${total.wechatPct}% 的用户使用了微信分析功能。作为重要的客户跟进工具，建议通过新手引导、场景提示等方式提升功能曝光和使用。`,
          data: `首页用户 ${total.homeUsers} 人 → 微信分析 ${total.wechatUsers} 人 (${total.wechatPct}%)`,
        });
      }

      list.sort((a, b) => a.priority - b.priority);
      suggestions.value = list.slice(0, 8);
    }

    // ========== Analysis 4: 周活跃趋势 ==========
    const weekLabels = ref([]);
    const weekTrendData = ref([]);
    const weekTrendTotal = ref([]);

    function computeWeekTrend() {
      const data = filteredData;
      if (!data.length) { weekLabels.value = []; weekTrendData.value = []; weekTrendTotal.value = []; return; }

      // Get all weeks present in data
      const weekStarts = new Set();
      data.forEach(r => {
        const d = String(r.date_str || r.ds || '');
        if (d) weekStarts.add(getWeekStart(d));
      });
      const weeks = Array.from(weekStarts).sort();

      weekLabels.value = weeks.map(w => {
        const end = getNextWeekStart(w);
        return `${w.slice(5)}~${end.slice(5)}`;
      });

      const MODULES = [
        { name: '按住开始录音', match: r => String(r.track_name || '').includes('按住开始录音') || String(r.typeid || '') === 'SCRIPT_RECORDING_START' },
        { name: '上传录音文件', match: r => String(r.track_name || '').includes('上传录音文件') || String(r.typeid || '') === 'SCRIPT_RECORDING_UPLOAD' },
        { name: '上传微信截图', match: r => String(r.track_name || '').includes('上传微信截图') || String(r.typeid || '').includes('WX_SCREEN_UPLOAD') },
        { name: '车辆话术/车辆', match: r => String(r.track_name || '').includes('车辆') || String(r.typeid || '').includes('VEHICLE') },
        { name: '录音分析', match: r => r.module === '录音分析' || String(r.track_name || '').includes('录音分析') || String(r.typeid || '').includes('REC_GANALYSIS') },
        { name: '话术卡片', match: r => String(r.track_name || '').includes('话术卡片') || String(r.typeid || '') === 'SCRIPT_HOME_SCRIPT_CARD' },
        { name: '微信分析', match: r => r.module === '微信分析' || String(r.track_name || '').includes('微信分析') || String(r.typeid || '').includes('WECHATA_NALYSIS') },
      ];

      // For each module, count unique users per week (dedup by iid)
      const trendData = MODULES.map(m => {
        const matched = data.filter(m.match);
        const weeksCount = weeks.map(ws => {
          const weekEnd = getNextWeekStart(ws);
          const userIds = new Set(
            matched.filter(r => {
              const d = String(r.date_str || r.ds || '');
              return d >= ws && d < weekEnd;
            }).map(r => r.iid).filter(Boolean)
          );
          return userIds.size;
        });

        return { module: m.name, weeksCount };
      });

      // 合计：各模块用户并集（去重）
      const totalWeeks = weeks.map(ws => {
        const weekEnd = getNextWeekStart(ws);
        const allUserIds = new Set();
        MODULES.forEach(m => {
          data.filter(m.match).filter(r => {
            const d = String(r.date_str || r.ds || '');
            return d >= ws && d < weekEnd;
          }).forEach(r => { if (r.iid) allUserIds.add(r.iid); });
        });
        return allUserIds.size;
      });

      weekTrendData.value = trendData;
      weekTrendTotal.value = totalWeeks;

      setTimeout(() => {
        renderWeekTrendChart(weeks, trendData);
      }, 200);
    }

    const COLORS = ['#3b82f6', '#f59e0b', '#10b981', '#ef4444', '#8b5cf6', '#06b6d4', '#ec4899'];

    function renderWeekTrendChart(weeks, trendData) {
      const el = weekTrendChart.value;
      if (!el) { console.warn('分析四图表容器未找到'); return; }
      if (trendChartInstance) trendChartInstance.dispose();
      trendChartInstance = echarts.init(el);

      const labels = weeks.map(w => w.slice(5)); // MM-DD

      const series = trendData.map((d, i) => ({
        name: d.module,
        type: 'line',
        data: d.weeksCount,
        smooth: true,
        symbol: 'circle',
        symbolSize: 6,
        lineStyle: { width: 2.5, color: COLORS[i % COLORS.length] },
        itemStyle: { color: COLORS[i % COLORS.length] },
      }));

      trendChartInstance.setOption({
        tooltip: { trigger: 'axis', axisPointer: { type: 'cross' } },
        legend: { data: trendData.map(d => d.module), top: 0, textStyle: { fontSize: 12 } },
        grid: { left: '3%', right: '4%', bottom: '3%', top: '40px', containLabel: true },
        xAxis: { type: 'category', data: labels, boundaryGap: false, axisLabel: { fontSize: 12 } },
        yAxis: { type: 'value', name: '操作次数', axisLabel: { fontSize: 11 } },
        series,
      });
    }

    // ========== Restore from Cache ==========
    async function restoreFromCache() {
      try {
        const cached = await dbGet('lastAnalysis');
        if (cached && cached.rawData && cached.rawData.length > 0) {
          rawData = cached.rawData;
          uploadedFiles.value = cached.uploadedFiles || [{ name: '缓存数据', rows: rawData.length }];
          cacheInfo.value = `（上次分析：${formatTime(cached.timestamp)}，${cached.uploadedFiles ? cached.uploadedFiles.map(f => f.name).join('、') : ''}，共 ${rawData.length} 行）`;
          analyzed.value = true;
          applyFilters();
          return true;
        }
      } catch (e) {
        console.warn('缓存恢复失败:', e);
      }
      return false;
    }

    // ========== Lifecycle ==========
    onMounted(() => {
      restoreFromCache();
      window.addEventListener('resize', () => {
        if (trendChartInstance) trendChartInstance.resize();
      });
    });

    return {
      activeMenu, isDragOver, uploadedFiles, loading, analyzed, cacheInfo,
      weekTrendChart, weekLabels, weekTrendData, weekTrendTotal,
      filters, dateOptions, roleOptions, moduleOptions,
      stats, analysis1, analysis2, analysis3, suggestions,
      handleFileSelect, handleDrop, removeFile, clearAll,
      analyzeData, applyFilters, resetFilters, formatNumber,
    };
  },
}).mount('#app');

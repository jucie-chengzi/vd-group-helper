(function () {
  'use strict';

  // ================= 状态 =================
  const state = {
    fileName: '',
    headers: [],
    rawRows: [],
    mapping: {
      account: '',
      orderId: '',
      receiver: '',
      phone: '',
      address: '',
      product: '',
      spec: '',
      qty: '',
      amount: '',
      payTime: '',
      status: '',
      refundStatus: '',
      refundQty: '',
      refundAmount: '',
      sellerNote: ''
    },
    specConfig: [],
    bonusItems: [],
    speedGiftItems: [],
    promoGiftItems: [],
    topup: {
      fileName: '',
      headers: [],
      rawRows: [],
      mapping: {
        account: '',
        amount: '',
        address: '',
        receiver: '',
        phone: '',
        payTime: '',
        status: '',
        refundStatus: ''
      },
      regions: []
    },
    report: null
  };

  // ================= 存档系统状态 =================
  let saves = [];
  let currentSaveId = null;
  let currentSaveName = '';
  let isDirty = false;
  let isRestoring = false;
  let pendingOverwriteName = null;

  const $ = (id) => document.getElementById(id);

  const dropzone = $('dropzone');
  const fileInput = $('fileInput');
  const fileInfo = $('fileInfo');
  const mapCard = $('mapCard');
  const mapGrid = $('mapGrid');
  const resultCard = $('resultCard');
  const summaryGrid = $('summaryGrid');
  const panelAccounts = $('panel-accounts');
  const panelProducts = $('panel-products');
  const panelCombos = $('panel-combos');
  const panelDetails = $('panel-details');
  const searchBox = $('searchBox');

  // 补邮表
  const btnChooseTopup = $('btnChooseTopup');
  const topupFileInput = $('topupFileInput');
  const topupFileInfo = $('topupFileInfo');
  const btnClearTopup = $('btnClearTopup');
  const topupMapWrap = $('topupMapWrap');
  const topupMapGrid = $('topupMapGrid');
  const topupNormalAmount = $('topupNormalAmount');
  const optTopupUnpaidRed = $('optTopupUnpaidRed');
  const optTopupMismatchYellow = $('optTopupMismatchYellow');
  const btnAddTopupRegion = $('btnAddTopupRegion');
  const topupRegionTbody = $('topupRegionTbody');

  // 规格与单价
  const btnAddPriceRow = $('btnAddPriceRow');
  const specPriceTbody = $('specPriceTbody');

  // 全员特典
  const optEnableBonus = $('optEnableBonus');
  const btnAddBonusItem = $('btnAddBonusItem');
  const bonusItemsTbody = $('bonusItemsTbody');

  // 手速礼
  const optEnableSpeedGift = $('optEnableSpeedGift');
  const btnAddSpeedGiftItem = $('btnAddSpeedGiftItem');
  const speedGiftMode = $('speedGiftMode');
  const speedGiftTimeWrap = $('speedGiftTimeWrap');
  const speedGiftDeadline = $('speedGiftDeadline');
  const speedGiftRankWrap = $('speedGiftRankWrap');
  const speedGiftTopN = $('speedGiftTopN');
  const speedGiftRankBasisWrap = $('speedGiftRankBasisWrap');
  const speedGiftRankBasis = $('speedGiftRankBasis');
  const speedGiftItemsTbody = $('speedGiftItemsTbody');

  // 宣团礼
  const optEnablePromoGift = $('optEnablePromoGift');
  const btnAddPromoGiftItem = $('btnAddPromoGiftItem');
  const promoGiftItemsTbody = $('promoGiftItemsTbody');

  const modelModeSelect = $('modelMode');

  // 折叠面板元素
  const optEnableSpecConfig = $('optEnableSpecConfig');
  const specConfigContent = $('specConfigContent');
  const optEnableTopup = $('optEnableTopup');
  const topupConfigContent = $('topupConfigContent');
  const bonusConfigContent = $('bonusConfigContent');
  const speedGiftConfigContent = $('speedGiftConfigContent');
  const promoGiftConfigContent = $('promoGiftConfigContent');

  // ================= 工具函数 =================
  function escapeHtml(str) {
    if (str === null || str === undefined) return '';
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function parseNumber(val) {
    if (val === null || val === undefined) return 0;
    if (typeof val === 'number') return isNaN(val) ? 0 : val;
    const cleaned = String(val)
      .replace(/[¥￥,\s元件个只]/g, '')
      .replace(/[（）()]/g, '')
      .trim();
    if (!cleaned) return 0;
    const n = parseFloat(cleaned);
    return isNaN(n) ? 0 : n;
  }

  function round2(n) {
    return Math.round((Number(n) || 0) * 100) / 100;
  }

  function formatMoney(n) {
    return '¥' + round2(n).toFixed(2);
  }

  function normalizeHeader(h) {
    return String(h || '').replace(/\s+/g, '').toLowerCase();
  }

  function getVal(row, header) {
    if (!header) return '';
    const v = row[header];
    if (v === null || v === undefined) return '';
    return String(v).trim();
  }

  function normalizeAccountKey(v) {
    let s = String(v ?? '').trim();
    if (/^\d+\.0+$/.test(s)) s = s.replace(/\.0+$/, '');
    return s;
  }

  function parseTimeVal(v) {
    if (v === null || v === undefined || v === '') return null;
    if (v instanceof Date && !isNaN(v)) return v;

    if (typeof v === 'number' && window.XLSX && XLSX.SSF) {
      const d = XLSX.SSF.parse_date_code(v);
      if (d && d.y) {
        return new Date(d.y, d.m - 1, d.d, d.H || 0, d.M || 0, d.S || 0);
      }
    }

    const s = String(v).trim();
    if (!s) return null;

    if (/^\d{5}(\.\d+)?$/.test(s)) {
      const num = parseFloat(s);
      if (window.XLSX && XLSX.SSF) {
        const d = XLSX.SSF.parse_date_code(num);
        if (d && d.y) {
          return new Date(d.y, d.m - 1, d.d, d.H || 0, d.M || 0, d.S || 0);
        }
      }
    }

    const dIso = new Date(s);
    if (!isNaN(dIso)) return dIso;

    const normalized = s
      .replace(/年|月/g, '-')
      .replace(/日/g, '')
      .replace(/\//g, '-')
      .replace('T', ' ');

    const d1 = new Date(normalized.replace(/-/g, '/'));
    if (!isNaN(d1)) return d1;

    const m = s.match(
      /(\d{4})[-/年](\d{1,2})[-/月](\d{1,2})[^\d]*(\d{1,2})?:?(\d{1,2})?:?(\d{1,2})?/
    );
    if (m) {
      return new Date(
        +m[1],
        +m[2] - 1,
        +m[3],
        +(m[4] || 0),
        +(m[5] || 0),
        +(m[6] || 0)
      );
    }
    return null;
  }

  function formatTime(d) {
    if (!d) return '';
    const pad = (n) => String(n).padStart(2, '0');
    return (
      d.getFullYear() +
      '-' +
      pad(d.getMonth() + 1) +
      '-' +
      pad(d.getDate()) +
      ' ' +
      pad(d.getHours()) +
      ':' +
      pad(d.getMinutes()) +
      ':' +
      pad(d.getSeconds())
    );
  }

  function cleanModelLabel(label) {
    let s = String(label || '').trim();
    s = s.replace(/[；;、，,]+$/g, '').trim();
    s = s.replace(/\*\s*\d+(\.\d+)?\s*$/g, '').trim();
    return s || '未命名型号';
  }

  // ================= 通用 Excel 读取 =================
  function parseWorkbookBuffer(buffer, keywords) {
    if (!window.XLSX) {
      throw new Error('Excel 解析库未加载成功，请检查网络。');
    }
    const data = new Uint8Array(buffer);
    const workbook = XLSX.read(data, { type: 'array', cellDates: true });
    if (!workbook.SheetNames.length) throw new Error('文件中没有工作表。');

    const ws = workbook.Sheets[workbook.SheetNames[0]];
    const aoa = XLSX.utils.sheet_to_json(ws, {
      header: 1,
      defval: '',
      raw: true
    });
    if (!aoa.length) throw new Error('文件内容为空，请检查导出文件。');

    let headerRowIndex = 0;
    let bestScore = -1;

    for (let i = 0; i < Math.min(aoa.length, 20); i++) {
      const row = aoa[i] || [];
      const nonEmpty = row.filter((c) => String(c).trim() !== '').length;
      if (nonEmpty < 2) continue;
      const text = row.map((c) => String(c)).join(' ');
      let score = 0;
      keywords.forEach((k) => {
        if (text.includes(k)) score++;
      });
      if (score > bestScore) {
        bestScore = score;
        headerRowIndex = i;
      }
    }

    const rawHeaders = (aoa[headerRowIndex] || []).map((h, idx) => {
      const t = String(h).trim();
      return t || `列${idx + 1}`;
    });

    const seen = {};
    const headers = rawHeaders.map((h) => {
      if (!seen[h]) {
        seen[h] = 1;
        return h;
      }
      seen[h]++;
      return `${h}_${seen[h]}`;
    });

    const rows = [];
    for (let i = headerRowIndex + 1; i < aoa.length; i++) {
      const r = aoa[i] || [];
      if (r.every((c) => String(c).trim() === '')) continue;
      const obj = {};
      headers.forEach((h, idx) => {
        obj[h] = r[idx] !== undefined ? r[idx] : '';
      });
      rows.push(obj);
    }

    if (!rows.length) throw new Error('未识别到有效数据行，请检查文件内容。');
    return { headers, rows };
  }

  // ================= 主表上传 =================
  dropzone.addEventListener('click', () => fileInput.click());
  dropzone.addEventListener('dragover', (e) => {
    e.preventDefault();
    dropzone.classList.add('dragover');
  });
  dropzone.addEventListener('dragleave', () => dropzone.classList.remove('dragover'));
  dropzone.addEventListener('drop', (e) => {
    e.preventDefault();
    dropzone.classList.remove('dragover');
    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      handleFile(e.dataTransfer.files[0]);
    }
  });
  fileInput.addEventListener('change', (e) => {
    if (e.target.files && e.target.files[0]) {
      handleFile(e.target.files[0]);
    }
  });

  function handleFile(file) {
    state.fileName = file.name;
    fileInfo.textContent = '正在读取文件：' + file.name + ' …';

    const reader = new FileReader();
    reader.onload = function (e) {
      try {
        const keywords = [
          '订单', '商品', '账号', '买家', '数量', '金额', '实收', '实付',
          '规格', '型号', '状态', '收货', '手机', '地址', '支付时间', '退款', '售后', '备注'
        ];
        const table = parseWorkbookBuffer(e.target.result, keywords);
        state.headers = table.headers;
        state.rawRows = table.rows;
        fileInfo.textContent = `已读取：${file.name}，共 ${table.rows.length} 条记录，${table.headers.length} 列`;
        state.mapping = autoDetectMapping(table.headers);
        renderMapping();
        populateSpecConfigFromData();
        renderSpecPriceTable();
        mapCard.classList.remove('hidden');
        resultCard.classList.add('hidden');
        mapCard.scrollIntoView({ behavior: 'smooth', block: 'start' });
        markDirty(true);
      } catch (err) {
        console.error(err);
        fileInfo.textContent = '读取失败：' + err.message;
      }
    };
    reader.readAsArrayBuffer(file);
  }

  // ================= 补邮表上传 =================
  btnChooseTopup.addEventListener('click', () => topupFileInput.click());
  topupFileInput.addEventListener('change', (e) => {
    if (e.target.files && e.target.files[0]) {
      handleTopupFile(e.target.files[0]);
    }
  });

  btnClearTopup.addEventListener('click', () => {
    state.topup.fileName = '';
    state.topup.headers = [];
    state.topup.rawRows = [];
    state.topup.mapping = {
      account: '', amount: '', address: '', receiver: '',
      phone: '', payTime: '', status: '', refundStatus: ''
    };
    topupFileInfo.textContent = '未导入补邮表（报表不显示补邮列）';
    topupMapWrap.classList.add('hidden');
    topupMapGrid.innerHTML = '';
    btnClearTopup.disabled = true;
    topupFileInput.value = '';
  });

  function handleTopupFile(file) {
    state.topup.fileName = file.name;
    topupFileInfo.textContent = '正在读取补邮表：' + file.name + ' …';

    const reader = new FileReader();
    reader.onload = function (e) {
      try {
        const keywords = [
          '账号', '实付', '金额', '地址', '手机', '收货', '支付时间', '下单时间',
          '状态', '退款', '订单'
        ];
        const table = parseWorkbookBuffer(e.target.result, keywords);
        state.topup.headers = table.headers;
        state.topup.rawRows = table.rows;
        state.topup.mapping = autoDetectTopupMapping(table.headers);
        renderTopupMapping();
        topupMapWrap.classList.remove('hidden');
        topupFileInfo.textContent = `已读取补邮表：${file.name}，共 ${table.rows.length} 条记录`;
        btnClearTopup.disabled = false;
        markDirty(true);
      } catch (err) {
        console.error(err);
        topupFileInfo.textContent = '补邮表读取失败：' + err.message;
      }
    };
    reader.readAsArrayBuffer(file);
  }

  function autoDetectTopupMapping(headers) {
    const rules = {
      account: ['下单账号', '买家账号', '买家', '账号', '用户账号', '客户', '微信', '昵称'],
      amount: ['实付金额', '实收金额', '实收', '实付', '支付金额', '本单收入', '金额'],
      address: ['收货/提货详细地址', '收货地址', '详细地址', '地址', '省市区'],
      receiver: ['收货人/提货人姓名', '收货人姓名', '收货人', '收件人', '姓名', '联系人'],
      phone: ['收货人/提货人手机号', '收货人手机号', '手机号', '联系电话', '电话', '手机'],
      payTime: ['支付时间', '付款时间', '下单时间', '成交时间', '订单时间', '创建时间'],
      status: ['订单状态', '交易状态', '状态'],
      refundStatus: ['退款状态', '售后状态', '退款/售后', '售后', '退款情况']
    };

    const mapping = {};
    Object.keys(rules).forEach((field) => {
      const kws = rules[field];
      let best = '';
      let bestScore = 0;

      headers.forEach((h) => {
        const nh = normalizeHeader(h);
        if (field === 'amount' && /退款后收入|商品金额合计/.test(nh)) return;

        kws.forEach((kw, idx) => {
          const nkw = normalizeHeader(kw);
          if (nh === nkw) {
            const score = 100 - idx;
            if (score > bestScore) {
              bestScore = score;
              best = h;
            }
          } else if (nh.includes(nkw)) {
            const score = 50 - idx;
            if (score > bestScore) {
              bestScore = score;
              best = h;
            }
          }
        });
      });

      mapping[field] = best;
    });

    return mapping;
  }

  function renderTopupMapping() {
    const fields = [
      { key: 'account', label: '下单账号', required: true },
      { key: 'amount', label: '实付金额', required: true },
      { key: 'address', label: '收货地址', required: true },
      { key: 'receiver', label: '收货人姓名', required: false },
      { key: 'phone', label: '收货人手机号', required: false },
      { key: 'payTime', label: '支付时间 / 下单时间', required: false },
      { key: 'status', label: '订单状态', required: false },
      { key: 'refundStatus', label: '退款状态', required: false }
    ];

    topupMapGrid.innerHTML = fields
      .map((f) => {
        const options = ['<option value="">-- 不选择 --</option>']
          .concat(
            state.topup.headers.map((h) => {
              const selected = state.topup.mapping[f.key] === h ? ' selected' : '';
              return `<option value="${escapeHtml(h)}"${selected}>${escapeHtml(h)}</option>`;
            })
          )
          .join('');

        return `
          <div class="map-item">
            <label>${escapeHtml(f.label)}${f.required ? ' <span class="req">*</span>' : ''}</label>
            <select data-field="${f.key}">${options}</select>
          </div>
        `;
      })
      .join('');

    topupMapGrid.querySelectorAll('select').forEach((sel) => {
      sel.addEventListener('change', () => {
        state.topup.mapping[sel.dataset.field] = sel.value;
      });
    });
  }

  // ================= 主表自动字段识别 =================
  function autoDetectMapping(headers) {
    const rules = {
      account: ['下单账号', '买家账号', '买家', '账号', '用户账号', '客户', '微信', '昵称', '下单人', '会员名'],
      orderId: ['订单编号', '订单号', '交易号', '订单id', '订单ID', '交易编号'],
      receiver: ['收货人/提货人姓名', '收货人姓名', '收货人', '收件人', '姓名', '联系人'],
      phone: ['收货人/提货人手机号', '收货人手机号', '手机号', '联系电话', '电话', '手机', '收货人电话'],
      address: ['收货/提货详细地址', '收货地址', '详细地址', '地址', '省市区', '收货人地址'],
      product: ['商品名称', '商品', '宝贝', '品名', '货品', '商品标题', '标题', '订单描述'],
      spec: ['商品型号', '规格', '型号', 'sku', 'SKU', '属性', '商品规格', '规格型号', '款式'],
      qty: ['商品件数', '购买数量', '数量', '件数', '商品数量', '下单数量'],
      amount: [
        '实付金额', '实际收入', '实收金额', '实收', '实付', '支付金额',
        '本单收入', '商品实收', '实收总额', '小计', '金额', '订单实收'
      ],
      payTime: ['支付时间', '付款时间', '下单时间', '成交时间', '订单时间', '创建时间'],
      status: ['订单状态', '交易状态', '状态'],
      refundStatus: ['退款状态', '售后状态', '退款/售后', '售后', '退款情况'],
      refundQty: ['退款数量', '退货数量', '售后数量', '退款件数'],
      refundAmount: ['退款金额', '退款总额', '退还金额'],
      sellerNote: ['卖家备注', '订单备注', '买家备注', '备注']
    };

    const mapping = {};
    Object.keys(rules).forEach((field) => {
      const kws = rules[field];
      let best = '';
      let bestScore = 0;

      headers.forEach((h) => {
        const nh = normalizeHeader(h);
        if (field === 'qty' && /总件数|种类数/.test(nh)) return;

        kws.forEach((kw, idx) => {
          const nkw = normalizeHeader(kw);
          if (nh === nkw) {
            const score = 100 - idx;
            if (score > bestScore) {
              bestScore = score;
              best = h;
            }
          } else if (nh.includes(nkw)) {
            const score = 50 - idx;
            if (score > bestScore) {
              bestScore = score;
              best = h;
            }
          }
        });
      });

      mapping[field] = best;
    });

    if (mapping.refundAmount && mapping.refundAmount === mapping.amount) {
      mapping.refundAmount = '';
    }
    if (mapping.refundAmount) {
      const nh = normalizeHeader(mapping.refundAmount);
      if (/退款后收入|退款状态|退款\/售后|售后状态|退款情况/.test(nh)) {
        mapping.refundAmount = '';
      }
    }

    return mapping;
  }

  // ================= 主表字段映射表单 =================
  function renderMapping() {
    const fields = [
      { key: 'account', label: '下单账号', required: true },
      { key: 'orderId', label: '订单编号', required: true },
      { key: 'receiver', label: '收货人姓名', required: true },
      { key: 'phone', label: '收货人手机号', required: true },
      { key: 'address', label: '收货地址', required: true },
      { key: 'product', label: '商品名称', required: true },
      { key: 'spec', label: '商品型号 / 规格', required: false },
      { key: 'qty', label: '购买数量', required: true },
      { key: 'amount', label: '实收金额 / 实付金额', required: true },
      { key: 'payTime', label: '支付时间', required: true },
      { key: 'status', label: '订单状态（用于排除取消）', required: false },
      { key: 'refundStatus', label: '退款/售后状态', required: false },
      { key: 'refundQty', label: '退款数量（可选）', required: false },
      { key: 'refundAmount', label: '退款金额（可选）', required: false },
      { key: 'sellerNote', label: '卖家备注 / 订单备注（宣团礼识别）', required: false }
    ];

    mapGrid.innerHTML = fields
      .map((f) => {
        const options = ['<option value="">-- 不选择 --</option>']
          .concat(
            state.headers.map((h) => {
              const selected = state.mapping[f.key] === h ? ' selected' : '';
              return `<option value="${escapeHtml(h)}"${selected}>${escapeHtml(h)}</option>`;
            })
          )
          .join('');

        return `
          <div class="map-item">
            <label>${escapeHtml(f.label)}${f.required ? ' <span class="req">*</span>' : ''}</label>
            <select data-field="${f.key}">${options}</select>
          </div>
        `;
      })
      .join('');

    mapGrid.querySelectorAll('select').forEach((sel) => {
      sel.addEventListener('change', () => {
        state.mapping[sel.dataset.field] = sel.value;
        if (sel.dataset.field === 'spec' || sel.dataset.field === 'product') {
          populateSpecConfigFromData();
          renderSpecPriceTable();
        }
      });
    });
  }

  // ================= 状态判断 =================
  function stripClosedRefundText(s) {
    return String(s || '')
      .replace(/退款关闭|售后关闭|退款取消|退款撤销|取消退款|撤销售后/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
  }

  function isCancelStatus(s) {
    const t = stripClosedRefundText(s);
    if (!t) return false;
    if (/部分退款/.test(t)) return false;
    return /(已取消|取消|已关闭|交易关闭|订单关闭|关闭|未付款|待付款|作废|失效)/.test(t);
  }

  function isPartialRefund(s) {
    const t = stripClosedRefundText(s);
    return /部分退款/.test(t);
  }

  function isRefundSuccess(s) {
    const t = stripClosedRefundText(s);
    return /(退款成功|已退款|退款完成|已退货|退货成功|售后完成|售后成功|部分退款|已退)/.test(t);
  }

  function isRefundPending(s) {
    const t = stripClosedRefundText(s);
    return /(退款中|售后中|申请退款|待退款|退货中|待处理)/.test(t);
  }

  // ================= 型号拆分与替换辅助 =================
  function getModelLabel(row, m, modelMode) {
    const product = getVal(row, m.product);
    const spec = m.spec ? getVal(row, m.spec) : '';

    let raw = '';
    if (modelMode === 'productFirst') {
      raw = product || spec || '未命名型号';
    } else if (modelMode === 'both') {
      raw = product && spec ? `${product}-${spec}` : product || spec || '未命名型号';
    } else {
      raw = spec || product || '未命名型号';
    }
    return cleanModelLabel(raw);
  }

  function extractItemsFromRow(row, m, modelMode, fallbackDescHeader) {
    const specRaw = m.spec ? getVal(row, m.spec) : '';
    const qtyRaw = m.qty ? getVal(row, m.qty) : '';
    const productRaw =
      getVal(row, m.product) || (fallbackDescHeader ? getVal(row, fallbackDescHeader) : '');

    const specParts = specRaw
      ? specRaw.split(/[;；]+/).map((s) => s.trim()).filter(Boolean)
      : [];
    const qtyParts = qtyRaw
      ? qtyRaw.split(/[;；]+/).map((s) => s.trim()).filter(Boolean)
      : [];

    if (specParts.length > 1) {
      const items = [];
      specParts.forEach((part, i) => {
        const q =
          qtyParts[i] !== undefined && qtyParts[i] !== ''
            ? parseNumber(qtyParts[i])
            : qtyParts.length === 1
            ? parseNumber(qtyParts[0])
            : 1;
        if (q !== 0) items.push({ model: cleanModelLabel(part), qty: q || 0 });
      });
      if (items.length) return items;
    }

    if (productRaw && /[;；]/.test(productRaw) && /购买数量/.test(productRaw)) {
      const descParts = productRaw.split(/[;；]+/).map((s) => s.trim()).filter(Boolean);
      const items = [];
      descParts.forEach((part) => {
        let q = 1;
        const qm = part.match(/\[购买数量[:：]\s*(-?\d+(?:\.\d+)?)\]/);
        if (qm) q = parseNumber(qm[1]);
        const cleanPart = part.replace(/\[购买数量[:：]\s*-?\d+(?:\.\d+)?\]/g, '').trim();
        const dotParts = cleanPart.split('.').map((s) => s.trim()).filter(Boolean);
        let modelName = dotParts.length >= 2 ? dotParts[dotParts.length - 1] : cleanPart;
        modelName = cleanModelLabel(modelName);
        if (modelName && q !== 0) items.push({ model: modelName, qty: q });
      });
      if (items.length) return items;
    }

    const q = parseNumber(qtyRaw);
    const singleModel = getModelLabel(row, m, modelMode);
    return [{ model: singleModel, qty: q !== 0 ? q : 1 }];
  }

  function populateSpecConfigFromData() {
    if (!state.rawRows.length) return;
    const m = state.mapping;
    if (!m.spec && !m.product) return;

    const modelMode = modelModeSelect.value;
    const fallbackDescHeader = state.headers.find((h) => /订单描述/.test(h)) || '';
    const rawSet = new Set();

    state.rawRows.forEach((row) => {
      const items = extractItemsFromRow(row, m, modelMode, fallbackDescHeader);
      items.forEach((it) => {
        const label = cleanModelLabel(it.model);
        if (label && label !== '未命名型号') rawSet.add(label);
      });
    });

    const existing = new Set(state.specConfig.map((r) => cleanModelLabel(r.original || '')));
    rawSet.forEach((raw) => {
      if (!existing.has(raw)) {
        state.specConfig.push({ original: raw, display: raw, price: '' });
      }
    });
  }

  function getSpecMaps() {
    const displayMap = new Map();
    const priceMap = new Map();

    if (!optEnableSpecConfig || !optEnableSpecConfig.checked) {
      return { displayMap, priceMap };
    }

    state.specConfig.forEach((r) => {
      const original = cleanModelLabel(r.original || '');
      const display = cleanModelLabel(r.display || original || '');
      if (!original && !display) return;
      const targetDisplay = display || original;
      if (original && targetDisplay) displayMap.set(original, targetDisplay);

      const priceRaw = String(r.price ?? '').trim();
      if (priceRaw !== '' && !isNaN(Number(priceRaw))) {
        const p = round2(Number(priceRaw));
        if (targetDisplay) priceMap.set(targetDisplay, p);
        if (original) priceMap.set(original, p);
      }
    });

    return { displayMap, priceMap };
  }

  function applySpecDisplay(rawModel, displayMap) {
    const clean = cleanModelLabel(rawModel);
    return cleanModelLabel(displayMap.get(clean) || clean);
  }

  function deductRefundedModels(items, diff, priceMap, removedList) {
    if (!items || !items.length || diff <= 0.005) return items;
    const removed = removedList || [];

    let matchedIndex = -1;
    let bestDelta = Infinity;

    for (let i = 0; i < items.length; i++) {
      const p = priceMap.get(items[i].model);
      if (p !== undefined) {
        const delta = Math.abs(p - diff);
        if (delta <= 0.02 && delta < bestDelta) {
          bestDelta = delta;
          matchedIndex = i;
        }
      }
    }

    if (matchedIndex >= 0) {
      const target = items[matchedIndex];
      if (target.qty > 1) {
        target.qty -= 1;
        removed.push({ model: target.model, qty: 1 });
      } else {
        const removedItem = items.splice(matchedIndex, 1)[0];
        removed.push({ model: removedItem.model, qty: removedItem.qty });
      }
      return items;
    }

    if (items.length <= 6) {
      let foundCombo = null;
      const n = items.length;
      function dfs(start, chosen, sum) {
        if (foundCombo) return;
        if (Math.abs(sum - diff) <= 0.03 && chosen.length > 0) {
          foundCombo = chosen.slice();
          return;
        }
        if (sum > diff + 0.05 || chosen.length >= 3) return;
        for (let i = start; i < n; i++) {
          const p = priceMap.get(items[i].model);
          if (p === undefined) continue;
          chosen.push(i);
          dfs(i + 1, chosen, sum + p);
          chosen.pop();
          if (foundCombo) return;
        }
      }
      dfs(0, [], 0);
      if (foundCombo && foundCombo.length) {
        foundCombo
          .sort((a, b) => b - a)
          .forEach((idx) => {
            const target = items[idx];
            if (target.qty > 1) {
              target.qty -= 1;
              removed.push({ model: target.model, qty: 1 });
            } else {
              const removedItem = items.splice(idx, 1)[0];
              removed.push({ model: removedItem.model, qty: removedItem.qty });
            }
          });
      }
    }

    return items;
  }

  // ================= 规格/单价配置表 =================
  function renderSpecPriceTable() {
    if (!state.specConfig.length) {
      specPriceTbody.innerHTML =
        '<tr class="empty-row"><td colspan="4">导入数据后自动显示商品规格列表，也可点击右上角手动新增</td></tr>';
      return;
    }

    const total = state.specConfig.length;
    specPriceTbody.innerHTML = state.specConfig
      .map((row, i) => {
        return `
          <tr data-idx="${i}">
            <td>
              <input type="text" class="spec-origin-text spec-origin-input" data-idx="${i}" data-field="original"
                value="${escapeHtml(row.original || '')}" placeholder="原始规格名称">
            </td>
            <td>
              <input type="text" class="spec-name-input" data-idx="${i}" data-field="display"
                value="${escapeHtml(row.display || '')}" placeholder="留空则同原始名称">
            </td>
            <td>
              <input type="number" step="0.01" min="0" class="spec-price-input" data-idx="${i}" data-field="price"
                value="${row.price !== '' && row.price !== null && row.price !== undefined ? escapeHtml(row.price) : ''}"
                placeholder="0.00">
            </td>
            <td>
              <div class="spec-ops">
                <button type="button" class="btn small btn-move-up" data-idx="${i}" title="上移" ${i === 0 ? 'disabled' : ''}>↑</button>
                <button type="button" class="btn small btn-move-down" data-idx="${i}" title="下移" ${i === total - 1 ? 'disabled' : ''}>↓</button>
                <button type="button" class="btn small danger btn-del-spec" data-idx="${i}">删除</button>
              </div>
            </td>
          </tr>
        `;
      })
      .join('');
  }

  specPriceTbody.addEventListener('input', (e) => {
    const target = e.target;
    if (!target.matches('input')) return;
    const idx = Number(target.dataset.idx);
    const field = target.dataset.field;
    if (!state.specConfig[idx]) return;
    state.specConfig[idx][field] = target.value;
  });

  specPriceTbody.addEventListener('click', (e) => {
    const upBtn = e.target.closest('.btn-move-up');
    if (upBtn) {
      const idx = Number(upBtn.dataset.idx);
      if (idx > 0 && idx < state.specConfig.length) {
        const tmp = state.specConfig[idx - 1];
        state.specConfig[idx - 1] = state.specConfig[idx];
        state.specConfig[idx] = tmp;
        renderSpecPriceTable();
        if (typeof markDirty === 'function') markDirty(true);
      }
      return;
    }

    const downBtn = e.target.closest('.btn-move-down');
    if (downBtn) {
      const idx = Number(downBtn.dataset.idx);
      if (idx >= 0 && idx < state.specConfig.length - 1) {
        const tmp = state.specConfig[idx + 1];
        state.specConfig[idx + 1] = state.specConfig[idx];
        state.specConfig[idx] = tmp;
        renderSpecPriceTable();
        if (typeof markDirty === 'function') markDirty(true);
      }
      return;
    }

    const btn = e.target.closest('.btn-del-spec');
    if (!btn) return;
    const idx = Number(btn.dataset.idx);
    state.specConfig.splice(idx, 1);
    renderSpecPriceTable();
    if (typeof markDirty === 'function') markDirty(true);
  });

  btnAddPriceRow.addEventListener('click', () => {
    state.specConfig.push({ original: '', display: '', price: '' });
    renderSpecPriceTable();
  });

  // ================= 补邮地区规则 =================
  function renderTopupRegions() {
    if (!state.topup.regions.length) {
      topupRegionTbody.innerHTML =
        '<tr class="empty-row"><td colspan="3">未设置，点击“+ 新增地区规则”</td></tr>';
      return;
    }

    topupRegionTbody.innerHTML = state.topup.regions
      .map((r, i) => {
        return `
          <tr data-idx="${i}">
            <td>
              <input type="text" data-idx="${i}" data-field="keyword"
                value="${escapeHtml(r.keyword || '')}" placeholder="如：北京,上海">
            </td>
            <td>
              <input type="number" min="0" step="0.01" data-idx="${i}" data-field="amount"
                value="${escapeHtml(r.amount ?? '')}" placeholder="0.00">
            </td>
            <td>
              <button type="button" class="btn small danger btn-del-topup-region" data-idx="${i}">删除</button>
            </td>
          </tr>
        `;
      })
      .join('');
  }

  topupRegionTbody.addEventListener('input', (e) => {
    const target = e.target;
    if (!target.matches('input')) return;
    const idx = Number(target.dataset.idx);
    const field = target.dataset.field;
    if (!state.topup.regions[idx]) return;
    state.topup.regions[idx][field] = target.value;
  });

  topupRegionTbody.addEventListener('click', (e) => {
    const btn = e.target.closest('.btn-del-topup-region');
    if (!btn) return;
    const idx = Number(btn.dataset.idx);
    state.topup.regions.splice(idx, 1);
    renderTopupRegions();
  });

  btnAddTopupRegion.addEventListener('click', () => {
    state.topup.regions.push({ keyword: '', amount: '' });
    renderTopupRegions();
  });

  // ================= 全员特典 =================
  function renderBonusItems() {
    if (!state.bonusItems.length) {
      bonusItemsTbody.innerHTML =
        '<tr class="empty-row"><td colspan="3">未启用，或点击“+ 新增特典”添加</td></tr>';
      return;
    }

    bonusItemsTbody.innerHTML = state.bonusItems
      .map((item, i) => {
        return `
          <tr data-idx="${i}">
            <td>
              <input type="text" data-idx="${i}" data-field="name"
                value="${escapeHtml(item.name || '')}" placeholder="如：出生证、卡盒">
            </td>
            <td>
              <input type="number" class="qty-input" min="0" step="1" data-idx="${i}" data-field="qty"
                value="${escapeHtml(item.qty ?? 1)}">
            </td>
            <td>
              <button type="button" class="btn small danger btn-del-bonus" data-idx="${i}">删除</button>
            </td>
          </tr>
        `;
      })
      .join('');
  }

  bonusItemsTbody.addEventListener('input', (e) => {
    const target = e.target;
    if (!target.matches('input')) return;
    const idx = Number(target.dataset.idx);
    const field = target.dataset.field;
    if (!state.bonusItems[idx]) return;
    state.bonusItems[idx][field] = target.value;
  });

  bonusItemsTbody.addEventListener('click', (e) => {
    const btn = e.target.closest('.btn-del-bonus');
    if (!btn) return;
    const idx = Number(btn.dataset.idx);
    state.bonusItems.splice(idx, 1);
    renderBonusItems();
  });

  function updateBonusUI() {
    const enabled = optEnableBonus.checked;
    btnAddBonusItem.disabled = !enabled;
    if (bonusConfigContent) {
      bonusConfigContent.classList.toggle('hidden', !enabled);
    }
  }
  optEnableBonus.addEventListener('change', updateBonusUI);
  if (optEnableSpecConfig) optEnableSpecConfig.addEventListener('change', updateSpecConfigUI);
  if (optEnableTopup) optEnableTopup.addEventListener('change', updateTopupConfigUI);
  btnAddBonusItem.addEventListener('click', () => {
    if (!optEnableBonus.checked) return;
    state.bonusItems.push({ name: '', qty: 1 });
    renderBonusItems();
  });

  // ================= 手速礼 =================
  function renderSpeedGiftItems() {
    if (!state.speedGiftItems.length) {
      speedGiftItemsTbody.innerHTML =
        '<tr class="empty-row"><td colspan="3">未启用，或点击“+ 新增手速礼”添加</td></tr>';
      return;
    }

    speedGiftItemsTbody.innerHTML = state.speedGiftItems
      .map((item, i) => {
        return `
          <tr data-idx="${i}">
            <td>
              <input type="text" data-idx="${i}" data-field="name"
                value="${escapeHtml(item.name || '')}" placeholder="如：特典徽章、手速卡">
            </td>
            <td>
              <input type="number" class="qty-input" min="0" step="1" data-idx="${i}" data-field="qty"
                value="${escapeHtml(item.qty ?? 1)}">
            </td>
            <td>
              <button type="button" class="btn small danger btn-del-speed" data-idx="${i}">删除</button>
            </td>
          </tr>
        `;
      })
      .join('');
  }

  speedGiftItemsTbody.addEventListener('input', (e) => {
    const target = e.target;
    if (!target.matches('input')) return;
    const idx = Number(target.dataset.idx);
    const field = target.dataset.field;
    if (!state.speedGiftItems[idx]) return;
    state.speedGiftItems[idx][field] = target.value;
  });

  speedGiftItemsTbody.addEventListener('click', (e) => {
    const btn = e.target.closest('.btn-del-speed');
    if (!btn) return;
    const idx = Number(btn.dataset.idx);
    state.speedGiftItems.splice(idx, 1);
    renderSpeedGiftItems();
  });

  function updateSpeedGiftUI() {
    const enabled = optEnableSpeedGift.checked;
    btnAddSpeedGiftItem.disabled = !enabled;
    speedGiftMode.disabled = !enabled;
    speedGiftDeadline.disabled = !enabled;
    speedGiftTopN.disabled = !enabled;
    speedGiftRankBasis.disabled = !enabled;

    if (speedGiftConfigContent) {
      speedGiftConfigContent.classList.toggle('hidden', !enabled);
    }

    const mode = speedGiftMode.value;
    if (enabled && mode === 'rank') {
      speedGiftTimeWrap.classList.remove('hidden');
      speedGiftRankWrap.classList.remove('hidden');
      speedGiftRankBasisWrap.classList.remove('hidden');
    } else if (enabled && mode === 'time') {
      speedGiftTimeWrap.classList.remove('hidden');
      speedGiftRankWrap.classList.add('hidden');
      speedGiftRankBasisWrap.classList.add('hidden');
    } else {
      speedGiftTimeWrap.classList.add('hidden');
      speedGiftRankWrap.classList.add('hidden');
      speedGiftRankBasisWrap.classList.add('hidden');
    }
  }

  optEnableSpeedGift.addEventListener('change', updateSpeedGiftUI);
  speedGiftMode.addEventListener('change', updateSpeedGiftUI);
  btnAddSpeedGiftItem.addEventListener('click', () => {
    if (!optEnableSpeedGift.checked) return;
    state.speedGiftItems.push({ name: '', qty: 1 });
    renderSpeedGiftItems();
  });

  // ================= 宣团礼 =================
  function renderPromoGiftItems() {
    if (!state.promoGiftItems.length) {
      promoGiftItemsTbody.innerHTML =
        '<tr class="empty-row"><td colspan="4">未启用，或点击“+ 新增宣团礼”添加</td></tr>';
      return;
    }

    promoGiftItemsTbody.innerHTML = state.promoGiftItems
      .map((item, i) => {
        return `
          <tr data-idx="${i}">
            <td>
              <input type="text" data-idx="${i}" data-field="name"
                value="${escapeHtml(item.name || '')}" placeholder="如：宣团礼徽章">
            </td>
            <td>
              <input type="number" class="qty-input" min="0" step="1" data-idx="${i}" data-field="qty"
                value="${escapeHtml(item.qty ?? 1)}">
            </td>
            <td>
              <input type="text" data-idx="${i}" data-field="keyword"
                value="${escapeHtml(item.keyword || '')}" placeholder="如：宣团、抖音">
            </td>
            <td>
              <button type="button" class="btn small danger btn-del-promo" data-idx="${i}">删除</button>
            </td>
          </tr>
        `;
      })
      .join('');
  }

  promoGiftItemsTbody.addEventListener('input', (e) => {
    const target = e.target;
    if (!target.matches('input')) return;
    const idx = Number(target.dataset.idx);
    const field = target.dataset.field;
    if (!state.promoGiftItems[idx]) return;
    state.promoGiftItems[idx][field] = target.value;
  });

  promoGiftItemsTbody.addEventListener('click', (e) => {
    const btn = e.target.closest('.btn-del-promo');
    if (!btn) return;
    const idx = Number(btn.dataset.idx);
    state.promoGiftItems.splice(idx, 1);
    renderPromoGiftItems();
  });

  function updatePromoGiftUI() {
    const enabled = optEnablePromoGift.checked;
    btnAddPromoGiftItem.disabled = !enabled;
    if (promoGiftConfigContent) {
      promoGiftConfigContent.classList.toggle('hidden', !enabled);
    }
  }
  optEnablePromoGift.addEventListener('change', updatePromoGiftUI);
  btnAddPromoGiftItem.addEventListener('click', () => {
    if (!optEnablePromoGift.checked) return;
    state.promoGiftItems.push({ name: '', qty: 1, keyword: '' });
    renderPromoGiftItems();
  });

  modelModeSelect.addEventListener('change', () => {
    if (state.rawRows.length) {
      populateSpecConfigFromData();
      renderSpecPriceTable();
    }
  });

  // ================= 补邮处理 =================
  function buildTopupAccountMap() {
    const t = state.topup;
    const m = t.mapping;
    const map = new Map();
    if (!t.rawRows.length || !m.account || !m.amount) return map;

    t.rawRows.forEach((row, idx) => {
      const account = normalizeAccountKey(getVal(row, m.account));
      if (!account) return;

      const status = m.status ? getVal(row, m.status) : '';
      const refundStatus = m.refundStatus ? getVal(row, m.refundStatus) : '';
      const combined = `${status} ${refundStatus}`.trim();

      if (isCancelStatus(combined)) return;

      const partial = isPartialRefund(combined);
      const refundSuccess = isRefundSuccess(combined) && !partial;
      if (refundSuccess) return; // 全额退款成功不计

      const amount = parseNumber(getVal(row, m.amount));
      if (!(amount > 0.0001)) return;

      const payTime = m.payTime ? parseTimeVal(getVal(row, m.payTime)) : null;
      const receiver = m.receiver ? getVal(row, m.receiver) : '';
      const phone = m.phone ? getVal(row, m.phone) : '';
      const address = m.address ? getVal(row, m.address) : '';

      let entry = map.get(account);
      if (!entry) {
        entry = {
          totalAmount: 0,
          latest: null,
          latestTime: -Infinity,
          latestIdx: -1
        };
        map.set(account, entry);
      }

      entry.totalAmount += amount;

      const timeVal = payTime ? payTime.getTime() : -Infinity;
      const isNewer =
        !entry.latest ||
        timeVal > entry.latestTime ||
        (timeVal === entry.latestTime && idx > entry.latestIdx);

      if (isNewer) {
        entry.latestTime = timeVal;
        entry.latestIdx = idx;
        entry.latest = { receiver, phone, address, payTime };
      }
    });

    return map;
  }

  function matchTopupRegion(address, cfg) {
    const addr = String(address || '').toLowerCase();
    for (const rule of cfg.regions) {
      if (rule.keywords.some((k) => addr.includes(k))) {
        return { matched: true, amount: rule.amount };
      }
    }
    return { matched: false, amount: cfg.normalAmount };
  }

  function applyTopupToAccounts(accounts, cfg) {
    const topupEnabled = optEnableTopup && optEnableTopup.checked;
    const active =
      topupEnabled &&
      state.topup.rawRows.length > 0 &&
      state.topup.mapping.account &&
      state.topup.mapping.amount &&
      state.topup.mapping.address;

    if (!active) return { active: false, topupTotal: 0 };

    const map = buildTopupAccountMap();
    let total = 0;

    accounts.forEach((acc) => {
      const key = normalizeAccountKey(acc.accountRaw || acc.accountDisplay);
      acc.originalAddress = acc.address;
      acc.originalReceiver = acc.receiver;
      acc.originalPhone = acc.phone;

      acc.topupPaid = false;
      acc.topupAmount = 0;
      acc.topupExpected = 0;
      acc.topupSpecial = false;
      acc.topupMismatch = false;
      acc.topupText = '未补邮';

      const entry = map.get(key);
      if (entry && entry.totalAmount > 0) {
        const latest = entry.latest || {};
        if (latest.address) acc.address = latest.address;
        if (latest.receiver) acc.receiver = latest.receiver;
        if (latest.phone) acc.phone = latest.phone;

        const amount = round2(entry.totalAmount);
        const region = matchTopupRegion(acc.address, cfg);
        const expected = round2(region.amount);

        let mismatch = false;
        const isPoint01 = Math.abs(amount - 0.01) < 0.005;
        if (isPoint01 && !region.matched) {
          mismatch = false; // 普通地区 0.01 改地址/包邮链接
        } else {
          mismatch = Math.abs(amount - expected) > 0.011;
        }

        acc.topupPaid = true;
        acc.topupAmount = amount;
        acc.topupExpected = expected;
        acc.topupSpecial = region.matched;
        acc.topupMismatch = mismatch;
        acc.topupText = formatMoney(amount);

        total += amount;
      }
    });

    return { active: true, topupTotal: round2(total) };
  }

  // ================= 清空重置 =================
  function resetAll(skipConfirm) {
    if (!skipConfirm && !confirm('确定要清空所有已导入的数据、配置和报表吗？')) return;

    // 主表状态
    state.fileName = '';
    state.headers = [];
    state.rawRows = [];
    state.mapping = {
      account: '',
      orderId: '',
      receiver: '',
      phone: '',
      address: '',
      product: '',
      spec: '',
      qty: '',
      amount: '',
      payTime: '',
      status: '',
      refundStatus: '',
      refundQty: '',
      refundAmount: '',
      sellerNote: ''
    };
    state.report = null;

    // 配置数据
    state.specConfig = [];
    state.bonusItems = [];
    state.speedGiftItems = [];
    state.promoGiftItems = [];

    // 补邮状态
    state.topup.fileName = '';
    state.topup.headers = [];
    state.topup.rawRows = [];
    state.topup.mapping = {
      account: '',
      amount: '',
      address: '',
      receiver: '',
      phone: '',
      payTime: '',
      status: '',
      refundStatus: ''
    };
    state.topup.regions = [];

    // 清空输入框与文件选择
    fileInput.value = '';
    topupFileInput.value = '';
    searchBox.value = '';

    fileInfo.textContent = '';
    topupFileInfo.textContent = '未导入补邮表（报表不显示补邮列）';
    btnClearTopup.disabled = true;

    // 清空 DOM
    mapGrid.innerHTML = '';
    mapCard.classList.add('hidden');

    topupMapWrap.classList.add('hidden');
    topupMapGrid.innerHTML = '';

    resultCard.classList.add('hidden');
    summaryGrid.innerHTML = '';
    panelAccounts.innerHTML = '';
    panelProducts.innerHTML = '';
    if (typeof panelCombos !== 'undefined' && panelCombos) panelCombos.innerHTML = '';
    panelDetails.innerHTML = '';

    // 重置默认选项
    $('optExcludeCancel').checked = true;
    $('optExcludeRefund').checked = true;
    modelModeSelect.value = 'specFirst';

    optEnableSpecConfig.checked = false;
    optEnableTopup.checked = false;
    optEnableBonus.checked = false;
    optEnableSpeedGift.checked = false;
    optEnablePromoGift.checked = false;

    topupNormalAmount.value = '4';
    optTopupUnpaidRed.checked = true;
    optTopupMismatchYellow.checked = true;

    speedGiftMode.value = 'time';
    speedGiftDeadline.value = '';
    speedGiftTopN.value = '10';
    speedGiftRankBasis.value = 'order';

    // 重新渲染空列表
    renderTopupRegions();
    renderSpecPriceTable();
    renderBonusItems();
    renderSpeedGiftItems();
    renderPromoGiftItems();

    // 收起所有折叠面板
    updateSpecConfigUI();
    updateTopupConfigUI();
    updateBonusUI();
    updateSpeedGiftUI();
    updatePromoGiftUI();

    // 断开当前存档关联
    currentSaveId = null;
    currentSaveName = '';
    isDirty = false;
    updateCurrentSaveLabel();

    // 回到顶部
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  $('btnReset').addEventListener('click', () => resetAll(false));

  // ================= 生成报表 =================
  $('btnBuild').addEventListener('click', () => {
    const m = state.mapping;

    if (
      !m.account || !m.orderId || !m.receiver || !m.phone || !m.address ||
      !m.product || !m.qty || !m.amount || !m.payTime
    ) {
      alert(
        '请至少选择：下单账号、订单编号、收货人姓名、收货人手机号、收货地址、商品名称、购买数量、实收金额、支付时间。'
      );
      return;
    }

    if (
      optEnableTopup &&
      optEnableTopup.checked &&
      state.topup.rawRows.length > 0 &&
      (!state.topup.mapping.account || !state.topup.mapping.amount || !state.topup.mapping.address)
    ) {
      alert('已启用补邮并导入补邮表，请在补邮表字段对应中选择：下单账号、实付金额、收货地址。');
      return;
    }

    const options = {
      excludeCancel: $('optExcludeCancel').checked,
      excludeRefund: $('optExcludeRefund').checked,
      modelMode: modelModeSelect.value
    };

    buildReport(options);
  });

  function buildReport(options) {
    const m = state.mapping;
    const { displayMap, priceMap } = getSpecMaps();

    // 规格显示排序索引（按规格配置表顺序；未在表中的排最后）
    const specOrderMap = new Map();
    state.specConfig.forEach((r, idx) => {
      const original = cleanModelLabel(r.original || '');
      const display = cleanModelLabel(r.display || original || '');
      const target = display || original;
      if (target && !specOrderMap.has(target)) {
        specOrderMap.set(target, idx);
      }
      if (original && !specOrderMap.has(original)) {
        specOrderMap.set(original, idx);
      }
    });

    const sortLabelsBySpecConfig = (labels) => {
      return labels.sort((a, b) => {
        const ia = specOrderMap.has(a) ? specOrderMap.get(a) : 9999;
        const ib = specOrderMap.has(b) ? specOrderMap.get(b) : 9999;
        if (ia !== ib) return ia - ib;
        return 0;
      });
    };

    const bonusEnabled = optEnableBonus.checked;
    const validBonusItems = bonusEnabled
      ? state.bonusItems
          .map((x) => ({ name: String(x.name || '').trim(), qty: parseNumber(x.qty) }))
          .filter((x) => x.name && x.qty > 0)
      : [];

    const speedEnabled = optEnableSpeedGift.checked;
    const validSpeedItems = speedEnabled
      ? state.speedGiftItems
          .map((x) => ({ name: String(x.name || '').trim(), qty: parseNumber(x.qty) }))
          .filter((x) => x.name && x.qty > 0)
      : [];

    const promoEnabled = optEnablePromoGift.checked;
    const validPromoItems = promoEnabled
      ? state.promoGiftItems
          .map((x) => ({
            name: String(x.name || '').trim(),
            qty: parseNumber(x.qty),
            keyword: String(x.keyword || '').trim()
          }))
          .filter((x) => x.name && x.qty > 0 && x.keyword)
      : [];

    const speedMode = speedGiftMode.value;
    const speedDeadline = parseTimeVal(speedGiftDeadline.value);
    const speedTopN = Math.max(0, parseInt(speedGiftTopN.value, 10) || 0);
    const speedRankBasis = speedGiftRankBasis.value;

    const grossHeader = state.headers.find((h) => /商品金额合计|本单收入/.test(h)) || '';
    const fallbackDescHeader = state.headers.find((h) => /订单描述/.test(h)) || '';
    const sellerNoteHeader =
      m.sellerNote || state.headers.find((h) => /卖家备注|订单备注|买家备注/.test(h)) || '';

    // 补邮配置
    const topupNormalRaw = String(topupNormalAmount.value ?? '').trim();
    const topupCfg = {
      normalAmount: topupNormalRaw === '' ? 0 : parseNumber(topupNormalRaw),
      unpaidRed: optTopupUnpaidRed.checked,
      mismatchYellow: optTopupMismatchYellow.checked,
      regions: state.topup.regions
        .map((r) => {
          const kws = String(r.keyword || '')
            .split(/[,，、\s]+/)
            .map((s) => s.trim().toLowerCase())
            .filter(Boolean);
          const amountRaw = String(r.amount ?? '').trim();
          if (!kws.length || amountRaw === '' || isNaN(Number(amountRaw))) return null;
          return { keywords: kws, amount: round2(Number(amountRaw)) };
        })
        .filter(Boolean)
    };

    // 1) 解析每行
    const rowRecords = [];
    state.rawRows.forEach((row, idx) => {
      let items = extractItemsFromRow(row, m, options.modelMode, fallbackDescHeader);
      if (!items.length) return;

      items = items.map((it) => ({
        model: applySpecDisplay(it.model, displayMap),
        qty: it.qty
      }));

      const status = m.status ? getVal(row, m.status) : '';
      const refundStatus = m.refundStatus ? getVal(row, m.refundStatus) : '';
      const combinedStatus = `${status} ${refundStatus}`.trim();

      const orderIdRaw = getVal(row, m.orderId);
      const orderId = orderIdRaw || `__ROW_${idx}`;

      const accountRaw = getVal(row, m.account);
      const receiver = getVal(row, m.receiver);
      const phone = getVal(row, m.phone);
      const address = getVal(row, m.address);
      const groupKey = accountRaw || phone || receiver || `未知账号_${idx}`;

      const netAmount = parseNumber(row[m.amount]);
      const grossAmount = grossHeader ? parseNumber(row[grossHeader]) : netAmount;
      const refundQty = m.refundQty ? parseNumber(row[m.refundQty]) : 0;
      const refundAmount = m.refundAmount ? parseNumber(row[m.refundAmount]) : 0;
      const sellerNote = sellerNoteHeader ? getVal(row, sellerNoteHeader) : '';
      const payTime = parseTimeVal(row[m.payTime]);

      rowRecords.push({
        _idx: idx,
        orderId,
        orderIdRaw,
        groupKey,
        accountRaw,
        receiver,
        phone,
        address,
        items,
        netAmount,
        grossAmount,
        payTime,
        status,
        refundStatus,
        combinedStatus,
        refundQty,
        refundAmount,
        sellerNote,
        removedItems: [],
        partialDiff: 0
      });
    });

    if (!rowRecords.length) {
      alert('没有解析到有效商品行，请检查字段对应。');
      return;
    }

    // 2) 处理部分退款
    if (options.excludeRefund) {
      rowRecords.forEach((r) => {
        const partial = isPartialRefund(r.combinedStatus);
        const fullRefund = isRefundSuccess(r.combinedStatus) && !partial;

        if (partial) {
          const diff = round2(r.grossAmount - r.netAmount);
          if (diff > 0.005) {
            const removedList = [];
            r.items = deductRefundedModels(r.items, diff, priceMap, removedList);
            r.removedItems = removedList;
            r.partialDiff = diff;
          }
        } else if (fullRefund) {
          if (r.netAmount <= 0.005) r.items = [];
        }
      });
    }

    // 3) 展开为商品行
    const parsed = [];
    rowRecords.forEach((r) => {
      if (options.excludeCancel && isCancelStatus(r.combinedStatus)) return;

      const partial = isPartialRefund(r.combinedStatus);
      if (
        options.excludeRefund &&
        isRefundSuccess(r.combinedStatus) &&
        !partial &&
        r.netAmount <= 0.005
      ) {
        return;
      }

      r.items.forEach((item) => {
        if (!item || !item.model || item.qty === 0) return;
        parsed.push({
          _idx: r._idx,
          orderId: r.orderId,
          orderIdRaw: r.orderIdRaw,
          groupKey: r.groupKey,
          accountRaw: r.accountRaw,
          receiver: r.receiver,
          phone: r.phone,
          address: r.address,
          product: item.model,
          spec: item.model,
          model: cleanModelLabel(item.model),
          qty: item.qty,
          rawAmount: r.netAmount,
          grossAmount: r.grossAmount,
          payTime: r.payTime,
          status: r.status,
          refundStatus: r.refundStatus,
          combinedStatus: r.combinedStatus,
          refundQty: r.refundQty,
          refundAmount: r.refundAmount,
          sellerNote: r.sellerNote || '',
          removedItems: r.removedItems || [],
          partialDiff: r.partialDiff || 0
        });
      });
    });

    if (!parsed.length) {
      alert('没有解析到有效商品行，请检查字段对应。');
      return;
    }

    // 4) 按订单分组
    const orderMap = new Map();
    parsed.forEach((r) => {
      if (!orderMap.has(r.orderId)) orderMap.set(r.orderId, []);
      orderMap.get(r.orderId).push(r);
    });

    const validOrders = [];
    let orderSeq = 0;

    orderMap.forEach((rows, orderId) => {
      const activeRows = rows.filter((r) => {
        if (options.excludeCancel && isCancelStatus(r.combinedStatus)) return false;
        return true;
      });
      if (!activeRows.length) return;

      const modelMap = new Map();
      const rawDetailItems = [];

      activeRows.forEach((r) => {
        const statusAll = r.combinedStatus;
        const partial = isPartialRefund(statusAll);
        const refundSuccess = isRefundSuccess(statusAll) && !partial;
        const refundPending = isRefundPending(statusAll);

        let qtyDelta = 0;

        if (r.qty < 0) {
          if (r.refundQty && Math.abs(r.refundQty) > 0) qtyDelta = -Math.abs(r.refundQty);
          else qtyDelta = r.qty;
        } else if (refundSuccess && options.excludeRefund) {
          const deduct = r.refundQty && r.refundQty > 0 ? r.refundQty : r.qty || 1;
          qtyDelta = -Math.abs(deduct);
        } else if (refundPending) {
          qtyDelta = r.qty || 1;
          if (r.refundQty > 0) qtyDelta = Math.max(0, (r.qty || 1) - r.refundQty);
        } else {
          qtyDelta = r.qty || 1;
          if (r.refundQty > 0 && options.excludeRefund && !partial) {
            qtyDelta = Math.max(0, (r.qty || 1) - r.refundQty);
          }
        }

        rawDetailItems.push({
          orderId,
          model: r.model,
          qty: r.qty,
          qtyDelta,
          rawAmount: r.rawAmount,
          status: r.status,
          refundStatus: r.refundStatus,
          refundQty: r.refundQty,
          refundAmount: r.refundAmount,
          payTime: r.payTime
        });

        if (qtyDelta !== 0 || refundSuccess) {
          if (!modelMap.has(r.model)) {
            modelMap.set(r.model, { label: r.model, qty: 0, weight: 0 });
          }
          modelMap.get(r.model).qty += qtyDelta;
        }
      });

      const removedMap = new Map();
      let partialDiff = 0;
      activeRows.forEach((r) => {
        if (r.partialDiff > 0) partialDiff = r.partialDiff;
        if (r.removedItems && r.removedItems.length) {
          r.removedItems.forEach((rm) => {
            const key = rm.model + '||' + rm.qty;
            if (!removedMap.has(key)) removedMap.set(key, rm);
          });
        }
      });

      const partialRemovedList = Array.from(removedMap.values());
      partialRemovedList.forEach((rm) => {
        rawDetailItems.push({
          orderId,
          model: rm.model,
          qty: rm.qty,
          qtyDelta: -Math.abs(rm.qty),
          rawAmount: 0,
          status: activeRows[0].status,
          refundStatus: activeRows[0].refundStatus,
          refundQty: rm.qty,
          refundAmount: 0,
          payTime: activeRows[0].payTime,
          partialRemoved: true
        });
      });

      const validModels = [];
      modelMap.forEach((v) => {
        if (v.qty > 0) {
          validModels.push({
            label: v.label,
            qty: Math.round(v.qty * 100) / 100,
            amount: 0
          });
        }
      });

      if (!validModels.length) return;

      validModels.sort((a, b) => {
        const ia = specOrderMap.has(a.label) ? specOrderMap.get(a.label) : 9999;
        const ib = specOrderMap.has(b.label) ? specOrderMap.get(b.label) : 9999;
        if (ia !== ib) return ia - ib;
        return 0;
      });

      // 订单净实收：统一以实付金额为准
      const nonZeroRows = activeRows.filter((r) => Math.abs(r.rawAmount) > 0.0001);
      let orderNetAmount = 0;

      if (!nonZeroRows.length) {
        orderNetAmount = 0;
      } else if (nonZeroRows.length === 1) {
        orderNetAmount = nonZeroRows[0].rawAmount;
      } else {
        const firstAmt = nonZeroRows[0].rawAmount;
        const allSame = nonZeroRows.every((r) => Math.abs(r.rawAmount - firstAmt) < 0.01);
        if (allSame) {
          orderNetAmount = firstAmt;
        } else {
          orderNetAmount = activeRows.reduce((s, r) => s + (r.rawAmount || 0), 0);
        }
      }

      orderNetAmount = Math.max(0, round2(orderNetAmount));

      // 型号金额分摊
      let weightMap = new Map();
      const allHavePrice = validModels.every((v) => priceMap.has(v.label));

      if (validModels.length === 1) {
        weightMap.set(validModels[0].label, 1);
      } else if (allHavePrice) {
        validModels.forEach((v) => {
          const p = priceMap.get(v.label) || 0;
          weightMap.set(v.label, Math.max(0, p * v.qty));
        });
      } else {
        const tempW = new Map();
        activeRows.forEach((r) => {
          if (!tempW.has(r.model)) tempW.set(r.model, 0);
          tempW.set(r.model, tempW.get(r.model) + Math.max(0, r.rawAmount));
        });

        let sumW = 0;
        validModels.forEach((v) => {
          const w = Math.max(0, tempW.get(v.label) || 0);
          weightMap.set(v.label, w);
          sumW += w;
        });

        if (sumW <= 0.001) validModels.forEach((v) => weightMap.set(v.label, v.qty));
      }

      let totalWeight = 0;
      validModels.forEach((v) => {
        totalWeight += weightMap.get(v.label) || 0;
      });
      if (totalWeight <= 0) {
        totalWeight = validModels.reduce((s, v) => s + v.qty, 0) || 1;
      }

      validModels.forEach((v) => {
        const w = weightMap.get(v.label) || 0;
        v.amount = round2(orderNetAmount * (w / totalWeight));
      });

      if (validModels.length) {
        const sumAllocated = round2(validModels.reduce((s, v) => s + v.amount, 0));
        const diff = round2(orderNetAmount - sumAllocated);
        if (Math.abs(diff) > 0.001) {
          validModels[0].amount = round2(validModels[0].amount + diff);
        }
      }

      const firstRow = activeRows[0];
      const payTimes = activeRows.map((r) => r.payTime).filter(Boolean).sort((a, b) => a - b);
      const orderPayTime = payTimes.length ? payTimes[0] : null;

      const receiver = activeRows.find((r) => r.receiver)?.receiver || '';
      const phone = activeRows.find((r) => r.phone)?.phone || '';
      const address = activeRows.find((r) => r.address)?.address || '';
      const accountRaw = activeRows.find((r) => r.accountRaw)?.accountRaw || '';
      const groupKey = firstRow.groupKey;
      const orderIdRaw = firstRow.orderIdRaw || '';

      const sellerNotes = Array.from(
        new Set(activeRows.map((r) => (r.sellerNote || '').trim()).filter(Boolean))
      ).join(' ');

      validOrders.push({
        seq: orderSeq++,
        orderId,
        orderIdRaw,
        groupKey,
        accountRaw,
        receiver,
        phone,
        address,
        payTime: orderPayTime,
        netAmount: orderNetAmount,
        models: validModels,
        detailRows: activeRows,
        rawDetailItems,
        originalRowCount: rows.length,
        partialDiff,
        partialRemovedList,
        sellerNotes
      });
    });

    if (!validOrders.length) {
      alert('没有可统计的有效订单（可能全部被取消、退款或字段未对应）。请检查字段映射与过滤规则。');
      return;
    }

    // 5) 按账号分组并合并
    const accountMap = new Map();

    validOrders.sort((a, b) => {
      if (a.payTime && b.payTime) return a.payTime - b.payTime;
      if (a.payTime) return -1;
      if (b.payTime) return 1;
      return a.seq - b.seq;
    });

    validOrders.forEach((o) => {
      if (!accountMap.has(o.groupKey)) {
        accountMap.set(o.groupKey, {
          groupKey: o.groupKey,
          accountRaw: o.accountRaw,
          orders: [],
          modelOrder: [],
          modelQtyMap: new Map(),
          totalAmount: 0,
          sellerNotes: ''
        });
      }

      const acc = accountMap.get(o.groupKey);
      acc.orders.push(o);
      acc.totalAmount += o.netAmount;

      if (!acc.accountRaw && o.accountRaw) acc.accountRaw = o.accountRaw;
      if (o.sellerNotes) {
        acc.sellerNotes = acc.sellerNotes ? `${acc.sellerNotes} ${o.sellerNotes}` : o.sellerNotes;
      }

      o.models.forEach((md) => {
        const cleanLabel = cleanModelLabel(md.label);
        if (!acc.modelQtyMap.has(cleanLabel)) {
          acc.modelQtyMap.set(cleanLabel, 0);
          acc.modelOrder.push(cleanLabel);
        }
        acc.modelQtyMap.set(cleanLabel, acc.modelQtyMap.get(cleanLabel) + md.qty);
      });
    });

    const accounts = [];

    accountMap.forEach((acc) => {
      acc.orders.sort((a, b) => {
        if (a.payTime && b.payTime) return a.payTime - b.payTime;
        if (a.payTime) return -1;
        if (b.payTime) return 1;
        return a.seq - b.seq;
      });

      const firstOrder = acc.orders[0];
      const orderIds = [];
      const orderIdSet = new Set();
      acc.orders.forEach((o) => {
        const displayId = o.orderIdRaw || '';
        if (displayId && !orderIdSet.has(displayId)) {
          orderIdSet.add(displayId);
          orderIds.push(displayId);
        }
      });

      let receiver = firstOrder.receiver;
      let phone = firstOrder.phone;
      let address = firstOrder.address;
      acc.orders.forEach((o) => {
        if (!receiver && o.receiver) receiver = o.receiver;
        if (!phone && o.phone) phone = o.phone;
        if (!address && o.address) address = o.address;
      });

      let payTime = firstOrder.payTime;
      if (!payTime) {
        const found = acc.orders.find((o) => o.payTime);
        payTime = found ? found.payTime : null;
      }

      sortLabelsBySpecConfig(acc.modelOrder);

      const modelParts = [];
      let totalQty = 0;
      acc.modelOrder.forEach((label) => {
        const q = round2(acc.modelQtyMap.get(label) || 0);
        if (q > 0) {
          const qtyText = Number.isInteger(q) ? String(q) : q.toFixed(2);
          modelParts.push(`${cleanModelLabel(label)}*${qtyText}`);
          totalQty += q;
        }
      });

      if (!modelParts.length) return;

      accounts.push({
        groupKey: acc.groupKey,
        accountDisplay: acc.accountRaw || '（未填写账号）',
        accountRaw: acc.accountRaw,
        orderIds,
        orderIdText: orderIds.join('，') || '—',
        orderCount: acc.orders.length,
        receiver,
        phone,
        address,
        modelText: modelParts.join('，'),
        totalQty,
        payTime,
        payTimeText: formatTime(payTime),
        totalAmount: round2(acc.totalAmount),
        orders: acc.orders,
        sellerNotes: acc.sellerNotes || '',
        bonusText: '',
        speedGiftText: '',
        speedGiftEligible: false,
        promoGiftText: '',
        promoItems: []
      });
    });

    accounts.sort((a, b) => {
      if (a.payTime && b.payTime) return a.payTime - b.payTime;
      if (a.payTime) return -1;
      if (b.payTime) return 1;
      return a.orderCount - b.orderCount;
    });

    // 补邮处理
    const topupResult = applyTopupToAccounts(accounts, topupCfg);
    const showTopupCol = topupResult.active;
    const topupTotal = topupResult.topupTotal || 0;

    const showBonusCol = validBonusItems.length > 0;
    const showSpeedCol = validSpeedItems.length > 0;
    const showPromoCol = validPromoItems.length > 0;

    // 6) 全员特典
    if (showBonusCol) {
      const bonusTextAll = validBonusItems.map((x) => `${x.name}*${x.qty}`).join('，');
      accounts.forEach((acc) => {
        acc.bonusText = bonusTextAll;
      });
    }

    // 7) 手速礼
    if (showSpeedCol) {
      if (speedMode === 'time') {
        if (speedDeadline) {
          const deadlineMs = speedDeadline.getTime();
          accounts.forEach((acc) => {
            if (acc.payTime && acc.payTime.getTime() <= deadlineMs) {
              acc.speedGiftEligible = true;
            }
          });
        }
      } else if (speedMode === 'rank') {
        if (speedTopN > 0) {
          if (speedRankBasis === 'account') {
            accounts.slice(0, speedTopN).forEach((acc) => {
              acc.speedGiftEligible = true;
            });
          } else {
            const rankedOrders = validOrders.slice().sort((a, b) => {
              if (a.payTime && b.payTime) return a.payTime - b.payTime || a.seq - b.seq;
              if (a.payTime) return -1;
              if (b.payTime) return 1;
              return a.seq - b.seq;
            });
            const eligibleGroups = new Set();
            rankedOrders.slice(0, speedTopN).forEach((o) => eligibleGroups.add(o.groupKey));
            accounts.forEach((acc) => {
              if (eligibleGroups.has(acc.groupKey)) acc.speedGiftEligible = true;
            });
          }
        }
      }

      const speedTextAll = validSpeedItems.map((x) => `${x.name}*${x.qty}`).join('，');
      accounts.forEach((acc) => {
        acc.speedGiftText = acc.speedGiftEligible ? speedTextAll : '';
      });
    }

    // 8) 宣团礼
    if (showPromoCol) {
      accounts.forEach((acc) => {
        const noteText = (acc.sellerNotes || '').toLowerCase();
        acc.promoItems = [];
        validPromoItems.forEach((item) => {
          if (noteText.includes(item.keyword.toLowerCase())) {
            acc.promoItems.push(item);
          }
        });
        acc.promoGiftText = acc.promoItems.map((it) => `${it.name}*${it.qty}`).join('，');
      });
    }

    // 9) 全局商品统计
    const productMap = new Map();
    validOrders.forEach((o) => {
      o.models.forEach((md) => {
        if (!productMap.has(md.label)) {
          productMap.set(md.label, {
            label: md.label, qty: 0, amount: 0, accounts: new Set(), orders: new Set()
          });
        }
        const p = productMap.get(md.label);
        p.qty += md.qty;
        p.amount += md.amount;
        p.accounts.add(o.groupKey);
        p.orders.add(o.orderId);
      });
    });

    const products = [];
    Array.from(productMap.values()).forEach((p) => {
      products.push({
        category: '商品',
        label: p.label,
        qty: round2(p.qty),
        amount: round2(p.amount),
        accountCount: p.accounts.size,
        orderCount: p.orders.size
      });
    });

    if (showBonusCol) {
      validBonusItems.forEach((item) => {
        products.push({
          category: '全员特典',
          label: item.name,
          qty: round2(accounts.length * item.qty),
          amount: 0,
          accountCount: accounts.length,
          orderCount: ''
        });
      });
    }

    if (showSpeedCol) {
      const eligibleCount = accounts.filter((a) => a.speedGiftEligible).length;
      validSpeedItems.forEach((item) => {
        products.push({
          category: '手速礼',
          label: item.name,
          qty: round2(eligibleCount * item.qty),
          amount: 0,
          accountCount: eligibleCount,
          orderCount: ''
        });
      });
    }

    if (showPromoCol) {
      validPromoItems.forEach((item) => {
        const eligibleCount = accounts.filter(
          (a) =>
            a.promoItems &&
            a.promoItems.some((it) => it.name === item.name && it.keyword === item.keyword)
        ).length;
        products.push({
          category: '宣团礼',
          label: item.name,
          qty: round2(eligibleCount * item.qty),
          amount: 0,
          accountCount: eligibleCount,
          orderCount: ''
        });
      });
    }

    const categoryOrder = { '商品': 0, '全员特典': 1, '手速礼': 2, '宣团礼': 3 };
    products.sort((a, b) => {
      const co = (categoryOrder[a.category] || 9) - (categoryOrder[b.category] || 9);
      if (co !== 0) return co;
      return b.qty - a.qty || b.amount - a.amount;
    });

    // 10) 组合统计：严格按合并后账号的最终型号和件数归类
    const sortLabels = (labels) => {
      labels.sort((a, b) => {
        const ia = specOrderMap.has(a) ? specOrderMap.get(a) : 9999;
        const ib = specOrderMap.has(b) ? specOrderMap.get(b) : 9999;
        if (ia !== ib) return ia - ib;
        return a.localeCompare(b, 'zh-CN');
      });
      return labels;
    };

    const formatComboQty = (q) => {
      const r = round2(q);
      return Number.isInteger(r) ? String(r) : r.toFixed(2);
    };

    const comboMap = new Map();

    accounts.forEach((acc) => {
      const qtyMap = new Map();

      acc.orders.forEach((o) => {
        o.models.forEach((md) => {
          const label = cleanModelLabel(md.label);
          if (!label) return;
          const q = Number(md.qty) || 0;
          if (q <= 0) return;
          qtyMap.set(label, (qtyMap.get(label) || 0) + q);
        });
      });

      const entries = Array.from(qtyMap.entries())
        .map(([label, qty]) => ({ label, qty: round2(qty) }))
        .filter((x) => x.qty > 0.0001);

      if (!entries.length) return;

      const labels = sortLabels(entries.map((e) => e.label));
      const entryMap = new Map(entries.map((e) => [e.label, e.qty]));
      const qtys = labels.map((l) => entryMap.get(l));

      const firstQty = qtys[0];
      const isUniform = qtys.every((q) => Math.abs(q - firstQty) < 0.005);

      let key = '';
      let setsContribution = 0;

      if (isUniform) {
        // 数目统一：标准组合，不带数量，套数 = 统一件数
        key = labels.join(' + ');
        setsContribution = firstQty;
      } else {
        // 数目不统一：单独列一条带数量的组合，记 1 套
        key = labels.map((l) => `${l}*${formatComboQty(entryMap.get(l))}`).join('，');
        setsContribution = 1;
      }

      if (!comboMap.has(key)) {
        comboMap.set(key, {
          combo: key,
          labels: labels.slice(),
          accountCount: 0,
          sets: 0,
          totalAmount: 0,
          accounts: []
        });
      }

      const c = comboMap.get(key);
      c.accountCount += 1;
      c.sets += setsContribution;
      c.totalAmount += acc.totalAmount;
      c.accounts.push(acc.accountDisplay);
    });

    const combos = Array.from(comboMap.values())
      .map((c) => ({
        combo: c.combo,
        labels: c.labels,
        accountCount: c.accountCount,
        sets: round2(c.sets),
        totalAmount: round2(c.totalAmount),
        ratio: accounts.length ? round2((c.accountCount / accounts.length) * 100) : 0,
        sampleAccounts: c.accounts.slice(0, 5)
      }))
      .sort((a, b) => b.sets - a.sets || b.accountCount - a.accountCount || b.totalAmount - a.totalAmount);

    const totalAmount = round2(accounts.reduce((s, a) => s + a.totalAmount, 0));
    const totalQty = round2(accounts.reduce((s, a) => s + a.totalQty, 0));
    const uniqueOrders = new Set(validOrders.map((o) => o.orderId)).size;

    state.report = {
      accounts,
      products,
      combos,
      validOrders,
      summary: {
        accountCount: accounts.length,
        orderCount: uniqueOrders,
        totalQty,
        totalAmount,
        topupTotal
      },
      options,
      topupCfg,
      showTopupCol,
      showBonusCol,
      showSpeedCol,
      showPromoCol,
      validBonusItems,
      validSpeedItems,
      validPromoItems
    };

    renderReport();
    resultCard.classList.remove('hidden');
    resultCard.scrollIntoView({ behavior: 'smooth', block: 'start' });
    markDirty(true);
  }

  // ================= 渲染报表 =================
  function renderReport() {
    if (!state.report) return;
    const { summary, showTopupCol } = state.report;

    summaryGrid.innerHTML = `
      <div class="summary-card">
        <div class="label">合并后账号数</div>
        <div class="value">${summary.accountCount}</div>
      </div>
      <div class="summary-card">
        <div class="label">涉及有效订单数</div>
        <div class="value">${summary.orderCount}</div>
      </div>
      <div class="summary-card">
        <div class="label">有效商品总件数</div>
        <div class="value">${summary.totalQty}</div>
      </div>
      <div class="summary-card">
        <div class="label">商品总收入</div>
        <div class="value money">${formatMoney(summary.totalAmount)}</div>
      </div>
      ${showTopupCol ? `
      <div class="summary-card">
        <div class="label">补邮合计</div>
        <div class="value money">${formatMoney(summary.topupTotal)}</div>
      </div>` : ''}
    `;

    renderAccounts();
    renderProducts();
    renderCombos();
    renderDetails();
  }

  function renderAccounts() {
    const accounts = state.report.accounts;
    const showTopupCol = state.report.showTopupCol;
    const showBonusCol = state.report.showBonusCol;
    const showSpeedCol = state.report.showSpeedCol;
    const showPromoCol = state.report.showPromoCol;
    const topupCfg = state.report.topupCfg;
    const keyword = searchBox.value.trim().toLowerCase();

    const filtered = accounts.filter((acc) => {
      if (!keyword) return true;
      const text = [
        acc.accountDisplay, acc.orderIdText, acc.receiver, acc.phone,
        acc.address, acc.modelText, acc.bonusText, acc.speedGiftText,
        acc.promoGiftText, acc.topupText
      ].join(' ').toLowerCase();
      return text.includes(keyword);
    });

    if (!filtered.length) {
      panelAccounts.innerHTML = `<div class="empty-tip">没有匹配的账号记录</div>`;
      return;
    }

    const colCount =
      9 + (showTopupCol ? 1 : 0) + (showBonusCol ? 1 : 0) +
      (showSpeedCol ? 1 : 0) + (showPromoCol ? 1 : 0);

    let html = `
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>下单账号</th>
              <th>订单编号</th>
              <th>收货人姓名</th>
              <th>收货人手机号</th>
              ${showTopupCol ? '<th>补邮</th>' : ''}
              <th>收货地址</th>
              <th>商品型号和件数</th>
              ${showBonusCol ? '<th>全员特典</th>' : ''}
              ${showSpeedCol ? '<th>手速礼</th>' : ''}
              ${showPromoCol ? '<th>宣团礼</th>' : ''}
              <th>支付时间</th>
              <th class="num">实际收入</th>
              <th>明细</th>
            </tr>
          </thead>
          <tbody>
    `;

    filtered.forEach((acc, idx) => {
      let rowClass = '';
      if (showTopupCol) {
        if (topupCfg.unpaidRed && !acc.topupPaid) {
          rowClass = 'row-unpaid-red';
        } else if (topupCfg.mismatchYellow && acc.topupPaid && acc.topupMismatch) {
          rowClass = 'row-mismatch-yellow';
        }
      }

      html += `
        <tr class="${rowClass}" data-acc-index="${idx}">
          <td class="account-name">${escapeHtml(acc.accountDisplay)}</td>
          <td class="wrap"><div class="order-ids">${escapeHtml(acc.orderIdText)}</div></td>
          <td>${escapeHtml(acc.receiver || '—')}</td>
          <td>${escapeHtml(acc.phone || '—')}</td>
          ${showTopupCol ? `<td class="topup-cell">${escapeHtml(acc.topupText || '未补邮')}</td>` : ''}
          <td class="wrap">${escapeHtml(acc.address || '—')}</td>
          <td class="wrap"><div class="model-text">${escapeHtml(acc.modelText)}</div></td>
          ${showBonusCol ? `<td class="gift-cell">${escapeHtml(acc.bonusText || '')}</td>` : ''}
          ${showSpeedCol ? `<td class="gift-cell">${escapeHtml(acc.speedGiftText || '')}</td>` : ''}
          ${showPromoCol ? `<td class="gift-cell">${escapeHtml(acc.promoGiftText || '')}</td>` : ''}
          <td>${escapeHtml(acc.payTimeText || '—')}</td>
          <td class="num money">${formatMoney(acc.totalAmount)}</td>
          <td><button class="btn small btn-toggle" data-idx="${idx}">展开</button></td>
        </tr>
      `;
    });

    html += `</tbody></table></div>`;
    panelAccounts.innerHTML = html;

    panelAccounts.querySelectorAll('.btn-toggle').forEach((btn) => {
      btn.addEventListener('click', () => {
        const idx = Number(btn.dataset.idx);
        const tr = panelAccounts.querySelector(`tr[data-acc-index="${idx}"]`);
        const next = tr.nextElementSibling;
        if (next && next.classList.contains('detail-row')) {
          next.remove();
          btn.textContent = '展开';
          return;
        }
        btn.textContent = '收起';
        const detailTr = document.createElement('tr');
        detailTr.className = 'detail-row';
        const acc = filtered[idx];
        detailTr.innerHTML = `<td colspan="${colCount}">${renderAccountDetailHtml(acc)}</td>`;
        tr.parentNode.insertBefore(detailTr, tr.nextSibling);
      });
    });
  }

  function renderAccountDetailHtml(acc) {
    if (!acc.orders || !acc.orders.length) return '<div class="empty-tip">无订单明细</div>';

    const showTopupCol = state.report?.showTopupCol;
    const showBonusCol = state.report?.showBonusCol;
    const showSpeedCol = state.report?.showSpeedCol;
    const showPromoCol = state.report?.showPromoCol;

    const giftSummaryParts = [];

    if (showTopupCol) {
      if (acc.topupPaid) {
        let topupInfo = `补邮：${formatMoney(acc.topupAmount)}（应付：${formatMoney(acc.topupExpected)}`;
        if (acc.topupSpecial) topupInfo += '，特殊地区';
        if (acc.topupMismatch) topupInfo += '，金额不匹配';
        topupInfo += '）';
        if (acc.originalAddress && acc.originalAddress !== acc.address) {
          topupInfo += `；地址已替换：${escapeHtml(acc.originalAddress)} → ${escapeHtml(acc.address)}`;
        }
        if (acc.originalReceiver && acc.originalReceiver !== acc.receiver) {
          topupInfo += `；姓名已替换：${escapeHtml(acc.originalReceiver)} → ${escapeHtml(acc.receiver)}`;
        }
        if (acc.originalPhone && acc.originalPhone !== acc.phone) {
          topupInfo += `；手机已替换：${escapeHtml(acc.originalPhone)} → ${escapeHtml(acc.phone)}`;
        }
        giftSummaryParts.push(topupInfo);
      } else {
        giftSummaryParts.push('补邮：未补邮');
      }
    }

    if (showBonusCol && acc.bonusText) {
      giftSummaryParts.push(`全员特典：${escapeHtml(acc.bonusText)}`);
    }
    if (showSpeedCol) {
      giftSummaryParts.push(`手速礼：${acc.speedGiftText ? escapeHtml(acc.speedGiftText) : '无'}`);
    }
    if (showPromoCol) {
      giftSummaryParts.push(`宣团礼：${acc.promoGiftText ? escapeHtml(acc.promoGiftText) : '无'}`);
    }

    const ordersHtml = acc.orders.map((o) => {
      const modelText = o.models.map((md) => {
        const q = round2(md.qty);
        const qtyText = Number.isInteger(q) ? String(q) : q.toFixed(2);
        return `${cleanModelLabel(md.label)}*${qtyText}`;
      }).join('，');

      const modelChips = o.models.map((md) => {
        const q = round2(md.qty);
        const qtyText = Number.isInteger(q) ? String(q) : q.toFixed(2);
        return `<span class="item-chip">${escapeHtml(cleanModelLabel(md.label))}*${escapeHtml(qtyText)}</span>`;
      }).join('');

      const rawChips = o.rawDetailItems.map((r) => {
        const removed =
          r.partialRemoved ||
          r.qtyDelta <= 0 ||
          (r.refundStatus && /退款|售后|退货/.test(r.refundStatus) && r.qtyDelta < 0);
        const q = round2(r.qty);
        const qtyText = Number.isInteger(q) ? String(q) : q.toFixed(2);
        return `<span class="item-chip ${removed ? 'removed' : ''}">${escapeHtml(cleanModelLabel(r.model))}*${escapeHtml(qtyText)}</span>`;
      }).join('');

      const partialRemovedText = o.partialRemovedList && o.partialRemovedList.length
        ? o.partialRemovedList.map((x) => `${cleanModelLabel(x.model)}*${x.qty}`).join('，')
        : '';

      const partialTip = o.partialDiff > 0
        ? `<span style="color:#b45309;font-weight:600;">部分退款差额：-${formatMoney(o.partialDiff)}${partialRemovedText ? `（已剔除：${escapeHtml(partialRemovedText)}）` : ''}</span>`
        : '';

      const noteTip = o.sellerNotes
        ? `<span style="color:#334155;font-weight:500;">卖家备注：${escapeHtml(o.sellerNotes)}</span>`
        : '';

      return `
        <div class="detail-order">
          <div class="detail-order-head">
            订单号：${escapeHtml(o.orderIdRaw || o.orderId)}
            <span>支付时间：${escapeHtml(formatTime(o.payTime) || '—')}</span>
            <span>订单净实收：${formatMoney(o.netAmount)}</span>
            <span>原始商品行：${o.originalRowCount} 行</span>
            ${partialTip}
            ${noteTip}
          </div>
          <div class="detail-items">${modelChips || '<span class="detail-meta">无有效商品</span>'}</div>
          <div class="detail-meta">
            本单汇总：${escapeHtml(modelText || '无')}
            <br>
            原始行：${rawChips || '无'}
            <br>
            状态/售后：${escapeHtml(
              o.detailRows.map((r) => `${cleanModelLabel(r.model)}: ${r.status || ''} ${r.refundStatus || ''}`.trim()).join('，')
            )}
          </div>
        </div>
      `;
    }).join('');

    return `
      <div class="detail-box">
        <h4>该账号合并前订单明细</h4>
        ${giftSummaryParts.length ? `<div class="detail-meta" style="margin-bottom:10px;">${giftSummaryParts.join('　｜　')}</div>` : ''}
        ${ordersHtml}
      </div>
    `;
  }

  function renderProducts() {
    const products = state.report.products;
    const keyword = searchBox.value.trim().toLowerCase();

    const filtered = products.filter((p) => {
      if (!keyword) return true;
      return `${p.category} ${p.label}`.toLowerCase().includes(keyword);
    });

    if (!filtered.length) {
      panelProducts.innerHTML = `<div class="empty-tip">没有匹配的商品型号或赠品</div>`;
      return;
    }

    const rowsHtml = filtered.map((p) => `
      <tr>
        <td>${escapeHtml(p.category || '商品')}</td>
        <td class="account-name">${escapeHtml(p.label)}</td>
        <td class="num">${p.qty}</td>
        <td class="num money">${formatMoney(p.amount)}</td>
        <td class="num">${p.accountCount}</td>
        <td class="num">${p.orderCount === '' || p.orderCount === null || p.orderCount === undefined ? '—' : p.orderCount}</td>
      </tr>
    `).join('');

    panelProducts.innerHTML = `
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>类别</th>
              <th>商品型号 / 赠品名称</th>
              <th class="num">实际下单总件数 / 赠送总数</th>
              <th class="num">总实收金额</th>
              <th class="num">涉及账号数</th>
              <th class="num">涉及订单数</th>
            </tr>
          </thead>
          <tbody>${rowsHtml}</tbody>
        </table>
      </div>
    `;
  }

  function renderCombos() {
    if (!panelCombos) return;
    const combos = state.report.combos || [];
    const keyword = searchBox.value.trim().toLowerCase();

    const filtered = combos.filter((c) => {
      if (!keyword) return true;
      const text = `${c.combo} ${(c.sampleAccounts || []).join(' ')}`.toLowerCase();
      return text.includes(keyword);
    });

    if (!filtered.length) {
      panelCombos.innerHTML = `<div class="empty-tip">没有匹配的组合</div>`;
      return;
    }

    const rowsHtml = filtered.map((c) => `
      <tr>
        <td class="wrap"><div class="model-text">${escapeHtml(c.combo)}</div></td>
        <td class="num">${c.sets}</td>
        <td class="num">${c.accountCount}</td>
        <td class="num">${c.ratio}%</td>
        <td class="num money">${formatMoney(c.totalAmount)}</td>
        <td class="wrap">${escapeHtml(c.sampleAccounts.join('、'))}${c.accountCount > 5 ? ` 等 ${c.accountCount} 人` : ''}</td>
      </tr>
    `).join('');

    panelCombos.innerHTML = `
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>购买组合</th>
              <th class="num">套数</th>
              <th class="num">账号数</th>
              <th class="num">占比</th>
              <th class="num">商品总收入</th>
              <th>示例账号</th>
            </tr>
          </thead>
          <tbody>
            ${rowsHtml}
          </tbody>
        </table>
      </div>
    `;
  }

  function renderDetails() {
    const accounts = state.report.accounts;
    const keyword = searchBox.value.trim().toLowerCase();

    const filtered = accounts.filter((acc) => {
      if (!keyword) return true;
      const text = [
        acc.accountDisplay, acc.orderIdText, acc.receiver, acc.phone,
        acc.modelText, acc.bonusText, acc.speedGiftText, acc.promoGiftText, acc.topupText
      ].join(' ').toLowerCase();
      return text.includes(keyword);
    });

    if (!filtered.length) {
      panelDetails.innerHTML = `<div class="empty-tip">没有匹配的明细</div>`;
      return;
    }

    let html = `
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>下单账号</th>
              <th>订单编号</th>
              <th>商品型号</th>
              <th class="num">净数量</th>
              <th class="num">分摊实收金额</th>
              <th>支付时间</th>
              <th>状态/售后</th>
            </tr>
          </thead>
          <tbody>
    `;

    filtered.forEach((acc) => {
      acc.orders.forEach((o) => {
        o.models.forEach((md, i) => {
          const statusText = o.detailRows
            .filter((r) => r.model === md.label)
            .map((r) => `${r.status || ''} ${r.refundStatus || ''}`.trim())
            .filter(Boolean)
            .join('；');

          html += `
            <tr>
              <td>${i === 0 ? escapeHtml(acc.accountDisplay) : ''}</td>
              <td>${escapeHtml(o.orderIdRaw || o.orderId)}</td>
              <td>${escapeHtml(md.label)}</td>
              <td class="num">${md.qty}</td>
              <td class="num money">${formatMoney(md.amount)}</td>
              <td>${escapeHtml(formatTime(o.payTime) || '—')}</td>
              <td class="wrap raw-status">${escapeHtml(statusText || '—')}</td>
            </tr>
          `;
        });
      });
    });

    html += `</tbody></table></div>`;
    panelDetails.innerHTML = html;
  }

  // ================= Tab 与搜索 =================
  document.querySelectorAll('.tab').forEach((tab) => {
    tab.addEventListener('click', () => {
      document.querySelectorAll('.tab').forEach((t) => t.classList.remove('active'));
      tab.classList.add('active');
      const target = tab.dataset.tab;
      panelAccounts.classList.toggle('hidden', target !== 'accounts');
      panelProducts.classList.toggle('hidden', target !== 'products');
      panelCombos.classList.toggle('hidden', target !== 'combos');
      panelDetails.classList.toggle('hidden', target !== 'details');
    });
  });

  searchBox.addEventListener('input', () => {
    if (!state.report) return;
    renderAccounts();
    renderProducts();
    renderCombos();
    renderDetails();
  });

  // ================= Excel 行样式 =================
  function applyExcelRowStyle(ws, rowIdx, colCount, type) {
    if (!ws || !window.XLSX) return;
    const fillColor = type === 'red' ? 'FEE2E2' : 'FEF3C7';
    const fontColor = type === 'red' ? '991B1B' : '92400E';

    for (let c = 0; c < colCount; c++) {
      const addr = XLSX.utils.encode_cell({ r: rowIdx, c });
                  if (!ws[addr]) ws[addr] = { t: 's', v: '' };
            ws[addr].s = {
              fill: { patternType: 'solid', fgColor: { rgb: fillColor } },
              font: { color: { rgb: fontColor } }
            };
    }
  }

  // ================= 导出 Excel =================
  $('btnExport').addEventListener('click', () => {
    if (!state.report) {
      alert('请先生成合并报表');
      return;
    }
    if (!window.XLSX) {
      alert('Excel 导出库未加载成功，请检查网络后重试。');
      return;
    }

    const {
      accounts, products, combos, summary,
      showTopupCol, showBonusCol, showSpeedCol, showPromoCol,
      validBonusItems, validSpeedItems, validPromoItems,
      topupCfg
    } = state.report;

    const now = new Date();
    const pad = (n) => String(n).padStart(2, '0');
    const stamp = `${now.getFullYear()}${pad(now.getMonth() + 1)}${pad(now.getDate())}_${pad(now.getHours())}${pad(now.getMinutes())}`;

    const wb = XLSX.utils.book_new();

    // Sheet1 总览
    const overviewAoa = [
      ['VD开团助手 - 订单合并整理报表'],
      ['导出时间', now.toLocaleString()],
      ['数据来源文件', state.fileName],
      [],
      ['指标', '数值'],
      ['合并后账号数', summary.accountCount],
      ['涉及有效订单数', summary.orderCount],
      ['有效商品总件数', summary.totalQty],
      ['商品总收入', summary.totalAmount]
    ];

    if (showTopupCol) {
      overviewAoa.push(['补邮合计', summary.topupTotal]);
    }
    if (showBonusCol) {
      overviewAoa.push(['全员特典', validBonusItems.map((x) => `${x.name}*${x.qty}`).join('，')]);
    }
    if (showSpeedCol) {
      overviewAoa.push(['手速礼', validSpeedItems.map((x) => `${x.name}*${x.qty}`).join('，')]);
    }
    if (showPromoCol) {
      overviewAoa.push(['宣团礼', validPromoItems.map((x) => `${x.name}*${x.qty}`).join('，')]);
    }

    const ws1 = XLSX.utils.aoa_to_sheet(overviewAoa);
    ws1['!cols'] = [{ wch: 22 }, { wch: 36 }];
    XLSX.utils.book_append_sheet(wb, ws1, '报表总览');

    // Sheet2 账号合并报表
    const accountHeaders = [
      '下单账号', '订单编号', '收货人姓名', '收货人手机号'
    ];
    if (showTopupCol) accountHeaders.push('补邮');
    accountHeaders.push('收货地址', '商品型号和件数');
    if (showBonusCol) accountHeaders.push('全员特典');
    if (showSpeedCol) accountHeaders.push('手速礼');
    if (showPromoCol) accountHeaders.push('宣团礼');
    accountHeaders.push('支付时间', '实际收入');

    const accountAoa = [accountHeaders];

    accounts.forEach((acc) => {
      const row = [
        acc.accountDisplay,
        acc.orderIdText,
        acc.receiver,
        acc.phone
      ];
      if (showTopupCol) row.push(acc.topupText || '未补邮');
      row.push(acc.address, acc.modelText);
      if (showBonusCol) row.push(acc.bonusText || '');
      if (showSpeedCol) row.push(acc.speedGiftText || '');
      if (showPromoCol) row.push(acc.promoGiftText || '');
      row.push(acc.payTimeText, acc.totalAmount);
      accountAoa.push(row);
    });

    const ws2 = XLSX.utils.aoa_to_sheet(accountAoa);
    const cols2 = [
      { wch: 20 }, { wch: 38 }, { wch: 14 }, { wch: 16 }
    ];
    if (showTopupCol) cols2.push({ wch: 14 });
    cols2.push({ wch: 40 }, { wch: 46 });
    if (showBonusCol) cols2.push({ wch: 24 });
    if (showSpeedCol) cols2.push({ wch: 24 });
    if (showPromoCol) cols2.push({ wch: 24 });
    cols2.push({ wch: 20 }, { wch: 14 });
    ws2['!cols'] = cols2;

    // 红黄样式
    if (showTopupCol) {
      accounts.forEach((acc, i) => {
        let type = '';
        if (topupCfg.unpaidRed && !acc.topupPaid) {
          type = 'red';
        } else if (topupCfg.mismatchYellow && acc.topupPaid && acc.topupMismatch) {
          type = 'yellow';
        }
        if (type) {
          applyExcelRowStyle(ws2, i + 1, accountHeaders.length, type);
        }
      });
    }

    XLSX.utils.book_append_sheet(wb, ws2, '账号合并报表');

    // Sheet3 按商品统计
    const productAoa = [
      ['类别', '商品型号/赠品名称', '实际下单总件数/赠送总数', '总实收金额', '涉及账号数', '涉及订单数']
    ];
    products.forEach((p) => {
      productAoa.push([
        p.category || '商品',
        p.label,
        p.qty,
        p.amount,
        p.accountCount,
        p.orderCount === '' ? '' : p.orderCount
      ]);
    });

    const ws3 = XLSX.utils.aoa_to_sheet(productAoa);
    ws3['!cols'] = [
      { wch: 14 }, { wch: 32 }, { wch: 20 },
      { wch: 16 }, { wch: 14 }, { wch: 14 }
    ];
    XLSX.utils.book_append_sheet(wb, ws3, '按商品统计');

    // Sheet4 组合统计
    const comboAoa = [
      ['购买组合', '套数', '账号数', '占比', '商品总收入', '示例账号']
    ];
    (combos || []).forEach((c) => {
      comboAoa.push([
        c.combo,
        c.sets,
        c.accountCount,
        `${c.ratio}%`,
        c.totalAmount,
        c.sampleAccounts.join('、')
      ]);
    });

    const wsCombo = XLSX.utils.aoa_to_sheet(comboAoa);
    wsCombo['!cols'] = [
      { wch: 56 },
      { wch: 12 },
      { wch: 10 },
      { wch: 12 },
      { wch: 14 },
      { wch: 36 }
    ];
    XLSX.utils.book_append_sheet(wb, wsCombo, '组合统计');

    // Sheet5 合并明细核对
    const detailAoa = [
      ['下单账号', '订单编号', '商品型号', '净数量', '分摊实收金额', '支付时间', '订单内状态/售后']
    ];
    accounts.forEach((acc) => {
      acc.orders.forEach((o) => {
        o.models.forEach((md) => {
          const statusText = o.detailRows
            .filter((r) => r.model === md.label)
            .map((r) => `${r.status || ''} ${r.refundStatus || ''}`.trim())
            .filter(Boolean)
            .join('；');
          detailAoa.push([
            acc.accountDisplay,
            o.orderIdRaw || o.orderId,
            md.label,
            md.qty,
            md.amount,
            formatTime(o.payTime),
            statusText
          ]);
        });
      });
    });

    const ws4 = XLSX.utils.aoa_to_sheet(detailAoa);
    ws4['!cols'] = [
      { wch: 20 }, { wch: 24 }, { wch: 24 },
      { wch: 12 }, { wch: 16 }, { wch: 20 }, { wch: 28 }
    ];
    XLSX.utils.book_append_sheet(wb, ws4, '合并明细核对');

    XLSX.writeFile(wb, `VD开团助手_${stamp}.xlsx`);
  });

  // ================= 初始化 =================
  renderTopupRegions();
  renderSpecPriceTable();
  renderBonusItems();
  renderSpeedGiftItems();
  renderPromoGiftItems();

  function updateSpecConfigUI() {
    const enabled = optEnableSpecConfig && optEnableSpecConfig.checked;
    if (specConfigContent) {
      specConfigContent.classList.toggle('hidden', !enabled);
    }
    if (btnAddPriceRow) {
      btnAddPriceRow.disabled = !enabled;
    }
  }

  function updateTopupConfigUI() {
    const enabled = optEnableTopup && optEnableTopup.checked;
    if (topupConfigContent) {
      topupConfigContent.classList.toggle('hidden', !enabled);
    }
  }

  updateBonusUI();
  updateSpeedGiftUI();
  updatePromoGiftUI();
  updateSpecConfigUI();
  updateTopupConfigUI();

  // ================= 存档系统 =================
  const STORAGE_KEY = 'vd_group_saves_v1';

  const btnNewEl = $('btnNew');
  const btnArchiveNavEl = $('btnArchiveNav');
  const btnSaveEl = $('btnSave');
  const currentSaveNameEl = $('currentSaveName');
  const workbenchViewEl = $('workbenchView');
  const archiveViewEl = $('archiveView');
  const archiveListEl = $('archiveList');
  const btnImportBackupEl = $('btnImportBackup');
  const btnExportBackupEl = $('btnExportBackup');
  const importBackupInputEl = $('importBackupInput');

  const saveModalEl = $('saveModal');
  const btnCloseSaveModalEl = $('btnCloseSaveModal');
  const btnCancelSaveEl = $('btnCancelSave');
  const btnConfirmSaveEl = $('btnConfirmSave');
  const saveNameInputEl = $('saveNameInput');
  const saveNameHintEl = $('saveNameHint');
  const saveSummaryTextEl = $('saveSummaryText');
  const saveExistingListEl = $('saveExistingList');
  const overwriteConfirmBoxEl = $('overwriteConfirmBox');

  let archiveViewVisible = false;

  function loadSavesFromStorage() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (!raw) return [];
      const arr = JSON.parse(raw);
      return Array.isArray(arr) ? arr : [];
    } catch (e) {
      console.error('读取存档失败', e);
      return [];
    }
  }

  function persistSaves() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(saves));
      return true;
    } catch (e) {
      console.error(e);
      alert('存档保存失败：浏览器本地存储空间不足。请导出备份并删除部分旧存档后重试。');
      return false;
    }
  }

  function genSaveId() {
    return 's_' + Date.now() + '_' + Math.random().toString(36).slice(2, 7);
  }

  function hasAnyData() {
    if (state.rawRows.length) return true;
    if (state.topup.rawRows.length) return true;
    if (state.headers.length) return true;
    if (state.specConfig.length) return true;
    if (state.bonusItems.length || state.speedGiftItems.length || state.promoGiftItems.length) return true;
    if (state.topup.regions.length) return true;
    return false;
  }

  function markDirty(v = true) {
    if (isRestoring) return;
    isDirty = !!v;
    updateCurrentSaveLabel();
  }

  function clearCurrentSaveLink() {
    currentSaveId = null;
    currentSaveName = '';
  }

  function updateCurrentSaveLabel() {
    if (!currentSaveNameEl) return;
    if (currentSaveName) {
      currentSaveNameEl.textContent = `当前：${currentSaveName}${isDirty ? '（未保存修改）' : ''}`;
    } else {
      currentSaveNameEl.textContent = '当前：未保存';
    }
  }

  function showWorkbenchView() {
    archiveViewVisible = false;
    if (workbenchViewEl) workbenchViewEl.classList.remove('hidden');
    if (archiveViewEl) archiveViewEl.classList.add('hidden');
    if (btnSaveEl) btnSaveEl.classList.remove('hidden');
    if (btnArchiveNavEl) btnArchiveNavEl.classList.remove('active');
    updateCurrentSaveLabel();
  }

  function showArchiveView() {
    archiveViewVisible = true;
    if (workbenchViewEl) workbenchViewEl.classList.add('hidden');
    if (archiveViewEl) archiveViewEl.classList.remove('hidden');
    if (btnSaveEl) btnSaveEl.classList.add('hidden');
    if (btnArchiveNavEl) btnArchiveNavEl.classList.add('active');
    renderArchiveList();
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function formatArchiveTime(iso) {
    if (!iso) return '—';
    const d = new Date(iso);
    if (isNaN(d)) return String(iso);
    return formatTime(d);
  }

  function summarizeSaveData(data) {
    if (state.report && state.report.summary) {
      const s = state.report.summary;
      return {
        hasReport: true,
        accountCount: s.accountCount,
        orderCount: s.orderCount,
        totalQty: s.totalQty,
        totalAmount: s.totalAmount,
        topupTotal: s.topupTotal || 0,
        rawRecords: state.rawRows.length
      };
    }
    return {
      hasReport: false,
      rawRecords: (data && data.main && data.main.rawRows) ? data.main.rawRows.length : state.rawRows.length
    };
  }

  function captureSaveData() {
    const ui = {
      excludeCancel: $('optExcludeCancel').checked,
      excludeRefund: $('optExcludeRefund').checked,
      modelMode: modelModeSelect.value,
      enableSpecConfig: optEnableSpecConfig ? optEnableSpecConfig.checked : false,
      enableBonus: optEnableBonus.checked,
      enableSpeedGift: optEnableSpeedGift.checked,
      enablePromoGift: optEnablePromoGift.checked,
      enableTopup: optEnableTopup ? optEnableTopup.checked : false,
      topupNormalAmount: topupNormalAmount.value,
      topupUnpaidRed: optTopupUnpaidRed.checked,
      topupMismatchYellow: optTopupMismatchYellow.checked,
      speedGiftMode: speedGiftMode.value,
      speedGiftDeadline: speedGiftDeadline.value,
      speedGiftTopN: speedGiftTopN.value,
      speedGiftRankBasis: speedGiftRankBasis.value
    };

    const raw = {
      main: {
        fileName: state.fileName,
        headers: state.headers,
        rawRows: state.rawRows,
        mapping: state.mapping
      },
      specConfig: state.specConfig,
      bonusItems: state.bonusItems,
      speedGiftItems: state.speedGiftItems,
      promoGiftItems: state.promoGiftItems,
      topup: {
        fileName: state.topup.fileName,
        headers: state.topup.headers,
        rawRows: state.topup.rawRows,
        mapping: state.topup.mapping,
        regions: state.topup.regions
      },
      ui
    };

    try {
      return JSON.parse(JSON.stringify(raw));
    } catch (e) {
      console.error(e);
      return raw;
    }
  }

  function renderArchiveList() {
    if (!archiveListEl) return;
    if (!saves.length) {
      archiveListEl.innerHTML = `<div class="empty-tip">还没有存档。点击顶部「新建」进入工作台，配置完成后点击右上角「保存」即可。</div>`;
      return;
    }

    const sorted = saves.slice().sort((a, b) => {
      const ta = new Date(a.updatedAt || 0).getTime();
      const tb = new Date(b.updatedAt || 0).getTime();
      return tb - ta;
    });

    archiveListEl.innerHTML = sorted.map((s) => {
      const sum = s.summary || {};
      let summaryText = '';
      if (sum.hasReport) {
        summaryText = `账号 ${sum.accountCount || 0} · 订单 ${sum.orderCount || 0} · 商品收入 ${formatMoney(sum.totalAmount || 0)}`;
        if (sum.topupTotal) summaryText += ` · 补邮 ${formatMoney(sum.topupTotal)}`;
      } else {
        summaryText = `原始记录 ${sum.rawRecords || 0} 条 · 尚未生成报表`;
      }
      const activeCls = s.id === currentSaveId ? ' active' : '';
      return `
        <div class="archive-card${activeCls}" data-id="${escapeHtml(s.id)}">
          <div class="archive-main">
            <div class="archive-title">${escapeHtml(s.name || '未命名存档')} ${s.id === currentSaveId ? '<span class="badge">当前</span>' : ''}</div>
            <div class="archive-meta">最后修改：${escapeHtml(formatArchiveTime(s.updatedAt))}</div>
            <div class="archive-summary">${escapeHtml(summaryText)}</div>
          </div>
          <div class="archive-ops">
            <button type="button" class="archive-link-btn" data-id="${escapeHtml(s.id)}" title="生成/管理云端核对外链">
              <svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                <path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"></path>
                <path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"></path>
              </svg>
            </button>
            <button type="button" class="archive-del" data-id="${escapeHtml(s.id)}" title="删除存档">×</button>
          </div>
        </div>
      `;
    }).join('');

    archiveListEl.querySelectorAll('.archive-card').forEach((card) => {
      card.addEventListener('click', (e) => {
        if (e.target.closest('.archive-del')) return;
        openSave(card.dataset.id);
      });
    });

    archiveListEl.querySelectorAll('.archive-link-btn').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        openPublishForSave(btn.dataset.id);
      });
    });

    archiveListEl.querySelectorAll('.archive-del').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        deleteSave(btn.dataset.id);
      });
    });
  }

  async function deleteSave(id) {
    const target = saves.find((s) => s.id === id);
    if (!target) return;

    const hasCloud = !!(target.publishInfo && target.publishInfo.token);
    const msg = hasCloud
      ? `确定删除存档「${target.name}」吗？\n该存档已生成云端外链，删除将同时删除云端外链数据，买家打开会提示不存在。`
      : `确定删除存档「${target.name}」吗？删除后无法恢复。`;
    if (!confirm(msg)) return;

    if (hasCloud) {
      const pass = localStorage.getItem('vd_publish_pass') || '';
      try {
        await callSupabaseRpc('vd_delete_group', {
          p_token: target.publishInfo.token,
          p_pass: pass
        });
      } catch (err) {
        alert('云端外链删除失败：' + err.message + '\n本地存档仍会继续删除，请稍后确认云端数据。');
      }
    }

    saves = saves.filter((s) => s.id !== id);
    persistSaves();

    if (currentSaveId === id) {
      currentSaveId = null;
      currentSaveName = '';
      markDirty(true);
      updateCurrentSaveLabel();
    }
    renderArchiveList();
  }

  function openSave(id, opts) {
    const save = saves.find((s) => s.id === id);
    if (!save) return;

    if (isDirty) {
      if (!confirm('当前工作台有未保存修改，打开存档将覆盖当前内容，继续吗？')) return;
    }

    let didAutoBuild = false;
    isRestoring = true;

    try {
      const data = JSON.parse(JSON.stringify(save.data || {}));
      const main = data.main || {};
      const topup = data.topup || {};
      const ui = data.ui || {};

      // 主表
      state.fileName = main.fileName || '';
      state.headers = Array.isArray(main.headers) ? main.headers : [];
      state.rawRows = Array.isArray(main.rawRows) ? main.rawRows : [];
      state.mapping = Object.assign({
        account: '', orderId: '', receiver: '', phone: '', address: '',
        product: '', spec: '', qty: '', amount: '', payTime: '',
        status: '', refundStatus: '', refundQty: '', refundAmount: '', sellerNote: ''
      }, main.mapping || {});

      // 配置
      state.specConfig = Array.isArray(data.specConfig) ? data.specConfig : [];
      state.bonusItems = Array.isArray(data.bonusItems) ? data.bonusItems : [];
      state.speedGiftItems = Array.isArray(data.speedGiftItems) ? data.speedGiftItems : [];
      state.promoGiftItems = Array.isArray(data.promoGiftItems) ? data.promoGiftItems : [];

      state.topup = {
        fileName: topup.fileName || '',
        headers: Array.isArray(topup.headers) ? topup.headers : [],
        rawRows: Array.isArray(topup.rawRows) ? topup.rawRows : [],
        mapping: Object.assign({
          account: '', amount: '', address: '', receiver: '', phone: '', payTime: '', status: '', refundStatus: ''
        }, topup.mapping || {}),
        regions: Array.isArray(topup.regions) ? topup.regions : []
      };

      state.report = null;

      // UI 控件
      $('optExcludeCancel').checked = ui.excludeCancel !== false;
      $('optExcludeRefund').checked = ui.excludeRefund !== false;
      modelModeSelect.value = ui.modelMode || 'specFirst';
      if (optEnableSpecConfig) optEnableSpecConfig.checked = !!ui.enableSpecConfig;
      optEnableBonus.checked = !!ui.enableBonus;
      optEnableSpeedGift.checked = !!ui.enableSpeedGift;
      optEnablePromoGift.checked = !!ui.enablePromoGift;
      if (optEnableTopup) optEnableTopup.checked = !!ui.enableTopup;

      topupNormalAmount.value = (ui.topupNormalAmount !== undefined && ui.topupNormalAmount !== null && ui.topupNormalAmount !== '') ? ui.topupNormalAmount : '4';
      optTopupUnpaidRed.checked = ui.topupUnpaidRed !== false;
      optTopupMismatchYellow.checked = ui.topupMismatchYellow !== false;

      speedGiftMode.value = ui.speedGiftMode || 'time';
      speedGiftDeadline.value = ui.speedGiftDeadline || '';
      speedGiftTopN.value = ui.speedGiftTopN !== undefined ? ui.speedGiftTopN : '10';
      speedGiftRankBasis.value = ui.speedGiftRankBasis || 'order';

      updateSpecConfigUI();
      updateTopupConfigUI();
      updateBonusUI();
      updateSpeedGiftUI();
      updatePromoGiftUI();

      // 主表 UI
      if (state.headers.length) {
        renderMapping();
        fileInfo.textContent = `已恢复存档：${save.name}（${state.rawRows.length} 条记录）`;
      } else {
        mapGrid.innerHTML = '';
        fileInfo.textContent = `已恢复存档：${save.name}`;
      }
      mapCard.classList.remove('hidden');

      renderSpecPriceTable();
      renderBonusItems();
      renderSpeedGiftItems();
      renderPromoGiftItems();

      // 补邮 UI
      if (state.topup.rawRows.length) {
        renderTopupMapping();
        topupMapWrap.classList.remove('hidden');
        topupFileInfo.textContent = `已恢复补邮表：${state.topup.fileName || ''}，共 ${state.topup.rawRows.length} 条记录`;
        btnClearTopup.disabled = false;
      } else {
        topupMapWrap.classList.add('hidden');
        topupMapGrid.innerHTML = '';
        topupFileInfo.textContent = '未导入补邮表（报表不显示补邮列）';
        btnClearTopup.disabled = true;
      }
      renderTopupRegions();

      // 清空结果区
      resultCard.classList.add('hidden');
      summaryGrid.innerHTML = '';
      panelAccounts.innerHTML = '';
      panelProducts.innerHTML = '';
      if (typeof panelCombos !== 'undefined' && panelCombos) panelCombos.innerHTML = '';
      panelDetails.innerHTML = '';

      const m = state.mapping;
      const canAutoBuild = state.rawRows.length > 0 &&
        m.account && m.orderId && m.receiver && m.phone && m.address &&
        m.product && m.qty && m.amount && m.payTime;

      if (canAutoBuild) {
        const options = {
          excludeCancel: $('optExcludeCancel').checked,
          excludeRefund: $('optExcludeRefund').checked,
          modelMode: modelModeSelect.value
        };
        buildReport(options);
        didAutoBuild = true;
      }

      currentSaveId = save.id;
      currentSaveName = save.name;
      isDirty = false;
    } catch (err) {
      console.error(err);
      alert('恢复存档失败：' + err.message);
    } finally {
      isRestoring = false;
      updateCurrentSaveLabel();
    }

    if (didAutoBuild && state.report && state.report.summary) {
      save.summary = summarizeSaveData(save.data);
      persistSaves();
    }

    showWorkbenchView();
    if (!didAutoBuild) {
      window.scrollTo({ top: 0, behavior: 'smooth' });
    }

    if (opts && opts.thenOpenPublish) {
      openPublishModal(save.id);
    }
  }

  function openSaveModal() {
    if (!hasAnyData()) {
      alert('当前没有可保存的数据，请先导入订单或配置规则。');
      return;
    }
    pendingOverwriteName = null;
    saveNameInputEl.value = currentSaveName || '';
    saveNameHintEl.textContent = '';
    overwriteConfirmBoxEl.classList.add('hidden');
    btnConfirmSaveEl.textContent = '保存';
    updateSaveModalSummary();
    renderSaveExistingList();
    validateSaveNameInput();
    saveModalEl.classList.remove('hidden');
    saveNameInputEl.focus();
    saveNameInputEl.select();
  }

  function updateSaveModalSummary() {
    if (!saveSummaryTextEl) return;
    if (state.report && state.report.summary) {
      const s = state.report.summary;
      let text = `账号 ${s.accountCount} · 订单 ${s.orderCount} · 商品收入 ${formatMoney(s.totalAmount)}`;
      if (s.topupTotal) text += ` · 补邮 ${formatMoney(s.topupTotal)}`;
      saveSummaryTextEl.textContent = text;
    } else {
      saveSummaryTextEl.textContent = `原始记录 ${state.rawRows.length} 条（尚未生成报表）`;
    }
  }

  function renderSaveExistingList() {
    if (!saveExistingListEl) return;
    const sorted = saves.slice().sort((a, b) => new Date(b.updatedAt || 0) - new Date(a.updatedAt || 0));
    if (!sorted.length) {
      saveExistingListEl.innerHTML = '<span class="muted" style="margin:0;">暂无已有存档</span>';
      return;
    }
    saveExistingListEl.innerHTML = sorted.map((s) => `
      <button type="button" class="save-existing-item" data-name="${escapeHtml(s.name || '')}">
        ${escapeHtml(s.name || '未命名存档')}
      </button>
    `).join('');

    saveExistingListEl.querySelectorAll('.save-existing-item').forEach((btn) => {
      btn.addEventListener('click', () => {
        saveNameInputEl.value = btn.dataset.name;
        validateSaveNameInput();
        saveNameInputEl.focus();
      });
    });
  }

  function validateSaveNameInput() {
    const name = saveNameInputEl.value.trim();
    pendingOverwriteName = null;
    btnConfirmSaveEl.textContent = '保存';
    overwriteConfirmBoxEl.classList.add('hidden');

    if (!name) {
      saveNameHintEl.textContent = '';
      return;
    }
    const existing = saves.find((s) => s.name === name);
    if (existing) {
      saveNameHintEl.textContent = '该名称已存在，点击保存后需再次确认覆盖。';
    } else {
      saveNameHintEl.textContent = '将保存为新存档。';
    }
  }

  function closeSaveModal() {
    saveModalEl.classList.add('hidden');
    pendingOverwriteName = null;
  }

  function confirmSave() {
    const name = saveNameInputEl.value.trim();
    if (!name) {
      saveNameHintEl.textContent = '请输入存档名称';
      saveNameInputEl.focus();
      return;
    }

    const existing = saves.find((s) => s.name === name);

    if (existing && pendingOverwriteName !== name) {
      pendingOverwriteName = name;
      overwriteConfirmBoxEl.classList.remove('hidden');
      btnConfirmSaveEl.textContent = '确认覆盖';
      return;
    }

    const data = captureSaveData();
    const summary = summarizeSaveData(data);
    const now = new Date().toISOString();

    if (existing) {
      existing.name = name;
      existing.data = data;
      existing.summary = summary;
      existing.updatedAt = now;
      currentSaveId = existing.id;
    } else {
      const newSave = {
        id: genSaveId(),
        name,
        createdAt: now,
        updatedAt: now,
        data,
        summary
      };
      saves.push(newSave);
      currentSaveId = newSave.id;
    }

    if (!persistSaves()) return;

    currentSaveName = name;
    isDirty = false;
    updateCurrentSaveLabel();
    closeSaveModal();
    if (archiveViewVisible) renderArchiveList();
    alert('已保存：' + name);
  }

  function exportBackup() {
    const payload = {
      app: 'VD开团助手',
      version: 1,
      exportedAt: new Date().toISOString(),
      saves
    };
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    const now = new Date();
    const pad = (n) => String(n).padStart(2, '0');
    const stamp = `${now.getFullYear()}${pad(now.getMonth() + 1)}${pad(now.getDate())}_${pad(now.getHours())}${pad(now.getMinutes())}`;
    a.href = url;
    a.download = `VD开团助手_存档备份_${stamp}.json`;
    a.click();
    URL.revokeObjectURL(url);
  }

  function handleImportBackupFile(file) {
    const reader = new FileReader();
    reader.onload = function (e) {
      try {
        const obj = JSON.parse(String(e.target.result || ''));
        const list = Array.isArray(obj) ? obj : (obj && Array.isArray(obj.saves) ? obj.saves : null);
        if (!list) throw new Error('备份文件格式不正确');

        if (!confirm(`将导入 ${list.length} 条存档。同名或同 ID 的存档会被覆盖，继续吗？`)) return;

        let count = 0;
        list.forEach((raw) => {
          if (!raw || typeof raw !== 'object') return;
          const now = new Date().toISOString();
          const save = {
            id: raw.id || genSaveId(),
            name: String(raw.name || '未命名存档').trim() || '未命名存档',
            createdAt: raw.createdAt || now,
            updatedAt: raw.updatedAt || raw.createdAt || now,
            data: raw.data || {},
            summary: raw.summary || {}
          };
          const idx = saves.findIndex((s) => s.id === save.id || s.name === save.name);
          if (idx >= 0) saves[idx] = save;
          else saves.push(save);
          count++;
        });

        if (persistSaves()) {
          renderArchiveList();
          alert(`已导入 ${count} 条存档`);
        }
      } catch (err) {
        console.error(err);
        alert('导入备份失败：' + err.message);
      } finally {
        importBackupInputEl.value = '';
      }
    };
    reader.readAsText(file, 'utf-8');
  }

  function initArchiveSystem() {
    saves = loadSavesFromStorage();
    updateCurrentSaveLabel();
    renderArchiveList();

    // 修改跟踪
    document.addEventListener('input', (e) => {
      if (isRestoring) return;
      if (e.target && e.target.id === 'searchBox') return;
      if (e.target.closest && e.target.closest('#workbenchView')) {
        markDirty(true);
      }
    }, true);

    document.addEventListener('change', (e) => {
      if (isRestoring) return;
      if (e.target && e.target.id === 'searchBox') return;
      if (e.target.closest && e.target.closest('#workbenchView')) {
        markDirty(true);
      }
    }, true);

    // 添加 / 删除类按钮点击也会改变数据，但没有 input 事件
    const dirtyClickSelector = [
      '.btn-del-spec',
      '.btn-del-bonus',
      '.btn-del-speed',
      '.btn-del-promo',
      '.btn-del-topup-region',
      '#btnAddPriceRow',
      '#btnAddBonusItem',
      '#btnAddSpeedGiftItem',
      '#btnAddPromoGiftItem',
      '#btnAddTopupRegion',
      '#btnClearTopup'
    ].join(',');

    document.addEventListener('click', (e) => {
      if (isRestoring) return;
      if (e.target.closest && e.target.closest(dirtyClickSelector)) {
        if (e.target.closest('#workbenchView')) markDirty(true);
      }
    }, true);

    btnNewEl.addEventListener('click', () => {
      if (isDirty) {
        if (!confirm('当前工作台有未保存修改，确定新建并清空当前内容吗？')) return;
      }
      resetAll(true);
      showWorkbenchView();
      window.scrollTo({ top: 0, behavior: 'smooth' });
    });

    btnArchiveNavEl.addEventListener('click', () => {
      if (archiveViewVisible) {
        showWorkbenchView();
      } else {
        showArchiveView();
      }
    });

    btnSaveEl.addEventListener('click', openSaveModal);

    btnCloseSaveModalEl.addEventListener('click', closeSaveModal);
    btnCancelSaveEl.addEventListener('click', closeSaveModal);
    btnConfirmSaveEl.addEventListener('click', confirmSave);

    saveModalEl.addEventListener('click', (e) => {
      if (e.target === saveModalEl) closeSaveModal();
    });

    saveNameInputEl.addEventListener('input', validateSaveNameInput);
    saveNameInputEl.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        confirmSave();
      }
    });

    btnExportBackupEl.addEventListener('click', exportBackup);
    btnImportBackupEl.addEventListener('click', () => importBackupInputEl.click());
    importBackupInputEl.addEventListener('change', (e) => {
      if (e.target.files && e.target.files[0]) {
        handleImportBackupFile(e.target.files[0]);
      }
    });
  }

  initArchiveSystem();

  // ================= 云端外链系统 =================
  const SUPABASE_URL = String((window.VD_CONFIG && window.VD_CONFIG.supabaseUrl) || '').replace(/\/+$/, '');
  const SUPABASE_ANON_KEY = String((window.VD_CONFIG && window.VD_CONFIG.supabaseAnonKey) || '');

  const publishModalEl = $('publishModal');
  const publishModalTitleEl = $('publishModalTitle');
  const btnClosePublishModalEl = $('btnClosePublishModal');
  const btnCancelPublishEl = $('btnCancelPublish');
  const btnConfirmPublishEl = $('btnConfirmPublish');
  const publishExistingBoxEl = $('publishExistingBox');
  const publishExistingUrlEl = $('publishExistingUrl');
  const btnCopyExistingUrlEl = $('btnCopyExistingUrl');
  const publishStatusLineEl = $('publishStatusLine');
  const btnShowReconfigEl = $('btnShowReconfig');
  const btnDeactivatePublishEl = $('btnDeactivatePublish');
  const btnActivatePublishEl = $('btnActivatePublish');
  const publishFormBoxEl = $('publishFormBox');
  const publishTitleInputEl = $('publishTitleInput');
  const publishNoteInputEl = $('publishNoteInput');
  const publishShowTopupEl = $('publishShowTopup');
  const publishPassInputEl = $('publishPassInput');
  const publishHintEl = $('publishHint');

  let publishingSaveId = null;
  let publishFormVisible = false;

  function normalizePhone11(raw) {
    let s = String(raw ?? '').replace(/[\s\-()（）]/g, '');
    if (/^\+\d+/.test(s)) s = s.replace(/^\+86/, '').replace(/^86/, '');
    if (/^\d+\.0+$/.test(s)) s = s.replace(/\.0+$/, '');
    return s;
  }

  function generatePublishToken() {
    const chars = 'abcdefghijkmnpqrstuvwxyz23456789';
    let s = 'vd_';
    for (let i = 0; i < 10; i++) {
      s += chars[Math.floor(Math.random() * chars.length)];
    }
    return s;
  }

  function getPublishUrl(token) {
    const base = window.location.href.split('#')[0].split('?')[0].replace(/[^/]*$/, '');
    return `${base}check.html?g=${encodeURIComponent(token)}`;
  }

  async function callSupabaseRpc(fnName, body) {
    if (!SUPABASE_URL || !SUPABASE_ANON_KEY) {
      throw new Error('未配置 Supabase，请检查 config.js');
    }
    const res = await fetch(`${SUPABASE_URL}/rest/v1/rpc/${fnName}`, {
      method: 'POST',
      headers: {
        'apikey': SUPABASE_ANON_KEY,
        'Authorization': `Bearer ${SUPABASE_ANON_KEY}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify(body || {})
    });
    const text = await res.text();
    let data = null;
    try { data = text ? JSON.parse(text) : null; } catch (e) {}
    if (!res.ok) {
      const msg = data && (data.message || data.error || data.hint)
        ? (data.message || data.error || data.hint)
        : text;
      throw new Error(msg || `请求失败 (${res.status})`);
    }
    return data;
  }

  function copyText(text) {
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(text).then(() => {
        alert('链接已复制');
      }).catch(() => {
        fallbackCopy(text);
      });
    } else {
      fallbackCopy(text);
    }
  }

  function fallbackCopy(text) {
    const input = publishExistingUrlEl;
    input.value = text;
    input.select();
    try {
      document.execCommand('copy');
      alert('链接已复制');
    } catch (e) {
      alert('复制失败，请手动长按复制');
    }
  }

  function buildPublishRows() {
    const accounts = (state.report && state.report.accounts) || [];
    const showTopupCol = !!(state.report && state.report.showTopupCol);
    const out = [];

    accounts.forEach((acc) => {
      const phones = new Set();
      const p0 = normalizePhone11(acc.phone);
      if (/^1\d{10}$/.test(p0)) phones.add(p0);

      (acc.orders || []).forEach((o) => {
        const p = normalizePhone11(o.phone);
        if (/^1\d{10}$/.test(p)) phones.add(p);
      });

      if (!phones.size) return;

      const payload = {
        a: acc.accountDisplay || '',
        o: acc.orderIdText || '',
        n: acc.receiver || '',
        p: acc.phone || '',
        ad: acc.address || '',
        m: acc.modelText || '',
        b: acc.bonusText || '',
        s: acc.speedGiftText || '',
        pr: acc.promoGiftText || '',
        t: acc.payTimeText || '',
        amt: round2(acc.totalAmount || 0),
        tp: showTopupCol ? (acc.topupPaid ? round2(acc.topupAmount || 0) : '') : '',
        tpt: showTopupCol ? (acc.topupText || '未补邮') : '',
                   d: (acc.orders || []).map((o) => {
              const modelChips = (o.models || []).map((md) => {
                const q = round2(md.qty);
                const qtyText = Number.isInteger(q) ? String(q) : q.toFixed(2);
                return `${cleanModelLabel(md.label)}*${qtyText}`;
              });

              const rawChips = (o.rawDetailItems || []).map((r) => {
                const removed =
                  r.partialRemoved ||
                  r.qtyDelta <= 0 ||
                  (r.refundStatus && /退款|售后|退货/.test(r.refundStatus) && r.qtyDelta < 0);
                const q = round2(r.qty);
                const qtyText = Number.isInteger(q) ? String(q) : q.toFixed(2);
                return {
                  m: cleanModelLabel(r.model),
                  q: qtyText,
                  rm: !!removed
                };
              });

              const partialRemovedText =
                o.partialRemovedList && o.partialRemovedList.length
                  ? o.partialRemovedList
                      .map((x) => `${cleanModelLabel(x.model)}*${x.qty}`)
                      .join('，')
                  : '';

              const statusText = (o.detailRows || [])
                .map((r) => `${cleanModelLabel(r.model)}: ${r.status || ''} ${r.refundStatus || ''}`.trim())
                .join('，');

              return {
                o: o.orderIdRaw || o.orderId || '',
                t: formatTime(o.payTime) || '',
                a: round2(o.netAmount || 0),
                rc: o.originalRowCount || 0,
                pd: round2(o.partialDiff || 0),
                pr: partialRemovedText,
                ms: modelChips,
                mt: modelChips.join('，'),
                rt: rawChips,
                st: statusText,
                sn: o.sellerNotes || ''
              };
            })
      };

      phones.forEach((ph) => {
        out.push({ p: ph, d: payload });
      });
    });

    return out;
  }

  function openPublishForSave(saveId) {
    if (saveId === currentSaveId && state.report && state.report.accounts) {
      openPublishModal(saveId);
      return;
    }
    openSave(saveId, { thenOpenPublish: true });
  }

  function openPublishModal(saveId) {
    const save = saves.find((s) => s.id === saveId);
    if (!save) return;

    publishingSaveId = saveId;
    publishFormVisible = false;

    const info = save.publishInfo;
    const pass = localStorage.getItem('vd_publish_pass') || 'vd888888';
    publishPassInputEl.value = pass;

    if (info && info.token) {
      publishModalTitleEl.textContent = '管理云端核对外链';
      publishExistingBoxEl.classList.remove('hidden');
      publishExistingUrlEl.value = info.url || getPublishUrl(info.token);
      if (info.active) {
        publishStatusLineEl.textContent = '状态：启用中';
        publishStatusLineEl.classList.remove('inactive');
        btnDeactivatePublishEl.classList.remove('hidden');
        btnActivatePublishEl.classList.add('hidden');
      } else {
        publishStatusLineEl.textContent = '状态：已停用（买家打开会提示失效）';
        publishStatusLineEl.classList.add('inactive');
        btnDeactivatePublishEl.classList.add('hidden');
        btnActivatePublishEl.classList.remove('hidden');
      }

      publishTitleInputEl.value = info.title || save.name || '';
      publishNoteInputEl.value = info.note || '';
      publishShowTopupEl.checked = info.showTopup !== false;

      publishFormBoxEl.classList.add('hidden');
      btnConfirmPublishEl.textContent = '重新发布（覆盖原链接）';
    } else {
      publishModalTitleEl.textContent = '生成云端核对外链';
      publishExistingBoxEl.classList.add('hidden');
      publishFormBoxEl.classList.remove('hidden');
      publishFormVisible = true;

      publishTitleInputEl.value = save.name || '';
      publishNoteInputEl.value = '';
      publishShowTopupEl.checked = true;
      btnConfirmPublishEl.textContent = '发布外链';
    }

    publishHintEl.textContent = '';
    publishModalEl.classList.remove('hidden');
    publishModalEl.scrollTop = 0;
  }

  function closePublishModal() {
    publishModalEl.classList.add('hidden');
    publishingSaveId = null;
  }

  async function doPublishCurrent() {
    const save = saves.find((s) => s.id === publishingSaveId);
    if (!save) return;

    const title = publishTitleInputEl.value.trim();
    if (!title) {
      publishHintEl.textContent = '请输入团名称';
      publishTitleInputEl.focus();
      return;
    }

    const note = publishNoteInputEl.value.trim();
    const showTopup = publishShowTopupEl.checked;
    const pass = publishPassInputEl.value.trim();
    localStorage.setItem('vd_publish_pass', pass);

    if (!state.report || !state.report.accounts) {
      publishHintEl.textContent = '当前存档尚未生成报表，请先打开存档并生成合并报表。';
      return;
    }

    const rows = buildPublishRows();
    if (!rows.length) {
      publishHintEl.textContent = '没有可发布的收货人手机号数据。';
      return;
    }

    const oldToken = save.publishInfo && save.publishInfo.token;
    const token = oldToken || generatePublishToken();

    btnConfirmPublishEl.disabled = true;
    btnConfirmPublishEl.textContent = '发布中…';
    publishHintEl.textContent = '';

    try {
      await callSupabaseRpc('vd_publish_group', {
        p_token: token,
        p_pass: pass,
        p_title: title,
        p_note: note,
        p_show_topup: showTopup,
        p_rows: rows
      });

      const url = getPublishUrl(token);
      save.publishInfo = {
        token,
        url,
        title,
        note,
        showTopup,
        active: true,
        updatedAt: new Date().toISOString()
      };
      save.updatedAt = new Date().toISOString();
      persistSaves();

      alert(oldToken ? '重新发布成功，原外链内容已更新。' : '发布成功，已生成买家核对外链。');
      openPublishModal(save.id);
    } catch (err) {
      console.error(err);
      publishHintEl.textContent = '发布失败：' + err.message;
    } finally {
      btnConfirmPublishEl.disabled = false;
      btnConfirmPublishEl.textContent = oldToken ? '重新发布（覆盖原链接）' : '发布外链';
    }
  }

  async function doDeactivatePublish() {
    const save = saves.find((s) => s.id === publishingSaveId);
    if (!save || !save.publishInfo || !save.publishInfo.token) return;

    if (!confirm('确定停用该外链吗？停用后买家打开会提示链接已失效。')) return;

    const pass = publishPassInputEl.value.trim() || localStorage.getItem('vd_publish_pass') || '';
    try {
      await callSupabaseRpc('vd_deactivate_group', {
        p_token: save.publishInfo.token,
        p_pass: pass
      });
      save.publishInfo.active = false;
      save.publishInfo.updatedAt = new Date().toISOString();
      persistSaves();
      alert('外链已停用');
      openPublishModal(save.id);
    } catch (err) {
      alert('停用失败：' + err.message);
    }
  }

  btnClosePublishModalEl.addEventListener('click', closePublishModal);
  btnCancelPublishEl.addEventListener('click', closePublishModal);
  publishModalEl.addEventListener('click', (e) => {
    if (e.target === publishModalEl) closePublishModal();
  });

  btnCopyExistingUrlEl.addEventListener('click', () => {
    if (publishExistingUrlEl.value) copyText(publishExistingUrlEl.value);
  });

  btnShowReconfigEl.addEventListener('click', () => {
    publishFormBoxEl.classList.remove('hidden');
    publishFormVisible = true;
    btnConfirmPublishEl.textContent = '重新发布（覆盖原链接）';
    publishTitleInputEl.focus();
  });

  btnDeactivatePublishEl.addEventListener('click', doDeactivatePublish);

  btnActivatePublishEl.addEventListener('click', () => {
    publishFormBoxEl.classList.remove('hidden');
    publishFormVisible = true;
    btnConfirmPublishEl.textContent = '重新启用并发布';
    publishTitleInputEl.focus();
  });

  btnConfirmPublishEl.addEventListener('click', doPublishCurrent);
})();
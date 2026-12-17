(function () {
  'use strict';

  const CONFIG = Object.assign({
    excelFile: 'ICT-RFA-RFI-lists-New.xlsx',
    dataBranch: 'dashboard-data',
    dataUrl: '',
    refreshMs: 15000
  }, window.LTIA_DASHBOARD_CONFIG || {});

  const SHEET_SPECS = {
    'RFA': {
      type: 'RFA',
      columns: {
        package: 1, system: 2, keyword: 3, ref: 4, deadline: 5, subject: 6, subject_vi: 7,
        jcjv_status: 8, processing: 9, delay: 10, withdraw: 11,
        links: [12, 13, 14, 15, 16], employer_status: 17,
        vietur_soft: 18, vietur_email: 19, vietur_hard: 20,
        jcjv_response: 21, jcjv_hard: 22, signed_by: 23,
        employer_email: 24, employer_hard: 25,
        resub_deadline: 26, actual_resub: 27, resub_assessment: 28,
        resub_delay: 29, notes: 30
      }
    },
    'RFA-SDS': {
      type: 'RFA-SDS',
      keyword: 'SDS',
      columns: {
        package: 1, system: 2, ref: 3, deadline: 4, subject: 5, subject_vi: 6,
        jcjv_status: 7, processing: 8, delay: 9, withdraw: 10,
        links: [11, 12, 13, 14, 15], employer_status: 16,
        vietur_soft: 17, vietur_email: 18, vietur_hard: 19,
        jcjv_response: 20, jcjv_hard: 21, signed_by: 22,
        employer_email: 23, employer_hard: 24,
        resub_deadline: 25, actual_resub: 26, resub_assessment: 27,
        resub_delay: 28, notes: 29
      }
    },
    'RFI': {
      type: 'RFI',
      keyword: 'RFI',
      columns: {
        package: 1, system: 2, ref: 3, deadline: 4, subject: 5, subject_vi: 6,
        jcjv_status: 7, processing: 8, delay: 9, withdraw: 10,
        links: [11, 12, 13, 14, 15], employer_status: 16,
        vietur_soft: 17, vietur_email: 18, vietur_hard: 19,
        jcjv_response: 20, jcjv_hard: 21, signed_by: 22,
        employer_email: 23, employer_hard: 24, notes: 25
      }
    }
  };

  const EXCEL_EPOCH_UTC = Date.UTC(1899, 11, 30);
  const MIN_VALID_DATE_SERIAL = 43831; // 2020-01-01
  const MAX_VALID_DATE_SERIAL = 55154; // 2050-12-31

  function encodeCell(row, col) {
    return XLSX.utils.encode_cell({ r: row, c: col });
  }

  function cell(ws, row, col) {
    return ws[encodeCell(row, col)] || null;
  }

  function value(ws, row, col) {
    const c = cell(ws, row, col);
    return c && c.v !== undefined && c.v !== null ? c.v : '';
  }

  function text(v) {
    if (v === null || v === undefined) return '';
    if (v instanceof Date) return v.toISOString();
    return String(v).trim();
  }

  function normalizeRef(v) {
    return text(v)
      .replace(/[\u00a0\u202f\u200b]+/g, ' ')
      .replace(/\s*-\s*/g, '-')
      .replace(/\s+/g, ' ')
      .trim();
  }

  function number(v) {
    if (typeof v === 'boolean') return null;
    if (typeof v === 'number' && Number.isFinite(v)) return v;
    if (v instanceof Date) {
      return (Date.UTC(v.getUTCFullYear(), v.getUTCMonth(), v.getUTCDate()) - EXCEL_EPOCH_UTC) / 86400000;
    }
    if (typeof v === 'string' && v.trim() !== '') {
      const s = v.trim();
      const n = Number(s);
      if (Number.isFinite(n)) return n;
      const m = s.match(/^(\d{1,2})[\\/-](\d{1,2})[\\/-](\d{4,5})$/);
      if (m) {
        const y = Number(m[3]);
        const mo = Number(m[2]);
        const da = Number(m[1]);
        if (y < 1900 || y > 2100 || mo < 1 || mo > 12 || da < 1 || da > 31) return null;
        const d = Date.UTC(y, mo - 1, da);
        return Math.round((d - EXCEL_EPOCH_UTC) / 86400000);
      }
    }
    return null;
  }

  function dateSerial(v) {
    const n = number(v);
    if (n === null || !Number.isFinite(n)) return null;
    if (n < MIN_VALID_DATE_SERIAL || n > MAX_VALID_DATE_SERIAL) return null;
    return Math.round(n);
  }

  function raw(v) {
    if (typeof v === 'boolean') return '';
    const n = number(v);
    if (n !== null && (typeof v === 'number' || v instanceof Date || /^\s*\d+(?:\.\d+)?\s*$/.test(String(v)))) {
      return String(Number.isInteger(n) ? n : n);
    }
    return text(v);
  }

  function dateRaw(v) {
    const n = dateSerial(v);
    return n === null ? '' : String(n);
  }

  function dateText(v) {
    const n = dateSerial(v);
    if (n === null || !Number.isFinite(n)) return '';
    const d = new Date(EXCEL_EPOCH_UTC + n * 86400000);
    const dd = String(d.getUTCDate()).padStart(2, '0');
    const mm = String(d.getUTCMonth() + 1).padStart(2, '0');
    const yyyy = d.getUTCFullYear();
    return `${dd}/${mm}/${yyyy}`;
  }

  function dateForLang(s, lang) {
    if (!s || lang === 'vi') return s;
    const m = String(s).trim().match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
    return m ? `${m[2]}/${m[1]}/${m[3]}` : s;
  }

  function isInvalidDateCell(v) {
    if (v === null || v === undefined || v === '' || typeof v === 'boolean') return false;
    if (typeof v === 'number') {
      if (v === 0) return false; // 1899-12-30 blank-formula artifact
      return v < MIN_VALID_DATE_SERIAL || v > MAX_VALID_DATE_SERIAL;
    }
    const s = String(v).trim();
    if (!s || s === '-' || s === '—') return false;
    return dateSerial(v) === null;
  }

  function todaySerial() {
    const now = new Date();
    const midnightUtc = Date.UTC(now.getFullYear(), now.getMonth(), now.getDate());
    return Math.floor((midnightUtc - EXCEL_EPOCH_UTC) / 86400000);
  }

  function shortHash(buffer) {
    const bytes = new Uint8Array(buffer);
    let hash = 2166136261;
    for (let i = 0; i < bytes.length; i++) {
      hash ^= bytes[i];
      hash = Math.imul(hash, 16777619);
    }
    return (hash >>> 0).toString(16).padStart(8, '0');
  }

  function getLink(ws, row, col) {
    const c = cell(ws, row, col);
    if (!c) return '';
    if (c.l) {
      if (c.l.Target) return String(c.l.Target).trim();
      if (c.l.Location) return String(c.l.Location).trim();
      if (c.l.href) return String(c.l.href).trim();
    }
    return '';
  }

  function baseOf(ref) {
    return text(ref).replace(/[A-Z]+$/, '');
  }

  function baseKeyOf(ref) {
    return text(ref).replace(/[\s\u00a0\u202f\u200b]+/g, '').toUpperCase().replace(/[A-Z]+$/, '');
  }

  function resolvePackageOwner(packageValue, ref) {
    const p = String(packageValue || '').trim().replace(/\s+/g, ' ');
    const r = String(ref || '');
    if (/^5\.10(?:\b|$)/i.test(p) || /LTIA-5\.10-/i.test(r)) return 'Vietur';
    if (/^5\.11(?:\b|$)/i.test(p) || /LTIA-5\.11-/i.test(r)) return 'ETC';
    return 'Other';
  }

  const PIC_CANON_MAP = {
    dat: 'Đạt', 'đạt': 'Đạt',
    hieu: 'Hiếu', 'hiếu': 'Hiếu',
    thang: 'Thắng', 'thắng': 'Thắng',
    hoa: 'Hòa', 'hòa': 'Hòa', 'hoà': 'Hòa'
  };
  const PIC_NON_NAME_WORDS = new Set([
    'withdraw', 'withdrawn', 'reject', 'rejected', 'update', 'updated', 'upgrade',
    'cancel', 'cancelled', 'pending', 'done', 'closed', 'comment', 'comments',
    'resubmit', 'resubmitted', 'out', 'scope', 'jac', 'cnc', 'rfcs', 'rbe',
    'note', 'notes', 'draft', 'ok', 'na', 'tbd', 'none', 'approved', 'revise',
    'chờ', 'đã', 'không', 'chuyển', 'nhà', 'hủy', 'trả', 'gửi', 'ký'
  ]);

  function parsePicFromNotes(notes) {
    const rawFirst = String(notes || '').replace(/[\u00a0\u202f]/g, ' ').split(/\r?\n/)[0].trim();
    if (!rawFirst || rawFirst.length < 2 || rawFirst.length > 20) return '';
    if (/[\d:/=.,+()>\\-]/.test(rawFirst)) return '';
    const lower = rawFirst.toLowerCase();
    if (PIC_CANON_MAP[lower]) return PIC_CANON_MAP[lower];
    if (PIC_NON_NAME_WORDS.has(lower)) return '';
    if (!/^\p{L}{2,12}$/u.test(rawFirst)) return '';
    return rawFirst.charAt(0).toUpperCase() + rawFirst.slice(1);
  }

  function currentHolder(record) {
    const withdrawn = String(record.withdraw || '').trim().toUpperCase();
    if (withdrawn === 'X' || withdrawn === 'O') return 'Withdrawn / Changed';
    const emp = String(record.employer_status || '').trim().toUpperCase();
    if (record.type === 'RFI') { if (emp === 'RBE') return 'Closed'; }
    else {
      if (emp === 'A') return 'Closed';
      if ((emp === 'B' || emp === 'C') && record.resub_deadline_raw) return `${record.package_owner} - Resubmission`;
    }
    if (!record.jcjv_response_raw && !record.jcjv_hard_raw) return 'JCJV';
    return 'Employer';
  }

  function buildRecord(ws, row, spec, sheetName) {
    const c = spec.columns;
    const rawRefVal = value(ws, row, c.ref);
    const refRawStr = rawRefVal === null || rawRefVal === undefined ? '' : String(rawRefVal);
    const ref = normalizeRef(rawRefVal);
    const rowNumber = value(ws, row, 0);
    if (!ref || String(rowNumber).trim() === '' || !Number.isFinite(Number(rowNumber))) return null;

    const dateChecks = [
      ['Deadline', 'Hạn trả lời', '回答期限', c.deadline],
      ['Soft copy', 'Bản mềm', '電子データ', c.vietur_soft],
      ['Email sub.', 'Gửi qua Email', 'メール提出', c.vietur_email],
      ['Hard copy', 'Nhận bản cứng', '原本受領', c.vietur_hard],
      ['JCJV response', 'Ngày JCJV phản hồi', 'JCJV回答日', c.jcjv_response],
      ['JCJV hard copy', 'JCJV - Phát hành', 'JCJV発行日', c.jcjv_hard],
      ['Employer email', 'CĐT phản hồi Email', '発注者メール回答', c.employer_email],
      ['Employer hard copy', 'CĐT - Phát hành', '発注者発行日', c.employer_hard],
      ['Resub. deadline', 'Hạn đệ trình lại', '再提出期限', c.resub_deadline],
      ['Actual resub.', 'Ngày đệ trình lại thực tế', '実再提出日', c.actual_resub]
    ];
    const badDates = [];
    const badDatesVi = [];
    const badDatesJa = [];
    dateChecks.forEach(([labelEn, labelVi, labelJa, col]) => {
      if (col === undefined) return;
      const v = value(ws, row, col);
      if (isInvalidDateCell(v)) {
        const s = String(v).trim();
        badDates.push(`${labelEn}: ${s}`);
        badDatesVi.push(`${labelVi}: ${s}`);
        badDatesJa.push(`${labelJa}: ${s}`);
      }
    });

    const record = {
      _id: `${spec.type}#${row + 1}`,
      sheet: sheetName,
      excel_row: row + 1,
      type: spec.type,
      package: c.package === undefined ? '' : text(value(ws, row, c.package)),
      system: text(value(ws, row, c.system)),
      keyword: spec.keyword !== undefined ? spec.keyword : text(value(ws, row, c.keyword)),
      ref,
      ref_raw: refRawStr,
      deadline_raw: dateRaw(value(ws, row, c.deadline)),
      subject: text(value(ws, row, c.subject)),
      subject_vi: text(value(ws, row, c.subject_vi)),
      jcjv_status_display: text(value(ws, row, c.jcjv_status)),
      processing: raw(value(ws, row, c.processing)),
      delay: raw(value(ws, row, c.delay)),
      withdraw: text(value(ws, row, c.withdraw)),
      vietur_soft_raw: dateRaw(value(ws, row, c.vietur_soft)),
      vietur_email_raw: dateRaw(value(ws, row, c.vietur_email)),
      vietur_hard_raw: dateRaw(value(ws, row, c.vietur_hard)),
      jcjv_response_raw: dateRaw(value(ws, row, c.jcjv_response)),
      jcjv_hard_raw: dateRaw(value(ws, row, c.jcjv_hard)),
      signed_by: text(value(ws, row, c.signed_by)),
      employer_email_raw: dateRaw(value(ws, row, c.employer_email)),
      employer_hard_raw: dateRaw(value(ws, row, c.employer_hard)),
      employer_status: text(value(ws, row, c.employer_status)),
      resub_deadline_raw: c.resub_deadline === undefined ? '' : dateRaw(value(ws, row, c.resub_deadline)),
      actual_resub_raw: c.actual_resub === undefined ? '' : dateRaw(value(ws, row, c.actual_resub)),
      resub_assessment: c.resub_assessment === undefined ? '' : text(value(ws, row, c.resub_assessment)),
      resub_delay: c.resub_delay === undefined ? '' : raw(value(ws, row, c.resub_delay)),
      notes: text(value(ws, row, c.notes)),
      links: {
        vietur_official: getLink(ws, row, c.links[0]),
        vietur_internal: getLink(ws, row, c.links[1]),
        jcjv_official: getLink(ws, row, c.links[2]),
        jcjv_internal: getLink(ws, row, c.links[3]),
        employer_official: getLink(ws, row, c.links[4])
      },
      _bad_dates: badDates,
      _bad_dates_vi: badDatesVi,
      _bad_dates_ja: badDatesJa
    };

    record.package_owner = resolvePackageOwner(record.package, record.ref);
    record.package = record.package || (record.package_owner === 'Vietur' ? '5.10' : record.package_owner === 'ETC' ? '5.11' : '');
    record.base = baseOf(record.ref);
    record.base_key = baseKeyOf(record.ref);
    record.latest = '0';
    record.need_submission = null;
    record.deadline_serial = dateSerial(value(ws, row, c.deadline));
    record.deadline = dateText(value(ws, row, c.deadline));
    record.vietur_soft = dateText(value(ws, row, c.vietur_soft));
    record.vietur_soft_serial = dateSerial(value(ws, row, c.vietur_soft));
    record.vietur_email = dateText(value(ws, row, c.vietur_email));
    record.vietur_email_serial = dateSerial(value(ws, row, c.vietur_email));
    record.vietur_hard = dateText(value(ws, row, c.vietur_hard));
    record.vietur_hard_serial = dateSerial(value(ws, row, c.vietur_hard));
    record.jcjv_response = dateText(value(ws, row, c.jcjv_response));
    record.jcjv_response_serial = dateSerial(value(ws, row, c.jcjv_response));
    record.jcjv_hard = dateText(value(ws, row, c.jcjv_hard));
    record.jcjv_hard_serial = dateSerial(value(ws, row, c.jcjv_hard));
    record.employer_email = dateText(value(ws, row, c.employer_email));
    record.employer_email_serial = dateSerial(value(ws, row, c.employer_email));
    record.employer_hard = dateText(value(ws, row, c.employer_hard));
    record.employer_hard_serial = dateSerial(value(ws, row, c.employer_hard));
    record.resub_deadline = dateText(value(ws, row, c.resub_deadline));
    record.resub_deadline_serial = dateSerial(value(ws, row, c.resub_deadline));
    record.actual_resub = dateText(value(ws, row, c.actual_resub));
    record.actual_resub_serial = dateSerial(value(ws, row, c.actual_resub));

    const hard = record.vietur_hard_serial;
    const rawDeadline = record.deadline_serial;
    const deadlineCalcSerial = rawDeadline !== null ? rawDeadline : (hard !== null ? hard + 21 : null);
    record.deadline_calc = deadlineCalcSerial === null ? '' : dateText(deadlineCalcSerial);
    record.deadline_calc_serial = deadlineCalcSerial;

    const jcEnd = record.jcjv_hard_serial !== null ? record.jcjv_hard_serial : record.jcjv_response_serial;
    record.jcjv_days_calc = hard === null ? 0 : Math.max(0, Math.round((jcEnd !== null ? jcEnd : todaySerial()) - hard));

    if (deadlineCalcSerial === null) {
      record.response_assessment = '';
      record.response_delay_calc = 0;
    } else if (record.jcjv_hard_serial !== null) {
      record.response_delay_calc = Math.max(0, Math.round(record.jcjv_hard_serial - deadlineCalcSerial));
      record.response_assessment = record.jcjv_hard_serial > deadlineCalcSerial ? 'Late response' : 'Timely response';
    } else if (record.jcjv_response_serial !== null) {
      record.response_assessment = 'Pending hard copy';
      record.response_delay_calc = 0;
    } else {
      record.response_delay_calc = Math.max(0, Math.round(todaySerial() - deadlineCalcSerial));
      record.response_assessment = todaySerial() > deadlineCalcSerial ? 'Overdue / Pending' : 'Pending JCJV';
    }

    record.current_holder = currentHolder(record);
    record.pic = parsePicFromNotes(record.notes);
    record.is_resubmission = / - Resubmission$/.test(record.current_holder);
    if (record.is_resubmission) record.need_submission = 'YES';

    // JCJV internal 14-day target & 21-day max deadline band (strictly additive)
    record.jcjv_within_14 = record.jcjv_hard_serial !== null && hard !== null ? (record.jcjv_days_calc <= 14) : null;
    if (record.current_holder === 'JCJV') {
      const daysLeft = deadlineCalcSerial !== null ? Math.round(deadlineCalcSerial - todaySerial()) : null;
      record.jcjv_days_left = daysLeft;
      if (record.response_assessment === 'Overdue / Pending' || (daysLeft !== null && daysLeft < 0)) {
        record.jcjv_sla_band = 'overdue';
      } else if (record.jcjv_days_calc >= 15 || (daysLeft !== null && daysLeft <= 7)) {
        record.jcjv_sla_band = 'neardue';
      } else {
        record.jcjv_sla_band = 'ontrack';
      }
    } else {
      record.jcjv_days_left = null;
      record.jcjv_sla_band = '';
    }

    // Employer waiting days (for active docs currently awaiting Employer decision)
    const jcjvSent = record.jcjv_hard_serial !== null ? record.jcjv_hard_serial : record.jcjv_response_serial;
    record.employer_wait_days = (record.current_holder === 'Employer' && jcjvSent !== null)
      ? Math.max(0, Math.round(todaySerial() - jcjvSent))
      : null;

    record.is_latest_calc = false;
    record.is_superseded = false;
    return record;
  }

  function holderVi(h) {
    if (h === 'Employer') return 'Chủ đầu tư (CĐT)';
    if (h === 'Vietur - Resubmission') return 'Vietur - Đệ trình lại';
    if (h === 'ETC - Resubmission') return 'ETC - Đệ trình lại';
    if (h === 'Closed') return 'Đã đóng';
    if (h === 'Withdrawn / Changed') return 'Thu hồi / Khác';
    return h || '';
  }

  function holderJa(h) {
    if (h === 'Employer') return '発注者';
    if (h === 'Vietur - Resubmission') return 'Vietur - 再提出';
    if (h === 'ETC - Resubmission') return 'ETC - 再提出';
    if (h === 'Closed') return '完了';
    if (h === 'Withdrawn / Changed') return '取下げ / 変更';
    return h || '';
  }

  function linkLabel(key, lang) {
    const map = {
      vietur_official: { en: 'Contractor Official Link', vi: 'Liên kết chính thức (Nhà thầu)', ja: '施工者公式リンク' },
      vietur_internal: { en: 'Contractor Internal Link', vi: 'Liên kết nội bộ (Nhà thầu)', ja: '施工者社内リンク' },
      jcjv_official: { en: 'JCJV Official Link', vi: 'Liên kết chính thức (JCJV)', ja: 'JCJV公式リンク' },
      jcjv_internal: { en: 'JCJV Internal Link', vi: 'Liên kết nội bộ (JCJV)', ja: 'JCJV社内リンク' },
      employer_official: { en: 'Employer Official Link', vi: 'Liên kết chính thức (CĐT)', ja: '発注者公式リンク' }
    };
    const entry = map[key];
    return entry ? (entry[lang] || entry.en) : key;
  }

  function buildQualityReport(records) {
    const refMap = new Map();
    const whitespaceRefs = [];
    const blankSystems = [];
    const systemTypos = [];
    const dateAnomalies = [];
    const brokenLinks = [];
    const closedWithdrawn = [];

    records.forEach(r => {
      const key = r.ref;
      if (!refMap.has(key)) refMap.set(key, []);
      refMap.get(key).push(r);

      if (r.ref_raw !== r.ref || /[\s\u00a0\u202f\u200b]/.test(r.ref_raw)) {
        const rawQuoted = JSON.stringify(r.ref_raw);
        whitespaceRefs.push({ _id: r._id, ref: r.ref, sheet: r.sheet, row: r.excel_row, detail: rawQuoted, detail_vi: rawQuoted, detail_ja: rawQuoted });
      }
      if (!r.system) {
        blankSystems.push({
          _id: r._id, ref: r.ref, sheet: r.sheet, row: r.excel_row,
          detail: `${r.type} · ${r.current_holder}`,
          detail_vi: `${r.type} · ${holderVi(r.current_holder)}`,
          detail_ja: `${r.type} · ${holderJa(r.current_holder)}`
        });
      } else if (/\bAOBD\b/i.test(r.system)) {
        systemTypos.push({
          _id: r._id, ref: r.ref, sheet: r.sheet, row: r.excel_row,
          detail: `"AOBD" → should be "AODB"`,
          detail_vi: `"AOBD" → nên là "AODB"`,
          detail_ja: `"AOBD" → 正しくは "AODB"`
        });
      }
      if (r._bad_dates && r._bad_dates.length) {
        dateAnomalies.push({
          _id: r._id, ref: r.ref, sheet: r.sheet, row: r.excel_row,
          detail: r._bad_dates.join('; '),
          detail_vi: (r._bad_dates_vi && r._bad_dates_vi.length ? r._bad_dates_vi : r._bad_dates).join('; '),
          detail_ja: (r._bad_dates_ja && r._bad_dates_ja.length ? r._bad_dates_ja : r._bad_dates).join('; ')
        });
      }
      if (r.vietur_hard_serial && r.jcjv_hard_serial && r.jcjv_hard_serial < r.vietur_hard_serial) {
        dateAnomalies.push({
          _id: r._id, ref: r.ref, sheet: r.sheet, row: r.excel_row,
          detail: `JCJV Hard Copy (${dateForLang(r.jcjv_hard, 'en')}) < Package Hard Copy (${dateForLang(r.vietur_hard, 'en')})`,
          detail_vi: `JCJV - Phát hành (${r.jcjv_hard}) < Nhận bản cứng (${r.vietur_hard})`,
          detail_ja: `JCJV発行日 (${dateForLang(r.jcjv_hard, 'ja')}) < 原本受領 (${dateForLang(r.vietur_hard, 'ja')})`
        });
      }
      if (r.jcjv_hard_serial && r.employer_hard_serial && r.employer_hard_serial < r.jcjv_hard_serial) {
        dateAnomalies.push({
          _id: r._id, ref: r.ref, sheet: r.sheet, row: r.excel_row,
          detail: `Employer Hard Copy (${dateForLang(r.employer_hard, 'en')}) < JCJV Hard Copy (${dateForLang(r.jcjv_hard, 'en')})`,
          detail_vi: `CĐT - Phát hành (${r.employer_hard}) < JCJV - Phát hành (${r.jcjv_hard})`,
          detail_ja: `発注者発行日 (${dateForLang(r.employer_hard, 'ja')}) < JCJV発行日 (${dateForLang(r.jcjv_hard, 'ja')})`
        });
      }
      const linkObj = r.links || {};
      Object.keys(linkObj).forEach(k => {
        const u = linkObj[k];
        if (u && !/^https?:\/\//i.test(u)) {
          brokenLinks.push({
            _id: r._id, ref: r.ref, sheet: r.sheet, row: r.excel_row,
            detail: `${linkLabel(k, 'en')}: ${u.slice(0, 60)}`,
            detail_vi: `${linkLabel(k, 'vi')}: ${u.slice(0, 60)}`,
            detail_ja: `${linkLabel(k, 'ja')}: ${u.slice(0, 60)}`
          });
        }
      });
      const wd = String(r.withdraw || '').trim().toUpperCase();
      const es = String(r.employer_status || '').trim().toUpperCase();
      if ((wd === 'X' || wd === 'O') && ((r.type === 'RFI' && es === 'RBE') || (r.type !== 'RFI' && es === 'A'))) {
        closedWithdrawn.push({
          _id: r._id, ref: r.ref, sheet: r.sheet, row: r.excel_row,
          detail: `Employer=${es} while Withdraw=${wd}`,
          detail_vi: `CĐT=${es} nhưng Thu hồi=${wd}`,
          detail_ja: `発注者=${es} だが 取下げ=${wd}`
        });
      }
    });

    const duplicateRefs = [];
    refMap.forEach((items, ref) => {
      if (items.length > 1) {
        duplicateRefs.push({
          _id: items[0]._id,
          ref,
          sheet: items[0].sheet,
          row: items.map(i => `R${i.excel_row}`).join(', '),
          detail: `${items.length} duplicate rows (${items.map(i => i.current_holder).join(' · ')})`,
          detail_vi: `${items.length} dòng trùng mã (${items.map(i => holderVi(i.current_holder)).join(' · ')})`,
          detail_ja: `重複行 ${items.length}件 (${items.map(i => holderJa(i.current_holder)).join(' · ')})`
        });
      }
    });

    const totalIssues = duplicateRefs.length + systemTypos.length + brokenLinks.length + closedWithdrawn.length +
      dateAnomalies.length + (whitespaceRefs.length ? 1 : 0) + (blankSystems.length ? 1 : 0);

    return {
      duplicateRefs,
      whitespaceRefs,
      blankSystems,
      systemTypos,
      dateAnomalies,
      brokenLinks,
      closedWithdrawn,
      totalNotes: duplicateRefs.length + whitespaceRefs.length + blankSystems.length + systemTypos.length + dateAnomalies.length + brokenLinks.length + closedWithdrawn.length,
      categoryCount: totalIssues
    };
  }

  function parseWorkbook(buffer) {
    if (!window.XLSX || typeof window.XLSX.read !== 'function') {
      throw new Error('SheetJS is not available. Check the XLSX library CDN.');
    }
    const signature = new Uint8Array(buffer, 0, Math.min(4, buffer.byteLength));
    if (buffer.byteLength < 4 || signature[0] !== 0x50 || signature[1] !== 0x4B) {
      throw new Error('The data source did not return an XLSX workbook (ZIP signature missing).');
    }
    const workbook = XLSX.read(buffer, { type: 'array', cellDates: false, cellHTML: false, cellStyles: true });
    const requiredSheets = ['RFA', 'RFA-SDS', 'RFI'];
    const missingSheets = requiredSheets.filter(name => !workbook.Sheets[name]);
    if (missingSheets.length) {
      throw new Error(`Workbook is missing required sheets: ${missingSheets.join(', ')}`);
    }
    const records = [];

    Object.keys(SHEET_SPECS).forEach(sheetName => {
      const spec = SHEET_SPECS[sheetName];
      const ws = workbook.Sheets[sheetName];
      if (!ws || !ws['!ref']) return;
      const range = XLSX.utils.decode_range(ws['!ref']);
      for (let r = Math.max(range.s.r, 6); r <= range.e.r; r++) {
        const record = buildRecord(ws, r, spec, sheetName);
        if (record) records.push(record);
      }
    });

    const groups = new Map();
    records.forEach(record => {
      const key = record.base_key || record.base;
      if (!groups.has(key)) groups.set(key, []);
      groups.get(key).push(record);
    });

    groups.forEach(group => {
      const active = group.filter(r => {
        const withdrawn = String(r.withdraw || '').trim().toUpperCase();
        return withdrawn !== 'X' && withdrawn !== 'O';
      });
      const latest = active.length ? active[active.length - 1] : null;
      if (latest) latest.latest = '1';
      group.forEach(r => {
        const wd = String(r.withdraw || '').trim().toUpperCase();
        const isWd = wd === 'X' || wd === 'O';
        r.is_latest_calc = r === latest;
        r.is_superseded = !isWd && !r.is_latest_calc;
        r.related = group.map(item => ({
          _id: item._id,
          ref: item.ref,
          status: String(item.jcjv_status_display || '').trim() || '—',
          employer_status: String(item.employer_status || '').trim() || '',
          date: item.vietur_hard || item.vietur_email || '',
          holder: item.current_holder,
          pic: item.pic || '',
          is_latest: item === latest,
          withdrawn: ['X', 'O'].includes(String(item.withdraw || '').trim().toUpperCase())
        }));
      });
    });

    if (!records.length) {
      throw new Error('Workbook was opened, but no document records were found in RFA, RFA-SDS or RFI.');
    }

    const sourceDateCell = workbook.Sheets.RFA && workbook.Sheets.RFA['J1'] ? workbook.Sheets.RFA['J1'].v : null;
    const sourceDate = dateText(sourceDateCell);
    const sourceDateSerial = dateSerial(sourceDateCell);
    const quality = buildQualityReport(records);

    return {
      version: shortHash(buffer),
      source_modified: sourceDate,
      source_date_serial: sourceDateSerial,
      published_at: new Date().toLocaleString('en-GB', { hour12: false }),
      records,
      quality,
      error: ''
    };
  }

  function githubRawUrl(branch) {
    const host = String(location.hostname || '');
    if (!/\.github\.io$/i.test(host)) return '';
    const owner = host.split('.')[0];
    const pathParts = location.pathname.split('/').filter(Boolean);
    const repo = pathParts.length ? pathParts[0] : `${owner}.github.io`;
    return `https://raw.githubusercontent.com/${encodeURIComponent(owner)}/${encodeURIComponent(repo)}/${encodeURIComponent(branch)}/${CONFIG.excelFile.split('/').map(encodeURIComponent).join('/')}`;
  }

  function candidates() {
    const urls = [];
    const localUrl = `./${CONFIG.excelFile.split('/').map(encodeURIComponent).join('/')}`;
    const isLocalHost = /^(localhost|127\.0\.0\.1)$/i.test(location.hostname);

    // Local dev server preview: prefer workspace Excel first, then fall back to remote.
    if (isLocalHost) urls.push(localUrl);
    if (CONFIG.dataUrl) urls.push(CONFIG.dataUrl);
    const primary = githubRawUrl(CONFIG.dataBranch);
    if (primary) urls.push(primary);
    if (location.protocol === 'file:') urls.push(localUrl);
    return [...new Set(urls)];
  }

  function bust(url) {
    const join = url.includes('?') ? '&' : '?';
    return `${url}${join}ltia_excel_cache=${Date.now()}`;
  }

  async function fetchWorkbook() {
    const errors = [];
    for (const url of candidates()) {
      try {
        const response = await fetch(bust(url), { cache: 'no-store' });
        if (!response.ok) throw new Error(`HTTP ${response.status}`);
        const buffer = await response.arrayBuffer();
        if (!buffer.byteLength) throw new Error('Empty workbook');
        return { payload: parseWorkbook(buffer), url };
      } catch (err) {
        errors.push(`${url}: ${err.message}`);
      }
    }
    throw new Error(`Cannot load Excel source. ${errors.join(' | ')}`);
  }

  window.LTIAExcelLoader = {
    load: fetchWorkbook,
    config: CONFIG
  };
})();

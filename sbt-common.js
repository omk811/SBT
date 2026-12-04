/* الطبقة المشتركة لنظام رصد السلوكيات ومتابعة التحصيل — الأستاذ خليل البلوشي */
window.SBT_CONFIG = {
  GOOGLE_SHEET_URL: 'https://script.google.com/macros/s/AKfycbwIR8Utx0pbm02LfF45HR1JmUkgXSZwfGE7xS29Opypii9KUbp1NgET2ShwyOaewNY/exec',
  TEACHER_NAME: 'الأستاذ خليل البلوشي',
  SUBJECT_LINE: 'مادة اللغة العربية – الصف الخامس الأساسي',
  TIMEZONE: 'Asia/Muscat',
  DEFAULT_CLASSES: ['الخامس/1', 'الخامس/2', 'الخامس/3']
};

(() => {
  let toastTimer = null;

  const BEHAVIOR_LEVELS = {
    'الحديث الجانبي المستمر أثناء الحصة': 1,
    'الضحك والقهقهة بلا مبرر': 1,
    'التحرك من المقعد دون استئذان': 1,
    'اللعب بالأدوات المدرسية أثناء الشرح': 1,
    'التشويش والإزعاج المتعمد': 1,
    'عدم الإنصات لتوجيهات المعلم': 1,
    'المقاطعة المتكررة للمعلم': 1,
    'طلبات الخروج للحمام بشكل متكرر': 1,
    'شرب الماء بشكل مبالغ فيه': 1,
    'تناول المأكولات أثناء الحصة': 1,
    'النوم أو وضع الرأس على الطاولة': 1,
    'التأخر المتكرر عن الحصص': 2,
    'عدم الالتزام بالزي المدرسي': 2,
    'الخروج من الصف دون إذن': 2,
    'الانشغال بالهاتف أو الأجهزة الإلكترونية': 2,
    'العزلة وعدم الاندماج مع الزملاء': 1,
    'التكبر والغرور': 2,
    'السخرية والاستهزاء بالآخرين': 2,
    'الإساءة اللفظية للزملاء': 3,
    'الشجار والمشادات مع الزملاء': 3,
    'النميمة ونقل الكلام بين الطلبة': 3,
    'إثارة المشاكل والفتن عمداً': 3,
    'التنمر على الزملاء': 3,
    'الاستيلاء على ممتلكات الزملاء': 3,
    'عدم احترام المعلمين والإداريين': 3
  };

  function normalizeReportType(r) {
    if (r.reportType === 'academic') return 'academic';
    if (r.reportType === 'positive' || r.isPositive === true || r.isPositive === 'true') return 'positive';
    return 'negative';
  }

  window.SBT = {
    config: window.SBT_CONFIG,

    escapeHTML(value = '') {
      return String(value).replace(/[&<>'"]/g, c => ({
        '&': '&amp;',
        '<': '&lt;',
        '>': '&gt;',
        "'": '&#39;',
        '"': '&quot;'
      }[c]));
    },

    todayISO() {
      return new Intl.DateTimeFormat('en-CA', {
        timeZone: window.SBT_CONFIG.TIMEZONE,
        year: 'numeric',
        month: '2-digit',
        day: '2-digit'
      }).format(new Date());
    },

    formatDate(dateStr, style = 'numeric') {
      const clean = String(dateStr || '').slice(0, 10);
      if (!/^\d{4}-\d{2}-\d{2}$/.test(clean)) return clean || 'غير محدد';
      const dt = new Date(`${clean}T12:00:00+04:00`);
      const options = style === 'long'
        ? { timeZone: window.SBT_CONFIG.TIMEZONE, year: 'numeric', month: 'long', day: 'numeric' }
        : { timeZone: window.SBT_CONFIG.TIMEZONE, year: 'numeric', month: '2-digit', day: '2-digit' };
      return dt.toLocaleDateString('ar-EG', options);
    },

    level(value, explicitLevel) {
      if (explicitLevel === 1 || explicitLevel === 2 || explicitLevel === 3) return explicitLevel;
      const text = String(value || '').trim();
      if (BEHAVIOR_LEVELS[text]) return BEHAVIOR_LEVELS[text];
      if (['الشجار', 'النميمة', 'المشاكل', 'التنمر', 'الاستيلاء', 'ألفاظ نابية', 'الإساءة اللفظية', 'عدم احترام المعلمين'].some(k => text.includes(k))) return 3;
      if (['الحديث', 'الضحك', 'التحرك', 'اللعب', 'التشويش', 'عدم الإنصات', 'المقاطعة', 'تناول المأكولات', 'شرب الماء', 'الخروج للحمام', 'النوم'].some(k => text.includes(k))) return 1;
      return 2;
    },

    getBadgeInfo(behavior, isPositive, reportType) {
      if (reportType === 'academic') return { cls: 'badge-academic', text: 'متابعة تحصيلية' };
      if (isPositive || reportType === 'positive') return { cls: 'badge-positive', text: '⭐ تميز' };
      const lvl = this.level(behavior);
      return {
        cls: ['', 'badge-advice', 'badge-warning', 'badge-alert'][lvl],
        text: ['', 'نصح', 'تنبيه', 'إنذار'][lvl]
      };
    },

    sortReportsDesc(reports) {
      return [...reports].sort((a, b) => {
        const d = String(b.date || '').localeCompare(String(a.date || ''));
        if (d !== 0) return d;
        return String(b.timestamp || '').localeCompare(String(a.timestamp || ''));
      });
    },

    renderStudentReportHTML(report) {
      const type = normalizeReportType(report);
      const academic = type === 'academic';
      const positive = type === 'positive';
      const title = academic
        ? 'تقرير متابعة تحصيلية وخطة دعم'
        : positive
          ? 'تقرير تقدير وتميّز طلابي'
          : 'تقرير متابعة سلوكية وتربوية';
      const heading = academic
        ? 'مهارات وجوانب تحتاج إلى متابعة'
        : positive
          ? 'جوانب التميّز والإيجابيات'
          : 'الملاحظات السلوكية المرصودة';
      const kindLabel = academic ? 'متابعة تحصيلية' : positive ? 'تقرير إيجابي' : 'متابعة تربوية';
      const mark = academic ? '📘' : positive ? '⭐' : '📋';
      const closing = academic
        ? 'نأمل تعاون الأسرة في متابعة الطالب ودعمه دراسياً بما يسهم في رفع مستواه التحصيلي.'
        : positive
          ? 'نثمّن هذا الأداء المتميّز، ونشكر الأسرة على دعمها المستمر، مع تمنياتنا للطالب بمزيد من النجاح.'
          : 'نأمل تعاون الأسرة في متابعة الطالب وتعزيز السلوك الإيجابي، بما يسهم في تقدمه الدراسي والتربوي.';

      const section = (secTitle, body) => body
        ? `<section class="report-section"><div class="report-section-title">${secTitle}</div><div class="report-text">${this.escapeHTML(body)}</div></section>`
        : '';

      const itemsHTML = (report.behaviors || [])
        .map((b, i) => `<div class="report-item"><span class="report-item-index">${i + 1}</span><span>${this.escapeHTML(b)}</span></div>`)
        .join('');
      const compactCls = (report.behaviors || []).length >= 5 ? ' compact-cols' : '';

      return `<article class="student-report ${type}" aria-label="${title}">
  <header class="report-top">
    <div class="report-mark">${mark}</div>
    <div class="report-heading"><h2>${title}</h2><p>${this.escapeHTML(window.SBT_CONFIG.SUBJECT_LINE)}</p></div>
    <span class="report-kind">${kindLabel}</span>
  </header>
  <section class="report-meta">
    <div class="meta-card"><small>اسم الطالب</small><strong>${this.escapeHTML(report.studentName)}</strong></div>
    <div class="meta-card"><small>الشعبة</small><strong>${this.escapeHTML(report.className || 'غير محدد')}</strong></div>
    <div class="meta-card"><small>التاريخ</small><strong>${this.formatDate(report.date)}</strong></div>
  </section>
  <section class="report-section">
    <div class="report-section-title">${heading}</div>
    <div class="report-items${compactCls}">${itemsHTML}</div>
  </section>
  ${section('ملاحظات المعلم', report.notes)}
  ${!positive ? section('الإجراء التربوي المتخذ', report.actionTaken) : ''}
  <div class="report-message">${closing}</div>
  <div class="report-signatures">
    <div><div class="signature-line"></div><strong>توقيع المعلم</strong></div>
    <div><div class="signature-line"></div><strong>توقيع ولي الأمر</strong></div>
  </div>
  <footer class="report-credit">إعداد ومتابعة: <strong>${this.escapeHTML(window.SBT_CONFIG.TEACHER_NAME)}</strong></footer>
</article>`;
    },

    renderStudentSummaryHTML(studentName, className, reports) {
      const sorted = this.sortReportsDesc(reports);
      const posCount = sorted.filter(r => normalizeReportType(r) === 'positive').length;
      const negCount = sorted.filter(r => normalizeReportType(r) === 'negative').length;
      const acadCount = sorted.filter(r => normalizeReportType(r) === 'academic').length;

      const entriesHTML = sorted.map(r => {
        const type = normalizeReportType(r);
        const label = type === 'academic' ? '📘 تحصيلي' : type === 'positive' ? '⭐ إيجابي' : '⚠️ سلبي';
        const items = (r.behaviors || []).map(b => `• ${this.escapeHTML(b)}`).join('<br>');
        const notes = r.notes ? `<div style="margin-top:6px;color:#444;"><strong>الملاحظات:</strong> ${this.escapeHTML(r.notes)}</div>` : '';
        const action = r.actionTaken ? `<div style="margin-top:4px;color:#8a4b00;"><strong>الإجراء:</strong> ${this.escapeHTML(r.actionTaken)}</div>` : '';
        return `<div class="summary-entry">
          <div class="summary-entry-head"><span>${label}</span><span>${this.formatDate(r.date)}</span></div>
          <div>${items}</div>${notes}${action}
        </div>`;
      }).join('');

      return `<article class="student-report" aria-label="ملخص تقارير الطالب">
  <header class="report-top">
    <div class="report-mark">📑</div>
    <div class="report-heading"><h2>الملف الشامل لمتابعة الطالب</h2><p>${this.escapeHTML(window.SBT_CONFIG.SUBJECT_LINE)}</p></div>
    <span class="report-kind">ملخص شامل</span>
  </header>
  <section class="report-meta">
    <div class="meta-card"><small>اسم الطالب</small><strong>${this.escapeHTML(studentName)}</strong></div>
    <div class="meta-card"><small>الشعبة</small><strong>${this.escapeHTML(className || 'غير محدد')}</strong></div>
    <div class="meta-card"><small>تاريخ الطباعة</small><strong>${this.formatDate(this.todayISO())}</strong></div>
  </section>
  <section class="summary-stats">
    <div class="summary-stat"><small>إجمالي التقارير</small><strong>${sorted.length}</strong></div>
    <div class="summary-stat" style="border-color:#a5d6a7;"><small>إيجابية</small><strong style="color:#2e7d32;">${posCount}</strong></div>
    <div class="summary-stat" style="border-color:#ffcdd2;"><small>سلبية</small><strong style="color:#c1292e;">${negCount}</strong></div>
    <div class="summary-stat" style="border-color:#b3e5fc;"><small>تحصيلية</small><strong style="color:#0277bd;">${acadCount}</strong></div>
  </section>
  <section class="report-section">
    <div class="report-section-title">سجل التقارير المرصودة</div>
    <div class="report-items">${entriesHTML}</div>
  </section>
  <div class="report-signatures">
    <div><div class="signature-line"></div><strong>توقيع المعلم</strong></div>
    <div><div class="signature-line"></div><strong>توقيع ولي الأمر</strong></div>
  </div>
  <footer class="report-credit">إعداد ومتابعة: <strong>${this.escapeHTML(window.SBT_CONFIG.TEACHER_NAME)}</strong></footer>
</article>`;
    },

    buildWhatsAppMessage(report, options = {}) {
      const type = normalizeReportType(report);
      const academic = type === 'academic';
      const positive = type === 'positive';
      const includeGreeting = options.includeGreeting !== false;
      const formattedDate = this.formatDate(report.date, 'long');
      const className = report.className || 'غير محدد';

      let message = '';
      if (includeGreeting) {
        message += `السلام عليكم ورحمة الله وبركاته\nولي أمر الطالب/ة: *${report.studentName}*\n`;
        if (positive) message += `يسرنا أن نبلغكم بتميز ابنكم/ابنتكم 🌟\n`;
      }

      const headerTitle = academic
        ? '📘 *تقرير متابعة تحصيلية*'
        : positive
          ? '⭐ *تقرير تقدير وتميز طلابي*'
          : '📋 *تقرير متابعة الطالب*';

      const sectionTitle = academic
        ? '📘 *مهارات وجوانب تحتاج إلى متابعة:*'
        : positive
          ? '✨ *نقاط التميز والإيجابيات:*'
          : '📌 *الجوانب المرصودة:*';

      message += `━━━━━━━━━━\n${headerTitle}\n━━━━━━━━━━\n`;
      message += `📅 *التاريخ:* ${formattedDate}\n🏫 *الشعبة:* ${className}\n`;
      if (!includeGreeting) message += `👤 *الطالب:* ${report.studentName}\n`;
      message += `━━━━━━━━━━\n${sectionTitle}\n━━━━━━━━━━\n`;

      (report.behaviors || []).forEach((behavior, index) => {
        if (positive) {
          message += `${index + 1}. ⭐ ${behavior}\n\n`;
        } else if (academic) {
          message += `${index + 1}. 📘 ${behavior}\n\n`;
        } else {
          const lvl = this.level(behavior);
          const badge = lvl === 1 ? '🔵 نصح' : lvl === 2 ? '🟠 تنبيه' : '🔴 إنذار';
          message += `${index + 1}. ${badge}\n   ${behavior}\n\n`;
        }
      });

      if (report.notes) {
        message += `━━━━━━━━━━\n📝 *الملاحظات:*\n━━━━━━━━━━\n${report.notes}\n\n`;
      }
      if (!positive && report.actionTaken) {
        message += `━━━━━━━━━━\n⚖️ *الإجراء المتخذ:*\n━━━━━━━━━━\n${report.actionTaken}\n\n`;
      }

      if (positive) {
        message += `━━━━━━━━━━\nنشكركم على دعمكم المستمر لابنكم/ابنتكم\nونتمنى له/لها مزيداً من التفوق والتميز 🌟\n━━━━━━━━━━`;
      } else if (academic) {
        message += `نرجو تعاونكم معنا في متابعة الطالب دراسياً ودعمه لتحقيق أفضل النتائج.\nشكراً لكم.`;
      } else {
        message += `نرجو منكم التعاون معنا لتحسين سلوك الطالب/ة.\nشكراً لكم.`;
      }
      return message;
    },

    openWhatsAppSmart(message, phone = '') {
      const text = encodeURIComponent(message);
      const number = String(phone || '').replace(/\D/g, '');
      const query = `${number ? `phone=${number}&` : ''}text=${text}`;
      const ua = navigator.userAgent || '';
      const isAndroid = /Android/i.test(ua);
      const isAppleMobile = /iPhone|iPad|iPod/i.test(ua) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
      const fallback = number ? `https://wa.me/${number}?text=${text}` : `https://wa.me/?text=${text}`;

      if (isAndroid || isAppleMobile) {
        let timer;
        const cancel = () => { if (document.hidden && timer) clearTimeout(timer); };
        document.addEventListener('visibilitychange', cancel, { once: true });
        timer = setTimeout(() => { if (!document.hidden) window.location.href = fallback; }, 1600);
        window.location.href = isAndroid
          ? `intent://send?${query}#Intent;scheme=whatsapp;package=com.whatsapp;end`
          : `whatsapp://send?${query}`;
        this.showToast('✅ جاري فتح تطبيق واتساب...');
        return;
      }

      window.open(`https://web.whatsapp.com/send?${query}`, '_blank', 'noopener');
      this.showToast('✅ جاري فتح واتساب ويب...');
    },

    showToast(message) {
      const toast = document.getElementById('toast');
      if (!toast) return;
      toast.textContent = message;
      toast.classList.add('show');
      if (toastTimer) clearTimeout(toastTimer);
      toastTimer = setTimeout(() => toast.classList.remove('show'), 3200);
    },

    exportCSV(reports, filename = `sbt-reports-${this.todayISO()}.csv`) {
      const headers = ['التاريخ', 'اسم الطالب', 'الشعبة', 'نوع التقرير', 'السلوكيات / الجوانب', 'الملاحظات', 'الإجراء المتخذ'];
      const esc = v => `"${String(v ?? '').replace(/"/g, '""')}"`;
      const rows = reports.map(r => {
        const type = normalizeReportType(r);
        const typeLabel = type === 'academic' ? 'تحصيلي' : type === 'positive' ? 'إيجابي' : 'سلبي';
        return [
          r.date || '',
          r.studentName || '',
          r.className || '',
          typeLabel,
          (r.behaviors || []).join(' | '),
          r.notes || '',
          r.actionTaken || ''
        ].map(esc).join(',');
      });
      const csv = '\uFEFF' + [headers.map(esc).join(','), ...rows].join('\r\n');
      const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = filename;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
    },

    async request(url, action, payload = {}, code = sessionStorage.getItem('accessCode') || '') {
      const endpoint = url || window.SBT_CONFIG.GOOGLE_SHEET_URL;
      const controller = new AbortController();
      const timer = setTimeout(() => controller.abort(), 25000);
      try {
        const response = await fetch(endpoint, {
          method: 'POST',
          headers: { 'Content-Type': 'text/plain;charset=utf-8' },
          body: JSON.stringify({ ...payload, action, accessCode: code }),
          signal: controller.signal
        });
        if (!response.ok) throw new Error('تعذر الاتصال بالخادم');
        const result = await response.json();
        if (!result.success) throw new Error(result.error || 'تعذر تنفيذ العملية');
        if (action === 'list') {
          if (!Array.isArray(result.records)) throw new Error('استجابة غير متوافقة؛ حدّث ملف Code.gs');
          result.records = result.records.map(r => {
            const reportType = normalizeReportType(r);
            return {
              ...r,
              id: String(r.id || r.timestamp || ''),
              reportType,
              isPositive: reportType === 'positive',
              behaviors: Array.isArray(r.behaviors) ? r.behaviors : [],
              actionTaken: r.actionTaken ?? r.action ?? ''
            };
          });
        }
        return result;
      } catch (e) {
        if (e.name === 'AbortError') throw new Error('انتهت مهلة الاتصال؛ حدّث التقارير للتحقق قبل إعادة الحفظ');
        throw e;
      } finally {
        clearTimeout(timer);
      }
    },

    async printOnePage(containerSelector) {
      if (document.fonts) await document.fonts.ready;
      const container = document.querySelector(containerSelector);
      const reportEl = container && container.querySelector('.student-report');
      if (reportEl) {
        reportEl.style.removeProperty('--print-scale');
        // تقدير ارتفاع المحتوى داخل صفحة A4 (281mm ~ 1040px عند 96dpi مع هامش أمان)
        const wasHidden = getComputedStyle(container).display === 'none';
        const prevCss = container.style.cssText;
        if (wasHidden) {
          container.style.cssText = 'display:block;position:fixed;left:-9999px;top:0;width:730px;visibility:hidden;';
        }
        const height = reportEl.scrollHeight;
        if (wasHidden) container.style.cssText = prevCss;

        const maxOnePageHeight = 960;
        if (height > maxOnePageHeight) {
          const scale = Math.max(0.55, Math.min(1, Number((maxOnePageHeight / height).toFixed(3))));
          reportEl.style.setProperty('--print-scale', String(scale));
        }

        const cleanup = () => reportEl.style.removeProperty('--print-scale');
        window.addEventListener('afterprint', cleanup, { once: true });
        setTimeout(cleanup, 4000);
      }
      window.print();
    },

    logout() {
      sessionStorage.removeItem('accessCode');
      sessionStorage.removeItem('isLoggedIn');
      location.replace('index.html');
    }
  };
})();

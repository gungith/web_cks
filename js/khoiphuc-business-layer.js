(function () {
  function getOrganizationName(item) {
    if (Array.isArray(item)) return String(item[0] || '').trim();
    return String(item && (item.tenCoQuan || item.TenCoQuan) || '').trim();
  }

  function normalizeOrganizationName(value) {
    return String(value || '').trim().toLowerCase().replace(/\s+/g, ' ');
  }

  function removeTrailingSoSuffix(value) {
    const text = String(value || '').trim().replace(/\s+/g, ' ');
    const suffixPattern = /\s+(?:Sở|SỞ)(?=\s|$)/g;
    let match;
    let suffixIndex = -1;

    while ((match = suffixPattern.exec(text)) !== null) {
      suffixIndex = match.index;
    }

    if (suffixIndex < 0) return text;
    return text.slice(0, suffixIndex).replace(/[\s\-–—,;:]+$/, '').trim();
  }

  function combineCoQuanAndDonVi(coQuan, donVi) {
    const agency = String(coQuan || '').trim().replace(/\s+/g, ' ');
    const unit = String(donVi || '').trim().replace(/\s+/g, ' ');
    const normalizedAgency = normalizeOrganizationName(agency);
    const normalizedUnit = normalizeOrganizationName(unit);

    if (!unit || normalizedAgency === normalizedUnit || normalizedAgency.startsWith(`${normalizedUnit} `)) {
      return agency;
    }
    return `${unit} ${agency}`.trim();
  }

  function formatCoQuanForWord(coQuan, donVi) {
    const fullCoQuan = combineCoQuanAndDonVi(coQuan, donVi).replace(/\s+/g, ' ');
    const unit = String(donVi || '').trim().replace(/\s+/g, ' ');
    const normalizedFull = normalizeOrganizationName(fullCoQuan);
    const normalizedUnit = normalizeOrganizationName(unit);

    if (unit && normalizedFull === normalizedUnit) return removeTrailingSoSuffix(unit);

    const unitIsPrefix = unit && normalizedFull.startsWith(`${normalizedUnit} `);
    const agency = unitIsPrefix ? fullCoQuan.slice(unit.length).trim() : fullCoQuan;
    const ubndRegex = /(Ủy|Uỷ)\s+ban\s+nhân\s+dân\s*|UBND\s*/gi;
    const duplicateUbndRegex = /((?:(?:Ủy|Uỷ)\s+ban\s+nhân\s+dân)|UBND)(?:\s+(?:(?:Ủy|Uỷ)\s+ban\s+nhân\s+dân)|UBND)+/gi;
    const hasDuplicateUbnd = /(?:(?:Ủy|Uỷ)\s+ban\s+nhân\s+dân|UBND)(?:\s+(?:Ủy|Uỷ)\s+ban\s+nhân\s+dân|UBND)+/i.test(agency);
    const ubndMatch = agency.match(/(Ủy|Uỷ)\s+ban\s+nhân\s+dân\s*|UBND\s*/i);
    const hasNameBeforeUbnd = ubndMatch
      && agency.slice(0, ubndMatch.index).replace(/[\s\-–—,;:]+/g, '').trim();
    let coQuanWord = hasDuplicateUbnd
      ? agency.replace(duplicateUbndRegex, '$1')
      : (hasNameBeforeUbnd ? agency.replace(ubndRegex, '') : agency);
    coQuanWord = coQuanWord
      .replace(/\s+/g, ' ')
      .replace(/\s*-\s*$/, '')
      .replace(/^\s*-\s*/, '')
      .trim();
    coQuanWord = coQuanWord.replace(/-\s*(phường|xã|quận|huyện|tỉnh|thành phố|thị xã|thị trấn)\b/gi, '$1');
    if (!coQuanWord) coQuanWord = agency;

    const formattedCoQuan = unitIsPrefix ? `${unit} ${coQuanWord}`.trim() : coQuanWord || fullCoQuan;
    return removeTrailingSoSuffix(formattedCoQuan) || fullCoQuan;
  }

  function isRecordFlagEnabled(value) {
    return value === true || value === 1 || value === '1' || value === 'true' || value === 'Có';
  }

  function readApiField(record, names) {
    for (const name of names) {
      if (record[name] !== undefined && record[name] !== null) return record[name];
    }
    return '';
  }

  function normalizeRecords(data) {
    return data.map(row => ({
      id: row.id,
      rowId: row.rowId,
      ngay: row.ngay,
      soCongVan: row.soCongVan,
      ngayCongVan: row.ngayCongVan,
      donVi: row.donVi,
      coQuan: row.coQuan,
      soLuong: row.soLuong || 0,
      daXuLy: row.daXuLy,
      daPhucDap: row.daPhucDap,
      nopOnline: readApiField(row, ['nopOnline', 'Nộp online', 'Nộp Online']),
      ghiChu: readApiField(row, ['ghiChu', 'Ghi chú']),
      trichYeu: row.trichYeu
    }));
  }

  function isProcessedCountComplete(processedCount, requiredCount) {
    return Number.isFinite(processedCount) && processedCount === requiredCount;
  }

  function escapeHtml(value) {
    return String(value || '').replace(/[&<>"']/g, character => ({
      '&': '&amp;',
      '<': '&lt;',
      '>': '&gt;',
      '"': '&quot;',
      "'": '&#39;'
    })[character]);
  }

  function formatDateVN(dateString) {
    if (!dateString || dateString === '-') return '-';
    if (dateString.includes('/')) return dateString;
    const parts = dateString.split('-');
    if (parts.length === 3) return `${parts[2]}/${parts[1]}/${parts[0]}`;
    return dateString;
  }

  function removeVietnameseTones(value) {
    if (!value) return "";
    let text = value;
    text = text.replace(/à|á|ạ|ả|ã|â|ầ|ấ|ậ|ẩ|ẫ|ă|ằ|ắ|ặ|ẳ|ẵ/g, "a");
    text = text.replace(/è|é|ẹ|ẻ|ẽ|ê|ề|ế|ệ|ể|ễ/g, "e");
    text = text.replace(/ì|í|ị|ỉ|ĩ/g, "i");
    text = text.replace(/ò|ó|ọ|ỏ|õ|ô|ồ|ố|ộ|ổ|ỗ|ơ|ờ|ớ|ợ|ở|ỡ/g, "o");
    text = text.replace(/ù|ú|ụ|ủ|ũ|ư|ừ|ứ|ự|ử|ữ/g, "u");
    text = text.replace(/ỳ|ý|ỵ|ỷ|ỹ/g, "y");
    text = text.replace(/đ/g, "d");
    text = text.replace(/À|Á|Ạ|Ả|Ã|Â|Ầ|Ấ|Ậ|Ẩ|Ẫ|Ă|Ằ|Ắ|Ặ|Ẳ|Ẵ/g, "A");
    text = text.replace(/È|É|Ẹ|Ẻ|Ẽ|Ê|Ề|Ế|Ệ|Ể|Ễ/g, "E");
    text = text.replace(/Ì|Í|Ị|Ỉ|Ĩ/g, "I");
    text = text.replace(/Ò|Ó|Ọ|Ỏ|Õ|Ô|Ồ|Ố|Ộ|Ổ|Ỗ|Ơ|Ờ|Ớ|Ợ|Ở|Ỡ/g, "O");
    text = text.replace(/Ù|Ú|Ụ|Ủ|Ũ|Ư|Ừ|Ứ|Ự|Ử|Ữ/g, "U");
    text = text.replace(/Ỳ|Ý|Ỵ|Ỷ|Ỹ/g, "Y");
    text = text.replace(/Đ/g, "D");
    return text.replace(/[^a-zA-Z0-9 ]/g, "").replace(/\s+/g, "_");
  }

  function filterRecords(records, filters) {
    const today = new Date(filters.today || new Date());
    today.setHours(0, 0, 0, 0);
    const searchQuery = String(filters.searchQuery || '').toLowerCase().trim();

    return records.filter(item => {
      if (!item.ngay && !searchQuery) return false;
      let matchDate = true;

      if (!searchQuery || filters.applyDateWithSearch) {
        const itemDate = new Date(item.ngay);
        itemDate.setHours(0, 0, 0, 0);
        if (filters.filterType === 'today') {
          matchDate = itemDate.getTime() === today.getTime();
        } else if (filters.filterType === 'week') {
          const currentDayOfWeek = today.getDay() === 0 ? 6 : today.getDay() - 1;
          const startOfWeek = new Date(today);
          startOfWeek.setDate(today.getDate() - currentDayOfWeek);
          const endOfWeek = new Date(startOfWeek);
          endOfWeek.setDate(startOfWeek.getDate() + 6);
          matchDate = itemDate >= startOfWeek && itemDate <= endOfWeek;
        } else if (filters.filterType === 'month') {
          matchDate = itemDate.getFullYear() === today.getFullYear()
            && itemDate.getMonth() === today.getMonth();
        } else if (filters.filterType === 'custom' && filters.customDate) {
          matchDate = item.ngay === filters.customDate;
        } else if (filters.filterType === 'range') {
          if (filters.startDate && filters.endDate) {
            matchDate = item.ngay >= filters.startDate && item.ngay <= filters.endDate;
          } else if (filters.startDate) {
            matchDate = item.ngay >= filters.startDate;
          } else if (filters.endDate) {
            matchDate = item.ngay <= filters.endDate;
          }
        }
      }

      const matchesStatus = !filters.onlyUnanswered
        || (!isRecordFlagEnabled(item.daPhucDap) && !isRecordFlagEnabled(item.nopOnline));
      const matchesSearch = !searchQuery
        || String(item.soCongVan || '').toLowerCase().includes(searchQuery);
      return matchDate && matchesStatus && matchesSearch;
    });
  }

  function calculateKpis(data) {
    let totalQty = 0;
    let daXuLy = 0;
    let phucDap = 0;
    data.forEach(item => {
      totalQty += Number(item.soLuong) || 0;
      if (Number(item.daXuLy) > 0) daXuLy++;
      if (isRecordFlagEnabled(item.daPhucDap) || isRecordFlagEnabled(item.nopOnline)) phucDap++;
    });

    const total = data.length;
    return {
      total,
      totalQty,
      daXuLy,
      phucDap,
      chuaPD: total - phucDap,
      rate: total > 0 ? Math.round((phucDap / total) * 100) : 0
    };
  }

  window.KhoiPhucBusiness = {
    getOrganizationName,
    normalizeOrganizationName,
    removeTrailingSoSuffix,
    combineCoQuanAndDonVi,
    formatCoQuanForWord,
    isRecordFlagEnabled,
    readApiField,
    normalizeRecords,
    isProcessedCountComplete,
    escapeHtml,
    formatDateVN,
    removeVietnameseTones,
    filterRecords,
    calculateKpis
  };
})();

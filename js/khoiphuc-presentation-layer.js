    const {
      getOrganizationName,
      normalizeOrganizationName,
      combineCoQuanAndDonVi,
      formatCoQuanForWord,
      isRecordFlagEnabled,
      escapeHtml,
      formatDateVN,
      removeVietnameseTones
    } = window.KhoiPhucBusiness;

    let danhSachCoQuanData = [];
     let donViTomSelect = null;

     function toggleClearCoQuanBtn() {
       const input = document.getElementById('inputCoQuan');
       document.getElementById('btnClearCoQuan').classList.toggle('hidden', !input.value.trim());
     }

     function clearCoQuanInput() {
       const input = document.getElementById('inputCoQuan');
       input.value = '';
       handleCoQuanChange();
       input.focus();
     }

     function toggleClearDonViBtn() {
       const select = document.getElementById('inputDonVi');
       const hasValue = donViTomSelect ? Boolean(donViTomSelect.getValue()) : Boolean(select.value);
       document.getElementById('btnClearDonVi').classList.toggle('hidden', !hasValue);
     }

     function clearDonViInput() {
       const select = document.getElementById('inputDonVi');
       if (donViTomSelect) {
         donViTomSelect.clear();
         donViTomSelect.focus();
       } else {
         select.value = '';
         select.focus();
       }
       toggleClearDonViBtn();
     }

     function updateDonViOptions(units) {
       const select = document.getElementById('inputDonVi');

       if (donViTomSelect) {
         donViTomSelect.clear(true);
         donViTomSelect.clearOptions();
       }

       select.innerHTML = '';
       const placeholder = document.createElement('option');
       placeholder.value = '';
       placeholder.textContent = '-- Chọn đơn vị --';
       select.appendChild(placeholder);

       if (donViTomSelect) {
         units.forEach(unit => donViTomSelect.addOption({ value: unit, text: unit }));
         donViTomSelect.refreshOptions(false);
         if (units.length) donViTomSelect.enable();
         else donViTomSelect.disable();
         toggleClearDonViBtn();
         return;
       }

       units.forEach(unit => {
         const option = document.createElement('option');
         option.value = unit;
         option.textContent = unit;
         select.appendChild(option);
       });
       select.disabled = units.length === 0;
       toggleClearDonViBtn();
     }

        // HÀM LOAD DANH SÁCH CƠ QUAN TỪ SHEET
    async function loadDanhSachCoQuan() {
      try {
        const data = await window.KhoiPhucData.getOrganizations();
        
        if (Array.isArray(data)) {
          danhSachCoQuanData = data;
          
          const datalist = document.getElementById('danhSachCoQuan');
          datalist.innerHTML = ''; // Xóa dữ liệu cũ
          const organizationKeys = new Set();
          
          data.forEach(item => {
            const tenCQ = getOrganizationName(item);
            const organizationKey = normalizeOrganizationName(tenCQ);

            if (tenCQ && !organizationKeys.has(organizationKey)) {
              organizationKeys.add(organizationKey);
              const option = document.createElement('option');
              option.value = tenCQ;
              datalist.appendChild(option);
            }
          });
          handleCoQuanChange();
        }
      } catch (err) {
        console.error("Lỗi load danh sách cơ quan:", err);
      }
    }

        // HÀM TỰ ĐỘNG ĐIỀN MAIL KHI CHỌN CƠ QUAN
    function handleCoQuanChange() {
      const selectedCoQuan = normalizeOrganizationName(document.getElementById('inputCoQuan').value);
      const units = [];
      const unitKeys = new Set();
      const found = selectedCoQuan
        ? danhSachCoQuanData.find(item => normalizeOrganizationName(getOrganizationName(item)) === selectedCoQuan)
        : undefined;

      if (selectedCoQuan) {
        danhSachCoQuanData.forEach(item => {
          if (normalizeOrganizationName(getOrganizationName(item)) !== selectedCoQuan) return;
          const unit = String(item && item.donViCap2 || '').trim();
          const unitKey = normalizeOrganizationName(unit);
          if (unit && !unitKeys.has(unitKey)) {
            unitKeys.add(unitKey);
            units.push(unit);
          }
        });
      }

      updateDonViOptions(units);
      toggleClearCoQuanBtn();
      
      const mailInput = document.getElementById('inputMail'); 
      if (mailInput) {
         if (found) {
            let mail = found.mailCongVu || found.MailCongVu || "";
            if (Array.isArray(found)) mail = found[1] || "";
            mailInput.value = mail;
         } else {
            mailInput.value = '';
         }
      }
    }

    // ==========================================
    // QUẢN LÝ FILE MẪU BẰNG INDEXEDDB
    // ==========================================
    let templateArrayBuffer = null;
    async function loadSavedTemplate() {
      try {
        const savedTemplate = await window.KhoiPhucData.getTemplate();
        if (savedTemplate) {
          templateArrayBuffer = savedTemplate.data;
          document.getElementById('templateNameDisplay').innerText = savedTemplate.name;
          document.getElementById('templateNameDisplay').classList.remove('text-indigo-600');
          document.getElementById('templateNameDisplay').classList.add('text-emerald-600');
        }
        updateUploadButtonState();
      } catch (error) {
        console.error("Lỗi tải file mẫu:", error);
        showToast("Không thể tải file mẫu đã lưu!", "error");
      }
    }

    function loadTemplateFile(event) {
      const file = event.target.files[0];
      if (!file) return;

      if (!file.name.endsWith('.docx')) {
        showToast("Vui lòng chọn đúng file Word (.docx)!", "error");
        return;
      }

      const reader = new FileReader();
      reader.onload = async function(e) {
        try {
          templateArrayBuffer = e.target.result;
          await window.KhoiPhucData.saveTemplate(file.name, templateArrayBuffer);
          document.getElementById('templateNameDisplay').innerText = file.name;
          document.getElementById('templateNameDisplay').classList.remove('text-indigo-600');
          document.getElementById('templateNameDisplay').classList.add('text-emerald-600');
          updateUploadButtonState();
          showToast("Đã lưu file mẫu vào trình duyệt!", "success");
        } catch (error) {
          console.error("Lỗi lưu file mẫu:", error);
          showToast("Không thể lưu file mẫu!", "error");
        }
      };
      reader.readAsArrayBuffer(file);
    }

    async function clearTemplate() {
      if (!confirm("Bạn có chắc chắn muốn xóa file mẫu đã lưu không?")) return;

      try {
        await window.KhoiPhucData.deleteTemplate();
        templateArrayBuffer = null;
        document.getElementById('templateNameDisplay').innerText = "Chưa có";
        document.getElementById('templateNameDisplay').classList.remove('text-emerald-600');
        document.getElementById('templateNameDisplay').classList.add('text-indigo-600');
        updateUploadButtonState();
        showToast("Đã xóa file mẫu!", "success");
      } catch (error) {
        console.error("Lỗi xóa file mẫu:", error);
        showToast("Không thể xóa file mẫu!", "error");
      }
    }

    function updateUploadButtonState() {
      const btn = document.getElementById('btnUploadTemplate');
      if (btn) {
        if (templateArrayBuffer) btn.classList.add('hidden');
        else btn.classList.remove('hidden');
      }
    }

    // ==========================================
    // BIẾN TOÀN CỤC
    // ==========================================
    let lineChartInstance = null;
    let pieChartInstance = null;
    let currentData = [];
    let currentPage = 1;
    const rowsPerPage = 10;
    let isChuaPDFilterActive = false;
    let toastTimeoutId = null;
    let editingRecordIndex = null;
    let recordActionCapabilities = { khoiPhucFullRecordEdit: false };
    let recordActionCapabilitiesLoaded = false;

    const datePickers = {};
    

    function openDatePicker(inputId) {
      if (datePickers[inputId]) datePickers[inputId].open();
    }

    window.addEventListener('DOMContentLoaded', () => {
      // Lấy ngày hiện tại theo chuẩn YYYY-MM-DD để gán vào input
      const today = new Date();
      const yyyy = today.getFullYear();
      const mm = String(today.getMonth() + 1).padStart(2, '0');
      const dd = String(today.getDate()).padStart(2, '0');
      const todayString = `${yyyy}-${mm}-${dd}`;

      const inputNgay = document.getElementById('inputNgay');
      const inputNgayCongVan = document.getElementById('inputNgayCongVan');
      if (typeof flatpickr === 'function') {
        const datePickerOptions = {
          altInput: true,
          altFormat: 'd/m/Y',
          dateFormat: 'Y-m-d',
          allowInput: true,
          disableMobile: true
        };
        datePickers.inputNgay = flatpickr(inputNgay, {
          ...datePickerOptions,
          defaultDate: todayString
        });
        datePickers.inputNgayCongVan = flatpickr(inputNgayCongVan, {
          ...datePickerOptions,
          defaultDate: todayString
        });
      } else {
        console.error('Không tải được Flatpickr; không thể khởi tạo trường ngày theo định dạng dd/mm/yyyy.');
      }

      const donViSelect = document.getElementById('inputDonVi');
      if (typeof TomSelect === 'function') {
        donViTomSelect = new TomSelect(donViSelect, {
          create: false,
          maxOptions: null,
          placeholder: '-- Chọn đơn vị --',
          searchField: ['text'],
          onChange: toggleClearDonViBtn
        });
        donViTomSelect.disable();
      } else {
        console.error('Không tải được Tom Select; ô Đơn vị sẽ dùng danh sách chọn thông thường.');
      }

      loadData();
      loadRecordActionCapabilities();
      loadDanhSachCoQuan();
      loadSavedTemplate();
    });

    // ==========================================
    // TIỆN ÍCH
    // ==========================================
    function showToast(message, type = 'success', duration = 3000) {
      const toast = document.getElementById('toast');
      const toastMessage = document.getElementById('toastMessage');
      const toastIcon = document.getElementById('toastIcon');

      clearTimeout(toastTimeoutId);
      toastMessage.innerText = message;
      toast.setAttribute('role', type === 'error' ? 'alert' : 'status');
      toast.setAttribute('aria-live', type === 'error' ? 'assertive' : 'polite');
      toast.setAttribute('aria-hidden', 'false');

      const toastType = ['success', 'info', 'error'].includes(type) ? type : 'error';
      toast.className = `toast-visible toast-${toastType}`;
      toastIcon.innerText = toastType === 'success' ? '✅' : toastType === 'info' ? '⏳' : '❌';

      if (duration > 0) toastTimeoutId = setTimeout(() => {
        toast.className = 'toast-hidden';
        toast.setAttribute('aria-hidden', 'true');
        toastTimeoutId = null;
      }, duration);
    }

    function validateProcessedCount(index, row, action) {
      const input = document.getElementById(`row_daXuLy_${index}`);
      const processedCount = input ? Number(input.value) : Number(row.daXuLy);
      const requiredCount = Number(row.soLuong) || 0;
      if (window.KhoiPhucBusiness.isProcessedCountComplete(processedCount, requiredCount)) return true;

      if (action === 'CẬP NHẬT' || action === 'SOẠN VĂN BẢN') {
        const title = action === 'CẬP NHẬT' ? 'KHÔNG THỂ CẬP NHẬT!' : 'KHÔNG THỂ SOẠN VĂN BẢN!';
        const nextStep = action === 'CẬP NHẬT'
          ? 'Sau đó bấm "Cập nhật" để lưu hồ sơ!'
          : 'Sau đó bấm "Cập nhật" để lưu hồ sơ, rồi bấm "Soạn VB"!';
        window.alert(`${title}\n\nVui lòng kiểm tra lại số lượng hoàn thành!\n\n${nextStep}`);
      } else {
        showToast(`Không thể ${action}: số đã xử lý phải bằng số lượng (${requiredCount}).`, 'error');
      }
      if (input) {
        input.classList.add('border-red-500', 'ring-2', 'ring-red-300');
        if (!input.disabled) input.focus();
        setTimeout(() => input.classList.remove('border-red-500', 'ring-2', 'ring-red-300'), 2000);
      }
      return false;
    }

    async function loadRecordActionCapabilities() {
      try {
        const capabilities = await window.KhoiPhucData.getRecordActionCapabilities();
        recordActionCapabilities = {
          khoiPhucFullRecordEdit: capabilities && capabilities.khoiPhucFullRecordEdit === true
        };
      } catch (err) {
        console.error('Không thể kiểm tra hỗ trợ sửa toàn bộ công văn:', err);
      } finally {
        recordActionCapabilitiesLoaded = true;
      }
    }

    function hasUnsavedRowChanges(row, values) {
      return (Number(row.daXuLy) || 0) !== values.daXuLy
        || isRecordFlagEnabled(row.daPhucDap) !== values.daPhucDap
        || isRecordFlagEnabled(row.nopOnline) !== values.nopOnline
        || String(row.ghiChu || '') !== values.ghiChu;
    }

    // ==========================================
    // TẢI DỮ LIỆU
    // ==========================================
    async function loadData() {
      try {
        const data = await window.KhoiPhucData.getRecords();
        
        if (data && data.status === 'error_all') {
          showToast("Lỗi từ server: " + data.message, "error");
          currentData = [];
        } else if (Array.isArray(data)) {
          currentData = window.KhoiPhucBusiness.normalizeRecords(data);
        } else {
          currentData = [];
        }
        
        filterAndRender();
        showToast("Load data successfully!", "success");
      } catch (err) {
        console.error("Lỗi tải dữ liệu:", err);
        showToast("Không thể kết nối để tải dữ liệu!", "error");
      }
    }

    // ==========================================
    // LỌC & RENDER
    // ==========================================
    function handleFilterChange() {
      const filterType = document.getElementById('filterType').value;
      const customContainer = document.getElementById('customDateContainer');
      const rangeContainer = document.getElementById('rangeDateContainer');

      customContainer.classList.add('hidden');
      rangeContainer.classList.add('hidden');

      if (filterType === 'custom') customContainer.classList.remove('hidden');
      else if (filterType === 'range') rangeContainer.classList.remove('hidden');

      currentPage = 1;
      filterAndRender();
    }

    function handleSearchInput() {
      const searchInput = document.getElementById('searchSoCongVan');
      const btnClear = document.getElementById('btnClearSearch');
      if (searchInput.value.length > 0) btnClear.classList.remove('hidden');
      else btnClear.classList.add('hidden');
      currentPage = 1;
      filterAndRender();
    }

    function clearSearch() {
      document.getElementById('searchSoCongVan').value = '';
      document.getElementById('btnClearSearch').classList.add('hidden');
      handleSearchInput();
    }

    function toggleChuaPDFilter() {
      isChuaPDFilterActive = !isChuaPDFilterActive;
      const btn = document.getElementById('btnFilterChuaPD');
      const alertBox = document.getElementById('chuaPDAlert');

      if (isChuaPDFilterActive) {
        btn.className = "px-3 py-1.5 bg-orange-600 text-white border border-orange-700 rounded-lg text-sm font-medium hover:bg-orange-700 transition shadow-inner";
        alertBox.classList.remove('hidden');
      } else {
        btn.className = "px-3 py-1.5 bg-orange-100 text-orange-700 border border-orange-200 rounded-lg text-sm font-medium hover:bg-orange-200 transition";
        alertBox.classList.add('hidden');
      }
      currentPage = 1;
      filterAndRender();
    }

    function filterAndRender() {
      const filterType = document.getElementById('filterType').value;
      const searchQuery = document.getElementById('searchSoCongVan').value.toLowerCase().trim();
      const filters = {
        filterType,
        customDate: document.getElementById('filterCustomDate').value,
        startDate: document.getElementById('filterStartDate').value,
        endDate: document.getElementById('filterEndDate').value,
        onlyUnanswered: isChuaPDFilterActive
      };
      const summaryData = window.KhoiPhucBusiness.filterRecords(currentData, filters);
      const filteredData = searchQuery
        ? window.KhoiPhucBusiness.filterRecords(currentData, { ...filters, searchQuery })
        : summaryData;

      updateKPIs(summaryData);
      renderTableWithPagination(filteredData);
      renderCharts(summaryData);
      checkNotifications();
    }

    function updateKPIs(data) {
      const kpis = window.KhoiPhucBusiness.calculateKpis(data);
      document.getElementById('kpiTotal').innerText = kpis.total.toLocaleString('vi-VN');
      document.getElementById('kpiTotalQty').innerText = kpis.totalQty.toLocaleString('vi-VN');
      document.getElementById('kpiDaXuLy').innerText = kpis.daXuLy.toLocaleString('vi-VN');
      document.getElementById('kpiPhucDap').innerText = kpis.phucDap.toLocaleString('vi-VN');
      document.getElementById('kpiChuaPD').innerText = kpis.chuaPD.toLocaleString('vi-VN');
      document.getElementById('kpiRate').innerText = kpis.rate + '%';
    }

    function renderTableWithPagination(data) {
      const tbody = document.getElementById('tableBody');
      tbody.innerHTML = "";

      if (!data || data.length === 0) {
        tbody.innerHTML = '<tr><td colspan="11" class="text-center py-4 text-gray-400">Không tìm thấy công văn phù hợp</td></tr>';
        document.getElementById('paginationInfo').innerText = "Hiển thị 0 - 0 của 0 công văn";
        document.getElementById('paginationControls').innerHTML = "";
        return;
      }

      const reversedData = data.slice().reverse();
      const totalPages = Math.ceil(reversedData.length / rowsPerPage);
      if (currentPage > totalPages) currentPage = totalPages;
      if (currentPage < 1) currentPage = 1;

      const startIndex = (currentPage - 1) * rowsPerPage;
      const endIndex = Math.min(startIndex + rowsPerPage, reversedData.length);
      const paginatedData = reversedData.slice(startIndex, endIndex);

      document.getElementById('paginationInfo').innerText = `Hiển thị ${startIndex + 1} - ${endIndex} của ${reversedData.length} công văn`;

      paginatedData.forEach((row) => {
        const actualIndex = currentData.indexOf(row);

        const ngayVal = formatDateVN(row.ngay) || '-';
        const soCVVal = row.soCongVan || '';
        const ngayCVVal = formatDateVN(row.ngayCongVan) || '-';
        const coQuanVal = combineCoQuanAndDonVi(row.coQuan, row.donVi);
        
        const soLuongVal = row.soLuong || 0;
        const daXuLyVal = (row.daXuLy !== undefined && row.daXuLy !== null) ? row.daXuLy : 0;
        const trichYeuVal = row.trichYeu || '';
        const isPD = isRecordFlagEnabled(row.daPhucDap);
        const isNopOnline = isRecordFlagEnabled(row.nopOnline);
        const isDone = isPD || isNopOnline;
        const hideActions = isDone || row.soanVBDone;

        const safeSoCV = String(soCVVal).replace(/'/g, "\\'");

        const rowClass = isDone
          ? "bg-emerald-50/30 hover:bg-emerald-50 border-b border-gray-100"
          : "bg-orange-50/30 hover:bg-orange-50 border-b border-gray-100";

        const disabledAttr = isDone ? 'disabled' : '';

        const actionButton = `
          <div class="document-actions">
            ${hideActions
              ? `<span class="document-status">${isNopOnline ? 'Đã xong' : isPD ? 'Đã xong' : 'Đã soạn VB'}</span>`
              : `<button onclick="updateRowData(${actualIndex}, '${safeSoCV}', this)" class="document-action-button document-action-update">Cập nhật</button>`
            }
            ${hideActions ? '' : `<button onclick="generateWordRow(${actualIndex})" class="document-action-button document-action-compose">📝 Soạn VB</button>`}
            ${hideActions ? '' : `<button type="button" onclick="openEditKhoiPhucModal(${actualIndex})" title="Chỉnh sửa toàn bộ công văn" class="document-action-button document-action-edit">✏️ Sửa</button>`}
          </div>
        `;

        const tr = document.createElement('tr');
        tr.className = rowClass;
        tr.innerHTML = `
          <td class="py-3 px-2 whitespace-nowrap font-medium">${ngayVal}</td>
          <td class="py-3 px-2 font-bold whitespace-nowrap">${soCVVal}</td>
          <td class="py-3 px-2 whitespace-nowrap">${ngayCVVal}</td>
          <td class="py-3 px-2 text-xs font-semibold">${coQuanVal}</td>
          
          <td class="py-2 px-1 text-center font-bold text-purple-700">
            ${soLuongVal}
          </td>
          
          <td class="py-2 px-1 text-center">
            <div class="processed-count-control ${isDone ? 'is-locked' : ''}">
              <input type="number" id="row_daXuLy_${actualIndex}" value="${daXuLyVal}" min="0" ${disabledAttr} class="processed-count-input ${isDone ? 'is-locked' : ''}" aria-label="Đã xử lý công văn ${escapeHtml(soCVVal)}">
              ${isDone ? '' : `<button type="button" onclick="autoFillMaxRow(${actualIndex})" title="Điền số lượng tối đa" aria-label="Điền số lượng tối đa" class="processed-count-fill">⚡</button>`}
            </div>
          </td>
          
          <td class="py-3 px-2 text-center">
            ${isDone
              ? (isPD ? '<span class="row-status-complete">✓</span>' : '<span class="row-status-empty">-</span>')
              : `<input type="checkbox" id="row_pd_${actualIndex}" ${isPD ? 'checked' : ''} aria-label="Phúc đáp công văn ${escapeHtml(soCVVal)}" class="row-status-checkbox">`
            }
          </td>
          
          <td class="py-3 px-2 text-center">
            ${isDone
              ? (isNopOnline ? '<span class="row-status-complete">✓</span>' : '<span class="row-status-empty">-</span>')
              : `<input type="checkbox" id="row_online_${actualIndex}" ${isNopOnline ? 'checked' : ''} aria-label="Nộp online công văn ${escapeHtml(soCVVal)}" onchange="handleOnlineToggle(${actualIndex})" class="row-status-checkbox">`
            }
          </td>
          <td class="py-2 px-1">
            <input type="text" id="row_ghiChu_${actualIndex}" value="${escapeHtml(row.ghiChu)}" ${disabledAttr} class="document-note-input ${isDone ? 'is-locked' : ''}" aria-label="Ghi chú công văn ${escapeHtml(soCVVal)}">
          </td>
          <td class="action-cell py-2 px-2 text-center">${actionButton}</td>
          <td class="py-3 px-2 align-top">
            <div class="document-summary" title="${escapeHtml(trichYeuVal)}">${escapeHtml(trichYeuVal)}</div>
          </td>
        `;
        tbody.appendChild(tr);
      });

      renderPaginationControls(totalPages);
      syncScrollbars();
    }

    function renderPaginationControls(totalPages) {
      const controlsContainer = document.getElementById('paginationControls');
      controlsContainer.innerHTML = "";
      if (totalPages <= 1) return;

      const prevBtn = document.createElement('button');
      prevBtn.className = `px-3 py-1 rounded text-xs font-medium border ${currentPage === 1 ? 'bg-gray-50 text-gray-300 border-gray-200 cursor-not-allowed' : 'bg-white text-gray-700 border-gray-300 hover:bg-gray-50'}`;
      prevBtn.innerText = "‹ Trước";
      prevBtn.disabled = currentPage === 1;
      prevBtn.onclick = () => { if (currentPage > 1) { currentPage--; filterAndRender(); } };
      controlsContainer.appendChild(prevBtn);

      for (let i = 1; i <= totalPages; i++) {
        if (i === 1 || i === totalPages || (i >= currentPage - 1 && i <= currentPage + 1)) {
          const pageBtn = document.createElement('button');
          pageBtn.className = `px-3 py-1 rounded text-xs font-medium border ${i === currentPage ? 'bg-purple-600 text-white border-purple-600' : 'bg-white text-gray-700 border-gray-300 hover:bg-gray-50'}`;
          pageBtn.innerText = i;
          pageBtn.onclick = () => { currentPage = i; filterAndRender(); };
          controlsContainer.appendChild(pageBtn);
        } else if (i === currentPage - 2 || i === currentPage + 2) {
          const span = document.createElement('span');
          span.className = "px-2 text-gray-400 text-xs";
          span.innerText = "...";
          controlsContainer.appendChild(span);
        }
      }

      const nextBtn = document.createElement('button');
      nextBtn.className = `px-3 py-1 rounded text-xs font-medium border ${currentPage === totalPages ? 'bg-gray-50 text-gray-300 border-gray-200 cursor-not-allowed' : 'bg-white text-gray-700 border-gray-300 hover:bg-gray-50'}`;
      nextBtn.innerText = "Sau ›";
      nextBtn.disabled = currentPage === totalPages;
      nextBtn.onclick = () => { if (currentPage < totalPages) { currentPage++; filterAndRender(); } };
      controlsContainer.appendChild(nextBtn);
    }

    function renderCharts(data) {
      const dateMap = {};
      const coQuanMap = {};

      data.forEach(item => {
        const date = item.ngay;
        const coQuan = item.coQuan ? item.coQuan.trim() : "Chưa phân loại";
        const soLuong = Number(item.soLuong) || 0;

        if (date) dateMap[date] = (dateMap[date] || 0) + 1;
        coQuanMap[coQuan] = (coQuanMap[coQuan] || 0) + soLuong;
      });

      const sortedDates = Object.keys(dateMap).sort();
      const dateValues = sortedDates.map(d => dateMap[d]);

      const ctxLine = document.getElementById('lineChart').getContext('2d');
      if (lineChartInstance) lineChartInstance.destroy();
      lineChartInstance = new Chart(ctxLine, {
        type: 'line',
        data: {
          labels: sortedDates,
          datasets: [{
            label: 'Số lượng công văn',
            data: dateValues,
            borderColor: '#9333ea',
            backgroundColor: 'rgba(147, 51, 234, 0.1)',
            fill: true,
            tension: 0.3
          }]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          scales: { y: { beginAtZero: true, ticks: { stepSize: 1, precision: 0 } } }
        }
      });

      const coQuanLabels = Object.keys(coQuanMap);
      const coQuanValues = coQuanLabels.map(cq => coQuanMap[cq]);
      const backgroundColors = ['#9333ea', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6', '#06b6d4', '#ec4899', '#3b82f6', '#14b8a6', '#f43f5e', '#84cc16'];

      const ctxPie = document.getElementById('pieChart').getContext('2d');
      if (pieChartInstance) pieChartInstance.destroy();
      pieChartInstance = new Chart(ctxPie, {
        type: 'doughnut',
        data: {
          labels: coQuanLabels,
          datasets: [{ data: coQuanValues, backgroundColor: backgroundColors }]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: {
            legend: { display: false },
            tooltip: {
              callbacks: {
                label: function(context) {
                  let label = context.label || '';
                  let value = context.raw || 0;
                  return ` ${label}: ${value.toLocaleString('vi-VN')} số lượng`;
                }
              }
            }
          }
        }
      });

      const legendContainer = document.getElementById('pieLegendCustom');
      legendContainer.innerHTML = '';
      coQuanLabels.forEach((label, i) => {
        const color = backgroundColors[i % backgroundColors.length];
        const value = coQuanValues[i];
        const itemDiv = document.createElement('div');
        itemDiv.className = "flex items-center justify-between gap-2 py-1 px-1.5 hover:bg-gray-50 rounded cursor-pointer";
        itemDiv.innerHTML = `
          <div class="flex items-center gap-2 overflow-hidden">
            <span class="w-3 h-3 rounded-full flex-shrink-0" style="background-color: ${color};"></span>
            <span class="truncate text-gray-700" title="${label}">${label}</span>
          </div>
          <span class="font-semibold text-gray-900 flex-shrink-0">${value.toLocaleString('vi-VN')}</span>
        `;
        legendContainer.appendChild(itemDiv);
      });
    }

    // ==========================================
    // CRUD
    // ==========================================
    function normalizeEditDate(value) {
      const date = String(value || '').trim();
      const isoDate = date.match(/^(\d{4})-(\d{2})-(\d{2})$/);
      if (isoDate) return `${isoDate[1]}-${isoDate[2]}-${isoDate[3]}`;

      const localDate = date.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
      if (localDate) {
        return `${localDate[3]}-${localDate[2].padStart(2, '0')}-${localDate[1].padStart(2, '0')}`;
      }
      return '';
    }

    function openEditKhoiPhucModal(index) {
      if (!recordActionCapabilitiesLoaded) {
        showToast('Đang kiểm tra chức năng trên máy chủ, vui lòng thử lại.', 'error');
        return;
      }
      if (!recordActionCapabilities.khoiPhucFullRecordEdit) {
        showToast('Cần cập nhật và triển khai Apps Script trước khi sửa toàn bộ công văn.', 'error');
        return;
      }

      const row = currentData[index];
      if (!row) {
        showToast('Không tìm thấy công văn cần chỉnh sửa.', 'error');
        return;
      }

      editingRecordIndex = index;
      document.getElementById('editKhoiPhucNgay').value = normalizeEditDate(row.ngay);
      document.getElementById('editKhoiPhucSoCongVan').value = row.soCongVan || '';
      document.getElementById('editKhoiPhucNgayCongVan').value = normalizeEditDate(row.ngayCongVan);
      document.getElementById('editKhoiPhucCoQuan').value = combineCoQuanAndDonVi(row.coQuan, row.donVi);
      document.getElementById('editKhoiPhucSoLuong').value = Number(row.soLuong) || 0;
      document.getElementById('editKhoiPhucDaXuLy').value = Number(row.daXuLy) || 0;
      document.getElementById('editKhoiPhucGhiChu').value = row.ghiChu || '';
      document.getElementById('editKhoiPhucPhucDap').checked = isRecordFlagEnabled(row.daPhucDap);
      document.getElementById('editKhoiPhucNopOnline').checked = isRecordFlagEnabled(row.nopOnline);
      document.getElementById('editKhoiPhucTrichYeu').value = row.trichYeu || '';
      document.getElementById('editKhoiPhucTitle').textContent = `Chỉnh sửa công văn ${row.soCongVan || ''}`;
      document.getElementById('editKhoiPhucForm').querySelectorAll('input, textarea').forEach(field => field.setCustomValidity(''));

      const modal = document.getElementById('editKhoiPhucModal');
      modal.classList.remove('hidden');
      modal.classList.add('flex');
    }

    function closeEditKhoiPhucModal() {
      const modal = document.getElementById('editKhoiPhucModal');
      modal.classList.remove('flex');
      modal.classList.add('hidden');
      editingRecordIndex = null;
    }

    async function submitEditKhoiPhuc(event) {
      event.preventDefault();
      if (!recordActionCapabilitiesLoaded) {
        showToast('Đang kiểm tra chức năng trên máy chủ, vui lòng thử lại.', 'error');
        return;
      }

      const row = currentData[editingRecordIndex];
      if (!row) {
        showToast('Không tìm thấy công văn cần chỉnh sửa.', 'error');
        closeEditKhoiPhucModal();
        return;
      }
      if (!recordActionCapabilities.khoiPhucFullRecordEdit) {
        showToast('Cần cập nhật và triển khai Apps Script trước khi lưu chỉnh sửa.', 'error');
        return;
      }

      const form = document.getElementById('editKhoiPhucForm');
      if (!form.reportValidity()) return;

      const soLuong = Number(document.getElementById('editKhoiPhucSoLuong').value);
      const daXuLy = Number(document.getElementById('editKhoiPhucDaXuLy').value);
      const daPhucDap = document.getElementById('editKhoiPhucPhucDap').checked;
      const nopOnline = document.getElementById('editKhoiPhucNopOnline').checked;
      if ((daPhucDap || nopOnline)
        && !window.KhoiPhucBusiness.isProcessedCountComplete(daXuLy, soLuong)) {
        showToast('Đã xử lý phải bằng Số lượng khi đánh dấu Phúc đáp hoặc Nộp online.', 'error');
        return;
      }

      const payload = {
        sheetName: 'KHOIPHUC',
        action: 'updateRow',
        fullEdit: true,
        rowId: row.rowId,
        id: row.id,
        ngay: document.getElementById('editKhoiPhucNgay').value,
        soCongVan: document.getElementById('editKhoiPhucSoCongVan').value.trim(),
        ngayCongVan: document.getElementById('editKhoiPhucNgayCongVan').value,
        coQuan: document.getElementById('editKhoiPhucCoQuan').value.trim(),
        soLuong,
        daXuLy,
        daPhucDap,
        nopOnline,
        ghiChu: document.getElementById('editKhoiPhucGhiChu').value.trim(),
        trichYeu: document.getElementById('editKhoiPhucTrichYeu').value.trim()
      };

      const saveButton = document.getElementById('btnSaveEditKhoiPhuc');
      saveButton.disabled = true;
      saveButton.innerText = 'Đang lưu...';
      showToast(`Đang cập nhật công văn ${payload.soCongVan}...`, 'info', 0);

      try {
        await window.KhoiPhucData.updateRecord(payload);

        const records = await window.KhoiPhucData.getRecords(true);
        const savedRow = Array.isArray(records) && records.find(record =>
          (row.rowId !== undefined && String(record.rowId) === String(row.rowId))
          || (row.id !== undefined && String(record.id) === String(row.id))
        );
        const savedValuesMatch = savedRow
          && normalizeEditDate(savedRow.ngay) === payload.ngay
          && String(savedRow.soCongVan || '').trim() === payload.soCongVan
          && normalizeEditDate(savedRow.ngayCongVan) === payload.ngayCongVan
          && String(savedRow.coQuan || '').trim() === payload.coQuan
          && Number(savedRow.soLuong) === payload.soLuong
          && Number(savedRow.daXuLy) === payload.daXuLy
          && isRecordFlagEnabled(savedRow.daPhucDap) === payload.daPhucDap
          && isRecordFlagEnabled(savedRow.nopOnline) === payload.nopOnline
          && String(savedRow.ghiChu || '').trim() === payload.ghiChu
          && String(savedRow.trichYeu || '').trim() === payload.trichYeu;

        if (!savedValuesMatch) {
          throw new Error('Sheet chưa xác nhận các thay đổi. Kiểm tra Apps Script đã triển khai phiên bản hỗ trợ sửa toàn bộ công văn chưa.');
        }

        currentData[editingRecordIndex] = window.KhoiPhucBusiness.normalizeRecords([savedRow])[0];
        closeEditKhoiPhucModal();
        filterAndRender();
        showToast(`Đã cập nhật công văn ${payload.soCongVan} và xác nhận dữ liệu trên Sheet.`, 'success');
      } catch (err) {
        console.error('Lỗi chỉnh sửa công văn:', err);
        showToast(err.message || 'Không thể xác nhận chỉnh sửa trên Sheet.', 'error');
      } finally {
        saveButton.disabled = false;
        saveButton.innerText = 'Lưu thay đổi';
      }
    }

    async function submitData(e) {
      e.preventDefault();

      if (!confirm("Bạn có chắc muốn thêm công văn khôi phục này không?")) return;

      const btn = document.getElementById('btnSubmit');
      btn.disabled = true;
      btn.innerText = "Đang gửi...";

      const coQuan = document.getElementById('inputCoQuan').value.trim();
      const donViSelect = document.getElementById('inputDonVi');
      const donVi = donViTomSelect ? donViTomSelect.getValue() : donViSelect.value;
      const payload = {
        sheetName: "KHOIPHUC",
        ngay: document.getElementById('inputNgay').value,
        ngayCongVan: document.getElementById('inputNgayCongVan').value,
        soCongVan: document.getElementById('inputSoCongVan').value,
        coQuan: combineCoQuanAndDonVi(coQuan, donVi),
        trichYeu: document.getElementById('inputTrichYeu').value,
        soLuong: document.getElementById('inputSoLuong').value,
        daXuLy: 0,
        daPhucDap: false,
        nopOnline: false,
        ghiChu: ''
      };

      try {
        await window.KhoiPhucData.createRecord(payload);

        document.getElementById('inputSoCongVan').value = '';
        document.getElementById('inputCoQuan').value = '';
        handleCoQuanChange();
        document.getElementById('inputTrichYeu').value = '';
        document.getElementById('inputSoLuong').value = '';

        showToast("Thêm mới thành công!", "success");
        setTimeout(async () => {
          await loadData();
          btn.disabled = false;
          btn.innerText = "Thêm mới công văn";
        }, 1500);
      } catch (err) {
        console.error("Lỗi khi gửi dữ liệu:", err);
        showToast("Gửi dữ liệu thất bại, vui lòng thử lại!", "error");
        btn.disabled = false;
        btn.innerText = "Thêm mới công văn";
      }
    }

    async function updateRowData(index, soCongVan, button) {
      const daXuLyInput = document.getElementById(`row_daXuLy_${index}`);
      const daPhucDapInput = document.getElementById(`row_pd_${index}`);
      const nopOnlineInput = document.getElementById(`row_online_${index}`);
      const ghiChuInput = document.getElementById(`row_ghiChu_${index}`);
      const row = currentData[index];
      if (!row || !daXuLyInput || !daPhucDapInput || !nopOnlineInput || !ghiChuInput) {
        showToast('Không tìm thấy các trường cần cập nhật của công văn.', 'error');
        return;
      }

      const daXuLyVal = daXuLyInput.value === "" ? 0 : Number(daXuLyInput.value);
      const isPhucDap = daPhucDapInput.checked;
      const isNopOnline = nopOnlineInput.checked;
      if (!validateProcessedCount(index, row, 'CẬP NHẬT')) {
        if (isNopOnline) nopOnlineInput.checked = isRecordFlagEnabled(row.nopOnline);
        return;
      }

      const payload = {
        sheetName: "KHOIPHUC",
        action: "updateKhoiPhuc",
        soCongVan: soCongVan,
        daXuLy: daXuLyVal,
        daPhucDap: isPhucDap,
        nopOnline: isNopOnline,
        ghiChu: ghiChuInput.value
      };

      const originalButtonText = button ? button.innerText : '';
      if (button) {
        button.disabled = true;
        button.innerText = 'Đang lưu...';
      }
      showToast(`Đang cập nhật công văn ${soCongVan}...`, 'info', 0);

      try {
        await window.KhoiPhucData.updateRecord(payload);

        const records = await window.KhoiPhucData.getRecords(true);
        const savedRow = Array.isArray(records) && records.find(record =>
          String(record.soCongVan || '').trim().toLowerCase() === String(soCongVan).trim().toLowerCase()
        );
        const savedValuesMatch = savedRow
          && Number(savedRow.daXuLy) === daXuLyVal
          && isRecordFlagEnabled(savedRow.daPhucDap) === isPhucDap
          && isRecordFlagEnabled(savedRow.nopOnline) === isNopOnline
          && String(savedRow.ghiChu || '').trim() === String(ghiChuInput.value || '').trim();

        if (!savedValuesMatch) {
          throw new Error('Sheet chưa xác nhận các giá trị vừa cập nhật. Kiểm tra Apps Script đã triển khai phiên bản mới chưa.');
        }

        row.daXuLy = savedRow.daXuLy;
        row.daPhucDap = savedRow.daPhucDap;
        row.nopOnline = savedRow.nopOnline;
        row.ghiChu = savedRow.ghiChu;
        filterAndRender();
        showToast(`Đã cập nhật công văn ${soCongVan} và xác nhận dữ liệu trên Sheet.`, "success");
      } catch (err) {
        console.error("Lỗi cập nhật:", err);
        daXuLyInput.value = row.daXuLy ?? 0;
        daPhucDapInput.checked = isRecordFlagEnabled(row.daPhucDap);
        nopOnlineInput.checked = isRecordFlagEnabled(row.nopOnline);
        ghiChuInput.value = row.ghiChu || '';
        if (button) {
          button.disabled = false;
          button.innerText = originalButtonText;
        }
        showToast(err.message || "Không thể xác nhận cập nhật trên Sheet.", "error");
      }
    }

    async function handleOnlineToggle(index) {
      const row = currentData[index];
      const checkbox = document.getElementById(`row_online_${index}`);
      if (!row || !checkbox) {
        showToast('Không tìm thấy công văn để cập nhật trạng thái nộp online.', 'error');
        return;
      }

      if (checkbox.checked && !validateProcessedCount(index, row, 'NỘP ONLINE')) {
        checkbox.checked = isRecordFlagEnabled(row.nopOnline);
        return;
      }
      await updateRowData(index, row.soCongVan);
    }

    // ==========================================
    // TẠO WORD
    // ==========================================
    async function generateWordRow(index) {
      const row = currentData[index];
      if (!row) return;

      const processedInput = document.getElementById(`row_daXuLy_${index}`);
      const phucDapInput = document.getElementById(`row_pd_${index}`);
      const onlineInput = document.getElementById(`row_online_${index}`);
      const noteInput = document.getElementById(`row_ghiChu_${index}`);
      if (!processedInput || !phucDapInput || !onlineInput || !noteInput) {
        showToast('Không thể kiểm tra trạng thái cập nhật của công văn.', 'error');
        return;
      }

      const visibleValues = {
        daXuLy: Number(processedInput.value) || 0,
        daPhucDap: phucDapInput.checked,
        nopOnline: onlineInput.checked,
        ghiChu: noteInput.value
      };
      if (hasUnsavedRowChanges(row, visibleValues)) {
        showToast('Vui lòng bấm "Cập nhật" và lưu hồ sơ trước khi soạn văn bản.', 'error');
        return;
      }

      if (!validateProcessedCount(index, row, 'SOẠN VĂN BẢN')) return;

      if (!templateArrayBuffer) {
        showToast("Vui lòng chọn file mẫu .docx ở góc trên màn hình trước!", "error");
        return;
      }

      try {
        showToast("Đang tạo file Word...", "success");

        const zip = new PizZip(templateArrayBuffer);
        const doc = new window.docxtemplater(zip, { paragraphLoop: true, linebreaks: true });

        let ngayCongVanWord = "";
        if (row.ngayCongVan && row.ngayCongVan.includes('-')) {
          const parts = row.ngayCongVan.split('-');
          ngayCongVanWord = `${parts[2]} tháng ${parts[1]} năm ${parts[0]}`;
        } else {
          ngayCongVanWord = row.ngayCongVan || "";
        }

        const coQuanWord = formatCoQuanForWord(row.coQuan, row.donVi);

        const dataToFill = {
          soCongVan: row.soCongVan || "",
          ngayCongVan: ngayCongVanWord,
          coQuan: coQuanWord,
          trichYeu: row.trichYeu || "",
          soLuong: row.soLuong || 0
        };

        doc.render(dataToFill);
        const out = doc.getZip().generate({ type: "blob", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });

        const sCV = removeVietnameseTones(row.soCongVan) || 'Moi';
        const cq = removeVietnameseTones(coQuanWord) || 'CoQuan';
        const fileName = `KhoiPhuc_${sCV}_${cq}.docx`;
        saveAs(out, fileName);
        row.soanVBDone = true;
        filterAndRender();
        showToast("Đã soạn văn bản; các thao tác của công văn đã được ẩn.", "success");
      } catch (err) {
        console.error(err);
        showToast("Lỗi khi tạo file!", "error");
      }
    }

    // ==========================================
    // THÔNG BÁO
    // ==========================================
    function checkNotifications() {
      const pendingList = currentData.filter(item =>
        !isRecordFlagEnabled(item.daPhucDap) && !isRecordFlagEnabled(item.nopOnline)
      );
      const badge = document.getElementById('notiBadge');
      const listContainer = document.getElementById('notificationList');
      const timeDisplay = document.getElementById('notiTime');

      const now = new Date();
      timeDisplay.innerText = `${now.getHours()}:${String(now.getMinutes()).padStart(2, '0')}`;

      if (pendingList.length > 0) {
        badge.innerText = pendingList.length;
        badge.classList.remove('hidden');
        document.getElementById('bellIcon').classList.add('animate-ring');

        listContainer.innerHTML = '';
        pendingList.slice(0, 20).forEach(item => {
          const safeSoCV = String(item.soCongVan).replace(/'/g, "\\'");
          const div = document.createElement('div');
          div.className = "p-2 bg-orange-50 rounded border border-orange-100 text-orange-800 flex flex-col gap-1 cursor-pointer hover:bg-orange-100 transition shadow-sm";
          div.onclick = function() { jumpToDocument(safeSoCV); };
          div.innerHTML = `
            <div class="flex justify-between items-start font-semibold text-xs">
              <span>CV: ${item.soCongVan}</span>
              <span>SL: ${item.soLuong}</span>
            </div>
            <div class="text-[11px] truncate" title="${item.coQuan}">${item.coQuan}</div>
          `;
          listContainer.appendChild(div);
        });
      } else {
        badge.classList.add('hidden');
        listContainer.innerHTML = '<div class="text-center p-4 text-gray-500 text-xs italic">Không có công văn chưa phúc đáp</div>';
      }
    }

    function toggleNotificationPanel() {
      const panel = document.getElementById('notificationPanel');
      panel.classList.toggle('hidden');
      document.getElementById('bellIcon').classList.remove('animate-ring');
    }

    function jumpToDocument(soCongVan) {
      document.getElementById('notificationPanel').classList.add('hidden');
      const searchInput = document.getElementById('searchSoCongVan');
      searchInput.value = soCongVan;
      handleSearchInput();

      setTimeout(() => {
        const tableContainer = document.querySelector('#mainTableContainer');
        if (tableContainer) tableContainer.scrollIntoView({ behavior: 'smooth', block: 'center' });
        const rows = document.querySelectorAll('#tableBody tr');
        rows.forEach(tr => {
          if (tr.innerText.includes(soCongVan)) {
            tr.classList.add('highlight-row');
            setTimeout(() => tr.classList.remove('highlight-row'), 3000);
          }
        });
      }, 300);
    }

    document.addEventListener('click', function(event) {
      const panel = document.getElementById('notificationPanel');
      const button = event.target.closest('button[onclick="toggleNotificationPanel()"]');
      if (!panel.classList.contains('hidden') && !button && !panel.contains(event.target)) {
        panel.classList.add('hidden');
      }
    });

    // ==========================================
    // SCROLLBAR SYNC
    // ==========================================
    function syncScrollbars() {
      const mainContainer = document.getElementById('mainTableContainer');
      const topScrollbar = document.getElementById('topScrollbar');
      const topScrollbarContent = document.getElementById('topScrollbarContent');
      const table = document.getElementById('mainTable');

      if (!mainContainer || !topScrollbar || !table) return;

      topScrollbarContent.style.width = table.offsetWidth + 'px';

      if (table.offsetWidth > mainContainer.offsetWidth) topScrollbar.style.display = 'block';
      else topScrollbar.style.display = 'none';
    }

    document.addEventListener("DOMContentLoaded", function() {
      const mainContainer = document.getElementById('mainTableContainer');
      const topScrollbar = document.getElementById('topScrollbar');

      if (topScrollbar && mainContainer) {
        topScrollbar.addEventListener('scroll', function() {
          mainContainer.scrollLeft = topScrollbar.scrollLeft;
        });
        mainContainer.addEventListener('scroll', function() {
          topScrollbar.scrollLeft = mainContainer.scrollLeft;
        });
      }

      window.addEventListener('resize', syncScrollbars);
      setTimeout(syncScrollbars, 500);
    });

    // ==========================================
    // XUẤT EXCEL
    // ==========================================
    function exportToExcel() {
      const filterType = document.getElementById('filterType').value;
      const searchQuery = document.getElementById('searchSoCongVan').value.toLowerCase().trim();
      const exportData = window.KhoiPhucBusiness.filterRecords(currentData, {
        filterType,
        searchQuery,
        applyDateWithSearch: true,
        customDate: document.getElementById('filterCustomDate').value,
        startDate: document.getElementById('filterStartDate').value,
        endDate: document.getElementById('filterEndDate').value,
        onlyUnanswered: isChuaPDFilterActive
      });

      if (exportData.length === 0) {
        showToast("Không có dữ liệu để xuất!", "error");
        return;
      }

      let csvContent = "\uFEFF";
      csvContent += "STT;Ngày nhận;Số Công Văn;Ngày Công Văn;Cơ Quan;Số Lượng;Đã Xử Lý;Phúc Đáp;Nộp online;Ghi chú;Trích Yếu\n";

      exportData.forEach((row, index) => {
        const soCV = String(row.soCongVan || '').replace(/;/g, '');
        const coQuan = combineCoQuanAndDonVi(row.coQuan, row.donVi).replace(/;/g, '');
        const ghiChu = String(row.ghiChu || '').replace(/;/g, '').replace(/\n/g, ' ');
        const trichYeu = String(row.trichYeu || '').replace(/;/g, '').replace(/\n/g, ' ');
        const ngay = row.ngay || '';
        const ngayCV = row.ngayCongVan || '';
        const soLuong = row.soLuong || 0;
        const daXL = Number(row.daXuLy) > 0 ? 'Có' : 'Không';
        const pd = isRecordFlagEnabled(row.daPhucDap) ? 'Có' : 'Không';
        const online = isRecordFlagEnabled(row.nopOnline) ? 'Có' : 'Không';
        csvContent += `${index + 1};${ngay};${soCV};${ngayCV};${coQuan};${soLuong};${daXL};${pd};${online};${ghiChu};${trichYeu}\n`;
      });

      const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
      const link = document.createElement("a");
      const url = URL.createObjectURL(blob);
      link.setAttribute("href", url);
      link.setAttribute("download", `Danh_Sach_Khoi_Phuc_${new Date().toLocaleDateString('vi-VN').replace(/\//g, '-')}.csv`);
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      showToast("Đã xuất file Excel thành công!", "success");
    }

    function autoFillMaxRow(index) {
      const row = currentData[index];
      if (!row) return;

      const maxQty = Number(row.soLuong) || 0;
      
      if (maxQty === 0) {
        showToast("Dòng này không có số lượng!", "error");
        return;
      }

      const daXuLyInput = document.getElementById(`row_daXuLy_${index}`);
      if (daXuLyInput && !daXuLyInput.disabled) {
        daXuLyInput.value = maxQty;
        showToast(`Đã điền ${maxQty} vào ô Đã xử lý.`, "success");
      }
    }

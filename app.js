(() => {
  const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

  // DOM elements
  const dropZone = document.getElementById('dropZone');
  const fileInput = document.getElementById('fileInput');
  const fileListEl = document.getElementById('fileList');
  const namingPatternEl = document.getElementById('namingPattern');
  const groupByApEl = document.getElementById('groupByAp');
  const autoNumberStartEl = document.getElementById('autoNumberStart');
  const capitalizeApEl = document.getElementById('capitalizeAp');
  const stripEmptySectionsEl = document.getElementById('stripEmptySections');
  const regexQdEl = document.getElementById('regexQd');
  const regexNameEl = document.getElementById('regexName');
  const regexApEl = document.getElementById('regexAp');

  const analyzeBtn = document.getElementById('analyzeBtn');
  const downloadZipBtn = document.getElementById('downloadZipBtn');
  const resetBtn = document.getElementById('resetBtn');
  const progressWrap = document.getElementById('progressWrap');
  const progressBar = document.getElementById('progressBar');
  const progressText = document.getElementById('progressText');

  const resultsSection = document.getElementById('resultsSection');
  const statTotal = document.getElementById('statTotal');
  const statFolders = document.getElementById('statFolders');
  const statMissingQd = document.getElementById('statMissingQd');
  const statWarnings = document.getElementById('statWarnings');
  const missingQdBanner = document.getElementById('missingQdBanner');
  const missingQdCountText = document.getElementById('missingQdCountText');
  const folderTableBody = document.querySelector('#folderTable tbody');
  const previewTableBody = document.querySelector('#previewTable tbody');
  const searchInput = document.getElementById('searchInput');

  let selectedFiles = [];
  let parsedRecords = []; // { sourceZip, otherFiles, docHeader, docFooter, sectionNodes, sectPrNode, folder, qd, name, filename, fullPath, status, statusType }

  // Helpers
  function formatBytes(bytes) {
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }

  function sanitizeFilename(str) {
    return (str || '')
      .normalize('NFC')
      .trim()
      .replace(/[\\/:*?"<>|]/g, '_')
      .replace(/\s+/g, ' ');
  }

  function formatApFolder(ap, capitalize) {
    let cleaned = sanitizeFilename(ap);
    if (!cleaned) return 'Chua_xac_dinh_ap';
    if (capitalize && /^ấp\s+/i.test(cleaned)) {
      cleaned = 'Ấp ' + cleaned.slice(3);
    } else if (capitalize && cleaned.length > 0) {
      cleaned = cleaned.charAt(0).toUpperCase() + cleaned.slice(1);
    }
    return cleaned;
  }

  function setProgress(percent, text) {
    progressWrap.classList.remove('hidden');
    progressBar.style.width = `${Math.min(100, Math.max(0, percent))}%`;
    progressText.textContent = text;
  }

  function hideProgress() {
    progressWrap.classList.add('hidden');
  }

  function renderFileList() {
    if (selectedFiles.length === 0) {
      fileListEl.classList.add('hidden');
      fileListEl.innerHTML = '';
      analyzeBtn.disabled = true;
      downloadZipBtn.disabled = true;
      resetBtn.classList.add('hidden');
      return;
    }

    fileListEl.classList.remove('hidden');
    fileListEl.innerHTML = '';
    selectedFiles.forEach((f, idx) => {
      const pill = document.createElement('div');
      pill.className = 'file-pill';
      pill.innerHTML = `
        <div>
          <span class="file-pill-name">📄 ${escapeHtml(f.name)}</span>
          <span class="file-pill-size">(${formatBytes(f.size)})</span>
        </div>
        <button type="button" class="file-remove" title="Xóa file" data-idx="${idx}">✕</button>
      `;
      fileListEl.appendChild(pill);
    });

    fileListEl.querySelectorAll('.file-remove').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        const i = Number(e.currentTarget.dataset.idx);
        selectedFiles.splice(i, 1);
        parsedRecords = [];
        resultsSection.classList.add('hidden');
        downloadZipBtn.disabled = true;
        renderFileList();
      });
    });

    analyzeBtn.disabled = false;
    resetBtn.classList.remove('hidden');
  }

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function addFiles(files) {
    const incoming = Array.from(files).filter((f) => f.name.toLowerCase().endsWith('.docx'));
    if (incoming.length === 0) {
      alert('Vui lòng chọn file định dạng .docx');
      return;
    }
    const existingKeys = new Set(selectedFiles.map((f) => `${f.name}_${f.size}`));
    for (const f of incoming) {
      const key = `${f.name}_${f.size}`;
      if (!existingKeys.has(key)) {
        selectedFiles.push(f);
        existingKeys.add(key);
      }
    }
    parsedRecords = [];
    resultsSection.classList.add('hidden');
    downloadZipBtn.disabled = true;
    renderFileList();
  }

  // Drop zone events
  dropZone.addEventListener('click', () => fileInput.click());
  dropZone.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      fileInput.click();
    }
  });
  fileInput.addEventListener('change', (e) => {
    addFiles(e.target.files);
    fileInput.value = '';
  });
  dropZone.addEventListener('dragover', (e) => {
    e.preventDefault();
    dropZone.classList.add('drag-over');
  });
  dropZone.addEventListener('dragleave', () => dropZone.classList.remove('drag-over'));
  dropZone.addEventListener('drop', (e) => {
    e.preventDefault();
    dropZone.classList.remove('drag-over');
    addFiles(e.dataTransfer.files);
  });

  resetBtn.addEventListener('click', () => {
    selectedFiles = [];
    parsedRecords = [];
    resultsSection.classList.add('hidden');
    hideProgress();
    renderFileList();
  });

  // Extract direct child w:pPr / w:sectPr
  function findDirectChild(el, localName) {
    for (let i = 0; i < el.childNodes.length; i++) {
      const node = el.childNodes[i];
      if (node.nodeType === 1 && node.namespaceURI === W_NS && node.localName === localName) {
        return node;
      }
    }
    return null;
  }

  function buildFilename(pattern, qd, name) {
    if (!qd) {
      return `${name}.docx`;
    }
    return (
      pattern
        .replace(/\{so_qd\}/g, qd)
        .replace(/\{ho_ten\}/g, name) + '.docx'
    );
  }

  async function analyzeFiles() {
    if (selectedFiles.length === 0) return;

    let reQd, reName, reAp;
    try {
      reQd = new RegExp(regexQdEl.value, 'i');
      reName = new RegExp(regexNameEl.value, 'i');
      reAp = new RegExp(regexApEl.value, 'i');
    } catch (err) {
      alert('Biểu thức Regex không hợp lệ: ' + err.message);
      return;
    }

    analyzeBtn.disabled = true;
    downloadZipBtn.disabled = true;
    parsedRecords = [];

    const namingPattern = namingPatternEl.value;
    const groupMode = groupByApEl.value;
    const capitalizeAp = capitalizeApEl.checked;
    const stripEmpty = stripEmptySectionsEl.checked;
    const autoNumVal = autoNumberStartEl.value.trim();
    let autoCounter = autoNumVal ? parseInt(autoNumVal, 10) : null;

    const parser = new DOMParser();
    const usedPaths = new Map();

    try {
      for (let fIdx = 0; fIdx < selectedFiles.length; fIdx++) {
        const file = selectedFiles[fIdx];
        setProgress(
          Math.round((fIdx / selectedFiles.length) * 80),
          `Đang đọc file (${fIdx + 1}/${selectedFiles.length}): ${file.name}...`
        );

        const arrayBuf = await file.arrayBuffer();
        const zip = await JSZip.loadAsync(arrayBuf);
        const docFile = zip.file('word/document.xml');
        if (!docFile) {
          throw new Error(`File "${file.name}" không phải file DOCX hợp lệ (thiếu word/document.xml).`);
        }

        const docXmlStr = await docFile.async('string');
        const xmlDoc = parser.parseFromString(docXmlStr, 'application/xml');
        const parseErr = xmlDoc.querySelector('parsererror');
        if (parseErr) {
          throw new Error(`Lỗi phân tích XML trong "${file.name}".`);
        }

        // Preserve all other entries as Uint8Array for fast ZIP generation
        const otherFiles = [];
        const entries = Object.keys(zip.files);
        for (const entryName of entries) {
          if (entryName === 'word/document.xml') continue;
          const entry = zip.files[entryName];
          if (!entry.dir) {
            const bytes = await entry.async('uint8array');
            otherFiles.push({ name: entryName, data: bytes });
          }
        }

        const docRoot = xmlDoc.documentElement;
        const body = findDirectChild(docRoot, 'body');
        if (!body) {
          throw new Error(`Không tìm thấy thẻ w:body trong "${file.name}".`);
        }

        // Split body children by paragraphs containing w:pPr/w:sectPr
        const sections = [];
        let current = [];
        let finalSectPr = null;

        for (let i = 0; i < body.childNodes.length; i++) {
          const child = body.childNodes[i];
          if (child.nodeType !== 1) continue;
          if (child.namespaceURI === W_NS && child.localName === 'sectPr') {
            finalSectPr = child;
            continue;
          }
          current.push(child);
          if (child.namespaceURI === W_NS && child.localName === 'p') {
            const pPr = findDirectChild(child, 'pPr');
            if (pPr && findDirectChild(pPr, 'sectPr')) {
              sections.push(current);
              current = [];
            }
          }
        }
        if (current.length > 0) {
          sections.push(current);
        }

        const sourceBase = sanitizeFilename(file.name.replace(/\.docx$/i, ''));

        for (let sIdx = 0; sIdx < sections.length; sIdx++) {
          const sec = sections[sIdx];
          const text = sec
            .map((el) => el.textContent || '')
            .join('\n')
            .normalize('NFC');

          if (stripEmpty && !text.trim()) {
            continue;
          }

          const mQd = text.match(reQd);
          const mName = text.match(reName);
          const mAp = text.match(reAp);

          let qd = mQd && mQd[1] ? sanitizeFilename(mQd[1]) : '';
          let isMissingQd = false;
          if (!qd) {
            isMissingQd = true;
            if (autoCounter !== null && !Number.isNaN(autoCounter)) {
              qd = String(autoCounter++);
            }
          }

          let name = mName && mName[1] ? sanitizeFilename(mName[1]) : `Trang_${sIdx + 1}`;
          let apFolder = mAp && mAp[1] ? formatApFolder(mAp[1], capitalizeAp) : 'Chua_xac_dinh_ap';

          let folder = '';
          if (groupMode === 'ap') {
            folder = apFolder;
          } else if (groupMode === 'file_ap') {
            folder = `${sourceBase}/${apFolder}`;
          }

          let filename = buildFilename(namingPattern, qd, name);
          let fullPath = folder ? `${folder}/${filename}` : filename;

          let status = 'Hợp lệ';
          let statusType = 'ok';

          if (!mName || !mAp) {
            status = 'Thiếu tên/ấp';
            statusType = 'warn';
          } else if (isMissingQd && autoCounter === null) {
            status = 'Trống Số QĐ';
            statusType = 'warn';
          } else if (isMissingQd && autoCounter !== null) {
            status = 'Tự đánh số QĐ';
            statusType = 'ok';
          }

          // Deduplicate colliding paths
          if (usedPaths.has(fullPath.toLowerCase())) {
            const count = usedPaths.get(fullPath.toLowerCase()) + 1;
            usedPaths.set(fullPath.toLowerCase(), count);
            const stem = filename.replace(/\.docx$/i, '');
            filename = `${stem} (${count}).docx`;
            fullPath = folder ? `${folder}/${filename}` : filename;
            status = 'Trùng tên (đã thêm số)';
            statusType = 'warn';
          } else {
            usedPaths.set(fullPath.toLowerCase(), 1);
          }

          // Extract sectPr for this section
          const lastEl = sec[sec.length - 1];
          let sectPrNode = null;
          let contentNodes = sec;
          if (lastEl && lastEl.namespaceURI === W_NS && lastEl.localName === 'p') {
            const pPr = findDirectChild(lastEl, 'pPr');
            const sp = pPr ? findDirectChild(pPr, 'sectPr') : null;
            if (sp) {
              sectPrNode = sp;
              contentNodes = sec.slice(0, -1);
            }
          }
          if (!sectPrNode && finalSectPr) {
            sectPrNode = finalSectPr;
          }

          parsedRecords.push({
            xmlDoc,
            docRoot,
            otherFiles,
            contentNodes,
            sectPrNode,
            folder: folder || '(Thư mục gốc)',
            rawFolder: folder,
            qd,
            isMissingQd,
            name,
            filename,
            fullPath,
            status,
            statusType,
          });
        }
      }

      setProgress(100, `Hoàn tất phân tích ${parsedRecords.length} quyết định!`);
      renderResults();
      downloadZipBtn.disabled = parsedRecords.length === 0;
    } catch (err) {
      console.error(err);
      alert('Đã xảy ra lỗi: ' + err.message);
      hideProgress();
    } finally {
      analyzeBtn.disabled = false;
    }
  }

  function renderResults() {
    resultsSection.classList.remove('hidden');

    const folderMap = new Map();
    let missingQdCount = 0;
    let warnCount = 0;

    for (const r of parsedRecords) {
      folderMap.set(r.folder, (folderMap.get(r.folder) || 0) + 1);
      if (r.isMissingQd) missingQdCount++;
      if (r.statusType !== 'ok') warnCount++;
    }

    statTotal.textContent = parsedRecords.length.toLocaleString('vi-VN');
    statFolders.textContent = folderMap.size.toLocaleString('vi-VN');
    statMissingQd.textContent = missingQdCount.toLocaleString('vi-VN');
    statWarnings.textContent = warnCount.toLocaleString('vi-VN');

    if (missingQdCount > 0 && !autoNumberStartEl.value.trim()) {
      missingQdCountText.textContent = missingQdCount;
      missingQdBanner.classList.remove('hidden');
    } else {
      missingQdBanner.classList.add('hidden');
    }

    // Render folder summary table
    const sortedFolders = Array.from(folderMap.entries()).sort((a, b) =>
      a[0].localeCompare(b[0], 'vi')
    );
    folderTableBody.innerHTML = sortedFolders
      .map(
        ([folder, count], idx) => `
      <tr>
        <td>${idx + 1}</td>
        <td>📁 ${escapeHtml(folder)}</td>
        <td style="text-align: right; font-weight: 600;">${count}</td>
      </tr>
    `
      )
      .join('');

    renderPreviewTable('');
  }

  function renderPreviewTable(query) {
    const q = (query || '').trim().toLowerCase().normalize('NFC');
    const filtered = q
      ? parsedRecords.filter(
          (r) =>
            r.name.toLowerCase().includes(q) ||
            r.qd.toLowerCase().includes(q) ||
            r.folder.toLowerCase().includes(q) ||
            r.filename.toLowerCase().includes(q)
        )
      : parsedRecords;

    const maxShow = 500;
    const slice = filtered.slice(0, maxShow);

    let html = slice
      .map(
        (r, idx) => `
      <tr>
        <td>${idx + 1}</td>
        <td>${escapeHtml(r.folder)}</td>
        <td>${escapeHtml(r.qd || '—')}</td>
        <td>${escapeHtml(r.name)}</td>
        <td><code>${escapeHtml(r.filename)}</code></td>
        <td><span class="badge ${r.statusType === 'ok' ? 'badge-ok' : 'badge-warn'}">${escapeHtml(r.status)}</span></td>
      </tr>
    `
      )
      .join('');

    if (filtered.length > maxShow) {
      html += `
        <tr>
          <td colspan="6" style="text-align: center; color: #64748b; padding: 14px;">
            Đang hiển thị ${maxShow}/${filtered.length} dòng đầu tiên. Khi tải ZIP sẽ xuất đầy đủ toàn bộ ${parsedRecords.length} file.
          </td>
        </tr>
      `;
    }

    previewTableBody.innerHTML = html;
  }

  searchInput.addEventListener('input', (e) => renderPreviewTable(e.target.value));

  function serializeSingleDocxXml(record) {
    const serializer = new XMLSerializer();
    // Create lightweight clone of root element with only this section's body
    const doc = record.xmlDoc;
    const newRoot = record.docRoot.cloneNode(false);
    const newBody = doc.createElementNS(W_NS, 'w:body');

    for (const node of record.contentNodes) {
      newBody.appendChild(node.cloneNode(true));
    }
    // OOXML requires a trailing w:p after a w:tbl before w:sectPr
    const trailingP = doc.createElementNS(W_NS, 'w:p');
    newBody.appendChild(trailingP);

    if (record.sectPrNode) {
      newBody.appendChild(record.sectPrNode.cloneNode(true));
    }

    newRoot.appendChild(newBody);
    const xmlBody = serializer.serializeToString(newRoot);
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n${xmlBody}`;
  }

  async function downloadZip() {
    if (parsedRecords.length === 0) return;

    downloadZipBtn.disabled = true;
    analyzeBtn.disabled = true;

    try {
      const masterZip = new JSZip();
      const total = parsedRecords.length;

      for (let i = 0; i < total; i++) {
        const rec = parsedRecords[i];
        const singleZip = new JSZip();

        for (const other of rec.otherFiles) {
          singleZip.file(other.name, other.data);
        }
        const docXml = serializeSingleDocxXml(rec);
        singleZip.file('word/document.xml', docXml);

        const docxBytes = await singleZip.generateAsync({
          type: 'uint8array',
          compression: 'DEFLATE',
          compressionOptions: { level: 6 },
        });

        masterZip.file(rec.fullPath, docxBytes);

        if (i % 15 === 0 || i === total - 1) {
          const pct = Math.round(((i + 1) / total) * 85);
          setProgress(pct, `Đang tạo file Word (${i + 1}/${total})...`);
          // Yield to UI thread so progress bar updates smoothly
          await new Promise((r) => setTimeout(r, 0));
        }
      }

      setProgress(90, 'Đang nén thành file ZIP...');
      const zipBlob = await masterZip.generateAsync(
        {
          type: 'blob',
          compression: 'STORE', // .docx files are already DEFLATE-compressed
        },
        (meta) => {
          setProgress(90 + Math.round(meta.percent * 0.1), `Đang nén ZIP (${Math.round(meta.percent)}%)...`);
        }
      );

      const url = URL.createObjectURL(zipBlob);
      const a = document.createElement('a');
      const baseName =
        selectedFiles.length === 1
          ? sanitizeFilename(selectedFiles[0].name.replace(/\.docx$/i, ''))
          : 'Quyet_dinh_da_tach';
      a.href = url;
      a.download = `${baseName}_theo_ap.zip`;
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 10000);

      setProgress(100, `✅ Đã tải xuống ${total} file trong ${a.download}`);
    } catch (err) {
      console.error(err);
      alert('Lỗi khi tạo file ZIP: ' + err.message);
    } finally {
      downloadZipBtn.disabled = false;
      analyzeBtn.disabled = false;
    }
  }

  analyzeBtn.addEventListener('click', analyzeFiles);
  downloadZipBtn.addEventListener('click', downloadZip);
})();

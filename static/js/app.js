/**
 * PPT Builder — Frontend Application
 * Handles screen navigation, AI slide generation, preview rendering, and PPTX export.
 */

(() => {
    // ── State ──
    let currentMode = 'academic';
    let currentSlide = 0;
    let slideData = null;

    // ── DOM Elements ──
    const $ = (sel) => document.querySelector(sel);
    const $$ = (sel) => document.querySelectorAll(sel);

    const screens = {
        landing: $('#landing-screen'),
        loading: $('#loading-screen'),
        editor: $('#editor-screen'),
    };

    const els = {
        topicInput: $('#topic-input'),
        generateBtn: $('#generate-btn'),
        loadingStatus: $('#loading-status'),
        loadingBarFill: $('#loading-bar-fill'),
        presoTitle: $('#preso-title'),
        slideCounter: $('#slide-counter'),
        slideCanvas: $('#slide-canvas'),
        thumbnailList: $('#thumbnail-list'),
        navDots: $('#nav-dots'),
        prevBtn: $('#prev-btn'),
        nextBtn: $('#next-btn'),
        backBtn: $('#back-btn'),
        exportBtn: $('#export-btn'),
        errorToast: $('#error-toast'),
        errorMessage: $('#error-message'),
        errorClose: $('#error-close'),
    };

    // ── Screen Navigation ──
    function showScreen(name) {
        Object.values(screens).forEach((s) => s.classList.remove('active'));
        screens[name].classList.add('active');
    }

    // ── Mode Selection ──
    $$('.mode-card').forEach((card) => {
        card.addEventListener('click', () => {
            $$('.mode-card').forEach((c) => c.classList.remove('active'));
            card.classList.add('active');
            currentMode = card.dataset.mode;
        });
    });

    // ── Hint Chips ──
    $$('.hint-chip').forEach((chip) => {
        chip.addEventListener('click', () => {
            els.topicInput.value = chip.dataset.topic;
            els.topicInput.focus();
        });
    });

    // ── Generate Button ──
    els.generateBtn.addEventListener('click', generate);
    els.topicInput.addEventListener('keydown', (e) => {
        if (e.key === 'Enter') generate();
    });

    async function generate() {
        const topic = els.topicInput.value.trim();
        if (!topic) {
            showError('Please enter a presentation topic');
            return;
        }

        showScreen('loading');
        updateLoadingStatus('Analyzing your topic...');

        try {
            const statusMessages = [
                'Structuring slide content...',
                'Designing visual layout...',
                'Adding professional touches...',
                'Finalizing presentation...',
            ];

            let msgIdx = 0;
            const statusInterval = setInterval(() => {
                msgIdx = (msgIdx + 1) % statusMessages.length;
                updateLoadingStatus(statusMessages[msgIdx]);
            }, 2500);

            const response = await fetch('/api/generate', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ topic, mode: currentMode }),
            });

            clearInterval(statusInterval);

            if (!response.ok) {
                const err = await response.json();
                throw new Error(err.error || 'Generation failed');
            }

            slideData = await response.json();
            currentSlide = 0;
            enterEditor();
        } catch (err) {
            showError(err.message);
            showScreen('landing');
        }
    }

    function updateLoadingStatus(msg) {
        els.loadingStatus.textContent = msg;
    }

    // ── Editor ──
    function enterEditor() {
        showScreen('editor');
        els.presoTitle.textContent = slideData.title || 'Presentation';
        buildThumbnails();
        buildNavDots();
        renderSlide(0);
    }

    function buildThumbnails() {
        els.thumbnailList.innerHTML = '';
        slideData.slides.forEach((slide, idx) => {
            const thumb = document.createElement('div');
            thumb.className = 'thumbnail' + (idx === 0 ? ' active' : '');
            thumb.innerHTML = `
        <div class="thumb-num">Slide ${idx + 1}</div>
        <div class="thumb-title">${escHtml(slide.title || 'Untitled')}</div>
        <div class="thumb-layout">${slide.layout.replace(/_/g, ' ')}</div>
      `;
            thumb.addEventListener('click', () => renderSlide(idx));
            els.thumbnailList.appendChild(thumb);
        });
    }

    function buildNavDots() {
        els.navDots.innerHTML = '';
        slideData.slides.forEach((_, idx) => {
            const dot = document.createElement('div');
            dot.className = 'nav-dot' + (idx === 0 ? ' active' : '');
            dot.addEventListener('click', () => renderSlide(idx));
            els.navDots.appendChild(dot);
        });
    }

    function renderSlide(idx) {
        currentSlide = idx;
        const slide = slideData.slides[idx];
        const total = slideData.slides.length;

        // Update counter
        els.slideCounter.textContent = `${idx + 1} / ${total}`;

        // Update thumbnails
        $$('.thumbnail').forEach((t, i) => t.classList.toggle('active', i === idx));
        $$('.nav-dot').forEach((d, i) => d.classList.toggle('active', i === idx));

        // Scroll thumbnail into view
        const activeThumbnail = els.thumbnailList.children[idx];
        if (activeThumbnail) activeThumbnail.scrollIntoView({ block: 'nearest', behavior: 'smooth' });

        // Navigation buttons
        els.prevBtn.disabled = idx === 0;
        els.nextBtn.disabled = idx === total - 1;

        // Render slide preview
        const renderer = PREVIEW_RENDERERS[slide.layout] || renderPreviewContent;
        els.slideCanvas.innerHTML = renderer(slide, idx, total);
    }

    // ── Preview Renderers ──
    const PREVIEW_RENDERERS = {
        title_slide: renderPreviewTitle,
        title_content: renderPreviewContent,
        two_column: renderPreviewTwoColumn,
        section_header: renderPreviewSectionHeader,
        comparison: renderPreviewComparison,
        flowchart: renderPreviewFlowchart,
        diagram_focus: renderPreviewDiagram,
        summary: renderPreviewSummary,
    };

    function renderPreviewTitle(slide) {
        const main = slide.main_content || [];
        return `
      <div class="preview-slide preview-title-slide">
        <div class="main-title">${escHtml(slide.title)}</div>
        ${main[0] ? `<div class="sub-title">${escHtml(main[0])}</div>` : ''}
        ${main[1] ? `<div class="description">${escHtml(main[1])}</div>` : ''}
      </div>
    `;
    }

    function renderPreviewContent(slide, idx, total) {
        const items = slide.main_content || [];
        return `
      <div class="preview-slide">
        <div class="slide-tag">SLIDE ${String(idx + 1).padStart(2, '0')} / ${String(total).padStart(2, '0')}</div>
        <div class="slide-title">${escHtml(slide.title)}</div>
        <div class="slide-accent-bar"></div>
        <div class="preview-items">
          ${items.map((item, i) => `
            <div class="preview-item">
              <span class="preview-item-num">${String(i + 1).padStart(2, '0')}</span>
              <span class="preview-item-text">${escHtml(item)}</span>
            </div>
          `).join('')}
        </div>
      </div>
    `;
    }

    function renderPreviewTwoColumn(slide, idx, total) {
        const left = slide.left_content || [];
        const right = slide.right_content || [];
        return `
      <div class="preview-slide">
        <div class="slide-tag">SLIDE ${String(idx + 1).padStart(2, '0')} / ${String(total).padStart(2, '0')}</div>
        <div class="slide-title">${escHtml(slide.title)}</div>
        <div class="slide-accent-bar"></div>
        <div class="preview-columns">
          <div class="preview-col">
            ${left[0] ? `<div class="preview-col-header">${escHtml(left[0])}</div>` : ''}
            ${left.slice(1).map(b => `<div class="bullet">${escHtml(b)}</div>`).join('')}
          </div>
          <div class="preview-col">
            ${right[0] ? `<div class="preview-col-header">${escHtml(right[0])}</div>` : ''}
            ${right.slice(1).map(b => `<div class="bullet">${escHtml(b)}</div>`).join('')}
          </div>
        </div>
      </div>
    `;
    }

    function renderPreviewSectionHeader(slide, idx, total) {
        const main = slide.main_content || [];
        return `
      <div class="preview-slide preview-section-header">
        <div class="slide-tag">SLIDE ${String(idx + 1).padStart(2, '0')} / ${String(total).padStart(2, '0')}</div>
        <div class="section-title">${escHtml(slide.title)}</div>
        <div class="section-bar"></div>
        ${main[0] ? `<div class="section-text">${escHtml(main[0])}</div>` : ''}
      </div>
    `;
    }

    function renderPreviewComparison(slide, idx, total) {
        return renderPreviewTwoColumn(slide, idx, total);
    }

    function renderPreviewFlowchart(slide, idx, total) {
        const steps = (slide.flow_steps && slide.flow_steps.length > 0) ? slide.flow_steps : (slide.main_content || []);
        const colors = ['#6C63FF', '#00D4AA', '#38BDF8', '#FF6B6B', '#FFD93D'];
        return `
      <div class="preview-slide">
        <div class="slide-tag">SLIDE ${String(idx + 1).padStart(2, '0')} / ${String(total).padStart(2, '0')}</div>
        <div class="slide-title">${escHtml(slide.title)}</div>
        <div class="slide-accent-bar"></div>
        <div class="preview-flow">
          ${steps.map((step, i) => `
            <div class="flow-step" style="border-color: ${colors[i % colors.length]}">
              <span class="flow-num" style="background: ${colors[i % colors.length]}">${i + 1}</span>
              <span class="flow-text">${escHtml(step)}</span>
            </div>
            ${i < steps.length - 1 ? '<div class="flow-arrow">→</div>' : ''}
          `).join('')}
        </div>
      </div>
    `;
    }

    function renderPreviewDiagram(slide, idx, total) {
        return renderPreviewContent(slide, idx, total);
    }

    function renderPreviewSummary(slide, idx, total) {
        const items = slide.main_content || [];
        return `
      <div class="preview-slide">
        <div class="slide-tag">SLIDE ${String(idx + 1).padStart(2, '0')} / ${String(total).padStart(2, '0')}</div>
        <div class="slide-title">${escHtml(slide.title)}</div>
        <div class="slide-accent-bar"></div>
        <div class="preview-summary-grid">
          ${items.map((item, i) => `
            <div class="preview-summary-card">
              <span class="preview-summary-num">${String(i + 1).padStart(2, '0')}</span>
              <span class="preview-summary-text">${escHtml(item)}</span>
            </div>
          `).join('')}
        </div>
      </div>
    `;
    }

    // ── Navigation ──
    els.prevBtn.addEventListener('click', () => {
        if (currentSlide > 0) renderSlide(currentSlide - 1);
    });

    els.nextBtn.addEventListener('click', () => {
        if (currentSlide < slideData.slides.length - 1) renderSlide(currentSlide + 1);
    });

    document.addEventListener('keydown', (e) => {
        if (!screens.editor.classList.contains('active')) return;
        if (e.key === 'ArrowLeft') { e.preventDefault(); els.prevBtn.click(); }
        if (e.key === 'ArrowRight') { e.preventDefault(); els.nextBtn.click(); }
    });

    // ── Back Button ──
    els.backBtn.addEventListener('click', () => {
        slideData = null;
        currentSlide = 0;
        showScreen('landing');
    });

    // ── Export PPTX ──
    els.exportBtn.addEventListener('click', exportPPTX);

    async function exportPPTX() {
        if (!slideData) return;

        els.exportBtn.disabled = true;
        els.exportBtn.querySelector('span').textContent = 'Exporting...';

        try {
            const response = await fetch('/api/export', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify(slideData),
            });

            if (!response.ok) {
                const err = await response.json();
                throw new Error(err.error || 'Export failed');
            }

            // Download the file
            const blob = await response.blob();
            const url = URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.href = url;
            a.download = (slideData.title || 'Presentation').replace(/[^\w\s-]/g, '').replace(/\s+/g, '_') + '.pptx';
            document.body.appendChild(a);
            a.click();
            document.body.removeChild(a);
            URL.revokeObjectURL(url);
        } catch (err) {
            showError(err.message);
        } finally {
            els.exportBtn.disabled = false;
            els.exportBtn.querySelector('span').textContent = 'Export PPTX';
        }
    }

    // ── Error Toast ──
    function showError(msg) {
        els.errorMessage.textContent = msg;
        els.errorToast.classList.add('show');
        setTimeout(() => els.errorToast.classList.remove('show'), 5000);
    }

    els.errorClose.addEventListener('click', () => {
        els.errorToast.classList.remove('show');
    });

    // ── Utility ──
    function escHtml(str) {
        const div = document.createElement('div');
        div.textContent = str || '';
        return div.innerHTML;
    }
})();

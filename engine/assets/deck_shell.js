    (function () {
      const SHELL_CFG = window.__YF_SHELL_CONFIG__ || {};
      const CANVAS_W = Number(SHELL_CFG.canvasW) || 1920;
      const CANVAS_H = Number(SHELL_CFG.canvasH) || 1080;
      const WHEEL_NAV = Boolean(SHELL_CFG.wheelNav);
      const stage = document.getElementById('deck-stage');
      const controls = document.getElementById('deck-controls');
      const counterEl = document.getElementById('deck-counter');
      const prevBtn = document.getElementById('deck-prev');
      const nextBtn = document.getElementById('deck-next');
      const tapPrev = document.getElementById('deck-tap-prev');
      const tapNext = document.getElementById('deck-tap-next');
      const slides = Array.from(stage.querySelectorAll('.slide'));
      const total = slides.length;
      let currentIndex = 0;
      let lastNotifiedSlideIndex = -1;
      let idleTimer = null;

      const EASE_OUT_EXPO = 'cubic-bezier(0.22, 1, 0.36, 1)';
      const EASE_MORPH = 'cubic-bezier(0.37, 0, 0.34, 1)';
      const MOTION_PRESETS = {
        none: { fade: 0, push: 0, morph: 0, enter: 0, stagger: 0, slideScale: 1 },
        refined: { fade: 480, push: 420, morph: 900, enter: 380, stagger: 75, slideScale: 0.996 },
        cinematic: { fade: 640, push: 540, morph: 1020, enter: 480, stagger: 95, slideScale: 0.988 },
      };

      // 非截图态下将 data-pptx-rot 同步映射到实时渲染旋转，使离线网页与 PowerPoint 真旋转双端一致
      function syncLivePptxRotations() {
        if (document.body.classList.contains('capture-mode')) return;
        const rotEls = stage.querySelectorAll('[data-pptx-rot]');
        for (let i = 0; i < rotEls.length; i++) {
          const el = rotEls[i];
          if (el.dataset.yfRotApplied === '1') continue;
          const deg = parseFloat(el.getAttribute('data-pptx-rot') || '');
          if (!Number.isFinite(deg)) continue;
          const inlineTf = (el.style.transform || '').trim();
          if (!/\brotate\(/i.test(inlineTf)) {
            el.dataset.yfOrigTransform = el.style.transform || '';
            el.dataset.yfOrigOrigin = el.style.transformOrigin || '';
            el.style.transform = (inlineTf ? inlineTf + ' ' : '') + `rotate(${deg}deg)`;
            el.style.transformOrigin = el.style.transformOrigin || 'center center';
            el.dataset.yfRotApplied = '1';
          }
        }
      }
      syncLivePptxRotations();

      // 非截图态下将 data-yf-lens="x,y,w,h" 映射为与 PowerPoint <a:srcRect> 1:1 一致的局部镜窗取景
      function syncLiveLensWindows() {
        if (document.body.classList.contains('capture-mode')) return;
        const lensImgs = stage.querySelectorAll('img[data-yf-lens]');
        for (let i = 0; i < lensImgs.length; i++) {
          const img = lensImgs[i];
          if (img.dataset.yfLensWrapped === '1') continue;
          const raw = (img.getAttribute('data-yf-lens') || '').trim();
          const p = raw.split(/[,\s]+/).map((v) => parseFloat(v));
          if (p.length !== 4 || !p.every(Number.isFinite)) continue;
          const [lx, ly, lw, lh] = p;
          if (lx < 0 || ly < 0 || lw <= 1 || lh <= 1 || lx + lw > 100.1 || ly + lh > 100.1) continue;
          const origCss = img.style.cssText;
          const wrap = document.createElement('div');
          wrap.className = 'yf-lens-frame';
          wrap.style.cssText = origCss;
          wrap.style.overflow = 'hidden';
          const mid = img.getAttribute('data-morph-id');
          if (mid) {
            wrap.setAttribute('data-morph-id', mid);
            img.removeAttribute('data-morph-id');
          }
          const cropAttr = (img.getAttribute('data-yf-crop') || '').trim().toLowerCase();
          if (cropAttr === 'circle') wrap.style.borderRadius = '50%';
          img.parentNode.insertBefore(wrap, img);
          wrap.appendChild(img);
          img.dataset.yfOrigStyle = origCss;
          img.dataset.yfLensWrapped = '1';
          img.style.cssText =
            `position:absolute;left:${(-lx * 100 / lw).toFixed(3)}%;top:${(-ly * 100 / lh).toFixed(3)}%;` +
            `width:${(10000 / lw).toFixed(3)}%;height:${(10000 / lh).toFixed(3)}%;object-fit:fill;max-width:none;pointer-events:none;`;
        }
      }
      syncLiveLensWindows();

      // 进入 Playwright 编译 capture-mode 时立即无损还原镜窗包裹与实时旋转，防止提取放大后的内图几何
      function restoreDomForCapture() {
        const frames = stage.querySelectorAll('.yf-lens-frame');
        for (let i = 0; i < frames.length; i++) {
          const wrap = frames[i];
          const img = wrap.querySelector('img[data-yf-lens]');
          if (!img || !wrap.parentNode) continue;
          const mid = wrap.getAttribute('data-morph-id');
          if (mid && !img.getAttribute('data-morph-id')) {
            img.setAttribute('data-morph-id', mid);
          }
          if (typeof img.dataset.yfOrigStyle === 'string') {
            img.style.cssText = img.dataset.yfOrigStyle;
          }
          delete img.dataset.yfLensWrapped;
          wrap.parentNode.insertBefore(img, wrap);
          wrap.remove();
        }
        const rotEls = stage.querySelectorAll('[data-yf-rot-applied="1"]');
        for (let i = 0; i < rotEls.length; i++) {
          const el = rotEls[i];
          el.style.transform = el.dataset.yfOrigTransform || '';
          el.style.transformOrigin = el.dataset.yfOrigOrigin || '';
          delete el.dataset.yfRotApplied;
        }
      }
      if (typeof MutationObserver === 'function') {
        const _capObs = new MutationObserver(() => {
          if (document.body.classList.contains('capture-mode')) {
            restoreDomForCapture();
          }
        });
        _capObs.observe(document.body, { attributes: true, attributeFilter: ['class'] });
      }

      let activeAnimations = [];
      let cleanupCallbacks = [];
      let settleTimer = null;
      let clickGroups = [];
      let clickStepIndex = 0;

      function getMotionPreset() {
        const raw = (document.body.getAttribute('data-motion') || 'none').trim().toLowerCase();
        return Object.prototype.hasOwnProperty.call(MOTION_PRESETS, raw) ? raw : 'none';
      }

      function isMotionDisabled() {
        if (document.body.classList.contains('capture-mode')) return true;
        if (getMotionPreset() === 'none') return true;
        try {
          if (window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches) {
            return true;
          }
        } catch (_e) {}
        return false;
      }

      function trackAnim(anim) {
        if (anim) activeAnimations.push(anim);
        return anim;
      }

      function addCleanup(fn) {
        if (typeof fn === 'function') cleanupCallbacks.push(fn);
      }

      const activeOrbRafs = new Map();

      function stopAllOrbLoops() {
        activeOrbRafs.forEach((rafId) => {
          try { cancelAnimationFrame(rafId); } catch (_e) {}
        });
        activeOrbRafs.clear();
      }

      function settleAll() {
        stopAllOrbLoops();
        if (settleTimer) {
          clearTimeout(settleTimer);
          settleTimer = null;
        }
        const anims = activeAnimations.splice(0);
        for (let i = 0; i < anims.length; i++) {
          try { anims[i].cancel(); } catch (_e) {}
        }
        const fns = cleanupCallbacks.splice(0);
        for (let i = fns.length - 1; i >= 0; i--) {
          try { fns[i](); } catch (_e) {}
        }
        slides.forEach((el) => {
          el.classList.remove('is-leaving', 'is-entering');
        });
        stage.querySelectorAll('.deck-morph-underlay').forEach((n) => n.remove());
      }

      function fitStage() {
        const s = Math.min(window.innerWidth / CANVAS_W, window.innerHeight / CANVAS_H);
        stage.style.transform = `translate(-50%, -50%) scale(${s})`;
      }

      function formatCounter(idx) {
        const cur = String(idx + 1).padStart(2, '0');
        const tot = String(total).padStart(2, '0');
        return `${cur} / ${tot}`;
      }

      function getStageCoords(el) {
        const sr = stage.getBoundingClientRect();
        const r = el.getBoundingClientRect();
        const sx = sr.width > 0 ? CANVAS_W / sr.width : 1;
        const sy = sr.height > 0 ? CANVAS_H / sr.height : 1;
        const x = (r.left - sr.left) * sx;
        const y = (r.top - sr.top) * sy;
        const w = r.width * sx;
        const h = r.height * sy;
        return { x, y, w, h, cx: x + w * 0.5, cy: y + h * 0.5 };
      }

      function collectMorphMap(slideEl) {
        const map = new Map();
        if (!slideEl) return map;
        const nodes = slideEl.querySelectorAll('[data-morph-id]');
        for (let i = 0; i < nodes.length; i++) {
          const node = nodes[i];
          const id = (node.getAttribute('data-morph-id') || '').trim();
          if (!id || map.has(id)) continue;
          const cs = getComputedStyle(node);
          if (cs.display === 'none' || cs.visibility === 'hidden') continue;
          map.set(id, node);
        }
        return map;
      }

      function isPureTextElement(el) {
        const tag = (el.tagName || '').toUpperCase();
        if (!['H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'P', 'SPAN', 'LABEL', 'LI'].includes(tag)) return false;
        const cs = getComputedStyle(el);
        const bg = cs.backgroundColor || '';
        const hasBg = bg && bg !== 'transparent' && !/^rgba\([^)]*,\s*0(?:\.0+)?\s*\)$/i.test(bg);
        const hasBgImg = cs.backgroundImage && cs.backgroundImage !== 'none';
        const hasBorder = (parseFloat(cs.borderTopWidth) || 0) > 0.5 || (parseFloat(cs.borderBottomWidth) || 0) > 0.5;
        return !hasBg && !hasBgImg && !hasBorder;
      }

      function buildEntranceKeyframes(el, kind) {
        const cs = getComputedStyle(el);
        const baseTf = cs.transform && cs.transform !== 'none' ? cs.transform : '';
        const targetOp = parseFloat(cs.opacity || '1');
        const endTf = baseTf || 'translate3d(0, 0, 0)';
        const joinTf = (prefix) => (baseTf ? `${prefix} ${baseTf}` : prefix);
        if (kind === 'fade') {
          return [{ opacity: 0 }, { opacity: targetOp }];
        }
        if (kind === 'float-left') {
          return [
            { opacity: 0, transform: joinTf('translate3d(26px, 0, 0)') },
            { opacity: targetOp, transform: endTf },
          ];
        }
        if (kind === 'scale-in') {
          return [
            { opacity: 0, transform: joinTf('scale(0.95)') },
            { opacity: targetOp, transform: endTf },
          ];
        }
        if (kind === 'wipe') {
          return [
            { clipPath: 'inset(0 100% 0 0)', opacity: Math.min(targetOp, 0.2) },
            { clipPath: 'inset(0 0 0 0)', opacity: targetOp },
          ];
        }
        // Default: subtle refined float-up
        return [
          { opacity: 0, transform: joinTf('translate3d(0, 18px, 0)') },
          { opacity: targetOp, transform: endTf },
        ];
      }

      function isFullBleedBackdrop(el) {
        if (!el || el.nodeType !== 1) return false;
        const cls = typeof el.className === 'string' ? el.className : '';
        if (/(^|\s)(s\d+-bg|slide-bg|bg-layer|plate|backdrop)(\s|$)/i.test(cls)) return true;
        const c = getStageCoords(el);
        return c.w >= 1840 && c.h >= 1000 && el.tagName.toUpperCase() === 'IMG';
      }

      function collectAutoEntranceTargets(slideEl, morphMatchedSet) {
        let container = slideEl;
        const direct = Array.from(slideEl.children).filter((ch) => {
          const tag = ch.tagName.toUpperCase();
          if (tag === 'HEADER' || ch.classList.contains('slide-header')) return false;
          if (tag === 'SCRIPT' || tag === 'STYLE') return false;
          if (isFullBleedBackdrop(ch)) return false;
          return true;
        });
        // Unwrap single full-canvas wrapper (e.g. <div class="pg">)
        if (direct.length === 1 && direct[0].children.length >= 2) {
          const c = getStageCoords(direct[0]);
          if (c.w >= 1400 && c.h >= 700 && !direct[0].hasAttribute('data-morph-id')) {
            container = direct[0];
          }
        }
        const candidates = Array.from(container.children).filter((ch) => {
          const tag = ch.tagName.toUpperCase();
          if (tag === 'HEADER' || ch.classList.contains('slide-header')) return false;
          if (tag === 'SCRIPT' || tag === 'STYLE') return false;
          if (ch.getAttribute('data-anim') === 'none') return false;
          if (ch.hasAttribute('data-yf-step') || ch.hasAttribute('data-step') || ch.classList.contains('is-step-hidden')) return false;
          if (isFullBleedBackdrop(ch)) return false;
          if (morphMatchedSet.has(ch)) return false;
          for (const m of morphMatchedSet) {
            if (ch.contains(m) || m.contains(ch)) return false;
          }
          const cs = getComputedStyle(ch);
          if (cs.display === 'none' || cs.visibility === 'hidden' || parseFloat(cs.opacity || '1') <= 0.01) return false;
          const r = getStageCoords(ch);
          return r.w > 4 && r.h > 4;
        });
        if (!candidates.length) return [];
        const sorted = candidates
          .map((el) => ({ el, y: getStageCoords(el).y }))
          .sort((a, b) => a.y - b.y)
          .slice(0, 6);
        // Group into at most 3 calm reading tiers
        const minY = sorted[0].y;
        const maxY = sorted[sorted.length - 1].y;
        const span = Math.max(1, maxY - minY);
        return sorted.map((item) => {
          const tier = span < 120 ? 1 : Math.min(3, Math.floor(((item.y - minY) / span) * 2.4) + 1);
          return { el: item.el, kind: 'float-up', order: tier, delay: null, dur: null };
        });
      }

      function setupClickSteps(slideEl, revealAll) {
        clickGroups = [];
        clickStepIndex = 0;
        slides.forEach((s) => {
          s.querySelectorAll('.is-step-hidden').forEach((n) => n.classList.remove('is-step-hidden'));
        });
        if (!slideEl || revealAll || isMotionDisabled()) return;
        const rawClickEls = Array.from(slideEl.querySelectorAll('[data-anim-trigger="click"], [data-yf-step], [data-step]')).filter(
          (el) => (el.getAttribute('data-anim') || 'float-up').toLowerCase() !== 'none'
        );
        if (!rawClickEls.length) return;
        const byOrder = new Map();
        rawClickEls.forEach((el, idx) => {
          const rawStepAttr = el.hasAttribute('data-yf-step')
            ? el.getAttribute('data-yf-step')
            : (el.hasAttribute('data-step') ? el.getAttribute('data-step') : null);
          let key = null;
          if (rawStepAttr !== null) {
            const parsed = parseInt((rawStepAttr || '').trim(), 10);
            if (!Number.isFinite(parsed) || parsed < 1) return;
            key = parsed;
          } else {
            const ord = parseInt(el.getAttribute('data-anim-order') || '', 10);
            key = (Number.isFinite(ord) && ord >= 1) ? ord : (idx + 1);
          }
          if (!byOrder.has(key)) byOrder.set(key, []);
          byOrder.get(key).push(el);
          el.classList.add('is-step-hidden');
        });
        const keys = Array.from(byOrder.keys()).sort((a, b) => a - b);
        clickGroups = keys.map((k) => byOrder.get(k));
      }

      function revealClickGroup(group) {
        const cfg = MOTION_PRESETS[getMotionPreset()];
        group.forEach((el, idx) => {
          el.classList.remove('is-step-hidden');
          if (typeof el.animate !== 'function' || isMotionDisabled()) return;
          const kind = (el.getAttribute('data-anim') || 'float-up').trim().toLowerCase();
          const durAttr = parseInt(el.getAttribute('data-anim-dur') || '', 10);
          const dur = Number.isFinite(durAttr) ? Math.max(120, Math.min(1400, durAttr)) : cfg.enter;
          const delay = idx * Math.round(cfg.stagger * 0.7);
          const anim = trackAnim(
            el.animate(buildEntranceKeyframes(el, kind), {
              duration: dur,
              delay,
              easing: EASE_OUT_EXPO,
              fill: 'both',
            })
          );
          if (anim) {
            anim.onfinish = () => {
              try { anim.cancel(); } catch (_e) {}
            };
          }
        });
      }

      function runSlideEntrances(slideEl, morphMatchedSet, baseDelayMs) {
        if (!slideEl || isMotionDisabled() || typeof slideEl.animate !== 'function') return 0;
        const cfg = MOTION_PRESETS[getMotionPreset()];
        const explicitAll = Array.from(slideEl.querySelectorAll('[data-anim]'));
        let items = [];
        if (explicitAll.length > 0) {
          explicitAll.forEach((el, idx) => {
            const kind = (el.getAttribute('data-anim') || '').trim().toLowerCase();
            if (!kind || kind === 'none') return;
            if ((el.getAttribute('data-anim-trigger') || 'auto').trim().toLowerCase() === 'click') return;
            if (el.hasAttribute('data-yf-step') || el.hasAttribute('data-step') || el.classList.contains('is-step-hidden')) return;
            if (morphMatchedSet.has(el)) return;
            for (const m of morphMatchedSet) {
              if (el.contains(m)) return;
            }
            const ord = parseInt(el.getAttribute('data-anim-order') || '', 10);
            const delayAttr = parseInt(el.getAttribute('data-anim-delay') || '', 10);
            const durAttr = parseInt(el.getAttribute('data-anim-dur') || '', 10);
            items.push({
              el,
              kind,
              order: Number.isFinite(ord) ? Math.max(1, ord) : Math.min(3, idx + 1),
              delay: Number.isFinite(delayAttr) ? Math.max(0, delayAttr) : null,
              dur: Number.isFinite(durAttr) ? Math.max(120, Math.min(1400, durAttr)) : null,
            });
          });
        } else {
          items = collectAutoEntranceTargets(slideEl, morphMatchedSet);
        }
        if (!items.length) return 0;

        let maxEnd = 0;
        items.forEach((item) => {
          const delay = item.delay !== null ? baseDelayMs + item.delay : baseDelayMs + (item.order - 1) * cfg.stagger;
          const dur = item.dur !== null ? item.dur : cfg.enter;
          maxEnd = Math.max(maxEnd, delay + dur);
          const anim = trackAnim(
            item.el.animate(buildEntranceKeyframes(item.el, item.kind), {
              duration: dur,
              delay,
              easing: EASE_OUT_EXPO,
              fill: 'both',
            })
          );
          if (anim) {
            anim.onfinish = () => {
              try { anim.cancel(); } catch (_e) {}
            };
          }
        });
        return maxEnd;
      }

      function resolveTransition(fromSlide, toSlide) {
        const preset = getMotionPreset();
        const cfg = MOTION_PRESETS[preset];
        if (!fromSlide || !toSlide || fromSlide === toSlide || isMotionDisabled()) {
          return { type: 'none', dur: 0, pairs: [] };
        }
        const fromMap = collectMorphMap(fromSlide);
        const toMap = collectMorphMap(toSlide);
        const pairs = [];
        toMap.forEach((toEl, id) => {
          if (fromMap.has(id)) {
            pairs.push({ id, fromEl: fromMap.get(id), toEl });
          }
        });
        const rawType = (toSlide.getAttribute('data-transition') || 'auto').trim().toLowerCase();
        const rawDur = parseInt(toSlide.getAttribute('data-transition-dur') || '', 10);
        const customDur = Number.isFinite(rawDur) ? Math.max(150, Math.min(2500, rawDur)) : null;

        if (rawType === 'none') return { type: 'none', dur: 0, pairs: [] };
        if (rawType === 'morph' || rawType === 'morph-char' || rawType === 'morph-word' || (rawType === 'auto' && pairs.length > 0)) {
          if (pairs.length > 0) {
            const effType = (rawType === 'morph-char' || rawType === 'morph-word') ? rawType : 'morph';
            let load = 0;
            if (customDur === null) {
              for (const pair of pairs) {
                const a = getStageCoords(pair.fromEl), b = getStageCoords(pair.toEl);
                if (Math.min(a.w, a.h, b.w, b.h) < 1) continue;
                load = Math.max(load,
                  (Math.abs(a.cx-b.cx) + Math.abs(a.w-b.w)/2) / CANVAS_W,
                  (Math.abs(a.cy-b.cy) + Math.abs(a.h-b.h)/2) / CANVAS_H,
                  Math.abs(Math.log2(a.w/b.w))/4, Math.abs(Math.log2(a.h/b.h))/4);
              }
            }
            const baseMs = effType === 'morph-char' ? Math.round(cfg.morph * 1.1) : cfg.morph;
            const autoDur = load ? Math.round((baseMs - 80 + Math.min(570, 1200*load))/10)*10 : baseMs;
            return { type: effType, dur: customDur || autoDur, pairs };
          }
          return { type: 'fade', dur: customDur || cfg.fade, pairs: [] };
        }
        if (rawType === 'push') {
          return { type: 'push', dur: customDur || cfg.push, pairs: [] };
        }
        return { type: 'fade', dur: customDur || cfg.fade, pairs: [] };
      }

      function applySlideChrome(active, clamped) {
        const bg = active.getAttribute('data-bg') || getComputedStyle(active).background || '';
        const pol = active.getAttribute('data-polarity') || 'light';
        if (bg) {
          document.documentElement.style.background = bg;
          document.body.style.background = bg;
        }
        document.body.setAttribute('data-polarity', pol);
        if (typeof enhanceGlass === 'function') enhanceGlass(active);
        if (counterEl) counterEl.textContent = formatCounter(clamped);
        if (window.parent && window.parent !== window && clamped !== lastNotifiedSlideIndex) {
          lastNotifiedSlideIndex = clamped;
          try {
            window.parent.postMessage({ type: 'oil-deck:slide', index: clamped, slide: clamped + 1, total }, '*');
          } catch (_e) {}
        }
      }

      function goTo(index, opts) {
        if (total === 0) return;
        const options = opts || {};
        const clamped = Math.max(0, Math.min(total - 1, index));
        const prevIndex = currentIndex;
        const fromSlide = slides[prevIndex];
        const toSlide = slides[clamped];
        const instant = Boolean(options.instant) || isMotionDisabled() || typeof toSlide.animate !== 'function';
        const direction = typeof options.direction === 'number'
          ? (options.direction >= 0 ? 1 : -1)
          : (clamped >= prevIndex ? 1 : -1);

        settleAll();
        currentIndex = clamped;

        if (instant || !fromSlide || fromSlide === toSlide) {
          slides.forEach((el, i) => {
            el.classList.toggle('is-active', i === clamped);
            el.classList.remove('is-leaving', 'is-entering');
          });
          applySlideChrome(toSlide, clamped);
          const revealSteps = typeof options.revealAll === 'boolean' ? options.revealAll : instant;
          setupClickSteps(toSlide, revealSteps);
          activateSlideKineticFx(toSlide, { instant: true });
          return;
        }

        // Keep both slides rendered briefly so geometry can be measured for FLIP Morph
        slides.forEach((el, i) => {
          el.classList.toggle('is-active', i === clamped);
          el.classList.toggle('is-leaving', i === prevIndex);
          el.classList.toggle('is-entering', i === clamped);
        });
        applySlideChrome(toSlide, clamped);
        setupClickSteps(toSlide, Boolean(options.revealAll));
        activateSlideKineticFx(toSlide, { instant: false });

        const plan = resolveTransition(fromSlide, toSlide);
        const cfg = MOTION_PRESETS[getMotionPreset()];
        const morphMatchedSet = new Set(plan.pairs.map((p) => p.toEl));
        let totalMs = plan.dur;

        if ((plan.type === 'morph' || plan.type === 'morph-char' || plan.type === 'morph-word') && plan.pairs.length > 0) {
          // 3-layer zero-clone Keynote Magic Move (with optional per-char FLIP for morph-char):
          // z0: toSlide background underlay | z1: fromSlide fading out (fromEls hidden) | z2: toSlide transparent bg with real toEls FLIP-gliding
          const isCharMorph = plan.type === 'morph-char';
          const underlay = document.createElement('div');
          underlay.className = 'deck-morph-underlay';
          underlay.style.background = toSlide.style.background || getComputedStyle(toSlide).background;
          stage.insertBefore(underlay, stage.firstChild);

          const prevToBg = toSlide.style.background;
          toSlide.style.background = 'transparent';
          addCleanup(() => {
            toSlide.style.background = prevToBg;
            underlay.remove();
          });

          const animateCharMorphPair = (pair) => {
            const fromTxt = (pair.fromEl.textContent || '').trim();
            const toTxt = (pair.toEl.textContent || '').trim();
            if (!fromTxt || !toTxt || fromTxt === toTxt) return false;
            if (pair.fromEl.children.length > 0 || pair.toEl.children.length > 0) return false;
            const measureChars = (el) => {
              const saved = el.innerHTML;
              const chars = Array.from(el.textContent || '');
              const frag = document.createDocumentFragment();
              const spans = [];
              for (let i = 0; i < chars.length; i++) {
                const sp = document.createElement('span');
                sp.textContent = chars[i];
                sp.style.display = 'inline-block';
                sp.style.willChange = 'transform, opacity';
                frag.appendChild(sp);
                spans.push(sp);
              }
              el.textContent = '';
              el.appendChild(frag);
              const rects = spans.map((sp) => getStageCoords(sp));
              return { saved, chars, spans, rects };
            };
            const fData = measureChars(pair.fromEl);
            const tData = measureChars(pair.toEl);
            const buckets = new Map();
            for (let i = 0; i < fData.chars.length; i++) {
              const ch = fData.chars[i];
              if (!ch.trim()) continue;
              if (!buckets.has(ch)) buckets.set(ch, []);
              buckets.get(ch).push(fData.rects[i]);
            }
            const prevFromVis = pair.fromEl.style.visibility;
            pair.fromEl.style.visibility = 'hidden';
            addCleanup(() => {
              pair.fromEl.innerHTML = fData.saved;
              pair.toEl.innerHTML = tData.saved;
              pair.fromEl.style.visibility = prevFromVis;
            });
            for (let j = 0; j < tData.spans.length; j++) {
              const sp = tData.spans[j];
              const ch = tData.chars[j];
              if (!ch.trim()) continue;
              const q = buckets.get(ch);
              const srcR = q && q.length > 0 ? q.shift() : null;
              const dstR = tData.rects[j];
              if (srcR && dstR.w > 0.5 && dstR.h > 0.5) {
                const cdx = srcR.cx - dstR.cx;
                const cdy = srcR.cy - dstR.cy;
                const cs = Math.max(0.35, Math.min(3.0, srcR.h / dstR.h));
                trackAnim(
                  sp.animate(
                    [
                      { transform: `translate3d(${cdx.toFixed(2)}px, ${cdy.toFixed(2)}px, 0) scale(${cs.toFixed(3)})`, opacity: 0.92 },
                      { transform: 'translate3d(0, 0, 0) scale(1)', opacity: 1 },
                    ],
                    { duration: plan.dur, easing: EASE_MORPH, fill: 'both' }
                  )
                );
              } else {
                trackAnim(
                  sp.animate(
                    [
                      { transform: 'translate3d(0, 14px, 0)', opacity: 0 },
                      { transform: 'translate3d(0, 0, 0)', opacity: 1 },
                    ],
                    { duration: Math.round(plan.dur * 0.72), delay: Math.round(plan.dur * 0.2), easing: EASE_OUT_EXPO, fill: 'both' }
                  )
                );
              }
            }
            return true;
          };

          plan.pairs.forEach((pair) => {
            if (isCharMorph && isPureTextElement(pair.toEl) && isPureTextElement(pair.fromEl)) {
              if (animateCharMorphPair(pair)) return;
            }
            const rFrom = getStageCoords(pair.fromEl);
            const rTo = getStageCoords(pair.toEl);
            if (rFrom.w < 1 || rFrom.h < 1 || rTo.w < 1 || rTo.h < 1) return;

            const csFrom = getComputedStyle(pair.fromEl);
            const csTo = getComputedStyle(pair.toEl);
            const dx = rFrom.cx - rTo.cx;
            const dy = rFrom.cy - rTo.cy;
            let sx = Math.max(0.12, Math.min(8, rFrom.w / rTo.w));
            let sy = Math.max(0.12, Math.min(8, rFrom.h / rTo.h));
            if (isPureTextElement(pair.toEl)) {
              const u = Math.max(0.25, Math.min(4, rFrom.h / rTo.h));
              sx = u;
              sy = u;
            }
            const baseTf = csTo.transform && csTo.transform !== 'none' ? csTo.transform : '';
            const parseRotDeg = (el, tf) => {
              const attrDeg = parseFloat(el.getAttribute('data-pptx-rot') || '');
              if (Number.isFinite(attrDeg)) return attrDeg;
              if (!tf || tf === 'none') return 0;
              const m = tf.match(/matrix(?:3d)?\(([^)]+)\)/);
              if (!m) return 0;
              const p = m[1].split(',').map((v) => parseFloat(v.trim()));
              if (p.length < 2 || !Number.isFinite(p[0]) || !Number.isFinite(p[1])) return 0;
              return Math.atan2(p[1], p[0]) * 180 / Math.PI;
            };
            let dRot = parseRotDeg(pair.fromEl, csFrom.transform) - parseRotDeg(pair.toEl, csTo.transform);
            if (dRot > 180) dRot -= 360;
            if (dRot < -180) dRot += 360;
            const rotPart = Math.abs(dRot) > 0.05 ? ` rotate(${dRot.toFixed(2)}deg)` : '';
            const fromOp = parseFloat(csFrom.opacity || '1');
            const toOp = parseFloat(csTo.opacity || '1');

            const prevFromVis = pair.fromEl.style.visibility;
            // 固定画框内更换媒体时保留旧图，随外层退场，避免首帧就切成新图。
            const dissolve = pair.fromEl.tagName === 'IMG' && pair.toEl.tagName === 'IMG' &&
              pair.fromEl.currentSrc !== pair.toEl.currentSrc;
            if (!dissolve) pair.fromEl.style.visibility = 'hidden';
            const prevOrigin = pair.toEl.style.transformOrigin;
            pair.toEl.style.transformOrigin = 'center center';
            addCleanup(() => {
              pair.fromEl.style.visibility = prevFromVis;
              pair.toEl.style.transformOrigin = prevOrigin;
            });

            const startFrame = {
              transform: `translate3d(${dx.toFixed(2)}px, ${dy.toFixed(2)}px, 0) scale(${sx.toFixed(4)}, ${sy.toFixed(4)})${rotPart}${baseTf ? ' ' + baseTf : ''}`,
              opacity: dissolve ? 0 : fromOp,
            };
            const endFrame = {
              transform: baseTf || 'translate3d(0, 0, 0) scale(1, 1)',
              opacity: toOp,
            };
            if (!isPureTextElement(pair.toEl) && csFrom.borderRadius !== csTo.borderRadius) {
              startFrame.borderRadius = csFrom.borderRadius;
              endFrame.borderRadius = csTo.borderRadius;
            }
            trackAnim(
              pair.toEl.animate([startFrame, endFrame], {
                duration: plan.dur,
                easing: EASE_MORPH,
                fill: 'both',
              })
            );
          });

          // Cross-fade outgoing slide background & non-morph items
          trackAnim(
            fromSlide.animate([{ opacity: 1 }, { opacity: 0 }], {
              duration: Math.round(plan.dur * 0.85),
              easing: 'ease-in-out',
              fill: 'both',
            })
          );

          // Fade in non-morph incoming children slightly after morph starts gliding
          const nonMorphDelay = Math.round(plan.dur * 0.16);
          const nonMorphDur = Math.round(plan.dur * 0.74);
          Array.from(toSlide.children).forEach((ch) => {
            if (ch.classList.contains('slide-header') || ch.tagName.toUpperCase() === 'HEADER') return;
            if (ch.classList.contains('is-step-hidden')) return;
            if (morphMatchedSet.has(ch)) return;
            for (const m of morphMatchedSet) {
              if (ch.contains(m)) return;
            }
            trackAnim(
              ch.animate([{ opacity: 0 }, { opacity: 1 }], {
                duration: nonMorphDur,
                delay: nonMorphDelay,
                easing: 'ease-in-out',
                fill: 'both',
              })
            );
          });

          const entEnd = runSlideEntrances(toSlide, morphMatchedSet, Math.round(plan.dur * 0.38));
          totalMs = Math.max(plan.dur, entEnd);
        } else if (plan.type === 'push') {
          const shift = getMotionPreset() === 'cinematic' ? 96 : 64;
          trackAnim(
            fromSlide.animate(
              [
                { opacity: 1, transform: 'translate3d(0, 0, 0)' },
                { opacity: 0, transform: `translate3d(${-direction * shift}px, 0, 0)` },
              ],
              { duration: plan.dur, easing: EASE_OUT_EXPO, fill: 'both' }
            )
          );
          trackAnim(
            toSlide.animate(
              [
                { opacity: 0, transform: `translate3d(${direction * shift}px, 0, 0)` },
                { opacity: 1, transform: 'translate3d(0, 0, 0)' },
              ],
              { duration: plan.dur, easing: EASE_OUT_EXPO, fill: 'both' }
            )
          );
          const entEnd = runSlideEntrances(toSlide, morphMatchedSet, Math.round(plan.dur * 0.25));
          totalMs = Math.max(plan.dur, entEnd);
        } else if (plan.type === 'fade') {
          trackAnim(
            fromSlide.animate([{ opacity: 1 }, { opacity: 0 }], {
              duration: Math.round(plan.dur * 0.85),
              easing: 'ease-out',
              fill: 'both',
            })
          );
          trackAnim(
            toSlide.animate(
              [
                { opacity: 0, transform: `scale(${cfg.slideScale})` },
                { opacity: 1, transform: 'scale(1)' },
              ],
              { duration: plan.dur, easing: EASE_OUT_EXPO, fill: 'both' }
            )
          );
          const entEnd = runSlideEntrances(toSlide, morphMatchedSet, Math.round(plan.dur * 0.22));
          totalMs = Math.max(plan.dur, entEnd);
        } else {
          fromSlide.classList.remove('is-leaving');
          toSlide.classList.remove('is-entering');
          const entEnd = runSlideEntrances(toSlide, morphMatchedSet, 0);
          totalMs = entEnd;
        }

        settleTimer = setTimeout(() => {
          settleAll();
        }, Math.max(60, totalMs + 32));
      }

      function hasNextStep() {
        return clickStepIndex < clickGroups.length;
      }

      function stepForward() {
        if (!hasNextStep()) return false;
        const group = clickGroups[clickStepIndex++];
        revealClickGroup(group);
        return true;
      }

      function stepBackward() {
        if (clickStepIndex <= 0) return false;
        clickStepIndex -= 1;
        const group = clickGroups[clickStepIndex];
        group.forEach((el) => el.classList.add('is-step-hidden'));
        return true;
      }

      function next() {
        if (stepForward()) return;
        if (currentIndex < total - 1) goTo(currentIndex + 1, { direction: 1 });
      }

      function prev() {
        if (stepBackward()) return;
        if (currentIndex > 0) goTo(currentIndex - 1, { direction: -1, revealAll: true });
      }

      function replay() {
        const active = slides[currentIndex];
        if (!active || isMotionDisabled()) return;
        settleAll();
        setupClickSteps(active, false);
        const entEnd = runSlideEntrances(active, new Set(), 0);
        if (entEnd > 0) {
          settleTimer = setTimeout(() => settleAll(), entEnd + 32);
        }
      }

      function setMotionPreset(preset) {
        const norm = String(preset || 'none').trim().toLowerCase();
        const nextPreset = Object.prototype.hasOwnProperty.call(MOTION_PRESETS, norm) ? norm : 'none';
        document.body.setAttribute('data-motion', nextPreset);
        if (nextPreset === 'none') {
          settleAll();
          setupClickSteps(slides[currentIndex], true);
        }
        return nextPreset;
      }

      function pokeControls() {
        if (!controls) return;
        controls.classList.remove('is-idle');
        if (idleTimer) clearTimeout(idleTimer);
        idleTimer = setTimeout(() => controls.classList.add('is-idle'), 2400);
      }

      const params = new URLSearchParams(window.location.search);
      const slideParam = params.get('slide');
      if (slideParam !== null) {
        document.body.classList.add('capture-mode');
        const parsed = parseInt(slideParam, 10);
        if (!Number.isNaN(parsed) && parsed >= 1 && parsed <= total) {
          currentIndex = parsed - 1;
        }
      }

      fitStage();
      goTo(currentIndex, { instant: true });
      if (!isMotionDisabled() && slides[currentIndex]) {
        setupClickSteps(slides[currentIndex], false);
        const initEnd = runSlideEntrances(slides[currentIndex], new Set(), 60);
        if (initEnd > 0) {
          settleTimer = setTimeout(() => settleAll(), initEnd + 32);
        }
      }
      pokeControls();

      window.addEventListener('resize', fitStage);
      window.addEventListener('mousemove', pokeControls, { passive: true });
      window.addEventListener('beforeprint', () => {
        settleAll();
        setupClickSteps(null, true);
      });

      let lastSwipeAt = 0;
      let touchStartX = 0;
      let touchStartY = 0;
      let touchTracking = false;

      if (prevBtn) prevBtn.addEventListener('click', (e) => { e.stopPropagation(); prev(); });
      if (nextBtn) nextBtn.addEventListener('click', (e) => { e.stopPropagation(); next(); });
      if (tapPrev) tapPrev.addEventListener('click', (e) => {
        e.stopPropagation();
        if (Date.now() - lastSwipeAt < 350) return;
        if (document.body.classList.contains('capture-mode') || document.body.classList.contains('studio-embed')) return;
        prev();
      });
      if (tapNext) tapNext.addEventListener('click', (e) => {
        e.stopPropagation();
        if (Date.now() - lastSwipeAt < 350) return;
        if (document.body.classList.contains('capture-mode') || document.body.classList.contains('studio-embed')) return;
        next();
      });

      document.addEventListener('touchstart', (e) => {
        if (document.body.classList.contains('capture-mode') || document.body.classList.contains('studio-embed')) return;
        if (e.target && e.target.closest && e.target.closest('button, a, input, textarea, [contenteditable="true"], .deck-controls')) return;
        if (!e.touches || e.touches.length !== 1) {
          touchTracking = false;
          return;
        }
        touchStartX = e.touches[0].clientX;
        touchStartY = e.touches[0].clientY;
        touchTracking = true;
      }, { passive: true });
      document.addEventListener('touchend', (e) => {
        if (!touchTracking) return;
        touchTracking = false;
        if (document.body.classList.contains('capture-mode') || document.body.classList.contains('studio-embed')) return;
        if (!e.changedTouches || e.changedTouches.length !== 1) return;
        const dx = e.changedTouches[0].clientX - touchStartX;
        const dy = e.changedTouches[0].clientY - touchStartY;
        if (Math.abs(dx) >= 48 && Math.abs(dx) > Math.abs(dy) * 1.2) {
          lastSwipeAt = Date.now();
          if (dx < 0) next();
          else prev();
        }
      }, { passive: true });

      if (WHEEL_NAV) {
        let lastWheelAt = -Infinity;
        let wheelDistance = 0;
        let wheelHandled = false;
        window.addEventListener('wheel', (e) => {
          if (e.ctrlKey || e.metaKey || e.shiftKey || Math.abs(e.deltaY) <= Math.abs(e.deltaX)) return;
          if (document.body.classList.contains('capture-mode') || document.body.classList.contains('studio-embed')) return;
          for (let node = e.target; node instanceof Element && node !== document.body; node = node.parentElement) {
            if (node.matches('input, textarea, select, [contenteditable="true"]')) return;
            if (node.scrollHeight > node.clientHeight + 1 && /^(auto|scroll)$/.test(getComputedStyle(node).overflowY)) return;
          }
          const now = performance.now();
          if (now - lastWheelAt > 240) {
            wheelDistance = 0;
            wheelHandled = false;
          }
          lastWheelAt = now;
          if (wheelHandled) return;
          const factor = e.deltaMode === 1 ? 16 : e.deltaMode === 2 ? window.innerHeight : 1;
          wheelDistance += e.deltaY * factor;
          if (Math.abs(wheelDistance) < 48) return;
          wheelHandled = true;
          if (wheelDistance > 0) next();
          else prev();
        }, { passive: true });
      }

      document.addEventListener('keydown', (e) => {
        if (document.body.classList.contains('capture-mode') || document.body.classList.contains('studio-embed')) return;
        if (e.isComposing || e.ctrlKey || e.metaKey || e.altKey) return;
        const tag = (e.target && e.target.tagName || '').toLowerCase();
        if (tag === 'input' || tag === 'textarea' || tag === 'select' || (e.target && e.target.isContentEditable)) return;
        if (e.key === 'ArrowRight' || e.key === 'ArrowDown' || e.key === 'PageDown' || e.key === ' ') {
          e.preventDefault();
          next();
        } else if (e.key === 'ArrowLeft' || e.key === 'ArrowUp' || e.key === 'PageUp') {
          e.preventDefault();
          prev();
        } else if (e.key === 'Home') {
          e.preventDefault();
          goTo(0, { direction: -1 });
        } else if (e.key === 'End') {
          e.preventDefault();
          goTo(total - 1, { direction: 1 });
        } else if (e.key === 'g' || e.key === 'G') {
          document.body.classList.toggle('yf-review-grayscale');
        } else if (e.key === 'r' || e.key === 'R') {
          document.body.classList.toggle('yf-review-grid');
        } else if (e.key === 'm' || e.key === 'M') {
          document.body.classList.toggle('yf-review-motion');
          if (typeof updateStageOverlays === 'function') updateStageOverlays(false);
        } else if (e.key === 's' || e.key === 'S') {
          document.body.classList.toggle('yf-presenter-open');
          if (typeof updateStageOverlays === 'function') updateStageOverlays(false);
        } else if (e.key === 'c' || e.key === 'C') {
          if (typeof toggleAnnotateMode === 'function') toggleAnnotateMode();
        } else if (e.key === 'e' || e.key === 'E') {
          if (typeof toggleEditMode === 'function') toggleEditMode();
        } else if (e.key === 'b' || e.key === 'B') {
          if (typeof toggleScreenBlank === 'function') toggleScreenBlank('black');
        } else if (e.key === 'w' || e.key === 'W') {
          if (typeof toggleScreenBlank === 'function') toggleScreenBlank('white');
        } else if (e.key === 'l' || e.key === 'L') {
          if (typeof toggleLaserMode === 'function') toggleLaserMode();
        } else if (e.key === 'Escape') {
          if (document.body.classList.contains('yf-blank-black') || document.body.classList.contains('yf-blank-white')) {
            if (typeof toggleScreenBlank === 'function') toggleScreenBlank(null);
          } else if (document.body.classList.contains('yf-annot-open')) {
            if (typeof toggleAnnotateMode === 'function') toggleAnnotateMode(false);
          } else if (document.body.classList.contains('yf-edit-open')) {
            if (typeof toggleEditMode === 'function') toggleEditMode(false);
          } else if (typeof toggleOverviewModal === 'function') {
            toggleOverviewModal();
          }
        } else if (/^[1-9]$/.test(e.key)) {
          const n = parseInt(e.key, 10) - 1;
          if (n < total) goTo(n);
        }
      });

      // v3.0 双屏演讲台（BroadcastChannel + localStorage 回退，按稿件隔离且杜绝回环广播）与审阅浮层（纯 textContent 零 XSS）
      const gridOverlay = document.createElement('div');
      gridOverlay.className = 'yf-grid-overlay';
      if (stage) stage.appendChild(gridOverlay);
      const motionBadge = document.createElement('div');
      motionBadge.className = 'yf-motion-badge';
      document.body.appendChild(motionBadge);
      const presenterDrawer = document.createElement('aside');
      presenterDrawer.className = 'yf-presenter-drawer';
      const pHead = document.createElement('h4');
      const pTitle = document.createElement('span');
      const pTimer = document.createElement('span');
      pHead.appendChild(pTitle);
      pHead.appendChild(pTimer);
      const pBar = document.createElement('div');
      pBar.className = 'yf-p-bar';
      const pBarFill = document.createElement('i');
      pBar.appendChild(pBarFill);
      const pNext = document.createElement('div');
      pNext.className = 'yf-p-next';
      const pNotes = document.createElement('div');
      pNotes.className = 'yf-p-notes';
      presenterDrawer.appendChild(pHead);
      presenterDrawer.appendChild(pBar);
      presenterDrawer.appendChild(pNext);
      presenterDrawer.appendChild(pNotes);
      document.body.appendChild(presenterDrawer);

      let stageMetaSlides = [];
      try {
        const metaEl = document.getElementById('yf-stage-meta');
        if (metaEl && metaEl.textContent) {
          const parsed = JSON.parse(metaEl.textContent);
          if (parsed && Array.isArray(parsed.slides)) stageMetaSlides = parsed.slides;
        }
      } catch (_e) {}

      const isIsolatedStageMode = () => (
        document.body.classList.contains('capture-mode') || document.body.classList.contains('studio-embed')
      );
      const stageInstanceId = 'yf-' + Math.random().toString(36).slice(2, 10) + '-' + Date.now().toString(36);
      const stageDeckScope = (function () {
        const raw = String((window.location && window.location.pathname) || 'deck') + '::' + String(document.title || '');
        let h = 2166136261;
        for (let i = 0; i < raw.length; i++) {
          h ^= raw.charCodeAt(i);
          h = Math.imul(h, 16777619);
        }
        return (h >>> 0).toString(16);
      })();
      const stageSyncKey = 'yf-ppt-stage-sync-' + stageDeckScope;
      let stageChannel = null;
      let isSyncTransition = false;
      const applyRemoteStageGo = (data) => {
        if (isIsolatedStageMode()) return;
        if (!data || data.type !== 'go' || data.sender === stageInstanceId || data.deck !== stageDeckScope) return;
        if (typeof data.index !== 'number' || !Number.isFinite(data.index)) return;
        const target = Math.max(0, Math.min(total - 1, Math.trunc(data.index)));
        if (target === currentIndex) return;
        isSyncTransition = true;
        try {
          goTo(target, { instant: false });
        } finally {
          isSyncTransition = false;
        }
      };
      if (!isIsolatedStageMode()) {
        try {
          if (typeof BroadcastChannel === 'function') {
            stageChannel = new BroadcastChannel('yf-ppt-stage-' + stageDeckScope);
            stageChannel.onmessage = (ev) => applyRemoteStageGo(ev && ev.data);
          }
        } catch (_e) {}
        window.addEventListener('storage', (ev) => {
          if (ev.key !== stageSyncKey || !ev.newValue) return;
          try {
            applyRemoteStageGo(JSON.parse(ev.newValue));
          } catch (_e) {}
        });
      }

      function getSlideId(index) {
        const el = slides[index];
        return (el && el.getAttribute('data-slide-id')) || `slide-${String(index + 1).padStart(2, '0')}`;
      }

      function getStageMetaForIndex(index) {
        const sid = getSlideId(index);
        const byId = stageMetaSlides.find((item) => item && item.slide_id === sid);
        return byId || stageMetaSlides[index] || {};
      }

      let slideEnteredAt = Date.now();
      function updateStageOverlays(shouldBroadcast) {
        const curSlide = slides[currentIndex];
        const info = getStageMetaForIndex(currentIndex);
        const nextInfo = currentIndex + 1 < total ? getStageMetaForIndex(currentIndex + 1) : null;
        const trans = (curSlide && curSlide.getAttribute('data-transition')) || 'auto';
        const morphs = curSlide ? Array.from(curSlide.querySelectorAll('[data-morph-id]')).map((n) => n.getAttribute('data-morph-id')).filter(Boolean) : [];
        const layers = Array.isArray(info.motion_summary) ? info.motion_summary.join(', ') : '';
        motionBadge.textContent = `P${currentIndex + 1}/${total} · trans=${trans}${layers ? ' · ' + layers : ''}${morphs.length ? ' · morph[' + morphs.slice(0, 4).join(',') + ']' : ''}`;

        pTitle.textContent = `演讲者视图 · P${currentIndex + 1}/${total} ${info.title || ''}`.trim();
        pNext.textContent = nextInfo ? `下一页：P${currentIndex + 2} ${nextInfo.title || ''}` : '下一页：已是末页';
        const parts = [];
        if (info.notes) parts.push(String(info.notes));
        if (info.cue) parts.push(`【提示】${info.cue}`);
        if (Array.isArray(info.qa) && info.qa.length) parts.push('【Q&A】\n' + info.qa.map((q) => '- ' + q).join('\n'));
        pNotes.textContent = parts.length ? parts.join('\n\n') : '（本页暂无结构化讲稿，快捷键 S 演讲台 / G 灰度 / R 网格 / M 动效 / C 批注 / E 直改 / Esc 宫格 / B黑 W白 / L激光笔）';
        if (typeof renderReviewNotes === 'function') renderReviewNotes();
        if (typeof syncEditableSlide === 'function') syncEditableSlide();

        if (shouldBroadcast && !isSyncTransition && !isIsolatedStageMode()) {
          const payload = { type: 'go', index: currentIndex, sender: stageInstanceId, deck: stageDeckScope, ts: Date.now() };
          try {
            if (stageChannel) stageChannel.postMessage(payload);
            localStorage.setItem(stageSyncKey, JSON.stringify(payload));
          } catch (_e) {}
        }
      }

      const _origApplyChrome = applySlideChrome;
      applySlideChrome = function(active, clamped) {
        _origApplyChrome(active, clamped);
        slideEnteredAt = Date.now();
        updateStageOverlays(!isSyncTransition);
      };
      setInterval(() => {
        if (!document.body.classList.contains('yf-presenter-open')) return;
        const info = stageMetaSlides[currentIndex] || {};
        const budget = Number(info.duration_sec) > 0 ? Number(info.duration_sec) : 60;
        const elapsed = Math.floor((Date.now() - slideEnteredAt) / 1000);
        pTimer.textContent = `${elapsed}s / ${budget}s`;
        pBarFill.style.width = `${Math.min(100, Math.round((elapsed / budget) * 100))}%`;
      }, 1000);

      // v4.0 C 键交互框选批注 → 导出 review-notes.json 驱动 --only-slides 局部重编（纯 DOM textContent 零 XSS）
      const annotStorageKey = 'yf-ppt-review-notes-' + stageDeckScope;
      let reviewNotes = [];
      let pendingBboxPct = null;
      let dragOrigin = null;

      try {
        const savedRaw = localStorage.getItem(annotStorageKey);
        if (savedRaw) {
          const parsedNotes = JSON.parse(savedRaw);
          if (Array.isArray(parsedNotes)) reviewNotes = parsedNotes;
        }
      } catch (_e) {}

      const annotLayer = document.createElement('div');
      annotLayer.id = 'yf-annot-layer';
      annotLayer.className = 'yf-annot-layer';
      const annotDraft = document.createElement('div');
      annotDraft.id = 'yf-annot-draft';
      annotDraft.className = 'yf-annot-draft';
      annotLayer.appendChild(annotDraft);
      if (stage) stage.appendChild(annotLayer);

      const annotBar = document.createElement('div');
      annotBar.id = 'yf-annot-bar';
      annotBar.className = 'yf-annot-bar';
      const annotStatus = document.createElement('span');
      annotStatus.id = 'yf-annot-status';
      annotStatus.textContent = '批注模式(C) · 拖拽框选坏区 · 0 条';
      const btnCopyJson = document.createElement('button');
      btnCopyJson.id = 'yf-annot-copy';
      btnCopyJson.type = 'button';
      btnCopyJson.textContent = '复制 JSON';
      const btnExportJson = document.createElement('button');
      btnExportJson.id = 'yf-annot-export';
      btnExportJson.type = 'button';
      btnExportJson.textContent = '导出 review-notes.json';
      const btnCopyCmd = document.createElement('button');
      btnCopyCmd.id = 'yf-annot-cmd';
      btnCopyCmd.type = 'button';
      btnCopyCmd.textContent = '复制重编命令';
      const btnClearPage = document.createElement('button');
      btnClearPage.id = 'yf-annot-clear-page';
      btnClearPage.type = 'button';
      btnClearPage.textContent = '清空本页';
      const btnCloseAnnot = document.createElement('button');
      btnCloseAnnot.id = 'yf-annot-close';
      btnCloseAnnot.type = 'button';
      btnCloseAnnot.textContent = '退出';
      annotBar.append(annotStatus, btnCopyJson, btnExportJson, btnCopyCmd, btnClearPage, btnCloseAnnot);
      document.body.appendChild(annotBar);

      const annotPop = document.createElement('div');
      annotPop.id = 'yf-annot-popover';
      annotPop.className = 'yf-annot-popover';
      const annotPopTitle = document.createElement('div');
      annotPopTitle.id = 'yf-annot-pop-title';
      const annotInput = document.createElement('textarea');
      annotInput.id = 'yf-annot-input';
      annotInput.placeholder = '输入修改意见（如：标题偏低、图例微撞、换高对比底色）';
      const annotPopActions = document.createElement('div');
      annotPopActions.className = 'yf-annot-pop-actions';
      const btnAnnotCancel = document.createElement('button');
      btnAnnotCancel.id = 'yf-annot-cancel';
      btnAnnotCancel.type = 'button';
      btnAnnotCancel.textContent = '取消';
      const btnAnnotSave = document.createElement('button');
      btnAnnotSave.id = 'yf-annot-save';
      btnAnnotSave.type = 'button';
      btnAnnotSave.textContent = '保存批注';
      annotPopActions.append(btnAnnotCancel, btnAnnotSave);
      annotPop.append(annotPopTitle, annotInput, annotPopActions);
      document.body.appendChild(annotPop);

      function persistReviewNotes() {
        try {
          localStorage.setItem(annotStorageKey, JSON.stringify(reviewNotes));
        } catch (_e) {}
      }

      function buildReviewNotesPayload() {
        const pageSet = Array.from(new Set(reviewNotes.map((n) => Number(n.page)).filter((p) => Number.isFinite(p) && p >= 1))).sort((a, b) => a - b);
        return {
          schema: 'yf-review-notes/v1',
          title: String(document.title || ''),
          canvas: [CANVAS_W, CANVAS_H],
          target_slides: pageSet,
          only_slides_arg: pageSet.join(','),
          notes: reviewNotes.map((n) => ({
            id: String(n.id),
            slide_id: String(n.slide_id || getSlideId(Math.max(0, Number(n.page || 1) - 1))),
            page: Number(n.page),
            bbox_pct: Array.isArray(n.bbox_pct) ? n.bbox_pct.slice(0, 4) : [0, 0, 0, 0],
            comment: String(n.comment || ''),
            created_at: String(n.created_at || ''),
          })),
        };
      }

      function closeAnnotPopover() {
        pendingBboxPct = null;
        annotPop.classList.remove('is-open');
        annotDraft.style.display = 'none';
        annotInput.value = '';
      }

      function renderReviewNotes() {
        const curPage = currentIndex + 1;
        const curSid = getSlideId(currentIndex);
        annotLayer.querySelectorAll('.yf-annot-box').forEach((n) => n.remove());
        const pageNotes = reviewNotes.filter((n) => (n.slide_id ? n.slide_id === curSid : Number(n.page) === curPage));
        pageNotes.forEach((note, idx) => {
          const [bx, by, bw, bh] = note.bbox_pct || [0, 0, 10, 10];
          const box = document.createElement('div');
          box.className = 'yf-annot-box';
          box.setAttribute('data-note-id', String(note.id));
          box.style.left = `${bx}%`;
          box.style.top = `${by}%`;
          box.style.width = `${bw}%`;
          box.style.height = `${bh}%`;
          const tag = document.createElement('div');
          tag.className = 'yf-annot-tag';
          const lbl = document.createElement('span');
          lbl.textContent = `#${idx + 1} ${note.comment}`;
          const del = document.createElement('button');
          del.type = 'button';
          del.className = 'yf-annot-del';
          del.textContent = '×';
          del.setAttribute('aria-label', '删除批注');
          del.addEventListener('click', (ev) => {
            ev.stopPropagation();
            reviewNotes = reviewNotes.filter((item) => item.id !== note.id);
            persistReviewNotes();
            renderReviewNotes();
          });
          tag.append(lbl, del);
          box.appendChild(tag);
          annotLayer.appendChild(box);
        });
        const payload = buildReviewNotesPayload();
        const suffix = payload.only_slides_arg ? ` · 目标页 ${payload.only_slides_arg}` : '';
        annotStatus.textContent = `批注模式(C) · P${curPage} (${pageNotes.length}/${reviewNotes.length} 条${suffix})`;
      }

      function toggleAnnotateMode(force) {
        if (isIsolatedStageMode()) return false;
        const nextOpen = typeof force === 'boolean' ? force : !document.body.classList.contains('yf-annot-open');
        document.body.classList.toggle('yf-annot-open', nextOpen);
        if (!nextOpen) closeAnnotPopover();
        renderReviewNotes();
        return nextOpen;
      }

      function clientToStagePct(clientX, clientY) {
        const sr = stage.getBoundingClientRect();
        const w = Math.max(1, sr.width);
        const h = Math.max(1, sr.height);
        const x = Math.max(0, Math.min(100, ((clientX - sr.left) / w) * 100));
        const y = Math.max(0, Math.min(100, ((clientY - sr.top) / h) * 100));
        return { x, y };
      }

      annotLayer.addEventListener('pointerdown', (e) => {
        if (!document.body.classList.contains('yf-annot-open')) return;
        if (e.target !== annotLayer) return;
        e.preventDefault();
        closeAnnotPopover();
        dragOrigin = clientToStagePct(e.clientX, e.clientY);
        annotDraft.style.display = 'block';
        annotDraft.style.left = `${dragOrigin.x}%`;
        annotDraft.style.top = `${dragOrigin.y}%`;
        annotDraft.style.width = '0%';
        annotDraft.style.height = '0%';
      });

      window.addEventListener('pointermove', (e) => {
        if (!dragOrigin) return;
        const pt = clientToStagePct(e.clientX, e.clientY);
        const lx = Math.min(dragOrigin.x, pt.x);
        const ly = Math.min(dragOrigin.y, pt.y);
        const lw = Math.abs(pt.x - dragOrigin.x);
        const lh = Math.abs(pt.y - dragOrigin.y);
        annotDraft.style.left = `${lx}%`;
        annotDraft.style.top = `${ly}%`;
        annotDraft.style.width = `${lw}%`;
        annotDraft.style.height = `${lh}%`;
      });

      window.addEventListener('pointerup', (e) => {
        if (!dragOrigin) return;
        const pt = clientToStagePct(e.clientX, e.clientY);
        const lx = Math.min(dragOrigin.x, pt.x);
        const ly = Math.min(dragOrigin.y, pt.y);
        const lw = Math.max(1.2, Math.abs(pt.x - dragOrigin.x));
        const lh = Math.max(1.2, Math.abs(pt.y - dragOrigin.y));
        dragOrigin = null;
        pendingBboxPct = [
          Number(lx.toFixed(1)),
          Number(ly.toFixed(1)),
          Number(Math.min(100 - lx, lw).toFixed(1)),
          Number(Math.min(100 - ly, lh).toFixed(1)),
        ];
        annotPopTitle.textContent = `P${currentIndex + 1} · 区域 [${pendingBboxPct.join(', ')}]%`;
        const popLeft = Math.max(16, Math.min(window.innerWidth - 330, e.clientX + 12));
        const popTop = Math.max(64, Math.min(window.innerHeight - 210, e.clientY + 12));
        annotPop.style.left = `${popLeft}px`;
        annotPop.style.top = `${popTop}px`;
        annotPop.classList.add('is-open');
        annotInput.focus();
      });

      btnAnnotSave.addEventListener('click', () => {
        if (!pendingBboxPct) return;
        const text = String(annotInput.value || '').trim();
        if (!text) {
          annotInput.focus();
          return;
        }
        reviewNotes.push({
          id: 'n-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 5),
          slide_id: getSlideId(currentIndex),
          page: currentIndex + 1,
          bbox_pct: pendingBboxPct.slice(),
          comment: text,
          created_at: new Date().toISOString(),
        });
        persistReviewNotes();
        closeAnnotPopover();
        renderReviewNotes();
      });
      btnAnnotCancel.addEventListener('click', closeAnnotPopover);
      btnCloseAnnot.addEventListener('click', () => toggleAnnotateMode(false));
      btnClearPage.addEventListener('click', () => {
        const curPage = currentIndex + 1;
        reviewNotes = reviewNotes.filter((n) => Number(n.page) !== curPage);
        persistReviewNotes();
        renderReviewNotes();
      });
      btnCopyJson.addEventListener('click', () => {
        const raw = JSON.stringify(buildReviewNotesPayload(), null, 2);
        if (navigator.clipboard && navigator.clipboard.writeText) {
          navigator.clipboard.writeText(raw).then(() => {
            btnCopyJson.textContent = '已复制';
            setTimeout(() => { btnCopyJson.textContent = '复制 JSON'; }, 1400);
          }).catch(() => {});
        }
      });
      btnCopyCmd.addEventListener('click', () => {
        const p = buildReviewNotesPayload();
        const cmd = p.only_slides_arg
          ? `python scripts/build.py first-draft <项目目录> --review-notes review-notes.json`
          : '（请先框选至少 1 处批注）';
        if (navigator.clipboard && navigator.clipboard.writeText) {
          navigator.clipboard.writeText(cmd).then(() => {
            btnCopyCmd.textContent = '已复制命令';
            setTimeout(() => { btnCopyCmd.textContent = '复制重编命令'; }, 1400);
          }).catch(() => {});
        }
      });
      btnExportJson.addEventListener('click', () => {
        const raw = JSON.stringify(buildReviewNotesPayload(), null, 2) + '\n';
        const blob = new Blob([raw], { type: 'application/json;charset=utf-8' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = 'review-notes.json';
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(() => URL.revokeObjectURL(url), 1000);
      });
      // v4.1 E 键浏览器原地直改文案 + Esc 宫格总览 + B/W 黑白屏 + L 激光笔
      const textEditMap = new Map();
      const editBar = document.createElement('div');
      editBar.id = 'yf-edit-bar';
      editBar.className = 'yf-edit-bar';
      const editStatus = document.createElement('span');
      editStatus.id = 'yf-edit-status';
      editStatus.textContent = '直改模式(E) · 双击页内文字原地修改 · 0 处变更';
      const btnEditCopy = document.createElement('button');
      btnEditCopy.id = 'yf-edit-copy';
      btnEditCopy.type = 'button';
      btnEditCopy.textContent = '复制修改清单';
      const btnEditExport = document.createElement('button');
      btnEditExport.id = 'yf-edit-export';
      btnEditExport.type = 'button';
      btnEditExport.textContent = '导出 text-edits.json';
      const btnEditClose = document.createElement('button');
      btnEditClose.id = 'yf-edit-close';
      btnEditClose.type = 'button';
      btnEditClose.textContent = '退出';
      editBar.append(editStatus, btnEditCopy, btnEditExport, btnEditClose);
      document.body.appendChild(editBar);

      function buildTextEditsPayload() {
        const edits = Array.from(textEditMap.values()).filter((e) => e.original !== e.updated);
        const pages = Array.from(new Set(edits.map((e) => e.page))).sort((a, b) => a - b);
        return {
          schema: 'yf-text-edits/v1',
          title: String(document.title || ''),
          target_slides: pages,
          only_slides_arg: pages.join(','),
          edits,
        };
      }

      function updateEditStatusBar() {
        const p = buildTextEditsPayload();
        const suffix = p.only_slides_arg ? ` · 目标页 ${p.only_slides_arg}` : '';
        editStatus.textContent = `直改模式(E) · 已改 ${p.edits.length} 处${suffix}`;
      }

      function collectLeafTextNodes(slideEl) {
        if (!slideEl) return [];
        const nodes = [];
        const candidates = slideEl.querySelectorAll('h1,h2,h3,h4,h5,h6,p,li,div,span');
        candidates.forEach((el) => {
          if (el.closest('svg, .yf-annot-layer, .yf-grid-overlay, [data-yf-native-chart], [data-yf-advanced-chart], [data-yf-native-diagram]')) return;
          const hasChildBlock = Array.from(el.children).some((ch) => !['BR', 'SPAN', 'STRONG', 'EM', 'B', 'I'].includes(ch.tagName));
          if (hasChildBlock) return;
          const txt = (el.textContent || '').trim();
          if (!txt || txt.length > 260) return;
          if (el.parentElement && el.parentElement.getAttribute('data-yf-editable') === '1') return;
          nodes.push(el);
        });
        return nodes;
      }

      function syncEditableSlide() {
        const isOpen = document.body.classList.contains('yf-edit-open');
        slides.forEach((sl, idx) => {
          const leaves = collectLeafTextNodes(sl);
          const sid = getSlideId(idx);
          leaves.forEach((el, leafIdx) => {
            const key = `${sid}#${leafIdx}`;
            if (isOpen && idx === currentIndex) {
              if (!el.hasAttribute('data-yf-orig-text')) {
                el.setAttribute('data-yf-orig-text', (el.textContent || '').trim());
              }
              el.setAttribute('data-yf-editable', '1');
              el.setAttribute('data-yf-edit-key', key);
              el.setAttribute('contenteditable', 'true');
              if (!el._yfEditBound) {
                el._yfEditBound = true;
                el.addEventListener('input', () => {
                  const orig = el.getAttribute('data-yf-orig-text') || '';
                  const upd = (el.textContent || '').trim();
                  if (upd === orig) {
                    textEditMap.delete(key);
                  } else {
                    textEditMap.set(key, {
                      id: key,
                      slide_id: sid,
                      page: idx + 1,
                      original: orig,
                      updated: upd,
                      created_at: new Date().toISOString(),
                    });
                  }
                  updateEditStatusBar();
                });
              }
            } else {
              el.removeAttribute('contenteditable');
              el.removeAttribute('data-yf-editable');
            }
          });
        });
        updateEditStatusBar();
      }

      function toggleEditMode(force) {
        if (isIsolatedStageMode()) return false;
        const nextOpen = typeof force === 'boolean' ? force : !document.body.classList.contains('yf-edit-open');
        if (nextOpen && document.body.classList.contains('yf-annot-open')) toggleAnnotateMode(false);
        document.body.classList.toggle('yf-edit-open', nextOpen);
        syncEditableSlide();
        return nextOpen;
      }

      btnEditClose.addEventListener('click', () => toggleEditMode(false));
      btnEditCopy.addEventListener('click', () => {
        const raw = JSON.stringify(buildTextEditsPayload(), null, 2);
        if (navigator.clipboard && navigator.clipboard.writeText) {
          navigator.clipboard.writeText(raw).then(() => {
            btnEditCopy.textContent = '已复制';
            setTimeout(() => { btnEditCopy.textContent = '复制修改清单'; }, 1400);
          }).catch(() => {});
        }
      });
      btnEditExport.addEventListener('click', () => {
        const raw = JSON.stringify(buildTextEditsPayload(), null, 2) + '\n';
        const blob = new Blob([raw], { type: 'application/json;charset=utf-8' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = 'text-edits.json';
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(() => URL.revokeObjectURL(url), 1000);
      });

      // Esc 宫格总览跳页
      const overviewModal = document.createElement('div');
      overviewModal.id = 'yf-overview-modal';
      overviewModal.className = 'yf-overview-modal';
      const ovHead = document.createElement('div');
      ovHead.className = 'yf-overview-head';
      const ovLabel = document.createElement('span');
      ovLabel.textContent = '全稿宫格总览（点击跳页 · Esc 退出）';
      const ovClose = document.createElement('button');
      ovClose.type = 'button';
      ovClose.textContent = '关闭';
      ovClose.style.cssText = 'border:1px solid rgba(255,255,255,0.22);background:rgba(255,255,255,0.08);color:#F4EFE6;padding:6px 14px;border-radius:8px;cursor:pointer;';
      ovClose.addEventListener('click', () => toggleOverviewModal(false));
      ovHead.append(ovLabel, ovClose);
      const ovGrid = document.createElement('div');
      ovGrid.className = 'yf-overview-grid';
      overviewModal.append(ovHead, ovGrid);
      document.body.appendChild(overviewModal);

      function renderOverviewGrid() {
        ovGrid.textContent = '';
        slides.forEach((sl, idx) => {
          const info = getStageMetaForIndex(idx);
          const heading = sl.querySelector('h1,h2,h3');
          const titleTxt = info.title || (heading && heading.textContent ? heading.textContent.trim() : `第 ${idx + 1} 页`);
          const card = document.createElement('button');
          card.type = 'button';
          card.className = 'yf-overview-card' + (idx === currentIndex ? ' is-current' : '');
          const num = document.createElement('span');
          num.className = 'yf-overview-num';
          num.textContent = `P${String(idx + 1).padStart(2, '0')} / ${String(total).padStart(2, '0')} · ${getSlideId(idx)}`;
          const tit = document.createElement('span');
          tit.className = 'yf-overview-title';
          tit.textContent = titleTxt.slice(0, 60);
          card.append(num, tit);
          card.addEventListener('click', () => {
            toggleOverviewModal(false);
            goTo(idx, { instant: false });
          });
          ovGrid.appendChild(card);
        });
      }

      function toggleOverviewModal(force) {
        if (isIsolatedStageMode()) return false;
        const nextOpen = typeof force === 'boolean' ? force : !document.body.classList.contains('yf-overview-open');
        if (nextOpen) renderOverviewGrid();
        document.body.classList.toggle('yf-overview-open', nextOpen);
        return nextOpen;
      }

      // B / W 黑白屏遮幕
      const blankCurtain = document.createElement('div');
      blankCurtain.id = 'yf-screen-blank';
      blankCurtain.className = 'yf-screen-blank';
      blankCurtain.textContent = '暂停放映（按 B / W / Esc 恢复）';
      blankCurtain.addEventListener('click', () => toggleScreenBlank(null));
      document.body.appendChild(blankCurtain);

      function toggleScreenBlank(mode) {
        if (isIsolatedStageMode()) return null;
        if (!mode) {
          document.body.classList.remove('yf-blank-black', 'yf-blank-white');
          return null;
        }
        const cls = mode === 'white' ? 'yf-blank-white' : 'yf-blank-black';
        const other = mode === 'white' ? 'yf-blank-black' : 'yf-blank-white';
        document.body.classList.remove(other);
        const nowOn = document.body.classList.toggle(cls);
        return nowOn ? mode : null;
      }

      // L 键红点激光笔
      const laserDot = document.createElement('div');
      laserDot.id = 'yf-laser-dot';
      laserDot.className = 'yf-laser-dot';
      document.body.appendChild(laserDot);

      window.addEventListener('pointermove', (e) => {
        if (!document.body.classList.contains('yf-laser-open')) return;
        laserDot.style.left = `${e.clientX}px`;
        laserDot.style.top = `${e.clientY}px`;
      });

      function toggleLaserMode(force) {
        if (isIsolatedStageMode()) return false;
        const nextOpen = typeof force === 'boolean' ? force : !document.body.classList.contains('yf-laser-open');
        document.body.classList.toggle('yf-laser-open', nextOpen);
        return nextOpen;
      }

      // v4.6.0 Apple/Linear 级高克制微交互引擎（blur-reveal / odometer / spotlight / monochrome 3D orb）
      function parseOdometerTarget(raw) {
        const txt = String(raw || '').trim();
        const m = txt.match(/^([^0-9+-]*?)([+-]?\d[\d,]*(?:\.\d+)?)(.*)$/);
        if (!m) return null;
        const numStr = m[2];
        const clean = numStr.replace(/,/g, '');
        const val = Number(clean);
        if (!Number.isFinite(val)) return null;
        const dotIdx = clean.indexOf('.');
        const decimals = dotIdx >= 0 ? clean.length - dotIdx - 1 : 0;
        const hasComma = numStr.includes(',');
        const hasPlus = numStr.startsWith('+');
        return { raw: txt, prefix: m[1], value: val, decimals, hasComma, hasPlus, suffix: m[3] };
      }

      function formatOdometerValue(spec, cur) {
        const fixed = Math.abs(cur).toFixed(spec.decimals);
        const parts = fixed.split('.');
        if (spec.hasComma) {
          parts[0] = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',');
        }
        const sign = cur < 0 ? '-' : (spec.hasPlus && cur > 0 ? '+' : '');
        const joined = parts.length > 1 ? `${parts[0]}.${parts[1]}` : parts[0];
        return `${spec.prefix}${sign}${joined}${spec.suffix}`;
      }

      function renderMonochromeOrbCanvas(canvas, phase, isLight) {
        if (!canvas || typeof canvas.getContext !== 'function') return;
        const w = canvas.width || canvas.clientWidth || 420;
        const h = canvas.height || canvas.clientHeight || 420;
        if (canvas.width !== w) canvas.width = w;
        if (canvas.height !== h) canvas.height = h;
        const ctx = canvas.getContext('2d');
        if (!ctx) return;
        ctx.clearRect(0, 0, w, h);
        const cx = w * 0.5;
        const cy = h * 0.5;
        const rad = Math.min(w, h) * 0.38;
        const n = 220;
        const ga = Math.PI * (3 - Math.sqrt(5));
        const cosY = Math.cos(phase);
        const sinY = Math.sin(phase);
        const cosX = Math.cos(0.42);
        const sinX = Math.sin(0.42);
        const pts = [];
        for (let i = 0; i < n; i++) {
          const y0 = 1 - (i / (n - 1)) * 2;
          const rs = Math.sqrt(Math.max(0, 1 - y0 * y0));
          const th = ga * i;
          const x0 = Math.cos(th) * rs;
          const z0 = Math.sin(th) * rs;
          const x1 = x0 * cosY + z0 * sinY;
          const z1 = -x0 * sinY + z0 * cosY;
          const y2 = y0 * cosX - z1 * sinX;
          const z2 = y0 * sinX + z1 * cosX;
          const p = 2.6 / (2.6 - z2 * 0.85);
          const depth = Math.max(0, Math.min(1, (z2 + 1.1) / 2.2));
          pts.push([depth, cx + x1 * rad * p, cy + y2 * rad * p]);
        }
        pts.sort((a, b) => a[0] - b[0]);
        const rgb = isLight ? '26,27,30' : '242,243,245';
        for (let i = 0; i < pts.length; i++) {
          const d = pts[i][0];
          const rDot = 1.2 + Math.pow(d, 1.55) * 3.8;
          const alpha = 0.10 + Math.pow(d, 1.65) * 0.82;
          ctx.fillStyle = `rgba(${rgb},${alpha.toFixed(3)})`;
          ctx.beginPath();
          ctx.arc(pts[i][1], pts[i][2], rDot, 0, Math.PI * 2);
          ctx.fill();
        }
      }

      function activateSlideKineticFx(slideEl, opts) {
        stopAllOrbLoops();
        if (!slideEl) return;
        const instant = Boolean(opts && opts.instant) || isMotionDisabled() || document.body.classList.contains('capture-mode');
        const isLight = (slideEl.getAttribute('data-polarity') || document.body.getAttribute('data-polarity')) === 'light';

        // 1. blur-reveal 与 pixel-reveal
        const reveals = slideEl.querySelectorAll('[data-yf-fx="blur-reveal"], [data-yf-fx="pixel-reveal"]');
        reveals.forEach((el, idx) => {
          const dAttr = el.getAttribute('data-yf-fx-delay');
          if (dAttr !== null) {
            el.style.setProperty('--yf-fx-delay', /^\d+$/.test(dAttr.trim()) ? `${dAttr.trim()}ms` : dAttr);
          } else {
            el.style.setProperty('--yf-fx-delay', `${Math.min(idx * 75, 420)}ms`);
          }
          if (instant) {
            el.classList.add('is-fx-revealed');
          } else {
            el.classList.remove('is-fx-revealed');
            requestAnimationFrame(() => {
              requestAnimationFrame(() => el.classList.add('is-fx-revealed'));
            });
          }
        });

        // 2. odometer KPI 数字滚动计数（导出/静态态直接锁定精确终值）
        const odometers = slideEl.querySelectorAll('[data-yf-fx="odometer"]');
        odometers.forEach((el) => {
          if (!el.dataset.yfOdoTarget) {
            el.dataset.yfOdoTarget = (el.textContent || '').trim();
          }
          const spec = parseOdometerTarget(el.dataset.yfOdoTarget);
          if (!spec) return;
          if (instant) {
            el.textContent = spec.raw;
            return;
          }
          const dur = 760;
          const t0 = performance.now();
          let rafId = 0;
          const step = (now) => {
            const p = Math.min(1, (now - t0) / dur);
            const eased = p >= 1 ? 1 : 1 - Math.pow(2, -10 * p);
            el.textContent = p >= 1 ? spec.raw : formatOdometerValue(spec, spec.value * eased);
            if (p < 1) {
              rafId = requestAnimationFrame(step);
            }
          };
          addCleanup(() => {
            try { cancelAnimationFrame(rafId); } catch (_e) {}
            el.textContent = spec.raw;
          });
          rafId = requestAnimationFrame(step);
        });

        // 3. 单色 3D 思考球 Canvas
        const orbs = slideEl.querySelectorAll('canvas[data-yf-orb="monochrome"]');
        orbs.forEach((cv) => {
          if (instant) {
            renderMonochromeOrbCanvas(cv, 0.58, isLight);
            return;
          }
          const t0 = performance.now();
          const tick = (now) => {
            if (!slideEl.classList.contains('is-active')) {
              activeOrbRafs.delete(cv);
              return;
            }
            const phase = 0.58 + ((now - t0) * 0.00036);
            renderMonochromeOrbCanvas(cv, phase, isLight);
            activeOrbRafs.set(cv, requestAnimationFrame(tick));
          };
          activeOrbRafs.set(cv, requestAnimationFrame(tick));
        });
      }

      document.addEventListener('pointermove', (e) => {
        if (document.body.classList.contains('capture-mode')) return;
        const card = e.target && e.target.closest ? e.target.closest('.yf-spotlight') : null;
        if (!card) return;
        const rect = card.getBoundingClientRect();
        if (rect.width <= 0 || rect.height <= 0) return;
        card.style.setProperty('--mx', `${((e.clientX - rect.left) / rect.width * 100).toFixed(1)}%`);
        card.style.setProperty('--my', `${((e.clientY - rect.top) / rect.height * 100).toFixed(1)}%`);
      });

      updateStageOverlays(false);
      renderReviewNotes();
      if (slides[currentIndex]) {
        activateSlideKineticFx(slides[currentIndex], { instant: isMotionDisabled() });
      }

      document.addEventListener('click', (e) => {
        if (Date.now() - lastSwipeAt < 350) return;
        if (document.body.classList.contains('capture-mode') || document.body.classList.contains('studio-embed')) return;
        if (document.body.classList.contains('yf-annot-open') || document.body.classList.contains('yf-edit-open') || document.body.classList.contains('yf-overview-open')) return;
        if (e.target && e.target.closest && e.target.closest('button, a, input, textarea, [contenteditable="true"], .deck-controls, .deck-tapzones, .yf-annot-bar, .yf-annot-popover, .yf-edit-bar, .yf-overview-modal, .yf-screen-blank')) return;
        const ratio = e.clientX / Math.max(1, window.innerWidth);
        if (ratio < 0.25) prev();
        else next();
      });

      window.addEventListener('message', (e) => {
        if (window.parent && window.parent !== window && e.source !== window.parent) return;
        const msg = e && e.data;
        if (!msg || typeof msg !== 'object') return;
        if (msg.type === 'oil-deck:go') {
          let targetIdx = null;
          if (typeof msg.index === 'number' && Number.isFinite(msg.index)) {
            targetIdx = Math.trunc(msg.index);
          } else if (typeof msg.slide === 'number' && Number.isFinite(msg.slide)) {
            targetIdx = Math.trunc(msg.slide) - 1;
          }
          if (targetIdx !== null && total > 0) {
            const clampedTarget = Math.max(0, Math.min(total - 1, targetIdx));
            if (clampedTarget === currentIndex) return;
            if (clampedTarget === targetIdx) {
              lastNotifiedSlideIndex = clampedTarget;
            }
            goTo(clampedTarget, { instant: Boolean(msg.instant) });
          }
        } else if (msg.type === 'oil-deck:next') {
          next();
        } else if (msg.type === 'oil-deck:prev') {
          prev();
        }
      });

      window.deckApi = {
        version: 4,
        goTo: (n, opts) => goTo((n || 1) - 1, opts),
        next,
        prev,
        stepForward,
        stepBackward,
        hasNextStep,
        replay,
        settle: settleAll,
        getMotionPreset,
        setMotionPreset,
        toggleAnnotate: toggleAnnotateMode,
        getReviewNotes: buildReviewNotesPayload,
        clearReviewNotes: (page) => {
          reviewNotes = typeof page === 'number' ? reviewNotes.filter((n) => Number(n.page) !== page) : [];
          persistReviewNotes();
          renderReviewNotes();
        },
        toggleEdit: toggleEditMode,
        getTextEdits: buildTextEditsPayload,
        toggleOverview: toggleOverviewModal,
        toggleScreenBlank,
        toggleLaser: toggleLaserMode,
        currentSlideId: () => getSlideId(currentIndex),
        current: () => currentIndex + 1,
        count: () => total,
      };
    })();

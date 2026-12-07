// motion-lite.js — MIT License
// Copyright (c) 2026 guizang-ppt-skill contributors
//
// Minimal, dependency-free, plain-text shim for the subset of the Motion One API
// used by template.html / template-swiss.html: `animate(targets, keyframes, options)`
// and `stagger(step, {start})`, both backed by the native Web Animations API.
//
// Supported keyframe props: opacity, x, y, scale, scaleX, scaleY.
// Supported options: duration (s), delay (number | array | function), easing
// (string or [x1,y1,x2,y2] cubic-bezier array). Returns an array of Animation objects.
//
// This file is the offline, auditable fallback for the deck engine: the templates
// load it when the optional local `motion.min.js` copy cannot be loaded, so a deck
// stays fully self-contained and animated even with no network and without that file.

const toArray = targets => Array.isArray(targets) ? targets : (targets == null ? [] : [targets]);

function cssEasing(easing) {
  if (Array.isArray(easing) && easing.length === 4) return `cubic-bezier(${easing.join(',')})`;
  if (typeof easing === 'string' && easing.length) return easing;
  return 'linear';
}

function delayAt(delay, index) {
  if (typeof delay === 'function') return Number(delay(index)) || 0;
  if (Array.isArray(delay)) {
    const v = delay[Math.min(index, delay.length - 1)];
    return Number(v) || 0;
  }
  return Number(delay) || 0;
}

function buildFrames(keyframes) {
  const from = {};
  const to = {};
  const tf = { from: [], to: [] };

  if (Array.isArray(keyframes.opacity)) {
    from.opacity = keyframes.opacity[0];
    to.opacity = keyframes.opacity[1];
  }
  if (Array.isArray(keyframes.x)) {
    tf.from.push(`translateX(${keyframes.x[0]}px)`);
    tf.to.push(`translateX(${keyframes.x[1]}px)`);
  }
  if (Array.isArray(keyframes.y)) {
    tf.from.push(`translateY(${keyframes.y[0]}px)`);
    tf.to.push(`translateY(${keyframes.y[1]}px)`);
  }
  if (Array.isArray(keyframes.scale)) {
    tf.from.push(`scale(${keyframes.scale[0]})`);
    tf.to.push(`scale(${keyframes.scale[1]})`);
  }
  if (Array.isArray(keyframes.scaleX)) {
    tf.from.push(`scaleX(${keyframes.scaleX[0]})`);
    tf.to.push(`scaleX(${keyframes.scaleX[1]})`);
  }
  if (Array.isArray(keyframes.scaleY)) {
    tf.from.push(`scaleY(${keyframes.scaleY[0]})`);
    tf.to.push(`scaleY(${keyframes.scaleY[1]})`);
  }
  if (tf.from.length) {
    from.transform = tf.from.join(' ');
    to.transform = tf.to.join(' ');
  }
  return [from, to];
}

export function animate(targets, keyframes, options = {}) {
  const els = toArray(targets).filter(Boolean);
  const [from, to] = buildFrames(keyframes || {});
  const duration = Math.max(0, Number(options.duration ?? 0.5) * 1000);
  const easing = cssEasing(options.easing);

  return els.map((el, index) => {
    const anim = el.animate([from, to], {
      duration,
      delay: delayAt(options.delay, index) * 1000,
      easing,
      fill: 'both',
    });
    anim.finished.then(() => {
      // 动画结束后落到终态并卸载 WAAPI 覆盖层，与 Motion One 的默认行为一致，
      // 也保证 resetAnims()/revealStatic() 的重置语义不被残留动画干扰。
      try {
        if (from.opacity !== undefined) el.style.opacity = String(to.opacity);
        if (to.transform !== undefined) el.style.transform = to.transform;
        anim.cancel();
      } catch { /* element detached — ignore */ }
    }).catch(() => {});
    return anim;
  });
}

export function stagger(step, options = {}) {
  const start = Number(options.start ?? 0);
  const each = Number(step ?? 0);
  return index => start + index * each;
}

export default { animate, stagger };

const glassReducedMotion = matchMedia('(prefers-reduced-motion: reduce)');
let glassRenderer;

function createGlassRenderer() {
  const surface = document.createElement('canvas');
  const gl = surface.getContext('webgl2', { antialias: false, depth: false });
  if (!gl) return null;
  const vertex = `#version 300 es
    const vec2 vertices[3] = vec2[3](vec2(-1, -1), vec2(3, -1), vec2(-1, 3));
    out vec2 uv;
    void main() {
      vec2 point = vertices[gl_VertexID];
      uv = point * vec2(.5, -.5) + .5;
      gl_Position = vec4(point, 0., 1.);
    }`;
  const fragment = `#version 300 es
    precision highp float;
    in vec2 uv;
    uniform sampler2D photo;
    uniform vec4 photoRect;
    uniform vec3 panel;
    out vec4 color;
    void main() {
      vec2 halfSize = .5 * panel.xy;
      vec2 point = (uv - .5) * panel.xy;
      vec2 q = abs(point) - halfSize + panel.z;
      float rimDistance = panel.z - length(max(q, 0.)) - min(max(q.x, q.y), 0.);
      float bend = 1. - smoothstep(0., panel.z, rimDistance);
      vec2 normal = sign(point) * (max(q.x, q.y) > 0.
        ? normalize(max(q, 0.)) : (q.x > q.y ? vec2(1, 0) : vec2(0, 1)));
      vec2 sampleUV = photoRect.xy + photoRect.zw * (uv - normal * (26. * bend / panel.xy));
      vec2 frost = 2.5 * photoRect.zw / panel.xy;
      vec3 image = .4 * texture(photo, sampleUV).rgb
        + .15 * (texture(photo, sampleUV + vec2(frost.x, 0.)).rgb
               + texture(photo, sampleUV - vec2(frost.x, 0.)).rgb
               + texture(photo, sampleUV + vec2(0., frost.y)).rgb
               + texture(photo, sampleUV - vec2(0., frost.y)).rgb);
      float glint = .48 * bend * max(0., dot(normal, vec2(-.6, -.8)));
      color = vec4(mix(image, vec3(1.), glint), 1.);
    }`;

  const program = gl.createProgram();
  for (const [kind, code] of [[gl.VERTEX_SHADER, vertex], [gl.FRAGMENT_SHADER, fragment]]) {
    const shader = gl.createShader(kind);
    gl.shaderSource(shader, code);
    gl.compileShader(shader);
    if (!gl.getShaderParameter(shader, gl.COMPILE_STATUS)) return null;
    gl.attachShader(program, shader);
    gl.deleteShader(shader);
  }
  gl.linkProgram(program);
  if (!gl.getProgramParameter(program, gl.LINK_STATUS)) return null;
  gl.useProgram(program);
  const photoRect = gl.getUniformLocation(program, 'photoRect');
  const panel = gl.getUniformLocation(program, 'panel');
  gl.bindTexture(gl.TEXTURE_2D, gl.createTexture());
  gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MIN_FILTER, gl.LINEAR);
  gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_WRAP_S, gl.CLAMP_TO_EDGE);
  gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_WRAP_T, gl.CLAMP_TO_EDGE);
  const maxTexture = gl.getParameter(gl.MAX_TEXTURE_SIZE);

  return (slide, card, photo) => {
    const width = card.clientWidth;
    const height = card.clientHeight;
    if (!width || !height || gl.isContextLost() || Math.max(photo.naturalWidth, photo.naturalHeight) > maxTexture) return;

    const slideRect = slide.getBoundingClientRect();
    const cardRect = card.getBoundingClientRect();
    const slideWidth = slide.offsetWidth;
    const slideHeight = slide.offsetHeight;
    const left = (cardRect.left - slideRect.left) * slideWidth / slideRect.width + card.clientLeft;
    const top = (cardRect.top - slideRect.top) * slideHeight / slideRect.height + card.clientTop;
    const scale = Math.max(slideWidth / photo.naturalWidth, slideHeight / photo.naturalHeight);
    const photoWidth = scale * photo.naturalWidth;
    const photoHeight = scale * photo.naturalHeight;
    const radius = parseFloat(getComputedStyle(card).borderTopLeftRadius) || 1;

    // 每张幻灯片最多绘制一次，限制画布分辨率以便在低功耗设备播放。
    const resolution = Math.min(1, 768 / Math.max(width, height));
    surface.width = Math.max(1, Math.round(width * resolution));
    surface.height = Math.max(1, Math.round(height * resolution));
    gl.viewport(0, 0, surface.width, surface.height);
    gl.texImage2D(gl.TEXTURE_2D, 0, gl.RGBA, gl.RGBA, gl.UNSIGNED_BYTE, photo);
    if (gl.getError() !== gl.NO_ERROR) return;
    gl.uniform4f(photoRect, (left + (photoWidth - slideWidth) / 2) / photoWidth,
      (top + (photoHeight - slideHeight) / 2) / photoHeight, width / photoWidth, height / photoHeight);
    gl.uniform3f(panel, width, height, Math.min(radius, width / 2, height / 2));
    gl.drawArrays(gl.TRIANGLES, 0, 3);

    const lens = document.createElement('canvas');
    lens.className = 'yf-glass-lens';
    lens.setAttribute('aria-hidden', 'true');
    lens.width = surface.width;
    lens.height = surface.height;
    const ctx = lens.getContext('2d');
    if (!ctx) return;
    ctx.drawImage(surface, 0, 0);
    card.prepend(lens);
    card.classList.add('yf-glass-refracted');
  };
}

function enhanceGlass(slide) {
  if (glassReducedMotion.matches) return;
  const photo = slide.querySelector(':scope > img[data-yf-glass-backdrop]');
  const card = slide.querySelector('[data-yf-glass="clear"]');
  if (!photo || !card || card.classList.contains('yf-glass-refracted')) return;
  photo.decode().then(() => {
    if (glassReducedMotion.matches || !slide.classList.contains('is-active')
        || card.classList.contains('yf-glass-refracted')) return;
    if (glassRenderer === undefined) glassRenderer = createGlassRenderer();
    if (glassRenderer) glassRenderer(slide, card, photo);
  }).catch(() => {}); // 照片或渲染器不可用时，由 CSS 显示回退材质。
}

glassReducedMotion.addEventListener('change', () => {
  const active = stage.querySelector('.slide.is-active');
  if (active) enhanceGlass(active);
});

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The slide transitions PowerPoint draws in 3-D, drawn with WebGL from
 * pictures of the two slides (Transitions > Exciting / Dynamic Content:
 * Vortex, Switch, Flip, Ripple, Honeycomb, Glitter-less Prism, Doors, Window,
 * Ferris Wheel, Gallery; and Dissolve / Random Bars, which are per-pixel).
 * The CSS show draws flat stand-ins for these; this draws them as PowerPoint
 * does: the slide as a surface turned, split, shattered or rippled in
 * perspective.
 *
 * One program draws textured quads (any number, each with its own corners in
 * 3-D and its own opacity) under a perspective camera; a second, full-slide
 * one, draws the per-pixel effects. `drawGlTransition` draws one frame of
 * `kind` at `progress`; the caller owns time.
 */

export const GL_TRANSITION_KINDS = [
  "vortex",
  "switch",
  "flip",
  "ripple",
  "honeycomb",
  "prism",
  "doors",
  "window",
  "ferris-wheel",
  "gallery",
  "dissolve",
  "random-bars",
  "page-curl",
] as const;
export type GlTransitionKind = (typeof GL_TRANSITION_KINDS)[number];

export function isGlTransitionKind(value: unknown): value is GlTransitionKind {
  return typeof value === "string" && (GL_TRANSITION_KINDS as readonly string[]).includes(value);
}

type Vec3 = [number, number, number];
type Quad = {
  /** Corners: top-left, top-right, bottom-right, bottom-left, in slide units (x right, y down, z towards the eye). */
  corners: [Vec3, Vec3, Vec3, Vec3];
  /** Texture rectangle [u0, v0, u1, v1]. */
  uv: [number, number, number, number];
  texture: "from" | "to";
  alpha: number;
  /** Light on the quad (1: as drawn; less: shaded), a curled page's turn away from the light. */
  shade?: number;
};

export type GlTransitionRenderer = {
  draw(kind: GlTransitionKind, direction: string | null, progress: number): void;
  dispose(): void;
};

const QUAD_VERTEX = `
attribute vec3 aPosition;
attribute vec2 aUv;
attribute float aAlpha;
attribute float aShade;
uniform vec2 uAspect;
varying vec2 vUv;
varying float vAlpha;
varying float vShade;
void main() {
  // Slide units: x in [-aspect, aspect], y in [-1, 1]; a camera 3.2 units away.
  float distance = 3.2;
  float depth = distance - aPosition.z;
  vec2 projected = aPosition.xy * distance / depth;
  gl_Position = vec4(projected.x / uAspect.x, -projected.y, 0.0, 1.0) * vec4(1.0, 1.0, 1.0, 1.0);
  gl_Position.z = clamp(-aPosition.z * 0.05, -0.99, 0.99);
  vUv = aUv;
  vAlpha = aAlpha;
  vShade = aShade;
}`;

const QUAD_FRAGMENT = `
precision mediump float;
uniform sampler2D uTexture;
varying vec2 vUv;
varying float vAlpha;
varying float vShade;
void main() {
  vec4 colour = texture2D(uTexture, vUv);
  gl_FragColor = vec4(colour.rgb * vShade, colour.a * vAlpha);
}`;

const PIXEL_VERTEX = `
attribute vec2 aPosition;
varying vec2 vUv;
void main() {
  vUv = vec2(aPosition.x * 0.5 + 0.5, 0.5 - aPosition.y * 0.5);
  gl_Position = vec4(aPosition, 0.0, 1.0);
}`;

const PIXEL_FRAGMENT = `
precision mediump float;
uniform sampler2D uFrom;
uniform sampler2D uTo;
uniform float uProgress;
uniform float uMode;
uniform float uAspect;
uniform vec2 uOrigin;
varying vec2 vUv;
float hash(vec2 p) { return fract(sin(dot(p, vec2(127.1, 311.7))) * 43758.5453); }
void main() {
  if (uMode < 0.5) {
    // Ripple: a ring spreading from the origin, the surface lensed by it.
    vec2 delta = (vUv - uOrigin) * vec2(uAspect, 1.0);
    float distance = length(delta);
    float front = uProgress * 1.6;
    float ring = exp(-pow((distance - front) * 9.0, 2.0));
    vec2 bent = vUv + normalize(delta + 1e-5) * ring * 0.035 * (1.0 - uProgress);
    float reached = smoothstep(front + 0.04, front - 0.04, distance);
    vec4 from = texture2D(uFrom, bent);
    vec4 to = texture2D(uTo, bent);
    gl_FragColor = mix(from, to, reached) + ring * 0.08;
  } else if (uMode < 1.5) {
    // Dissolve: the new slide shows through in random blocks.
    vec2 cell = floor(vUv * vec2(96.0 * uAspect, 96.0));
    float threshold = hash(cell);
    gl_FragColor = threshold < uProgress ? texture2D(uTo, vUv) : texture2D(uFrom, vUv);
  } else {
    // Random bars: lines across (uMode 2) or down (3) in random order.
    float coordinate = uMode < 2.5 ? vUv.y : vUv.x;
    float bar = floor(coordinate * 160.0);
    gl_FragColor = hash(vec2(bar, 7.0)) < uProgress ? texture2D(uTo, vUv) : texture2D(uFrom, vUv);
  }
}`;

function compile(gl: WebGLRenderingContext, vertex: string, fragment: string): WebGLProgram {
  const program = gl.createProgram()!;
  for (const [type, source] of [
    [gl.VERTEX_SHADER, vertex],
    [gl.FRAGMENT_SHADER, fragment],
  ] as const) {
    const shader = gl.createShader(type)!;
    gl.shaderSource(shader, source);
    gl.compileShader(shader);
    if (!gl.getShaderParameter(shader, gl.COMPILE_STATUS)) throw new Error(gl.getShaderInfoLog(shader) ?? "shader");
    gl.attachShader(program, shader);
  }
  gl.linkProgram(program);
  if (!gl.getProgramParameter(program, gl.LINK_STATUS)) throw new Error(gl.getProgramInfoLog(program) ?? "program");
  return program;
}

function texture(gl: WebGLRenderingContext, image: TexImageSource): WebGLTexture {
  const handle = gl.createTexture()!;
  gl.bindTexture(gl.TEXTURE_2D, handle);
  gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_WRAP_S, gl.CLAMP_TO_EDGE);
  gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_WRAP_T, gl.CLAMP_TO_EDGE);
  gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MIN_FILTER, gl.LINEAR);
  gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MAG_FILTER, gl.LINEAR);
  gl.texImage2D(gl.TEXTURE_2D, 0, gl.RGBA, gl.RGBA, gl.UNSIGNED_BYTE, image);
  return handle;
}

const ease = (t: number) => (t < 0.5 ? 4 * t * t * t : 1 - Math.pow(-2 * t + 2, 3) / 2);
const clamp01 = (t: number) => Math.min(1, Math.max(0, t));

/** A quad turned by `angle` (radians) about a vertical axis at x = `pivotX`, z = `pivotZ`. */
function turnedY(
  rect: { left: number; right: number; top: number; bottom: number },
  angle: number,
  pivotX: number,
  pivotZ = 0,
  shift: Vec3 = [0, 0, 0],
): [Vec3, Vec3, Vec3, Vec3] {
  const point = (x: number, y: number): Vec3 => {
    const dx = x - pivotX;
    const dz = 0 - pivotZ;
    return [
      pivotX + dx * Math.cos(angle) - dz * Math.sin(angle) + shift[0],
      y + shift[1],
      pivotZ + dx * Math.sin(angle) + dz * Math.cos(angle) + shift[2],
    ];
  };
  return [point(rect.left, rect.top), point(rect.right, rect.top), point(rect.right, rect.bottom), point(rect.left, rect.bottom)];
}

/** Rotate a flat quad about its own centre in the slide plane and push it towards the eye. */
function spun(rect: { left: number; right: number; top: number; bottom: number }, angle: number, shift: Vec3, scale: number): [Vec3, Vec3, Vec3, Vec3] {
  const cx = (rect.left + rect.right) / 2;
  const cy = (rect.top + rect.bottom) / 2;
  const point = (x: number, y: number): Vec3 => {
    const dx = (x - cx) * scale;
    const dy = (y - cy) * scale;
    return [cx + dx * Math.cos(angle) - dy * Math.sin(angle) + shift[0], cy + dx * Math.sin(angle) + dy * Math.cos(angle) + shift[1], shift[2]];
  };
  return [point(rect.left, rect.top), point(rect.right, rect.top), point(rect.right, rect.bottom), point(rect.left, rect.bottom)];
}

function whole(aspect: number): { left: number; right: number; top: number; bottom: number } {
  return { left: -aspect, right: aspect, top: -1, bottom: 1 };
}

function seeded(index: number): number {
  const x = Math.sin(index * 12.9898 + 78.233) * 43758.5453;
  return x - Math.floor(x);
}

/** The quads of one frame of a turning / splitting transition. */
export function glTransitionQuads(kind: GlTransitionKind, direction: string | null, progress: number, aspect: number): Quad[] {
  const t = ease(clamp01(progress));
  const full: [number, number, number, number] = [0, 0, 1, 1];
  const rightward = direction === "right";
  const sign = rightward ? -1 : 1;
  const slide = whole(aspect);
  switch (kind) {
    case "flip": {
      // The slide turns over: the old face away, the new one round from behind.
      const angle = sign * t * Math.PI;
      const lift = Math.sin(t * Math.PI) * 0.6;
      if (t < 0.5) return [{ corners: turnedY(slide, angle, 0, 0, [0, 0, -lift]), uv: full, texture: "from", alpha: 1 }];
      return [{ corners: turnedY(slide, angle - sign * Math.PI, 0, 0, [0, 0, -lift]), uv: full, texture: "to", alpha: 1 }];
    }
    case "switch": {
      // The old slide turns aside and back as the new one turns in front.
      const outAngle = sign * t * 1.1;
      const inAngle = -sign * (1 - t) * 1.1;
      const away = Math.sin(t * Math.PI) * 1.4;
      return [
        { corners: turnedY(slide, outAngle, 0, 0, [-sign * t * aspect * 0.6, 0, -away - t]), uv: full, texture: "from", alpha: 1 - t * 0.5 },
        { corners: turnedY(slide, inAngle, 0, 0, [sign * (1 - t) * aspect * 0.6, 0, -away * 0.5]), uv: full, texture: "to", alpha: 0.5 + t * 0.5 },
      ];
    }
    case "prism": {
      // The two slides as two faces of a turning block.
      const angle = sign * t * (Math.PI / 2);
      const pivotZ = -aspect;
      const faces: Quad[] = [
        { corners: turnedY(slide, angle, 0, pivotZ), uv: full, texture: "from", alpha: 1 },
        { corners: turnedY(slide, angle - sign * (Math.PI / 2), 0, pivotZ), uv: full, texture: "to", alpha: 1 },
      ];
      return faces.sort((a, b) => a.corners[0][2] + a.corners[2][2] - (b.corners[0][2] + b.corners[2][2]));
    }
    case "doors":
    case "window": {
      // The old slide opens in two halves on their outer edges; the new one
      // comes forward behind them (Window from further away).
      const open = t * (kind === "doors" ? 1.6 : 1.3);
      const depth = kind === "doors" ? 0.6 : 1.4;
      const leftHalf = { ...slide, right: 0 };
      const rightHalf = { ...slide, left: 0 };
      return [
        { corners: spun(slide, 0, [0, 0, -(1 - t) * depth], 1), uv: full, texture: "to", alpha: 1 },
        { corners: turnedY(leftHalf, -open, -aspect), uv: [0, 0, 0.5, 1], texture: "from", alpha: 1 - t * 0.4 },
        { corners: turnedY(rightHalf, open, aspect), uv: [0.5, 0, 1, 1], texture: "from", alpha: 1 - t * 0.4 },
      ];
    }
    case "ferris-wheel": {
      // The slides ride one wheel: the old one down and out, the new one in.
      const radius = aspect * 2.4;
      const swing = (angle: number): [Vec3, Vec3, Vec3, Vec3] => {
        const cx = Math.sin(angle) * radius;
        const cy = radius - Math.cos(angle) * radius;
        return spun(slide, angle * 0.4, [cx, cy, -Math.abs(Math.sin(angle)) * 0.8], 0.92 + 0.08 * Math.cos(angle));
      };
      return [
        { corners: swing(-sign * t * 0.9), uv: full, texture: "from", alpha: 1 },
        { corners: swing(sign * (1 - t) * 0.9), uv: full, texture: "to", alpha: 1 },
      ];
    }
    case "gallery": {
      // A gallery wall: the old slide slides off turning away, the new one in.
      return [
        { corners: turnedY(slide, sign * t * 0.7, 0, 0, [-sign * t * aspect * 2.2, 0, -t * 0.6]), uv: full, texture: "from", alpha: 1 },
        { corners: turnedY(slide, -sign * (1 - t) * 0.7, 0, 0, [sign * (1 - t) * aspect * 2.2, 0, -(1 - t) * 0.6]), uv: full, texture: "to", alpha: 1 },
      ];
    }
    case "vortex": {
      // The old slide shatters into tiles that spin away round the centre,
      // the outer ones first.
      const columns = 24;
      const rows = 14;
      const quads: Quad[] = [{ corners: spun(slide, 0, [0, 0, 0], 1), uv: full, texture: "to", alpha: 1 }];
      for (let row = 0; row < rows; row += 1) {
        for (let column = 0; column < columns; column += 1) {
          const left = -aspect + (column / columns) * 2 * aspect;
          const right = -aspect + ((column + 1) / columns) * 2 * aspect;
          const top = -1 + (row / rows) * 2;
          const bottom = -1 + ((row + 1) / rows) * 2;
          const cx = (left + right) / 2;
          const cy = (top + bottom) / 2;
          const reach = Math.hypot(cx / aspect, cy) / Math.SQRT2;
          const start = (1 - reach) * 0.45 + seeded(row * columns + column) * 0.15;
          const local = clamp01((progress - start) / 0.4);
          if (local >= 1) continue;
          const swirl = sign * local * 5;
          const radius = Math.hypot(cx, cy) * (1 + local * 2.5);
          const angle = Math.atan2(cy, cx) + swirl;
          quads.push({
            corners: spun({ left, right, top, bottom }, swirl * 1.5, [Math.cos(angle) * radius - cx, Math.sin(angle) * radius - cy, local * 2], 1 - local * 0.5),
            uv: [column / columns, row / rows, (column + 1) / columns, (row + 1) / rows],
            texture: "from",
            alpha: 1 - local,
          });
        }
      }
      return quads;
    }
    case "honeycomb": {
      // Hexagonal cells of the old slide drop away towards the eye, scattered.
      const size = 0.22;
      const quads: Quad[] = [{ corners: spun(slide, 0, [0, 0, 0], 1), uv: full, texture: "to", alpha: 1 }];
      const width = Math.sqrt(3) * size;
      let index = 0;
      for (let y = -1 - size; y < 1 + size; y += 1.5 * size) {
        const odd = Math.round((y + 1 + size) / (1.5 * size)) % 2 === 1;
        for (let x = -aspect - width; x < aspect + width; x += width) {
          const cx = x + (odd ? width / 2 : 0);
          const start = seeded(index) * 0.6;
          index += 1;
          const local = clamp01((progress - start) / 0.4);
          if (local >= 1) continue;
          // A hexagon as its bounding quad (the cell's picture, square-cut).
          const rect = { left: cx - width / 2, right: cx + width / 2, top: y - size, bottom: y + size };
          quads.push({
            corners: spun(rect, local * 0.8, [0, local * 0.3, local * 2.2], 1 - local * 0.3),
            uv: [(rect.left + aspect) / (2 * aspect), (rect.top + 1) / 2, (rect.right + aspect) / (2 * aspect), (rect.bottom + 1) / 2],
            texture: "from",
            alpha: 1 - local,
          });
        }
      }
      return quads;
    }
    case "page-curl":
      return pageCurlQuads(direction, clamp01(progress), aspect);
    default:
      return [];
  }
}

/**
 * Page Curl (GAP 23 follow-up), as PowerPoint plays it (truth office-truth/probes/page-curl-double: frames at 12.5 %
 * steps of a 6 s curl). The old page lifts towards the eye beyond a slanted line, bent round a cylinder: what turns
 * less than a quarter shows its face, foreshortened and nearer (so larger -- the bottom band's edge waves); what
 * turns further shows its back, the page's picture mirrored, and darker. Double rolls the page up from its right
 * edge (Left) or left edge (Right) as the line travels across, the new slide uncovered behind it; Single carries the
 * whole page off towards its side, its leading edge curled up. Linear in time, as the frames read; the keyframes
 * below are the line's place (fraction of the width from the curled edge; negative: beyond it, nothing curled),
 * its slant (radians; negative: the bottom corner first), the cylinder's radius (fraction of the width) and, for
 * Single, the page's travel.
 */
type CurlKey = { at: number; line: number; slant: number; radius: number; travel: number; depth?: number };
/** How much of a curl's depth reaches the picture (the frames' perspective is weaker than the engine camera's). */
const CURL_DEPTH = 0.65;
/** Double, the page leaving: rolled up from its edge, the bottom corner first (a negative slant). */
const DOUBLE_OUT: readonly CurlKey[] = [
  { at: 0, line: -0.25, slant: -0.4, radius: 0.3, travel: 0 },
  { at: 0.125, line: 0.3, slant: -0.3, radius: 1.2, travel: 0 },
  { at: 0.25, line: 0.5, slant: -0.12, radius: 0.3, travel: 0 },
  { at: 0.375, line: 0.54, slant: -0.06, radius: 0.3, travel: 0 },
  { at: 0.5, line: 0.67, slant: -0.03, radius: 0.27, travel: 0 },
  { at: 0.625, line: 0.88, slant: 0, radius: 0.03, travel: 0 },
  { at: 0.7, line: 1.05, slant: 0, radius: 0.02, travel: 0 },
  { at: 1, line: 1.05, slant: 0, radius: 0.02, travel: 0 },
];
/** Double, the page entering: curled at the other edge, laid down as the leaving one goes. */
const DOUBLE_IN: readonly CurlKey[] = [
  { at: 0, line: 0.35, slant: -0.3, radius: 0.3, travel: 0 },
  { at: 0.5, line: 0.22, slant: -0.3, radius: 0.18, travel: 0 },
  { at: 0.625, line: 0.18, slant: -0.25, radius: 0.15, travel: 0 },
  { at: 0.75, line: 0.2, slant: -0.2, radius: 0.15, travel: 0 },
  { at: 0.875, line: 0.08, slant: -0.3, radius: 0.06, travel: 0 },
  { at: 1, line: 0, slant: 0, radius: 0.01, travel: 0 },
];
/** Single: the page carried off towards its leading edge, which curls up. */
const SINGLE: readonly CurlKey[] = [
  { at: 0, line: -0.25, slant: -0.45, radius: 0.5, travel: 0, depth: 1 },
  { at: 0.25, line: 0.14, slant: -0.5, radius: 0.5, travel: 0, depth: 1 },
  { at: 0.375, line: 0.36, slant: -0.4, radius: 0.48, travel: 0.03, depth: 1 },
  { at: 0.5, line: 0.7, slant: -0.3, radius: 0.4, travel: 0.19, depth: 1.3 },
  { at: 0.625, line: 0.95, slant: -0.2, radius: 0.35, travel: 0.44, depth: 1.3 },
  { at: 0.75, line: 0.9, slant: -0.05, radius: 0.35, travel: 0.875, depth: 1 },
  { at: 0.8, line: 0.9, slant: 0, radius: 0.35, travel: 1.2, depth: 1 },
  { at: 1, line: 0.9, slant: 0, radius: 0.35, travel: 1.2, depth: 1 },
];

function curlKey(keys: readonly CurlKey[], progress: number): CurlKey {
  let index = 0;
  while (index < keys.length - 2 && progress > keys[index + 1]!.at) index += 1;
  const a = keys[index]!;
  const b = keys[index + 1]!;
  const f = b.at === a.at ? 0 : clamp01((progress - a.at) / (b.at - a.at));
  const mix = (key: "line" | "slant" | "radius" | "travel") => a[key] + (b[key] - a[key]) * f;
  const depth = (a.depth ?? CURL_DEPTH) + ((b.depth ?? CURL_DEPTH) - (a.depth ?? CURL_DEPTH)) * f;
  return { at: progress, line: mix("line"), slant: mix("slant"), radius: mix("radius"), travel: mix("travel"), depth };
}

/** One page as a mesh curled at `key` from its right edge (`fromRight`) or its left, carried `key.travel` of the
 * width towards that edge; its quads back to front. */
function curledPage(texture: "from" | "to", key: CurlKey, fromRight: boolean, aspect: number): Quad[] {
  const width = 2 * aspect;
  const columns = 72;
  const rows = 16;
  // Worked as a curl from the right edge; the left edge is its mirror image.
  const mirror = fromRight ? 1 : -1;
  const radius = Math.max(0.005, key.radius * width);
  const edge = aspect - key.line * width;
  const normal: [number, number] = [Math.cos(key.slant), -Math.sin(key.slant)];
  const travel = key.travel * width;
  const point = (u: number, v: number): { at: Vec3; light: number } => {
    const px = (-aspect + u * width) * mirror;
    const py = -1 + v * 2;
    const s = (px - edge) * normal[0] + py * normal[1];
    let x = px;
    let y = py;
    let z = 0;
    let light = 1;
    if (s > 0) {
      // Wound round the cylinder (a roll, turn after turn), not laid back flat (truth: 3750 ms holds no flap).
      const turn = s / radius;
      const reach = radius * Math.sin(turn);
      x = px - s * normal[0] + reach * normal[0];
      y = py - s * normal[1] + reach * normal[1];
      // Each turn a little further out, so a later turn lies over the one before it.
      z = radius * (1 - Math.cos(turn)) + Math.floor(turn / (2 * Math.PI)) * 0.004;
      // Light from the eye: where the surface faces it, full; turned away, its back shows, mirrored and darker.
      const facing = Math.cos(turn);
      light = facing >= 0 ? 0.74 + 0.26 * facing : 0.6 + 0.12 * -facing;
    }
    // PowerPoint's view is flatter than the engine's camera: the curl's depth counts at about half.
    return { at: [(x + travel) * mirror, y, z * (key.depth ?? CURL_DEPTH)], light };
  };
  const grid: { at: Vec3; light: number }[][] = [];
  for (let row = 0; row <= rows; row += 1) {
    const line: { at: Vec3; light: number }[] = [];
    for (let column = 0; column <= columns; column += 1) line.push(point(column / columns, row / rows));
    grid.push(line);
  }
  const quads: Quad[] = [];
  for (let row = 0; row < rows; row += 1) {
    for (let column = 0; column < columns; column += 1) {
      const a = grid[row]![column]!;
      const b = grid[row]![column + 1]!;
      const c = grid[row + 1]![column + 1]!;
      const d = grid[row + 1]![column]!;
      quads.push({
        corners: [a.at, b.at, c.at, d.at],
        uv: [column / columns, row / rows, (column + 1) / columns, (row + 1) / rows],
        texture,
        alpha: 1,
        shade: (a.light + b.light + c.light + d.light) / 4,
      });
    }
  }
  // Back to front: the flat page first, the curl over it, its far turns last.
  const depth = (quad: Quad) => quad.corners.reduce((sum, corner) => sum + corner[2], 0);
  return quads.sort((p, q) => depth(p) - depth(q));
}

export function pageCurlQuads(direction: string | null, progress: number, aspect: number): Quad[] {
  const double = direction === "double-left" || direction === "double-right" || direction === null;
  // The edge the leaving page curls from: Double Left and Single Right curl its right edge (Single Right carries the
  // page off to the right, the right edge leading); Double Right and Single Left its left edge.
  const fromRight = direction === "double-left" || direction === null || direction === "right";
  const flatTo: Quad = { corners: [[-aspect, -1, 0], [aspect, -1, 0], [aspect, 1, 0], [-aspect, 1, 0]], uv: [0, 0, 1, 1], texture: "to", alpha: 1 };
  if (progress >= 1) return [flatTo];
  const leaving = curledPage("from", curlKey(double ? DOUBLE_OUT : SINGLE, progress), fromRight, aspect);
  // Double: the entering page comes curled at the other edge and is laid down (truth: 3750-4500 ms).
  const entering = double ? curledPage("to", curlKey(DOUBLE_IN, progress), !fromRight, aspect) : [flatTo];
  return [...entering, ...leaving];
}


/** What a transition's WebGL needs that does not change from one transition to the next: the context, its two
 * programs, its buffers and the slide pictures already uploaded (by picture, the last few). */
interface GlTransitionContext {
  readonly gl: WebGLRenderingContext;
  readonly canvas: HTMLCanvasElement;
  readonly quadProgram: WebGLProgram;
  readonly pixelProgram: WebGLProgram;
  readonly buffer: WebGLBuffer;
  readonly screen: WebGLBuffer;
  readonly textures: Map<TexImageSource, WebGLTexture>;
}

/** Slide pictures kept uploaded in a show's context: the slide left and the one entered, and the next ones. */
const KEPT_TEXTURES = 4;

function createGlTransitionContext(canvas: HTMLCanvasElement): GlTransitionContext | null {
  const gl = canvas.getContext("webgl", { premultipliedAlpha: false, preserveDrawingBuffer: true, antialias: true });
  if (!gl) return null;
  let quadProgram: WebGLProgram;
  let pixelProgram: WebGLProgram;
  try {
    quadProgram = compile(gl, QUAD_VERTEX, QUAD_FRAGMENT);
    pixelProgram = compile(gl, PIXEL_VERTEX, PIXEL_FRAGMENT);
  } catch {
    return null;
  }
  const buffer = gl.createBuffer()!;
  const screen = gl.createBuffer()!;
  gl.bindBuffer(gl.ARRAY_BUFFER, screen);
  gl.bufferData(gl.ARRAY_BUFFER, new Float32Array([-1, -1, 1, -1, -1, 1, -1, 1, 1, -1, 1, 1]), gl.STATIC_DRAW);
  return { gl, canvas, quadProgram, pixelProgram, buffer, screen, textures: new Map() };
}

/** `image` uploaded in `context`: the texture already made of it, or a new one (the oldest let go past the few kept). */
function contextTexture(context: GlTransitionContext, image: TexImageSource): WebGLTexture {
  const kept = context.textures.get(image);
  if (kept) {
    context.textures.delete(image);
    context.textures.set(image, kept);
    return kept;
  }
  const made = texture(context.gl, image);
  context.textures.set(image, made);
  while (context.textures.size > KEPT_TEXTURES) {
    const [oldest, handle] = context.textures.entries().next().value as [TexImageSource, WebGLTexture];
    context.textures.delete(oldest);
    context.gl.deleteTexture(handle);
  }
  return made;
}

function disposeGlTransitionContext(context: GlTransitionContext): void {
  const { gl } = context;
  for (const handle of context.textures.values()) gl.deleteTexture(handle);
  context.textures.clear();
  gl.deleteBuffer(context.buffer);
  gl.deleteBuffer(context.screen);
  gl.deleteProgram(context.quadProgram);
  gl.deleteProgram(context.pixelProgram);
}

function rendererOn(
  context: GlTransitionContext,
  fromImage: TexImageSource,
  toImage: TexImageSource,
  release: () => void,
): GlTransitionRenderer {
  const { gl, canvas, quadProgram, pixelProgram, buffer, screen } = context;
  const from = contextTexture(context, fromImage);
  const to = contextTexture(context, toImage);
  const aspect = canvas.width / Math.max(1, canvas.height);

  const drawPixels = (mode: number, progress: number, origin: [number, number]) => {
    gl.disable(gl.BLEND);
    gl.useProgram(pixelProgram);
    gl.bindBuffer(gl.ARRAY_BUFFER, screen);
    const position = gl.getAttribLocation(pixelProgram, "aPosition");
    gl.enableVertexAttribArray(position);
    gl.vertexAttribPointer(position, 2, gl.FLOAT, false, 0, 0);
    gl.activeTexture(gl.TEXTURE0);
    gl.bindTexture(gl.TEXTURE_2D, from);
    gl.uniform1i(gl.getUniformLocation(pixelProgram, "uFrom"), 0);
    gl.activeTexture(gl.TEXTURE1);
    gl.bindTexture(gl.TEXTURE_2D, to);
    gl.uniform1i(gl.getUniformLocation(pixelProgram, "uTo"), 1);
    gl.uniform1f(gl.getUniformLocation(pixelProgram, "uProgress"), progress);
    gl.uniform1f(gl.getUniformLocation(pixelProgram, "uMode"), mode);
    gl.uniform1f(gl.getUniformLocation(pixelProgram, "uAspect"), aspect);
    gl.uniform2f(gl.getUniformLocation(pixelProgram, "uOrigin"), origin[0], origin[1]);
    gl.drawArrays(gl.TRIANGLES, 0, 6);
  };

  const drawQuads = (quads: Quad[]) => {
    gl.useProgram(quadProgram);
    gl.uniform2f(gl.getUniformLocation(quadProgram, "uAspect"), aspect, 1);
    gl.enable(gl.BLEND);
    gl.blendFunc(gl.SRC_ALPHA, gl.ONE_MINUS_SRC_ALPHA);
    const position = gl.getAttribLocation(quadProgram, "aPosition");
    const uv = gl.getAttribLocation(quadProgram, "aUv");
    const alpha = gl.getAttribLocation(quadProgram, "aAlpha");
    const shade = gl.getAttribLocation(quadProgram, "aShade");
    gl.bindBuffer(gl.ARRAY_BUFFER, buffer);
    for (const side of ["to", "from"] as const) {
      // Draw back to front within each picture's quads.
      const own = quads.filter((quad) => quad.texture === side);
      if (own.length === 0) continue;
      const data = new Float32Array(own.length * 6 * 7);
      let at = 0;
      for (const quad of own) {
        const [u0, v0, u1, v1] = quad.uv;
        const uvs: Array<[number, number]> = [[u0, v0], [u1, v0], [u1, v1], [u0, v1]];
        for (const corner of [0, 1, 2, 0, 2, 3]) {
          const [x, y, z] = quad.corners[corner]!;
          data.set([x, y, z, uvs[corner]![0], uvs[corner]![1], quad.alpha, quad.shade ?? 1], at);
          at += 7;
        }
      }
      gl.bufferData(gl.ARRAY_BUFFER, data, gl.DYNAMIC_DRAW);
      gl.enableVertexAttribArray(position);
      gl.vertexAttribPointer(position, 3, gl.FLOAT, false, 28, 0);
      gl.enableVertexAttribArray(uv);
      gl.vertexAttribPointer(uv, 2, gl.FLOAT, false, 28, 12);
      gl.enableVertexAttribArray(alpha);
      gl.vertexAttribPointer(alpha, 1, gl.FLOAT, false, 28, 20);
      gl.enableVertexAttribArray(shade);
      gl.vertexAttribPointer(shade, 1, gl.FLOAT, false, 28, 24);
      gl.activeTexture(gl.TEXTURE0);
      gl.bindTexture(gl.TEXTURE_2D, side === "from" ? from : to);
      gl.uniform1i(gl.getUniformLocation(quadProgram, "uTexture"), 0);
      gl.drawArrays(gl.TRIANGLES, 0, own.length * 6);
    }
  };

  return {
    draw(kind, direction, progress) {
      gl.viewport(0, 0, canvas.width, canvas.height);
      gl.clearColor(0, 0, 0, 1);
      gl.clear(gl.COLOR_BUFFER_BIT | gl.DEPTH_BUFFER_BIT);
      const p = clamp01(progress);
      if (kind === "ripple") {
        const origin: [number, number] =
          direction === "left-up" ? [0, 0] : direction === "left-down" ? [0, 1] : direction === "right-up" ? [1, 0] : direction === "right-down" ? [1, 1] : [0.5, 0.5];
        drawPixels(0, p, origin);
      } else if (kind === "dissolve") {
        drawPixels(1, p, [0.5, 0.5]);
      } else if (kind === "random-bars") {
        drawPixels(direction === "vertical" ? 3 : 2, p, [0.5, 0.5]);
      } else {
        drawQuads(glTransitionQuads(kind, direction, p, aspect));
      }
    },
    dispose: release,
  };
}

/** A transition drawn on `canvas` in a context of its own, let go with it. */
export function createGlTransitionRenderer(
  canvas: HTMLCanvasElement,
  fromImage: TexImageSource,
  toImage: TexImageSource,
): GlTransitionRenderer | null {
  const context = createGlTransitionContext(canvas);
  if (!context) return null;
  return rendererOn(context, fromImage, toImage, () => disposeGlTransitionContext(context));
}







let showPool: { context: GlTransitionContext; busy: boolean } | null = null;

/** The show's canvas sized `width` x `height` and a renderer of `from` -> `to` on it; null when the show's context
 * cannot be made here or another transition holds it (the caller then makes one of its own). */
export function acquireShowGlTransition(
  width: number,
  height: number,
  fromImage: TexImageSource,
  toImage: TexImageSource,
): { canvas: HTMLCanvasElement; renderer: GlTransitionRenderer } | null {
  if (typeof document === "undefined") return null;
  // A context the browser took back (a GPU reset, a tab sent to the background on a phone) is let go, and the next
  // transition makes the show a new one: kept, every later transition made a context of its own again.
  if (showPool && !showPool.busy && showPool.context.gl.isContextLost()) dropLostShowPool(showPool);
  if (!showPool) {
    const canvas = document.createElement("canvas");
    canvas.width = Math.max(1, Math.round(width));
    canvas.height = Math.max(1, Math.round(height));
    const context = createGlTransitionContext(canvas);
    if (!context) return null;
    const pool = { context, busy: false };
    canvas.addEventListener("webglcontextlost", () => {
      // Let go at once when nothing draws on it; a transition drawing on it lets it go when it ends.
      if (showPool === pool && !pool.busy) dropLostShowPool(pool);
    });
    showPool = pool;
  }
  const pool = showPool;
  if (pool.busy || pool.context.gl.isContextLost()) return null;
  const { canvas } = pool.context;
  const w = Math.max(1, Math.round(width));
  const h = Math.max(1, Math.round(height));
  if (canvas.width !== w) canvas.width = w;
  if (canvas.height !== h) canvas.height = h;
  pool.busy = true;
  let released = false;
  const renderer = rendererOn(pool.context, fromImage, toImage, () => {
    if (released) return;
    released = true;
    pool.busy = false;
    if (showPool === pool && pool.context.gl.isContextLost()) dropLostShowPool(pool);
  });
  return { canvas, renderer };
}

/** A lost show context let go: nothing of it can be deleted any more (the browser took it), only forgotten. */
function dropLostShowPool(pool: { context: GlTransitionContext }): void {
  if (showPool === pool) showPool = null;
  pool.context.textures.clear();
  pool.context.canvas.remove();
}

/** The show ended: its context let go (its textures, programs and the context itself). */
export function releaseShowGlTransitions(): void {
  const pool = showPool;
  showPool = null;
  if (!pool) return;
  disposeGlTransitionContext(pool.context);
  pool.context.gl.getExtension("WEBGL_lose_context")?.loseContext();
  pool.context.canvas.remove();
}

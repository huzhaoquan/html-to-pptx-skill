#!/usr/bin/env python3
"""Convert controlled 16:9 HTML slides to native editable PowerPoint (.pptx).

Pipeline:
1. Render HTML in headless Edge/Chrome and measure exact computed DOM geometry.
2. Convert containers, accents, gradients, lines, images, native tables, and
   multi-style text runs into native PowerPoint shapes via python-pptx.
3. Optionally export 2x HiDPI browser PNGs and PowerPoint/LibreOffice previews
   for visual verification.
"""

from __future__ import annotations

import argparse
import base64
import io
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any
from urllib.parse import unquote, urlparse

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt


COLLECTOR_JS_TEMPLATE = r"""
(function () {
  var SLIDE_SELECTOR = __SLIDE_SELECTOR__;
  var SLIDE_W = __SLIDE_W__;
  var SLIDE_H = __SLIDE_H__;

  var slideEls = Array.prototype.slice.call(document.querySelectorAll(SLIDE_SELECTOR));
  if (slideEls.length === 0) {
    var fallback = document.body;
    if (fallback) slideEls = [fallback];
  }

  function parseRGBA(str) {
    if (!str || str === 'transparent' || str === 'none') return null;
    var m = str.match(/rgba?\(\s*([\d.]+)\s*,\s*([\d.]+)\s*,\s*([\d.]+)(?:\s*,\s*([\d.]+))?\s*\)/);
    if (!m) return null;
    var a = m[4] === undefined ? 1 : parseFloat(m[4]);
    if (a <= 0.01) return null;
    return {
      r: Math.round(parseFloat(m[1])),
      g: Math.round(parseFloat(m[2])),
      b: Math.round(parseFloat(m[3])),
      a: Math.round(a * 1000) / 1000
    };
  }

  function parseGradient(bgImg) {
    if (!bgImg || bgImg.indexOf('linear-gradient') === -1) return null;
    var deg = 90;
    var dm = bgImg.match(/linear-gradient\(\s*([-\d.]+)deg/);
    if (dm) deg = parseFloat(dm[1]);
    else if (bgImg.indexOf('to right') !== -1) deg = 90;
    else if (bgImg.indexOf('to left') !== -1) deg = 270;
    else if (bgImg.indexOf('to bottom') !== -1) deg = 180;
    else if (bgImg.indexOf('to top') !== -1) deg = 0;

    var cols = [];
    var re = /rgba?\(\s*[\d.]+\s*,\s*[\d.]+\s*,\s*[\d.]+(?:\s*,\s*[\d.]+)?\s*\)/g;
    var m;
    while ((m = re.exec(bgImg)) !== null) {
      var c = parseRGBA(m[0]);
      if (c) cols.push(c);
    }
    if (cols.length < 2) return null;
    return { angle: deg, start: cols[0], end: cols[cols.length - 1] };
  }

  function hasVisualBox(cs) {
    var bg = parseRGBA(cs.backgroundColor);
    var grad = parseGradient(cs.backgroundImage);
    var bw = [
      parseFloat(cs.borderTopWidth) || 0,
      parseFloat(cs.borderRightWidth) || 0,
      parseFloat(cs.borderBottomWidth) || 0,
      parseFloat(cs.borderLeftWidth) || 0
    ];
    var bc = [
      parseRGBA(cs.borderTopColor),
      parseRGBA(cs.borderRightColor),
      parseRGBA(cs.borderBottomColor),
      parseRGBA(cs.borderLeftColor)
    ];
    for (var i = 0; i < 4; i++) {
      if (bw[i] > 0.2 && bc[i]) return true;
    }
    return !!(bg || grad);
  }

  function appendRun(runs, obj) {
    if (!obj || !obj.text) return;
    if (runs.length > 0) {
      var prev = runs[runs.length - 1];
      if (
        prev.color.r === obj.color.r &&
        prev.color.g === obj.color.g &&
        prev.color.b === obj.color.b &&
        Math.abs((prev.sizePx || 12) - (obj.sizePx || 12)) < 0.2 &&
        Boolean(prev.bold) === Boolean(obj.bold) &&
        Boolean(prev.italic) === Boolean(obj.italic)
      ) {
        prev.text += obj.text;
        return;
      }
    }
    runs.push(obj);
  }

  function collectRuns(node, parentCS, runs) {
    for (var k = 0; k < node.childNodes.length; k++) {
      var ch = node.childNodes[k];
      if (ch.nodeType === 3) {
        var txt = ch.nodeValue.replace(/\s+/g, ' ');
        if (txt.replace(/\s+/g, '').length === 0) continue;
        var col = parseRGBA(parentCS.color) || { r: 30, g: 41, b: 59, a: 1 };
        var fw = parseInt(parentCS.fontWeight, 10) || 400;
        appendRun(runs, {
          text: txt,
          color: col,
          sizePx: parseFloat(parentCS.fontSize) || 12,
          bold: fw >= 600 || parentCS.fontWeight === 'bold',
          italic: parentCS.fontStyle === 'italic'
        });
      } else if (ch.nodeType === 1) {
        if (ch.tagName === 'BR') {
          var brCol = parseRGBA(parentCS.color) || { r: 30, g: 41, b: 59, a: 1 };
          appendRun(runs, {
            text: '\n',
            color: brCol,
            sizePx: parseFloat(parentCS.fontSize) || 12,
            bold: false,
            italic: false
          });
          continue;
        }
        var chCS = getComputedStyle(ch);
        if (chCS.display === 'none' || chCS.visibility === 'hidden') continue;
        var ml = parseFloat(chCS.marginLeft) || 0;
        var mr = parseFloat(chCS.marginRight) || 0;
        if (ml >= 2 && runs.length > 0 && !/\s$/.test(runs[runs.length - 1].text)) {
          runs[runs.length - 1].text += ' ';
        }
        var beforeLen = runs.length;
        collectRuns(ch, chCS, runs);
        if (mr >= 2 && runs.length > beforeLen && !/\s$/.test(runs[runs.length - 1].text)) {
          var mrCol = parseRGBA(parentCS.color) || { r: 30, g: 41, b: 59, a: 1 };
          appendRun(runs, {
            text: ' ',
            color: mrCol,
            sizePx: parseFloat(parentCS.fontSize) || 12,
            bold: false,
            italic: false
          });
        }
      }
    }
  }

  function extractSlide(slide) {
    slide.style.transform = 'none';
    slide.style.width = SLIDE_W + 'px';
    slide.style.height = SLIDE_H + 'px';

    var sr = slide.getBoundingClientRect();
    var slideCS = getComputedStyle(slide);
    var slideBg = parseRGBA(slideCS.backgroundColor);
    var slideGrad = parseGradient(slideCS.backgroundImage);
    var items = [];

    function walk(el) {
      if (el.nodeType !== 1) return;
      var tag = el.tagName;
      if (tag === 'SCRIPT' || tag === 'STYLE') return;
      var cs = getComputedStyle(el);
      if (cs.display === 'none' || cs.visibility === 'hidden' || parseFloat(cs.opacity) === 0) return;
      if (el.classList && el.classList.contains('float-tools')) return;

      var rect = el.getBoundingClientRect();
      if (rect.width <= 0.5 || rect.height <= 0.5) return;

      var x = rect.left - sr.left;
      var y = rect.top - sr.top;
      var w = rect.width;
      var h = rect.height;

      // 1. IMG elements
      if (tag === 'IMG' && el.getAttribute('src')) {
        items.push({
          kind: 'image',
          src: el.currentSrc || el.getAttribute('src'),
          x: x, y: y, w: w, h: h
        });
        return;
      }

      // 2. Native TABLE elements
      if (tag === 'TABLE') {
        var rowsData = [];
        var trs = el.querySelectorAll('tr');
        var colWidths = [];
        for (var r = 0; r < trs.length; r++) {
          var tr = trs[r];
          var cells = tr.children;
          var rowCells = [];
          var trRect = tr.getBoundingClientRect();
          for (var c = 0; c < cells.length; c++) {
            var td = cells[c];
            var tdRect = td.getBoundingClientRect();
            if (r === 0) colWidths.push(tdRect.width);
            var tdCS = getComputedStyle(td);
            var bg = parseRGBA(tdCS.backgroundColor) || parseRGBA(getComputedStyle(tr).backgroundColor);
            var cellRuns = [];
            collectRuns(td, tdCS, cellRuns);
            if (cellRuns.length > 0) {
              cellRuns[0].text = cellRuns[0].text.replace(/^\s+/, '');
              cellRuns[cellRuns.length - 1].text = cellRuns[cellRuns.length - 1].text.replace(/\s+$/, '');
              cellRuns = cellRuns.filter(function (rn) { return rn.text.length > 0; });
            }
            if (cellRuns.length === 0) {
              var txt = td.innerText.replace(/\s+/g, ' ').trim();
              if (txt.length > 0) {
                cellRuns.push({
                  text: txt,
                  color: parseRGBA(tdCS.color) || { r: 30, g: 41, b: 59, a: 1 },
                  sizePx: parseFloat(tdCS.fontSize) || 11.5,
                  bold: (parseInt(tdCS.fontWeight, 10) || 400) >= 600,
                  italic: tdCS.fontStyle === 'italic'
                });
              }
            }
            var pillInfo = null;
            var pillEl = td.querySelector('.pill, .badge, .goal-pill, [class*="pill"], [class*="badge"]');
            if (pillEl) {
              var pCS = getComputedStyle(pillEl);
              var pBg = parseRGBA(pCS.backgroundColor);
              if (pBg) {
                var pRect = pillEl.getBoundingClientRect();
                pillInfo = {
                  x: pRect.left - sr.left,
                  y: pRect.top - sr.top,
                  w: pRect.width,
                  h: pRect.height,
                  bg: pBg,
                  radius: parseFloat(pCS.borderTopLeftRadius) || 4
                };
              }
            }
            rowCells.push({
              bg: bg,
              align: tdCS.textAlign || 'left',
              pill: pillInfo,
              runs: cellRuns
            });
          }
          rowsData.push({ height: trRect.height, cells: rowCells });
        }
        items.push({ kind: 'table', x: x, y: y, w: w, h: h, colWidths: colWidths, rows: rowsData });
        return;
      }

      // 3. Visual boxes (background, gradient, borders, divider lines)
      if (el !== slide && hasVisualBox(cs)) {
        var bg = parseRGBA(cs.backgroundColor);
        var grad = parseGradient(cs.backgroundImage);
        var rad = parseFloat(cs.borderTopLeftRadius) || 0;
        var btW = parseFloat(cs.borderTopWidth) || 0, btC = parseRGBA(cs.borderTopColor), btS = cs.borderTopStyle;
        var brW = parseFloat(cs.borderRightWidth) || 0, brC = parseRGBA(cs.borderRightColor), brS = cs.borderRightStyle;
        var bbW = parseFloat(cs.borderBottomWidth) || 0, bbC = parseRGBA(cs.borderBottomColor), bbS = cs.borderBottomStyle;
        var blW = parseFloat(cs.borderLeftWidth) || 0, blC = parseRGBA(cs.borderLeftColor), blS = cs.borderLeftStyle;

        var sides = [btW > 0.2 && btC, brW > 0.2 && brC, bbW > 0.2 && bbC, blW > 0.2 && blC];
        var sideCount = sides.filter(Boolean).length;

        if (!bg && !grad && sideCount === 1) {
          if (btW > 0.2 && btC) items.push({ kind: 'line', x1: x, y1: y, x2: x + w, y2: y, w: btW, color: btC, style: btS });
          if (bbW > 0.2 && bbC) items.push({ kind: 'line', x1: x, y1: y + h, x2: x + w, y2: y + h, w: bbW, color: bbC, style: bbS });
          if (blW > 0.2 && blC) items.push({ kind: 'line', x1: x, y1: y, x2: x, y2: y + h, w: blW, color: blC, style: blS });
          if (brW > 0.2 && brC) items.push({ kind: 'line', x1: x + w, y1: y, x2: x + w, y2: y + h, w: brW, color: brC, style: brS });
        } else {
          var minBW = 0, minBC = null, minBS = 'solid';
          var bws = [btW, brW, bbW, blW];
          var bcs = [btC, brC, bbC, blC];
          var bss = [btS, brS, bbS, blS];
          for (var i = 0; i < 4; i++) {
            if (bws[i] > 0.2 && bcs[i] && (!minBC || bws[i] < minBW)) {
              minBW = bws[i];
              minBC = bcs[i];
              minBS = bss[i] || 'solid';
            }
          }
          items.push({
            kind: 'rect',
            x: x, y: y, w: w, h: h,
            radius: rad,
            bg: bg,
            grad: grad,
            borderW: (sideCount >= 3 ? minBW : 0),
            borderC: (sideCount >= 3 ? minBC : null),
            borderS: (sideCount >= 3 ? minBS : 'solid')
          });
          if (blW > (minBW + 0.8) && blC) {
            var insetV = Math.min(rad * 0.55, 5);
            items.push({ kind: 'rect', x: x, y: y + insetV, w: blW, h: Math.max(h - insetV * 2, 2), radius: 1, bg: blC, grad: null, borderW: 0, borderC: null, borderS: 'solid' });
          } else if (blW > 0.2 && blC && sideCount < 3) {
            items.push({ kind: 'rect', x: x, y: y, w: blW, h: h, radius: 0, bg: blC, grad: null, borderW: 0, borderC: null, borderS: 'solid' });
          }
          if (btW > (minBW + 0.8) && btC) {
            var insetH = Math.min(rad * 0.55, 5);
            items.push({ kind: 'rect', x: x + insetH, y: y, w: Math.max(w - insetH * 2, 2), h: btW, radius: 1, bg: btC, grad: null, borderW: 0, borderC: null, borderS: 'solid' });
          }
          if (bbW > 0.2 && bbC && sideCount === 2 && !btC && !blC && !brC) {
            items.push({ kind: 'line', x1: x, y1: y + h, x2: x + w, y2: y + h, w: bbW, color: bbC, style: bbS });
          }
        }
      }

      // 4. ::before pseudo-element indicator dots
      var bef = getComputedStyle(el, '::before');
      if (bef && bef.content && bef.content !== 'none') {
        var bBg = parseRGBA(bef.backgroundColor);
        var bW = parseFloat(bef.width) || 0;
        var bH = parseFloat(bef.height) || 0;
        if (bBg && bW > 1 && bH > 1 && bW < 25 && bH < 25) {
          var bL = parseFloat(bef.left);
          var bT = parseFloat(bef.top);
          var bx = isNaN(bL) ? x : (x + bL);
          var by = isNaN(bT) ? y : (y + bT);
          items.push({
            kind: 'rect',
            x: bx, y: by, w: bW, h: bH,
            radius: parseFloat(bef.borderTopLeftRadius) || 0,
            bg: bBg, grad: null, borderW: 0, borderC: null, borderS: 'solid'
          });
        }
      }

      // 5. Leaf and mixed-inline text collection
      var hasDirectText = false;
      var hasAnyChildElement = el.children.length > 0;
      var hasInlineRunOnly = true;

      for (var c = 0; c < el.childNodes.length; c++) {
        var nd = el.childNodes[c];
        if (nd.nodeType === 3 && nd.nodeValue.replace(/\s+/g, '').length > 0) {
          hasDirectText = true;
        } else if (nd.nodeType === 1) {
          if (nd.tagName === 'BR') continue;
          if (nd.tagName === 'IMG') { hasInlineRunOnly = false; continue; }
          var ncs = getComputedStyle(nd);
          if (ncs.display === 'none') continue;
          if (
            ncs.display === 'block' ||
            ncs.display === 'flex' ||
            ncs.display === 'inline-flex' ||
            ncs.display === 'grid' ||
            ncs.display === 'table' ||
            ncs.display === 'list-item' ||
            hasVisualBox(ncs)
          ) {
            hasInlineRunOnly = false;
          }
        }
      }

      var skipChildren = false;
      if (el !== slide && (!hasAnyChildElement || hasInlineRunOnly)) {
        var runs = [];
        collectRuns(el, cs, runs);
        if (runs.length > 0) {
          runs[0].text = runs[0].text.replace(/^\s+/, '');
          runs[runs.length - 1].text = runs[runs.length - 1].text.replace(/\s+$/, '');
          runs = runs.filter(function (r) { return r.text.length > 0; });
        }
        if (runs.length > 0) {
          var pt = parseFloat(cs.paddingTop) || 0;
          var pr = parseFloat(cs.paddingRight) || 0;
          var pb = parseFloat(cs.paddingBottom) || 0;
          var pl = parseFloat(cs.paddingLeft) || 0;
          var bt = parseFloat(cs.borderTopWidth) || 0;
          var br = parseFloat(cs.borderRightWidth) || 0;
          var bb = parseFloat(cs.borderBottomWidth) || 0;
          var bl = parseFloat(cs.borderLeftWidth) || 0;

          var align = cs.textAlign || 'left';
          if (cs.display === 'flex' || cs.display === 'inline-flex') {
            if (cs.justifyContent === 'center') align = 'center';
            else if (cs.justifyContent === 'flex-end') align = 'right';
          }
          var valign = 'top';
          if (cs.display === 'flex' || cs.display === 'inline-flex') {
            if (cs.alignItems === 'center') valign = 'middle';
          }

          items.push({
            kind: 'text',
            x: x + bl + pl,
            y: y + bt + pt,
            w: Math.max(w - bl - br - pl - pr, 4),
            h: Math.max(h - bt - bb - pt - pb, 4),
            align: align,
            valign: valign,
            lineHeightPx: parseFloat(cs.lineHeight) || (parseFloat(cs.fontSize) * 1.35),
            runs: runs
          });
          skipChildren = true;
        }
      } else if (el !== slide && hasDirectText) {
        var textGroups = [];
        var curGroup = null;
        var padR = parseFloat(cs.paddingRight) || 0;
        var brdR = parseFloat(cs.borderRightWidth) || 0;

        for (var m = 0; m < el.childNodes.length; m++) {
          var ch = el.childNodes[m];
          if (ch.nodeType === 3) {
            var raw = ch.nodeValue.replace(/\s+/g, ' ');
            if (raw.replace(/\s+/g, '').length === 0) continue;
            var range = document.createRange();
            range.selectNodeContents(ch);
            var rr = range.getBoundingClientRect();
            if (rr.width < 0.5 || rr.height < 0.5) continue;
            var col = parseRGBA(cs.color) || { r: 30, g: 41, b: 59, a: 1 };
            var fw = parseInt(cs.fontWeight, 10) || 400;
            if (!curGroup) {
              curGroup = { rect: { left: rr.left, top: rr.top, right: rr.right, bottom: rr.bottom }, runs: [] };
              textGroups.push(curGroup);
            } else {
              curGroup.rect.left = Math.min(curGroup.rect.left, rr.left);
              curGroup.rect.top = Math.min(curGroup.rect.top, rr.top);
              curGroup.rect.right = Math.max(curGroup.rect.right, rr.right);
              curGroup.rect.bottom = Math.max(curGroup.rect.bottom, rr.bottom);
            }
            appendRun(curGroup.runs, {
              text: raw,
              color: col,
              sizePx: parseFloat(cs.fontSize) || 12,
              bold: fw >= 600,
              italic: cs.fontStyle === 'italic'
            });
          } else if (ch.nodeType === 1) {
            var ncs = getComputedStyle(ch);
            if (ncs.display === 'none') continue;
            if (ncs.display === 'block' || ncs.display === 'flex' || ncs.display === 'grid' || ch.tagName === 'IMG' || hasVisualBox(ncs)) {
              curGroup = null;
            } else if (ch.innerText && ch.innerText.replace(/\s+/g, '').length > 0) {
              var rr2 = ch.getBoundingClientRect();
              if (!curGroup) {
                curGroup = { rect: { left: rr2.left, top: rr2.top, right: rr2.right, bottom: rr2.bottom }, runs: [] };
                textGroups.push(curGroup);
              } else {
                curGroup.rect.left = Math.min(curGroup.rect.left, rr2.left);
                curGroup.rect.top = Math.min(curGroup.rect.top, rr2.top);
                curGroup.rect.right = Math.max(curGroup.rect.right, rr2.right);
                curGroup.rect.bottom = Math.max(curGroup.rect.bottom, rr2.bottom);
              }
              var inlineRuns = [];
              collectRuns(ch, ncs, inlineRuns);
              var mr2 = parseFloat(ncs.marginRight) || 0;
              if (inlineRuns.length > 0 && mr2 >= 2 && !/\s$/.test(inlineRuns[inlineRuns.length - 1].text)) {
                inlineRuns[inlineRuns.length - 1].text += ' ';
              }
              for (var ir = 0; ir < inlineRuns.length; ir++) {
                appendRun(curGroup.runs, inlineRuns[ir]);
              }
              ch.setAttribute('data-consumed', '1');
            }
          }
        }

        for (var g = 0; g < textGroups.length; g++) {
          var tg = textGroups[g];
          if (tg.runs.length === 0) continue;
          tg.runs[0].text = tg.runs[0].text.replace(/^\s+/, '');
          tg.runs[tg.runs.length - 1].text = tg.runs[tg.runs.length - 1].text.replace(/\s+$/, '');
          var rns = tg.runs.filter(function (r) { return r.text.length > 0; });
          if (rns.length > 0) {
            items.push({
              kind: 'text',
              x: tg.rect.left - sr.left,
              y: tg.rect.top - sr.top,
              w: Math.max((x + w - padR - brdR) - (tg.rect.left - sr.left), tg.rect.right - tg.rect.left + 4),
              h: Math.max(tg.rect.bottom - tg.rect.top + 4, 14),
              align: cs.textAlign || 'left',
              valign: 'top',
              lineHeightPx: parseFloat(cs.lineHeight) || (parseFloat(cs.fontSize) * 1.35),
              runs: rns
            });
          }
        }
      }

      if (!skipChildren) {
        for (var j = 0; j < el.children.length; j++) {
          if (!el.children[j].getAttribute('data-consumed')) {
            walk(el.children[j]);
          }
        }
      }
    }

    walk(slide);
    return {
      width: SLIDE_W,
      height: SLIDE_H,
      bg: slideBg,
      grad: slideGrad,
      items: items
    };
  }

  var slides = slideEls.map(extractSlide);
  var out = document.createElement('script');
  out.id = 'dom-layout';
  out.type = 'application/json';
  out.textContent = JSON.stringify({ slides: slides });
  document.body.appendChild(out);
})();
"""


def find_browser(explicit_path: str | None = None) -> str:
    """Locate headless Edge or Chrome across Windows, macOS, and Linux."""
    if explicit_path:
        p = Path(explicit_path)
        if p.exists():
            return str(p)
        resolved = shutil.which(explicit_path)
        if resolved:
            return resolved
        raise FileNotFoundError(f"Browser executable not found: {explicit_path}")

    system = platform.system()
    candidates: list[str] = []
    if system == "Windows":
        local_app = os.environ.get("LOCALAPPDATA", "")
        candidates.extend([
            r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
            r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
            os.path.join(local_app, r"Microsoft\Edge\Application\msedge.exe") if local_app else "",
            r"C:\Program Files\Google\Chrome\Application\chrome.exe",
            r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
            os.path.join(local_app, r"Google\Chrome\Application\chrome.exe") if local_app else "",
        ])
        for cmd_name in ("msedge", "chrome", "chromium"):
            found = shutil.which(cmd_name)
            if found:
                candidates.append(found)
    elif system == "Darwin":
        candidates.extend([
            "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
            "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
            "/Applications/Chromium.app/Contents/MacOS/Chromium",
            "/Applications/Brave Browser.app/Contents/MacOS/Brave Browser",
        ])
    else:
        for cmd_name in ("google-chrome", "chromium", "chromium-browser", "microsoft-edge"):
            found = shutil.which(cmd_name)
            if found:
                candidates.append(found)

    for cand in candidates:
        if cand and Path(cand).exists():
            return cand

    raise FileNotFoundError(
        "No supported Chromium/Edge browser found. Install Microsoft Edge or Google Chrome, "
        "or pass --browser /path/to/browser."
    )


def px_to_in(px: float) -> float:
    return px / 96.0


def rgb(c: dict[str, Any]) -> RGBColor:
    return RGBColor(int(c["r"]), int(c["g"]), int(c["b"]))


def set_color_with_alpha(parent_el: etree._Element, col: dict[str, Any]) -> etree._Element:
    srgb = etree.SubElement(
        parent_el,
        qn("a:srgbClr"),
        val=f"{int(col['r']):02X}{int(col['g']):02X}{int(col['b']):02X}",
    )
    a = float(col.get("a", 1.0))
    if 0.01 < a < 0.99:
        etree.SubElement(srgb, qn("a:alpha"), val=str(int(round(a * 100000))))
    return srgb


def set_solid_fill_alpha(shape: Any, col: dict[str, Any]) -> None:
    a = float(col.get("a", 1.0))
    if a >= 0.99:
        shape.fill.solid()
        shape.fill.fore_color.rgb = rgb(col)
        return
    spPr = shape._element.spPr
    for tag in ("a:noFill", "a:solidFill", "a:gradFill"):
        el = spPr.find(qn(tag))
        if el is not None:
            spPr.remove(el)
    solidFill = etree.Element(qn("a:solidFill"))
    prstGeom = spPr.find(qn("a:prstGeom"))
    if prstGeom is not None:
        prstGeom.addnext(solidFill)
    else:
        spPr.insert(0, solidFill)
    set_color_with_alpha(solidFill, col)


def set_ea_font(run: Any, font_name: str = "Microsoft YaHei") -> None:
    run.font.name = font_name
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = etree.SubElement(rPr, qn("a:ea"))
    ea.set("typeface", font_name)


def disable_shadow(shape: Any) -> None:
    shape.shadow.inherit = False
    spPr = shape._element.spPr
    eff = spPr.find(qn("a:effectLst"))
    if eff is not None:
        spPr.remove(eff)
    etree.SubElement(spPr, qn("a:effectLst"))


def set_gradient_fill(shape: Any, grad: dict[str, Any]) -> None:
    spPr = shape._element.spPr
    for tag in ("a:noFill", "a:solidFill", "a:gradFill"):
        el = spPr.find(qn(tag))
        if el is not None:
            spPr.remove(el)
    gradFill = etree.Element(qn("a:gradFill"))
    prstGeom = spPr.find(qn("a:prstGeom"))
    if prstGeom is not None:
        prstGeom.addnext(gradFill)
    else:
        spPr.insert(0, gradFill)
    gsLst = etree.SubElement(gradFill, qn("a:gsLst"))
    for pos, col in ((0, grad["start"]), (100000, grad["end"])):
        gs = etree.SubElement(gsLst, qn("a:gs"), pos=str(pos))
        set_color_with_alpha(gs, col)
    ooxml_deg = (float(grad.get("angle", 90)) - 90.0) % 360.0
    etree.SubElement(gradFill, qn("a:lin"), ang=str(int(round(ooxml_deg * 60000))), scaled="1")


def apply_line_dash(ln_el: etree._Element | None, style: str | None) -> None:
    if ln_el is None or not style or style == "solid":
        return
    dash_map = {
        "dashed": "dash",
        "dotted": "sysDot",
    }
    prst_val = dash_map.get(style.lower())
    if not prst_val:
        return
    old = ln_el.find(qn("a:prstDash"))
    if old is not None:
        ln_el.remove(old)
    etree.SubElement(ln_el, qn("a:prstDash"), val=prst_val)


def set_cell_margins(cell: Any, left: int = 8, right: int = 8, top: int = 3, bottom: int = 3) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.set("marL", str(int(px_to_in(left) * 914400)))
    tcPr.set("marR", str(int(px_to_in(right) * 914400)))
    tcPr.set("marT", str(int(px_to_in(top) * 914400)))
    tcPr.set("marB", str(int(px_to_in(bottom) * 914400)))


def set_cell_border(cell: Any, color_hex: str = "E2E8F0", width_pt: float = 0.6) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    w_emu = str(int(width_pt * 12700))
    for edge in ("lnL", "lnR", "lnT", "lnB"):
        old = tcPr.find(qn(f"a:{edge}"))
        if old is not None:
            tcPr.remove(old)
        ln = etree.SubElement(tcPr, qn(f"a:{edge}"), w=w_emu, cap="flat", cmpd="sng", algn="ctr")
        sf = etree.SubElement(ln, qn("a:solidFill"))
        etree.SubElement(sf, qn("a:srgbClr"), val=color_hex)


def resolve_image_stream(src: str, base_dir: Path) -> io.BytesIO | Path | None:
    if not src:
        return None
    if src.startswith("data:image/"):
        match = re.match(r"data:image/[^;]+;base64,(.+)", src, re.DOTALL)
        if not match:
            return None
        return io.BytesIO(base64.b64decode(match.group(1)))
    if src.startswith("file://"):
        parsed = urlparse(src)
        local_path = unquote(parsed.path)
        if platform.system() == "Windows" and re.match(r"^/[A-Za-z]:", local_path):
            local_path = local_path[1:]
        p = Path(local_path)
        return p if p.exists() else None
    if src.startswith("http://") or src.startswith("https://"):
        return None
    rel = (base_dir / src).resolve()
    return rel if rel.exists() else None


def build_override_css(
    width: int,
    height: int,
    slide_selector: str,
    no_header: bool,
    hide_selectors: list[str],
    isolated_index: int | None = None,
) -> str:
    hidden = [".float-tools"]
    if no_header:
        hidden.append(".slide-head")
    hidden.extend(hide_selectors)
    hide_css = ", ".join(hidden) + " { display: none !important; }\n"

    iso_css = ""
    if isolated_index is not None:
        iso_css = f"""
    body {{ width: {width}px !important; height: {height}px !important; overflow: hidden !important; }}
    {slide_selector} {{ display: none !important; }}
    {slide_selector}[data-active-slide="1"] {{ display: flex !important; }}
"""
    return f"""
  <style id="html-to-pptx-override">
    html, body {{ background: #FFFFFF !important; margin: 0 !important; padding: 0 !important; }}
    {hide_css}
    .stage {{ padding: 0 !important; min-height: 0 !important; display: block !important; background: #FFFFFF !important; }}
    .slide-viewport {{ width: {width}px !important; height: auto !important; border-radius: 0 !important; box-shadow: none !important; margin: 0 !important; }}
    {slide_selector} {{ width: {width}px !important; height: {height}px !important; transform: none !important; }}
    {iso_css}
  </style>
"""


def inject_html(html_text: str, override_css: str, extra_js: str = "", base_href: str | None = None) -> str:
    base_tag = f'<base href="{base_href}">' if base_href and "<base " not in html_text.lower() else ""
    head_payload = f"{base_tag}\n{override_css}\n</head>"
    if "</head>" in html_text.lower():
        html_text = re.sub(r"</head>", lambda _: head_payload, html_text, count=1, flags=re.IGNORECASE)
    else:
        html_text = f"<head>{base_tag}{override_css}</head>{html_text}"

    if extra_js:
        script_tag = f"<script>{extra_js}</script></body>"
        if "</body>" in html_text.lower():
            html_text = re.sub(r"</body>", lambda _: script_tag, html_text, count=1, flags=re.IGNORECASE)
        else:
            html_text = f"{html_text}<script>{extra_js}</script>"
    return html_text


def extract_slides_layout(
    html_path: Path,
    browser_path: str,
    slide_selector: str,
    width: int,
    height: int,
    no_header: bool,
    hide_selectors: list[str],
    png_dir: Path | None,
    file_index: int,
) -> list[dict[str, Any]]:
    raw_html = html_path.read_text(encoding="utf-8")
    base_href = html_path.resolve().parent.as_uri().rstrip("/") + "/"

    collector_js = (
        COLLECTOR_JS_TEMPLATE
        .replace("__SLIDE_SELECTOR__", json.dumps(slide_selector))
        .replace("__SLIDE_W__", str(width))
        .replace("__SLIDE_H__", str(height))
    )

    with tempfile.TemporaryDirectory(prefix="html2pptx_") as tmp_dir_str:
        tmp_dir = Path(tmp_dir_str)
        dom_html = tmp_dir / "measure.html"
        override_css = build_override_css(width, height, slide_selector, no_header, hide_selectors)
        dom_html.write_text(inject_html(raw_html, override_css, collector_js, base_href), encoding="utf-8")

        prof = tmp_dir / "browser_prof"
        cmd = [
            browser_path,
            "--headless",
            "--no-sandbox",
            "--disable-gpu",
            f"--window-size={width},{height}",
            f"--user-data-dir={prof}",
            "--dump-dom",
            dom_html.as_uri(),
        ]
        res = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=45)
        m = re.search(r'<script id="dom-layout" type="application/json">(.*?)</script>', res.stdout, re.DOTALL)
        if not m:
            raise RuntimeError(
                f"Failed to extract DOM layout from {html_path.name}. "
                f"Check selector '{slide_selector}' or browser stderr: {res.stderr[:400]}"
            )
        payload = json.loads(m.group(1))
        slides_data: list[dict[str, Any]] = payload.get("slides", [])

        if png_dir and slides_data:
            png_dir.mkdir(parents=True, exist_ok=True)
            for s_idx in range(len(slides_data)):
                iso_js = f"""
                (function () {{
                  var list = document.querySelectorAll({json.dumps(slide_selector)});
                  if (list.length === 0) return;
                  var target = list[{s_idx}];
                  if (target) target.setAttribute('data-active-slide', '1');
                }})();
                """
                iso_css = build_override_css(width, height, slide_selector, no_header, hide_selectors, isolated_index=s_idx)
                shot_html = tmp_dir / f"shot_{s_idx}.html"
                shot_html.write_text(inject_html(raw_html, iso_css, iso_js, base_href), encoding="utf-8")
                shot_prof = tmp_dir / f"shot_prof_{s_idx}"
                out_png = png_dir / f"{html_path.stem}_slide{s_idx + 1}.png"
                if len(slides_data) == 1 and file_index >= 0:
                    out_png = png_dir / f"{html_path.stem}.png"
                shot_cmd = [
                    browser_path,
                    "--headless",
                    "--no-sandbox",
                    "--disable-gpu",
                    "--hide-scrollbars",
                    "--force-device-scale-factor=2",
                    f"--window-size={width},{height}",
                    f"--user-data-dir={shot_prof}",
                    f"--screenshot={out_png}",
                    shot_html.as_uri(),
                ]
                subprocess.run(shot_cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=45)
                if out_png.exists():
                    print(f"PNG: {out_png}")

        return slides_data


def font_size_pt(size_px: float) -> Pt:
    if size_px >= 20:
        factor = 0.66
    elif size_px <= 11:
        factor = 0.66
    else:
        factor = 0.67
    return Pt(round(size_px * factor, 1))


def add_runs_to_text_frame(tf: Any, runs: list[dict[str, Any]], align: int, line_spacing: float, font_name: str) -> None:
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = line_spacing

    for rn in runs:
        parts = rn["text"].split("\n")
        for idx, part in enumerate(parts):
            if idx > 0:
                p = tf.add_paragraph()
                p.alignment = align
                p.line_spacing = line_spacing
            if not part:
                continue
            run = p.add_run()
            run.text = part
            run.font.size = font_size_pt(float(rn.get("sizePx", 12)))
            run.font.bold = bool(rn.get("bold", False))
            run.font.italic = bool(rn.get("italic", False))
            run.font.color.rgb = rgb(rn["color"])
            set_ea_font(run, font_name)


def render_slide_to_pptx(
    prs: Presentation,
    slide_data: dict[str, Any],
    base_dir: Path,
    font_name: str,
) -> int:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide_w = float(slide_data.get("width", 1280))
    slide_h = float(slide_data.get("height", 720))

    if slide_data.get("grad") or slide_data.get("bg"):
        bg_shape = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(px_to_in(slide_w)), Inches(px_to_in(slide_h))
        )
        disable_shadow(bg_shape)
        bg_shape.line.fill.background()
        if slide_data.get("grad"):
            set_gradient_fill(bg_shape, slide_data["grad"])
        elif slide_data.get("bg"):
            set_solid_fill_alpha(bg_shape, slide_data["bg"])

    items = slide_data.get("items", [])
    for it in items:
        kind = it["kind"]
        if kind == "rect":
            w_in = max(px_to_in(it["w"]), 0.005)
            h_in = max(px_to_in(it["h"]), 0.005)
            rad = float(it.get("radius", 0))
            shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rad > 0.5 else MSO_SHAPE.RECTANGLE
            shp = slide.shapes.add_shape(
                shape_type,
                Inches(px_to_in(it["x"])),
                Inches(px_to_in(it["y"])),
                Inches(w_in),
                Inches(h_in),
            )
            disable_shadow(shp)
            if rad > 0.5:
                shp.adjustments[0] = min(0.5, rad / max(min(it["w"], it["h"]), 1.0))

            if it.get("grad"):
                set_gradient_fill(shp, it["grad"])
            elif it.get("bg"):
                set_solid_fill_alpha(shp, it["bg"])
            else:
                shp.fill.background()

            if it.get("borderW", 0) > 0.2 and it.get("borderC"):
                shp.line.color.rgb = rgb(it["borderC"])
                shp.line.width = Pt(it["borderW"] * 0.75)
                apply_line_dash(shp._element.spPr.find(qn("a:ln")), it.get("borderS"))
            else:
                shp.line.fill.background()

        elif kind == "line":
            x1, y1, x2, y2 = it["x1"], it["y1"], it["x2"], it["y2"]
            lw = max(float(it.get("w", 1)), 0.75)
            if abs(y1 - y2) <= 1.0:
                shp = slide.shapes.add_shape(
                    MSO_SHAPE.RECTANGLE,
                    Inches(px_to_in(x1)),
                    Inches(px_to_in(y1 - lw / 2)),
                    Inches(max(px_to_in(x2 - x1), 0.01)),
                    Pt(lw * 0.75),
                )
            else:
                shp = slide.shapes.add_shape(
                    MSO_SHAPE.RECTANGLE,
                    Inches(px_to_in(x1 - lw / 2)),
                    Inches(px_to_in(y1)),
                    Pt(lw * 0.75),
                    Inches(max(px_to_in(y2 - y1), 0.01)),
                )
            disable_shadow(shp)
            set_solid_fill_alpha(shp, it["color"])
            shp.line.fill.background()

        elif kind == "image":
            stream = resolve_image_stream(it.get("src", ""), base_dir)
            if stream is not None:
                slide.shapes.add_picture(
                    str(stream) if isinstance(stream, Path) else stream,
                    Inches(px_to_in(it["x"])),
                    Inches(px_to_in(it["y"])),
                    width=Inches(max(px_to_in(it["w"]), 0.05)),
                    height=Inches(max(px_to_in(it["h"]), 0.05)),
                )

        elif kind == "table":
            rows = it.get("rows", [])
            if not rows:
                continue
            nrows = len(rows)
            ncols = len(rows[0]["cells"])
            tbl_shape = slide.shapes.add_table(
                nrows,
                ncols,
                Inches(px_to_in(it["x"])),
                Inches(px_to_in(it["y"])),
                Inches(px_to_in(it["w"])),
                Inches(px_to_in(it["h"])),
            )
            tbl = tbl_shape.table
            for idx, cw in enumerate(it["colWidths"]):
                if idx < ncols:
                    tbl.columns[idx].width = Inches(px_to_in(cw))

            for r_i, row in enumerate(rows):
                tbl.rows[r_i].height = Inches(px_to_in(row["height"]))
                for c_i, cinfo in enumerate(row["cells"]):
                    cell = tbl.cell(r_i, c_i)
                    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                    set_cell_margins(cell, 8, 8, 3, 3)
                    set_cell_border(cell, "E2E8F0", 0.6)
                    if cinfo.get("bg"):
                        cell.fill.solid()
                        cell.fill.fore_color.rgb = rgb(cinfo["bg"])
                    else:
                        cell.fill.solid()
                        cell.fill.fore_color.rgb = RGBColor(255, 255, 255)

                    c_align_str = cinfo.get("align", "left")
                    c_align = PP_ALIGN.CENTER if c_align_str == "center" else (
                        PP_ALIGN.RIGHT if c_align_str == "right" else PP_ALIGN.LEFT
                    )
                    add_runs_to_text_frame(cell.text_frame, cinfo.get("runs", []), c_align, 1.18, font_name)

        elif kind == "text":
            x = float(it["x"])
            y = float(it["y"])
            orig_w = float(it["w"])
            cushion = 12.0 if orig_w < 360 else 10.0
            align = it.get("align", "left")

            if align == "center":
                x = max(0.0, x - cushion / 2.0)
            elif align == "right":
                x = max(0.0, x - cushion)

            w = min(orig_w + cushion, max(slide_w - x, orig_w))
            h = float(it["h"]) + 4.0

            tb = slide.shapes.add_textbox(
                Inches(px_to_in(x)),
                Inches(px_to_in(y)),
                Inches(px_to_in(w)),
                Inches(px_to_in(h)),
            )
            tf = tb.text_frame
            tf.word_wrap = True
            tf.margin_left = Emu(0)
            tf.margin_right = Emu(0)
            tf.margin_top = Emu(0)
            tf.margin_bottom = Emu(0)
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE if it.get("valign") == "middle" else MSO_ANCHOR.TOP

            pp_align = PP_ALIGN.CENTER if align == "center" else (
                PP_ALIGN.RIGHT if align == "right" else PP_ALIGN.LEFT
            )
            max_px = max(float(r.get("sizePx", 12)) for r in it["runs"])
            lh_ratio = min(max(float(it.get("lineHeightPx", max_px * 1.25)) / max(max_px, 1.0), 1.05), 1.35)
            add_runs_to_text_frame(tf, it["runs"], pp_align, lh_ratio, font_name)

    return len(slide.shapes)


def export_pptx_preview(pptx_path: Path, preview_dir: Path) -> None:
    """Export rendered slide PNGs from the generated .pptx for visual QA."""
    preview_dir.mkdir(parents=True, exist_ok=True)
    system = platform.system()
    if system == "Windows":
        ps_script = (
            "$app = New-Object -ComObject PowerPoint.Application; "
            f"$pres = $app.Presentations.Open('{pptx_path.resolve()}', $true, $false, $false); "
            "$i = 1; "
            "foreach ($s in $pres.Slides) { "
            f"  $out = Join-Path '{preview_dir.resolve()}' ('{pptx_path.stem}_preview_slide' + $i + '.png'); "
            "  $s.Export($out, 'PNG', 1920, 1080); "
            "  Write-Output ('PREVIEW: ' + $out); "
            "  $i++ "
            "} "
            "$pres.Close(); $app.Quit()"
        )
        res = subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps_script],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=90,
        )
        if res.returncode == 0:
            for line in res.stdout.splitlines():
                if line.strip():
                    print(line.strip())
            return
        print(
            "[WARN] PowerPoint COM preview export unavailable or blocked in this environment; "
            f"skipping preview ({res.stderr.strip()[:200]}).",
            file=sys.stderr,
        )
        return

    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    pdftoppm = shutil.which("pdftoppm")
    if soffice and pdftoppm:
        with tempfile.TemporaryDirectory(prefix="pptx_prev_") as td:
            td_path = Path(td)
            subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(td_path), str(pptx_path)], check=True)
            pdf_file = td_path / f"{pptx_path.stem}.pdf"
            if pdf_file.exists():
                subprocess.run([pdftoppm, "-png", "-r", "150", str(pdf_file), str(preview_dir / f"{pptx_path.stem}_preview_slide")], check=True)
                print(f"PREVIEW exported to {preview_dir}")
                return
    print("[WARN] Neither PowerPoint COM nor LibreOffice+pdftoppm found; skipping PPTX preview.", file=sys.stderr)


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Convert controlled 16:9 HTML slide(s) into a native editable PowerPoint (.pptx) deck."
    )
    parser.add_argument("inputs", nargs="+", help="One or more HTML files to convert and merge in order.")
    parser.add_argument("-o", "--output", help="Output .pptx path (defaults to <first_input>.pptx).")
    parser.add_argument("--slide-selector", default=".slide", help="CSS selector for each slide root (default: .slide).")
    parser.add_argument("--width", type=int, default=1280, help="Slide width in CSS px (default: 1280).")
    parser.add_argument("--height", type=int, default=720, help="Slide height in CSS px (default: 720).")
    parser.add_argument("--no-header", action="store_true", help="Hide .slide-head before converting (body-only paste mode).")
    parser.add_argument("--hide-selector", action="append", default=[], help="Additional CSS selector(s) to hide.")
    parser.add_argument("--font", default="Microsoft YaHei", help="Default font family for text runs (default: Microsoft YaHei).")
    parser.add_argument("--browser", help="Explicit path to Edge or Chrome binary.")
    parser.add_argument("--png-dir", help="Optional directory to export 2x HiDPI browser PNGs per slide.")
    parser.add_argument("--preview-dir", help="Optional directory to export PowerPoint/LibreOffice rendered PPTX PNGs.")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    input_paths = [Path(p).resolve() for p in args.inputs]
    for p in input_paths:
        if not p.exists():
            print(f"[ERROR] Input HTML not found: {p}", file=sys.stderr)
            return 1

    out_pptx = Path(args.output).resolve() if args.output else input_paths[0].with_suffix(".pptx")
    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    png_dir = Path(args.png_dir).resolve() if args.png_dir else None
    preview_dir = Path(args.preview_dir).resolve() if args.preview_dir else None

    browser_path = find_browser(args.browser)

    prs = Presentation()
    prs.slide_width = Inches(px_to_in(args.width))
    prs.slide_height = Inches(px_to_in(args.height))

    total_slides = 0
    for f_idx, html_path in enumerate(input_paths):
        slides_data = extract_slides_layout(
            html_path=html_path,
            browser_path=browser_path,
            slide_selector=args.slide_selector,
            width=args.width,
            height=args.height,
            no_header=args.no_header,
            hide_selectors=args.hide_selector,
            png_dir=png_dir,
            file_index=f_idx,
        )
        for s_idx, s_data in enumerate(slides_data):
            shapes_count = render_slide_to_pptx(prs, s_data, html_path.parent, args.font)
            total_slides += 1
            print(
                f"Slide {total_slides} ({html_path.name} #{s_idx + 1}): "
                f"shapes={shapes_count}, dom_items={len(s_data.get('items', []))}"
            )

    prs.save(str(out_pptx))
    print(f"OK: Saved {total_slides} slide(s) to {out_pptx}")

    if preview_dir:
        export_pptx_preview(out_pptx, preview_dir)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

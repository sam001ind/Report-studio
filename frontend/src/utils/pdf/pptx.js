/** Reads a PowerPoint file (.pptx) and lays each slide out as HTML, ready for htmlToPdf. */
import { escapeHtml } from './htmlToPdf';

const EMU_PER_PX = 9525;
const MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp' };

const kids = (el, name) => (el ? [...el.children].filter((c) => c.localName === name) : []);
const kid = (el, ...path) => path.reduce((node, name) => kids(node, name)[0], el);
const num = (el, attr, fallback = 0) => {
  const v = Number(el?.getAttribute(attr));
  return el?.hasAttribute(attr) && Number.isFinite(v) ? v : fallback;
};
const relId = (el, name) => el?.getAttribute(`r:${name}`) || el?.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', name);

const shade = (hex, node) => {
  let [r, g, b] = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255);
  let alpha = 1;
  for (const c of node.children) {
    const v = num(c, 'val', 100000) / 100000;
    if (c.localName === 'lumMod' || c.localName === 'shade') [r, g, b] = [r * v, g * v, b * v];
    else if (c.localName === 'lumOff') [r, g, b] = [r + v, g + v, b + v];
    else if (c.localName === 'tint') [r, g, b] = [1 - (1 - r) * v, 1 - (1 - g) * v, 1 - (1 - b) * v];
    else if (c.localName === 'alpha') alpha = v;
  }
  const byte = (v) => Math.round(Math.min(1, Math.max(0, v)) * 255);
  return `rgba(${byte(r)},${byte(g)},${byte(b)},${alpha})`;
};

export const readPptx = async (buffer) => {
  const { default: JSZip } = await import('jszip');
  let zip;
  try {
    zip = await JSZip.loadAsync(buffer);
  } catch {
    throw new Error('This is not a .pptx file. For an old .ppt file, open it in PowerPoint and save it as .pptx first.');
  }
  const parse = async (path) => {
    const file = zip.file(path);
    return file ? new DOMParser().parseFromString(await file.async('string'), 'application/xml') : null;
  };
  const relsOf = async (path) => {
    const at = path.lastIndexOf('/');
    const doc = await parse(`${path.slice(0, at)}/_rels/${path.slice(at + 1)}.rels`);
    const map = {};
    for (const r of doc ? doc.getElementsByTagName('Relationship') : []) {
      if (r.getAttribute('TargetMode') === 'External') continue;
      const target = r.getAttribute('Target');
      map[r.getAttribute('Id')] = {
        type: r.getAttribute('Type').split('/').pop(),
        path: target.startsWith('/') ? target.slice(1) : new URL(target, `http://x/${path.slice(0, at)}/`).pathname.slice(1)
      };
    }
    return map;
  };
  const target = (rels, type) => Object.values(rels).find((r) => r.type === type)?.path;

  const presentation = await parse('ppt/presentation.xml');
  if (!presentation) throw new Error('No slides were found in this file.');
  const presentationRels = await relsOf('ppt/presentation.xml');
  const size = presentation.getElementsByTagNameNS('*', 'sldSz')[0];
  const width = num(size, 'cx', 12192000) / EMU_PER_PX;
  const height = num(size, 'cy', 6858000) / EMU_PER_PX;

  const mediaCache = new Map();
  const media = async (path) => {
    if (!mediaCache.has(path)) {
      const type = MIME[path.split('.').pop().toLowerCase()];
      const file = zip.file(path);
      mediaCache.set(path, file && type ? `data:${type};base64,${await file.async('base64')}` : '');
    }
    return mediaCache.get(path);
  };

  const layers = new Map();
  const loadPart = async (path) => {
    if (!path) return null;
    if (!layers.has(path)) layers.set(path, { path, doc: await parse(path), rels: await relsOf(path) });
    return layers.get(path);
  };

  const slides = [];
  let unsupported = 0;
  for (const id of presentation.getElementsByTagNameNS('*', 'sldId')) {
    const slide = await loadPart(presentationRels[relId(id, 'id')]?.path);
    if (!slide?.doc || slide.doc.documentElement.getAttribute('show') === '0') continue;
    const layout = await loadPart(target(slide.rels, 'slideLayout'));
    const master = await loadPart(target(layout?.rels || {}, 'slideMaster'));
    const theme = (await loadPart(target(master?.rels || {}, 'theme')))?.doc;
    const scheme = theme?.getElementsByTagNameNS('*', 'clrScheme')[0];
    const colourMap = master?.doc?.getElementsByTagNameNS('*', 'clrMap')[0];
    const themeFont = (kind) => theme?.getElementsByTagNameNS('*', `${kind}Font`)[0]?.getElementsByTagNameNS('*', 'latin')[0]?.getAttribute('typeface');

    const colour = (holder) => {
      const node = holder?.firstElementChild && ['srgbClr', 'schemeClr', 'sysClr', 'prstClr'].includes(holder.firstElementChild.localName)
        ? holder.firstElementChild
        : null;
      if (!node) return '';
      if (node.localName === 'srgbClr') return shade(node.getAttribute('val'), node);
      if (node.localName === 'sysClr') return shade(node.getAttribute('lastClr') || '000000', node);
      if (node.localName === 'prstClr') return node.getAttribute('val');
      const name = colourMap?.getAttribute(node.getAttribute('val')) || node.getAttribute('val');
      const base = kid(scheme, name)?.firstElementChild;
      return base ? shade((base.localName === 'sysClr' ? base.getAttribute('lastClr') : base.getAttribute('val')) || '000000', node) : '';
    };
    const fillOf = async (props, rels) => {
      if (!props) return '';
      if (kid(props, 'noFill')) return 'background:none;';
      const solid = kid(props, 'solidFill');
      if (solid) return colour(solid) ? `background:${colour(solid)};` : '';
      const gradient = kid(props, 'gradFill');
      if (gradient) {
        const stops = kids(kid(gradient, 'gsLst'), 'gs').map((gs) => `${colour(gs)} ${num(gs, 'pos') / 1000}%`);
        const angle = num(kid(gradient, 'lin'), 'ang') / 60000 + 90;
        return stops.length > 1 ? `background:linear-gradient(${angle}deg,${stops.join(',')});` : '';
      }
      const picture = relId(kid(props, 'blipFill', 'blip'), 'embed');
      if (picture && rels[picture]) {
        const url = await media(rels[picture].path);
        return url ? `background:url(${url}) center/100% 100% no-repeat;` : '';
      }
      return '';
    };

    const placeholder = (shape) => {
      const ph = [...shape.getElementsByTagNameNS('*', 'ph')][0];
      return ph ? { type: ph.getAttribute('type') || 'body', idx: ph.getAttribute('idx') } : null;
    };
    const inherited = (ph) => {
      if (!ph) return [];
      const same = (a, b) => a === b || (['title', 'ctrTitle'].includes(a) && ['title', 'ctrTitle'].includes(b)) || (a === 'subTitle' && b === 'body');
      const pick = (part, byIdx) => {
        const shapes = part?.doc ? [...part.doc.getElementsByTagNameNS('*', 'sp')] : [];
        return shapes.find((s) => byIdx && ph.idx && placeholder(s)?.idx === ph.idx) || shapes.find((s) => placeholder(s) && same(ph.type, placeholder(s).type));
      };
      return [pick(layout, true), pick(master, false)].filter(Boolean);
    };
    const masterStyle = (ph) => {
      const styles = kid(master?.doc?.documentElement, 'txStyles');
      if (!ph) return kid(presentation.documentElement, 'defaultTextStyle');
      if (['title', 'ctrTitle'].includes(ph.type)) return kid(styles, 'titleStyle');
      return ['dt', 'ftr', 'sldNum'].includes(ph.type) ? kid(styles, 'otherStyle') : kid(styles, 'bodyStyle');
    };

    const textHtml = (body, ph, parents, slideNumber, shapeColour = '') => {
      if (!body) return '';
      const isTitle = ph && ['title', 'ctrTitle'].includes(ph.type);
      const autofit = num(kid(kid(body, 'bodyPr'), 'normAutofit'), 'fontScale', 100000) / 100000;
      const counters = [];
      return kids(body, 'p')
        .map((p) => {
          const pPr = kid(p, 'pPr');
          const level = num(pPr, 'lvl');
          const levelName = `lvl${level + 1}pPr`;
          const chain = [
            pPr,
            kid(kid(body, 'lstStyle'), levelName),
            ...parents.map((s) => kid(kid(kid(s, 'txBody'), 'lstStyle'), levelName)),
            kid(masterStyle(ph), levelName)
          ].filter(Boolean);
          const fromChain = (read) => {
            for (const c of chain) {
              const v = read(c);
              if (v !== undefined && v !== null && v !== '') return v;
            }
            return undefined;
          };
          const align = { ctr: 'center', r: 'right', just: 'justify' }[fromChain((c) => c.getAttribute('algn'))] || 'left';
          const defaults = {
            size: fromChain((c) => kid(c, 'defRPr')?.getAttribute('sz')) || 1800,
            bold: fromChain((c) => kid(c, 'defRPr')?.getAttribute('b')),
            colour: shapeColour || fromChain((c) => colour(kid(c, 'defRPr', 'solidFill')))
          };
          const runs = [...p.children]
            .map((r) => {
              if (r.localName === 'br') return '<br/>';
              if (r.localName !== 'r' && r.localName !== 'fld') return '';
              const rPr = kid(r, 'rPr');
              const isNumber = r.localName === 'fld' && r.getAttribute('type') === 'slidenum';
              const text = isNumber ? String(slideNumber) : kid(r, 't')?.textContent || '';
              const sizePx = (Number(rPr?.getAttribute('sz') || defaults.size) / 100) * autofit * (96 / 72);
              const face = kid(rPr, 'latin')?.getAttribute('typeface');
              const family = face && !face.startsWith('+') ? face : themeFont(isTitle ? 'major' : 'minor') || 'Calibri';
              const bold = (rPr?.getAttribute('b') ?? defaults.bold) === '1';
              const shift = num(rPr, 'baseline');
              const style = [
                `font-size:${(shift ? sizePx * 0.66 : sizePx).toFixed(1)}px`,
                `font-family:'${family.replace(/['"<>&;]/g, '')}',Calibri,Carlito,Arial,sans-serif`,
                bold ? 'font-weight:700' : 'font-weight:400',
                rPr?.getAttribute('i') === '1' ? 'font-style:italic' : '',
                rPr?.getAttribute('u') && rPr.getAttribute('u') !== 'none' ? 'text-decoration:underline' : '',
                shift ? `vertical-align:${shift > 0 ? 'super' : 'sub'}` : '',
                `color:${colour(kid(rPr, 'solidFill')) || defaults.colour || '#000'}`
              ].filter(Boolean).join(';');
              return `<span style="${escapeHtml(style)}">${escapeHtml(text)}</span>`;
            })
            .join('');
          let bullet = '';
          const marker = chain.find((c) => kid(c, 'buNone') || kid(c, 'buChar') || kid(c, 'buAutoNum'));
          if (marker && !kid(marker, 'buNone') && runs) {
            if (kid(marker, 'buAutoNum')) {
              counters[level] = (counters[level] || 0) + 1;
              bullet = `${counters[level]}.`;
            } else {
              const char = kid(marker, 'buChar').getAttribute('char');
              bullet = /[\uE000-\uF8FF§vØü]/.test(char) ? '•' : char;
            }
          }
          const indent = num({ getAttribute: () => fromChain((c) => c.getAttribute('marL')) ?? '0', hasAttribute: () => true }, 'marL') / EMU_PER_PX;
          const linePx = ((Number(defaults.size) / 100) * autofit * 96) / 72;
          const spacing = num(kid(fromChain((c) => (kid(c, 'spcBef') ? c : null)), 'spcBef')?.firstElementChild, 'val');
          const before = spacing > 2000 ? (spacing / 100000) * linePx : (spacing / 100) * (96 / 72);
          return `<div style="text-align:${align};padding-left:${indent}px;margin-top:${before.toFixed(1)}px;position:relative;min-height:${linePx.toFixed(1)}px;line-height:1.15">${
            bullet ? `<span style="position:absolute;left:${Math.max(0, indent - linePx)}px;font-size:${linePx.toFixed(1)}px;color:${defaults.colour || '#000'}">${escapeHtml(bullet)}</span>` : ''
          }${runs}</div>`;
        })
        .join('');
    };

    const number = slides.length + 1;
    const frameOf = (xfrm) => {
      const off = kid(xfrm, 'off');
      const ext = kid(xfrm, 'ext');
      return off && ext ? { x: num(off, 'x'), y: num(off, 'y'), w: num(ext, 'cx'), h: num(ext, 'cy'), rot: num(xfrm, 'rot') / 60000, flipH: xfrm.getAttribute('flipH') === '1', flipV: xfrm.getAttribute('flipV') === '1' } : null;
    };
    const draw = async (container, part, map, decorationOnly) => {
      let html = '';
      for (const el of container.children) {
        if (el.localName === 'AlternateContent') {
          html += await draw(kid(el, 'Fallback') || kid(el, 'Choice'), part, map, decorationOnly);
          continue;
        }
        if (!['sp', 'pic', 'cxnSp', 'graphicFrame', 'grpSp'].includes(el.localName)) continue;
        const ph = placeholder(el);
        if (decorationOnly && ph) continue;
        const parents = el.localName === 'sp' || el.localName === 'pic' ? inherited(ph) : [];
        const props = kid(el, 'spPr') || kid(el, 'grpSpPr');
        const box = frameOf(kid(props, 'xfrm') || kid(el, 'xfrm')) || parents.map((s) => frameOf(kid(s, 'spPr', 'xfrm'))).find(Boolean);
        if (el.localName === 'grpSp') {
          const xfrm = kid(props, 'xfrm');
          const inner = { x: num(kid(xfrm, 'chOff'), 'x'), y: num(kid(xfrm, 'chOff'), 'y'), w: num(kid(xfrm, 'chExt'), 'cx', box?.w || 1), h: num(kid(xfrm, 'chExt'), 'cy', box?.h || 1) };
          const sx = box ? box.w / (inner.w || 1) : 1;
          const sy = box ? box.h / (inner.h || 1) : 1;
          html += await draw(el, part, (b) => map(box ? { ...b, x: box.x + (b.x - inner.x) * sx, y: box.y + (b.y - inner.y) * sy, w: b.w * sx, h: b.h * sy } : b), decorationOnly);
          continue;
        }
        if (!box) continue;
        const b = map(box);
        const px = (v) => (v / EMU_PER_PX).toFixed(2);
        const line = kid(props, 'ln');
        const lineColour = colour(kid(line, 'solidFill')) || (kid(el, 'style', 'lnRef') && num(kid(el, 'style', 'lnRef'), 'idx') > 0 && !kid(line, 'noFill') ? colour(kid(el, 'style', 'lnRef')) : '');
        const lineWidth = Math.max(1, num(line, 'w', 9525) / EMU_PER_PX);
        const place = `position:absolute;left:${px(b.x)}px;top:${px(b.y)}px;width:${px(b.w)}px;height:${px(b.h)}px;box-sizing:border-box;${b.rot ? `transform:rotate(${b.rot}deg);` : ''}`;
        if (el.localName === 'cxnSp') {
          const [x2, y2] = [px(b.w), px(b.h)];
          html += `<svg xmlns="http://www.w3.org/2000/svg" style="${place}overflow:visible"><line x1="${b.flipH ? x2 : 0}" y1="${b.flipV ? y2 : 0}" x2="${b.flipH ? 0 : x2}" y2="${b.flipV ? 0 : y2}" stroke="${lineColour || '#000'}" stroke-width="${lineWidth}"/></svg>`;
          continue;
        }
        if (el.localName === 'pic') {
          const rel = part.rels[relId(kid(el, 'blipFill', 'blip'), 'embed')];
          const url = rel ? await media(rel.path) : '';
          if (!url) {
            unsupported += 1;
            continue;
          }
          const crop = kid(el, 'blipFill', 'srcRect');
          const [l, t, r, bt] = ['l', 't', 'r', 'b'].map((k) => num(crop, k) / 100000);
          const [iw, ih] = [1 / (1 - l - r || 1), 1 / (1 - t - bt || 1)];
          html += `<div style="${place}overflow:hidden"><img src="${url}" style="position:absolute;max-width:none;width:${iw * 100}%;height:${ih * 100}%;left:${-l * iw * 100}%;top:${-t * ih * 100}%${b.flipH ? ';transform:scaleX(-1)' : ''}"/></div>`;
          continue;
        }
        if (el.localName === 'graphicFrame') {
          const tbl = el.getElementsByTagNameNS('*', 'tbl')[0];
          if (!tbl) {
            unsupported += 1; // charts and SmartArt
            html += `<div style="${place}border:1px dashed #999;color:#666;font-size:14px;display:flex;align-items:center;justify-content:center">Chart or diagram not converted</div>`;
            continue;
          }
          const widths = kids(kid(tbl, 'tblGrid'), 'gridCol').map((c) => num(c, 'w') / EMU_PER_PX);
          let rows = '';
          for (const tr of kids(tbl, 'tr')) {
            let cells = '';
            for (const tc of kids(tr, 'tc')) {
              if (tc.getAttribute('hMerge') === '1' || tc.getAttribute('vMerge') === '1') continue;
              const fill = await fillOf(kid(tc, 'tcPr'), part.rels);
              cells += `<td colspan="${num(tc, 'gridSpan', 1)}" rowspan="${num(tc, 'rowSpan', 1)}" style="border:1px solid #7f7f7f;padding:4px 8px;vertical-align:${{ ctr: 'middle', b: 'bottom' }[kid(tc, 'tcPr')?.getAttribute('anchor')] || 'top'};${fill}">${textHtml(kid(tc, 'txBody'), null, [], number)}</td>`;
            }
            rows += `<tr style="height:${num(tr, 'h') / EMU_PER_PX}px">${cells}</tr>`;
          }
          html += `<div style="${place}"><table style="border-collapse:collapse;table-layout:fixed;width:${px(b.w)}px"><colgroup>${widths.map((w) => `<col style="width:${w}px"/>`).join('')}</colgroup><tbody>${rows}</tbody></table></div>`;
          continue;
        }
        let fill = await fillOf(props, part.rels);
        if (!fill) for (const s of parents) fill = fill || (await fillOf(kid(s, 'spPr'), part.rels));
        if (!fill && num(kid(el, 'style', 'fillRef'), 'idx') > 0) fill = `background:${colour(kid(el, 'style', 'fillRef'))};`;
        const shape = kid(props, 'prstGeom')?.getAttribute('prst');
        const radius = shape === 'ellipse' ? 'border-radius:50%;' : shape === 'roundRect' ? `border-radius:${px(Math.min(b.w, b.h) / 6)}px;` : '';
        const body = kid(el, 'txBody');
        const bodyProps = [kid(body, 'bodyPr'), ...parents.map((s) => kid(s, 'txBody', 'bodyPr'))].filter(Boolean);
        const attr = (name) => bodyProps.find((x) => x.hasAttribute(name))?.getAttribute(name);
        const inset = (name, d) => Number(attr(name) ?? d) / EMU_PER_PX;
        const anchor = { ctr: 'center', b: 'flex-end' }[attr('anchor')] || 'flex-start';
        const styleColour = colour(kid(el, 'style', 'fontRef'));
        const text = textHtml(body, ph, parents, number, ph ? '' : styleColour);
        html += `<div style="${escapeHtml(`${place}${fill}${radius}${lineColour ? `border:${lineWidth}px solid ${lineColour};` : ''}`)}display:flex;flex-direction:column;justify-content:${anchor};padding:${inset('tIns', 45720)}px ${inset('rIns', 91440)}px ${inset('bIns', 45720)}px ${inset('lIns', 91440)}px">${text}</div>`;
      }
      return html;
    };

    const identity = (b) => b;
    let background = '';
    for (const part of [slide, layout, master]) {
      const bg = kid(part?.doc?.documentElement, 'cSld', 'bg');
      if (!bg) continue;
      background = (await fillOf(kid(bg, 'bgPr'), part.rels)) || (kid(bg, 'bgRef') ? `background:${colour(kid(bg, 'bgRef'))};` : '');
      break;
    }
    let content = '';
    const showMaster = slide.doc.documentElement.getAttribute('showMasterSp') !== '0';
    if (showMaster && layout?.doc?.documentElement.getAttribute('showMasterSp') !== '0' && master?.doc) content += await draw(kid(master.doc.documentElement, 'cSld', 'spTree'), master, identity, true);
    if (showMaster && layout?.doc) content += await draw(kid(layout.doc.documentElement, 'cSld', 'spTree'), layout, identity, true);
    content += await draw(kid(slide.doc.documentElement, 'cSld', 'spTree'), slide, identity, false);
    slides.push(
      `<div class="${number > 1 ? 'page-break ' : ''}keep-together" style="${escapeHtml(background || 'background:#fff;')}position:relative;width:${width}px;height:${height}px;overflow:hidden">${content}</div>`
    );
  }
  if (!slides.length) throw new Error('No slides were found in this file.');
  return { html: slides.join(''), count: slides.length, width: (width * 72) / 96, height: (height * 72) / 96, unsupported };
};

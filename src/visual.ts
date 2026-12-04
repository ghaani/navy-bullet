import type powerbi from 'powerbi-visuals-api';
type DataViewMetadataColumn = powerbi.DataViewMetadataColumn;
type VisualConstructorOptions = powerbi.extensibility.visual.VisualConstructorOptions;
type VisualUpdateOptions = powerbi.extensibility.visual.VisualUpdateOptions;
type IVisualHost = powerbi.extensibility.visual.IVisualHost;
type FormattingSlice = powerbi.visuals.FormattingSlice;
type FormatComponent = typeof powerbi.visuals.FormattingComponent;
const controlType = {
    TextInput: 'TextInput' as FormatComponent['TextInput'],
    ToggleSwitch: 'ToggleSwitch' as FormatComponent['ToggleSwitch'],
    NumUpDown: 'NumUpDown' as FormatComponent['NumUpDown'],
    ColorPicker: 'ColorPicker' as FormatComponent['ColorPicker']
};

const NS = 'http://www.w3.org/2000/svg';
const FONT = 'Tahoma, Arial, sans-serif';
const defaults = {
    title: '', prefix: 'سقف', prefix2: 'هدف دوم', showTitle: true, showTargetLabel: true, persianNumbers: true, decimals: -1,
    actualFontSize: 0, titleFontSize: 0, targetFontSize: 0,
    maximum: 0, actualColor: '#0B304F', trackColor: '#E9EDF1', targetColor: '#FFCB10', target2Color: '#52799B', textColor: '#0B304F'
};
type Settings = typeof defaults;
type LabelKey = 'title' | 'prefix' | 'prefix2';
type ColorKey = 'actualColor' | 'trackColor' | 'targetColor' | 'target2Color' | 'textColor';
type FontSizeKey = 'actualFontSize' | 'titleFontSize' | 'targetFontSize';
type Datum = { value?: number; column?: DataViewMetadataColumn };
const clamp = (x: number, min: number, max: number) => Math.min(max, Math.max(x, min));
const finite = (x: unknown): x is number => typeof x === 'number' && Number.isFinite(x);

function svgEl<K extends keyof SVGElementTagNameMap>(tag: K, attrs: Record<string, string | number>, parent: SVGElement): SVGElementTagNameMap[K] {
    const el = document.createElementNS(NS, tag);
    for (const [key, value] of Object.entries(attrs)) el.setAttribute(key, String(value));
    parent.appendChild(el);
    return el;
}

// Recognize ordinary Power BI number and percent formats; percent literals do not imply scaling.
function mask(fmt?: string): string {
    return (fmt || '').replace(/"[^"]*"|'[^']*'|\\.|\[[^\]]*\]/g, '').split(';')[0];
}
function percent(fmt?: string): boolean { return mask(fmt).includes('%'); }
function fmtValue(value: number | undefined, fmt: string | undefined, s: Settings): string {
    if (value === undefined) return '—';
    const isPercent = percent(fmt);
    const decimals = /[.٫]([0#]+)/.exec(mask(fmt))?.[1];
    const hasPattern = /[0#]/.test(mask(fmt));
    const max = s.decimals >= 0 ? s.decimals : decimals?.length ?? (hasPattern ? 0 : 2);
    const min = s.decimals >= 0 ? s.decimals : (decimals?.match(/0/g)?.length ?? 0);
    const options: Intl.NumberFormatOptions = {
        style: isPercent ? 'percent' : 'decimal',
        maximumFractionDigits: Math.min(max, 8), minimumFractionDigits: Math.min(min, 8),
        useGrouping: true
    };
    if (s.persianNumbers) options.numberingSystem = 'arabext';
    return new Intl.NumberFormat(s.persianNumbers ? 'fa-IR' : 'en-US', options).format(value);
}

function niceMax(n: number): number {
    if (!(n > 0)) return 1;
    const desired = n * 1.2;
    if (!Number.isFinite(desired)) return n;
    const base = 10 ** Math.floor(Math.log10(desired));
    if (base === 0) return n;
    const rounded = ([1, 2, 2.5, 5, 10].find(k => k >= desired / base) ?? 10) * base;
    return Number.isFinite(rounded) ? rounded : n;
}

export class Visual implements powerbi.extensibility.visual.IVisual {
    private readonly host: IVisualHost;
    private readonly svg: SVGSVGElement;
    private s: Settings = { ...defaults };
    private tips: powerbi.extensibility.VisualTooltipDataItem[] = [];

    constructor(options: VisualConstructorOptions) {
        this.host = options.host;
        this.svg = document.createElementNS(NS, 'svg');
        this.svg.setAttribute('role', 'img');
        this.svg.style.display = 'block';
        this.svg.style.userSelect = 'none';
        options.element.appendChild(this.svg);
        this.svg.addEventListener('pointerenter', this.onShow);
        this.svg.addEventListener('pointermove', this.onMove);
        this.svg.addEventListener('pointerleave', this.onHide);
    }

    private readonly onShow = (e: PointerEvent) => {
        if (e.pointerType === 'touch' || !this.tips.length || !this.host.tooltipService?.enabled()) return;
        this.host.tooltipService.show({ coordinates: [e.clientX, e.clientY], isTouchEvent: false, dataItems: this.tips, identities: [] });
    };
    private readonly onMove = (e: PointerEvent) => {
        if (e.pointerType === 'touch' || !this.tips.length || !this.host.tooltipService?.enabled()) return;
        this.host.tooltipService.move({ coordinates: [e.clientX, e.clientY], isTouchEvent: false, dataItems: this.tips, identities: [] });
    };
    private readonly onHide = () => {
        this.host.tooltipService?.hide({ immediately: true, isTouchEvent: false });
    };

    private readSettings(objects?: powerbi.DataViewObjects): Settings {
        const get = (group: string, key: string): unknown => objects?.[group]?.[key];
        const txt = (key: LabelKey) => {
            const v = get('labels', key);
            return typeof v === 'string' ? v.trim().slice(0, 96) : defaults[key];
        };
        const flag = (key: 'showTitle' | 'showTargetLabel' | 'persianNumbers') => {
            const v = get('labels', key);
            return typeof v === 'boolean' ? v : defaults[key];
        };
        const color = (key: ColorKey) => {
            const v = get('appearance', key) as powerbi.Fill | undefined;
            const c = v?.solid?.color;
            return typeof c === 'string' && /^#[0-9a-f]{3,8}$/i.test(c) ? c : defaults[key];
        };
        const maximum = get('scale', 'maximum');
        const decimals = get('labels', 'decimals');
        const fontSize = (key: FontSizeKey) => {
            const v = get('labels', key);
            return finite(v) && v > 0 ? clamp(Math.round(v), 8, 72) : defaults[key];
        };
        return {
            title: txt('title'), prefix: txt('prefix'), prefix2: txt('prefix2'), showTitle: flag('showTitle'), showTargetLabel: flag('showTargetLabel'),
            persianNumbers: flag('persianNumbers'), decimals: finite(decimals) ? clamp(Math.round(decimals), -1, 8) : defaults.decimals,
            actualFontSize: fontSize('actualFontSize'), titleFontSize: fontSize('titleFontSize'), targetFontSize: fontSize('targetFontSize'),
            maximum: finite(maximum) && maximum > 0 ? maximum : defaults.maximum,
            actualColor: color('actualColor'), trackColor: color('trackColor'), targetColor: color('targetColor'),
            target2Color: color('target2Color'), textColor: color('textColor')
        };
    }

    public update(options: VisualUpdateOptions): void {
        const events = this.host.eventService;
        events?.renderingStarted(options);
        try {
            const view = options.dataViews?.[0];
            const table = view?.table;
            this.s = this.readSettings(view?.metadata?.objects);
            const datum = (role: string): Datum => {
                const index = table?.columns.findIndex(c => !!c.roles?.[role]) ?? -1;
                if (!table || index < 0) return { column: view?.metadata.columns?.find(c => !!c.roles?.[role]) };
                const value = table.rows?.[0]?.[index];
                return { value: finite(value) ? value : undefined, column: table.columns[index] };
            };
            this.render(options.viewport, datum('actual'), datum('target'), datum('target2'));
            events?.renderingFinished(options);
        } catch (e) {
            events?.renderingFailed(options, e instanceof Error ? e.message : String(e));
        }
    }

    private render(view: powerbi.IViewport, actual: Datum, target: Datum, target2: Datum) {
        const w = Math.max(0, view.width), h = Math.max(0, view.height);
        this.svg.replaceChildren();
        this.tips = [];
        this.svg.removeAttribute('aria-label');
        this.svg.setAttribute('width', String(w));
        this.svg.setAttribute('height', String(h));
        if (w < 45 || h < 22) return;
        this.svg.setAttribute('viewBox', `0 0 ${w} ${h}`);
        const palette = this.host.colorPalette;
        const hc = palette?.isHighContrast;
        const s = this.s;
        const ink = hc ? palette.foreground.value : s.textColor;
        const track = hc ? palette.background.value : s.trackColor;
        const fill = hc ? palette.foreground.value : s.actualColor;
        const marker = hc ? palette.foregroundSelected.value : s.targetColor;
        const marker2 = hc ? palette.foregroundSelected.value : s.target2Color;
        const pad = w >= 250 ? 14 : 8;
        const text = (value: string, size: number, weight: number, dir: 'rtl' | 'ltr') => {
            const el = svgEl('text', { x: 0, y: 0, fill: ink, 'font-family': FONT, 'font-size': size,
                'font-weight': weight, 'dominant-baseline': 'central', direction: dir,
                'unicode-bidi': 'embed', 'text-anchor': 'middle' }, this.svg);
            el.textContent = value;
            return el;
        };
        const measure = (node: SVGTextElement): number => {
            const result = typeof node.getComputedTextLength === 'function' ? node.getComputedTextLength() : 0;
            return result || (Array.from(node.textContent ?? '').length * Number(node.getAttribute('font-size')) * 0.63);
        };
        const fit = (node: SVGTextElement, space: number) => {
            if (measure(node) <= space) return;
            const original = Array.from(node.textContent ?? '');
            while (original.length > 0 && measure(node) > space) {
                original.pop();
                node.textContent = original.join('') + '…';
            }
            if (measure(node) > space) node.textContent = '';
        };
        const pos = (node: SVGTextElement, x: number, y: number) => {
            node.setAttribute('x', String(x));
            node.setAttribute('y', String(y));
        };
        if (!actual.column && !target.column && !target2.column) {
            const message = 'Measureها را در Actual و Target قرار دهید';
            this.svg.setAttribute('aria-label', message);
            const label = text(message, w < 230 ? 11 : 13, 600, 'rtl');
            fit(label, w - 2 * pad);
            pos(label, w / 2, h / 2);
            return;
        }
        const a = actual.value, t = target.value, t2 = target2.value;
        const af = actual.column?.format || (!actual.column ? target.column?.format ?? target2.column?.format : undefined);
        const tf = target.column?.format || (percent(af) ? af : undefined);
        const t2f = target2.column?.format || (percent(af) ? af : percent(tf) ? tf : undefined);
        const aLabel = fmtValue(a, af, s);
        const tLabel = fmtValue(t, tf, s);
        const t2Label = fmtValue(t2, t2f, s);
        const title = s.title || actual.column?.displayName || 'مقدار فعلی';
        const targetTitle = s.prefix || 'تارگت';
        const target2Title = s.prefix2 || 'هدف دوم';
        const peak = Math.max(0, a ?? 0, t ?? 0, t2 ?? 0);
        const floor = Math.min(0, a ?? 0, t ?? 0, t2 ?? 0);
        const min = floor < 0 ? -niceMax(-floor) : 0;
        const isPercent = percent(af) || percent(tf) || (t2 !== undefined && percent(t2f));
        const autoMax = isPercent ? (peak <= 1 ? 1 : niceMax(peak)) : (peak > 0 ? niceMax(peak) : (floor < 0 ? 0 : 1));
        const max = s.maximum > 0 ? Math.max(s.maximum, peak) : autoMax;
        this.tips = [{displayName: title, value: aLabel}, {displayName: targetTitle, value: tLabel}];
        if (t2 !== undefined) this.tips.push({displayName: target2Title, value: t2Label});
        this.svg.setAttribute('aria-label', this.tips.map(({displayName, value}) => `${displayName}: ${value}`).join('، '));
        if (s.maximum > 0 && peak > s.maximum) this.tips.push({ displayName: 'مقیاس', value: 'برای نمایش مقدار خارج از بازه، محور گسترش یافته است.' });
        // Give the target captions their own row, and keep the scale itself left-to-right.
        const hasMarker = t !== undefined || t2 !== undefined;
        const hasCaption = s.showTargetLabel && hasMarker && h >= 45 && w >= 125;
        const sideTitle = s.showTitle && w >= 300;
        const upperTitle = s.showTitle && !sideTitle && w >= 130 && h >= 86;
        const actualSize = Math.min(s.actualFontSize || Math.round(clamp(h * 0.32, 13, w < 180 ? 22 : 30)), Math.floor(h * (upperTitle ? 0.52 : 0.8)));
        const titleSize = Math.min(s.titleFontSize || (w < 380 ? 12 : 14), Math.floor(h * (upperTitle ? 0.28 : 0.8)));
        const titleNode = sideTitle || upperTitle ? text(title, titleSize, 700, 'rtl') : undefined;
        titleNode?.setAttribute('data-part', 'title');
        const actualNode = text(aLabel, actualSize, 700, 'ltr');
        actualNode.setAttribute('data-part', 'actual-label');
        fit(actualNode, Math.min(w * (w < 165 ? 0.36 : 0.27), w - 2 * pad));
        const aWidth = measure(actualNode);
        const gap = w < 150 ? 7 : 13;
        let right = w - pad - 4;
        if (titleNode && sideTitle) {
            fit(titleNode, Math.min(w * 0.32, 210));
            const titleWidth = measure(titleNode);
            right = w - pad - titleWidth - gap;
            pos(titleNode, w - pad - titleWidth / 2, 0);
        } else if (titleNode) {
            fit(titleNode, w - 2 * pad);
            pos(titleNode, w - pad - measure(titleNode) / 2, Math.max(15, titleSize / 2 + 3));
        }
        const left = Math.min(right - 10, pad + aWidth + gap);
        const thick = clamp(h * 0.13, 5, 10);
        const markerH = Math.min(16, (h - 4) / 2, thick / 2 + 8);
        const top = upperTitle ? Math.max(15, titleSize / 2 + 3) + titleSize / 2 + 3 : 3;
        const maxMid = h - Math.max(11, actualSize / 2 + 3, sideTitle ? titleSize / 2 + 3 : 0);
        const captionSize = Math.min(s.targetFontSize || 12, Math.floor(maxMid - top - markerH - 4));
        const drawCaption = hasCaption && captionSize >= 8;
        const minMid = Math.max(11, hasMarker ? markerH + 2 : 0, actualSize / 2 + 3, sideTitle ? titleSize / 2 + 3 : 0,
            upperTitle ? top + actualSize / 2 : 0, drawCaption ? top + markerH + 4 + captionSize : 0);
        const mid = clamp(h * (drawCaption ? (upperTitle ? 0.71 : 0.65) : 0.52), Math.min(minMid, maxMid), maxMid);
        pos(actualNode, pad + aWidth / 2, mid);
        if (titleNode && sideTitle) titleNode.setAttribute('y', String(mid));
        const normalizer = Math.max(Math.abs(min), Math.abs(max)) || 1;
        const x = (n: number) => left + (right - left) * clamp((n / normalizer - min / normalizer) / (max / normalizer - min / normalizer), 0, 1);
        svgEl('rect', { 'data-part': 'track', x: left, y: mid - thick / 2, width: right - left, height: thick,
            rx: thick / 2, fill: track, ...(hc ? { stroke: ink, 'stroke-opacity': 0.65 } : {}) }, this.svg);
        if (a !== undefined && a !== 0) {
            const start = Math.min(x(0), x(a));
            const length = Math.abs(x(a) - x(0));
            svgEl('rect', { 'data-part': 'actual', x: start, y: mid - thick / 2, width: length, height: thick, rx: Math.min(thick, length) / 2, fill }, this.svg);
        }
        if (min < 0 && max > 0) {
            svgEl('line', { 'data-part': 'zero', x1: x(0), x2: x(0), y1: mid - thick / 2 - 1, y2: mid + thick / 2 + 1, stroke: ink, opacity: 0.5 }, this.svg);
        }
        const strokeWidth = clamp(h / 18, 2.5, 5);
        const close = t !== undefined && t2 !== undefined && Math.abs(x(t) - x(t2)) <= strokeWidth + 1;
        const captions: { node: SVGTextElement; x: number; width: number }[] = [];
        const drawMarker = (part: 'target' | 'target2', value: number, stroke: string, prefix: string, label: string) => {
            const second = part === 'target2';
            const tx = x(value);
            // For coincident markers, keep both at their true x positions but split the line vertically.
            svgEl('line', { 'data-part': part, x1: tx, x2: tx,
                y1: close && second ? mid + strokeWidth / 2 + 1 : mid - markerH,
                y2: close && !second ? mid : Math.min(h - 3, mid + markerH),
                stroke, 'stroke-width': strokeWidth, 'stroke-linecap': second ? 'butt' : 'round',
                ...(second ? { 'stroke-dasharray': '3 2' } : {}) }, this.svg);
            if (drawCaption) {
                const caption = text(`${prefix}${prefix ? ' ' : ''}\u2066${label}\u2069`, captionSize, 700, 'rtl');
                caption.setAttribute('data-part', `${part}-label`);
                fit(caption, right - left);
                captions.push({node: caption, x: tx, width: measure(caption)});
            }
        };
        if (t !== undefined) drawMarker('target', t, marker, s.prefix, tLabel);
        if (t2 !== undefined) drawMarker('target2', t2, marker2, s.prefix2, t2Label);
        captions.sort((a, b) => a.x - b.x);
        for (const c of captions) c.x = clamp(c.x, left + c.width / 2, right - c.width / 2);
        if (captions.length === 2) {
            const [first, second] = captions;
            const spacing = 6;
            const available = right - left - spacing;
            if (first.width + second.width > available) {
                for (const c of captions) {
                    // Keep the numeric value visible before trying to squeeze in the prefix.
                    const label = c.node.getAttribute('data-part') === 'target-label' ? tLabel : t2Label;
                    c.node.textContent = `\u2066${label}\u2069`;
                    fit(c.node, available / 2);
                    c.width = measure(c.node);
                    c.x = clamp(c.x, left + c.width / 2, right - c.width / 2);
                }
            }
            const distance = (first.width + second.width) / 2 + spacing;
            if (second.x - first.x < distance) {
                first.x = clamp((first.x + second.x - distance) / 2, left + first.width / 2, right - second.width / 2 - distance);
                second.x = first.x + distance;
            }
        }
        for (const c of captions) pos(c.node, c.x, mid - markerH - 4 - captionSize / 2);
    }

    public getFormattingModel(): powerbi.visuals.FormattingModel {
        const props = (objectName: string, propertyName: string) => ({ objectName, propertyName });
        const card = (id: string, displayName: string, slices: FormattingSlice[]): powerbi.visuals.FormattingCard => ({
            uid: id, displayName, groups: [{ uid: `${id}_options`, displayName, slices }],
            revertToDefaultDescriptors: slices.flatMap(s => {
                const p = s.control.properties.descriptor;
                return p && typeof p === 'object' && 'objectName' in p ? [p as powerbi.visuals.FormattingDescriptor] : [];
            })
        });
        const labelText = (key: LabelKey, displayName: string, placeholder: string): FormattingSlice => ({
            uid: `labels_${key}`, displayName,
            control: { type: controlType.TextInput, properties: { descriptor: props('labels', key), value: this.s[key], placeholder } }
        });
        const flag = (key: 'showTitle' | 'showTargetLabel' | 'persianNumbers', displayName: string): FormattingSlice => ({
            uid: `labels_${key}`, displayName,
            control: { type: controlType.ToggleSwitch, properties: { descriptor: props('labels', key), value: this.s[key] } }
        });
        const num = (group: string, key: 'maximum' | 'decimals' | FontSizeKey, displayName: string): FormattingSlice => ({
            uid: `${group}_${key}`, displayName,
            control: { type: controlType.NumUpDown, properties: { descriptor: props(group, key), value: this.s[key] } }
        });
        const color = (key: ColorKey, displayName: string): FormattingSlice => ({
            uid: `appearance_${key}`, displayName,
            control: { type: controlType.ColorPicker, properties: { descriptor: props('appearance', key), value: { value: this.s[key] } } }
        });
        return { cards: [
            card('labels', 'Labels | برچسب‌ها', [labelText('title', 'عنوان شاخص', 'نام Measure'), labelText('prefix', 'عنوان نشانگر هدف', 'سقف'),
                labelText('prefix2', 'عنوان نشانگر هدف دوم', 'هدف دوم'),
                flag('showTitle', 'نمایش عنوان شاخص'), flag('showTargetLabel', 'نمایش عدد هدف'), flag('persianNumbers', 'ارقام فارسی'),
                num('labels', 'decimals', 'اعشار (−۱ = طبق Measure)'),
                num('labels', 'actualFontSize', 'اندازه فونت مقدار فعلی (px؛ ۰ = خودکار)'),
                num('labels', 'titleFontSize', 'اندازه فونت عنوان شاخص (px؛ ۰ = خودکار)'),
                num('labels', 'targetFontSize', 'اندازه فونت برچسب هدف (px؛ ۰ = خودکار)')]),
            card('scale', 'Scale | مقیاس', [num('scale', 'maximum', 'انتهای مقیاس (۰ = خودکار)')]),
            card('appearance', 'Colors | رنگ‌ها', [color('actualColor', 'میلهٔ مقدار فعلی'), color('trackColor', 'نوار پس‌زمینه'),
                color('targetColor', 'خط هدف'), color('target2Color', 'خط هدف دوم'), color('textColor', 'نوشته‌ها')])
        ] };
    }

    public destroy(): void {
        this.svg.removeEventListener('pointerenter', this.onShow);
        this.svg.removeEventListener('pointermove', this.onMove);
        this.svg.removeEventListener('pointerleave', this.onHide);
        this.svg.remove();
    }
}

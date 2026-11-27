import * as echarts from 'echarts/core';
import { PieChart, ScatterChart, TreemapChart } from 'echarts/charts';
import { GridComponent, LegendComponent } from 'echarts/components';
import { SVGRenderer } from 'echarts/renderers';
import type { PieData, ScatterData } from './shapes';
import type { Treemap } from './treemap';

// "Tableau visual from the sheet": a pie, a scatter plot or a treemap drawn by PixelPrint, for
// the PDF, the previews and the fallback picture in Office, when Tableau can't draw the sheet
// (createVizImageAsync refuses some mark types: "Invalid mark type" for pies). PowerPoint, Word
// and Excel still get their own editable chart. Same conventions as render.ts (SSR, no bold,
// no label halo: pdfmake's svg-to-pdfkit draws it over the text).

echarts.use([PieChart, ScatterChart, TreemapChart, GridComponent, LegendComponent, SVGRenderer]);

const FONT = 'Roboto, Helvetica, Arial, sans-serif';
const INK = '#1F2933';
const MUTED = '#7B8794';

/** Short number: 1.2M, 45.3K, 812. */
function short(v: number): string {
  const a = Math.abs(v);
  const [d, u] = a >= 1e9 ? [1e9, 'B'] : a >= 1e6 ? [1e6, 'M'] : a >= 1e3 ? [1e3, 'K'] : [1, ''];
  return `${(v / d).toFixed(d === 1 ? 0 : 1).replace(/\.0$/, '')}${u}`;
}

export function shapeSvg(shape: { pie?: PieData; scatter?: ScatterData; treemap?: Treemap }, size: { width: number; height: number }): { svg: string; width: number; height: number } {
  const { width, height } = size;
  const text = { fontFamily: FONT, color: INK, fontSize: 12, textBorderColor: 'transparent', textBorderWidth: 0 };
  let option: Record<string, unknown>;
  if (shape.pie) {
    const p = shape.pie;
    const total = p.slices.reduce((a, s) => a + s.value, 0);
    option = {
      animation: false,
      legend: { orient: 'vertical', right: 10, top: 'middle', textStyle: text, itemWidth: 10, itemHeight: 10 },
      series: [
        {
          type: 'pie',
          radius: '78%',
          center: ['42%', '50%'],
          startAngle: 90,
          clockwise: true,
          data: p.slices.map((s) => ({ name: s.label, value: s.value, itemStyle: { color: s.color, borderColor: '#FFFFFF', borderWidth: 1 } })),
          label: { ...text, color: '#FFFFFF', position: 'inside', formatter: (x: { value: number }) => (x.value / total >= 0.04 ? `${Math.round((100 * x.value) / total)}%` : '') },
          labelLine: { show: false },
        },
      ],
    };
  } else if (shape.scatter) {
    const s = shape.scatter;
    const axis = (name: string, fmt: (v: number) => string) => ({
      type: 'value',
      name,
      nameLocation: 'middle',
      nameGap: 32,
      nameTextStyle: { ...text, color: MUTED },
      axisLabel: { ...text, color: MUTED, fontSize: 11, formatter: fmt },
      axisLine: { lineStyle: { color: '#D9E2EC' } },
      splitLine: { lineStyle: { color: '#E4E7EB' } },
      scale: true,
    });
    const money = (fmt: string) => (v: number) => (/[$€£₹]/.test(fmt) ? `${fmt.match(/[$€£₹]/)![0]}${short(v)}` : short(v));
    option = {
      animation: false,
      grid: { left: 70, right: s.groups.length > 1 ? 150 : 24, top: 16, bottom: 50 },
      legend: s.groups.length > 1 ? { orient: 'vertical', right: 10, top: 'middle', textStyle: text, itemWidth: 10, itemHeight: 10 } : { show: false },
      xAxis: { ...axis(s.xTitle, money(s.xFormat)), splitLine: { show: false } },
      yAxis: { ...axis(s.yTitle, money(s.yFormat)), nameGap: 52 },
      series: s.groups.map((g) => ({ type: 'scatter', name: g.name, symbolSize: 9, itemStyle: { color: g.color, borderColor: '#FFFFFF', borderWidth: 1 }, data: g.points.map((p) => [p.x, p.y]) })),
    };
  } else {
    const t = shape.treemap!;
    // the levels as a tree, in the order the rows come
    type Node = { name: string; value?: number; children?: Node[]; itemStyle?: Record<string, unknown>; label?: Record<string, unknown> };
    const root: Node[] = [];
    for (const r of t.rows) {
      let level = root;
      r.path.forEach((name, k) => {
        let node = level.find((n) => n.name === name);
        if (!node) {
          node = { name };
          level.push(node);
        }
        if (k === r.path.length - 1) {
          node.value = r.value;
          if (r.fill) node.itemStyle = { color: r.fill };
          node.label = { color: r.ink ?? '#FFFFFF' };
        } else level = node.children ??= [];
      });
    }
    option = {
      animation: false,
      series: [
        {
          type: 'treemap',
          left: 0,
          right: 0,
          top: 0,
          bottom: 0,
          roam: false,
          nodeClick: false,
          breadcrumb: { show: false },
          data: root,
          label: { ...text, color: '#FFFFFF', fontSize: 11, formatter: (x: { name: string; value: number }) => `${x.name}\n${x.value.toLocaleString('en-US', { maximumFractionDigits: 0 })}` },
          upperLabel: { show: true, height: 20, ...text, color: '#FFFFFF', fontSize: 11 },
          itemStyle: { borderColor: '#FFFFFF', borderWidth: 1, gapWidth: 1 },
          levels: [{ itemStyle: { borderWidth: 2, borderColor: '#FFFFFF', gapWidth: 2 } }],
        },
      ],
    };
  }
  const chart = echarts.init(null as unknown as HTMLElement, null, { renderer: 'svg', ssr: true, width, height });
  try {
    chart.setOption(option);
    return { svg: chart.renderToSVGString(), width, height };
  } finally {
    chart.dispose();
  }
}

// sample_deck.js — reference build exercising every component in jp_deck_lib.js.
// Run: node sample_deck.js out.pptx   (content is dummy data; every number is illustrative)
const { createDeck } = require("./jp_deck_lib.js");

(async () => {
  const out = process.argv[2] || "sample_jp_deck.pptx";
  const d = createDeck({ font: "biz-ud", title: "COBOL資産モダナイゼーション方針（案）", company: "Sample Consulting", footerText: "Confidential" });
  const { L, C } = d;

  d.cover({ title: "COBOL資産モダナイゼーション方針（案）", subtitle: "依存関係の可視化を起点とした段階移行のご提案", meta: "2026年10月29日　ステアリングコミッティ資料" });

  // 1. Executive summary — label column + statements, hairline between rows
  {
    const s = d.content({ title: "依存関係の可視化から着手すれば、移行リスクを抑えながら解析工数を約40%削減できる", lead: "現行プログラム約3,200本を対象とした試算", section: "サマリー" });
    const rows = [
      ["背景", ["保守要員の高齢化により、COBOL資産の仕様把握が属人化", "プログラム間の呼び出し関係が未整理で、影響範囲を特定できない"]],
      ["課題", ["移行単位を決める根拠がなく、見積りのぶれが±50%に及ぶ", "全量一括の移行は業務停止リスクが大きく、現実的でない"]],
      ["提案", ["依存関係グラフを先に確定し、移行単位をデータで決定", "リスクの低い単位から段階的にリライトし、並行稼働で検証"]],
    ];
    const rowH = 1.2, y0 = L.body.y + 0.1;
    rows.forEach(([lab, items], i) => {
      const y = y0 + i * (rowH + 0.15);
      d.label(s, lab, { x: L.body.x, y, w: 1.4, h: 0.4 });
      d.bullets(s, items, { x: L.body.x + 1.6, y, w: L.body.w - 1.6, h: rowH }, { size: 16 });
      if (i < rows.length - 1) s.addShape(d.pres.ShapeType.line, { x: L.body.x, y: y + rowH + 0.02, w: L.body.w, h: 0, line: { color: d.THEME.colors.accent5, width: 0.75 }, objectName: "row-rule" });
    });
    d.note(s, ["注：試算は過去案件の実績値をもとにした仮定値"]);
  }

  d.section("現状分析");

  // 2. Chart
  {
    const s = d.content({ title: "依存関係が複雑な上位10%のプログラムが、解析工数の約6割を占める", lead: "複雑度区分別の解析工数構成比", section: "現状分析" });
    d.unit(s, "（単位：%）", { x: L.body.x, y: L.body.y, w: 3, h: 0.3 });
    d.barChart(s, { labels: ["上位10%", "11〜30%", "31〜60%", "61〜100%"], series: [{ name: "工数構成比", values: [58, 24, 13, 5] }] },
      { x: L.body.x, y: L.body.y + 0.35, w: 7.4, h: 2.7 }, { hi: 0, fmt: "0" });
    d.label(s, "読み取り", { x: 8.5, y: L.body.y + 0.35, w: 4.2, h: 0.4 });
    d.bullets(s, ["上位10%（約320本）に工数が集中", { t: "循環呼び出しと共通COPY句の多用が主因", lv: 1 }, "下位40%は定型的で、自動解析で代替可能"], { x: 8.5, y: L.body.y + 0.85, w: 4.2, h: 2.2 });
    d.takeaway(s, "解析の優先順位は、複雑度の高い上位10%から付ける");
    d.note(s, ["出所：サンプルデータ（ダミー）をもとに作成", "注：複雑度は呼び出し元・呼び出し先の本数と循環の有無から算出"]);
  }

  d.section("移行方針");

  // 3. Process
  {
    const s = d.content({ title: "移行は4段階で進め、第1段階で依存関係グラフを確定させる", lead: "各段階の完了条件を明示し、次段階へ進む判断をデータで行う", section: "移行方針" });
    d.chevrons(s, [
      { head: "①資産棚卸し", hl: true, items: ["対象プログラムの全数把握", "COPY句・JCLの紐付け"], out: "資産台帳" },
      { head: "②依存関係の可視化", hl: true, items: ["呼び出しグラフの構築", "循環・孤立の検出"], out: "依存関係グラフ" },
      { head: "③移行単位の確定", items: ["結合度に基づく分割", "業務影響の評価"], out: "移行単位一覧" },
      { head: "④段階移行", items: ["低リスク単位から着手", "並行稼働で結果照合"], out: "移行済みモジュール" },
    ], { x: L.body.x, y: L.body.y + 0.1, w: L.body.w, h: 3.0 });
    d.takeaway(s, "第1・第2段階（濃色）の完了を、全体見積りの確定条件とする");
    d.note(s, ["注：期間は第2章で詳述"]);
  }

  // 4. Columns — options
  {
    const s = d.content({ title: "段階的リライトは、コストとリスクのバランスが最も良い", lead: "3つの移行方式の比較", section: "移行方針" });
    d.columns(s, [
      { head: "リホスト", items: ["コードを変えずに基盤のみ移行", "短期・低コストだが、技術的負債は残存", "人材不足の根本解決にならない"], foot: "適合：短期の延命策" },
      { head: "段階的リライト（推奨）", hl: true, items: ["移行単位ごとにJava等へ書き換え", "並行稼働で品質を担保", "依存関係データで着手順を決定"], foot: "適合：中長期の自立化" },
      { head: "全面リプレース", items: ["パッケージ等へ一括で刷新", "業務要件の再定義が必要", "切替時の業務停止リスクが大きい"], foot: "適合：業務自体を刷新する場合" },
    ], { x: L.body.x, y: L.body.y, w: L.body.w, h: 4.3 });
  }

  // 5. Table
  {
    const s = d.content({ title: "初期費用は中位だが、業務影響は段階的リライトが最小", lead: "方式別の主要指標（試算）", section: "移行方針" });
    d.unit(s, "（単位：億円、年）", { x: L.body.x, y: L.body.y, w: 4, h: 0.3 });
    d.table(s, [
      ["方式", "初期費用", "期間", "業務影響", "技術的負債"],
      ["リホスト", "8", "1.0", "小", "残存"],
      ["段階的リライト", "15", "3.0", "最小", "解消"],
      ["全面リプレース", "22", "4.5", "大", "解消"],
    ], { x: L.body.x, y: L.body.y + 0.4, w: L.body.w, colW: [3.4, 2.1, 2.1, 2.2, 2.333], rowH: 0.62 }, { numCols: [1, 2], hlRow: 2, size: 14 });
    d.takeaway(s, "段階的リライトを推奨方式とし、第1段階の着手承認を得る");
    d.note(s, ["出所：サンプルデータ（ダミー）", "注：初期費用は3年間の累計。運用保守費は含まない"]);
  }

  await d.finish(out);
  console.log("wrote", out);
})().catch((e) => { console.error(e); process.exit(1); });

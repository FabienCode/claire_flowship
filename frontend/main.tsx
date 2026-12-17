import { useState, useEffect, useDeferredValue } from "react";
import { createRoot } from "react-dom/client";
import {
  Package,
  ClipboardCheck,
  Layers3,
  Truck,
  ArrowUpRight,
  FolderOpen,
  Boxes,
  Search,
  FlaskConical,
  Database,
  AlertTriangle,
  RefreshCw,
  ArrowRight,
  X,
  ChevronRight,
  CircleCheck,
  Plus,
} from "lucide-react";
import "./style.css";
type Key = { Vendor: string; PO: string; SKU: string };
type Line = Key & {
  Total: number;
  Sent: number;
  Held: number;
  Plan: number;
  Due: string;
};
type Ticket = Key & { ID: string; Qty: number };
type Data = { Lines: Line[]; Tickets: Ticket[]; Source: string };
declare global {
  interface Window {
    go: {
      main: {
        App: {
          View(): Promise<Data>;
          Import(): Promise<void>;
          Demo(): Promise<void>;
          Reserve(id: string, lines: Ticket[]): Promise<void>;
          Release(id: string): Promise<void>;
        };
      };
    };
  }
}
const api = window.go.main.App,
  left = (r: Line) => r.Total - r.Sent - r.Held,
  fmt = (n: number) => n.toLocaleString("zh-CN");
function App() {
  const [v, set] = useState<Data>({ Lines: [], Tickets: [], Source: "" }),
    [tab, change] = useState(0),
    [q, search] = useState(""),
    [only, toggle] = useState(false),
    [busy, wait] = useState(false),
    [error, warn] = useState(""),
    [vendor, pick] = useState(""),
    [id, code] = useState(""),
    [amount, fill] = useState<Record<number, string>>({});
  const query = useDeferredValue(q.trim().toLowerCase());
  const lines = v.Lines,
    tickets = v.Tickets,
    match = (r: Key) =>
      [r.Vendor, r.PO, r.SKU].join(" ").toLowerCase().includes(query);
  const visible = lines.filter((r) => match(r) && (!only || r.Plan > left(r))),
    selected = tickets.filter(
      (t) => match(t) || t.ID.toLowerCase().includes(query),
    );
  const ids = [...new Set(tickets.map((t) => t.ID))];
  const stats = [
    {
      name: "采购总量",
      n: lines.reduce((n, r) => n + r.Total, 0),
      Icon: Boxes,
    },
    { name: "累计实发", n: lines.reduce((n, r) => n + r.Sent, 0), Icon: Truck },
    {
      name: "已建未发",
      n: lines.reduce((n, r) => n + r.Held, 0),
      Icon: Layers3,
    },
    {
      name: "可再安排",
      n: lines.reduce((n, r) => n + left(r), 0),
      Icon: CircleCheck,
    },
  ];
  async function run(fn?: () => Promise<void>, done?: () => void) {
    wait(true);
    warn("");
    try {
      await fn?.();
      set(await api.View());
      done?.();
    } catch (e) {
      warn(String(e));
    } finally {
      wait(false);
    }
  }
  useEffect(() => {
    void run();
  }, []);
  function go(n: number) {
    change(n);
    search("");
    toggle(false);
    warn("");
  }
  function load(demo: boolean) {
    if (
      v.Source &&
      !confirm(
        "替换当前试用账本？已有预占时系统会阻止替换。原 Excel 不会修改。",
      )
    )
      return;
    run(
      () => (demo ? api.Demo() : api.Import()),
      () => go(0),
    );
  }
  function start(name: string, i?: number) {
    warn("");
    pick(name);
    code("");
    fill(
      i === undefined
        ? {}
        : { [i]: String(Math.min(left(lines[i]), lines[i].Plan) || "") },
    );
  }
  const chosen = lines.flatMap((r, i) =>
    r.Vendor === vendor && amount[i]
      ? [
          {
            ID: id,
            Vendor: r.Vendor,
            PO: r.PO,
            SKU: r.SKU,
            Qty: Number(amount[i]),
          },
        ]
      : [],
  );
  const invalid = chosen.some(
    (t) => !Number.isSafeInteger(t.Qty) || t.Qty <= 0,
  );
  const alert = error && (
    <div role="alert">
      <AlertTriangle size={17} />
      {error}
      <button onClick={() => warn("")}>
        <X size={15} />
      </button>
    </div>
  );
  return (
    <>
      <aside>
        <h2>
          <i>
            <Package />
          </i>
          FlowShip
        </h2>
        <small>发货工作台</small>
        {[ClipboardCheck, Layers3].map((Icon, i) => (
          <button
            key={i}
            className={i === tab ? "active" : ""}
            onClick={() => go(i)}
          >
            <Icon />
            {i ? "货件预占" : "采购校验"}
            {i === 1 && <b>{ids.length}</b>}
          </button>
        ))}
        <footer>
          <Database />
          独立试用库<div>本机存储 · v0.1.0</div>
        </footer>
      </aside>
      <main>
        <header>
          <span>每周发货中心</span>
          <ChevronRight />
          {tab ? "货件预占" : "采购校验"}
          <em>试用版</em>
        </header>
        <article>
          <div className="row">
            <h1>{tab ? "货件预占" : "采购校验"}</h1>
            <div className="right">
              <button onClick={() => run()} disabled={busy}>
                <RefreshCw />
                刷新
              </button>
              {tab ? (
                <button
                  className="primary"
                  disabled={!lines.length || busy}
                  onClick={() => start(lines[0].Vendor)}
                >
                  <Plus />
                  登记预占
                </button>
              ) : (
                <button
                  className="primary"
                  disabled={busy}
                  onClick={() => load(false)}
                >
                  <FolderOpen />
                  导入采购账本
                </button>
              )}
            </div>
          </div>
          <p>
            {v.Source
              ? "当前账本  /  " +
                v.Source +
                "　 ·　仅计算本库记录，未同步旧版货件"
              : "使用现有《采购与周报》格式，或载入四厂示例。所有操作只影响试用库。"}
          </p>
          {!vendor && alert}
          <section>
            {stats.map(({ name, n, Icon }, i) => (
              <div key={name}>
                <i>
                  <Icon />
                </i>
                {name}
                <strong>
                  {fmt(n)} <small>件</small>
                </strong>
              </div>
            ))}
          </section>
          {!lines.length ? (
            <div className="intro">
              <div>
                <label>快速开始</label>
                <h2>从一张采购单开始</h2>
                <p>
                  查看采购数量、历史实发和已建未发数量。
                  <br />按 FBA 货件号预占后，可用余额会自动更新。
                </p>
                <button onClick={() => load(true)} disabled={busy}>
                  <FlaskConical />
                  载入四厂示例 <ArrowRight />
                </button>
              </div>
              <div className="steps">
                {[
                  "导入账本，核对采购数量",
                  "选择供应商和 SKU，登记预占",
                  "在货件预占页查看或解除占用",
                ].map((s, i) => (
                  <div key={s}>
                    <b>0{i + 1}</b>
                    {s}
                  </div>
                ))}
              </div>
            </div>
          ) : (
            <div className="panel">
              <div className="tools">
                <h3>{tab ? "预占明细" : "订单明细"}</h3>
                <b>{tab ? selected.length : visible.length}</b>
                {!tab && (
                  <button
                    className={only ? "hot" : "link"}
                    onClick={() => toggle(!only)}
                  >
                    仅看超量 · {lines.filter((r) => r.Plan > left(r)).length}
                  </button>
                )}
                <div className="search">
                  <Search />
                  <input
                    placeholder={
                      tab
                        ? "搜索 FBA / SKU / 采购单"
                        : "搜索供应商 / 采购单 / SKU"
                    }
                    value={q}
                    onChange={(e) => search(e.target.value)}
                  />
                </div>
              </div>
              <div className="scroll">
                <table>
                  <thead>
                    <tr>
                      {(tab
                        ? [
                            "FBA 货件号",
                            "供应商",
                            "采购单",
                            "SKU",
                            "预占件数",
                            "操作",
                          ]
                        : [
                            "供应商 / 采购单",
                            "SKU",
                            "采购",
                            "已发",
                            "预占",
                            "可安排",
                            "本周待排",
                            "核对结果",
                            "操作",
                          ]
                      ).map((h) => (
                        <th key={h}>{h}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {tab
                      ? selected.map((t, i) => (
                          <tr key={i}>
                            <td>{t.ID}</td>
                            <td>{t.Vendor}</td>
                            <td>{t.PO}</td>
                            <td>{t.SKU}</td>
                            <td>{t.Qty}</td>
                            <td>
                              <button
                                className="link"
                                disabled={busy}
                                onClick={() => {
                                  if (
                                    confirm(
                                      "解除 " +
                                        t.ID +
                                        " 整票预占？所有关联 SKU 都会释放。",
                                    )
                                  )
                                    run(() => api.Release(t.ID));
                                }}
                              >
                                解除整票
                              </button>
                            </td>
                          </tr>
                        ))
                      : visible.map((r, i) => (
                          <tr key={i}>
                            <td>
                              {r.Vendor}
                              <small>{r.PO}</small>
                            </td>
                            <td>{r.SKU}</td>
                            <td>{fmt(r.Total)}</td>
                            <td>{r.Sent}</td>
                            <td>{r.Held}</td>
                            <td>
                              <strong>{fmt(left(r))}</strong>
                            </td>
                            <td>{r.Plan}</td>
                            <td>
                              {left(r) < r.Plan ? (
                                <label className="bad">
                                  超出 {fmt(r.Plan - left(r))}
                                </label>
                              ) : (
                                <label>{r.Plan ? "通过" : "未报货"}</label>
                              )}
                            </td>
                            <td>
                              <button
                                disabled={busy || !left(r)}
                                className="link"
                                onClick={() =>
                                  start(r.Vendor, lines.indexOf(r))
                                }
                              >
                                预占
                                <ArrowUpRight />
                              </button>
                            </td>
                          </tr>
                        ))}
                  </tbody>
                </table>
                {!(tab ? selected : visible).length && (
                  <p className="none">暂无匹配明细</p>
                )}
              </div>
            </div>
          )}
          <p>
            {tab
              ? "解除操作按整票执行，不修改采购数量或历史实发。"
              : "可再安排 = 采购总量 − 累计实发 − 已建未发。请勿在本周待排中重复计入已预占数量。"}
          </p>
        </article>
      </main>
      {vendor && (
        <div className="mask">
          <dialog open>
            <div className="row">
              <h2>登记已建未发</h2>
              <button
                className="right"
                disabled={busy}
                onClick={() => {
                  pick("");
                  warn("");
                }}
              >
                <X />
              </button>
            </div>
            <p>每票选择一家供应商。只填写本票要预占的件数，其余留空。</p>
            {alert}
            <div className="row">
              <select
                value={vendor}
                onChange={(e) => {
                  pick(e.target.value);
                  fill({});
                }}
              >
                {[...new Set(lines.map((r) => r.Vendor))].map((n) => (
                  <option key={n}>{n}</option>
                ))}
              </select>
              <input
                value={id}
                onChange={(e) => code(e.target.value.toUpperCase())}
                placeholder="FBA 货件号"
              />
            </div>
            <div className="scroll">
              <table>
                <thead>
                  <tr>
                    <th>采购单</th>
                    <th>SKU</th>
                    <th>可安排</th>
                    <th>预占件数</th>
                  </tr>
                </thead>
                <tbody>
                  {lines.map(
                    (r, i) =>
                      r.Vendor === vendor && (
                        <tr key={i}>
                          <td>{r.PO}</td>
                          <td>{r.SKU}</td>
                          <td>{left(r)}</td>
                          <td>
                            <input
                              type="number"
                              min="1"
                              max={left(r)}
                              value={amount[i] || ""}
                              onChange={(e) =>
                                fill({ ...amount, [i]: e.target.value })
                              }
                            />
                          </td>
                        </tr>
                      ),
                  )}
                </tbody>
              </table>
            </div>
            <button
              className="primary right"
              disabled={busy || !id || !chosen.length || invalid}
              onClick={() =>
                run(
                  () => api.Reserve(id, chosen),
                  () => {
                    pick("");
                    go(1);
                  },
                )
              }
            >
              确认预占 · {chosen.length} 行
            </button>
          </dialog>
        </div>
      )}
    </>
  );
}
createRoot(document.getElementById("root")!).render(<App />);

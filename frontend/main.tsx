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
import {
  Scissors,
  FileText,
  Split,
  Files,
  Calculator,
  Factory,
  PackageSearch,
  ChartNoAxesCombined,
  FileCheck2,
  FileClock,
  ScrollText,
  ArrowLeftRight,
  PanelLeft,
  Minus,
  Square,
  CalendarDays,
  LoaderCircle,
} from "lucide-react";
import "./style.css";
const pages = [
  [0, "采购校验", ClipboardCheck, "工作台"],
  [1, "货件总览", Layers3, "工作台"],
  [2, "货件跟进", Truck, "工作台"],
  [3, "账本工具", Files, "工作台"],
  [4, "建货与拆票", Split, "建货与核对"],
  [5, "核对体积", Calculator, "建货与核对"],
  [6, "裁剪箱贴", Scissors, "建货与核对"],
  [7, "工厂发货表", Factory, "建货与核对"],
  [8, "生成询价资料", FileText, "询价与下单"],
  [9, "比价与议价", ChartNoAxesCombined, "询价与下单"],
  [10, "窗帘杆比价", ArrowLeftRight, "询价与下单"],
  [11, "下单发票", ScrollText, "询价与下单"],
  [12, "资料预填", FileClock, "报关与清关"],
  [13, "伊家乐提前报关", PackageSearch, "报关与清关"],
  [14, "正式报关与清关", FileCheck2, "报关与清关"],
] as const;
const routes = [0, 0, -1, -2, 1, 3, 4, 2, 5, 6, -4, 7, 8, -3, 9];
const rt = (window as any).runtime;

type Key = { Vendor: string; PO: string; SKU: string };
type Line = Key & {
  Total: number;
  Sent: number;
  Held: number;
  Plan: number;
  Due: string;
};
type Ticket = Key & { Sent: boolean; ID: string; Qty: number };
type Data = { Lines: Line[]; Tickets: Ticket[]; Source: string };
declare global {
  interface Window {
    go: {
      main: {
        App: {
          View(): Promise<Data>;
          Surface(
            i: number,
            x: number,
            y: number,
            w: number,
            h: number,
          ): Promise<void>;
          OpenFolder(): Promise<void>;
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
  const [collapsed, fold] = useState(false),
    [loading, loadPage] = useState(false);
  useEffect(() => {
    let active = true;
    const locate = async () => {
      const r = document.querySelector("main")!.getBoundingClientRect(),
        d = window.devicePixelRatio;
      try {
        await api.Surface(
          routes[tab],
          Math.round(r.x * d),
          Math.round(66 * d),
          Math.round(r.width * d),
          Math.round((window.innerHeight - 66) * d),
        );
        if (active && tab < 2) set(await api.View());
      } catch (e) {
        if (active) warn(String(e));
      } finally {
        if (active) loadPage(false);
      }
    };
    loadPage(tab >= 2);
    void locate();
    let timer = 0;
    const resize = () => {
      clearTimeout(timer);
      timer = window.setTimeout(locate, 100);
    };
    window.addEventListener("resize", resize);
    return () => {
      active = false;
      clearTimeout(timer);
      window.removeEventListener("resize", resize);
    };
  }, [tab, collapsed]);
  function go(n: number) {
    change(n);
    search("");
    toggle(false);
    warn("");
  }
  function load(demo: boolean) {
    if (
      v.Source &&
      !confirm("替换当前采购账本？系统将保留关联的货件。原 Excel 不会修改。")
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
            Sent: false,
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
      <aside className={collapsed ? "mini" : ""}>
        <h2>
          <img src="/logo.png" />
          {!collapsed && "FlowShip"}
        </h2>
        <nav>
          {pages.map(([i, t, Icon, g]) => (
            <div key={i}>
              {pages[i - 1]?.[3] !== g && <small>{collapsed ? "·" : g}</small>}
              <button
                title={t}
                data-page={i}
                className={i === tab ? "active" : ""}
                onClick={() => go(i)}
              >
                <Icon />
                {!collapsed && t}
                {!collapsed && i === 1 && <b>{ids.length}</b>}
              </button>
            </div>
          ))}
        </nav>
      </aside>
      <main>
        <header>
          <button title="收起或展开导航" onClick={() => fold(!collapsed)}>
            <PanelLeft />
          </button>
          <span>{pages[tab][3]}</span>
          <ChevronRight />
          <strong>{pages[tab][1]}</strong>
          <div className="tail">
            <CalendarDays />
            {new Date().toLocaleDateString("zh-CN", {
              month: "long",
              day: "numeric",
              weekday: "short",
            })}
            <em>本地工作区</em>
            <button title="打开工作文件夹" onClick={() => api.OpenFolder()}>
              <FolderOpen />
            </button>
            <button title="最小化" onClick={() => rt.WindowMinimise()}>
              <Minus />
            </button>
            <button
              title="最大化或还原"
              onClick={() => rt.WindowToggleMaximise()}
            >
              <Square />
            </button>
            <button title="关闭" onClick={() => rt.Quit()}>
              <X />
            </button>
          </div>
        </header>
        {tab >= 2 ? (
          <div className="waiting">
            {alert || (
              <>
                <LoaderCircle />
                {loading ? "正在载入" : "已打开"} · {pages[tab][1]}
              </>
            )}
          </div>
        ) : (
          <>
            <article>
              <div className="row">
                <h1>{tab ? "货件总览" : "采购校验"}</h1>
                <div className="right">
                  <button onClick={() => go(tab ? 2 : 3)}>
                    {tab ? "进度与实发" : "账本与试拆"}
                  </button>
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
                    "　 ·　独立数据库，旧版记录需核对后导入"
                  : "使用现有《采购与周报》格式，或载入四厂示例。请先用示例核对流程。"}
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
                      "在货件总览页查看或解除占用",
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
                        仅看超量 ·{" "}
                        {lines.filter((r) => r.Plan > left(r)).length}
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
                                "件数",
                                "状态",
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
                                  <label>{t.Sent ? "已实发" : "已预占"}</label>
                                </td>
                                <td>
                                  <button
                                    className="link"
                                    disabled={busy || t.Sent}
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
          </>
        )}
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

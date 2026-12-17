package main

import (
	"context"
	"database/sql"
	"embed"
	"fmt"
	_ "github.com/ncruces/go-sqlite3/driver"
	_ "github.com/ncruces/go-sqlite3/embed"
	"github.com/wailsapp/wails/v2"
	"github.com/wailsapp/wails/v2/pkg/options"
	"github.com/wailsapp/wails/v2/pkg/options/assetserver"
	"github.com/wailsapp/wails/v2/pkg/runtime"
	"github.com/xuri/excelize/v2"
	"os"
	"path/filepath"
	"regexp"
	"strconv"
	"strings"
)

//go:embed all:frontend/dist
var assets embed.FS

type App struct {
	ctx context.Context
	db  *sql.DB
}
type Line struct {
	Vendor, PO, SKU, Due    string
	Total, Sent, Held, Plan int
}
type Ticket struct {
	Sent            bool
	ID              string
	Vendor, PO, SKU string
	Qty             int
}
type View struct {
	Lines   []Line
	Tickets []Ticket
	Source  string
}

func open(path string) (*App, error) {
	db, e := sql.Open("sqlite3", path)
	if e != nil {
		return nil, e
	}
	db.SetMaxOpenConns(1)
	_, e = db.Exec(`CREATE TABLE IF NOT EXISTS orders(v TEXT,p TEXT,s TEXT,d TEXT,total INTEGER,sent INTEGER,plan INTEGER,PRIMARY KEY(v,p,s));
 CREATE TABLE IF NOT EXISTS holds(id TEXT,v TEXT,p TEXT,s TEXT,q INTEGER CHECK(q>0),PRIMARY KEY(id,v,p,s));
 CREATE TABLE IF NOT EXISTS info(name TEXT);
 CREATE TABLE IF NOT EXISTS records(id TEXT PRIMARY KEY,body TEXT NOT NULL);CREATE TABLE IF NOT EXISTS past(id TEXT PRIMARY KEY);`)
	if e != nil {
		db.Close()
		return nil, e
	}
	return &App{db: db}, nil
}
func main() {
	dir, e := os.UserConfigDir()
	if e != nil {
		panic(e)
	}
	dir = filepath.Join(dir, "FlowShip", "Center")
	if e = os.MkdirAll(dir, 0700); e != nil {
		panic(e)
	}
	workspace.home = dir
	a, e := open(filepath.Join(dir, "center.sqlite"))
	if e != nil {
		panic(e)
	}
	defer a.db.Close()
	e = wails.Run(&options.App{Title: "FlowShip  ·  每周发货中心", Frameless: true, OnDomReady: setWindowIcons, OnShutdown: shutdown, Width: 1440, Height: 880, MinWidth: 1140, MinHeight: 710, AssetServer: &assetserver.Options{Assets: assets}, OnStartup: func(ctx context.Context) { a.ctx = ctx }, Bind: []interface{}{a}})
	if e != nil {
		panic(e)
	}
}
func (a *App) View() (View, error) {
	out := View{Lines: []Line{}, Tickets: []Ticket{}}
	tx, e := a.db.Begin()
	if e != nil {
		return out, e
	}
	defer tx.Rollback()
	if e = tx.QueryRow("SELECT name FROM info").Scan(&out.Source); e != nil && e != sql.ErrNoRows {
		return out, e
	}
	rows, e := tx.Query("SELECT v,p,s,d,total,sent,plan FROM orders ORDER BY v,p,s")
	if e != nil {
		return out, e
	}
	ix := map[[3]string]int{}
	for rows.Next() {
		var l Line
		if e = rows.Scan(&l.Vendor, &l.PO, &l.SKU, &l.Due, &l.Total, &l.Sent, &l.Plan); e != nil {
			return out, e
		}
		ix[key(l)] = len(out.Lines)
		out.Lines = append(out.Lines, l)
	}
	if e = rows.Err(); e != nil {
		return out, e
	}
	rows, e = tx.Query("SELECT h.id,v,p,s,q,coalesce(json_extract(body,'$.sent'),0) FROM holds h LEFT JOIN records r ON r.id=h.id ORDER BY h.id,v,p,s")
	if e != nil {
		return out, e
	}
	for rows.Next() {
		var t Ticket
		if e = rows.Scan(&t.ID, &t.Vendor, &t.PO, &t.SKU, &t.Qty, &t.Sent); e != nil {
			return out, e
		}
		out.Tickets = append(out.Tickets, t)
		l := &out.Lines[ix[[3]string{t.Vendor, t.PO, t.SKU}]]
		if t.Sent {
			l.Sent += t.Qty
		} else {
			l.Held += t.Qty
		}
	}
	return out, rows.Err()
}
func key(l Line) [3]string { return [3]string{l.Vendor, l.PO, l.SKU} }
func (a *App) Reserve(id string, items []Ticket) error {
	id = strings.ToUpper(strings.TrimSpace(id))
	if ok, _ := regexp.MatchString("^FBA[A-Z0-9]{7,25}$", id); !ok || len(items) == 0 {
		return fmt.Errorf("请填写有效 FBA 号并选择明细")
	}
	tx, e := a.db.Begin()
	if e != nil {
		return e
	}
	defer tx.Rollback()
	var count int
	if e = tx.QueryRow("SELECT count(*) FROM (SELECT id FROM holds UNION SELECT id FROM records UNION SELECT id FROM past) WHERE id=?", id).Scan(&count); e != nil {
		return e
	}
	if count != 0 {
		return fmt.Errorf("此 FBA 已登记或在历史实发中")
	}
	for _, t := range items {
		if t.Qty <= 0 || t.Vendor != items[0].Vendor {
			return fmt.Errorf("每票仅限一家供应商，数量必须为正整数")
		}
		var left int
		e = tx.QueryRow("SELECT total-sent-coalesce((SELECT sum(q) FROM holds h WHERE h.v=o.v AND h.p=o.p AND h.s=o.s),0) FROM orders o WHERE v=? AND p=? AND s=?", t.Vendor, t.PO, t.SKU).Scan(&left)
		if e != nil || left < t.Qty {
			return fmt.Errorf("%s 订单未匹配或超出可用量，剩余 %d", t.SKU, left)
		}
		if _, e = tx.Exec("INSERT INTO holds VALUES(?,?,?,?,?)", id, t.Vendor, t.PO, t.SKU, t.Qty); e != nil {
			return fmt.Errorf("明细重复或写入失败，整票未登记")
		}
	}
	return tx.Commit()
}
func (a *App) Release(id string) error {
	res, e := a.db.Exec("DELETE FROM holds WHERE id=? AND NOT EXISTS(SELECT 1 FROM records WHERE id=?)", id, id)
	if e != nil {
		return e
	}
	n, _ := res.RowsAffected()
	if n == 0 {
		return fmt.Errorf("请在货件跟进中处理已有进度的货件")
	}
	return nil
}
func (a *App) Demo() error {
	return a.replace("示例账本", []Line{{"泰克", "PO-101", "TK-140-BE", "", 1000, 600, 0, 450}, {"暖嘉", "PO-102", "NJ-180-IV", "", 800, 240, 0, 320}, {"伊家乐", "PO-103", "YJL-ROD-120", "", 480, 200, 0, 180}, {"窗之盛", "PO-104", "CZS-ROD-160", "", 600, 320, 0, 280}}, nil)
}
func (a *App) replace(name string, lines []Line, past map[string]bool) error {
	if len(lines) == 0 {
		return fmt.Errorf("采购底账为空")
	}
	tx, e := a.db.Begin()
	if e != nil {
		return e
	}
	defer tx.Rollback()
	var n int
	if e = tx.QueryRow("SELECT count(*) FROM holds").Scan(&n); e != nil {
		return e
	}
	if n > 0 {
		var old string
		if e = tx.QueryRow("select name from info").Scan(&old); e != nil {
			return e
		}
		if name == "示例账本" || old == "示例账本" {
			return fmt.Errorf("请先解除示例预占，再更换账本")
		}
		existing := map[[3]string]int{}
		for _, l := range lines {
			existing[key(l)] = l.Total - l.Sent
		}
		rows, err := tx.Query("SELECT id,v,p,s,q FROM holds")
		if err != nil {
			return err
		}
		for rows.Next() {
			var t Ticket
			if err = rows.Scan(&t.ID, &t.Vendor, &t.PO, &t.SKU, &t.Qty); err != nil {
				rows.Close()
				return err
			}
			k := [3]string{t.Vendor, t.PO, t.SKU}
			existing[k] -= t.Qty
			if past[t.ID] || existing[k] < 0 {
				rows.Close()
				return fmt.Errorf("%s 重复实发、订单缺失或余额不足，未覆盖原账本", t.ID)
			}
		}
		if err = rows.Err(); err != nil {
			return err
		}
	}
	if _, e = tx.Exec("DELETE FROM orders;DELETE FROM info;DELETE FROM past;"); e != nil {
		return e
	}
	for _, l := range lines {
		if l.Sent > l.Total {
			return fmt.Errorf("%s 历史已发超过采购量", l.SKU)
		}
		if _, e = tx.Exec("INSERT INTO orders VALUES(?,?,?,?,?,?,?)", l.Vendor, l.PO, l.SKU, l.Due, l.Total, l.Sent, l.Plan); e != nil {
			return e
		}
	}
	for id := range past {
		if _, e = tx.Exec("INSERT INTO past VALUES(?)", id); e != nil {
			return e
		}
	}
	if _, e = tx.Exec("INSERT INTO info VALUES(?)", name); e != nil {
		return e
	}
	return tx.Commit()
}
func (a *App) Import() error {
	path, e := runtime.OpenFileDialog(a.ctx, runtime.OpenDialogOptions{Title: "选择采购与周报", Filters: []runtime.FileFilter{{DisplayName: "Excel 账本", Pattern: "*.xlsx"}}})
	if e != nil || path == "" {
		return e
	}
	return a.load(path)
}
func (a *App) load(path string) error {
	f, e := excelize.OpenFile(path)
	if e != nil {
		return e
	}
	defer f.Close()
	ls := []Line{}
	idx := map[[3]string]int{}
	past := map[string]bool{}
	seen := map[[4]string]bool{}
	source := filepath.Base(path)
	for step, sheet := range []string{"采购底账", "历史实发", "本周明细"} {
		if index, err := f.GetSheetIndex(sheet); step == 1 && err == nil && index < 0 {
			source += "（缺少历史实发页，仅计期初）"
			continue
		}
		rows, e := f.GetRows(sheet)
		if e != nil || len(rows) == 0 {
			return fmt.Errorf("缺少工作表或表头 %s", sheet)
		}
		col := map[string]int{}
		for j, h := range rows[0] {
			col[strings.TrimSpace(h)] = j
		}
		for _, h := range strings.Fields([]string{"供应商 采购单 SKU 采购数量 启用前已发", "供应商 采购单 SKU 货件号 实发数量", "供应商 采购单 SKU 箱数 每箱件数 排除原因"}[step]) {
			if _, ok := col[h]; !ok {
				return fmt.Errorf("%s 缺少 %s", sheet, h)
			}
		}
		for j, r := range rows[1:] {
			if strings.TrimSpace(strings.Join(r, "")) == "" {
				continue
			}
			val := func(h string) string {
				i, ok := col[h]
				if !ok || i >= len(r) {
					return ""
				}
				return strings.TrimSpace(r[i])
			}
			if step == 2 && val("排除原因") != "" {
				continue
			}
			num := func(h string) int {
				v, err := strconv.Atoi(val(h))
				if err != nil || v < 1 || v > 100000000 {
					return -1
				}
				return v
			}
			l := Line{Vendor: val("供应商"), PO: val("采购单"), SKU: val("SKU"), Due: val("周期截止")}
			if l.Vendor == "旭海" || l.Vendor == "泰克（旭海）" {
				l.Vendor = "泰克"
			}
			bad := fmt.Errorf("%s 第 %d 行，检查订单、SKU、重复项及数量", sheet, j+2)
			if l.PO == "" || l.Vendor == "" || l.SKU == "" {
				return bad
			}
			ix, ok := idx[key(l)]
			if (step == 0) == ok {
				return bad
			}
			switch step {
			case 0:
				l.Total = num("采购数量")
				if val("启用前已发") != "" && val("启用前已发") != "0" {
					l.Sent = num("启用前已发")
				}
				if l.Total < 1 || l.Sent < 0 {
					return bad
				}
				idx[key(l)] = len(ls)
				ls = append(ls, l)
			case 1:
				id := strings.ToUpper(val("货件号"))
				k := [4]string{id, l.Vendor, l.PO, l.SKU}
				q := num("实发数量")
				if id == "" || seen[k] || q < 1 {
					return bad
				}
				seen[k] = true
				past[id] = true
				ls[ix].Sent += q
			case 2:
				b, u := num("箱数"), num("每箱件数")
				if b < 1 || u < 1 || b*u > 100000000 {
					return bad
				}
				ls[ix].Plan += b * u
			}
		}
	}
	if e = a.replace(source, ls, past); e != nil {
		return e
	}
	if workspace.home != "" {
		dst := filepath.Join(workspace.home, "采购与周报.xlsx")
		if !strings.EqualFold(path, dst) {
			raw, err := os.ReadFile(path)
			if err != nil {
				return err
			}
			if err = os.WriteFile(dst+".tmp", raw, 0600); err != nil {
				return err
			}
			if err = os.Rename(dst+".tmp", dst); err != nil {
				return fmt.Errorf("数据已入库，但工作副本被占用，请关闭 Excel 再导入")
			}
		}
	}
	return nil
}

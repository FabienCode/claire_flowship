package main

import (
	"github.com/xuri/excelize/v2"
	"os"
	"path/filepath"
	"testing"
)

func TestReserve(t *testing.T) {
	path := filepath.Join(t.TempDir(), "中文账本.sqlite")
	a, e := open(path)
	if e != nil {
		t.Fatal(e)
	}
	if e = a.replace("test", []Line{{"厂", "PO", "A", "", 100, 30, 0, 0}, {"厂", "PO", "B", "", 100, 0, 0, 0}}, map[string]bool{"FBA1111111": true}); e != nil {
		t.Fatal(e)
	}
	items := []Ticket{{false, "", "厂", "PO", "A", 70}, {false, "", "厂", "PO", "B", 101}}
	if a.Reserve("FBA2222222", items) == nil {
		t.Fatal("excess")
	}
	v, e := a.View()
	if e != nil || len(v.Tickets) != 0 {
		t.Fatal("rollback", e)
	}
	items[1].Qty = 9
	if a.Reserve("FBA1111111", items) == nil {
		t.Fatal("history")
	}
	if e = a.Reserve("FBA2222222", items); e != nil {
		t.Fatal(e)
	}
	if a.Reserve("fba2222222", items) == nil || a.Demo() == nil {
		t.Fatal("duplicates")
	}
	a.db.Close()
	a, e = open(path)
	if e != nil {
		t.Fatal(e)
	}
	defer a.db.Close()
	v, e = a.View()
	if e != nil || len(v.Tickets) != 2 || v.Lines[0].Held != 70 {
		t.Fatal(v, e)
	}
	if e = a.Release("FBA2222222"); e != nil {
		t.Fatal(e)
	}
	v, e = a.View()
	if e != nil || v.Lines[0].Held != 0 {
		t.Fatal("release")
	}
}
func TestLocalExcel(t *testing.T) {
	if os.Getenv("FLOW_FIXTURES") == "" {
		t.Skip("local fixtures")
	}
	a, e := open(filepath.Join(t.TempDir(), "test.db"))
	if e != nil {
		t.Fatal(e)
	}
	defer a.db.Close()
	if e = a.load("../../outputs/四厂试跑.xlsx"); e != nil {
		t.Fatal(e)
	}
	v, e := a.View()
	if e != nil || len(v.Lines) != 4 || v.Lines[0].Plan != 1000 {
		t.Fatal(v, e)
	}
	f, e := excelize.OpenFile("../../outputs/每周发货/运营发货数据模板.xlsx")
	if e != nil {
		t.Fatal(e)
	}
	defer f.Close()
	path := filepath.Join(t.TempDir(), "模板副本.xlsx")
	if e = f.SaveAs(path); e != nil {
		t.Fatal(e)
	}
	g, e := excelize.OpenFile(path)
	if e != nil {
		t.Fatal(e)
	}
	defer g.Close()
	if len(g.GetSheetList()) != 3 {
		t.Fatal(g.GetSheetList())
	}
	for _, cell := range []string{"B2", "C2", "H2"} {
		x, _ := f.GetCellFormula("发货数据", cell)
		y, _ := g.GetCellFormula("发货数据", cell)
		if x == "" || x != y {
			t.Error(cell, x, y)
		}
	}
}
func TestShippedFromDocuments(t *testing.T) {
	a, err := open(filepath.Join(t.TempDir(), "center.sqlite"))
	if err != nil {
		t.Fatal(err)
	}
	defer a.db.Close()
	if err = a.Demo(); err != nil {
		t.Fatal(err)
	}
	id := "FBA123456789"
	items := []Ticket{{false, "", "泰克", "PO-101", "TK-140-BE", 30}}
	if err = a.Reserve(id, items); err != nil {
		t.Fatal(err)
	}
	if _, err = a.db.Exec("insert into records values(?,?)", id, `{"sent":true}`); err != nil {
		t.Fatal(err)
	}
	view, err := a.View()
	if err != nil {
		t.Fatal(err)
	}
	for _, r := range view.Lines {
		if r.PO == "PO-101" && (r.Held != 0 || r.Sent != 630) {
			t.Fatal(r)
		}
	}
	if a.Release(id) == nil {
		t.Fatal("shipped cannot be released")
	}
	if a.Reserve("FBA0000000", []Ticket{{false, "", "泰克", "PO-101", "TK-140-BE", 371}}) == nil {
		t.Fatal("overship")
	}
}

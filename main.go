package main

import (
	"encoding/json"
	"fmt"
	"io/ioutil"
	"regexp"
	"sort"
	"strconv"
	"strings"
	"time"

	"github.com/lxn/walk"
	. "github.com/lxn/walk/declarative"
	"github.com/xuri/excelize/v2"
)

// ==========================================
// 0. 基礎結構
// ==========================================
type ComboOption struct {
	Name string
}

// ==========================================
// 1. 資料模型
// ==========================================
type Teacher struct {
	Name     string
	Title    string
	BaseLoad int
	IsAdmin  bool
}

type ScheduleEntry struct {
	Teacher   string
	Day       int
	Period    int
	Subject   string
	Grade     string
	ClassName string
	Raw       string
}

type SwapCandidate struct {
	Name    string
	Title   string
	Score   int
	Swaps   string
	Details string
}

type AppState struct {
	Teachers  map[string]*Teacher
	Schedules []ScheduleEntry
}

var state = AppState{
	Teachers:  make(map[string]*Teacher),
	Schedules: []ScheduleEntry{},
}

// ==========================================
// 2. 表格模型
// ==========================================
type MyTableModel struct {
	walk.TableModelBase
	headers []string
	items   [][]string
}

func NewMyTableModel() *MyTableModel  { return &MyTableModel{items: [][]string{}} }
func (m *MyTableModel) RowCount() int { return len(m.items) }
func (m *MyTableModel) Value(row, col int) interface{} {
	if row >= 0 && row < len(m.items) && col >= 0 && col < len(m.items[row]) {
		return m.items[row][col]
	}
	return ""
}
func (m *MyTableModel) UpdateData(headers []string, data [][]string) {
	m.headers = headers
	m.items = data
	m.PublishRowsReset()
}

// ==========================================
// 3. GUI 全域變數
// ==========================================
var (
	mw           *walk.MainWindow
	tv           *walk.TableView
	tableModel   *MyTableModel
	statusLabel  *walk.Label
	teacherCombo *walk.ComboBox
	dayCombo     *walk.ComboBox
	periodCombo  *walk.ComboBox

	teachersList []*ComboOption
	daysList     []*ComboOption
	periodsList  []*ComboOption

	currentMode = 0
)

func main() {
	defer func() {
		if r := recover(); r != nil {
			msg := fmt.Sprintf("嚴重錯誤 (Panic):\n%v\n\n時間: %s", r, time.Now().Format("2006-01-02 15:04:05"))
			ioutil.WriteFile("crash.log", []byte(msg), 0644)
			walk.MsgBox(nil, "程式崩潰", "請查看目錄下的 crash.log 檔案。\n\n錯誤: "+fmt.Sprint(r), walk.MsgBoxIconError)
		}
	}()

	tableModel = NewMyTableModel()

	teachersList = []*ComboOption{{Name: "(請先匯入資料)"}}

	daysList = []*ComboOption{}
	for i := 1; i <= 5; i++ {
		daysList = append(daysList, &ComboOption{Name: fmt.Sprintf("週 %d", i)})
	}

	periodsList = []*ComboOption{}
	for i := 1; i <= 8; i++ {
		periodsList = append(periodsList, &ComboOption{Name: fmt.Sprintf("第 %d 節", i)})
	}

	font := Font{Family: "Microsoft JhengHei UI", PointSize: 10}

	if err := (MainWindow{
		AssignTo: &mw,
		Title:    "智慧排代調課系統 (解析修正版 V4)",
		Size:     Size{Width: 1000, Height: 720},
		Font:     font,
		Layout:   VBox{},
		Children: []Widget{
			Composite{
				Layout: HBox{MarginsZero: true},
				Children: []Widget{
					PushButton{Text: "匯入歸仁 Excel", OnClicked: func() { importExcel(true) }},
					PushButton{Text: "匯入新化 Excel", OnClicked: func() { importExcel(false) }},
					HSpacer{Size: 20},
					PushButton{Text: "匯入 JSON", OnClicked: importJson},
					PushButton{Text: "匯出 JSON", OnClicked: exportJson},
				},
			},
			Composite{
				Layout: HBox{MarginsZero: true},
				Children: []Widget{
					createModeBtn("互調搜尋", 0),
					createModeBtn("空堂查詢", 1),
					createModeBtn("老師課表", 2),
					createModeBtn("班級總覽", 3),
					createModeBtn("節數排名", 4),
				},
			},
			Composite{
				Layout: HBox{MarginsZero: true},
				Children: []Widget{
					Label{Text: "教師:"},
					ComboBox{
						AssignTo:      &teacherCombo,
						Model:         teachersList,
						DisplayMember: "Name",
						MinSize:       Size{Width: 120},
					},
					Label{Text: "時間:"},
					ComboBox{
						AssignTo:      &dayCombo,
						Model:         daysList,
						DisplayMember: "Name",
						CurrentIndex:  0,
						MinSize:       Size{Width: 80},
					},
					ComboBox{
						AssignTo:      &periodCombo,
						Model:         periodsList,
						DisplayMember: "Name",
						CurrentIndex:  0,
						MinSize:       Size{Width: 80},
					},
					PushButton{Text: "執行查詢", OnClicked: updateGrid},
				},
			},
			TableView{
				AssignTo:         &tv,
				Model:            tableModel,
				AlternatingRowBG: true,
				Columns: []TableViewColumn{
					{Title: "結果顯示區", Width: 800},
				},
			},
			Label{AssignTo: &statusLabel, Text: "請先匯入 Excel 檔案..."},
		},
	}.Create()); err != nil {
		msg := "視窗建立失敗！\n\n錯誤訊息: " + err.Error()
		walk.MsgBox(nil, "啟動失敗", msg, walk.MsgBoxIconError)
		return
	}

	mw.Run()
}

func createModeBtn(text string, mode int) PushButton {
	return PushButton{
		Text: text,
		OnClicked: func() {
			currentMode = mode
			updateGrid()
		},
	}
}

// ==========================================
// 4. 核心邏輯
// ==========================================

func updateGrid() {
	if len(state.Teachers) == 0 {
		walk.MsgBox(mw, "提示", "請先匯入 Excel 或 JSON 資料檔案。", walk.MsgBoxIconInformation)
		return
	}

	d := dayCombo.CurrentIndex() + 1
	p := periodCombo.CurrentIndex() + 1
	tName := teacherCombo.Text()

	var headers []string
	var data [][]string

	switch currentMode {
	case 0: // 互調
		if tName == "" || tName == "(請先匯入資料)" {
			walk.MsgBox(mw, "提示", "請先選擇一位老師", walk.MsgBoxIconInformation)
			return
		}
		swaps := findSwaps(tName, d, p)
		headers = []string{"教師", "分數", "方案", "說明"}
		for _, s := range swaps {
			data = append(data, []string{
				fmt.Sprintf("%s (%s)", s.Name, s.Title),
				strconv.Itoa(s.Score),
				s.Swaps,
				s.Details,
			})
		}
		statusLabel.SetText(fmt.Sprintf("找到 %d 個互調方案", len(swaps)))

	case 1: // 空堂
		busy := make(map[string]bool)
		for _, s := range state.Schedules {
			if s.Day == d && s.Period == p {
				busy[s.Teacher] = true
			}
		}
		var free []*Teacher
		for _, t := range state.Teachers {
			if !busy[t.Name] {
				free = append(free, t)
			}
		}
		sort.Slice(free, func(i, j int) bool { return free[i].Name < free[j].Name })
		headers = []string{"教師", "職稱", "基本節數"}
		for _, t := range free {
			data = append(data, []string{t.Name, t.Title, strconv.Itoa(t.BaseLoad)})
		}
		statusLabel.SetText(fmt.Sprintf("週%d 第%d節 共有 %d 位空堂教師", d, p, len(free)))

	case 2: // 課表
		if tName == "" || tName == "(請先匯入資料)" {
			return
		}
		var sch []ScheduleEntry
		for _, s := range state.Schedules {
			if s.Teacher == tName && s.Day == d {
				sch = append(sch, s)
			}
		}
		sort.Slice(sch, func(i, j int) bool { return sch[i].Period < sch[j].Period })
		headers = []string{"節次", "科目", "年級", "班級"}
		for _, s := range sch {
			data = append(data, []string{strconv.Itoa(s.Period), s.Subject, s.Grade, s.ClassName})
		}
		statusLabel.SetText(fmt.Sprintf("%s 週%d 課表", tName, d))

	case 3: // 總覽
		maxClasses := make(map[string]int)
		reNum := regexp.MustCompile(`\d+`)
		for _, s := range state.Schedules {
			if s.Grade != "Unknown" {
				nums := reNum.FindString(s.ClassName)
				if nums != "" {
					c, _ := strconv.Atoi(nums)
					if c > maxClasses[s.Grade] {
						maxClasses[s.Grade] = c
					}
				}
			}
		}
		grades := []string{}
		for k := range maxClasses {
			grades = append(grades, k)
		}
		sort.Slice(grades, func(i, j int) bool {
			order := map[string]int{"一年": 1, "二年": 2, "三年": 3, "七年": 7, "八年": 8, "九年": 9}
			return order[grades[i]] < order[grades[j]]
		})

		headers = []string{"年級", "班級", "科目", "教師"}
		for _, g := range grades {
			max := maxClasses[g]
			for c := 1; c <= max; c++ {
				clsName := fmt.Sprintf("%d班", c)
				subj, tea := "-", "-"
				for _, s := range state.Schedules {
					if s.Day == d && s.Period == p && s.Grade == g && s.ClassName == clsName {
						subj, tea = s.Subject, s.Teacher
						break
					}
				}
				data = append(data, []string{g, clsName, subj, tea})
			}
		}
		statusLabel.SetText(fmt.Sprintf("週%d 第%d節 班級總覽", d, p))

	case 4: // 排名
		counts := make(map[string]int)
		for _, s := range state.Schedules {
			if s.Day == d {
				counts[s.Teacher]++
			}
		}
		type pair struct {
			Name  string
			Count int
		}
		var list []pair
		for k, v := range counts {
			list = append(list, pair{k, v})
		}
		sort.Slice(list, func(i, j int) bool { return list[i].Count > list[j].Count })

		headers = []string{"教師", "當日總節數"}
		for _, item := range list {
			data = append(data, []string{item.Name, strconv.Itoa(item.Count)})
		}
		statusLabel.SetText(fmt.Sprintf("週%d 節數排名", d))
	}

	tv.Columns().Clear()
	for _, h := range headers {
		c := walk.NewTableViewColumn()
		c.SetTitle(h)
		if h == "方案" {
			c.SetWidth(300)
		} else {
			c.SetWidth(120)
		}
		tv.Columns().Add(c)
	}
	tableModel.UpdateData(headers, data)
}

func findSwaps(name string, day, period int) []SwapCandidate {
	var target *ScheduleEntry
	for i := range state.Schedules {
		if state.Schedules[i].Teacher == name && state.Schedules[i].Day == day && state.Schedules[i].Period == period {
			target = &state.Schedules[i]
			break
		}
	}
	if target == nil || !isSwappable(*target) {
		return []SwapCandidate{}
	}

	var mates []ScheduleEntry
	for _, s := range state.Schedules {
		if s.Grade == target.Grade && s.ClassName == target.ClassName {
			mates = append(mates, s)
		}
	}

	busy := make(map[string]bool)
	for _, s := range state.Schedules {
		busy[fmt.Sprintf("%s-%d-%d", s.Teacher, s.Day, s.Period)] = true
	}

	myFree := []struct{ d, p int }{}
	ranges := []int{1, 2, 3, 4, 5, 6, 7}
	if period == 8 {
		ranges = []int{8}
	}

	for d := 1; d <= 5; d++ {
		for _, p := range ranges {
			if !busy[fmt.Sprintf("%s-%d-%d", name, d, p)] {
				myFree = append(myFree, struct{ d, p int }{d, p})
			}
		}
	}

	candidates := []SwapCandidate{}
	mateMap := make(map[string][]ScheduleEntry)
	for _, s := range mates {
		mateMap[s.Teacher] = append(mateMap[s.Teacher], s)
	}

	for candName, slots := range mateMap {
		if candName == name {
			continue
		}
		var swaps []string
		for _, slot := range slots {
			inRange := false
			for _, r := range ranges {
				if slot.Period == r {
					inRange = true
					break
				}
			}
			if !inRange || !isSwappable(slot) {
				continue
			}

			amIFree := false
			for _, f := range myFree {
				if f.d == slot.Day && f.p == slot.Period {
					amIFree = true
					break
				}
			}
			if !amIFree {
				continue
			}
			if busy[fmt.Sprintf("%s-%d-%d", candName, day, period)] {
				continue
			}

			swaps = append(swaps, fmt.Sprintf("週%d第%d(%s)", slot.Day, slot.Period, slot.Subject))
		}

		if len(swaps) > 0 {
			t := state.Teachers[candName]
			title := ""
			if t != nil {
				title = t.Title
			}
			score := 100 + min(len(swaps), 5)*5
			var details []string
			if t != nil && t.IsAdmin {
				score -= 30
				details = append(details, "行政(-30)")
			}
			sameSubj := false
			for _, s := range swaps {
				if strings.Contains(s, target.Subject) {
					sameSubj = true
				}
			}
			if sameSubj {
				score += 50
				details = append(details, "同科(+50)")
			}

			candidates = append(candidates, SwapCandidate{
				Name: candName, Title: title, Score: score,
				Swaps: strings.Join(swaps, ", "), Details: strings.Join(details, ", "),
			})
		}
	}
	sort.Slice(candidates, func(i, j int) bool { return candidates[i].Score > candidates[j].Score })
	return candidates
}

func isSwappable(s ScheduleEntry) bool {
	if strings.Contains(s.Subject, "導師") && s.Day == 1 && s.Period == 1 {
		return false
	}
	if strings.Contains(s.Subject, "社團") || strings.Contains(s.Subject, "體育") {
		return false
	}
	return true
}

func min(a, b int) int {
	if a < b {
		return a
	}
	return b
}
func max(a, b int) int {
	if a > b {
		return a
	}
	return b
}

// ==========================================
// 5. 匯入匯出
// ==========================================
func importExcel(isGuiren bool) {
	dlg := new(walk.FileDialog)
	dlg.Filter = "Excel Files (*.xlsx;*.xls)|*.xlsx;*.xls"
	if ok, _ := dlg.ShowOpenMultiple(mw); ok {
		state.Teachers = make(map[string]*Teacher)
		state.Schedules = []ScheduleEntry{}

		for _, path := range dlg.FilePaths {
			f, err := excelize.OpenFile(path)
			if err != nil {
				walk.MsgBox(mw, "錯誤", "無法開啟檔案: "+path, walk.MsgBoxIconError)
				continue
			}
			if isGuiren {
				loadGuiren(f)
			} else {
				loadXinhua(f)
			}
			f.Close()
		}

		teachersList = []*ComboOption{}
		var tempNames []string
		for k := range state.Teachers {
			tempNames = append(tempNames, k)
		}
		sort.Strings(tempNames)

		for _, name := range tempNames {
			teachersList = append(teachersList, &ComboOption{Name: name})
		}

		teacherCombo.SetModel(teachersList)
		if len(teachersList) > 0 {
			teacherCombo.SetCurrentIndex(0)
		}
		statusLabel.SetText(fmt.Sprintf("匯入完成: %d 位教師, %d 筆課程", len(state.Teachers), len(state.Schedules)))
	}
}

func getCell(f *excelize.File, sheet string, r, c int) string {
	cell, err := excelize.CoordinatesToCellName(c+1, r+1)
	if err != nil {
		return ""
	}
	val, err := f.GetCellValue(sheet, cell)
	if err != nil {
		return ""
	}
	return strings.TrimSpace(val)
}

func chineseToInt(s string) int {
	if s == "" {
		return 0
	}
	if v, err := strconv.Atoi(s); err == nil {
		return v
	}
	charmap := map[rune]int{'零': 0, '一': 1, '二': 2, '三': 3, '四': 4, '五': 5, '六': 6, '七': 7, '八': 8, '九': 9, '十': 10, '壹': 1, '貳': 2, '參': 3}
	runes := []rune(s)
	if len(runes) == 1 {
		return charmap[runes[0]]
	}
	if strings.Contains(s, "十") {
		parts := strings.Split(s, "十")
		l, r := 1, 0
		if len(parts[0]) > 0 {
			l = charmap[[]rune(parts[0])[0]]
		}
		if len(parts) > 1 && len(parts[1]) > 0 {
			r = charmap[[]rune(parts[1])[0]]
		}
		return l*10 + r
	}
	return 0
}

func normGrade(g string) string {
	if strings.ContainsAny(g, "7七") {
		return "七年"
	}
	if strings.ContainsAny(g, "8八") {
		return "八年"
	}
	if strings.ContainsAny(g, "9九") {
		return "九年"
	}
	if strings.ContainsAny(g, "1一壹") {
		return "一年"
	}
	if strings.ContainsAny(g, "2二貳") {
		return "二年"
	}
	if strings.ContainsAny(g, "3三參") {
		return "三年"
	}
	return "Unknown"
}

// ★★★ 關鍵修正：寬鬆的科目名稱正規化 ★★★
func normSubj(s string, p int) string {
	// 1. 去除兼、特等前綴
	rePrefix := regexp.MustCompile(`^(兼|特)\s*`)
	s = rePrefix.ReplaceAllString(s, "")

	// 2. 替換縮寫，但「保留」後面的文字 (例如：表藝E化教室 -> 表演藝術E化教室)
	s = strings.ReplaceAll(s, "表藝", "表演藝術")
	s = strings.ReplaceAll(s, "視藝", "視覺藝術")
	s = strings.ReplaceAll(s, "生科", "生活科技")
	s = strings.ReplaceAll(s, "資科", "資訊科技")
	s = strings.ReplaceAll(s, "健教", "健康教育")

	// 3. 處理特定單字輔導課
	m := map[string]string{
		"國輔": "國文", "社輔": "社會", "英輔": "英語",
		"自輔": "自然", "數輔": "數學", "班輔": "班級輔導",
	}
	for k, v := range m {
		if strings.Contains(s, k) {
			// 輔導課通常沒有教室編號，直接替換較安全
			return v
		}
	}

	// 4. 只保留：中文字、英文字母 (a-z, A-Z)、數字、空白
	// 把其他奇怪的符號 (如括號、底線等) 刪掉
	reKeep := regexp.MustCompile(`[^\p{Han}a-zA-Z0-9\s]+`)
	s = reKeep.ReplaceAllString(s, "")

	return strings.TrimSpace(s)
}

// 歸仁解析邏輯
func loadGuiren(f *excelize.File) {
	for _, sheet := range f.GetSheetList() {
		a1 := getCell(f, sheet, 0, 0)
		if a1 == "" {
			continue
		}
		name, title := "", ""
		if strings.Contains(a1, ":") || strings.Contains(a1, "：") {
			parts := strings.Split(strings.ReplaceAll(a1, "：", ":"), ":")
			title = strings.TrimSpace(parts[0])
			if len(parts) > 1 {
				name = strings.TrimSpace(parts[1])
			}
		} else {
			re := regexp.MustCompile(`([\p{Han}]{2,4})`)
			match := re.FindStringSubmatch(a1)
			if len(match) > 1 {
				name = match[1]
			}
		}
		if len(name) < 2 {
			continue
		}
		base := chineseToInt(getCell(f, sheet, 12, 2)) + chineseToInt(getCell(f, sheet, 13, 2))
		isAdmin := (strings.Contains(title, "組長") || strings.Contains(title, "主任")) && !(strings.Contains(title, "導師") || strings.Contains(title, "專任"))
		if _, exists := state.Teachers[name]; !exists {
			state.Teachers[name] = &Teacher{Name: name, Title: title, BaseLoad: 0, IsAdmin: isAdmin}
		}
		state.Teachers[name].BaseLoad += base
		colToDay := []int{5, 4, 3, 2, 1}
		for r := 3; r <= 10; r++ {
			for c := 0; c <= 4; c++ {
				txt := getCell(f, sheet, r, c)
				if txt == "" {
					continue
				}

				// ★ 解析邏輯修正：先分離班級，剩下的全部當作科目 (包含教室名稱) ★
				lines := strings.Split(txt, "\n")
				subj, grade, cls := "", "Unknown", ""

				// 嘗試找最後一行的班級資訊
				lastLine := lines[len(lines)-1]
				reCls := regexp.MustCompile(`([一二三七八九123789])年?([一二三四五六七八九十\d]+)班`)
				m := reCls.FindStringSubmatch(lastLine)

				if len(m) > 2 {
					// 成功找到班級，最後一行是班級，前面都是科目
					grade = normGrade(m[1])
					cls = strconv.Itoa(chineseToInt(m[2])) + "班"
					if len(lines) > 1 {
						subj = strings.Join(lines[:len(lines)-1], "") // 接起來
					}
				} else {
					// 沒換行，嘗試在整串字裡找班級
					subj = txt
					loc := reCls.FindStringIndex(txt)
					if loc != nil {
						// 找到了，把班級挖出來
						clsPart := txt[loc[0]:loc[1]]
						m2 := reCls.FindStringSubmatch(clsPart)
						if len(m2) > 2 {
							grade = normGrade(m2[1])
							cls = strconv.Itoa(chineseToInt(m2[2])) + "班"
						}
						// 科目 = 總字串 - 班級字串
						subj = strings.Replace(txt, clsPart, "", 1)
					}
				}

				subj = normSubj(subj, r-2)
				state.Schedules = append(state.Schedules, ScheduleEntry{
					Teacher: name, Day: colToDay[c], Period: r - 2,
					Subject: subj, Grade: grade, ClassName: cls, Raw: txt,
				})
			}
		}
	}
}

// 新化解析邏輯
func loadXinhua(f *excelize.File) {
	for i := 0; i < f.SheetCount; i += 2 {
		sheets := f.GetSheetList()
		if i >= len(sheets) {
			break
		}
		infoSheet := sheets[i]
		schedSheet := ""
		if i+1 < len(sheets) {
			schedSheet = sheets[i+1]
		}
		sheetTeachers := []*Teacher{}
		checks := []struct{ r, c, br, bc int }{{0, 0, 0, 2}, {0, 4, 0, 5}}
		for _, chk := range checks {
			rawName := getCell(f, infoSheet, chk.r, chk.c)
			re := regexp.MustCompile(`([\p{Han}]{2,4})`)
			m := re.FindStringSubmatch(rawName)
			if len(m) > 1 {
				name := m[1]
				base := chineseToInt(getCell(f, infoSheet, chk.br, chk.bc))
				title := ""
				if strings.Contains(rawName, "組長") || strings.Contains(rawName, "主任") {
					title = "行政"
				}
				sheetTeachers = append(sheetTeachers, &Teacher{Name: name, Title: title, BaseLoad: base})
			}
		}
		if len(sheetTeachers) == 0 {
			// Fallback logic
			for r := 0; r < 4; r++ {
				for c := 0; c < 20; c++ {
					val := getCell(f, infoSheet, r, c)
					re := regexp.MustCompile(`([\p{Han}]{2,4})`)
					m := re.FindStringSubmatch(val)
					if len(m) > 1 && !strings.Contains(val, "班級") {
						n := m[1]
						found := false
						for _, t := range sheetTeachers {
							if t.Name == n {
								found = true
								break
							}
						}
						if !found {
							t := ""
							if strings.Contains(val, "組長") || strings.Contains(val, "主任") {
								t = "行政"
							}
							b := 0
							for cc := max(0, c-3); cc <= c+3; cc++ {
								tv := chineseToInt(getCell(f, infoSheet, r, cc))
								if tv > 0 {
									b = tv
									break
								}
							}
							sheetTeachers = append(sheetTeachers, &Teacher{Name: n, Title: t, BaseLoad: b})
						}
					}
				}
				if len(sheetTeachers) > 0 {
					break
				}
			}
		}

		if schedSheet != "" {
			blocks := []struct{ r, c int }{{1, 1}, {1, 9}}
			for bIdx, blk := range blocks {
				if bIdx >= len(sheetTeachers) {
					break
				}
				t := sheetTeachers[bIdx]
				if _, ok := state.Teachers[t.Name]; !ok {
					state.Teachers[t.Name] = t
				}
				state.Teachers[t.Name].BaseLoad += t.BaseLoad
				for rOff := 0; rOff < 8; rOff++ {
					for cOff := 0; cOff < 5; cOff++ {
						txt := getCell(f, schedSheet, blk.r+rOff, blk.c+cOff)
						if txt == "" {
							continue
						}
						subj := strings.Fields(txt)[0]
						grade, cls := "Unknown", ""
						re := regexp.MustCompile(`([七八九789])年?(\d+班|\d+|\S+班)?`)
						m := re.FindStringSubmatch(txt)
						if len(m) > 1 {
							grade = normGrade(m[1])
							if len(m) > 2 {
								d := regexp.MustCompile(`\D`).ReplaceAllString(m[2], "")
								if d != "" {
									dv, _ := strconv.Atoi(d)
									cls = fmt.Sprintf("%d班", dv%100)
								}
							}
						}
						subj = normSubj(subj, rOff+1)
						state.Schedules = append(state.Schedules, ScheduleEntry{
							Teacher: t.Name, Day: cOff + 1, Period: rOff + 1,
							Subject: subj, Grade: grade, ClassName: cls, Raw: txt,
						})
					}
				}
			}
		}
	}
}

func importJson() {
	dlg := new(walk.FileDialog)
	dlg.Filter = "JSON Files (*.json)|*.json"
	if ok, _ := dlg.ShowOpen(mw); ok {
		data, _ := ioutil.ReadFile(dlg.FilePath)
		json.Unmarshal(data, &state)

		teachersList = []*ComboOption{}
		var tempNames []string
		for k := range state.Teachers {
			tempNames = append(tempNames, k)
		}
		sort.Strings(tempNames)
		for _, name := range tempNames {
			teachersList = append(teachersList, &ComboOption{Name: name})
		}

		teacherCombo.SetModel(teachersList)
		statusLabel.SetText("JSON 匯入成功")
	}
}

func exportJson() {
	dlg := new(walk.FileDialog)
	dlg.Filter = "JSON Files (*.json)|*.json"
	if ok, _ := dlg.ShowSave(mw); ok {
		file, _ := json.MarshalIndent(state, "", " ")
		ioutil.WriteFile(dlg.FilePath, file, 0644)
		statusLabel.SetText("JSON 匯出成功")
	}
}

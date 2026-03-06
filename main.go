package main

import (
	"bufio"
	"bytes"
	"crypto/md5"
	_ "embed"
	"flag"
	"fmt"
	"image"
	"image/png"
	"io"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strconv"
	"strings"
	"sync"
	"time"

	"github.com/jung-kurt/gofpdf"
	"github.com/skip2/go-qrcode"
	"github.com/xuri/excelize/v2"
)

//go:embed msyhb.ttf
var fontMSYHB []byte

// outputHash 根据输入路径生成 8 位哈希，用于输出文件名
func outputHash(inputPath string) string {
	h := md5.New()
	io.WriteString(h, filepath.Clean(inputPath))
	return fmt.Sprintf("%08x", h.Sum(nil))[:8]
}

// bufferPool 复用 bytes.Buffer，减少 PNG 编码时的内存分配
var bufferPool = sync.Pool{
	New: func() interface{} { return new(bytes.Buffer) },
}

type Asset struct {
	Org   string
	Code  string
	Name  string
	Start string
}

// appVersion 为程序全局版本号，后续可用 -ldflags 覆盖该值实现自动化发版
var appVersion = "1.0.0"

var columnKeywords = map[string][]string{
	"org": {
		"资产组织",
		"组织",
		"部门",
	},
	"code": {
		"资产编码",
		"资产编号",
		"编码",
		"编号",
	},
	"name": {
		"资产名称",
		"名称",
	},
	"start": {
		"开始使用日期",
		"使用日期",
		"开始日期",
		"日期",
	},
}

func main() {
	// 命令行参数：-qr 生成二维码（默认 false），-o 输出路径，-install 静默安装
	withQR := flag.Bool("qr", false, "生成带二维码的卡片")
	outPath := flag.String("o", "", "输出 PDF 路径，默认 xlsx 同目录 assettag_8位哈希.pdf")
	doInstall := flag.Bool("install", false, "静默安装到系统（内部使用）")
	flag.Parse()

	// Windows 启动时先检查已安装版本：如果当前程序版本更高，则自动执行覆盖升级
	if runtime.GOOS == "windows" && !*doInstall {
		if upgraded, err := tryAutoUpgradeInstalled(); err != nil {
			fmt.Println("自动升级检查失败:", err)
		} else if upgraded && len(flag.Args()) == 0 {
			fmt.Println("检测到更高版本，已自动升级系统安装版本。")
			return
		}
	}

	// Windows 首次运行且无文件参数时：询问是否安装（右键传文件时不再询问）
	if runtime.GOOS == "windows" && !*doInstall && len(flag.Args()) == 0 {
		if tryFirstRunInstall() {
			return
		}
	}

	// 确定输入 xlsx：参数传入（支持拖拽到程序图标）或交互选择
	var xlsxFile string
	if args := flag.Args(); len(args) >= 1 {
		xlsxFile = args[0]
		// 拖拽时路径可能带引号
		xlsxFile = strings.Trim(xlsxFile, "\"'")
	}
	if xlsxFile == "" {
		files, _ := filepath.Glob("*.xlsx")
		if len(files) == 0 {
			fmt.Println("未找到 Excel 文件，请将 xlsx 文件拖拽到程序上运行，或在同目录放置 xlsx")
			return
		}
		reader := bufio.NewReader(os.Stdin)
		fmt.Println("请选择 Excel 文件:")
		for i, f := range files {
			fmt.Printf("%d) %s\n", i+1, f)
		}
		fmt.Print("输入序号: ")
		input, _ := reader.ReadString('\n')
		idx, _ := strconv.Atoi(strings.TrimSpace(input))
		if idx < 1 || idx > len(files) {
			fmt.Println("选择错误")
			return
		}
		xlsxFile = files[idx-1]
	}
	isWindowsContext := runtime.GOOS == "windows" && len(flag.Args()) >= 1 && *outPath == ""
	// 确定输出路径：默认 xlsx 同目录 assettag_8位哈希.pdf
	if *outPath == "" {

		if isWindowsContext {
			tmpDir := os.TempDir()
			*outPath = filepath.Join(tmpDir, "assettag_"+outputHash(xlsxFile)+".pdf")
		} else {
			*outPath = filepath.Join(filepath.Dir(xlsxFile), "assettag_"+outputHash(xlsxFile)+".pdf")
		}

	}

	fmt.Println("读取 Excel:", xlsxFile)

	data, err := readExcelStream(xlsxFile)
	if err != nil {
		fmt.Println(err)
		return
	}

	fmt.Println("生成 PDF...")

	err = generatePDF(data, *withQR, *outPath)
	if err != nil {
		fmt.Println(err)
		return
	}

	fmt.Println("完成:", *outPath)
	if isWindowsContext {

		err := exec.Command(
			"rundll32",
			"url.dll,FileProtocolHandler",
			*outPath,
		).Start()

		if err != nil {
			fmt.Println("打开PDF失败:", err)
		}
	}
	if runtime.GOOS == "windows" && strings.Contains(*outPath, os.TempDir()) {
		go func(path string) {
			time.Sleep(10 * time.Minute)
			os.Remove(path)
		}(*outPath)
	}
}

func matchColumn(cell string) string {

	cell = strings.TrimSpace(cell)

	for key, words := range columnKeywords {
		for _, w := range words {
			if strings.Contains(cell, w) {
				return key
			}
		}
	}

	return ""
}

// tryFirstRunInstall Windows 首次运行询问安装，返回 true 表示已安装并退出
func tryFirstRunInstall() bool {
	localAppData := os.Getenv("LOCALAPPDATA")
	if localAppData == "" {
		return false
	}
	installDir := filepath.Join(localAppData, "assettag")
	askedFile := filepath.Join(installDir, "asked")

	// 已询问过则跳过
	if _, err := os.Stat(askedFile); err == nil {
		return false
	}

	reader := bufio.NewReader(os.Stdin)
	fmt.Println("\n首次运行 AssetTag")
	fmt.Print("是否安装到系统？安装后可右键 xlsx 文件一键转换 (y/n): ")
	input, _ := reader.ReadString('\n')
	ans := strings.ToLower(strings.TrimSpace(input))
	if ans != "y" && ans != "yes" {
		os.MkdirAll(installDir, 0755)
		os.WriteFile(askedFile, []byte("declined"), 0644)
		return false
	}

	// 执行安装
	if err := runWindowsInstall(installDir); err != nil {
		fmt.Println("安装失败:", err)
		os.MkdirAll(installDir, 0755)
		os.WriteFile(askedFile, []byte("failed"), 0644)
		return false
	}

	os.MkdirAll(installDir, 0755)
	os.WriteFile(askedFile, []byte("installed"), 0644)
	fmt.Println("安装完成。请重新打开终端或资源管理器，右键 xlsx 文件即可使用「AssetTag 转换」")
	return true
}

// tryAutoUpgradeInstalled 检查已安装版本，若当前程序版本更高则自动升级
func tryAutoUpgradeInstalled() (bool, error) {
	localAppData := os.Getenv("LOCALAPPDATA")
	if localAppData == "" {
		return false, nil
	}
	installDir := filepath.Join(localAppData, "assettag")
	versionFile := filepath.Join(installDir, "version")

	installedVerBytes, err := os.ReadFile(versionFile)
	if err != nil {
		// 未安装或尚未写入版本文件时，视为无需自动升级
		return false, nil
	}
	installedVer := strings.TrimSpace(string(installedVerBytes))
	if installedVer == "" {
		return false, nil
	}

	if compareVersion(appVersion, installedVer) <= 0 {
		return false, nil
	}

	if err := runWindowsInstall(installDir); err != nil {
		return false, err
	}
	return true, nil
}

// runWindowsInstall 复制自身到安装目录、添加 PATH、注册右键菜单
func runWindowsInstall(installDir string) error {
	// 关键：先确保安装目录存在，避免首次安装时 os.Create(destExe) 因父目录缺失失败
	if err := os.MkdirAll(installDir, 0755); err != nil {
		return fmt.Errorf("创建安装目录失败: %w", err)
	}

	self, err := os.Executable()
	if err != nil {
		return err
	}
	destExe := filepath.Join(installDir, "assettag.exe")
	if err := copyFile(self, destExe); err != nil {
		return fmt.Errorf("复制失败: %w", err)
	}

	// 写入安装版本文件，供后续启动时判断是否需要自动升级
	versionFile := filepath.Join(installDir, "version")
	if err := os.WriteFile(versionFile, []byte(appVersion), 0644); err != nil {
		return fmt.Errorf("写入版本文件失败: %w", err)
	}

	// 关键：生成无黑窗启动器，右键菜单通过 wscript 调用，避免直接启动控制台程序弹出黑窗口
	launcherPath := filepath.Join(installDir, "assettag-launcher.vbs")
	if err := writeWindowsHiddenLauncher(launcherPath, destExe); err != nil {
		return fmt.Errorf("写入启动器失败: %w", err)
	}

	// 添加安装目录到用户 PATH
	pathVal := os.Getenv("Path")
	pathVal = strings.Trim(pathVal, ";")
	if pathVal != "" && !strings.Contains(pathVal, installDir) {
		newPath := pathVal + ";" + installDir
		// 写入用户环境变量
		if err := setUserEnvPath(newPath); err != nil {
			fmt.Println("添加 PATH 失败（可手动添加）:", err)
		}
	}

	// 注册右键菜单：.xlsx -> AssetTag 转换
	if err := registerXlsxContextMenu(launcherPath); err != nil {
		return fmt.Errorf("注册表失败: %w", err)
	}
	return nil
}

func copyFile(src, dst string) error {
	// 源与目标相同（大小写不敏感）时无需复制，避免自覆盖导致可执行文件被截断
	srcClean := filepath.Clean(src)
	dstClean := filepath.Clean(dst)
	if runtime.GOOS == "windows" {
		if strings.EqualFold(srcClean, dstClean) {
			return nil
		}
	} else if srcClean == dstClean {
		return nil
	}

	r, err := os.Open(src)
	if err != nil {
		return err
	}
	defer r.Close()
	w, err := os.Create(dst)
	if err != nil {
		return err
	}
	defer w.Close()
	_, err = io.Copy(w, r)
	return err
}

// compareVersion 比较 a/b 两个版本号（如 1.2.10），返回 1(a>b)、0(=)、-1(a<b)
func compareVersion(a, b string) int {
	parse := func(v string) []int {
		parts := strings.Split(strings.TrimSpace(v), ".")
		out := make([]int, 0, len(parts))
		for _, p := range parts {
			p = strings.TrimSpace(p)
			if p == "" {
				out = append(out, 0)
				continue
			}
			// 只解析前导数字，兼容 1.2.3-beta 这类版本写法
			i := 0
			for i < len(p) && p[i] >= '0' && p[i] <= '9' {
				i++
			}
			numStr := p[:i]
			if numStr == "" {
				out = append(out, 0)
				continue
			}
			n, err := strconv.Atoi(numStr)
			if err != nil {
				out = append(out, 0)
				continue
			}
			out = append(out, n)
		}
		return out
	}

	av := parse(a)
	bv := parse(b)
	n := len(av)
	if len(bv) > n {
		n = len(bv)
	}
	for i := 0; i < n; i++ {
		ai, bi := 0, 0
		if i < len(av) {
			ai = av[i]
		}
		if i < len(bv) {
			bi = bv[i]
		}
		if ai > bi {
			return 1
		}
		if ai < bi {
			return -1
		}
	}
	return 0
}

func setUserEnvPath(newPath string) error {
	// 使用 reg 写入 HKCU\Environment\Path
	return runReg("add", "HKCU\\Environment", "/v", "Path", "/t", "REG_EXPAND_SZ", "/d", newPath, "/f")
}

func writeWindowsHiddenLauncher(launcherPath, exePath string) error {
	// 使用 WScript.Shell.Run 的 windowstyle=0 隐藏窗口运行 exe，避免右键转换时出现黑框
	script := fmt.Sprintf(`Set shell = CreateObject("WScript.Shell")
If WScript.Arguments.Count = 0 Then
    WScript.Quit 1
End If
shell.Run """" & "%s" & """" & " " & """" & WScript.Arguments(0) & """", 0, False
`, strings.ReplaceAll(exePath, `"`, `""`))
	return os.WriteFile(launcherPath, []byte(script), 0644)
}

func registerXlsxContextMenu(launcherPath string) error {
	// HKCU\Software\Classes\.xlsx\Shell\AssetTagConvert
	// 使用引号包裹路径，支持空格
	// 通过 wscript 启动 .vbs 启动器，运行时不弹控制台窗口
	cmd := fmt.Sprintf("wscript.exe \"%s\" \"%%1\"", launcherPath)
	key := `HKCU\Software\Classes\.xlsx\Shell\AssetTagConvert`
	if err := runReg("add", key, "/ve", "/d", "AssetTag 转换", "/f"); err != nil {
		return err
	}
	keyCmd := key + `\command`
	return runReg("add", keyCmd, "/ve", "/d", cmd, "/f")
}

func runReg(args ...string) error {
	cmd := exec.Command("reg", args...)
	cmd.Stdout = os.Stdout
	cmd.Stderr = os.Stderr
	return cmd.Run()
}

func readExcelStream(path string) ([]Asset, error) {

	f, err := excelize.OpenFile(path)
	if err != nil {
		return nil, err
	}

	sheet := f.GetSheetName(0)

	// 用 GetCellValue 逐格读取，完全避开 Rows/Columns 流式 API 的缓冲区复用问题
	headerRow := 0
	headerMap := map[string]int{}

	for r := 1; r <= 50; r++ {
		tmpMap := map[string]int{}
		for c := 1; c <= 50; c++ {
			cell, _ := excelize.CoordinatesToCellName(c, r)
			val, _ := f.GetCellValue(sheet, cell)
			val = strings.TrimSpace(val)
			if key := matchColumn(val); key != "" {
				// 只保留每个字段的首次匹配列，避免“商品编码”“商品名称”等右侧列覆盖真正的资产列
				if _, exists := tmpMap[key]; !exists {
					tmpMap[key] = c - 1
				}
			}
		}
		// 必须匹配到至少 3 个不同字段（org/code/name/start），避免同一关键词多列导致列映射错乱
		if len(tmpMap) >= 3 {
			headerRow = r
			headerMap = tmpMap
			fmt.Println("识别表头行:", r)
			break
		}
	}

	if headerRow == 0 {
		return nil, fmt.Errorf("未找到包含资产组织、编码、名称、日期的表头行")
	}

	// 预分配切片，减少 append 扩容
	assets := make([]Asset, 0, 256)
	emptyCount := 0
	const maxEmpty = 5

	for r := headerRow + 1; r <= 100000; r++ {
		get := func(col0 int) string {
			cell, err := excelize.CoordinatesToCellName(col0+1, r)
			if err != nil {
				return ""
			}
			val, _ := f.GetCellValue(sheet, cell)
			return strings.TrimSpace(val)
		}
		safeGet := func(key string) string {
			col, ok := headerMap[key]
			if !ok {
				return ""
			}
			return get(col)
		}

		a := Asset{
			Org:   safeGet("org"),
			Code:  safeGet("code"),
			Name:  safeGet("name"),
			Start: safeGet("start"),
		}

		if a.Code == "" {
			emptyCount++
			if emptyCount >= maxEmpty {
				break
			}
			continue
		}
		emptyCount = 0
		assets = append(assets, a)
	}

	return assets, nil
}

// processQRImage 生成并裁剪二维码 PNG，使用 bufferPool 减少分配
func processQRImage(code string) []byte {
	pngData, err := qrcode.Encode(code, qrcode.Medium, 256)
	if err != nil {
		return nil
	}
	img, _, err := image.Decode(bytes.NewReader(pngData))
	if err != nil {
		return pngData
	}
	b := img.Bounds()
	crop := b.Dx() / 8
	if crop <= 0 || b.Dx() <= crop*2 || b.Dy() <= crop*2 {
		return pngData
	}
	subImg, ok := img.(interface {
		SubImage(image.Rectangle) image.Image
	})
	if !ok {
		return pngData
	}
	buf := bufferPool.Get().(*bytes.Buffer)
	buf.Reset()
	defer bufferPool.Put(buf)
	if png.Encode(buf, subImg.SubImage(image.Rect(crop, crop, b.Dx()-crop, b.Dy()-crop))) != nil {
		return pngData
	}
	// 复制出独立切片，因 Buffer 归还 pool 后会被复用
	result := make([]byte, buf.Len())
	copy(result, buf.Bytes())
	return result
}

// generateQRImagesParallel 并发生成所有资产的二维码 PNG
func generateQRImagesParallel(assets []Asset) [][]byte {
	results := make([][]byte, len(assets))
	var wg sync.WaitGroup
	for i := range assets {
		wg.Add(1)
		go func(idx int) {
			defer wg.Done()
			results[idx] = processQRImage(assets[idx].Code)
		}(i)
	}
	wg.Wait()
	return results
}

func generatePDF(data []Asset, withQR bool, outputPath string) error {

	pdf := gofpdf.NewCustom(&gofpdf.InitType{
		UnitStr: "mm",
		Size: gofpdf.SizeType{
			Wd: 45,
			Ht: 21,
		},
	})

	// 使用项目内嵌的 msyhb 字体（微软雅黑粗体，编译时嵌入）
	pdf.AddUTF8FontFromBytes("zh", "", fontMSYHB)
	pdf.AddUTF8FontFromBytes("zh", "B", fontMSYHB)
	pdf.SetFont("zh", "B", 7)

	pdf.SetMargins(2, 2, 2)
	pdf.SetAutoPageBreak(false, 0) // 禁用自动分页，确保一张卡片内容不被打断

	const (
		cardW  = 45.0
		cardH  = 21.0
		qrSize = 7.0 // 缩小二维码尺寸
		qrGap  = 1.0 // 二维码与卡片边缘的页边距
		lineHt = 3.0
	)

	// 带二维码时第三、四行需避让；不带时全部用全宽
	fullW := cardW - 2 - 2 // 左右边距各 2
	avoidW := cardW - 2 - qrSize - qrGap - 2

	// 可换行字段预留 2 行：换行则显示内容，不换行则留空白行，保证多张卡片视觉效果一致
	const slotLines = 2
	slotHt := lineHt * slotLines

	// 带二维码时，并发预生成所有二维码 PNG，避免在 PDF 循环中阻塞
	var qrData [][]byte
	if withQR && len(data) > 0 {
		qrData = generateQRImagesParallel(data)
	}

	for i, a := range data {
		pdf.AddPage()

		w34 := fullW
		if withQR {
			w34 = avoidW
		}

		// 绘制带标签的字段：标签与内容分离，换行时内容与首行对齐
		drawField := func(label string, value string, w float64, reserveSlot bool) float64 {
			labelW := pdf.GetStringWidth(label)
			yStart := pdf.GetY()
			pdf.CellFormat(labelW, lineHt, label, "", 0, "", false, 0, "")
			pdf.SetXY(2+labelW, yStart)
			pdf.MultiCell(w-labelW, lineHt, value, "", "", false)
			yEnd := pdf.GetY()
			if reserveSlot && (yEnd-yStart) < slotHt {
				// 不换行时留空白行，占满 2 行高度
				pdf.SetXY(2, yStart+slotHt)
			}
			return pdf.GetY() + 0.5
		}

		y := 3.0
		pdf.SetXY(1.5, y)
		y = drawField("所属机构: ", a.Org, fullW, true)
		pdf.SetXY(1.5, y)
		y = drawField("资产称号: ", a.Name, w34, false) // 与财务编码之间不换行
		pdf.SetXY(1.5, y)
		y = drawField("财务编码: ", a.Code, fullW, false)
		pdf.SetXY(1.5, y)
		drawField("开始时间: ", a.Start, w34, false)

		if withQR && i < len(qrData) && len(qrData[i]) > 0 {
			// 使用预生成的二维码，零拷贝传入 Reader
			name := "qr_" + a.Code
			opt := gofpdf.ImageOptions{ImageType: "PNG"}
			pdf.RegisterImageOptionsReader(name, opt, bytes.NewReader(qrData[i]))
			pdf.ImageOptions(name, cardW-qrGap-qrSize, cardH-qrGap-qrSize, qrSize, qrSize, false, opt, 0, "")
		}
	}

	return pdf.OutputFileAndClose(outputPath)
}

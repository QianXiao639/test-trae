package main

import (
	"fmt"
	"log"

	"github.com/xuri/excelize/v2"
)

func main() {
	// 打开Excel文件
	f, err := excelize.OpenFile("review.xlsx")
	if err != nil {
		log.Fatal(err)
	}
	defer func() {
		// 关闭文件
		if err := f.Close(); err != nil {
			log.Fatal(err)
		}
	}()

	// 打印当前工作表的列表和索引
	sheets := f.GetSheetList()
	fmt.Println("当前工作表列表:")
	for i, sheet := range sheets {
		fmt.Printf("索引: %d, 名称: %s\n", i, sheet)
	}

	// 获取源工作表的索引
	sourceIndex, err := f.GetSheetIndex("1")
	if err != nil {
		log.Fatalf("获取源工作表\"1\"的索引失败: %v", err)
	}
	if sourceIndex == -1 {
		log.Fatalf("源工作表\"1\"不存在")
	}
	fmt.Printf("源工作表\"1\"的索引: %d\n", sourceIndex)

	// 获取当前工作表的数量
	sheetCount := len(sheets)
	fmt.Printf("当前工作表的数量: %d\n", sheetCount)

	// 复制源工作表到新的工作表（添加到最后）
	if err := f.CopySheet(sourceIndex, sheetCount); err != nil {
		log.Fatal(err)
	}

	// 设置新工作表的名称为"1副本"
	if err := f.SetSheetName(f.GetSheetName(sheetCount), "1副本"); err != nil {
		log.Fatal(err)
	}

	// 保存文件
	if err := f.Save(); err != nil {
		log.Fatal(err)
	}

	fmt.Println("Sheet复制成功！")
	fmt.Println("注意：当前版本的excelize库不支持复制包含图片的工作表，仅复制了单元格值和公式。")
}

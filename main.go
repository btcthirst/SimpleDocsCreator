package main

import (
	"fmt"
	"log"
	"strconv"

	// Імпорти для docx (gooxml)
	"github.com/baliance/gooxml/common/color"
	"github.com/baliance/gooxml/document"
	"github.com/baliance/gooxml/measurement/twips"
	"github.com/baliance/gooxml/schema/wml"

	// Імпорт для excelize
	"github.com/xuri/excelize/v2"
)

// Person - наша структура даних для персони
// (залишається без змін)
type Person struct {
	ID    int
	Name  string
	Email string
	City  string
}

// --- Глобальна змінна `people` видалена звідси ---

func main() {
	// --- Приклад 1: Створення одного звіту з повним набором даних ---
	log.Println("--- Завдання 1: Створення загального звіту ---")

	// Тепер дані живуть у main
	allPeople := []Person{
		{1, "Іван Петренко", "ivan@example.com", "Київ"},
		{2, "Марія Ковальчук", "maria@example.com", "Львів"},
		{3, "Степан Бойко", "stepan@example.com", "Одеса"},
		{4, "Ольга Василенко", "olga@example.com", "Київ"}, // Змінив місто для прикладу
	}

	// Передаємо `allPeople` як аргумент
	if err := createExcelReport("general_report.xlsx", allPeople); err != nil {
		log.Fatalf("Помилка створення загального Excel файлу: %v", err)
	}
	log.Println("✅ Загальний Excel звіт створено: general_report.xlsx")

	// Так само передаємо `allPeople` в docx
	if err := createDocxReport("general_report.docx", allPeople); err != nil {
		log.Fatalf("Помилка створення загального Word файлу: %v", err)
	}
	log.Println("✅ Загальний Word звіт створено: general_report.docx")

	// --- Приклад 2: Створення кількох звітів у циклі ---
	log.Println("\n--- Завдання 2: Створення звітів по філіях (у циклі) ---")

	// Готуємо дані для кількох звітів.
	// `map` чудово підходить: ключ - назва звіту, значення - дані
	reportsData := map[string][]Person{
		"Kiyv_Office": {
			{1, "Іван Петренко", "ivan@example.com", "Київ"},
			{4, "Ольга Василенко", "olga@example.com", "Київ"},
		},
		"Lviv_Office": {
			{2, "Марія Ковальчук", "maria@example.com", "Львів"},
		},
		"Odesa_Office": {
			{3, "Степан Бойко", "stepan@example.com", "Одеса"},
		},
	}

	// Запускаємо цикл по наших даних
	for reportName, reportData := range reportsData {
		log.Printf("... Створення звіту для: %s", reportName)

		// 1. Генеруємо унікальні імена файлів
		excelFilename := fmt.Sprintf("report_%s.xlsx", reportName)
		docxFilename := fmt.Sprintf("report_%s.docx", reportName)

		// 2. Викликаємо наші функції з даними для *цієї* ітерації
		if err := createExcelReport(excelFilename, reportData); err != nil {
			log.Printf("!! Помилка Excel для %s: %v", reportName, err)
		} else {
			log.Printf("   ✅ Створено: %s", excelFilename)
		}

		if err := createDocxReport(docxFilename, reportData); err != nil {
			log.Printf("!! Помилка Word для %s: %v", reportName, err)
		} else {
			log.Printf("   ✅ Створено: %s", docxFilename)
		}
	}

	log.Println("\n--- Всі завдання виконано ---")
}

// createExcelReport створює XLSX файл з даними
// (ОНОВЛЕНО: приймає `data []Person`)
func createExcelReport(filename string, data []Person) error {
	f := excelize.NewFile()
	sheetName := "People Data"
	index, err := f.NewSheet(sheetName)
	if err != nil {
		return err
	}

	headers := []string{"ID", "Ім'я", "Email", "Місто"}
	for i, header := range headers {
		cell, _ := excelize.CoordinatesToCellName(i+1, 1)
		f.SetCellValue(sheetName, cell, header)
	}

	// ВИКОРИСТОВУЄМО `data` (аргумент функції) ЗАМІСТЬ `people` (глобальна змінна)
	for i, person := range data {
		row := i + 2
		f.SetCellValue(sheetName, fmt.Sprintf("A%d", row), person.ID)
		f.SetCellValue(sheetName, fmt.Sprintf("B%d", row), person.Name)
		f.SetCellValue(sheetName, fmt.Sprintf("C%d", row), person.Email)
		f.SetCellValue(sheetName, fmt.Sprintf("D%d", row), person.City)
	}

	f.SetActiveSheet(index)
	f.DeleteSheet("Sheet1")
	return f.SaveAs(filename)
}

// createDocxReport створює DOCX файл з даними
// (ОНОВЛЕНО: приймає `data []Person`)
func createDocxReport(filename string, data []Person) error {
	doc := document.New()
	defer doc.Close()

	titlePara := doc.AddParagraph()
	titleRun := titlePara.AddRun()
	// Зробимо заголовок динамічним, на основі імені файлу
	titleRun.AddText(fmt.Sprintf("Звіт: %s", filename)) // Динамічний заголовок
	titleRun.Properties().SetBold(true)
	titleRun.Properties().SetSize(16)
	doc.AddParagraph()

	tbl := doc.AddTable()
	tbl.Properties().Borders().SetAll(wml.ST_BorderSingle, color.Auto, twips.FromPt(1))

	// --- 1. Рядок заголовків ---
	headerRow := tbl.AddRow()
	headers := []string{"ID", "Ім'я", "Email", "Місто"}
	for _, headerText := range headers {
		cell := headerRow.AddCell()
		para := cell.AddParagraph()
		run := para.AddRun()
		run.AddText(headerText)
		run.Properties().SetBold(true)
		para.Properties().SetAlignment(wml.ST_JcCenter)
	}

	// --- 2. Рядки з даними ---
	// ВИКОРИСТОВУЄМО `data` (аргумент функції) ЗАМІСТЬ `people` (глобальна змінна)
	for _, person := range data {
		dataRow := tbl.AddRow()

		cellID := dataRow.AddCell()
		cellID.AddParagraph().AddRun().AddText(strconv.Itoa(person.ID))

		cellName := dataRow.AddCell()
		cellName.AddParagraph().AddRun().AddText(person.Name)

		cellEmail := dataRow.AddCell()
		cellEmail.AddParagraph().AddRun().AddText(person.Email)

		cellCity := dataRow.AddCell()
		cellCity.AddParagraph().AddRun().AddText(person.City)
	}

	return doc.SaveToFile(filename)
}

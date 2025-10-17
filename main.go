package main

import (
	"fmt"
	"log"

	"baliance.com/gooxml/color"
	"baliance.com/gooxml/document"
	"baliance.com/gooxml/measurement"
	"baliance.com/gooxml/schema/soo/wml"
	"github.com/xuri/excelize/v2"
)

// Person представляє структуру даних персони
type Person struct {
	ID       int
	Name     string
	Email    string
	Phone    string
	Position string
	Salary   float64
}

func main() {
	// Тестові дані персон
	people := []Person{
		{1, "Іван Петренко", "ivan.petrenko@example.com", "+380501234567", "Розробник", 45000},
		{2, "Марія Коваленко", "maria.kovalenko@example.com", "+380502345678", "Менеджер", 50000},
		{3, "Олександр Шевченко", "oleksandr.shevchenko@example.com", "+380503456789", "Дизайнер", 40000},
		{4, "Анна Мельник", "anna.melnyk@example.com", "+380504567890", "Аналітик", 48000},
		{5, "Дмитро Бондаренко", "dmytro.bondarenko@example.com", "+380505678901", "Тестувальник", 38000},
	}

	// Створення XLSX файлу
	if err := createXLSX(people, "people_data.xlsx"); err != nil {
		log.Fatalf("Помилка створення XLSX: %v", err)
	}
	fmt.Println("✓ XLSX файл успішно створено: people_data.xlsx")

	// Створення DOCX файлу
	if err := createDOCX(people, "people_data.docx"); err != nil {
		log.Fatalf("Помилка створення DOCX: %v", err)
	}
	fmt.Println("✓ DOCX файл успішно створено: people_data.docx")
}

// createXLSX створює Excel файл з таблицею персон
func createXLSX(people []Person, filename string) error {
	f := excelize.NewFile()
	defer f.Close()

	sheet := "Персони"
	index, err := f.NewSheet(sheet)
	if err != nil {
		return fmt.Errorf("помилка створення аркушу: %w", err)
	}

	// Стиль для заголовків
	headerStyle, err := f.NewStyle(&excelize.Style{
		Font: &excelize.Font{
			Bold: true,
			Size: 12,
		},
		Fill: excelize.Fill{
			Type:    "pattern",
			Color:   []string{"#4472C4"},
			Pattern: 1,
		},
		Alignment: &excelize.Alignment{
			Horizontal: "center",
			Vertical:   "center",
		},
	})
	if err != nil {
		return fmt.Errorf("помилка створення стилю: %w", err)
	}

	// Заголовки таблиці
	headers := []string{"ID", "Ім'я", "Email", "Телефон", "Посада", "Зарплата"}
	for i, header := range headers {
		cell := string(rune('A'+i)) + "1"
		f.SetCellValue(sheet, cell, header)
		f.SetCellStyle(sheet, cell, cell, headerStyle)
	}

	// Дані персон
	for i, person := range people {
		row := i + 2
		f.SetCellValue(sheet, fmt.Sprintf("A%d", row), person.ID)
		f.SetCellValue(sheet, fmt.Sprintf("B%d", row), person.Name)
		f.SetCellValue(sheet, fmt.Sprintf("C%d", row), person.Email)
		f.SetCellValue(sheet, fmt.Sprintf("D%d", row), person.Phone)
		f.SetCellValue(sheet, fmt.Sprintf("E%d", row), person.Position)
		f.SetCellValue(sheet, fmt.Sprintf("F%d", row), person.Salary)
	}

	// Автоматична ширина колонок
	f.SetColWidth(sheet, "A", "A", 8)
	f.SetColWidth(sheet, "B", "B", 25)
	f.SetColWidth(sheet, "C", "C", 30)
	f.SetColWidth(sheet, "D", "D", 18)
	f.SetColWidth(sheet, "E", "E", 20)
	f.SetColWidth(sheet, "F", "F", 12)

	// Встановлення активного аркушу
	f.SetActiveSheet(index)
	f.DeleteSheet("Sheet1")

	// Збереження файлу
	if err := f.SaveAs(filename); err != nil {
		return fmt.Errorf("помилка збереження файлу: %w", err)
	}

	return nil
}

// createDOCX створює Word документ з таблицею персон
func createDOCX(people []Person, filename string) error {
	doc := document.New()

	// Додавання заголовка
	para := doc.AddParagraph()
	run := para.AddRun()
	run.AddText("Список персоналу")
	run.Properties().SetBold(true)
	run.Properties().SetSize(16 * measurement.Point)

	// Додавання порожнього рядка
	doc.AddParagraph()

	// Створення таблиці
	table := doc.AddTable()
	table.Properties().SetWidthPercent(100)

	// Встановлення стилю таблиці - рамки
	borders := table.Properties().Borders()
	borders.SetAll(wml.ST_BorderSingle, color.Auto, 1*measurement.Point)

	// Заголовки таблиці
	headers := []string{"ID", "Ім'я", "Email", "Телефон", "Посада", "Зарплата"}
	headerRow := table.AddRow()

	for _, header := range headers {
		cell := headerRow.AddCell()
		cellPara := cell.AddParagraph()
		cellRun := cellPara.AddRun()
		cellRun.AddText(header)
		cellRun.Properties().SetBold(true)

		// Сірий фон для заголовків
		cell.Properties().SetShading(wml.ST_ShdClear, color.Auto, color.Gray)
	}

	// Заповнення даних
	for _, person := range people {
		row := table.AddRow()

		// ID
		cell := row.AddCell()
		cell.AddParagraph().AddRun().AddText(fmt.Sprintf("%d", person.ID))

		// Ім'я
		cell = row.AddCell()
		cell.AddParagraph().AddRun().AddText(person.Name)

		// Email
		cell = row.AddCell()
		cell.AddParagraph().AddRun().AddText(person.Email)

		// Телефон
		cell = row.AddCell()
		cell.AddParagraph().AddRun().AddText(person.Phone)

		// Посада
		cell = row.AddCell()
		cell.AddParagraph().AddRun().AddText(person.Position)

		// Зарплата
		cell = row.AddCell()
		cell.AddParagraph().AddRun().AddText(fmt.Sprintf("%.2f грн", person.Salary))
	}

	// Збереження файлу
	if err := doc.SaveToFile(filename); err != nil {
		return fmt.Errorf("помилка збереження файлу: %w", err)
	}

	return nil
}

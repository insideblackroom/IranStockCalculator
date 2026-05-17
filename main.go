package main

import (
	"bufio"
	"encoding/json"
	"fmt"
	"io"
	"net/http"
	"os"
	"path/filepath"
	"strconv"

	"github.com/xuri/excelize/v2"
)

type Config struct {
	SymbolId1  string `json:"symbolId1"`
	SymbolId2  string `json:"symbolId2"`
	TargetYear int    `json:"targetYear"`
}

type ApiResponse struct {
	ClosingPriceDaily []Price `json:"closingPriceDaily"`
}

type ApiResponseInstrument struct {
	InstrumentInfo Instrument `json:"instrumentInfo"`
}

type Instrument struct {
	LVal30         string `json:"lVal30"`
	LVal18AFC      string `json:"lVal18AFC"`
	CgrValCotTitle string `json:"cgrValCotTitle"`
}

type Price struct {
	PriceChange    float64 `json:"priceChange"`
	PriceMin       float64 `json:"priceMin"`
	PriceMax       float64 `json:"priceMax"`
	PriceYesterday float64 `json:"priceYesterday"`
	PriceFirst     float64 `json:"priceFirst"`
	Last           bool    `json:"last"`
	ID             int     `json:"id"`
	InsCode        string  `json:"insCode"`
	DEven          int     `json:"dEven"`
	HEven          int     `json:"hEven"`
	PClosing       float64 `json:"pClosing"`
	IClose         bool    `json:"iClose"`
	YClose         bool    `json:"yClose"`
	PDrCotVal      float64 `json:"pDrCotVal"`
	ZTotTran       float64 `json:"zTotTran"`
	QTotTran5J     float64 `json:"qTotTran5J"`
	QTotCap        float64 `json:"qTotCap"`
}

var monthNames = []string{
	"",
	"فروردین",
	"اردیبهشت",
	"خرداد",
	"تیر",
	"مرداد",
	"شهریور",
	"مهر",
	"آبان",
	"آذر",
	"دی",
	"بهمن",
	"اسفند",
}

func getDailyPrices(url string) ([]Price, error) {
	resp, err := http.Get(url)
	if err != nil {
		return nil, fmt.Errorf("Error making GET request: %s\n", err)
	}
	if resp.StatusCode != http.StatusOK {
		return nil, fmt.Errorf("HTTP request failed with status: %s\n", resp.Status)
	}

	body, err := io.ReadAll(resp.Body)
	if err != nil {
		return nil, fmt.Errorf("Error reading response body: %s\n", err)
	}

	var apiResp ApiResponse
	err = json.Unmarshal(body, &apiResp)
	if err != nil {
		return nil, fmt.Errorf("Error unmarshalling JSON: %s\n", err)
	}

	return apiResp.ClosingPriceDaily, nil
}

func gregToJalali(date string) (jYear, jMonth, jDay int, err error) {
	gYear, err := strconv.Atoi(date[0:4])
	if err != nil {
		return 0, 0, 0, fmt.Errorf("Error Converting string to int: %s\n", err)
	}
	gMonth, err := strconv.Atoi(date[4:6])
	if err != nil {
		return 0, 0, 0, fmt.Errorf("Error Converting string to int: %s\n", err)
	}
	gDay, err := strconv.Atoi(date[6:8])
	if err != nil {
		return 0, 0, 0, fmt.Errorf("Error Converting string to int: %s\n", err)
	}

	gregorian_days_in_month := []int{0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334}

	var jalali_year int
	var jalali_month int
	var jalali_day int
	var leap_year int
	if gYear < 1600 {
		jalali_year = 0
		gYear -= 621
	} else {
		jalali_year = 979
		gYear -= 1600
	}

	if gMonth > 2 {
		leap_year = gYear + 1
	} else {
		leap_year = gYear
	}

	days := (365 * gYear) + (leap_year+3)/4 - (leap_year+99)/100
	days += (leap_year+399)/400 - 80 + gDay + gregorian_days_in_month[gMonth-1]

	jalali_year += 33 * (days / 12053)
	days %= 12053
	jalali_year += 4 * (days / 1461)
	days %= 1461

	if days > 365 {
		jalali_year += (days - 1) / 365
		days = (days - 1) % 365
	}
	if days < 186 {
		jalali_month = 1 + days/31
		jalali_day = 1 + (days % 31)
	} else {
		days -= 186
		jalali_month = 7 + days/30
		jalali_day = 1 + (days % 30)
	}

	return jalali_year, jalali_month, jalali_day, nil
}

type DataByYearMonth map[int]map[int][]Price

func organizeData(prices []Price) DataByYearMonth {
	dataOrganizer := make(DataByYearMonth)
	for _, price := range prices {
		jYear, jMonth, _, _ := gregToJalali(strconv.Itoa(price.DEven))

		if _, ok := dataOrganizer[jYear]; !ok {
			dataOrganizer[jYear] = make(map[int][]Price)
		}

		dataOrganizer[jYear][jMonth] = append(dataOrganizer[jYear][jMonth], price)
	}
	return dataOrganizer
}

func saveToExcel(prices1 []Price, prices2 []Price, name1 string, name2 string, targetYear int) (err error) {
	data1 := organizeData(prices1)
	data2 := organizeData(prices2)
	currentYear := targetYear
	monthData1 := data1[targetYear]
	monthData2 := data2[targetYear]

	var monthData map[int][]Price
	var currentData int
	if len(monthData1) >= len(monthData2) {
		monthData = monthData1
		currentData = 1
	} else {
		monthData = monthData2
		currentData = 2
	}

	f := excelize.NewFile()
	var createdSheets int = 0
	for monthNum, monthRecords := range monthData {
		monthName := monthNames[monthNum]
		sheetName := monthName

		var sheetIndex int
		if createdSheets == 0 {
			sheetName = fmt.Sprintf("%s (%d)", monthName, currentYear)
			err = f.SetSheetName(f.GetSheetName(0), sheetName)
			if err != nil {
				return fmt.Errorf("failed to rename default sheet '%s' for year %d, month %d: %w\n", f.GetSheetName(0), currentYear, monthNum, err)
			}
			sheetIndex = 0
			fmt.Printf("Renamed default sheet to: %s\n", sheetName)
		} else {
			sheetIndex, err = f.NewSheet(sheetName)
			if err != nil {
				return fmt.Errorf("failed to create new sheet '%s' for year %d, month %d: %w\n", sheetName, currentYear, monthNum, err)
			}
			fmt.Printf("Created new sheet '%s' (Index: %d)\n", sheetName, sheetIndex)
		}
		createdSheets++

		if currentData == 1 {
			f.SetCellValue(sheetName, "A1", name1)
		} else {
			f.SetCellValue(sheetName, "A1", name2)
		}

		headerRow := []string{"تاریخ", "قیمت", "بازده نسبی", "بازده عادی"}
		f.SetSheetRow(sheetName, "B1", &headerRow)

		var index int
		for i, rec := range monthRecords {
			index = i + 1
			rowNum := i + 2
			jYear, jMonth, jDay, _ := gregToJalali(strconv.Itoa(rec.DEven))
			f.SetCellValue(sheetName, fmt.Sprintf("B%d", rowNum), fmt.Sprintf("%d/%d/%d", jYear, jMonth, jDay))
			f.SetCellValue(sheetName, fmt.Sprintf("C%d", rowNum), rec.PDrCotVal)

			if index < len(monthRecords) {
				val1, _ := strconv.ParseFloat(fmt.Sprintf("%.2f", ((rec.PDrCotVal-monthRecords[index].PDrCotVal)/monthRecords[index].PDrCotVal)*100), 64)
				val2, _ := strconv.ParseFloat(fmt.Sprintf("%.2f", (rec.PDrCotVal/monthRecords[index].PDrCotVal)*100), 64)
				f.SetCellValue(sheetName, fmt.Sprintf("D%d", rowNum), val1)
				f.SetCellValue(sheetName, fmt.Sprintf("E%d", rowNum), val2)
			}

			if currentData == 1 {
				data := monthData2[monthNum]
				if i < len(data) {
					jYear2, jMonth2, jDay2, _ := gregToJalali(strconv.Itoa(data[i].DEven))
					f.SetCellValue(sheetName, "J1", name2)
					if jYear2 == jYear && jMonth2 == jMonth && jDay2 == jDay {
						f.SetCellValue(sheetName, fmt.Sprintf("K%d", rowNum), data[i].PDrCotVal)

						if index < len(data) {
							val1, _ := strconv.ParseFloat(fmt.Sprintf("%.2f", float64(((data[i].PDrCotVal-data[index].PDrCotVal)/data[index].PDrCotVal)*100)), 64)
							val2, _ := strconv.ParseFloat(fmt.Sprintf("%.2f", float64((data[i].PDrCotVal/data[index].PDrCotVal)*100)), 64)
							f.SetCellValue(sheetName, fmt.Sprintf("L%d", rowNum), val1)
							f.SetCellValue(sheetName, fmt.Sprintf("M%d", rowNum), val2)
						}
					}
				}
			} else {
				data := monthData1[monthNum]
				if i < len(data) {
					jYear2, jMonth2, jDay2, _ := gregToJalali(strconv.Itoa(data[i].DEven))
					f.SetCellValue(sheetName, "J1", name1)
					if jYear2 == jYear && jMonth2 == jMonth && jDay2 == jDay {
						f.SetCellValue(sheetName, fmt.Sprintf("K%d", rowNum), data[i].PDrCotVal)

						if index < len(data) {
							val1, _ := strconv.ParseFloat(fmt.Sprintf("%.2f", ((data[i].PDrCotVal-data[index].PDrCotVal)/data[index].PDrCotVal)*100), 64)
							val2, _ := strconv.ParseFloat(fmt.Sprintf("%.2f", (data[i].PDrCotVal/data[index].PDrCotVal)*100), 64)
							f.SetCellValue(sheetName, fmt.Sprintf("L%d", rowNum), val1)
							f.SetCellValue(sheetName, fmt.Sprintf("M%d", rowNum), val2)
						}
					}
				}
			}
		}
	}

	FileName := fmt.Sprintf("%s_%s_%d.xlsx", name1, name2, currentYear)
	FilePath := filepath.Join("./", FileName)

	if err := f.SaveAs(FilePath); err != nil {
		return fmt.Errorf("failed to save Excel file '%s': %w\n", FilePath, err)
	}
	fmt.Printf("Successfully saved file: %s\n", FilePath)

	return nil
}

func Load(config_path string) (*Config, error) {
	data, err := os.ReadFile(config_path)
	if err != nil {
		return nil, fmt.Errorf("Error Read Config File: %w\n", err)
	}

	var cfg Config
	if err := json.Unmarshal(data, &cfg); err != nil {
		return nil, fmt.Errorf("Error Config Format: %w\n", err)
	}

	return &cfg, nil
}

func symbolDailyPrices(symbol_id string) ([]Price, error) {
	url := fmt.Sprintf("https://cdn.tsetmc.com/api/ClosingPrice/GetClosingPriceDailyList/%s/0", symbol_id)

	prices, err := getDailyPrices(url)
	if err != nil {
		return nil, fmt.Errorf("Error getting symbol prices: %s\n", err)
	}

	return prices, nil
}

func getSymbolName(symbol_id string) (*Instrument, error) {
	url := fmt.Sprintf("https://cdn.tsetmc.com/api/Instrument/GetInstrumentInfo/%s", symbol_id)

	resp, err := http.Get(url)
	if err != nil {
		return nil, fmt.Errorf("Error making GET request: %s\n", err)
	}
	if resp.StatusCode != http.StatusOK {
		return nil, fmt.Errorf("HTTP request failed with status: %s\n", resp.Status)
	}

	body, err := io.ReadAll(resp.Body)
	if err != nil {
		return nil, fmt.Errorf("Error reading response body: %s\n", err)
	}

	var apiResponseInstrument ApiResponseInstrument
	err = json.Unmarshal(body, &apiResponseInstrument)
	if err != nil {
		return nil, fmt.Errorf("Error unmarshalling JSON: %s\n", err)
	}

	return &apiResponseInstrument.InstrumentInfo, nil
}

func main() {
	reader := bufio.NewReader(os.Stdin)

	cfg, err := Load("config.json")
	if err != nil {
		fmt.Println(err)
		os.Exit(1)
	}

	instrument1, err := getSymbolName(cfg.SymbolId1)
	if err != nil {
		fmt.Println(err)
		os.Exit(1)
	}

	instrument2, err := getSymbolName(cfg.SymbolId2)
	if err != nil {
		fmt.Println(err)
		os.Exit(1)
	}

	prices1, err := symbolDailyPrices(cfg.SymbolId1)
	if err != nil {
		fmt.Println(err)
		os.Exit(1)
	}
	prices2, err := symbolDailyPrices(cfg.SymbolId2)
	if err != nil {
		fmt.Println(err)
		os.Exit(1)
	}

	err = saveToExcel(prices1, prices2, instrument1.LVal18AFC, instrument2.LVal18AFC, cfg.TargetYear)
	if err != nil {
		fmt.Println(err)
		os.Exit(1)
	}

	fmt.Println()
	fmt.Println("Enter any key to exit...")
	reader.ReadString('\n')
}

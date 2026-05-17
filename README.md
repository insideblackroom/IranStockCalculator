# Stock market data extractor

### Overview

this project Extract data from IRAN stock market and generate Excel file with some calculation

### Features

- Extracting
- Calculating
- generating

### Prerequisites

- [Go](https://golang.org/dl/) 1.16 or higher
- Git (optional, for cloning)

### Configuration

Enter inputs in `config.json` file.
Symbol Id can get from `tsetmc.com` in format `https://tsetmc.com/instInfo/[id]`
```bash
    symbolId1 -> First Symbol Id,
    symbolId2 -> Second Symbol Id,
    targetYear -> jalali year  
```

### Setup

To get this repository, run the following command inside your git enabled terminal

```bash
git clone https://github.com/insideblackroom/IranStockCalculator
cd IranStockCalculator
```

#### Build the Executable

Windows (Command Prompt or PowerShell)

```bash
go build -o IranStockCalculator.exe main.go
```

Linux/macOS

```bash
go build -o IranStockCalculator main.go
```

#### Run the Program

On Windows

```bash
IranStockCalculator.exe
```

On Linux/macOS

```bash
./IranStockCalculator
```

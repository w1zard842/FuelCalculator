# FuelCalc Pro

<div align="center">
  <img src="https://img.shields.io/badge/Platform-.NET%204.7.2%20%2F%20WinForms-blue?style=for-the-badge&logo=dotnet" />
  <img src="https://img.shields.io/badge/Language-C%23-239120?style=for-the-badge&logo=csharp" />
  <img src="https://img.shields.io/badge/License-MIT-green?style=for-the-badge" />
  <img src="https://img.shields.io/badge/Version-2.0.0-orange?style=for-the-badge" />
</div>

<br/>

**FuelCalc Pro** — це сучасний, швидкий та елегантний десктопний застосунок для інтелектуального обліку витрат пального та аналізу експлуатаційних витрат транспортних засобів. Побудований на C#/.NET з кастомним безрамковим UI у стилі Fluent Design.

---

## ✨ Ключові особливості

| Функція | Опис |
|---|---|
| 📊 **Розрахунок витрат** | Автоматичне обчислення середньої витрати (л/100 км), загальної вартості поїздок та питомого пробігу |
| 💾 **Авто-збереження** | Усі дані серіалізуються у локальний JSON-файл (`history.json`) та відновлюються при наступному запуску |
| 🌐 **Двомовний UI** | Повноцінний переклад інтерфейсу UA ↔ EN через анімований перемикач з авто-збереженням вибору |
| 📂 **Експорт звітів** | Excel (XLSX) з таблицею + вбудованим графіком, а також PDF для швидкого друку |
| ↩️ **Функція Undo** | Повна відміна будь-якого видалення або очищення одним натисканням `Ctrl+Z` |
| 📈 **Графік статистики** | Адаптивна стовпчикова діаграма витрат у реальному часі, що масштабується під розмір вікна |
| 🎨 **Преміальний UI** | Кастомне безрамкове вікно з `CS_DROPSHADOW`, скругленими кутами, 1px рамкою та підтримкою resize |
| ✅ **Валідація полів** | Підсвічування полів введення червоним при некоректних значеннях |
| 💬 **Tooltips** | Спливаючі підказки на всіх кнопках та полях введення |

---

## 🛠️ Технологічний стек

- **Мова:** C# 8+
- **Платформа:** .NET Framework 4.7.2 / Windows Forms
- **Excel:** [EPPlus](https://github.com/EPPlusSoftware/EPPlus) (v8+)
- **PDF:** [PdfSharp](https://github.com/empira/PDFsharp)
- **Серіалізація:** System.Text.Json
- **UI-рендеринг:** GDI+ (кастомний Paint на всіх панелях)

---

## 🚀 Інструкція із запуску

### 1. Клонування репозиторію

```bash
git clone https://github.com/w1zard842/FuelCalculator.git
cd FuelCalculator
```

### 2. Збирання проєкту

```bash
dotnet build
```

### 3. Запуск через термінал

```bash
dotnet run --project FuelCalculator
```

### 4. Компіляція у папку для передачі

```bash
dotnet publish FuelCalculator/FuelCalculator.csproj -c Release -r win-x86 --self-contained true -p:PublishSingleFile=true -o C:\Users\bronx\Downloads\FUEL_CALCULATOR
```

Готовий `.exe` буде у папці `C:\Users\bronx\Downloads\FUEL_CALCULATOR\`.

---

## 📁 Структура проєкту

```
FuelCalculator/
├── FuelCalculator/
│   ├── MainForm.cs          # Головна форма (весь UI + логіка)
│   ├── VehicleModel.cs      # Модель даних
│   ├── Program.cs           # Точка входу
│   └── FuelCalculator.csproj
├── README.md
└── LICENSE
```

---

## 🖼️ Скріншоти

> Програма має кастомний безрамковий дизайн з бічною панеллю навігації, адаптивною таблицею транспортних засобів, панеллю статистики з графіком і детальним вікном «Про програму».

---

## 📜 Ліцензія

Цей проєкт ліцензовано відповідно до умов ліцензії **MIT** — детальніше у файлі [LICENSE](LICENSE).

---

<div align="center">
  <sub>© 2026 FuelCalc Pro • Розроблено як навчальний проєкт • MIT License</sub>
</div>

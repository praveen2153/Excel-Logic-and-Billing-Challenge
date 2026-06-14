# 📊 Excel Logic and Billing Challenge

A collection of practical Excel challenges designed to demonstrate advanced spreadsheet skills, data cleaning techniques, logical formulas, and business reporting capabilities. This project showcases the use of Excel functions to solve real-world problems commonly encountered in Data Analyst, MIS Executive, and Business Analyst roles.

---

## 📌 Project Overview

This project consists of multiple Excel-based challenges covering:

- Billing analysis
- Grade assignment logic
- Word counting
- Frequency analysis
- Text cleaning and extraction
- Data transformation

The objective was to solve business-oriented problems using Excel formulas and analytical techniques while improving data accuracy and reducing manual effort.

---

## 🛠 Tools Used

- Microsoft Excel
- Logical Functions
- Text Functions
- Aggregation Functions

---

## 📂 Project Structure

```
Excel-Logic-and-Billing-Challenge
│
├── Excel Test_file -2.xlsx
├── screenshots
│   ├── Billing Sheet.png
│   ├── Logic Test-1.png
│   ├── Logic Test-2-Q1.png
│   ├── Logic Test-2-Q2.png
│   └── Logic Test-2-Q3.png
└── README.md
```

---

# 🚀 Challenges Solved

## 1️⃣ Billing Sheet

### Objective
Calculate project-wise billing amounts and determine the overall billed value.

### Functions Used

- SUMIF

### Key Learnings

- Conditional aggregation
- Financial calculations
- Project-wise analysis

---

## 2️⃣ Logic Test-1: Grade Sheet

### Objective

Assign grades based on student marks.

### Grade Criteria

| Marks | Grade |
|--------:|-------|
| 0–50 | D |
| 51–60 | C |
| 61–80 | B |
| 81 and Above | A |

### Functions Used

- IF
- Nested IF

### Key Learnings

- Logical conditions
- Categorization
- Decision-making formulas

---

## 3️⃣ Logic Test-2

---

### Q1: Count Number of Words

#### Objective

Determine the number of words present in a text string.

### Functions Used

- LEN
- TRIM
- SUBSTITUTE

### Formula

```excel
=LEN(TRIM(A1))-LEN(SUBSTITUTE(TRIM(A1)," ",""))+1
```

### Key Learnings

- Text analysis
- Space handling
- Data cleaning

---

### Q2: Count Occurrences

#### Objective

Count how many times each item from one list appears in another list.

### Functions Used

- COUNTIF

### Formula

```excel
=COUNTIF($B$2:$B$20,A2)
```

### Key Learnings

- Frequency analysis
- Conditional counting

---

### Q3: Extract Name and Mobile Number

#### Objective

Separate name and phone number from unstructured text.

### Functions Used

- SUBSTITUTE
- LEFT
- RIGHT
- LEN

### Sample Formula

#### Remove Spaces

```excel
=SUBSTITUTE(A1," ","")
```

#### Extract Name

```excel
=LEFT(B1,LEN(B1)-10)
```

#### Extract Mobile Number

```excel
=RIGHT(B1,10)
```

### Key Learnings

- Text cleaning
- Data extraction
- String manipulation

---

# 🧠 Excel Skills Demonstrated

### Logical Functions

- IF
- Nested IF

### Text Functions

- LEN
- TRIM
- SUBSTITUTE
- LEFT
- RIGHT

### Statistical Functions

- COUNTIF

### Aggregation Functions

- SUMIF

### Data Cleaning

- Removing extra spaces
- Extracting structured information from raw text

### Analytical Skills

- Billing analysis
- Grade calculation
- Word counting
- Frequency analysis
- Data transformation

---

# 📈 Business Impact

- Automated repetitive calculations using Excel formulas.
- Improved data accuracy through text-cleaning techniques.
- Reduced manual effort in report preparation.
- Developed reusable solutions for business reporting and analysis.
- Strengthened practical Excel skills used in Data Analyst and MIS roles.

---

# 🎯 Key Outcomes

✔ Solved multiple real-world Excel challenges.

✔ Applied advanced formula-based solutions.

✔ Built expertise in logical operations and text manipulation.

✔ Improved efficiency and accuracy in handling business data.

✔ Enhanced problem-solving skills using Microsoft Excel.

---

# 👨‍💻 Ideal For

- Data Analyst Roles
- MIS Executive Roles
- Business Analyst Roles
- Operations Analyst Roles
- Reporting Analyst Roles

---

## ⭐ If you found this project useful, feel free to star the repository!

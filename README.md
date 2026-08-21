# SwiftHaul-Logistics-Nigeria--Transport-Operations-Dashboard
A complete Transport Data Analysis project — from raw data cleaning to interactive dashboard — built entirely in Microsoft Excel. Covers 600 trips, 10 drivers, 10 vehicles and 13 routes across 2023–2024. Includes KPI cards, Pivot Table analysis, slicers and actionable business recommendations

# 🚛 SwiftHaul Logistics Nigeria — Transport Operations Dashboard

<div align="center">

<img width="1175" height="678" alt="image" src="https://github.com/user-attachments/assets/ce23876c-bd35-4081-9cf5-88500012f532" />



---

![Excel](https://img.shields.io/badge/Tool-Microsoft%20Excel-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)
![Status](https://img.shields.io/badge/Status-Completed-success?style=for-the-badge)
![Domain](https://img.shields.io/badge/Domain-Transport%20%26%20Logistics-blue?style=for-the-badge)
![Records](https://img.shields.io/badge/Records-600%20Trips-orange?style=for-the-badge)

</div>

---

## 📋 Table of Contents

- [Dashboard Preview](#-swifthaul-logistics-nigeria--transport-operations-dashboard)
- [Project Overview](#-project-overview)
- [Business Problem](#-business-problem)
- [Dataset Description](#-dataset-description)
- [Tools & Skills Used](#️-tools--skills-used)
- [Data Cleaning Process](#-data-cleaning-process)
- [Analysis & Business Questions](#-analysis--business-questions)
  - [Operations](#1-operations)
  - [Fleet Management](#2-fleet-management)
  - [Finance](#3-finance)
  - [Driver Performance](#4-driver-performance)
  - [Logistics](#5-logistics)
- [Key Findings & Insights](#-key-findings--insights)
- [Dashboard Features](#-dashboard-features)
- [Recommendations](#-recommendations)
- [Project Structure](#-project-structure)
- [How To Use This File](#-how-to-use-this-file)
- [Author](#-author)

---

## 📌 Project Overview

This project presents a full end-to-end data analysis of transport operations for **SwiftHaul Logistics Nigeria** — a fictional industrial logistics company modelled after real-world transport operations in Ogun State, Nigeria.

The project covers the complete data analyst workflow:

1. **Data Generation** — A realistic 600-row transport dataset was built from scratch covering January 2023 to December 2024
2. **Data Cleaning** — Raw data was cleaned to resolve missing values, inconsistencies and formatting issues
3. **Data Analysis** — 20 business questions were answered across 5 departments using Excel Pivot Tables
4. **Data Visualisation** — An interactive dashboard was built with slicers, KPI cards and charts

> This project was developed as a portfolio piece to demonstrate practical data analysis skills relevant to a Transport Data Analyst role in the logistics and supply chain industry.

---

## 🎯 Business Problem

SwiftHaul Logistics Nigeria operates a fleet of 10 vehicles across 13 routes originating from its Agbara, Ogun State base. The operations management team identified the following pain points:

- Lack of visibility into **fleet performance and fuel expenditure**
- No clear understanding of **driver efficiency and delay patterns**
- No data-driven basis for **route optimization decisions**
- Inability to track **cargo delivery performance** month by month

The goal of this analysis was to build a centralised, interactive dashboard that gives the operations and finance teams a single source of truth for transport decision-making.

---

## 📊 Dataset Description

The dataset was purpose-built to reflect realistic Nigerian transport operations. It contains **600 trip records** spanning **2 years (2023–2024).**

### Dataset At A Glance

| Attribute | Detail |
|---|---|
| Total Records | 600 trips |
| Time Period | January 2023 — December 2024 |
| Analysis Period | January 2024 — December 2024 (Last 12 months) |
| Number of Drivers | 10 |
| Number of Vehicles | 10 |
| Number of Routes | 13 |
| Vehicle Types | Truck, Van, Pickup, Bus |
| Base Location | Agbara, Ogun State, Nigeria |

<img width="1907" height="781" alt="image" src="https://github.com/user-attachments/assets/56519f28-9619-4cc8-8d65-f459e6ef42c7" />
<img width="1697" height="778" alt="image" src="https://github.com/user-attachments/assets/786e4c24-19ee-4dae-bdb1-6889aa1b810a" />



### Column Dictionary

| Column | Data Type | Description |
|---|---|---|
| Trip_ID | Text | Unique identifier for each trip (e.g. TRP-0001) |
| Trip_Date | Date | Date the trip was made (YYYY-MM-DD) |
| Driver_ID | Text | Unique driver identifier (e.g. DRV-001) |
| Driver_Name | Text | Full name of the driver |
| Vehicle_ID | Text | Unique vehicle identifier (e.g. VEH-001) |
| Vehicle_Type | Text | Category — Truck, Van, Pickup, Bus |
| Vehicle_Model | Text | Specific model (e.g. DAF XF, Toyota Hilux) |
| Origin | Text | Starting location of the trip |
| Destination | Text | End location of the trip |
| Distance_KM | Number | Distance covered in kilometres |
| Departure_Time | Text | Time the trip departed (HH:MM) |
| Travel_Time_Minutes | Number | Actual time taken in minutes |
| Cargo_Type | Text | Type of cargo transported |
| Cargo_Weight_KG | Number | Weight of cargo in kilograms |
| Fuel_Consumed_Litres | Number | Litres of fuel used |
| Fuel_Cost_NGN | Number | Total fuel cost in Nigerian Naira |
| Trip_Status | Text | Completed / Delayed / Cancelled / In Transit |
| Delay_Minutes | Number | Minutes delayed (0 if no delay) |
| Delay_Reason | Text | Reason for delay (No Delay if none) |
| Maintenance_Required | Text | Yes / No — vehicle maintenance flag |
| Payment_Method | Text | Fuel Card / Cash / Company Account |
| Efficiency | Number | Calculated field — Distance KM ÷ Fuel Consumed Litres |

---

## 🛠️ Tools & Skills Used

| Tool / Skill | Application |
|---|---|
| **Microsoft Excel** | Primary tool for all analysis and visualisation |
| **Pivot Tables** | Answering all 20 business questions dynamically |
| **Pivot Charts** | Building 4 interactive charts for the dashboard |
| **Slicers & Timelines** | Making the dashboard interactive and filterable |
| **Excel Formulas** | COUNTIFS, SUMIFS, AVERAGEIFS, IF, IFERROR, VLOOKUP, SUBSTITUTE, DATEVALUE, PROPER, TRIM |
| **Data Cleaning** | Handling nulls, standardising formats, fixing inconsistencies |
| **Dashboard Design** | KPI cards, chart layout, colour theming and professional formatting |
| **Data Storytelling** | Translating numbers into actionable business insights |

---

## 🧹 Data Cleaning Process

The raw dataset contained several issues that were resolved before analysis:

### Issues Identified & Resolved

| Column | Issue | Resolution |
|---|---|---|
| Travel_Time_Minutes | Blank for cancelled trips | Filled with 0 — cancelled trips have zero travel time |
| Fuel_Consumed_Litres | Blank for cancelled trips | Filled with 0 — cancelled trips used no fuel |
| Fuel_Cost_NGN | Blank for cancelled trips | Filled with 0 — no fuel cost incurred |
| Cargo_Weight_KG | Blank for Bus trips | Filled with 0 — buses carry personnel not cargo |
| Delay_Minutes | Blank for non-delayed trips | Filled with 0 — no delay occurred |
| Delay_Reason | Blank for on-time trips | Filled with "No Delay" for formula compatibility |

### Calculated Column Added

A new **Efficiency** column was created directly in the dataset:

```
=IF([@[Fuel_Consumed_Litres]]=0, 0, [@[Distance_KM]]/[@[Fuel_Consumed_Litres]])
```

This calculates **KM per litre** for every trip, enabling fuel efficiency analysis by vehicle type.

### Cleaning Principles Applied

- **Nulls were not deleted blindly** — every blank was investigated before a decision was made
- **Raw_Data sheet was preserved** — all cleaning was done on a separate Clean_Data sheet
- **Cancelled trips were excluded** from averages (travel time, fuel cost, efficiency) to avoid distorting results

---

## 📈 Analysis & Business Questions

All 20 questions were answered using **Excel Pivot Tables** filtered to the last 12 months (January — December 2024) via a connected Timeline slicer.

---

### 1. Operations

**Q1 — What is the total number of trips completed in the last 12 months?**

| Metric | Value |
|---|---|
| Total Trips | 308 |
| Completed | 169 (54.87%) |
| Delayed | 90 (29.22%) |
| Cancelled | 16 (5.19%) |
| In Transit | 33 (10.71%) |

<img width="252" height="197" alt="image" src="https://github.com/user-attachments/assets/2d80330d-bb3c-4bf0-9d03-2cc2d110fe13" />


---

**Q2 — Which route has the highest number of trips?**

| Rank | Route | Trips |
|---|---|---|
| 1st | Agbara → Ikorodu | 36 |
| 2nd | Agbara → Abeokuta | 26 |
| 2nd | Agbara → Ore | 26 |
| 2nd | Lagos Island → Agbara | 26 |

<img width="402" height="392" alt="image" src="https://github.com/user-attachments/assets/a5a565f1-500c-4ef4-8953-9ec4fcd04444" />


---

**Q3 — What percentage of trips were delayed or cancelled?**

- Delayed: **29.22%**
- Cancelled: **5.19%**
- **Combined: 34.41%** — Over 1 in every 3 trips failed to complete on time

- <img width="617" height="222" alt="image" src="https://github.com/user-attachments/assets/e587faf5-9ea5-4f94-a34f-3a1e321af769" />


---

**Q4 — Which driver has the most completed trips?**

| Rank | Driver | Completed Trips |
|---|---|---|
| 1st | Akin Olatunji | 23 |
| 2nd | Musa Aliyu | 19 |
| 2nd | Suleiman Garba | 19 |

<img width="491" height="347" alt="image" src="https://github.com/user-attachments/assets/0eab36b1-e05a-4535-9e8e-2f84420176b4" />



---

### 2. Fleet Management

**Q5 — Which vehicle type is used most frequently?**

| Vehicle Type | Trips | % of Total |
|---|---|---|
| Truck | 123 | 39.9% |
| Van | 89 | 28.9% |
| Pickup | 64 | 20.8% |
| Bus | 32 | 10.4% |

<img width="800" height="183" alt="image" src="https://github.com/user-attachments/assets/15e67258-fd91-4ad0-895a-8a49c799a7d1" />


---

**Q6 — How many vehicles currently require maintenance?**

**All 10 vehicles** require maintenance — 100% of the fleet flagged across 43 trips. DAF XF has the highest flags at 6 trips.

---<img width="762" height="336" alt="image" src="https://github.com/user-attachments/assets/7984a6d4-ec29-4c3b-9b59-eef6204426bf" />


**Q7 — What is the average travel time per vehicle type?**

| Vehicle Type | Avg Travel Time |
|---|---|
| Truck | 165.09 mins |
| Bus | 154.03 mins |
| Van | 150.25 mins |
| Pickup | 148.10 mins |

<img width="686" height="221" alt="image" src="https://github.com/user-attachments/assets/4868b04e-cab1-4959-b23c-90b96fd91aa9" />

---

**Q8 — Which vehicle has the highest fuel consumption?**

| Rank | Vehicle Model | Fuel Consumed (Litres) |
|---|---|---|
| 1st | DAF XF | 1,104.30 |
| 2nd | MAN Diesel | 1,073.08 |
| 3rd | Sino Truck | 967.65 |

<img width="672" height="338" alt="image" src="https://github.com/user-attachments/assets/bb641a10-20fa-4f58-ab12-be526f7ca020" />




---

### 3. Finance

**Q9 — What is the total fuel cost for the last 12 months?**

| Vehicle Type | Fuel Cost (₦) |
|---|---|
| Truck | ₦4,152,359.88 |
| Van | ₦984,913.10 |
| Bus | ₦698,532.78 |
| Pickup | ₦594,804.03 |
| **Total** | **₦6,430,609.79** |

<img width="547" height="197" alt="image" src="https://github.com/user-attachments/assets/4ac9f663-e085-4634-a85b-05eb44c470a6" />





---

**Q10 — Which route is the most expensive in terms of fuel cost?**

| Rank | Route | Fuel Cost (₦) |
|---|---|---|
| 1st | Agbara → Ore | ₦1,445,677.51 |
| 2nd | Agbara → Ibadan | ₦782,984.20 |
| 3rd | Agbara → Ikorodu | ₦701,325.59 |

<img width="712" height="416" alt="image" src="https://github.com/user-attachments/assets/35e90fb3-66d6-4d8b-9dd3-2239e7487230" />


---

**Q11 — What is the average fuel cost per trip by vehicle type?**

| Vehicle Type | Avg Fuel Cost Per Trip (₦) |
|---|---|
| Truck | ₦35,796.21 |
| Bus | ₦22,533.32 |
| Van | ₦11,725.16 |
| Pickup | ₦9,750.89 |

<img width="670" height="227" alt="image" src="https://github.com/user-attachments/assets/46e0216b-b7c4-4585-9424-7ab71bf13e8f" />


---

**Q12 — What is the monthly trend in fuel expenditure?**

| Month | Fuel Cost (₦) |
|---|---|
| January | ₦619,905.83 |
| February | ₦426,926.59 |
| March | ₦596,839.55 |
| April | ₦506,153.15 |
| May | ₦586,706.24 |
| June | ₦494,863.34 |
| July | ₦553,871.16 |
| August | ₦714,722.35 ← Peak |
| September | ₦515,019.68 |
| October | ₦376,800.80 ← Lowest |
| November | ₦635,788.09 |
| December | ₦403,013.01 |
| **Total** | **₦6,430,609.79** |

<img width="651" height="373" alt="image" src="https://github.com/user-attachments/assets/7adec964-a016-4897-bb01-9de4af247fc5" />


---

### 4. Driver Performance

**Q13 — Which driver has the highest delay rate?**

| Rank | Driver | Total Trips | Delayed | Delay Rate |
|---|---|---|---|---|
| 1st | Rotimi Adeleke | 31 | 13 | 41.94% |
| 2nd | Ifeanyi Nwosu | 30 | 12 | 40.00% |
| 3rd | Chukwudi Eze | 25 | 8 | 32.00% |
| Best | Musa Aliyu | 30 | 4 | 13.33% |

<img width="588" height="337" alt="image" src="https://github.com/user-attachments/assets/625a09f3-03cc-4e2b-a85e-20faa8a15f78" />


---

**Q14 — What is the average delay time per driver?**

| Rank | Driver | Avg Delay Time |
|---|---|---|
| 1st (Worst) | Biodun Falode | 189.8 mins |
| 2nd | Chukwudi Eze | 175.9 mins |
| 3rd | Rotimi Adeleke | 157.7 mins |
| Last (Best) | Suleiman Garba | 119.4 mins |

<img width="682" height="368" alt="image" src="https://github.com/user-attachments/assets/78b513b3-cba5-4583-a9ab-de251de54a42" />


---

**Q15 — Which driver covers the most distance monthly?**

| Rank | Driver | Total Distance (KM) |
|---|---|---|
| 1st | Akin Olatunji | 3,055 KM |
| 2nd | Suleiman Garba | 2,905 KM |
| 2nd | Rotimi Adeleke | 2,905 KM |
| Last | Chukwudi Eze | 2,120 KM |

<img width="1495" height="395" alt="image" src="https://github.com/user-attachments/assets/b151cc2f-3aab-4d93-8d6c-a1b0d12400ba" />
<img width="1143" height="387" alt="image" src="https://github.com/user-attachments/assets/50ebc6ec-0733-40c6-9c5e-a9db217375e0" />



---

### 5. Logistics

**Q16 — What is the most common reason for delays?**

| Rank | Delay Reason | Count | % of Total |
|---|---|---|---|
| 1st | Vehicle Breakdown | 23 | 21.70% |
| 2nd | Loading Delay | 15 | 14.15% |
| 2nd | Driver Rest | 15 | 14.15% |
| 4th | Bad Weather | 13 | 12.26% |
| 5th | Customs Clearance | 12 | 11.32% |

<img width="435" height="332" alt="image" src="https://github.com/user-attachments/assets/b48c62fb-bd51-4e4c-bd0a-544d99782c9a" />


> **66% of delays are within the company's control** — vehicle related and human related causes combined

---

**Q17 — Which route has the highest delay rate?**

| Rank | Route | Delay Rate |
|---|---|---|
| 1st | Agbara → Ikeja | 40.00% |
| 2nd | Agbara → Badagry | 36.84% |
| 3rd | Agbara → Apapa Port | 36.00% |
| Best | Agbara → Sagamu | 17.65% |

<img width="440" height="396" alt="image" src="https://github.com/user-attachments/assets/9bd62928-08d1-4168-9b8a-df82af950f22" />


---

**Q18 — What is the total cargo weight delivered per month?**

| Highest Month | Lowest Month | Annual Total |
|---|---|---|
| August — 92,571.76 KG | July — 30,773.50 KG | **645,582.43 KG** |

<img width="757" height="412" alt="image" src="https://github.com/user-attachments/assets/fc6c8c3d-7e2c-4bbc-b98e-148ecd29412e" />


---

**Q19 — What cargo type is transported most frequently?**

| Rank | Cargo Type | Trips | % |
|---|---|---|---|
| 1st | Personnel | 86 | 27.92% |
| 2nd | Spare Parts | 51 | 16.56% |
| 3rd | Packaging Materials | 48 | 15.58% |
| Last | Finished Goods | 35 | 11.36% |

<img width="533" height="271" alt="image" src="https://github.com/user-attachments/assets/e92a3ac4-c02f-4972-a42c-3a90e2c678de" />


---

**Q20 — What is the fuel efficiency (KM per litre) per vehicle type?**

| Rank | Vehicle Type | KM Per Litre |
|---|---|---|
| 1st | Pickup | 8.43 |
| 2nd | Van | 6.74 |
| 3rd | Bus | 4.12 |
| 4th | Truck | 2.51 |

<img width="715" height="257" alt="image" src="https://github.com/user-attachments/assets/906fa610-6cf9-4e9d-aab3-3e0bb637e115" />


---

## 💡 Key Findings & Insights

### Operations
- Only **54.87% of trips were completed** successfully — nearly 1 in 2 trips fails
- **Agbara → Ikorodu** is the busiest route with 36 trips in 2024
- **34.41% of all trips** were either delayed or cancelled — a critical operational concern

### Fleet Management
- **100% of the fleet requires maintenance** — all 10 vehicles flagged
- Trucks dominate usage at **39.9%** of all trips but are the least fuel efficient
- **DAF XF** consumes the most fuel at 1,104.30 litres annually

### Finance
- Total fuel expenditure in 2024: **₦6,430,609.79**
- Trucks alone consume **64.6% of the total fuel budget**
- **Agbara → Ore** is the most expensive route at ₦1,445,677.51 — 22.5% of total fuel spend
- August is the peak spending month; October the lowest

### Driver Performance
- **Akin Olatunji** is the strongest driver — most completed trips, most distance covered, low delay duration
- **Rotimi Adeleke** has the highest delay rate at 41.94%
- **Biodun Falode** has the longest average delay at 189.8 minutes
- **Musa Aliyu** is the most reliable driver at only 13.33% delay rate

### Logistics
- **Vehicle Breakdown** is the top delay cause at 21.70% — directly linked to 100% fleet maintenance backlog
- **66% of all delays** are within the company's control
- **Personnel movement** accounts for 27.92% of all trips — the largest single cargo category despite generating no revenue
- **Pickups are 3.4x more fuel efficient** than Trucks at 8.43 KM/litre vs 2.51 KM/litre

---

## 📊 Dashboard Features

The interactive dashboard was built entirely in Microsoft Excel and includes:

### KPI Cards
| KPI | Value |
|---|---|
| Total Trips | 308 |
| Completion Rate | 54.87% |
| Total Fuel Cost | ₦6,430,609.79 |
| Total Cargo Delivered | 645,582.43 KG |

### Interactive Charts
- **Monthly Fuel Expenditure** — Line chart showing 12-month cost trend
- **Delay Reasons** — Horizontal bar chart ranking all delay causes
- **Fuel Efficiency By Vehicle Type** — Bar chart comparing KM per litre
- **Trips By Status** — Bar chart showing trip outcome distribution

### Slicers & Filters
- **Vehicle Type Slicer** — Filter all charts by Truck, Van, Pickup or Bus
- **Driver Name Slicer** — Drill into any individual driver's performance
- **Trip Status Slicer** — Focus on Completed, Delayed or Cancelled trips
- **Timeline Filter** — Filter by year or month dynamically

---

## 🎯 Recommendations

Based on the analysis, the following actions are recommended to the SwiftHaul Logistics management team:

**1. Prioritise Fleet Maintenance Immediately**
All 10 vehicles are flagged for maintenance. Vehicle Breakdown is the number one cause of delays at 21.7%. Unresolved maintenance is directly costing the company operational efficiency.

**2. Replace Trucks With Vans or Pickups Where Possible**
Trucks cost ₦35,796 per trip on average versus ₦9,750 for Pickups. For cargo under 1,000 KG, mandating lighter vehicles could reduce fuel spend by up to 70% per trip.

**3. Investigate and Optimise the Agbara → Ore Route**
This single route accounts for 22.5% of total annual fuel expenditure. Consolidating trips or negotiating with clients for cargo pickup could significantly reduce this cost.

**4. Address Driver Performance Gap**
Rotimi Adeleke (41.94% delay rate) and Ifeanyi Nwosu (40.00%) are significantly underperforming. Coaching from top performer Musa Aliyu (13.33% delay rate) should be explored.

**5. Reduce Personnel Trips**
Personnel movement accounts for 27.92% of all trips — the largest category — yet generates no revenue. Introducing dedicated scheduled shuttle services instead of individual trip requests would free up vehicles for cargo operations.

**6. Focus on the Agbara → Ikeja Route**
With a 40% delay rate — the highest of any route — this corridor needs immediate attention. Investigate whether timing, traffic patterns or driver assignment is the primary cause.

---

## 📁 Project Structure

```
SwiftHaul_Transport_Analysis/
│
├── README.md                          ← You are here
│
├── SwiftHaul_Transport_Analysis.xlsx  ← Main Excel file
│   ├── Raw_Data                       ← Original dataset (600 rows)
│   ├── Clean_Data                     ← Cleaned dataset with Efficiency column
│   ├── Analysis                       ← All 20 Pivot Table answers
│   ├── Dashboard                      ← Interactive dashboard with slicers
│   ├── Data_Dictionary                ← Column definitions and data types
│   └── Business_Questions             ← All 20 stakeholder questions
│
└── dashboard_preview.jpg              ← Dashboard screenshot for README
```

---

## 📖 How To Use This File

1. **Download** the Excel file from this repository
2. **Open** in Microsoft Excel (2016 or later recommended)
3. **Navigate** to the **Dashboard** sheet
4. **Use the slicers** on the left to filter by Vehicle Type, Driver Name or Trip Status
5. **Use the Timeline** to switch between 2023 and 2024 data
6. **Navigate** to the **Analysis** sheet to see all 20 Pivot Table answers
7. **Navigate** to the **Business_Questions** sheet to see the full list of stakeholder questions

> ⚠️ **Note:** If Pivot Tables show errors on opening, click **Data → Refresh All** to reconnect them to the source data.

---

## 👤 Author

**Waliu**
*Data Analyst | Excel | Power BI | Transport & Logistics Analytics*

---

<div align="center">

*This project was built as part of a Transport Data Analyst portfolio.*
*All data is fictional and generated for analytical purposes only.*

⭐ If you found this project helpful, feel free to star the repository!

</div>

# 3–5 Minute Explanation Script — Student 16: Hostel Electricity Usage Analyzer

**Student Name:** Lakshay Giri  
**Admission Number:** 2026B15310189  

## 0:00 – 0:40 | Introduction
Hello everyone! My name is Lakshay Giri, admission number 2026B15310189. My project is Student 16 — Hostel Electricity Usage Analyzer. I used Python, NumPy, and Pandas to explore electricity readings from 30 hostel rooms across Blocks A, B, and C, calculate units per occupant, identify the highest-use room, and compare the three blocks.

## 0:40 – 1:30 | Dataset & Cleaning Checks
I loaded Student_16_dataset.csv into a Pandas DataFrame and inspected its first five rows, shape (30 rows and 4 columns: Room_ID, Block, Units_Used, and Occupants), and data types. Using isnull().sum() and duplicated().sum(), I confirmed there are 0 missing values and 0 duplicate rows — so the dataset is clean and ready for analysis.

## 1:30 – 2:20 | NumPy Statistics & Calculated Columns
Next, I converted Units_Used and Occupants into NumPy arrays using .to_numpy(). With NumPy functions, I found a total of 9,107 units used across 79 occupants, with an average of 303.57 units per room, a median of 296.0, a minimum of 84, a maximum of 490, and a standard deviation of 133.52. I then added three new Pandas columns: Units_Per_Occupant, Estimated_Bill_INR (using an illustrative rate of Rs. 8 per unit), and Usage_Category (Low, Medium, or High).

## 2:20 – 3:30 | Filtering, Sorting & Key Rooms
By filtering for rooms using 400 or more units, I found 11 high-usage rooms. Sorting revealed an important distinction: Room R07 in Block C has the highest total consumption at 490 units (shared by 3 students), while Room R04 in Block B has the lowest total at 84 units. However, when dividing by occupants for a fair comparison, Room R19 in Block A stands out at 319.00 units used by just one student, compared to R23 in Block B at only 29.00 units per occupant.

## 3:30 – 4:20 | Block Comparison & Conclusion
Using groupby('Block').agg(), I compared all three blocks. Block C shows the highest total usage (3,578 units) mainly because it has the most rooms (13 rooms). To compare fairly, I checked average units per room and overall units per occupant: Block A is highest at 350.12 units per room and Block A is highest at 140.05 units per occupant, whereas Block C has the lowest average per room (275.23). Finally, I exported the cleaned room analysis and block summary as CSV files, plus Excel, Word, and PDF reports. Thank you!

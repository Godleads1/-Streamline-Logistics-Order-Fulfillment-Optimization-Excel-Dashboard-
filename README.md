# 🚚 Streamline Logistics: Order Fulfillment Optimization Dashboard

## 1. Executive Summary: Business Value & Quantified Impact 📈
This project delivered an interactive Microsoft Excel Dashboard to combat mounting order backlogs and excessive delivery delays at Streamline Logistics Solutions.
The analysis of 1,500 orders immediately quantified the problem and isolated the root causes:
* Backlog Severity: A total of 767 orders were found to be stuck 'In Progress' (a 51.1% backlog).
* Process Flaw Identified: The 'Expedited Rules' allocation system failed its purpose, resulting in an average delay of 15.03 minutes, significantly worse than the standard process.
* Resource Bottleneck: The overall average delay of 14.51 minutes was heavily inflated by a few specific drivers, notably Driver D86 at 20.73 minutes.

The dashboard now provides the visibility needed to execute targeted, cost-saving corrective actions.

## 2. Technical Methodology: Advanced Excel Stack & Data Flow 💻
The project utilized Microsoft Excel exclusively for its powerful data processing, modeling, and visualization capabilities.
### Data Preprocessing

| Step    | Excel Feature Used |	Rationale	| 
|----------|-----------------|----------------|
| Data Ingestion |	Power Query (Get & Transform) or Data Import Wizard     | Loaded the single dataset (Delivery data.csv) and ensured all date/time columns were correctly formatted and imported as numerical values for calculations.	  |   
|Data Cleaning |  Helper Columns using TEXT() and TRIM() functions.    | Ensured consistency in text fields and extracted numerical values from time fields (if necessary for aggregation)	| 

### Core Dashboard Design
<strong>Data Model:</strong> Created a single, robust data model anchored by multiple Pivot Tables and their corresponding Pivot Charts.
<strong>Interactivity:</strong> Implemented Slicers (for Driver ID, Delivery Zone, Order Status, Allocation Rules) linked across all components, enabling dynamic scenario testing by users.
### Key Components:
 1. Order Status Overview (Tracks the 51.1% backlog rate to monitor progress.).
 2. Average Delay by Driver (Outlier detection to identify top performers and problematic drivers).
 3. Allocation Rules Performance (Process integrity check to validate allocation efficiency).
 4. Vehicle Delay Overview  (Determines if vehicle type (e.g., Bike C vs. Van A) is a systemic contributor to delays)
 5. Allocation Rules Performance (Locates geographic delay hotspots for targeted routing solutions.)
 6. Customer Feedback Distribution  (Assesses correlation between service performance and customer sentiment (Positive, Negative)
 7. Order Hour Tracking Timeline(Identifies peak order times where staffing or resource availability may be insufficient.)

<img width="1850" height="742" alt="Screenshot 2025-11-05 162138" src="https://github.com/user-attachments/assets/264d1626-4a36-4887-a363-603cfa66a995" />

## 3. Analysis and Key Insights (Quantified Findings) 💡
The analysis focused on disaggregating the average delay (14.51 minutes) by key operational variables to pinpoint the most problematic areas.

### A. Process & Allocation Flaws
| System    | Average Delay |	Insight & Implication	| 
|----------|-----------------|----------------|
| Expedited Rules |	15.03 min  |This priority system is failing its purpose. It adds $0.73$ minutes of delay compared to the overall average and must be immediately audited. |   
|Standard Rules |  14.23 min |This represents the best-performing allocation rule, showing the standard process is more efficient than the 'priority' process| 
| Route Hotspots | Route3 average delay is 14.85 min. | This route consistently underperforms the mean and requires deep-dive investigation (e.g., traffic, congestion points).|

### B. Resource & Vehicle Performance
1. <strong>Top Delay Drivers:</strong> The top 10 worst drivers have an average delay of 18.74 minutes. This disparity highlights a training or resource allocation gap.
       * Driver D86 is the highest outlier at 20.73 minutes.
2. <strong>Vehicle Performance:</strong> Bike C vehicles had a higher average delay (14.81 min) compared to Van A (14.15 min), suggesting they may be inappropriately used for routes or orders beyond their capacity.

## 4. Recommendations and Action Plan 🎯
### Insight
The analysis identified seven key areas contributing to operational challenges and delays:
1. Order Backlog Issue: There is a significant backlog of 767 out of 1500 orders not completed, which is a pressing concern leading to potential customer dissatisfaction and operational challenges.
2. Delivery Delays: The overall average delay across all orders is approximately 14.51 minutes.
3. Feedback and Delays: Orders with positive feedback have a slightly higher average delay than those with negative feedback, suggesting that factors other than just delay (like customer service or product quality) influence customer feedback.
4. Driver Performance: Certain drivers (notably D86,D44, and D29} have significantly higher average delays.
5. Route Delays: Some routes (especially Route3, Route1, and Route2) consistently show higher delays.
6. Vehicle Delays: Deliveries made using "Bike C" experience slightly higher delays compared to those made with "Van A," possibly due to limitations in speed, cargo capacity, or range.
7. Allocation Rule Inefficiencies: Orders allocated using 'Expedited Rules' have a slightly higher average delay compared to those using 'Custom Rules' and 'Standard Rules,' suggesting inefficiencies in the 'Expedited Rules' system.

### Recommendation 
To address the insights and improve operational efficiency, the following six recommendations are proposed:
1. Resource Allocation: Given the backlog, allocate more resources (either temporarily or permanently) to address the backlog and prevent further accumulation.
2. Driver Training and Evaluation: Drivers with consistently high delays (D86, D44, D29) may benefit from additional training, better route planning tools, or vehicle maintenance checks.
3. Route Optimization: Re-evaluate high-delay routes (Route3, Route1, Route2) by analyzing traffic, time of delivery, and other factors to optimize them.
4. Vehicle Allocation: Reassess the use of "Bike C" for deliveries, especially for longer routes or bulkier deliveries.
5. Review Allocation Rules: The 'Expedited Rules' may need a review to ensure they are effectively reducing delays. It might be more efficient to focus on improving 'Custom Rules' since they seem to perform better.
6. Enhanced Customer Communication: Improve the communication channel with customers regarding the status of their order, expected delays, or any other concerns to boost customer satisfaction, especially since delays don't always correlate with negative feedback.

### 5. Technical Appendix: Key Excel Formulas ⚙️
| Dashboard Metric  | Purpose |	Excel Formula Used (Example)| 
|----------|-----------------|----------------|
| Overall Avg. Delay	| Baseline KPI |	=AVERAGE('Delivery Data'!Delays_min) |
| Backlog  Count	| Total 'In Progress' orders	| =GETPIVOTDATA("Count of Order ID",'Pivot_Table_Status'!$A$3,"Order Status","In Progress") |
| Avg. Delay per Allocation Rule |	Process efficiency metric |	Pivot Table Calculation: Average aggregation applied to the Delays (min) field, with Allocation Rules in the Row field. |
| Top Driver Outlier	| Identifying the highest delay	| Pivot Table Sort: Sorted the Average of Delays (min) descending, filtered to show the top 10.|
| Backlog Percentage	| Relative measure of the problem	| =Backlog_Count_Cell / Grand_Total_Count_Cell |

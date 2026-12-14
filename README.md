# Online-Shopping-Behaviour-Student-Project POWER BI and using Excel
## Project Overview
This project focuses on analysing the online buying behaviour of students in polytechnic colleges of Kannur district. The study provides insights into students' online shopping frequency, preferred platforms, purchasing preferences, payment methods, and factors influencing their buying decisions.
The project uses primary data collected from 500 students through direct visits to different polytechnic colleges, printed questionnaires, and Google Forms. The collected survey data is used for further analysis to understand students' online shopping behaviour and preferences.

## Project Objectives
This project aims to analyse the online buying behaviour of students in polytechnic colleges of Kannur district. It focuses on identifying students' online shopping frequency, preferred shopping platforms, and commonly purchased product categories. It also aims to examine the factors influencing their purchasing decisions, understand their preferred payment methods, identify the problems they face during online shopping, and evaluate their level of satisfaction with online purchases. The study provides an overall understanding of students' preferences, experiences, and behaviour towards online shopping.

## Tools & Technologies
Microsoft Excel

## Data Collection
- Collected primary data from 500 students studying in different polytechnic colleges across Kannur district.
- Visited different colleges directly to collect responses from students.
- Used printed questionnaires for manual data collection.
- Collected responses through Google Forms.

## Data Preprocessing

The collected survey data was cleaned and preprocessed using Microsoft Excel to improve data accuracy, consistency, and organisation. The following steps were performed:

- Manual Data Entry: Responses collected through printed questionnaires during college visits were manually entered into Microsoft Excel.
- College Location: Added the respective college names and locations to organise responses based on the students' colleges.
- Date and Time Formatting: Separated date and time information from Google Forms timestamps into individual columns using Excel data split column tool.
- Handling Missing Values: Identified missing student names and replaced blank values with "Unknown".
- Multiple-Response Questions: Separated multiple-choice responses into individual columns and organised them into separate worksheets for better analysis.
- Response Counting: Used the COUNTIF() function to calculate the total number of responses for each option in multiple-response questions.
  Example: =COUNTIF($E$2:$G$501,J2)
- Standardising Department Names: Corrected inconsistent department names by replacing different formats with a common standard name. For example, "CABM" and "Computer Application and Business Management" were standardised.
- Text Formatting: Used the PROPER() function to convert text into a consistent proper case format.
  Example: =PROPER(A2)
- Removing Extra Spaces: Used the TRIM() function to remove unnecessary spaces from text entries.
  Example: =TRIM(A2)
- Removing Duplicates: Used Excel's Remove Duplicates feature to identify and remove duplicate records.
- Creating Unique Student IDs: Generated sequential unique Student IDs for each response, starting from STU0001, to identify individual records.
### Excel Functions and Features Used
- COUNTIF() – To count responses based on specific criteria.
- PROPER() – To standardise text capitalization.
- TRIM() – To remove unnecessary spaces.
- Remove Duplicates – To remove duplicate records.
- Text to Columns / Data Separation – To separate date and time information.

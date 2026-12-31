Custom Excel student score imports

Place one .xlsx file in this directory. Use custom_test_template.xlsx as the starting point.

Required headings:
- Name
- Test title

Optional headings:
- school_id
- classname
- Date (the day the test was sat, as an Excel date; used by the student report)

For each question, use the three matching headings:
- Question 1 label, Question 1 mark, Question 1 max mark
- Question 2 label, Question 2 mark, Question 2 max mark
- Continue numbering as needed.
Optionally add "Question 1 answer", "Question 2 answer", ... for the answer each student gave.
It is shown on the Test Report. Re-importing a test updates the marks and answers already there.
The "Test Data sheet for a class" the app makes (Student Test Data > Export) has these columns.

Name lookup uses school_id first when supplied, otherwise the master spreadsheet name match.
One sheet must contain all student scores for the test. Keep each question heading group paired and leave blank marks for absent/not-awarded scores.

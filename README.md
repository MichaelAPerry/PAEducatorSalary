# Pennsylvania Educator Salaries

**[Open the map](https://michaelaperry.github.io/PAEducatorSalary/)**

Pennsylvania public school professional staff and pay, county by county and district by district. Counties are
shaded by average classroom teacher salary. Open a county for its school entities and staff list, or search a
name, district or county.

Data: Pennsylvania Department of Education,
[Professional Personnel Individual Staff Report](https://www.pa.gov/agencies/education/data-and-reporting/school-staff/professional-and-support-personnel),
2025-26 (staff on the job October 1, 2025). That is the newest report PDE has published; the 2025-26 file went up
in April 2026, so the 2026-27 report should follow around spring 2027.

Each person appears once, under their primary assignment. Averages count full-time staff only. Long-term
substitutes and per diem staff are not in PDE's report. Race, gender and PDE's ID number are left out.

## Update to a new year

```sh
pip install openpyxl
python3 tools/build.py "2026-27 professional personnel individual staff.xlsx"
```

The page reads the year and snapshot date from the data, so nothing else changes.

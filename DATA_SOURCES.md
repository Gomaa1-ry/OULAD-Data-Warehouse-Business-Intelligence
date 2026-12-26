# Source data
Dataset: Open University Learning Analytics Dataset (OULAD), CC BY 4.0
Kuzilek, J., Hlosta, M., & Zdrahal, Z. (2017). Scientific Data, 4:170171. https://doi.org/10.1038/sdata.2017.171
Download: https://analyse.kmi.open.ac.uk/open-dataset (also https://archive.ics.uci.edu/dataset/349)
Files (7): courses, assessments, vle, studentInfo, studentRegistration, studentAssessment, studentVle (.csv)
studentVle.csv is about 450 MB, so it is not included.
Excel source: python -c "import pandas as pd; pd.read_csv('courses.csv').to_excel('courses.xlsx', sheet_name='courses', index=False)"
Place the source files in C:\OULAD or update the package connection managers.

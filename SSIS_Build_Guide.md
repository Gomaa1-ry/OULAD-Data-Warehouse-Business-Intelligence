# دليل بناء الـ SSIS (بأسلوب الـ Labs) — مشروع OULAD

> الهدف: نقفل متطلبات الـ **10 components** (2 درجة) من غير ما نكسر شغل Student 2 و 3.
> اللي اتغيّر قليل: Student 2 يفضل زي ما هو (Batch / Step Log / Event Handler / MERGE)، وStudent 3 يفضل زي ما هو (Facts بالـ stored procedure للـ Enrollment والـ VLE لأن VLE فيه 10.6 مليون صف).
> الجديد: **3 packages** بنفس خطوات الـ labs + package رئيسي.
> ⚠️ ما اتجرّبش هنا على SQL Server / Visual Studio. شغّلوه وقارنوا الأرقام بـ `05_Validation.sql`.

---

## 0) الخريطة

| Package | بيعمل إيه | المكونات اللي بتظهر فيه |
|---|---|---|
| `Pkg1_Staging` | تحميل الـ 7 ملفات في `stg.*` | **Excel Source**، **Flat File Source** (6 ملفات)، **Data Conversion**، **Row Count**، **OLE DB Destination** |
| `Pkg2_Dimensions` | تحميل الـ dimensions بالترتيب | Execute SQL Tasks + Precedence Constraints (Student 2 كما هو، بس بأسماء `dwh`) |
| `Pkg3_Fact_Assessment` | تحميل `FactAssessmentResult` بـ Data Flow | **OLE DB Source**، **Data Conversion**، **Derived Column**، **Lookup ×2**، **Conditional Split ×2 قواعد**، **Union All**، **Row Count**، **OLE DB Destination** |
| `Pkg0_Master` | بيشغّل الباقي بالترتيب | Execute Package Task، Execute SQL، Precedence، Variables |

**ترتيب التشغيل (Precedence):** `Staging → Dimensions → Facts (Student 3 proc) → Fact Assessment (Data Flow) → Validation`
يعني الـ dimensions تتحمّل **قبل** أي fact.

---

## 1) تجهيز قبل ما تبدأ

1. شغّلوا بالترتيب في SSMS: `01_Control_Objects.sql` (Student 2) → `02_Schema.sql` (Student 1) → `03_Load_Dimensions.sql`.
   **ما تشغّلوش** `01_Staging_And_Dimension_Tables.sql` بتاع Student 2 (بيعمل جداول `dw.*` مش مستخدمة).
2. حوّلوا `courses.csv` إلى **`courses.xlsx`** (Sheet اسمها `courses`) — ده اللي هنقرأه بـ **Excel Source**.
   ```python
   import pandas as pd
   pd.read_csv("courses.csv").to_excel("courses.xlsx", sheet_name="courses", index=False)
   ```
3. Project Parameter: `pSourceFolder` (String) = مسار فولدر الملفات. استخدموه في الـ ConnectionString بتاعة كل Connection Manager (Expression) عشان المشروع يشتغل على أي جهاز (ده بيخدم درجة الـ Reproducibility).
4. **Connection Managers** (على مستوى المشروع):
   - `OLEDB_OULAD_DW` → SQL Server، database `OULAD_DW`.
   - `XLS_courses` → Excel (`courses.xlsx`). لو ظهر خطأ provider: نزّلوا **Microsoft Access Database Engine (ACE) 64-bit**، أو في Project Properties → Debugging ضعوا `Run64BitRuntime = False`.
   - `FF_assessments`, `FF_vle`, `FF_studentInfo`, `FF_studentRegistration`, `FF_studentAssessment`, `FF_studentVle` → Flat File.
     - Format = Delimited، Text qualifier = `"`، Column names in the first data row ✔.
     - **نوع كل الأعمدة = Unicode string [DT_WSTR]** بطول يساوي أو أكبر من الجدول (لأن `stg.*` عند Student 1 هي **NVARCHAR**؛ ملاحظة Student 2 عن `DT_STR` كانت لـ VARCHAR).
5. Variables على مستوى الـ Package (في Pkg1 و Pkg3): ذكرت في كل قسم.

---

## 2) Package 1 — `Pkg1_Staging`

### Control Flow
1. **Execute SQL Task** `SQL - Start Batch`: `EXEC etl.usp_Batch_Start ?, ? OUTPUT`
   (Param 0 Input = `System::PackageName` VARCHAR، Param 1 Output = `User::BatchID` LONG).
2. **Execute SQL Task** `SQL - Truncate Staging (all 7)`: `EXEC etl.usp_Truncate_Staging_All`
   ← ده الـ "Execute SQL قبل التحميل" اللي بيمنع التكرار (Repeatability).
3. **Sequence Container** `Load Staging` (فيه 7 Data Flow Tasks، ممكن يشتغلوا بالتوازي).
4. **Execute SQL Task** `SQL - Staging Row Counts` بعد التحميل (Single row):
   ```sql
   SELECT (SELECT COUNT(*) FROM stg.studentInfo)       AS si,
          (SELECT COUNT(*) FROM stg.studentAssessment) AS sa,
          (SELECT COUNT(*) FROM stg.studentVle)        AS sv;
   ```
   ← Result Set → variables `User::StgInfo`, `User::StgAssess`, `User::StgVle` (Int32/Int64).
5. **Execute SQL Task** `SQL - End Batch (Success)` ← `EXEC etl.usp_Batch_End ?, 'Success'`.
   و `SQL - End Batch (Failed)` بـ **Failure** constraint (زي Student 2).

### Data Flow 1 — `DFT - courses`  (Excel Source)
**Excel Source** `XLS_courses` (`courses$`) → **Data Conversion** → **OLE DB Destination** `stg.courses`.

- Data Conversion: عمود `module_presentation_length` بييجي من Excel كـ رقم (DT_R8) → حوّله إلى `DT_WSTR(10)`. (نفس فكرة "Float to int using Data Conversion" اللي في ملف Expressions.txt بتاع الـ lab.)
- الأعمدة النصية بتيجي DT_WSTR(255) → حوّلها لـ `DT_WSTR(10)` عشان تطابق `NVARCHAR(10)`.
- في الـ Destination اختار الأعمدة *المحوّلة* (Copy of ...).

### Data Flow 2..7 — Flat File → OLE DB Destination
كل ملف: **Flat File Source** → **OLE DB Destination** (Table or view – fast load، Table lock ✔، Check constraints ✘).
| DFT | Source | Destination |
|---|---|---|
| `DFT - assessments` | FF_assessments | stg.assessments |
| `DFT - vle` | FF_vle | stg.vle |
| `DFT - studentInfo` | FF_studentInfo | stg.studentInfo |
| `DFT - studentRegistration` | FF_studentRegistration | stg.studentRegistration |
| `DFT - studentAssessment` | FF_studentAssessment | stg.studentAssessment |
| `DFT - studentVle` | FF_studentVle → **Row Count** (`User::RowsExtracted_VLE`) | stg.studentVle (Rows per batch = 100000، Maximum insert commit size = 100000) |

> **Row Count** هنا مفيد: بنقارن `RowsExtracted_VLE` بـ `COUNT(*)` في الجدول بعد التحميل (10,655,280 متوقع).

---

## 3) Package 2 — `Pkg2_Dimensions`  (Student 2 كما هو + أسماء dwh)

Control Flow (بالترتيب):
1. `SQL - Start Batch`
2. `SQL - DimCourse` → `EXEC etl.usp_Load_dwh_DimCourse ?` (Param 0 = `User::BatchID`)
3. بعده **بالتوازي**: `SQL - DimStudent`, `SQL - DimAssessment`, `SQL - DimVleSite` (كلها بتعتمد على DimCourse)
4. بعدهم `SQL - DimDate`
5. `SQL - Validate Dimensions` (Execute SQL **بعد** التحميل):
   ```sql
   SELECT (SELECT COUNT(*)-1 FROM dwh.DimStudent) AS Students,
          (SELECT COUNT(*)-1 FROM dwh.DimCourse)  AS Courses;
   ```
   ثم **Precedence Constraint من نوع Expression and Constraint**: `@[User::Students] == 32593 && @[User::Courses] == 22` (للتأكد قبل ما نكمّل للـ Facts).
6. `SQL - End Batch`.
7. Event Handler `OnError` على مستوى الـ package: `EXEC etl.usp_Log_Error ?, ?, ?, ?` (زي ما كتب Student 2).

---

## 4) Package 3 — `Pkg3_Fact_Assessment`  (قلب الـ Data Flow)

> بنفس منطق الـ Lab 1 و 2: Derived Column ← **Lookup بمفتاحين** ← Redirect no match ← Row Count ← Conditional Split.
> الفكرة: ملف `studentAssessment` مفيهوش module/presentation، فنجيبهم من `DimAssessment` (Lookup 1) ونستخدمهم في Lookup 2 للطالب (مفتاح مركب: `IdStudent + CodeModule + CodePresentation`).

### Variables (Int32 ما لم يُذكر)
`BatchID`, `RowsBefore` (نتيجة Student 3 proc), `RowsDuplicates`, `RowsExtracted`, `RowsNoMatchAssess`, `RowsNoMatchStudent`, `RowsConvError`, `RowsInvalidScore`, `RowsBlankScore`, `RowsLoaded`, `RowsInTable`.
ومعاهم اثنين بـ **EvaluateAsExpression = True**:
- `RowsRejectedTotal` = `@[User::RowsNoMatchAssess] + @[User::RowsNoMatchStudent] + @[User::RowsConvError] + @[User::RowsInvalidScore] + @[User::RowsDuplicates]`
- `RowsExtractedRaw` = `@[User::RowsExtracted] + @[User::RowsDuplicates]`

### Control Flow
1. `SQL - Count Existing Fact` (Single row): `SELECT COUNT(*) FROM dwh.FactAssessmentResult` → `User::RowsBefore`  (ده الرقم اللي طلّعه Student 3 — للـ reconciliation).
2. `SQL - Count Source Duplicates` (Single row):
   ```sql
   SELECT (SELECT COUNT(*) FROM stg.studentAssessment) -
          (SELECT COUNT(*) FROM (SELECT DISTINCT id_student, id_assessment FROM stg.studentAssessment) d) AS Dup;
   ```
   → `User::RowsDuplicates`.
3. `SQL - Clear Fact` (Execute SQL **قبل** التحميل): `DELETE FROM dwh.FactAssessmentResult;`  ← ده اللي بيخلي الـ rerun آمن (مفيش duplicates).
4. **Data Flow Task** `DFT - Load FactAssessmentResult` (تفاصيله تحت).
5. `SQL - Count Loaded` (Single row): `SELECT COUNT(*) FROM dwh.FactAssessmentResult` → `User::RowsInTable`.
6. `SQL - Write Audit` — **بـ Precedence Constraint (Expression and Constraint)** = Success AND `@[User::RowsLoaded] == @[User::RowsInTable]`:
   ```sql
   INSERT etl.PackageAudit(PackageName,TableName,StartTime,EndTime,RowsExtracted,RowsAccepted,RowsRejected,RowsLoaded,Status)
   VALUES (?, N'dwh.FactAssessmentResult', ?, SYSDATETIME(), ?, ?, ?, ?, N'Success');
   ```
   Parameters (بالترتيب): `System::PackageName` | `System::StartTime` (نوع DATE) | `User::RowsExtractedRaw` | `User::RowsLoaded` | `User::RowsRejectedTotal` | `User::RowsLoaded`.
7. `SQL - Reconcile with Student 3` (للتقرير):
   ```sql
   SELECT ? AS RowsBeforeSSIS, COUNT(*) AS RowsAfterSSIS FROM dwh.FactAssessmentResult;
   ```
   (Param 0 = `User::RowsBefore`). لازم الرقمين يتساووا → دليل إن الـ Data Flow والـ SQL بيدّوا نفس النتيجة.

### Data Flow — `DFT - Load FactAssessmentResult`

```
OLE DB Source ─► RC Extracted ─► Data Conversion ─► DC Clean ─► Lookup Assessment ─► Lookup Student ─► DC Dates ─► Conditional Split
   (conversion error) ──┐        (no match) ─┐            (no match) ─┐                          ├─ InvalidScore ─► RC ─► DC reason ─┐
                         └─► DC reason ──────┴─► Union All (Errors) ◄─┘◄──────────────────────────┘                                 │
                                                       └─► OLE DB Destination  etl.ErrorRecords
   Conditional Split: BlankScore ─► RC Blank ─┐
                      default (ValidScore) ───┴─► Union All (Loaded) ─► RC Loaded ─► OLE DB Destination dwh.FactAssessmentResult
```

**1) OLE DB Source** (`OLEDB_OULAD_DW`, SQL command) — فيه **قاعدة الـ duplicates: نحتفظ بآخر تسليم** (نفس قاعدة Student 3):
```sql
SELECT id_assessment, id_student, date_submitted, is_banked, score
FROM (SELECT id_assessment, id_student, date_submitted, is_banked, score,
             ROW_NUMBER() OVER (PARTITION BY id_student, id_assessment
                                ORDER BY TRY_CONVERT(INT, date_submitted) DESC) AS rn
      FROM stg.studentAssessment) x
WHERE rn = 1;
```
**2) Row Count** `RC Extracted` → `User::RowsExtracted`.

**3) Data Conversion** (3 حقول — المطلوب حقلين على الأقل): `id_assessment` → `DT_I4` (`id_assessment_i`)، `id_student` → `DT_I4` (`id_student_i`)، `date_submitted` → `DT_I4` (`date_submitted_i`).
   - **Configure Error Output** → Error = **Redirect row** (لو `date_submitted` فاضي أو غير رقمي).
   - الخرج ده بيروح لـ `DC reason (conversion)`.
   - الأعمدة الأصلية (`id_assessment`, `id_student` كنص) بتفضل موجودة — هنستخدمها في `RawRecord`.

**4) Derived Column** `DC Clean` (حقلين):
   | Column | Expression | Type |
   |---|---|---|
   | `IsBanked` | `TRIM(is_banked) == "1"` | DT_BOOL |
   | `Score_clean` | `LEN(TRIM(score)) == 0 ? NULL(DT_NUMERIC,5,2) : (DT_NUMERIC,5,2)score` | DT_NUMERIC(5,2) |

   (النتيجة: الدرجة الفاضية بتبقى **NULL مش صفر** — زي Student 3.)

**5) Lookup 1** `Lookup Assessment` — Full cache، OLE DB، **No match output = Redirect rows to no match output**:
   ```sql
   SELECT a.IdAssessment, a.AssessmentKey, a.CourseKey, a.DueDay,
          c.CodeModule, c.CodePresentation, c.PresentationStartDate
   FROM dwh.DimAssessment a JOIN dwh.DimCourse c ON c.CourseKey = a.CourseKey
   WHERE a.AssessmentKey <> -1;
   ```
   Columns: `id_assessment_i` ← `IdAssessment`. Tick: `AssessmentKey, CourseKey, DueDay, CodeModule, CodePresentation, PresentationStartDate`.
   *No Match* → `RC NoMatch Assess` (`User::RowsNoMatchAssess`) → `DC reason (assessment)`.

**6) Lookup 2** `Lookup Student` — **مفتاح مركب (3 أعمدة)** زي الـ lab:
   ```sql
   SELECT StudentKey, IdStudent, CodeModule, CodePresentation FROM dwh.DimStudent WHERE StudentKey <> -1;
   ```
   Join: `id_student_i = IdStudent` ، `CodeModule = CodeModule` ، `CodePresentation = CodePresentation`. Tick `StudentKey`.
   *No Match* → `RC NoMatch Student` (`User::RowsNoMatchStudent`) → `DC reason (student)`.
   > لو الـ Lookup ما لقاش الـ match بسبب مسافات/حالة الحروف: راجعوا نفس نصيحة الـ lab (case & spaces).

**7) Derived Column** `DC Dates` (3 حقول):
   | Column | Expression | Type |
   |---|---|---|
   | `SubmitDateKey` | `(YEAR(DATEADD("dd",date_submitted_i,PresentationStartDate)) * 10000) + (MONTH(DATEADD("dd",date_submitted_i,PresentationStartDate)) * 100) + DAY(DATEADD("dd",date_submitted_i,PresentationStartDate))` | DT_I4 |
   | `DaysLate` | `ISNULL(DueDay) ? NULL(DT_I4) : date_submitted_i - DueDay` | DT_I4 |
   | `IsLate` | `ISNULL(DueDay) ? FALSE : (date_submitted_i > DueDay)` | DT_BOOL |

**8) Conditional Split** — **قاعدتين** + default:
   | Output (الترتيب مهم) | Condition | بيروح فين |
   |---|---|---|
   | `InvalidScore` | `!ISNULL(Score_clean) && (Score_clean < 0 || Score_clean > 100)` | `RC Invalid` (`User::RowsInvalidScore`) → `DC reason (score)` → Union All (Errors) |
   | `BlankScore` | `ISNULL(Score_clean)` | `RC Blank` (`User::RowsBlankScore`) → Union All (Loaded) |
   | Default = `ValidScore` | — | Union All (Loaded) |

   (الدرجة الفاضية **صالحة** وتتحمّل بـ NULL، لكن بنعدّها عشان نوثّقها: 173 صف.)

**9) Derived Columns للأخطاء** (4 بدائل صغيرة — انسخ واحدة والصق): كل واحدة بتضيف 3 أعمدة:
   | Column | Expression |
   |---|---|
   | `SourceTable` | `"studentAssessment"` |
   | `ErrorReason` | مختلف حسب الفرع (جدول تحت) |
   | `RawRecord` | `"id_assessment=" + id_assessment + "; id_student=" + id_student` |

   | الفرع | `ErrorReason` |
   |---|---|
   | Conversion error | `"Invalid or blank id / submitted day (Data Conversion)"` |
   | Lookup 1 no match | `"Lookup: assessment not found"` |
   | Lookup 2 no match | `"Lookup: student enrollment not found for assessment course"` |
   | InvalidScore | `"Assessment score is outside 0-100"` |

**10) Union All (Errors)**: 4 inputs → OLE DB Destination `etl.ErrorRecords` (`SourceTable`, `ErrorReason`, `RawRecord`). ← **الصفوف الغلط بتتوجّه، مش بتتمسح.**
**11) Union All (Loaded)**: ValidScore + BlankScore → **Row Count** `RC Loaded` (`User::RowsLoaded`) → **OLE DB Destination** `dwh.FactAssessmentResult` (Table or view – fast load).
   Mappings: `StudentKey, AssessmentKey, CourseKey, SubmitDateKey, date_submitted_i → SubmitDay, IsBanked, Score_clean → Score, DaysLate, IsLate`. (`AssessmentResultKey` identity — ما تعمللوش mapping.)

> التوازن اللي لازم يطلع: `RowsExtractedRaw = RowsLoaded + RowsRejectedTotal`.

---

## 5) Package 0 — `Pkg0_Master`

Control Flow (Precedence على Success):
1. `Execute Package - Pkg1_Staging`
2. `Execute Package - Pkg2_Dimensions`   ← الـ dimensions **قبل** الـ facts
3. `SQL - Load Facts (Student 3)` → `EXEC etl.usp_Student3_LoadFacts;`
4. `Execute Package - Pkg3_Fact_Assessment`
5. `SQL - Final Validation` (Execute SQL بعد التحميل): ملخّص العدّادات + `etl.PackageAudit` (آخر 6 صفوف).

> ممكن تضيفوا Checkpoints زي ما كتب Student 2 لو عايزين restart من نقطة الفشل (اختياري).

---

## 6) Checklist الـ 10 components (للتقرير + للمناقشة)

| # | Component | أين استُخدم | الغرض |
|---|---|---|---|
| 1 | **Excel Source** | `DFT - courses` | قراءة مرجع المقررات من Excel |
| 2 | **Flat File Source** | 6 DFTs في Pkg1 | قراءة ملفات CSV |
| 3 | **OLE DB Source** | Pkg3 | قراءة `stg.studentAssessment` (مع قاعدة duplicates) |
| 4 | **Data Conversion** | Pkg1 (courses) + Pkg3 (3 حقول) | text → INT / نص → Unicode |
| 5 | **Derived Column** | Pkg3 (5 حقول + 4 للأخطاء) | IsBanked, Score, DateKey, DaysLate, IsLate, ErrorReason |
| 6 | **Lookup** | Pkg3 ×2 | AssessmentKey / StudentKey (مفتاح مركب) |
| 7 | **Conditional Split** | Pkg3 | InvalidScore / BlankScore / ValidScore |
| 8 | **Union All** | Pkg3 ×2 | دمج 4 مسارات أخطاء + دمج Valid و Blank |
| 9 | **Row Count** | Pkg1 + Pkg3 (6 عدادات) | Extracted / Rejected / Loaded |
| 10 | **OLE DB Destination** | stg.* + dwh.Fact + etl.ErrorRecords | التحميل |

كمان: Execute SQL **قبل** التحميل (Truncate Staging / Clear Fact) و**بعد** التحميل (Counts / Validate)، Variables، Precedence (Dimensions قبل Facts)، Expression Constraint، Event Handler.

## 7) أسئلة المناقشة اللي لازم أي عضو يجاوبها
- ليه الـ Lookup Full cache؟ (الجدول صغير فبنحمّله في الذاكرة مرة واحدة.)
- ليه Redirect rows مش Fail؟ (عشان الصف الغلط يتسجّل في `etl.ErrorRecords` ومايتفقدش.)
- ليه الدرجة الفاضية NULL؟ (صفر هيبوّظ المتوسط؛ NULL بيتتجاهل.)
- إزاي نضمن إن rerun مايكررش؟ (Truncate Staging + MERGE للـ dimensions + Delete/Reload للـ facts.)
- ليه VLE بالـ SQL مش بالـ Data Flow؟ (10.6 مليون صف + إزالة duplicates + تجميع clicks أسرع set-based.)

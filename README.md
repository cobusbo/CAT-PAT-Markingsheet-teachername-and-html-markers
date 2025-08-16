# CAT-PAT-Update

This script automatically updates specific values and formulas inside multiple learner Excel files used for CAT PAT marking. It targets all Excel files that start with a dot (`.`), which indicates that the learner has already been marked.

## ✅ Features

The script performs the following updates for **each Excel workbook** that starts with a `.`:

### 1. Add Teacher Name
- **Sheet**: `Fase 1`
- **Cell**: `E77`
- **Value**: `"Teacher name"`

### 2. Add Named Formula `=tname`
Adds the named formula `=tname` in the following sheets and cells:

| Sheet      | Cell   |
|------------|--------|
| Fase 2     | E78    |
| Fase 3     | E129   |
| Opsomming  | B18    |

### 3. Update HTML Marking Comments (Fase 3)
Replaces the marking instruction in `Fase 3`:

- **Cells**: `C111` and `C112`
- **Old Text**: "Geskikte merker/aspek buite kurrikulum gespesifiseer, bygevoeg
(Spesifiseer):"

- **New Text**:"Geskikte merker/aspek buite kurrikulum gespesifiseer, bygevoeg
(Spesifiseer): Meta Tag, Charset, Marquee, Division, CSS"


## 📁 File Targeting

- Only Excel files that **start with a dot (`.`)** will be modified.
- Example: `.Boekwurm, Bennie.xlsx`

## 🛠️ How to Use

1. Place this script in the folder where the learner Excel files are located.
2. Run the script using Python:
 ```
 python cat_pat_update.py
```


All matching Excel files will be updated automatically with the correct teacher name, named formulas, and updated HTML marker descriptions.

Note: This tool helps standardize and streamline CAT PAT assessment feedback for multiple learners.

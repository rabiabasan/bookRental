# Online Book Rental System — Setup Guide (AII005 Project)

## Project Files
- `default.html`  → Initial form page (user information)
- `receiver.asp`  → Calculation + summary/confirmation screen
- `confirm.asp`   → Saves the record to the Access database
- `records.asp`   → Lists all saved records (with Edit / Delete buttons)
- `edit.asp`      → Edit and update an existing record
- `delete.asp`    → Delete a record by ID
- `style.css`     → Shared stylesheet
- `rental.mdb`    → Access database (SEE STEP 1 — you must create this)
- `group_info.txt`→ Group member information

---

## Validation Rules
- First name & last name: at least 2 letters, letters only.
- Telephone: exactly 11 digits (numbers only).
- E-mail: must contain "@" and ".".
- All rules are enforced both in the browser (HTML5) and on the
  server (receiver.asp / edit.asp) so they cannot be bypassed.

---

## Calculation Logic
```
Subtotal = Daily Price × Number of Days
Discount = 10% if student, otherwise 5%
Total    = Subtotal − (Subtotal × Discount)
```

---

## STEP 1 — Create the Access database (rental.mdb)
The `.mdb` file cannot be generated automatically, so create it once in Access:

1. Open **Microsoft Access**.
2. Create a new **Blank Database**.
3. Save / name it exactly **`rental.mdb`** (Access 2002-2003 / .mdb format)
   in the same folder as the .asp files.
4. Close Access.

> You do NOT need to create the table manually.
> The first time `confirm.asp` runs, it automatically creates the
> `Rentals` table with all required columns.

(If you prefer to create the table yourself, the columns are:
ID (AutoNumber, PK), FirstName, LastName, Phone, Email, BookName,
DailyPrice (Number/Double), RentalDays (Number/Integer),
StudentStatus, TotalPrice (Number/Double).)

---

## STEP 2 — Run on IIS (Classic ASP)
1. Make sure **IIS** is installed with **ASP** feature enabled
   (Control Panel → Programs → Turn Windows features on/off →
    Internet Information Services → World Wide Web Services →
    Application Development Features → **ASP**).
2. Copy this whole folder into `C:\inetpub\wwwroot\BookRental`
   (or set it as an application in IIS Manager).
3. Give the IIS user **write permission** on the folder
   (needed so confirm.asp can write to rental.mdb).
4. Open a browser and go to:
   `http://localhost/BookRental/default.html`

---

## Notes
- This project uses the **Jet OLEDB 4.0** provider for `.mdb` files.
  On 64-bit Windows, run the app pool in **32-bit mode**
  (IIS → Application Pools → Advanced Settings →
   Enable 32-Bit Applications = True) so the Jet provider works.
- Flow: default.html → receiver.asp → confirm.asp → records.asp
  (records.asp → edit.asp / delete.asp for managing saved records)

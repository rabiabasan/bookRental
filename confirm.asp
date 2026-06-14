<%@ Language="VBScript" %>
<% Option Explicit %>
<%
' ===== Receive forwarded data =====
Dim firstname, lastname, phone, email
Dim bookName, dailyPrice, days, student, total

firstname  = Request.Form("firstname")
lastname   = Request.Form("lastname")
phone      = Request.Form("phone")
email      = Request.Form("email")
bookName   = Request.Form("bookName")
dailyPrice = Request.Form("dailyPrice")
days       = Request.Form("days")
student    = Request.Form("student")
total      = Request.Form("total")

' ===== Database settings =====
Dim conn, sql, dbPath, fso, cat, connStr
Dim errStage
dbPath  = Server.MapPath("rental.mdb")
connStr = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & dbPath & ";"

' Turn on manual error handling so we can SHOW the real error
On Error Resume Next

' ---- Stage 1: create .mdb file if missing ----
errStage = "1) Creating/locating the .mdb file"
Set fso = Server.CreateObject("Scripting.FileSystemObject")
If Not fso.FileExists(dbPath) Then
    Set cat = Server.CreateObject("ADOX.Catalog")
    cat.Create connStr
    Set cat = Nothing
End If
Set fso = Nothing
If Err.Number <> 0 Then Call ShowError(errStage)

' ---- Stage 2: open the connection ----
errStage = "2) Opening the database connection"
Set conn = Server.CreateObject("ADODB.Connection")
conn.Open connStr
If Err.Number <> 0 Then Call ShowError(errStage)

' ---- Stage 3: create table (ignore 'already exists') ----
errStage = "3) Creating the Rentals table"
Dim tblExists, rsTbl
tblExists = False
Set rsTbl = conn.OpenSchema(20, Array(Empty, Empty, "Rentals", "TABLE"))
If Not rsTbl.EOF Then tblExists = True
rsTbl.Close
Set rsTbl = Nothing
Err.Clear

If Not tblExists Then
    conn.Execute "CREATE TABLE Rentals (" & _
        "ID AUTOINCREMENT PRIMARY KEY, " & _
        "FirstName TEXT(50), " & _
        "LastName TEXT(50), " & _
        "Phone TEXT(30), " & _
        "Email TEXT(80), " & _
        "BookName TEXT(100), " & _
        "DailyPrice DOUBLE, " & _
        "RentalDays INTEGER, " & _
        "StudentStatus TEXT(30), " & _
        "TotalPrice DOUBLE)"
    If Err.Number <> 0 Then Call ShowError(errStage)
End If

' ---- Stage 4: insert the record ----
errStage = "4) Inserting the record"
sql = "INSERT INTO Rentals " & _
    "(FirstName, LastName, Phone, Email, BookName, DailyPrice, RentalDays, StudentStatus, TotalPrice) " & _
    "VALUES (" & _
    "'" & Replace(firstname, "'", "''") & "', " & _
    "'" & Replace(lastname, "'", "''") & "', " & _
    "'" & Replace(phone, "'", "''") & "', " & _
    "'" & Replace(email, "'", "''") & "', " & _
    "'" & Replace(bookName, "'", "''") & "', " & _
    Replace(CDbl(dailyPrice), ",", ".") & ", " & _
    CInt(days) & ", " & _
    "'" & student & "', " & _
    Replace(CDbl(total), ",", ".") & ")"
conn.Execute sql
If Err.Number <> 0 Then Call ShowError(errStage)

conn.Close
Set conn = Nothing
On Error GoTo 0

' ===== Helper that prints the real error and stops =====
Sub ShowError(stageText)
    Response.Write "<div style='font-family:Segoe UI,Arial;max-width:800px;margin:40px auto;padding:25px;border:2px solid #c0392b;border-radius:8px;background:#fdedec;color:#922;'>"
    Response.Write "<h2 style='color:#c0392b;'>Database Error</h2>"
    Response.Write "<p><strong>Stage:</strong> " & stageText & "</p>"
    Response.Write "<p><strong>Error number:</strong> " & Err.Number & "</p>"
    Response.Write "<p><strong>Description:</strong> " & Err.Description & "</p>"
    Response.Write "<p><strong>Source:</strong> " & Err.Source & "</p>"
    Response.Write "<p><strong>DB path:</strong> " & dbPath & "</p>"
    Response.Write "</div>"
    Response.End
End Sub
%>
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Confirmation</title>
    <link rel="stylesheet" href="style.css">
</head>
<body>
    <div class="container">
        <h1>Booking Confirmed</h1>

        <div class="success">
            Thank you, <%= firstname & " " & lastname %>!<br>
            Your rental of "<%= bookName %>" has been saved successfully.<br>
            Total paid: $<%= FormatNumber(total, 2) %>
        </div>

        <p style="text-align:center; margin-top:25px;">
            <a href="default.html" class="btn">New Rental</a>
            <a href="records.asp" class="btn btn-secondary">View All Records</a>
        </p>
    </div>
</body>
</html>

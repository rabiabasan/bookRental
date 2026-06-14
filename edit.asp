<%@ Language="VBScript" %>
<% Option Explicit %>
<%
Dim conn, rs, sql, dbPath, recID
Dim firstname, lastname, phone, email, bookName
Dim dailyPrice, days, student, total
Dim errors, isPost

dbPath = Server.MapPath("rental.mdb")
isPost = (UCase(Request.ServerVariables("REQUEST_METHOD")) = "POST")

If isPost Then
    recID = Request.Form("id")
Else
    recID = Request.QueryString("id")
End If

If Len(recID) = 0 Or Not IsNumeric(recID) Then
    Response.Redirect "records.asp"
    Response.End
End If

Set conn = Server.CreateObject("ADODB.Connection")
conn.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & dbPath & ";"

' ===================== SAVE (POST) =====================
errors = ""
If isPost Then
    firstname  = Trim(Request.Form("firstname"))
    lastname   = Trim(Request.Form("lastname"))
    phone      = Trim(Request.Form("phone"))
    email      = Trim(Request.Form("email"))
    bookName   = Trim(Request.Form("bookName"))
    dailyPrice = Request.Form("dailyPrice")
    days       = Request.Form("days")
    student    = Request.Form("student")

    If Len(firstname) < 2 Or Not IsLettersOnly(firstname) Then errors = errors & "<li>First name must be at least 2 letters (letters only).</li>"
    If Len(lastname) < 2 Or Not IsLettersOnly(lastname) Then errors = errors & "<li>Last name must be at least 2 letters (letters only).</li>"
    If Len(phone) <> 11 Or Not IsAllDigits(phone) Then errors = errors & "<li>Telephone must be exactly 11 digits.</li>"
    If Len(email) = 0 Or InStr(email, "@") = 0 Or InStr(email, ".") = 0 Then errors = errors & "<li>Enter a valid e-mail.</li>"
    If Len(dailyPrice) = 0 Or Not IsNumeric(dailyPrice) Then errors = errors & "<li>Daily price must be a number.</li>"
    If Len(days) = 0 Or Not IsNumeric(days) Then errors = errors & "<li>Days must be a number.</li>"

    If errors = "" Then
        ' Recalculate total from price, days and student status
        Dim rate
        If InStr(LCase(student), "non") > 0 Then
            rate = 0.05
        Else
            rate = 0.10
        End If
        total = (CDbl(dailyPrice) * CInt(days))
        total = total - (total * rate)

        sql = "UPDATE Rentals SET " & _
            "FirstName='" & Replace(firstname, "'", "''") & "', " & _
            "LastName='"  & Replace(lastname, "'", "''")  & "', " & _
            "Phone='"     & Replace(phone, "'", "''")     & "', " & _
            "Email='"     & Replace(email, "'", "''")     & "', " & _
            "BookName='"  & Replace(bookName, "'", "''")  & "', " & _
            "DailyPrice=" & Replace(CDbl(dailyPrice), ",", ".") & ", " & _
            "RentalDays=" & CInt(days) & ", " & _
            "StudentStatus='" & Replace(student, "'", "''") & "', " & _
            "TotalPrice="  & Replace(total, ",", ".") & " " & _
            "WHERE ID=" & CLng(recID)
        conn.Execute sql
        conn.Close
        Set conn = Nothing
        Response.Redirect "records.asp?updated=1"
        Response.End
    End If
    ' if there were errors we fall through and re-show the form with posted values
End If

' ===================== LOAD (GET, or POST with errors) =====================
If Not isPost Then
    Set rs = Server.CreateObject("ADODB.Recordset")
    rs.Open "SELECT * FROM Rentals WHERE ID=" & CLng(recID), conn
    If rs.EOF Then
        rs.Close : conn.Close
        Response.Redirect "records.asp"
        Response.End
    End If
    firstname  = rs("FirstName")
    lastname   = rs("LastName")
    phone      = rs("Phone")
    email      = rs("Email")
    bookName   = rs("BookName")
    dailyPrice = rs("DailyPrice")
    days       = rs("RentalDays")
    student    = rs("StudentStatus")
    rs.Close
    Set rs = Nothing
End If

conn.Close
Set conn = Nothing

' ===================== Helpers =====================
Function IsLettersOnly(s)
    Dim k, ch, ok
    ok = True
    If Len(s) = 0 Then ok = False
    For k = 1 To Len(s)
        ch = Mid(s, k, 1)
        If Not ((ch >= "A" And ch <= "Z") Or (ch >= "a" And ch <= "z") Or ch = " ") Then ok = False
    Next
    IsLettersOnly = ok
End Function

Function IsAllDigits(s)
    Dim k, ch, ok
    ok = True
    If Len(s) = 0 Then ok = False
    For k = 1 To Len(s)
        ch = Mid(s, k, 1)
        If ch < "0" Or ch > "9" Then ok = False
    Next
    IsAllDigits = ok
End Function
%>
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Edit Record</title>
    <link rel="stylesheet" href="style.css">
</head>
<body>
    <div class="container">
        <h1>Edit Rental Record</h1>
        <p class="subtitle">Update the details and save</p>

        <% If errors <> "" Then %>
            <div class="success" style="background:#fdedec;border-color:#c0392b;color:#922;">
                <ul style="text-align:left;margin:0;padding-left:20px;"><%= errors %></ul>
            </div>
        <% End If %>

        <form action="edit.asp" method="post">
            <input type="hidden" name="id" value="<%= recID %>">

            <label for="firstname">First Name</label>
            <input type="text" id="firstname" name="firstname" value="<%= firstname %>"
                   minlength="2" pattern="[A-Za-z\u00C0-\u017F ]{2,}" required>

            <label for="lastname">Last Name</label>
            <input type="text" id="lastname" name="lastname" value="<%= lastname %>"
                   minlength="2" pattern="[A-Za-z\u00C0-\u017F ]{2,}" required>

            <label for="phone">Telephone Number</label>
            <input type="tel" id="phone" name="phone" value="<%= phone %>"
                   pattern="[0-9]{11}" maxlength="11"
                   title="Phone number must be exactly 11 digits" required>

            <label for="email">E-mail Address</label>
            <input type="email" id="email" name="email" value="<%= email %>" required>

            <label for="bookName">Book Name</label>
            <input type="text" id="bookName" name="bookName" value="<%= bookName %>" required>

            <label for="dailyPrice">Daily Price ($)</label>
            <input type="text" id="dailyPrice" name="dailyPrice" value="<%= dailyPrice %>" required>

            <label for="days">Rental Days</label>
            <input type="text" id="days" name="days" value="<%= days %>" required>

            <label for="student">Student Status</label>
            <select id="student" name="student" required>
                <option value="Student (10%)" <% If InStr(LCase(student),"non")=0 Then Response.Write "selected" %>>Student (10%)</option>
                <option value="Non-Student (5%)" <% If InStr(LCase(student),"non")>0 Then Response.Write "selected" %>>Non-Student (5%)</option>
            </select>

            <button type="submit" class="btn">Save Changes</button>
            <a href="records.asp" class="btn btn-secondary">Cancel</a>
        </form>
    </div>
</body>
</html>

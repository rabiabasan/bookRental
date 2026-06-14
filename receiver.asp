<%@ Language="VBScript" %>
<% Option Explicit %>
<%
' ===== Receive form data =====
Dim firstname, lastname, phone, email
Dim bookRaw, bookParts, bookName, dailyPrice
Dim days, student
Dim discountRate, discountText
Dim subtotal, discountAmount, total
Dim errors, i

firstname = Trim(Request.Form("firstname"))
lastname  = Trim(Request.Form("lastname"))
phone     = Trim(Request.Form("phone"))
email     = Trim(Request.Form("email"))
bookRaw   = Request.Form("book")     ' format: "Book Name|price"
days      = Request.Form("days")
student   = Request.Form("student")

' ===== Server-side validation =====
errors = ""

If Len(firstname) < 2 Or Not IsLettersOnly(firstname) Then
    errors = errors & "<li>First name must be at least 2 letters and contain letters only.</li>"
End If
If Len(lastname) < 2 Or Not IsLettersOnly(lastname) Then
    errors = errors & "<li>Last name must be at least 2 letters and contain letters only.</li>"
End If
If Len(phone) <> 11 Or Not IsAllDigits(phone) Then
    errors = errors & "<li>Telephone number must be exactly 11 digits (numbers only).</li>"
End If
If Len(email) = 0 Or InStr(email, "@") = 0 Or InStr(email, ".") = 0 Then
    errors = errors & "<li>Please enter a valid e-mail address.</li>"
End If
If Len(bookRaw) = 0 Or InStr(bookRaw, "|") = 0 Then
    errors = errors & "<li>Please select a book.</li>"
End If
If Len(days) = 0 Or Not IsNumeric(days) Then
    errors = errors & "<li>Please select a rental duration.</li>"
End If
If student <> "yes" And student <> "no" Then
    errors = errors & "<li>Please specify whether you are a student.</li>"
End If

If errors <> "" Then
    Call ShowValidationErrors(errors)
End If

' ===== Parse book name and daily price =====
bookParts  = Split(bookRaw, "|")
bookName   = bookParts(0)
dailyPrice = CDbl(bookParts(1))

' ===== Discount based on student status =====
If student = "yes" Then
    discountRate = 0.10
    discountText = "Student (10%)"
Else
    discountRate = 0.05
    discountText = "Non-Student (5%)"
End If

' ===== Calculation =====
subtotal       = dailyPrice * CInt(days)
discountAmount = subtotal * discountRate
total          = subtotal - discountAmount

' ===== Helper functions =====
Function IsLettersOnly(s)
    Dim k, ch, ok
    ok = True
    If Len(s) = 0 Then ok = False
    For k = 1 To Len(s)
        ch = Mid(s, k, 1)
        If Not ((ch >= "A" And ch <= "Z") Or (ch >= "a" And ch <= "z") Or ch = " ") Then
            ok = False
        End If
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

Sub ShowValidationErrors(errHtml)
    Response.Write "<!DOCTYPE html><html lang=""en""><head><meta charset=""UTF-8"">"
    Response.Write "<meta name=""viewport"" content=""width=device-width, initial-scale=1.0"">"
    Response.Write "<title>Validation Error</title><link rel=""stylesheet"" href=""style.css""></head><body>"
    Response.Write "<div class=""container""><h1>Please Fix the Following</h1>"
    Response.Write "<div class=""success"" style=""background:#fdedec;border-color:#c0392b;color:#922;"">"
    Response.Write "<ul style=""text-align:left;margin:0;padding-left:20px;"">" & errHtml & "</ul></div>"
    Response.Write "<p style=""text-align:center;margin-top:25px;"">"
    Response.Write "<a href=""default.html"" class=""btn"">Go Back</a></p></div></body></html>"
    Response.End
End Sub
%>
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Rental Summary</title>
    <link rel="stylesheet" href="style.css">
</head>
<body>
    <div class="container">
        <h1>Rental Summary</h1>
        <p class="subtitle">Please review your information before confirming</p>

        <div class="info-line"><strong>Name:</strong> <%= firstname & " " & lastname %></div>
        <div class="info-line"><strong>Telephone:</strong> <%= phone %></div>
        <div class="info-line"><strong>E-mail:</strong> <%= email %></div>

        <table>
            <tr>
                <th>Book</th>
                <th>Daily Price</th>
                <th>Days</th>
                <th>Discount</th>
                <th>Subtotal</th>
                <th>Discount Amount</th>
            </tr>
            <tr>
                <td><%= bookName %></td>
                <td>$<%= FormatNumber(dailyPrice, 2) %></td>
                <td><%= days %></td>
                <td><%= discountText %></td>
                <td>$<%= FormatNumber(subtotal, 2) %></td>
                <td>- $<%= FormatNumber(discountAmount, 2) %></td>
            </tr>
        </table>

        <p class="total">Total to Pay: $<%= FormatNumber(total, 2) %></p>

        <!-- Carry all values forward to confirm.asp -->
        <form action="confirm.asp" method="post">
            <input type="hidden" name="firstname" value="<%= firstname %>">
            <input type="hidden" name="lastname"  value="<%= lastname %>">
            <input type="hidden" name="phone"     value="<%= phone %>">
            <input type="hidden" name="email"     value="<%= email %>">
            <input type="hidden" name="bookName"  value="<%= bookName %>">
            <input type="hidden" name="dailyPrice" value="<%= dailyPrice %>">
            <input type="hidden" name="days"      value="<%= days %>">
            <input type="hidden" name="student"   value="<%= discountText %>">
            <input type="hidden" name="total"     value="<%= total %>">

            <button type="submit" class="btn">Confirm &amp; Save</button>
            <a href="default.html" class="btn btn-secondary">Back</a>
        </form>
    </div>
</body>
</html>

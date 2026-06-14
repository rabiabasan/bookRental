<%@ Language="VBScript" %>
<% Option Explicit %>
<%
Dim conn, rs, sql, dbPath, msg, tblExists, rsTbl
dbPath = Server.MapPath("rental.mdb")
msg = ""

' Show a small confirmation message after delete/update
If Request.QueryString("deleted") = "1" Then msg = "Record deleted successfully."
If Request.QueryString("updated") = "1" Then msg = "Record updated successfully."

Set conn = Server.CreateObject("ADODB.Connection")
conn.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & dbPath & ";"

' ---- Make sure the table exists (avoids error on first run) ----
On Error Resume Next
tblExists = False
Set rsTbl = conn.OpenSchema(20, Array(Empty, Empty, "Rentals", "TABLE"))
If Err.Number = 0 Then
    If Not rsTbl.EOF Then tblExists = True
    rsTbl.Close
End If
Set rsTbl = Nothing
Err.Clear
If Not tblExists Then
    conn.Execute "CREATE TABLE Rentals (" & _
        "ID AUTOINCREMENT PRIMARY KEY, " & _
        "FirstName TEXT(50), LastName TEXT(50), Phone TEXT(30), " & _
        "Email TEXT(80), BookName TEXT(100), DailyPrice DOUBLE, " & _
        "RentalDays INTEGER, StudentStatus TEXT(30), TotalPrice DOUBLE)"
End If
On Error GoTo 0

sql = "SELECT * FROM Rentals ORDER BY ID DESC"
Set rs = Server.CreateObject("ADODB.Recordset")
rs.Open sql, conn
%>
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>All Rental Records</title>
    <link rel="stylesheet" href="style.css">
</head>
<body>
    <div class="container" style="max-width:1100px;">
        <h1>All Rental Records</h1>
        <p class="subtitle">List of all bookings stored in the database</p>

        <% If msg <> "" Then %>
            <div class="success"><%= msg %></div>
        <% End If %>

        <% If rs.EOF Then %>
            <p style="text-align:center;margin-top:20px;">No records found yet.</p>
        <% Else %>
        <table>
            <tr>
                <th>ID</th>
                <th>Name</th>
                <th>Phone</th>
                <th>E-mail</th>
                <th>Book</th>
                <th>Daily $</th>
                <th>Days</th>
                <th>Status</th>
                <th>Total $</th>
                <th>Actions</th>
            </tr>
            <% Do While Not rs.EOF %>
            <tr>
                <td><%= rs("ID") %></td>
                <td><%= rs("FirstName") & " " & rs("LastName") %></td>
                <td><%= rs("Phone") %></td>
                <td><%= rs("Email") %></td>
                <td><%= rs("BookName") %></td>
                <td><%= FormatNumber(rs("DailyPrice"), 2) %></td>
                <td><%= rs("RentalDays") %></td>
                <td><%= rs("StudentStatus") %></td>
                <td><%= FormatNumber(rs("TotalPrice"), 2) %></td>
                <td style="white-space:nowrap;">
                    <a href="edit.asp?id=<%= rs("ID") %>" class="btn" style="padding:6px 12px;font-size:13px;margin-top:0;">Edit</a>
                    <a href="delete.asp?id=<%= rs("ID") %>" class="btn btn-secondary" style="padding:6px 12px;font-size:13px;margin-top:0;background:#c0392b;"
                       onclick="return confirm('Delete this record?');">Delete</a>
                </td>
            </tr>
            <% rs.MoveNext
            Loop %>
        </table>
        <% End If %>

        <p style="text-align:center; margin-top:25px;">
            <a href="default.html" class="btn">Back to Home</a>
        </p>
    </div>
<%
rs.Close
Set rs = Nothing
conn.Close
Set conn = Nothing
%>
</body>
</html>

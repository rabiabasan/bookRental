<%@ Language="VBScript" %>
<% Option Explicit %>
<%
Dim conn, dbPath, recID
recID = Request.QueryString("id")

' Only proceed if a valid numeric ID was given
If Len(recID) = 0 Or Not IsNumeric(recID) Then
    Response.Redirect "records.asp"
    Response.End
End If

dbPath = Server.MapPath("rental.mdb")
Set conn = Server.CreateObject("ADODB.Connection")
conn.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & dbPath & ";"

conn.Execute "DELETE FROM Rentals WHERE ID = " & CLng(recID)

conn.Close
Set conn = Nothing

Response.Redirect "records.asp?deleted=1"
%>

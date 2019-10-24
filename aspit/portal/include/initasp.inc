<%
If Session("ComCD") = "" Or Session("LogonID") = "" Then
    Session("ReturnURL") = Request.ServerVariables("URL")
    Response.Redirect "browsechk.asp"
End If
%>

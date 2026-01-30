<%
dim language
language=Request.Form("language")
Response.Redirect "../instruments/language_set.asp?language=" & language
%>
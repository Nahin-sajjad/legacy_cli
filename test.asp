<%
dim txt
txt="ASP test"
'Dim UserIPAddress
'UserIPAddress = Request.ServerVariables("HTTP_X_FORWARDED_FOR")
'If UserIPAddress = "" Then
'  UserIPAddress = Request.ServerVariables("REMOTE_ADDR")
'End If	
'response.write("<br>" & UserIPAddress)
'response.write("<br>" & Request.ServerVariables("HTTP_X_FORWARDED_FOR"))
'response.write("<br>" & Request.ServerVariables("REMOTE_ADDR"))
%>
<!--#include virtual='/ssi/functions_formatting.asp'-->

<%

submittedTranslation = checkNull("gdfs",2)

%>
<html>
<head>
<title>ASP Test</title>
</head>
<body>
<p><%=txt%>
</body>
</html>
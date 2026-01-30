<%
	dim icurrURL, iurlArray, idevURL
	icurrURL = Request.ServerVariables("URL")
	iurlArray = split(icurrURL,"/")
	idevURL = iurlArray(1)
	if idevURL = "_stage" then
		idevURL= "/_stage"
	else
		idevURL=""
	end if
%>
<html>
<head>
<meta HTTP-EQUIV="REFRESH" content="0; url=<%=idevURL%>/tools/account_login.asp">
<title>CLI: The Connective Leadership Institute</title>
</head>
</body>
</html>
<%
'	version 8.0 5/14/2004
'	12/12/01 Version 7.1  factor analysis

	if not session("asiAllowed") and not session("oasiAllowed") then Response.Redirect("login_inventory.asp?passLevel=inventory")
	if not session("section1OK") then Response.Redirect("info.asp?task=error")
	
	for c = 1 to 50
		formData = formData & Request.Form("q" & c)
	next

	session("section2") = formData ' set section 2 data
	session("section2OK") = true
	
	Response.Redirect("section3.asp")

%>

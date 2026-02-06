<%
'	version 8.0 5/14/2004
'	this routine calculates a random set of 45 answers
'	Used for an admin Demo inventory

	session("section2") = ""
	
	randomize
	for c = 1 to 45
		session("section2") = session("section2") & Int((7) * Rnd() + 1 ) ' 1 to 7
	next
	
'	Response.Write("sec2=" & session("section2"))
	
	session("section2OK") = true
	Response.Redirect("section3.asp")
%>
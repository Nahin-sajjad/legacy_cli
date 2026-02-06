<%
'	version 8.0 5/14/2004
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	revised 8/1/2003 - Version 8.0 - foreign language coding added

'	Megan Beyer ASI male/female project 2/18/04
'	There are 2 ASI versions. 
'	One for women to complete and the other for men to complete.

	Response.Buffer = true
	
	if not session("asiAllowed") and not session("oasiAllowed") then Response.Redirect("login_inventory.asp?task=logout")
	if not session("section1OK") then Response.Redirect("info.asp?task=error")
	
	if session("groupCode") = "9750" or session("groupCode") = "9751" then' Megan Beyer ASI male/female project 2/18/04
		userSex = Request.QueryString("userSex")
		if userSex = "" and session("lblVersion") = "13R" then Response.Redirect("info.asp?task=error")' no sex for OASI's (13O)
		else
			Response.Redirect("section2.asp")
	end if
	
	startQnum = ((session("section2index")-1)*5)+1
	for c = startQnum to startQnum + 4
		if Request.Form("q" & c) = "" then ' question not answered
			formData = formData & "0"
			if qNumMissing = "" then qNumMissing = c
			else
				formData = formData & Request.Form("q" & c)
		end if	
	next

	if inStr(formData,"0") > 0 then Response.Redirect("section2_megan.asp?userSex=" & userSex & "&qNumMissing=" & qNumMissing & "&formData=" & formData)
	
	session("section2batch" & session("section2index")) = formData ' set section 2 data
	
	if session("section2index") = 9 then ' inventory completed
		for c = 1 to 9
			session("section2") = session("section2") & session("section2batch" & c )
		next
		
		if len(session("section2")) <> 45 then Response.Redirect("info.asp?task=error")
		
		session("section2OK") = true
		Response.Redirect("section3.asp?userSex=" & userSex)
	end if
	
	session("section2index") = session("section2index") + 1
	Response.Redirect("section2_megan.asp?userSex=" & userSex)
	

%>
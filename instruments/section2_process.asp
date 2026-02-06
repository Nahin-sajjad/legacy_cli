<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->

<%
'	version 8.0 5/14/2004
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	revised 8/1/2003 - Version 8.0 - foreign language coding added

	dim p_uid
	p_uid=""
	if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
		p_uid=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
	else
		Response.Redirect("inventory_iderr.asp")
	end if

	if not session("asiAllowed") and not session("oasiAllowed") and not session("aspAsiAllowed") and not session("aspOasiAllowed") and not session("asi360Allowed") and not session("aspAsi360Allowed") then Response.Redirect("login_inventory.asp?task=logout")
	if not session("section1OK") then Response.Redirect("info.asp?task=error")
	
	'check if no section 3
	dim skipSect3: skipSect3="n"
	if not isNull(session("groupCode")) and isNumeric(session("groupCode")) then
		set rsDBns = Server.CreateObject("ADODB.Recordset")
		SQL = "SELECT infoInfo.skipSect3 FROM log.info INNER JOIN log.infoInfo ON info.logID = infoInfo.logID WHERE info.groupCode=" & session("groupCode")
		rsDBns.Open SQL, logConn,0,1
		if not rsDBns.BOF and not rsDBns.EOF then 'record found
			skipSect3=rsDBns("skipSect3") & ""
			rsDBns.Close
			set rsDBns = Nothing
		end if
	end if
	if skipSect3="y" then skipSect3=true else skipSect3=false
	
	'check if already processed section 2 and 3
	if invTmpInstrumentsTaken() then
		'already processed sections 2 and 3
		call saveTmpInstrumentsData() 'save the session variables
'		response.write ("in sec 2 proc"):response.end 'jwdel
		Response.Redirect("confirm.asp")
	end if
	if invTmpIinstrumentsSect2Taken() then
		'already processed section 2
		call saveTmpInstrumentsData() 'save the session variables
'		if skipSect3 then Response.Redirect("process.asp")
		Response.Redirect("section3.asp")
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

	if inStr(formData,"0") > 0 then
		call saveTmpInstrumentsData() 'save the session variables
		Response.Redirect("section2.asp?qNumMissing=" & qNumMissing & "&formData=" & formData)
	end if
	
	session("section2batch" & session("section2index")) = formData ' set section 2 data
	
	if session("section2index") = 9 then ' inventory completed
		for c = 1 to 9
			session("section2") = session("section2") & session("section2batch" & c )
		next
		
		if len(session("section2")) <> 45 then Response.Redirect("info.asp?task=error")
		
		session("section2OK") = true
		call saveTmpInstrumentsData() 'save the session variables				
'		if skipSect3 then Response.Redirect("process.asp")
		Response.Redirect("section3.asp")
	end if
	
	session("section2index") = session("section2index") + 1
	call saveTmpInstrumentsData() 'save the session variables				
	Response.Redirect("section2.asp")
%>
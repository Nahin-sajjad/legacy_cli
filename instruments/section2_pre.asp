<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->

<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	LinkedIn mode only

	Response.Buffer = true
'	required to display foreign language characters in Unicode format
	CodePage = 65001
	Response.CharSet = "utf-8"

	Dim lnkdinStartingURL, lnkdinLogoutURL
	lnkdinStartingURL = "/instruments/job_seeker_offer.asp"
	lnkdinLogoutURL = "/instruments/login_inventory_linkedin.asp?task=logout&emsg="

	dim p_uid, sql, rsDBL
	p_uid=""
	if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
		p_uid=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
	else
		'*** LinkedIn Update *** 
		if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
			Response.Redirect(lnkdinLogoutURL & "Section1_Process: Invalid credentials") 'error return for LinkedIn
		else
			Response.Redirect("inventory_iderr.asp")
		end if
	end if
	
	'preserve section1OK and section2OK
	sql = "select section1OK, section2OK from userinvtmp where p_id='" & p_uid & "'"
	set rsDBL = Server.CreateObject("ADODB.Recordset")
	rsDBL.Open sql,instConn,1,3
	if not rsDBL.BOF and not rsDBL.EOF then
		session("section1OK") = CBool(rsDBL("section1OK"))
		session("section2OK") = CBool(rsDBL("section2OK"))
		rsDBL.close
	end if
	set rsDBL = nothing
	
	if not session("asiAllowed") and not session("oasiAllowed") and not session("aspAsiAllowed") and not session("aspOasiAllowed") and not session("asi360Allowed") and not session("aspAsi360Allowed") then
		'*** LinkedIn Update *** 
		if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
			Response.Redirect(lnkdinLogoutURL & "Section1_Process: Invalid inventory credentials") 'error return for LinkedIn
		else
			Response.Redirect("login_inventory.asp?task=logout")
		end if
	end if
	session("section2index") = 1
	Response.Redirect("section2.asp")
	
	Response.ExpiresAbsolute = Now() - 1
	Response.Expires = 0
	Response.CacheControl = "no-cache"
%>

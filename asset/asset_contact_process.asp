<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->

<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true

	dim p_uid
	p_uid=""
	if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
		p_uid=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
	else
		Response.Redirect("inventory_iderr.asp")
	end if

	if not session("assetAllowed") and not session("assetTaskAllowed") and not session("assetPosAllowed") then Response.Redirect("../instruments/login_inventory.asp?task=logout")

%>

<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
	personalPrivacy = checkNull(request.form("personalPrivacy"),"t/f")
	if personalPrivacy = "" or isNull(personalPrivacy) then personalPrivacy = checkNull(request.querystring("pp"),"t/f")
	
	session("orderSaved") = personalPrivacy ' use this session var

	USver = true
'	if session("language") <> "" then USver = false

	session("invFirstName") = checkNull(capFirst(Request.Form("firstName")),25)
	session("invLastName") = checkNull(capFirst(Request.Form("lastName")),50)
	session("invTitle") = checkNull(Request.Form("assetTitle"),50)
	session("invAddress") = checkNull(request.form("address"),50)
	session("invAddress2") = checkNull(request.form("address2"),50)
	session("invCity") = checkNull(request.form("city"),30)
	session("invState") = checkNull(parseState(request.form("state")),30)
	session("invZip") = checkNull(request.form("zip"),20)
	session("invCountry") = checkNull(request.form("country"),"int")
	session("invPhone") = checkNull(parsePhoneNum(request.form("phoneNum")),30)
	session("invEmail") = checkNull(request.form("email"),50)
	session("invEmail") = trim(session("invEmail") & "")
	session("invEmailChk") = session("invEmail") 'save when asset_contact changes email
	
	'call saveTmpInstrumentsData() 'save the session variables				
'	++++++++++++++++++++  start form validaton  +++++++++++++++++++++++++++
	eCode = ""
	
	'check if already processed sections 1-6
	dim newbool
	newbool = invTmpAssetsTaken() 'check if finished taking asset
	if newbool = "1" then
		'already processed sections 1-6
		call saveTmpInstrumentsData() 'save the session variables
		Response.Redirect("asset_confirm.asp?pp=" & personalPrivacy)
	else
		'did not process all sections 1-6
		'call saveTmpInstrumentsData() 'save the session variables
		dim urlSect
		urlSect = invTmpAssetsSect() 'get current asset inventory section
		if urlSect = 6 then
			call saveTmpInstrumentsData() 'save the session variables
			Response.Redirect("asset_confirm.asp?pp=" & personalPrivacy)
		elseif urlSect > 0 and urlSect+1 <> section then
			call saveTmpInstrumentsData() 'save the session variables
			Response.Redirect("asset_content.asp?section=" & urlSect+1 & "&pp=" & personalPrivacy & "&rd=1")
		end if
	end if
	
	if notValid(session("invTitle"),4) then
		eCode = eCode & "4"
	end if
	if notValid(session("invEmail"),6) then
		eCode = eCode & "3"
	else
		if not isNull(session("invEmail")) and isNull(parseEmail(session("invEmail"))) then eCode = eCode & "3" end if
	end if
	if notValid(session("invLastName"),2) then eCode = eCode & "2" end if
	if notValid(session("invFirstName"),1) then eCode = eCode & "1" end if

'	++++++++++++++++++++  end validaton  ++++++++++++++++++++++++++++++++++

	if eCode <> "" then
		call saveTmpInstrumentsData() 'save the session variables
		Response.Redirect("asset_contact.asp?eCode=" & eCode & "&pp=" & personalPrivacy)
	end if
	
	dim rd
	rd=""
	if newpid=p_uid then rd="&rd=1"
	call saveTmpInstrumentsData() 'save the session variables
	Response.Redirect("asset_content.asp?section=1" & rd)
%>
<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->
<!--#include virtual='/ssi/dbconn.asp'-->
<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	revised 8/1/2003 - Version 8.0 - foreign language coding added

'	response.write "<br>instrument section1OK=" & session("section1OK") 'jwdel	
	dim p_uid
	p_uid=""
	if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
		p_uid=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
	end if
	if p_uid = "" then
		'do nothing
	else
		dim S1OK
		S1OK = invTmpChkSection1() 'check if section 1 one
		if S1OK = "1" then
			call saveTmpInstrumentsData() 'save the session variables
			response.redirect("section1_process.asp")
		end if
	end if

	Response.Buffer = true
	
'	Set session vars first time at page only if in URL
	if Request.QueryString("language") <> "" then session("language") = Request.QueryString("language")
	if Request.QueryString("lblVersion") <> "" then session("lblVersion") = Request.QueryString("lblVersion") & ""
	if Request.QueryString("groupCode") <> "" then groupCode = Request.QueryString("groupCode")

	if session("lblVersion") = "" then response.redirect("login_inventory.asp?task=logout")

'	response.write "<br>section1OK=" & session("section1OK"):response.end 'jwdel	
	session("section1OK") = false
	session("section2OK") = false
	session("section2") = ""

	if groupCode = "9999" then
		response.redirect("info.asp") ' temp credit card 9999 use disabled
		session("groupCode") = 9999
		session("asiAllowed") = true
		session("oasiAllowed") = true
		session("assetAllowed") = false
		session("assetTaskAllowed") = false
		session("assetPosAllowed") = false
		session("aspAsiAllowed") = true
		session("aspOasiAllowed") = true
		session("resultsAccess") = false
		session("asi360Allowed") = true
		session("aspAsi360Allowed") = true
		session("groupName") = "Personal use"
	end if
	
	if session("groupCode") = "9001" then session("lblVersion") = "13R"' factor analysis project 12/12/01


	session("invAddress") = ""
	session("invAddress2") = ""
	session("invCity") = ""
	session("invState") = ""
	session("invZip") = ""
	session("invCountry") = 840 ' usa
	session("invPhone") = ""
	'session("invEmail") = ""
	session("redirectedInventory") = ""


	if session("focalPerson") <> 1 and session("aspfocalPerson") <> 1 then

			set rsDB = server.CreateObject("ADODB.Recordset")

			sql = "select contact.ID, contact.firstName, contact.lastName, contact.email, userinfo.address, userinfo.address2, userinfo.city, userinfo.state, userinfo.zip, userinfo.country, userinfo.phoneNum FROM instruments.contact INNER JOIN instruments.userinfo ON contact.ID = userinfo.ID where contact.email  = '" & session("invEmail") & "'  order by contact.ID desc"
			
			rsDB.Open sql,instConn,1,3
			if not rsDB.BOF and not rsDB.EOF then
				session("invFirstName") = rsDB("firstName")
				session("invLastName") =  rsDB("lastName")
				session("invAddress") =  rsDB("address")
				session("invAddress2") =  rsDB("address2")
				session("invCity") =  rsDB("city")
				session("invState") =  rsDB("state")
				session("invZip") =  rsDB("zip")
				session("invCountry") =  rsDB("country")
				session("invPhone") =  rsDB("phoneNum")
				session("testID") =  rsDB("ID")

				else

			end if

	end if

	
	if session("language") = "usa" then
		select case session("lblVersion")
			case "13R"
				session("invTitle") = "The L-BL Achieving Styles Individual Inventory (ASI)"
			case "13O"
				session("invTitle") = "The L-BL Achieving Styles Organizational Inventory (OASI)"
			case "13EM","13EF"
				session("invTitle") = "The Achieving Styles 360&deg; Feedback Evaluator Inventory (ASI360E)"
			case "13AR"
				session("invTitle") = "The Aspirational Achieving Styles Individual Inventory (A-ASI)"
			case "13AO"
				session("invTitle") = "The Aspirational Achieving Styles Organizational Inventory (O-ASI)"
			case "13AEM","13AEF"
				session("invTitle") = "The Aspirational Achieving Styles 360A&deg; Feedback Evaluator Inventory (A-ASI360E)"
			case else
				response.redirect("login_inventory.asp?task=logout")
		end select
		
		else
			select case session("lblVersion")
				case "13R"
					session("invTitle") = "<img src='images/" & session("language") & "/instrument_1.gif'>"'The ASI Individual Leadership Inventory"
				case "13O"
					session("invTitle") = "<img src='images/" & session("language") & "/instrument_2.gif'>"'The ASI Organizational Leadership Inventory"
				case "13EM","13EF"
					session("invTitle") = "The L-BL Achieving Styles 360 focus Individual Inventory"
				case "13AR"
					session("invTitle") = "<img src='images/" & session("language") & "/instrument_1.gif'>"'The ASI Individual Leadership Inventory"
				case "13AO"
					session("invTitle") = "<img src='images/" & session("language") & "/instrument_2.gif'>"'The ASI Organizational Leadership Inventory"
				case "13AEM","13AEF"
					session("invTitle") = "The L-BL Achieving Styles A-360 focus Individual Inventory"
				case else
					response.redirect("login_inventory.asp?task=logout")
			end select
	end if ' session("language") = "usa"

	call saveTmpInstrumentsData() 'save the session variables				
	response.redirect("consent_form_privacy_2020.asp")
	
%>
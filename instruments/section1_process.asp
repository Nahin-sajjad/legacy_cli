<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->

<%

'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	revised 8/1/2003 - Version 8.0 - foreign language coding added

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
	sql = "select section1OK, section2OK from instruments.userinvtmp where p_id='" & p_uid & "'"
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
	
	Response.ExpiresAbsolute = Now() - 1
	Response.Expires = 0
	Response.CacheControl = "no-cache"
	
	activeLanguage = "lang_" & session("language")
	select case session("lblVersion")
		case "13EM","13EF"
			iImage = "../images/lbl_360.gif"
		case "13AEM","13AEF"
			iImage = "../images/lbl_A-ASI_360.png"
			section1_process_arText1 = languageGetText(9, "section1_process_21", activeLanguage)	
			section1_process_arText2 = "<b><em><font color='red'>"&languageGetText(9, "section1_process_22", activeLanguage)&"</font></em></b>"
			section1_process_arText3 = languageGetText(9, "section1_process_23", activeLanguage)		
			section1_process_arText4 = "<b><font color='red'>"&languageGetText(9, "section1_process_24", activeLanguage)&"</font></b>."
			section1_process_arText = 	section1_process_arText1&" "&section1_process_arText2&" "&section1_process_arText3&" "&section1_process_arText4
		case "13R"
			iImage = "../images/lbl_asi.gif"
		case "13O"
			iImage = "../images/lbl_oasi.gif"
		case "13AR"
			iImage = "../images/lbl_A-ASI.png"
			section1_process_arText = "<font color='red'>"&languageGetText(9, "section1_process_25", activeLanguage)&" <em>"&languageGetText(9, "section1_process_26", activeLanguage)&"</em> "&languageGetText(9, "section1_process_27", activeLanguage)&". "&languageGetText(9, "section1_process_28", activeLanguage)&" <b>"&languageGetText(9, "section1_process_29", activeLanguage)&"</b>, <b>"&languageGetText(9, "section1_process_30", activeLanguage)&"</b> "&languageGetText(9, "section1_process_31", activeLanguage)&".</font>"
		case "13AO"
			iImage = "../images/lbl_A-OASI.png"
			section1_process_arText = "<font color='red'>"&languageGetText(9, "section1_process_32", activeLanguage)&" <em>"&languageGetText(9, "section1_process_26", activeLanguage)&"</em> "&languageGetText(9, "section1_process_33", activeLanguage)&". "&languageGetText(9, "section1_process_28", activeLanguage)&" <b>"&languageGetText(9, "section1_process_29", activeLanguage)&"</b>, "&languageGetText(9, "section1_process_30", activeLanguage)&" "&languageGetText(9, "section1_process_31", activeLanguage)&".</font>"
		case else
			'*** LinkedIn Update ***
			if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
				Response.Redirect(lnkdinLogoutURL & "Section1_Process: Invalid label version") 'error return for LinkedIn
			else
				Response.Redirect("login_inventory.asp?task=logout")
			end if
	end select
	
	showLanguages = true ' for ssi/banner.asp

	passLevel = "inventory" 'used to display which items in navigation banner

%>

	<!--#include virtual='/ssi/dbconn.asp'-->

	<!--#include virtual='/ssi/language.asp'-->

	<!--#include virtual='/ssi/functions_formatting.asp'-->

	<!--#include virtual='/ssi/functions_extras.asp'-->

<%
	totalQ = "forty-five"' factor analysis code
	if session("groupCode") = "9001" then totalQ = "fifty"
	
	if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
		'LinkedIn values
		userSex = checkNull(0,"int")' Megan Beyer ASI male/female project 2/18/04
	else
		userSex = checkNull(request.form("userSex"),"int")' Megan Beyer ASI male/female project 2/18/04
	end if
	
'	showLanguages = true ' for ssi/banner.asp
	imgOpen = "<img src='images/" & session("language")
	imgClose = ".gif' border='0'>"
		
'	+++++	Used in i/info_group.asp, i/section1_process.asp
	function get360userStatus(subGroupCode) ' -1=error, 0=no ASI, 1=ASI on file
		get360userStatus = -1 ' default bad group code error
		if isNull(subGroupCode) or subGroupCode = "" then exit function
		
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		get360userStatus = 0
	'	rsDBfunction.open "SELECT COUNT(contact.ID) AS recordsInGroup FROM contact WHERE activeRecord=true AND groupCode=" & subGroupCode, instConn,0,1
		rsDBfunction.open "SELECT COUNT(contact.ID) AS recordsInGroup FROM instruments.contact WHERE activeRecord=1 AND lblVersion='13R' AND groupCode=" & subGroupCode, instConn,0,1
		if not rsDBfunction.eof then get360userStatus = rsDBfunction("recordsInGroup")
		rsDBfunction.close
		if get360userStatus = "" or isNull(get360userStatus) then get360userStatus = 0		
		set rsDBfunction = nothing
	end function

	function getAsp360userStatus(subGroupCode) ' -1=error, 0=no ASI, 1=ASI on file
		getAsp360userStatus = -1 ' default bad group code error
		if isNull(subGroupCode) or subGroupCode = "" then exit function
		
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")		
		getAsp360userStatus = 0
	'	rsDBfunction.open "SELECT COUNT(contact.ID) AS recordsInGroup FROM contact WHERE activeRecord=true AND groupCode=" & subGroupCode, instConn,0,1
		rsDBfunction.open "SELECT COUNT(contact.ID) AS recordsInGroup FROM instruments.contact WHERE activeRecord=1 AND lblVersion='13AR' AND groupCode=" & subGroupCode, instConn,0,1
		if not rsDBfunction.eof then getAsp360userStatus = rsDBfunction("recordsInGroup")
		rsDBfunction.close
		if getAsp360userStatus = "" or isNull(getAsp360userStatus) then getAsp360userStatus = 0		
		set rsDBfunction = nothing
	end function
	
	formSubmit = "images/button_begin2.gif"
	formSubmitHover = "images/button_begin2_hover.gif"
	
	textCount = 34
	dim section1_process()
	redim section1_process(textCount)
	if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
		'*** LinkedIn values for this page goes here ***
		section1_process(1) = languageGetText(9, "section1_process_01", activeLanguage)
		section1_process(2) = languageGetText(9, "section1_process_34", activeLanguage)
		section1_process(3) = ""
'		section1_process(3) = "For each question, fill in the bubble that best describes how well the statement describes your organization."
'		section1_process(4) = "There are " & totalQ & " questions, split into groups of five, in this inventory. When you finish each group of questions, click the 'Next 5 Questions' button."
		section1_process(4) = languageGetText(9, "section1_process_04", activeLanguage)
		section1_process(5) = languageGetText(9, "section1_process_05", activeLanguage)

		section1_process(6) = languageGetText(9, "section1_process_06", activeLanguage)
		section1_process(7) = languageGetText(9, "section1_process_07", activeLanguage)
		section1_process(8) = languageGetText(9, "section1_process_08", activeLanguage)
		section1_process(9) = languageGetText(9, "section1_process_09", activeLanguage)
		section1_process(10) = languageGetText(9, "section1_process_10", activeLanguage)
		section1_process(11) = languageGetText(9, "section1_process_11", activeLanguage)
		section1_process(12) = languageGetText(9, "section1_process_12", activeLanguage)
		section1_process(13) = languageGetText(9, "section1_process_13", activeLanguage)
		section1_process(14) = languageGetText(9, "section1_process_14", activeLanguage)
		section1_process(15) = languageGetText(9, "section1_process_15", activeLanguage)
		section1_process(34) = languageGetText(9, "section1_process_34", activeLanguage)
	else
		'*** Non-LinkedIn Text for this page goes here ***
		section1_process(1) = languageGetText(9, "section1_process_01", activeLanguage)
		section1_process(2) = languageGetText(9, "section1_process_02", activeLanguage)
		section1_process(3) = ""
'		section1_process(3) = "For each question, fill in the bubble that best describes how well the statement describes your organization."
'		section1_process(4) = "There are " & totalQ & " questions, split into groups of five, in this inventory. When you finish each group of questions, click the 'Next 5 Questions' button."
		section1_process(4) = languageGetText(9, "section1_process_04", activeLanguage)
		section1_process(5) = languageGetText(9, "section1_process_05", activeLanguage)

		section1_process(6) = languageGetText(9, "section1_process_06", activeLanguage)
		section1_process(7) = languageGetText(9, "section1_process_07", activeLanguage)
		section1_process(8) = languageGetText(9, "section1_process_08", activeLanguage)
		section1_process(9) = languageGetText(9, "section1_process_09", activeLanguage)
		section1_process(10) = languageGetText(9, "section1_process_10", activeLanguage)
		section1_process(11) = languageGetText(9, "section1_process_11", activeLanguage)
		section1_process(12) = languageGetText(9, "section1_process_12", activeLanguage)
		section1_process(13) = languageGetText(9, "section1_process_13", activeLanguage)
		section1_process(14) = languageGetText(9, "section1_process_14", activeLanguage)
		section1_process(15) = languageGetText(9, "section1_process_15", activeLanguage)
	end if
'	Is this group a 360 feedback group?
	if session("groupTypeID") = 2 then ' 360 feedback group
'		Is there a focal ASI in the group already?
		if session("asplogin")=true then
			focusGroupType = get360userStatus(session("groupCode")) ' -1=error, 0=no ASI, 1=ASI on file
		else
			focusGroupType = getAsp360userStatus(session("groupCode")) ' -1=error, 0=no ASI, 1=ASI on file
		end if

		if (session("lblVersion") = "13EF") OR (session("lblVersion") = "13EM") then section1_process(2) = languageGetText(9, "section1_process_19a", activeLanguage)
		if (session("lblVersion") = "13AEF") OR (session("lblVersion") = "13AEM") then section1_process(2) = languageGetText(9, "section1_process_19b", activeLanguage)

		if CInt(focusGroupType) > 0 then ' Yes, there are records, this is a 360 evaluator inventory, adjust the text.
			if CBool(session("asplogin"))=true then
				section1_process(3) = ""
			else
				section1_process(3) = languageGetText(9, "section1_process_20", activeLanguage)
			end if
		end if
	end if
%>

<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<!DOCTYPE html>
<html lang="en">
<head>
<!--#include virtual='/ssi/responsive/head.asp'-->
<title>ASI inventory - Prepare for section 2</title>

<script language="JavaScript">
<!--
   function preventBack(){window.history.forward();}
    setTimeout("preventBack()", 0);
    window.onunload=function(){null};

	var button_begin2 = new Image(); button_begin2.src = "<%=formSubmit%>";
	var button_begin2_hover = new Image(); button_begin2_hover.src = "<%=formSubmitHover%>";

	function send() {
		$(".se-pre-con").fadeIn("fast");	
		var ele=document.getElementById('divSubBtn');
		if (ele) { ele.style.display="none"; }
		ele=document.getElementById('divSubBtn2');
		if (ele) { ele.style.display="none"; }
//		document.body.style.cursor = 'wait';
		<%if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then%>
		<% 'LinkedIn values
		%>
			location.href = "section2_pre.asp";
		<%else%>
			//	location.href = "section2.asp?userSex=<%=userSex%>";
			location.href = "section2.asp";
		<%end if%>
	}
//-->
</script>

<!-- Custom styles for this template -->
<link href="/css/jumbotron-narrow.css" rel="stylesheet">
</head>

<body>
<% showBsBanner = "1" %>
<!--#include virtual='/ssi/responsive/banner.asp'-->
<div class="container">
<!--#include virtual='/ssi/responsive/banner-image.asp'-->
	<div class="row">
    	<div class="col-md-12">
<%
	if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
		'LinkedIn values
		if session("section2index") > 0 then
			session("redirectedInventory")=1
			call saveTmpInstrumentsData() 'save the session variables
			Response.Redirect("section2.asp")
		end if
		
		session("section2OK") = false
		session("section2") = ""
		session("section2index") = 0
		for c = 1 to 9
			session("section2batch" & c) = ""
		next

		session("fromSection1")=1
		if not invTmpInstrumentsTaken() then
			call saveTmpInstrumentsData() 'save the session variables
		else
			ecode=7 'already took inventory
			call saveTmpInstrumentsData() 'save the session variables
			'*** LinkedIn Update *** 
			response.redirect("process.asp") 'inventory completed - wrapup updates
		end if
	end if

	'	check for use of the 'back' button
	if session("section1OK") and session("instLinkedinEmail") = "" and session("instLinkedinLName") = "" then ' back button pressed
		'Non-LinkedIn values
		if session("section2index") > 0 then
			session("redirectedInventory")=1
			call saveTmpInstrumentsData() 'save the session variables

			Response.Redirect("section2.asp")
		end if
		session("section2OK") = false
		session("section2") = ""
		session("section2index") = 0
		for c = 1 to 9
			session("section2batch" & c) = ""
		next

		session("fromSection1")=1
		if not invTmpInstrumentsTaken() then
			call saveTmpInstrumentsData() 'save the session variables
		else
			ecode=7 'already took inventory
			call saveTmpInstrumentsData() 'save the session variables
			Response.Redirect("confirm.asp")
		end if
	end if 'end of: if section1OK
%>
<!--			<p align="center" class='fontHeading'><%=section1_process(1)%><br><%=Session("invTitle")%></p>-->
<!--	<p><img src="<%=iImage%>" border="0" width="160" height="110" hspace="6" vspace="2" align="right"><%=section1_process(7)%></p>-->
<!--  <p><%=section1_process(9)%></p>-->
<!--	<div id='divSubBtn'><p align="center"><a href="javascript:send();"><%=section1_process(6)%></a><br><noscript><br><input type='submit' value='Begin section 2' name='noJSsubmit'></noscript></p></div>-->
<!--			<div id='divSubBtn'><p align='center'><input type='button' value='<%=section1_process(6)%>' onClick="send();" class='btn btn-primary'></p></div>-->
<%

If Request.ServerVariables("REQUEST_METHOD") = "POST" Then
'	else 'for if section1OK
		if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
			'*** LinkedIn values ***
			personalPrivacy = checkNull((session("instLinkedinPersonalPrivacy")&""),"t/f")
		else
			'*** Non-LinkedIn values ***
			personalPrivacy = session("savePersonalPrivacy")
'			personalPrivacy = checkNull(request.form("personalPrivacy"),"t/f")
			if session("orderSaved") = "" then session("orderSaved") = personalPrivacy ' use this session var
			if isNull(userSex) or userSex = "" then userSex = checkNull(userSex,"int")
			
	'		if session("groupTypeID") = 2 and session("focalPerson") <> 1 then
			if session("focalPerson") <> 1 and session("aspfocalPerson") <> 1  then 'not focal person, so name is required
				session("invFirstName") = checkNull(request.form("firstName"),50)
'				if session("invFirstName")&"" = "" then session("invFirstName") = checkNull(capFirst(request.form("firstName")),50)

				session("invLastName") = checkNull(request.form("lastName"),50)
'				if session("invLastName")&"" = "" then session("invLastName") = checkNull(capFirst(request.form("lastName")),50)
			else
				session("invFirstName") = checkNull(request.form("firstName"),50)
'				if session("invFirstName")&"" = "" then session("invFirstName") = checkNull(capFirst(request.form("firstName")),50)

				session("invLastName") = checkNull(request.form("lastName"),50)
'				if session("invLastName")&"" = "" then session("invLastName") = checkNull(capFirst(request.form("lastName")),50)
			end if
			session("invAddress") = checkNull(request.form("address"),50)
'			if session("invAddress")&"" = "" then session("invAddress") = checkNull(request.form("address"),50)

			session("invAddress2") = checkNull(request.form("address2"),50)
'			if session("invAddress2")&"" = "" then session("invAddress2") = checkNull(request.form("address2"),50)

			session("invCity") = checkNull(request.form("city"),30)
'			if session("invCity")&"" = "" then session("invCity") = checkNull(capFirst(request.form("city")),30)

			session("invState") = checkNull(parseState(request.form("state")),30)
'			if session("invState")&"" = "" then session("invState") = checkNull(parseState(request.form("state")),30)

			session("invZip") = checkNull(request.form("zip"),20)
'			if session("invZip")&"" = "" then session("invZip") = checkNull(request.form("zip"),20)

			session("invCountry") = checkNull(request.form("country"),"int")
'			if checkNull(session("invCountry"),"int")<=0 then session("invCountry") = checkNull(request.form("country"),"int")

			session("invPhone") = checkNull(parsePhoneNum(request.form("phoneNum")),30)
'			if session("invPhone")&"" = "" then session("invPhone") = checkNull(parsePhoneNum(request.form("phoneNum")),30)

			if session("invEmail")&"" = "" then session("invEmail") = checkNull(request.form("email"),50)
			session("invEmail") = trim(session("invEmail") & "")
			if session("invEmailChk")&"" = "" then session("invEmailChk") = session("invEmail") 'save when section 1 changes email

			if isNull(checkNull(session("relToFocalPerson1"),"int")) or checkNull(session("relToFocalPerson1"),"int") = 0 then session("relToFocalPerson1") = checkNull(request.form("relToFocalPerson1"),"int")
			if isNull(checkNull(session("relToFocalPerson2"),"int")) or checkNull(session("relToFocalPerson2"),"int") = 0 then session("relToFocalPerson2") = checkNull(request.form("relToFocalPerson2"),"int")
			if isNull(checkNull(session("relToFocalPerson3"),"int")) or checkNull(session("relToFocalPerson3"),"int") = 0 then session("relToFocalPerson3") = checkNull(request.form("relToFocalPerson3"),"int")
			if isNull(checkNull(session("relToFocalPerson4"),"int")) or checkNull(session("relToFocalPerson4"),"int") = 0 then session("relToFocalPerson4") = checkNull(request.form("relToFocalPerson4"),"int")
			if isNull(checkNull(session("relToFocalPerson5"),"int")) or checkNull(session("relToFocalPerson5"),"int") = 0 then session("relToFocalPerson5") = checkNull(request.form("relToFocalPerson5"),"int")
			session("fromSection1")=1
		end if
end if		
		if not invTmpInstrumentsTaken() then
			call saveTmpInstrumentsData() 'save the session variables
		else
			'inventory has already been taken - both section 2 and section 3 completed
'			Response.Redirect("section1.asp?eCode=7&userSex=" & userSex & "&pp=" & personalPrivacy)
			ecode=7 'already took inventory
			call saveTmpInstrumentsData() 'save the session variables
			'*** LinkedIn Update *** 
			if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
				'Response.Write("Section1_Process - Inventory already completed"): response.end
				'Response.Redirect(lnkdinLogoutURL & "&qmsg=Inventory already completed") 'error return for LinkedIn
				response.redirect("process.asp") 'inventory completed - wrapup updates
			else
				Response.Redirect("confirm.asp")
			end if
		end if


	'	validate fields
		if len(session("invFirstName")) < 1 or isNull(session("invFirstName")) then' first name
			call saveTmpInstrumentsData() 'save the session variables
'	response.write "<br>to section1-1.asp":response.end
			Response.Redirect("section1.asp?eCode=1&userSex=" & userSex & "&pp=" & personalPrivacy)
		end if
		if (inStr(session("invFirstName"),"#"))  then' first name
			call saveTmpInstrumentsData() 'save the session variables
'	response.write "<br>to section1-1.asp":response.end
			Response.Redirect("section1.asp?eCode=32&userSex=" & userSex & "&pp=" & personalPrivacy)
			response.end
		end if

		if len(session("invLastName")) < 2 or isNull(session("invLastName")) then' last name
			call saveTmpInstrumentsData() 'save the session variables
'	response.write "<br>to section1-2.asp":response.end
			Response.Redirect("section1.asp?eCode=2&userSex=" & userSex & "&pp=" & personalPrivacy)
		end if
		if (inStr(session("invLastName"),"#"))  then' last name
			call saveTmpInstrumentsData() 'save the session variables
'	response.write "<br>to section1-1.asp":response.end
			Response.Redirect("section1.asp?eCode=33&userSex=" & userSex & "&pp=" & personalPrivacy)
		end if

		if not validateEmail(session("invEmail")&"") then' email
			call saveTmpInstrumentsData() 'save the session variables
'	response.write "<br>to section1-3.asp":response.end
			Response.Redirect("section1.asp?eCode=3&userSex=" & userSex & "&pp=" & personalPrivacy)
		end if

		if len(session("invCountry")) < 2 or isNull(session("invCountry")) then' country
			call saveTmpInstrumentsData() 'save the session variables
'	response.write "<br>to section1-4.asp":response.end
			Response.Redirect ("section1.asp?eCode=6&userSex=" & userSex & "&pp=" & personalPrivacy)
		end if		
		
		if (session("groupCode")&"" = "9750" or session("groupCode") = "9751") and session("lblVersion") = "13R" then' Megan Beyer ASI male/female project 2/18/04
			if isNull(userSex) or userSex = "" then ' Megan Beyer ASI male/female project 2/18/04
				call saveTmpInstrumentsData() 'save the session variables
'	response.write "<br>to section1-5.asp":response.end
				Response.Redirect("section1.asp?eCode=4&pp=" & personalPrivacy)
			end if
		end if
		
'response.write "<br>debugging: " & session("relToFocalPerson1") & ", " & session("relToFocalPerson2") & ", " & session("relToFocalPerson3"):response.end	
		'if session("focalPerson")=0 then
		if session("groupTypeID") = 2 and session("focalPerson") <> 1 and session("aspfocalPerson") <> 1 then '360 only and not focal person
			for i=1 to 5
				if isNull(session("relToFocalPerson" & i)) or (session("relToFocalPerson" & i) <> 2 and session("relToFocalPerson" & i) <> 1) then
					call saveTmpInstrumentsData() 'save the session variables
'	response.write "<br>to section1-6.asp":response.end
					Response.Redirect("section1.asp?eCode=5&userSex=" & userSex & "&pp=" & personalPrivacy)
				end if
			next
		end if

		session("section1OK") = true
		session("section2index") = 0
		session("fromSection1")=1

		if not invTmpInstrumentsTaken() then
			call saveTmpInstrumentsData() 'save the session variables
		else
			ecode=7 'already took inventory
			call saveTmpInstrumentsData() 'save the session variables
			'Response.Redirect("section1.asp?eCode=7&userSex=" & userSex & "&pp=" & personalPrivacy & "&p_uid=" & p_uid)
		'*** LinkedIn Update *** 
			if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
				'response.write("section1_process - inventory completed"): response.end
				'Response.Redirect(lnkdinLogoutURL & "&qmsg=Section1_Process: Inventory already completed") 'error return for LinkedIn
				response.redirect("process.asp") 'inventory completed - wrapup updates
			else
				Response.Redirect("confirm.asp")
			end if
		end if
%>

<%
		if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
			else
%>

				<h3 align="center">

				<%	select case session("lblVersion")
						case "13R"
							Response.Write(section1_process(10))
'							section1_process(2) = languageGetText(9, "section1_process_02", activeLanguage)
						case "13AR"
							Response.Write(section1_process(11))
						case "13O"
							Response.Write(section1_process(12))
						case "13AO"
							Response.Write(section1_process(13))
						case "13EM"
							Response.Write(section1_process(14))
						case "13EF"
							Response.Write(section1_process(14))
						case "13AEM"
							Response.Write(section1_process(15))
						case "13AEF"
							Response.Write(section1_process(15))
						case "13A"
							Response.Write(section1_process(16))
						case "13PA"
							Response.Write(section1_process(17))
						case "13TA"
							Response.Write(section1_process(18))
						case else 'foreign language text still needs to be updated for other Assessments -MC 2015-9-23
							Response.Write(section1_process(10)) 
					end select
		end if
%>

				
</h3>
		</div>
	</div>
    <div class="row">
	<%
	if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
		else
		%>               
        <div class="col-md-3 text-left">
	        <img src="<%=iImage%>" border="0" width="160" height="110" class="img-responsive">
        </div>
     <% end if %>
     	<%
	if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
		%>
        <div class="col-md-12">
        <%
		else
		%>           
    	<div class="col-md-9" style='border-left: 1px solid #ccc;border-bottom: 1px solid #ccc;'>
        <% end if %>
        		
                <p><%=section1_process(2)%></p>
	<%
	if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
		else
		%>           
				<p><%=section1_process_arText%></p>
				<p><%=section1_process(3)%></p>
				<p><%=section1_process(4)%></p>
				<p><%=section1_process(5)%></p>
<!--		<p><font color='#990000'><%=section1_process(7)%></font><br>&nbsp;<br><%=section1_process(8)%></p>-->
	<%
	end if
	%>
		</div>
    </div>
    <div class="row">
		<div class="col-md-9 col-md-offset-3" style="padding-top:10px;">
        <input type='button' value='<%=section1_process(6)%>' onClick="send();" class='btn btn-primary pull-right'>
		</div>
	</div>

<%'end if	' session("section1OK")	%>

</div>
<!--#include virtual='/ssi/responsive/footer.asp'-->
</body>
</html>
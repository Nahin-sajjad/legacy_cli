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

	dim p_uid
	p_uid=""
	if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
		p_uid=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
	else
		Response.Redirect("inventory_iderr.asp")
	end if

	if not session("asiAllowed") and not session("oasiAllowed") and not session("aspAsiAllowed") and not session("aspOasiAllowed") and not session("asi360Allowed") and not session("aspAsi360Allowed") then Response.Redirect("login_inventory1.asp?task=logout")
	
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
			Response.Redirect("login_inventory1.asp?task=logout")
	end select
	
	showLanguages = true ' for ssi/banner.asp

%>

	<!--#include virtual='/ssi/dbconn.asp'-->

	<!--#include virtual='/ssi/functions_formatting.asp'-->

	<!--#include virtual='/ssi/functions_extras.asp'-->

<%
	totalQ = "forty-five"' factor analysis code
	if session("groupCode") = "9001" then totalQ = "fifty"
	
	userSex = checkNull(request.form("userSex"),"int")' Megan Beyer ASI male/female project 2/18/04
	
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
		rsDBfunction.open "SELECT COUNT(contact.ID) AS recordsInGroup FROM contact WHERE activeRecord=true AND lblVersion='13R' AND groupCode=" & subGroupCode, instConn,0,1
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
		rsDBfunction.open "SELECT COUNT(contact.ID) AS recordsInGroup FROM contact WHERE activeRecord=true AND lblVersion='13AR' AND groupCode=" & subGroupCode, instConn,0,1
		if not rsDBfunction.eof then getAsp360userStatus = rsDBfunction("recordsInGroup")
		rsDBfunction.close
		if getAsp360userStatus = "" or isNull(getAsp360userStatus) then getAsp360userStatus = 0		
		set rsDBfunction = nothing
	end function
	
	formSubmit = "images/button_begin2.gif"
	formSubmitHover = "images/button_begin2_hover.gif"
	
	textCount = 15
	dim section1_process()
	redim section1_process(textCount)
		section1_process(1) = languageGetText(9, "section1_process_01", activeLanguage)
		section1_process(2) = languageGetText(9, "section1_process_02", activeLanguage)
		section1_process(3) = ""
'		section1_process(3) = "For each question, fill in the bubble that best describes how well the statement describes your organization."
'		section1_process(4) = "There are " & totalQ & " questions, split into groups of five, in this inventory. When you finish each group of questions, click the 'Next 5 Questions' button."
		section1_process(4) = languageGetText(9, "section1_process_04", activeLanguage)
		section1_process(5) = languageGetText(9, "section1_process_05", activeLanguage)

		section1_process(6) = "<img src='images/button_begin2.gif' border='0' alt='"&section1_process(6)&"' width='131' height='28' name='submit_begin2'>"
		section1_process(7) = languageGetText(9, "section1_process_07", activeLanguage)
		section1_process(8) = languageGetText(9, "section1_process_08", activeLanguage)
		section1_process(9) = languageGetText(9, "section1_process_09", activeLanguage)
		section1_process(10) = Session("invTitle")
		section1_process(11) = Session("invTitle")
		section1_process(12) = Session("invTitle")
		section1_process(13) = Session("invTitle")
		section1_process(14) = Session("invTitle")
		section1_process(15) = Session("invTitle")
			
'	Is this group a 360 feedback group?
	if session("groupTypeID") = 2 then ' 360 feedback group
'		Is there a focal ASI in the group already?
		if session("asplogin")=true then
			focusGroupType = get360userStatus(session("groupCode")) ' -1=error, 0=no ASI, 1=ASI on file
		else
			focusGroupType = getAsp360userStatus(session("groupCode")) ' -1=error, 0=no ASI, 1=ASI on file
		end if
		if focusGroupType > 0 then ' Yes, there are records, this is a 360 evaluator inventory, adjust the text.
			section1_process(2) = languageGetText(9, "section1_process_19", activeLanguage)
			if session("asplogin")=true then
				section1_process(3) = ""
			else
				section1_process(3) = languageGetText(9, "section1_process_20", activeLanguage)
			end if
		end if
	end if
%>

<html>
<head>
<title>ASI inventory - Prepare for section 2</title>

<script language="JavaScript">
<!--
   function preventBack(){window.history.forward();}
    setTimeout("preventBack()", 0);
    window.onunload=function(){null};

	var button_begin2 = new Image(); button_begin2.src = "<%=formSubmit%>";
	var button_begin2_hover = new Image(); button_begin2_hover.src = "<%=formSubmitHover%>";

	function send() {
		var ele=document.getElementById('divSubBtn');
		if (ele) { ele.style.display="none"; }
		ele=document.getElementById('divSubBtn2');
		if (ele) { ele.style.display="none"; }
		document.body.style.cursor = 'wait';
		location.href = "section2_1.asp?userSex=<%=userSex%>"
		}
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body>

<!--#include virtual='/ssi/banner.asp'-->

<%
'	check for use of the 'back' button
	if session("section1OK") then ' back button pressed

		if session("section2index") > 0 then
			session("redirectedInventory")=1
			call saveTmpInstrumentsData() 'save the session variables
'			Response.Redirect("section2_1.asp")
		end if
		session("section2OK") = false
		session("section2") = ""
		session("section2index") = 1
		for c = 1 to 9
			session("section2batch" & c) = ""
		next

		session("fromSection1")=1
		if not invTmpInstrumentsTaken() then
			call saveTmpInstrumentsData() 'save the session variables
		else
			ecode=7 'already took inventory
			call saveTmpInstrumentsData() 'save the session variables
			Response.Redirect("confirm1.asp")
		end if

%>

		<table class='fontMed' align="center" border="0" cellPadding="0" cellSpacing="0" width="680">
		  <tr>
		    <td valign="top">
		  		<p align="center" class='fontHeading'><%=section1_process(1)%><br><%=Session("invTitle")%></p>
<!--		  		<p><img src="<%=iImage%>" border="0" width="160" height="110" hspace="6" vspace="2" align="right"><%=section1_process(7)%></p>-->
<!--		  		<p><%=section1_process(9)%></p>-->
		  		<div id='divSubBtn'><p align="center"><a href="javascript:send();"><%=section1_process(6)%></a><br><noscript><br><input type='submit' value='Begin section 2' name='noJSsubmit'></noscript></p></div></td>
		  </tr>
		</table>
<%
	else
		personalPrivacy = checkNull(request.form("personalPrivacy"),"t/f")
		session("orderSaved") = personalPrivacy ' use this session var
		
'		if session("groupTypeID") = 2 and session("focalPerson") <> 1 then
		if session("focalPerson") <> 1 and session("aspfocalPerson") <> 1  then 'not focal person, so name is required
			session("invFirstName") = checkNull(capFirst(request.form("firstName")),50)
			session("invLastName") = checkNull(capFirst(request.form("lastName")),50)
		else
			if session("invFirstName") = "" then session("invFirstName") = checkNull(capFirst(request.form("firstName")),50)
			if session("invLastName") = "" then session("invLastName") = checkNull(capFirst(request.form("lastName")),50)
		end if
		session("invAddress") = checkNull(request.form("address"),50)
		session("invAddress2") = checkNull(request.form("address2"),50)
		session("invCity") = checkNull(capFirst(request.form("city")),30)
		session("invState") = checkNull(parseState(request.form("state")),30)
		session("invZip") = checkNull(request.form("zip"),20)
		session("invCountry") = checkNull(request.form("country"),"int")
		session("invPhone") = checkNull(parsePhoneNum(request.form("phoneNum")),30)
		session("invEmail") = checkNull(request.form("email"),50)
		session("invEmail") = trim(session("invEmail") & "")
		session("invEmailChk") = session("invEmail") 'save when section 1 changes email
		
		session("relToFocalPerson1") = checkNull(request.form("relToFocalPerson1"),"int")
		session("relToFocalPerson2") = checkNull(request.form("relToFocalPerson2"),"int")
		session("relToFocalPerson3") = checkNull(request.form("relToFocalPerson3"),"int")
		session("relToFocalPerson4") = checkNull(request.form("relToFocalPerson4"),"int")
		session("relToFocalPerson5") = checkNull(request.form("relToFocalPerson5"),"int")
		session("fromSection1")=1
		if not invTmpInstrumentsTaken() then
			call saveTmpInstrumentsData() 'save the session variables
		else
			'inventory has already been taken - both section 2 and section 3 completed
'			Response.Redirect("section1.asp?eCode=7&userSex=" & userSex & "&pp=" & personalPrivacy)
			ecode=7 'already took inventory
			call saveTmpInstrumentsData() 'save the session variables
			Response.Redirect("confirm1.asp")
		end if
		
	'	validate fields
		if len(session("invFirstName")) < 1 or isNull(session("invFirstName")) then' first name
			call saveTmpInstrumentsData() 'save the session variables
			Response.Redirect("section1_1.asp?eCode=1&userSex=" & userSex & "&pp=" & personalPrivacy)
		end if

		if len(session("invLastName")) < 2 or isNull(session("invLastName")) then' last name
			call saveTmpInstrumentsData() 'save the session variables
			Response.Redirect("section1_1.asp?eCode=2&userSex=" & userSex & "&pp=" & personalPrivacy)
		end if

		if not validateEmail(session("invEmail")) then' email
			call saveTmpInstrumentsData() 'save the session variables
			Response.Redirect("section1_1.asp?eCode=3&userSex=" & userSex & "&pp=" & personalPrivacy)
		end if

		if len(session("invCountry")) < 2 or isNull(session("invCountry")) then' country
			call saveTmpInstrumentsData() 'save the session variables
			Response.Redirect ("section1_1.asp?eCode=6&userSex=" & userSex & "&pp=" & personalPrivacy)
		end if		
		
		if (session("groupCode") = "9750" or session("groupCode") = "9751") and session("lblVersion") = "13R" then' Megan Beyer ASI male/female project 2/18/04
			if isNull(userSex) or userSex = "" then ' Megan Beyer ASI male/female project 2/18/04
				call saveTmpInstrumentsData() 'save the session variables
				Response.Redirect("section1_1.asp?eCode=4&pp=" & personalPrivacy)
			end if
		end if
		
		'if session("focalPerson")=0 then
		if session("groupTypeID") = 2 and session("focalPerson") <> 1 and session("aspfocalPerson") <> 1 then '360 only and not focal person
			for i=1 to 5
				if isNull(session("relToFocalPerson" & i)) or (session("relToFocalPerson" & i) <> 2 and session("relToFocalPerson" & i) <> 1) then
					call saveTmpInstrumentsData() 'save the session variables
					Response.Redirect("section1_1.asp?eCode=5&userSex=" & userSex & "&pp=" & personalPrivacy)
				end if
			next
		end if

		session("section1OK") = true
		session("section2index") = 1
		session("fromSection1")=1

		if not invTmpInstrumentsTaken() then
			call saveTmpInstrumentsData() 'save the session variables
		else
			ecode=7 'already took inventory
			call saveTmpInstrumentsData() 'save the session variables
			'Response.Redirect("section1.asp?eCode=7&userSex=" & userSex & "&pp=" & personalPrivacy & "&p_uid=" & p_uid)
			Response.Redirect("confirm1.asp")
		end if
%>
		<table align="center" border="0" cellPadding="0" cellSpacing="0" width="680">
		  <tr>
			<td valign="top" class='fontMed'>
				<p align="center" class='fontHeading'>

				<%=section1_process(1)%><br>
                <%	select case session("lblVersion")
						case "13R"
							Response.Write(section1_process(10))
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
%>				
				
				
</p>
				<p><img src="<%=iImage%>" border="0" width="160" height="110" hspace="6" vspace="2" align="right"><%=section1_process(2)%></p>
				<p><%=section1_process_arText%></p>
				<p><%=section1_process(3)%></p>
				<p><%=section1_process(4)%></p>
				<p><%=section1_process(5)%></p>
<!--				<p><font color='#990000'><%=section1_process(7)%></font><br>&nbsp;<br><%=section1_process(8)%></p>-->
			</td>
		  </tr>
		</table>

		<div id='divSubBtn2'><p align="center"><a href="javaScript:send();" onMouseOver="submit_begin2.src=button_begin2_hover.src" onMouseOut="submit_begin2.src=button_begin2.src"><%=section1_process(6)%></a><br><noscript><br><input type='submit' value='Begin section 2' name='noJSsubmit'></noscript></p></div>

<%	end if	' session("section1OK")	%>

<hr align="center" style="width:680px;">
<!--<p align="center"><img src="images/pencil.gif" width="270" height="20"></p>-->
<img src='../images/spacer.gif' width='10' height='200'>

</body>
</html>
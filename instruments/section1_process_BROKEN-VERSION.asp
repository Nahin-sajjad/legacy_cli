<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	revised 8/1/2003 - Version 8.0 - foreign language coding added

	Response.Buffer = true
	
	if not session("asiAllowed") and not session("oasiAllowed") then Response.Redirect("login_inventory.asp?task=logout")
	
	Response.ExpiresAbsolute = Now() - 1
	Response.Expires = 0
	Response.CacheControl = "no-cache"
	
	select case session("lblVersion")
		case "13EM","13EF"
			iImage = "../images/lbl_360.gif"
		case "13R"
			iImage = "../images/lbl_asi.gif"
		case "13O"
			iImage = "../images/lbl_oasi.gif"
		case else
			Response.Redirect("login_inventory.asp?task=logout")
	end select
	
	showLanguages = true ' for ssi/banner.asp

%>

	<!--#include virtual='/ssi/dbconn.asp'-->

	<!--#include virtual='/ssi/functions_formatting.asp'-->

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
	
	formSubmit = "images/button_begin2.gif"
	formSubmitHover = "images/button_begin2_hover.gif"
	
	textCount = 9
	dim section1_process()
	redim section1_process(textCount)
	if session("language") = "usa" then
		section1_process(1) = "Section 2"
		section1_process(2) = "Please respond to the following statements about your leadership styles. There are no 'right' or 'wrong' answers; nor are there any trick items. Please select the answer that comes immediately to mind."
		section1_process(3) = "For each question, fill in the bubble that best describes how well the statement describes your behavior."
'		section1_process(4) = "There are " & totalQ & " questions, split into groups of five, in this inventory. When you finish each group of questions, click the 'Next 5 Questions' button."
		section1_process(4) = "There are forty-five questions, split into groups of five, in this inventory. When you finish each group of questions, click the 'Next 5 Questions' button."
		section1_process(5) = "Although this L-BL Achieving Styles Inventory can usually be completed in approximately ten minutes, 60 minutes are allowed for you to complete each section."

		section1_process(6) = "<img src='images/button_begin2.gif' border='0' alt='Begin section 2' width='131' height='28' name='submit_begin2'>"
		section1_process(7) = "<font color='#990000'>Do not use the 'Back' or 'Previous' button in your browser.</font>"
		section1_process(8) = "Doing so would erase all your answers."
		section1_process(9) = "Your answers to section 2 questions have been corrupted and section 2 will need to be re-taken from the start."
	else
		for c = 1 to textCount
			section1_process(c) = imgOpen & "/section1_process_" & c & imgClose
		next
		
		section1_process(6) = imgOpen & "/section1_process_6.gif' border='0' name='submit_begin2'>"

		formSubmit = "images/" & session("language") & "/section1_process_6.gif"
		formSubmitHover = "images/" & session("language") & "/section1_process_6_hover.gif"

	end if ' session("language") = "usa"
	
'	Is this group a 360 feedback group?
	if session("groupTypeID") = 2 then ' 360 feedback group
'		Is there a focal ASI in the group already?
		focusGroupType = get360userStatus(session("groupCode")) ' -1=error, 0=no ASI, 1=ASI on file
		if focusGroupType > 0 then ' Yes, there are records, this is a 360 evaluator inventory, adjust the text.
			section1_process(2) = "Please respond to the following statements about the behaviors of the person you are evaluating. There are no 'right' or 'wrong' answers; nor are there any trick items. Please select the answer that comes immediately to mind."
			section1_process(3) = "For each question, fill in the bubble that best describes the behaviors of the person you are evaluating."
		end if
	end if
%>

<html>
<head>
<title>ASI inventory - Prepare for section 2</title>

<script language="JavaScript">
<!--

	var button_begin2 = new Image(); button_begin2.src = "<%=formSubmit%>";
	var button_begin2_hover = new Image(); button_begin2_hover.src = "<%=formSubmitHover%>";

	function send() {
		location.href = "section2.asp?userSex=<%=userSex%>"
		}
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background="../images/background.gif">

<!--#include virtual='/ssi/banner.asp'-->

<%
'	check for use of the 'back' button
	if session("section1OK") then ' back button pressed
		if session("section2index") > 0 then Response.Redirect("section2.asp")
		session("section2OK") = false
		session("section2") = ""
		session("section2index") = 1
		for c = 1 to 9
			session("section2batch" & c) = ""
		next
%>

		<table class='fontMed' align="center" border="0" cellPadding="0" cellSpacing="0" width="680">
		  <tr>
		    <td valign="top">
		  		<p align="center" class='fontHeading'><%=section1_process(1)%><br><%=Session("invTitle")%></p>
		  		<p><img src="<%=iImage%>" border="0" width="160" height="110" hspace="6" vspace="2" align="right"><%=section1_process(7)%></p>
		  		<p><%=section1_process(9)%></p>
		  		<p align="center"><a href="javascript:send();"><%=section1_process(6)%></a><br><noscript><br><input type='submit' value='Begin section 2' name='noJSsubmit'></noscript></p></td>
		  </tr>
		</table>
<%
	else
		personalPrivacy = checkNull(request.form("personalPrivacy"),"t/f")
		session("orderSaved") = personalPrivacy ' use this session var
		
		if session("groupTypeID") = 2 and session("focalPerson") <> 1 then
			session("invFirstName") = checkNull(capFirst(request.form("firstName")),25)
			session("invLastName") = checkNull(capFirst(request.form("lastName")),50)
		end if
		session("invAddress") = checkNull(request.form("address"),50)
		session("invAddress2") = checkNull(request.form("address2"),50)
		session("invCity") = checkNull(capFirst(request.form("city")),30)
		session("invState") = checkNull(parseState(request.form("state")),30)
		session("invZip") = checkNull(request.form("zip"),20)
		session("invCountry") = checkNull(request.form("country"),"int")
		session("invPhone") = checkNull(parsePhoneNum(request.form("phoneNum")),30)
		session("invEmail") = checkNull(request.form("email"),50)	
		
		session("relToFocalPerson1") = checkNull(request.form("relToFocalPerson1"),"int")
		session("relToFocalPerson2") = checkNull(request.form("relToFocalPerson2"),"int")
		session("relToFocalPerson3") = checkNull(request.form("relToFocalPerson3"),"int")
		session("relToFocalPerson4") = checkNull(request.form("relToFocalPerson4"),"int")
		session("relToFocalPerson5") = checkNull(request.form("relToFocalPerson5"),"int")
		
	'	validate fields
		if len(session("invFirstName")) < 1 or isNull(session("invFirstName")) then' first name
			Response.Redirect("section1.asp?eCode=1&userSex=" & userSex & "&pp=" & personalPrivacy)
		end if

		if len(session("invLastName")) < 2 or isNull(session("invLastName")) then' last name
			Response.Redirect("section1.asp?eCode=2&userSex=" & userSex & "&pp=" & personalPrivacy)
		end if
		
		if (session("groupCode") = "9750" or session("groupCode") = "9751") and session("lblVersion") = "13R" then' Megan Beyer ASI male/female project 2/18/04
			if isNull(userSex) or userSex = "" then ' Megan Beyer ASI male/female project 2/18/04
				Response.Redirect("section1.asp?eCode=3&pp=" & personalPrivacy)
			end if
		end if
		
		'if session("focalPerson")=0 then
		if session("groupTypeID") = 2 and session("focalPerson") <> 1 then
			for i=1 to 5
				if isNull(session("relToFocalPerson" & i)) or (session("relToFocalPerson" & i) <> 2 and session("relToFocalPerson" & i) <> 1) then
					Response.Redirect("section1.asp?eCode=5&userSex=" & userSex & "&pp=" & personalPrivacy)
				end if
			next
		end if

		session("section1OK") = true
		session("section2index") = 1
%>
		<table align="center" border="0" cellPadding="0" cellSpacing="0" width="680">
		  <tr>
			<td valign="top" class='fontMed'>
				<p align="center" class='fontHeading'><%=section1_process(1)%><br><%=Session("invTitle")%></p>
				<p><img src="<%=iImage%>" border="0" width="160" height="110" hspace="6" vspace="2" align="right"><%=section1_process(2)%></p>
				<p><%=section1_process(3)%></p>
				<p><%=section1_process(4)%></p>
				<p><%=section1_process(5)%></p>
				<p><font color='#990000'><%=section1_process(7)%></font><br>&nbsp;<br><%=section1_process(8)%></p>
			</td>
		  </tr>
		</table>

		<p align="center"><a href="javaScript:send();" onMouseOver="submit_begin2.src=button_begin2_hover.src" onMouseOut="submit_begin2.src=button_begin2.src"><%=section1_process(6)%></a><br><noscript><br><input type='submit' value='Begin section 2' name='noJSsubmit'></noscript></p>

<%	end if	' session("section1OK")	%>

<p align="center"><img src="images/pencil.gif" width="270" height="20"></p>
<img src='../images/spacer.gif' width='10' height='200'>

</body>
</html>
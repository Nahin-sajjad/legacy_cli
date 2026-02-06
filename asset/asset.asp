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
'		Response.Redirect("inventory_iderr.asp")
	end if

	if not session("assetAllowed") and not session("assetTaskAllowed") and not session("assetPosAllowed") then Response.Redirect("../instruments/login_inventory.asp?task=logout")

'	session("webmasterAccess") = true' allows default fill in to occur
	section = Request.QueryString("section")
	error = Request.QueryString("error")
	session("language") = "usa"

	textCount = 8
	dim asset()
	redim asset(textCount)
	if session("language") = "usa" then
		asset(1) = "Section 2"
		asset(2) = "ACHIEVING STYLES SITUATIONAL EVALUATION TECHNIQUE"
		asset(3) = "(ASSET)"
		asset(4) = "The Achieving Styles Situational Evaluation Technique (ASSET) is designed to help you select the best individual(s) for a position or task by comparing individuals' Achieving Styles Profiles to the Achieving Styles demands of that position or task."
		asset(5) = "There are approximately 70 questions (depending on the Assessment), split into groups of 6, in this Assessment. There are no 'right' or 'wrong' answers, nor are there any trick items. Please select the answer that comes immediately to mind. When you finish a group of questions, click the 'Next Set of Questions' button."
		asset(6) = "Do not use the ‘Back’ or ‘Previous’ button in your browser."
		asset(7) = "Doing so would erase all your answers."
		asset(8) = "<img src='/instruments/images/button_begin2.gif' border='0' alt='Begin section 2' width='131' height='28' name='submit_begin2'>"

	else
		for c = 1 to textCount
			asset(c) = imgOpen & "/asset_" & c & imgClose
		next
		
		aseset(8) = imgOpen & "/section1_process_6.gif' border='0' name='submit_begin2'>"

		formSubmit = "/instruments/images/" & session("language") & "/section1_process_6.gif"
		formSubmitHover = "/instruments/images/" & session("language") & "/section1_process_6.gif_hover.gif"

	end if ' session("language") = "usa"
		
'	response.write "lblver=" & session("lblVersion") & ", pid=" & p_uid & "<br>" 'jwdel
	if session("assetAllowed") then session("lblVersion") = "13A":lblAssetText = "L-BL ASSET"
	if session("assetTaskAllowed") then session("lblVersion") = "13TA":lblAssetText = "L-BL T-ASSET"
	if session("assetPosAllowed") then session("lblVersion") = "13PA":lblAssetText = "L-BL P-ASSET"
	call saveTmpInstrumentsData() 'save the session variables
'	response.write "lblver=" & session("lblVersion") & ", pid=" & p_uid:response.end 'jwdel
	
'	Set session vars first time at page only if in URL
	if Request.QueryString("language") <> "" then session("language") = Request.QueryString("language")
'	if Request.QueryString("lblVersion") <> "" then session("lblVersion") = Request.QueryString("lblVersion")
'	if Request.QueryString("groupCode") <> "" then groupCode = Request.QueryString("groupCode")

'	+++++	Define page vars
	pageSingle = "ASSET"
	frameName = "asset"
	tableWidth = 600
	colSpan = 3

	pageTitle = lblAssetText & " Start:"

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--
/*--check out logic before using, since has duplicate send() function and jumps to section2 from the asset page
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
		location.href = "section2.asp?userSex=<%=userSex%>&p_uid=<%=p_uid%>"
	}
*/
//-->
</script>
<script language="JavaScript">
<!--
	function send() {
		document.editForm.submit();
		}// send
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background="../images/background.gif">

<!--#include virtual='/ssi/banner.asp'-->

<form method="post" action="../instruments/consent_form.asp" id="editForm" name="editForm">
<input type="hidden" name="x" value="x">

<div align="center"><center>
<table class="fontMed" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
	<td><p align="center" class='fontHeading'><%=asset(1)%><br><%=asset(2)%><br><%=asset(3)%></font></td>
  </tr>
  <tr>
	<td align="left">
		<p><a href="javascript:send();"><img src="../images/lbl_asset.gif" align="right" border="0" WIDTH="160" HEIGHT="110"></a><%=asset(4)%></p>
        <p><%=asset(5)%></p>		
		<p><font color="#990000"><%=asset(6)%></font></p>
	</td>
  </tr>

<%
	if error <> "" then
		select case error
			case "noSection"
				errorText = "There was an error finding the section of the ASSET you were about to use"
			case "badSection"
				errorText = "The section number is out of bounds"
			case "badFields"
				count = Request.QueryString("count")&""
				assetCount = Request.QueryString("assetCount")&""
				errorText = "There are " & count & " fields in the data stream when " & assetCount & " are required.<br>If you used the 'back' button in your browser and then submitted a section again, that can cause this error."
			case "array"
				ID = Request.QueryString("ID")
				errorText = "There was trouble accessing the array table to analyze the scores.  ID# " & ID
			case "scores"
				ID = Request.QueryString("ID")
				errorText = "There was trouble accessing the scores table to analyze the scores.  ID# " & ID
		end select
		
		Response.Write("<tr><td align='center'>&nbsp;<br><img src='../images/system/icon_ex.gif' align='middle'><font color='#990000'>There has been an error with the ASSET.<br></font>" & errorText & "</td></tr>" & chr(10))
		
	end if

	dim newbool
	newbool = invTmpAssetsTaken() 'check if finished taking asset
	if newbool = "1" then
		'already processed sections 1-6
		call saveTmpInstrumentsData() 'save the session variables
		Response.Redirect("asset_confirm.asp")
	else
		'did not process all sections 1-6
		dim urlSect
		urlSect = invTmpAssetsSect() 'get current asset inventory section
		if urlSect = 6 then
			call saveTmpInstrumentsData() 'save the session variables
			Response.Redirect("asset_confirm.asp")
		elseif urlSect > 0 and urlSect+1 <> section then
			call saveTmpInstrumentsData() 'save the session variables
			Response.Redirect("asset_content.asp?section=" & urlSect+1 & "&rd=1")
		end if
	end if	
	call saveTmpInstrumentsData() 'save the session variables
%>

  <noscript>
    <tr>
	  <td align="center"><font size="4">Javascript is required for the ASSET to work properly<br>and it is either <font color="#CC0000">not enabled or not understood</font> by the web browser you are using.<br>
	  <br>Try returning to this web page using a current web browser.</a></font></td>
    </tr>
  </noscript>

  <tr>
	<td align="center">
    
    		<div id='divSubBtn2'><p align="center"><a href="javaScript:send();"  onMouseOut="submit_begin2.src=button_begin2.src"><%=asset(8)%></a><br><noscript><br><input type='submit' value='Begin section 2' name='noJSsubmit'></noscript></p></div>

    
    <!--<p>&nbsp;</p><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="javascript:send();" class="linkMed"><%=asset(8)%></a>&nbsp;<img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">--></td>
  </tr>
  <tr>
	<td align="center">&nbsp;<br>&nbsp;<br><font face="Arial" size="2">©&nbsp;2001-2014 Jean Lipman-Blumen | All rights reserved<br>No part may be reproduced without written permission</font></td>
  </tr>
</table>

<p style="color:#999;" align="center">Language set: 
<%
response.Write(session("language"))
%>
</p>

</center></div>

</form>
<img src="../images/spacer.gif" width="10" height="400">

</body>
</html>

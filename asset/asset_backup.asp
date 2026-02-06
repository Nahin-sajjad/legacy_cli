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

'	session("webmasterAccess") = true' allows default fill in to occur
	section = Request.QueryString("section")
	error = Request.QueryString("error")
	session("language") = "usa"
	
	if session("assetAllowed") then session("lblVersion") = "13A":lblAssetText = "L-BL ASSET"
	if session("assetTaskAllowed") then session("lblVersion") = "13TA":lblAssetText = "L-BL T-ASSET"
	if session("assetPosAllowed") then session("lblVersion") = "13PA":lblAssetText = "L-BL P-ASSET"
	call saveTmpInstrumentsData() 'save the session variables
	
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
	function send() {
		document.editForm.submit();
		}// send
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background="../images/background.gif">

<!--#include virtual='/ssi/banner.asp'-->

<form method="post" action="../instruments/consent_form.asp?p_uid=<%=p_uid%>" id="editForm" name="editForm">
<input type="hidden" name="x" value="x">

<div align="center"><center>
<table class="fontMed" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
	<td align="center"><font color="#0000ff" size="5"><b>ACHIEVING STYLES<br>SITUATIONAL EVALUATION TECHNIQUE</b></font><br><%=lblAssetText%><br>&nbsp;</td>
  </tr>
  <tr>
	<td align="left">
		<p><a href="javascript:send();"><img src="../images/lbl_asset.gif" align="right" border="0" WIDTH="160" HEIGHT="110"></a>The Achieving Styles Situational Evaluation Technique (<%=lblAssetText%>) is designed to help you select the appropriate Achieving Styles for accomplishing a project or task for which you or your group/organization are responsible.</p>
		<p><font color="#990000">Do not use the 'Back' or 'Previous' button in your browser.</font></p>
		<p>Doing so would erase all your answers.</p></td>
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
	
%>

  <noscript>
    <tr>
	  <td align="center"><font size="4">Javascript is required for the ASSET to work properly<br>and it is either <font color="#CC0000">not enabled or not understood</font> by the web browser you are using.<br>
	  <br>Try returning to this web page using a current web browser.</a></font></td>
    </tr>
  </noscript>

  <tr>
	<td align="center"><p>&nbsp;</p><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="javascript:send();" class="linkMed">Begin the ASSET</a>&nbsp;<img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18"></td>
  </tr>
  <tr>
	<td align="center">&nbsp;<br>&nbsp;<br><font face="Arial" size="2">©&nbsp;2001 Jean Lipman-Blumen | All rights reserved<br>No part may be reproduced without written permission</font></td>
  </tr>
</table>
</center></div>

</form>
<img src="../images/spacer.gif" width="10" height="400">

</body>
</html>

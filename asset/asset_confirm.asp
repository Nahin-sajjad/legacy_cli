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

	'check if didn't process asset sections 1-6
	dim newbool
	newbool = invTmpAssetsTaken() 'check if finished taking asset
	if newbool = "0" then
		'asset is not complete
		dim urlSect
		urlSect = invTmpAssetsSect() 'get current asset inventory section
		if urlSect > 0 and urlSect < 6 then
			personalPrivacy = Request.querystring("pp")
			call saveTmpInstrumentsData() 'save the session variables
			Response.Redirect("asset_content.asp?section=" & urlSect+1 & "&pp=" & personalPrivacy)
		end if
	end if

	assetID = session("asiID") 

'	+++++	Define page vars
	pageSingle = "ASSET"
	frameName = "asset"
	tableWidth = 600
	colSpan = 3

	pageTitle = "L-BL ASSET Submission Confirmation:"
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

<script language="JavaScript">
<!--
   function preventBack(){window.history.forward();}
    setTimeout("preventBack()", 0);
    window.onunload=function(){null};
-->
</script>
</head>

<body background="../images/background.gif">

<!--#include virtual='/ssi/banner.asp'-->

<div align="center"><center>
<table class="fontMed" border="0" cellpadding="0" cellspacing="0" width="600">
  <tr>
	<td align="center" class="fontLarge">&nbsp;<br>Thank you for submitting the<br>Achieving Styles Situational Evaluation Technique.<br>
	<br>The ASSET was <font color="#009933">submitted properly</font><br>by <%=session("invFirstName") & " " & session("invLastName") & " on " & date()%>.<br>
		<%			if session("invEmail") <> "" then
						Response.Write("<br>We may contact you by<br>")
						Response.Write("Email at " & session("invEmail") & ".<br>" & chr(10))
					end if%>
		</td>
  </tr>
  <tr>
    <td align="center">&nbsp;<br>
<%
'	Feature not enabled
	if session("resultsAccess") then ' access granted to get instant feedback
'		Response.Write("<form method='post' action='../instruments/login_inventory.asp?passLevel=assetResults' id=form2 name=form2>" & chr(10))
'		Response.Write("<input type='hidden' name='userName' value='" & assetID & "'>" & chr(10))
'		Response.Write("<input type='hidden' name='passWord' value='" & session("invLastName") & "'>" & chr(10))
'		Response.Write("<input type='hidden' name='check' value='true'>" & chr(10))
'		Response.Write("Your ASI AssetID# is " & assetID & ". Remember this number, as you will need it if you wish to view your results at any future time.<br>" & chr(10))
'		Response.Write("<input type='submit' value='View your results' id='submit'1 name='submit'1></big><br>" & chr(10))
'		Response.Write("You may print this page for your records." & chr(10))
'		Response.Write("</form>")
	end if

%>
	<p>&nbsp;</p></td>
  </tr>
</table>
</center></div>

<p align="center" class="fontMed">&nbsp;<br>Do you need help?<br>The <a href="../instruments/faq_asi.asp" class="linkMed">FAQ</a> page lists common questions and their solutions.</p>


<p align="center">&nbsp;<br><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="../index.asp" class="linkMed">ASI Home Page</a>&nbsp;<img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18"></p>

<%
	noBack = true
	
	if not session("adminAccess") then ' no need to reset vars if an admin is using the ASSET
		session("groupCode") = 0 ' ASI: groupCode
		session("groupName") = "" ' ASI: groupName
		session("asiAllowed") = false ' ASI: access to use an inventory
		session("oasiAllowed") = false ' ASI: access to use an inventory
		session("aspAsiAllowed") = false ' ASI: access to use an inventory
		session("aspOasiAllowed") = false ' ASI: access to use an inventory
		session("assetAllowed") = false ' ASI: access to use an inventory
		session("assetTaskAllowed") = false ' ASI: access to use an inventory
		session("assetPosAllowed") = false ' ASI: access to use an inventory
		session("resultsAccess") = false ' ASI: access to view inventory results after submission
	end if
%>

<img src='../images/spacer.gif' width='10' height='400'>

</body>
</html>

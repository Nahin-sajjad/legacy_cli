<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	Administrator log in
'	Component Version 3.0 9/15/2006
	Response.Buffer = true
	Session.CodePage = 65001
	if application("siteDown") then Response.Redirect("../index_down.asp")
	session("translatorAccess") = false ' low level access for language translation (always reset here)
	
	siteUrl = "../"
'	if session("onWeb") then ' Run admin area in HTTPS
'		siteUrl = "http://www." & application("domainName") & "/"
'		if lCase(Request.ServerVariables("HTTPS")) <> "on" then
	'		Response.Redirect("admin/login.asp")
'			Response.Redirect("https://www12.ssldomain.com/" & replace(application("domainName"),".com","") & "/admin/login.asp")
'		end if
'	end if
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'--><!-- displayMsg() -->

<%
'	+++++	Define page vars
	tableWidth = 600
	colSpan = 2
	
	pageTitle = "Administrative Log In"
	accountFound = true ' allows initial text message on login page
	
	if Request.QueryString("task") = "logout" then
'		save menuTree settings in a cookie
		if session("menuTree") <> "" then Response.Cookies (Application("contactCookie"))("adminMenuTree") = session("menuTree") ' account for sessionTimeOut redirects
				
'		save overlay graph form fields
		if session("overlayRecord1") <> "" then
			Response.Cookies (Application("contactCookie"))("overlayRecord1") = session("overlayRecord1")
			Response.Cookies (Application("contactCookie"))("overlayRecord2") = session("overlayRecord2")
			Response.Cookies (Application("contactCookie")).Expires = DATE() + 365
		end if


'		Prepare to redirect link after an admin logs in	
	'	if not session("passAccess") then  ' timed out.  Do not look for a referrer if this is a loggen in admin clicking the logout button
	'		refererPath = Request.ServerVariables("HTTP_REFERER")
	'		Response.Write("<br>refererPath=" & refererPath)
	'		if len(refererPath) then refererPage = right(refererPath,len(refererPath)-inStrRev(refererPath,"/"))
	'		if inStr(refererPage,"?") then refererPage = left(refererPage,inStr(refererPage,"?")-1)' remove old querystring
	'		if Request.form("refererPath") <> "" then refererPath = Request.form("refererPath")
	'		Response.Write("<br>refererPath=" & refererPath)
			
	'	end if
	
%>		<!--#include virtual="/ssi/reset_sessions.asp"--> <%

'		+++++	Clean out results/graphs folder of any new images
		set fs = CreateObject("Scripting.FileSystemObject")
		if fs.FolderExists(server.MapPath("\results\graphs")) then
			set folderObj = fs.GetFolder(server.MapPath("\results\graphs"))
			set folderContents = folderObj.files
			for each fileItem In folderContents
				fileName = fileItem.Name
				on error resume next
				if fs.FileExists(server.MapPath("\results\graphs") & "\" & fileName) then fs.DeleteFile (server.MapPath("\results\graphs") & "\" & fileName)
				on error goto 0
			next
			set fs = nothing
		end if ' folder exists
		
		session.Timeout = 20 ' reset to default
	end if

'	session("passAccess") = true
	if session("passAccess") then Response.Redirect("admin.asp")

'	Prepare to redirect link after an admin logs in	
	if not session("passAccess") then 
		refererPath = Request.ServerVariables("HTTP_REFERER")
'		Response.Write("<br>refererPath=" & refererPath)
		if len(refererPath) then refererPage = right(refererPath,len(refererPath)-inStrRev(refererPath,"/"))
'		if inStr(refererPage,"?") then refererPage = left(refererPage,inStr(refererPage,"?")-1)' remove old querystring
		if Request.form("refererPath") <> "" then refererPath = Request.form("refererPath")
'		Response.Write("<br>refererPath=" & refererPath)
		
	end if
	
	onLoad = "document.passAccess.userName.focus();document.passAccess.userName.select();"
	
	userName = LCase(Replace(Request.Form("userName"),"'",""))
	passWord = LCase(Replace(Request.Form("passWord"),"'",""))
	if userName = "" then userName = Request.Cookies (Application("contactCookie"))("userName")
	if userName <> "" then onLoad = "document.passAccess.passWord.focus();"
	
	Response.Cookies (Application("contactCookie"))("userName") = userName
	Response.Cookies (Application("contactCookie")).Expires = DATE() + 365

	set rsDB = Server.CreateObject("ADODB.Recordset")
		
	if Request.Form("check") then ' look up the userName and passWord submitted
'		SQL = "SELECT users.ID, users.groupCode, users.firstName, users.lastName, users.adminAccess, users.webMasterAccess, settings.* FROM users LEFT JOIN settings ON users.ID=settings.ID WHERE (userName = '" & userName & "' AND passWord = '" & passWord & "') AND activeRecord=true"
		'add admin user email
		SQL = "SELECT users.ID, users.groupCode, users.firstName, users.lastName, users.adminAccess, users.webMasterAccess, users.email, users.translatorAccess, users.translatorLanguage, settings.* FROM admin.users LEFT JOIN admin.settings ON users.ID=settings.ID WHERE (userName = '" & userName & "' AND passWord = '" & passWord & "') AND activeRecord=1"
'		Response.Write("<br>SQL=" & SQL )
		rsDB.Open SQL, adminConn, 0, 1
		if rsDB.EOF and rsDB.BOF then ' no match found
			session("adminID") = 0 ' reset admin vars
			session("adminFullName") = ""
			session("adminEmail") = "" 'new
			session("passAccess") = false ' low level
			session("adminAccess") = false ' mid level
			session("webMasterAccess") = false ' highest level
			session("translatorAccess") = false ' lowest level

'			ASI specific vars
			session("deleteActive") = false ' ASI: allow record deletion
			session("groupCode") = 0 ' ASI: groupCode
			session("groupName") = "" ' ASI: groupName
			
			session("asiAllowed") = false ' ASI: access to use an inventory
			session("oasiAllowed") = false ' ASI: access to use an inventory
			session("assetAllowed") = false ' ASI: access to use an inventory
			session("resultsAccess") = false ' ASI: access to view inventory results after submission
			
			passWord = ""
			noAccount = true
			rsDB.Close
		else ' pass / user found - log in
			session.Timeout = 240 ' 4 hours
			session("menuGroupCode") = "" ' used for admin nav menu search fields
			session("menuIdNum") = ""
			session("menuFullName") = ""
			
			session("adminID") = rsDB("ID") ' admin area login ID
			session("adminFullName") = rsDB("firstName") & " " & rsDB("lastName") ' ASI: adminFullName=groupName
			session("adminEmail") = rsDB("email") 'admin email
			if isNull(session("adminEmail")) or session("adminEmail") = "" then session("adminEmail") = ""
			if CBool(rsDB("translatorAccess")) then ' lowest level access for language translations
				session("passAccess") = false ' low level access
				session("translatorAccess") = true ' lowest level access for language translations
				session("translatorLanguageID") = rsDB("translatorLanguage")
				
				set rsDB1 = Server.CreateObject("ADODB.Recordset") 'get the language name based on the language ID
				SQL1 = "SELECT lang_id, description FROM languages WHERE lang_id = " & session("translatorLanguageID") & " "
				rsDB1.Open SQL1, languageConn, 0, 1
				if rsDB1.EOF and rsDB1.BOF then ' no match found
					else
						session("translatorLanguage") = rsDB1("description")
				end if






				session("adminAccess") = false ' high level access
				session("webMasterAccess") = false ' all features access
			else
				session("passAccess") = true ' low level access
				session("translatorAccess") = false ' low level access
				session("adminAccess") = CBool(rsDB("adminAccess")) ' high level access
				session("webMasterAccess") = CBool(rsDB("webMasterAccess")) ' all features access
			end if
			
			session("administratorYear") = rsDB("administratorYear")
			session("instrumentYear") = rsDB("instrumentYear")
			session("logYear") = rsDB("logYear")
			session("documentYear") = rsDB("documentYear")
			session("linkYear") = rsDB("linkYear")
			session("leadYear") = rsDB("leadYear")
			session("memberYear") = rsDB("memberYear")
			session("leaderYear") = rsDB("leaderYear")

			session("orderYear") = rsDB("orderYear") ' 2/8/7
			session("productYear") = rsDB("productYear") ' 2/8/7
			
			session("recordsPerPage") = rsDB("recordsPerPage")
			
'				Collapsable navigation menu system vars:
			session("menuTree") = Request.Cookies (application("contactCookie"))("adminMenuTree")
			if isNull(session("menuTree")) or session("menuTree") = "" then session("menuTree") = ":"

			session("overlayRecord1") = Request.Cookies (application("contactCookie"))("overlayRecord1")
			session("overlayRecord2") = Request.Cookies (application("contactCookie"))("overlayRecord2")
			
'				ASI specific:
			session("deleteActive") = CBool(rsDB("deleteActive"))' ASI: allow record deletion
			session("groupCode") = rsDB("groupCode")
			session("groupName") = "" ' ASI: groupName
			rsDB.Close
			
'				Always allow an Admin access to the inventories and results				
			session("asiAllowed") = true ' ASI: access to use asi
			session("oasiAllowed") = true ' ASI: access to use oasi
			session("assetAllowed") = true ' ASI: access to use asset

'				ASI specific: set all inventory access vars from the db			
	'		if isNull(session("groupCode")) or session("groupCode") = "" then session("groupCode") = -1
	'		SQL = "SELECT info.groupCode, info.groupName, info.asiAllowed, info.oasiAllowed, info.resultsAccess FROM info WHERE info.groupCode=" & session("groupCode")' groupCode
	'		rsDB.Open SQL, logConn, 0, 1
	'		if rsDB.EOF and rsDB.BOF then ' error - no group log account found
			'	session("asiAllowed") = false ' ASI: access to use an inventory
			'	session("oasiAllowed") = false ' ASI: access to use an inventory
			'	session("assetAllowed") = false ' ASI: access to use an inventory
			'	session("resultsAccess") = false ' ASI: access to view inventory results after submission
	'			else ' set group session vars
	'				session("groupName") = rsDB("groupName")
				'	session("asiAllowed") = rsDB("asiAllowed")' ASI: access to view inventory results after submission
				'	session("oasiAllowed") = rsDB("oasiAllowed")' ASI: access to view inventory results after submission
				'	session("assetAllowed") = rsDB("assetAllowed")' ASI: access to view inventory results after submission
				'	session("resultsAccess") = rsDB("resultsAccess")' ASI: access to view inventory results after submission
	'		end if
	'		rsDB.Close
		end if
	end if ' check = "check"

	set rsDB = Nothing
	
	if session("passAccess") then ' access valid
		Response.Redirect("admin.asp") ' standard redirect
	elseif session("translatorAccess") then
		Response.Redirect("languages.asp") ' language translation redirect	
	end if
	
'	+++++	Prepare status message if needed
	if noAccount then msgText = "<font color='#990000'><b>No account could be found with the<br>username and password you entered.</font></b><br>&nbsp;"
	if msgText <> "" then msgText = msgText & "<br><b>Please try again or " & application("webmasterLink") & " for help.</b><br>&nbsp;"
	if msgText <> "" then msgText = msgText & "<br><a href='../instruments/faq_asi.asp#login' class='linkMed'>Help</a> logging in.<br>&nbsp;"
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--
    if (top != self){ top.location.href = "login.asp"; } // check for frames
    if (self != parent){ parent.location.href = "login.asp"; } // check for frames
 -->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; width: 180px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="<%=onLoad%>" leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<img src="../images/spacer.gif" width="10" height="10"><br>
<div align="center"><a href="<%=siteUrl%>index.asp" name="pageTop"><img src="../images/banner_admin.gif" border="0"></a></div>
<img src="../images/spacer.gif" width="10" height="10">

<div align="center"><center>
<table class="tableStyle2a" cellspacing="0" cellpadding="0" width="<%=tableWidth%>">
  <tr class="heading1">
	<td width="260"><img src="../images/spacer.gif" width="260" height="1"></td>
    <td width="<%=tableWidth-260%>"><img src="../images/spacer.gif" width="<%=tableWidth-260%>" height="1"></td>
  </tr>
  <tr class="heading1">
	<td colspan="<%=colSpan%>" align="center" height='26'><%=pageTitle%></td>
  </tr>
</table>
</center></div>
  
<div align="center"><center>
<table border="0" class="fontMed" cellspacing="0" cellpadding="0" width="<%=tableWidth%>">
  <tr>
	<td width="260"><img src="../images/spacer.gif" width="260" height="1"></td>
    <td width="<%=tableWidth-260%>"><img src="../images/spacer.gif" width="<%=tableWidth-260%>" height="1"></td>
  </tr>

  <form method="post" action="login.asp" id="passAccess" name="passAccess">
  <input type="hidden" name="check" value="true">
  <input type="hidden" name="refererPath" value="<%=refererPath%>">
  
  <tr>
	<td colspan="<%=colSpan%>">&nbsp;</td>
  </tr>
<%
	call displayMsg(msgText) ' ../ssi/functions_extras
%>
  <tr valign="top">
	<td colspan="<%=colSpan-1%>" align="right" height="22" style="padding-bottom:5px;">Username:&nbsp;</font></td>
	<td style="padding-bottom:5px;"><input type="text" class="editFormTextFormat" name="userName" value="<%=userName%>" size="16"></td>
  </tr>
  <tr valign="top">
	<td colspan="<%=colSpan-1%>" align="right" height="22">Password:&nbsp;</font></td>
	<td><input type="passWord" class="editFormTextFormat" name="passWord" size="16"></td>
  </tr>
  <tr valign="top">
	<td colspan="<%=colSpan-1%>" align="right" height="22"></td>
	<td>&nbsp;<br><input type="submit" class="submit" value="Log In" id="submit" name="submit"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>" align="center">&nbsp;<br><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="../index.asp" class="linkMed">Visit the <%=Application("companyName")%> home page.</a>&nbsp;<img src="../images/nav_dot.gif" width="10" height="18"></td>
  </tr>
  
  </form>
  
</table>
</center></div>

<p><img src="../images/spacer.gif" width="1" height="400"></p>

</body>
</html>
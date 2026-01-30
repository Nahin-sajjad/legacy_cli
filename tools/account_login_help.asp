<%
'	Phase 8.0 10/12/2005 : rev1 3/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	Component version 2.0 4/13/2006, v2.1 2/13/2007

	Response.Buffer = true
	menuName = "groups"

%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
'	+++++	Define page vars
	frameName = "account"
	extraWidth = 20
	tableWidth = 792 - extraWidth
	colSpan = 3
	
	pageTitle = "CLI Certified Practitioners' Resource Center Log In Help"
	checkOutStep = 1
	
'	Site Login messages, help, and forgotten password emailer

	noEmail = false
	emailSent = false	
	noAccount = false ' account login error - account not found
	if lCase(Request.QueryString("noAccount")) = "true" then noAccount = true
	
	task = Request.QueryString("task")
	if Request.Form("task") <> "" then task = Request.Form("task")
	  	  	
	if Request.Form("emailPass") then ' look up the email address and password
		userName = Request.Form("userName")
		set rsDB = Server.CreateObject("ADODB.Recordset")
		SQL = "SELECT account.ID, account.firstName, account.lastName, account.email, account.passWord FROM account "
		SQL = SQL & " WHERE (accountType=1 or accountType=2) AND (email = '" & userName & "') and activeRecord = True LIMIT 1"
		rsDB.Open SQL, recordsConn, 0, 1
		if rsDB.EOF and rsDB.BOF then ' no match found
			noEmail = true
			else ' pass / user confirmed, account found
				emailSent = true
				firstName = rsDB("firstName")
				lastName = rsDB("lastName")
				email = rsDB("email")
				passWord = rsDB("passWord")
				
				Response.Cookies (Application("contactCookie"))("email") = email
				Response.Cookies (Application("contactCookie")).Expires = DATE() + 365
				
'				prepare email
				emailSubject = Application("companyInitials") & " Resource Center"
				emailMessage = firstName & " " & lastName & "," & vbCrLf & vbCrLf & "Visit http://www." & Application("domainName") & "/" & Application("cartFolder") & "/account_login.asp? and use the following information" & vbCrLf & "to log in to the Resource Center:" & vbCrLf & vbCrLf
				emailMessage = emailMessage & "Email address: " & email & vbCrLf
				emailMessage = emailMessage & "Password: " & passWord & vbCrLf & vbCrLf
'				send email	
				call sendEmail(email,Application("companyName") & "<" & application("mainEmail") & ">",emailSubject,emailMessage,1) ' ssi/form_process_functions.asp
		end if
		rsDB.Close
		Set rsDB = Nothing
	end if ' emailPass
	
	userName = Request.Cookies (Application("contactCookie"))("email")' get cookie if there for form field

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #dddddd; font-family: Verdana; font-size: 11px; width: 260px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="document.passAccess.userName.focus();">

<!--#include virtual='/ssi/banner_cprc.asp'-->

<div align="center"><center>
<table class="tableStyle1i" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth+extraWidth%>">
  <tr>
	<td height='26'><%=pageTitle%></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table border="0" class="tableStyle2i" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
	<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
	<td width="<%=tableWidth-380%>"><img src="../images/spacer.gif" width="<%=tableWidth-380%>" height="1"></td>
	<td width="360"><img src="../images/spacer.gif" width="360" height="1"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">Your email address and password are used to log in to the <% response.Write(Application("companyInitials")) %> Certified Practitioners' Resource Center.<br>&nbsp;</td>
  </tr>
<%
	if emailSent then
		Response.Redirect("account_login.asp?es=true&task=" & task) ' ok
	end if

	if noEmail then ' could not find the email address to email forgotten password
  		Response.Write("<tr class='fontMed'><td colspan='" & colSpan & "' align='center'><img src='../images/system/icon_ex.gif' width='18' height='18'>&nbsp;<font color='#990000'><b>That email address could not be found in our database.</font><br>Please re-enter it and try again.</b><br>&nbsp;</td></tr>")
  	end if
%>
	<form method="post" action="account_login_help.asp" id="passAccess" name="passAccess">
	<input type="hidden" name="emailPass" value="true">
	<input type="hidden" name="task" value="<%=task%>">
	
  	<tr>
  	  <td align="right"><img src="../images/nav_dot_td.gif" width="10" height="18">&nbsp;</td>
  	  <td colspan="<%=colSpan-1%>">If your password is no longer available to you we can email it to you.</td>
  	</tr>
  	<tr>
  	  <td></td>
  	  <td colspan="<%=colSpan-1%>">Enter your email address in the text box below then<br>click the 'Request Password' button.</td>
  	</tr>
  	<tr>
  	   <td></td>
  	   <td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormat" name="userName" value="<%=userName%>" size="40"></td>
  	</tr>
  	<tr>
  	  <td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="6"></td>
  	</tr>
  	<tr>
  	   <td></td>
  	   <td colspan="<%=colSpan-1%>"><input type="submit" class='submit' value="Request Password" id="submit" name="submit"><br>&nbsp;</td>
  	</tr>
  	<tr>
  	  <td align="right"><img src="../images/nav_dot_td.gif" width="10" height="18">&nbsp;</td>
  	  <td colspan="<%=colSpan-1%>">Please <%=application("webmasterLink")%> if you need additional help.<br></td>
  	</tr>
  	<tr>
  	  <td align="right"><img src="../images/nav_dot_td.gif" width="10" height="18">&nbsp;</td>
  	  <td colspan="<%=colSpan-1%>">Go back to the <a href="account_login.asp?task=<%=task%>" class="linkMed">log in page</a>.<br></td>
  	</tr>
  </form>
</table>
</center></div>

<!--#include virtual='/ssi/footer.asp'-->

<img src="../images/spacer.gif" width="10" height="600">

</body>
</html>
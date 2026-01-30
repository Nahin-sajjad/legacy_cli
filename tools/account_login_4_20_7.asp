<%
'	ver 5.0 2/26/2006
'	ver 6.0 1/15/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	Component version 2.0 4/13/2006, v2.1 2/13/2007

'	This page log in a member
'	If the cart has items in it the member will de-direct to the cart_order_review page
'	If the cart has no items in it member will go to the customer account area

	Response.Buffer = true
	menuName = "groups"
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_accounts.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
'	+++++	Define page vars
	frameName = "account"
	extraWidth = 10
	tableWidth = 680 - extraWidth
	colSpan = 3
		
	pageTitle = "ASI Resource Center Log In"
	checkOutStep = 1
		
	if Request.QueryString("task") = "logout" then
		%><!--#include virtual="/ssi/reset_sessions.asp"--> <%
		session.Timeout = 20 ' reset to default
'		Response.Redirect("index.asp")
	end if
	
	task = Request.QueryString("task")
	if Request.Form("task") <> "" then task = Request.Form("task")

'	ASI specific
	groupCode = Request.QueryString("gc")
	if Request.Form("groupCode") <> "" then groupCode = Request.Form("groupCode")

	if session("memberAccess") then  ' logged in - re direct
		if Session("cartItem") > 0 then response.Redirect("account_edit.asp") ' in cart process
		
		if session("accountType") = 2 then ' group leader, set up frame
			if task = "login" then response.Redirect("account_admin.asp") 
			if task = "pass" then response.Redirect("account_admin.asp?task=pass&gc=" & groupCode) 
			if task = "close" then response.Redirect("account_admin.asp?task=close&gc=" & groupCode) 
			if task = "current" then response.Redirect("account_admin.asp?task=current&gc=" & groupCode) 
			if task = "groups" then response.Redirect("account_admin.asp?gc=" & groupCode) 
			if task = "request" then response.Redirect("group_request.asp") 
			response.Redirect("account_admin.asp") 
		end if
		
		response.Redirect("account.asp")
	end if
	
'	Response.Write("<br>task=" & task )
'	Response.Write("<br>groupCode=" & groupCode )
	
	onLoad = "document.passAccess.userName.focus();document.passAccess.userName.select();"
		
	userName = LCase(Replace(Request.Form("userName"),"'",""))
	passWord = LCase(Replace(Request.Form("passWord"),"'",""))
	if userName = "" then userName = Request.Cookies (Application("contactCookie"))("memberEmail")
	if userName <> "" then onLoad = "document.passAccess.passWord.focus();"
	
	Response.Cookies (Application("contactCookie"))("memberEmail") = userName
	Response.Cookies (Application("contactCookie")).Expires = DATE() + 365

	Set rsDB = Server.CreateObject("ADODB.Recordset")
	
	if Request.Form("check") = "true" then ' look up the userName and passWord submitted
		SQL = "SELECT account.ID, account.accountType, account.firstName, account.lastName, groupInfo.groupTypeID FROM account LEFT JOIN groupInfo ON account.ID=groupInfo.ID WHERE (account.email = '" & userName & "' AND account.password = '" & passWord & "') AND activeRecord=true AND (accountType>0 AND accountType<3);"
'		Response.Write("SQL=" & SQL )
		rsDB.Open SQL, recordsConn, 0, 1
		if rsDB.EOF and rsDB.BOF then ' no match found
	'		session("adminID") = 0 ' reset admin vars
	'		session("adminFullName") = ""
	'		session("passAccess") = false
	'		session("adminAccess") = false
	'		session("webMasterAccess") = false
				
			session("memberID") = 0 ' reset account access vars
			session("memberAccess") = false
			session("memberName") = ""
			
			session("accountType") = 0
			session("orderType") = 0
			session("memberGroupCode") = 0
			session("groupMenuHtml") = ""
			
			passWord = ""
			noAccount = true
			rsDB.Close
			else ' pass / user found - log in
				session.Timeout = 45 ' 45 minutes
				
	'			session("adminID") = 0 ' re - set admin vars
	'			session("adminFullName") = ""
	'			session("passAccess") = false
	'			session("adminAccess") = false
	'			session("webMasterAccess") = false
			
				session("memberID") = rsDB("ID") ' set account access vars
				session("memberAccess") = true
				session("memberName") = rsDB("firstName") & " " & rsDB("lastName")
				
				session("accountType") = rsDB("accountType")
				session("orderType") = rsDB("groupTypeID")
				session("memberGroupCode") = getGroupCodefromMemberID(session("memberID")) ' functions_extras
				session("groupMenuHtml") = ""
				
				if session("accountType") = 2 then 
			'		Create session("groupMenuHtml") menu variable
			'		Loop through groups assigned to this leader
					SQL = "SELECT info.groupCode, info.activeRecord, info.groupName, info.dateClosed FROM info WHERE ID=" & session("memberID") & " ORDER BY dateClosed ASC, groupCode DESC"
					Set rsDB2 = Server.CreateObject("ADODB.Recordset")
			'		Response.Write("<br>SQL=" & SQL )
					rsDB2.Open SQL, logConn,1,1
					if not rsDB2.BOF and not rsDB2.EOF then ' There are franchisees assigned, display them
						session("groupMenuHtml") = "<div><form method='post' action='' name='newGroup'>"
					'	session("groupMenuHtml") = session("groupMenuHtml") & "<td>"
						session("groupMenuHtml") = session("groupMenuHtml") & "<table><tr><td>"
						session("groupMenuHtml") = session("groupMenuHtml") & "<select name='activeGroupCode' onChange=""parent.main2.location='group_menu.asp?mID=" & session("memberID") & "&gc=' + document.newGroup.activeGroupCode.options[document.newGroup.activeGroupCode.selectedIndex].value;parent.nav2.location='nav_leaders.asp';"" style='background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 190px; border: #000000; border-style: solid; border-width: 1px;'>" & chr(10)
						session("groupMenuHtml") = session("groupMenuHtml") & "<option value=''>- Select another Group</option>" & chr(10)
							
						while not rsDB2.eof
							extraRecordHtml = ""
							if not rsDB2("activeRecord") then extraRecordHtml = " (In-Active)"
							if not isNull(rsDB2("dateClosed")) then extraRecordHtml = extraRecordHtml & " (Closed)"
									
							session("groupMenuHtml") = session("groupMenuHtml") & "<option value='" &  rsDB2("groupCode") & "'>Group #" &  rsDB2("groupCode") & " | " & rsDB2("groupName") & extraRecordHtml & "</option>" & chr(10)
							rsDB2.MoveNext
						wend
						
						session("groupMenuHtml") = session("groupMenuHtml") & "</select>" & chr(10)
						session("groupMenuHtml") = session("groupMenuHtml") & "</td></tr></table></form></div>" & chr(10)
						
					end if
					rsDB2.close
					set rsDB2 = nothing
				end if ' session("accountType") = 2
				
				rsDB.Close
		end if
	end if ' check = "check"
	
	set rsDB = Nothing
		
	if session("memberAccess") then  ' logged in - re direct
		if Session("cartItem") > 0 then response.Redirect("account_edit.asp") ' in cart process
		
		if session("accountType") = 2 then ' group leader, set up frame
			if task = "login" then response.Redirect("account_admin.asp") 
			if task = "pass" then response.Redirect("account_admin.asp?task=pass&gc=" & groupCode) 
			if task = "close" then response.Redirect("account_admin.asp?task=close&gc=" & groupCode) 
			if task = "current" then response.Redirect("account_admin.asp?task=current&gc=" & groupCode) 
			if task = "groups" then response.Redirect("account_admin.asp?gc=" & groupCode) 
			if task = "request" then response.Redirect("group_request.asp") 
			response.Redirect("account_admin.asp") 
		end if
		
		response.Redirect("account.asp")
	end if
	

'	Response.Write("<br>task=" & task )
'	Response.Write("<br>groupCode=" & groupCode )	
'	Response.Write("<br>memberAccess=" & session("memberAccess") )
	
'	+++++	Prepare status message if needed
	msgText = ""
	if noAccount then msgText = "<font color='#990000'><b>No account could be found with the username and password you entered.</font></b><br>&nbsp;"
	if msgText <> "" then msgText = msgText & "<br><b>Please try again, " & application("webmasterLink") & "<br>or <a href='account_login_help.asp' class='linkMed'>click here to have us email your password to you</a>.</b><br>&nbsp;"
	
	if Request.QueryString("es") = "true" then ' account_login_help.asp
		msgText = "<b>Your password has been emailed to " & Request.Cookies(Application("contactCookie"))("memberEmail") & " <font color='#009900'>successfully</font>.</b><br>&nbsp;"
	end if	
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>
<meta name="description" content>
<meta name="keywords" content>

<script language="JavaScript">
<!--
    if (top != self){ top.location.href = "account_login.asp"; } // check for frames
    if (self != parent){ parent.location.href = "account_login.asp"; } // check for frames
 -->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.passAccessTextFormat { background-color: #dddddd; font-family: Verdana; font-size: 11px; height: 17px; width: 180px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="<%=onLoad%>" background="../images/background.gif">

<!--#include virtual='/ssi/banner_cprc.asp'-->
<%
	if task <> "request" then ' asi specific
%>
	<div align="center"><center>
	<table class="tableStyle1i" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth+extraWidth%>">
	  <tr>
		<td height="26"><%=pageTitle%></td>
	  </tr>
	</table>
	</center></div>
<%
	end if
%>

<div align="center"><center>
<table class="tableStyle2i" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
   <!--begin inner frame open-->
  <tr>
	<td>
	<table class="fontMed" width="100%" border="0" cellpadding="0" cellspacing="0">
	<!--end inner frame open-->
  <tr>
	<td width="100"><img src="../images/spacer.gif" width="100" height="1"></td>
	<td width="210"><img src="../images/spacer.gif" width="210" height="1"></td>
	<td width="<%=tableWidth-210-100%>"><img src="../images/spacer.gif" width="<%=tableWidth-210-100%>" height="1"></td>
  </tr>

<form method="post" action="<%=frameName%>_login.asp" id="passAccess" name="passAccess">
<input type="hidden" name="check" value="true">
<input type="hidden" name="task" value="<%=task%>">
<input type="hidden" name="groupCode" value="<%=groupCode%>">
<%
	call displayMsg(msgText) ' ../ssi/functions_extras
	
	if task <> "" and task <> "request" then ' customer login - banner link
		msgText = "<b>Enter your email address and password to login and recall your account</b><br>&nbsp;"
		Response.Write("  <tr><td align='left' colspan='" & colSpan & "'>" & msgText & "</td></tr>")
	end if
	
	if msgText = "" then ' first time to page
		Response.Write("  <tr><td align='left' colspan='" & colSpan & "'>")
	'	Response.Write("<b>Have you ordered from the " & application("companyName") & " before?</b>")
	'	Response.Write("<b>Have you used the " & application("companyName") & " in the past?</b>")
	'	Response.Write("<b>Are you a group leader or existing " & application("companyName") & " customer?</b>")
		Response.Write("<b>Do you have a password to log in to the " & application("companyName") & " system?</b>")
		Response.Write("    <br>&nbsp;</td></tr>")
		
		Response.Write("  <tr><td align='left' colspan='" & colSpan-1 & "'>")
		Response.Write("<img src='../images/system/icon_check.gif' align='left'><font color='#009900'><b>Yes</b></font>, I can enter my email address and <br>password to login and recall my account.</td>")
		if task = "request" then 
			Response.Write("    <td><img src='../images/system/icon_ex.gif' align='left'><font color='#cc0000'><b>No</b></font>, <a href='group_request.asp' class='linkMed'>I am new to the Institute.</a></td></tr>")
			else
				Response.Write("    <td><img src='../images/system/icon_ex.gif' align='left'><font color='#cc0000'><b>No</b></font>, <a href='account_edit.asp?ID=0' class='linkMed'>Click here to create a new account.</a></td></tr>")
		end if
		
		Response.Write("  <tr><td colspan='" & colSpan & "'>&nbsp;</td></tr>")
		
	end if
%>
  <tr>
	<td align="left" height="22">Email address:&nbsp;</td>
	<td><input class="passAccessTextFormat" type="text" name="userName" value="<%=userName%>" size="24"></td>
	<td rowspan="4" align="center"><img src="../images/pic_login.gif" class="imageStyle1" border="0"><a href="account_edit.asp?ID=0" class="linkMed"></a></td>
  </tr>
  <tr>
	<td align="left" height="22">Password:&nbsp;</td>
	<td><input class="passAccessTextFormat" type="password" name="passWord" size="24"></td>
  </tr>
  <tr>
	<td></td>
	<td align="left"><input type="submit" class="submit" value="Login" id="submit1" name="submit1"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>" align="center">&nbsp;</td>
  </tr>
<%		
'	if task <> "request" then ' asi specific
%>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/system/icon_check.gif" align="left" WIDTH="18" HEIGHT="18"><font color="#CC9900"><b>Other</b></font>, I have worked with the <%=application("companyName")%><br>prior to 2007 and do not have a username and password assigned.</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="18" height="18"><a href="account_edit.asp?ID=0" class="linkMed">Click here to create an updated account.</a></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>" align="center">&nbsp;</td>
  </tr>
<%
'	end if
%>
  <tr>
	<td colspan="<%=colSpan%>" align="center"><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="account_login_help.asp?task=<%=task%>" class="linkMed">Request your password</a>&nbsp;<img src="../images/nav_dot.gif" width="10" height="18">
	<br>If your password is no longer available to you we can email it to you.</td>
  </tr>
<%		
	if task <> "request" then ' asi specific
%>
  <tr>
	<td colspan="<%=colspan%>" align="center">&nbsp;<br><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="group_index.asp" class="linkMed">Study Group Setup Request</a>&nbsp;<img src="../images/nav_dot.gif" width="10" height="18">
	<br>Request a study group to contact the Institute if you are new to Achieving Styles<br>and interested in using the instrument</td>
  </tr><!--  <tr>	<td colspan="<%=colSpan%>" align="center">&nbsp;</td>  </tr>  <tr>	<td colspan="<%=colSpan%>" align="center">If you use this gear at your job, <%=application("companyName")%> can offer you even better prices.<br><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="../pages/discount_pricing.asp" class="linkMed">Learn about discount pricing for industry professionals</a>.&nbsp;<img src='../images/nav_dot.gif' width="10" height="18"></td>  </tr>-->
  <tr>
<%
	end if
%>
	<td colspan="<%=colSpan%>" align="center">&nbsp;</td>
  </tr>
  	<!--begin inner frame close-->
	</table>
	</td>
  </tr><!--end inner frame close-->
</table>

</form>

<!--#include virtual='/ssi/footer.asp'-->

<img src="../images/spacer.gif" width="1" height="400">

</body>
</html>

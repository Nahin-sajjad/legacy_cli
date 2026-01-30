<%
	Response.Buffer = true

	menuName = "cprc"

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
		
	pageTitle = "CLI Certified Practitioners' Resource Center Log In"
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
	if userName = "" then userName = Request.Cookies (Application("contactCookie"))("email")
	if userName <> "" then onLoad = "document.passAccess.passWord.focus();"
	
	Response.Cookies (Application("contactCookie"))("email") = userName
	Response.Cookies (Application("contactCookie")).Expires = DATE() + 365

	Set rsDB = Server.CreateObject("ADODB.Recordset")
	
	if Request.Form("check") = "true" then ' look up the userName and passWord submitted
		SQL = "SELECT account.ID, account.accountType, account.firstName, account.lastName, groupInfo.orderTypeID FROM account LEFT JOIN groupInfo ON account.ID=groupInfo.ID WHERE (account.email = '" & userName & "' AND account.password = '" & passWord & "') AND activeRecord=true AND (accountType>0 AND accountType<3);"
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
			session("orderTypeID") = 0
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
				session("orderTypeID") = rsDB("orderTypeID")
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
	if noAccount then msgText = "<font color='#990000'><b>No account could be found with the username and password you entered</font></b><br>&nbsp;"
	if msgText <> "" then msgText = msgText & "<br><b>Please try again, " & application("webmasterLink") & "<br>or <a href='account_login_help.asp' class='linkMed'>click here to have us email your password to you</a></b>"
	
	if Request.QueryString("es") = "true" then ' account_login_help.asp
		msgText = "<b>Your password has been emailed to " & Request.Cookies(Application("contactCookie"))("email") & " <font color='#009900'>successfully</font></b><br>&nbsp;"
	end if	
%>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<script language="JavaScript">
<!--
    if (top != self){ top.location.href = "account_login.asp"; } // check for frames
    if (self != parent){ parent.location.href = "account_login.asp"; } // check for frames
 -->
</script>

<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<title>CLI - Site info about people - seminars - the L-BL Inventories - articles</title>
<!--#include virtual="/includes/stylesheet.asp" -->
</head>

<body onLoad="<%=onLoad%>">
<!--#include virtual="/includes/banner_cprc.asp" -->
    
    <div id="main_content">
<!--#include virtual="/includes/nav_cprc_login.asp" -->

<div id="center_content_fill_with_sidebar">
<h1>CLI Certified Practitioners' Resource Center Log In</h1>
<%
	extraTitle = ""
	if task = "request" then extraTitle = ": Study Group Request"
%>
<form method="post" action="<%=frameName%>_login.asp" id="passAccess" name="passAccess">
  <p>
  <input type="hidden" name="check" value="true">
  <input type="hidden" name="task" value="<%=task%>">
  <input type="hidden" name="groupCode" value="<%=groupCode%>">
  <%
	call displayMsg(msgText) ' ../ssi/functions_extras
	
	if task <> "" and task <> "request" then ' customer login - banner link
		msgText = "<b>Enter your email address and password to login and recall your account</b><br>&nbsp;"
		Response.Write(" & msgText & ")
	end if
	
'	if msgText = "" then ' first time to page
	'	Response.Write("<b>Have you ordered from the " & application("companyName") & " before?</b>")
	'	Response.Write("<b>Have you used the " & application("companyName") & " in the past?</b>")
	'	Response.Write("<b>Are you a group leader or existing " & application("companyName") & " customer?</b>")
	'	Response.Write("<b>Do you have a password to log in to the " & application("companyName") & " system?</b>")
		Response.Write("<b>Are you a Certified Practitioner who has used the online " & application("companyInitials") & " Resource Center before?</b>" & chr(10))

'		No		
		Response.Write("<p><font color='#cc0000'><b>No</b></font>,&nbsp;<img src='/images/logo_cli_gradient.jpg' border='0' style='float:right;'>")
'		if task = "request" then 
			Response.Write("<a href='group_request.asp' class='linkMed'>click here to create a new account</a>")
'			else
'				Response.Write("<a href='account_edit.asp?ID=0' class='linkMed'>click here to create a new account</a>")
'		end if
		
'		Yes		
		Response.Write("<p><font color='#009900'><b>Yes</b></font>, I can enter my email address and password to log in and recall my account.")
		
		
'	end if
%>
  <table width="50%" border="0">
      <tr>
        <td>Email Address:</td>
        <td><input class="passAccessTextFormat" type="text" name="userName" value="<%=userName%>" size="24" /></td>
      </tr>
      <tr>
        <td>Password:</td>
        <td><input class="passAccessTextFormat" type="password" name="passWord" size="24" /></td>
      </tr>
    </table>
    <p>
      <input type="submit" class="submit" value="Log In" id="submit1" name="submit1">
    <p> If your password is no longer available, we can email it to you.<br />
      <img src="/images/spacer.gif" alt="" width="18" height="18" /><img src="/images/nav_dot.gif" alt="" width="10" height="18" /> <a href="account_login_help.asp?task=<%=task%>" class="linkMed">Click here to request your password from the Institute</a></p>
    <p><font color="#CC9900"><b>Other</b></font>, I cannot recall my email address and password or I was never assigned one.<br>
    <img src="/images/spacer.gif" width="18" height="18" /><img src="/images/nav_dot.gif" alt="" width="10" height="18" /> <a href="group_request.asp" class="linkMed">Click here to create a new account.</a></p>
</form>

</div>

        


    <div style=" clear:both;"></div>
    </div><!--end of main content-->
 

     <div id="footer">
    	<div class="footer_links"> 
        <a href="#">About us</a>
         <a href="#">Privacy policy</a> 
        <a href="#">Contact us</a></div>
    
    
  </div>  
 
   

</div> <!--end of main container-->
</body>
</html>

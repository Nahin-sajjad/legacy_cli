<%
'	ver 1/21/2007
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->
<!-- getMemberIDfromGroupCode -->

<!--#include virtual='/ssi/functions_record_display.asp'-->
<!-- getGroupLeaderName() & getGroupLeaderEmail() -->

<!--#include virtual='/ssi/functions_formatting.asp'-->
<%
	
'	+++++	Define page vars
	extraWidth = 10
	tableWidth = 680 - extraWidth
	colSpan = 2
	
	emailTableWidth = 590 ' allow 5 px for each side frame
	emailColSpan = 2
	
	pageTitle = "Group Tools"
	basePageTitle = "<a href='account.asp' class='linkHeading'>ASI Group Resource Center:</a>&nbsp;"
	
	Set rsDB = Server.CreateObject("ADODB.RecordSet")
	
	processForm = checkNull(Request.Form("processForm"),"t/f")
	
	groupCode = Request.QueryString("gc")
	if session("passAccess") and groupCode = "" and isNumeric(session("memberGroupCode")) then groupCode = session("memberGroupCode")
	if not session("passAccess") then groupCode = session("memberGroupCode")
	if processForm then groupCode = checkNull(Request.Form("groupCode"),"long")
			
'	Response.Write("<br>groupCode=" & groupCode)
'	Response.Flush			
	if groupCode = "" or not isNumeric(groupCode) then
		Set rsDB = nothing
'		Response.Redirect("account.asp?msgCode=9&search=hold")
	end if
			
	select case Request.QueryString("task")
		case "close"
			pageTitle = "Seminar request submission"
			msgText = "<big>Thank you for requesting seminar information from the ASI."
			msgText = msgText & "<br>&nbsp;<br>Your request has been sent successfully and we will reply promptly.</big><br>"
		
		case "emailPass"
		
		case "autoEmails" ' Group instructions and login codes
			leaderID = getMemberIDfromGroupCode(groupCode) ' functions_extras
			leaderName = getGroupLeaderName("",leaderID) ' functions_record_display
			if isNull(leaderName) or leaderName = "" then leaderName = "No leader name on file"
			leaderEmail = getGroupLeaderEmail(leaderID) ' functions_record_display
			leaderPhone = getGroupLeaderPhone(leaderID) ' functions_record_display
			
			emailLeaderSample = checkNull(Request.Form("emailLeaderSample"),"t/f") ' display email
			emailLeaderInfo = checkNull(Request.Form("emailLeaderInfo"),"t/f") ' email email
				
			emailUserSample = checkNull(Request.Form("emailUserSample"),"t/f")
			emailUserInfo = checkNull(Request.Form("emailUserInfo"),"t/f") ' email email
				
			if processForm then ' send emails
'				get leaderPassword
				leaderPassword = ""
				rsDB.Open "SELECT account.password FROM account WHERE ID=" & leaderID, recordsConn, 1, 1
				if not rsDB.bof and not rsDB.eof then leaderPassword = rsDB("password")
				rsDB.Close
		
'				Get group log info
		'		SQL = "SELECT info.* FROM info WHERE groupCode=" & groupCode
				SQL = "SELECT info.*, infoInfo.* FROM info INNER JOIN infoInfo ON info.logID = infoInfo.logID WHERE groupCode=" & groupCode
				rsDB.Open SQL, logConn,0,1
				if rsDB.BOF and rsDB.EOF then ' no record found
					rsDB.Close
					set rsDB = Nothing
					Response.Redirect("account.asp?msgCode=10&search=hold")		
				end if	
					
				dateCollected = rsDB("dateCollected")
		'		dateClosed = rsDB("dateClosed")
				dateEnd = rsDB("dateEnd") ' estimated close date
	
				groupName = rsDB("groupName")
				userName = rsDB("userName")
				password = rsDB("password")
								
				asiAllowed = rsDB("asiAllowed") ' a group username / password will allow inventory access
				oasiAllowed = rsDB("oasiAllowed") ' a group username / password will allow inventory access
				assetAllowed = rsDB("assetAllowed") ' a group username / password will allow inventory access
				resultsAccess = rsDB("resultsAccess") ' a user from this group can view and print their results

				asiUsers = rsDB("asiUsers")
				oasiUsers = rsDB("oasiUsers")
				assetUsers = rsDB("assetUsers")
						
				rsDB.close
		
				block6Data = "<tr><td colspan='" & emailColSpan & "'><b>More information and detailed instructions:</b></td></tr>" & chr(10)		
			'	FAQ link
				block6Data = block6Data & "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
				block6Data = block6Data & "<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & getUrl() & "instruments/faq_asi.asp' class='linkMed'>Answers to Frequently Asked Questions</a>."
				block6Data = block6Data & "</td></tr>" & chr(10)
			'	Web based 'simple' instructions link
				block6Data = block6Data & "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
				block6Data = block6Data & "<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & getUrl() & "instruments/usingtheASI.asp' class='linkMed'>Simple web site based instructions for using an ASI Inventory</a>."
				block6Data = block6Data & "</td></tr>" & chr(10)
		
			'	Inventory help document
				block6Data = block6Data & "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
				block6Data = block6Data & "<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & getUrl() & application("documentsFolder") & "/instructions_for_taking_inventories.pdf' class='linkMed'>Detailed instructions for using an ASI Inventory</a>. (Adobe .pdf format)"
				block6Data = block6Data & "</td></tr>" & chr(10)

			'	ASI help link
			'	if activeAsi then
	'				block6Data = block6Data & "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
	'				block6Data = block6Data & "<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & getUrl() & application("documentsFolder") & "/instructions_for_taking_asi.pdf' class='linkMed'>Instructions for taking the Individual Inventory (ASI)</a>. (Adobe .pdf format)"
	'				block6Data = block6Data & "</td></tr>" & chr(10)
			'	end if
			'	OASI help link
			'	if activeOasi then
	'				block6Data = block6Data & "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
	'				block6Data = block6Data & "<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & getUrl() & application("documentsFolder") & "/instructions_for_taking_oasi.pdf' class='linkMed'>Instructions for taking the Organizational Inventory (OASI)</a>. (Adobe .pdf format)"
	'				block6Data = block6Data & "</td></tr>" & chr(10)
			'	end if
			'	ASSET help link
			'	if activeAsset then
	'				block6Data = block6Data & "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
	'				block6Data = block6Data & "<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & getUrl() & application("documentsFolder") & "/instructions_for_taking_asset.pdf' class='linkMed'>Instructions for taking the Situational Evaluation Technique (ASSET)</a>. (Adobe .pdf format)"
	'				block6Data = block6Data & "</td></tr>" & chr(10)
			'	end if
				
'				+++++	Create group leader welcome email
				emailOKleader = false
				if emailLeaderSample then emailLeaderInfo = false ' do not send email
				if emailLeaderInfo or emailLeaderSample then ' email requested
					emailLeaderSample = true ' display email when emailed
					autoLeaderEmailTitleHtml = "<tr><td colspan='" & emailColSpan & "'><b>Group " & groupCode & " Leader Introduction</b><br>&nbsp;</td></tr>" & chr(10)
					
					a1 = "Hello " & leaderName & ","
					a2 = "<br>&nbsp;<br>Your group has been approved and is ready for you to access."
					a3 = "<br>&nbsp;<br>**This is a private email for Group Leaders only and should not be forwarded to participants.**"
					a4 = "<br>The log-in codes for your group are contained in this email, but detailed instructions for your participants including their username & password will also be emailed under seperate cover."
					a5 = "<br>&nbsp;<br><b>Group number " & groupCode & "</b>"
					a6 = "<br>Group Name: " & groupName
					a7 = "<br>Participant log in username: " & userName
					a8 = "<br>Participant log in password: " & password
					aHtml = a1 & a2 & a3 & a4 & a5 & a6 & a7 & a8
					aHtml = "<tr><td colspan='" & emailColSpan & "'>" & aHtml & "</td></tr>" & chr(10) & getBlockCrLfHtml(emailColSpan)
					
					b1 = "<b>Inventory Access:</b>"
					if asiAllowed then b2 = "<br>ASI Access is allowed"
					if oasiAllowed then b3 = "<br>OASI Access is allowed"
					if assetAllowed then b4 = "<br>ASSET Access is allowed"
					if resultsAccess then b5 = "<br>Participants may view their results online"
					if resultsAccess then b5 = b5 & "<br>This group is scheduled to be open from " & dateCollected & " to " & dateEnd
					
					b6 = "<br>&nbsp;<br><b>Expected Number of Participants:</b>"
					b7 = "<br>ASI's: " & asiUsers
					b8 = "<br>OASI's: " & oasiUsers
					b9 = "<br>ASSSET's: " & assetUsers
					bHtml = b1 & b2 & b3 & b4 & b5 & b6 & b7 & b8 & b9
					bHtml = "<tr><td colspan='" & emailColSpan & "'>" & bHtml & "</td></tr>" & chr(10) & getBlockCrLfHtml(emailColSpan)
					
					c1 = "<b>Requested records upon group closure:</b>"
					c2 = "<br><ul><li>Group composite graph</li>"
					c3 = "<li>Male composite graph</li>"
					c4 = "<li>Female composite graph</li>"
					c5 = "<li>....more...</li>"
					c6 = "</ul>"
					cHtml = c1 & c2 & c3 & c4 & c5 & c6
					cHtml = "<tr><td colspan='" & emailColSpan & "'>" & cHtml & "</td></tr>" & chr(10)' & getBlockCrLfHtml(emailColSpan)
					cHtml = "" ' not developed yet
					
					d1 = ""'A group summary report will automatically be emailed to you each Monday.  Included in the email will be a list of all records that have been submitted by participants from the group. Additionally, once you receive your intial report, you do have the capability to run a group summary report at any time by clicking on the link at the bottom of the page."
					d2 = "<br><b>ASI Research Center:</b>"
					d3 = "<br>A link to log into the ASI Research Center is also included at the bottom of each group summary report.  The ASI Research Center allows a group leader access to information about their group and the ASI knowledge base."
					d4 = "<br>&nbsp;<br>Group Leader log in username: " & leaderEmail
					d5 = "<br>Group Leader log in password: " & leaderPassword
					d6 = "<br>&nbsp;<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<a href='http://assess.connectiveleadership.com/tools/account_login.asp?task=login' class='linkMed'><img src='" & getServerImageUrl() & "images/system/icon_system_intranet.gif' width='18' height='18' border='0'>&nbsp;<b>Click here to log into the ASI Research Center</b></a><br>&nbsp;"
					dHtml = d1 & d2 & d3 & d4 & d5 & d6
					dHtml = "<tr><td colspan='" & emailColSpan & "'>" & dHtml & "</td></tr>" & chr(10) & getBlockCrLfHtml(emailColSpan)

					eHtml = block6Data & getBlockCrLfHtml(emailColSpan)

					f1 = "If you have any questions, please feel free to contact the Institute."
					f2 = "<br>&nbsp;<br>" & getAddressBlock()
					fHtml = f1 & f2
					fHtml = "<tr><td colspan='" & emailColSpan & "'>" & fHtml & "</td></tr>" & chr(10) & getBlockCrLfHtml(emailColSpan)

'					+++++	Assemble page to email to the site manager
					autoLeaderEmailSubject = Application("companyInitials") & " Group " & groupCode & " Leader Introduction"
					autoLeaderEmailMessage  = getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & autoLeaderEmailTitleHtml & aHtml & bHtml & cHtml & dHtml & eHtml & fHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()
'					Response.Write ( autoLeaderEmailMessage )
				end if ' emailLeaderSample
				
				if emailLeaderInfo then 
'					+++++	Email copy to the group leader
					if sendEmail(leaderEmail,Application("mainEmail"),autoLeaderEmailSubject,autoLeaderEmailMessage,0) then emailOKleader = true ' ssi/functions_formatting
		
'					+++++	Email copy to the site admin
					call sendEmail(application("adminEmail"),makeValidEmail(leaderEmail),autoLeaderEmailSubject,autoLeaderEmailMessage,0) ' ssi/functions_formatting			
			'		call sendEmail(Application("mainEmail"),makeValidEmail(leaderEmail),autoLeaderEmailSubject,autoLeaderEmailMessage,0) ' ssi/functions_formatting
				end if
				
				
'				+++++	Create email for participant Using the ASI
				emailOKuser = false
				if emailUserSample then emailUserInfo = false ' do not send email
				if emailUserInfo or emailUserSample then ' email requested
					emailUserSample = true ' display email when emailed
					autoUserEmailTitleHtml = "<tr><td colspan='" & emailColSpan & "'><b>Using an Inventory online as part of group " & groupCode & "</b><br>&nbsp;</td></tr>" & chr(10)
					
					a1 = "Here is the information needed to use an Achieving Styles Inventory online as part of the '" & groupName & "' group for group leader " & leaderName & "."
					a2 = "<br>&nbsp;<br>Enter these <b>log in codes</b> to use an Inventory online as part of group " & groupCode & ":"
					a3 = "<br>Username: " & userName
					a4 = "<br>Password: " & password
					a5 = "<br>&nbsp;<br>Participants in this group can <a href='http://assess.connectiveleadership.com/instruments/login_inventory.asp?passLevel=inventory' class='linkMed'>use this link to go directly to the log in page</a> on the Achieving Styles Institute website."
					a6 = " This group <b>will be open from " & dateCollected & " to " & dateEnd & "</b> so please complete the Inventory in this time period."
					aHtml = a1 & a2 & a3 & a4 & a5 & a6
					aHtml = "<tr><td colspan='" & emailColSpan & "'>" & aHtml & "</td></tr>" & chr(10) & getBlockCrLfHtml(emailColSpan)
					
					bHtml = block6Data & getBlockCrLfHtml(emailColSpan)
					
					cHtml = c1 & c2 & c3 & c4 & c5 & c6
					cHtml = "<tr><td colspan='" & emailColSpan & "'>" & cHtml & "</td></tr>" & chr(10)' & getBlockCrLfHtml(emailColSpan)
					cHtml = ""

'					Participants are encouraged to contact their leader not the ASI directly		
					d1 = "If you have any questions, please feel free to contact me, " & leaderName & ", by phone at " & leaderPhone & " or by email at <a href='mailto:" & leaderEmail & "' class='linkMed'>" & leaderEmail & "</a>."
				'	d2 = "<br>&nbsp;<br>" & getAddressBlock()
					d2 = ""'<br>&nbsp;<br>Thank you,<br>" & leaderName ' ASI Group Development<br>&nbsp;<br>"
					
					dHtml = d1 & d2
					dHtml = "<tr><td colspan='" & emailColSpan & "'>" & dHtml & "</td></tr>" & chr(10) & getBlockCrLfHtml(emailColSpan)

'					+++++	Assemble page to email to the site manager
					autoUserEmailSubject = Application("companyInitials") & ": Using an Inventory Online as part of a group"
					autoUserEmailMessage  = getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & autoUserEmailTitleHtml & aHtml & bHtml & cHtml & dHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()
'					Response.Write ( autoUserEmailMessage )
				end if
				
				if emailUserInfo then
'					+++++	Email copy to the group leader
					if sendEmail(leaderEmail,Application("mainEmail"),autoUserEmailSubject,autoUserEmailMessage,0) then emailOKuser = true ' ssi/functions_formatting
		
'					+++++	Email copy to the site admin
					call sendEmail(application("adminEmail"),makeValidEmail(leaderEmail),autoUserEmailSubject,autoUserEmailMessage,0) ' ssi/functions_formatting			
			'		call sendEmail(Application("mainEmail"),makeValidEmail(leaderEmail),autoUserEmailSubject,autoUserEmailMessage,0) ' ssi/functions_formatting		
				end if

			end if ' processForm
			
	end select
	
	if emailOKleader then msgText = msgText & "<br><img src='../images/system/icon_check.gif' width='18' height='18'>&nbsp;The group leader overview information has been emailed <font color='#009900'>successfully</font>."
	if emailOKuser then msgText = msgText & "<br><img src='../images/system/icon_check.gif' width='18' height='18'>&nbsp;The group participant information has been emailed <font color='#009900'>successfully</font>."
	if msgText <> "" then msgText = msgText & "<br>&nbsp;"
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>
<meta name="description" content>
<meta name="keywords" content>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background="../images/background.gif">

<!--#include virtual='/ssi/banner_cprc.asp'-->

<div align="center"><center>
<table class="tableStyle1i" width="<%=tableWidth+extraWidth%>" cellpadding="0" cellspacing="0">
  <tr>
    <td align="left" height="26"><%=basePageTitle%><%=pageTitle%></td>
    <td align="right"><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2i" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
   <!--begin inner frame open-->
  <tr>
	<td>
	<table class="fontMed" width="100%" border="0" cellpadding="0" cellspacing="0">
	<!--end inner frame open-->
  <tr>
	<td width="<%=tableWidth%>"><img src="../images/spacer.gif" width="<%=tableWidth%>" height="1"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>" align="center"><%=msgText%></td>
  </tr>
<%
	select case Request.QueryString("task")
		case "emailPass" ' Group instructions and login codes
%>			
			<form method="post" action="group_tools.asp?task=emailPass" name="editForm">
			<input type="hidden" name="processForm" value="true">
			<input type="hidden" name="groupCode" value="<%=groupCode%>">
			
			<tr>
				<td colspan="<%=colSpan%>">This Feature coming soon</td>
			</tr>
			<tr>
				<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
			</tr>
			<tr>
				<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
			</tr><!--			<tr>				<td colspan='<%=colSpan%>' align='center'><input type='submit' class='submit' name='s1' value='Send The Selected Emails'></td>			</tr>-->

			</form>
<%
		case "autoEmails" ' Group instructions and login codes
%>			
			<form method="post" action="group_tools.asp?task=autoEmails" name="editForm">
			<input type="hidden" name="processForm" value="true">
			<input type="hidden" name="groupCode" value="<%=groupCode%>">
			
			<tr>
				<td colspan="<%=colSpan%>">Automatically email information to group #<%=groupCode%> leader <%=leaderName%> at <%=leaderEmail%>.</td>
			</tr>
			<tr>
				<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
			</tr>
			<tr>
				<td colspan="<%=colSpan%>"><input type="checkBox" name="emailLeaderInfo" value="true" <%if emailLeaderInfo then Response.Write(" checked")%>> <b>Yes, Send the Group Leader Introduction email</b>
				<br>This email welcomes the group leader to the ASI and notifies them that the group is set up and ready to use.  Access codes the group leader needs to log into the ASI Resource Center are contained in this email as well as links to other helpful documents and instructions. This email is intended for group leaders only and not individual participants.
				<br><input type="hidden" name="emailLeaderSample" value="false"><a href="javascript:document.editForm.emailLeaderSample.value='true';document.editForm.submit();" class="linkMed"><img src="../images/nav_dot.gif" border="0" WIDTH="10" HEIGHT="18">&nbsp;Display a sample of this email without emailing it</a></td>
			</tr>
			<tr>
				<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="16"></td>
			</tr>
			<tr>
				<td colspan="<%=colSpan%>"><input type="checkBox" name="emailUserInfo" value="true" <%if emailUserInfo then Response.Write(" checked")%>> <b>Yes, Send Instructions for Using An Inventory Online and login codes</b>
				<br>This email contains instructions for using an inventory online. The Username and Password needed by participants to log in and use an inventory online as part of a pre-paid group are contained in this email.  This email is sent to the group leader and the group leader can then forward it to the participants in their group.
				<br><input type="hidden" name="emailUserSample" value="false"><a href="javascript:document.editForm.emailUserSample.value='true';document.editForm.submit();" class="linkMed"><img src="../images/nav_dot.gif" border="0" WIDTH="10" HEIGHT="18">&nbsp;Display a sample of this email without emailing it</a></td>
			</tr>
			<tr>
				<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
			</tr>
			<tr>
				<td colspan="<%=colSpan%>"><img src="../images/system/icon_system_keywords.gif" width="18" height="18">&nbsp;<a href="group_tools.asp?task=emailPass" class="linkMed">Email a participant in this group the ID# required to log in and view their results.</a></td>
			</tr>
			<tr>
				<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
			</tr>
			<tr>
				<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
			</tr>
			<tr>
				<td colspan="<%=colSpan%>" align="center"><input type="submit" class="submit" name="s1" value="Send The Selected Emails to <%=leaderEmail%>"></td>
			</tr>

			</form>
<%
	end select
	
%>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  	<!--begin inner frame close-->
	</table>
	</td>
  </tr><!--end inner frame close-->
</table>
</center></div>

</form>
<%

	if emailLeaderSample then Response.Write ("<p align='center' class='fontMed'><b>Email subject:&nbsp;" & autoLeaderEmailSubject & "</b></p>" & autoLeaderEmailMessage)
	if emailUserSample then Response.Write ("<p align='center' class='fontMed'><b>Email subject:&nbsp;" & autoUserEmailSubject & "</b></p>" & autoUserEmailMessage)

	noBack = true
	noHome = true
%>
<!--#include virtual='/ssi/footer.asp'-->

<img src="../images/spacer.gif" width="1" height="400">

</body>
</html>

<%
'	ver 1/21/2007
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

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
	dim allBlockData, cbno, totCbNo, chkedCbTot, createBlockCnt, emailAddr, resultsAccess
	allBlockData = ""
	cbno=0
	createBlockCnt = 0
	
	emailTableWidth = 590 ' allow 5 px for each side frame
	emailColSpan = 2
	
	pageTitle = "CLI Emails and Notices"'"Group Tools"
	basePageTitle = "<a href='account.asp' class='linkHeading'>CLI Certified Practitioners' Resource Center:</a>&nbsp;"
	
	Set rsDB = Server.CreateObject("ADODB.RecordSet")
	
	processForm = checkNull(Request.Form("processForm"),"t/f")
	
	groupCode = Request.QueryString("gc")
	thisTask = Request.QueryString("task")
	if session("passAccess") and groupCode = "" and isNumeric(session("memberGroupCode")) then groupCode = session("memberGroupCode")
	if not session("passAccess") then groupCode = session("memberGroupCode")
	if processForm then groupCode = checkNull(Request.Form("groupCode"),"long")
			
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
				
			emailFPSample = checkNull(Request.Form("emailUserSample"),"t/f")
			emailFPInfo = checkNull(Request.Form("emailUserInfo"),"t/f") ' email email
			s1 = Request.Form("s1") 'submital for emails
				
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

				fpUserName = rsDB("fpUserName")
				fpPassword = rsDB("fpPassword")
				evaluatorCount = getEvaluatorCount(groupCode,0) '-1 not a 360 group
								
				asiAllowed = rsDB("asiAllowed") ' a group username / password will allow inventory access
				oasiAllowed = rsDB("oasiAllowed") ' a group username / password will allow inventory access
				assetAllowed = rsDB("assetAllowed") ' a group username / password will allow inventory access
				resultsAccess = rsDB("resultsAccess") ' a user from this group can view and print their results

				asiUsers = rsDB("asiUsers")
				oasiUsers = rsDB("oasiUsers")
				assetUsers = rsDB("assetUsers")
				asi360Users = rsDB("asi360Users")
						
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
					a3 = "<br>&nbsp;<br>**This is a private email for Certified Practitioners only and should not be forwarded to participants.**"
					a4 = "<br>The log-in codes for your group are contained in this email, but detailed instructions for your participants including their username & password will also be emailed under separate cover."
					a5 = "<br>&nbsp;<br><b>Group number " & groupCode & "</b>"
					a6 = "<br>Group Name: " & groupName
					a7 = "<br>&nbsp;<br>Participant log in username: " & userName
					a8 = "<br>Participant log in password: " & password
					if evaluatorCount > -1 then '-1 = not a 360 group
						a8 = a8 & "<br>&nbsp;"
						a8 = a8 & "<br>Focal person log in username: " & fpUserName
						a8 = a8 & "<br>Focal person log in password: " & fpPassword
					end if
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
					b10 = "<br>360's: " & asi360Users
					bHtml = b1 & b2 & b3 & b4 & b5 & b6 & b7 & b8 & b9 & b10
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
					d2 = "<br><b>ASI Certified Practitioners' Resource Center:</b>"
					d3 = "<br>A link to log into the ASI Certified Practitioners' Resource Center is also included at the bottom of each group summary report.  The ASI Certified Practitioners' Resource Center allows a group leader access to information about their group and the ASI knowledge base."
					d4 = "<br>&nbsp;<br>Group Leader log in username: " & leaderEmail
					d5 = "<br>Group Leader log in password: " & leaderPassword
					d6 = "<br>&nbsp;<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<a href='http://assess.connectiveleadership.com/tools/account_login.asp?task=login' class='linkMed'><img src='" & getServerImageUrl() & "images/system/icon_system_intranet.gif' width='18' height='18' border='0'>&nbsp;<b>Click here to log into the ASI Certified Practitioners' Resource Center</b></a><br>&nbsp;"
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
'					call sendEmail(application("adminEmail"),makeValidEmail(leaderEmail),autoLeaderEmailSubject,autoLeaderEmailMessage,0) ' ssi/functions_formatting			
'			'		call sendEmail(Application("mainEmail"),makeValidEmail(leaderEmail),autoLeaderEmailSubject,autoLeaderEmailMessage,0) ' ssi/functions_formatting
				end if
				
				
'				+++++	Create email for focal person Using the ASI
				if evaluatorCount > -1 then '-1 = not a 360 group
					emailOKFP = false
					if emailFPSample then emailFPInfo = false ' do not send email
					if emailFPInfo or emailFPSample then ' email requested
						emailFPSample = true ' display email when emailed
						autoUserEmailTitleHtml = "<tr><td colspan='" & emailColSpan & "'><b>Using an Inventory Online as the focal person of the group " & groupCode & "</b><br>&nbsp;</td></tr>" & chr(10)
						
						a1 = "Here is the information needed as the <b>focal person</b> to use an Achieving Styles Inventory online as part of the '" & groupName & "' group for group leader " & leaderName & "."
						a2 = "<br>&nbsp;<br>Enter these <b>log in codes</b> to use an Inventory online as part of group " & groupCode & ":"
						a3 = "<br>Username: " & fpUserName
						a4 = "<br>Password: " & fpPassword
						a5 = "<br>&nbsp;<br>The focal person in this group can <a href='http://assess.connectiveleadership.com/instruments/login_inventory.asp?passLevel=inventory' class='linkMed'>use this link to go directly to the log in page</a> on the Connective Leadership Institute website."
						a6 = " This group <b>will be open from " & dateCollected & " to " & dateEnd & "</b> so please complete the Inventory in this time period."
						aHtml = a1 & a2 & a3 & a4 & a5 & a6
						aHtml = "<tr><td colspan='" & emailColSpan & "'>" & aHtml & "</td></tr>" & chr(10) & getBlockCrLfHtml(emailColSpan)
						
						bHtml = block6Data & getBlockCrLfHtml(emailColSpan)
						
						cHtml = c1 & c2 & c3 & c4 & c5 & c6
						cHtml = "<tr><td colspan='" & emailColSpan & "'>" & cHtml & "</td></tr>" & chr(10)' & getBlockCrLfHtml(emailColSpan)
						cHtml = ""

	'					Focal persons are encouraged to contact their leader not the ASI directly		
						d1 = "If you have any questions, please feel free to contact me, " & leaderName & ", by phone at " & leaderPhone & " or by email at <a href='mailto:" & leaderEmail & "' class='linkMed'>" & leaderEmail & "</a>."
					'	d2 = "<br>&nbsp;<br>" & getAddressBlock()
						d2 = ""'<br>&nbsp;<br>Thank you,<br>" & leaderName ' ASI Group Development<br>&nbsp;<br>"
						
						dHtml = d1 & d2
						dHtml = "<tr><td colspan='" & emailColSpan & "'>" & dHtml & "</td></tr>" & chr(10) & getBlockCrLfHtml(emailColSpan)

	'					+++++	Assemble page to email to the site manager
						autoFPEmailSubject = Application("companyInitials") & ": Using an Inventory Online as the focal person of the group"
						autoFPEmailMessage  = getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & autoUserEmailTitleHtml & aHtml & bHtml & cHtml & dHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()
	'					Response.Write ( autoUserEmailMessage )
					end if
					
					if emailFPInfo then
	'					+++++	Email copy to the group leader
						if sendEmail(leaderEmail,Application("mainEmail"),autoFPEmailSubject,autoFPEmailMessage,0) then emailOKFP = true ' ssi/functions_formatting
			
	'					+++++	Email copy to the site admin
	'					call sendEmail(application("adminEmail"),makeValidEmail(leaderEmail),autoFPEmailSubject,autoUserEmailMessage,0) ' ssi/functions_formatting			
	'					call sendEmail(Application("mainEmail"),makeValidEmail(leaderEmail),autoFPEmailSubject,autoUserEmailMessage,0) ' ssi/functions_formatting		
					end if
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
					a5 = "<br>&nbsp;<br>Participants in this group can <a href='http://assess.connectiveleadership.com/instruments/login_inventory.asp?passLevel=inventory' class='linkMed'>use this link to go directly to the log in page</a> on the Connective Leadership Institute website."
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
'					call sendEmail(application("adminEmail"),makeValidEmail(leaderEmail),autoUserEmailSubject,autoUserEmailMessage,0) ' ssi/functions_formatting			
'					call sendEmail(Application("mainEmail"),makeValidEmail(leaderEmail),autoUserEmailSubject,autoUserEmailMessage,0) ' ssi/functions_formatting		
				end if

			end if ' processForm
			
	end select
	
	if s1 <> "" and not (emailOKleader or emailOKuser) then
		msgText = msgText & "<br><font color='red'><b>No information was emailed. Please select the check boxes to email information."
	end if
	if emailOKleader then msgText = msgText & "<br><img src='../images/system/icon_check.gif' width='18' height='18'>&nbsp;The group leader overview information has been emailed <font color='#009900'>successfully</font>."
	if emailOKFP then msgText = msgText & "<br><img src='../images/system/icon_check.gif' width='18' height='18'>&nbsp;The group focal person information has been emailed <font color='#009900'>successfully</font>."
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
			rCount = 0 ' define global variable

			SQL = "SELECT info.*, infoInfo.* FROM info INNER JOIN infoInfo ON info.logID = infoInfo.logID WHERE groupCode=" & groupCode
			rsDB.Open SQL, logConn,0,1
			if not rsDB.EOF then 'records found
				resultsAccess = rsDB("resultsAccess") ' a user from this group can view and print their results
			else
				resultsAccess = false
			end if
			rsDB.Close

				'check if submitting form without selecting any participants to email
			if Request.Form("s2") <> "" then
				totCbNo = Request.Form("totCbNo")
				if not isNumeric(totCbNo) then totCbNo = 0
				totCbNo = CInt(totCbNo)
				chkedCbTot = 0
				iCbNo = 1
				'check to see if a selection was made
				do while iCbNo <= totCbNo
					if Request.Form("cb" & iCbNo) <> "" then
						chkedCbTot = 1
						exit do
					end if
					iCbNo = iCbNo + 1
					if iCbNo > 1000 then exit do
				loop
			else
				chkedCbTot = -1 'first time through
			end if
			
		'	++++++++++++++++++++++++++++++++++++++++
		'	+++++	Create block1Data, group log and leader info
			block1Data = getBlockHtmlOpenTable(emailTableWidth,"") & groupInfo & getBlockHtmlCloseTable()' & "&nbsp;"

		'	++++++++++++++++++++++++++++++++++++++++++
		'	+++++	Create block2Data, ASI info
			createBlockCnt = createBlockCnt + 1
			block2Data = createBlock("13R",emailTableWidth,emailColSpan)
			if rCount = 0 then block2Data = ""
			
		'	++++++++++++++++++++++++++++++++++++++++++
		'	+++++	Create block3Data, OASI info
			createBlockCnt = createBlockCnt + 1
			block3Data = createBlock("13O",emailTableWidth,emailColSpan)
			if rCount = 0 then block3Data = ""
			
		'	++++++++++++++++++++++++++++++++++++++++++
		'	+++++	Create block4Data, ASSET info
			createBlockCnt = createBlockCnt + 1
			block4Data = createBlock("13A",emailTableWidth,emailColSpan)
			if rCount = 0 then block4Data = ""

		'	++++++++++++++++++++++++++++++++++++++++++
		'	+++++	Create block5Data, composites info
			createBlockCnt = createBlockCnt + 1
			block5Data = createBlock("13C",emailTableWidth,emailColSpan)
			if rCount = 0 then block5Data = ""

		'	++++++++++++++++++++++++++++++++++++++++++
		'	+++++	Create block7Data, 360 evaluators
			createBlockCnt = createBlockCnt + 1
			block7Data = createBlock("13E",emailTableWidth,emailColSpan)
			if rCount = 0 then block7Data = ""

			if chkedCbTot = 0 then
				'no selections made
				errorhdr = "<br>&nbsp;<br><center><b><span style='font-size:18;color:red;'>You Must Select One Or More Participants To Email</span></b></center>"
			else
				'first time through or selections made
				errorhdr = ""
			end if

			blockhdr = "<center><b><span style='font-size:22;'>Email ID#'s For Participants Of Group " & groupCode
			blockhdr = blockhdr & "<br>To Review Their Results</span></b></center>"
			blockhdr = blockhdr & errorhdr
			completeReportPage = block1Data & blockhdr & block2Data & block3Data & block4Data & block5Data & block7Data
			allBlockData = block2Data & block3Data & block4Data & block5Data & block7Data
			allBlockData = replace(allBlockData," ","")
			emailList = completeReportPage
			emailList = emailList & "<br><center><input type='submit' value='Send email to the selected participants' class='submit' name='s2'>"
			emailList = emailList & "&nbsp;&nbsp;<input type='button' value='Back to Resource Center' class='submit' onclick='backToResCenter();'></center>"
			emailList = emailList & getBlockCrLfHtml(colSpan)
			set rsDB = Nothing
%>			
			<form method="post" action="group_tools.asp?task=emailPass&gc=<%=groupCode%>" name="editForm">
			<input type="hidden" name="processForm" value="true">
			<input type="hidden" name="groupCode" value="<%=groupCode%>">
			<!------------------------------------------------------------------------------------>			
			<tr>
				<td colspan="<%=colSpan%>">
					<%if allBlockData = "" then%>
					<b>There are no participants in this group to email</b>
					<%else%>
						<br><%=emailList%>
					<%end if%>
			<!------------------------------------------------------------------------------------>			
			<!------------------------------------------------------------------------------------>			
				</td>
			</tr>
			<tr>
				<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
			</tr>
			<tr>
				<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
			</tr>
			<!--<tr><td colspan='<%=colSpan%>' align='center'><input type='submit' class='submit' name='s1' value='Send The Selected Emails'></td></tr>-->
			<input type='hidden' name='totCbNo' value='<%=cbno%>'>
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
				<td colspan="<%=colSpan%>"><input type="checkBox" name="emailLeaderInfo" value="true" <%if emailLeaderInfo then Response.Write(" checked")%>> <b>Yes, Send the Group Leader Introduction Email</b>
				<br>This email welcomes the group leader to the ASI and notifies them that the group is set up and ready to use.  Access codes the group leader needs to log into the ASI Certified Practitioners' Resource Center are contained in this email as well as links to other helpful documents and instructions. This email is intended for Certified Practitioners only and not individual participants.
				<br><input type="hidden" name="emailLeaderSample" value="false"><a href="javascript:document.editForm.emailLeaderSample.value='true';document.editForm.emailUserInfo.value='false';document.editForm.submit();" class="linkMed"><img src="../images/nav_dot.gif" border="0" WIDTH="10" HEIGHT="18">&nbsp;Display a sample of this email without emailing it</a></td>
			</tr>
			<tr>
				<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="16"></td>
			</tr>
			<tr>
				<td colspan="<%=colSpan%>"><input type="checkBox" name="emailUserInfo" value="true" <%if emailUserInfo then Response.Write(" checked")%>> <b>Yes, Send Instructions for Using An Inventory Online and Login Codes</b>
				<br>This email contains instructions for using an inventory online. The Username and Password needed by participants to log in and use an inventory online as part of a pre-paid group are contained in this email.  This email is sent to the group leader and the group leader can then forward it to the participants in their group.
				<br><input type="hidden" name="emailUserSample" value="false"><a href="javascript:document.editForm.emailUserSample.value='true';document.editForm.emailLeaderInfo.value='false';document.editForm.submit();" class="linkMed"><img src="../images/nav_dot.gif" border="0" WIDTH="10" HEIGHT="18">&nbsp;Display a sample of this email without emailing it</a></td>
			</tr>
			<tr>
				<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
			</tr>
			<tr>
				<td colspan="<%=colSpan%>"><br><img src="../images/system/icon_system_keywords.gif" width="18" height="18">&nbsp;<a href="group_tools.asp?task=emailPass&gc=<%=groupCode%>" class="linkMed">Email a participant in this group the ID# required to log in and view their results.</a></td>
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
	if emailUserSample then
		'check if 360 group for focal person response
		if evaluatorCount > -1 then Response.Write ("<p align='center' class='fontMed'><b>Email subject:&nbsp;" & autoFPEmailSubject & "</b></p>" & autoFPEmailMessage)
		'participant response
		Response.Write ("<p align='center' class='fontMed'><b>Email subject:&nbsp;" & autoUserEmailSubject & "</b></p>" & autoUserEmailMessage)
	end if

	noBack = true
	noHome = true
%>
<!--#include virtual='/ssi/footer.asp'-->

<img src="../images/spacer.gif" width="1" height="400">

<%

	function createBlock(subLblVersion,subTableWidth,subColSpan)
		createBlock = "<!--createBlock1--><tr>" & chr(10)
		createBlock = createBlock & "<td width='60'></td>" & chr(10)
		createBlock = createBlock & "<td width='50'></td>" & chr(10)
		createBlock = createBlock & "<td width='200'></td>" & chr(10)
		createBlock = createBlock & "<td width='" & subTableWidth-490 & "'></td>" & chr(10)
		createBlock = createBlock & "<td width='140'></td>" & chr(10)
		createBlock = createBlock & "<td width='20'></td>" & chr(10)
		createBlock = createBlock & "<td width='20'></td></tr>" & chr(10)
		createBlock = createBlock & "</tr>" & chr(10) & "<!--endCreateBlock1-->"
		
		rCount = 0
		mCount = 0
		fCount = 0
		uCount = 0
			
		select case subLblVersion
			case "13R"
				lblTypeCode = "" ' used in fullNameLink group_user_edit.asp
				inventoryColor = "#9999cc" ' Use an ASI as the default
				lblInitials = "ASI"
				lblText = "Individual Inventory (ASI)"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.phoneNum "
				fromSQL = "FROM (contact INNER JOIN demog ON contact.ID = demog.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13R' AND activeRecord=true"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, instConn, 0,1
				
			case "13O"
				lblTypeCode = "" ' used in fullNameLink group_user_edit.asp
				inventoryColor = "#99ff99"
				lblInitials = "OASI"
				lblText = "Organizational Inventory (OASI)"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.phoneNum "
				fromSQL = "FROM (contact INNER JOIN demog ON contact.ID = demog.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13O' AND activeRecord=true"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, instConn, 0,1
	
			case "13E"
				lblTypeCode = "" ' used in fullNameLink group_user_edit.asp
				inventoryColor = application("graphColor360")
				lblInitials = "Evaluator"
				lblText = "Evaluator Inventory (13EM/13EF)"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.phoneNum "
				fromSQL = "FROM (contact INNER JOIN demog ON contact.ID = demog.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND (lblVersion = '13EM' OR lblVersion = '13EF') AND activeRecord=true"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, instConn, 0,1
			
			case "13A"
				lblTypeCode = "A" ' used in fullNameLink group_user_edit.asp
				inventoryColor = "#ffcc99"
				lblInitials = "ASSET"
				lblText = "Situational Evaluation Technique (ASSET)"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.assetTitle, contact.email, userInfo.phoneNum "
				fromSQL = "FROM contact INNER JOIN userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13A' AND activeRecord=true"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, assetConn, 0,1
					
			case "13C"
				lblTypeCode = "C" ' used in fullNameLink group_user_edit.asp
				inventoryColor = "#999999"
				lblInitials = "Composite"
				lblText = "Database Composite"
				selectSQL = "SELECT composites.lblVersion, composites.activeRecord, composites.compositeID, composites.title, composites.dateAdded AS lblDate "', composites.phoneNum "
				fromSQL = "FROM composites "
				whereSQL = "WHERE composites.groupCode=" & groupCode & " AND lblVersion = '13C' AND activeRecord=true"
				SQL = selectSQL & fromSQL & whereSQL & " ORDER BY dateAdded DESC" ' orderBy
				rsDB.Open SQL, comConn, 0,1
				
			case else
'				Error
			
		end select
		
		'dim Count360
		'Count360 = getEvaluatorCount(groupCode,0) '-1 not a 360 group
		'if not rsDB.EOF and not rsDB.BOF and Count360 > -1 then ' records found
		if not rsDB.EOF and not rsDB.BOF then ' records found
			lblVersion = rsDB("lblVersion") ' 13R (ASI), 13O (OASI), 13A ASSET, 13F,13M,13G, 13FO, 13MO, 13GO, 13C db comp.
			
			rowFormat = "tableFont"
			while not rsDB.EOF ' display records
				emailLink = "<font color='red'>No Email</font>"
				emailAddr = ""
				phoneNum = "&nbsp;"
				lblDate = setDate(rsDB("lblDate"))
			
				if lblVersion = "13C" then 
					ID = rsDB("compositeID")
					fullName = rsDB("title")
					personalPrivacy = false ' default for composites
					else
						ID = rsDB("ID")
						firstName = rsDB("firstName")
						lastName = rsDB("lastName")
						if isNull(firstName) and isNull(lastName) then firstName = "No name on file"
						fullName = firstName & "&nbsp;" & lastName
						if sortBy = "lastName" then fullName = lastName & ", " & firstName
						
						email = rsDB("email")
						if email <> "" and not isNull(email) and email <> " " then
							if resultsAccess then
								emailLink = "<a href='mailto:" & email & "?subject=The Achieving Styles Inventory' class='tableLink'>" & email & "</a>"
								emailAddr = email
							else
								emailLink = "<font color='red'>Access disabled</font>"
								emailAddr = ""
							end if
						else
							if resultsAccess then
								emailLink = "<font color='red'>No Email</font>"
								emailAddr = ""
							else
								emailLink = "<font color='red'>Access disabled</font>"
								emailAddr = ""
							end if
						end if
						phoneNum = rsDB("phoneNum")
						
						personalPrivacy = rsDB("personalPrivacy")						
				end if
				
				if len(fullName) > 38 then fullName = left(fullName,37) & ".."
				if not(rsDB("activeRecord")) then fullName = "<strike>" & fullName & "</strike>"
				'fullNameLink = "<a href='group_user_edit.asp?ID=" & ID & lblTypeCode & "' class='tableLink'>" & fullName & "</a>"
				
				'show data in admin screen
				if personalPrivacy then
					if not(session("adminAccess")) then
						fullName = "<font color='" & personalPrivacyColor & "'>Participant requested privacy</font>"
						fullNameLink = fullName
						'if email <> "" and not isNull(email) and email <> " " then emailLink = "private"
						'if phoneNum <> "" and not isNull(phoneNum) and phoneNum <> " " then phoneNum = "private"
						if emailAddr = "" then
							if resultsAccess then
								emailLink = "<font color='red'>No Email</font>"
							else
								emailLink = "<font color='red'>Access disabled</font>"
							end if
						else
							if resultsAccess then
								emailLink = "private"
							else
								emailLink = "<font color='red'>Access disabled</font>"
								emailAddr = ""
							end if
							emailLink = "private"
						end if
						phoneNum = "private"
					else
						fullName = "<font color='" & personalPrivacyColor & "'>" & fullName & "</font>"
						fullNameLink = "<a href='group_user_edit.asp?ID=" & ID & lblTypeCode & "' class='tableLink'>" & fullName & "</a>"
					end if
				else
					fullNameLink = "<a href='group_user_edit.asp?ID=" & ID & lblTypeCode & "' class='tableLink'>" & fullName & "</a>"
				end if
				
				if lblVersion <> "13A" and lblVersion <> "13C" then
					theAge = rsDB("age")
					theSex = rsDB("sex")
					comEdu = rsDB("completed_education")
				end if
							
				if theSex = "1" then
					theSex = "M"
					mCount = mCount + 1
					else
						if theSex = "2" then
							theSex = "F"
							fCount = fCount + 1
							else
								theSex = "U"
								uCount = uCount + 1
						end if
				end if
				
				if not isNull(lastName) then lastName = replace(lastName," ","_")
				if isNull(lastName) then lastName = ""
				
'				Response.Write("<br>lastName= " & lastName )
'				Response.Write("<br>urlencode= " & server.URLEncode(lastName) )
'				Response.Flush
			
'				Prepare display and link settings - use an ASI				
		'		recDisplay = "&nbsp;"
				graphLink = "&nbsp;"
				printLink = "&nbsp;"
				lblType = ""
				
				select case lblVersion ' update any links or images
					case "13A"
						fullName = rsDB("assetTitle")
						fullName = "<font color='#663300'>" & fullName & "</font>"
						
		'				recDisplay = "asset_edit.asp?ID=" & ID
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "A'><img src='" & getServerImageUrl() & "images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						printLink = "<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='" & getServerImageUrl() & "images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
						lblType = "A"
					
					case "13C"
		'				recDisplay = "composites_db_edit.asp?compositeID=" & ID
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "C'><img src='" & getServerImageUrl() & "images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						printLink = "<a href='../instruments/results.asp?passLevel=dbCompResults&view=true&ID=" & ID & "&lastName=" & lastName & "'><img src='" & getServerImageUrl() & "images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
						lblType = "C"
						
					case "13G","13F","13M","13GO","13FO","13MO"
						fullName = "<font color='#666666'>" & fullName & "</font>"
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ng=" & groupCode & "&lbl=" & lblVersion & "'><img src='" & getServerImageUrl() & "images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						lblType = "C"
					
					case "13EG","13EF"
			'			fullName = "<font color='#666666'>" & fullName & "</font>"
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='" & getServerImageUrl() & "images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						lblType = "E"
					
			'			subGraphVersion = "Group Evaluator Composite"
			'			extraWhereSql = " AND (lblVersion='13EM' OR lblVersion='13EF')" ' calculate composite
			'			subPrintIcon = "&nbsp;"
			
					case "13O"
'						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "A'><img src='" & getServerImageUrl() & "images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
				'		graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='" & getServerImageUrl() & "images/system/icon_system_oasi.gif' width='18' height='18' border='0'></a>"
		'				recDisplay = "inventory_display.asp?ID=" & ID
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13o_male.gif' width='18' height='18' border='0'></a>" ' male
						if theSex = "F" then graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13o_female.gif' width='18' height='18' border='0'></a>" ' female
						printLink = "<a href='../instruments/results.asp?passLevel=results&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='" & getServerImageUrl() & "images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
				
					case else ' 13R
		'				recDisplay = "inventory_display.asp?ID=" & ID
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_male.gif' width='18' height='18' border='0'></a>" ' male
						if theSex = "F" then graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_female.gif' width='18' height='18' border='0'></a>" ' female
						printLink = "<a href='../instruments/results.asp?passLevel=results&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='" & getServerImageUrl() & "images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
				
				end select
				
				if not rsDB("activeRecord") then fullName = "<strike>" & fullName & "</strike>"
				if personalPrivacy then
'					recDisplay = "&nbsp;"
					graphLink = "&nbsp;"
					printLink = "&nbsp;"
				end if
				
'				Do not display graph and print icons on emailed report, auto report, or if printer friendly version
				if emailReport or autoCreate or Request.QueryString("type") = "print" then
					graphLink = "&nbsp;"
					printLink = "&nbsp;"
				end if
				
'				+++++  Create list of records block
				createBlock = createBlock & "<!--createBlock2--><tr class='" & rowFormat & "'>" & chr(10)
			'	createBlock = createBlock & "<td>" & ID & lblType & "</a>&nbsp;</td>" & chr(10)' ID
				createBlock = createBlock & "<td height='18' align='right' vertical-align='middle' nowrap>"
				if emailAddr <> "" then
					cbno = cbno + 1
					chked=""
					if Request.Form("cb" & cbno) <> "" then chked=" checked"
					if chkedCbTot > 0 and chked = " checked" then
						emailMsg = sendCodes(ID,firstName,lastName,groupCode,emailAddr,personalPrivacy)
						if emailMsg="good" then
							createBlock = createBlock & "<img src='../images/check.gif' width='20' height='15'>&nbsp;"
							emailLink = "<font color='green'>Email successful</font>"
						else
							createBlock = createBlock & "<input type='checkbox' id='cb" & cbno & "'  name='cb" & cbno
							createBlock = createBlock & "' value='emailok'" & chked & ">&nbsp;"
							emailLink = "<font color='red'><b>Email unsuccessful</b></font>"
						end if
					else
						'make check boxes for unchecked participants and first time through
						createBlock = createBlock & "<input type='checkbox' id='cb" & cbno & "'  name='cb" & cbno
						createBlock = createBlock & "' value='emailok'" & chked & ">&nbsp;"
					end if
				end if
				createBlock = createBlock & lblDate & "&nbsp;</td>" & chr(10)' date
				createBlock = createBlock & "<td nowrap>&nbsp;&nbsp;" & theSex & theAge & "</td>" & chr(10)' sex / age
			'	createBlock = createBlock & "<td>" & comEdu & "&nbsp;&nbsp;</td>" & chr(10)' education
				createBlock = createBlock & "<td nowrap>&nbsp;" & fullNameLink & "</td>" & chr(10)' name
				createBlock = createBlock & "<td nowrap>" & emailLink & "&nbsp;</td>" & chr(10)' date
				createBlock = createBlock & "<td align='right' nowrap>" & phoneNum & "&nbsp;</td>" & chr(10)' date
				'createBlock = createBlock & "<td>" & graphLink & "</td>" & chr(10)' date
				'createBlock = createBlock & "<td>" & printLink & "</td>" & chr(10)' date
				createBlock = createBlock & "</tr>" & chr(10) & "<!--endCreateBlock2-->"
				
				rsDB.MoveNext
				rCount = rCount + 1
				
				if rowFormat = "tableFont" then
					rowFormat = "tableFont2"
					else
						rowFormat = "tableFont"
				end if
			wend
			createBlock = createBlock & "<!--createBlock3-->" & getBlockDivHtml(subTableWidth-20,7)
'			Add group count info to bottom of list of records
'jwtest		createBlock = createBlock & "<tr><td colspan='" & 7 & "'>&nbsp;<font color='#663300'>" & formatS(rCount,lblInitials & " inventory is",lblInitials & " inventories are") & " in this group. (" & formatS(fCount,"female","females") & ", " & formatS(mCount,"male","males") & ", " & formatS(uCount,"undef.","undefs.") & ", jw=" & subLblVersion & ", 360=" & Count360 & ")</td></tr>" & chr(10) & "<!--endCreateBlock3-->"
'jw			createBlock = createBlock & "<tr><td colspan='" & 7 & "'>&nbsp;<font color='#663300'>" & formatS(rCount,lblInitials & " inventory is",lblInitials & " inventories are") & " in this group. (" & formatS(fCount,"female","females") & ", " & formatS(mCount,"male","males") & ", " & formatS(uCount,"undef.","undefs.") & ")</td></tr>" & chr(10) & "<!--endCreateBlock3-->"
		end if
		rsDB.Close
	
'		Prepare heading with counter for the top of the list of records
		subBlockHeading = "<!--subBlockHdg--><div align='center'><center><table class='tableStyle2a' border='0' cellpadding='0' cellspacing='0' width='590'>" & chr(10)
		subBlockHeading = subBlockHeading & getBlockCrLfHtml(subColSpan) & getBlockHtmlOpenTable(subTableWidth,"tableFont")
		subBlockHeading = subBlockHeading & "<tr class='heading1'>" & chr(10)
		subBlockHeading = subBlockHeading & "  <td class='tableStyle2aDiv'  height='26' colspan='" & subColSpan-1 & "'>" & formatS(rCOunt,lblText & "&nbsp;Record",lblText & "&nbsp;Records") & "</td>" & chr(10)
		subBlockHeading = subBlockHeading & "  <td class='tableStyle2aDiv' align='right' width='80'><img src='" & getServerImageUrl() & "images/system/icon_system_" & lCase(lblInitials) & ".gif' width='18' height='18' border='0'></td>" & chr(10)
		subBlockHeading = subBlockHeading & "</tr>" & chr(10)
		subBlockHeading = subBlockHeading & "<tr class=''>" & chr(10)
		subBlockHeading = subBlockHeading & "  <td class='tableStyle2aDiv' height='14' colspan='" & subColSpan-1 & "'>"
		subBlockHeading = subBlockHeading & "  <input type='checkbox' id='cbx'" & createBlockCnt & " name='cbx'" & createBlockCnt
		subBlockHeading = subBlockHeading & "  onclick='selectAllCheckBoxes(this);'>&nbsp;Select all participants</td>" & chr(10)
		subBlockHeading = subBlockHeading & "  <td class='tableStyle2aDiv' align='right' width='80'>&nbsp;</td>" & chr(10)
		subBlockHeading = subBlockHeading & "</tr>" & chr(10)
		subBlockHeading = subBlockHeading & getBlockHtmlCloseTable & chr(10) & "<!--endSubBlockHdg-->"
		if rCount > 0 then
			frameSetup = "<!--frmSetup-->" & getBlockHtmlOpenTable(subTableWidth,"tableFont")
			frameSetup = frameSetup & "<tr>" & chr(10)
			frameSetup = frameSetup & "  <td valign='middle' width='20' bgcolor='" & inventoryColor & "'><img src='" & getServerImageUrl() & "images/text_" & lblInitials & ".gif' border='0'></td>" & chr(10) ' colored column
			frameSetup = frameSetup & "  <td colspan='" & subColSpan & "' width='" & subTableWidth-20 & "'>" & chr(10)
			frameSetup = frameSetup & getBlockHtmlOpenTable(subTableWidth-20,"tableFont")'  <table class='tableFont' border='0' cellpadding='0' cellspacing='0' width='100%'>" & chr(10)
			frameSetup = frameSetup & createBlock & chr(10)
			frameSetup = frameSetup & getBlockHtmlCloseTable & chr(10)
			frameSetup = frameSetup & "  </td>" & chr(10)
			frameSetup = frameSetup & "</tr>" & chr(10)
			frameSetup = frameSetup & getBlockDivHtmlPlus1(subTableWidth,subColSpan)
			frameSetup = frameSetup & getBlockHtmlCloseTable & chr(10) & "<!--endFrmSetup-->"
			createBlock = frameSetup
		end if
		
		createBlock = subBlockHeading & createBlock
	end function
	
	'send instructions to view results to a participant
	function sendCodes(ID,firstName,lastName,groupCode,email,personalPrivacy)
		'Prepare email
		userConfirmText = firstName & " " & lastName & "," & vbCrLf & vbCrLf
		userConfirmText = userConfirmText & "Here are instructions and login information needed to view the results of your Inventory online." & vbCrLf & vbCrLf
		userConfirmText = userConfirmText & "Please visit the Achieving Styles website at http://assess.connectiveleadership.com/instruments/login_inventory.asp?passLevel=results and enter your ASI ID# and Last Name." & vbCrLf & vbCrLf
		userConfirmText = userConfirmText & "Enter your:" & vbCrLf
		userConfirmText = userConfirmText & "ASI ID#: " & ID & vbCrLf
		userConfirmText = userConfirmText & "Last Name: " & lastName & vbCrLf & "Then click 'Login'" & vbCrLf & vbCrLf
		userConfirmText = userConfirmText & "The polar graph and narrative text will display.  You may return to the ASI website and view your results at any time.  To print the results use the 'Print' features from your browsers File > Print menu." & vbCrLf & vbCrLf
		userConfirmText = userConfirmText & "Thank you for using an Achieving Styles Instrument.  Please feel free to contact us any questions you may have." & vbCrLf & vbCrLf
		userConfirmText = userConfirmText & Application("companyName") & vbCrLf
		userConfirmText = userConfirmText & "www." & Application("domainName") & vbCrLf
		userConfirmText = userConfirmText & Application("phoneNum") & vbCrLf

		userEmailSubject = Application("companyInitials") & " Inventory Results Access"
		
		if sendEmail(email,Application("mainEmail"),userEmailSubject,userConfirmText,1) then
			sendCodes = "good"

			'+++++	Record this request in the leads system	
			Set rsDBna = Server.CreateObject("ADODB.RecordSet")
			rsDBna.Open "account", recordsConn, 1, 3 ' create a new account record
			rsDBna.addNew
			rsDBna("activeRecord") = true
			rsDBna("dateAdded") = date()
			rsDBna("dateUpdated") = date()
			rsDBna("accountType") = 9  ' password request
			rsDBna("acceptOffers") = false
			rsDBna("firstName") = firstName
			rsDBna("lastName") = lastName
			rsDBna("email") = email
			rsDBna("password") = null
			rsDBna.Update
			newID = rsDBna("ID")
			rsDBna.Close
			Set rsDBna = nothing
				
			Set rsDBnr = Server.CreateObject("ADODB.RecordSet")
			rsDBnr.Open "accountInfo", recordsConn, 1, 3 ' create a new record
			rsDBnr.Addnew
			rsDBnr("ID") = newID	
			rsDBnr("shipName") = checkNull("Group " & groupCode & ", ID #" & ID,50)			
			rsDBnr.Update
			rsDBnr.Close
			Set rsDBnr = nothing

			'+++++	Create email body for group leader
			autoEmailTitle = "<b>" & userEmailSubject & "</b><br>(Automatic Administrative email)<br>&nbsp;"
			autoEmailTitleHtml =					  "<tr class='fontMed'>" & chr(10)
			autoEmailTitleHtml = autoEmailTitleHtml & "  <td colspan='" & emailColSpan & "'>" & autoEmailTitle & "</td>" & chr(10)
			autoEmailTitleHtml = autoEmailTitleHtml & "</tr>" & chr(10)	
			autoEmailInfoHtml = "<tr><td colspan='" & emailColSpan & "'>The password to access Inventory results online has been requested and emailed to " & firstName & " " & lastName & " from your group #" & groupCode & ".</td></tr>" '  & " at " & email & "
			
			'+++++	Assemble page to email to the site manager
			if not personalPrivacy then 'don't email if private because shows names of participants getting codes
				autoEmailSubject = userEmailSubject & " (Administrative copy)"
				autoEmailMessage  = getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & autoEmailTitleHtml & autoEmailInfoHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()
				'+++++	Email copy to the group leader
				leaderID = getMemberIDfromGroupCode(groupCode) ' functions_extras
				call sendEmail(getGroupLeaderEmail(leaderID),makeValidEmail(email),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
			end if
		else
			sendCodes = ""
		end if
	end function

%>

<script type='text/JavaScript'><!--
	function selectAllCheckBoxes(obj) {
		var chkVal = obj.checked;
		var maxCbNo = <%=cbno%>;
		for (i=1; i <= maxCbNo; i++) {
			var cboxName = eval("document.editForm.cb" + i);
			if (cboxName) { cboxName.checked = chkVal; }
		}
	} //selectAllCheckBoxes
	function backToResCenter() {
		document.location.href='group_menu.asp?gc=<%=groupCode%>';
	}
--></script>

</body>
</html>
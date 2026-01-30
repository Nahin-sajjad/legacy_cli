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
	extraWidth = 20
	tableWidth = 680 - extraWidth
	colSpan = 2
	dim allBlockData, cbno, totCbNo, chkedCbTot, createBlockCnt, emailAddr, resultsAccess
	allBlockData = ""
	cbno=0
	createBlockCnt = 0
	
	emailTableWidth = 590 ' allow 5 px for each side frame
	emailColSpan = 2
	
	pageTitle = "CLI Emails and Notices"'"Group Tools"
	basePageTitle = "<a href='" & getUrl() & "tools/account.asp' class='linkHeading'>CLI Certified Practitioners' Resource Center:</a>&nbsp;"
	if not session("memberAccess") and not session("passAccess") then Response.Redirect("account_login.asp?task=logout")
	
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
			msgText = "<big>Thank you for requesting seminar information from the CLI."
			msgText = msgText & "<br />&nbsp;<br />Your request has been sent successfully and we will reply promptly.</big><br />"
		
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
				asiAsp360userName = rsDB("asiAsp360userName")
				asiAsp360password = rsDB("asiAsp360password")
				aspasiuserName = rsDB("aspasiuserName") & ""
				aspasipassword = rsDB("aspasipassword") & ""
				assetTaskUsername = rsDB("assetTaskUserName")&""
				assetTaskPassword = rsDB("assetTaskPassword")&""
				assetPosUsername = rsDB("assetPosUserName")&""
				assetPosPassword = rsDB("assetPosPassword")&""

				fpUserName = rsDB("fpUserName")
				fpPassword = rsDB("fpPassword")
				aspfpUserName = rsDB("asiAsp360fpUserName")
				aspfpPassword = rsDB("asiAsp360fpPassword")
				evaluatorCount = getEvaluatorCount(groupCode,0) '-1 not a 360 group
				aspEvalCount = getAspEvaluatorCount(groupCode,0) '-1 not an A-360 group
				fpFirstName = rsDB("asi360FName")
				fpLastName = rsDB("asi360LName")
				aspfpFirstName = rsDB("asiAsp360FName")
				aspfpLastName = rsDB("asiAsp360LName")

				asiAllowed = rsDB("asiAllowed") ' a group username / password will allow inventory access
				oasiAllowed = rsDB("oasiAllowed") ' a group username / password will allow inventory access
				aspAsiAllowed = rsDB("aspAsiAllowed") ' a group username / password will allow inventory access
				aspOasiAllowed = rsDB("aspOasiAllowed") ' a group username / password will allow inventory access
				assetAllowed = rsDB("assetAllowed") ' a group username / password will allow inventory access
				assetTaskAllowed = rsDB("assetTaskAllowed") ' a group username / password will allow inventory access
				assetPosAllowed = rsDB("assetPosAllowed") ' a group username / password will allow inventory access
				resultsAccess = rsDB("resultsAccess") ' a user from this group can view and print their results

				asiUsers = rsDB("asiUsers")
				if IsNull(asiUsers) then asiUsers=0
				aspAsiUsers = rsDB("aspAsiUsers")
				if IsNull(aspAsiUsers) then aspAsiUsers=0
				oasiUsers = rsDB("oasiUsers")
				if IsNull(oasiUsers) then oasiUsers=0
				aspOasiUsers = rsDB("aspOasiUsers")
				if IsNull(aspOasiUsers) then aspOasiUsers=0
				assetUsers = rsDB("assetUsers")
				if IsNull(assetUsers) then assetUsers=0
				assetTaskUsers = rsDB("assetTaskUsers")
				if IsNull(assetTaskUsers) then assetTaskUsers=0
				assetPosUsers = rsDB("assetPosUsers")
				if IsNull(assetPosUsers) then assetPosUsers=0
				asi360Users = rsDB("asi360Users")
				if IsNull(asi360Users) then asi360Users=0
				aspAsi360Users = rsDB("aspAsi360Users")
				if IsNull(aspAsi360Users) then aspAsi360Users=0
						
				rsDB.close
		
				block6Data = "<tr><td colspan='" & emailColSpan & "' style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b>Helpful Links:</b></td></tr>" & chr(10)		
			'	FAQ link
				block6Data = block6Data & "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
				block6Data = block6Data & "<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & getUrl() & "instruments/faq_asi.asp' class='linkMed'><u>Frequently Asked Questions</u></a>"
				block6Data = block6Data & "</td></tr>" & chr(10)

				'	Web based 'simple' instructions link
				block8Data = "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
				block8Data = block8Data & "<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & getUrl() & "instruments/usingtheASI.asp' class='linkMed'><u>Brief instructions for Using a Connective Leadership Assessment</u></a>"
				block8Data = block8Data & "</td></tr>" & chr(10)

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
					dim partdesc
					if evaluatorCount > -1 or aspEvalCount > -1 then
						partdesc = "Evaluator"
					else
'						partdesc = "Participant"
						partdesc = "ASI/OASI"
					end if

'				+++++	group leader
					autoLeaderEmailTitleHtml = "<tr><td colspan='" & emailColSpan & "' style='text-align:center;font-size:14pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b>Group Leader Instructions"
					if evaluatorCount > -1 and aspEvalCount > -1 then
						autoLeaderEmailTitleHtml = autoLeaderEmailTitleHtml & " for ASI 360° and Aspirational ASI 360°"
					elseif evaluatorCount > -1 then
						autoLeaderEmailTitleHtml = autoLeaderEmailTitleHtml & " for ASI 360°"
					elseif aspEvalCount > -1 then
						autoLeaderEmailTitleHtml = autoLeaderEmailTitleHtml & " for Aspirational ASI 360°"
					end if
					autoLeaderEmailTitleHtml = autoLeaderEmailTitleHtml & " (Group " & groupCode & ")</b></td></tr>" & chr(10)
					
					a1 = "<tr><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
					a1 = a1 & "<tr><td colspan='" & emailColSpan & "' style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>Hello " & leaderName & "," & chr(10)
					
'				+++++	group leader
					if evaluatorCount > -1 and aspEvalCount > -1 then
						a2 = "<br />&nbsp;<br />Thank you for submitting your request to open an ASI 360° group and Aspirational ASI 360° group. Your request has been processed, and your group is now open!" & chr(10)
						a2 = a2 & "<br />&nbsp;<br />Below you will find two sets of login codes for the ASI 360° group and two sets for the Aspirational ASI 360° group : (1) the focal person, and (2) the evaluator(s). Please refer to these log-in codes for any questions your group members may have about accessing their assessments." & chr(10)
						a2 = a2 & "<br />&nbsp;<br />In addition to this email, you will also be receiving two other emails entitled, &quot;Focal Person Instructions,&quot; and &quot;Evaluator Instructions.&quot; Each of these emails contains the unique login information for each member of the ASI 360° and Aspirational ASI 360° assessment. Please make sure to forward the correct instructional email to the appropriate participant."
					elseif evaluatorCount > -1 then
						a2 = "<br />&nbsp;<br />Thank you for submitting your request to open an ASI 360° group. Your request has been processed, and your group is now open!" & chr(10)
						a2 = a2 & "<br />&nbsp;<br />Below you will find two sets of login codes for: (1) the focal person, and (2) the evaluator(s). Please refer to these log-in codes for any questions your group members may have about accessing their assessments." & chr(10)
						a2 = a2 & "<br />&nbsp;<br />In addition to this email, you will also be receiving two other emails entitled, &quot;Focal Person Instructions,&quot; and &quot;Evaluator Instructions.&quot; Each of these emails contains the unique login information for each member of the ASI 360° assessment. Please make sure to forward the correct instructional email to the appropriate participant."
					elseif aspEvalCount > -1 then
						a2 = "<br />&nbsp;<br />Thank you for submitting your request to open an Aspirational ASI 360° group. Your request has been processed, and your group is now open!" & chr(10)
						a2 = a2 & "<br />&nbsp;<br />Below you will find two sets of login codes for: (1) the focal person, and (2) the evaluator(s). Please refer to these log-in codes for any questions your group members may have about accessing their assessments." & chr(10)
						a2 = a2 & "<br />&nbsp;<br />In addition to this email, you will also be receiving two other emails entitled, &quot;Focal Person Instructions,&quot; and &quot;Evaluator Instructions.&quot; Each of these emails contains the unique login information for each member of the Aspirational ASI 360° assessment. Please make sure to forward the correct instructional email to the appropriate participant."
					else
						a2 = "<br />&nbsp;<br />Thank you for submitting your request to open a group for taking one or more of the Connective "
						a2 = a2 & "Leadership Assessments.  Your request has been processed, and your group is now open!" & chr(10)
					end if
					
					a3 = "<br />&nbsp;<br /><i><span style='color:#000000;font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b><u>Please Note:</u></b></span>&nbsp;"
					a3 = a3 & "<span style='color:#ff0000;font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><font color=ff0000>"
					a3 = a3 & "This is a private email for the Group Leader only and should NOT be forwarded to your participants.</font></span></i>" & chr(10)

'				+++++	group leader
					a4 = "<br />&nbsp;<br /><span style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b>Your Group Login Information:</b></span></td></tr>" & chr(10)
					a4 = a4 & "<tr><td colspan='" & emailColSpan & "'>"
					a4 = a4 & "<table cellpadding='3' cellspacing='0' border='0' width='100%' style='border:2px solid #999999;'>"
					a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;width:40%;'><b>Group Code:</b></td>"
					a4 = a4 & "<td bgcolor='#d9d9d9' style='background-color:#d9d9d9;width:60%;'>&nbsp;" & groupCode & "</td></tr>" & chr(10)
					a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;'><b>Group Name:</b></td>"
					a4 = a4 & "<td bgcolor='#d9d9d9' style='background-color:#d9d9d9;'>&nbsp;<i>" & groupName & "</i></td></tr>" & chr(10)
					a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;'><b>Group Leader:</b></td>"
					a4 = a4 & "<td bgcolor='#d9d9d9' style='background-color:#d9d9d9;'>&nbsp;" & leaderName & "</td></tr>" & chr(10)
					if evaluatorCount > -1 then '-1 = not a 360 group
						a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;'><b>Focal Person&#039;s Username:</b></td>"
						a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;'>&nbsp;<b>" & fpUserName & "</b></td></tr>" & chr(10)
						a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;'><b>Focal Person&#039;s Access Code:</b></td>"
						a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;'>&nbsp;<b>" & fpPassword & "</b></td></tr>" & chr(10)
					end if
					
					if asiAllowed or oasiAllowed or (evaluatorCount > -1 and partdesc="Evaluator") then 'check in case old setup which didn't set all variables
						a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>" & partdesc & " Username:</b></td>"
						a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & userName & "</b></td></tr>" & chr(10)
						a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;'><b>" & partdesc & " Access Code:</b></td>"
						a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & password & "</b></td></tr>" & chr(10)
					end if

					if aspEvalCount > -1 then '-1 = not an A-360 group
						a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Aspirational Focal Person&#039;s Username:</b></td>"
						a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & aspfpUserName & "</b></td></tr>" & chr(10)
						a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;'><b>Aspirational Focal Person&#039;s Access Code:</b></td>"
						a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;'>&nbsp;<b>" & aspfpPassword & "</b></td></tr>" & chr(10)
					end if
					
					if aspAsiAllowed or aspOasiAllowed or (aspEvalCount > -1 and partdesc="Evaluator") then 'check in case old setup which didn't set all variables
						if aspEvalCount > -1 then
							a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Aspirational " & partdesc & "&#039;s Username:</b></td>"
							a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & asiAsp360userName & "</b></td></tr>" & chr(10)
							a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;padding-bottom:10px;'><b>Aspirational " & partdesc & "&#039;s Access Code:</b></td>"
							a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & asiAsp360password & "</b></td></tr>" & chr(10)
						else
							a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Aspirational ASI/OASI Username:</b></td>"
							a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & aspasiuserName & "</b></td></tr>" & chr(10)
							a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;'><b>Aspirational ASI/OASI Access Code:</b></td>"
							a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & aspasipassword & "</b></td></tr>" & chr(10)
						end if
					end if
					
					if assetAllowed then
						a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Asset Username:</b></td>"
						a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & userName & "</b></td></tr>" & chr(10)
						a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;'><b>Asset Access Code:</b></td>"
						a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & password & "</b></td></tr>" & chr(10)
					end if
					
					if assetTaskAllowed then
						a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Asset-Task Username:</b></td>"
						a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & assetTaskUserName & "</b></td></tr>" & chr(10)
						a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;'><b>Asset-Task Access Code:</b></td>"
						a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & assetTaskPassword & "</b></td></tr>" & chr(10)
					end if
					
					if assetPosAllowed then
						a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Asset-Position Username:</b></td>"
						a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & assetPosUserName & "</b></td></tr>" & chr(10)
						a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;'><b>Asset-Position Access Code:</b></td>"
						a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & assetPosPassword & "</b></td></tr>" & chr(10)
					end if
					
					a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Dates Group is Open:</b></td>"
					a4 = a4 & "<td bgcolor='#d9d9d9' style='background-color:#d9d9d9;border-top:1px solid #999999; padding-top:10px;'>&nbsp;" & dateCollected & " to " & dateEnd & "</td></tr>" & chr(10)
					if not resultsAccess then
						anot = "NOT "
					else
						anot = ""
					end if
					a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;'><b>Assessment Access:</b></td>"
					a4 = a4 & "<td bgcolor='#d9d9d9' style='background-color:#d9d9d9;'>&nbsp;Participants may " & anot & "view their results online</td></tr>" & chr(10)
					a4 = a4 & "</table></td></tr>" & chr(10)
					a4 = a4 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)

'				+++++	group leader
					a5 = "<tr><td colspan='" & emailColSpan & "' style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b>Expected Number of Participants:</b></td></tr>" & chr(10)
					a5 = a5 & "<tr><td colspan='" & emailColSpan & "'>"
					a5 = a5 & "<table cellpadding='3' cellspacing='0' border='1' width='40%'>"
					if evaluatorCount = -1 and aspEvalCount = -1 then
						if asiUsers > 0 then
							a5 = a5 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;width:65%;'><b>ASIs:</b></td>"
							a5 = a5 & "<td bgcolor='#d9d9d9' style='background-color:#d9d9d9;text-align:center;width:35%;'>" & asiUsers & "</td></tr>" & chr(10)
						end if
						
						if oasiUsers then
							a5 = a5 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;'><b>OASIs:</b></td>"
							a5 = a5 & "<td bgcolor='#d9d9d9' style='background-color:#d9d9d9;text-align:center;'>" & oasiUsers & "</td></tr>" & chr(10)
						end if

						if aspAsiUsers > 0 then
							a5 = a5 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;width:65%;'><b>Aspirational ASI:</b></td>"
							a5 = a5 & "<td bgcolor='#d9d9d9' style='background-color:#d9d9d9;text-align:center;width:35%;'>" & aspAsiUsers & "</td></tr>" & chr(10)
						end if
						
						if aspOasiUsers > 0 then
							a5 = a5 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;'><b>Aspirational OASI:</b></td>"
							a5 = a5 & "<td bgcolor='#d9d9d9' style='background-color:#d9d9d9;text-align:center;'>" & aspOasiUsers & "</td></tr>" & chr(10)
						end if

						if assetUsers > 0 then
							a5 = a5 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;'><b>ASSET:</b></td>"
							a5 = a5 & "<td bgcolor='#d9d9d9' style='background-color:#d9d9d9;text-align:center;'>" & assetUsers & "</td></tr>" & chr(10)
						end if
						
						if assetTaskUsers > 0 then
							a5 = a5 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;'><b>ASSET-Task:</b></td>"
							a5 = a5 & "<td bgcolor='#d9d9d9' style='background-color:#d9d9d9;text-align:center;'>" & assetTaskUsers & "</td></tr>" & chr(10)
						end if
						
						if assetPosUsers > 0 then
							a5 = a5 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;'><b>ASSET-Position:</b></td>"
							a5 = a5 & "<td bgcolor='#d9d9d9' style='background-color:#d9d9d9;text-align:center;'>" & assetPosUsers & "</td></tr>" & chr(10)
						end if
						
						if asi360Users > 0 then
							a5 = a5 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;'><b>ASI 360°s:</b></td>"
							a5 = a5 & "<td bgcolor='#d9d9d9' style='background-color:#d9d9d9;text-align:center;'>" & asi360Users & "</td></tr>" & chr(10)
						end if
						
						if aspAsi360Users > 0 then
							a5 = a5 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;'><b>Aspirational-ASI 360°:</b></td>"
							a5 = a5 & "<td bgcolor='#d9d9d9' style='background-color:#d9d9d9;text-align:center;'>" & aspAsi360Users & "</td></tr>" & chr(10)
						end if
					else
						if evaluatorCount > -1 then 'asi 360
							a5 = a5 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;width:70%;'><b>ASIs (Focal Person):</b></td>"
							a5 = a5 & "<td bgcolor='#d9d9d9' style='background-color:#d9d9d9;text-align:center;width:30%;'>" & asiUsers & "</td></tr>" & chr(10)
							a5 = a5 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;'><b>Evaluators:</b></td>"
							a5 = a5 & "<td bgcolor='#d9d9d9' style='background-color:#d9d9d9;text-align:center;'>" & asi360Users & "</td></tr>" & chr(10)
						end if
						if aspEvalCount > -1 then 'A-asi 360
							a5 = a5 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;width:70%;'><b>A-ASIs (Focal Person):</b></td>"
							a5 = a5 & "<td bgcolor='#d9d9d9' style='background-color:#d9d9d9;text-align:center;width:30%;'>" & aspAsiUsers & "</td></tr>" & chr(10)
							a5 = a5 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;'><b>A-Evaluators:</b></td>"
							a5 = a5 & "<td bgcolor='#d9d9d9' style='background-color:#d9d9d9;text-align:center;'>" & aspAsi360Users & "</td></tr>" & chr(10)
						end if
					end if
					a5 = a5 & "</table></td></tr>" & chr(10)
					a5 = a5 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)

'				+++++	group leader
					a6 = "<tr><td colspan='" & emailColSpan & "' style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b>Resource Center:</b></td></tr>" & chr(10)
					a6 = a6 & "<tr><td colspan='" & emailColSpan & "' style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
					a6 = a6 & "The Resource Center allows Group Leaders to view the results of all the participants in their group(s). "
					a6 = a6 & "It also provides a wealth of helpful resources available for the Group Leader&#039;s use. Below, you will find "
					a6 = a6 & "the login information for the Resource Center.<br />&nbsp;<br />"
					a6 = a6 & "</td></tr>"
					a6 = a6 & "<tr><td colspan='" & emailColSpan & "'>"
					a6 = a6 & "<table cellpadding='3' cellspacing='0' border='1' width='100%'>"
					a6 = a6 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;width:35%'><b>Group Leader Username:</b></td>"
					a6 = a6 & "<td bgcolor='#d9d9d9' style='background-color:#d9d9d9;width:65%;'>&nbsp;<b>" & leaderEmail & "</b></td></tr>" & chr(10)
'					a6 = a6 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;'><b>Group Leader Password:</b></td>"
'					a6 = a6 & "<td bgcolor='#d9d9d9' style='background-color:#d9d9d9;'>&nbsp;<b>" & leaderPassword & "</b></td></tr>" & chr(10)
					a6 = a6 & "</table></td></tr>" & chr(10)

'				+++++	group leader
					a7 = "<tr><td align='center' colspan='" & emailColSpan & "' bgcolor='#1f497d' text='#ffffff' style='padding:8px;font-size:14pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;background-color:#1f497d;color:#ffffff;' height='30'>"
'					a7 = a7 & "<br /><a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&p_uid' class='linkMed'><b><u>Click here</u></b></a> to be directed to the login page to take your Inventory."
					a7 = a7 & "<a href='" & getUrl() & "tools/account_login.asp?task=login' class='linkMed' style='color:#ffffff;'><b><u>Click here to be directed to the login page for the Resource Center.</u></b></a><br>"
					a7 = a7 & "<a href='" & getUrl() & "tools/account_login.asp?task=login' class='linkMed' style='color:#ffffff;'>If the above link does not work, copy and paste the following URL below into your browser:</a><br>"
					a7 = a7 & "<a href='" & getUrl() & "tools/account_login.asp?task=login' class='linkMed' style='color:#ffffff;'>" & getUrl() & "tools/account_login.asp?task=login</a>"

					a7 = a7 & "</td></tr>" & chr(10)
					aHtml = a1 & a2 & a3 & a4 & a5 & a6 & a7
					aHtml = "<tr><td colspan='" & emailColSpan & "'>" & aHtml & "</td></tr>" & chr(10) & getBlockCrLfHtml(emailColSpan)

					bHtml = block6Data & block8Data & getBlockCrLfHtml(emailColSpan)

					c1 = "If you have any questions, please feel free to contact us."
					c2 = "<br />&nbsp;<br />" & getAddressBlock2()
					cHtml = c1 & c2
					cHtml = "<tr><td colspan='" & emailColSpan & "'>" & cHtml & "</td></tr>" & chr(10) & getBlockCrLfHtml(emailColSpan)

'				+++++	group leader
'					+++++	Assemble page to email to the site manager
'					autoLeaderEmailSubject = Application("companyInitials") & " Group " & groupCode & " Leader Introduction"
					autoLeaderEmailSubject = "Group Leader Instructions (Group " & groupCode & ")"
					autoLeaderEmailMessage  = getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & autoLeaderEmailTitleHtml & aHtml & bHtml & cHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()
'					Response.Write ( autoLeaderEmailMessage )
	response.write("<br><b>displaying 1</b>")
				end if ' emailLeaderSample

				'if autoLeaderEmailMessage <> "" then 'jwtest
				'	response.write("<br /><b>email1 - leaderemail: " & leaderEmail & "<br />application: " & Application("mainEmail") & "<br />subj: " & autoLeaderEmailSubject & "<br />msg: " & replace(autoLeaderEmailMessage,"<","{lt}") & "</b>") 'jwtest
				'	sendEmail "jw4results@gmail.com","jw4results@gmail.com",autoLeaderEmailSubject,autoLeaderEmailMessage,0 'jwtest
				'end if 'jwtest
				
				if emailLeaderInfo then 
'					+++++	Email copy to the group leader
	response.write("<br><b>sending 1</b>")
					if sendEmail("jw4results@gmail.com","jw4results@gmail.com",autoLeaderEmailSubject,autoLeaderEmailMessage,0) then emailOKleader = true ' ssi/functions_formatting
		
'					+++++	Email copy to the site admin
'					call sendEmail(application("adminEmail"),makeValidEmail(leaderEmail),autoLeaderEmailSubject,autoLeaderEmailMessage,0) ' ssi/functions_formatting			
'			'		call sendEmail(Application("mainEmail"),makeValidEmail(leaderEmail),autoLeaderEmailSubject,autoLeaderEmailMessage,0) ' ssi/functions_formatting
				end if
				
				
'				+++++	Create email for focal person Using the ASI
response.write "<br><b>displaying 2=evaluatorCount=" & evaluatorCount & "</b>"
				if evaluatorCount > -1 then '-1 = not a 360 group
					emailOKFP = false
					if emailFPSample then emailFPInfo = false ' do not send email
response.write "<br><b>displaying 2=emailFPInfo=" & emailFPInfo & ", emailFPSample=" & emailFPSample & "</b>"
					if emailFPInfo or emailFPSample then ' email requested
						'emailFPSample = true ' display email when emailed
						autoUserEmailTitleHtml = "<tr><td colspan='" & emailColSpan & "' style='text-align:center;font-size:14pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b>Taking Your Online Connective Leadership Assessment</b><br />&nbsp;</td></tr>" & chr(10)					
						
						a1 = "<tr><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
						a1 = a1 & "<tr><td colspan='" & emailColSpan & "' style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
						a1 = a1 & "The Connective Leadership Institute (CLI) has been asked to provide you with access to take your online ASI 360° Assessment. "
						a1 = a1 & "You have been designated as the focal person for this assessment. Please review the Assessment Description and Login "
						a1 = a1 & "Information below."
						a1 = a1 & "</td></tr>"
						a1 = a1 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)

						a2 = "<tr><td colspan='" & emailColSpan & "' style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b>ASI 360° Assessment Description:</b></td></tr>" & chr(10)
						a2 = a2 & "<tr><td colspan='" & emailColSpan & "' bgcolor='#e5b8b7' style='border:1px solid #000000;font-size:11pt;padding:5px;background-color:#e5b8b7;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
						a2 = a2 & "The <span style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b><i>Achieving Styles 360° Feedback Assessment (ASI360)</i></b></span> "
						a2 = a2 & "measures the individual leadership behaviors of a focal person and the perceptions of that person's behaviors as seen by "
						a2 = a2 & "relevant others. You have been designated as the Focal Person for this Assessment. Please answer the questions in terms "
						a2 = a2 & "of your own behavior."
						a2 = a2 & "</td></tr>"
						a2 = a2 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
						
						a3 = "<tr><td colspan='" & emailColSpan & "' style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b>Focal Person Login Information:</b> displaying 2</td></tr>" & chr(10)
						a3 = a3 & "<tr><td colspan='" & emailColSpan & "'>"
						a3 = a3 & "<table cellpadding='3' cellspacing='0' border='0' width='100%' style='border:2px solid #999999;'>"
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;width:40%;'><b>Group Code:</b></td>"
						a3 = a3 & "<td colspan='2' bgcolor='#d9d9d9' style='background-color:#d9d9d9;width:60%;'>&nbsp;" & groupCode & "</td></tr>" & chr(10)
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;'><b>Group Name:</b></td>"
						a3 = a3 & "<td  colspan='2' bgcolor='#d9d9d9' style='background-color:#d9d9d9;'>&nbsp;<i>" & groupName & "</i></td></tr>" & chr(10)
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;'><b>Group Leader:</b></td>"
						a3 = a3 & "<td  colspan='2' bgcolor='#d9d9d9' style='background-color:#d9d9d9;'>&nbsp;" & leaderName & "</td></tr>" & chr(10)

						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Focal Person:</b></td>"
						a3 = a3 & "<td colspan='2' bgcolor='#d9d9d9' style='background-color:#d9d9d9;border-top:1px solid #999999; padding-top:10px;'>&nbsp;" & fpFirstName & " " & fpLastName & "</td></tr>" & chr(10)
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;'><b>Focal Person&#039;s Username:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;'>&nbsp;<b>" & fpUserName & "</b></td>" & chr(10)
						a3 = a3 & "<td rowspan='2' bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;'><div><a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&groupUsername=" & fpUserName & "&accessCode=" & fpPassword & "&autoLogin=1' class='linkMed' style='color:#1f497d;'>Click here to login automatically<img src='"& getUrl() &"/images/login_20px.png' style='vertical-align:middle;width:20px;height:20px;'></a></div></td></tr>" & chr(10)					
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000; padding-bottom:10px;'><b>Focal Person&#039;s Access Code:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000; padding-bottom:10px;'>&nbsp;<b>" & fpPassword & "</b></td></tr>" & chr(10)

						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Dates Group is Open:</b></td>"
						a3 = a3 & "<td colspan='2' bgcolor='#d9d9d9' style='background-color:#d9d9d9;border-top:1px solid #999999; padding-top:10px;'>&nbsp;" & dateCollected & " to " & dateEnd & "</td></tr>" & chr(10)
						a3 = a3 & "</table></td></tr>" & chr(10)
						a3 = a3 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)

						'a4 = "<tr><td colspan='" & emailColSpan & "' style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
						'a4 = a4 & "<br /><a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&p_uid' class='linkMed'><b><u>Click here</u></b></a> to be directed to the login page to take your Inventory."
						'a4 = a4 & "</td></tr>" & chr(10)
						a4=""
						a7 = "<tr ><td colspan='" & emailColSpan & "' bgcolor='#1f497d' text='#ffffff' style='padding:8px;font-size:14pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;background-color:#1f497d;color:#ffffff;' align='center' height='30'>"
						a7 = a7 & "<a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&p_uid' class='linkMed' style='color:#ffffff;'><b><u>Click here to be directed to the login page to take your Assessment.</u></b></a><br>"
						a7 = a7 & "<a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&p_uid' class='linkMed' style='color:#ffffff;'>If the above link does not work, copy and paste the following URL below into your browser:</a><br>"
						a7 = a7 & "<a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&p_uid' class='linkMed' style='color:#ffffff;'>" & getUrl() & "instruments/login_inventory.asp</a>"
						a7 = a7 & "</td></tr>" & chr(10)
						aHtml = a1 & a2 & a3 & a4 & a7
						aHtml = "<tr><td colspan='" & emailColSpan & "'>" & aHtml & "</td></tr>" & chr(10) & getBlockCrLfHtml(emailColSpan)

						bHtml = block6Data & block8Data & getBlockCrLfHtml(emailColSpan)

						c1 = "If you have any questions, please feel free to contact us."
						c2 = "<br />&nbsp;<br />" & getAddressBlock2()
						cHtml = c1 & c2
						cHtml = "<tr><td colspan='" & emailColSpan & "'>" & cHtml & "</td></tr>" & chr(10) & getBlockCrLfHtml(emailColSpan)

	'					+++++	Assemble page to email to the site manager
						autoFPEmailSubject = "Focal Person Instructions (Group " & groupCode & ")"
						autoFPEmailMessage  = getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & autoUserEmailTitleHtml & aHtml & bHtml & cHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()
	'					Response.Write ( autoUserEmailMessage )
	response.write("<br><b>displaying 2</b>")
					end if

					'if autoFPEmailMessage <> "" then 'jwtest
					'	response.write("<br /><b>email1 - leaderemail: " & leaderEmail & "<br />application: " & Application("mainEmail") & "<br />subj: " & autoLeaderEmailSubject & "<br />msg: " & replace(autoLeaderEmailMessage,"<","{lt}") & "</b>") 'jwtest
					'	sendEmail "jw4results@gmail.com","jw4results@gmail.com",autoFPEmailSubject,autoFPEmailMessage,0 'jwtest
					'end if 'jtest
					
response.write "<br><b>sending 2=emailFPInfo=" & emailFPInfo & "</b>"
					if emailFPInfo then
	'					+++++	Email copy to the group leader
	response.write("<br><b>sending 2</b>")
						if sendEmail("jw4results@gmail.com","jw4results@gmail.com",autoFPEmailSubject,autoFPEmailMessage,0) then emailOKFP = true ' ssi/functions_formatting
			
	'					+++++	Email copy to the site admin
	'					call sendEmail(application("adminEmail"),makeValidEmail(leaderEmail),autoFPEmailSubject,autoUserEmailMessage,0) ' ssi/functions_formatting			
	'					call sendEmail(Application("mainEmail"),makeValidEmail(leaderEmail),autoFPEmailSubject,autoUserEmailMessage,0) ' ssi/functions_formatting		
					end if
				end if
				
'				+++++	Create email for focal person Using the Aspirational ASI
response.write "<br><b>displaying 3=aspEvalCount=" & aspEvalCount & "</b>"
				if aspEvalCount > -1 then '-1 = not an A-360 group
					emailOKFP = false
					if emailFPSample then emailFPInfo = false ' do not send email
response.write "<br><b>displaying 3=emailFPInfo=" & emailFPInfo & ", emailFPSample=" & emailFPSample & "</b>"
					if emailFPInfo or emailFPSample then ' email requested
						'emailFPSample = true ' display email when emailed
						autoUserEmailTitleHtml = "<tr><td colspan='" & emailColSpan & "' style='text-align:center;font-size:14pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b>Taking Your Online Connective Leadership Assessment</b><br />&nbsp;</td></tr>" & chr(10)					
						
						a1 = "<tr><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
						a1 = a1 & "<tr><td colspan='" & emailColSpan & "' style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
						a1 = a1 & "The Connective Leadership Institute (CLI) has been asked to provide you with access to take your online Aspirational ASI 360° Assessment. "
						a1 = a1 & "You have been designated as the focal person for this assessment. Please review the Assessment Description and Login "
						a1 = a1 & "Information below."
						a1 = a1 & "</td></tr>"
						a1 = a1 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)

						a2 = "<tr><td colspan='" & emailColSpan & "' style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b>Aspirational ASI 360° Assessment Description:</b></td></tr>" & chr(10)
						a2 = a2 & "<tr><td colspan='" & emailColSpan & "' bgcolor='#e5b8b7' style='border:1px solid #000000;font-size:11pt;padding:5px;background-color:#e5b8b7;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
						a2 = a2 & "The <span style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b><i>Achieving Styles Aspirational 360° Feedback Assessment (A-ASI360)</i></b></span> "
						a2 = a2 & "measures the individual leadership behaviors of a focal person and the perceptions of that person's behaviors as seen by "
						a2 = a2 & "relevant others. You have been designated as the Focal Person for this Assessment. Please answer the questions in terms "
						a2 = a2 & "of your own behavior."
						a2 = a2 & "</td></tr>"
						a2 = a2 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
						

						a3 = "<tr><td colspan='" & emailColSpan & "' style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b>Aspirational Focal Person Login Information:</b> displaying 3</td></tr>" & chr(10)
						a3 = a3 & "<tr><td colspan='" & emailColSpan & "'>"
						a3 = a3 & "<table cellpadding='3' cellspacing='0' border='0' width='100%' style='border:2px solid #999999;'>"
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;width:40%;'><b>Group Code:</b></td>"
						a3 = a3 & "<td colspan='2' bgcolor='#d9d9d9' style='background-color:#d9d9d9;width:60%;'>&nbsp;" & groupCode & "</td></tr>" & chr(10)
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;'><b>Group Name:</b></td>"
						a3 = a3 & "<td  colspan='2' bgcolor='#d9d9d9' style='background-color:#d9d9d9;'>&nbsp;<i>" & groupName & "</i></td></tr>" & chr(10)
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;'><b>Group Leader:</b></td>"
						a3 = a3 & "<td  colspan='2' bgcolor='#d9d9d9' style='background-color:#d9d9d9;'>&nbsp;" & leaderName & "</td></tr>" & chr(10)

						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Aspirational Focal Person:</b></td>"
						a3 = a3 & "<td colspan='2' bgcolor='#d9d9d9' style='background-color:#d9d9d9;border-top:1px solid #999999; padding-top:10px;'>&nbsp;" & aspfpFirstName & " " & aspfpLastName & "</td></tr>" & chr(10)
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;'><b>Aspirational Focal Person&#039;s Username:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;'>&nbsp;<b>" & aspfpUserName & "</b></td>" & chr(10)
						a3 = a3 & "<td rowspan='2' bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;'><div><a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&groupUsername=" & aspfpUserName & "&accessCode=" & aspfpPassword & "&autoLogin=1' class='linkMed' style='color:#1f497d;'>Click here to login automatically<img src='"& getUrl() &"/images/login_20px.png' style='vertical-align:middle;width:20px;height:20px;'></a></div></td></tr>" & chr(10)					
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000; padding-bottom:10px;'><b>Aspirational Focal Person&#039;s Access Code:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000; padding-bottom:10px;'>&nbsp;<b>" & aspfpPassword & "</b></td></tr>" & chr(10)

						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Dates Group is Open:</b></td>"
						a3 = a3 & "<td colspan='2' bgcolor='#d9d9d9' style='background-color:#d9d9d9;border-top:1px solid #999999; padding-top:10px;'>&nbsp;" & dateCollected & " to " & dateEnd & "</td></tr>" & chr(10)
						a3 = a3 & "</table></td></tr>" & chr(10)
						a3 = a3 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)

						'a4 = "<tr><td colspan='" & emailColSpan & "' style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
						'a4 = a4 & "<br /><a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&p_uid' class='linkMed'><b><u>Click here</u></b></a> to be directed to the login page to take your Inventory."
						'a4 = a4 & "</td></tr>" & chr(10)
						a4=""
						a7 = "<tr ><td colspan='" & emailColSpan & "' bgcolor='#1f497d' text='#ffffff' style='padding:8px;font-size:14pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;background-color:#1f497d;color:#ffffff;' align='center' height='30'>"
						a7 = a7 & "<a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&p_uid' class='linkMed' style='color:#ffffff;'><b><u>Click here to be directed to the login page to take your Assessment.</u></b></a><br>"
						a7 = a7 & "<a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&p_uid' class='linkMed' style='color:#ffffff;'>If the above link does not work, copy and paste the following URL below into your browser:</a><br>"
						a7 = a7 & "<a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&p_uid' class='linkMed' style='color:#ffffff;'>" & getUrl() & "instruments/login_inventory.asp</a>"
						a7 = a7 & "</td></tr>" & chr(10)
						aHtml = a1 & a2 & a3 & a4 & a7
						aHtml = "<tr><td colspan='" & emailColSpan & "'>" & aHtml & "</td></tr>" & chr(10) & getBlockCrLfHtml(emailColSpan)

						bHtml = block6Data & block8Data & getBlockCrLfHtml(emailColSpan)

						c1 = "If you have any questions, please feel free to contact us."
						c2 = "<br />&nbsp;<br />" & getAddressBlock2()
						cHtml = c1 & c2
						cHtml = "<tr><td colspan='" & emailColSpan & "'>" & cHtml & "</td></tr>" & chr(10) & getBlockCrLfHtml(emailColSpan)

	'					+++++	Assemble page to email to the site manager
						autoAFPEmailSubject = "Focal Person Instructions (Group " & groupCode & ")"
						autoAFPEmailMessage  = getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & autoUserEmailTitleHtml & aHtml & bHtml & cHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()
	'					Response.Write ( autoUserEmailMessage )
	response.write("<br><b>displaying 3</b>")
					end if

					'if autoAFPEmailMessage <> "" then 'jwtest
					'	response.write("<br /><b>email1 - leaderemail: " & leaderEmail & "<br />application: " & Application("mainEmail") & "<br />subj: " & autoLeaderEmailSubject & "<br />msg: " & replace(autoLeaderEmailMessage,"<","{lt}") & "</b>") 'jwtest
					'	sendEmail "jw4results@gmail.com","jw4results@gmail.com",autoAFPEmailSubject,autoAFPEmailMessage,0 'jwtest
					'end if 'jtest
					
response.write "<br><b>sending 3=emailFPInfo=" & emailFPInfo & "</b>"
					if emailFPInfo then
	'					+++++	Email copy to the group leader
	response.write("<br><b>sending 3</b>")
						if sendEmail("jw4results@gmail.com","jw4results@gmail.com",autoAFPEmailSubject,autoAFPEmailMessage,0) then emailOKFP = true ' ssi/functions_formatting
			
	'					+++++	Email copy to the site admin
	'					call sendEmail(application("adminEmail"),makeValidEmail(leaderEmail),autoFPEmailSubject,autoUserEmailMessage,0) ' ssi/functions_formatting			
	'					call sendEmail(Application("mainEmail"),makeValidEmail(leaderEmail),autoFPEmailSubject,autoUserEmailMessage,0) ' ssi/functions_formatting		
					end if
				end if

'				+++++	Create email for participants Using the ASI
				emailOKuser = false
				if emailUserSample then emailUserInfo = false ' do not send email
				if emailUserInfo or emailUserSample then ' email requested
					emailUserSample = true ' display email when emailed
					dim invcnt, invcount, invsuffix, descsuffix, asidesc, invdesc

					invcnt = 0
					if asiAllowed or evaluatorCount > -1 then invcnt=invcnt+1
					if oasiAllowed then invcnt=invcnt+1
					if aspAsiAllowed or aspEvalCount > -1 then invcnt=invcnt+1
					if aspOasiAllowed then invcnt=invcnt+1
					if assetAllowed then invcnt=invcnt+1
					if assetTaskAllowed then invcnt=invcnt+1
					if assetPosAllowed then invcnt=invcnt+1
					select case invcnt
'						case 1: invcount = "one": invsuffix = "y": descsuffix = "" 'removed to change Inventory to Assessment
						case 1: invcount = "one": invsuffix = "": descsuffix = ""
						case 2: invcount = "two": invsuffix = "s": descsuffix = "s"
						case 3: invcount = "three": invsuffix = "s": descsuffix = "s"
						case else: invcount = "a few": invsuffix = "s": descsuffix = "s"
					end select
					if evaluatorCount > -1 then
						asidesc = "ASI 360°"
						invdesc = "Evaluator"
						partdesc = "Evaluator"
					elseif aspEvalCount > -1 then
						asidesc = "A-ASI 360°"
						invdesc = "A-Evaluator"
						partdesc = "A-Evaluator"
					else
						asidesc = ""
						invdesc = "Assessment"
						partdesc = "ASI/OASI"
					end if

					autoUserEmailTitleHtml = "<tr><td colspan='" & emailColSpan & "' style='text-align:center;font-size:14pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b>Taking Your Online Connective Leadership Assessment" & invsuffix & "</b><br />&nbsp;</td></tr>" & chr(10)					
					
					a1 = "<tr><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
					a1 = a1 & "<tr><td colspan='" & emailColSpan & "' style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
					if evaluatorCount > -1 then
						a1 = a1 & "The Connective Leadership Institute (CLI) has been asked to provide you with access to take the online ASI 360° "
						a1 = a1 & "Assessment.  You have been designated as an Evaluator for this assessment.  Please review the Assessment Description "
						a1 = a1 & "and Login Information below."
					else
						a1 = a1 & "The Connective Leadership Institute (CLI) has been asked to provide you with access to take " & invcount & " of our leadership behavior assessments."
					end if
					a1 = a1 & "</td></tr>"
					a1 = a1 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)

					a2 = "<tr><td colspan='" & emailColSpan & "' style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b>" & asidesc & "Assessment Description" & descsuffix & ":</b></td></tr>" & chr(10)
					a2chk = ""
					if asiAllowed and evaluatorCount = -1 then 'not a 360 evaluator
						a2 = a2 & "<tr><td colspan='" & emailColSpan & "' bgcolor='#3b93f3' style='border:1px solid #000000;font-size:11pt;padding:5px;background-color:#3b93f3;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
						a2 = a2 & "The <span style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b><i>Achieving Styles Individual Leadership Inventory (ASI)</i></b></span> measures the leadership behaviors "
						a2 = a2 & "that individuals use to accomplish their goals. When taking this assessment, please answer the "
						a2 = a2 & "questions with regard to your own behavior."
						a2 = a2 & "</td></tr>"
						a2 = a2 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
						a2chk = "1"
					end if
					if oasiAllowed then
						a2 = a2 & "<tr><td colspan='" & emailColSpan & "' bgcolor='#d7625f' style='border:1px solid #000000;font-size:11pt;padding:5px;background-color:#d7625f;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
						a2 = a2 & "The <span style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b><i>Achieving Styles Organizational Inventory (OASI)</i></b></span> "
						a2 = a2 & "measures the leadership behaviors that an organization values and rewards.  When taking this assessment, please answer "
						a2 = a2 & "the questions in terms of the organization your group leader has specified."
						a2 = a2 & "</td></tr>"
						a2 = a2 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
						a2chk = "1"
					end if
					if aspAsiAllowed and aspEvalCount = -1 then 'not an A-360 evaluator
						a2 = a2 & "<tr><td colspan='" & emailColSpan & "' bgcolor='#dbe5f1' style='border:1px solid #000000;font-size:11pt;padding:5px;background-color:#dbe5f1;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
						a2 = a2 & "The <span style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b><i>Aspirational Achieving Styles Individual Leadership Inventory (A-ASI)</i></b></span> measures the leadership behaviors "
						a2 = a2 & "that individuals aspire to use in the future to accomplish their goals. When taking this assessment, please answer the questions in terms of the behavior you aspire to use in the future."
						a2 = a2 & "</td></tr>"
						a2 = a2 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
						a2chk = "1"
					end if
					if aspOasiAllowed then
						a2 = a2 & "<tr><td colspan='" & emailColSpan & "' bgcolor='#e5b8b7' style='border:1px solid #000000;font-size:11pt;padding:5px;background-color:#e5b8b7;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
						a2 = a2 & "The <span style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b><i>Aspirational Achieving Styles Organizational Inventory (A-OASI)</i></b></span> "
						a2 = a2 & "measures the leadership behaviors that you feel your organization should value and reward in the future. When taking this assessment, please answer the questions in terms of the organization your group leader has specified."
						a2 = a2 & "</td></tr>"
						a2 = a2 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
						a2chk = "1"
					end if
					if assetAllowed then
						a2 = a2 & "<tr><td colspan='" & emailColSpan & "' bgcolor='#ffff66' style='border:1px solid #000000;font-size:11pt;padding:5px;background-color:#ffff66;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
						a2 = a2 & "The <span style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b><i>Achieving Styles Situational Evaluation Technique (ASSET)</i></b></span> "
						a2 = a2 & "measures any specific role, task, team, or project in terms of the leadership behaviors that are necessary for success.  "
						a2 = a2 & "When taking this assessment, please answer the question with reference to the particular role, task, team or project that you "
						a2 = a2 & "are assessing."
						a2 = a2 & "</td></tr>"
						a2 = a2 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
						a2chk = "1"
					end if
					if assetTaskAllowed then
						a2 = a2 & "<tr><td colspan='" & emailColSpan & "' bgcolor='#8eb826' style='border:1px solid #000000;font-size:11pt;padding:5px;background-color:#8eb826;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
						a2 = a2 & "The <span style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b><i>Achieving Styles Situational Evaluation Technique (ASSET-T)</i></b></span> "
						a2 = a2 & "measures any specific task in terms of the leadership behaviors that are necessary for success. When taking this assessment, please answer the question with reference to the particular task that you are assessing."
						a2 = a2 & "</td></tr>"
						a2 = a2 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
						a2chk = "1"
					end if
					if assetPosAllowed then
						a2 = a2 & "<tr><td colspan='" & emailColSpan & "' bgcolor='#8eb826' style='border:1px solid #000000;font-size:11pt;padding:5px;background-color:#8eb826;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
						a2 = a2 & "The <span style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b><i>Achieving Styles Situational Evaluation Technique (ASSET-P)</i></b></span> "
						a2 = a2 & "measures any specific position in terms of the leadership behaviors that are necessary for success. When taking this assessment, please answer the question with reference to the particular position that you are assessing."
						a2 = a2 & "</td></tr>"
						a2 = a2 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
						a2chk = "1"
					end if
					if evaluatorCount > -1 then '360 evaluator
						a2 = a2 & "<tr><td colspan='" & emailColSpan & "' bgcolor='#f8a14a' style='border:1px solid #000000;padding:5px;background-color:#f8a14a;font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
						a2 = a2 & "The <span style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b><i>Achieving Styles 360° Feedback Inventory Suite (ASI360F & ASI360E) </i></b></span> "
						a2 = a2 & "consists of two Assessments: one that measures the individual leadership behaviors of a focal person (ASI360F) and another Assessment that measures perceptions of that person's behaviors, as seen by relevant peers, colleagues, direct reports, supervisors, clients/customers, acquaintances, etc. (ASI360E)."
						a2 = a2 & "<br />&nbsp;<br />" & fpFirstName & " " & fpLastName & " has been designated as the focal person for this Assessment, and you have been designated as an evaluator. Please answer the questions in terms of " & fpFirstName & " " & fpLastName & "&#039;s behavior."
						a2 = a2 & "</td></tr>"
						a2 = a2 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
						a2chk = "1"
					end if
					if aspEvalCount > -1 then 'sp 360 evaluator
						a2 = a2 & "<tr><td colspan='" & emailColSpan & "' bgcolor='#fbd3ab' style='border:1px solid #000000;padding:5px;background-color:#fbd3ab;font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
						a2 = a2 & "The <span style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b><i>Aspirational Achieving Styles 360° Feedback Inventory Suite (A-ASI360F & A-ASI360E) </i></b></span> "
						a2 = a2 & "consists of two Assessments: one that measures the leadership behaviors that a focal person aspires to use in the future to accomplish his or her goals (A-ASI360F) and another Assessment that measures the leadership behaviors that a focal person should aspire to use, as perceived by relevant others (A-ASI360E)."
						a2 = a2 & "<br />&nbsp;<br />" & aspfpFirstName & " " & aspfpLastName & " has been designated as the focal person for this Assessment, and you have been designated as an evaluator. Please answer the questions in terms of the behaviors you would like " & aspfpFirstName & " " & aspfpLastName & " to use in the future."
						a2 = a2 & "</td></tr>"
						a2 = a2 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
						a2chk = "1"
					end if
					if a2chk = "" then
						a2 = a2 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
					end if
					
					a3 = "<tr><td colspan='" & emailColSpan & "' style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b>" & invdesc & " Login Information:</b></td></tr>" & chr(10)
					a3 = a3 & "<tr><td colspan='" & emailColSpan & "'>"
					a3 = a3 & "<table cellpadding='3' cellspacing='0' border='0' width='100%' style='border:2px solid #999999;'>"
					a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;width:40%;'><b>Group Code:</b></td>"
					a3 = a3 & "<td colspan='2' bgcolor='#d9d9d9' style='background-color:#d9d9d9;width:60%;'>&nbsp;" & groupCode & "</td></tr>" & chr(10)
					a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;'><b>Group Name:</b></td>"
					a3 = a3 & "<td  colspan='2'bgcolor='#d9d9d9' style='background-color:#d9d9d9;'>&nbsp;<i>" & groupName & "</i></td></tr>" & chr(10)
					a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;'><b>Group Leader:</b></td>"
					a3 = a3 & "<td   colspan='2' bgcolor='#d9d9d9' style='background-color:#d9d9d9;'>&nbsp;" & leaderName & "</td></tr>" & chr(10)

					if evaluatorCount > -1 then
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Focal Person:</b></td>"
						a3 = a3 & "<td colspan='2' bgcolor='#d9d9d9' style='background-color:#d9d9d9;border-top:1px solid #999999; padding-top:10px;'>&nbsp;" & fpFirstName & " " & fpLastName & "</td></tr>" & chr(10)
					end if
					
					if asiAllowed or oasiAllowed or (evaluatorCount > -1 and partdesc="Evaluator") then 'check in case old setup which didn't set all variables
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>" & partdesc & " Username:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & userName & "</b></td>" & chr(10)
						a3 = a3 & "<td rowspan='2' bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'><div><a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&groupUsername=" & userName & "&accessCode=" & password & "&autoLogin=1' class='linkMed' style='color:#1f497d;'>Click here to login automatically<img src='"& getUrl() &"/images/login_20px.png' style='vertical-align:middle;width:20px;height:20px;'></a></div></td></tr>" & chr(10)
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;'><b>" & partdesc & " Access Code:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & password & "</b></td></tr>" & chr(10)
					end if

					if aspEvalCount > -1 then
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Aspirational Focal Person:</b></td>"
						a3 = a3 & "<td colspan='2' bgcolor='#d9d9d9' style='background-color:#d9d9d9;border-top:1px solid #999999; padding-top:10px;'>&nbsp;" & aspfpFirstName & " " & aspfpLastName & "</td></tr>" & chr(10)
					end if
					
					if aspAsiAllowed or aspOasiAllowed or (aspEvalCount > -1 and partdesc="Evaluator") then 'check in case old setup which didn't set all variables
						if aspEvalCount > -1 then
							a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Aspirational " & partdesc & " Username:</b></td>"
							a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & asiAsp360userName & "</b></td>" & chr(10)
							a3 = a3 & "<td rowspan='2' bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'><div><a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&groupUsername=" & asiAsp360userName & "&accessCode=" & asiAsp360password & "&autoLogin=1' class='linkMed' style='color:#1f497d;'>Click here to login automatically<img src='"& getUrl() &"/images/login_20px.png' style='vertical-align:middle;width:20px;height:20px;'></a></div></td></tr>" & chr(10)
							a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;'><b>Aspirational " & partdesc & " Access Code:</b></td>"
							a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & asiAsp360password & "</b></td></tr>" & chr(10)
						else
							a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Aspirational ASI/OASI Username:</b></td>"
							a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & aspasiuserName & "</b></td>" & chr(10)
							a3 = a3 & "<td rowspan='2' bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'><div><a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&groupUsername=" & aspasiuserName & "&accessCode=" & aspasipassword & "&autoLogin=1' class='linkMed' style='color:#1f497d;'>Click here to login automatically<img src='"& getUrl() &"/images/login_20px.png' style='vertical-align:middle;width:20px;height:20px;'></a></div></td></tr>" & chr(10)
							a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;'><b>Aspirational ASI/OASI Access Code:</b></td>"
							a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & aspasipassword & "</b></td></tr>" & chr(10)
						end if
					end if

					if assetAllowed then
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Asset Username:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & username & "</b></td>" & chr(10)
						a3 = a3 & "<td rowspan='2' bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'><div><a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&groupUsername=" & username & "&accessCode=" & password & "&autoLogin=1' class='linkMed' style='color:#1f497d;'>Click here to login automatically<img src='"& getUrl() &"/images/login_20px.png' style='vertical-align:middle;width:20px;height:20px;'></a></div></td></tr>" & chr(10)
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;'><b>Asset Access Code:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & password & "</b></td></tr>" & chr(10)
					end if

					if assetTaskAllowed then
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Asset-Task Username:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & assetTaskUsername & "</b></td>" & chr(10)
						a3 = a3 & "<td rowspan='2' bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'><div><a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&groupUsername=" & assetTaskUsername & "&accessCode=" & assetTaskPassword & "&autoLogin=1' class='linkMed' style='color:#1f497d;'>Click here to login automatically<img src='"& getUrl() &"/images/login_20px.png' style='vertical-align:middle;width:20px;height:20px;'></a></div></td></tr>" & chr(10)
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;'><b>Asset-Task Access Code:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & assetTaskPassword & "</b></td></tr>" & chr(10)
					end if

					if assetPosAllowed then
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Asset-Position Username:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & assetPosUsername & "</b></td>" & chr(10)
						a3 = a3 & "<td rowspan='2' bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'><div><a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&groupUsername=" & assetPosUsername & "&accessCode=" & assetPosPassword & "&autoLogin=1' class='linkMed' style='color:#1f497d;'>Click here to login automatically<img src='"& getUrl() &"/images/login_20px.png' style='vertical-align:middle;width:20px;height:20px;'></a></div></td></tr>" & chr(10)
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;'><b>Asset-Position Access Code:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & assetPosPassword & "</b></td></tr>" & chr(10)
					end if

					a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999;'><b>Dates Group is Open:</b></td>"
					a3 = a3 & "<td colspan='2' bgcolor='#d9d9d9' style='background-color:#d9d9d9;border-top:1px solid #999999;'>&nbsp;" & dateCollected & " to " & dateEnd & "</td></tr>" & chr(10)
					a3 = a3 & "</table></td></tr>" & chr(10)
					a3 = a3 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)

					'a4 = "<tr><td colspan='" & emailColSpan & "' style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
					'a4 = a4 & "<br /><a href='" & getUrl() & "tools/account_login.asp?task=login' class='linkMed'><b><u>Click here</u></b></a> to be directed to the login page to take your Inventory."
					'a4 = a4 & "</td></tr>" & chr(10)
					a4 = ""
					a7 = "<tr><td colspan='" & emailColSpan & "' bgcolor='#1f497d' text='#ffffff' style='padding:8px;font-size:14pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;background-color:#1f497d;color:#ffffff;' align='center' height='30'>"
					a7 = a7 & "<a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&p_uid' class='linkMed' style='color:#ffffff;'><b><u>Click here to be directed to the login page to take your Assessment.</u></b></a><br>"
					a7 = a7 & "<a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&p_uid' class='linkMed' style='color:#ffffff;'>If the above link does not work, copy and paste the following URL below into your browser:</a><br>"
					a7 = a7 & "<a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&p_uid' class='linkMed' style='color:#ffffff;'>" & getUrl() & "instruments/login_inventory.asp</a>"
					a7 = a7 & "</td></tr>" & chr(10)
					aHtml = a1 & a2 & a3 & a4 & a7
					aHtml = "<tr><td colspan='" & emailColSpan & "'>" & aHtml & "</td></tr>" & chr(10) & getBlockCrLfHtml(emailColSpan)

					bHtml = block6Data & block8Data & getBlockCrLfHtml(emailColSpan)

					c1 = "If you have any questions, please feel free to contact us."
					c2 = "<br />&nbsp;<br />" & getAddressBlock2()
					cHtml = c1 & c2
					cHtml = "<tr><td colspan='" & emailColSpan & "'>" & cHtml & "</td></tr>" & chr(10) & getBlockCrLfHtml(emailColSpan)

'					+++++	Assemble page to email to the site manager
					if partdesc = "ASI/OASI" then
						partdesc = "Participant"
					end if
					autoUserEmailSubject = partdesc & " Instructions (Group " & groupCode & ")"
					autoUserEmailMessage  = getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & autoUserEmailTitleHtml & aHtml & bHtml & cHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()
'					Response.Write ( autoUserEmailMessage )
	response.write("<br><b>displaying 4</b>")
				end if
				
				'if autoUserEmailMessage <> "" then 'jwtest
				'	response.write("<br /><b>email1 - leaderemail: " & leaderEmail & "<br />application: " & Application("mainEmail") & "<br />subj: " & autoUserEmailSubject & "<br />msg: " & replace(autoUserEmailMessage,"<","{lt}") & "</b>") 'jwtest
				'	sendEmail "jw4results@gmail.com","jw4results@gmail.com",autoUserEmailSubject,autoUserEmailMessage,0 'jwtest
				'end if 'jwtest
				
				if emailUserInfo then
'					+++++	Email copy to the group leader
	response.write("<br><b>sending 4</b>")
					if sendEmail("jw4results@gmail.com","jw4results@gmail.com",autoUserEmailSubject,autoUserEmailMessage,0) then emailOKuser = true ' ssi/functions_formatting
		
'					+++++	Email copy to the site admin
'					call sendEmail(application("adminEmail"),makeValidEmail(leaderEmail),autoUserEmailSubject,autoUserEmailMessage,0) ' ssi/functions_formatting			
'					call sendEmail(Application("mainEmail"),makeValidEmail(leaderEmail),autoUserEmailSubject,autoUserEmailMessage,0) ' ssi/functions_formatting		
				end if

			end if ' processForm
			
	end select
	
	if s1 <> "" and not (emailOKleader or emailOKuser) then
		msgText = msgText & "<br /><font color='red'><b>No information was emailed. Please select the check boxes to email information."
	end if
	if emailOKleader then msgText = msgText & "<br /><img src='../images/system/icon_check.gif' width='18' height='18'>&nbsp;The group leader overview information has been emailed <font color='#009900'>successfully</font>."
	if emailOKFP then msgText = msgText & "<br /><img src='../images/system/icon_check.gif' width='18' height='18'>&nbsp;The group focal person information has been emailed <font color='#009900'>successfully</font>."
	if emailOKuser then msgText = msgText & "<br /><img src='../images/system/icon_check.gif' width='18' height='18'>&nbsp;The group participant information has been emailed <font color='#009900'>successfully</font>."
	if msgText <> "" then msgText = msgText & "<br />&nbsp;"
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>
<meta name="description" content>
<meta name="keywords" content>

<link rel="stylesheet" href="../styles.css" type="text/css">
<link rel="stylesheet" href="../resource_center.css" type="text/css">

</head>

<body>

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
		'	+++++	Create block2Data, A-ASI info
			createBlockCnt = createBlockCnt + 1
			block2aData = createBlock("13AR",emailTableWidth,emailColSpan)
			if rCount = 0 then block2aData = ""
			
		'	++++++++++++++++++++++++++++++++++++++++++
		'	+++++	Create block3Data, OASI info
			createBlockCnt = createBlockCnt + 1
			block3Data = createBlock("13O",emailTableWidth,emailColSpan)
			if rCount = 0 then block3Data = ""
			
		'	++++++++++++++++++++++++++++++++++++++++++
		'	+++++	Create block3Data, A-OASI info
			createBlockCnt = createBlockCnt + 1
			block3aData = createBlock("13AO",emailTableWidth,emailColSpan)
			if rCount = 0 then block3aData = ""
			
		'	++++++++++++++++++++++++++++++++++++++++++
		'	+++++	Create block4Data, ASSET info
			createBlockCnt = createBlockCnt + 1
			block4Data = createBlock("13A",emailTableWidth,emailColSpan)
			if rCount = 0 then block4Data = ""

			createBlockCnt = createBlockCnt + 1
			block4bData = createBlock("13TA",emailTableWidth,emailColSpan)
			if rCount = 0 then block4bData = ""

			createBlockCnt = createBlockCnt + 1
			block4cData = createBlock("13PA",emailTableWidth,emailColSpan)
			if rCount = 0 then block4cData = ""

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

		'	++++++++++++++++++++++++++++++++++++++++++
		'	+++++	Create block7Data, A-360 evaluators
			createBlockCnt = createBlockCnt + 1
			block7aData = createBlock("13AE",emailTableWidth,emailColSpan)
			if rCount = 0 then block7aData = ""

			if chkedCbTot = 0 then
				'no selections made
				errorhdr = "<br />&nbsp;<br /><center><b><span style='font-size:18;color:red;'>You Must Select One Or More Participants To Email</span></b></center>"
			else
				'first time through or selections made
				errorhdr = ""
			end if

			blockhdr = "<center><b><span style='font-size:22;'>Email ID#'s For Participants Of Group " & groupCode
			blockhdr = blockhdr & "<br />To Review Their Results</span></b></center>"
			blockhdr = blockhdr & errorhdr
			completeReportPage = block1Data & blockhdr & block2Data & block2aData & block3Data & block3aData & block4Data & block4bData & block4cData & block5Data & block7Data & block7aData
			allBlockData = block2Data & block2aData & block3Data & block3aData & block4Data & block4bData & block4cData & block5Data & block7Data & block7aData
			allBlockData = replace(allBlockData," ","")
			emailList = completeReportPage
			emailList = emailList & "<br /><center><input type='submit' value='Send email to the selected participants' class='submit' name='s2'>"
			emailList = emailList & "&nbsp;&nbsp;<input type='button' value='Back to Resource Center' class='submit' onclick='backToResCenter();'></center>"
			emailList = emailList & getBlockCrLfHtml(colSpan)
			set rsDB = Nothing
%>			
			<form method="post" action="group_tools_tst.asp?task=emailPass&gc=<%=groupCode%>" name="editForm">
			<input type="hidden" name="processForm" value="true">
			<input type="hidden" name="groupCode" value="<%=groupCode%>">
			<!------------------------------------------------------------------------------------>			
			<tr>
				<td colspan="<%=colSpan%>">
					<%if allBlockData = "" then%>
					<b>There are no participants in this group to email</b>
					<%else%>
						<br /><%=emailList%>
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
			<form method="post" action="group_tools_tst.asp?task=autoEmails" name="editForm">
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
				<br />This email welcomes the group leader to the ASI and notifies them that the group is set up and ready to use.  Access codes the group leader needs to log into the ASI Certified Practitioners' Resource Center are contained in this email as well as links to other helpful documents and instructions. This email is intended for Certified Practitioners only and not individual participants.
				<br /><input type="hidden" name="emailLeaderSample" value="false"><a href="javascript:document.editForm.emailLeaderSample.value='true';document.editForm.emailUserInfo.value='false';document.editForm.submit();" class="linkMed"><img src="../images/nav_dot.gif" border="0" WIDTH="10" HEIGHT="18">&nbsp;Display a sample of this email without emailing it</a></td>
			</tr>
			<tr>
				<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="16"></td>
			</tr>
			<tr>
				<td colspan="<%=colSpan%>"><input type="checkBox" name="emailUserInfo" value="true" <%if emailUserInfo then Response.Write(" checked")%>> <b>Yes, Send Instructions for Using An Assessment Online and Login Codes</b>
				<br />This email contains instructions for using an assessment online. The Username and Password needed by participants to login and use an assessment online as part of a pre-paid group are contained in this email.  This email is sent to the group leader and the group leader can then forward it to the participants in their group.
				<br /><input type="hidden" name="emailUserSample" value="false"><a href="javascript:document.editForm.emailUserSample.value='true';document.editForm.emailLeaderInfo.value='false';document.editForm.submit();" class="linkMed"><img src="../images/nav_dot.gif" border="0" WIDTH="10" HEIGHT="18">&nbsp;Display a sample of this email without emailing it</a></td>
			</tr>
			<tr>
				<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
			</tr>
			<tr>
				<td colspan="<%=colSpan%>"><br /><img src="../images/system/icon_system_keywords.gif" width="18" height="18">&nbsp;<a href="group_tools_tst.asp?task=emailPass&gc=<%=groupCode%>" class="linkMed">Email a participant in this group the ID# required to login and view their results.</a></td>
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
		if AaspEvalCount > -1 then Response.Write ("<p align='center' class='fontMed'><b>Email subject:&nbsp;" & autoAFPEmailSubject & "</b></p>" & autoAFPEmailMessage)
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
				lblInitials_t = "ASI"
				lblText = "Individual Inventory (ASI)"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.phoneNum "
				fromSQL = "FROM (contact INNER JOIN demog ON contact.ID = demog.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13R' AND activeRecord=true"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, instConn, 0,1
				
			case "13AR"
				lblTypeCode = "" ' used in fullNameLink group_user_edit.asp
				inventoryColor = "#9999cc" ' Use an ASI as the default
				lblInitials = "A-ASI"
				lblInitials_t = "ASP_ASI"
				lblText = "Aspirational Individual Inventory (A-ASI)"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.phoneNum "
				fromSQL = "FROM (contact INNER JOIN demog ON contact.ID = demog.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13AR' AND activeRecord=true"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, instConn, 0,1
				
			case "13O"
				lblTypeCode = "" ' used in fullNameLink group_user_edit.asp
				inventoryColor = "#99ff99"
				lblInitials = "OASI"
				lblInitials_t = "OASI"
				lblText = "Organizational Inventory (OASI)"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.phoneNum "
				fromSQL = "FROM (contact INNER JOIN demog ON contact.ID = demog.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13O' AND activeRecord=true"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, instConn, 0,1
				
			case "13AO"
				lblTypeCode = "" ' used in fullNameLink group_user_edit.asp
				inventoryColor = "#99ff99"
				lblInitials = "A-OASI"
				lblInitials_t = "ASP_OASI"
				lblText = "Aspirational Organizational Inventory (A-OASI)"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.phoneNum "
				fromSQL = "FROM (contact INNER JOIN demog ON contact.ID = demog.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13AO' AND activeRecord=true"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, instConn, 0,1
	
			case "13E"
				lblTypeCode = "" ' used in fullNameLink group_user_edit.asp
				inventoryColor = application("graphColor360")
				lblInitials = "Evaluator"
				lblInitials_t = "Evaluator"
				lblText = "Evaluator Inventory (13EM/13EF)"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.phoneNum "
				fromSQL = "FROM (contact INNER JOIN demog ON contact.ID = demog.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND (lblVersion = '13EM' OR lblVersion = '13EF') AND activeRecord=true"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, instConn, 0,1
	
			case "13AE"
				lblTypeCode = "" ' used in fullNameLink group_user_edit.asp
				inventoryColor = application("graphColor360")
				lblInitials = "A-Evaluator"
				lblInitials_t = "A-Evaluator"
				lblText = "Aspirational Evaluator Inventory (13AEM/13AEF)"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.phoneNum "
				fromSQL = "FROM (contact INNER JOIN demog ON contact.ID = demog.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND (lblVersion = '13AEM' OR lblVersion = '13AEF') AND activeRecord=true"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, instConn, 0,1
			
			case "13A"
				lblTypeCode = "A" ' used in fullNameLink group_user_edit.asp
				inventoryColor = "#ffcc99"
				lblInitials = "ASSET"
				lblInitials_t = "ASSET"
				lblText = "Situational Evaluation Technique (ASSET)"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.assetTitle, contact.email, userInfo.phoneNum "
				fromSQL = "FROM contact INNER JOIN userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13A' AND activeRecord=true"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, assetConn, 0,1
			
			case "13TA"
				lblTypeCode = "TA" ' used in fullNameLink group_user_edit.asp
				inventoryColor = "#ffcc99"
				lblInitials = "ASSET"
				lblInitials_t = "ASSET"
				lblText = "Situational Evaluation Technique (ASSET-T)"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.assetTitle, contact.email, userInfo.phoneNum "
				fromSQL = "FROM contact INNER JOIN userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13TA' AND activeRecord=true"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, assetConn, 0,1
			
			case "13PA"
				lblTypeCode = "PA" ' used in fullNameLink group_user_edit.asp
				inventoryColor = "#ffcc99"
				lblInitials = "ASSET"
				lblInitials_t = "ASSET"
				lblText = "Situational Evaluation Technique (ASSET-P)"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.assetTitle, contact.email, userInfo.phoneNum "
				fromSQL = "FROM contact INNER JOIN userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13PA' AND activeRecord=true"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, assetConn, 0,1
					
			case "13C"
				lblTypeCode = "C" ' used in fullNameLink group_user_edit.asp
				inventoryColor = "#999999"
				lblInitials = "Composite"
				lblInitials_t = "Composite"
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
			lblVersion = rsDB("lblVersion") ' 13R (ASI), 13O (OASI), 13A ASSET,13TA,13PA, 13F,13M,13G, 13FO, 13MO, 13GO, 13C db comp. 13AR, 13AO
			
			rowFormat = "tableFont"
			while not rsDB.EOF ' display records
				emailLink = "<font color='red'>No Email</font>"
				emailAddr = ""
				phoneNum = "&nbsp;"
				lblDate = setDate(rsDB("lblDate"))
				aLblDate=Split(lblDate,"/") 'split out each date field into an array
				newLblDate=""
				for each d in aLblDate
				  newD=Right("0" & d, 2) 'add leading 0's to date fields
				  if newLblDate="" then
					newLblDate=newD
				  else
					newLblDate=newLblDate & "/" & newD
				  end if
				next
				lblDate=newLblDate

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
				
				if lblVersion <> "13A" and lblVersion <> "13TA" and lblVersion <> "13PA" and lblVersion <> "13C" then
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
				
'				Response.Write("<br />lastName= " & lastName )
'				Response.Write("<br />urlencode= " & server.URLEncode(lastName) )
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
					
					case "13TA"
						fullName = rsDB("assetTitle")
						fullName = "<font color='#663300'>" & fullName & "</font>"
						
		'				recDisplay = "asset_edit.asp?ID=" & ID
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "A'><img src='" & getServerImageUrl() & "images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						printLink = "<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='" & getServerImageUrl() & "images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
						lblType = "TA"
					
					case "13PA"
						fullName = rsDB("assetTitle")
						fullName = "<font color='#663300'>" & fullName & "</font>"
						
		'				recDisplay = "asset_edit.asp?ID=" & ID
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "A'><img src='" & getServerImageUrl() & "images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						printLink = "<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='" & getServerImageUrl() & "images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
						lblType = "PA"
					
					case "13C"
		'				recDisplay = "composites_db_edit.asp?compositeID=" & ID
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "C'><img src='" & getServerImageUrl() & "images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						printLink = "<a href='../instruments/results.asp?passLevel=dbCompResults&view=true&ID=" & ID & "&lastName=" & lastName & "'><img src='" & getServerImageUrl() & "images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
						lblType = "C"
						
					case "13G","13F","13M","13GO","13FO","13MO" , "13AG","13AF","13AM","13AGO","13AFO","13AMO"
						fullName = "<font color='#666666'>" & fullName & "</font>"
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ng=" & groupCode & "&lbl=" & lblVersion & "'><img src='" & getServerImageUrl() & "images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						lblType = "C"
					
					case "13EG","13EF" , "13AEG","13AEF"
			'			fullName = "<font color='#666666'>" & fullName & "</font>"
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='" & getServerImageUrl() & "images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						lblType = "E"
					
			'			subGraphVersion = "Group Evaluator Composite"
			'			extraWhereSql = " AND (lblVersion='13EM' OR lblVersion='13EF')" ' calculate composite
			'			subPrintIcon = "&nbsp;"
			
					case "13O", "13AO"
'						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "A'><img src='" & getServerImageUrl() & "images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
				'		graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='" & getServerImageUrl() & "images/system/icon_system_oasi.gif' width='18' height='18' border='0'></a>"
		'				recDisplay = "inventory_display.asp?ID=" & ID
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13o_male.gif' width='18' height='18' border='0'></a>" ' male
						if theSex = "F" then graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13o_female.gif' width='18' height='18' border='0'></a>" ' female
						printLink = "<a href='../instruments/results.asp?passLevel=results&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='" & getServerImageUrl() & "images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
				
					case else ' 13R, 13AR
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
		subBlockHeading = "<!--subBlockHdg--><div align='center'><center><table class='tableStyle2a' border='0' cellpadding='3' cellspacing='0' width='590'>" & chr(10)
'		subBlockHeading = "<!--subBlockHdg--><div align='center'><table class='tableStyle2a' border='0' cellpadding='3' cellspacing='0' width='590'>" & chr(10)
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
			frameSetup = frameSetup & "  <td valign='middle' width='20' bgcolor='" & inventoryColor & "'><img src='" & getServerImageUrl() & "images/text_" & lCase(lblInitials) & ".gif' border='0'></td>" & chr(10) ' colored column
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
		userConfirmText = userConfirmText & "Here are instructions and login information needed to view the results of your Assessment online." & vbCrLf & vbCrLf
		userConfirmText = userConfirmText & "Please visit the Achieving Styles website at http://assess.connectiveleadership.com/instruments/login_inventory.asp?passLevel=results and enter your ASI ID# and Last Name." & vbCrLf & vbCrLf
		userConfirmText = userConfirmText & "Enter your:" & vbCrLf
		userConfirmText = userConfirmText & "ASI ID#: " & ID & vbCrLf
		userConfirmText = userConfirmText & "Last Name: " & lastName & vbCrLf & "Then click 'Login'" & vbCrLf & vbCrLf
		userConfirmText = userConfirmText & "The polar graph and narrative text will display.  You may return to the ASI website and view your results at any time.  To print the results use the 'Print' features from your browsers File > Print menu." & vbCrLf & vbCrLf
		userConfirmText = userConfirmText & "Thank you for using an Achieving Styles Instrument.  Please feel free to contact us any questions you may have." & vbCrLf & vbCrLf
		userConfirmText = userConfirmText & Application("companyName") & vbCrLf
		userConfirmText = userConfirmText & "www." & Application("domainName") & vbCrLf
		userConfirmText = userConfirmText & Application("phoneNum") & vbCrLf

		userEmailSubject = Application("companyInitials") & " Assessment Results Access"
		
	response.write("<br><b>sending 5</b>")
		if sendEmail("jw4results@gmail.com","jw4results@gmail.com",userEmailSubject,userConfirmText,1) then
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
			autoEmailTitle = "<b>" & userEmailSubject & "</b><br />(Automatic Administrative email)<br />&nbsp;"
			autoEmailTitleHtml =					  "<tr class='fontMed'>" & chr(10)
			autoEmailTitleHtml = autoEmailTitleHtml & "  <td colspan='" & emailColSpan & "'>" & autoEmailTitle & "</td>" & chr(10)
			autoEmailTitleHtml = autoEmailTitleHtml & "</tr>" & chr(10)	
			autoEmailInfoHtml = "<tr><td colspan='" & emailColSpan & "'>The password to access Assessment results online has been requested and emailed to " & firstName & " " & lastName & " from your group #" & groupCode & ".</td></tr>" '  & " at " & email & "
			
			'+++++	Assemble page to email to the site manager
			if not personalPrivacy then 'don't email if private because shows names of participants getting codes
				autoEmailSubject = userEmailSubject & " (Administrative copy)"
				autoEmailMessage  = getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & autoEmailTitleHtml & autoEmailInfoHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()
				'+++++	Email copy to the group leader
				leaderID = getMemberIDfromGroupCode(groupCode) ' functions_extras
	response.write("<br><b>sending 6</b>")
				call sendEmail("jw4results@gmail.com","jw4results@gmail.com",autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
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
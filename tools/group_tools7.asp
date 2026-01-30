<%
'	ver 1/7/2020, increased script timeout for this page from 90 (default) to 360 seconds
Server.ScriptTimeout = 360
%>
<%
'	ver 1/21/2007
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
'	required to display foreign language characters in Unicode format
	CodePage = 65001
	Response.CharSet = "utf-8"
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
	if not session("memberAccess") and not session("passAccess") then Response.Redirect("account_login.asp?task=logout1")
	
	Set rsDB = Server.CreateObject("ADODB.RecordSet")
	
	processForm = checkNull(Request.Form("processForm"),"t/f")
	
	groupCode = Request.QueryString("gc")
	thisTask = Request.QueryString("task")
	emailPreface = Request.Form("emailPreface")
	emailPreface = Replace(emailPreface,vbCrLf,"<br>") 'preserve line breaks
	if not(emailPreface = "") then emailPreface = emailPreface & "<hr>"

	groupTypeID = Request.Form("groupTypeID")

	formASI = Request.Form("13R")
	formAspASI = Request.Form("13AR")
	formOASI = Request.Form("13O")
	formAspOASI = Request.Form("13AO")

	formEval = Request.Form("13EF")
	formAspEval = Request.Form("13AEF")

	formASSET = Request.Form("13A")
	formPosASSET = Request.Form("13PA")
	'changed from 13PA to 13TA to match invite form
	formTaskASSET = Request.Form("13TA")

	lbl360type = Request.Form("lbl360type")

	emailTo = Request.Form("emailTo2Input")
	emailTo = Split(emailTo, ",")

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

			ID = Request.QueryString("ID")
			firstName = Request.QueryString("firstName")
			lastName = Request.QueryString("lastName")
			groupCode = Request.QueryString("groupCode")
			email = Request.QueryString("email")
			call sendCodes(ID,firstName,lastName,groupCode,email)
			sendCodesDone = "good"
			Response.Cookies("sendCodesDone") = "good"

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
				rsDB.Open "SELECT account.password FROM records.account WHERE ID=" & leaderID, recordsConn, 1, 1
				if not rsDB.bof and not rsDB.eof then leaderPassword = rsDB("password")
				rsDB.Close
		
'				Get group log info
		'		SQL = "SELECT info.* FROM info WHERE groupCode=" & groupCode
				SQL = "SELECT info.*, infoInfo.* FROM log.info INNER JOIN log.infoInfo ON info.logID = infoInfo.logID WHERE groupCode=" & groupCode
				rsDB.Open SQL, logConn,0,1
				if rsDB.BOF and rsDB.EOF then ' no record found
					rsDB.Close
					set rsDB = Nothing
					Response.Redirect("account.asp?msgCode=10&search=hold")		
				end if	
					
				dateCollected = FormatDateTime(rsDB("dateCollected"),vbgeneraldate)
		'		dateClosed = rsDB("dateClosed")
				dateEnd = FormatDateTime(rsDB("dateEnd"),vbgeneraldate) ' estimated close date
	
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

				'asiAllowed = rsDB("asiAllowed") ' a group username / password will allow inventory access
				'if not (formASI = 1) then asiAllowed = null

				'oasiAllowed = rsDB("oasiAllowed") ' a group username / password will allow inventory access
				'if not (formOASI = 1) then oasiAllowed = null

				'aspAsiAllowed = rsDB("aspAsiAllowed") ' a group username / password will allow inventory access
				'if not (formAspASI = 1) then aspAsiAllowed = null

				'aspOasiAllowed = rsDB("aspOasiAllowed") ' a group username / password will allow inventory access
				'if not (formAspOASI = 1) then aspOasiAllowed = null

				'assetAllowed = rsDB("assetAllowed") ' a group username / password will allow inventory access
				'if not(formASSET = 1) then	assetAllowed = null

				'assetTaskAllowed = rsDB("assetTaskAllowed") ' a group username / password will allow inventory access
				'if not(formTaskASSET = 1) then	assetTaskAllowed = null

				'assetPosAllowed = rsDB("assetPosAllowed") ' a group username / password will allow inventory access
				'if not(formPosASSET = 1) then assetPosAllowed = null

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
				block6Data = block6Data & "<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & getUrl() & "instruments/faq_asi.asp' class='linkMed' target='_blank'><u>Frequently Asked Questions</u></a>"
				block6Data = block6Data & "</td></tr>" & chr(10)

				'	Web based 'simple' instructions link
				block8Data = "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
				block8Data = block8Data & "<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & getUrl() & "instruments/usingtheASI.asp' class='linkMed' target='_blank'><u>Brief instructions for Using a Connective Leadership Assessment</u></a>"
				block8Data = block8Data & "</td></tr>" & chr(10)

				
'				+++++	Create group leader welcome email
				emailOKleader = false
				if emailLeaderSample then emailLeaderInfo = false ' do not send email
				if emailLeaderInfo or emailLeaderSample then ' email requested
					emailLeaderSample = true ' display email when emailed
					'response.write("emailLeaderSample=" & emailLeaderSample)
					dim partdesc
					if lbl360type = "13EF" or lbl360type = "13AEF" then
						partdesc = "Evaluator"
						if lbl360type = "13AEF" then
							partdesc = "A-Evaluator"
						end if
					else
'						partdesc = "Participant"
						partdesc = "ASI/OASI"
					end if

'				+++++	group leader
					autoLeaderEmailTitleHtml = "<tr><td colspan='" & emailColSpan & "' style='text-align:center;font-size:14pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b>Group Leader Instructions"
					if lbl360type = "13EF" or lbl360type = "13AEF" then
						autoLeaderEmailTitleHtml = autoLeaderEmailTitleHtml & " for ASI 360&deg; and Aspirational ASI 360&deg;"
					elseif lbl360type = "13EF" then
						autoLeaderEmailTitleHtml = autoLeaderEmailTitleHtml & " for ASI 360&deg;"
					elseif lbl360type = "13AEF" then
						autoLeaderEmailTitleHtml = autoLeaderEmailTitleHtml & " for Aspirational ASI 360&deg;"
					end if
					autoLeaderEmailTitleHtml = autoLeaderEmailTitleHtml & " (Group " & groupCode & ")</b></td></tr>" & chr(10)
					
					a1 = "<tr><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
					a1 = a1 & "<tr><td colspan='" & emailColSpan & "' style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>Hello " & leaderName & "," & chr(10)
					
'				+++++	group leader
					if evaluatorCount > -1 and aspEvalCount > -1 then
						a2 = "<br />&nbsp;<br />Thank you for submitting your request to open an ASI 360&deg; group and Aspirational ASI 360&deg; group. Your request has been processed, and your group is now open!" & chr(10)
						a2 = a2 & "<br />&nbsp;<br />Below you will find two sets of login codes for the ASI 360&deg; group and two sets for the Aspirational ASI 360&deg; group : (1) the focal person, and (2) the evaluator(s). Please refer to these log-in codes for any questions your group members may have about accessing their assessments." & chr(10)
						a2 = a2 & "<br />&nbsp;<br />In addition to this email, you will also be receiving two other emails entitled, &quot;Focal Person Instructions,&quot; and &quot;Evaluator Instructions.&quot; Each of these emails contains the unique login information for each member of the ASI 360&deg; and Aspirational ASI 360&deg; assessment. Please make sure to forward the correct instructional email to the appropriate participant."
					elseif evaluatorCount > -1 then
						a2 = "<br />&nbsp;<br />Thank you for submitting your request to open an ASI 360&deg; group. Your request has been processed, and your group is now open!" & chr(10)
						a2 = a2 & "<br />&nbsp;<br />Below you will find two sets of login codes for: (1) the focal person, and (2) the evaluator(s). Please refer to these log-in codes for any questions your group members may have about accessing their assessments." & chr(10)
						a2 = a2 & "<br />&nbsp;<br />In addition to this email, you will also be receiving two other emails entitled, &quot;Focal Person Instructions,&quot; and &quot;Evaluator Instructions.&quot; Each of these emails contains the unique login information for each member of the ASI 360&deg; assessment. Please make sure to forward the correct instructional email to the appropriate participant."
					elseif aspEvalCount > -1 then
						a2 = "<br />&nbsp;<br />Thank you for submitting your request to open an Aspirational ASI 360&deg; group. Your request has been processed, and your group is now open!" & chr(10)
						a2 = a2 & "<br />&nbsp;<br />Below you will find two sets of login codes for: (1) the focal person, and (2) the evaluator(s). Please refer to these log-in codes for any questions your group members may have about accessing their assessments." & chr(10)
						a2 = a2 & "<br />&nbsp;<br />In addition to this email, you will also be receiving two other emails entitled, &quot;Aspirational Focal Person Instructions,&quot; and &quot;A-Evaluator Instructions.&quot; Each of these emails contains the unique login information for each member of the Aspirational ASI 360&deg; assessment. Please make sure to forward the correct instructional email to the appropriate participant."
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
					
					if formASI and evaluatorCount = -1  then 'check in case old setup which didn't set all variables
						a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>ASI Username:</b></td>"
						a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & userName & "</b></td></tr>" & chr(10)
						a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;'><b>ASI Access Code:</b></td>"
						a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & password & "</b></td></tr>" & chr(10)
					end if
					
					if formOASI and evaluatorCount = -1  then 'check in case old setup which didn't set all variables
						a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>OASI Username:</b></td>"
						a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & userName & "</b></td></tr>" & chr(10)
						a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;'><b>OASI Access Code:</b></td>"
						a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & password & "</b></td></tr>" & chr(10)
					end if					

					if evaluatorCount > -1 and partdesc="Evaluator" then 'check in case old setup which didn't set all variables
						a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>" & partdesc & " Username:</b></td>"
						a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & userName & "</b></td></tr>" & chr(10)
						a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;'><b>" & partdesc & " Access Code:</b></td>"
						a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & password & "</b></td></tr>" & chr(10)
					end if					

				
					if formAspASI or lbl360type = "13AR" then
						if lbl360type = "13AR" then
							aspasiuserName = aspfpUserName
							aspasipassword = aspfpPassword
						end if
							a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Aspirational ASI Username:</b></td>"
							a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & aspasiuserName & "</b></td></tr>" & chr(10)
							a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;'><b>Aspirational ASI Access Code:</b></td>"
							a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & aspasipassword & "</b></td></tr>" & chr(10)
					end if

					if formAspOASI or lbl360type = "13AO" then
						if lbl360type = "13AO" then
							aspasiuserName = aspfpUserName
							aspasipassword = aspfpPassword
						end if

							a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Aspirational ASI/OASI Username:</b></td>"
							a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & aspasiuserName & "</b></td></tr>" & chr(10)
							a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;'><b>Aspirational ASI/OASI Access Code:</b></td>"
							a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & aspasipassword & "</b></td></tr>" & chr(10)
					end if

					
					if ( lbl360type = "13EF" or lbl360type = "13AEF" ) then
						if lbl360type = "13EF" then
							partdesc = "Evaluator"
						else
							userName = asiAsp360userName
							password = asiAsp360password
							partdesc = "Aspirational Evaluator"
						end if

						a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>" & partdesc & "&#039;s Evaluator userName:</b></td>"
						a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & userName & "</b></td></tr>" & chr(10)
						a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;padding-bottom:10px;'><b>" & partdesc & "&#039;s Evaluator Access Code:</b></td>"
						a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & password & "</b></td></tr>" & chr(10)
					end if					
					
					if formASSET then
						a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Asset Username:</b></td>"
						a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & userName & "</b></td></tr>" & chr(10)
						a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;'><b>Asset Access Code:</b></td>"
						a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & password & "</b></td></tr>" & chr(10)
					end if
					
					if formTaskASSET then
						a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Asset-Task Username:</b></td>"
						a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & assetTaskUserName & "</b></td></tr>" & chr(10)
						a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;'><b>Asset-Task Access Code:</b></td>"
						a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & assetTaskPassword & "</b></td></tr>" & chr(10)
					end if
					
					if formPosASSET then
						a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Asset-Position Username:</b></td>"
						a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & assetPosUserName & "</b></td></tr>" & chr(10)
						a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;'><b>Asset-Position Access Code:</b></td>"
						a4 = a4 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & assetPosPassword & "</b></td></tr>" & chr(10)
					end if
					
					a4 = a4 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Dates Group is Open:</b></td>"
					a4 = a4 & "<td bgcolor='#d9d9d9' style='background-color:#d9d9d9;border-top:1px solid #999999; padding-top:10px;'>&nbsp;" & dateCollected & " to " & dateEnd & "</td></tr>" & chr(10)
					if resultsAccess <> "1" then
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
							a5 = a5 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;'><b>ASI 360&deg;s:</b></td>"
							a5 = a5 & "<td bgcolor='#d9d9d9' style='background-color:#d9d9d9;text-align:center;'>" & asi360Users & "</td></tr>" & chr(10)
						end if
						
						if aspAsi360Users > 0 then
							a5 = a5 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;'><b>Aspirational-ASI 360&deg;:</b></td>"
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
					a7 = a7 & "<a href='" & getUrl() & "tools/account_login.asp?task=login' class='linkMed linkPreventDefault' style='color:#ffffff;'><b><u>Click here to be directed to the login page for the Resource Center.</u></b></a><br>"
					a7 = a7 & "<a href='" & getUrl() & "tools/account_login.asp?task=login' class='linkMed linkPreventDefault' style='color:#ffffff;'>If the above link does not work, copy and paste the following URL below into your browser:</a><br>"
					a7 = a7 & "<a href='" & getUrl() & "tools/account_login.asp?task=login' class='linkMed linkPreventDefault' style='color:#ffffff;'>" & getUrl() & "tools/account_login.asp?task=login</a>"

					a7 = a7 & "</td></tr>" & chr(10)
					aHtml = a1 & a2 & a3 & a4 & a5 & a6 & a7
					aHtml = "<tr><td colspan='" & emailColSpan & "'>" & aHtml & "</td></tr>" & chr(10) & getBlockCrLfHtml(emailColSpan)

					bHtml = block6Data & block8Data & getBlockCrLfHtml(emailColSpan)

					c1 = "For all technical inquiries, please feel free to contact CLI. For all other inquiries, please contact your Group Leader directly."
					c2 = "<br />&nbsp;<br />" & getAddressBlock2()
					cHtml = c1 & c2
					cHtml = "<tr><td colspan='" & emailColSpan & "'>" & cHtml & "</td></tr>" & chr(10) & getBlockCrLfHtml(emailColSpan)

'				+++++	group leader
'					+++++	Assemble page to email to the site manager
'					autoLeaderEmailSubject = Application("companyInitials") & " Group " & groupCode & " Leader Introduction"
					autoLeaderEmailSubject = "Group Leader Instructions (Group " & groupCode & ")"
					autoLeaderEmailMessage  = emailPreface & getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & autoLeaderEmailTitleHtml & aHtml & bHtml & cHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()
'					Response.Write ( autoLeaderEmailMessage )
				end if ' emailLeaderSample

				'if autoLeaderEmailMessage <> "" then 'jwtest
				'	response.write("<br /><b>email1 - leaderemail: " & leaderEmail & "<br />application: " & Application("mainEmail") & "<br />subj: " & autoLeaderEmailSubject & "<br />msg: " & replace(autoLeaderEmailMessage,"<","{lt}") & "</b>") 'jwtest
				'	sendEmail "jw4results@gmail.com","jw4results@gmail.com",autoLeaderEmailSubject,autoLeaderEmailMessage,0 'jwtest
				'end if 'jwtest
				
				if emailLeaderInfo then
'					+++++	Email copy to the group leader
					if sendEmail(leaderEmail,Application("companyName")&"<"&Application("mainEmail")&">",autoLeaderEmailSubject,autoLeaderEmailMessage,0) then emailOKleader = true ' ssi/functions_formatting
		
'					+++++	Email copy to the site admin
'					call sendEmail(application("adminEmail"),makeValidEmail(leaderEmail),autoLeaderEmailSubject,autoLeaderEmailMessage,0) ' ssi/functions_formatting			
'			'		call sendEmail(Application("mainEmail"),makeValidEmail(leaderEmail),autoLeaderEmailSubject,autoLeaderEmailMessage,0) ' ssi/functions_formatting
				end if
				
				
'				+++++	Create email for focal person Using the ASI
'				if evaluatorCount > -1 then '-1 = not a 360 group
				if groupTypeID = 2 and formASI = "1" then 'focal person ASI

					emailOKFP = false
					if emailFPSample then emailFPInfo = false ' do not send email
					if emailFPInfo or emailFPSample then ' email requested
						'emailFPSample = true ' display email when emailed
						autoUserEmailTitleHtml = "<tr><td colspan='" & emailColSpan & "' style='text-align:center;font-size:14pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b>Taking Your Online Connective Leadership Assessment</b></td></tr>" & chr(10)					
						
						a1 = "<tr><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
						a1 = a1 & "<tr><td colspan='" & emailColSpan & "' style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
						a1 = a1 & "The Connective Leadership Institute (CLI) has been asked to provide you with access to take your online ASI 360&deg; Assessment. "
						a1 = a1 & "You have been designated as the focal person for this assessment. Please review the Assessment Description and Login "
						a1 = a1 & "Information below."
						a1 = a1 & "</td></tr>"
						a1 = a1 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)

						a2 = "<tr><td colspan='" & emailColSpan & "' style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b>ASI 360&deg; Assessment Description:</b></td></tr>" & chr(10)
						a2 = a2 & "<tr><td colspan='" & emailColSpan & "' bgcolor='#e5b8b7' style='border:1px solid #000000;font-size:11pt;padding:5px;background-color:#e5b8b7;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
						a2 = a2 & "The <span style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b><i>Achieving Styles 360&deg; Feedback Assessment (ASI360)</i></b></span> "
						a2 = a2 & "measures the individual leadership behaviors of a focal person and the perceptions of that person's behaviors as seen by "
						a2 = a2 & "relevant others. You have been designated as the Focal Person, the individual to be evaluated, for this Assessment. Please answer the questions in terms "
						a2 = a2 & "of your own behavior."
						a2 = a2 & "</td></tr>"
						a2 = a2 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
						
						a3 = "<tr><td colspan='" & emailColSpan & "' style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b>Focal Person Login Information:</b></td></tr>" & chr(10)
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
						a3 = a3 & "<td rowspan='2' bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;'><div><a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&groupUsername=" & fpUserName & "&accessCode=" & fpPassword & "&autoLogin=1' class='linkMed linkPreventDefault' style='color:#1f497d;'>Click here to login automatically<img src='"& getUrl() &"/images/login_20px.png' style='vertical-align:middle;width:20px;height:20px;'></a></div></td></tr>" & chr(10)					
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
						a7 = a7 & "<span style='color:#ffffff;'>If you are having problems logging in using the login link(s) above, copy and paste the following URL into your browser, and then enter the group username and access codes manually:</span><br>"
						a7 = a7 & "<span style='color:#ffffff;'><a href='" & getUrl() & "instruments/login_inventory.asp' class='linkMed linkPreventDefault' style='color:#ffffff;text-decoration: none;'>" & getUrl() & "instruments/login_inventory.asp</a></span>"
						a7 = a7 & "</td></tr>" & chr(10)
						aHtml = a1 & a2 & a3 & a4 & a7
						aHtml = "<tr><td colspan='" & emailColSpan & "'>" & aHtml & "</td></tr>" & chr(10) & getBlockCrLfHtml(emailColSpan)

						bHtml = block6Data & block8Data & getBlockCrLfHtml(emailColSpan)

						c1 = "For all technical inquiries, please feel free to contact CLI. For all other inquiries, please contact your Group Leader directly."
						c2 = "<br />&nbsp;<br />" & getAddressBlock2()
						cHtml = c1 & c2
						cHtml = "<tr><td colspan='" & emailColSpan & "'>" & cHtml & "</td></tr>" & chr(10) & getBlockCrLfHtml(emailColSpan)

	'					+++++	Assemble page to email to the site manager
						autoFPEmailSubject = "GL TEST Focal Person Instructions (Group " & groupCode & ")"
						autoFPEmailMessage  = emailPreface & getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & autoUserEmailTitleHtml & aHtml & bHtml & cHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()
	'					Response.Write ( autoUserEmailMessage )
					end if

					'if autoFPEmailMessage <> "" then 'jwtest
					'	response.write("<br /><b>email1 - leaderemail: " & leaderEmail & "<br />application: " & Application("mainEmail") & "<br />subj: " & autoLeaderEmailSubject & "<br />msg: " & replace(autoLeaderEmailMessage,"<","{lt}") & "</b>") 'jwtest
					'	sendEmail "jw4results@gmail.com","jw4results@gmail.com",autoFPEmailSubject,autoFPEmailMessage,0 'jwtest
					'end if 'jtest
					
					'if emailFPInfo then
	'					+++++	Email copy to the group leader
						'if sendEmail(leaderEmail,Application("companyName")&"<"&Application("mainEmail")&">",autoFPEmailSubject,autoFPEmailMessage,0) then emailOKFP = true ' ssi/functions_formatting
			
	'					+++++	Email copy to the site admin
	'					call sendEmail(application("adminEmail"),makeValidEmail(leaderEmail),autoFPEmailSubject,autoUserEmailMessage,0) ' ssi/functions_formatting			
	'					call sendEmail(Application("mainEmail"),makeValidEmail(leaderEmail),autoFPEmailSubject,autoUserEmailMessage,0) ' ssi/functions_formatting		
					'end if
				end if
				
'				+++++	Create email for focal person Using the Aspirational ASI
'				if aspEvalCount > -1 then '-1 = not an A-360 group
				if groupTypeID = 2 and formAspASI = "1" then '
					emailOKFP = false
					if emailFPSample then emailFPInfo = false ' do not send email
					if emailFPInfo or emailFPSample then ' email requested
						'emailFPSample = true ' display email when emailed
						autoUserEmailTitleHtml = "<tr><td colspan='" & emailColSpan & "' style='text-align:center;font-size:14pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b>Taking Your Online Connective Leadership Assessment</b></td></tr>" & chr(10)					
						
						a1 = "<tr><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
						a1 = a1 & "<tr><td colspan='" & emailColSpan & "' style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
						a1 = a1 & "The Connective Leadership Institute (CLI) has been asked to provide you with access to take your online Aspirational ASI 360&deg; Assessment. "
						a1 = a1 & "You have been designated as the focal person for this assessment. Please review the Assessment Description and Login "
						a1 = a1 & "Information below."
						a1 = a1 & "</td></tr>"
						a1 = a1 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)

						a2 = "<tr><td colspan='" & emailColSpan & "' style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b>Aspirational ASI 360&deg; Assessment Description:</b></td></tr>" & chr(10)
						a2 = a2 & "<tr><td colspan='" & emailColSpan & "' bgcolor='#e5b8b7' style='border:1px solid #000000;font-size:11pt;padding:5px;background-color:#e5b8b7;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
						a2 = a2 & "The <span style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b><i>Achieving Styles Aspirational 360&deg; Feedback Assessment (A-ASI360)</i></b></span> "
						a2 = a2 & "measures the individual leadership behaviors of a focal person and the perceptions of that person's behaviors as seen by "
						a2 = a2 & "relevant others. You have been designated as the <strong>Focal Person</strong> for this Assessment. Please answer the questions in terms "
						a2 = a2 & "of <strong>your own</strong> future behavior <strong>to which you aspire.</strong>"
						a2 = a2 & "</td></tr>"
						a2 = a2 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
						

						a3 = "<tr><td colspan='" & emailColSpan & "' style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b>Aspirational Focal Person Login Information:</b></td></tr>" & chr(10)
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
						a3 = a3 & "<td rowspan='2' bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;'><div><a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&groupUsername=" & aspfpUserName & "&accessCode=" & aspfpPassword & "&autoLogin=1' class='linkMed linkPreventDefault' style='color:#1f497d;'>Click here to login automatically<img src='"& getUrl() &"/images/login_20px.png' style='vertical-align:middle;width:20px;height:20px;'></a></div></td></tr>" & chr(10)					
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
						a7 = a7 & "<span style='color:#ffffff;'>If you are having problems logging in using the login link(s) above, copy and paste the following URL into your browser, and then enter the group username and access codes manually:</span><br>"
						a7 = a7 & "<span style='color:#ffffff;'><a href='" & getUrl() & "instruments/login_inventory.asp' class='linkMed linkPreventDefault' style='color:#ffffff;text-decoration: none;'>" & getUrl() & "instruments/login_inventory.asp</a></span>"
						a7 = a7 & "</td></tr>" & chr(10)
						aHtml = a1 & a2 & a3 & a4 & a7
						aHtml = "<tr><td colspan='" & emailColSpan & "'>" & aHtml & "</td></tr>" & chr(10) & getBlockCrLfHtml(emailColSpan)

						bHtml = block6Data & block8Data & getBlockCrLfHtml(emailColSpan)

						c1 = "For all technical inquiries, please feel free to contact CLI. For all other inquiries, please contact your Group Leader directly."
						c2 = "<br />&nbsp;<br />" & getAddressBlock2()
						cHtml = c1 & c2
						cHtml = "<tr><td colspan='" & emailColSpan & "'>" & cHtml & "</td></tr>" & chr(10) & getBlockCrLfHtml(emailColSpan)

	'					+++++	Assemble page to email to the site manager
						autoAFPEmailSubject = "Aspirational Focal Person Instructions (Group " & groupCode & ")"
						autoAFPEmailMessage  = emailPreface & getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & autoUserEmailTitleHtml & aHtml & bHtml & cHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()
	'					Response.Write ( autoUserEmailMessage )
					end if

					'if autoAFPEmailMessage <> "" then 'jwtest
					'	response.write("<br /><b>email1 - leaderemail: " & leaderEmail & "<br />application: " & Application("mainEmail") & "<br />subj: " & autoLeaderEmailSubject & "<br />msg: " & replace(autoLeaderEmailMessage,"<","{lt}") & "</b>") 'jwtest
					'	sendEmail "jw4results@gmail.com","jw4results@gmail.com",autoAFPEmailSubject,autoAFPEmailMessage,0 'jwtest
					'end if 'jtest
					
					if emailFPInfo then
	'					+++++	Email copy to the group leader
						if sendEmail(leaderEmail,Application("companyName")&"<"&Application("mainEmail")&">",autoAFPEmailSubject,autoAFPEmailMessage,0) then emailOKFP = true ' ssi/functions_formatting
			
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

					if groupTypeID = 1 then
						invcnt = 0
						'if formASI or evaluatorCount > -1 then invcnt=invcnt+1
						if formASI then invcnt = invcnt + 1
						if formOASI then invcnt = invcnt + 1
						'if formAspASI or aspEvalCount > -1 then invcnt=invcnt+1
						if formAspASI then invcnt = invcnt + 1
						if formAspOASI then invcnt = invcnt + 1
						if formASSET then invcnt = invcnt + 1
						if formTaskASSET then invcnt = invcnt + 1
						if formPosASSET then invcnt = invcnt + 1
					end if
					if groupTypeID = 2 then
						invcnt = 1
					end if

					select case invcnt
'						case 1: invcount = "one": invsuffix = "y": descsuffix = "" 'removed to change Inventory to Assessment
						case 1: invcount = "one": invsuffix = "": descsuffix = ""
						case 2: invcount = "two": invsuffix = "s": descsuffix = "s"
						case 3: invcount = "three": invsuffix = "s": descsuffix = "s"
						case 4: invcount = "four": invsuffix = "s": descsuffix = "s"
						case else: invcount = "a few": invsuffix = "s": descsuffix = "s"
					end select
					if groupTypeID = 2 and formEval = "1" then
						asidesc = "ASI 360&deg;"
						invdesc = "Evaluator"
						partdesc = "Evaluator"
					elseif groupTypeID = 2 and formAspEval = "1" then
						asidesc = "A-ASI 360&deg;"
						invdesc = "A-Evaluator"
						partdesc = "A-Evaluator"
					else
						asidesc = ""
						invdesc = "Assessment"
						partdesc = "ASI"
					end if

					autoUserEmailTitleHtml = "<tr><td colspan='" & emailColSpan & "' style='text-align:center;font-size:14pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b>Taking Your Online Connective Leadership Assessment" & invsuffix & "</b></td></tr>" & chr(10)					
					
					a1 = "<tr><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
					a1 = a1 & "<tr><td colspan='" & emailColSpan & "' style='padding-bottom:20px;font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"

'					if evaluatorCount > -1 then
					'if groupTypeID = 2 and formEval = "1" then '360 evaluator
						'a1 = a1 & "The Connective Leadership Institute (CLI) has been asked to provide you with access to take the online ASI 360&deg; "
						'a1 = a1 & "Assessment.  You have been designated as an Evaluator for this assessment.  Please review the Assessment Description "
						'a1 = a1 & "and Login Information below."
					'else
					a1 = a1 & "The Connective Leadership Institute (CLI) has been asked to provide you with access to take " & invcount & " of our leadership behavior assessments. These assessments must be taken 72 hours apart from one another. The required gap between taking each assessment is necessary to preserve the integrity of your results. It is important that you give yourself adequate time to complete all of your assessments."
					'end if

					a1 = a1 & "</td></tr>"
					a1 = a1 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)

					a2 = "<tr><td colspan='" & emailColSpan & "' style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b>" & asidesc & "Assessment Description" & descsuffix & ":</b></td></tr>" & chr(10)
					a2chk = ""

					if groupTypeID = 1 then 'not a 360 group
						if formASI then 
							a2 = a2 & "<tr><td colspan='" & emailColSpan & "' bgcolor='#3b93f3' style='border:1px solid #000000;font-size:11pt;padding:5px;background-color:#3b93f3;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
							a2 = a2 & "The <span style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b><i>Achieving Styles Individual Leadership Inventory (ASI)</i></b></span> measures the leadership behaviors "
							a2 = a2 & "that individuals use to accomplish their goals. When taking this assessment, please answer the "
							a2 = a2 & "questions with regard to your own behavior."
							a2 = a2 & "</td></tr>"
							a2 = a2 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
							a2chk = "1"
						end if
						if formOASI then
							a2 = a2 & "<tr><td colspan='" & emailColSpan & "' bgcolor='#d7625f' style='border:1px solid #000000;font-size:11pt;padding:5px;background-color:#d7625f;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
							a2 = a2 & "The <span style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b><i>Achieving Styles Organizational Inventory (OASI)</i></b></span> "
							a2 = a2 & "measures the leadership behaviors that an organization values and rewards.  When taking this assessment, please answer "
							a2 = a2 & "the questions in terms of the organization your group leader has specified."
							a2 = a2 & "</td></tr>"
							a2 = a2 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
							a2chk = "1"
						end if
						if formAspASI then
							a2 = a2 & "<tr><td colspan='" & emailColSpan & "' bgcolor='#dbe5f1' style='border:1px solid #000000;font-size:11pt;padding:5px;background-color:#dbe5f1;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
							a2 = a2 & "The <span style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b><i>Aspirational Achieving Styles Individual Leadership Inventory (A-ASI)</i></b></span> measures the leadership behaviors "
							a2 = a2 & "that individuals aspire to use in the future to accomplish their goals. When taking this assessment, please answer the questions in terms of the behavior you aspire to use in the future."
							a2 = a2 & "</td></tr>"
							a2 = a2 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
							a2chk = "1"
						end if
						if formAspOASI then
							a2 = a2 & "<tr><td colspan='" & emailColSpan & "' bgcolor='#e5b8b7' style='border:1px solid #000000;font-size:11pt;padding:5px;background-color:#e5b8b7;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
							a2 = a2 & "The <span style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b><i>Aspirational Achieving Styles Organizational Inventory (A-OASI)</i></b></span> "
							a2 = a2 & "measures the leadership behaviors that you feel your organization should value and reward in the future. When taking this assessment, please answer the questions in terms of the organization your group leader has specified."
							a2 = a2 & "</td></tr>"
							a2 = a2 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
							a2chk = "1"
						end if
						if formASSET then
							a2 = a2 & "<tr><td colspan='" & emailColSpan & "' bgcolor='#ffff66' style='border:1px solid #000000;font-size:11pt;padding:5px;background-color:#ffff66;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
							a2 = a2 & "The <span style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b><i>Achieving Styles Situational Evaluation Technique (ASSET)</i></b></span> "
							a2 = a2 & "measures any specific role, task, team, or project in terms of the leadership behaviors that are necessary for success.  "
							a2 = a2 & "When taking this assessment, please answer the question with reference to the particular role, task, team or project that you "
							a2 = a2 & "are assessing."
							a2 = a2 & "</td></tr>"
							a2 = a2 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
							a2chk = "1"
						end if
						if formTaskASSET then
							a2 = a2 & "<tr><td colspan='" & emailColSpan & "' bgcolor='#8eb826' style='border:1px solid #000000;font-size:11pt;padding:5px;background-color:#8eb826;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
							a2 = a2 & "The <span style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b><i>Achieving Styles Situational Evaluation Technique (ASSET-T)</i></b></span> "
							a2 = a2 & "measures any specific task in terms of the leadership behaviors that are necessary for success. When taking this assessment, please answer the question with reference to the particular task that you are assessing."
							a2 = a2 & "</td></tr>"
							a2 = a2 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
							a2chk = "1"
						end if
						if formPosASSET then
							a2 = a2 & "<tr><td colspan='" & emailColSpan & "' bgcolor='#8eb826' style='border:1px solid #000000;font-size:11pt;padding:5px;background-color:#8eb826;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
							a2 = a2 & "The <span style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b><i>Achieving Styles Situational Evaluation Technique (ASSET-P)</i></b></span> "
							a2 = a2 & "measures any specific position in terms of the leadership behaviors that are necessary for success. When taking this assessment, please answer the question with reference to the particular position that you are assessing."
							a2 = a2 & "</td></tr>"
							a2 = a2 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
							a2chk = "1"
						end if
					end if

					if groupTypeID = 2 then 

						if lbl360Type = "13R" then 'Focal Person
							a2 = a2 & "<tr><td colspan='" & emailColSpan & "' bgcolor='#3b93f3' style='border:1px solid #000000;font-size:11pt;padding:5px;background-color:#3b93f3;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
							a2 = a2 & "The <span style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b><i>Achieving Styles 360&deg; Feedback Assessment (ASI360)</i></b></span> measures the individual leadership behaviors of a Focal Person and the perceptions of that person's behaviors as seen by relevant others. You have been designated as the Focal Person, the individual to be evaluated, for this Assessment. Please answer the questions in terms of your own behavior."
							a2 = a2 & "</td></tr>"
							a2 = a2 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
							a2chk = "1"
						end if

						if lbl360Type = "13EF" then '360 Evaluator
							a2 = a2 & "<tr><td colspan='" & emailColSpan & "' bgcolor='#fbd3ab' style='border:1px solid #000000;padding:5px;background-color:#fbd3ab;font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
							a2 = a2 & "The <span style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b><i>Aspirational Achieving Styles 360&deg; Feedback Inventory Suite (ASI360F & ASI360E) </i></b></span> "
							a2 = a2 & "consists of two Assessments: one that measures the individual leadership behaviors of a Focal Person (ASI360F) and another Assessment that measures perceptions of that person's behaviors, as seen by Evaluators (i.e., relevant peers, colleagues, direct reports, supervisors, clients/customers, acquaintances, etc.) [ASI360E]."
							a2 = a2 & "<br />&nbsp;<br />" & aspfpFirstName & " " & aspfpLastName & " has been designated as the Focal Person for this Assessment, and you have been designated as an Evaluator. Please answer the questions in terms the behavior of " & aspfpFirstName & " " & aspfpLastName & "."
							a2 = a2 & "</td></tr>"
							a2 = a2 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
							a2chk = "1"
						end if


						if lbl360Type = "13AR" then 'Aspirational Focal Person
							a2 = a2 & "<tr><td colspan='" & emailColSpan & "' bgcolor='#dbe5f1' style='border:1px solid #000000;font-size:11pt;padding:5px;background-color:#dbe5f1;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
							a2 = a2 & "The <span style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b><i>Achieving Styles Aspirational Feedback Assessment (A-ASI360)</i></b></span> "
							a2 = a2 & "measures the individual leadership behaviors a Focal Person should like to be able to use and the behaviors that relevant Evaluators would like that person to use. "
							a2 = a2 & "You have been designated as the <strong>Focal Person</strong> for this Assessment. Please answer the questions in terms "
							a2 = a2 & "of the future behavior <strong>you would like to be able to use.</strong>"
							a2 = a2 & "</td></tr>"
							a2 = a2 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
							a2chk = "1"
						end if

						if lbl360Type = "13AEF" then 'Aspirational 360 Evaluator
							a2 = a2 & "<tr><td colspan='" & emailColSpan & "' bgcolor='#fbd3ab' style='border:1px solid #000000;padding:5px;background-color:#fbd3ab;font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'>"
							a2 = a2 & "The <span style='font-size:12pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><b><i>Aspirational Achieving Styles 360&deg; Feedback Inventory Suite (A-ASI360F & A-ASI360E) </i></b></span> "
							a2 = a2 & "consists of two Assessments: one that measures the leadership behaviors that a Focal Person aspires to use in the future to accomplish his or her goals (A-ASI360F), and another Assessment that measures the leadership behaviors that an Evaluator believes the Focal Person should aspire to use in the future."
							a2 = a2 & "<br />&nbsp;<br />" & aspfpFirstName & " " & aspfpLastName & " has been designated as the Focal Person for this Assessment, and you have been designated as an Evaluator. Please answer the questions in terms of the behaviors you would like " & aspfpFirstName & " " & aspfpLastName & " to use in the future."
							a2 = a2 & "</td></tr>"
							a2 = a2 & "<tr style='font-size:10pt;'><td colspan='" & emailColSpan & "'>&nbsp;</td></tr>" & chr(10)
							a2chk = "1"
						end if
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

					' always show who the focal person or asp focal person is for 360 groups
					if lbl360type = "13EF" or lbl360type = "13R" then
						fpTitle = ""
					else
						fpFirstName = aspfpFirstName
						fpLastName = fpLastName
						fpTitle = "Aspirational"
					end if

					'a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>" & fpTitle & " Focal Person:</b></td>"
					'a3 = a3 & "<td colspan='2' bgcolor='#d9d9d9' style='background-color:#d9d9d9;border-top:1px solid #999999; padding-top:10px;'>&nbsp;" & fpFirstName & " " & fpLastName & "</td></tr>" & chr(10)


					if ( lbl360type = "13EF" or lbl360type = "13AEF" ) then
						if lbl360type = "13EF" then
							partdesc = "Evaluator"
						else
							userName = asiAsp360userName
							password = asiAsp360password
							partdesc = "Aspirational Evaluator"
						end if


						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>" & partdesc & "&#039;s userName:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & userName & "</b></td>" & chr(10)
						a3 = a3 & "<td rowspan='2' bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'><div><a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&groupUsername=" & userName & "&accessCode=" & password & "&autoLogin=1' class='linkMed linkPreventDefault' style='color:#1f497d;'>Click here to login automatically<img src='"& getUrl() &"/images/login_20px.png' style='vertical-align:middle;width:20px;height:20px;'></a></div></td></tr>" & chr(10)
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;'><b>" & partdesc & "&#039;s Access Code:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & password & "</b></td></tr>" & chr(10)
					end if

				
					if formASI or lbl360type = "13R" then
						if lbl360type = "13R" then
							userName = fpUserName
							password = fpPassword
						end if
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>ASI Username:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & userName & "</b></td>" & chr(10)
						a3 = a3 & "<td rowspan='2' bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'><div><a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&groupUsername=" & userName & "&accessCode=" & password & "&autoLogin=1' class='linkMed linkPreventDefault' style='color:#1f497d;'>Click here to login automatically<img src='"& getUrl() &"/images/login_20px.png' style='vertical-align:middle;width:20px;height:20px;'></a></div></td></tr>" & chr(10)
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;'><b>ASI Access Code:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & password & "</b></td></tr>" & chr(10)
					end if

					if formOASI  then
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>OASI Username:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & userName & "</b></td>" & chr(10)
						a3 = a3 & "<td rowspan='2' bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'><div><a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&groupUsername=" & userName & "&accessCode=" & password & "&autoLogin=1' class='linkMed linkPreventDefault' style='color:#1f497d;'>Click here to login automatically<img src='"& getUrl() &"/images/login_20px.png' style='vertical-align:middle;width:20px;height:20px;'></a></div></td></tr>" & chr(10)
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;'><b>OASI Access Code:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & password & "</b></td></tr>" & chr(10)
					end if					

					if lbl360type = "13AR" then
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Aspirational Focal Person:</b></td>"
						a3 = a3 & "<td colspan='2' bgcolor='#d9d9d9' style='background-color:#d9d9d9;border-top:1px solid #999999; padding-top:10px;'>&nbsp;" & aspfpFirstName & " " & aspfpLastName & "</td></tr>" & chr(10)
					end if
					
					'if formAspASI or lbl360type = "13R" formAspOASI or (aspEvalCount > -1 and partdesc="Evaluator") then 'check in case old setup which didn't set all variables
					if formAspASI or lbl360type = "13AR" then 
						if lbl360type = "13AR" then
							aspasiuserName = asiAsp360userName
							aspasipassword = asiAsp360password
						end if
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Aspirational " & partdesc & " Username:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & aspasiuserName & "</b></td>" & chr(10)
						a3 = a3 & "<td rowspan='2' bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'><div><a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&groupUsername=" & aspasiuserName & "&accessCode=" & aspasipassword & "&autoLogin=1' class='linkMed linkPreventDefault' style='color:#1f497d;'>Click here to login automatically<img src='"& getUrl() &"/images/login_20px.png' style='vertical-align:middle;width:20px;height:20px;'></a></div></td></tr>" & chr(10)
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;'><b>Aspirational " & partdesc & " Access Code:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & aspasipassword & "</b></td></tr>" & chr(10)
					end if

					if formAspOASI then 
						partdesc = "OASI"
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Aspirational " & partdesc & " Username:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & aspasiuserName & "</b></td>" & chr(10)
						a3 = a3 & "<td rowspan='2' bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'><div><a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&groupUsername=" & aspasiuserName & "&accessCode=" & aspasipassword & "&autoLogin=1' class='linkMed linkPreventDefault' style='color:#1f497d;'>Click here to login automatically<img src='"& getUrl() &"/images/login_20px.png' style='vertical-align:middle;width:20px;height:20px;'></a></div></td></tr>" & chr(10)
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;'><b>Aspirational " & partdesc & " Access Code:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & aspasipassword & "</b></td></tr>" & chr(10)
					end if

					if formASSET then
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Asset Username:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & username & "</b></td>" & chr(10)
						a3 = a3 & "<td rowspan='2' bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'><div><a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&groupUsername=" & username & "&accessCode=" & password & "&autoLogin=1' class='linkMed linkPreventDefault' style='color:#1f497d;'>Click here to login automatically<img src='"& getUrl() &"/images/login_20px.png' style='vertical-align:middle;width:20px;height:20px;'></a></div></td></tr>" & chr(10)
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;'><b>Asset Access Code:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & password & "</b></td></tr>" & chr(10)
					end if

					if formTaskASSET then
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Asset-Task Username:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & assetTaskUsername & "</b></td>" & chr(10)
						a3 = a3 & "<td rowspan='2' bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'><div><a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&groupUsername=" & assetTaskUsername & "&accessCode=" & assetTaskPassword & "&autoLogin=1' class='linkMed linkPreventDefault' style='color:#1f497d;'>Click here to login automatically<img src='"& getUrl() &"/images/login_20px.png' style='vertical-align:middle;width:20px;height:20px;'></a></div></td></tr>" & chr(10)
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;padding-bottom:10px;'><b>Asset-Task Access Code:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;padding-bottom:10px;'>&nbsp;<b>" & assetTaskPassword & "</b></td></tr>" & chr(10)
					end if

					if formPosASSET then
						a3 = a3 & "<tr style='font-size:11pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;'><td bgcolor='#ffffff' text='#ffffff' style='background-color:#ffffff;color:#000000;border-top:1px solid #999999; padding-top:10px;'><b>Asset-Position Username:</b></td>"
						a3 = a3 & "<td bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'>&nbsp;<b>" & assetPosUsername & "</b></td>" & chr(10)
						a3 = a3 & "<td rowspan='2' bgcolor='#d9d9d9' text='#ff0000' style='background-color:#d9d9d9;color:#ff0000;border-top:1px solid #999999; padding-top:10px;'><div><a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=inventory&groupUsername=" & assetPosUsername & "&accessCode=" & assetPosPassword & "&autoLogin=1' class='linkMed linkPreventDefault' style='color:#1f497d;'>Click here to login automatically<img src='"& getUrl() &"/images/login_20px.png' style='vertical-align:middle;width:20px;height:20px;'></a></div></td></tr>" & chr(10)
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
					'a4 = ""



					a7 = "<tr ><td colspan='" & emailColSpan & "' bgcolor='#1f497d' text='#ffffff' style='padding:8px;font-size:14pt;font-family:\'Trebuchet MS\', Helvetica, Garamond, sans-serif;background-color:#1f497d;color:#ffffff;' align='center' height='30'>"
					a7 = a7 & "<span style='color:#ffffff;'>If you are having problems logging in using the login link(s) above, copy and paste the following URL into your browser, and then enter the group username and access codes manually:</span><br>"
					a7 = a7 & "<span style='color:#ffffff;'><a href='" & getUrl() & "instruments/login_inventory.asp' class='linkMed linkPreventDefault' style='color:#ffffff;text-decoration: none;'>" & getUrl() & "instruments/login_inventory.asp</a></span>"
					a7 = a7 & "</td></tr>" & chr(10)
					aHtml = a1 & a2 & a3 & a4 & a7
					aHtml = "<tr><td colspan='" & emailColSpan & "'>" & aHtml & "</td></tr>" & chr(10) & getBlockCrLfHtml(emailColSpan)

					bHtml = block6Data & block8Data & getBlockCrLfHtml(emailColSpan)

					c1 = "For all technical inquiries, please feel free to contact CLI. For all other inquiries, please contact your Group Leader directly."
					c2 = "<br />&nbsp;<br />" & getAddressBlock2()
					cHtml = c1 & c2
					cHtml = "<tr><td colspan='" & emailColSpan & "'>" & cHtml & "</td></tr>" & chr(10) & getBlockCrLfHtml(emailColSpan)

'					+++++	Assemble page to email to the site manager
					if partdesc = "ASI/OASI" then
						partdesc = "Participant"
					end if
					'autoUserEmailSubject = leaderName & " has sent you " & partdesc & " Instructions (Group " & groupCode & ")"
					autoUserEmailSubject = leaderName & " has invited you to take Assessment(s) (Group " & groupCode & ")"
					autoUserEmailMessage  = emailPreface & getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & autoUserEmailTitleHtml & aHtml & bHtml & cHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()
'					Response.Write ( autoUserEmailMessage )
				end if
				
				'if autoUserEmailMessage <> "" then 'jwtest
				'	response.write("<br /><b>email1 - leaderemail: " & leaderEmail & "<br />application: " & Application("mainEmail") & "<br />subj: " & autoUserEmailSubject & "<br />msg: " & replace(autoUserEmailMessage,"<","{lt}") & "</b>") 'jwtest
				'	sendEmail "jw4results@gmail.com","jw4results@gmail.com",autoUserEmailSubject,autoUserEmailMessage,0 'jwtest
				'end if 'jwtest
				
				
				if emailUserInfo then
				'Set rsDB = Server.CreateObject("ADODB.Recordset")
					Dim z1, userEmail
					For z1 = 0 to Ubound(emailTo)
						userEmail = trim(emailTo(z1))
	'					+++++	Email login codes and instructions to recipients
						if sendEmail(userEmail,Application("companyName")&"<"&Application("mainEmail")&">",autoUserEmailSubject,autoUserEmailMessage,0) then emailOKuser = true ' ssi/functions_formatting
						
						call insertEmails(groupCode,userEmail,formASI,formOASI,formAspASI,formAspOASI,formPosASSET,formTaskASSET)
						'Set rsDBie = Server.CreateObject("ADODB.RecordSet")
						'rsDBie.Open "records.emailsubscribe", recordsConn, 1, 3 ' create a new record
						'rsDBie.Addnew
						'groupCode = 2345
						'email = 'barry@myvalueadd.com'
						'rsDBie.Update
						'rsDBie.Close
						'Set rsDBie = nothing
						'rsDB.Open "INSERT INTO records.emailsubscribe (groupCode,email) VALUES (2345,'barry@myvalueadd.com')"
						'rsDB.close
						'response.write SQL
						'Set rs= adoDataConn.execute(SQL)
						'recordsConn,1,3
						'rsDB.Open "SELECT email FROM emailsubscribe WHERE emailID = 2557", recordsConn,1,1
						
					Next
					
					'Set rsDB = nothing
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

<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<!DOCTYPE html>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>
<meta name="description" content>
<meta name="keywords" content>
<script src="/Scripts/jquery/js/jquery-3.2.1.min.js"></script>
<link rel="stylesheet" href="../styles.css" type="text/css">
<link rel="stylesheet" href="../resource_center2.css" type="text/css">

</head>

<body>

<div style="width:650px; margin:auto auto;">

<%

	if emailLeaderSample then Response.Write (autoLeaderEmailMessage)
	if emailUserSample then
		'check if 360 group for focal person response
		'if evaluatorCount > -1 then Response.Write ("<p align='center' class='fontMed'><b>Email subject1:&nbsp;" & autoFPEmailSubject & "</b></p>" & autoFPEmailMessage)
		'if AaspEvalCount > -1 then Response.Write ("<p align='center' class='fontMed'><b>Email subject2:&nbsp;" & autoAFPEmailSubject & "</b></p>" & autoAFPEmailMessage)
		'participant response
		'Response.Write ("<h3>Subject: " & autoUserEmailSubject & "</h3></p>" & autoUserEmailMessage)
		Response.Write (autoUserEmailMessage)
	end if

	noBack = true
	noHome = true
%>

<!--<img src="../images/spacer.gif" width="1" height="400">-->

<%


	'send instructions to view results to a participant
	'function sendCodes(ID,firstName,lastName,groupCode,email,personalPrivacy)
	function sendCodes(ID,firstName,lastName,groupCode,email)
		'Prepare email
		userConfirmText = "<table width='592' border='0' cellpadding='6' cellspacing='0' align='center'><tr><td colspan='2'><a href='https://assess.connectiveleadership.com'><img src='https://assess.connectiveleadership.com/images/banner_asi_580w.gif' /></a>&nbsp;</td></tr><tr><td>"
		userConfirmText = userConfirmText & firstName & " " & lastName & ",<br><br>"
		userConfirmText = userConfirmText & "Here are instructions and login information needed to view the results of your Connective Leadership Assessment online.<br><br>"
		userConfirmText = userConfirmText & "Please visit the Connective Leadership Institute website at: https://" & Application("domainName") &"/instruments/login_inventory.asp?passLevel=results, and login using the following credentials:<br><br>"
		userConfirmText = userConfirmText & "CLI ID#: <strong>" & ID &"</strong><br>"
		userConfirmText = userConfirmText & "Last Name: <strong>" & lastName & vbCrLf & "</strong><br><br>"
		userConfirmText = userConfirmText & "The polar graph and narrative text will display.  You may return to the CLI website and view your results at any time.<br><br>"
		userConfirmText = userConfirmText & "Thank you for using a Connective Leadership Instrument.  Please feel free to contact us with any questions you may have.</td></tr>"	
		userConfirmText = userConfirmText & "<tr><td>"&Application("companyName") &"<br>"
		userConfirmText = userConfirmText & "www." & Application("vanityDomainName")&"<br>"
		userConfirmText = userConfirmText & Application("phoneNum")&"</td></tr></table>"

		userEmailSubject = Application("companyInitials") & " Assessment Results Access"
		
		call sendEmail(email,Application("companyName")&"<"&Application("mainEmail")&">",userEmailSubject,userConfirmText,1)

		'+++++	Record this request in the leads system	
		Set rsDBna = Server.CreateObject("ADODB.RecordSet")
		rsDBna.Open "records.account", recordsConn, 1, 3 ' create a new account record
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
		rsDBnr.Open "records.accountInfo", recordsConn, 1, 3 ' create a new record
		rsDBnr.Addnew
		rsDBnr("ID") = newID	
		rsDBnr("shipName") = checkNull("Group " & groupCode & ", ID #" & ID,50)			
		rsDBnr.Update
		rsDBnr.Close
		Set rsDBnr = nothing
	end function
	
	function insertEmails(groupCode,userEmail,formASI,formOASI,formAspASI,formAspOASI,formPosASSET,formTaskASSET)
		Set rsDBnr = Server.CreateObject("ADODB.RecordSet")
		rsDBnr.Open "records.emailsubscribe", recordsConn, 1, 3 ' create a new record
		rsDBnr.Addnew
		rsDBnr("dateAdded") = formatDateTime(Now,0)
		rsDBnr("groupCode") = groupCode	
		rsDBnr("email") = userEmail
		rsDBnr("formASI") = formASI
		rsDBnr("formOASI") = formOASI
		rsDBnr("formAspASI") = formAspASI
		rsDBnr("formAspOASI") = formAspOASI
		rsDBnr("formPosASSET") = formPosASSET
		rsDBnr("formTaskASSET") = formTaskASSET
		rsDBnr.Update
		rsDBnr.Close
		Set rsDBnr = nothing
	end function

%>

<script type="text/javascript">
	$(document).ready(function(){
		var emailUserSample = '<%=emailUserSample%>';
		//console.log(emailUserSample);
		var emailUserInfo = '<%=emailUserInfo%>';
		//console.log(emailUserInfo);



		var emailLeaderSample = '<%=emailLeaderSample%>';
		//console.log(emailLeaderSample);
		var emailLeaderInfo = '<%=emailLeaderInfo%>';
		//console.log(emailLeaderInfo);

		if (emailUserSample == 'True' || emailUserInfo == 'True'){
			$("#spinnerDivInviteModal", window.parent.document).addClass('hidden');
			$("#inviteModalPaneContent", window.parent.document).fadeIn();
			$('#iframeAutoEmails', window.parent.document).show();
			$('#buttonRow', window.parent.document).show();			
		}

		if (emailLeaderSample == 'True'){
			$("#spinnerDivEmailLeaderInfo", window.parent.document).hide();
			$("#emailLeaderInfoModalPaneContent", window.parent.document).fadeIn();
			$('#iframeGroupLeaderEmail', window.parent.document).fadeIn();
			if (emailLeaderInfo != 'True'){
				$('#btnEmailGroupLeaderSend', window.parent.document).fadeIn();
				$(".groupLeaderEmailPreview", window.parent.document).fadeIn();
			}
		}


		if (emailLeaderInfo == 'True' && emailLeaderSample == 'True'){

	    $("#groupLeaderEmailSent", window.parent.document).fadeIn();
	    $( "#btnClose3", window.parent.document).fadeIn();
	    $( "#iframeGroupLeaderEmail", window.parent.document).fadeIn();
		$('#iframeGroupLeaderEmail', window.parent.document).css({width:'100%', height:'340px', overflow: 'scroll !important', border: '0px'});

		}


		$(".linkPreventDefault").click(function(event){
		    event.preventDefault();

			alert("Link disabled in Resource Center");

		});


	});
</script>
</body>
</html>
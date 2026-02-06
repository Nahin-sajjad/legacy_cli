<%
'Response.Redirect "maintenance.asp"
%>
<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->

<%
'	version 8.0 5/14/2004
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	Group user log in
'	Component Version 3.0 9/15/2006
'	revised 8/1/2003 - Version 8.0 - foreign language coding added
	Response.Buffer = true

	menuName = "inv"

	dim submitbtn

	submitbtn = Request.Form("submit") & ""
	if submitbtn = "" then submitbtn = Request.Form("noJSsubmit") & ""
%>

<!--#include virtual='/ssi/functions_record_display.asp'--><!-- getGroupLeaderName() &	getGroupLeaderEmail() -->
<!--#include virtual="/ssi/reset_sessions.asp"-->
<!--#include virtual='/ssi/dbconn.asp'-->

<%
'	+++++	Define page vars
	tableWidth = 670
	colSpan = 4
	if isnull(session("language")) or session("language")="" then session("language") = "usa"
	session("fromSection1") = 0
	
	pageTitle = "Inventory Log In"
	accountFound = true ' allows initial text message on login page
	
	session("asiAllowed") = false
	session("oasiAllowed") = false
	session("assetAllowed") = false
	session("assetTaskAllowed") = false
	session("assetPosAllowed") = false
	session("aspAsiAllowed") = false
	session("aspOasiAllowed") = false
	session("asi360Allowed") = false
	session("aspAsi360Allowed") = false
	session("aspAsiAllowedHalo") = false
	session("asiAllowedHalo") = false
	session("oasiAllowedHalo") = false
	session("resultsAccess") = false
	session("asiID") = 0
	session("invLastName") = ""
	
	if Request.QueryString("task") = "logout" then
		session.Timeout = 20 ' reset to default
		session("invAge")=Null
		session("focalPerson")=0
		session("aspfocalPerson")=0
		session("asplogin")=false
		session("invFirstname")=""
		session("invGender")=""
		session("focalPersonName")=""
		Response.Redirect("info.asp")
	end if
	
	passLevel = Request.QueryString("passLevel")' results, or inventory
	if passLevel = "" then passLevel = Request.Form("passLevel")' get from form
	
'	if (session("asiAllowed") or session("oasiAllowed") or session("assetAllowed") or session("assetTaskAllowed") or session("assetPosAllowed") or session("aspAsiAllowed") or session("aspOasiAllowed") or session("asi360Allowed") or session("aspsi360Allowed")) and (passLevel <> "results" and passLevel <> "assetResults" ) then
'		Response.Redirect("info_group.asp")
'	end if
	
	showLanguages = true ' for ssi/banner.asp
	imgOpen = "<img src='images/" & session("language") ' create folder path name
	imgClose = ".gif' border='0'>"
	
	textCount = 6
	dim login()
	redim login(textCount)
	if session("language") = "usa" then
		login_1d = "No ASSET could be found with<br>the CLI AssetID# and last name you supplied."
		login_2d = "No inventory could be found with<br>the CLI ID# and last name you supplied."
		login_3d = "No group could be found with<br>the username and access code you supplied."
		login(4) = "<input class='submit' type='submit' value='Log In' id='submitBtn' name='submitBtn'>"
		login(5) = "<a href='https://www.connectiveleadership.com/assessments/#howtoviewresults' class='linkSmall'>Do you need help logging in?</a>"
		login(6) = "&nbsp;<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;If you are not part of a group and would like to <a href='info_personal.asp' class='linkMed'>use an ASI click here.</a>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'></p>"
		requestText = "If your CLI ID# is not available you may <a href='../asi/instrument_results_id.asp' class='linkMed'>request your CLI ID# from the Institute</a>."

		
		select case passLevel
			case "assetResults"
				enterText = "Please enter your ASI AssetID# and<br>last name then click Log In."
				userText = "ASI AssetID#:"
				passText = "Last name:"
				userField = "userName"
				passwordType = "text"
				
				
			case "results"
				enterText = "Please enter your CLI ID# and<br>last name then click Log In."
				userText = "CLI ID#:"
				passText = "Last name:"
				userField = "userName"
				passwordType = "text"
				
			case else ' "inventory"
				enterText = "Enter the group username and access code<br>assigned to your group then click Log In."
				userText = "Group Username:"
				passText = "Access Code:"
				passLevel = "inventory"
			
				userField = "groupUsername"
				passwordField = "accessCode"
				passwordType = "text"

				groupUsername = Request.QueryString("groupUsername")
				accessCode = Request.QueryString("accessCode")
				autoLogin = Request.QueryString("autoLogin")
				
		end select
	else
		
		login_1d = imgOpen & "/results_login_1d" & imgClose
		login_2d = imgOpen & "/results_login_2d" & imgClose
		login_3d = imgOpen & "/login_3d" & imgClose
		
		for c = 4 to textCount
			login(c) = imgOpen & "/login_" & c & imgClose
		next
		
		login(4) = "<a href='javascript:document.passAccess.submit();'>" & login(4) & "</a><noscript><br><input type='submit' value='Log In' name='noJSsubmit'></noscript>"
'		login(5) = "<a href='mailto:" & Application("mainEmail") & " ' class='linkMed'>" & imgOpen & "/login_5" & imgClose & "</a>"
'		login(5) = "<a href='../asi/contact_us.asp' class='linkMed'>" & imgOpen & "/login_5" & imgClose & "</a>"
		login(5) = "<a href='https://www.connectiveleadership.com/assessments/#howtoviewresults' class='linkMed'>" & imgOpen & "/login_5" & imgClose & "</a>"
		
		select case passLevel
			case "assetResults"
				enterText = imgOpen & "/login_1a" & imgClose
				userText = imgOpen & "/login_1b" & imgClose
				passText = imgOpen & "/login_1c" & imgClose
				onLoad = "document.passAccess.userName.focus();document.passAccess.userName.select();"
				userField = "userName"
				passwordType = "text"
				
			case "results"
				enterText = imgOpen & "/results_login_2a" & imgClose
				userText = imgOpen & "/results_login_2b" & imgClose
				passText = imgOpen & "/results_login_2c" & imgClose
				requestText = imgOpen & "/results_login_2e" & imgClose
				onLoad = "document.passAccess.userName.focus();document.passAccess.userName.select();"
				userField = "userName"
				passwordType = "text"
				
			case else '"inventory"
				enterText = imgOpen & "/login_3a" & imgClose
				userText = imgOpen & "/login_3b" & imgClose
				passText = imgOpen & "/login_3c" & imgClose
				passLevel = "inventory"
				userField = "groupUsername"
				passwordField = "accessCode"
				passwordType = "text"

				groupUsername = Request.QueryString("groupUsername")
				accessCode = Request.QueryString("accessCode")
				autoLogin = Request.QueryString("autoLogin")
				
		end select
		
	end if ' session("language") = "usa"
	
	
	if passLevel = "inventory" then
		userName = LCase(Request.Form("groupUsername"))
		userName = Trim(Replace(userName,"""",""""""))
		else
			userName = LCase(Request.Form("userName"))
			userName = Trim(Replace(userName,"""",""""""))
	end if
'	userName = LCase(Replace(Request.Form("userName"),"'",""))
	if userName = "" then onLoad = "document.passAccess.userName.focus();"

'	if userName = "" then userName = Request.Cookies (Application("contactCookie"))("userName")
	if trim(userName) = "" or isNull(userName) then userName = "0"
'	userName = cDbl(userName)
'	if userName <> "0" then onLoad = "document.passAccess.passWord.focus();"
'	if userName <> "" then onLoad = "document.passAccess.passWord.focus();"
	
	passWord = LCase(Request.Form("passWord"))
	passWord = Replace(passWord,"""","""""")
'	passWord = LCase(Replace(Request.Form("passWord"),"'",""))
	if trim(passWord) = "" then passWord = "xxNoNamexx"
	
'	userName = LCase(Replace(Request.Form("userName"),"'",""))
'	if userName = "" then userName = Request.Cookies (application("contactCookie"))("userName")
'	if userName = "" then userName = 0
'	if userName <> "" and userName <> "0" then onLoad = "onLoad='document.passAccess.passWord.focus();'"
'	userName = cDbl(userName)
	
'	Response.Cookies (Application("contactCookie"))("userName") = userName
'	Response.Cookies (Application("contactCookie")).Expires = DATE() + 365

	set rsDB = Server.CreateObject("ADODB.Recordset")
			
	if Request.Form("check") then '	true - look up the userName and passWord submitted
		session("asiAllowed") = false
		session("oasiAllowed") = false
		session("assetAllowed") = false
		session("assetTaskAllowed") = false
		session("assetPosAllowed") = false
		session("aspAsiAllowed") = false
		session("aspOasiAllowed") = false
		session("asi360Allowed") = false
		session("aspAsi360Allowed") = false
		session("aspAsiAllowedHalo") = false
		session("asiAllowedHalo") = false
		session("oasiAllowedHalo") = false
		session("resultsAccess") = false
		session("asiID") = 0
		session("invLastName") = ""
		session("invEmailChk")=""
		session("invEmail")=""
		session("invPIDChk")=""
		userName = trim(userName)
		passWord = trim(passWord)
					
		select case passLevel
			case "assetResults"
				if not isNumeric(userName) then userName = 0
				userName = cDbl(userName)
				SQL = "SELECT ID FROM contact WHERE (ID = " & userName & ") AND (lastName = """ & passWord & """)"
'				Response.Write("SQL=" & SQL )
				rsDB.Open SQL, assetConn,0,1
				If rsDB.EOF and rsDB.BOF then' no match found
					errorText = login_1d ' "No ASSET could be found with<br>the ASI AssetID# and last name you supplied."
				Else ' ID / lastName
					session("resultsAccess") = true
					session("asiID") = userName ' ASI AssetID #
					session("invLastName") = passWord
				end If
				rsDB.Close
			
			case "results"
				if not isNumeric(userName) then userName = 0
				userName = cDbl(userName)
				SQL = "SELECT ID FROM contact WHERE (ID = " & userName & ") AND (lastName = """ & passWord & """)"
'				Response.Write("<br>SQL=" & SQL )
				rsDB.Open SQL, instConn,0,1
				If rsDB.EOF and rsDB.BOF then ' no match found
					errorText = login_2d'"No inventory could be found with<br>the CLI ID# and last name you supplied."
				Else ' logID / lastName
					session("resultsAccess") = true
					session("asiID") = userName ' CLI ID #
					session("invLastName") = passWord
				end If
				rsDB.Close
			
			case else ' inventory clearance
				session("focalPerson")=0
				session("aspfocalPerson")=0
				session("asplogin")=false
				session("invFirstname")=""
				session("invLastName")=""
				session("invEmail")=""
				session("invAge")=""
				session("invGender")=""
				session("focalPersonName")=""

				'single login then check user/password for type
				SQL = "SELECT info.logID, info.ID, info.asiAllowed, info.oasiAllowed, info.aspAsiAllowed, info.aspOasiAllowed, info.asi360Allowed, info.aspAsi360Allowed, info.assetAllowed, info.assetTaskAllowed, info.assetPosAllowed, info.resultsAccess, info.groupTypeID, info.groupName, info.groupCode, info.dateClosed, info.asi360FName, info.asi360LName, info.asi360Age, info.asi360Gender, infoInfo.asi360Users, infoInfo.aspAsi360Users, info.asiAsp360FName, info.asiAsp360LName, info.asiAsp360Age, info.asiAsp360Gender, fpUserName, fpPassword, asiAsp360fpUserName, asiAsp360fpPassword, asiAsp360userName, asiAsp360password, assetTaskUserName, assetTaskPassword, assetPosUserName, assetPosPassword, aspasiuserName, aspasipassword, aspasiuserName, aspasipassword, userName, passWord, infoInfo.asiUsers, infoInfo.oasiUsers, infoInfo.assetUsers, infoInfo.assetTaskUsers, infoInfo.assetPosUsers, infoInfo.aspAsiUsers, infoInfo.aspOasiUsers FROM info inner join infoInfo on info.logID=infoInfo.logID WHERE (((fpUserName = """ & userName & """) AND (fpPassword = """ & passWord & """)) or ((asiAsp360fpUserName = """ & userName & """) AND (asiAsp360fpPassword = """ & passWord & """)) or ((asiAsp360userName = """ & userName & """) AND (asiAsp360password = """ & passWord & """)) or ((assetTaskUserName = """ & userName & """) AND (assetTaskPassWord = """ & passWord & """)) or ((assetPosUserName = """ & userName & """) AND (assetPosPassWord = """ & passWord & """)) or ((aspasiuserName = """ & userName & """) AND (aspasipassword = """ & passWord & """)) or ((userName = """ & userName & """) AND (passWord = """ & passWord & """))) AND (asiAllowed=true OR oasiAllowed=true OR assetAllowed=true OR assetTaskAllowed=true OR assetPosAllowed=true or aspAsiAllowed=true OR aspOasiAllowed=true or asi360Allowed=true or aspAsi360Allowed=true)"' AND dateClosed IS NULL"
				'response.write "sql: "& sql:response.end 'jwdel

				rsDB.Open SQL, logConn,0,1

				if rsDB.EOF and rsDB.BOF then ' no match found
					errorText = login_3d ' "No group could be found with<br>the username and password you supplied."
					session("focalPerson")=null
					session("focalPersonName")=""
					session("groupCode") = ""
					session("lblVersion") = ""
					session("invUserName")=""
					session("invPassword")=""
					session("invEmail") = ""
				else ' pass / user found
					'session("focalPersonName")=capFirst(rsDB("asi360FName")) & " " & capFirst(rsDB("asi360LName"))
					if replace(session("focalPersonName")," ","") = "" then session("focalPersonName")=""
					if isNull(rsDB("dateClosed")) then ' open group, access allowed
						session("asiAllowed") = CBool(rsDB("asiAllowed"))
						session("oasiAllowed") = CBool(rsDB("oasiAllowed"))
						session("assetAllowed") = CBool(rsDB("assetAllowed"))
						session("assetTaskAllowed") = CBool(rsDB("assetTaskAllowed"))
						session("assetPosAllowed") = CBool(rsDB("assetPosAllowed"))
						session("aspAsiAllowed") = CBool(rsDB("aspAsiAllowed"))
						session("aspOasiAllowed") = CBool(rsDB("aspOasiAllowed"))
						session("asi360Allowed") = CBool(rsDB("asi360Allowed"))
						session("aspAsi360Allowed") = CBool(rsDB("aspAsi360Allowed"))
						session("resultsAccess") = CBool(rsDB("resultsAccess"))
						session("asiID") = 0
						session("groupName") = rsDB("groupName")
						session("groupleader") = getGroupLeaderName("",rsDB("ID")) ' functions_record_display
						session("groupCode") = rsDB("groupCode")
						session("groupTypeID") = rsDB("groupTypeID")
						session("asi360Users") = rsDB("asi360Users")
						session("aspAsi360Users") = rsDB("aspAsi360Users")
						session("aspAsiAllowedHalo") = CBool(rsDB("aspAsiAllowed"))
						session("asiAllowedHalo") = CBool(rsDB("asiAllowed"))
						session("oasiAllowedHalo") = CBool(rsDB("oasiAllowed"))
			
						'check for valid user count with allowed flag
						if IsNull(rsDB("asiUsers")) or not IsNumeric(rsDB("asiUsers")) then session("asiAllowed") = False
						if IsNull(rsDB("oasiUsers")) or not IsNumeric(rsDB("oasiUsers")) then session("oasiAllowed") = False
						if IsNull(rsDB("aspAsiUsers")) or not IsNumeric(rsDB("aspAsiUsers")) then session("aspAsiAllowed") = False
						if IsNull(rsDB("aspOasiUsers")) or not IsNumeric(rsDB("aspOasiUsers")) then session("aspOasiAllowed") = False
						if IsNull(rsDB("assetUsers")) or not IsNumeric(rsDB("assetUsers")) then session("assetAllowed") = False
						if IsNull(rsDB("assetTaskUsers")) or not IsNumeric(rsDB("assetTaskUsers")) then session("assetTaskAllowed") = False
						if IsNull(rsDB("assetPosUsers")) or not IsNumeric(rsDB("assetPosUsers")) then session("assetPosAllowed") = False
						if IsNull(rsDB("asi360Users")) or not IsNumeric(rsDB("asi360Users")) then session("asi360Allowed") = False
						if IsNull(rsDB("aspAsi360Users")) or not IsNumeric(rsDB("aspAsi360Users")) then session("aspAsi360Allowed") = False
						
				'		Response.Cookies (application("contactCookie"))("userName") = userName
				'		Response.Cookies (application("contactCookie")).Expires = DATE() + 365
					else ' "that group is closed"
						subGroupLeaderName = getGroupLeaderName("",rsDB("ID")) ' functions_record_display
						'subGroupLeaderName = getGroupLeaderName("",rsDB("ID")) ' functions_record_display
						'subGroupLeaderName = getGroupLeaderName("",rsDB("ID")) ' functions_record_display
						subGroupLeaderEmail = getGroupLeaderEmail(rsDB("ID")) ' functions_record_display
						
						errorText = "Access to group " & rsDB("groupCode") & " has been closed on " & rsDB("dateClosed") & "</font>"
						errorText = errorText & "<br>&nbsp;<br>Please contact your Group Leader " & subGroupLeaderName & ", at <a href='mailto:" & subGroupLeaderEmail & "?subject=ASI:' class='linkLarge'>" & subGroupLeaderEmail & "</a>."
						errorText = errorText & "<br>&nbsp;<br><a href='?passLevel=results' class='linkLarge'>Click here to view the results for an inventory you have taken in the past.</a>"
	if Request.QueryString("dbug") = 11 or Request.Form("dbug") = 11 then response.write "<br><font color='red'><b>closed - temporary test</b></font>" :outputSessionVars:response.end 'jwdel
					end if
				end If
				if not rsDB.EOF and not rsDB.BOF then 'good login, setup which inventory is going to be used
					if rsDB("fpUserName")&"" = userName and rsDB("fpPassword") = passWord then '360 login focal person
						session("focalPerson")=1
						session("asplogin")=false
						session("invFirstname")=rsDB("asi360FName")&""
						session("invLastName")=rsDB("asi360LName")&""
						session("invAge")=rsDB("asi360Age")&""
						session("invGender")=rsDB("asi360Gender")&""
						session("focalPersonName")=trim(session("invFirstname") & " " & session("invLastName"))
						session("asiAllowed") = true
						session("oasiAllowed") = false
						session("aspAsiAllowed") = false
						session("aspOasiAllowed") = false
						session("assetAllowed") = false
						session("assetTaskAllowed") = false
						session("assetPosAllowed") = false
	if Request.QueryString("dbug") = 11 or Request.Form("dbug") = 11 then response.write "<br><font color='red'><b>asplogin1=" & session("asplogin") & " - temporary test</b></font>" :outputSessionVars:response.end 'jwdel
					elseif rsDB("asiAsp360fpUserName")&"" = userName and rsDB("asiAsp360fpPassword") = passWord then 'A-360 login focal person
						session("aspfocalPerson")=1
						session("asplogin")=true
						session("invFirstname")=rsDB("asiAsp360FName")&""
						session("invLastName")=rsDB("asiAsp360LName")&""
						session("invAge")=rsDB("asiAsp360Age")&""
						session("invGender")=rsDB("asiAsp360Gender")&""
						session("focalPersonName")=trim(session("invFirstname") & " " & session("invLastName"))
						session("asiAllowed") = false
						session("oasiAllowed") = false
						session("aspAsiAllowed") = true
						session("aspOasiAllowed") = false
						session("assetAllowed") = false
						session("assetTaskAllowed") = false
						session("assetPosAllowed") = false
	if Request.QueryString("dbug") = 11 or Request.Form("dbug") = 11 then response.write "<br><font color='red'><b>asplogin2=" & session("asplogin") & " - temporary test</b></font>" :	outputSessionVars:response.end 'jwdel
					elseif rsDB("assetTaskUserName")&"" = userName and rsDB("assetTaskPassword") = passWord then 'Asset-T
						session("asiAllowed") = false
						session("oasiAllowed") = false
						session("aspAsiAllowed") = false
						session("aspOasiAllowed") = false
						session("assetAllowed") = false
						'session("assetTaskAllowed") = true
						session("assetPosAllowed") = false
						session("groupTypeID") = 0
	if Request.QueryString("dbug") = 11 or Request.Form("dbug") = 11 then response.write "<br><font color='red'><b>asplogin3a=" & session("asplogin") & " - temporary test</b></font>" :	outputSessionVars:response.end 'jwdel
					elseif rsDB("assetPosUserName")&"" = userName and rsDB("assetPosPassword") = passWord then 'Asset-P
						session("asiAllowed") = false
						session("oasiAllowed") = false
						session("aspAsiAllowed") = false
						session("aspOasiAllowed") = false
						session("assetAllowed") = false
						session("assetTaskAllowed") = false
						'session("assetPosAllowed") = true
						session("groupTypeID") = 0
	if Request.QueryString("dbug") = 11 or Request.Form("dbug") = 11 then response.write "<br><font color='red'><b>asplogin3b=" & session("asplogin") & " - temporary test</b></font>" :	outputSessionVars:response.end 'jwdel
					elseif rsDB("asiAsp360userName")&"" = userName and rsDB("asiAsp360password") = passWord then 'A-360 evaluator
						session("asplogin")=true
						session("aspfocalPerson")=0
						session("focalPersonName")=trim(rsDB("asiAsp360FName")&"" & " " & rsDB("asiAsp360LName")&"")
						session("asiAllowed") = false
						session("oasiAllowed") = false
						session("aspAsiAllowed") = false
						session("aspOasiAllowed") = false
						session("assetAllowed") = false
						session("assetTaskAllowed") = false
						session("assetPosAllowed") = false
	if Request.QueryString("dbug") = 11 or Request.Form("dbug") = 11 then response.write "<br><font color='red'><b>asplogin5=" & session("asplogin") & " - temporary test</b></font>" :	outputSessionVars:response.end 'jwdel
					elseif rsDB("userName")&"" = userName and rsDB("passWord") = passWord then 'inventory or 360 evaluator
						session("asplogin")=false
						session("focalPerson")=0
						session("focalPersonName")=trim(rsDB("asi360FName")&"" & " " & rsDB("asi360LName")&"")
						'session("asiAllowed") = true
						'session("oasiAllowed") = true
						session("aspAsiAllowed") = false
						session("aspOasiAllowed") = false
						'session("assetAllowed") = true
						session("assetTaskAllowed") = false
						session("assetPosAllowed") = false
	if Request.QueryString("dbug") = 11 or Request.Form("dbug") = 11 then response.write "<br><font color='red'><b>asplogin6=" & session("asplogin") & " - temporary test</b></font>" :	outputSessionVars:response.end 'jwdel
					elseif rsDB("aspasiuserName")&"" = userName and rsDB("aspasipassword") = passWord then 'A-asi/oasi
						session("asiAllowed") = false
						session("oasiAllowed") = false
						'session("aspAsiAllowed") = true
						'session("aspOasiAllowed") = true
						session("assetAllowed") = false
						session("assetTaskAllowed") = false
						session("assetPosAllowed") = false
						session("groupTypeID") = 0
	if Request.QueryString("dbug") = 11 or Request.Form("dbug") = 11 then response.write "<br><font color='red'><b>asplogin4=" & session("asplogin") & " - temporary test</b></font>" :	outputSessionVars:response.end 'jwdel
					end if
				end if
				rsDB.Close
				
'				check for linked administrative account
'				+++ not needed ??? 10/3/6
'				Keep to allow access for admins
'				do not log admin into admin area but allow 'Set defaults' on inventories
				if session("groupCode") <> "" then
					SQL = "SELECT users.ID, users.groupCode, users.adminAccess, users.webMasterAccess FROM users WHERE groupCode = " & session("groupCode") & " AND activeRecord=true"
	'				Response.Write("<br>SQL=" & SQL )
					rsDB.Open SQL, adminConn,0,1
					If not rsDB.EOF and not rsDB.BOF then' admin record found
						session("webMasterAccess") = CBool(rsDB("webMasterAccess"))' set so the 'Set defaults' link will display on inventory pages
						session("adminAccess") = CBool(rsDB("adminAccess"))' set so the 'Set defaults' link will display on inventory pages
					end if
					rsDB.close
				end if
		end select

		Set rsDB = Nothing

	'	find where to go
		select case passLevel
			case "assetResults"
				if session("resultsAccess") then
					Response.Redirect("results.asp?passLevel=assetResults")
				end if
			case "results"
				if session("resultsAccess") then
					Response.Redirect("results.asp?passLevel=results")
				end if
			case "inventory"
				if session("asiAllowed") or session("oasiAllowed") or session("assetAllowed") or session("assetTaskAllowed") or session("assetPosAllowed") or session("aspAsiAllowed") or session("aspOasiAllowed") or session("asi360Allowed") or session("aspAsi360Allowed") then
					if session("invAge")&"" = "" then session("invAge")=Null
					session("invUserName")=userName
					session("invPassword")=passWord
					session("invEmailChk")=""
					session("invEmail")=""
					session("invPIDChk")=""
					Response.Redirect("info_group.asp")
				end if
		end select
		
	end if ' check = true
	
	imageText = "<img src='../images/logo_inventories.gif' border='0' width='100' height='100'>"
	if userName = "0" then userName = "" ' don't put a zero in the form field
	
	sub outputSessionVars()
		'testing only
		response.write "<br><font color='red'><b>asiAllowed=" & session("asiAllowed") & "</b></font>" 'jwdel
		response.write "<br><font color='red'><b>oasiAllowed=" & session("oasiAllowed") & "</b></font>" 'jwdel
		response.write "<br><font color='red'><b>aspAsiAllowed=" & session("aspAsiAllowed") & "</b></font>" 'jwdel
		response.write "<br><font color='red'><b>aspOasiAllowed=" & session("aspOasiAllowed") & "</b></font>" 'jwdel
		response.write "<br><font color='red'><b>assetAllowed=" & session("assetAllowed") & "</b></font>" 'jwdel
		response.write "<br><font color='red'><b>assetTaskAllowed=" & session("assetTaskAllowed") & "</b></font>" 'jwdel
		response.write "<br><font color='red'><b>assetPosAllowed=" & session("assetPosAllowed") & "</b></font>" 'jwdel
		response.write "<br><font color='red'><b>asi360Allowed=" & session("asi360Allowed") & "</b></font>" 'jwdel
		response.write "<br><font color='red'><b>aspAsi360Allowed=" & session("aspAsi360Allowed") & "</b></font>" 'jwdel
		response.write "<br><font color='red'><b>groupTypeID=" & session("groupTypeID") & "</b></font>" 'jwdel
		response.write "<br><font color='red'><b>asi360Users=" & session("asi360Users") & "</b></font>" 'jwdel
		response.write "<br><font color='red'><b>aspAsi360Users=" & session("aspAsi360Users") & "</b></font>" 'jwdel
		response.write "<br><font color='red'><b>focalPerson=" & session("focalPerson") & "</b></font>" 'jwdel
		response.write "<br><font color='red'><b>aspfocalPerson=" & session("aspfocalPerson") & "</b></font>" 'jwdel
		response.write "<br><font color='red'><b>asplogin=" & session("asplogin") & "</b></font>" 'jwdel
		response.write "<br><font color='red'><b>groupCode=" & session("groupCode") & "</b></font>" 'jwdel
		response.write "<br><font color='red'><b>invFirstName=" & session("invFirstName") & "</b></font>" 'jwdel
		response.write "<br><font color='red'><b>invLastName=" & session("invLastName") & "</b></font>" 'jwdel
	end sub
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>
<script language="JavaScript">
<!--
    if (top != self){ top.location.href = "login_inventory.asp"; } // check for frames
	
	<%if submitbtn = "" then%>
	var formSubmitted = false;
	<%else%>
	var formSubmitted = true;
	<%end if%>
	function setSubmit() {
		if (formSubmitted) {
			return false; //don't allow multple submits
		} else {
			formSubmitted = true; //set submit clicked
			return true;
		}
	}
	
	function clearSubmit() {
		formSubmitted = false; //clear submit clicked
	}
// -->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 16px; width: 180px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>
</head>

<body onLoad="<%=onLoad%>">
<!--#include virtual='/ssi/banner.asp'-->

<%
	if Request.QueryString("es") = "true" then ' account_login_help.asp
		Response.Write("<p align='center' class='fontMed'><b>Your CLI ID# has been emailed to " & Request.Cookies(Application("contactCookie"))("email") & " <font color='#009900'>successfully</font>.</b></p>")
	end if	
%>
<div align="center"><center>
<form method="post" action="login_inventory.asp" id="passAccess" name="passAccess" onSubmit="return setSubmit()">
<input type="hidden" name="check" value="true">
<input type="hidden" name="passLevel" value="<%=passLevel%>">
<%if Request.QueryString("dbug") = 11 or Request.Form("dbug") = 11 then%>
<input type="hidden" name="dbug" value="<%=Request.QueryString("dbug")%>">
<%end if%>
<table class='tableStyle2m' border="0" cellpadding="0" cellspacing="0" width="680">
  <tr>
    <td><img src="../images/spacer.gif" height="1" width="110"></td>
    <td><img src="../images/spacer.gif" height="1" width="190"></td>
    <td><img src="../images/spacer.gif" height="1" width="190"></td>
    <td><img src="../images/spacer.gif" height="1" width="110"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">&nbsp;</td>
  </tr>
  <tr>
    <td rowspan="3" valign="top" align="right"><%=imageText%></td>
    <td colspan="<%=colSpan-1%>" align="center" class="fontLarge">
<%
  	if errorText = "" then 
  		Response.Write("	<p align='center'>" & enterText & "<br>&nbsp</p>")
  		else' could not find that user / pass
  			Response.Write("	<font color='#990000'>" & errorText & "</font>")
  			Response.Write("<br>&nbsp;<br>" & login(5) & "<br>&nbsp;")
			'response.write "sql: "& sql 'jwdel
	end if
%></td>
    <td rowspan="3"></td>
  </tr>
  
  <tr id='havejs1' style='display:none;'>
	<td align="right" height="22" class="fontLarge"><%=userText%>&nbsp;</td>
	<td><input type="text" class="editFormTextFormat" name="<%=userField%>" value="<%=groupUsername%>" onChange="clearSubmit()" size="16" id="userName"></td>
  </tr>
  <tr id='havejs2' style='display:none;'>
	<td align="right" height="22" class="fontLarge"><%=passText%>&nbsp;</td>
	<td><input type="<%=passwordType%>" class="editFormTextFormat" name="passWord" onChange="clearSubmit()" size="16" id="passWord" value="<%=accessCode%>"></td>
  </tr>
  <tr id='nojs'>
	<td><p style='font-weight:bold;'>For full functionality of this site it is necessary to enable JavaScript.<br>&nbsp;
	<br>Here are the <a href='http://www.enable-javascript.com/' target='_blank'><br>
	instructions how to enable JavaScript in your web browser</a>.<br>&nbsp;
	<br>Once javascript is enabled, please log back in by clicking <a href='login_inventory.asp'>HERE</a>.</p>
	</td>
  </tr>
  <tr>
  	<td colspan="<%=colSpan%>"><p align="center"><br><%=login(4)%></p></td>
  </tr>
  <tr>
  	<td colspan="<%=colSpan%>"><a href="https://connectiveleadership.com/assessments/#howtoviewresults"><p align="center"><br>Do you need help logging in?</p></a></td>
 </table>
</form>
</center></div>



<%
	if passLevel = "inventory" then
'		Response.Write("<p align='center' class='fontMed'>" & login(6) & "</p>")
'		Do not display link to take the personal ASI
	end if
	
	if passLevel = "results" then ' Display link to request CLI ID#
		Response.Write("<p align='center' class='fontMed'><a href='../asi/instrument_results_id.asp' class='linkMed'>" & requestText & "</a></p>")
	end if
	
	noBack = true
	noHome = true
%>

<!--#include virtual='/ssi/footer.asp'-->

<img src='../images/spacer.gif' width='10' height='400'>
<script language='javascript'>
	var nojs=document.getElementById('nojs');
	nojs.style.display="none";
	var havejs1=document.getElementById('havejs1');
	havejs1.style.display="";
	var havejs2=document.getElementById('havejs2');
	havejs2.style.display="";
</script>
<%
if autoLogin = 1 then
%>
<script type="text/javascript">
window.onload = function(){
  document.forms['passAccess'].submit()

}</script>
<%	
end if			
%>
</body>
</html>
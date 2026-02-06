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

'required to display foreign language characters in Unicode format
	Session.CodePage = 65001
	Response.CharSet = "utf-8"

%>

<!--#include virtual='/ssi/functions_record_display.asp'--><!-- getGroupLeaderName() &	getGroupLeaderEmail() -->
<!--#include virtual="/ssi/reset_sessions.asp"-->
<!--#include virtual='/ssi/dbconn.asp'-->
<!--#include virtual='/ssi/language.asp'-->


<%
'	+++++	Define page vars
	tableWidth = 670
	colSpan = 4
	if session("language") = "" or isNull(session("language")) then session("language") = "usa"
	session("fromSection1") = 0
	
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
	session("savePersonalPrivacy") = ""
	
	if Request.QueryString("task") = "logout" OR Request.QueryString("task") = "assessmentLogOut" then
		session.Timeout = 20 ' reset to default
		session("invAge")=Null
		session("focalPerson")=0
		session("aspfocalPerson")=0
		session("asplogin")=false
		session("invFirstname")=""
		session("invGender")=""
		session("focalPersonName")=""
		'Response.Redirect("info.asp")
	end if
	
	passLevel = Request.QueryString("passLevel")' results, or inventory
	if passLevel = "" then passLevel = Request.Form("passLevel")' get from form
	
'	if (session("asiAllowed") or session("oasiAllowed") or session("assetAllowed") or session("assetTaskAllowed") or session("assetPosAllowed") or session("aspAsiAllowed") or session("aspOasiAllowed") or session("asi360Allowed") or session("aspsi360Allowed")) and (passLevel <> "results" and passLevel <> "assetResults" ) then
'		Response.Redirect("info_group_2020.asp")
'	end if
	
	showLanguages = false ' for ssi/banner.asp
	Dim page_id

	activeLanguage = "lang_" & session("language")
	textCount = 7
	dim login()
	redim login(textCount)
		login_1d = "No ASSET could be found with<br>the CLI AssetID# and last name you supplied."
		login_2d = "No inventory could be found with<br>the CLI ID# and last name you supplied."
		login_03d = languageGetText(2, "login_03d", activeLanguage)
		login_04 = languageGetText(2, "login_04", activeLanguage) 'Log In
		login_05 = languageGetText(2, "login_05", activeLanguage)
		login(6) = "&nbsp;<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;If you are not part of a group and would like to <a href='info_personal.asp' class='linkMed'>use an ASI click here.</a>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'></p>"
		login_07 = languageGetText(2, "login_07", activeLanguage)


		
		select case passLevel
			case "assetResults"
				enterText = "Please enter your ASI AssetID# and<br>last name then click Log In."
				userText = "ASI AssetID#:"
				passText = "Last name:"
				userField = "userName"
				passwordType = "text"
				loginButton = login_04
				
			case "results"
				pageTitle = "View Your Assessment Results"
				pageTitleSubText = "<a href='login_inventory.asp?passLevel=inventory' class='loading'>Looking to take an Assessment? Go here &#187;"
				enterText = languageGetText(2, "login_02a", activeLanguage)
				userText = languageGetText(2, "login_02b", activeLanguage)
				passText = languageGetText(2, "login_02c", activeLanguage)
				helpText =  "<a href='/asi/instrument_results_id.asp' class='linkMed'>" & languageGetText(2, "login_07", activeLanguage)
				userField = "userName"
				passwordType = "text"
				loginButton = login_04

				autoLogin = Request.QueryString("autoLogin")
				groupUsername = Request.QueryString("cliID")
				accessCode = Request.QueryString("lastName")


			case "forgotLogin"
				pageTitle = languageGetText(2, "login_8a", activeLanguage)
				pageTitleSubText = "<a href='login_inventory.asp?passLevel=results' class='loading'><strong>Already taken an Assessment?  View your results here. &#187;</strong>"
				enterText = languageGetText(2, "login_8b", activeLanguage)
				userText = languageGetText(2, "login_8c", activeLanguage)
				passText = ""
				helpText =  languageGetText(2, "login_8b", activeLanguage)
				loginButton = languageGetText(2, "login_8d", activeLanguage) 'Log In
				userField = "userName"

			case else ' "inventory"
				enterText = languageGetText(2, "login_03a", activeLanguage)
				userText = languageGetText(2, "login_03b", activeLanguage)
				passText = languageGetText(2, "login_03c", activeLanguage)
				helpText =  "<a href='https://www.connectiveleadership.com/assessments/#howtoviewresults' class='linkMed'>" & languageGetText(2, "login_05", activeLanguage)
				
				passLevel = "inventory"
				userField = "groupUsername"
				passwordField = "accessCode"
				passwordType = "text"
				loginButton = login_04

				groupUsername = Request.QueryString("groupUsername")
				accessCode = Request.QueryString("accessCode")
				autoLogin = Request.QueryString("autoLogin")
				
		end select
	
	
	if passLevel = "inventory" then
		pageTitle = "Take an Assessment as an Independent Individual"
		pageTitleSubText = "<a href='login_inventory.asp?passLevel=results' class='loading'><strong>Already taken an Assessment?  View your results here. &#187;</strong>"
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
	
'	passWord = LCase(Request.Form("accessCode"))
	passWord = Request.Form("accessCode")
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
				passWord = ProtectSQL(passWord)
				SQL = "SELECT ID FROM instruments.contact WHERE (ID = " & userName & ") AND (lastName = N'" & passWord & "')"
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
				SQL = "SELECT info.logID, info.ID, info.asiAllowed, info.oasiAllowed, info.aspAsiAllowed, info.aspOasiAllowed, info.asi360Allowed, info.aspAsi360Allowed, info.assetAllowed, info.assetTaskAllowed, info.assetPosAllowed, info.resultsAccess, info.groupTypeID, info.groupName, info.groupCode, info.dateClosed, info.asi360FName, info.asi360LName, info.asi360Age, info.asi360Gender, infoInfo.asi360Users, infoInfo.aspAsi360Users, info.asiAsp360FName, info.asiAsp360LName, info.asiAsp360Age, info.asiAsp360Gender, fpUserName, fpPassword, asiAsp360fpUserName, asiAsp360fpPassword, asiAsp360userName, asiAsp360password, assetTaskUserName, assetTaskPassword, assetPosUserName, assetPosPassword, aspasiuserName, aspasipassword, aspasiuserName, aspasipassword, userName, passWord, infoInfo.asiUsers, infoInfo.oasiUsers, infoInfo.assetUsers, infoInfo.assetTaskUsers, infoInfo.assetPosUsers, infoInfo.aspAsiUsers, infoInfo.aspOasiUsers FROM log.info inner join log.infoInfo on info.logID=infoInfo.logID WHERE (((fpUserName = '" & userName & "') AND (fpPassword = '" & passWord & "')) or ((asiAsp360fpUserName = '" & userName & "') AND (asiAsp360fpPassword = '" & passWord & "')) or ((asiAsp360userName = '" & userName & "') AND (asiAsp360password = '" & passWord & "')) or ((assetTaskUserName = '" & userName & "') AND (assetTaskPassWord = '" & passWord & "')) or ((assetPosUserName = '" & userName & "') AND (assetPosPassWord = '" & passWord & "')) or ((aspasiuserName = '" & userName & "') AND (aspasipassword = '" & passWord & "')) or ((userName = '" & userName & "') AND (passWord = '" & passWord & "'))) AND (asiAllowed='1' OR oasiAllowed='1' OR assetAllowed='1' OR assetTaskAllowed='1' OR assetPosAllowed='1' or aspAsiAllowed='1' OR aspOasiAllowed='1' or asi360Allowed='1' or aspAsi360Allowed='1')"' AND dateClosed IS NULL"
				'response.write "sql: "& sql:response.end 'jwdel

				rsDB.Open SQL, logConn,0,1

				if rsDB.EOF and rsDB.BOF then ' no match found
					errorText = login_03d ' "No group could be found with<br>the username and password you supplied."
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
						session("groupStatus") = "open"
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
						session("groupLeaderEmail") = getGroupLeaderEmail(rsDB("ID")) ' functions_record_display
						session("groupCode") = rsDB("groupCode")
						session("groupTypeID") = rsDB("groupTypeID")
						session("asi360Users") = rsDB("asi360Users")
						session("aspAsi360Users") = rsDB("aspAsi360Users")
						session("aspAsiAllowedHalo") = CBool(rsDB("aspAsiAllowed"))
						session("asiAllowedHalo") = CBool(rsDB("asiAllowed"))
						session("oasiAllowedHalo") = CBool(rsDB("oasiAllowed"))
						session("logID") = rsDB("logID")
			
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
						session("groupStatus") = "closed"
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
					SQL = "SELECT users.ID, users.groupCode, users.adminAccess, users.webMasterAccess FROM admin.users WHERE groupCode = " & session("groupCode") & " AND activeRecord=1"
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
					Response.Redirect("results3.asp?passLevel=assetResults")
				end if
			case "results"
				if session("resultsAccess") then
					Response.Redirect("results3.asp?passLevel=results")
				end if
			case "inventory"
				if session("asiAllowed") or session("oasiAllowed") or session("assetAllowed") or session("assetTaskAllowed") or session("assetPosAllowed") or session("aspAsiAllowed") or session("aspOasiAllowed") or session("asi360Allowed") or session("aspAsi360Allowed") and session("groupStatus") = "open" then
					if session("invAge")&"" = "" then session("invAge")=Null
					session("invUserName")=userName
					session("invPassword")=passWord
					session("invEmailChk")=""
					session("invEmail")=""
					session("invPIDChk")=""
					Response.Redirect("info_group_2020.asp")
				else
					if session("groupStatus") = "open" then groupOpen_AssessmentUnavailable = "true"
				end if
		end select
		
	end if ' check = true

	if Request.Form("emailPass") then 
		noEmail = false
		emailSent = false
		resultsAccess = true
		set rsDB = Server.CreateObject("ADODB.Recordset")	
		userName = Request.Form("userName")
		
		'*** INSTRUMENTS DB LOOKUP: email address, password, ID, user's F and L name, dateAdded, assessmentKey ***
		SQL = "SELECT contact.ID, contact.groupCode, contact.firstName, contact.lastName, contact.email, contact.dateAdded FROM instruments.contact WHERE activeRecord=1 AND email='" & userName & "'"
		rsDB.Open SQL, instConn, 0,1

		Dim emailMatchArr()
		arraySize = 0

		if rsDB.BOF and rsDB.EOF then ' no records found
			noEmail = true
			else ' pass / user confirmed, account found
			Do While Not rsDB.EOF

  				REDIM PRESERVE emailMatchArr(10,arraySize) 

				emailMatchArr(0,arraySize) = rsDB("ID")'ID
				emailMatchArr(1,arraySize) = rsDB("groupCode")
				emailMatchArr(2,arraySize) = rsDB("firstName")
				emailMatchArr(3,arraySize) = rsDB("lastName")
				emailMatchArr(4,arraySize) = parseEmail(rsDB("email"))
				emailMatchArr(5,arraySize) = rsDB("dateAdded")
				'emailMatchArr(6,arraySize) = rsDB("assessmentKey")
											
				
				
'				Are results access allowed for this group?
			arraySize = arraySize + 1
			rsDB.moveNext()
			Loop
		
		end if ' rsDB.BOF and rsDB.EOF
		rsDB.Close
		' ***END INSTRUMENTS DB LOOKUP***



		'***begin LOG db , GROUP NAME & GROUP LEADER ID lookup ***
		i2 = 0

		for i2 = 0 to arraySize - 1
			SQL = "SELECT info.groupName, info.ID FROM log.info WHERE groupCode=" & emailMatchArr(1,i2) & " "
			rsDB.Open SQL, logConn, 0,1
			if rsDB.BOF and rsDB.EOF then ' no records found
			else
				Do While Not rsDB.EOF
				emailMatchArr(7,i2) = rsDB("groupName")'group name
				emailMatchArr(8,i2) = rsDB("ID")'group leader ID
				rsDB.moveNext()
				Loop
			end if ' rsDB.BOF and rsDB.EOF
			rsDB.Close
		Next
		' ***end LOG db lookup***


		'***begin RECORDS db , GROUP LEADER NAME lookup ***
		i2 = 0

		for i2 = 0 to arraySize - 1
			SQL = "SELECT account.firstName, account.lastName FROM records.account WHERE ID=" & emailMatchArr(8,i2) & " "
			rsDB.Open SQL, recordsConn, 0,1
			if rsDB.BOF and rsDB.EOF then ' no records found
			else
				Do While Not rsDB.EOF
				emailMatchArr(9,i2) = rsDB("firstName")'group name
				emailMatchArr(10,i2) = rsDB("lastName")'group leader ID
				rsDB.moveNext()
				Loop
			end if ' rsDB.BOF and rsDB.EOF
			rsDB.Close
		Next
		' ***end RECORDS db lookup***		

'		Prepare email
		if arraySize = 1 then userConfirmTextGrammar = "Assessment" else userConfirmTextGrammar = "Assessments"
		userConfirmText1 = "<table width='580' border='0' cellpadding='6' cellspacing='0' align='center'><tr><td colspan='2'><a href='http://" & Application("domainName") & "'><img src='http://" & Application("domainName") & "/images/banner_asi_580w.gif' /></a>&nbsp;</td></tr><tr><td>"
		userConfirmText1 = userConfirmText1 & "<p>Here are instructions and login information needed to view the results of your Connective Leadership Assessment online.</p>"
		userConfirmText1 = userConfirmText1 & "<p><strong>Based on your email address, " & userName & ", we found " & arraySize & " " & userConfirmTextGrammar & " in our system.</strong></p>"
		userConfirmText1 = userConfirmText1 & "<p><a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=forgotLogin' style='color:#1f497d;text-decoration:none;'>You may search by another email address here &#187;</a></p><p>If you were expecting different and/or additional results, it is possible that they are stored under a different email address.  Additionally, if you took an Assessment before 2011, it is possible that there is not an email address assigned to it; if so, please contact your group leader.</p>"
		if arraySize = 0 then
		else
			userConfirmText1 = userConfirmText1 & "<p>If a record is marked as ""results viewing disabled"" then you must contact your group leader to view your results.</p></td></tr></table>"
			userConfirmText1 = userConfirmText1 & "<table width='580' border='0' cellpadding='6' cellspacing='0' align='center'><tr>"
			userConfirmText1 = userConfirmText1 & "<th style='border-bottom:1px solid #bbb;'>Date</th>"
			userConfirmText1 = userConfirmText1 & "<th style='text-align:left;border-bottom:1px solid #bbb;'>Group Info</th>"
			userConfirmText1 = userConfirmText1 & "<th style='border-bottom:1px solid #bbb;'>CLI ID</th>"
			userConfirmText1 = userConfirmText1 & "<th style='border-bottom:1px solid #bbb;'>Last Name</th>"
			userConfirmText1 = userConfirmText1 & "<th style='border-bottom:1px solid #bbb;'>Login</th></tr>"
		end if


		for i = 0 to arraySize - 1
			if IsEven(i) = True then
				oddEven = "#efefef"
			else
				oddEven = "#ffffff"
			end if

			SQL = "SELECT info.resultsAccess FROM log.info WHERE groupCode=" & emailMatchArr(1,i) & " AND activeRecord=1"
			rsDB.Open SQL, logConn, 0,1
			if not rsDB.BOF and not rsDB.EOF then ' record found
				resultsAccess = rsDB("resultsAccess")
			end if
			rsDB.Close

		userConfirmTextMatches = userConfirmTextMatches & "<tr><td style='text-align:center;background-color:" & oddEven & ";'>" & emailMatchArr(5,i) & "</td>"
		userConfirmTextMatches = userConfirmTextMatches & "<td style='background-color:" & oddEven & ";'>[" & emailMatchArr(1,i) & "] " & emailMatchArr(7,i) & "<br>Group Leader: " & emailMatchArr(9,i) & " " & emailMatchArr(10,i) & "</td>"
		userConfirmTextMatches = userConfirmTextMatches & "<td style='text-align:center;background-color:" & oddEven & ";'>" & emailMatchArr(0,i) & "</td>"
		userConfirmTextMatches = userConfirmTextMatches & "<td style='text-align:center;background-color:" & oddEven & ";'>" & emailMatchArr(3,i) & "</td>"
		userConfirmTextMatches = userConfirmTextMatches & "<td style='text-align:center;background-color:" & oddEven & ";'>"

		if resultsAccess = 1 then

			userConfirmTextMatches = userConfirmTextMatches & "<a href='" & getUrl() & "instruments/login_inventory.asp?passLevel=results&cliID=" & emailMatchArr(0,i) & "&lastName=" & emailMatchArr(3,i) & "&autoLogin=1'  style='color:#1f497d;text-decoration:none;font-weight:bold;vertical-align:middle;'>"
			userConfirmTextMatches = userConfirmTextMatches & "<strong>VIEW</strong>"
			userConfirmTextMatches = userConfirmTextMatches & "<img src='"& getUrl() &"/images/login_20px.png' style='vertical-align:middle;width:16px;height:16px;padding-left:1px;'>"
			userConfirmTextMatches = userConfirmTextMatches & "</a>"
		else
			userConfirmTextMatches = userConfirmTextMatches & "results<br>viewing<br>disabled"
		end if

		userConfirmTextMatches = userConfirmTextMatches & "</td></tr>"

		Next


		if arraySize <> 0 then
			userConfirmText2 = userConfirmText2 & "<tr><td colspan='5' style='border-top:1px solid #bbb;''></td></tr></table>"
			userConfirmText2 = userConfirmText2 & "<table width='580' border='0' cellpadding='6' cellspacing='0' align='center'><tr><td>"
		end if

		if arraySize <> 0 then
			userConfirmText2 = userConfirmText2 & "<p>You may return to the CLI website and view your results at any time.</p>"
		end if
		userConfirmText2 = userConfirmText2 & "<p>Thank you for using a Connective Leadership Assessment.  Please feel free to contact us with any questions you may have.</p></td></tr>"
		userConfirmText2 = userConfirmText2 & "<tr><td>" & Application("companyName") & "<br>"
		userConfirmText2 = userConfirmText2 & "www." & Application("vanityDomainName")&"<br>"
		userConfirmText2 = userConfirmText2 & Application("phoneNum")&"</td></tr>"
		userConfirmText2 = userConfirmText2 & "</table>"
		

		

		userConfirmText = "<table width='580' border='0' cellpadding='6' cellspacing='0' align='center' style='border:1px solid #ccc;'><tr><td>" & userConfirmText1 & userConfirmTextMatches & userConfirmText2 & "</td></tr><table>"

		'response.Write(userConfirmText)

'		Send email
		userEmailSubject = Application("companyInitials") & " Assessment Results Access"
		call sendEmail(userName,Application("companyName")&"<"&Application("mainEmail")&">",userEmailSubject,userConfirmText,0)
		Response.Redirect("login_inventory.asp?passLevel=forgotLogin&task=emailSent")

		'response.END

'			*** add user to Leads system*** disabled 2016-09-29 by MC, CLI not using this feature anymore
'			emailSent = true
'			+++++	Record this request in the leads system	
'			rsDB.CursorLocation = 3
'			rsDB.Open "account", recordsConn, 1, 3 ' create a new account record
'			rsDB.addNew
'			rsDB("activeRecord") = true
'			rsDB("dateAdded") = date()
'			rsDB("dateUpdated") = date()
'			rsDB("accountType") = 9  ' password request
'			rsDB("acceptOffers") = false
'			rsDB("firstName") = firstName
'			rsDB("lastName") = lastName
'			rsDB("email") = email
'			rsDB("password") = null
'			rsDB.Update
'			newID = rsDB("ID")
'			rsDB.Close
	
'			rsDB.Open "accountInfo", recordsConn, 1, 3 ' create a new record
'			rsDB.Addnew
'			rsDB("ID") = newID	
'			rsDB("shipName") = checkNull("Group " & groupCode & ", ID #" & ID,50)			
'			rsDB.Update
'			rsDB.Close
'		end if
'		set rsDB = Nothing
		
	end if ' emailPass
	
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

<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<!DOCTYPE html>
<html lang="en">
<head>
<!--#include virtual='/ssi/responsive/head.asp'-->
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
		$(".se-pre-con").fadeIn("fast");
		var ele=document.getElementById('trSubBtn');
		ele.setAttribute("disabled","disabled");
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

//$(window).load(function() {
// Animate loader off screen
	//$(".se-pre-con").hide();
//});

$(document).ready(function(){
	$(".se-pre-con").hide();
	$( 'a.loading' ).bind( "click", function() {
	$(".se-pre-con").fadeIn("fast");
	});
});

$(document).ready(function(){
	$( '#forLoginBtn' ).bind( "click", function() {
		$(".se-pre-con").fadeIn("fast");
		window.location = "login_inventory.asp?passLevel=forgotLogin"
	});


});

</script>

<link rel="stylesheet" href="../styles.css" type="text/css">
<!-- Custom styles for this template -->
<!-- link href="/css/jumbotron-narrow.css" rel="stylesheet" -->

<script src="../Scripts/bootstrapx-clickover.js"></script>
<link href="../Scripts/bootstrap-toggle/css/bootstrap-toggle.min.css" rel="stylesheet">
<script src="../Scripts/bootstrap-toggle/js/bootstrap-toggle.min.js"></script>
<link href="https://maxcdn.bootstrapcdn.com/font-awesome/4.7.0/css/font-awesome.min.css" rel="stylesheet"/>
</head>  
<body class="public_assessment" onLoad="<%=onLoad%>" style="background-color: #d7e8fa36;">
<div class="se-pre-con"></div>

<!--#include virtual='/ssi/responsive/banner.asp'-->

    <div class="container">
		<%
            if Request.QueryString("es") = "true" then ' account_login_help.asp
                Response.Write("<p align='center' class='fontMed'><b>Your CLI ID# has been emailed to " & Request.Cookies(Application("contactCookie"))("email") & " <font color='#009900'>successfully</font>.</b></p>")
            end if	
        %>
<div class="center-banner">		
<!--#include virtual='/ssi/responsive/banner-image.asp'-->
</div>
		<%
			if Request.QueryString("task") = "assessmentLogOut" then
				response.write("<div class='row'>")
				response.write("<div class='col-md-12'>")
				response.write("<div class='alert alert-success text-center' role='alert'>")
				response.write("<strong><p style='text-transform: uppercase;'>Your session has expired.</p><p>To resume the Assessment where you left off, log in again. When prompted, be sure to use the same email address you used before.</strong></p>")
				response.write("</div>")
				response.write("</div>")
				response.write("</div>")
			end if
		%>



		<div class="row">
			<div class="col-md-12 text-center">
				<h1><%=pageTitle%></h1>
				<p style="border: 4px solid #2d4173;margin-left: 15px;margin-right: -15px;padding: 8px 0;"><strong>For Assessment Takers who are assigned to a Group Leader:</strong> If you are an individual who is taking the <em>Connective Leadership Institute's Individual Achieving Styles Inventory (ASI)</em> under the supervision of a Connective Leadership Institute Group Leader/Certified Associate, you are on the <strong><em>wrong</em></strong> login page. <br>Please <a href="/instruments/login_inventory.asp">CLICK HERE</a> to be re-directed to the appropriate login page.</p>
				<!--
				<p><small><%=pageTitleSubText%></a></small></p>
				<p>passLevel: <strong><%=passLevel%></strong></p>
				-->
			</div>
		</div>
        <div class="container">
			<div class="row" style="display: flex;flex-wrap: wrap;">
				<div class="col-md-8">
				<div class="well col-md-12">
				<!--
				<div class="col-md-10" style="margin: 0 auto;float: none;">
					<form method="post" action="/ssi/bannerv2_process.asp" style="margin:0px" id="languageForm1">
					-->

					<div class="row">
						<div class="col-md-12">
						<p align="left"><strong>For <em>Independent</em> Individual Assessment Takers:</strong> If you are an individual who wishes to take the <em>Connective Leadership Institute's Individual Achieving Styles Inventory (ASI)</em> on your own, thank you for your interest. We are now offering direct access to the individual assessment (ASI) to independent individuals, not associated with any Group Leader/Connective Leadership Institute Certified Associate. Completing the ASI is the first step to a better understanding of the behaviors you customarily use to achieve your goals and accomplish your tasks, both as a leader, as well as in your entire repertoire of roles.<br>&nbsp;</p>
						
						<div class="panel-group" id="accordion">
							<!-- First Panel -->
							<div class="panel panel-default">
								<div class="panel-heading">
									 <h4 class="panel-title" style="font-weight: 600;">
									 <a class="accordion-toggle" data-toggle="collapse" data-parent="#accordion" aria-expanded="true" href="#collapseOne">
										 How to Get Your Most Accurate Results
									 </a>
									 </h4>
								</div>
								<div id="collapseOne" class="panel-collapse collapse in">
									<div class="panel-body">
										For the most valid results, when taking the assessment, please select the <em>very first</em> answer that comes to mind. It is usually the most accurate. In addition, please <em>do not</em> read anything more about Connective Leadership, Achieving Styles, or the Connective Leadership Institute (CLI) until <em>after</em> you have completed the assessment. Doing so may skew your responses to the assessment. We thank you in advance for your commitment to these guidelines, which are designed to protect the integrity and accuracy of the assessment results.
									</div>
								</div>
							</div>
							<div class="panel panel-default">
								<div class="panel-heading">
									 <h4 class="panel-title" style="font-weight: 600;">
									 <a class="accordion-toggle" data-toggle="collapse" data-parent="#accordion" href="#collapseTwo">
										 What is Included in Your Results Package
									 </a>
									 </h4>
								</div>
								<div id="collapseTwo" class="panel-collapse collapse">
									<div class="panel-body">
										As an individual who is taking <em>Connective Leadership Institute's Individual Achieving Styles Inventory (ASI) independently, without</em> the supervision of a Connective Leadership Institute (CLI) Group Leader/Certified Associate, you will, nonetheless, receive your <em>complete</em> Achieving Styles graph. Your results package also includes an <em>introductory, limited version, 6-page</em> feedback report.
									</div>
								</div>
							</div>
							<div class="panel panel-default">
								<div class="panel-heading">
									 <h4 class="panel-title" style="font-weight: 600;">
									 <a class="accordion-toggle" data-toggle="collapse" data-parent="#accordion" href="#collapseThree">
										 Extended Feedback
									 </a>
									 </h4>
								</div>
								<div id="collapseThree" class="panel-collapse collapse">
									<div class="panel-body">
										If you would prefer to receive your extended feedback (i.e., 23 pages) and work with a Leadership Coach trained in Connective Leadership/Achieving Styles, either to enhance your Achieving Styles Profile or to develop greater understanding of the Model and your results, please <a href="https://connectiveleadership.com/about-us/?subject=Extended%20Feedback&public" target="_blank">CLICK HERE</a>.
									</div>
								</div>
							</div>
							<!--
							<div class="panel panel-default">
								<div class="panel-heading">
									 <h4 class="panel-title" style="font-weight: 600;">
									 <a class="accordion-toggle" data-toggle="collapse" data-parent="#accordion" href="#collapseFour">
										 Becoming a Connective Leadership Institute Certified Associate
									 </a>
									 </h4>
								</div>
								<div id="collapseFour" class="panel-collapse collapse">
									<div class="panel-body">
										If you would like to learn more about becoming a Connective Leadership Institute (CLI) Certified Associate, who can use the Connective Leadership/Achieving Styles Model and the entire catalogue of seven CLI Achieving Styles Assessments in your own organization and/or with your own clients, please <a href="https://connectiveleadership.com/about-us/?subject=Become%20a%20Connective%20Leadership%20Institute%20Certified%20Associate&public" target="_blank">CLICK HERE</a>.
									</div>
								</div>
							</div>
							-->
						</div>

						<!--
						<p align="left" style="margin: 30px 0 10px;"><strong>Using CLI Assessments in Your Research</strong><br>If you would like to discuss using the Connective Leadership Model and any of the Achieving Styles Assessments in your research with a CLI staff member, please <a href="https://connectiveleadership.com/about-us/?subject=Using%20CLI%20assessments%20in%20your%20research" target="_blank">CLICK HERE</a>.</p>
						<h3 style="margin-top:0;"><strong>PRIVATE GROUP ASSESSMENT</strong></h3>
						<h4>Select a language:</h4>
							<div class="btn-group" data-toggle="buttons" id="responsive-buttons">
									<label class="btn btn-default active" style="text-align:left;" id="langUsa" onclick='changeLanguageUsa()'>
									<input type="radio" autocomplete="off" name="language" id="langUsa_radio" value="usa" <% response.Write(setUsa)%>><img src="../images/flags/english.png"> <%=languageLabel_01%>
									</label>
									<label class="btn btn-default" style="text-align:left;" id="langChinese" onclick='changeLanguageChinese()'>
									<input type="radio" autocomplete="off" name="language" id="langChinese_radio" value="chinese" <% response.Write(setChinese)%>><img src="../images/flags/chinese.png"> <%=languageLabel_02%>
									</label>
									<label class="btn btn-default center-block" style="text-align:left;" id="langDutch" onclick='changeLanguageDutch()'>
									<input type="radio" autocomplete="off" name="language" id="langDutch_radio" value="dutch" <% response.Write(setDutch)%>><img src="../images/flags/dutch.png"> <%=languageLabel_03%>
									</label>
									<label class="btn btn-default center-block" style="text-align:left;" id="langKorean" onclick='changeLanguageKorean()'>
									<input type="radio" autocomplete="off" name="language" id="langKorean_radio" value="korean" <% response.Write(setKorean)%>><img src="../images/flags/korean.png"> <%=languageLabel_04%>
									</label>
							</div>
						-->
						</div>
					</div>
					<!--
					</form>
					-->
					<div class="row top-buffer" style="display:none;">
						<div class="col-md-12" >
							<div class="center-block text-center">
							<%if Request.QueryString("dbug") = 11 or Request.Form("dbug") = 11 then%>
							<input type="hidden" name="dbug" value="<%=Request.QueryString("dbug")%>">
							<%
								end if
								
								if errorText = "" then 
									Response.Write("<h4>" & enterText & "</h4>")
									else' could not find that user / pass
										Response.Write("<h4>" & enterText & "</h4><div class='alert alert-danger' role='alert'>" & errorText & "</div>")
								end if
							%>

							<%
								if Request.QueryString("task") = "emailSent" then
									response.write("<div class='alert alert-success text-center' role='alert'>")
									response.write("<strong>Email Sent! Please check your email.")
									response.write("</div>")
								end if
							%>

							<%
								if Request.QueryString("task") = "assessmentLogOutGroupClosed" then
									response.write("<div class='alert alert-danger text-center' role='alert'>")
									response.write("<strong>This group is closed.</strong>")
									response.write("</div>")
								end if
							%>

							<%
								if groupOpen_AssessmentUnavailable = "true" then
									response.write("<div class='alert alert-danger text-center' role='alert'>")
									response.write("<strong>The Assessment you are trying to access has been disabled for this group.</strong><br>")
									response.write("Please contact your Group Leader,<br><strong>" & session("groupleader") & " &#60;"  & session("groupLeaderEmail") & "&#62;</strong>,<br>for assistance.")
									response.write("</div>")
								end if
							%>					

							</div>
						</div>			

					</div>
					<form method="post" action="login_inventory_2020.asp" id="passAccess" name="passAccess" onSubmit="return setSubmit()" class="form-horizontal" style="display:none;">
						<input type="hidden" name="check" value="true">
						<input type="hidden" name="passLevel" value="<%=passLevel%>">

							
					<div class="form-group">
							<label for="userName" class="col-md-3 control-label col-md-offset-1"><%=userText%></label>
							<div class="col-md-6">
							<input type="text" class="form-control" name="<%=userField%>" id="userName" placeholder="" value="<%=groupUsername%>" onChange="clearSubmit()" >
							</div>
					</div>

					<% if passLevel <> "forgotLogin" then %>
					<div class="form-group row">

						<% if passLevel <> "results" then %>
							<label for="passWord" class="col-sm-3 control-label col-md-offset-1 text-right"><%=passText%> <a class="popup-marker" href="#" data-toggle="popover" data-trigger="hover" data-html="true" data-placement="auto"><span class='glyphicon glyphicon-info-sign'></span></a></label>
						<% else %>
							<label for="passWord" class="col-sm-3 control-label col-md-offset-1 text-right"><%=passText%></label>
						<% end if %>

						<div class="col-md-6">
						<input type="text" class="form-control" name="accessCode" onChange="clearSubmit()" id="passWord" value="<%=accessCode%>">
						</div>
					</div>
					<% end if %>

					<%if passLevel = "forgotLogin" then %>
					<input type="hidden" name="emailPass" value="true">
					<% end if %>

					<div class="row">
						<div class="col-md-12 text-center">
						<fieldset class="form-group">
						<input type='submit' value='<%=loginButton%>' class="btn btn-primary" id="trSubBtn">
						<% if passLevel = "results" then %>
						<input type='button' value='Forgot login' class="btn btn-default" id="forLoginBtn">
						<% end if %>
						</fieldset>
						</div>
					</div>
					</form>
					<div class="text-center" style="display:none;">
					<p><small><a href="https://www.connectiveleadership.com/assessments/#faq" target="_blank"><%=login_05%></a></small></p>
					</div>
				</div>
				
				</div>
			
				<div class="col-md-4 text-center" style="margin-bottom: 20px;">
					<div class="well col-md-12" style="height: 100%;">
					<h3 style="margin-top:0;"><strong>INDIVIDUAL ASSESSMENT</strong></h3>
					<p style="margin-top: 20px;"><strong>To take the Connective Leadership Institute's <em>Achieving Styles Inventory (ASI)</em> as an Independent Individual<br>&nbsp;</strong></p>
					<a href="../paypal/" class="btn btn-primary"><strong>CLICK HERE NOW »</strong></a>
					</div>
				</div>
			</div>
		</div>
		</div>		
    </div> <!-- /container -->    
<!--#include virtual='/ssi/responsive/footer.asp'-->

<img src='../images/spacer.gif' width='10' height='200'>
<%
if autoLogin = 1 then
%>
<script type="text/javascript">
jQuery("#accordion .panel .panel-title").click(function(){ 
	jQuery('#accordion .panel .panel-collapse').removeClass('in');
	
});

window.onload = function(){
	$(".se-pre-con").fadeIn("fast");
	document.forms['passAccess'].submit()
}
</script>


<%	
end if			
%>
<script>
$( document ).ready(function() {
	if ('<%=setUsa%>' == "selected") {
		$('#langUsa').button('toggle');
		$("#langUsa_radio").prop( "checked", true );
	}
	if ('<%=setChinese%>' == "selected") {
		$('#langChinese').button('toggle');
		$("#langChinese_radio").prop( "checked", true );
	}
	if ('<%=setDutch%>' == "selected") {
		$('#langDutch').button('toggle');
		$("#langDutch_radio").prop( "checked", true );
	}
	if ('<%=setKorean%>' == "selected") {
		$('#langKorean').button('toggle');
		$("#langKorean_radio").prop( "checked", true );
	}
});

$( document ).ready(function() {
  if ($(window).width() < 408) {
    $('#responsive-buttons').removeClass('btn-group');
    $('#responsive-buttons').addClass('btn-group-vertical');
  } else {
    $('#responsive-buttons').addClass('btn-group');
    $('#responsive-buttons').removeClass('btn-group-vertical');
  }
});
	
$(window).resize(function() {
  if ($(window).width() < 408) {
    $('#responsive-buttons').removeClass('btn-group');
    $('#responsive-buttons').addClass('btn-group-vertical');
  } else {
    $('#responsive-buttons').addClass('btn-group');
    $('#responsive-buttons').removeClass('btn-group-vertical');
  }
});

$( document ).ready(function() {
		var ele=document.getElementById('trSubBtn');
		ele.removeAttribute("disabled","disabled");
});

</script>
<script>
function changeLanguageUsa() {
	$(".se-pre-con").fadeIn("fast");
	$("#langUsa_radio").prop( "checked", true );	
	$( "#languageForm1" ).submit();
}
function changeLanguageChinese() {
	$(".se-pre-con").fadeIn("fast");
	$("#langChinese_radio").prop( "checked", true );	
	$( "#languageForm1" ).submit();
}
function changeLanguageDutch() {
	$(".se-pre-con").fadeIn("fast");
	$("#langDutch_radio").prop( "checked", true );	
	$( "#languageForm1" ).submit();
}
function changeLanguageKorean() {
	$(".se-pre-con").fadeIn("fast");
	$("#langKorean_radio").prop( "checked", true );	
	$( "#languageForm1" ).submit();
}

	$('.popup-marker').clickover(
		{
			html:true,
			global_close: true,
			auto_close: 30000,
			animation: false,
		    content: function() {
			//changed from cli@ 02072020
        		var message = "If you need an access code, please contact CLI at <a href='mailto: tech@connectiveleadership.com?subject=Access Code to Take an Assessment'>tech@connectiveleadership.com</a>.";
             	return message;
        }
		}
	);

</script>

</body>
</html>
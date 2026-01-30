<%
	Response.Buffer = true
%>

<!--#include virtual='/ssi/dbconn.asp'-->
<!--#include virtual='/ssi/functions_formatting.asp'-->
<!--#include virtual='/ssi/functions_extras.asp'-->
<!--#include virtual='/ssi/functions_accounts.asp'-->

<%
'For Each item In Request.Form
'    Response.Write item & ": " & Request.Form(item) & "<BR />"
'Next

'response.end


	if not session("memberAccess") and not session("passAccess") then Response.Redirect("account_login.asp?task=logout")


'	+++++	Define page vars
	frameName = "group_request"

	emailTableWidth = 590 ' allow 5 px for each side frame
	emailColSpan = 2
	
	pageTitle = "New Group Open Confirmation"
	
	Set rsDB = Server.CreateObject("ADODB.RecordSet")

	accountNotes = checkNull(Request.Form("accountNotes"),250)

	ID = session("memberID") ' group leader account.ID

	orderTypeID = checkNull(Request.Form("orderTypeID"),"int")
	dateCollected = date()
	dateClosed = checkNull(Request.Form("dateClosed"),"date")
	dateClosedChk = checkNull(Request.Form("dateClosedChk"),"date")
	dateEnd = checkNull(Request.Form("dateEnd"),"date")
	
	resultsAccess = checkNull(Request.Form("resultsAccess"),"t/f")
	groupName = checkNull(Request.Form("groupName"),100)
	companyName = checkNull(Request.Form("companyName"),50)

	notes = checkNull(Request.Form("notes"),"memo")
	adminNotes = checkNull(Request.Form("adminNotes"),"memo")
	
	grpType = Request.Form("grpType") ' 360 group or not
	
	asiUsers = checkNull(Request.Form("asiUsers"),"int")
	oasiUsers = checkNull(Request.Form("oasiUsers"),"int")
	aspAsiUsers = checkNull(Request.Form("aspAsiUsers"),"int")
	aspOasiUsers = checkNull(Request.Form("aspOasiUsers"),"int")
	assetUsers = checkNull(Request.Form("assetUsers"),"int")
	assetTaskUsers = checkNull(Request.Form("assetTaskUsers"),"int")
	assetPosUsers = checkNull(Request.Form("assetPosUsers"),"int")
	asi360Users = checkNull(Request.Form("asi360Users"),"int")
	aspAsi360Users = checkNull(Request.Form("aspAsi360Users"),"int")
				
	fpfirstName = checkNull(Request.Form("fpfirstName"),50)
	fplastName = checkNull(Request.Form("fplastName"),50)
	fpage = checkNull(Request.Form("fpage"),"int")
	fpgender = checkNull(Request.Form("fpgender"),1)
	fpinfo = checkNull(Request.Form("fpinfo"),"memo")
				
	aspfpfirstName = checkNull(Request.Form("aspfpfirstName"),50)
	aspfplastName = checkNull(Request.Form("aspfplastName"),50)
	aspfpage = checkNull(Request.Form("aspfpage"),"int")
	aspfpgender = checkNull(Request.Form("aspfpgender"),1)
	aspfpinfo = checkNull(Request.Form("aspfpinfo"),"memo")

	grpType360Chkbx = checkNull(Request.Form("grpType360Chkbx"),"int")
	grpTypeAsp360Chkbx = checkNull(Request.Form("grpTypeAsp360Chkbx"),"int")

	fp360Users = checkNull(Request.Form("fp360Users"),"int")
	if isNull(fp360Users) or fp360Users = "" then fp360Users = 0 else fp360Users = cInt(fp360Users)
	aspFp360Users = checkNull(Request.Form("aspFp360Users"),"int")
	if isNull(aspFp360Users) or aspFp360Users = "" then aspFp360Users = 0 else aspFp360Users = cInt(aspFp360Users)

	if grpType = "grp360" then
		groupType = "360"
		groupTypeID = "2"
		if fp360Users > 0 then 
			asiUsers = 1 'there's always one asi with a 360
			asiAllowed = 1
			asi360Allowed = 1
		end if
		if aspFp360Users > 0 then
			aspAsiUsers = 1 'there's always one A-asi with an A-360
			aspAsiAllowed = 1
			aspAsi360Allowed = 1
		end if
	else
		groupType = ""
		groupTypeID = "1"

		if asiUsers > 0 then
			groupType = "ASI"
			asiAllowed = 1
		end if

		if oasiUsers > 0 then
			if groupType <> "" then groupType = groupType & ", "
			groupType = groupType & "OASI"
			oasiAllowed = 1
		end if

		if aspAsiUsers > 0 then
			if groupType <> "" then groupType = groupType & ", "
			groupType = groupType & "A-ASI"
			aspAsiAllowed = 1
		end if

		if aspOasiUsers > 0 then
			if groupType <> "" then groupType = groupType & ", "
			groupType = groupType & "A-OASI"
			aspOasiAllowed = 1
		end if

		if assetTaskUsers > 0 then
			if groupType <> "" then groupType = groupType & ", "
			groupType = groupType & "Asset-T"
			assetTaskAllowed = 1
		end if

		if assetPosUsers > 0 then
			if groupType <> "" then groupType = groupType & ", "
			groupType = groupType & "Asset-P"
			assetPosAllowed = 1
		end if
	end if
	
	if isNull(fpage) then fpage = 0 else fpage = cInt(fpage)
	
	if isNull(aspfpage) then aspfpage = 0 else aspfpage = cInt(aspfpage)
	
'	starterKit = checkNull(Request.Form("starterKit"),"t/f")
	
	'dateStart = checkNull(Request.Form("dateStart"),"date")
	dateStart = date()
	dateEnd = checkNull(Request.Form("dateEnd"),"date")
	
	if isNull(asiUsers) then asiUsers = 0 else asiUsers = cInt(asiUsers)
	if isNull(oasiUsers) then oasiUsers = 0 else oasiUsers = cInt(oasiUsers)
	if isNull(aspAsiUsers) then aspAsiUsers = 0 else aspAsiUsers = cInt(aspAsiUsers)
	if isNull(aspOasiUsers) then aspOasiUsers = 0 else aspOasiUsers = cInt(aspOasiUsers)
	if isNull(assetTaskUsers) then assetTaskUsers = 0 else assetTaskUsers = cInt(assetTaskUsers) 
	if isNull(assetPosUsers) then assetPosUsers = 0 else assetPosUsers = cInt(assetPosUsers) 
	if isNull(fp360Users) then fp360Users = 0 else fp360Users = cInt(fp360Users) 
	if isNull(aspFp360Users) then aspFp360Users = 0 else aspFp360Users = cInt(aspFp360Users) 
	if isNull(haloEffect) then haloEffect = ""
	if haloEffect <> "n" and haloEffect <> "y" then haloEffect = ""
	if isNull(haloEffectAsi) then haloEffectAsi = ""
	if haloEffectAsi <> "n" and haloEffectAsi <> "y" then haloEffectAsi = ""
		
	asiAllowedHtml = "Yes"
	if asiUsers = 0 then asiAllowedHtml = "No"
	aspAsiAllowedHtml = "Yes"
	if aspAsiUsers = 0 then aspAsiAllowedHtml = "No"
	oasiAllowedHtml = "Yes"
	if oasiUsers = 0 then oasiAllowedHtml = "No"
	aspOasiAllowedHtml = "Yes"
	if aspOasiUsers = 0 then oasiAllowedHtml = "No"
	assetTaskAllowedHtml = "Yes"
	if assetTaskUsers = 0 then assetTaskAllowedHtml = "No"
	assetPosAllowedHtml = "Yes"
	if assetPosUsers = 0 then assetPosAllowedHtml = "No"
	resultsAccessHtml = "Yes"
	if not resultsAccess then resultsAccessHtml = "No"
		
	orderTypeID = orderTypeID ' orderTypeID used in groupInfo table
	
'	++++++++++++++++++++  start form validaton  +++++++++++++++++++++++++++
	eCode = 0
	
	if grpType = "grp360" then
	end if
	
	if isNull(dateEnd) then
		eCode = 21
	else
		if isNull(dateStart) then
			eCode = 19
		else
			if cDate(dateEnd) <= cDate(dateStart) then eCode = 22
		end if
	end if
	
	if isNull(dateStart) then
		eCode = 19
	else
		if cDate(dateStart) < date() then eCode = 20
	end if
	
	'if asiUsers = 0 and oasiUsers = 0 and assetUsers = 0 then eCode = 16
	if grpType="grpASI" then
		if asiUsers > 0 and oasiUsers > 0 then haloEffect="y" else haloEffect="n"
		if asiUsers > 0 and aspAsiUsers > 0 then haloEffectAsi="y" else haloEffectAsi="n"
'		if haloEffect="" and asiUsers > 0 and oasiUsers > 0 then eCode=77
'		if haloEffect="y" and (asiUsers < 1 or oasiUsers < 1) then eCode=78
'		if oasiUsers > asiUsers then eCode = 18
		if asiUsers = 0 and oasiUsers = 0 and assetTaskUsers = 0 and assetPosUsers = 0 and aspAsiUsers = 0 and aspOasiUsers = 0 then eCode = 16
	else 'grp360
		if len(fpinfo) > 250 then
			eCode = 32 ' text too long
			eCodeFpInfo = len(fpinfo)
		end if
		if len(aspfpinfo) > 250 then
			eCode = 71 ' text too long
			eCodeAspFpInfo = len(aspfpinfo)
		end if
		if fp360Users > 0 and isNull(fpgender) then eCode = 29
		if aspFp360Users > 0 and isNull(aspfpgender) then eCode = 70
		'if fp360Users > 0 and fpage < 18 then eCode = 31
		'if aspFp360Users > 0 and aspfpage < 18 then eCode = 68
		'if fp360Users > 0 and isNull(fpage) then eCode = 28
		'if aspFp360Users > 0 and isNull(aspfpage) then eCode = 69
		if fp360Users > 0 and isNull(fplastName) then eCode = 27
		if aspFp360Users > 0 and isNull(aspfplastName) then eCode = 67
		if fp360Users > 0 and isNull(fpfirstName) then eCode = 26
		if aspFp360Users > 0 and isNull(aspfpfirstName) then eCode = 66
		if fp360Users < 1 and aspFp360Users < 1 then eCode = 30
		'if aspFp360Users < 1 then eCode = 72
		if isNull(fp360Users) and isNull(aspFp360Users) then eCode = 25
		'if isNull(aspFp360Users) then eCode = 73
	end if
	
	if isNull(orderTypeID) then eCode = 17
	
	if len(accountNotes) > 250 then
		eCode = 8 ' text too long
		eCodeInfo = len(accountNotes)
	end if

	if isNull(grpType) then eCode=24
	
'	if isNull(howLearnedAbout) then eCode = 15

	if notValid(groupName,10) then eCode = 23

'	++++++++++++++++++++  end validaton  ++++++++++++++++++++++++++++++++++


'	+++++	Prepare to save info
	if eCode = 0 then ' no errors
		countInstruments = asiUsers + oasiUsers + assetTaskUsers + assetPosUsers + fp360Users + aspFp360Users + aspAsiUsers + aspOasiUsers
'		Look for Double instruments (ASI's and OASI's) and isolate if needed
		tripleUsers = 0 ' default
		doubleUsers = 0 ' default

		countUsers = asiUsers + oasiUsers + aspAsiUsers + aspOasiUsers + fp360Users + aspFp360Users

		dim aUsers, oUsers, aaUsers, aoUsers, tUsers
		aUsers=asiUsers: oUsers=oasiUsers: aaUsers=aspAsiUsers: aoUsers=aspOasiUsers: tUsers=(tripleUsers*3)+(doubleUsers*2)
		if tUsers > 0 then
			if aUsers > tUsers then
				aUsers = aUsers - tUsers
				tUsers=0
			else
				tUsers = tUsers - aUsers
				aUsers = 0
			end if
			if oUsers > tUsers then
				oUsers = oUsers - tUsers
				tUsers=0
			else
				tUsers = tUsers - oUsers
				oUsers = 0
			end if
			if aaUsers > tUsers then
				aaUsers = aaUsers - tUsers
				tUsers=0
			else
				tUsers = tUsers - aaUsers
				aaUsers = 0
			end if
			if aoUsers > tUsers then
				aoUsers = aoUsers - tUsers
				tUsers=0
			else
				tUsers = tUsers - aoUsers
				aoUsers = 0
			end if
		end if
		countUsers = asiUsers + oasiUsers + assetTaskUsers + assetPosUsers + fp360Users + aspFp360Users + aspAsiUsers + aspOasiUsers
		
'		+++++++++++++++++++  generate groupCode, usernames and passwords for assessments  ++++++++++++++++

		' get highest group code and increase by 1
		SQL = "SELECT MAX(info.groupCode) AS highGroup FROM log.info WHERE (groupCode < 9000 OR groupCode > 9999)"
		rsDB.Open SQL,logConn,0,1 ' find next available code to suggest
		if not rsDB.BOF and not rsDB.EOF then groupCode = rsDB("highGroup") + 1
		rsDB.close


		'asi / oasi
		if not asi360Allowed and not aspAsi360Allowed and (asiAllowed or oasiAllowed) then
			userName = groupCode & "g"
			password = checkNull(lCase(generateRandomString(10,15)),15)
		end if


		'aspAsi / asiOasi
		if not aspAsi360Allowed and not asi360Allowed and (aspAsiAllowed or aspOasiAllowed) then
			aspasiuserName = groupCode & "asp"
			aspasipassword = checkNull(lCase(generateRandomString(10,15)),15)
		end if


		'assetTask
		if assetTaskAllowed then
			assetTaskUsername = groupCode & "task"
			assetTaskPassword = checkNull(lCase(generateRandomString(10,15)),15)
		end if


		'assetPos
		if assetPosAllowed then	
			assetPosUsername = groupCode & "pos"
			assetPosPassword = checkNull(lCase(generateRandomString(10,15)),15)
		end if


		'360
		if asi360Allowed then
			fpUserName = groupCode & "focal" ' asi Focal person username		
			fpPassword = checkNull(lCase(generateRandomString(10,15)),15) ' asi Focal person pw	
			userName = groupCode & "eval" ' asi evaluator username
			password = checkNull(lCase(generateRandomString(10,15)),15) ' asi evaluator pw

		end if


		'asp360
		if aspAsi360Allowed then		
			asiAsp360fpUserName = groupCode & "aspfocal" 'asp asi Focal person username
			asiAsp360fpPassword = checkNull(lCase(generateRandomString(10,15)),15) 'asp asi Focal person pw
			asiAsp360userName = groupCode & "aspeval" ' asp evaluator username
			asiAsp360password = checkNull(lCase(generateRandomString(10,15)),15) ' asp evaluator pw
		end if
'		+++++++++++++++++++  END generate usernames and passwords for assessments  ++++++++++++++++

''			response.end



'		+++++++++++++++++++  Begin add new record  ++++++++++++++++

		' create new record in log.info
		rsDB.CursorLocation = 3
		rsDB.Open "log.info", logConn, 1 ,3 ' create a new account record
		rsDB.AddNew
		rsDB("dateAdded") = date()
		rsDB("groupCode") = groupCode ' groupCodes cannot be edited
		rsDB("adminWhoOpened") = 48 ' Group Leader account in Admin Area
		rsDB.Update
		logID = rsDB("logID")
		rsDB.Close
		
		' create new record in log.infoinfo with matching logID
		rsDB.CursorLocation = 3
		rsDB.Open "log.infoInfo", logConn, 1, 3 ' create a new infoInfo record
		rsDB.Addnew
		rsDB("logID") = cInt(logID)
		rsDB.Update
		rsDB.Close

'		Save group data to database
		rsDB.Open "SELECT info.* FROM log.info WHERE info.logID = " & logID, logConn, 1, 3
		if not rsDB.BOF and not rsDB.EOF then
			rsDB("dateUpdated") = date()
			rsDB("activeRecord") = 1
			rsDB("userPrivacy") = 0
			
			rsDB("ID") = ID ' group leader ID can be updated
			rsDB("groupTypeID") = groupTypeID
			rsDB("orderTypeID") = orderTypeID
			rsDB("dateCollected") = dateCollected
			rsDB("dateClosed") = dateClosed
			rsDB("dateEnd") = dateEnd
			rsDB("groupName") = groupName
			rsDB("fpUserName") = fpUserName
			rsDB("fpPassword") = fpPassword
			rsDB("userName") = userName
			rsDB("password") = password
			rsDB("aspasiuserName") = aspasiuserName
			rsDB("aspasipassword") = aspasipassword
			rsDB("assetTaskUserName") = assetTaskUsername
			rsDB("assetTaskPassword") = assetTaskPassword
			rsDB("assetPosUserName") = assetPosUsername
			rsDB("assetPosPassword") = assetPosPassword
			rsDB("asiAsp360fpUserName") = asiAsp360fpUserName
			rsDB("asiAsp360fpPassword") = asiAsp360fpPassword
			rsDB("asiAsp360userName") = asiAsp360userName
			rsDB("asiAsp360password") = asiAsp360password

				
			rsDB("asiAllowed") = BoolToInt(asiAllowed)
			rsDB("oasiAllowed") = BoolToInt(oasiAllowed)
			rsDB("assetAllowed") = BoolToInt(assetAllowed)
			rsDB("assetTaskAllowed") = BoolToInt(assetTaskAllowed)
			rsDB("assetPosAllowed") = BoolToInt(assetPosAllowed)
			rsDB("aspAsiAllowed") = BoolToInt(aspAsiAllowed)
			rsDB("aspOasiAllowed") = BoolToInt(aspOasiAllowed)
			rsDB("resultsAccess") = BoolToInt(resultsAccess)
			rsDB("asi360Allowed") = BoolToInt(asi360Allowed)
			rsDB("aspAsi360Allowed") = BoolToInt(aspAsi360Allowed)   			

		
			rsDB("asi360FName") = fpfirstName
			rsDB("asi360LName") = fplastName
			'rsDB("asi360Age") = fpage
			rsDB("asi360Gender") = fpgender

			
			rsDB("asiAsp360FName") = aspfpfirstName
			rsDB("asiAsp360LName") = aspfplastName
			'rsDB("asiAsp360Age") = aspfpage
			rsDB("asiAsp360Gender") = aspfpgender
			rsDB.Update

		End if
		rsDB.Close

		rsDB.Open "SELECT infoInfo.* FROM log.infoInfo WHERE infoInfo.logID = " & logID, logConn, 1, 3
		if not rsDB.BOF and not rsDB.EOF then		
			sSect3="n"
			if skipSect3="y" or skipSect3="n" then
				sSect3=skipSect3
			else
				if skipSect3 then sSect3="y"
				if not skipSect3 then sSect3="n"
			end if
			skipSect3=sSect3
		

            if IsNull(asiUsers) or not IsNumeric(asiUsers) then asiUsers = 0
			if IsNull(oasiUsers) or not IsNumeric(oasiUsers) then oasiUsers = 0
			if IsNull(aspAsiUsers) or not IsNumeric(aspAsiUsers) then aspAsiUsers = 0
			if IsNull(aspOasiUsers) or not IsNumeric(aspOasiUsers) then aspOasiUsers = 0
			if IsNull(asi360Users) or not IsNumeric(asi360Users) then asi360Users = 0
			if IsNull(aspAsi360Users) or not IsNumeric(aspAsi360Users) then aspAsi360Users = 0
			if IsNull(assetUsers) or not IsNumeric(assetUsers) then assetUsers = 0
			if IsNull(assetTaskUsers) or not IsNumeric(assetTaskUsers) then assetTaskUsers = 0
			if IsNull(assetPosUsers) or not IsNumeric(assetPosUsers) then assetPosUsers = 0


			rsDB("formUsed") = formUsed
			rsDB("coverSheet") = BoolToInt(coverSheet)
			rsDB("extraDemog") = BoolToInt(extraDemog)
			rsDB("codeSheet") = BoolToInt(codeSheet)
			rsDB("printoutFile") = BoolToInt(printoutFile)

			rsDB("companyName") = companyName
			rsDB("notes") = notes
			rsDB("adminNotes") = adminNotes

			rsDB("asiUsers") = asiUsers
			rsDB("oasiUsers") = oasiUsers
			rsDB("aspAsiUsers") = aspAsiUsers
			rsDB("aspOasiUsers") = aspOasiUsers
			rsDB("assetUsers") = assetUsers
			rsDB("assetTaskUsers") = assetTaskUsers
			rsDB("assetPosUsers") = assetPosUsers
			rsDB("asi360Users") = fp360Users
			rsDB("aspAsi360Users") = aspfp360Users
			rsDB("aspfpinfo") = aspfpinfo
			rsDB("fpinfo") = fpinfo
			rsDB("haloEffect") = "y"
			rsDB("haloEffectAsi") = "y"
			rsDB("skipSect3") = "n"

			rsDB.Update
			deletedGroup=dateClosed
		end if
		rsDB.Close

''		response.end
'		+++++++++++++++++++  End add new record  ++++++++++++++++



'		+++++++++++++++++++++++++++++++++++++++++++++++++++++++
'		+++++	Create email body from form contents for site manager
	'	autoEmailTitle = "<b>" & Application("companyName") & "&nbsp;" & pageTitle & "</b><br>(Administrative copy)<br>&nbsp;"
		autoEmailTitle = "<b>" & pageTitle & "</b><br>(Administrative copy)<br>&nbsp;"
		autoEmailTitleHtml =					  "<tr class='fontMed'>" & chr(10)
		autoEmailTitleHtml = autoEmailTitleHtml & "  <td colspan='" & emailColSpan & "'>" & autoEmailTitle & "</td>" & chr(10)
		autoEmailTitleHtml = autoEmailTitleHtml & "</tr>" & chr(10)
		
		autoEmailDateHtml = "<tr><td colspan='" & emailColSpan & "'>A new " & Application("companyInitials") & " group has been opened through the Resource Center by " & session("memberName") & ", Certified Associate, on " & date() & ".</td></tr>"
		autoEmailDateHtml = autoEmailDateHtml & getBlockDivHtml(emailTableWidth,emailColSpan)

		a1 = "<tr><td align='left' width='180'>&nbsp;CA name:&nbsp;</td><td width='" & emailTableWidth-180 & "'>" & session("memberName") & "</td></tr>"
		'a2 = "<tr><td align='left'>&nbsp;Last name:&nbsp;</td><td>" & lastName & "</td></tr>"
		a3 = "<tr><td align='left'>&nbsp;Group name:&nbsp;</td><td>" & groupName & "</td></tr>"
		a3 = "<tr><td align='left'>&nbsp;Group code:&nbsp;</td><td>" & groupCode & "</td></tr>"
		a3 = a3 & "<tr><td align='left'>&nbsp;Group type:&nbsp;</td><td>" & groupType & "</td></tr>"
		a4 = "<tr><td align='left'>&nbsp;Company name:&nbsp;</td><td>" & companyName & "</td></tr>"
		a5 = "<tr><td align='left'>&nbsp;Type of Research:&nbsp;</td><td>" & prices(0,orderTypeID) & "</td></tr>"
		a6 = "<tr><td align='left'>&nbsp;Phone number:&nbsp;</td><td>" & session("memberPhone") & "</td></tr>"
		a7 = "<tr><td align='left'>&nbsp;Email address:&nbsp;</td><td><a href='mailto:" & session("memberEmail") & "' class='linkMed'>" & session("memberEmail") & "</a></td></tr>"
		'a8 = "<tr><td align='left'>&nbsp;How learned About:&nbsp;</td><td>" & showLearnedAbout( "getOption" , howLearnedAbout ) & "</td></tr>"'ssi/product_functions.asp
		a9 = "<tr><td align='left' valign='top'>&nbsp;Comments:&nbsp;</td><td valign='top'>" & accountNotes & "</td></tr>"
		'aHtml = a1 & a2 & a3 & a4 & a5 & a6 & a7 & a8 & a9 & getBlockCrLfHtml(emailColSpan)
		aHtml = a1 & a3 & a4 & a5 & a6 & a7 & a8 & a9 & getBlockCrLfHtml(emailColSpan)
		
		'b1 = "<tr><td align='left'>&nbsp;Address:&nbsp;</td><td>" & billAdd & "</td></tr>"
		'b2 = "<tr><td align='left'>&nbsp;Address 2:&nbsp;</td><td>" & billAdd2 & "</td></tr>"
		'b3 = "<tr><td align='left'>&nbsp;City:&nbsp;</td><td>" & billCity & "</td></tr>"
		'b4 = "<tr><td align='left'>&nbsp;State:&nbsp;</td><td>" & billState & "</td></tr>"
		'b5 = "<tr><td align='left'>&nbsp;Zip code:&nbsp;</td><td>" & billZip & "</td></tr>"
		'b6 = "<tr><td align='left'>&nbsp;Country:&nbsp;</td><td>" & getCountryName(billCountry) & "</td></tr>" ' functions_extras
		'bHtml = b1 & b2 & b3 & b4 & b5 & b6 & getBlockCrLfHtml(emailColSpan)

		c3=""
		c4=""
		c4a=""
		c4b=""
		c5=""
		c5a=""
		c5b=""
		c6=""
		c6b=""
		c1 = "<tr><td colspan='" & emailColSpan & "'><b>Group Summary</b></td></tr>"
		c10 = "<tr><td colspan='" & emailColSpan & "'>&nbsp;This group was opened " & weekdayname(weekday(dateStart)) & ", " & dateStart & " and closed " & weekdayname(weekday(dateEnd)) & ", " & dateEnd & ".</td></tr>"
		if grpType="grpASI" then
'	++++++	1=ASI rate, 2=OASI rate, 3=ASSET rate, 4=Double rate, 5=kit cost, 6=ASI 360, 7=A-ASI, 8=A-OASI, 9=A-ASI 360, 10=Triple ASI/OASI, 11=Double ASI 360
			c2 = "<tr><td colspan='" & emailColSpan & "'>&nbsp;<br>&nbsp;Pricing for this request will be at the " & prices(0,orderTypeID) & " rate.<br>&nbsp;</td></tr>"
			if aUsers > 0 then c3 = "<tr><td align='left' width='180'>&nbsp;ASI participants:&nbsp;</td><td>" & aUsers & " @ " & currencyTest(prices(1,orderTypeID)) & " per subject = " & currencyTest(aUsers * prices(1,orderTypeID)) & "</td></tr>"
			if oUsers > 0 then c4 = "<tr><td align='left'>&nbsp;OASI participants:&nbsp;</td><td>" & oUsers & " @ " & currencyTest(prices(2,orderTypeID)) & " per subject = " & currencyTest(oUsers * prices(2,orderTypeID)) & "</td></tr>"
			if aaUsers > 0 then c4a = "<tr><td align='left' width='180'>&nbsp;A-ASI participants:&nbsp;</td><td>" & aaUsers & " @ " & currencyTest(prices(7,orderTypeID)) & " per subject = " & currencyTest(aaUsers * prices(7,orderTypeID)) & "</td></tr>"
			if aoUsers > 0 then c4b = "<tr><td align='left'>&nbsp;A-OASI participants:&nbsp;</td><td>" & aoUsers & " @ " & currencyTest(prices(8,orderTypeID)) & " per subject = " & currencyTest(aoUsers * prices(8,orderTypeID)) & "</td></tr>"
			if doubleUsers > 0 then c5 = "<tr><td align='left'>&nbsp;Doubles (ASI&OASI):&nbsp;</td><td>" & doubleUsers  & " @ " & currencyTest(prices(4,orderTypeID)) & " per subject = " & currencyTest(doubleUsers * prices(4,orderTypeID)) & "</td></tr>"
			if tripleUsers > 0 then c5a = "<tr><td align='left'>&nbsp;Triples (ASI&OASI):&nbsp;</td><td>" & tripleUsers  & " @ " & currencyTest(prices(10,orderTypeID)) & " per subject = " & currencyTest(tripleUsers * prices(10,orderTypeID)) & "</td></tr>"
'			if assetUsers > 0 then c6 = "<tr><td align='left'>&nbsp;ASSET participants:&nbsp;</td><td>" & assetUsers & " @ " & currencyTest(prices(3,orderTypeID)) & " per subject = " & currencyTest(assetUsers * prices(3,orderTypeID)) & "</td></tr>"
			c6=""
			if assetTaskUsers > 0 then c6 = "<tr><td align='left'>&nbsp;Asset-T participants:&nbsp;</td><td>" & assetTaskUsers & " @ " & currencyTest(prices(3,orderTypeID)) & " per subject = " & currencyTest(assetTaskUsers * prices(3,orderTypeID)) & "</td></tr>"
			c6b=""
			if assetPosUsers > 0 then c6b = "<tr><td align='left'>&nbsp;Asset-P participants:&nbsp;</td><td>" & assetPosUsers & " @ " & currencyTest(prices(3,orderTypeID)) & " per subject = " & currencyTest(assetPosUsers * prices(3,orderTypeID)) & "</td></tr>"
			c7 = "<tr><td align='left'>&nbsp;Total participants:&nbsp;</td><td>" & countUsers & " using " & countInstruments & " Instruments = " & currencyTest(totalInstruments) & "</td></tr>"
			c8 = "<tr><td align='left'>&nbsp;Online results:&nbsp;</td><td>" & resultsAccessHtml & "</td></tr>"
		elseif grpType="grp360" then
'	++++++	1=ASI rate, 2=OASI rate, 3=ASSET rate, 4=Double rate, 5=kit cost, 6=ASI 360, 7=A-ASI, 8=A-OASI, 9=A-ASI 360, 10=Triple ASI/OASI, 11=Double ASI 360
			c2 = "<tr><td colspan='" & emailColSpan & "'>&nbsp;<br>&nbsp;Pricing for this request will be at the " & prices(0,orderTypeID) & " rate.<br>&nbsp;</td></tr>"
			if fp360Users > 0 then c3 = "<tr><td align='left' width='180'>&nbsp;360 participants:&nbsp;</td><td>" & fp360Users & " @ " & currencyTest(prices(6,orderTypeID)) & " per subject = " & currencyTest(fp360Users * prices(6,orderTypeID)) & "</td></tr>"
			if aUsers > 0 then c4 = "<tr><td align='left' width='180'>&nbsp;ASI participants:&nbsp;</td><td>" & aUsers & " @ " & currencyTest(prices(1,orderTypeID)) & " per subject = " & currencyTest(aUsers * prices(1,orderTypeID)) & "</td></tr>"
			if aspFp360Users > 0 then c5 = "<tr><td align='left' width='180'>&nbsp;A-360 participants:&nbsp;</td><td>" & aspFp360Users & " @ " & currencyTest(prices(9,orderTypeID)) & " per subject = " & currencyTest(aspFp360Users * prices(9,orderTypeID)) & "</td></tr>"
			if aaUsers > 0 then c5a = "<tr><td align='left' width='180'>&nbsp;A-ASI participants:&nbsp;</td><td>" & aaUsers & " @ " & currencyTest(prices(7,orderTypeID)) & " per subject = " & currencyTest(aaUsers * prices(7,orderTypeID)) & "</td></tr>"
			c7 = "<tr><td align='left'>&nbsp;Total participants:&nbsp;</td><td>" & countUsers & " using " & countInstruments & " Instruments = " & currencyTest(totalInstruments) & "</td></tr>"
			c8 = "<tr><td align='left'>&nbsp;Online results:&nbsp;</td><td>" & resultsAccessHtml & "</td></tr>"
		end if
'		if starterKit then c9 = "<tr><td>&nbsp;Starter Kit requested:&nbsp;</td><td>" & currencyTest(prices(5,orderTypeID)) & "</td></tr>"
		c11="": c12=""
'		c11 = "<tr><td>&nbsp;Suggested username:&nbsp;</td><td>" & preferredUsername & "</td></tr>"
'		c12 = "<tr><td>&nbsp;Suggested password:&nbsp;</td><td>" & preferredPassword & "</td></tr>"
		c13="": c14=""
		c15="": c16=""
		c17="": c18=""

		cHtml = c1 & c10 & c2 & c3 & c4 & c4a & c4b & c5 & c5a & c6 & c6b & c7 & c8 & c9 & c11 & c12 & c13 & c14 & c15 & c16 & c17 & c18 & getBlockCrLfHtml(emailColSpan)

'		+++++	Assemble page to email to the site manager
		autoEmailSubject = Application("companyInitials") & " " & pageTitle & " (Administrative copy)"
		autoEmailMessage  = getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & autoEmailTitleHtml & autoEmailDateHtml & aHtml & bHtml & cHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()
'		autoEmailMessage  = getBlockHtmlHead() & addFrame(getBlockHtmlOpenTable(emailTableWidth,"fontMed") & autoEmailTitleHtml & autoEmailDateHtml & aHtml & bHtml & cHtml & getBlockHtmlCloseTable(),emailTableWidth,"#ffffff",true) & getBlockHtmlFooter()
	'	Response.Write ( autoEmailMessage )

'		+++++	Email copy to the site manager
		call sendEmail(Application("mainEmail"),makeValidEmail(email),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
'		+++++	Email copy to the site admin
'		call sendEmail(application("adminEmail"),makeValidEmail(email),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting

'		+++++	Create email body for user confirmation email
	'	userEmailTitle = "<b>" & Application("companyName") & "&nbsp;" & pageTitle & ".</b>"
		userEmailTitle = "<b>" & pageTitle & "</b>"
		userEmailTitleHtml =					  "<tr class='fontMed'>" & chr(10)
		userEmailTitleHtml = userEmailTitleHtml & "  <td colspan='" & emailColSpan & "'>" & userEmailTitle & "<br>&nbsp;</td>" & chr(10)
		userEmailTitleHtml = userEmailTitleHtml & "</tr>" & chr(10)
'		userEmailTitleHtml = userEmailTitleHtml & getBlockDivHtml(emailTableWidth,emailColSpan)

		userConfirmText = firstName & " " & lastName & ",<br>&nbsp;<br>Your group request submission has been received and will be reviewed by the Institute. We will contact you via email to confirm the group has been approved.  Further instructions and log-in information for your participants will also be sent at that time."
		userConfirmText = userConfirmText & "<br>&nbsp;<br>"
	
		userConfirmText2 = "Thank you,<br><b>CLI Group Development</b><br>&nbsp;<br>"
'		userConfirmText2 = userConfirmText2 & "If you have any questions please feel free to contact us.<br>&nbsp;<br>"
		userConfirmText2 = userConfirmText2
		
		userConfirmText = "<tr><td colspan='" & emailColSpan & "'>" & userConfirmText & "</td></tr>" & chr(10)
		userConfirmText2 = "<tr><td colspan='" & emailColSpan & "'>" & userConfirmText2 & "</td></tr>" & chr(10)
		addressBlockText = "<tr><td colspan='" & emailColSpan & "'><table width='100%' border='0' cellspacing='0' cellpadding='0'>" & getAddressBlock() & "</table></td></tr>" & chr(10)
		
	'	userConfirmText = userConfirmText & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & cHtml & getBlockHtmlCloseTable()
		userConfirmText = userConfirmText & cHtml & userConfirmText2 & addressBlockText
	'	Response.Write ( userConfirmText )
		
		userConfirmTextHtml = userConfirmText' & getBlockDivHtml(emailTableWidth,emailColSpan)
'		Response.Write ( getBlockHtmlOpenTable(emailTableWidth,"fontMed") & userEmailTitleHtml & userConfirmTextHtml & getBlockHtmlCloseTable() )
'		Response.flush
	
'		+++++	Assemble page to email
		userEmailSubject = Application("companyInitials") & " " & pageTitle
'		userEmailMessage = getBlockHtmlHead() & addFrame(getBlockHtmlOpenTable(emailTableWidth,"fontMed") & userEmailTitleHtml & userConfirmTextHtml & getBlockHtmlCloseTable(),emailTableWidth,"#ffffff",true) & getBlockHtmlFooter()
		userEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & userEmailTitleHtml & userConfirmTextHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()

'		+++++	Send user confirmation email
'		call sendEmail(email,Application("mainEmail"),userEmailSubject,userEmailMessage,0) ' ssi/functions_formatting
		call sendEmail(email,Application("companyName")&"<"&Application("mainEmail")&">",userEmailSubject,userEmailMessage,0) ' ssi/functions_formatting
'		+++++	Email copy to the site admin
'		call sendEmail(application("adminEmail"),makeValidEmail(email),userEmailSubject,userEmailMessage,0) ' ssi/functions_formatting

'		Order save code moved to group_request_order_save_code.asp
	
		set rsDB = Nothing

		session("getRCGroupList") = getRCGroupList(session("memberID")) 'update group list drwopdown in nav bar
		Response.Redirect("reports_group_summary4.asp?gc=" & groupCode & "&msgCode=0")' successful
'		if newRecord then Response.Redirect( frameName & ".asp?msgCode=3&search=hold")' new record added
'		Response.Redirect( frameName & ".asp?msgCode=2&search=hold")' record updated


		
		else ' form validation error -- create form to pass info back to _edit.asp page
			Response.Write("<html><head></head><body onLoad='document.validateForm.submit();' background='../images/background.gif'>" & chr(10))
			Response.Write("<form method='post' action='" & frameName & ".asp?ID=" & ID & "&eCode=" & eCode & "' id='validateForm' name='validateForm'>" & chr(10))
			Response.Write("<form method='post' action='" & frameName & ".asp?ID=" & ID & "&eCode=" & eCode & "' id='validateForm' name='validateForm'>" & chr(10))
			Response.Write("<input type='hidden' name='dateAdded' value=""" & dateAdded & """>" & chr(10))
			Response.Write("<input type='hidden' name='acceptOffers' value=""" & acceptOffers & """>" & chr(10))
			Response.Write("<input type='hidden' name='groupName' value=""" & groupName & """>" & chr(10))
			Response.Write("<input type='hidden' name='groupType' value=""" & groupType & """>" & chr(10))
			Response.Write("<input type='hidden' name='companyName' value=""" & companyName & """>" & chr(10))
			Response.Write("<input type='hidden' name='firstName' value=""" & firstName & """>" & chr(10))
			Response.Write("<input type='hidden' name='lastName' value=""" & lastName & """>" & chr(10))
			Response.Write("<input type='hidden' name='email' value=""" & email & """>" & chr(10))
			Response.Write("<input type='hidden' name='phoneNum' value=""" & phoneNum & """>" & chr(10))
			Response.Write("<input type='hidden' name='howLearnedAbout' value=""" & howLearnedAbout & """>" & chr(10))
			Response.Write("<input type='hidden' name='accountNotes' value=""" & accountNotes & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='billAdd' value=""" & billAdd & """>" & chr(10))
			Response.Write("<input type='hidden' name='billAdd2' value=""" & billAdd2 & """>" & chr(10))
			Response.Write("<input type='hidden' name='billCity' value=""" & billCity & """>" & chr(10))
			Response.Write("<input type='hidden' name='billState' value=""" & billState & """>" & chr(10))
			Response.Write("<input type='hidden' name='billZip' value=""" & billZip & """>" & chr(10))
			Response.Write("<input type='hidden' name='billCountry' value=""" & billCountry & """>" & chr(10))
	
			Response.Write("<input type='hidden' name='orderTypeID' value=""" & orderTypeID & """>" & chr(10))
'			Response.Write("<input type='hidden' name='preferredUsername' value=""" & preferredUsername & """>" & chr(10))
'			Response.Write("<input type='hidden' name='preferredPassword' value=""" & preferredPassword & """>" & chr(10))
'			Response.Write("<input type='hidden' name='suggestedUsername' value=""" & preferredUsername & """>" & chr(10))
'			Response.Write("<input type='hidden' name='suggestedPassword' value=""" & preferredPassword & """>" & chr(10))
'			Response.Write("<input type='hidden' name='evaluatorUsername' value=""" & preferredUsername & """>" & chr(10))
'			Response.Write("<input type='hidden' name='evaluatorPassword' value=""" & preferredPassword & """>" & chr(10))
'			Response.Write("<input type='hidden' name='assetUsername' value=""" & assetUsername & """>" & chr(10))
'			Response.Write("<input type='hidden' name='assetPassword' value=""" & assetPassword & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='grpType' value=""" & grpType & """>" & chr(10))
			Response.Write("<input type='hidden' name='asiUsers' value=""" & asiUsers & """>" & chr(10))
			Response.Write("<input type='hidden' name='oasiUsers' value=""" & oasiUsers & """>" & chr(10))
			Response.Write("<input type='hidden' name='aspAsiUsers' value=""" & aspAsiUsers & """>" & chr(10))
			Response.Write("<input type='hidden' name='aspOasiUsers' value=""" & aspOasiUsers & """>" & chr(10))
			Response.Write("<input type='hidden' name='assetTaskUsers' value=""" & assetTaskUsers & """>" & chr(10))
			Response.Write("<input type='hidden' name='assetPosUsers' value=""" & assetPosUsers & """>" & chr(10))
			Response.Write("<input type='hidden' name='resultsAccess' value=""" & resultsAccess & """>" & chr(10))
'			Response.Write("<input type='hidden' name='radHaloEffect' value=""" & haloEffect & """>" & chr(10))
'			Response.Write("<input type='hidden' name='starterKit' value=""" & starterKit & """>" & chr(10))

			Response.Write("<input type='hidden' name='fp360Users' value=""" & fp360Users & """>" & chr(10))
			Response.Write("<input type='hidden' name='aspFp360Users' value=""" & aspFp360Users & """>" & chr(10))
			Response.Write("<input type='hidden' name='fpfirstName' value=""" & fpfirstName & """>" & chr(10))
			Response.Write("<input type='hidden' name='aspfpfirstName' value=""" & aspfpfirstName & """>" & chr(10))
			Response.Write("<input type='hidden' name='fplastName' value=""" & fplastName & """>" & chr(10))
			Response.Write("<input type='hidden' name='aspfplastName' value=""" & aspfplastName & """>" & chr(10))
			Response.Write("<input type='hidden' name='fpage' value=""" & fpage & """>" & chr(10))
			Response.Write("<input type='hidden' name='aspfpage' value=""" & aspfpage & """>" & chr(10))
			Response.Write("<input type='hidden' name='fpgender' value=""" & fpgender & """>" & chr(10))
			Response.Write("<input type='hidden' name='aspfpgender' value=""" & aspfpgender & """>" & chr(10))
			fpinfo = fpinfo & ""
			Response.Write("<input type='hidden' name='fpinfo' value=""" & replace(fpinfo,"""","`") & """>" & chr(10))
			aspfpinfo = aspfpinfo & ""
			Response.Write("<input type='hidden' name='aspfpinfo' value=""" & replace(aspfpinfo,"""","`") & """>" & chr(10))
'			Response.Write("<input type='hidden' name='preferredFPUsername' value=""" & preferredFPUsername & """>" & chr(10))
'			Response.Write("<input type='hidden' name='preferredFPPassword' value=""" & preferredFPPassword & """>" & chr(10))
'			Response.Write("<input type='hidden' name='asiAsp360prefFPUsername' value=""" & asiAsp360prefFPUserName & """>" & chr(10))
'			Response.Write("<input type='hidden' name='asiAsp360prefFPPassword' value=""" & asiAsp360prefFPPassword & """>" & chr(10))
'			Response.Write("<input type='hidden' name='aspevaluatorUsername' value=""" & asiAsp360prefUserName & """>" & chr(10))
'			Response.Write("<input type='hidden' name='aspevaluatorPassword' value=""" & asiAsp360prefPassword & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='dateStart' value=""" & dateStart & """>" & chr(10))
			Response.Write("<input type='hidden' name='dateEnd' value=""" & dateEnd & """>" & chr(10))

			Response.Write("<input type='hidden' name='testt' value='testt'>" & chr(10))
			
			Response.Write("<noscript><input type='submit' value='Error - return to the form' id='submit1' name='submit1'></form></body></html>" & chr(10))
			Response.flush
	end if ' eCode = 0
	
%>
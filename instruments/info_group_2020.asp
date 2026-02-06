<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->

<%
'	version 8.0 5/14/2004
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	revised 8/1/2003 - Version 8.0 - foreign language coding added

'	required to display foreign language characters in Unicode format
	CodePage = 65001
	Response.CharSet = "utf-8"

	dim submitted, tstFocalPerson, haloErr, haloEffect, haloEffectAsi
	haloErr=0
	haloEffect="n"
	haloEffectAsi="n"
	submitted = request.form("submitted") & ""
	if submitted="1" then
		session("invEmail") = checkNull(request.form("email"),50) & ""
		session("invEmail") = trim(session("invEmail") & "")
		session("lblVersion") = request.form("lblVersion") & ""
		session("invEmailChk")=session("invEmail")
		if isnull(session("language")) or session("language")="" then session("language") = "usa"
	end if
	'response.write "<br><font color='orange'>after submit=" & submitted & "<br>1invemail=" & session("invEmail") & ", lblver=" & session("lblVersion") & ", grpcode=" & session("groupCode") & ", fname=" & session("invFirstName") & ", lname=" & session("invLastName") & "</font>" 'jwdel
	'response.end

	dim p_uid, S1OK, S1OKF, S1OKFS
	S1OK  = "0" 'default for no focal person
	S1OKF = "0" 'default for no focal person
	S1OKFS= "0" 'default for no focal person
	p_uid=""
	if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
		'check if focal person already started inventory
		if trim(session("lblVersion") & "") = "13R" or trim(session("lblVersion") & "") = "13AR" then
			if session("focalPerson")=1 or session("aspfocalPerson")=1 then tstFocalPerson=1 else tstFocalPerson=0
			'check inventory processing
			if tstFocalPerson = 1 and (session("asi360Allowed") or session("aspAsi360Allowed")) then
				'focal person taking inventory, ensure only 1 focal person per 360 or asp-360
				S1OKFS = invTmpChkFocalPersonStart(session("invEmail")) 'check if a focal person has started section 1 one
				'response.write "s1OKFS=" & S1OKFS:response.end'jwel
				select case S1OKFS
					case "1" 'this person is the focal person that started section 1
					case "-1": 'a different focal person with a different email address has already started section 1
					case else: S1OKFS = "0" 'ok to proceed, no focal person
				end select
			    if S1OKFS = "0" then 'test if session variables still OK
					if session("groupCode") = "" or isNull(session("groupCode")) then Response.Redirect("inventory_iderr.asp")
				end if
			end if
		end if
	
		if S1OKFS = "0" THEN p_uid = createUniqueTmpInstID() 'create the new entry if not there
'	response.write "<br><font color='orange'>2invemail=" & session("invEmail") & ", lblver=" & session("lblVersion") & ", grpcode=" & session("groupCode") & ", fname=" & session("invFirstName") & ", lname=" & session("invLastName") & "</font>":response.end 'jwdel
		call restoreTmpInstrumentsData() 'restore session variables
		p_uid=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
		session("invEmailChk")=session("invEmail")
		session("invPIDChk")=p_uid
		if session("focalPerson")=1 or session("aspfocalPerson")=1 then tstFocalPerson=1 else tstFocalPerson=0

		'check asset inventory
		if trim(session("lblVersion") & "") = "13A" or trim(session("lblVersion") & "") = "13TA" or trim(session("lblVersion") & "") = "13PA" then
			'asset processing
			dim newbool
			newbool = invTmpAssetsTaken() 'check if finished taking asset
			if newbool = "1" then
				'already processed asset sections 1-6
				call restoreTmpInstrumentsDemoData() 'restore session demo variables
				call saveTmpInstrumentsData() 'save the session variables
				Response.Redirect("../asset/asset_confirm.asp")

			else
				'did not process all asset sections 1-6
				dim urlSect
				urlSect = invTmpAssetsSect() 'get current asset inventory section
				if urlSect = 6 then
					'already processed asset sections 1-6
					call restoreTmpInstrumentsDemoData() 'restore session demo variables
					call saveTmpInstrumentsData() 'save the session variables
					Response.Redirect("../asset/asset_confirm.asp")
				elseif urlSect > 0 and urlSect+1 <> section then
					'go to current asset section
					call restoreTmpInstrumentsDemoData() 'restore session demo variables
'	response.write "<br><font color='orange'>3invemail=" & session("invEmail") & ", lblver=" & session("lblVersion") & ", grpcode=" & session("groupCode") & ", fname=" & session("invFirstName") & ", lname=" & session("invLastName") & "</font>" :response.end 'jwdel
					call saveTmpInstrumentsData() 'save the session variables
					Response.Redirect("../asset/asset_content.asp?section=" & urlSect+1 & "&rd=1")
				end if
			end if
		else
			'check inventory processing
			if tstFocalPerson = 1 and (session("asi360Allowed") or session("aspAsi360Allowed")) then
				'focal person taking inventory, ensure only 1 focal person per 360 or asp-360
				S1OKF = invTmpChkFocalPerson(session("invEmail")) 'check if a focal person has already completed section 1 one
				select case S1OKF
					case "1" 'this person is the focal person that completed section 1
						call restoreTmpInstrumentsDemoData() 'restore session demo variables
						call saveTmpInstrumentsData() 'save the session variables
						response.redirect("section1_process.asp")
					case "-1": 'a different focal person with a different email address has already completed section 1
					case else: S1OKF = "0" 'ok to proceed as focal person
				end select
			end if
			
			if S1OKF = "-1" or S1OKFS = "-1" then
				'a different focal person with a different email address has already completed section 1
			else
				S1OK = invTmpChkSection1() 'check if section 1 completed
				'response.write "<br><font color='orange'>p_uid=" & p_uid & ", 1OK=" & S1OK & "</font>" 'jwdel
				'response.write "<br><font color='orange'>3invemail=" & session("invEmail") & ", lblver=" & session("lblVersion") & ", grpcode=" & session("groupCode") & "</font>" :response.end
				if S1OK = "1" then
					call restoreTmpInstrumentsDemoData() 'restore session demo variables
	'response.write "<br><font color='orange'>2invemail=" & session("invEmail") & ", lblver=" & session("lblVersion") & ", grpcode=" & session("groupCode") & ", fname=" & session("invFirstName") & ", lname=" & session("invLastName") & "</font>":response.end 'jwdel
					call saveTmpInstrumentsData() 'save the session variables
	'response.write "<br><font color='orange'>2invemail=" & session("invEmail") & ", lblver=" & session("lblVersion") & ", grpcode=" & session("groupCode") & ", fname=" & session("invFirstName") & ", lname=" & session("invLastName") & "</font>":response.end 'jwdel
					response.redirect("section1_process.asp")
				end if
			end if
		end if
	end if
	if session("focalPerson")=1 or session("aspfocalPerson")=1 then tstFocalPerson=1 else tstFocalPerson=0
	'response.write "<br><font color='orange'>p_uid=" & p_uid & ", tstFocalPerson=" & tstFocalPerson & ", S1OKF=" & S1OKF & ", invTmpChkSection1=" & invTmpChkSection1() & "</font>":response.end 'jwdel

	dim actr
	menuName = "inv"

	if session("groupCode") = "" or isNull(session("groupCode")) then response.redirect("login_inventory.asp?task=assessmentLogOut")

	if session("groupCode") = "9999" or session("groupCode") = 0 then
		session("language") = ""
		session("lblVersion") = ""
		session("groupCode") = 0
		session("passAccess") = false
		session("resultsAccess") = false
		
		session("groupName") = ""
		session("adminAccess") = false
		session("asiAllowed") = false
		session("oasiAllowed") = false
		session("aspAsiAllowed") = false
		session("aspOasiAllowed") = false
		session("assetAllowed") = false
		session("assetTaskAllowed") = false
		session("assetPosAllowed") = false
		session("asi360Allowed") = false
		session("aspAsi360Allowed") = false
		response.redirect("login_inventory.asp?task=assessmentLogOut")
	end if

'	check if group is open or closed		
	set rsDB = Server.CreateObject("ADODB.Recordset")
	SQL = "SELECT info.dateClosed FROM log.info WHERE info.groupCode=" & session("groupCode")
	rsDB.Open SQL, logConn,0,1
	if not rsDB.BOF and not rsDB.EOF then 'record found
		dateClosed=rsDB("dateClosed")
		rsDB.Close
		set rsDB = Nothing
	end if
	if not isNull(dateClosed) then response.redirect("login_inventory.asp?task=assessmentLogOutGroupClosed") 'group is closed, log user out

	
	if not session("asiAllowed") and not session("oasiAllowed") and not session("assetAllowed") and not session("assetTaskAllowed") and not session("assetPosAllowed") and not session("aspAsiAllowed") and not session("aspOasiAllowed") and not session("asi360Allowed") and not session("aspAsi360Allowed") then response.redirect("login_inventory.asp?task=assessmentLogOut")
	
	if session("groupCode") = 9001 then
		call saveTmpInstrumentsData() 'save the session variables
		response.redirect("info_group_factor.asp")' factor analysis project 12/12/01
	end if

' do halo effect test if asi/oasi combination and not focal person or asi and a-asi
' halo effect means that asi must be done before oasi, and 3 days must pass before oasi can be taken, or asi must be done before a-asi
	set rsDB = Server.CreateObject("ADODB.Recordset")
	SQL = "SELECT infoInfo.haloEffect, haloEffectAsi FROM log.info INNER JOIN log.infoInfo ON info.logID = infoInfo.logID WHERE info.groupCode=" & session("groupCode")
'	response.write "SQL=" & SQL 'jwdel
	rsDB.Open SQL, logConn,0,1
	if not rsDB.BOF and not rsDB.EOF then 'record found
		haloEffect=rsDB("haloEffect") & ""
		haloEffectAsi=rsDB("haloEffectAsi") & ""
		rsDB.Close
		set rsDB = Nothing
	end if	
	


	'response.write "<br><font color='orange'>check halo submit=" & submitted & "<br>tstFocalPerson=" & tstFocalPerson & ", lblver=" & session("lblVersion") & ", grpcode=" & session("groupCode") & ", 360=" & session("asi360Allowed") & ", asi=" & session("asiAllowed") & ", oasi=" & session("oasiAllowed") & ", aspAsiAllowed=" & session("aspAsiAllowed") & ", halo asi=" & session("asiAllowedHalo") & ", halo oasi=" & session("oasiAllowedHalo") & ", halo aspAsi=" & session("aspAsiAllowedHalo") & ", aspAsi360Allowed=" & aspAsi360Allowed & ", halo=" & haloEffect & ", haloAsi=" & haloEffectAsi & ", haloerr=" & haloErr & "</font>" 'jwdel





	if submitted="1" and tstFocalPerson=0 and not session("asi360Allowed") and haloEffect="y" then
		Dim assessmentCompleted(3,1) 'multi-dimensional array to hold variables for each Assessment type
		' 1st dimesion =  Assessment type (13A, 13AR, 13O, 13AO)
		' 2nd dimension = completed date/time (0 if not completed)
			assessmentCompleted(0,0) = "13R"
			assessmentCompleted(1,0) = "13AR"
			assessmentCompleted(2,0) = "13O"
			assessmentCompleted(3,0) = "13AO"

		Dim dateMax(1)
   			dateMax(0) = assessmentCompleted(0,1)

   		'save the state of the submitted lblversion before we modify it 
   		Dim submittedLblVersion
   		submittedLblVersion = session("lblVersion")

		for i = 0 to Ubound(assessmentCompleted, 1)
			session("lblVersion")=assessmentCompleted(i,0) 'check each lblVersion for completion and get date/time
			doneWith2and3=invTmpChkSection2and3()
			
			assessmentCompleted(i,1) = doneWith2and3 'get date/time of completed of all Assessments in group
    	    if cDate(assessmentCompleted(i,1)) > cDate(dateMax(0)) Then
    	    	dateMax(0) = assessmentCompleted(i,1)
    	    	dateMax(1) = assessmentCompleted(i,0)
    	    end if

			'response.write("<br>")
			'response.write(assessmentCompleted(i,0) & " // ")
			'response.write(assessmentCompleted(i,1))
		Next
		
		'response.write("<br>highest: " & CStr( dateMax(0) ))

		session("lblVersion") = submittedLblVersion 'restore original lblVersion and continue
'		if doneWith2and3="0" then 'test if assessment is completed
'				haloErr=32 'asi not completed by this user, must complete asi before oasi
'				session("lblVersion")="13O" 'restore original lblVersion and continue
'		else
			daysSinceASIFinished=DateDiff("d",dateMax(0), DateValue(Now())) 'test if at least 3 days since most recent Assessment taken
			if daysSinceASIFinished >= 3 then
			  'ok to take next Assessment
			  session("haloErr")=0
			else
				haloErr=33 'must wait 3 days after finishing asi before taking oasi
				session("haloErr")=33
			end if
'response.end
		end if

'	end if

'	

	

	
	'check if no section 3
	dim skipSect3: skipSect3="n"
	if not isNull(session("groupCode")) and isNumeric(session("groupCode")) then
		set rsDBns = Server.CreateObject("ADODB.Recordset")
		SQL = "SELECT infoInfo.skipSect3 FROM log.info INNER JOIN log.infoInfo ON info.logID = infoInfo.logID WHERE info.groupCode=" & session("groupCode")
		rsDBns.Open SQL, logConn,0,1
		if not rsDBns.BOF and not rsDBns.EOF then 'record found
			skipSect3=rsDBns("skipSect3") & ""
			rsDBns.Close
			set rsDBns = Nothing
		end if
	end if
	if skipSect3="y" then skipSect3=true else skipSect3=false



	'response.write "<br><font color='orange'>check halo submit=" & submitted & "<br>tstFocalPerson=" & tstFocalPerson & ", lblver=" & session("lblVersion") & ", grpcode=" & session("groupCode") & ", 360=" & session("asi360Allowed") & ", asi=" & session("asiAllowed") & ", oasi=" & session("oasiAllowed") & ", aspAsiAllowed=" & session("aspAsiAllowed") & ", halo asi=" & session("asiAllowedHalo") & ", halo oasi=" & session("oasiAllowedHalo") & ", halo aspAsi=" & session("aspAsiAllowedHalo") & ", aspAsi360Allowed=" & aspAsi360Allowed & ", halo=" & haloEffect & ", haloAsi=" & haloEffectAsi & ", haloerr=" & haloErr & "</font>" 'jwdel
	'response.end

	passLevel = "inventory" 'used to display which items in navigation banner
%>

	<!--#include virtual='/ssi/dbconn.asp'-->

	<!--#include virtual='/ssi/language.asp'-->

	<!--#include virtual='/ssi/functions_formatting.asp'-->

	<!--#include virtual='/ssi/functions_extras.asp'-->

<%
	'testing only
	dbug=Request.QueryString("dbug")
	'dbug = 11
	if dbug = 11 then 'jwdel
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
	response.write "<br><font color='red'><b>invEmail=" & session("invEmail") & "</b></font>" 'jwdel
	response.write "<br><font color='red'><b>tstFocalPerson=" & tstFocalPerson & "</b></font>" 'jwdel
	end if 'jwdel

	'	+++++	Define page vars
	tableWidth = 660
	colSpan = 0
	actr=0
	if session("asiAllowed") then colSpan = colSpan + 1
	if session("oasiAllowed") then colSpan = colSpan + 1
	if session("assetAllowed") then colSpan = colSpan + 1
	if colSpan=3 then colSpan=0: actr=1
	if session("assetTaskAllowed") then colSpan = colSpan + 1
	if colSpan=3 then colSpan=0: actr=1
	if session("assetPosAllowed") then colSpan = colSpan + 1
	if colSpan=3 then colSpan=0: actr=1
	if session("aspAsiAllowed") then colSpan = colSpan + 1
	if colSpan=3 then colSpan=0: actr=1
	if session("aspOasiAllowed") then colSpan = colSpan + 1
	if colSpan > 0 or actr > 0 then colSpan=3
	if colSpan = 0 then colSpan = 1
	
	pageTitle = "Use an Assessment as part of a group"
	
	showLanguages = true ' for ssi/banner.asp
	imgOpen = "<img src='images/" & session("language")
	imgClose = ".gif' border='0'>"
		
'	+++++	Used in i/info_group.asp, i/section1_process.asp
	function get360userStatus(subGroupCode) ' -1=error, 0=no ASI, 1=ASI on file
		'gets total lnumber of inventories taken
		get360userStatus = -1 ' default bad group code error
		if isNull(subGroupCode) or subGroupCode = "" then exit function
		
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")		
		get360userStatus = 0
	'	rsDBfunction.open "SELECT COUNT(contact.ID) AS recordsInGroup FROM contact WHERE activeRecord=true AND groupCode=" & subGroupCode, instConn,0,1
		rsDBfunction.open "SELECT COUNT(contact.ID) AS recordsInGroup FROM instruments.contact WHERE activeRecord=1 AND lblVersion='13R' AND groupCode=" & subGroupCode, instConn,0,1
		if not rsDBfunction.eof then get360userStatus = rsDBfunction("recordsInGroup")
		rsDBfunction.close
		if get360userStatus = "" or isNull(get360userStatus) then get360userStatus = 0		
		set rsDBfunction = nothing
		'response.write "<br><font color='orange'>360FPStatus=" & get360userStatus & "</font>":response.end 'jwdel
	end function

	function getAsp360userStatus(subGroupCode) ' -1=error, 0=no ASI, 1=ASI on file
		'gets total lnumber of inventories taken
		getAsp360userStatus = -1 ' default bad group code error
		if isNull(subGroupCode) or subGroupCode = "" then exit function
		
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")		
		getAsp360userStatus = 0
	'	rsDBfunction.open "SELECT COUNT(contact.ID) AS recordsInGroup FROM contact WHERE activeRecord=true AND groupCode=" & subGroupCode, instConn,0,1
		rsDBfunction.open "SELECT COUNT(contact.ID) AS recordsInGroup FROM instruments.contact WHERE activeRecord=1 AND lblVersion='13AR' AND groupCode=" & subGroupCode, instConn,0,1
		if not rsDBfunction.eof then getAsp360userStatus = rsDBfunction("recordsInGroup")
		rsDBfunction.close
		if getAsp360userStatus = "" or isNull(getAsp360userStatus) then getAsp360userStatus = 0		
		set rsDBfunction = nothing
	end function
	
	function get360userGender(subGroupCode) ' -1=error, 0=none found, 1=male, 2=female
		get360userGender = -1 ' default bad group code error
		if isNull(subGroupCode) or subGroupCode = "" then exit function
		
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		get360userGender = 0 ' none found
		'rsDBfunction.open "SELECT demog.sex FROM demog INNER JOIN contact ON demog.ID=contact.ID WHERE contact.lblVersion='13R' AND groupCode=" & subGroupCode, instConn,0,1
		'if not rsDBfunction.eof then get360userGender = rsDBfunction("sex")
		rsDBfunction.open "SELECT asi360gender from log.info where groupcode=" & subGroupCode, logConn,0,1
		if not rsDBfunction.eof then get360userGender = rsDBfunction("asi360gender")
		rsDBfunction.close
		if get360userGender = "" or isNull(get360userGender) then
			get360userGender = 0
		else
			if UCASE(get360userGender)="M" then get360userGender=1 else get360userGender=2
		end if
		set rsDBfunction = nothing
	end function
	
	function getAsp360userGender(subGroupCode) ' -1=error, 0=none found, 1=male, 2=female
		getAsp360userGender = -1 ' default bad group code error
		if isNull(subGroupCode) or subGroupCode = "" then exit function
		
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		getAsp360userGender = 0 ' none found
		'rsDBfunction.open "SELECT demog.sex FROM demog INNER JOIN contact ON demog.ID=contact.ID WHERE contact.lblVersion='13R' AND groupCode=" & subGroupCode, instConn,0,1
		'if not rsDBfunction.eof then getAsp360userGender = rsDBfunction("sex")
		rsDBfunction.open "SELECT asiAsp360Gender from log.info where groupcode=" & subGroupCode, logConn,0,1
		if not rsDBfunction.eof then getAsp360userGender = rsDBfunction("asiAsp360Gender")
		rsDBfunction.close
		if getAsp360userGender = "" or isNull(getAsp360userGender) then
			getAsp360userGender = 0
		else
			if UCASE(getAsp360userGender)="M" then getAsp360userGender=1 else getAsp360userGender=2
		end if
		set rsDBfunction = nothing
	end function
	
	function get360focalPerson(subGroupCode) '1=focal person, 0=evaluator
		'returns a 1 if focal person took test
		get360focalPerson = -1 ' default bad group code error
		if isNull(subGroupCode) or subGroupCode = "" then exit function
		
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		get360focalPerson = 0 ' evaluator found
		'rsDBfunction.open "SELECT demog.evalType FROM demog INNER JOIN contact ON demog.ID=contact.ID WHERE contact.lblVersion='13R' AND demog.evalType=1 AND groupCode=" & subGroupCode, instConn,0,1
		rsDBfunction.open "SELECT demog.evalType FROM instruments.demog INNER JOIN instruments.contact ON demog.ID=contact.ID WHERE contact.lblVersion='13R' AND demog.evalType=1 AND contact.activeRecord=1 AND groupCode=" & subGroupCode, instConn,0,1
		if not rsDBfunction.eof then get360focalPerson = rsDBfunction("evalType")
		rsDBfunction.close
		if get360focalPerson = "" or isNull(get360focalPerson) then get360focalPerson = 0
		set rsDBfunction = nothing
		'response.write "<br><font color='orange'>360FP=" & get360focalPerson & "</font>":response.end 'jwdel
	end function
	
	function getAsp360focalPerson(subGroupCode) '1=focal person, 0=evaluator
		'returns a 1 if focal person took test
		getAsp360focalPerson = -1 ' default bad group code error
		if isNull(subGroupCode) or subGroupCode = "" then exit function
		
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		getAsp360focalPerson = 0 ' evaluator found
		'rsDBfunction.open "SELECT demog.evalType FROM demog INNER JOIN contact ON demog.ID=contact.ID WHERE contact.lblVersion='13R' AND demog.evalType=1 AND groupCode=" & subGroupCode, instConn,0,1
		rsDBfunction.open "SELECT demog.evalType FROM instruments.demog INNER JOIN instruments.contact ON demog.ID=contact.ID WHERE contact.lblVersion='13AR' AND demog.evalType=1 AND contact.activeRecord=1 AND groupCode=" & subGroupCode, instConn,0,1
		if not rsDBfunction.eof then getAsp360focalPerson = rsDBfunction("evalType")
		rsDBfunction.close
		if getAsp360focalPerson = "" or isNull(getAsp360focalPerson) then getAsp360focalPerson = 0
		set rsDBfunction = nothing
		'response.write "<br><font color='orange'>360aspFP=" & getAsp360focalPerson & "</font>":response.end 'jwdel
	end function
	
	pageTitle2 = "Participant Privacy Policy"
	textCount = 42
	activeLanguage = "lang_" & session("language")
	dim info_group()
	redim info_group(textCount)
'		info_group(1) = "You are logged in as part of<br>" & session("groupName") & "'s group."' " & session("groupCode") & "."
		info_group(2) = languageGetText(3, "info_group_02", activeLanguage)
		info_group(3) = languageGetText(3, "info_group_03", activeLanguage)
		info_group(4) = languageGetText(3, "info_group_04", activeLanguage)
		info_group(5) = languageGetText(3, "info_group_05", activeLanguage)
'		info_group(6) = "Personal Edition"
'		info_group(7) = "Do you need help?<br>Directions for <a href='usingtheASI.asp' class='linkMed'>using the Assessments are here.</a>.<br>The <a href='faq_asi.asp' class='linkMed'>FAQ</a> page lists common questions and their solutions."
		info_group(8) = languageGetText(3, "info_group_08", activeLanguage)
		info_group(9) = languageGetText(3, "info_group_09", activeLanguage)
		info_group(10) = languageGetText(3, "info_group_10", activeLanguage)
		info_group(11) = languageGetText(3, "info_group_11", activeLanguage)
		info_group(12) = languageGetText(3, "info_group_12", activeLanguage) & " <b>" & session("groupleader") &"</b>."
		info_group(13) = languageGetText(3, "info_group_13", activeLanguage)
		info_group(14) = languageGetText(3, "info_group_14", activeLanguage)
		info_group(15) = languageGetText(3, "info_group_15", activeLanguage)
		info_group(16) = languageGetText(3, "info_group_16", activeLanguage)
		info_group(17) = languageGetText(3, "info_group_17", activeLanguage)
		info_group(18) = languageGetText(3, "info_group_18", activeLanguage)
		info_group(19) = languageGetText(3, "info_group_19", activeLanguage)
		info_group(20) = languageGetText(3, "info_group_20", activeLanguage)
		info_group(21) = languageGetText(3, "info_group_21", activeLanguage)
		info_group(22) = languageGetText(3, "info_group_22", activeLanguage)
		info_group(23) = languageGetText(3, "info_group_23", activeLanguage)
		info_group(24) = languageGetText(3, "info_group_24", activeLanguage)
		info_group(25) = languageGetText(3, "info_group_25", activeLanguage)
		info_group(26) = languageGetText(3, "info_group_26", activeLanguage)
		info_group(27) = languageGetText(3, "info_group_27", activeLanguage)
		info_group(28) = languageGetText(3, "info_group_28", activeLanguage)
		info_group(29) = languageGetText(3, "info_group_29", activeLanguage)
		info_group(30) = languageGetText(3, "info_group_30", activeLanguage)
		info_group(31) = languageGetText(3, "info_group_31", activeLanguage)
		info_group(32) = languageGetText(3, "info_group_32", activeLanguage)
'		info_group(33) = languageGetText(3, "info_group_33", activeLanguage)
		info_group(33) = "You must wait a minimum of three days (72 hours) after finishing your last Assessment before you can take your next Assessment.<span style='font-size:1.0em;' class='glyphicon glyphicon-info-sign pop' aria-hidden='true' data-content=""<span style='color:#333;'> We ask you wait 72 hours because of the &quot;Halo Effect.&quot; The Halo Effect is a tendency for an individual’s new assessment to be influenced by a previous assessment. A 72 hour break mitigates the influence and maintains the statistical validity of your assessments.</span>""></span>"
		info_group(34) = languageGetText(3, "info_group_34", activeLanguage)
		info_group(36) = languageGetText(3, "info_group_36", activeLanguage) 'You are logged in as part of
		info_group(37) = languageGetText(3, "info_group_37", activeLanguage)
		info_group(38) = languageGetText(3, "info_group_38", activeLanguage)
		info_group(39) = languageGetText(3, "info_group_39", activeLanguage)
		info_group(40) = languageGetText(3, "info_group_40", activeLanguage)
		info_group(41) = languageGetText(3, "info_group_41", activeLanguage)
		info_group(42) = languageGetText(3, "info_group_42", activeLanguage)

'	dim submitted

'	session("invEmail") = checkNull(request.form("email"),50) & ""
'	session("invEmail") = trim(session("invEmail") & "")
'	submitted = request.form("submitted") & ""
'	session("lblVersion") = request.form("lblVersion") & ""

'Dim strName, iLoop
'Use a For Each ... Next to loop through the entire collection
'For Each strName in Session.Contents
'  Response.Write strName & " - " & Session.Contents(strName) & "<BR>"
'Next
'Session.Contents.RemoveAll()
%>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<html>
<head>
<!--#include virtual='/ssi/responsive/head.asp'-->
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">
<script type="text/javascript">
	function preventBack(){window.history.forward();}
	setTimeout("preventBack()", 0);
	window.onunload=function(){null};
	
	function chkKeyPress(e) {
	   var e = (e) ? e : ((event) ? event : null);
	   if (e.keyCode == 13) {return false;}
	}

	document.onkeypress = chkKeyPress;
</script>
<!-- Custom styles for this template -->
<link href="/css/jumbotron-narrow.css" rel="stylesheet">

<script src="/Scripts/emailValidateAndRetype.js"></script>
<style>
.popover{
    width:250px;
}
</style>
</head>
<body>
<div class="se-pre-con"></div>
<% showbsBanner = "1" %>
<!--#include virtual='/ssi/responsive/banner.asp'-->
<!--<p align='center'>session("language")=<%=session("language")%></p>-->
<form name="infoForm" method='post' action="info_group_2020.asp" class="form-horizontal">
<div class="container">
<!--#include virtual='/ssi/responsive/banner-image.asp'-->
</div>
<div class="container">
	<div class="row">
		<div class="col-md-12">
<!--        	<h3><%=info_group(14)%></h3>
			<p><%=info_group(12)%></p><p><%=info_group(13)%></p><p><%=info_group(11)%></p>
<h3 class="text-left"><%=info_group(36)%>&nbsp;"<%=session("groupName")%>"&nbsp;<%=info_group(37)%>.</h3>-->		
<input type="hidden" name="submitted" value="1">
<input type="hidden" name="lblVersion" value='<%=session("lblVersion")%>'>
        </div>
	</div>
</div>
<div class="container">
	<div class="well">
        <div class="row">
            <div class="col-md-12" style="padding-top:20px;">
    <%
        ASIlblVersion = "13R" ' default
        asiImageName = "lbl_asi.gif"
        aspAsiImageName = "lbl_A-ASI.png"
    
        if session("groupTypeID") = 2 then ' 360 feedback group
            if session("asplogin")=true then
                Response.Write("<h4>" & info_group(20) & "</h4>" & chr(10))
'                Response.Write("<b>Group " & session("groupCode") & " is set up as an  A-ASI360&deg; Feedback Group.</b><br>&nbsp;" & chr(10))
                focusGroupType = getAsp360userStatus(session("groupCode")) ' -1=error, 0=no ASI, 1=ASI on file
                'response.write "<br><font color='orange'>Asp360FPStatus=" & focusGroupType & ", ASPfp=" & session("aspfocalPerson") & "</font>":response.end 'jwdel
            else
                Response.Write("<h4>" & info_group(19) & "</h4>" & chr(10))
'                Response.Write("<b>Group " & session("groupCode") & " is set up as an ASI360&deg; Feedback Group.</b><br>&nbsp;" & chr(10))
                focusGroupType = get360userStatus(session("groupCode")) ' -1=error, 0=no ASI, 1=ASI on file
                'response.write "<br><font color='orange'>360FPStatus=" & focusGroupType & ", fp=" & session("focalPerson") & "</font>":response.end 'jwdel
            end if
            
'            Response.Write("<b>")
            
            if session("focalPerson")=1 then 'focal person login
                    if get360focalPerson(session("groupCode"))=1 then 'focal person already took inventory
                        focusGroupType=-3 'inventory already taken by focal person
                    else
                        focusGroupType=0 'focal person taking inventory
                    end if
                'response.write "<br><font color='orange'>fgt=" & focusGroupType & ", submitted=" & submitted & "</font>":response.end 'jwdel
            elseif session("aspfocalPerson")=1 then 'A-focal person login
            'response.write "<br><font color='orange'>Here: " & session("groupCode") & ", a360=" & getAsp360focalPerson(session("groupCode")) & "</font>":response.end 'jwdel
                    if getAsp360focalPerson(session("groupCode"))=1 then 'focal person already took inventory
                        focusGroupType=-3 'inventory already taken by focal person
                    else
                        focusGroupType=0 'focal person taking inventory
                    end if
                'response.write "<br><font color='orange'>fgt=" & focusGroupType & ", submitted=" & submitted & "</font>":response.end 'jwdel
            else 'evaluator login (ok for evaluator to take inventory before focal person)
                'if get360focalPerson(session("groupCode"))=0 then focusGroupType=-2 'focal person has not taken inventory
                if session("asplogin")=true then
                    if getAsp360focalPerson(session("groupCode"))=0 then focusGroupType=-4 else focusGroupType=-5 'focal person has not taken inventory
                else
                    if get360focalPerson(session("groupCode"))=0 then focusGroupType=-4 else focusGroupType=-5 'focal person has not taken inventory
                end if
            end if
            'response.write "<br><font color='orange'>360FPStatus=" & focusGroupType & ", fp=" & session("focalPerson") & ", fgt=" & focusGroupType & ", submitted=" & submitted & "</font>":response.end 'jwdel
    
            'if not submitted = "1" then focusGroupType=-4 'no tests until submitted information provided
            ' "<br><font color='orange'>fp=" & session("focalPerson") & ", ASPfp=" & session("aspfocalPerson") & ", fgt=" & focusGroupType & ", submitted=" & submitted & "</font>":response.end 'jwdel
            select case focusGroupType
                case 0 ' focal ASI
                    'Response.Write("This inventory should be taken by the focal person of this group.")
                    Response.Write(info_group(21)&": <strong>" & session("focalPersonName") & "</strong><br>")
'                    Response.Write(info_group(21)&": <strong>" & session("focalPersonName") & "</strong><br>"&info_group(22))
                
                case -1 ' error
                    Response.Write("<font size='+1' color='red'>There was an error determining the focal person. Please contact the institute.</font>")
                    session("asiAllowed") = false ' remove the links
                    session("aspAsiAllowed") = false ' remove the links
                    
                case -2 ' focal person needs to take inventory before evaluator
                    Response.Write("<font size='+1' color='red'>The focal person has not taken the assessment.</font><br>Please try again later.")
                    session("asiAllowed") = false ' remove the links
                    session("aspAsiAllowed") = false ' remove the links
                
                case -3 ' focal person already took inventory
                    Response.Write("<font size='+1' color='red'>" & info_group(21) & ": <strong>" & session("focalPersonName") & "</strong><br>"&info_group(23)&"</font>")
                    session("asiAllowed") = false ' remove the links
                    session("aspAsiAllowed") = false ' remove the links
                
                case else ' gender specific evaluator ASI
                'response.write "<br><font color='orange'>fp=" & session("focalPerson") & ", ASPfp=" & session("aspfocalPerson") & ", fgt=" & focusGroupType & ", submitted=" & submitted & ", testFocalPerson=" & tstFocalPerson & "</font>":response.end 'jwdel
                    rstr = info_group(21) & ": <strong>" & session("focalPersonName") & "</strong>"
                    if focusGroupType <> -4 and tstFocalPerson=1 then 'focal person took assessment
                        if session("asplogin")=true then
                            if getAsp360userGender(session("groupCode"))=1 then typ="his" else typ="her"
                        else
                            if get360userGender(session("groupCode"))=1 then typ="his" else typ="her"
                        end if
                        rstr = rstr & "<br><font color='red'>The focal person has submitted " & typ & " assessment.</font>"
                        session("asiAllowed") = false ' remove the links
                        session("aspAsiAllowed") = false ' remove the links
                    end if
                    if session("asplogin")=true then
                        if focusGroupType <> -4 and tstFocalPerson=1 then 'focal person took assessment
                            rstr = rstr & "<br>&nbsp;<br>" & info_group(29)
                        else
                            rstr = rstr & "<br>&nbsp;<br>" & info_group(28)
                        end if
                    else
                        if focusGroupType <> -4 and tstFocalPerson=1 then 'focal person took assessment
                            rstr = rstr & "<br>&nbsp;<br>" & info_group(27)
                        else
                            rstr = rstr & "<br>&nbsp;<br>" & info_group(26)
                        end if
                    end if
                    Response.Write(rstr)
    
    '				Display the 360 evaluator specific ASI
                    info_group(3) = info_group(41)
                    asiImageName = "lbl_360.gif"
                    info_group(15) = "Take the Evaluator A-ASI"
                    aspAsiImageName = "lbl_A-ASI_360.png"
                    
                    session("resultsAccess") = false ' no results access for evaluators
    
                    dim gtype
                    if session("asplogin")=true then
                        gtype = getAsp360userGender(session("groupCode"))
                    else
                        gtype = get360userGender(session("groupCode"))
                    end if
    
                    dim asplbl
                    if session("asplogin")=true then
                        asplbl="A"
                    else
                        asplbl=""
                    end if
                    select case gtype
                        case 1 ' male
                            ASIlblVersion = "13" & asplbl & "EM"
                            
                        case 2 ' female
                            ASIlblVersion = "13" & asplbl & "EF"
                            
                        case 0 ' none found
                            
                        case else ' -1 error
                        'response.write "redirect to itself":response.end
                            response.redirect()
                    end select
            end select
 '           if focusGroupType <> -4 and tstFocalPerson=1 then 'focal person has taken assessment
'                Response.Write("<br><a href='../ssi/reset_sessions.asp?redirecturl=../instruments/login_inventory.asp?task=logout' class='linkMed' style='color:#0000ff;'>" & info_group(24) & "</a>")
'            else
 '               Response.Write("<br>Click <a href='../ssi/reset_sessions.asp?redirecturl=../instruments/login_inventory.asp?task=logout' class='linkMed'>HERE</a> if you wish to logout of this assessment.")
 '           end if
            
'            Response.Write("</b>" & chr(10) & "&nbsp;" & chr(10))
        else
            'output non-360 errors
        end if
    %>
            
    
    <!--
      <tr>
        <td colspan="<%=colSpan%>" valign="middle" class="fontLarge"><img src="../images/logo_inventories.gif" border="0" width="100" height="100" valign="top" align="left" hspace="16">&nbsp;<br><%=info_group(1)%><br>&nbsp;<% if session("asiAllowed") = true or session("aspAsiAllowed") = true then %><br><%if focusGroupType <> -4 and tstFocalPerson=1 then%>&nbsp;<%else%><%=info_group(2)%><%end if%></td><%end if%>
      </tr>
    -->
<!--      <h4 class="text-center"><%=info_group(36)%>&nbsp;"<%=session("groupName")%>"&nbsp;<%=info_group(37)%>.</h4>-->
    <%'response.write "<b><font color='orange'>focusGroupType=" & focusGroupType & ", tstFocalPerson=" & tstFocalPerson & "</font>" 'jwdel %>		
            
            <%if haloErr > 0 and replace(session("invEmail")," ","") <> "" then%>
                <p class='alert alert-danger'>
                <%=info_group(haloErr)%></p>
                <%if haloErr = 33 or haloErr = 35 then%>
                    <%
                    select case dateMax(1)
	                    Case "13R"
	                    	prevAssessment = "Achieving Styles Individual Inventory (ASI)"
	                    Case "13O"
	                    	prevAssessment = "Organizational Achieving Styles Inventory (OASI)"
	                    Case "13AR"
	                    	prevAssessment = "Aspirational Achieving Styles Individual Inventory (A-ASI)"
	                    Case "13AO"
	                    	prevAssessment = "Aspirational Organizational Achieving Styles Inventory (A-OASI)"
                    end select
                    %>
                    <!--<br>Seconds since ASI finished: <%=DateDiff("s",doneWith2and3, Now())%>-->
                    <p><p>Previous Assessment: <%=prevAssessment%><br>Previous Assessment finished: <%=dateMax(0)%>
                    <br>Date/Time Now: <%=Now()%>
                    <br><br>Date/Time when you may take the next Assessment: <strong><% response.write( DateAdd ("s",259200,dateMax(0)) )%></strong>
                    
               <%end if%>
                <%if haloErr = 32 or haloErr = 34 then%>
                    <br>Error code: <%=session("tmpresult")%>
                    <br>Halo Error: <%=haloErr%>
                    <br>Time Now: <%=Now()%>
                    <br><% response.write("dateDiff: " & DateDiff("s",doneWith2and3, Now())) %>
                <%end if%>
            
            <%end if%>

            <%if focusGroupType <> -4 and focusGroupType <> 0 and tstFocalPerson=1 then%>
            <%else%>
                <fieldset class="form-group">
                <label for="email" class="col-md-3 control-label"><%=info_group(8)%></label>
                <div class="col-md-8"><input name="email" id="email" placeholder="email@example.com" value="<%=session("invEmail")%>" class="form-control"></div>
                </fieldset>
                <fieldset class="form-group">
                <label for="email" class="col-md-3 control-label"><%=info_group(42)%></label>
                <div class="col-md-8"><input name="email2" id="email2" placeholder="email@example.com" value="<%=session("invEmail2")%>" class="form-control"></div>
                </fieldset>
                <%if (S1OKF = "-1" or S1OKFS = "-1") and validateEmail(session("invEmail")) then%>
                    <br><span style="color:#ff0000;"><i><%=info_group(30)%> <%'a different focal person with a different email address has already completed section 1%>
                    <%=session("invEmail") & info_group(31)%></i></span>
                <%end if%>
                <%if not validateEmail(session("invEmail")) then%>
                    <%if replace(session("invEmail")," ","") = "" then%>
                        <%if submitted = "1" then%>
                        <p class='alert alert-danger'><%=info_group(9)%></p>
                        <%end if%>
                    <%else%>
                        <p class='alert alert-danger'><%=info_group(10)%></p>
                    <%end if%>
                    <%
                    session("invEmail") = ""
                    session("lblVersion") = ""
                    %>
                <%end if%>
            <%end if%>

            <!--<%if focusGroupType <> -4 and tstFocalPerson=1 then%>&nbsp;<%else%><h3 class="text-center"><%=info_group(2)%>:</h3><%end if%>-->

            </div>
        </div>
        <div class="row">
	        <div class="col-md-12 center-block text-center assessment-picker">
    <%
        actr=0
        if session("asiAllowed") then
            ok=1
            if session("aspfocalPerson")=1 then ok=0
            if session("focalPerson")=0 and session("groupTypeID") = 2 then ok=0
            if session("asplogin")=true and session("groupTypeID") = 2 then ok=0
            if ok=1 then
                aspAsiImageName = "lbl_A-ASI.png"
                ASIlblVersion = "13R" 
                actr=actr+1
                %>
                <div style='display:inline-block; margin:auto 10px;'><a href='javascript:void(0);' onclick='imgSubmit("<%=ASIlblVersion%>");'><img src='../images/<%=asiImageName%>' alt='<%=replace(info_group(3),"'","")%>' border='0' width='180' height='124'></a><br>
                <img src='../images/nav_dot.gif' border='0' width='10' height='18'>&nbsp;<a href='javascript:void(0);' class='linkMed' onclick='imgSubmit("<%=ASIlblVersion%>");'><%=info_group(3)%></a>&nbsp;<img src='../images/nav_dot.gif' border='0' width='10' height='18'></div>
            <%end if%>
        <%end if
        
        if session("oasiAllowed") then
            actr=actr+1
            Response.Write("<div style='display:inline-block; margin:auto 10px;'><a href='javascript:void(0);' onclick='imgSubmit(""13O"");'><img src='../images/lbl_oasi.gif' alt='" & replace(info_group(4),"'","") & "' border='0' width='180' height='124'></a><br>")
            Response.Write("<img src='../images/nav_dot.gif' border='0' width='10' height='18'>&nbsp;<a href='javascript:void(0);' class='linkMed' onclick='imgSubmit(""13O"");'>" & info_group(4) & "</a>&nbsp;<img src='../images/nav_dot.gif' border='0' width='10' height='18'></div>" & chr(10))
        end if
        
        if session("assetAllowed") then
            actr=actr+1
            Response.Write("<div style='display:inline-block; margin:auto 10px;'><a href='javascript:void(0);' onclick='imgSubmit(""13A"");'><img src='../images/lbl_asset.gif' alt='" & replace(info_group(5),"'","") & "' border='0' width='180' height='124'></a><br>")
            Response.Write("<img src='../images/nav_dot.gif' border='0' width='10' height='18'>&nbsp;<a href='javascript:void(0);' class='linkMed' onclick='imgSubmit(""13A"");'>" & info_group(5) & "</a>&nbsp;<img src='../images/nav_dot.gif' border='0' width='10' height='18'></div>" & chr(10))
        end if
        
        if session("assetTaskAllowed") then
            actr=actr+1
            Response.Write("<div style='display:inline-block; margin:auto 10px;'><a href='javascript:void(0);' onclick='imgSubmit(""13TA"");'><img src='../images/lbl_asset.gif' alt='" & replace(info_group(17),"'","") & "' border='0' width='180' height='124'></a><br>")
            Response.Write("<img src='../images/nav_dot.gif' border='0' width='10' height='18'>&nbsp;<a href='javascript:void(0);' class='linkMed' onclick='imgSubmit(""13TA"");'>" & info_group(17) & "</a>&nbsp;<img src='../images/nav_dot.gif' border='0' width='10' height='18'></div>" & chr(10))
        end if
        
        if session("assetPosAllowed") then
            actr=actr+1
            Response.Write("<div style='display:inline-block; margin:auto 10px;'><a href='javascript:void(0);' onclick='imgSubmit(""13PA"");'><img src='../images/lbl_asset.gif' alt='" & replace(info_group(18),"'","") & "' border='0' width='180' height='124'></a><br>")
            Response.Write("<img src='../images/nav_dot.gif' border='0' width='10' height='18'>&nbsp;<a href='javascript:void(0);' class='linkMed' onclick='imgSubmit(""13PA"");'>" & info_group(18) & "</a>&nbsp;<img src='../images/nav_dot.gif' border='0' width='10' height='18'></div>" & chr(10))
        end if
        
        if session("aspAsiAllowed") then
            ok=1
            if session("focalPerson")=1 then ok=0
            if session("aspfocalPerson")=0 and session("groupTypeID") = 2 then ok=0
            if session("asplogin")=false and session("groupTypeID") = 2 then ok=0
            if ok=1 then
                aspAsiImageName = "lbl_A-ASI.png"
                ASIlblVersion = "13AR" 
                if actr=3 then
                    actr=1
                    response.write("</tr><tr>")
                else
                    actr=actr+1
                end if
                %>
                <div style='display:inline-block; margin:auto 10px;'><a href='javascript:void(0);' onclick='imgSubmit("<%=ASIlblVersion%>");'><img src='../images/<%=aspAsiImageName%>' alt='<%=replace(info_group(15),"'","")%>' border='0' width='180' height='124'></a><br>
                <img src='../images/nav_dot.gif' border='0' width='10' height='18'>&nbsp;<a href='javascript:void(0);' class='linkMed' onclick='imgSubmit("<%=ASIlblVersion%>");'><%=info_group(15)%></a>&nbsp;<img src='../images/nav_dot.gif' border='0' width='10' height='18'></div>
            <%end if%>
        <%end if
        
        if session("aspOasiAllowed") then
            if actr=3 then
                actr=1
                response.write("</tr><tr>")
            else
                actr=actr+1
            end if
            Response.Write("<div style='display:inline-block; margin:auto 10px;'><a href='javascript:void(0);' onclick='imgSubmit(""13AO"");'><img src='../images/lbl_A-OASI.png' alt='<" & replace(info_group(16),"'","") & "' border='0' width='180' height='124'></a><br>")
            Response.Write("<img src='../images/nav_dot.gif' border='0' width='10' height='18'>&nbsp;<a href='javascript:void(0);' class='linkMed' onclick='imgSubmit(""13AO"");'>" & info_group(16) & "</a>&nbsp;<img src='../images/nav_dot.gif' border='0' width='10' height='18'></div>" & chr(10))
        end if
        
        if session("groupTypeID")=2 then
            if actr=3 then
                actr=1
                response.write("")
            else
                actr=actr+1
            end if
            if session("asplogin") and session("aspfocalPerson")=0 then
                %>
                <div style='display:inline-block; margin:auto 10px;'><a href='javascript:void(0);' onclick='imgSubmit("<%=ASIlblVersion%>");'><img src='../images/<%=aspAsiImageName%>' alt='<%=replace(info_group(15),"'","")%>' border='0' width='180' height='124'></a><br>
                <img src='../images/nav_dot.gif' border='0' width='10' height='18'>&nbsp;<a href='javascript:void(0);' class='linkMed' onclick='imgSubmit("<%=ASIlblVersion%>");'><%=info_group(15)%></a>&nbsp;<img src='../images/nav_dot.gif' border='0' width='10' height='18'></div>
                <%
            elseif not session("asplogin") and session("focalPerson")=0 then
                %>
                <div style='display:inline-block;' margin:auto 10px;><a href='javascript:void(0);' onclick='imgSubmit("<%=ASIlblVersion%>");'><img src='../images/<%=asiImageName%>' alt='<%=replace(info_group(3),"'","")%>' border='0' width='180' height='124'></a><br>
                <img src='../images/nav_dot.gif' border='0' width='10' height='18'>&nbsp;<a href='javascript:void(0);' class='linkMed' onclick='imgSubmit("<%=ASIlblVersion%>");'><%=info_group(3)%></a>&nbsp;<img src='../images/nav_dot.gif' border='0' width='10' height='18'></div>
                <%
            end if
        end if
        
        if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
            p_uid=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
        end if
        
        if p_uid <> "" then
            if validateEmail(session("invEmail")) then
    '			p_uid = createUniqueTmpInstID("userName", "passWord") 'create the new entry
    '		response.write "info_grp createUnique=" & p_id:response.end 'jwdel
    '			call saveTmpInstrumentsData() 'save the session variables
                
                if trim(session("lblVersion") & "") = "13A" or trim(session("lblVersion") & "") = "13TA" or trim(session("lblVersion") & "") = "13PA" then
                    call saveTmpInstrumentsData() 'save the session variables
                    response.redirect("../asset/asset.asp")
                end if
                if trim(session("lblVersion") & "") <> "" then
                    session("lblVersion") = trim(session("lblVersion") & "")
                    if S1OKF = "-1" or S1OKFS = "-1" then
                        'a different focal person with a different email address has already completed section 1
                    else
                        set rsDB = Server.CreateObject("ADODB.Recordset")
						SQL = "SELECT payments.id FROM instruments.payments WHERE payments.payment_email='" & session("invEmail") & "'"
						rsDB.Open SQL, instConn,0,1
						if not rsDB.BOF and not rsDB.EOF then 'record found
							payor_id=rsDB("id")
							rsDB.Close
							set rsDB = Nothing
						end if
						if payor_id=0 then response.redirect("login_inventory_2020.asp?task=assessmentLogOutGroupClosed&payor_id=" & payor_id ) 'group is closed, log user out
						
						if haloErr=0 and session("haloErr")=0 then
        'response.write "<br>instrument info_grp section1OK=" & session("section1OK"):response.end 'jwdel
                        call saveTmpInstrumentsData() 'save the session variables
        'response.write "redirecting to instrument.asp, lbl=" & session("lblVersion"): response.end
                        response.redirect("instrument_2020.asp?lblVersion=" & session("lblVersion"))
                        end if
                    end if
                end if
                if S1OKF = "-1" or S1OKFS = "-1" then
                    'a different focal person with a different email address has already completed section 1
                else
                    if haloErr = 0 then response.redirect("login_inventory_2020.asp?task=logout")
                end if
            end if
        end if
    %>
			</div>
        </div>
    </div>
</div>

<div class="container">
	<div class="row">
		<div class="col-md-12">  
<!--<h4 class="text-center"><%=info_group(38)%></h4>
<p style="text-align:center;"><a href='usingtheASI.asp' class='linkMed' target="_blank"><%=info_group(39)%></a></p>
<p style="text-align:center;"><a href='https://www.connectiveleadership.com/assessments/#faq' class='linkMed' target="_blank"><%=info_group(40)%></a></p>-->
        </div>
	</div>
</div>
</form>
<div class="container">
	<div class="row">
		<div class="col-md-12">  
<script type="text/javascript">
	function imgSubmit(lblver) {
		if (testEmailMatch() == "true"){
		$(".se-pre-con").fadeIn("fast");
		lblver=lblver + '';
		document.infoForm.lblVersion.value = lblver;
		document.infoForm.submit();
	}
}
	
	function checkEmail() {
		emailAddr = document.getElementById('email').value
		var re = /^(([^<>()[\]\\.,;:\s@\"]+(\.[^<>()[\]\\.,;:\s@\"]+)*)|(\".+\"))@((\[[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}\])|(([a-zA-Z\-0-9]+\.)+[a-zA-Z]{2,}))$/;
		return re.test(emailAddr);
	}
	
	function testiti() {
//		alert('instrument`');
		return false;
	}
	function testita() {
//		alert('asset.asp');
		return false;
	}

	if (document.infoForm.email) {
		document.infoForm.email.focus();
	}
</script>
<!--#include virtual='/ssi/responsive/footer.asp'-->
        </div>
	</div>
</div>
<script>
$(document).ready(function () {
    $('.pop').each(function () {
        var $elem = $(this);
        $elem.popover({
            trigger: 'hover',
            container: 'body',
            placement: 'bottom',
            html: true,
            container: $elem,
            animation: true,
            title: 'Halo Effect',
            content: 'This is the popover content. You should be able to mouse over HERE.'
        });
    });
});
</script>

</body>
</html>

<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->

<%
'	version 8.0 5/14/2004
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	revised 8/1/2003 - Version 8.0 - foreign language coding added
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

	if session("groupCode") = "" or isNull(session("groupCode")) then response.redirect("login_inventory.asp?task=logout")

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
		response.redirect("login_inventory.asp?task=logout")
	end if
	
	if not session("asiAllowed") and not session("oasiAllowed") and not session("assetAllowed") and not session("assetTaskAllowed") and not session("assetPosAllowed") and not session("aspAsiAllowed") and not session("aspOasiAllowed") and not session("asi360Allowed") and not session("aspAsi360Allowed") then response.redirect("login_inventory.asp?task=logout")
	
	if session("groupCode") = 9001 then
		call saveTmpInstrumentsData() 'save the session variables
		response.redirect("info_group_factor.asp")' factor analysis project 12/12/01
	end if

' do halo effect test if asi/oasi combination and not focal person or asi and a-asi
' halo effect means that asi must be done before oasi, and 3 days must pass before oasi can be taken, or asi must be done before a-asi
	set rsDB = Server.CreateObject("ADODB.Recordset")
	SQL = "SELECT infoInfo.haloEffect, haloEffectAsi FROM info INNER JOIN infoInfo ON info.logID = infoInfo.logID WHERE info.groupCode=" & session("groupCode")
'	response.write "SQL=" & SQL 'jwdel
	rsDB.Open SQL, logConn,0,1
	if not rsDB.BOF and not rsDB.EOF then 'record found
		haloEffect=rsDB("haloEffect") & ""
		haloEffectAsi=rsDB("haloEffectAsi") & ""
		rsDB.Close
		set rsDB = Nothing
	end if	
	
	'response.write "<br><font color='orange'>check halo submit=" & submitted & "<br>tstFocalPerson=" & tstFocalPerson & ", lblver=" & session("lblVersion") & ", grpcode=" & session("groupCode") & ", 360=" & session("asi360Allowed") & ", asi=" & session("asiAllowed") & ", oasi=" & session("oasiAllowed") & ", aspAsiAllowed=" & session("aspAsiAllowed") & ", halo asi=" & session("asiAllowedHalo") & ", halo oasi=" & session("oasiAllowedHalo") & ", halo aspAsi=" & session("aspAsiAllowedHalo") & ", aspAsi360Allowed=" & aspAsi360Allowed & ", halo=" & haloEffect & ", haloAsi=" & haloEffectAsi & ", haloerr=" & haloErr & "</font>" 'jwdel

	'check asi before oasi and 3 day waiting period
'https://stage.connectiveleadership.com/instruments/info_group.asp 'jwnowdel
	if submitted="1" and tstFocalPerson=0 and session("lblVersion")="13O" and not session("asi360Allowed") and session("asiAllowedHalo") and session("oasiAllowedHalo") and haloEffect="y" then
		session("lblVersion")="13R" 'swap out lblVersion for ASI check
		doneWith2and3=invTmpChkSection2and3()
		if doneWith2and3=0 then 'test if asi completed
			haloErr=32 'asi not completed by this user, must complete asi before oasi
			session("lblVersion")="13O" 'restore original lblVersion and continue
		else
			session("lblVersion")="13O" 'restore original lblVersion and continue
			daysSinceASIFinished=DateDiff("d",doneWith2and3, DateValue(Now())) 'test if at least 3 days since asi finished
			if daysSinceASIFinished >= 3 then
			  'ok to take oasi
			else
				haloErr=33 'must wait 3 days after finishing asi before taking oasi
			end if
		end if
	end if
	
	'check if no section 3
	dim skipSect3: skipSect3="n"
	if not isNull(session("groupCode")) and isNumeric(session("groupCode")) then
		set rsDBns = Server.CreateObject("ADODB.Recordset")
		SQL = "SELECT infoInfo.skipSect3 FROM info INNER JOIN infoInfo ON info.logID = infoInfo.logID WHERE info.groupCode=" & session("groupCode")
		rsDBns.Open SQL, logConn,0,1
		if not rsDBns.BOF and not rsDBns.EOF then 'record found
			skipSect3=rsDBns("skipSect3") & ""
			rsDBns.Close
			set rsDBns = Nothing
		end if
	end if
	if skipSect3="y" then skipSect3=true else skipSect3=false

	'check asi before a-asi and 3 day waiting period
	if submitted="1" and tstFocalPerson=0 and session("lblVersion")="13AR" and not session("asi360Allowed") and not session("aspAsi360Allowed") and session("asiAllowedHalo") and session("aspAsiAllowedHalo") and haloEffectAsi="y" then
		session("lblVersion")="13R" 'swap out lblVersion for ASI check
		doneWith2and3=invTmpChkSection2and3()
		if doneWith2and3=0 then 'test if asi completed
			if invTmpIinstrumentsSect2Taken() then
				'already processed section 2, but not 3
				call saveTmpInstrumentsData() 'save the session variables
				if skipSect3 then Response.Redirect("process.asp")
			end if
			haloErr=34 'asi not completed by this user, must complete asi before a-asi
			session("lblVersion")="13AR" 'restore original lblVersion and continue
		else
			session("lblVersion")="13AR" 'restore original lblVersion and continue
			daysSinceASIFinished=DateDiff("d",doneWith2and3, DateValue(Now())) 'test if at least 3 days since asi finished
			if daysSinceASIFinished >= 3 then
			  'ok to take a-asi
			else
				haloErr=35 'must wait 3 days after finishing asi before taking a-asi
			end if
		end if
	end if

	'response.write "<br><font color='orange'>check halo submit=" & submitted & "<br>tstFocalPerson=" & tstFocalPerson & ", lblver=" & session("lblVersion") & ", grpcode=" & session("groupCode") & ", 360=" & session("asi360Allowed") & ", asi=" & session("asiAllowed") & ", oasi=" & session("oasiAllowed") & ", aspAsiAllowed=" & session("aspAsiAllowed") & ", halo asi=" & session("asiAllowedHalo") & ", halo oasi=" & session("oasiAllowedHalo") & ", halo aspAsi=" & session("aspAsiAllowedHalo") & ", aspAsi360Allowed=" & aspAsi360Allowed & ", halo=" & haloEffect & ", haloAsi=" & haloEffectAsi & ", haloerr=" & haloErr & "</font>" 'jwdel
	'response.end

%>

	<!--#include virtual='/ssi/dbconn.asp'-->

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
		rsDBfunction.open "SELECT COUNT(contact.ID) AS recordsInGroup FROM contact WHERE activeRecord=true AND lblVersion='13R' AND groupCode=" & subGroupCode, instConn,0,1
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
		rsDBfunction.open "SELECT COUNT(contact.ID) AS recordsInGroup FROM contact WHERE activeRecord=true AND lblVersion='13AR' AND groupCode=" & subGroupCode, instConn,0,1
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
		rsDBfunction.open "SELECT asi360gender from info where groupcode=" & subGroupCode, logConn,0,1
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
		rsDBfunction.open "SELECT asiAsp360Gender from info where groupcode=" & subGroupCode, logConn,0,1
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
		rsDBfunction.open "SELECT demog.evalType FROM demog INNER JOIN contact ON demog.ID=contact.ID WHERE contact.lblVersion='13R' AND demog.evalType=1 AND contact.activeRecord=true AND groupCode=" & subGroupCode, instConn,0,1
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
		rsDBfunction.open "SELECT demog.evalType FROM demog INNER JOIN contact ON demog.ID=contact.ID WHERE contact.lblVersion='13AR' AND demog.evalType=1 AND contact.activeRecord=true AND groupCode=" & subGroupCode, instConn,0,1
		if not rsDBfunction.eof then getAsp360focalPerson = rsDBfunction("evalType")
		rsDBfunction.close
		if getAsp360focalPerson = "" or isNull(getAsp360focalPerson) then getAsp360focalPerson = 0
		set rsDBfunction = nothing
		'response.write "<br><font color='orange'>360aspFP=" & getAsp360focalPerson & "</font>":response.end 'jwdel
	end function
	
	pageTitle2 = "Participant Privacy Policy"
	textCount = 35
	dim info_group()
	redim info_group(textCount)
	if session("language") = "usa" then
		info_group(1) = "You are logged in as part of<br>" & session("groupName") & "'s group."' " & session("groupCode") & "."
		info_group(2) = "Choose the Assessment you would like to use:"
		info_group(3) = "Take the ASI"
		info_group(4) = "Take the OASI"
		info_group(5) = "Take the ASSET"
		info_group(6) = "Personal Edition"
		info_group(7) = "Do you need help?<br>Directions for <a href='usingtheASI.asp' class='linkMed'>using the Assessments are here.</a>.<br>The <a href='faq_asi.asp' class='linkMed'>FAQ</a> page lists common questions and their solutions."
		info_group(8) = "Enter Email:"
		info_group(9) = "Must enter email"
		info_group(10) = "Invalid email"
		info_group(11) = "Your individual privacy will be maintained in all publications or presentations resulting from our research. In the demographic section of the Assessments, you are required to fill in the first and last name boxes in order for you to access your data at a later time. In order to preserve the confidentiality of your responses, only those staff people with administrative status at the Connective Leadership Institute will have access to the records in the Achieving Styles Database."
		info_group(12) = "As part of this group, you have been assigned to a Group Leader who may wish to view your results. Your group leader is " & session("groupleader") &"."
		info_group(13) = "By default, the Group Leader is given the permission to view your results.  Nevertheless, the Connective Leadership Institute (CLI) protects the right of all users to keep their results private from their Group Leader, if desired."
		info_group(14) = "<font class='fontLarge'><b>" & pageTitle2 & "</b></font>"
		info_group(15) = "Take the A-ASI"
		info_group(16) = "Take the A-OASI"
		info_group(17) = "Take the ASSET-T"
		info_group(18) = "Take the ASSET-P"
		info_group(19) = "This group is set up as an ASI360 Feedback Group."
		info_group(20) = "This group is set up as an A-ASI360 Feedback Group."
		info_group(21) = "Focal Person: "
		info_group(22) = "You are the focal person of this group and should take this Assessment."
		info_group(23) = "You are the focal person and have already taken the Assessment."
		info_group(24) = "Click HERE if you wish to logout of this Assessment."
		info_group(25) = "Take the Focal Person Assessment"
		info_group(26) = "The Assessment you are about to complete will be a 360&deg; Feedback Group Evaluator Assessment."
		info_group(27) = "The Assessment you completed was a 360&deg; Feedback Group Evaluator Assessment."
		info_group(28) = "The Assessment you are about to complete will be an A-360&deg; Feedback Group Evaluator Assessment."
		info_group(29) = "The Assessment you completed was an A-360&deg; Feedback Group Evaluator Assessment."
		info_group(30) = "You entered an email address that does not match the focal person's email taking the inventory. You entered email: "
		info_group(31) = ". If you mistyped your email address, please re-enter it. If not, please click the link above to logout of this assessment."
		info_group(32) = "You must complete the ASI before you can take the OASI."
		info_group(33) = "You must wait a minimum of 3 days after finishing the ASI before taking the OASI."
		info_group(34) = "You must complete the ASI before you can take the A-ASI."
		info_group(35) = "You must wait a minimum of 3 days after finishing the ASI before taking the A-ASI."
	else
		for c = 1 to textCount
			info_group(c) = imgOpen & "/info_group_" & c & imgClose
		next
		
		info_group(1) = info_group(1) & "<br>" & session("groupCode") & ", " & session("groupName") & "."
	end if ' session("language") = "usa"

'	dim submitted

'	session("invEmail") = checkNull(request.form("email"),50) & ""
'	session("invEmail") = trim(session("invEmail") & "")
'	submitted = request.form("submitted") & ""
'	session("lblVersion") = request.form("lblVersion") & ""
%>
<html>
<head>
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
</head>

<body>

<!--#include virtual='/ssi/banner.asp'-->

<!--<p align='center'>session("language")=<%=session("language")%></p>-->

<form name="infoForm" method='post' action="info_group.asp">
<div align="center"><center>
<table class='tableStyle2m' border="0" width="700" cellspacing="0" cellpadding="2">
  <tr>
<%
	for c = 1 to colSpan
		Response.Write("	<td><img src='../images/spacer.gif' height='1' width='" & tableWidth/colSpan & "'></td>" & chr(10))
	next
%></tr>
<%
	ASIlblVersion = "13R" ' default
	asiImageName = "lbl_asi.gif"
	aspAsiImageName = "lbl_A-ASI.png"

	if session("groupTypeID") = 2 then ' 360 feedback group
		if session("asplogin")=true then
			Response.Write("<tr><td colspan='" & colSpan & "'><b>Group " & session("groupCode") & " is set up as an  A-ASI360&deg; Feedback Group.</b><br>&nbsp;</td></tr>" & chr(10))
			focusGroupType = getAsp360userStatus(session("groupCode")) ' -1=error, 0=no ASI, 1=ASI on file
			'response.write "<br><font color='orange'>Asp360FPStatus=" & focusGroupType & ", ASPfp=" & session("aspfocalPerson") & "</font>":response.end 'jwdel
 		else
			Response.Write("<tr><td colspan='" & colSpan & "'><b>Group " & session("groupCode") & " is set up as an ASI360&deg; Feedback Group.</b><br>&nbsp;</td></tr>" & chr(10))
			focusGroupType = get360userStatus(session("groupCode")) ' -1=error, 0=no ASI, 1=ASI on file
			'response.write "<br><font color='orange'>360FPStatus=" & focusGroupType & ", fp=" & session("focalPerson") & "</font>":response.end 'jwdel
 		end if
		
		Response.Write("<tr><td colspan='" & colSpan & "'><b>")
		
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
				Response.Write(info_group(21)&"<b><font size='+1'>" & session("focalPersonName") & "</font></b><br>"&info_group(22))
			
			case -1 ' error
				Response.Write("<font size='+1' color='red'>There was an error determining the focal person. Please contact the institute.</font>")
				session("asiAllowed") = false ' remove the links
				session("aspAsiAllowed") = false ' remove the links
				
			case -2 ' focal person needs to take inventory before evaluator
				Response.Write("<font size='+1' color='red'>The focal person has not taken the assessment.</font><br>Please try again later.")
				session("asiAllowed") = false ' remove the links
				session("aspAsiAllowed") = false ' remove the links
			
			case -3 ' focal person already took inventory
				Response.Write("<font size='+1' color='red'>" & info_group(21) & "<b>" & session("focalPersonName") & "</b><br>"&info_group(23)&"</font>")
				session("asiAllowed") = false ' remove the links
				session("aspAsiAllowed") = false ' remove the links
			
			case else ' gender specific evaluator ASI
			'response.write "<br><font color='orange'>fp=" & session("focalPerson") & ", ASPfp=" & session("aspfocalPerson") & ", fgt=" & focusGroupType & ", submitted=" & submitted & ", testFocalPerson=" & tstFocalPerson & "</font>":response.end 'jwdel
				rstr = info_group(21) & "<b><font size='+1'>" & session("focalPersonName") & "</font></b>"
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
				info_group(3) = "Take the Evaluator Assessment"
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
		if focusGroupType <> -4 and tstFocalPerson=1 then 'focal person has taken assessment
			Response.Write("<br>Click <a href='../ssi/reset_sessions.asp?redirecturl=../instruments/login_inventory.asp?task=logout' class='linkMed' style='color:#0000ff;'>HERE</a>&nbsp;to logout of this assessment.")
		else
			Response.Write("<br>Click <a href='../ssi/reset_sessions.asp?redirecturl=../instruments/login_inventory.asp?task=logout' class='linkMed'>HERE</a> if you wish to logout of this assessment.")
		end if
		
		Response.Write("</b></td></tr>" & chr(10) & "<tr><td colspan='" & colSpan & "'>&nbsp;</td></tr>" & chr(10))
	else
		'output non-360 errors
	end if
%>
<!--
  <tr>
    <td colspan="<%=colSpan%>" valign="middle" class="fontLarge"><img src="../images/logo_inventories.gif" border="0" width="100" height="100" valign="top" align="left" hspace="16">&nbsp;<br><%=info_group(1)%><br>&nbsp;<% if session("asiAllowed") = true or session("aspAsiAllowed") = true then %><br><%if focusGroupType <> -4 and tstFocalPerson=1 then%>&nbsp;<%else%><%=info_group(2)%><%end if%></td><%end if%>
  </tr>
-->
  <tr>
    <td colspan="<%=colSpan%>" valign="middle" class="fontLarge">
		<img src="../images/logo_inventories.gif" border="0" width="100" height="100" valign="top" align="left" hspace="16">
		&nbsp;<br><%=info_group(1)%>
		<br>&nbsp;
<%'response.write "<b><font color='orange'>focusGroupType=" & focusGroupType & ", tstFocalPerson=" & tstFocalPerson & "</font>" 'jwdel %>		
		<%if focusGroupType <> -4 and focusGroupType <> 0 and tstFocalPerson=1 then%>
			<br>&nbsp;
		<%else%>
			<br><%=info_group(8)%>&nbsp;<input class="editFormTextFormat" name="email" id="email" size="25" value="<%=session("invEmail")%>">
			<%if (S1OKF = "-1" or S1OKFS = "-1") and validateEmail(session("invEmail")) then%>
				<br><span style="color:#ff0000;"><i><%=info_group(30)%> <%'a different focal person with a different email address has already completed section 1%>
				<%=session("invEmail") & info_group(31)%></i></span>
			<%end if%>
			<%if not validateEmail(session("invEmail")) then%>
				<%if replace(session("invEmail")," ","") = "" then%>
					<%if submitted = "1" then%>
					&nbsp;<font color="red"><%=info_group(9)%></font>
					<%end if%>
				<%else%>
					&nbsp;<font color="red"><%=info_group(10)%></font>
				<%end if%>
				<%
				session("invEmail") = ""
				session("lblVersion") = ""
				%>
			<%end if%>
		<%end if%>
		<%if haloErr > 0 and replace(session("invEmail")," ","") <> "" then%>
			<br><span style="color:#ff0000;"><i><%=info_group(haloErr)%>
			<%if haloErr = 33 or haloErr = 35 then%>
				<br>Days since ASI finished: <%=DateDiff("d",doneWith2and3, DateValue(Now()))%>
				<br>ASI finished: <%=doneWith2and3%>
			<%end if%>
			<%if haloErr = 32 or haloErr = 34 then%>
				<br>Error code: <%=session("tmpresult")%>
			<%end if%>
			</i></span>
		<%end if%>
		<br>&nbsp;<br><%if focusGroupType <> -4 and tstFocalPerson=1 then%>&nbsp;<%else%><%=info_group(2)%><%end if%>
	</td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
  <tr>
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
			<td width='<%=tableWidth/colSpan%>' align='middle'><a href='javascript:void(0);' onclick='imgSubmit("<%=ASIlblVersion%>");'><img src='../images/<%=asiImageName%>' alt='<%=replace(info_group(3),"'","")%>' border='0' width='180' height='124'></a><br>
			<img src='../images/nav_dot.gif' border='0' width='10' height='18'>&nbsp;<a href='javascript:void(0);' class='linkMed' onclick='imgSubmit("<%=ASIlblVersion%>");'><%=info_group(3)%></a>&nbsp;<img src='../images/nav_dot.gif' border='0' width='10' height='18'></td>
		<%end if%>
	<%end if
	
	if session("oasiAllowed") then
		actr=actr+1
		Response.Write("	<td width='" & tableWidth/colSpan & "' align='middle'><a href='javascript:void(0);' onclick='imgSubmit(""13O"");'><img src='../images/lbl_oasi.gif' alt='" & replace(info_group(4),"'","") & "' border='0' width='180' height='124'></a><br>")
		Response.Write("<img src='../images/nav_dot.gif' border='0' width='10' height='18'>&nbsp;<a href='javascript:void(0);' class='linkMed' onclick='imgSubmit(""13O"");'>" & info_group(4) & "</a>&nbsp;<img src='../images/nav_dot.gif' border='0' width='10' height='18'></td>" & chr(10))
	end if
	
	if session("assetAllowed") then
		actr=actr+1
		Response.Write("	<td width='" & tableWidth/colSpan & "' align='middle'><a href='javascript:void(0);' onclick='imgSubmit(""13A"");'><img src='../images/lbl_asset.gif' alt='" & replace(info_group(5),"'","") & "' border='0' width='180' height='124'></a><br>")
		Response.Write("<img src='../images/nav_dot.gif' border='0' width='10' height='18'>&nbsp;<a href='javascript:void(0);' class='linkMed' onclick='imgSubmit(""13A"");'>" & info_group(5) & "</a>&nbsp;<img src='../images/nav_dot.gif' border='0' width='10' height='18'></td>" & chr(10))
	end if
	
	if session("assetTaskAllowed") then
		actr=actr+1
		Response.Write("	<td width='" & tableWidth/colSpan & "' align='middle'><a href='javascript:void(0);' onclick='imgSubmit(""13TA"");'><img src='../images/lbl_asset.gif' alt='" & replace(info_group(17),"'","") & "' border='0' width='180' height='124'></a><br>")
		Response.Write("<img src='../images/nav_dot.gif' border='0' width='10' height='18'>&nbsp;<a href='javascript:void(0);' class='linkMed' onclick='imgSubmit(""13TA"");'>" & info_group(17) & "</a>&nbsp;<img src='../images/nav_dot.gif' border='0' width='10' height='18'></td>" & chr(10))
	end if
	
	if session("assetPosAllowed") then
		actr=actr+1
		Response.Write("	<td width='" & tableWidth/colSpan & "' align='middle'><a href='javascript:void(0);' onclick='imgSubmit(""13PA"");'><img src='../images/lbl_asset.gif' alt='" & replace(info_group(18),"'","") & "' border='0' width='180' height='124'></a><br>")
		Response.Write("<img src='../images/nav_dot.gif' border='0' width='10' height='18'>&nbsp;<a href='javascript:void(0);' class='linkMed' onclick='imgSubmit(""13PA"");'>" & info_group(18) & "</a>&nbsp;<img src='../images/nav_dot.gif' border='0' width='10' height='18'></td>" & chr(10))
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
			<td width='<%=tableWidth/colSpan%>' align='middle'><a href='javascript:void(0);' onclick='imgSubmit("<%=ASIlblVersion%>");'><img src='../images/<%=aspAsiImageName%>' alt='<%=replace(info_group(15),"'","")%>' border='0' width='180' height='124'></a><br>
			<img src='../images/nav_dot.gif' border='0' width='10' height='18'>&nbsp;<a href='javascript:void(0);' class='linkMed' onclick='imgSubmit("<%=ASIlblVersion%>");'><%=info_group(15)%></a>&nbsp;<img src='../images/nav_dot.gif' border='0' width='10' height='18'></td>
		<%end if%>
	<%end if
	
	if session("aspOasiAllowed") then
		if actr=3 then
			actr=1
			response.write("</tr><tr>")
		else
			actr=actr+1
		end if
		Response.Write("	<td width='" & tableWidth/colSpan & "' align='middle'><a href='javascript:void(0);' onclick='imgSubmit(""13AO"");'><img src='../images/lbl_A-OASI.png' alt='<" & replace(info_group(16),"'","") & "' border='0' width='180' height='124'></a><br>")
		Response.Write("<img src='../images/nav_dot.gif' border='0' width='10' height='18'>&nbsp;<a href='javascript:void(0);' class='linkMed' onclick='imgSubmit(""13AO"");'>" & info_group(16) & "</a>&nbsp;<img src='../images/nav_dot.gif' border='0' width='10' height='18'></td>" & chr(10))
	end if
	
	if session("groupTypeID")=2 then
		if actr=3 then
			actr=1
			response.write("</tr><tr>")
		else
			actr=actr+1
		end if
		if session("asplogin") and session("aspfocalPerson")=0 then
			%>
			<td width='<%=tableWidth/colSpan%>' align='middle'><a href='javascript:void(0);' onclick='imgSubmit("<%=ASIlblVersion%>");'><img src='../images/<%=aspAsiImageName%>' alt='<%=replace(info_group(15),"'","")%>' border='0' width='180' height='124'></a><br>
			<img src='../images/nav_dot.gif' border='0' width='10' height='18'>&nbsp;<a href='javascript:void(0);' class='linkMed' onclick='imgSubmit("<%=ASIlblVersion%>");'><%=info_group(15)%></a>&nbsp;<img src='../images/nav_dot.gif' border='0' width='10' height='18'></td>
			<%
		elseif not session("asplogin") and session("focalPerson")=0 then
			%>
			<td width='<%=tableWidth/colSpan%>' align='middle'><a href='javascript:void(0);' onclick='imgSubmit("<%=ASIlblVersion%>");'><img src='../images/<%=asiImageName%>' alt='<%=replace(info_group(3),"'","")%>' border='0' width='180' height='124'></a><br>
			<img src='../images/nav_dot.gif' border='0' width='10' height='18'>&nbsp;<a href='javascript:void(0);' class='linkMed' onclick='imgSubmit("<%=ASIlblVersion%>");'><%=info_group(3)%></a>&nbsp;<img src='../images/nav_dot.gif' border='0' width='10' height='18'></td>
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
					if haloErr=0 then
	'response.write "<br>instrument info_grp section1OK=" & session("section1OK"):response.end 'jwdel
					call saveTmpInstrumentsData() 'save the session variables
	'response.write "redirecting to instrument.asp, lbl=" & session("lblVersion"): response.end
					response.redirect("instrument.asp?lblVersion=" & session("lblVersion"))
					end if
				end if
			end if
			if S1OKF = "-1" or S1OKFS = "-1" then
				'a different focal person with a different email address has already completed section 1
			else
				if haloErr = 0 then response.redirect("login_inventory.asp?task=logout")
			end if
		end if
	end if
%>
</tr>
</table>
</center></div>

<div align="center"><center>
<table class='tableStyle2m' border="0" cellpadding="2" cellspacing="0" width="700">
  <tr>
	<td><img src="images/spacer.gif" height="1" width="50"></td>
	<td><img src="images/spacer.gif" height="1" width="50"></td>
	<td><img src="images/spacer.gif" height="1" width="500"></td>
  </tr>
<tr>
	<td align="left" colspan="3"><div id='divSubBtn' align='center'><%=info_group(14)%></div><img src="../images/logo_inventories.gif" width="100" height="100" border='0' style="float:left; clear:both; margin-right:5px;"><%=info_group(12)%><br>&nbsp;<br><%=info_group(13)%><br>&nbsp;<br></td>
    </tr>
  <tr>
	<td colspan="3"><%=info_group(11)%><br>&nbsp;</td>
  </tr>
</table>
</center></div>

<input type="hidden" name="submitted" value="1">
<input type="hidden" name="lblVersion" value='<%=session("lblVersion")%>'>
</form>

<p align="center" class="fontMed"><%=info_group(7)%></p>
<script type="text/javascript">
	function imgSubmit(lblver) {
		lblver=lblver + '';
		document.infoForm.lblVersion.value = lblver;
		document.infoForm.submit();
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
<!--#include virtual='/ssi/footer.asp'-->

</body>
</html>

<%
	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>
	<!--#include virtual='/ssi/dbconn.asp'-->
	<!--#include virtual='/ssi/functions_formatting.asp'-->
	<!--#include virtual='/ssi/functions_extras.asp'-->
	<!--#include virtual='/ssi/userInvArchive.asp'-->
<%
'	+++++	Define page vars
	frameName = "log2"
	dim deletedGroup: deletedGroup="0"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	function checkDupListings(userField,userName,passwordField,password)	
		checkDupListings=false
		SQL = "SELECT info.groupCode FROM log.info WHERE (" & userField & " = '" & userName & "') AND (" & passwordField & " = '" & password & "') AND groupCode <> " & groupCode
		rsDB.Open SQL, logConn,0,1
		if not rsDB.BOF and not rsDB.EOF then ' user/pass combo exists
			eCode = eCode & "," & ecd' new record, no duplicates allowed
			checkDupListings=true
		end if
		rsDB.Close
	end function
	
	if Request.QueryString("task") = "remove" then ' remove selected item(s)
		for c = 1 to Request.Form.Count ' Search form for items to delete
			ID = Request.Form.Item(c) ' ID=groupCode
	'		Response.Write("<br>ID=" & ID )
			if isNumeric(ID) and inStr(Request.Form.key(c),"box") > 0 and session("adminAccess") then
				SQL = "SELECT contact.groupCode FROM instruments.contact WHERE (lblVersion='13R' OR lblVersion='13O' or lblVersion='13AR' OR lblVersion='13AO' or lblVersion='13EF' OR lblVersion='13EM' OR lblVersion='13AEF' OR lblVersion='13AEM') AND activeRecord=1  AND groupCode = " & ID
				rsDB.Open SQL, instConn,0,1
				if not rsDB.BOF and not rsDB.EOF then ' records using this group exist
					rsDB.Close
					Set rsDB = Nothing
					Response.Redirect("log.asp?msgCode=6&search=hold&eCodeInfo=" & ID ) ' use eCodeInfo to pass groupCode
					else' delete the group log account
						rsDB.Close
		'				Only de-activate group log accounts - 3/28/2005
						rsDB.Open "UPDATE log.info SET activeRecord=0, dateUpdated='" & formatDate(date()) & "' WHERE groupCode=" & ID, logConn, 0, 1
		'				Save adminID with deleted record
						rsDB.Open "UPDATE log.info SET deletedByAdminID=" & session("adminID") & ",dateDeleted='" & formatDate(date()) & "' WHERE groupCode=" & ID, logConn, 0, 1
						delCount = delCount + 1
						Set rsDB = Nothing
						Response.Redirect( frameName & ".asp?msgCode=4&search=hold&delCount=" & delCount )
				end if
			end if
		next
		
		if not session("adminAccess") then ' not a webmaster
			Set rsDB = Nothing
			Response.Redirect("log.asp?msgCode=7")
		end if
		
	end if ' task = "remove"
	
	logID = Request.QueryString("logID") ' 0 if a new record
	if logID = "" or not isNumeric(logID) then Response.Redirect(frameName & ".asp?msgCode=1&search=hold")
	logID = cInt(logID)
	
	ID = checkNull(Request.Form("ID"),"longInt") ' group leader account.ID
	cID = checkNull(Request.Form("cID"),"longInt") ' group request lead account.ID
	dateAdded = checkNull(Request.Form("dateAdded"),"date")
	dateUpdated = checkNull(Request.Form("dateUpdated"),"date")
	activeRecord = checkNull(Request.Form("activeRecord"),"t/f")
	groupCode = checkNull(Request.Form("groupCode"),"int")
	orderTypeID = checkNull(Request.Form("orderTypeID"),"int")
	
	dateCollected = checkNull(Request.Form("dateCollected"),"date")
	dateClosed = checkNull(Request.Form("dateClosed"),"date")
	dateClosedChk = checkNull(Request.Form("dateClosedChk"),"date")
	dateEnd = checkNull(Request.Form("dateEnd"),"date")
	
	asiAllowed = checkNull(Request.Form("asiAllowed"),"t/f")
	oasiAllowed = checkNull(Request.Form("oasiAllowed"),"t/f")
	aspAsiAllowed = checkNull(Request.Form("aspAsiAllowed"),"t/f")
	aspOasiAllowed = checkNull(Request.Form("aspOasiAllowed"),"t/f")
	assetAllowed = checkNull(Request.Form("assetAllowed"),"t/f")
	assetTaskAllowed = checkNull(Request.Form("assetTaskAllowed"),"t/f")
	assetPosAllowed = checkNull(Request.Form("assetPosAllowed"),"t/f")
	resultsAccess = checkNull(Request.Form("resultsAccess"),"t/f")
	userPrivacy = checkNull(Request.Form("userPrivacy"),"t/f")
	asi360Allowed = checkNull(Request.Form("asi360Allowed"),"t/f")
	aspAsi360Allowed = checkNull(Request.Form("aspAsi360Allowed"),"t/f")
	haloEffect = checkNull(Request.Form("haloEffect"),"t/f")
	if haloEffect then haloEffect="y" else haloEffect="n"
	haloEffectAsi = checkNull(Request.Form("haloEffectAsi"),"t/f")
	if haloEffectAsi then haloEffectAsi="y" else haloEffectAsi="n"
	skipSect3 = checkNull(Request.Form("skipSect3"),"t/f")
	if skipSect3 then skipSect3="y" else skipSect3="n"
	groupName = checkNull(Request.Form("groupName"),100)

	leaderName = checkNull(capFirst(Request.Form("leaderName")),30) ' pass through
	leaderEmail = checkNull(Request.Form("leaderEmail"),50) ' pass through
	leaderPhone = checkNull(parsePhoneNum(Request.Form("leaderPhone")),30) ' pass through
	notes = checkNull(Request.Form("notes"),"memo")
	adminNotes = checkNull(Request.Form("adminNotes"),"memo")
	
	'groupTypeID = checkNull(Request.Form("groupTypeID"),"int")
	'groupTypeIDh = checkNull(Request.Form("groupTypeIDh"),"int")
	groupTypeID = Request.Form("groupTypeID")
	groupTypeIDh = Request.Form("groupTypeIDh")
	if not isNumeric(groupTypeID) or isNull(groupTypeID) or groupTypeID="" or groupTypeID < 1 or groupTypeID > 2 then groupTypeID = groupTypeIDh
	groupTypeID = cInt(groupTypeID)
	
	'asiUsers = checkNull(Request.Form("asiUsers"),"int")
	asiUsersh = checkNull(Request.Form("asiUsersh"),"int")
	asiUsers = asiUsersh 'restored since "asiUsers" field can be disabled
	oasiUsers = checkNull(Request.Form("oasiUsers"),"int")
	'aspAsiUsers = checkNull(Request.Form("aspAsiUsers"),"int")
	aspAsiUsersh = checkNull(Request.Form("aspAsiUsersh"),"int")
	aspAsiUsers = aspAsiUsersh 'restored since "aspAsiUsers" field can be disabled
	aspOasiUsers = checkNull(Request.Form("aspOasiUsers"),"int")
	assetUsers = checkNull(Request.Form("assetUsers"),"int")
	assetTaskUsers = checkNull(Request.Form("assetTaskUsers"),"int")
	assetPosUsers = checkNull(Request.Form("assetPosUsers"),"int")
	asi360Users = checkNull(Request.Form("asi360Users"),"int")
	aspAsi360Users = checkNull(Request.Form("aspAsi360Users"),"int")
	
'	Counts display only - not editable - Calculated thru admin/tools_recalc.asp routine			
	asiCount = checkNull(Request.Form("asiCount"),"int")
	asiCountM = checkNull(Request.Form("asiCountM"),"int")
	asiCountF = checkNull(Request.Form("asiCountF"),"int")
	'added nonbinary 01172020
	asiCountN = checkNull(Request.Form("asiCountN"),"int")
	asiCountU = checkNull(Request.Form("asiCountU"),"int")
	oasiCount = checkNull(Request.Form("oasiCount"),"int")
	aspAsiCount = checkNull(Request.Form("aspAsiCount"),"int")
	aspAsiCountM = checkNull(Request.Form("aspAsiCountM"),"int")
	aspAsiCountF = checkNull(Request.Form("aspAsiCountF"),"int")
	aspAsiCountU = checkNull(Request.Form("aspAsiCountU"),"int")
	aspOasiCount = checkNull(Request.Form("aspOasiCount"),"int")
	assetCount = checkNull(Request.Form("assetCount"),"int")
	assetTaskCount = checkNull(Request.Form("assetTaskCount"),"int")
	assetPosCount = checkNull(Request.Form("assetPosCount"),"int")
	asi360Count = checkNull(Request.Form("asi360Count"),"int")
	asi360CountM = checkNull(Request.Form("asi360CountM"),"int")
	asi360CountF = checkNull(Request.Form("asi360CountF"),"int")
	asi360CountU = checkNull(Request.Form("asi360CountU"),"int")
	aspAsi360Count = checkNull(Request.Form("aspAsi360Count"),"int")
	aspAsi360CountM = checkNull(Request.Form("aspAsi360CountM"),"int")
	aspAsi360CountF = checkNull(Request.Form("aspAsi360CountF"),"int")
	aspAsi360CountU = checkNull(Request.Form("aspAsi360CountU"),"int")
	
	'response.write "<!--" 'jwdbug
	'response.write "<br><font color='orange'><b>groupTypeID=</b>" & groupTypeID & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>asiAllowed=</b>" & asiAllowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>oasiAllowed=</b>" & oasiAllowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>aspAsiAllowed=</b>" & aspAsiAllowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>aspOasiAllowed=</b>" & aspOasiAllowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>assetAllowed=</b>" & assetAllowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>assetTaskAllowed=</b>" & assetTaskAllowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>assetPosAllowed=</b>" & assetPosAllowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>asi360Allowed=</b>" & asi360Allowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>aspAsi360Allowed=</b>" & aspAsi360Allowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>asi360Users=</b>" & asi360Users & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>aspAsi360Users=</b>" & aspAsi360Users & "</font>" 'jwdbug
	'response.end 'jwdbug
	'response.write "-->"
				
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

	formUsed = checkNull(Request.Form("formUsed"),20)
	coverSheet = checkNull(Request.Form("coverSheet"),"t/f")
	extraDemog = checkNull(Request.Form("extraDemog"),"t/f")
	codeSheet = checkNull(Request.Form("codeSheet"),"t/f")
	printoutFile = checkNull(Request.Form("printoutFile"),"t/f")
	
	deletedByAdminID = checkNull(Request.Form("deletedByAdminID"),"int")
	dateDeleted = checkNull(Request.Form("dateDeleted"),"date")

	userName = LCase(checkNull(Request.Form("userName"),50))
	password = LCase(checkNull(Request.Form("password"),50))
	aspasiuserName = LCase(checkNull(Request.Form("aspasiuserName"),50))
	aspasipassword = LCase(checkNull(Request.Form("aspasipassword"),50))
	assetTaskUsername = LCase(checkNull(Request.Form("assetTaskUsername"),50))
	assetTaskPassword = LCase(checkNull(Request.Form("assetTaskPassword"),50))
	assetPosUsername = LCase(checkNull(Request.Form("assetPosUsername"),50))
	assetPosPassword = LCase(checkNull(Request.Form("assetPosPassword"),50))
	fpUserName = LCase(checkNull(Request.Form("fpUserName"),50))
	fpPassword = LCase(checkNull(Request.Form("fpPassword"),50))
	aspfpUserName = LCase(checkNull(Request.Form("aspfpUserName"),50))
	aspfpPassword = LCase(checkNull(Request.Form("aspfpPassword"),50))
	aspuserName = LCase(checkNull(Request.Form("aspuserName"),50))
	asppassword = LCase(checkNull(Request.Form("asppassword"),50))
	
'	If this is not an admin logged in, restrict Certified Practitioners to one group
	if not session("adminAccess") and session("groupCode") <> groupCode then Response.Redirect("menu_group_leader.asp?msgCode=1")

For Each item In Request.Form
    Response.Write item & ": " & Request.Form(item) & "<BR />"
Next

	response.end


'	++++++++++++++++++++  start form validaton  +++++++++++++++++++++++++++
	eCode = ""
	
	if not isNumeric(groupTypeID) then ' error, set default
		groupTypeID = 1 ' regular study group
	else
	'response.write "<br><font color='orange'><b>groupTypeID=</b>" & groupTypeID & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>asiAllowed=</b>" & asiAllowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>oasiAllowed=</b>" & oasiAllowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>aspAsiAllowed=</b>" & aspAsiAllowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>aspOasiAllowed=</b>" & aspOasiAllowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>assetAllowed=</b>" & assetAllowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>assetTaskAllowed=</b>" & assetTaskAllowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>assetPosAllowed=</b>" & assetPosAllowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>asi360Allowed=</b>" & asi360Allowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>aspAsi360Allowed=</b>" & aspAsi360Allowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>asi360Users=</b>" & asi360Users & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>aspAsi360Users=</b>" & aspAsi360Users & "</font>" 'jwdbug
	
		if groupTypeID = 2 then ' auto settings for 360 study groups
'			asiAllowed = false
			oasiAllowed = false
			assetAllowed = false
			assetTaskAllowed = false
			assetPosAllowed = false
'			aspAsiAllowed = false
			aspOasiAllowed = false
'			asi360Allowed = false
'			aspAsi360Allowed = false

			if asi360Allowed then asiAllowed = true
			if asiAllowed then asi360Allowed = true
			if (isnull(asiUsers) or asiUsers < 1) and asiAllowed then asiUsers = 1
			if (isnull(asi360Users) or asi360Users < 1) and asi360Allowed then asi360Users = 1
			if asi360Count > 0 and (isnull(asi360Users) or asi360Users < 1) then asi360Users = asi360Count
			if asiCount > 0 and (isnull(asiUsers) or asiUsers < 1) then asiUsers = asiCount
			if asi360Users > 0 then
				asiAllowed = true
				asi360Allowed = true
				asiUsers = 1
			end if

			if aspAsi360Allowed then aspAsiAllowed = true
			if aspAsiAllowed then aspAsi360Allowed = true
			if (isnull(aspAsiUsers) or aspAsiUsers < 1) and aspAsiAllowed then aspAsiUsers = 1
			if (isnull(aspAsi360Users) or aspAsi360Users < 1) and aspAsi360Allowed then aspAsi360Users = 1
			if aspAsi360Count > 0 and (isnull(aspAsi360Users) or aspAsi360Users < 1) then aspAsi360Users = aspAsi360Count
			if aspAsiCount > 0 and (isnull(aspAsiUsers) or aspAsiUsers < 1) then aspAsiUsers = aspAsiCount
			if aspAsi360Users > 0 then
				aspAsiAllowed = true
				aspAsi360Allowed = true
				aspAsiUsers = 1
			end if
	'		resultsAccess = false
		end if
	end if
	
	'response.write "<br><font color='orange'><b>groupTypeID=</b>" & groupTypeID & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>asiAllowed=</b>" & asiAllowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>oasiAllowed=</b>" & oasiAllowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>aspAsiAllowed=</b>" & aspAsiAllowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>aspOasiAllowed=</b>" & aspOasiAllowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>assetAllowed=</b>" & assetAllowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>assetTaskAllowed=</b>" & assetTaskAllowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>assetPosAllowed=</b>" & assetPosAllowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>asi360Allowed=</b>" & asi360Allowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>aspAsi360Allowed=</b>" & aspAsi360Allowed & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>asiUsers=</b>" & asiUsers & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>aspAsiUsers=</b>" & aspAsiUsers & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>asi360Users=</b>" & asi360Users & "</font>" 'jwdbug
	'response.write "<br><font color='orange'><b>aspAsi360Users=</b>" & aspAsi360Users & "</font>" 'jwdbug
	'response.end 'jwdbug
	
	if not isNumeric(groupCode) then eCode = "1"
	if isNumeric(groupCode) then
		groupCode = cInt(groupCode)
		if groupCode < 1 or groupCode > 9999 then eCode = "1"
		if logID = 0 then ' new record - verify new group code does not exist
			SQL = "SELECT info.logID, info.groupName FROM log.info WHERE (groupCode = " & groupCode & ")"
'			Response.Write("SQL=" & SQL )
			rsDB.Open SQL, logConn, 1, 3
			if not rsDB.BOF and not rsDB.EOF then
				eCode = eCode & ",3"' group code exists
				eCodeInfo = groupCode
			end if
			rsDB.Close
		end if ' logID <> groupCode		
	end if

	if notValid(groupName,5) then eCode = eCode & ",2"

	if isNull(dateCollected) then eCode = eCode & ",5"
	if groupTypeID <> 2 then
'		if oasiUsers > asiUsers then eCode = 18
		if asiUsers = 0 and oasiUsers = 0 and assetTaskUsers = 0 and assetPosUsers = 0 and aspAsiUsers = 0 and aspOasiUsers = 0 then eCode = 40
	else 'grp360
		if len(fpinfo) > 250 then
			eCode = 28 ' text too long
		end if
		if len(aspfpinfo) > 250 then
			eCode = 29 ' text too long
		end if
		if asi360Users > 0 and isNull(fpgender) then eCode = 30
		if aspAsi360Users > 0 and isNull(aspfpgender) then eCode = 31
		if asi360Users > 0 and fpage < 18 then eCode = 32
		if aspAsi360Users > 0 and aspfpage < 18 then eCode = 33
		if asi360Users > 0 and isNull(fpage) then eCode = 32
		if aspAsi360Users > 0 and isNull(aspfpage) then eCode = 33
		if asi360Users > 0 and isNull(fplastName) then eCode = 35
		if aspAsi360Users > 0 and isNull(aspfplastName) then eCode = 37
		if asi360Users > 0 and isNull(fpfirstName) then eCode = 34
		if aspAsi360Users > 0 and isNull(aspfpfirstName) then eCode = 36
		if asi360Users < 1 and aspAsi360Users < 1 then eCode = 38
		if isNull(asi360Users) and isNull(aspAsi360Users) then eCode = 39
		if (not isNull(fpfirstName) or not isNull(fplastName)) and asi360Users <= 0 then eCode=41
		if (not isNull(aspfpfirstName) or not isNull(aspfplastName)) and aspAsi360Users <= 0 then eCode=42
	end if
	
	
'	++++++++++++++++++++  end validaton  ++++++++++++++++++++++++++++++++++

	'response.write "<br><font color='orange'><b>eCode=</b>" & eCode & "</font>" 'jwdbug
	'response.end 'jwdbug
	if eCode = "" then ' no errors
'	response.write "<br><font color='orange'><b>aspfpUserName=</b>" & fpUserName & "</font>" 'jwdbug
'	response.write "<br><font color='orange'><b>aspfpPassword=</b>" & fpPassword & "</font>" 'jwdbug
'	response.write "<br><font color='orange'><b>aspuserName=</b>" & userName & "</font>" 'jwdbug
'	response.write "<br><font color='orange'><b>asppassword=</b>" & password & "</font>" 'jwdbug
'	response.write "<br><font color='orange'><b>fpUserName=</b>" & fpUserName & "</font>" 'jwdbug
'	response.write "<br><font color='orange'><b>fpPassword=</b>" & fpPassword & "</font>" 'jwdbug
'	response.write "<br><font color='orange'><b>userName=</b>" & userName & "</font>" 'jwdbug
'	response.write "<br><font color='orange'><b>password=</b>" & password & "</font>" 'jwdbug
'	response.end 'jwdbug
		'asi / oasi

'		+++++++++++++++++++  generate usernames and passwords for assessments  ++++++++++++++++
		if not asi360Allowed and (asiAllowed or oasiAllowed) then
			userName = checkNull(lCase(Request.Form("userName")),15) & ""
			password = checkNull(lCase(Request.Form("password")),15) & ""
			
			if (userName <> "" and not isNull(userName)) and (userName=aspasiuserName or userName=assetTaskUsername or userName=assetPosUsername or userName=fpUserName or userName=aspfpUserName or userName=aspuserName) then userName=""		
			if (password <> "" and not isNull(password)) and (password=aspasipassword or password=assetTaskPassword or password=assetPosPassword or password=fpPassword or password=aspfpPassword or password=asppassword) then password=""
			
			if (logID = 0 or userName = "" or password = "") then
				if userName = "" then userName = groupCode&"" & "g"
				if password = "" then password = checkNull(lCase(generateRandomString(10,15)),15)
			
				if (userName <> "" and not isNull(userName)) and (userName=aspasiuserName or userName=assetTaskUsername or userName=assetPosUsername or userName=fpUserName or userName=aspfpUserName or userName=aspuserName) then
				  if userName=aspasiuserName then aspasiusername=""
				  if userName=assetTaskUsername then assetTaskUsername=""
				  if userName=assetPosUsername then assetPosUsername=""
				  if userName=fpUserName then fpUserName=""
				  if userName=aspfpUserName then aspfpUserName=""
				  if userName=aspuserName then aspuserName=""
				end if
				if (password <> "" and not isNull(password)) and (password=aspasipassword or password=assetTaskPassword or password=assetPosPassword or password=fpPassword or password=aspfpPassword or password=asppassword) then password="-9999"
				
				do while checkDupListings("userName",userName,"password",password) or password = "-9999"
					password = checkNull(lCase(generateRandomString(10,15)),15)
					if (password <> "" and not isNull(password)) and (password=aspasipassword or password=assetTaskPassword or password=assetPosPassword or password=fpPassword or password=aspfpPassword or password=asppassword) then password="-9999"
				loop
			end if
		end if
		'aspAsi / asiOasi
		if not aspAsi360Allowed and (aspAsiAllowed or aspOasiAllowed) then
				
			if (aspasiuserName <> "" and not isNull(aspasiuserName)) and (userName=aspasiuserName or aspasiuserName=assetTaskUsername or aspasiuserName=assetPosUsername or aspasiuserName=fpUserName or aspasiuserName=aspfpUserName or aspasiuserName=aspuserName) then aspasiuserName=""		
			if (aspasipassword <> "" and not isNull(aspasipassword)) and (password=aspasipassword or aspasipassword=assetTaskPassword or aspasipassword=assetPosPassword or aspasipassword=fpPassword or aspasipassword=aspfpPassword or aspasipassword=asppassword) then aspasipassword=""

			aspasiuserName = checkNull(lCase(Request.Form("aspasiuserName")),15) & ""
			aspasipassword = checkNull(lCase(Request.Form("aspasipassword")),15) & ""

			if (logID = 0 or aspasiuserName = "" or aspasipassword = "") then
				if aspasiuserName = "" then aspasiuserName = groupCode&"" & "asp"
				if aspasipassword = "" then aspasipassword = checkNull(lCase(generateRandomString(10,15)),15)
			
				if (aspasiuserName <> "" and not isNull(aspasiuserName)) and (userName=aspasiuserName or aspasiuserName=assetTaskUsername or aspasiuserName=assetPosUsername or aspasiuserName=fpUserName or aspasiuserName=aspfpUserName or aspasiuserName=aspuserName) then
				  if userName=aspasiuserName then userName=""
				  if aspasiuserName=assetTaskUsername then assetTaskUsername=""
				  if aspasiuserName=assetPosUsername then assetPosUsername=""
				  if aspasiuserName=fpUserName then fpUserName=""
				  if aspasiuserName=aspfpUserName then aspfpUserName=""
				  if aspasiuserName=aspuserName then aspuserName=""
				end if
				if (aspasipassword <> "" and not isNull(aspasipassword)) and (password=aspasipassword or aspasipassword=assetTaskPassword or aspasipassword=assetPosPassword or aspasipassword=fpPassword or aspasipassword=aspfpPassword or aspasipassword=asppassword) then aspasipassword="-9999"
				
				do while checkDupListings("aspasiuserName",aspasiuserName,"aspasipassword",aspasipassword) or aspasipassword = "-9999"
					aspasipassword = checkNull(lCase(generateRandomString(10,15)),15)
					if (aspasipassword <> "" and not isNull(aspasipassword)) and (password=aspasipassword or aspasipassword=assetTaskPassword or aspasipassword=assetPosPassword or aspasipassword=fpPassword or aspasipassword=aspfpPassword or aspasipassword=asppassword) then aspasipassword="-9999"
				loop
			end if
		end if
		'assetTask
		if assetTaskAllowed then
				
			if (assetTaskUsername <> "" and not isNull(assetTaskUsername)) and (assetTaskUsername=aspasiuserName or userName=assetTaskUsername or assetTaskUsername=assetPosUsername or assetTaskUsername=fpUserName or assetTaskUsername=aspfpUserName or assetTaskUsername=aspuserName) then assetTaskUsername=""		
			if (assetTaskPassword <> "" and not isNull(assetTaskPassword)) and (assetTaskPassword=aspasipassword or password=assetTaskPassword or assetTaskPassword=assetPosPassword or assetTaskPassword=fpPassword or assetTaskPassword=aspfpPassword or assetTaskPassword=asppassword) then assetTaskPassword=""

			assetTaskUsername = checkNull(lCase(Request.Form("assetTaskUsername")),15) & ""
			assetTaskPassword = checkNull(lCase(Request.Form("assetTaskPassword")),15) & ""

			if (logID = 0 or assetTaskUsername = "" or assetTaskPassword = "") then
				if assetTaskUsername = "" then assetTaskUsername = groupCode&"" & "task"
				if assetTaskPassword = "" then assetTaskPassword = checkNull(lCase(generateRandomString(10,15)),15)
			
				if (assetTaskUsername <> "" and not isNull(assetTaskUsername)) and (assetTaskUsername=aspasiuserName or userName=assetTaskUsername or assetTaskUsername=assetPosUsername or assetTaskUsername=fpUserName or assetTaskUsername=aspfpUserName or assetTaskUsername=aspuserName) then
				  if assetTaskUsername=aspasiuserName then aspasiusername=""
				  if userName=assetTaskUsername then userName=""
				  if assetTaskUsername=assetPosUsername then assetPosUsername=""
				  if assetTaskUsername=fpUserName then fpUserName=""
				  if assetTaskUsername=aspfpUserName then aspfpUserName=""
				  if assetTaskUsername=aspuserName then aspuserName=""
				end if
				if (assetTaskPassword <> "" and not isNull(assetTaskPassword)) and (assetTaskPassword=aspasipassword or password=assetTaskPassword or assetTaskPassword=assetPosPassword or assetTaskPassword=fpPassword or assetTaskPassword=aspfpPassword or assetTaskPassword=asppassword) then assetTaskPassword="-9999"
				
				do while checkDupListings("assetTaskUsername",assetTaskUsername,"assetTaskPassword",assetTaskPassword) or assetTaskPassword = "-9999"
					assetTaskPassword = checkNull(lCase(generateRandomString(10,15)),15)
					if (assetTaskPassword <> "" and not isNull(assetTaskPassword)) and (assetTaskPassword=aspasipassword or password=assetTaskPassword or assetTaskPassword=assetPosPassword or assetTaskPassword=fpPassword or assetTaskPassword=aspfpPassword or assetTaskPassword=asppassword) then assetTaskPassword="-9999"
				loop
			end if
		end if
		'assetPos
		if assetPosAllowed then
				
			if (assetPosUsername <> "" and not isNull(assetPosUsername)) and (assetPosUsername=aspasiuserName or assetPosUsername=assetTaskUsername or userName=assetPosUsername or assetPosUsername=fpUserName or assetPosUsername=aspfpUserName or assetPosUsername=aspuserName) then assetPosUsername=""		
			if (assetPosPassword <> "" and not isNull(assetPosPassword)) and (assetPosPassword=aspasipassword or assetPosPassword=assetTaskPassword or password=assetPosPassword or assetPosPassword=fpPassword or assetPosPassword=aspfpPassword or assetPosPassword=asppassword) then assetPosPassword=""

			assetPosUsername = checkNull(lCase(Request.Form("assetPosUsername")),15) & ""
			assetPosPassword = checkNull(lCase(Request.Form("assetPosPassword")),15) & ""

			if (logID = 0 or assetPosUsername = "" or assetPosPassword = "") then
				if assetPosUsername = "" then assetPosUsername = groupCode&"" & "pos"
				if assetPosPassword = "" then assetPosPassword = checkNull(lCase(generateRandomString(10,15)),15)
			
				if (assetPosUsername <> "" and not isNull(assetPosUsername)) and (assetPosUsername=aspasiuserName or assetPosUsername=assetTaskUsername or userName=assetPosUsername or assetPosUsername=fpUserName or assetPosUsername=aspfpUserName or assetPosUsername=aspuserName) then
				  if assetPosUsername=aspasiuserName then aspasiusername=""
				  if assetPosUsername=assetTaskUsername then assetTaskUsername=""
				  if userName=assetPosUsername then userName=""
				  if assetPosUsername=fpUserName then fpUserName=""
				  if assetPosUsername=aspfpUserName then aspfpUserName=""
				  if assetPosUsername=aspuserName then aspuserName=""
				end if
				if (assetPosPassword <> "" and not isNull(assetPosPassword)) and (assetPosPassword=aspasipassword or assetPosPassword=assetTaskPassword or password=assetPosPassword or assetPosPassword=fpPassword or assetPosPassword=aspfpPassword or assetPosPassword=asppassword) then assetPosPassword="-9999"
				
				do while checkDupListings("assetPosUsername",assetPosUsername,"assetPosPassword",assetPosPassword) or assetPosPassword = "-9999"
					assetPosPassword = checkNull(lCase(generateRandomString(10,15)),15)
					if (assetPosPassword <> "" and not isNull(assetPosPassword)) and (assetPosPassword=aspasipassword or assetPosPassword=assetTaskPassword or password=assetPosPassword or assetPosPassword=fpPassword or assetPosPassword=aspfpPassword or assetPosPassword=asppassword) then assetPosPassword="-9999"
				loop
			end if
		end if
		'360
		if asi360Allowed then
				
			if (fpUserName <> "" and not isNull(fpUserName)) and (fpUserName=aspasiuserName or fpUserName=assetTaskUsername or fpUserName=assetPosUsername or userName=fpUserName or fpUserName=aspfpUserName or fpUserName=aspuserName) then fpUserName=""		
			if (fpPassword <> "" and not isNull(fpPassword)) and (fpPassword=aspasipassword or fpPassword=assetTaskPassword or fpPassword=assetPosPassword or password=fpPassword or fpPassword=aspfpPassword or fpPassword=asppassword) then fpPassword=""

			fpUserName = checkNull(lCase(Request.Form("fpUserName")),15) & ""
			fpPassword = checkNull(lCase(Request.Form("fpPassword")),15) & ""
			userName = checkNull(lCase(Request.Form("userName")),15) & ""
			password = checkNull(lCase(Request.Form("password")),15) & ""

			if (logID = 0 or fpUserName = "" or fpPassword = "" or userName = "" or password = "") then
				if fpUserName = "" then fpUserName = groupCode&"" & "focal"
				if fpPassword = "" then fpPassword = checkNull(lCase(generateRandomString(10,15)),15)
			
				if (fpUserName <> "" and not isNull(fpUserName)) and (fpUserName=aspasiuserName or fpUserName=assetTaskUsername or fpUserName=assetPosUsername or userName=fpUserName or fpUserName=aspfpUserName or fpUserName=aspuserName) then
				  if fpUserName=aspasiuserName then aspasiusername=""
				  if fpUserName=assetTaskUsername then assetTaskUsername=""
				  if fpUserName=assetPosUsername then assetPosUsername=""
				  if userName=fpUserName then userName=""
				  if fpUserName=aspfpUserName then aspfpUserName=""
				  if fpUserName=aspuserName then aspuserName=""
				end if
				if (fpPassword <> "" and not isNull(fpPassword)) and (fpPassword=aspasipassword or fpPassword=assetTaskPassword or fpPassword=assetPosPassword or password=fpPassword or fpPassword=aspfpPassword or fpPassword=asppassword) then fpPassword="-9999"
				
				do while checkDupListings("fpUserName",fpUserName,"fpPassword",fpPassword) or fpPassword = "-9999"
					fpPassword = checkNull(lCase(generateRandomString(10,15)),15)
					if (fpPassword <> "" and not isNull(fpPassword)) and (fpPassword=aspasipassword or fpPassword=assetTaskPassword or fpPassword=assetPosPassword or password=fpPassword or fpPassword=aspfpPassword or fpPassword=asppassword) then fpPassword="-9999"
				loop
				
				if userName = "" then userName = groupCode&"" & "eval"
				if password = "" then password = checkNull(lCase(generateRandomString(10,15)),15)
			
				if (userName <> "" and not isNull(userName)) and (userName=aspasiuserName or userName=assetTaskUsername or userName=assetPosUsername or userName=fpUserName or userName=aspfpUserName or userName=aspuserName) then
				  if userName=aspasiuserName then aspasiusername=""
				  if userName=assetTaskUsername then assetTaskUsername=""
				  if userName=assetPosUsername then assetPosUsername=""
				  if userName=fpUserName then fpUserName=""
				  if userName=aspfpUserName then aspfpUserName=""
				  if userName=aspuserName then aspuserName=""
				end if
				if (password <> "" and not isNull(password)) and (password=aspasipassword or password=assetTaskPassword or password=assetPosPassword or password=fpPassword or password=aspfpPassword or password=asppassword) then password="-9999"
				
				do while checkDupListings("userName",userName,"password",password) or password = "-9999"
					password = checkNull(lCase(generateRandomString(10,15)),15)
					if (password <> "" and not isNull(password)) and (password=aspasipassword or password=assetTaskPassword or password=assetPosPassword or password=fpPassword or password=aspfpPassword or password=asppassword) then password="-9999"
				loop
			end if
		end if
		'asp360
		if aspAsi360Allowed then
				
			if (aspfpUserName <> "" and not isNull(aspfpUserName)) and (aspfpUserName=aspasiuserName or aspfpUserName=assetTaskUsername or aspfpUserName=assetPosUsername or aspfpUserName=fpUserName or userName=aspfpUserName or aspfpUserName=aspuserName) then aspfpUserName=""		
			if (aspfpPassword <> "" and not isNull(aspfpPassword)) and (aspfpPassword=aspasipassword or aspfpPassword=assetTaskPassword or aspfpPassword=assetPosPassword or aspfpPassword=fpPassword or password=aspfpPassword or aspfpPassword=asppassword) then aspfpPassword=""

			aspfpUserName = checkNull(lCase(Request.Form("aspfpUserName")),15) & ""
			aspfpPassword = checkNull(lCase(Request.Form("aspfpPassword")),15) & ""
			aspuserName = checkNull(lCase(Request.Form("aspuserName")),15) & ""
			asppassword = checkNull(lCase(Request.Form("asppassword")),15) & ""

			if (logID = 0 or aspfpUserName = "" or aspfpPassword = "" or aspuserName = "" or asppassword = "") then
				if aspfpUserName = "" then aspfpUserName = groupCode&"" & "aspfocal"
				if aspfpPassword = "" then aspfpPassword = checkNull(lCase(generateRandomString(10,15)),15)
			
				if (aspfpUserName <> "" and not isNull(aspfpUserName)) and (aspfpUserName=aspasiuserName or aspfpUserName=assetTaskUsername or aspfpUserName=assetPosUsername or aspfpUserName=fpUserName or userName=aspfpUserName or aspfpUserName=aspuserName) then
				  if aspfpUserName=aspasiuserName then aspasiusername=""
				  if aspfpUserName=assetTaskUsername then assetTaskUsername=""
				  if aspfpUserName=assetPosUsername then assetPosUsername=""
				  if aspfpUserName=fpUserName then fpUserName=""
				  if userName=aspfpUserName then userName=""
				  if aspfpUserName=aspuserName then aspuserName=""
				end if
				if (aspfpPassword <> "" and not isNull(aspfpPassword)) and (aspfpPassword=aspasipassword or aspfpPassword=assetTaskPassword or aspfpPassword=assetPosPassword or aspfpPassword=fpPassword or password=aspfpPassword or aspfpPassword=asppassword) then aspfpPassword="-9999"
				
				do while checkDupListings("asiAsp360fpUserName",aspfpUserName,"asiAsp360fpPassword",aspfpPassword) or aspfpPassword = "-9999"
					aspfpPassword = checkNull(lCase(generateRandomString(10,15)),15)
					if (aspfpPassword <> "" and not isNull(aspfpPassword)) and (aspfpPassword=aspasipassword or aspfpPassword=assetTaskPassword or aspfpPassword=assetPosPassword or aspfpPassword=fpPassword or password=aspfpPassword or aspfpPassword=asppassword) then aspfpPassword="-9999"
				loop

				if (aspuserName <> "" and not isNull(aspuserName)) and (aspuserName=aspasiuserName or aspuserName=assetTaskUsername or aspuserName=assetPosUsername or aspuserName=fpUserName or aspuserName=aspfpUserName or userName=aspuserName) then aspuserName=""		
				if (asppassword <> "" and not isNull(asppassword)) and (asppassword=aspasipassword or asppassword=assetTaskPassword or asppassword=assetPosPassword or asppassword=fpPassword or asppassword=aspfpPassword or password=asppassword) then asppassword=""

				if aspuserName = "" then aspuserName = groupCode&"" & "aspeval"
				if asppassword = "" then asppassword = checkNull(lCase(generateRandomString(10,15)),15)

				if (aspuserName <> "" and not isNull(aspuserName)) and (aspuserName=aspasiuserName or aspuserName=assetTaskUsername or aspuserName=assetPosUsername or aspuserName=fpUserName or aspuserName=aspfpUserName or userName=aspuserName) then
				  if aspuserName=aspasiuserName then aspasiusername=""
				  if aspuserName=assetTaskUsername then assetTaskUsername=""
				  if aspuserName=assetPosUsername then assetPosUsername=""
				  if aspuserName=fpUserName then fpUserName=""
				  if aspuserName=aspfpUserName then aspfpUserName=""
				  if userName=aspuserName then userName=""
				end if
				if (asppassword <> "" and not isNull(asppassword)) and (asppassword=aspasipassword or asppassword=assetTaskPassword or asppassword=assetPosPassword or asppassword=fpPassword or asppassword=aspfpPassword or password=asppassword) then asppassword="-9999"

				do while checkDupListings("asiAsp360userName",aspuserName,"asiAsp360password",asppassword) or asppassword = "-9999"
					asppassword = checkNull(lCase(generateRandomString(10,15)),15)
					if (asppassword <> "" and not isNull(asppassword)) and (asppassword=aspasipassword or asppassword=assetTaskPassword or asppassword=assetPosPassword or asppassword=fpPassword or asppassword=aspfpPassword or password=asppassword) then asppassword="-9999"
				loop
			end if
		end if
'		+++++++++++++++++++  generate usernames and passwords for assessments  ++++++++++++++++
		
		'	Check for existing user/pass combo
		if asiAllowed or oasiAllowed or asi360Allowed or assetAllowed then
			SQL = "SELECT info.groupCode FROM log.info WHERE (userName = '" & userName & "') AND (password = '" & password & "') AND groupCode <> " & groupCode
			rsDB.Open SQL, logConn,0,1
			if not rsDB.BOF and not rsDB.EOF then ' user/pass combo exists
				eCode = eCode & ",4"' new record, no duplicates allowed
			end if
			rsDB.Close
		end if

		if aspAsiAllowed or aspOasiAllowed then
			SQL = "SELECT info.groupCode FROM log.info WHERE (aspasiuserName = '" & aspasiuserName & "') AND (aspasipassword = '" & aspasipassword & "') AND groupCode <> " & groupCode
			rsDB.Open SQL, logConn,0,1
			if not rsDB.BOF and not rsDB.EOF then ' user/pass combo exists
				eCode = eCode & ",13"' new record, no duplicates allowed
			end if
			rsDB.Close
		end if

		if assetTaskAllowed then
			SQL = "SELECT info.groupCode FROM log.info WHERE (assetTaskUserName = '" & assetTaskUsername & "') AND (assetTaskPassword = '" & assetTaskPassword & "') AND groupCode <> " & groupCode
			rsDB.Open SQL, logConn,0,1
			if not rsDB.BOF and not rsDB.EOF then ' user/pass combo exists
				eCode = eCode & ",9"' new record, no duplicates allowed
			end if
			rsDB.Close
		end if

		if assetPosAllowed then
			SQL = "SELECT info.groupCode FROM log.info WHERE (assetPosUserName = '" & assetPosUsername & "') AND (assetPosPassword = '" & assetPosPassword & "') AND groupCode <> " & groupCode
			rsDB.Open SQL, logConn,0,1
			if not rsDB.BOF and not rsDB.EOF then ' user/pass combo exists
				eCode = eCode & ",12"' new record, no duplicates allowed
			end if
			rsDB.Close
		end if

		if asi360Allowed then
			SQL = "SELECT info.groupCode FROM log.info WHERE (fpUserName = '" & fpUserName & "') AND (fpPassword = '" & fpPassword & "') AND groupCode <> " & groupCode
			rsDB.Open SQL, logConn,0,1
			if not rsDB.BOF and not rsDB.EOF then ' user/pass combo exists
				eCode = eCode & ",8"' new record, no duplicates allowed
			end if
			rsDB.Close
		end if

		if aspAsi360Allowed then
			SQL = "SELECT info.groupCode FROM log.info WHERE (asiAsp360fpUserName = '" & aspfpUserName & "') AND (asiAsp360fpPassword = '" & aspfpPassword & "') AND groupCode <> " & groupCode
			rsDB.Open SQL, logConn,0,1
			if not rsDB.BOF and not rsDB.EOF then ' user/pass combo exists
				eCode = eCode & ",16"' new record, no duplicates allowed
			end if
			rsDB.Close

			SQL = "SELECT info.groupCode FROM log.info WHERE ((asiAsp360userName) = '" & aspuserName  & "') AND ((asiAsp360password) = '" & asppassword  & "') AND groupCode <> " & groupCode
			rsDB.Open SQL, logConn,0,1
			if not rsDB.BOF and not rsDB.EOF then ' user/pass combo exists
				eCode = eCode & ",17"' new record, no duplicates allowed
			end if
			rsDB.Close
		end if


		if not asi360Allowed and (asiAllowed or oasiAllowed or assetAllowed) then
			if notValid(userName,5) then eCode = eCode & ",6" ' use 5 characters
			if notValid(password,5) then eCode = eCode & ",7" ' use 5 characters
		end if
		if not aspAsi360Allowed and (aspAsiAllowed or aspOasiAllowed) then
			if notValid(aspasiuserName,5) then eCode = eCode & ",14" ' use 5 characters
			if notValid(aspasipassword,5) then eCode = eCode & ",15" ' use 5 characters
		end if
		if assetTaskAllowed then
			if notValid(assetTaskUserName,5) then eCode = eCode & ",10" ' use 5 characters
			if notValid(assetTaskPassword,5) then eCode = eCode & ",11" ' use 5 characters
		end if
		if assetPosAllowed then
			if notValid(assetPosUserName,5) then eCode = eCode & ",24" ' use 5 characters
			if notValid(assetPosPassword,5) then eCode = eCode & ",25" ' use 5 characters
		end if
		if asi360Allowed then
			if notValid(fpUserName,5) then eCode = eCode & ",18" ' use 5 characters
			if notValid(fpPassword,5) then eCode = eCode & ",19" ' use 5 characters
			if notValid(userName,5) then eCode = eCode & ",26" ' use 5 characters
			if notValid(password,5) then eCode = eCode & ",27" ' use 5 characters
		end if
		if aspAsi360Allowed then
			if notValid(aspfpUserName ,5) then eCode = eCode & ",20" ' use 5 characters
			if notValid(aspfpPassword ,5) then eCode = eCode & ",21" ' use 5 characters
			if notValid(aspuserName ,5) then eCode = eCode & ",22" ' use 5 characters
			if notValid(asppassword ,5) then eCode = eCode & ",23" ' use 5 characters
		end if
	end if

	
	if eCode = "" then ' no errors

		'response.write "No update performed. Testing is currently going on.":response.end 'jwdbug

		if logID = 0 then ' create new record and set logID
			newRecord = true
			rsDB.CursorLocation = 3
			rsDB.Open "log.info", logConn, 1 ,3 ' create a new account record
			rsDB.AddNew
			rsDB("dateAdded") = date()
			rsDB("groupCode") = groupCode ' groupCodes cannot be edited
			rsDB("adminWhoOpened") = session("adminID")
			rsDB.Update
			logID = rsDB("logID")
			rsDB.Close
			rsDB.CursorLocation = 3
			rsDB.Open "log.infoInfo", logConn, 1, 3 ' create a new infoInfo record
			rsDB.Addnew
			rsDB("logID") = cInt(logID)
			rsDB.Update
			rsDB.Close
		end if
		
'		Save info to the database
		rsDB.Open "SELECT info.* FROM log.info WHERE info.logID = " & logID, logConn, 1, 3
		if not rsDB.BOF and not rsDB.EOF then
			rsDB("dateUpdated") = date()
			rsDB("activeRecord") = BoolToInt(activeRecord)
			rsDB("userPrivacy") = BoolToInt(userPrivacy)

			
			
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
			rsDB("asiAsp360fpUserName") = aspfpUserName
			rsDB("asiAsp360fpPassword") = aspfpPassword
			rsDB("asiAsp360userName") = aspuserName
			rsDB("asiAsp360password") = asppassword

				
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
			rsDB("asi360Age") = fpage
			rsDB("asi360Gender") = fpgender

			
			rsDB("asiAsp360FName") = aspfpfirstName
			rsDB("asiAsp360LName") = aspfplastName
			rsDB("asiAsp360Age") = aspfpage
			rsDB("asiAsp360Gender") = aspfpgender
			rsDB.Update

		End if
                rsDB.Close

		rsDB.Open "SELECT infoInfo.* FROM log.infoInfo WHERE infoInfo.logID = " & logID, logConn, 1, 3
		if not rsDB.BOF and not rsDB.EOF then	
			hEffect="y"
			if haloEffect="y" or haloEffect="n" then
				hEffect=haloEffect
			else
				if haloEffect then hEffect="y"
				if not haloEffect then hEffect="n"
			end if
			haloEffect=hEffect
			

			hEffectAsi="y"
			if haloEffectAsi="y" or haloEffectAsi="n" then
				hEffectAsi=haloEffectAsi
			else
				if haloEffectAsi then hEffectAsi="y"
				if not haloEffectAsi then hEffectAsi="n"
			end if
			haloEffectAsi=hEffectAsi
			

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

			rsDB("notes") = notes
			rsDB("adminNotes") = adminNotes

			rsDB("asiUsers") = asiUsers
			rsDB("oasiUsers") = oasiUsers
			rsDB("aspAsiUsers") = aspAsiUsers
			rsDB("aspOasiUsers") = aspOasiUsers
			rsDB("assetUsers") = assetUsers
			rsDB("assetTaskUsers") = assetTaskUsers
			rsDB("assetPosUsers") = assetPosUsers
			rsDB("asi360Users") = asi360Users
			rsDB("aspAsi360Users") = aspAsi360Users
			rsDB("aspfpinfo") = aspfpinfo
			rsDB("fpinfo") = fpinfo
			rsDB("haloEffect") = hEffect
			rsDB("haloEffectAsi") = hEffectAsi
			rsDB("skipSect3") = sSect3

			rsDB.Update
			deletedGroup=dateClosed
		end if
		rsDB.Close
		
'		+++++	Update lead, set dateLogged
		leadConverted = false
		if cID <> "" and isNumeric(cID) then ' cID = converted lead account.ID
			
'			Update the original lead, groupInfo record 
			rsDB.Open "SELECT groupInfo.leaderID, groupInfo.dateLogged, groupName, groupCode FROM records.groupInfo WHERE ID = " & cID, recordsConn, 1, 3		
			rsDB("leaderID") = ID
			rsDB("dateLogged") = date()
			rsDB("groupName") = groupName
			rsDB("groupCode") = groupCode
			rsDB.Update
			rsDB.Close
		
'			Mark lead as reviewed
'			Create a new leadInfo record if needed	
			rsDB.Open "SELECT leadInfo.ID FROM records.leadInfo WHERE ID=" & cID, recordsConn,1,3
			if rsDB.BOF and rsDB.EOF then ' no record - create a new one
				rsDB.close
				rsDB.Open "records.leadInfo", recordsConn, 1, 3
				rsDB.addNew
				rsDB("ID") = cID
				rsDB.Update
			end if
			rsDB.Close
			
	'		Update the leadInfo record 
			rsDB.Open "SELECT leadInfo.ID, leadInfo.reviewDate, leadInfo.reviewAdminID FROM records.leadInfo WHERE ID = " & cID, recordsConn, 1, 3		
			rsDB("reviewDate") = date()
			rsDB("reviewAdminID") = session("adminID")		
			rsDB.Update
			rsDB.Close
			
			leadConverted = true
		end if
		
		set rsDB = Nothing
	
		Session("searchField") = "groupCode"
		Session("searchText") = groupCode
	
		if leadConverted then Response.Redirect( frameName & ".asp?msgCode=13&search=hold") ' request converted
		
		if newRecord then Response.Redirect( frameName & ".asp?msgCode=3&search=hold")' new record added
		
		dateClosedChk=dateClosedChk & ""
		dateClosed=dateClosed & ""
		if deletedGroup=dateClosed or (dateClosed = "" and dateClosedChk <> "") then
			groupCode=trim(groupCode & "")
			if dateClosedChk = "" and dateClosed <> "" then
				'closing group
		'			response.write "<br>closing group: " & groupCode 'jwdel
				userInvArchiveSub groupCode 'remove user inventory tracking data from userInvTmp and userInvTmpDet tables
			elseif dateClosed = "" and dateClosedChk <> "" then
				're-opening group
		'			response.write "<br> re-opening group: " & groupCode 'jwdel
				userInvRestoreSub groupCode 'add user inventory tracking data from userInvTmp table
			end if
		end if		
		'	response.write "<br>date closed=" & dateClosed & ", date closed chk=" & dateClosedChk & ", group: " & groupCode & ", dateClosed bool: " & (dateClosed="") & ", dateClosedChk bool: " & (dateClosedChk <> ""):response.end 'jwdel

		Response.Redirect( frameName & ".asp?msgCode=2&search=hold")' record updated

	else ' form validation error -- create form to pass info back to _edit.asp page
		Response.Write("<html><head></head><body onLoad='document.forms[0].submit();'>" & chr(10))
		Response.Write("<form method='post' action='" & frameName & "_edit.asp?logID=" & logID & "&eCode=" & eCode & "' id=form1 name=form1>" & chr(10))
		Response.Write("<input type='hidden' name='eCodeInfo' value=""" & eCodeInfo & """>" & chr(10))
		Response.Write("<input type='hidden' name='dateAdded' value=""" & dateAdded & """>" & chr(10))
		Response.Write("<input type='hidden' name='ID' value=""" & ID & """>" & chr(10))
		Response.Write("<input type='hidden' name='cID' value=""" & cID & """>" & chr(10))
		Response.Write("<input type='hidden' name='dateUpdated' value=""" & dateUpdated & """>" & chr(10))
		Response.Write("<input type='hidden' name='activeRecord' value=""" & activeRecord & """>" & chr(10))
		
		Response.Write("<input type='hidden' name='dateCollected' value=""" & dateCollected & """>" & chr(10))
		Response.Write("<input type='hidden' name='dateClosed' value=""" & dateClosed & """>" & chr(10))
		Response.Write("<input type='hidden' name='dateClosedChk' value=""" & dateClosedChk & """>" & chr(10))
		Response.Write("<input type='hidden' name='dateEnd' value=""" & dateEnd & """>" & chr(10))
		
		Response.Write("<input type='hidden' name='groupCode' value=""" & groupCode & """>" & chr(10))
		Response.Write("<input type='hidden' name='groupName' value=""" & groupName & """>" & chr(10))
		Response.Write("<input type='hidden' name='fpUserName' value=""" & fpUserName & """>" & chr(10))
		Response.Write("<input type='hidden' name='fpPassword' value=""" & fpPassword & """>" & chr(10))
		Response.Write("<input type='hidden' name='userName' value=""" & userName & """>" & chr(10))
		Response.Write("<input type='hidden' name='password' value=""" & password & """>" & chr(10))
		Response.Write("<input type='hidden' name='assetTaskUsername' value=""" & assetTaskUsername & """>" & chr(10))
		Response.Write("<input type='hidden' name='assetTaskPassword' value=""" & assetTaskPassword & """>" & chr(10))
		Response.Write("<input type='hidden' name='assetPosUsername' value=""" & assetPosUsername & """>" & chr(10))
		Response.Write("<input type='hidden' name='assePostPassword' value=""" & assetPosPassword & """>" & chr(10))
		Response.Write("<input type='hidden' name='aspfpUserName' value=""" & aspfpUserName & """>" & chr(10))
		Response.Write("<input type='hidden' name='aspfpPassword' value=""" & aspfpPassword & """>" & chr(10))
		Response.Write("<input type='hidden' name='aspuserName' value=""" & aspuserName & """>" & chr(10))
		Response.Write("<input type='hidden' name='asppassword' value=""" & asppassword & """>" & chr(10))
		Response.Write("<input type='hidden' name='aspasiuserName' value=""" & aspasiuserName & """>" & chr(10))
		Response.Write("<input type='hidden' name='aspasipassword' value=""" & aspasipassword & """>" & chr(10))
		Response.Write("<input type='hidden' name='leaderName' value=""" & leaderName & """>" & chr(10))
		Response.Write("<input type='hidden' name='leaderEmail' value=""" & leaderEmail & """>" & chr(10))
		Response.Write("<input type='hidden' name='leaderPhone' value=""" & leaderPhone & """>" & chr(10))
		Response.Write("<input type='hidden' name='notes' value=""" & Request.Form("notes") & """>" & chr(10))
		Response.Write("<input type='hidden' name='adminNotes' value=""" & Request.Form("adminNotes") & """>" & chr(10))
		
		Response.Write("<input type='hidden' name='asiAllowed' value=""" & asiAllowed & """>" & chr(10))
		Response.Write("<input type='hidden' name='oasiAllowed' value=""" & oasiAllowed & """>" & chr(10))
		Response.Write("<input type='hidden' name='assetAllowed' value=""" & assetAllowed & """>" & chr(10))
		Response.Write("<input type='hidden' name='assetTaskAllowed' value=""" & assetTaskAllowed & """>" & chr(10))
		Response.Write("<input type='hidden' name='assetPosAllowed' value=""" & assetPosAllowed & """>" & chr(10))
		Response.Write("<input type='hidden' name='aspAsiAllowed' value=""" & aspAsiAllowed & """>" & chr(10))
		Response.Write("<input type='hidden' name='aspOasiAllowed' value=""" & aspOasiAllowed & """>" & chr(10))
		Response.Write("<input type='hidden' name='resultsAccess' value=""" & resultsAccess & """>" & chr(10))
		Response.Write("<input type='hidden' name='userPrivacy' value=""" & userPrivacy & """>" & chr(10))
		if haloEffect="y" then chaloEffect=true else chaloEffect=false
		Response.Write("<input type='hidden' name='haloEffect' value=""" & chaloEffect & """>" & chr(10))
		if haloEffectAsi="y" then chaloEffectAsi=true else chaloEffectAsi=false
		Response.Write("<input type='hidden' name='haloEffectAsi' value=""" & chaloEffectAsi & """>" & chr(10))
		Response.Write("<input type='hidden' name='asi360Allowed' value=""" & asi360Allowed & """>" & chr(10))
		Response.Write("<input type='hidden' name='aspAsi360Allowed' value=""" & aspAsi360Allowed & """>" & chr(10))
		
		Response.Write("<input type='hidden' name='groupTypeID' value=""" & groupTypeID & """>" & chr(10))
		
		Response.Write("<input type='hidden' name='asiUsers' value=""" & asiUsers & """>" & chr(10))
		Response.Write("<input type='hidden' name='oasiUsers' value=""" & oasiUsers & """>" & chr(10))
		Response.Write("<input type='hidden' name='assetUsers' value=""" & assetUsers & """>" & chr(10))
		Response.Write("<input type='hidden' name='assetTaskUsers' value=""" & assetTaskUsers & """>" & chr(10))
		Response.Write("<input type='hidden' name='assetPosUsers' value=""" & assetPosUsers & """>" & chr(10))
		Response.Write("<input type='hidden' name='asi360Users' value=""" & asi360Users & """>" & chr(10))
		Response.Write("<input type='hidden' name='aspAsiUsers' value=""" & aspAsiUsers & """>" & chr(10))
		Response.Write("<input type='hidden' name='aspOasiUsers' value=""" & aspOasiUsers & """>" & chr(10))
		Response.Write("<input type='hidden' name='aspAsi360Users' value=""" & aspAsi360Users & """>" & chr(10))
		
		Response.Write("<input type='hidden' name='asiCount' value=""" & asiCount & """>" & chr(10))
		Response.Write("<input type='hidden' name='asiCountM' value=""" & asiCountM & """>" & chr(10))
		Response.Write("<input type='hidden' name='asiCountF' value=""" & asiCountF & """>" & chr(10))
		'added nonbinary 01172020
		Response.Write("<input type='hidden' name='asiCountN' value=""" & asiCountN & """>" & chr(10))
		Response.Write("<input type='hidden' name='asiCountU' value=""" & asiCountU & """>" & chr(10))
		Response.Write("<input type='hidden' name='oasiCount' value=""" & oasiCount & """>" & chr(10))
		Response.Write("<input type='hidden' name='aspAsiCount' value=""" & aspAsiCount & """>" & chr(10))
		Response.Write("<input type='hidden' name='aspAsiCountM' value=""" & aspAsiCountM & """>" & chr(10))
		Response.Write("<input type='hidden' name='aspAsiCountF' value=""" & aspAsiCountF & """>" & chr(10))
		Response.Write("<input type='hidden' name='aspAsiCountU' value=""" & aspAsiCountU & """>" & chr(10))
		Response.Write("<input type='hidden' name='aspOasiCount' value=""" & aspOasiCount & """>" & chr(10))
		Response.Write("<input type='hidden' name='assetCount' value=""" & assetCount & """>" & chr(10))
		Response.Write("<input type='hidden' name='assetTaskCount' value=""" & assetTaskCount & """>" & chr(10))
		Response.Write("<input type='hidden' name='assetPosCount' value=""" & assetPosCount & """>" & chr(10))
		Response.Write("<input type='hidden' name='asi360Count' value=""" & asi360Count & """>" & chr(10))
		Response.Write("<input type='hidden' name='asi360CountM' value=""" & asi360CountM & """>" & chr(10))
		Response.Write("<input type='hidden' name='asi360CountF' value=""" & asi360CountF & """>" & chr(10))
		Response.Write("<input type='hidden' name='asi360CountU' value=""" & asi360CountU & """>" & chr(10))
		Response.Write("<input type='hidden' name='aspAsi360Count' value=""" & aspAsi360Count & """>" & chr(10))
		Response.Write("<input type='hidden' name='aspAsi360CountM' value=""" & aspAsi360CountM & """>" & chr(10))
		Response.Write("<input type='hidden' name='aspAsi360CountF' value=""" & aspAsi360CountF & """>" & chr(10))
		Response.Write("<input type='hidden' name='aspAsi360CountU' value=""" & aspAsi360CountU & """>" & chr(10))

		Response.Write("<input type='hidden' name='fpfirstName' value=""" & fpfirstName & """>" & chr(10))
		Response.Write("<input type='hidden' name='fplastName' value=""" & fplastName & """>" & chr(10))
		Response.Write("<input type='hidden' name='fpage' value=""" & fpage & """>" & chr(10))
		Response.Write("<input type='hidden' name='fpgender' value=""" & fpgender & """>" & chr(10))
		Response.Write("<input type='hidden' name='fpinfo' value=""" & fpinfo & """>" & chr(10))

		Response.Write("<input type='hidden' name='aspfpfirstName' value=""" & aspfpfirstName & """>" & chr(10))
		Response.Write("<input type='hidden' name='aspfplastName' value=""" & aspfplastName & """>" & chr(10))
		Response.Write("<input type='hidden' name='aspfpage' value=""" & aspfpage & """>" & chr(10))
		Response.Write("<input type='hidden' name='aspfpgender' value=""" & aspfpgender & """>" & chr(10))
		Response.Write("<input type='hidden' name='aspfpinfo' value=""" & aspfpinfo & """>" & chr(10))
		
		Response.Write("<input type='hidden' name='formUsed' value=""" & formUsed & """>" & chr(10))
		Response.Write("<input type='hidden' name='coverSheet' value=""" & coverSheet & """>" & chr(10))
		Response.Write("<input type='hidden' name='extraDemog' value=""" & extraDemog & """>" & chr(10))
		Response.Write("<input type='hidden' name='codeSheet' value=""" & codeSheet & """>" & chr(10))
		Response.Write("<input type='hidden' name='printoutFile' value=""" & printoutFile & """>" & chr(10))
	
		Response.Write("<input type='hidden' name='deletedByAdminID' value=""" & deletedByAdminID & """>" & chr(10))
		Response.Write("<input type='hidden' name='dateDeleted' value=""" & dateDeleted & """>" & chr(10))

		Response.Write("<noscript><input type='submit' value='Error - return to the form' id='submit1' name='submit1'></form></body></html>" & chr(10))
		Response.flush
	end if ' eCode <> ""

%>
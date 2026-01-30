<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com
	
	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("../login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

	<!--#include virtual='/ssi/dbconn.asp'-->
		
	<!--#include virtual='/ssi/functions_record_display.asp'-->

	<!--#include virtual='/ssi/functions_extras.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "Group Log Entry"
	frameName = "log"
	tableWidth = 660
	colspan = 4
	lockUserPWFields = false

	pageTitle = "Group Log"
	dim lockGroup: lockGroup = false
	dim grpType: grpType = ""
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	
	eCode = Request.QueryString("eCode")
'	An logID or gc must be in the URL
	logID = Request.QueryString("logID")
	if logID = "" or not isNumeric(logID) then ' no logID, check for gc
		groupCode = Request.QueryString("gc")
		if groupCode = "" or not isNumeric(groupCode) then
			set rsDB = nothing
			Response.Redirect( frameName & ".asp?msgCode=9&search=hold")
		end if
		
		groupCode = cInt(groupCode)
		logID = -1
		SQL = "SELECT info.logID FROM log.info WHERE groupCode=" & groupCode
		rsDB.Open SQL, logConn,0,1
		if not rsDB.BOF and not rsDB.EOF then logID = rsDB("logID")
		rsDB.Close
	else ' logID passed in
		logID = cInt(logID)
		groupCode = -1 ' Set groupCode from DB
		SQL = "SELECT info.groupCode FROM log.info WHERE logID=" & logID
		rsDB.Open SQL, logConn,0,1
		if not rsDB.BOF and not rsDB.EOF then groupCode = rsDB("groupCode")
		rsDB.Close
		if logID = 0 then groupCode = 0 ' new record allowed
	end if

	if logID = -1 then
		set rsDB = nothing
		Response.Redirect( frameName & ".asp?msgCode=10&search=hold")
	end if

	if groupCode = -1 then
		set rsDB = nothing
		Response.Redirect( frameName & ".asp?msgCode=11&search=hold")
	end if
	
	if logID > 0 then ' existing record
		session("menuGroupCode") = groupCode
		onLoadMenu = "parent.nav.document.menuGroupCode.searchText.value='" & groupCode & "';"
		
		if eCode = "" then ' no error - first time to page - set fields from db
			SQL = "SELECT info.*, infoInfo.* FROM log.info INNER JOIN log.infoInfo ON info.logID = infoInfo.logID WHERE info.logID=" & logID
			rsDB.Open SQL, logConn,1,1
			if rsDB.BOF and rsDB.EOF then ' no record found
				rsDB.Close
				set rsDB = Nothing
				Response.Redirect(frameName & ".asp?msgCode=0&search=hold")		
			end if	
			
			lockGroup = true 'group already on file
			ID = rsDB("ID") ' group leader account.ID
			dateAdded = rsDB("dateAdded")
			activeRecord = CBool(rsDB("activeRecord"))
			dateUpdated = rsDB("dateUpdated")
			orderTypeID = rsDB("orderTypeID")
			
			dateCollected = setDateV2(rsDB("dateCollected"))
			dateClosed = rsDB("dateClosed")
			dateEnd = rsDB("dateEnd") ' estimated close date
						
	'		logID = rsDB("logID")
	'		groupCode = rsDB("groupCode")	
			groupName = ReverseSQL(rsDB("groupName"))
			companyName = ReverseSQL(rsdb("companyName")) ' ssi/functions_extras
			
			fpUserName = rsDB("fpUserName") & ""
			fpPassword = rsDB("fpPassword") & ""
			userName = rsDB("userName") & ""
			password = rsDB("password") & ""
			aspasiuserName = rsDB("aspasiuserName") & ""
			aspasipassword = rsDB("aspasipassword") & ""
			assetTaskUsername = rsDB("assetTaskUserName") & ""
			assetTaskPassword = rsDB("assetTaskPassword") & ""
			assetPosUsername = rsDB("assetPosUserName") & ""
			assetPosPassword = rsDB("assetPosPassword") & ""

			aspfpUserName = rsDB("asiAsp360fpUserName") & ""
			aspfpPassword = rsDB("asiAsp360fpPassword") & ""
			aspuserName = rsDB("asiAsp360userName") & ""
			asppassword = rsDB("asiAsp360password") & ""
			
			companyName = ReverseSQL(rsDB("companyName"))
			notes = ReverseSQL(rsDB("notes"))
			adminNotes = ReverseSQL(rsDB("adminNotes"))
			
			asiAllowed = rsDB("asiAllowed") ' a group username / password will allow inventory access
			oasiAllowed = rsDB("oasiAllowed") ' a group username / password will allow inventory access
			assetAllowed = rsDB("assetAllowed") ' a group username / password will allow inventory access
			assetTaskAllowed = rsDB("assetTaskAllowed") ' a group username / password will allow inventory access
			assetPosAllowed = rsDB("assetPosAllowed") ' a group username / password will allow inventory access
			aspAsiAllowed = rsDB("aspAsiAllowed") ' a group username / password will allow inventory access
			aspOasiAllowed = rsDB("aspOasiAllowed") ' a group username / password will allow inventory access
			resultsAccess = rsDB("resultsAccess") ' a user from this group can view and print their results
			userPrivacy = rsDB("userPrivacy") ' Participant personal data kept private from Certified Practitioners
			asi360Allowed = rsDB("asi360Allowed") 'a focal username/password and evaluator username/password will allow access
			aspAsi360Allowed = rsDB("aspAsi360Allowed") 'a focal username/password and evaluator username/password will allow access
			haloEffect = rsDB("haloEffect")
			if haloEffect="y" then haloEffect=true else haloEffect=false
			haloEffectAsi = rsDB("haloEffectAsi")
			if haloEffectAsi="y" then haloEffectAsi=true else haloEffectAsi=false
			skipSect3 = rsDB("skipSect3")
			if skipSect3="y" then skipSect3=true else skipSect3=false

			asiUsers = rsDB("asiUsers")
			asiUsersh = asiUsers
			aspAsiUsers = rsDB("aspAsiUsers")
			aspAsiUsersh = aspAsiUsers
			oasiUsers = rsDB("oasiUsers")
			aspAsiUsers = rsDB("aspAsiUsers")
			aspOasiUsers = rsDB("aspOasiUsers")
			assetUsers = rsDB("assetUsers")
			if isNull(assetUsers) or assetUsers="" then assetUsers=0
			assetTaskUsers = rsDB("assetTaskUsers")
			assetPosUsers = rsDB("assetPosUsers")
			asi360Users = rsDB("asi360Users")
			aspAsi360Users = rsDB("aspAsi360Users")

			groupTypeID = rsDB("groupTypeID")
			if groupTypeID <> 2 then
'				if get360Count1(groupCode, 0) > 0 then groupTypeID = 2 'activeRecord false or true
				if asi360Users > 0 then groupTypeID = 2
			end if
			if groupTypeID <> 2 then
'				if getAsp360Count1(groupCode, 0) > 0 then groupTypeID = 2'activeRecord false or true
				if aspAsi360Users > 0 then groupTypeID = 2
			end if
			groupTypeIDh = groupTypeID
			if groupTypeID = 2 then ' 360 group
				if asi360Users > 0 then
					if isNull(asiUsers) or asiUsers = "" or asiUsers < 1 or asiUsers > 1 then asiUsers = 1
				end if
				if aspAsi360Users > 0 then
					if isNull(aspAsiUsers) or aspAsiUsers = "" or aspAsiUsers < 1 or aspAsiUsers > 1 then aspAsiUsers = 1
				end if
			end if

'			Counts display only - not editable - Calculated thru admin/tools_recalc.asp routine			
			asiCount = i_ConvertToInt(rsDB("asiCount"))
			asiCountM = i_ConvertToInt(rsDB("asiCountM"))
			asiCountF = i_ConvertToInt(rsDB("asiCountF"))
			'add nonbinary 01172020
			asiCountN = i_ConvertToInt(rsDB("asiCountN"))
			asiCountU = i_ConvertToInt(rsDB("asiCountU"))
			oasiCount = i_ConvertToInt(rsDB("oasiCount"))
			aspAsiCount = i_ConvertToInt(rsDB("aspAsiCount"))
			aspAsiCountM = i_ConvertToInt(rsDB("aspAsiCountM"))
			aspAsiCountF = i_ConvertToInt(rsDB("aspAsiCountF"))
			'add nonbinary 01182020
			aspAsiCountN = i_ConvertToInt(rsDB("aspAsiCountN"))
			aspAsiCountU = i_ConvertToInt(rsDB("aspAsiCountU"))
			aspOasiCount = i_ConvertToInt(rsDB("aspOasiCount"))
			assetCount = i_ConvertToInt(rsDB("assetCount"))
			if isNull(assetCount) or assetCount="" then assetCount=0
			assetTaskCount = i_ConvertToInt(rsDB("assetTaskCount"))
			assetPosCount = i_ConvertToInt(rsDB("assetPosCount"))
			asi360Count = i_ConvertToInt(rsDB("asi360Count"))
			asi360CountM = i_ConvertToInt(rsDB("asi360CountM"))
			asi360CountF = i_ConvertToInt(rsDB("asi360CountF"))
			asi360CountU = i_ConvertToInt(rsDB("asi360CountU"))
			aspAsi360Count = i_ConvertToInt(rsDB("aspAsi360Count"))
			aspAsi360CountM = i_ConvertToInt(rsDB("aspAsi360CountM"))
			aspAsi360CountF = i_ConvertToInt(rsDB("aspAsi360CountF"))
			aspAsi360CountU = i_ConvertToInt(rsDB("aspAsi360CountU"))
			
			fpfirstName = ReverseSQL(rsDB("asi360FName"))
			fplastName = ReverseSQL(rsDB("asi360LName"))
			fpage = rsDB("asi360Age")
			fpgender = rsDB("asi360Gender")
			fpinfo = ReverseSQL(rsDB("fpinfo"))

			aspfpfirstName = ReverseSQL(rsDB("asiAsp360FName"))
			aspfplastName = ReverseSQL(rsDB("asiAsp360LName"))
			aspfpage = ReverseSQL(rsDB("asiAsp360Age"))
			aspfpgender = rsDB("asiAsp360Gender")
			aspfpinfo = ReverseSQL(rsDB("aspfpinfo"))
			
	'		coverSheet = rsDB("coverSheet")
	'		formUsed = rsDB("formUsed")
	'		extraDemog = rsDB("extraDemog") ' keep
	'		codeSheet = rsDB("codeSheet")
	'		printoutFile = rsDB("printoutFile")
			
			deletedByAdminID = rsDB("deletedByAdminID")
			dateDeleted = rsDB("dateDeleted")
			
			rsDB.close
			
'			+++++	Get 360 focal group record count info
			evaluatorCount = getEvaluatorCount(groupCode,0) ' functions_extras
'			-1 = not a 360 group, 0 = valid 360 feedback group; no
			if not isNumeric(evaluatorCount) or evaluatorCount < 0 then evaluatorCount = 0
			aspEvalCount = getAspEvaluatorCount(groupCode,0) ' functions_extras
'			-1 = not a 360 group, 0 = valid 360 feedback group; no
			if not isNumeric(aspEvalCount) or aspEvalCount < 0 then aspEvalCount = 0

			if aspAsiCount="" or not isNumeric(aspAsiCount) then aspAsiCount="0"
			if aspAsiCountM="" or not isNumeric(aspAsiCountM) then aspAsiCountM="0"
			if aspAsiCountF="" or not isNumeric(aspAsiCountF) then aspAsiCountF="0"
			'add nonbinary 01182020
			if aspAsiCountN="" or not isNumeric(aspAsiCountN) then aspAsiCountN="0"
			if aspAsiCountU="" or not isNumeric(aspAsiCountU) then aspAsiCountU="0"
			if aspOasiCount="" or not isNumeric(aspOasiCount) then aspOasiCount="0"
			
		end if ' if eCode = ""
	
		pageInfo = "<img src='../images/system/icon_system_" & frameName & "_edit.gif' width='18' height='18'>&nbsp;<b>Editing " & pageSingle & " #" & groupCode
		if session("adminAccess") then pageInfoDeleteHtml = "<img src='../images/system/icon_system_" & frameName & "_delete.gif' width='18' height='18'>&nbsp;<a href='javascript:deleteRecord();' class='linkMed'>Delete this " & pageSingle & "</a>&nbsp;&nbsp;&nbsp;"
		if not activeRecord then pageInfoDeleteHtml = ""
		
		fullName = groupName
		if fullName = "" or isNull(fullName) then fullName = "No Name on File"
		if not activeRecord then fullName = "<strike>" & fullName & "</strike>"
		pageInfo = pageInfo & ", " & fullName
		
		viewGroupHtml = "<a href='groups_display.asp?groupCode=" & groupCode & "' class='linkMed'><img src='../images/system/icon_system_log_display.gif' border='0' width='18' height='18'>&nbsp;View Group " & groupCode & " Details</a>"
		viewSummaryHtml = "&nbsp;&nbsp;&nbsp;&nbsp;<a href='../" & application("cartFolder") & "/reports_group_summary.asp?gc=" & groupCode & "' class='linkMed'><img src='../images/system/icon_system_reports_group.gif' alt='Group Summary Report' width='18' height='18' border='0'>&nbsp;View the Group " & groupCode & " Summary Report</a>"
		recalcGroupHtml = "<a href=""javascript:recalcGroup('../admin/tools_recalc.asp?groupCode=" & groupCode & "');"" class='linkMed'><img src='../images/system/icon_system_tools.gif' border='0' width='18' height='18'>&nbsp;Recalculate Group " & groupCode & " Tool</a>"
		viewInvoicesHtml = "<br><a href='orders.asp?search=yes&searchField=groupCode&searchText=" & groupCode & "' class='linkMed'><img src='../images/system/icon_system_orders.gif' border='0' width='18' height='18'>&nbsp;View Group " & groupCode & " Orders and Invoices</a>"
	
	else ' logID = 0 : new record
		lockUserPWFields = true
		pageInfo = "<img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18'>&nbsp;<b>Adding a new " & pageSingle & "</b>"
		if eCode = "" then ' set defaults
			ID = Request.QueryString("ID") ' account.ID must be set (account table from records database; = id)
			leaderID = Request.QueryString("ID")
	'		if ID = "" or not isNumeric(ID) then Response.Redirect("log.asp?msgCode=12")
			if ID = "" or not isNumeric(ID) then Response.Redirect("leaders.asp?msgCode=7")
			
			'SQL = "SELECT MAX(info.groupCode) AS highGroup FROM info WHERE groupCode < 900"
			SQL = "SELECT MAX(info.groupCode) AS highGroup FROM log.info WHERE groupCode < 9000"
			rsDB.Open SQL,logConn,0,1 ' find next available code to suggest
			if not rsDB.BOF and not rsDB.EOF then groupCode = rsDB("highGroup") + 1
			rsDB.close
	
			dateAdded = date()
			activeRecord = true
			'asiAllowed = true
			formUsed = "Web File"
			groupTypeID = 1 ' regular study group
			groupTypeIDh = groupTypeID
			haloEffect="y"
			haloEffect=true
			haloEffectAsi="y"
			haloEffectAsi=true
			
			cID = Request.QueryString("cID") 'groupinfo table from records database; = id; leaderID=account id above
			if cID <> "" and isNumeric(cID) then ' get info from group request lead
	'			accountNotes stored in their own table
				notes = ReverseSQL(getAccountNotes(cID)) ' ssi/functions_extras
				fpinfo = ReverseSQL(getfpInfo(cID)) ' ssi/functions_extras
				aspfpinfo = ReverseSQL(getfpInfoAsp(cID)) ' ssi/functions_extras
				rsDB.Open "SELECT groupInfo.* FROM records.groupInfo WHERE ID=" & cID, recordsConn, 0,1
				if not rsDB.bof and not rsDB.eof then
					lockGroup = true 'group already on file
					groupName = ReverseSQL(rsDB("groupName"))
					orderTypeID = rsDB("orderTypeID")
					resultsAccess = rsDB("resultsAccess")
			'		userPrivacy = rsDB("userPrivacy")
					'haloEffect = rsDB("haloEffect")
					'if haloEffect="y" then haloEffect=true else haloEffect=false
					'haloEffectAsi = rsDB("haloEffectAsi")
					'if haloEffectAsi="y" then haloEffectAsi=true else haloEffectAsi=false
					skipSect3 = rsDB("skipSect3")
					if skipSect3="y" then skipSect3=true else skipSect3=false
					
					asiUsers = rsDB("asiUsers") ' + rsDB("doubleUsers")
					oasiUsers = rsDB("oasiUsers") ' + rsDB("doubleUsers")
					aspAsiUsers = rsDB("aspAsiUsers") ' + rsDB("doubleUsers")
					aspOasiUsers = rsDB("aspOasiUsers") ' + rsDB("doubleUsers")
					assetUsers = rsDB("assetUsers")
					if isNull(assetUsers) or assetUsers="" then assetUsers=0
					assetTaskUsers = rsDB("assetTaskUsers")
					assetPosUsers = rsDB("assetPosUsers")
					asi360Users = rsDB("asi360Users")
					aspAsi360Users = rsDB("aspAsi360Users")
					grpType = rsDB("grpType")

					if grpType = "grp360" and asi360Users > 0 then
						groupTypeID = 2 ' 360 group
						groupTypeIDh = groupTypeID
						if isNull(asiUsers) or asiUsers = "" or asiUsers < 1 or asiUsers > 1 then asiUsers = 1
					end if
					asiUsersh = asiUsers
					if grpType = "grp360" and aspAsi360Users > 0 then
						groupTypeID = 2 ' 360 group
						groupTypeIDh = groupTypeID
						if isNull(aspAsiUsers) or aspAsiUsers = "" or aspAsiUsers < 1 or aspAsiUsers > 1 then aspAsiUsers = 1
					end if
					aspAsiUsersh = aspAsiUsers
					
					if asiUsers > 0 then asiAllowed = true
					if aspAsiUsers > 0 then aspAsiAllowed = true
					if oasiUsers > 0 then oasiAllowed = true
					if aspOasiUsers > 0 then aspOasiAllowed = true
					if assetUsers > 0 then assetAllowed = true
					if assetTaskUsers > 0 then assetTaskAllowed = true
					if assetPosUsers > 0 then assetPosAllowed = true
					if asi360Users > 0 then asi360Allowed = true
					if aspAsi360Users > 0 then aspAsi360Allowed = true
			
					fpUserName = rsDB("preferredFPUsername")&""
					fpPassword = rsDB("preferredFPPassword")&""
					userName = rsDB("preferredUsername")&""
					password = rsDB("preferredPassword")&""
					'if fpUserName <> "" or userName <> "" then lockUserPWFields = false
					'assetTaskUsername = rsDB("assetTaskUserName")
					'assetTaskPassword = rsDB("assetTaskPassword")
					'assetPosUsername = rsDB("assetPosUserName")
					'assetPosPassword = rsDB("assetPosPassword")
			
					aspfpUserName = rsDB("asiAsp360prefFPUserName")&""
					aspfpPassword = rsDB("asiAsp360prefFPPassword")&""
					aspuserName = rsDB("asiAsp360prefUserName")&""
					asppassword = rsDB("asiAsp360prefPassword")&""
			
					fpfirstName = ReverseSQL(rsDB("asi360FName"))&""
					fplastName = ReverseSQL(rsDB("asi360LName"))&""
					fpage = rsDB("asi360Age")
					fpgender = rsDB("asi360Gender")
			
					aspfpfirstName = ReverseSQL(rsDB("asiAsp360FName"))&""
					aspfplastName = ReverseSQL(rsDB("asiAsp360LName"))&""
					aspfpage = rsDB("asiAsp360Age")
					aspfpgender = rsDB("asiAsp360Gender")

				'	starterKit = rsDB("starterKit")
					dateCollected = setDateV2(rsDB("dateStart"))
					dateEnd = rsDB("dateEnd")
				end if
				rsDB.close
			end if

		end if ' if eCode = ""
	end if ' logID > 0
		
'	if not isDate(dateAdded) then dateAdded = date()
	if not isDate(dateAdded) then dateAdded = "N/A"
	
	onLoad = "document.editForm.groupName.focus();"
	if eCode <> "" then ' error - retrieve entered fields
		eCodeInfo = Request.Form("eCodeInfo")
		dateAdded = Request.Form("dateAdded")
		activeRecord = Request.Form("activeRecord")
		dateUpdated = Request.Form("dateUpdated")
		
		dateCollected = setDateV2(Request.Form("dateCollected"))
		dateClosed = Request.Form("dateClosed")
		dateEnd = Request.Form("dateEnd")
		
		ID = Request.Form("ID")
		cID = Request.Form("cID") ' if a request is being converted
		groupCode = Request.Form("groupCode")
		groupName = Request.Form("groupName")
		fpUserName = Request.Form("fpUserName")
		fpPassword = Request.Form("fpPassword")
		userName = Request.Form("userName")
		password = Request.Form("password")
		aspasiuserName = Request.Form("aspasiuserName")
		aspasipassword = Request.Form("aspasipassword")
		assetTaskUsername = Request.Form("assetTaskUserName")
		assetTaskPassword = Request.Form("assetTaskPassword")
		assetPosUsername = Request.Form("assetPosUserName")
		assetPosPassword = Request.Form("assetPosPassword")
		aspfpUserName = Request.Form("aspfpUserName")
		aspfpPassword = Request.Form("aspfpPassword")
		aspuserName = Request.Form("aspuserName")
		asppassword = Request.Form("asppassword")
		leaderName = Request.Form("leaderName")
		leaderEmail = Request.Form("leaderEmail")
		leaderPhone = Request.Form("leaderPhone")
		notes = Request.Form("notes")
		adminNotes = Request.Form("adminNotes")
		
		asiAllowed = Request.Form("asiAllowed")
		oasiAllowed = Request.Form("oasiAllowed") ' a group username / password will allow inventory access
		aspAsiAllowed = Request.Form("aspAsiAllowed")
		aspOasiAllowed = Request.Form("aspOasiAllowed") ' a group username / password will allow inventory access
		assetAllowed = Request.Form("assetAllowed") ' a group username / password will allow inventory access
		assetTaskAllowed = Request.Form("assetTaskAllowed") ' a group username / password will allow inventory access
		assetPosAllowed = Request.Form("assetPosAllowed") ' a group username / password will allow inventory access
		asi360Allowed = Request.Form("asi360Allowed")
		aspAsi360Allowed = Request.Form("aspAsi360Allowed")
		resultsAccess = Request.Form("resultsAccess")
		userPrivacy = Request.Form("userPrivacy")
		haloEffect = Request.Form("haloEffect")
		if haloEffect then haloEffect="y" else haloEffect="n"
		haloEffectAsi = Request.Form("haloEffectAsi")
		if haloEffectAsi then haloEffectAsi="y" else haloEffectAsi="n"
		skipSect3 = Request.Form("skipSect3")
		if skipSect3 then skipSect3="y" else skipSect3="n"
		
		groupTypeID = Request.Form("groupTypeID")
		groupTypeIDh = Request.Form("groupTypeIDh")
		if not isNumeric(groupTypeID) or isNull(groupTypeID) or groupTypeID="" or groupTypeID < 1 or groupTypeID > 2 then groupTypeID = groupTypeIDh

		asiUsers = i_ConvertToInt(Request.Form("asiUsers"))
		asiUsersh = i_ConvertToInt(Request.Form("asiUsersh"))
		oasiUsers = i_ConvertToInt(Request.Form("oasiUsers"))
		aspAsiUsers = i_ConvertToInt(Request.Form("aspAsiUsers"))
		aspAsiUsersh = i_ConvertToInt(Request.Form("aspAsiUsersh"))
		aspOasiUsers = i_ConvertToInt(Request.Form("aspOasiUsers"))
		assetUsers = i_ConvertToInt(Request.Form("assetUsers"))
		if isNull(assetUsers) or assetUsers="" then assetUsers=0
		assetTaskUsers = i_ConvertToInt(Request.Form("assetTaskUsers"))
		assetPosUsers = i_ConvertToInt(Request.Form("assetPosUsers"))
		asi360Users = i_ConvertToInt(Request.Form("asi360Users"))
		aspAsi360Users = i_ConvertToInt(Request.Form("aspAsi360Users"))
		
'		Counts display only - not editable - Calculated thru admin/tools_recalc.asp routine			
		asiCount = i_ConvertToInt(Request.Form("asiCount"))
		asiCountM = i_ConvertToInt(Request.Form("asiCountM"))
		asiCountF = i_ConvertToInt(Request.Form("asiCountF"))
		'add nonbinary 01172020
		asiCountN = i_ConvertToInt(Request.Form("asiCountN"))
		asiCountU = i_ConvertToInt(Request.Form("asiCountU"))
		oasiCount = i_ConvertToInt(Request.Form("oasiCount"))
		aspAsiCount = i_ConvertToInt(Request.Form("aspAsiCount"))
		aspAsiCountM = i_ConvertToInt(Request.Form("aspAsiCountM"))
		aspAsiCountF = i_ConvertToInt(Request.Form("aspAsiCountF"))
		'add nonbinary 01182020
		aspAsiCountN = i_ConvertToInt(Request.Form("aspAsiCountN"))
		aspAsiCountU = i_ConvertToInt(Request.Form("aspAsiCountU"))
		aspOasiCount = i_ConvertToInt(Request.Form("aspOasiCount"))
		assetCount = i_ConvertToInt(Request.Form("assetCount"))
		if isNull(assetCount) or assetCount="" then assetCount=0
		assetTaskCount = i_ConvertToInt(Request.Form("assetTaskCount"))
		assetPosCount = i_ConvertToInt(Request.Form("assetPosCount"))
		evaluatorCount = i_ConvertToInt(Request.Form("evaluatorCount"))
		aspEvalCount = i_ConvertToInt(Request.Form("aspEvalCount"))
		asi360Count = i_ConvertToInt(Request.Form("asi360Count"))
		asi360CountM = i_ConvertToInt(Request.Form("asi360CountM"))
		asi360CountF = i_ConvertToInt(Request.Form("asi360CountF"))
		asi360CountU = i_ConvertToInt(Request.Form("asi360CountU"))
		aspAsi360Count = i_ConvertToInt(Request.Form("aspAsi360Count"))
		aspAsi360CountM = i_ConvertToInt(Request.Form("aspAsi360CountM"))
		aspAsi360CountF = i_ConvertToInt(Request.Form("aspAsi360CountF"))
		aspAsi360CountU = i_ConvertToInt(Request.Form("aspAsi360CountU"))

		if aspAsiCount="" or not isNumeric(aspAsiCount) then aspAsiCount="0"
		if aspAsiCountM="" or not isNumeric(aspAsiCountM) then aspAsiCountM="0"
		if aspAsiCountF="" or not isNumeric(aspAsiCountF) then aspAsiCountF="0"
		'add nonbinary 01182020
		if aspAsiCountN="" or not isNumeric(aspAsiCountN) then aspAsiCountN="0"
		if aspAsiCountU="" or not isNumeric(aspAsiCountU) then aspAsiCountU="0"
		if aspOasiCount="" or not isNumeric(aspOasiCount) then aspOasiCount="0"
			
		'fpfirstName = Request.Form("asi360FName")
		fpfirstName = Request.Form("fpfirstName")
		'fplastName = Request.Form("asi360LName")
		fplastName = Request.Form("fplastName")
		'fpage = Request.Form("asi360Age")
		fpage = Request.Form("fpage")
		'fpgender = Request.Form("asi360Gender")
		fpgender = Request.Form("fpgender")
		fpinfo = Request.Form("fpinfo")
			
		aspfpfirstName = Request.Form("aspfpfirstName")
		aspfplastName = Request.Form("aspfplastName")
		aspfpage = Request.Form("aspfpage")
		aspfpgender = Request.Form("aspfpgender")
		aspfpinfo = Request.Form("aspfpinfo")
	
	'	coverSheet = Request.Form("coverSheet")
	'	formUsed = Request.Form("formUsed")
	'	extraDemog = Request.Form("extraDemog")
	'	codeSheet = Request.Form("codeSheet")
	'	printoutFile = Request.Form("printoutFile")
			
		deletedByAdminID = Request.Form("deletedByAdminID")
		dateDeleted = Request.Form("dateDeleted")

'		Validation error codes
		dim msgText(44) ' multiple message system
		msgText(1) = "The group code you entered is not acceptable.<br>Please enter a valid group code from 1 to 9999."
		msgText(2) = "The group name must be at least five characters long."
		msgText(3) = "The group code you selected has been assigned already.<br>Please choose another group number or <a href='log_edit.asp?gc=" & eCodeInfo & "' class='linkMed'>edit the group " & eCodeInfo & " log entry</a>."
		msgText(4) = "The user / password you chose is not acceptable,<br>please choose another."
		msgText(5) = "Please enter a valid date when this group was started."
		msgText(6) = "A valid username is required if users are<br>allowed to use the inventory as part of a group.<br>Please enter at least 5 characters for the username."
		msgText(7) = "A valid password is required if users are<br>allowed to use the inventory as part of a group.<br>Please enter at least 5 characters for the password."
		msgText(8) = "The focal password you chose is not acceptable,<br>please choose another."
		msgText(9) = "The Asset-T user / password you chose is not acceptable,<br>please choose another."
		msgText(10) = "A valid Asset-T username is required if users are<br>allowed to use the inventory as part of a group.<br>Please enter at least 5 characters for the username."
		msgText(11) = "A valid Asset-T password is required if users are<br>allowed to use the inventory as part of a group.<br>Please enter at least 5 characters for the password."
		msgText(12) = "The Asset-P user / password you chose is not acceptable,<br>please choose another."
		msgText(13) = "The aspirational user / password you chose is not acceptable,<br>please choose another."
		msgText(14) = "A valid A-ASI/OASI username is required if users are<br>allowed to use the inventory as part of a group.<br>Please enter at least 5 characters for the username."
		msgText(15) = "A valid A-ASI/OASI password is required if users are<br>allowed to use the inventory as part of a group.<br>Please enter at least 5 characters for the password."
		msgText(16) = "The A-focal password you chose is not acceptable,<br>please choose another."
		msgText(17) = "The A-Evaluator password you chose is not acceptable,<br>please choose another."
		msgText(18) = "A valid Focal username is required if users are<br>allowed to use the inventory as part of a group.<br>Please enter at least 5 characters for the username."
		msgText(19) = "A valid Focal password is required if users are<br>allowed to use the inventory as part of a group.<br>Please enter at least 5 characters for the password."
		msgText(20) = "A valid A-Focal username is required if users are<br>allowed to use the inventory as part of a group.<br>Please enter at least 5 characters for the username."
		msgText(21) = "A valid A-Focal password is required if users are<br>allowed to use the inventory as part of a group.<br>Please enter at least 5 characters for the password."
		msgText(22) = "A valid A-Evaluator username is required if users are<br>allowed to use the inventory as part of a group.<br>Please enter at least 5 characters for the username."
		msgText(23) = "A valid A-Evaluator password is required if users are<br>allowed to use the inventory as part of a group.<br>Please enter at least 5 characters for the password."
		msgText(24) = "A valid Asset-P username is required if users are<br>allowed to use the inventory as part of a group.<br>Please enter at least 5 characters for the username."
		msgText(25) = "A valid Asset-P password is required if users are<br>allowed to use the inventory as part of a group.<br>Please enter at least 5 characters for the password."
		msgText(26) = "A valid Evaluator username is required if users are<br>allowed to use the inventory as part of a group.<br>Please enter at least 5 characters for the username."
		msgText(27) = "A valid Evaluator password is required if users are<br>allowed to use the inventory as part of a group.<br>Please enter at least 5 characters for the password."
		msgText(28) = "The focal person relevant information text you entered is limited to 250 characters."
		msgText(29) = "The A-focal person relevant information text you entered is limited to 250 characters."
		msgText(30) = "Please enter the focal person's gender"
		msgText(31) = "Please enter the A-focal person's gender"
		msgText(32) = "The focal person's age must be at least 18"
		msgText(33) = "The A-focal person's age must be at least 18"
		msgText(34) = "Please enter the focal person's first name"
		msgText(35) = "Please enter the focal person's last name"
		msgText(36) = "Please enter the A-focal person's first name"
		msgText(37) = "Please enter the A-focal person's last name"
		msgText(38) = "There must be at least one evaluator taking a 360 or one A-evaluator taking an A-360"
		msgText(39) = "Please enter the number of evaluators taking a 360 or A-evaluators taking an A-360"
		msgText(40) = "Please tell us how many ASI, OASI, ASSET, or Aspirational ASI/OASI participants you expect in this group.<br>The total value cannot be zero."
		msgText(41) = "There must be at least one evaluator taking a 360 with a 360 Focal person"
		msgText(42) = "There must be at least one A-evaluator taking an A-360 with an A-360 Focal person"
		msgText(43) = "You must select a Group rate"
		msgText(44) = "You must enter an Ending Date"

		select case (right(eCode,1))
			case 1,3
				onLoad = "document.editForm.groupCode.focus();"
			case 2
				onLoad = "document.editForm.groupName.focus();"
			case 4,7
				onLoad = "document.editForm.password.focus();"
			case 5
				onLoad = "document.editForm.dateCollected.focus();"
			case 6
				onLoad = "document.editForm.userName.focus();"
		end select
	end if
	
	leaderName = getGroupLeaderName("",ID) ' functions_record_display
	if isNull(leaderName) or leaderName = "" then leaderName = "No leader name on file"
	leaderEmail = getGroupLeaderEmail(ID) ' functions_record_display
	leaderPhone = getGroupLeaderPhone(ID) ' functions_record_display
		
	pageInfoSaveHtml = "&nbsp;&nbsp;&nbsp;<img src='../images/system/icon_system_save.gif' width='18' height='18'>&nbsp;<a href='javascript:send();' class='linkMed'>Save Information</a>&nbsp;"
	pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='" & frameName & ".asp?search=hold' class='linkMed'>Exit Without Saving</a>"
	if isNumeric(groupCode) and groupCode > "0" then pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>Exit Without Saving</a>"
	
'	emailLinkIcon = "<a href='mailto:" & leaderEmail & "'><img src='../images/system/icon_envelope.gif' border='0' alt='Email " & leaderEmail & "'></a>"
	emailLink = "<a href='mailto:" & leaderEmail & "' class='linkMed'>Leaders email</a>"
	if isNull(leaderEmail) or leaderEmail = "" then emailLink = ""
	
	emailAddressLink = "<a href='mailto:" & leaderEmail & "' class='linkMed'>" & leaderEmail & "</a>"
	if isNull(leaderEmail) or leaderEmail = "" then emailAddressLink = ""
	
'	If this is not an admin logged in, restrict Certified Practitioners to one group
	if not session("adminAccess") and session("groupCode") <> groupCode then Response.Redirect("menu_group_leader.asp?msgCode=1")
		
	leaderNameLink = ""
'	if ID > "0" then leaderNameLink = "<a href='leaders_edit.asp?ID=" & ID  & "' class='formFieldLink'><img src='../images/system/icon_system_leaders_edit.gif' width='18' height='18' border='0'>&nbsp;" & leaderName  & "</a>"
	if ID > "0" then leaderNameLink = "<a href='leaders_edit.asp?ID=" & ID  & "' class='formFieldLink'>Group leader</a>"

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>
<script src="/Scripts/jquery/js/jquery-1.8.2.js"></script>
<script type="text/JavaScript">
<!--
	function send() {
		if (validate()) { document.editForm.submit(); }  // Submit form
		return;
		}// send

	function validate() {
		form = document.editForm;
		// groupName
		if ( form.groupName.value.length < 5 ) {
			alert ("The group name must be at least five characters long.");
			form.groupName.focus();
			form.groupName.select();
			return false;
			}
		// groupCode
		if ( form.groupCode.value < 1 || form.groupCode.value > 9999 ) {
			alert ("Please enter a valid group code from 1 to 9999.");
			form.groupCode.focus();
			form.groupCode.select();
			return false;
			}

		if ( form.orderTypeID.value < 1 ) {
			alert ("Please select a Group rate.");
			form.orderTypeID.focus();
			form.orderTypeID.select();
			return false;
			}

		return true;
		}// validate

	function deleteRecord() {
		if (confirm("You are about to delete this <%=pageSingle%> and the action is permanent. Do you wish to proceed?")) {
			document.deleteForm.submit();
			}
		}// deleteRecord()
	
	function recalcGroup(subURL) {
		if (confirm("You are about to recalculate the record count totals for this group and any changes made on this page will not be saved. (The entire group log is automatically recalculated nightly.) Do you wish to proceed?")) {
			location.href = subURL;
			}
		}// recalcLog()
		
	function setTodaysDate(fieldName) {
		document.editForm [fieldName].value = '<%=date()%>';
//		if (fieldName == 'dateClosed' && <%=logID%> > 0 ) {
		if (fieldName == 'dateClosed' ) {
			if ( confirm('Do you want to disable online inventory access for group <%=groupCode%> participants also?')) {
				document.editForm.asiAllowed.checked = false;
				document.editForm.oasiAllowed.checked = false;
				document.editForm.aspAsiAllowed.checked = false;
				document.editForm.aspOasiAllowed.checked = false;
				if (document.editForm.assetAllowed) {document.editForm.assetAllowed.checked = false;}
				document.editForm.assetTaskAllowed.checked = false;
				document.editForm.assetPosAllowed.checked = false;
				document.editForm.asi360Allowed.checked=false;
				document.editForm.aspAsi360Allowed.checked=false;
				} // confirm
			if ( confirm('Do you want to disable the ability for group <%=groupCode%> participants to view their results online?')) {
				document.editForm.resultsAccess.checked = false;
				} // confirm
			}
			
		} // setTodaysDate
		
	function chgGroupType() {
		//changing group types
		var f = document.editForm;
		var grptyp=0;
		for (i = 0; i <f.groupTypeID.length; i++) {
			if (f.groupTypeID[i].checked) {
				grptyp = f.groupTypeID[i].value;
				break;
			}
		}
		f.groupTypeIDh.value = grptyp;
		//initialize
		var asiAccessDisp = document.getElementById('asiAccessDisp');
		var oasiAccessDisp = document.getElementById('oasiAccessDisp');
		var aspAsiAccessDisp = document.getElementById('aspAsiAccessDisp');
		var aspOasiAccessDisp = document.getElementById('aspOasiAccessDisp');
		var assetAccessDisp = document.getElementById('assetAccessDisp');
		var assetTaskAccessDisp = document.getElementById('assetTaskAccessDisp');
		var assetPosAccessDisp = document.getElementById('assetPosAccessDisp');
		//var access360Disp = document.getElementById('access360Disp');
		//var accessAsp360Disp = document.getElementById('accessAsp360Disp');

		var asiCountDisp = document.getElementById('asiCountDisp');
		var oasiCountDisp = document.getElementById('oasiCountDisp');
		var aspAsiCountDisp = document.getElementById('aspAsiCountDisp');
		var aspOasiCountDisp = document.getElementById('aspOasiCountDisp');
		var assetCountDisp = document.getElementById('assetCountDisp');
		var assetTaskCountDisp = document.getElementById('assetTaskCountDisp');
		var assetPosCountDisp = document.getElementById('assetPosCountDisp');
		var evaluatorsCountDisp = document.getElementById('evaluatorsCountDisp');
		var aspEvalCountDisp = document.getElementById('aspEvalCountDisp');
		
		var focalPersonInfoDisp1 = document.getElementById('focalPersonInfoDisp1');
		var focalPersonInfoDisp2 = document.getElementById('focalPersonInfoDisp2');
		var focalPersonInfoDisp3 = document.getElementById('focalPersonInfoDisp3');
		var focalPersonInfoDisp = document.getElementById('focalPersonInfoDisp');

		if (grptyp==2) { //360 group = 2
			asiAccessDisp.style.display='none';
			oasiAccessDisp.style.display='none';
			aspAsiAccessDisp.style.display='none';
			aspOasiAccessDisp.style.display='none';
			assetAccessDisp.style.display='none';
			assetTaskAccessDisp.style.display='none';
			assetPosAccessDisp.style.display='none';

			asiCountDisp.style.display='';
			oasiCountDisp.style.display='none';
			aspAsiCountDisp.style.display='';
			aspOasiCountDisp.style.display='none';
			assetCountDisp.style.display='none';
			assetTaskCountDisp.style.display='none';
			assetPosCountDisp.style.display='none';
			evaluatorsCountDisp.style.display='';
			aspEvalCountDisp.style.display='';
			
			focalPersonInfoDisp1.style.display='';
			focalPersonInfoDisp2.style.display='';
			focalPersonInfoDisp3.style.display='';
			focalPersonInfoDisp.style.display='';
			
			f.asiAllowed.checked=<%if asiAllowed then%>true<%else%>false<%end if%>;
			f.aspAsiAllowed.checked=<%if aspAsiAllowed then%>true<%else%>false<%end if%>;
			f.oasiAllowed.checked=false;
			f.aspOasiAllowed.checked=false;
			if (f.assetAllowed) { f.assetAllowed.checked=false; }
			f.assetTaskAllowed.checked=false;
			f.assetPosAllowed.checked=false;
			f.asi360Allowed.checked=<%if asi360Allowed then%>true<%else%>false<%end if%>;
			f.aspAsi360Allowed.checked=<%if aspAsi360Allowed then%>true<%else%>false<%end if%>;
			f.asiUsers.value="<%if asiAllowed then%>1<%else%>0<%end if%>"; //only one asi user in 360 group
			f.asiUsersh.value="<%if asiAllowed then%>1<%else%>0<%end if%>"; //save when asiUsers disabled
			f.asiUsers.disabled=<%if asiAllowed then%>true<%else%>true<%end if%>; //always disable, change 360Users to affect count
			f.aspAsiUsers.value="<%if aspAsiAllowed then%>1<%else%>0<%end if%>"; //only one asi user in 360 group
			f.aspAsiUsersh.value="<%if aspAsiAllowed then%>1<%else%>0<%end if%>"; //save when asiUsers disabled
			f.aspAsiUsers.disabled=<%if aspAsiAllowed then%>true<%else%>true<%end if%>; //always disable, change asp360users to affect count
		} else { //regular group = 1
			asiAccessDisp.style.display='';
			oasiAccessDisp.style.display='';
			aspAsiAccessDisp.style.display='';
			aspOasiAccessDisp.style.display='';
			assetAccessDisp.style.display='';
			assetTaskAccessDisp.style.display='';
			assetPosAccessDisp.style.display='';

			asiCountDisp.style.display='';
			oasiCountDisp.style.display='';
			aspAsiCountDisp.style.display='';
			aspOasiCountDisp.style.display='';
			assetCountDisp.style.display='';
			assetTaskCountDisp.style.display='';
			assetPosCountDisp.style.display='';
			evaluatorsCountDisp.style.display='none';
			aspEvalCountDisp.style.display='none';
			
			focalPersonInfoDisp1.style.display='none';
			focalPersonInfoDisp2.style.display='none';
			focalPersonInfoDisp3.style.display='none';
			focalPersonInfoDisp.style.display='none';

			f.asi360Allowed.checked=false;
			f.asi360Users.value="0"; //no 360 users in regular group
			f.aspAsi360Allowed.checked=false;
			f.aspAsi360Users.value="0"; //no A-360 users in regular group
			f.asiUsers.disabled=false;
			f.asiUsersh.value=f.asiUsers.value; //restore in case disabled
			f.aspAsiUsers.disabled=false;
			f.aspAsiUsersh.value=f.aspAsiUsers.value; //restore in case disabled
		}
	} //chgGroupType()
	
	function updateAsiUsersHidden(txt) {
		//save asiUsers value if it becomes disabled
		var f = document.editForm;	
		f.asiUsersh.value=txt.value;
	} //updateAsiUsersHidden()
	
	function updateAspAsiUsersHidden(txt) {
		//save asiUsers value if it becomes disabled
		var f = document.editForm;	
		f.aspAsiUsersh.value=txt.value;
	} //updateAspAsiUsersHidden()
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; width: 180px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; width: 70px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatLong { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; width: 460px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; width: 180px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 80px; width: 460px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	#wrapper{
		display: none;
	}
</style>

</head>

<body onLoad="<%=onLoad & onLoadMenu%>">
<div id="wrapper">
<!--#include virtual='/ssi/banner_admin.asp'-->
  
<form method="post" action="<%=frameName%>_update.asp?logID=<%=logID%>" id="editForm" name="editForm">
<input type="hidden" name="dateAdded" value="<%=dateAdded%>">
<input type="hidden" name="dateUpdated" value="<%=dateUpdated%>">
<input type="hidden" name="activeRecord" value="<%=activeRecord%>">
<input type="hidden" name="cID" value="<%=cID%>">
<input type="hidden" name="dateClosedChk" value="<%=dateClosed%>">
<input type="hidden" name="leaderID" value="<%=leaderID%>">

<div align="center"><center>
<table class="tableStyle2a" border="0" cellspacing="0" cellpadding="0" width="<%=tableWidth%>">
  <tr class="heading1">
	<td width="150"><img src="../images/spacer.gif" width="140" height="1"></td>
	<td width="190"><img src="../images/spacer.gif" width="180" height="1"></td>
	<td width="210"><img src="../images/spacer.gif" width="220" height="1"></td>
	<td width="110"><img src="../images/spacer.gif" width="120" height="1"></td>
  </tr>
  <tr class="heading1">
    <td class="tableStyle2aDiv" colspan="<%=colSpan-2%>" height="26"><%=basePageTitle%><%=pageTitle%></td>
    <td class="tableStyle2aDiv" colspan="2" align="right"><%=pageInfoSaveHtml%></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="<%=tableWidth%>" height="2"><br><%=pageInfo%><br><%=pageInfoDeleteHtml%><%=pageInfoExitHtml%><br><%=viewGroupHtml%><%=viewSummaryHtml%><%=viewInvoicesHtml%>&nbsp;</td>
  </tr>
  <tr>
    <td colspan="<%=colSpan%>">
<%
	if logID > 0 then

		if dateAdded <> "" AND not isnull(dateAdded) then dateAddedFormatted = FormatDateTime(dateAdded,vbShortDate)
		if dateUpdated <> "" AND not isnull(dateUpdated) then dateUpdatedFormatted = FormatDateTime(dateUpdated,vbShortDate)
		Response.Write("This Group was added to the database on " & dateAddedFormatted & " and was last updated on " & dateUpdatedFormatted & ".")

		if not activeRecord then
			dateDeletedText = dateDeleted
			if not isDate(dateDeleted) then dateDeletedText = "<i>Date Unknown</i>"
			
			deletedByAdminIDText = getAdminName(deletedByAdminID) ' ../functions_extras
			
			Response.Write("<br>This Group Log Entry was <b>De-Activated</b> on " & dateDeletedText & " by " & deletedByAdminIDText )
			Response.Write("&nbsp;&nbsp;&nbsp;&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href=""javascript:document.editForm.activeRecord.value='true';document.editForm.submit();"" class='linkMed'>Re-Activate</a>" )
	'		else
	'			Response.Write("<input type='hidden' name='activeRecord' value='true'>" & chr(10))
		end if
	end if
%>
	</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  
<%
	call displayValidationMsgArray(eCode,false) ' false = multiMessage: ../ssi/functions_extras.asp
%>
  <tr class="formField">
	<td height="22">Date collected:&nbsp;<font class="formFieldReq">*</font></td>
	<td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormatShort" name="dateCollected" size="4" value="<%=dateCollected%>"><%if isNull(dateCollected) or dateCollected = "" then Response.Write("&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href=""javascript:setTodaysDate('dateCollected');"" class='linkMed'>Enter todays date</a>")%>&nbsp;&nbsp;<font class="formFieldReq">* Required fields</font></td>
  </tr>
  <tr class="formField">
	<td height="22">Ending date:&nbsp;<font class="formFieldReq">*</font></td>
	<% if dateEnd <> "" AND not isnull(dateEnd) then dateEndFormatted = FormatDateTime(dateEnd,vbShortDate) %>
	<td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormatShort" name="dateEnd" size="4" value="<%=dateEndFormatted%>">&nbsp;&nbsp;<font class="fontSmall">(Approximate date the group should be closed)</font></td>
  </tr>
  <tr class="formField">
	<td height="22">Date closed:&nbsp;</td>
	<% if dateClosed <> "" AND not isnull(dateClosed) then dateClosedFormatted = FormatDateTime(dateClosed,vbShortDate) %>
	<td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormatShort" name="dateClosed" size="4" value="<%=dateClosedFormatted%>">&nbsp;&nbsp;<font class="fontSmall">(Actual date the group has closed)</font>&nbsp;&nbsp;<%if isNull(dateClosed) or dateClosed = "" then Response.Write("&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href=""javascript:setTodaysDate('dateClosed');"" class='linkMed'>Enter todays date</a>")%></td>
  </tr>
  <tr class="formField">
	<td height="22">Group name:&nbsp;<font class="formFieldReq">*</font></td>
	<td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormatLong" name="groupName" size="45" maxlength="100" value="<%=groupName%>"></td>
  </tr>
  <tr class="formField">
	<td height="22">Company name:&nbsp;<font class="formFieldReq">*</font></td>
	<td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormatLong" name="companyName" size="45" maxlength="100" value="<%=companyName%>"></td>
  </tr>
  <tr class="formField">
	<td height="22">Group code:&nbsp;<font class="formFieldReq">*</font></td>
	<td colspan='<%=colSpan-1%>'>
<%	if logID = 0 then ' new log entry, allow group code to be edited	
%>	  
		<input type="text" class="editFormTextFormatShort" name="groupCode" size="4" value="<%=groupCode%>" onFocus="document.editForm.groupCode.select();">&nbsp;&nbsp;<font class="fontSmall">(Suggested group code)</font>
<%		else ' existing log entry, display group code only		
%>
			<%=groupCode%>&nbsp;<img src="../images/spacer.gif" width="20" height="18"><%=viewGroupHtml%>
			<input type="hidden" name="groupCode" value="<%=groupCode%>">
<%	end if			%></td>
  </tr>
  
  <tr>
	<td>Group rate:&nbsp;<font class="formFieldReq">*</font>&nbsp;</td>
	<td colspan="<%=colspan-1%>"><%=getOrderType(orderTypeID,"menu")%></td>
  </tr>

  <%if lockUserPWFields=true then%>
  <tr>
	<td height="22" colspan="3">
	<br /><em>User names and Passwords will be displayed after saving record with group code.</em>
	</td>
  </tr>
  <%end if%>
  <%'response.write "<br>groupTypeID=" & groupTypeID & ", asi360Users=" & asi360Users & ", userName=" & userName & ", lockUserPWFields=" & lockUserPWFields 'jwdbug%>
  <%if groupTypeID="2" then%>
	  <%if asi360Users > 0 then%>
		<%if not lockUserPWFields=true then%>
			<%if len(userName) >= 5 then%>
	  <tr class="formField">
		<td height="22">Evaluator Username:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormat" name="userName" size="15" maxlength="15" value="<%=userName%>"<%if lockUserPWFields=true then%> readonly style="background-color:#c0c0c0;"<%end if%>>&nbsp;&nbsp;<font class="fontSmall">(Required for participants to use a 360 Inventory online)</font></td>
	  </tr>
	  <tr class="formField">
		<td height="22">Evaluator Password:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormat" name="password" size="15" maxlength="15" value="<%=password%>"<%if lockUserPWFields=true then%> readonly style="background-color:#c0c0c0;"<%end if%>>&nbsp;&nbsp;<font class="fontSmall">(Required for participants to use a 360 Inventory online)</font></td>
	  </tr>
			<%else%>
			<input type="hidden" name="userName" value="<%=userName%>">
			<input type="hidden" name="password" value="<%=password%>">
			<%end if%>
		<%else%>
		<input type="hidden" name="userName" value="<%=userName%>">
		<input type="hidden" name="password" value="<%=password%>">
		<%end if%>
	  <%end if%>
	  <%if aspAsi360Users > 0 then%>
		<%if not lockUserPWFields=true then%>
		<%if len(aspuserName) >= 5 then%>
	  <tr class="formField">
		<td height="22">A-Evaluator Username:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormat" name="aspuserName" size="15" maxlength="15" value="<%=aspuserName%>"<%if lockUserPWFields=true then%> readonly style="background-color:#c0c0c0;"<%end if%>>&nbsp;&nbsp;<font class="fontSmall">(Required for participants to use an A-360 Inventory online)</font></td>
	  </tr>
	  <tr class="formField">
		<td height="22">A-Evaluator Password:&nbsp;<font class="formFieldReq">*</font></td>
		<td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormat" name="asppassword" size="15" maxlength="15" value="<%=asppassword%>"<%if lockUserPWFields=true then%> readonly style="background-color:#c0c0c0;"<%end if%>>&nbsp;&nbsp;<font class="fontSmall">(Required for participants to use an A-360 Inventory online)</font></td>
	  </tr>
			<%else%>
			<input type="hidden" name="aspuserName" value="<%=aspuserName%>">
			<input type="hidden" name="asppassword" value="<%=asppassword%>">
			<%end if%>
		<%else%>
		<input type="hidden" name="aspuserName" value="<%=aspuserName%>">
		<input type="hidden" name="asppassword" value="<%=asppassword%>">
		<%end if%>
	  <%end if%>
  <%else%>
	<%if asiUsers > 0 or oasiUsers > 0 then%>
	  <tr class="formField">
		<td height="22">Username:&nbsp;<font class="formFieldReq"></font></td>
		<td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormat" name="userName" size="15" maxlength="15" value="<%=userName%>"<%if lockUserPWFields=true then%> readonly style="background-color:#c0c0c0;"<%end if%>>&nbsp;&nbsp;<font class="fontSmall">(Required for participants to use an ASI/OASI Inventory online)</font></td>
	  </tr>
	  <tr class="formField">
		<td height="22">Password:&nbsp;<font class="formFieldReq"></font></td>
		<td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormat" name="password" size="15" maxlength="15" value="<%=password%>"<%if lockUserPWFields=true then%> readonly style="background-color:#c0c0c0;"<%end if%>>&nbsp;&nbsp;<font class="fontSmall">(Required for participants to use an ASI/OASI Inventory online)</font></td>
	  </tr>
	  <%end if%>
	  <%if aspAsiUsers > 0 or aspOasiUsers > 0 then%>
	  <tr class="formField">
		<td height="22">A-Username:&nbsp;<font class="formFieldReq"></font></td>
		<td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormat" name="aspasiuserName" size="15" maxlength="15" value="<%=aspasiuserName%>"<%if lockUserPWFields=true then%> readonly style="background-color:#c0c0c0;"<%end if%>>&nbsp;&nbsp;<font class="fontSmall">(Required for participants to use an A-ASI/A-OASI Inventory online)</font></td>
	  </tr>
	  <tr class="formField">
		<td height="22">A-Password:&nbsp;<font class="formFieldReq"></font></td>
		<td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormat" name="aspasipassword" size="15" maxlength="15" value="<%=aspasipassword%>"<%if lockUserPWFields=true then%> readonly style="background-color:#c0c0c0;"<%end if%>>&nbsp;&nbsp;<font class="fontSmall">(Required for participants to use an A-ASI/A-OASI Inventory online)</font></td>
	  </tr>
	  <%end if%>
	  <%if assetTaskUsers > 0 then%>
	  <tr class="formField">
		<td height="22">Asset-T Username:&nbsp;<font class="formFieldReq"></font></td>
		<td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormat" name="assetTaskUsername" size="15" maxlength="15" value="<%=assetTaskUsername%>"<%if lockUserPWFields=true then%> readonly style="background-color:#c0c0c0;"<%end if%>>&nbsp;&nbsp;<font class="fontSmall">(Required for participants to use a Asset-T Inventory online)</font></td>
	  </tr>
	  <tr class="formField">
		<td height="22">Asset-T Password:&nbsp;<font class="formFieldReq"></font></td>
		<td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormat" name="assetTaskPassword" size="15" maxlength="15" value="<%=assetTaskPassword%>"<%if lockUserPWFields=true then%> readonly style="background-color:#c0c0c0;"<%end if%>>&nbsp;&nbsp;<font class="fontSmall">(Required for participants to use an Asset-T Inventory online)</font></td>
	  </tr>
	  <%end if%>
	  <%if assetPosUsers > 0 then%>
	  <tr class="formField">
		<td height="22">Asset-P Username:&nbsp;<font class="formFieldReq"></font></td>
		<td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormat" name="assetPosUsername" size="15" maxlength="15" value="<%=assetPosUsername%>"<%if lockUserPWFields=true then%> readonly style="background-color:#c0c0c0;"<%end if%>>&nbsp;&nbsp;<font class="fontSmall">(Required for participants to use an Asset-P Inventory online)</font></td>
	  </tr>
	  <tr class="formField">
		<td height="22">Asset-P Password:&nbsp;<font class="formFieldReq"></font></td>
		<td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormat" name="assetPosPassword" size="15" maxlength="15" value="<%=assetPosPassword%>"<%if lockUserPWFields=true then%> readonly style="background-color:#c0c0c0;"<%end if%>>&nbsp;&nbsp;<font class="fontSmall">(Required for participants to use an Asset-P Inventory online)</font></td>
	  </tr>
	  <%end if%>
  <%end if%>
  
  <input type="hidden" name="leaderName" value="<%=leaderName%>">
  
  <tr class="formField">
	<td height="22"><%=leaderNameLink%>:&nbsp;</td>
	<td colspan="<%=colSpan-1%>">
<%
'	display group leader select drop down menu
	response.write("<select class='editFormSelectFieldFormat' name='ID'>" & chr(10))
	Response.Write("<option value=''>- Select a Group Leader</option>" & chr(10))
'	Use special SQL to display a leader in the menu if they are in-active
	SQL = "SELECT account.ID, account.firstName, account.lastName FROM records.account WHERE accountType=2 AND (activeRecord=1 OR ID=" & ID & ") ORDER BY firstName"
	rsDB.open SQL, recordsConn, 0, 1
	while not rsDB.eof
		Response.Write("<option value='" & rsDB("ID") & "'")
		if cStr(ID) = cStr(rsDB("ID")) then Response.Write(" selected")
		Response.Write(">" & rsDB("firstName") & " " & rsDB("lastName") & "</option>" & chr(10))
		rsDB.movenext
	wend
	rsDB.close
	Response.Write("</select>" & chr(10))

%>
	</td>
  </tr>
  <tr class="formField">
	<td height="22"><%=emailLink%>:&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><input type="hidden" name="leaderEmail" value="<%=leaderEmail%>"><%=emailAddressLink%></td>
  </tr>
  <tr class="formField">
	<td height="22">Leaders phone#:&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><input type="hidden" name="leaderPhone" value="<%=leaderPhone%>"><%=leaderPhone%></td>
  </tr>   
  <tr class="formField">
	<td height="22">Group Description:&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><textarea rows="6" class="editFormTextAreaFormat" name="notes" cols="45"><%=notes%></textarea></td>
  </tr>
  <tr class="formField">
	<td height="22">Admin Notes:&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><textarea rows="6" class="editFormTextAreaFormat" name="adminNotes" cols="45"><%=adminNotes%></textarea></td>
  </tr>
  
  <tr class="formField">
	<td height="22" colspan="2">&nbsp;</td>
  </tr>
  <tr class="formField">
    <td height="22" colspan='<%=colSpan%>'><strong>Group Options</strong></td>
  </tr>

  <tr class="formField">
	<td height="22" class="rowDivider">Group type:&nbsp;<font class="formFieldReq">*</font></td>
	<td colspan="<%=colSpan-1%>" class="rowDivider">
		<%if groupTypeID="1" then%><strong><%end if%><input type="radio" name="groupTypeID" value="1" onClick="chgGroupType();"<%if groupTypeID="1" then%> checked<%end if%>>ASI, OASI or ASSET<%if groupTypeID="1" then%></strong><%end if%>&nbsp;&nbsp;&nbsp;&nbsp;
		<%if groupTypeID="2" then%><strong><%end if%><input type="radio" name="groupTypeID" value="2" onClick="chgGroupType();"<%if groupTypeID="2" then%> checked<%end if%>>360 Focus Group<%if groupTypeID="2" then%></strong><%end if%>
		<input type="hidden" name="groupTypeIDh" value="<%=groupTypeID%>">
<%
'	display group type select drop down menu
'	response.write("<select class='editFormSelectFieldFormat' name='groupTypeID' onchange='chgGroupType(this)'>" & chr(10))
'	response.Write("<option value=''>- Select a Group Type</option>" & chr(10))
'	SQL = "SELECT groupTypes.groupTypeID, groupTypes.groupType FROM groupTypes WHERE activeRecord=true ORDER BY groupTypeID"
'	rsDB.open SQL, logConn, 0, 1
'	while not rsDB.eof
'		Response.Write("<option value='" & rsDB("groupTypeID") & "'")
'		if cStr(groupTypeID) = cStr(rsDB("groupTypeID")) then Response.Write(" selected")
'		Response.Write(">" & rsDB("groupType") & "</option>" & chr(10))
'		rsDB.movenext
'	wend
'	rsDB.close
'	Response.Write("</select>" & chr(10))
	set rsDB = Nothing
%>
	</td>
  </tr>
  <tr>
	<td height='22' class="rowDivider">Skip Demographics:&nbsp;</td>
	<%if skipSect3 = true then skipSect3="y" else skipSect3="n"%>
    <td colspan='<%=colSpan-1%>' class="rowDivider"><input type='checkbox' name='skipSect3' value='true' <%if skipSect3="y" then Response.Write(" checked")%>>Yes&nbsp;&nbsp;<small>(Allows skipping Section 3)</td>
  </tr>
  <tr>
	<td height='22' class="rowDivider">User privacy:&nbsp;</td>
    <td colspan='<%=colSpan-1%>' class="rowDivider"><input type='checkbox' name='userPrivacy' value='true' <%if userPrivacy then Response.Write(" checked")%>>Yes&nbsp;&nbsp;<small>(Personal data for participants is ALWAYS kept private from the group leader)</td>
  </tr>
  <tr class="formField">
	<td height="22">Results access:&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><input type="checkbox" name="resultsAccess" value="true" <%if resultsAccess then Response.Write(" checked")%>>Yes&nbsp;&nbsp;<small>(Allows a person part of this group to view results online for free)</small></td>
  </tr>
  
  <tr class="formField">
	<td height="22" colspan='<%=colSpan%>'></td>
  </tr>
  <tr class="formField">
	<td height="22" colspan='<%=colSpan%>' style="border-top:#ccc; border-left:#ccc;"><strong>Assessment Access</strong></td>
  </tr>
  <tr class="formField" id="asiAccessDisp">
	<td height="22" class="rowDivider">ASI:&nbsp;</td>
	<td colspan='<%=colSpan-1%>'  class="rowDivider"><input type="checkbox" name="asiAllowed" value="true" <%if asiAllowed then Response.Write(" checked")%>>Yes&nbsp;&nbsp;<small>(Allows use of the ASI Inventory with the assigned username and password)</small></td>
  </tr>
  <tr class="formField" id="oasiAccessDisp">
	<td height="22" class="rowDivider">OASI:&nbsp;</td>
	<td colspan='<%=colSpan-1%>'  class="rowDivider"><input type="checkbox" name="oasiAllowed" value="true" <%if oasiAllowed then Response.Write(" checked")%>>Yes&nbsp;&nbsp;<small>(Allows use of the OASI Inventory with the assigned username and password)</small></td>
  </tr>
  <tr class="formField" id="aspAsiAccessDisp">
	<td height="22" class="rowDivider">A-ASI:&nbsp;</td>
	<td colspan='<%=colSpan-1%>' class="rowDivider"><input type="checkbox" name="aspAsiAllowed" value="true" <%if aspAsiAllowed then Response.Write(" checked")%>>Yes&nbsp;&nbsp;<small>(Allows use of the A-ASI Inventory with the assigned username and password)</small></td>
  </tr>
  <tr class="formField" id="aspOasiAccessDisp">
	<td height="22"  class="rowDivider">A-OASI:&nbsp;</td>
	<td colspan='<%=colSpan-1%>' class="rowDivider"><input type="checkbox" name="aspOasiAllowed" value="true" <%if aspOasiAllowed then Response.Write(" checked")%>>Yes&nbsp;&nbsp;<small>(Allows use of the A-OASI Inventory with the assigned username and password)</small></td>
  </tr>
  <%if (assetUsers > 0 or assetCount > 0) and assetAllowed then%>
  <tr class="formField tableFont2" id="assetAccessDisp">
	<td height="22" class="rowDivider">ASSET:&nbsp;</td>
	<td colspan='<%=colSpan-1%>' class="rowDivider"><input type="checkbox" name="assetAllowed" value="true" <%if assetAllowed then Response.Write(" checked")%>>Yes&nbsp;&nbsp;<small>(Allows use of the ASSET Inventory with the assigned asset username and password)</small></td>
  </tr>
  <%else%><span id="assetAccessDisp"></span>
  <%end if%>
  <tr class="formField" id="assetTaskAccessDisp">
	<td height="22" class="rowDivider">ASSET-T:&nbsp;</td>
	<td colspan='<%=colSpan-1%>' class="rowDivider"><input type="checkbox" name="assetTaskAllowed" value="true" <%if assetTaskAllowed then Response.Write(" checked")%>>Yes&nbsp;&nbsp;<small>(Allows use of the ASSET-T Inventory with the assigned asset username and password)</small></td>
  </tr>
  <tr class="formField" id="assetPosAccessDisp">
	<td height="22">Asset-P:&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><input type="checkbox" name="assetPosAllowed" value="true" <%if assetPosAllowed then Response.Write(" checked")%>>Yes&nbsp;&nbsp;<small>(Allows use of the ASSET-P Inventory with the assigned asset username and password)</small></td>
  </tr>
  
  <!--
  <tr class="formField" id="access360Disp">
	<td height="22">360 Access:&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><input type="checkbox" name="asi360Allowed" value="true" <%if asi360Allowed then Response.Write(" checked")%>>Yes&nbsp;&nbsp;<small>(Allows use of the 360 Focus Group with the assigned username and password)</small></td>
  </tr>
  <tr class="formField" id="access360Disp">
	<td height="22">A-360 Access:&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><input type="checkbox" name="asi360Allowed" value="true" <%if aspAsi360Allowed then Response.Write(" checked")%>>Yes&nbsp;&nbsp;<small>(Allows use of the A-360 Focus Group with the assigned username and password)</small></td>
  </tr>
  -->
  <input type="hidden" name="asi360Allowed" value=<%=asi360Allowed%>>
  <input type="hidden" name="aspAsi360Allowed" value=<%=aspAsi360Allowed%>>
  
  <tr class="formField">
	<td height="22" colspan='<%=colSpan%>'></td>
  </tr>
  <tr class="formField">
	<td height="22" colspan='<%=colSpan%>'><strong>Halo Effect Lockout<br>haloEffect: <%=haloEffect%></strong></td>
  </tr>
  <tr>
	<td height='22' class="rowDivider">ASI, OASI, A-ASI, A-OASI</td>
	<%if haloEffect = true then haloEffect="y" else haloEffect="n"%>
    <td colspan='<%=colSpan-1%>' class="rowDivider"><input type='checkbox' name='haloEffect' value='true' <%if haloEffect="y" then Response.Write(" checked")%>>Yes&nbsp;&nbsp;<small>(3 day waiting period between Assessments)</td>
  </tr>

  <tr>
  <tr>
    <td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
  <tr>
    <td class="tableStyle2aDiv" colspan="<%=colSpan%>" align="center">&nbsp;</td>
  </tr>
  <tr class="heading1">
    <td colspan="<%=colSpan-2%>" ><font class="fontHeading"><%=pageInfoExitHtml%></font></td>
    <td colspan="2" align="right"><%=pageInfoSaveHtml%></td>
  </tr><!--
  <tr>
	<td colspan="<%=colSpan%>">	<img src="../images/spacer_h1.gif" width="<%=tableWidth%>" height="2"></td>
  </tr>-->
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="20"></td>
  </tr>

<input type="hidden" name="asiCountM" value="<%=asiCountM%>">
<input type="hidden" name="asiCountF" value="<%=asiCountF%>">
<!-- add nonbinary 01172020 -->
<input type="hidden" name="asiCountN" value="<%=asiCountN%>">
<input type="hidden" name="asiCountU" value="<%=asiCountU%>">
<input type="hidden" name="asiCount" value="<%=asiCount%>">
<input type="hidden" name="oasiCount" value="<%=oasiCount%>">
<input type="hidden" name="aspAsiCountM" value="<%=aspAsiCountM%>">
<input type="hidden" name="aspAsiCountF" value="<%=aspAsiCountF%>">
<!-- add nonbinary 01182020 -->
<input type="hidden" name="aspAsiCountN" value="<%=aspAsiCountN%>">
<input type="hidden" name="aspAsiCountU" value="<%=aspAsiCountU%>">
<input type="hidden" name="aspAsiCount" value="<%=aspAsiCount%>">
<input type="hidden" name="aspOasiCount" value="<%=aspOasiCount%>">
<input type="hidden" name="assetCount" value="<%=assetCount%>">
<input type="hidden" name="assetTaskCount" value="<%=assetTaskCount%>">
<input type="hidden" name="assetPosCount" value="<%=assetPosCount%>">
<input type="hidden" name="evaluatorCount" value="<%=evaluatorCount%>">
<input type="hidden" name="aspEvalCount" value="<%=aspEvalCount%>">
<input type="hidden" name="asi360CountM" value="<%=asi360CountM%>">
<input type="hidden" name="asi360CountF" value="<%=asi360CountF%>">
<input type="hidden" name="asi360CountU" value="<%=asi360CountU%>">
<input type="hidden" name="asi360Count" value="<%=asi360Count%>">
<input type="hidden" name="aspAsi360CountM" value="<%=aspAsi360CountM%>">
<input type="hidden" name="aspAsi360CountF" value="<%=aspAsi360CountF%>">
<input type="hidden" name="aspAsi360CountU" value="<%=aspAsi360CountU%>">
<input type="hidden" name="aspAsi360Count" value="<%=aspAsi360Count%>">

  <tr class="formField">
	<td align="left" colspan="<%=colSpan%>"><b>Users in this group:</b></td>
  </tr>
  <tr class="formField">
	<td colspan="2" height="22"><u>Expected participants</u></td>
	<td colspan="2"><u>Actual Submissions</u></td>
  </tr>
  <tr class="formField" id="asiCountDisp">
	<td height="22">ASI's:&nbsp;</td>
	<td><input type="text" class="editFormTextFormatShort" name="asiUsers" size="4" value="<%=asiUsers%>" onChange="updateAsiUsersHidden(this)"></td>
	<td>ASI's:&nbsp;</td>
	<!-- add nonbinary 01172020 -->
	<td><%=asiCount%>&nbsp;&nbsp;(M<%=asiCountM%>|F<%=asiCountF%>|N<%=asiCountN%>|U<%=asiCountU%>)</td>
  </tr>
  <input type="hidden" name="asiUsersh" value="<%=asiUsers%>">
  <tr class="formField" id="oasiCountDisp">
	<td height="22">OASI's:&nbsp;</td>
	<td><input type="text" class="editFormTextFormatShort" name="oasiUsers" size="4" value="<%=oasiUsers%>"></td>
	<td>OASI's:&nbsp;</td>
	<td><%=oasiCount%></td>
  </tr>
  <tr class="formField" id="aspAsiCountDisp">
	<td height="22">A-ASI's:&nbsp;</td>
	<td><input type="text" class="editFormTextFormatShort" name="aspAsiUsers" size="4" value="<%=aspAsiUsers%>" onChange="updateAspAsiUsersHidden(this)"></td>
	<td>A-ASI's:&nbsp;</td>
	<td><%=aspAsiCount%>&nbsp;&nbsp;(M<%=aspAsiCountM%>|F<%=aspAsiCountF%>|N<%=aspAsiCountN%>|U<%=aspAsiCountU%>)</td>
  </tr>
  <input type="hidden" name="aspAsiUsersh" value="<%=aspAsiUsers%>">
  <tr class="formField" id="aspOasiCountDisp">
	<td height="22">A-OASI's:&nbsp;</td>
	<td><input type="text" class="editFormTextFormatShort" name="aspOasiUsers" size="4" value="<%=aspOasiUsers%>"></td>
	<td>A-OASI's:&nbsp;</td>
	<td><%=aspOasiCount%></td>
  </tr>
  <%if assetUsers > 0 or assetCount > 0 then%>
  <tr class="formField" id="assetCountDisp">
	<td height="22">ASSET's:&nbsp;</td>
	<td><input type="text" class="editFormTextFormatShort" name="assetUsers" size="4" value="<%=assetUsers%>"></td>
	<td>ASSET's:&nbsp;</td>
	<td><%=assetCount%></td>
  </tr>
  <%else%><span id="assetCountDisp"></span>
  <%end if%>
  <tr class="formField" id="assetTaskCountDisp">
	<td height="22">ASSET-T's:&nbsp;</td>
	<td><input type="text" class="editFormTextFormatShort" name="assetTaskUsers" size="4" value="<%=assetTaskUsers%>"></td>
	<td>ASSET-T's:&nbsp;</td>
	<td><%=assetTaskCount%></td>
  </tr>
  <tr class="formField" id="assetPosCountDisp">
	<td height="22">Asset-P's:&nbsp;</td>
	<td><input type="text" class="editFormTextFormatShort" name="assetPosUsers" size="4" value="<%=assetPosUsers%>"></td>
	<td>Asset-P's:&nbsp;</td>
	<td><%=assetPosCount%></td>
  </tr>
  <tr class="formField" id="evaluatorsCountDisp">
	<td height="22">Evaluators:&nbsp;</td>
	<td><input type="text" class="editFormTextFormatShort" name="asi360Users" size="4" value="<%=asi360Users%>"></td>
	<td>Evaluators:&nbsp;</td>
	<td><%=asi360Count%>&nbsp;&nbsp;(M<%=asi360CountM%>|F<%=asi360CountF%>|U<%=asi360CountU%>)</td>
  </tr>
  <tr class="formField" id="aspEvalCountDisp">
	<td height="22">A-Evaluators:&nbsp;</td>
	<td><input type="text" class="editFormTextFormatShort" name="aspAsi360Users" size="4" value="<%=aspAsi360Users%>"></td>
	<td>A-Evaluators:&nbsp;</td>
	<td><%=aspAsi360Count%>&nbsp;&nbsp;(M<%=aspAsi360CountM%>|F<%=aspAsi360CountF%>|U<%=aspAsi360CountU%>)</td>
  </tr>
<%
	'if evaluatorCount > -1 then
%>
	  <!--
	  <tr class="formField">
		<td height="22">&nbsp;</td>
		<td>&nbsp;</td>
		<td>Evaluators:&nbsp;</td>
		<td><%=evaluatorCount%></td>
	  </tr>
	  -->
<%
	'end if
%>
  <tr class="formField">
	<td colspan='2'><%=recalcGroupHtml%></td>
	<td></td>
	<td></td>
  </tr>
  <tr id="focalPersonInfoDisp1">
    <td class="tableStyle2aDiv" colspan="<%=colSpan%>" align="center">&nbsp;</td>
  </tr>
  <tr class="heading1" id="focalPersonInfoDisp2">
    <td colspan="<%=colSpan-2%>" ><font class="fontHeading"><%=pageInfoExitHtml%></font></td>
    <td colspan="2" align="right"><%=pageInfoSaveHtml%></td>
  </tr>
  <tr id="focalPersonInfoDisp3">
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr id="focalPersonInfoDisp"><td class="formField" colspan="<%=colSpan%>">
	  <table>
	  <tr class="formField">
		<td align="left" colspan="2"><b>Focal Person Information (360 only):</b></td>
	  </tr>
	  <tr>
		<td height="22" nowrap>&nbsp;Focal Person First name:&nbsp;<font class="formFieldReq">*</font></td>
		<td><input class="editFormTextFormat" type="text" size="30" name="fpfirstName" value="<%=fpfirstName%>" maxlength="30">&nbsp;<font class="formFieldReq">* Required fields</font></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Focal Person Last name:&nbsp;<font class="formFieldReq">*</font></td>
		<td><input class="editFormTextFormat" type="text" size="30" name="fplastName" value="<%=fplastName%>" maxlength="30"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Focal Person Gender:&nbsp;<font class="formFieldReq">*</font></td>
		<td><select class="editFormSelectFieldFormat2" name="fpgender">
		<option value="">- Select</option>
		<option value="F"<%if fpgender="F" then%> selected<%end if%>>Female</option>
		<option value="M"<%if fpgender="M" then%> selected<%end if%>>Male</option>
		</select></td>
	  </tr>
	  <%if lockUserPWFields=true then%>
	  <tr>
		<td height="22">&nbsp;</td>
		<td colspan="<%=colSpan-1%>"><b><i>User names and Passwords will be<br />displayed after saving record with group code.</i></b>
		</td>
	  </tr>
	  <%end if%>
		<%if not lockUserPWFields=true then%>
		<%if len(fpUserName) > 0 and len(fpfirstName) > 0 then%>
	  <tr>
		<td height="22">&nbsp;Focal Username:&nbsp;<font class="formFieldReq">*</font></td>
		<td><input type="text" class="editFormTextFormat" name="fpUserName" size="15" maxlength="15" value="<%=fpUserName%>"<%if lockUserPWFields=true then%> readonly style="background-color:#c0c0c0;"<%end if%>>&nbsp;&nbsp;<font class="fontSmall">(Required for use of a 360 Inventory online)</font></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;Focal Password:&nbsp;<font class="formFieldReq">*</font></td>
		<td><input type="text" class="editFormTextFormat" name="fpPassword" size="15" maxlength="15" value="<%=fpPassword%>"<%if lockUserPWFields=true then%> readonly style="background-color:#c0c0c0;"<%end if%>>&nbsp;&nbsp;<font class="fontSmall">(Required for use of a 360 Inventory online)</font></td>
	  </tr>
			<%else%>
			<input type="hidden" name="fpUserName" value="<%=fpUserName%>">
			<input type="hidden" name="fpPassword" value="<%=fpPassword%>">
			<%end if%>
		<%end if%>
	  <tr>
		<td valign='top'>&nbsp;<font class='fontSmall'>Is this focal person familiar with the Achieving Styles Model / or previously taken an Achieving Styles Inventory? Please provide relevant information.</font>&nbsp;</td>
		<td><textarea class="editFormTextAreaFormat" cols="50" name="fpinfo" rows="4" maxlength='250' wrap="virtual"><%=fpinfo%></textarea></td>
	  </tr>
	  </table>

	  <table>
	  <tr class="formField">
		<td align="left" colspan="2"><b>A-Focal Person Information (A-360 only):</b></td>
	  </tr>
	  <tr>
		<td height="22" nowrap>&nbsp;A-Focal Person First name:&nbsp;<font class="formFieldReq">*</font></td>
		<td><input class="editFormTextFormat" type="text" size="30" name="aspfpfirstName" value="<%=aspfpfirstName%>" maxlength="30">&nbsp;<font class="formFieldReq">* Required fields</font></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;A-Focal Person Last name:&nbsp;<font class="formFieldReq"></font>*</td>
		<td><input class="editFormTextFormat" type="text" size="30" name="aspfplastName" value="<%=aspfplastName%>" maxlength="30"></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;A-Focal Person Gender:&nbsp;<font class="formFieldReq">*</font></td>
		<td><select class="editFormSelectFieldFormat2" name="aspfpgender">
		<option value="">- Select</option>
		<option value="F"<%if aspfpgender="F" then%> selected<%end if%>>Female</option>
		<option value="M"<%if aspfpgender="M" then%> selected<%end if%>>Male</option>
		</select></td>
	  </tr>
	  <%if lockUserPWFields=true then%>
	  <tr>
		<td height="22">&nbsp;</td>
		<td colspan="<%=colSpan-1%>"><b><i>User names and Passwords will be<br />displayed after saving record with group code.</i></b>
		</td>
	  </tr>
	  <%end if%>
		<%if not lockUserPWFields=true then%>
		<%if len(aspfpUserName)> 0 and len(aspfpfirstName) > 0 then%>
	  <tr>
		<td height="22">&nbsp;A-Focal Username:&nbsp;<font class="formFieldReq">*</font></td>
		<td><input type="text" class="editFormTextFormat" name="aspfpUserName" size="15" maxlength="15" value="<%=aspfpUserName%>"<%if lockUserPWFields=true then%> readonly style="background-color:#c0c0c0;"<%end if%>>&nbsp;&nbsp;<font class="fontSmall">(Required for use of an A-360 Inventory online)</font></td>
	  </tr>
	  <tr>
		<td height="22">&nbsp;A-Focal Password:&nbsp;<font class="formFieldReq">*</font></td>
		<td><input type="text" class="editFormTextFormat" name="aspfpPassword" size="15" maxlength="15" value="<%=aspfpPassword%>"<%if lockUserPWFields=true then%> readonly style="background-color:#c0c0c0;"<%end if%>>&nbsp;&nbsp;<font class="fontSmall">(Required for use of an A-360 Inventory online)</font></td>
	  </tr>
			<%else%>
			<input type="hidden" name="aspfpUserName" value="<%=aspfpUserName%>">
			<input type="hidden" name="aspfpPassword" value="<%=aspfpPassword%>">
			<%end if%>
		<%end if%>
	  <tr>
		<td valign='top'>&nbsp;<font class='fontSmall'>Is this A-focal person familiar with the Achieving Styles Model / or previously taken an Achieving Styles Inventory? Please provide relevant information.</font>&nbsp;</td>
		<td><textarea class="editFormTextAreaFormat" cols="50" name="aspfpinfo" rows="4" maxlength='250' wrap="virtual"><%=aspfpinfo%></textarea></td>
	  </tr>
	  </table>
	  </td></tr>
  <tr>
    <td class="tableStyle2aDiv" colspan="<%=colSpan%>" align="center">&nbsp;</td>
  </tr>
  <tr class="heading1">
    <td colspan="<%=colSpan-2%>" ><font class="fontHeading"><%=pageInfoExitHtml%></font></td>
    <td colspan="2" align="right"><%=pageInfoSaveHtml%></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr><!--
  <tr class="formField">
	<td height="22" colspan='2'></td>
	<td>Form used:&nbsp;</td>
	<td class="formField"><input type="text" class="editFormTextFormatShort" name="formUsed" size="10" value="<%=formUsed%>"></td>
  </tr>
  <tr class="formField">
	<td height="22" colspan='2'></td>
	<td>Cover sheet:&nbsp;</td>
	<td class="formField"><input type="checkbox" name="coverSheet" value="true" <%if coverSheet then Response.Write(" checked")%>>Yes</td>
  </tr>
  <tr class="formField">
	<td height="22" colspan='2'></td>
	<td>Extra demographics:&nbsp;</td>
	<td class="formField"><input type="checkbox" name="extraDemog" value="true" <%if extraDemog then Response.Write(" checked")%>>Yes</td>
  </tr>
  <tr class="formField">
	<td height="22" colspan='2'></td>
	<td>Code sheet:&nbsp;</td>
	<td class="formField"><input type="checkbox" name="codeSheet" value="true" <%if codeSheet then Response.Write(" checked")%>>Yes</td>
  </tr>
  <tr class="formField">
	<td height="22" colspan='2'></td>
	<td>Printout on file:&nbsp;</td>
	<td class="formField"><input type="checkbox" name="printoutFile" value="true" <%if printoutFile then Response.Write(" checked")%>>Yes</td>
  </tr>
  <tr>
    <td class="tableStyle2aDiv" colspan="<%=colSpan%>" align="center">&nbsp;</td>
  </tr>
  <tr class="heading1">
    <td colspan="<%=colSpan-2%>" ><font class="fontHeading"><%=pageInfoExitHtml%></font></td>
    <td colspan="2" align="right"><%=pageInfoSaveHtml%></td>
  </tr>-->
</table>
</center></div>

</form>

<form method="post" action="<%=frameName%>_update.asp?task=remove" id="deleteForm" name="deleteForm">
	<input type="hidden" name="box1" value="<%=groupCode%>">
</form>
<script type="text/javascript"><!--
	var f = document.editForm;
	chgGroupType();
	var lockGroup = <%=LCASE(lockGroup)%>;
	if (lockGroup==true) { //group already on file
		for (i = 0; i <f.groupTypeID.length; i++) {
			if (f.groupTypeID[i].checked) { f.groupTypeIDh.value = f.groupTypeID[i].value; }
			f.groupTypeID[i].disabled = true;
		}		
	}
	$(document).ready(function () {
		$("[name='asiAllowed']").change(function () { checkWarning('asi','ASI'); });
		$("[name='oasiAllowed']").change(function () { checkWarning('oasi','OASI'); });
		$("[name='assetAllowed']").change(function () { checkWarning('asset','Asset'); });
		$("[name='assetTaskAllowed']").change(function () { checkWarning('assetTask','Asset Task'); });
		$("[name='assetPosAllowed']").change(function () { checkWarning('assetPos','Asset Pos'); });
		$("[name='aspAsiAllowed']").change(function () { checkWarning('aspAsi','Aspirational ASI'); });
		$("[name='aspOasiAllowed']").change(function () { checkWarning('aspOasi','Aspirational OASI'); });
		$("[name='asi360Allowed']").change(function () { checkWarning('asi360','ASI 360'); });
		$("[name='aspAsi360Allowed']").change(function () { checkWarning('aspAsi360','Aspirational ASI 360'); });
		checkWarning = function (typ,txt) {
			if ($("[name='"+typ+"Allowed']").is(":checked") && $("[name='"+typ+"Users']").val() <= 0) {
				alert("*** Warning: ***\n\nYour are enabling the "+txt+" assessment\nwith no expected participants.");
			}
		};
	});	
--></script>
<!--#include virtual='/ssi/footer_admin.asp'-->
<script type="text/javascript">
$(document).ready(function () {
    $('#wrapper').fadeIn(400).removeClass('hidden');
});
</script>
</div>
</body>
</html>

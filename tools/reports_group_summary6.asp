
	<!--#include virtual='/ssi/dbconn.asp'-->

<%

	set rsDB = Server.CreateObject("ADODB.RecordSet")
	set rsDBFocal = Server.CreateObject("ADODB.Recordset")

	if isNumeric(Request.QueryString("gc")) and Request.QueryString("gc") <> "" then
'		Get the ID# of the group being selected and compare it to the currently
'		logged in member.  If passAccess is set allow admin access and set new memberID from group
		session("memberGroupCode") = cInt(Request.QueryString("gc"))
		testGroupID = getMemberIDfromGroupCode(session("memberGroupCode")) ' functions_extras
		if testGroupID = session("memberID") or session("passAccess") or session("memberID") = 887 then ' admin or leader of group
			if session("memberID") = 887 then testGroupID = session("memberID")
			session("memberID") = testGroupID ' set if this is an admin coming in
			session("memberName") = getAccountName(session("memberID")) ' set if this is an admin coming in
			session("memberAccess") = true ' set if this is an admin coming in
			session("accountType") = 2 ' set if this is an admin coming in ' group leader by default
			else ' access denied, will catch a leader trying to view a group not in their network
				set rsDB = nothing
				Response.Redirect("account_login.asp?task=logout")
		end if
		if session("passAccess") and Request.QueryString("task") = "full" then Response.Redirect("account_admin.asp")
	end if

	Response.Buffer = true
'	required to display foreign language characters in Unicode format
	CodePage = 65001
	Response.CharSet = "utf-8"

	groupCode = Request.QueryString("gc")
	'response.write groupCode
	task = Request.QueryString("task")
	if Request.Form("task") <> "" then task = Request.Form("task")

	if groupCode = "" or not isNumeric(groupCode) then Response.Redirect("../" & application("cartFolder") & "/account.asp?msgCode=6&searchText=" & groupCode)

	session("menuGroupCode") = groupCode ' for admin nav menu
	

%>

	<!--#include virtual='/ssi/functions_formatting.asp'-->

	<!--#include virtual='/ssi/functions_record_display.asp'-->

	<!--#include virtual='/ssi/display_style_scores.asp'-->

	<!--#include virtual='/ssi/functions_extras.asp'-->

	<!--#include virtual='/ssi/asi_record_display.asp'-->

	<!--#include virtual='/ssi/functions_group_summary_detail4.asp'-->

<%
'	+++++	Define page vars
	frameName = "reports_group_summary4"

	pageSingle = "group"
	pageMultiple = "groups"
	gsVersion = "4"

	personalPrivacyColor = "#666633"

	pageTitle = "Group " & groupCode & " Summary"
	basePageTitle = "<a href='../admin/reports.asp' class='linkHeading'>Reports:</a>&nbsp;"
	if not session("passAccess") then basePageTitle = ""

	msgCode = Request.QueryString("msgCode")
	dim msgText(0)
	msgText(0) = "<strong>Your group has been created successfully!</strong><br />The group is now open and ready to begin accepting Assessments. Please review the group details below and contact CLI if you have any questions.<p>To get started, click the <strong>Invite Participants</strong> button and send participants instructions to take the Assessments."


	epochTimeStamp = date2epoch(Now())
	response.cookies("epochTimeStamp") = epochTimeStamp
	response.cookies("pdfCreationActive") = "0"

'	+++++	Common html blocks
	Dim ajaxLoader
	ajaxLoader = "<img src='../images/preloaders/ajax-loader.gif'>"
	set rsDB = Server.CreateObject("ADODB.Recordset")

'	+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'	+++++	Get group log info : groupCode variable is always set
'	+++++	Same code on reports_group_summary.asp and groups_display.asp
	if isNumeric(checkNull(groupCode,"num")) then ' recalculate that groups log count entries
		rsDB.Open "SELECT info.*,infoinfo.* FROM log.info INNER JOIN log.infoinfo ON info.logID = infoinfo.logID WHERE groupCode='" & groupCode & "'", logConn,1,3
		if not rsDB.EOF then call setCount(groupCode,false) ' ../ssi/asi_record_display.asp
		rsDB.Close
	end if

	ID = 0 ' account.ID
	SQL = "SELECT info.*, infoinfo.*, assetInfo.* FROM (log.info INNER JOIN log.infoinfo ON info.logID = infoinfo.logID) LEFT JOIN log.assetInfo ON info.logID=assetInfo.logID WHERE activeRecord = 1 AND groupCode='" & groupCode & "'"

	rsDB.Open SQL,logConn,1,1
	if not rsDB.BOF and not rsDB.EOF then
		logID = rsDB("ID")
		orderTypeID = rsDB("orderTypeID")
		groupName = rsDB("groupName")
		activeRecord = CBool(rsDB("activeRecord")) ' This record will be used by all admin area features

		dateAdded = FormatDateTime(rsDB("dateAdded"),vbgeneraldate)
		if not isDate(dateAdded) then dateAdded = "N/A"
		if isNull(dateAdded) then dateAdded = "N/A"

		dateCollected = FormatDateTime(rsDB("dateCollected"),vbgeneraldate)
		if not isDate(dateCollected) then dateCollected = "N/A"
		if isNull(dateCollected) then dateCollected = "N/A"

		if isDate(rsDB("dateClosed")) then dateClosedText = FormatDateTime(rsDB("dateClosed")) ' 6/8/7
		if not isDate(rsDB("dateClosed")) then dateClosedText = "N/A"
		if isNull(rsDB("dateClosed")) then dateClosedText = "N/A"
		if dateClosedText = "N/A" and activeRecord then dateClosedText = "<font color='#009900'>Group open</font>"

		dateEndText = rsDB("dateEnd") ' 6/8/7
		if not isDate(rsDB("dateEnd")) then
			dateEndText = "N/A"
		else
		dateEndText = FormatDateTime(rsDB("dateEnd"),vbgeneraldate) ' 6/8/7
		end if

		if isNull(rsDB("dateEnd")) then dateEndText = "N/A"
		if Request.QueryString("type") <> "print" and not isDate(rsDB("dateClosed")) and activeRecord then dateClosedText = dateClosedText & ", close on " & dateEndText

		if not isDate(rsDB("dateClosed")) then groupStatusText = "N/A"
		if isDate(rsDB("dateClosed")) then
			groupStatus = "<span class='label-danger'>CLOSED</span>"
			groupStatusText = "<span class='bg-danger'>This group is <strong>CLOSED</strong>. <small>Start date: " & dateCollected & "</small>"
			groupStatusText2 = "Closed date <small>Your group was closed on this date.</small></span>"
			alertColor = "danger"
		end if

		if isDate(rsDB("dateClosed")) then groupClosed = 1 else groupClosed = 0

		if isNull(rsDB("dateClosed")) then groupStatusText = "N/A" else accessControl = " disabled "

		dateDeleted = rsDB("dateDeleted")
		if not activeRecord then groupStatusText = "<p>This group was first opened on <strong>" & dateAdded & "</strong> and DEACTIVATED on <strong>" & dateDeleted & "</strong>.</p>"

		if groupStatusText = "N/A" and activeRecord then
			groupStatus = "<span class='label label-success'>OPEN</span>"
			groupStatusText = "<span class='bg-success'>This group is currently <strong>OPEN</strong>. <small>Start date: " & dateCollected & "</small></span>"
			groupStatusText2 = "End date <small>Your group will automatically close on this date unless you close it early or extend the close date.</small>"
			'groupStatusText = groupStatusText & "<p>Group originally opened on " & dateAdded & ".</p>"
			alertColor = "success"
		end if

		userName = rsDB("userName")
		if isNull(userName) or userName = "" then userName = "N/A"
		password = rsDB("password")
		if isNull(password) or password = "" then password = "N/A"
		aspasiuserName = rsDB("aspasiuserName")
		if isNull(aspasiuserName) or aspasiuserName = "" then aspasiuserName = "N/A"
		aspasipassword = rsDB("aspasipassword")
		if isNull(aspasipassword) or aspasipassword = "" then aspasipassword = "N/A"
		assetTaskUsername = rsDB("assetTaskUserName")&""
		if isNull(assetTaskUsername) or assetTaskUsername = "" then assetTaskUsername = "N/A"
		assetTaskPassword = rsDB("assetTaskPassword")
		if isNull(assetTaskPassword) or assetTaskPassword = "" then assetTaskPassword = "N/A"
		assetPosUsername = rsDB("assetPosUserName")&""
		if isNull(assetPosUsername) or assetPosUsername = "" then assetPosUsername = "N/A"
		assetPosPassword = rsDB("assetPosPassword")
		if isNull(assetPosPassword) or assetPosPassword = "" then assetPosPassword = "N/A"
		fpUserName = rsDB("fpUserName")
		if isNull(fpUserName) or fpUserName = "" then fpUserName = "N/A"
		fpPassword = rsDB("fpPassword")
		if isNull(fpPassword) or fpPassword = "" then fpPassword = "N/A"
		asi360FName = rsDB("asi360FName")
		if isNull(asi360FName) or asi360FName = "" then asi360FName = "N/A"
		asi360LName = rsDB("asi360LName")
		if isNull(asi360LName) or asi360LName = "" then asi360LName = "N/A"

		asiAsp360userName = rsDB("asiAsp360userName")
		if isNull(asiAsp360userName) or asiAsp360userName = "" then asiAsp360userName = "N/A"
		asiAsp360password = rsDB("asiAsp360password")
		if isNull(asiAsp360password) or asiAsp360password = "" then asiAsp360password = "N/A"
		asiAsp360fpUserName = rsDB("asiAsp360fpUserName")
		if isNull(asiAsp360fpUserName) or asiAsp360fpUserName = "" then asiAsp360fpUserName = "N/A"
		asiAsp360fpPassword = rsDB("asiAsp360fpPassword")
		if isNull(asiAsp360fpPassword) or asiAsp360fpPassword = "" then asiAsp360fpPassword = "N/A"
		asiAsp360FName = rsDB("asiAsp360FName")
		if isNull(asiAsp360FName) or asiAsp360FName = "" then asiAsp360FName = "N/A"
		asiAsp360LName = rsDB("asiAsp360LName")
		if isNull(asiAsp360LName) or asiAsp360LName = "" then asiAsp360LName = "N/A"

		leaderName = getGroupLeaderName("",rsDB("ID")) ' functions_record_display
		if isNull(leaderName) or leaderName = "" then leaderName = "No leader name on file"
		leaderEmail = getGroupLeaderEmail(rsDB("ID")) ' functions_record_display
		leaderPhone = getGroupLeaderPhone(rsDB("ID")) ' functions_record_display

		notes = rsDB("notes")
		if isNull(notes) or notes = "" then notes = "N/A"

		activeAsiHtml = ""
		activeAsi = rsDB("asiAllowed")
		if activeAsi then activeAsiHtml = iconCheck

		activeOasiHtml = ""
		activeOasi = rsDB("oasiAllowed")
		if activeOasi then activeOasiHtml = iconCheck

		activeAspAsiHtml = ""
		activeAspAsi = rsDB("aspAsiAllowed")
		if activeAspAsi then activeAspAsiHtml = iconCheck

		activeAspOasiHtml = ""
		activeAspOasi = rsDB("aspOasiAllowed")
		if activeAspOasi then activeAspOasiHtml = iconCheck

		activeAssetHtml = ""
		activeAsset = rsDB("assetAllowed")
		if activeAsset then activeAssetHtml = iconCheck

		activeTaskAssetHtml = ""
		activeTaskAsset = rsDB("assetTaskAllowed")
		if activeTaskAsset then activeTaskAssetHtml = iconCheck

		activePosAssetHtml = ""
		activePosAsset = rsDB("assetPosAllowed")
		if activePosAsset then activePosAssetHtml = iconCheck

		active360Html = ""
		active360 = rsDB("asi360Allowed")
		if active360 then active360Html = iconCheck

		activeAsp360Html = ""
		activeAsp360 = rsDB("aspAsi360Allowed")
		if activeAsp360 then activeAsp360Html = iconCheck

		resultsAccessHtml = ""
		resultsAccess = rsDB("resultsAccess")
		if resultsAccess then

			resultsAccessHtml = "<span class='glyphicon glyphicon-ok' style='color:green;'></span> This group may currently view their Assessment results online."
		else
			resultsAccessHtml = "<span class='glyphicon glyphicon-remove' style='color:red;'></span> This group may not view their Assessment results online."

		end if


		asiCount = rsDB("asiCount")
		asiCountM = rsDB("asiCountM")
		asiCountF = rsDB("asiCountF")
		'add nonbinary 01252020
		asiCountN = rsDB("asiCountN")
		asiCountU = rsDB("asiCountU")
		oasiCount = rsDB("oasiCount")
		aspAsiCount = rsDB("aspAsiCount")
		aspAsiCountM = rsDB("aspAsiCountM")
		aspAsiCountF = rsDB("aspAsiCountF")
		aspAsiCountU = rsDB("aspAsiCountU")
		aspOasiCount = rsDB("aspOasiCount")
		assetCount = rsDB("assetCount")
		assetTaskCount = rsDB("assetTaskCount")
		assetPosCount = rsDB("assetPosCount")
		asi360Count = rsDB("asi360Count")
		asi360CountM = rsDB("asi360CountM")
		asi360CountF = rsDB("asi360CountF")
		asi360CountU = rsDB("asi360CountU")
		aspAsi360Count = rsDB("aspAsi360Count")
		aspAsi360CountM = rsDB("aspAsi360CountM")
		aspAsi360CountF = rsDB("aspAsi360CountF")
		aspAsi360CountU = rsDB("aspAsi360CountU")


'		+++++	Get 360 focal group record count info
		evaluatorCount = getEvaluatorCount(groupCode,0) ' functions_extras
'		-1 = not a 360 group, 0 = valid 360 feedback group; no evaluators, 1+ = evaluators on file
		if not isNumeric(evaluatorCount) or evaluatorCount < 0 then evaluatorCount = 0
		aspEvalCount = getAspEvaluatorCount(groupCode,0) ' functions_extras
'		-1 = not a 360 group, 0 = valid 360 feedback group; no
		if not isNumeric(aspEvalCount) or aspEvalCount < 0 then aspEvalCount = 0

		asiUsers = rsDB("asiUsers")
		if not isNumeric(asiUsers) or asiUsers < 0 then asiUsers = 0
		oasiUsers = rsDB("oasiUsers")
		if not isNumeric(oasiUsers) or oasiUsers < 0 then oasiUsers = 0
		aspAsiUsers = rsDB("aspAsiUsers")
		aspOasiUsers = rsDB("aspOasiUsers")
		assetUsers = rsDB("assetUsers")
		assetTaskUsers = rsDB("assetTaskUsers")
		assetPosUsers = rsDB("assetPosUsers")
		asi360Users = rsDB("asi360Users")
		if not isNumeric(asi360Users) or asi360Users = "" then asi360Users = 0
		aspAsi360Users = rsDB("aspAsi360Users")
		if not isNumeric(aspAsi360Users) or aspAsi360Users = "" then aspAsi360Users = 0

		asiPercent = assessmentPercent(asiCount,asiUsers)
		aspasiPercent = assessmentPercent(aspAsiCount,aspAsiUsers)
		oasiPercent = assessmentPercent(oasiCount,oasiUsers)
		aspoasiPercent = assessmentPercent(aspOasiCount,aspOasiUsers)
		assetPercent = assessmentPercent(assetCount,assetUsers)
		assetTaskPercent = assessmentPercent(assetTaskCount,assetTaskUsers)
		assetPosPercent = assessmentPercent(assetPosCount,assetPosUsers)

		eval360Percent = assessmentPercent(asi360Count,asi360Users)
		evalAsp360Percent = assessmentPercent(aspAsi360Count,aspAsi360Users)


		groupTypeID = rsDB("groupTypeID")
		if groupTypeID <> 2 then
			if asi360Users > 0 then groupTypeID = 2 'activeRecord false or true
		end if
		if groupTypeID <> 2 then
			if aspAsi360Users > 0 then groupTypeID = 2 'activeRecord false or true
		end if

	'	formUsed = rsDB("formUsed")
	'	coverSheet = rsDB("coverSheet")
		extraDemog = rsDB("extraDemog")
	'	codeSheet = rsDB("codeSheet")
	'	printoutFile = rsDB("printoutFile")

		extraLogInfo = ""
	'	if not isNull(formUsed) then extraLogInfo = extraLogInfo & "Form used: " & formUsed & ", "
	'	if coverSheet then extraLogInfo = extraLogInfo & "Cover Sheet on file, "
		if extraDemog then extraLogInfo = extraLogInfo & "Extra demographics on file, "
	'	if codeSheet then extraLogInfo = extraLogInfo & "Code Sheet on file, "
	'	if printoutFile then extraLogInfo = extraLogInfo & "Print out on file"
		if right(extraLogInfo,2) = ", " then extraLogInfo = left(extraLogInfo,len(extraLogInfo)-2)

'		get any asset comparison info from the log
		prevCompLblVer = rsDB("compLblVer")
		prevCompGroupCode = rsDB("compGroupCode")
		prevCompAssetID = rsDB("compAssetID")
		prevDemandCount = rsDB("compDemandCount")

		groupPdfToken = rsDB("groupPdfToken")
	end if
	rsDB.Close



'	+++++	Assemble group log info html
	groupInfo = groupStatusText



'	if groupTypeID = 2 then
		if asi360Users > 0 then
			SQL = "select dateAdded, dateUpdated, invEmail, section1OK, section2OK, unemployed from instruments.userinvtmp where groupcode=" & groupCode & " and lblversion='13R'"
			rsDBFocal.Open SQL,instConn,0,1
			if not rsDBFocal.BOF and not rsDBFocal.EOF then
				dateAdded = rsDBFocal("dateAdded")
				dateUpdated = rsDBFocal("dateUpdated")
				invEmail = rsDBFocal("invEmail")
				unemployed = rsDBFocal("unemployed")
				section1OK = rsDBFocal("section1OK")
				section2OK = rsDBFocal("section2OK")
				if isNull(unemployed) and not section2OK then
					focalMsg = "The Focal Person, <b>" &asi360FName& " " &asi360LName& "</b>, started taking the assessment on <b>" & dateAdded & "</b> with email <b>" & invEmail & "</b>."
				else
					focalMsg = "The Focal Person, <b>" &asi360FName& " " &asi360LName& "</b>, completed the assessment on <b>" & dateUpdated & "</b> with email <b>" & invEmail & "</b>."
				end if
			else
				focalMsg = "The Focal Person, <b>" &asi360FName& " " &asi360LName& "</b>, has not started taking the assessment."
			end if
			rsDBFocal.close

			groupInfo = groupInfo & "<tr><td><div style='white-space: nowrap;'><b>ASI Focal Person</b></div></td><td>" & fpUserName & "</td><td>" & fpPassword & "</td><td width='150px' style='background-color:#ffffff;'><div  "& asiProgressHtml &"><div class='progressContainer'>" & asiCount & " <font color='#666666'>(" & asiCountM & "M | " & asiCountF & "F | " & asiCountU & "U)</font></div></div></td><td align='center'>" & asiUsers & "</td><td align='center'>" & active360Html & "</td></tr>"
			groupInfo = groupInfo & "<tr><td><b>Evaluator</b></td><td>" & userName & "</td><td>" & password & "</td><td width='150px' style='background-color:#ffffff;'><div  "& eval360ProgressHtml &"><div class='progressContainer'>"& formatS(asi360Count,"360","360's") & " (" & asi360CountM & "M|" & asi360CountF & "F|" & asi360CountU & "U)</font></div></div></td><td align='center'>" & asi360Users & "</td><td align='center'>" & active360Html & "</td></tr>"
			groupInfo = groupInfo & "<tr><td colspan='6'><font color='#" & application("graphColor360") & "'>" & focalMsg & "</font></td></tr>"
		end if
		if aspAsi360Users > 0 then
			SQL = "select dateAdded, dateUpdated, invEmail, section1OK, section2OK, unemployed from instruments.userinvtmp where groupcode=" & groupCode & " and lblversion='13AR'"
			rsDBFocal.Open SQL,instConn,0,1
			if not rsDBFocal.BOF and not rsDBFocal.EOF then
				dateAdded = rsDBFocal("dateAdded")
				dateUpdated = rsDBFocal("dateUpdated")
				invEmail = rsDBFocal("invEmail")
				unemployed = rsDBFocal("unemployed")
				section1OK = rsDBFocal("section1OK")
				section2OK = rsDBFocal("section2OK")
				if isNull(unemployed) and not section2OK then
					focalMsg = "The Aspirational Focal Person, <b>" &asiAsp360FName& " " &asiAsp360LName& "</b>, started taking the assessment on <b>" & dateAdded & "</b> with email <b>" & invEmail & "</b>."
				else
					focalMsg = "The Aspirational Focal Person, <b>" &asiAsp360FName& " " &asiAsp360LName& "</b>, completed the assessment on <b>" & dateUpdated & "</b> with email <b>" & invEmail & "</b>."
				end if
			else
				focalMsg = "The Aspirational Focal Person, <b>" &asiAsp360FName& " " &asiAsp360LName& "</b>, has not started taking the assessment."
			end if
			rsDBFocal.close

			if asi360Users > 0 then groupInfo = groupInfo & "<tr><td colspan='6' style='background-color:#fff; margin-top:5px; margin-bottom:5px; height:30px;'></td></tr>"
			groupInfo = groupInfo & "<tr><td><div style='white-space: nowrap;'><b>A-ASI Focal Person</b></div></td><td>" & asiAsp360fpUserName & "</td><td>" & asiAsp360fpPassword & "</td><td width='150px' style='background-color:#ffffff;'><div  "& aspAsiProgressHtml &"><div class='progressContainer'>" & asiCount & " <font color='#666666'>(" & aspAsiCountM & "M | " & aspAsiCountF & "F | " & aspAsiCountU & "U)</font></div></div></td><td align='center'>" & aspAsiUsers & "</td><td align='center'>" & activeAsp360Html & "</td></tr>"
			groupInfo = groupInfo & "<tr><td><b>A-Evaluator</b></td><td>" & asiAsp360userName & "</td><td>" & asiAsp360password & "</td><td width='150px' style='background-color:#ffffff;'><div  "& evalAsp360ProgressHtml &"><div class='progressContainer'>"& formatS(aspAsi360Count,"A-360","A-360's") & " (" & aspAsi360CountM & "M|" & aspAsi360CountF & "F|" & aspAsi360CountU & "U)</font></div></div></td><td align='center'>" & aspAsi360Users & "</td><td align='center'>" & activeAsp360Html & "</td></tr>"
			groupInfo = groupInfo & "<tr><td colspan='6'><font color='#" & application("graphColor360") & "'>" & focalMsg & "</font></td></tr>"
		end if
'	else
'		groupInfo = groupInfo & "<table class='tableStyle2m tableStyle3m' style='text-align:left;'><tr><th></th><th>Username</th><th>Password</th><th>Actual</th><th>Expected</th><th>Access</th></tr>"

		dim rowOddEven
		rowOddEven = 0
		function setAlternateBg
			if (IsEven(rowOddEven) = True) then
				rowAlternateBg = ""
				else
'					rowAlternateBg = "style='background-color:#efefef !important;'"
			end if
		end function

if groupTypeID <> 2 then

	Dim groupSummaryArr()
	i = 0

	if asiUsers > 0 then
		ReDim preserve arrLblType(i)
		ReDim preserve arrLblTypeNoSpaces(i)
		ReDim preserve arrLblShort(i)
		ReDim preserve arrLblLong(i)
		ReDim preserve arrUserName(i)
		ReDim preserve arrPassword(i)
		ReDim preserve arrPercent(i)
		ReDim preserve arrCount(i)
		ReDim preserve arrCountM(i)
		ReDim preserve arrCountF(i)
		'add nonbinary 01262020
		ReDim preserve arrCountN(i)
		ReDim preserve arrCountU(i)
		ReDim preserve arrUser(i)
		ReDim preserve arrayActive(i)
		ReDim preserve arrStyleClass(i)
		ReDim preserve arrCompAbbrGroup(i)
		ReDim preserve arrCompAbbrMale(i)
		ReDim preserve arrCompAbbrFemale(i)
		'add nonbinary 01252020
		ReDim preserve arrCompAbbrNonbinary(i)

		arrLblType(i)	= "ASI"
		arrLblTypeNoSpaces(i)	= "ASI"
		arrLblShort(i)	= "13R"
		arrLblLong(i)	= "Achieving Styles&trade; Inventory"
		arrUserName(i)	= userName 'username
		arrPassword(i)	= password 'accesscode
		arrPercent(i)	= asiPercent 'percent of received over expected
		arrCount(i)		= asiCount ' total number received
		arrCountM(i)	= asiCountM 'number male received
		arrCountF(i)	= asiCountF 'number female recieved
		'add nonbinary 01262020
		arrCountN(i)	= asiCountN 'number nonbinary recieved
		arrCountU(i)	= asiCountU 'number unspecified gender received
		arrUser(i)		= asiUsers 'number expected
		arrayActive(i)	= activeAsi
		arrStyleClass(i)= "asiGradient"
		arrCompAbbrGroup(i) = "13G"
		arrCompAbbrMale(i) = "13M"
		arrCompAbbrFemale(i) = "13F"
		'add nonbinary 01252020
		arrCompAbbrNonbinary(i) = "13N"

		i = i + 1
	end if

	if oasiUsers > 0 then
		ReDim preserve arrLblType(i)
		ReDim preserve arrLblTypeNoSpaces(i)
		ReDim preserve arrLblShort(i)
		ReDim preserve arrLblLong(i)
		ReDim preserve arrUserName(i)
		ReDim preserve arrPassword(i)
		ReDim preserve arrPercent(i)
		ReDim preserve arrCount(i)
		ReDim preserve arrCountM(i)
		ReDim preserve arrCountF(i)
		'add nonbinary 01262020
		ReDim preserve arrCountN(i)
		ReDim preserve arrCountU(i)
		ReDim preserve arrUser(i)
		ReDim preserve arrayActive(i)
		ReDim preserve arrStyleClass(i)
		ReDim preserve arrCompAbbrGroup(i)
		ReDim preserve arrCompAbbrMale(i)
		ReDim preserve arrCompAbbrFemale(i)
		'add nonbinary 01252020
		ReDim preserve arrCompAbbrNonbinary(i)

		arrLblType(i) = "OASI" 'lblType
		arrLblTypeNoSpaces(i)	= "OASI"
		arrLblShort(i)	= "13O" 'lblType
		arrLblLong(i)	= "Organizational Achieving Styles&trade; Inventory"
		arrUserName(i) = userName 'username
		arrPassword(i) = password 'accesscode
		arrPercent(i) = oasiPercent 'percent of received over expected
		arrCount(i) = oasiCount ' total number received
		arrCountM(i) = oasiCountM 'number male received
		arrCountF(i) = oasiCountF 'number female recieved
		'add nonbinary 01262020
		arrCountN(i) = oasiCountN 'number nonbinary recieved
		arrCountU(i) = oasiCountU 'number unspecified gender received
		arrUser(i) = oasiUsers 'number expected
		arrayActive(i) = activeOasi
		arrStyleClass(i)	= "oasiGradient"
		arrCompAbbrGroup(i) = "13GO"
		arrCompAbbrMale(i) = "13MO"
		arrCompAbbrFemale(i) = "13FO"
		'add nonbinary 01252020
		arrCompAbbrNonbinary(i) = "13NO"

		i = i + 1
	end if

	if aspAsiUsers > 0  then
		ReDim preserve arrLblType(i)
		ReDim preserve arrLblTypeNoSpaces(i)
		ReDim preserve arrLblShort(i)
		ReDim preserve arrLblLong(i)
		ReDim preserve arrUserName(i)
		ReDim preserve arrPassword(i)
		ReDim preserve arrPercent(i)
		ReDim preserve arrCount(i)
		ReDim preserve arrCountM(i)
		ReDim preserve arrCountF(i)
		'add nonbinary 01262020
		ReDim preserve arrCountN(i)
		ReDim preserve arrCountU(i)
		ReDim preserve arrUser(i)
		ReDim preserve arrayActive(i)
		ReDim preserve arrStyleClass(i)
		ReDim preserve arrCompAbbrGroup(i)
		ReDim preserve arrCompAbbrMale(i)
		ReDim preserve arrCompAbbrFemale(i)
		'add nonbinary 01252020
		ReDim preserve arrCompAbbrNonbinary(i)

		arrLblType(i) = "A-ASI" 'lblType
		arrLblTypeNoSpaces(i)	= "A-ASI"
		arrLblShort(i)	= "13AR" 'lblType
		arrLblLong(i)	= "Aspirational Achieving Styles&trade; Inventory"
		arrUserName(i) = aspasiuserName 'username
		arrPassword(i) = aspasipassword 'accesscode
		arrPercent(i) = aspAsiPercent 'percent of received over expected
		arrCount(i) = aspAsiCount ' total number received
		arrCountM(i) = aspAsiCountM 'number male received
		arrCountF(i) = aspAsiCountF 'number female recieved
		'add nonbinary 01262020
		arrCountN(i) = aspAsiCountN 'number nonbinary recieved
		arrCountU(i) = aspAsiCountU 'number unspecified gender received
		arrUser(i) = aspAsiUsers 'number expected
		arrayActive(i) = activeAspAsi
		arrStyleClass(i) = "aasiGradient"
		arrCompAbbrGroup(i) = "13AG"
		arrCompAbbrMale(i) = "13AM"
		arrCompAbbrFemale(i) = "13AF"
		'add nonbinary 01252020
		arrCompAbbrNonbinary(i) = "13AN"

		i = i + 1
	end if

	if aspOasiUsers > 0 then
		ReDim preserve arrLblType(i)
		ReDim preserve arrLblTypeNoSpaces(i)
		ReDim preserve arrLblShort(i)
		ReDim preserve arrLblLong(i)
		ReDim preserve arrUserName(i)
		ReDim preserve arrPassword(i)
		ReDim preserve arrPercent(i)
		ReDim preserve arrCount(i)
		ReDim preserve arrCountM(i)
		ReDim preserve arrCountF(i)
		'add nonbinary 01262020
		ReDim preserve arrCountN(i)
		ReDim preserve arrCountU(i)
		ReDim preserve arrUser(i)
		ReDim preserve arrayActive(i)
		ReDim preserve arrStyleClass(i)
		ReDim preserve arrCompAbbrGroup(i)
		ReDim preserve arrCompAbbrMale(i)
		ReDim preserve arrCompAbbrFemale(i)
		'add nonbinary 01252020
		ReDim preserve arrCompAbbrNonbinary(i)

		arrLblType(i) = "A-OASI" 'lblType
		arrLblTypeNoSpaces(i)	= "A-OASI"
		arrLblShort(i)	= "13AO" 'lblType
		arrLblLong(i)	= "Aspirational Organizational Achieving Styles&trade; Inventory"
		arrUserName(i) = aspasiuserName 'username
		arrPassword(i) = aspasipassword 'accesscode
		arrPercent(i) = aspOasiPercent 'percent of received over expected
		arrCount(i) = aspOasiCount ' total number received
		'arrCountM(i) = aspOasiCountM 'number male received
		'arrCountF(i) = aspOasiCountF 'number female recieved
		'arrCountU(i) = aspOasiCountU 'number unspecified gender received
		arrUser(i) = aspOasiUsers 'number expected
		arrayActive(i) = activeAspOasi
		arrStyleClass(i)	= "aoasiGradient"
		arrCompAbbrGroup(i) = "13AGO"
		arrCompAbbrMale(i) = "13AMO"
		arrCompAbbrFemale(i) = "13AFO"
		'add nonbinary 01252020
		arrCompAbbrNonbinary(i) = "13ANO"

		i = i + 1
	end if

	if activeAsset then
		ReDim preserve arrLblType(i)
		ReDim preserve arrLblTypeNoSpaces(i)
		ReDim preserve arrLblShort(i)
		ReDim preserve arrLblLong(i)
		ReDim preserve arrUserName(i)
		ReDim preserve arrPassword(i)
		ReDim preserve arrPercent(i)
		ReDim preserve arrCount(i)
		'ReDim preserve arrCountM(i)
		'ReDim preserve arrCountF(i)
		'ReDim preserve arrCountU(i)
		ReDim preserve arrUser(i)
		ReDim preserve arrayActive(i)
		ReDim preserve arrStyleClass(i)

		arrLblType(i) = "ASSET" 'lblType
		arrLblTypeNoSpaces(i)	= "ASSET"
		arrLblShort(i)	= "13A" 'lblType
		arrLblLong(i)	= "Achieving Styles&trade; Situational Evaluation Technique"	
		arrUserName(i) = aspasiuserName 'username
		arrPassword(i) = aspasipassword 'accesscode
		arrPercent(i) = assetPercent 'percent of received over expected
		arrCount(i) = assetCount ' total number received
		'arrCountM(i) = "" 'number male received
		'arrCountF(i) = "" 'number female recieved
		'arrCountU(i) = "" 'number unspecified gender received
		arrUser(i) = assetUsers 'number expected
		arrayActive(i) = activeAsset
		arrStyleClass(i)	= "assetGradient"

		i = i + 1
	end if

	if assetTaskUsers > 0 then
		ReDim preserve arrLblType(i)
		ReDim preserve arrLblTypeNoSpaces(i)
		ReDim preserve arrLblShort(i)
		ReDim preserve arrLblLong(i)
		ReDim preserve arrUserName(i)
		ReDim preserve arrPassword(i)
		ReDim preserve arrPercent(i)
		ReDim preserve arrCount(i)
		'ReDim preserve arrCountM(i)
		'ReDim preserve arrCountF(i)
		'ReDim preserve arrCountU(i)
		ReDim preserve arrUser(i)
		ReDim preserve arrayActive(i)
		ReDim preserve arrStyleClass(i)

		arrLblType(i) = "ASSET Task" 'lblType
		arrLblTypeNoSpaces(i)	= "ASSET-Task"
		arrLblShort(i)	= "13TA" 'lblType
		arrLblLong(i)	= "Achieving Styles&trade; Situational Evaluation Technique - Task"	
		arrUserName(i) = assetTaskUsername 'username
		arrPassword(i) = assetTaskPassword 'accesscode
		arrPercent(i) = assetTaskPercent 'percent of received over expected
		arrCount(i) = assetTaskCount ' total number received
		'arrCountM(i) = "" 'number male received
		'arrCountF(i) = "" 'number female recieved
		'arrCountU(i) = "" 'number unspecified gender received
		arrUser(i) = assetTaskUsers 'number expected
		arrayActive(i) = activeTaskAsset
		arrStyleClass(i) = "assetTGradient"

		i = i + 1
	end if

	if assetPosUsers > 0 then
		ReDim preserve arrLblType(i)
		ReDim preserve arrLblTypeNoSpaces(i)
		ReDim preserve arrLblShort(i)
		ReDim preserve arrLblLong(i)
		ReDim preserve arrUserName(i)
		ReDim preserve arrPassword(i)
		ReDim preserve arrPercent(i)
		ReDim preserve arrCount(i)
		'ReDim preserve arrCountM(i)
		'ReDim preserve arrCountF(i)
		'ReDim preserve arrCountU(i)
		ReDim preserve arrUser(i)
		ReDim preserve arrayActive(i)
		ReDim preserve arrStyleClass(i)

		arrLblType(i) = "ASSET Position" 'lblType
		arrLblTypeNoSpaces(i)	= "ASSET-Position"
		arrLblShort(i)	= "13PA" 'lblType
		arrLblLong(i)	= "Achieving Styles&trade; Situational Evaluation Technique - Position"	
		arrUserName(i) = assetPosUsername 'username
		arrPassword(i) = assetPosPassword 'accesscode
		arrPercent(i) = assetPosPercent 'percent of received over expected
		arrCount(i) = assetPosCount ' total number received
		'arrCountM(i) = "" 'number male received
		'arrCountF(i) = "" 'number female recieved
		'arrCountU(i) = "" 'number unspecified gender received
		arrUser(i) = assetPosUsers 'number expected
		arrayActive(i) = activePosAsset
		arrStyleClass(i)	= "assetPGradient"

		i = i + 1
	end if

end if


if groupTypeID = 2 then

	' focal person
	if asiUsers > 0 then
		ReDim preserve arrLblType(i)
		ReDim preserve arrLblTypeNoSpaces(i)
		ReDim preserve arrLblShort(i)
		ReDim preserve arrLblLong(i)
		ReDim preserve arrUserName(i)
		ReDim preserve arrPassword(i)
		ReDim preserve arrPercent(i)
		ReDim preserve arrCount(i)
		ReDim preserve arrCountM(i)
		ReDim preserve arrCountF(i)
		'add nonbinary 01262020
		ReDim preserve arrCountN(i)
		ReDim preserve arrCountU(i)
		ReDim preserve arrUser(i)
		ReDim preserve arrayActive(i)
		ReDim preserve arrStyleClass(i)
		ReDim preserve arrCompAbbrGroup(i)
		ReDim preserve arrCompAbbrMale(i)
		ReDim preserve arrCompAbbrFemale(i)
		'add nonbinary 01252020
		ReDim preserve arrCompAbbrNonbinary(i)

		arrLblType(i)	= "Focal Person (ASI)"
		arrLblTypeNoSpaces(i)	= "Focal-Person-ASI"
		arrLblShort(i)	= "13R"
		arrLblLong(i)	= "Focal Person (Achieving Styles&trade; Inventory)"
		arrUserName(i)	= fpUserName 'username
		arrPassword(i)	= fpPassword 'accesscode
		arrPercent(i)	= asiPercent 'percent of received over expected
		arrCount(i)		= asiCount ' total number received
		arrCountM(i)	= asiCountM 'number male received
		arrCountF(i)	= asiCountF 'number female recieved
		'add nonbinary 01262020
		arrCountN(i)	= asiCountN 'number nonbinary recieved
		arrCountU(i)	= asiCountU 'number unspecified gender received
		arrUser(i)		= asiUsers 'number expected
		arrayActive(i)	= activeAsi
		arrStyleClass(i)= "asiGradient"
		arrCompAbbrGroup(i) = "13G"
		arrCompAbbrMale(i) = "13M"
		arrCompAbbrFemale(i) = "13F"
		'add nonbinary 01252020
		arrCompAbbrNonbinary(i) = "13N"

		i = i + 1
	end if

	' evaluators
	if asi360Users > 0 then
		ReDim preserve arrLblType(i)
		ReDim preserve arrLblTypeNoSpaces(i)
		ReDim preserve arrLblShort(i)
		ReDim preserve arrLblLong(i)
		ReDim preserve arrUserName(i)
		ReDim preserve arrPassword(i)
		ReDim preserve arrPercent(i)
		ReDim preserve arrCount(i)
		ReDim preserve arrCountM(i)
		ReDim preserve arrCountF(i)
		'add nonbinary 01262020
		ReDim preserve arrCountN(i)
		ReDim preserve arrCountU(i)
		ReDim preserve arrUser(i)
		ReDim preserve arrayActive(i)
		ReDim preserve arrStyleClass(i)
		ReDim preserve arrCompAbbrGroup(i)
		ReDim preserve arrCompAbbrMale(i)
		ReDim preserve arrCompAbbrFemale(i)
		'add nonbinary 01252020
		ReDim preserve arrCompAbbrNonbinary(i)

		arrLblType(i)	= "360&deg; Evaluators"
		arrLblTypeNoSpaces(i)	= "360-Evaluators"
		arrLblShort(i)	= "13EF"
		arrLblLong(i)	= "Achieving Styles&trade; 360 Evaluator Inventory"
		arrUserName(i)	= userName 'username
		arrPassword(i)	= password 'accesscode
		arrPercent(i)	= eval360Percent 'percent of received over expected
		arrCount(i)		= asi360Count ' total number received
		arrCountM(i)	= asi360CountM 'number male received
		arrCountF(i)	= asi360CountF 'number female recieved
		'add nonbinary 01262020
		arrCountN(i)	= asi360CountN 'number nonbinary recieved
		arrCountU(i)	= asi360CountU 'number unspecified gender received
		arrUser(i)		= asi360Users 'number expected
		arrayActive(i)	= active360
		arrStyleClass(i)= "asiGradient"
		arrCompAbbrGroup(i) = "13EG"
		arrCompAbbrMale(i) = "13EM"
		arrCompAbbrFemale(i) = "13EF"
		'add nonbinary 01252020
		arrCompAbbrNonbinary(i) = "13EN"

		i = i + 1
	end if


	' aspirational focal person
	if aspAsiUsers > 0 then
		ReDim preserve arrLblType(i)
		ReDim preserve arrLblTypeNoSpaces(i)
		ReDim preserve arrLblShort(i)
		ReDim preserve arrLblLong(i)
		ReDim preserve arrUserName(i)
		ReDim preserve arrPassword(i)
		ReDim preserve arrPercent(i)
		ReDim preserve arrCount(i)
		ReDim preserve arrCountM(i)
		ReDim preserve arrCountF(i)
		'add nonbinary 01262020
		ReDim preserve arrCountN(i)
		ReDim preserve arrCountU(i)
		ReDim preserve arrUser(i)
		ReDim preserve arrayActive(i)
		ReDim preserve arrStyleClass(i)
		ReDim preserve arrCompAbbrGroup(i)
		ReDim preserve arrCompAbbrMale(i)
		ReDim preserve arrCompAbbrFemale(i)
		'add nonbinary 01252020
		ReDim preserve arrCompAbbrNonbinary(i)

		arrLblType(i) = "Focal Person (A-ASI)" 'lblType
		arrLblTypeNoSpaces(i)	= "Focal-Person-A-ASI"
		arrLblShort(i)	= "13AR" 'lblType
		arrLblLong(i)	= "Focal Person (Aspirational Achieving Styles&trade; Inventory)"
		arrUserName(i)	= asiAsp360fpUserName 'username
		arrPassword(i)	= asiAsp360fpPassword 'accesscode
		arrPercent(i)	= aspasiPercent 'percent of received over expected
		arrCount(i)		= aspAsiCount ' total number received
		arrCountM(i)	= aspAsiCountM 'number male received
		arrCountF(i)	= aspAsiCountF 'number female recieved
		'add nonbinary 01262020
		arrCountN(i)	= aspAsiCountN 'number nonbinary recieved
		arrCountU(i)	= aspAsiCountU 'number unspecified gender received
		arrUser(i)		= aspAsiUsers 'number expected
		arrayActive(i)	= activeAspAsi
		arrStyleClass(i)= "aasiGradient"
		arrCompAbbrGroup(i) = "13AG"
		arrCompAbbrMale(i) = "13AM"
		arrCompAbbrFemale(i) = "13AF"
		'add nonbinary 01252020
		arrCompAbbrNonbinary(i) = "13AN"

		i = i + 1
	end if


	' asp evaluators
	if aspAsi360Users > 0 then
		ReDim preserve arrLblType(i)
		ReDim preserve arrLblTypeNoSpaces(i)
		ReDim preserve arrLblShort(i)
		ReDim preserve arrLblLong(i)
		ReDim preserve arrUserName(i)
		ReDim preserve arrPassword(i)
		ReDim preserve arrPercent(i)
		ReDim preserve arrCount(i)
		ReDim preserve arrCountM(i)
		ReDim preserve arrCountF(i)
		'add nonbinary 01262020
		ReDim preserve arrCountN(i)
		ReDim preserve arrCountU(i)
		ReDim preserve arrUser(i)
		ReDim preserve arrayActive(i)
		ReDim preserve arrStyleClass(i)
		ReDim preserve arrCompAbbrGroup(i)
		ReDim preserve arrCompAbbrMale(i)
		ReDim preserve arrCompAbbrFemale(i)
		'add nonbinary 01252020
		ReDim preserve arrCompAbbrNonbinary(i)

		arrLblType(i)	= "ASP 360&deg; Evaluators"
		arrLblTypeNoSpaces(i)	= "ASP-360-Evaluators"
		arrLblShort(i)	= "13AEF"
		arrLblLong(i)	= "Aspirational Achieving Styles&trade; 360 Evaluator Inventory"
		arrUserName(i)	= asiAsp360userName 'username
		arrPassword(i)	= asiAsp360password 'accesscode
		arrPercent(i)	= evalAsp360Percent 'percent of received over expected
		arrCount(i)		= aspAsi360Count ' total number received
		arrCountM(i)	= aspAsi360CountM 'number male received
		arrCountF(i)	= aspAsi360CountF 'number female recieved
		'add nonbinary 01262020
		arrCountN(i)	= aspAsi360CountN 'number nonbinary recieved
		arrCountU(i)	= aspAsi360CountU 'number unspecified gender received
		arrUser(i)		= aspAsi360Users 'number expected
		arrayActive(i)	= activeAsp360
		arrStyleClass(i)= "asiGradient"
		arrCompAbbrGroup(i) = "13AEG"
		arrCompAbbrMale(i) = "13AEM"
		arrCompAbbrFemale(i) = "13AEF"
		'add nonbinary 01252020
		arrCompAbbrNonbinary(i) = "13AEN"

		i = i + 1
	end if

end if


	if extraLogInfo <> "" then groupInfo = groupInfo & "<br>" & extraLogInfo


'	+++++++++++++++++++++++++++++++++++++++
'	+++++	Check Download All PDFs status


if isNull(groupPdfToken) then
	execPDF = 1
	groupPdfToken = generateRandomString(32, 32)
else
	Dim objFSO, objFile, objFolder, zipFileArray(), f

	Set objFSO = Server.CreateObject("Scripting.FileSystemObject")

	if objFSO.FolderExists(Server.MapPath("/results/zip/" & groupCode & "/" & groupPdfToken))=true then
		' response.write("1")
		Set objFolder = objFSO.GetFolder(Server.MapPath("/results/zip/" & groupCode & "/" & groupPdfToken))
		'response.write objFolder
		i2 = 0

		For Each objFile in objFolder.Files

			ReDim Preserve zipFileArray(i2)
			objFileLen = Len(objFile.Name)
			zipFileArray(i2) = Left(objFile.Name,objFileLen-4)
			'response.write("zipFileArray(i): " & zipFileArray(i2) & "<br>")

			i2 = i2 + 1

			'Response.Write objFile.Name & "<br>"
		Next
		Set objFolder = Nothing
		Set objFSO = Nothing

		max=ubound(zipFileArray)

		For i2=0 to max
		   For j=i2 to max
		      if zipFileArray(i2)>zipFileArray(j) then
		          TemporalVariable=zipFileArray(i2)
		          zipFileArray(i2)=zipFileArray(j)
		          zipFileArray(j)=TemporalVariable
		     end if
		   next
		next

		'response.write("<br>zipFileArray(max): " & zipFileArray(max) & "<br>")

		SQL = "SELECT ID, dateUpdated from instruments.contact where groupCode = " & groupCode & " AND activeRecord = 1"
		rsDB.Open SQL, instConn, 0,1
		DO while not rsDB.EOF
			'response.write("<br>dateUpdated: " & date2epoch(rsDB("dateUpdated")))
			if ( CLng(zipFileArray(max)) < CLng(date2epoch(rsDB("dateUpdated"))) ) then
				execPDF = 1
				'response.write(date2epoch(rsDB("dateUpdated")) & ", ID: " & rsDB("ID") & "<br>")
			end if
			rsDB.MoveNext
		Loop
		rsDB.Close

		'response.write("<br>execPDF: " & execPDF)
		'response.write("<br>groupPdfToken: " & groupPdfToken)

		if execPDF <> 1 then
			dim pdfGroupZipFile
			pdfGroupZipFile = zipFileArray(max) & ".zip"
		end if

	else 'groupPdfToken exists but folder not created
		SQL = "SELECT info.logID FROM log.info WHERE activeRecord = 1 AND groupCode='" & groupCode & "'" 'get actualLogID
		rsDB.Open SQL,logConn,1,1
		if not rsDB.BOF and not rsDB.EOF then
			actualLogID = rsDB("logID")
		end if
		rsDB.Close

		set f=objFSO.CreateFolder(Server.MapPath("/results/zip/" & groupCode & "/" & groupPdfToken)) 'create missing folder
		rsDB.Open "UPDATE log.infoinfo SET groupPdfToken=null WHERE logID = " & actualLogID, logConn, 1, 1 'set groupPdfToken to NULL so zip archive can be created from scratch 

	end if

end if
'	++++++++++++++  end Check Download All PDFs status +++++++


	completeReportPage = block1Data
	response.write(completeReportPage)

	%>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Strict//EN"
  "http://www.w3.org/TR/xhtml1/DTD/xhtml1-strict.dtd">
<html xmlns="http://www.w3.org/1999/xhtml" lang="en" xml:lang="en">

<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<!--#include virtual='/ssi/responsive/head3.asp'-->

<!-- Bootstrap -->

<!--<script src="/Scripts/jquery/js/jquery-1.11.3.min.js"></script>-->
<script src="/Scripts/bootstrap/js/tether.min.js"></script>


<link href="../Scripts/bootstrap-toggle/css/bootstrap-toggle.min.css" rel="stylesheet">
<script src="../Scripts/bootstrap-toggle/js/bootstrap-toggle.min.js"></script>

<script src="../Scripts/bootstrapx-clickover.js"></script>

<link href="https://maxcdn.bootstrapcdn.com/font-awesome/4.7.0/css/font-awesome.min.css" rel="stylesheet" integrity="sha384-wvfXpqpZZVQGK6TAh5PVlGOfQNHSoD2xbE+QkPxCAFlNEevoEH3Sl0sibVcOQVnN" crossorigin="anonymous">

<script src="/Scripts/bootstrap-datepicker/js/bootstrap-datepicker.js"></script>
<link href="../Scripts/bootstrap-datepicker/css/bootstrap-datepicker.min.css" rel="stylesheet">

<script src="../Scripts/clipboard.js"></script>

<script src="/Scripts/bootstrap-notify/bootstrap-notify.min.js"></script>
<link href="../Scripts/bootstrap-notify/animate.css" rel="stylesheet">

<script src="/Scripts/DataTables/media/js/jquery.dataTables.min.js"></script>
<script src="/Scripts/DataTables/media/js/dataTables.bootstrap.min.js"></script>
<script src="/Scripts/DataTables/media/js/dataTables.buttons.min.js"></script>
<script src="/Scripts/DataTables/media/js/buttons.print.min.js"></script>
<script src="/Scripts/DataTables/media/js/dataTables.select.min.js"></script>
<script src="/Scripts/DataTables/media/js/buttons.html5.min.js"></script>

<link href="/Scripts/DataTables/media/css/jquery.dataTables.min.css" rel="stylesheet">
<link href="/Scripts/DataTables/media/css/dataTables.bootstrap.min.css" rel="stylesheet">
<link href="/Scripts/DataTables/media/css/buttons.dataTables.min.css" rel="stylesheet">
<link href="/Scripts/DataTables/media/css/select.dataTables.min.css" rel="stylesheet">


<script type="text/javascript">
$(document).ready(function(){

	$(".navPages").removeClass("active");
	$("#navGRPS").addClass("active");

     $(window).scroll(function () {
            if ($(this).scrollTop() > 50) {
                $('#back-to-top').fadeIn();
            } else {
                $('#back-to-top').fadeOut();
            }
        });
        // scroll body to 0px on click
        $('#back-to-top').click(function () {
            $('#back-to-top').tooltip('hide');
            $('body,html').animate({
                scrollTop: 0
            }, 800);
            return false;
        });
        
        $('#back-to-top').tooltip('show');

// prevent the user from putting in negative values or 0 in the expected field
	$('input.btnUpdateExpectedAssessmentUsers').on('focusin', function(){
	    $(this).data('val', $(this).val());
	});

	$(".btnUpdateExpectedAssessmentUsers").keypress(function(e) {
	    if(e.which == 13) {
	    	$(this).addClass('keyupping');
	   		$(this).blur();
	   		$(this).removeClass('keyupping');
	    }
	});

	$("input.btnUpdateExpectedAssessmentUsers").blur(function(){

		var prevValue = $(this).data('val');
		var expected = $(this).val();
		var lbl = $(this).data("lbl");
		var lblType = $(this).data("lbltype");
		var received = $(this).data("received");
		var status = "ok";	

		//prevent user from entering minus sign
		if (expected.indexOf('-') > -1)
		{
			$( this ).val(prevValue);
			var status = "invalid";	
		}
		//prevent user from entering 0
		if (expected == 0)
		{
			$( this ).val(prevValue)
			var status = "invalid";
		}

		if (prevValue != expected) {
	       	updateExpectedUsers(lbl,lblType,received,expected,prevValue,status);
		}
	});

	$('.readonly').click(function(){
		$.notify({
			title: '<strong>Setting Disabled<br></strong>',
			message: 'The expected value for the focal person and/or aspirational focal person must always be set to 1.'
		},{
			type: 'warning'
		});
	});

});	
</script>
<style>
.readonly{
	cursor: not-allowed;
}
.back-to-top {
    cursor: pointer;
    position: fixed;
    bottom: 20px;
    right: 20px;
    display:none;
}

.table>tbody>tr>td, .table>tbody>tr>th, .table>tfoot>tr>td, .table>tfoot>tr>th, .table>thead>tr>td, .table>thead>tr>th{
	vertical-align: middle;
}


.table-header-rotated th.row-header{
  width: auto;
}

.table-header-rotated td{
  width: 40px;
  vertical-align: middle;
}

.table-header-rotated th{
  vertical-align: bottom !important;
}

.table-header-rotated th.rotate{
  height: 60px;
  width: 40px;
  min-width: 40px;
  max-width: 40px;
  position: relative;
  vertical-align: bottom;
  padding: 0;
  font-size: 12px;
  line-height: 0.8;
}

.table-header-rotated th.rotate > div{
  position: relative;
  top: 0px;
  left: 30px; /* 80 * tan(45) / 2 = 40 where 80 is the height on the cell and 45 is the transform angle*/
  height: 100%;
  -ms-transform:skew(-45deg,0deg);
  -moz-transform:skew(-45deg,0deg);
  -webkit-transform:skew(-45deg,0deg);
  -o-transform:skew(-45deg,0deg);
  transform:skew(-45deg,0deg);
  overflow: hidden;
  border-right: 1px solid #dddddd;
}

.table-header-rotated th.rotate span {
  -ms-transform:skew(45deg,0deg) rotate(315deg);
  -moz-transform:skew(45deg,0deg) rotate(315deg);
  -webkit-transform:skew(45deg,0deg) rotate(315deg);
  -o-transform:skew(45deg,0deg) rotate(315deg);
  transform:skew(45deg,0deg) rotate(315deg);
  position: absolute;
  bottom: 30px; /* 40 cos(45) = 28 with an additional 2px margin*/
  left: -23px; /*Because it looked good, but there is probably a mathematical link here as well*/
  display: inline-block;
  // width: 100%;
  width: 85px; /* 80 / cos(45) - 40 cos (45) = 85 where 80 is the height of the cell, 40 the width of the cell and 45 the transform angle*/
  text-align: left;
  // white-space: nowrap; /*whether to display in one line or not*/
}ding: 5px 10px;
}



p.blockUI{
font-size: 20px;
text-align: left;
padding:20px;
}

.narrowColumn{
	text-align: center !important;
	padding:0px !important;
}

.nameColumn{
	width: 25% !important;
}
.dateColumn{
	width: 6% !important;
}
.shareColumn{
	width: 13% !important;
	text-align: center;
}
.IdColumn{
	width: 8% !important;
	text-align: left;
}

table.dataTable thead .sorting,
table.dataTable thead .sorting_asc,
table.dataTable thead .sorting_desc {
    background : none !important;
}

table.dataTable thead .sorting:after, table.dataTable thead .sorting_asc:after, table.dataTable thead .sorting_desc:after, table.dataTable thead .sorting_asc_disabled:after, table.dataTable thead .sorting_desc_disabled:after{
	display: none;
}

table.dataTable th { font-size: 16px; }
table.dataTable td { font-size: 15px; }

.cumMean td{
	border-left: 2px solid #ddd !important;
}

td.cumMean{
	border-left: 2px solid #ddd !important;
}

.odd{
	background-color: #fff !important;
}
/*Change the size here*/
div.tooltip-inner {
/*    max-width: 350px; */
}

	</style>


<script language="javascript" type="text/javascript">

function savePDFtoBrowser(varURL,lastName,ID){
	$.ajax({
		url: varURL,
		type: "GET",
		dataType: 'binary',
		success: function(result) {
		var url = (window.URL ? URL : webkitURL).createObjectURL(result);
		var $a = $('<a />', {
	  	'href': url,
	  	'download': lastName + '_' + ID + '_assessmentResults.pdf',
	  	'text': "click"
		}).hide().appendTo("body")[0].click();
		setTimeout(function() {
		  (window.URL ? URL : webkitURL).revokeObjectURL(url);
		}, 10000);
	}
    });
}


		</script>

<script src="/Scripts/jQuery.Cookie/js.cookie.js"></script>
<script src="/Scripts/jquery.binarytransport.js"></script>
<style>
.progress{
	margin-bottom:0px;
}

.userPrivacy{
	color: #666;
	}

.nav>li>a{
font-size:16px;
font-weight: 600;
}

.panel-asiGradient{
/* Permalink - use to edit and share this gradient: http://colorzilla.com/gradient-editor/#0e72e0+0,429eff+100 */
background: #0e72e0; /* Old browsers */
background: -moz-linear-gradient(top, #0e72e0 0%, #429eff 100%); /* FF3.6-15 */
background: -webkit-linear-gradient(top, #0e72e0 0%,#429eff 100%); /* Chrome10-25,Safari5.1-6 */
background: linear-gradient(to bottom, #0e72e0 0%,#429eff 100%); /* W3C, IE10+, FF16+, Chrome26+, Opera12+, Safari7+ */
filter: progid:DXImageTransform.Microsoft.gradient( startColorstr='#0e72e0', endColorstr='#429eff',GradientType=0 ); /* IE6-9 */	
}

.nav-tabs>li.active>a, .nav-tabs>li.active>a:focus, .nav-tabs>li.active>a:hover{
/*
	background-color: #337ab7;
	color: #fff;
*/	
}

button.btn.dropdown-toggle {
    height: 34px !important;
}

.input-group .form-control:not(:first-child):not(:last-child), .input-group-addon:not(:first-child):not(:last-child), .input-group-btn:not(:first-child):not(:last-child){
	border-radius: 0px 4px 4px 0px;
}

.ajaxLoaderWrapper{
	width: 20px !important;
	height: 20px !important;
	display: inline-block;
}

.ajaxLoader{
	display: none;
	}

.overLay{
	border-bottom: 1px #999 dashed;
}
table.dataTable.display tbody tr.odd>.sorting_1, table.dataTable.order-column.stripe tbody tr.odd>.sorting_1{
	background-color: #efefef;
}

table.dataTable.display tbody tr:hover>.sorting_1, table.dataTable.order-column.hover tbody tr:hover>.sorting_1{
	background-color: #efefef;
}
table.dataTable.display tbody tr.even>.sorting_1, table.dataTable.order-column.stripe tbody tr.even>.sorting_1{
	background-color: #efefef;
}


.table tbody tr:hover td,
.table tbody tr:hover th {
  background-color: transparent;
}



.table-striped tbody tr:nth-child(odd):hover td {
   background-color: #FFF;
}

.table-striped tbody tr:nth-child(even):hover td {
   background-color: #FFF;
}

table.dataTable.display tbody tr.child {
    background: white !important;
}
table.dataTable.display tbody tr table tr:hover {
    background: none !important;
}

.even,.even:hover{
	background-color: white;
}

.overlayLink{
	border-bottom:1px dashed #999;
	cursor: default;
}

.overlayLink:hover{
	text-decoration: none;
	color: #777;
}

.table td{
	font-size:14px;
}
.table-bordered{
	border-top:0px;
	border-right:0px;
	border-left:0px;
}
.tableHeader th{
	border-left: 0px !important;
	border-right: 0px !important;
}


.nav-tabs>li>a{
	border:1px transparent;

	}

.btnCopyUrl{
	padding:0px auto;
	margin:0px auto;
	line-height: auto;
	height: 25px;
}
.btnCopyUrl{
	padding:0px 6px !important;
	margin-top: 6px;
}



.panel-heading h4{
	color: #fff;
}

</style>
</head>

<body>
<!--#include virtual='/ssi/navBarRC.asp'-->

<input type='hidden' value="<%=groupCode%>" id="groupCode">
<input type='hidden' value="<%=msgCode%>" id="msgCode">
<div class="container">
	<div class="row">
		<div class="col-md-12">

			<%
				if msgCode = "0"  then
					call displayValidationMsgNoErrorsBootstrap(msgCode,true) ' functions_extras.asp
				end if
			%>			

			<h1 class="" style="margin-top:5px;margin-bottom:20px;"><%=groupName%> <small> group #<%=groupCode%> </small></h1>
		</div>
	</div>

	<div class="row" style=" margin-right:2px; margin-left: 2px; ">
	<!-- Nav tabs -->
		<ul class="nav nav-tabs" role="tablist">
			<li role="presentation" class="active"><a href="#tab-groupSummary" aria-controls="tab-groupSummary" role="tab" data-toggle="tab">Group Summary</a></li>

			<li role="presentation" class="dropdown">
			<a class="dropdown-toggle" data-toggle="dropdown" href="#" role="button" aria-haspopup="true" aria-expanded="false">
			Results <span class="caret"></span>
			</a>
			<ul class="dropdown-menu">
				<%
				For c = 0 To i-1
					if arrLblShort(c) <> "13A" AND  arrLblShort(c) <> "13PA" AND arrLblShort(c) <> "13TA" then
				%>
				<li><a data-toggle="tab" id="dropdown-<%=arrLblShort(c)%>" href="#tab-<%=arrLblShort(c)%>"><%=arrLblType(c)%> <span class="badge"><%=arrCount(c)%></span></a></li>
				<%
					end if
				Next
				%>
			</ul>
			</li>
			<li role="presentation"><a href="#comUsedGraphs" aria-controls="comUsedGraphs" role="tab" data-toggle="tab">Graphs</a></li>
			<li role="presentation"><a href="#emailsSent" aria-controls="emailsSent" role="tab" data-toggle="tab">Emails Sent</a></li>
		</ul>
	</div>

	<div class="tab-content">

		<!-- Tab 1 Content -->
<div class="tab-pane fade in active" id="tab-groupSummary">
	<div class="panel panel-default" style="border-top:0px;">
		<div class="panel-body">
			<div class="row">
				<div class="col-lg-12">
					<nav class="navbar navbar-default">
						<div class="container">
							<ul class="nav navbar-nav">
								<% if (groupClosed <> 1) then 
									displayEndDate = ""
									displayDateClosed = "collapse"
								%>

								<li class="dropdown">
									<a id="btnGroupCloseOpen" class="dropdown-toggle" data-toggle="dropdown" href="#"><span class="text-success">GROUP IS OPEN</span>
									<span class="caret text-success"></span></a>
									<ul class="dropdown-menu">
										<li><a href="#" id="groupCloseDropdown" >Close group</a></li>
									</ul>
								</li>
								<% else 
									displayEndDate = "collapse"
									displayDateClosed = ""
								%>
								<li class="dropdown">
									<a id="btnGroupCloseOpen" class="dropdown-toggle" data-toggle="dropdown" href="#"><span class="text-danger">GROUP IS CLOSED</span>
									<span class="caret text-danger"></span></a>
									<ul class="dropdown-menu">
										<li><a href="#" id="groupCloseDropdown" >Reopen group</a></li>
									</ul>
								</li>
								<% end if %>
							</ul>

							<ul class="nav navbar-nav">

								<li><span class="navbar-text" style="color:#333;">START DATE: <%=dateCollected%></span></li>

								<li class="displayDateClosed <%=displayDateClosed%>" style="display: none;"><span class="navbar-text" id="dateClosedText" style="color:#333;">DATE CLOSED: <%=dateClosedText%></span></li>

								<li class="displayEndDate <%=displayEndDate%>" style="display: none;"><span class="navbar-text" style="color:#333;">END DATE:</span></li>
							</ul>

							<form class="navbar-form navbar-left displayEndDate <%=displayEndDate%>" style="display: none;">
				            <div class='input-group date pull-left input-append' id="dp" style="clear: none;">
				                <input type='text' class="form-control" value="<%=dateEndText%>" id="dateEnd" readonly style='background-color: #fff;cursor: pointer; height: 34px; width:50%; color:#333;'/>
				                <input type="hidden" name="dateEndHidden" id="dateEndHidden">
				                <span class="input-group-addon add-on pull-left" style="height: 34px; ">
					                <i class="glyphicon glyphicon-calendar" id="calendarIcon"></i>
				                </span>
				        	</div>
							</form>

							<p class="navbar-text"><span class="ajaxLoader pull-left text-left" id="dateEndLoader"></span></p>
						</div>
					</nav>
				</div>
			</div>

			<div class="row" style='border-top:0px solid #ddd; padding-top: 15px;padding-bottom: 10px;'>
				<div class="col-lg-4 text-left">
					<h4><button class="btn btn-primary btn-block" role="button" data-toggle="modal" data-target="#userInstructionModal">
					<span class="glyphicon glyphicon-plus"></span> Invite Participants</button></h4>
				</div>
				<div class="col-lg-4 text-left">
				<% if (resultsAccess) then %>
					<h4><button class="btn btn-default btn-block" role="button" id="btnToggleResultsViewing" 
					data-resultsaccess="<%=resultsAccess%>" data-toggle="popover" data-trigger="hover" data-content="If enabled, users in your group will be able to view their Assessment results online. Disable this option if you prefer to prevent them from seeing their Assessment results." data-placement="bottom" data-placement="bottom">Disable Results Viewing</button></h4>
				<% else %>
					<h4><button class="btn btn-default btn-block" role="button" id="btnToggleResultsViewing" 
					data-resultsaccess="<%=resultsAccess%>" data-toggle="popover" data-trigger="hover" data-content="If enabled, users in your group will be able to view their Assessment results online. Disable this option if you prefer to prevent them from seeing their Assessment results." data-placement="bottom" data-placement="bottom">Enable Results Viewing</button></h4>
				<% end if %>
				</div>
				<div class="col-lg-4 text-left">
					<h4><button class="btn btn-default btn-block" role="button" data-toggle="modal" data-target="#groupLeaderEmailModal" style="width:100% !important;">Group Leader Introduction Email</button></h4>
				</div>
			</div>

			<table id="..." class="table">
				<thead>
					<tr>
						<th scope="col" id="colLbl">Access <a href="#" data-toggle="popover" data-trigger="hover" title="Access" data-content="Specifies if the particular Assessment is enabled for participants to log in and use.<br />If disabled, participants will not be able to login and take an Assessment." data-html="true" data-placement="auto"><span class='glyphicon glyphicon-info-sign'></span></a></th>

						<th scope="col" id="colLbl">Assessment</th>

						<th scope="col" id="colLbl">Login Codes <a href="#" data-toggle="popover" title="Login Codes" data-content="The <code>username</code> / <code>password</code> combo that each participant in your group uses to take an Assessment.<br>Click the <b>Copy</b> button to copy the <strong>direct-login URL</strong> to your clipboard." data-trigger="hover" data-html="true" data-placement="auto"><span class='glyphicon glyphicon-info-sign'></span></a></th>

						<th scope="col" id="colLbl">Received Assessments <a href="#" title="Received Assessments" data-toggle="popover" data-trigger="hover" data-content="Number of Assessments <em>received</em> vs <em>expected</em>. The <em>expected</em> value is not a limit, but rather as a guide to help you keep track of how many of your participants have responded.<br><br>You will only be billed for <em>received</em> Assessments, not <em>expected</em>."  data-html="true" data-placement="auto"><span class='glyphicon glyphicon-info-sign'></span></a>
						</th>
					</tr>
				</thead>

				<tbody>
					<%
					For c = 0 To i-1
					%>
					<tr>
					<%
					if (arrayActive(c) = 1) then arrayActiveHtml = "checked" else arrayActiveHtml=""
					%>
						<td scope="col" id="colLbl">
							<input class='assessmentAccess' type='checkbox' data-toggle='toggle' data-on='Enabled' data-off='Disabled' data-onstyle='default' data-offstyle='danger' id='assessmentAccessCheckbox<%=arrLblShort(c)%>'
							  data-lbl='<%=arrLblShort(c)%>'  data-lbltype='<%=arrLblType(c)%>' data-status='<%=arrayActive(c)%>' <%=accessControl%> <%=arrayActiveHtml%>>
					        	<div class="ajaxLoaderWrapper" >
					        		<span class="ajaxLoader" id="assessmentAccess-<%=arrLblShort(c)%>-Loader"><%=ajaxLoader%></span>
					        	</div>						  					  
						</td>

					<% 
						if ( arrLblShort(c) = "13R" AND groupTypeID = 2 ) then 
							focalNameHtml = "<br>" & asi360FName & " " & asi360LName
							expectedDisabled = "readonly"
						else if ( arrLblShort(c) = "13AR" AND groupTypeID = 2 ) then 
							AspFocalNameHtml = "<br>" & asiAsp360FName & " " & asiAsp360LName
							expectedDisabled = "readonly"
						else
							focalNameHtml = ""
							AspFocalNameHtml = ""
							expectedDisabled = ""					
						end if
						end if

					%>					
						<td scope="col" id="colLbl">

						<% 					
						if arrLblShort(c) <> "13A" AND  arrLblShort(c) <> "13PA" AND arrLblShort(c) <> "13TA" then
						%>

						<strong>


						<button style="text-align: left;" class="invNameLink btn btn-default btn-sm" data-lbltab="<%=arrLblShort(c)%>"><%=arrLblType(c)%><%=focalNameHtml%><%=AspFocalNameHtml%></button>
						</strong>
						
						<% end if %>
						</td>

						<%
							loginURL = "https://assess.connectiveleadership.com/instruments/login_inventory.asp?passLevel=inventory&groupUsername=" & arrUserName(c) & "&accessCode=" & arrPassword(c) & "&autoLogin=1"
						%>
						<td scope="col" id="colLbl">
				
							<code><%=arrUserName(c)%></code> / <code><%=arrPassword(c)%></code><br>

							<div class="row">
							  <div class="col-lg-6">
							    <div class="input-group">
							      <span class="input-group-btn">
							        <button class="btn btn-default btnCopyUrl" id="btnCopyUrl_<%=arrLblTypeNoSpaces(c)%>" type="button" data-clipboard-text="<%=loginURL%>" data-clipboard-action="copy" title="Copy the direct login URL to your clipboard" data-toggle="tooltip">Copy</button>
							      </span>
							      <input type="text" class="form-control btnCopyUrl" id="btnCopyUrl_<%=arrLblTypeNoSpaces(c)%>_input" value="<%=loginURL%>" readonly>
							    </div><!-- /input-group -->
							  </div><!-- /.col-lg-6 -->
							</div><!-- /.row -->
						</td>
						<td scope="col" id="colLbl" style="padding-bottom:0px;padding-top:15px;">
							<div class="progress">
							  <div id="expected-<%=arrLblShort(c)%>-Progressbar" class="progress-bar progress-bar-primary " role="progressbar" aria-valuenow="<%=arrPercent(c)%>"
							  aria-valuemin="0" aria-valuemax="100" style="width:<%=arrPercent(c)%>%">
							  </div>
							</div>
							<div class="form-group" style="margin-top:4px;">
								<%=arrCount(c)%> of 
							    <input type="number" data-lbl='<%=arrLblShort(c)%>' data-lbltype='<%=arrLblType(c)%>' min="1" step="1" value="<%=arrUser(c)%>" style="width: 75px; display: inline-block;" class="form-control btnUpdateExpectedAssessmentUsers <%=expectedDisabled%>" data-received="<%=arrCount(c)%>" <%=expectedDisabled%>/>
					        	
					        	<div class="ajaxLoaderWrapper" >
					        		<span class="ajaxLoader" id="expected-<%=arrLblShort(c)%>-Loader"><%=ajaxLoader%></span>
					        	</div>					    
							</div>
						</td>
					</tr>
					<%
					Next
					%>
				</tbody>
			</table>


		</div>
	</div>
</div>	
		<!--end Tab 1 content -->

		<input type="text" id="gc" style="display: none;" value="<%=groupCode%>" >
		<input type="text" id="token" style="display: none;" value="<%=token%>" >
		<nav class="navbar navbar-default" style="margin-top:20px; display: none;" id="overlayNavbar">
		  <div class="container-fluid">
		    <!-- Brand and toggle get grouped for better mobile display -->
		    <div class="navbar-header">
		      <button type="button" class="navbar-toggle collapsed" data-toggle="collapse" data-target="#bs-example-navbar-collapse-1" aria-expanded="false">
		        <span class="sr-only">Toggle navigation</span>
		        <span class="icon-bar"></span>
		        <span class="icon-bar"></span>
		        <span class="icon-bar"></span>
		      </button>
		      <!--<a class="navbar-brand" href="#">Brand</a>-->
		    </div>

		    <!-- Collect the nav links, forms, and other content for toggling -->
		    <div class="collapse navbar-collapse" id="bs-example-navbar-collapse-1">
		      <form class="navbar-form navbar-left" method="post" action="/tools/graph_setup_overlay.asp?navForm=yes"  target="_blank">
		        <div class="form-group">
		          <input type="text" class="form-control" id="overlayRecord1" name="overlayRecord1" placeholder="Overlay ID 1" style="width: 110px;" onblur="this.value=jQuery.trim(this.value)">
		          <input type="text" class="form-control" id="overlayRecord2" name="overlayRecord2" placeholder="Overlay ID 2" style="width: 110px;" onblur="this.value=jQuery.trim(this.value)">
				  <input type="color" id="cpGraphColor" name="cpGraphColor" value="#CCCCCC">
				  <input type="color" id="cpGraphOverlayColor" name="cpGraphOverlayColor" value="#00FF00">
		          <input type="hidden" id="rememberField" value="2" />
		        </div>
		        <button type="submit" class="btn btn-default">Submit</button>
		      </form>
		    <div class="navbar-form navbar-right">
		    <div class="form-group">
		        <!--<li><a href="#">Link</a></li>-->
				<button id="btnDownloadAllPdfs" class="btn btn-default"  data-execPDF="<%=execPDF%>" data-groupPdfToken="<%=groupPdfToken%>"  data-loading-text="<span class='progressBtnText' id='progressBtnText'></span> <%=ajaxLoader%>">Download All PDF Reports</button>
		    </div>
			</div>	      
		    </div><!-- /.navbar-collapse -->
		  </div><!-- /.container-fluid -->
		</nav>
		<%
		For c = 0 To i-1
		%>
		<!-- Tab <%=c+1%> Content -->


<div id="tab-<%=arrLblShort(c)%>" class="tab-pane fade"  data-title="<%=arrLblShort(c)%>" data-lbltype="<%=arrLblType(c)%>" style="margin-top:20px;">



<div class="panel panel-default">
	<div class="panel-heading panel-heading-<%=arrLblShort(c)%>">
		<div class="row">
			<div class="col-lg-12 text-left vertical-align">
			<%
			if ( arrLblShort(c) = "13EM" OR arrLblShort(c) = "13EF" ) then 
			%>
				<h4><%=arrLblLong(c)%> (<%=arrLblType(c)%>)</h4>

			<% else if ( arrLblShort(c) = "13AEM" OR arrLblShort(c) = "13AEF" ) then %>

				<h4><%=arrLblLong(c)%> (<%=arrLblType(c)%>)</h4>
			<% else  %>
				<h4><%=arrLblLong(c)%> (<%=arrLblType(c)%>-<%=arrLblShort(c)%>)</h4>
			<% end if %>
			<% end if %>
			</div>
		</div>
	</div>
	<div class="panel-body">

	<% if (arrLblShort(c) = "13R" OR arrLblShort(c) = "13AR" OR arrLblShort(c) = "13O" OR arrLblShort(c) = "13AO" OR arrLblShort(c) = "13A" OR arrLblShort(c) = "13PA" OR arrLblShort(c) = "13TA") then %>

		<table id="table-<%=arrLblShort(c)%>" class="display table table-header-rotated cell-border table-striped" cellspacing="0" width="100%">
		    <thead>
		        <tr>
		            <!--<th>lblVersion</th>-->
		            <th>ID</th>
		            <!--<th>activeRecord</th>-->
		            <th>ID</th>
		            <th>First Name</th>
		            <th>Name</th>
		            <th>Date</th>
		            <th>Email / Phone</th>
		            <th class=""><div><span>Age</span></div></th>
		            <th class=""><div><span>Sex</span></div></th>
		            <th class=""><div><span>Edu</span></div></th>
		            <th class="rotate" class=""><div><span>Cumulative Mean</span></div></th>
		            <th class="rotate"><div><span>Intrinsic</span></div></th>
		            <th class="rotate"><div><span>Competitive</span></div></th>
		            <th class="rotate"><div><span>Power</span></div></th>
		            <th class="rotate"><div><span>Personal</span></div></th>
		            <th class="rotate"><div><span>Social</span></div></th>
		            <th class="rotate"><div><span>Entrusting</span></div></th>
		            <th class="rotate"><div><span>Collaborative</span></div></th>
		            <th class="rotate"><div><span>Contributory</span></div></th>
		            <th class="rotate"><div><span>Vicarious</span></div></th>
					<th class="rotate"><div><span>phone</span></div></th>
					<th></th>
		        </tr>
		    </thead>
		</table>

		<%
		if not(arrLblShort(c) = "13A" OR arrLblShort(c) = "13PA" OR arrLblShort(c) = "13TA") then
			if arrCount(c) > 2 then
        %>
		<table class="display table table-header-rotated cell-border table-bordered table-striped" cellspacing="0" style='margin-top: 20px; width:98%;'>
		    <thead>
		        <tr class="tableHeader">
		            <th>ID</th>
		            <th>Composite Type</th>
		            <th class="narrowColumn" style='width:1%;'>Age</th>
		            <th class="narrowColumn" style='width:1%;'>Edu.</th>
		            <th class="rotate" style='width:1%;'><div><span>Cumulative Mean</span></div></th>
		            <th class="rotate" style='width:1%;'><div><span>Intrinsic</span></div></th>
		            <th class="rotate" style='width:1%;'><div><span>Competitive</span></div></th>
		            <th class="rotate" style='width:1%;'><div><span>Power</span></div></th>
		            <th class="rotate" style='width:1%;'><div><span>Personal</span></div></th>
		            <th class="rotate" style='width:1%;'><div><span>Social</span></div></th>
		            <th class="rotate" style='width:1%;'><div><span>Entrusting</span></div></th>
		            <th class="rotate" style='width:1%;'><div><span>Collaborative</span></div></th>
		            <th class="rotate" style='width:1%;'><div><span>Contributory</span></div></th>
		            <th class="rotate" style='width:1%;'><div style='border-right:0px;'><span >Vicarious</span></div></th>
		        </tr>
		    </thead>
		    <tbody>

<%
				call showCompositeRow(arrCompAbbrGroup(c),groupCode,arrCount(c))
				if arrCountM(c) > 2 then
					call showCompositeRow(arrCompAbbrMale(c),groupCode,arrCount(c))
				end if
				if arrCountF(c) > 2 then
					call showCompositeRow(arrCompAbbrFemale(c),groupCode,arrCount(c))
				end if
				'add nonbinary 01252020
				if arrCountN(c) > 2 then
					call showCompositeRow(arrCompAbbrNonbinary(c),groupCode,arrCount(c))
				end if
%>			    
		    </tbody>
		</table>				

		<%
			end if
		end if
		%>



	<% else %>
		<table id="table-<%=arrLblShort(c)%>" class="display table table-header-rotated cell-border table-striped" cellspacing="0" width="100%">
		    <thead>
		        <tr>
		            <th>ID</th>
		            <th>ID</th>
		            <th>Date</th>

		            <!-- I am the focal person's : -->
		            <th class="rotate"><div><span>current supervisor</span></div></th>
		            <th class="rotate"><div><span>previous supervisor</span></div></th>
		            <th class="rotate"><div><span>current peer</span></div></th>
		            <th class="rotate"><div><span>direct report</span></div></th>
		            <th class="rotate"><div><span>client</span></div></th>

		            <th class="rotate" class=""><div><span>Cumulative Mean</span></div></th>
		            <th class="rotate"><div><span>Intrinsic</span></div></th>
		            <th class="rotate"><div><span>Competitive</span></div></th>
		            <th class="rotate"><div><span>Power</span></div></th>
		            <th class="rotate"><div><span>Personal</span></div></th>
		            <th class="rotate"><div><span>Social</span></div></th>
		            <th class="rotate"><div><span>Entrusting</span></div></th>
		            <th class="rotate"><div><span>Collaborative</span></div></th>
		            <th class="rotate"><div><span>Contributory</span></div></th>
		            <th class="rotate"><div><span>Vicarious</span></div></th>
		        </tr>
		    </thead>
		</table>



	<% end if %>

	</div>
</div>



</div>

		<!-- End Tab <%=c+1%> Content -->
		<%
		Next
		%>


		<!-- Tab ComUsGr Content -->
		<div id="comUsedGraphs" class="tab-pane fade">


			<h3>Commonly Used Graphs</h3>
			<p>Commonly used graphs will automatically populate here once they are available. Composite graphs are only available when there are at least three record types for a particular graph. This is done to protect the privacy of those participants who, when they were taking the Assessment, chose to not be identified.
			<%	if (asiCount > 2) then %>
						<div class="panel panel-default">
						  <div class="panel-heading">
						    <h3 class="panel-title">Achieving Styles Inventory (ASI)</h3>
						  </div>
							<div class="panel-body">
						  		<div class="row">
							  		<div class="col-md-2">
										<%=graphLinkHtml("13G",asiCount,0)%>
									</div>
							  		<div class="col-md-2">
										<%=graphLinkHtml("13M",asiCountM,0)%>
									</div>  		
									<div class="col-md-2">
										<%=graphLinkHtml("13F",asiCountF,0)%>
									</div>  		
									<div class="col-md-2">
										<%=graphLinkHtml("13MF",mfCount,0)%>
									</div>		
						 		</div>
							</div>
						</div>
			<%	end if %>
			<%	if (asiCount > 2) then %>
						<div class="panel panel-default">
						  <div class="panel-heading">
						    <h3 class="panel-title">Organizational Achieving Styles Inventory (OASI)</h3>
						  </div>
							<div class="panel-body">
						  		<div class="row">
							  		<div class="col-md-2">
										<%=graphLinkHtml("13GO",oasiCount,0)%>
									</div>
							  		<div class="col-md-2">
										<%=graphLinkHtml("13MO",oasiCountM,0)%>
									</div>  		
									<div class="col-md-2">
										<%=graphLinkHtml("13FO",oasiCountF,0)%>
									</div>  		
									<div class="col-md-2">
										<%=graphLinkHtml("13MFO",amfoasiCount,0)%>
									</div>	
						 		</div>
							</div>
						</div>
			<%	end if %>
			<%	if (aspAsiCount > 2) then %>
						<div class="panel panel-default">
						  <div class="panel-heading">
						    <h3 class="panel-title">Aspirational Achieving Styles Inventory (A-ASI)</h3>
						  </div>
							<div class="panel-body">
						  		<div class="row">
							  		<div class="col-md-2">
										<%=graphLinkHtml("13AG",aspAsiCount,0)%>
									</div>
							  		<div class="col-md-2">
										<%=graphLinkHtml("13AM",aspAsiCountM,0)%>
									</div>  		
									<div class="col-md-2">
										<%=graphLinkHtml("13AF",aspAsiCountF,0)%>
									</div>  		
									<div class="col-md-2">
										<%=graphLinkHtml("13AMF",amfCount,0)%>
									</div>	
						 		</div>
							</div>
						</div>
			<%	end if %>
			<%	if (aspOasiCount > 2) then %>
						<div class="panel panel-default">
						  <div class="panel-heading">
						    <h3 class="panel-title">Aspirational Organizational Achieving Styles Inventory (A-OASI)</h3>
						  </div>
							<div class="panel-body">
						  		<div class="row">
							  		<div class="col-md-2">
										<%=graphLinkHtml("13AGO",aspOasiCount,0)%>
									</div>
							  		<div class="col-md-2">
										<%=graphLinkHtml("13AMO",aspOasiCountM,0)%>
									</div>  		
									<div class="col-md-2">
										<%=graphLinkHtml("13AFO",aspOasiCountF,0)%>
									</div>  		
									<div class="col-md-2">
										<%=graphLinkHtml("13AMFO",oasiCountMF,0)%>
									</div>
						 		</div>
							</div>
						</div>
			<%	end if %>
			<%	if (oasiCount > 2 and asiCount > 2) then %>
						<div class="panel panel-default">
						  <div class="panel-heading">
						    <h3 class="panel-title">ASI and OASI</h3>
						  </div>
							<div class="panel-body">
						  		<div class="row">
							  		<div class="col-md-2">
										<%=graphLinkHtml("13ROO",asiCount,0)%>
									</div>
							  		<div class="col-md-2">
										<%=graphLinkHtml("13MOO",asiCountM,0)%>
									</div>  		
									<div class="col-md-2">
										<%=graphLinkHtml("13FOO",asiCountF,0)%>
									</div>  		

						 		</div>
							</div>
						</div>
			<%	end if %>
			<%	if aspOasiCount > 0 and aspAsiCount > 0 then
			 %>
						<div class="panel panel-default">
						  <div class="panel-heading">
						    <h3 class="panel-title">A-ASI and A-OASI Composites</h3>
						  </div>
							<div class="panel-body">
						  		<div class="row">
							  		<div class="col-md-2">
										<%=graphLinkHtml("13AROO",aspAsiCount,0)%>
									</div>
							  		<div class="col-md-2">
										<%=graphLinkHtml("13AMOO",aspAsiCountM,0)%>
									</div>  		
									<div class="col-md-2">
										<%=graphLinkHtml("13AFOO",aspAsiCountF,0)%>
									</div>  		

						 		</div>
							</div>
						</div>
			<%	end if %>
			<%
			if evaluatorCount > 0 then
			%>
			  <tr>
				<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
			  </tr>
			  <tr>
				<td colspan="<%=colSpan%>" align="center">
				<table class="fontMed" width="100%" border="0" cellpadding="0" cellspacing="0">
				  <tr>
					<td align="center" width="50" bgColor="#<%=application("graphColor360")%>" valign="middle" class="imageStyle1"><a href="?search=yes&amp;searchFilter=13EG"></a><img src="../images/text_evaluator.gif" border="0" WIDTH="18" HEIGHT="80"></td>
					<td align="center"><%=graphLinkHtml("13EG",evaluatorCount,0)%></td>
					<td align="center"><%=graphLinkHtml("13EM",evaluatorCountMale,0)%></td>
					<td align="center"><%=graphLinkHtml("13EF",evaluatorCountFemale,0)%></td>
					<td align="center"><%=graphLinkHtml("13EMF",evaluatorCountMale+evaluatorCountFemale,0)%></td>
				  </tr>
				</table>
				</td>
			  </tr>
			  
			<%
			end if
			if aspEvalCount > 0 then
			%>
			  <tr>
				<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
			  </tr>
			  <tr>
				<td colspan="<%=colSpan%>" align="center">
				<table class="fontMed" width="100%" border="0" cellpadding="0" cellspacing="0">
				  <tr>
					<td align="center" width="50" bgColor="#<%=application("graphColor360")%>" valign="middle" class="imageStyle1"><a href="?search=yes&amp;searchFilter=13AEG"></a><img src="../images/text_evaluator.gif" border="0" WIDTH="18" HEIGHT="80"></td>
					<td align="center"><%=graphLinkHtml("13AEG",aspEvalCount,0)%></td>
					<td align="center"><%=graphLinkHtml("13AEM",aspEvalCountMale,0)%></td>
					<td align="center"><%=graphLinkHtml("13AEF",aspEvalFemale,0)%></td>
					<td align="center"><%=graphLinkHtml("13AEMF",aspEvalMale+aspEvalFemale,0)%></td>
				  </tr>
				</table>
				</td>
			  </tr>
			  
			<%
			end if
			%>

			<%
			if assetCount > 0 then	' display asset graph options
				SQL = "SELECT contact.ID, contact.assetTitle FROM asset.contact WHERE activeRecord=1 AND lblVersion='13A' AND contact.groupCode=" & session("memberGroupCode")
				rsDB.Open SQL,assetConn,1,1
				while not rsDB.eof
				'	assetID = rsDB("ID")
					assetTitle = rsDB("assetTitle")
					if isNull(assetTitle) or assetTitle = "" then assetTitle = "No ASSET name on file"
						
			%>
						<div class="panel panel-default">
						  <div class="panel-heading">
						    <h3 class="panel-title">ASSET - <%=assetTitle%></h3>
						  </div>
							<div class="panel-body">
						  		<div class="row">
							  		<div class="col-md-2">
										<%=graphLinkHtml("13A",1,rsDB("ID"))%>
									</div>							  		<div class="col-md-2">
										<%=graphLinkHtml("13SAM",asiCountM,rsDB("ID"))%>
									</div>  		
									<div class="col-md-2">
										<%=graphLinkHtml("13SAF",asiCountF,rsDB("ID"))%>
									</div>  		
						 		</div>
							</div>
						</div>

			<%
					rsDB.MoveNext
				wend
				rsDB.Close
			end if

			if assetTaskCount > 0 then	' display asset graph options
				SQL = "SELECT contact.ID, contact.assetTitle FROM asset.contact WHERE activeRecord=1 AND lblVersion='13TA' AND contact.groupCode=" & session("memberGroupCode")
				rsDB.Open SQL,assetConn,1,1
				while not rsDB.eof
				'	assetID = rsDB("ID")
					assetTitle = rsDB("assetTitle")
					if isNull(assetTitle) or assetTitle = "" then assetTitle = "No ASSET-T name on file"		
			%>

						<div class="panel panel-default">
						  <div class="panel-heading">
						    <h3 class="panel-title">ASSET Task - <%=assetTitle%></h3>
						  </div>
							<div class="panel-body">
						  		<div class="row">
							  		<div class="col-md-2">
										<%=graphLinkHtml("13TA",1,rsDB("ID"))%>
									</div>						  			
							  		<div class="col-md-2">
										<%=graphLinkHtml("13SAM",asiCountM,rsDB("ID"))%>
									</div>  		
									<div class="col-md-2">
										<%=graphLinkHtml("13SAF",asiCountF,rsDB("ID"))%>
									</div>  		
						 		</div>
							</div>
						</div>

			<%
					rsDB.MoveNext
				wend
				rsDB.Close
			end if

			if assetPosCount > 0 then	' display asset graph options
				SQL = "SELECT contact.ID, contact.assetTitle FROM asset.contact WHERE activeRecord=1 AND lblVersion='13PA' AND contact.groupCode=" & session("memberGroupCode")
				rsDB.Open SQL,assetConn,1,1
				while not rsDB.eof
				'	assetID = rsDB("ID")
					assetTitle = rsDB("assetTitle")
					if isNull(assetTitle) or assetTitle = "" then assetTitle = "No ASSET-P name on file"		
			%>
						<div class="panel panel-default">
						  <div class="panel-heading">
						    <h3 class="panel-title">ASSET Position - <%=assetTitle%></h3>
						  </div>
							<div class="panel-body">
						  		<div class="row">
							  		<div class="col-md-2">
										<%=graphLinkHtml("13PA",1,rsDB("ID"))%>
									</div>						  			
							  		<div class="col-md-2">
										<%=graphLinkHtml("13SAM",asiCountM,rsDB("ID"))%>
									</div>  		
									<div class="col-md-2">
										<%=graphLinkHtml("13SAF",asiCountF,rsDB("ID"))%>
									</div>  		
						 		</div>
							</div>
						</div>
			<%
					rsDB.MoveNext
				wend
				rsDB.Close
			end if
					
			%>
			<%
			'if assetCount > 0 then	
				SQL = "SELECT composites.compositeID, composites.title FROM composites.composites WHERE activeRecord=1 AND lblVersion = '13C' AND composites.groupCode=" & session("memberGroupCode")
				rsDB.Open SQL,comConn,1,1
				while not rsDB.eof
				'	assetID = rsDB("ID")
					compTitle = rsDB("title")
					if isNull(compTitle) or compTitle = "" then compTitle = "No ASSET name on file"
					
					extraGraphLinkHtml = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & rsDB("compositeID") & "C' class='linkMed' target='_blank'>"
					extraGraphLinkHtml = extraGraphLinkHtml & "<img src='../images/graph_sample_dbcomp.gif' class='imageStyle1' border='0'>"
					extraGraphLinkHtml = extraGraphLinkHtml & "<br><b>" & compTitle & "</b> <span class='glyphicon glyphicon-new-window'></span></a>"
			%>
					  <tr>
						<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
					  </tr>
					  <tr>
						<td colspan="<%=colSpan%>" align="center">
						<table class="fontMed" width="100%" border="0" cellpadding="0" cellspacing="0">
						  <tr>
							<td align="center" width="50" bgColor="#cccccc" valign="middle" class="imageStyle1"><a href="?search=yes&amp;searchFilter=13O"></a><img src="../images/text_composite.gif" border="0" WIDTH="18" HEIGHT="80"></td>
							<td width='<%=(tableWidth-50) / 4%>' align="center"><img src='../images/spacer.gif' width='1' height='93'><%=extraGraphLinkHtml%></td>
							<td width='<%=(tableWidth-50) / 4%>' align="center"><%=graphLinkHtml("13CM",asiCountM,rsDB("compositeID"))%></td>
							<td width='<%=(tableWidth-50) / 4%>' align="center"><%=graphLinkHtml("13CF",asiCountF,rsDB("compositeID"))%></td>
							<td width='<%=(tableWidth-50) / 4%>' align="center"><img src='../images/spacer.gif' width='100' height='93'></td>
						  </tr>
						</table>
						</td>
					  </tr>
			<%		
					rsDB.MoveNext
				wend
				rsDB.Close


			%>




		</div>
		


		<!-- Tab emailsSent Content -->
		<div id="emailsSent" class="tab-pane fade">
			<div class="panel-body">
				<button class="btn btn-primary btn-block selectEmails" role="button" data-toggle="modal" data-target="#userInstructionModal" style="width: auto;margin-bottom: 14px;">
					<span class="glyphicon glyphicon-plus"></span> Resend Invite
				</button>
				<table id="table-emails" class="display table table-header-rotated cell-border table-striped" cellspacing="0" width="100%">
					<thead>
						<tr>
							<th><input name="select_all" value="1" id="example-select-all" type="checkbox" /></th>
							<th>Email</th>
							<th>Date Sent</th>
							<th>ASI</th>
							<th>OASI</th>
							<th>A-ASI</th>
							<th>A-OASI</th>
							<th>ASSET-T</th>
							<th>ASSET-P</th>
						</tr>
					</thead>
					<tfoot>
						<tr>
							<th></th>
							<th>Email</th>
							<th>Date Sent</th>
							<th>ASI</th>
							<th>OASI</th>
							<th>A-ASI</th>
							<th>A-OASI</th>
							<th>ASSET-T</th>
							<th>ASSET-P</th>
						</tr>
					</tfoot>
				</table>
				
			</div>
		</div>
<!-- End Tab ComUsGr Content -->

	</div> <!-- tab-content -->


<script>

$(document).ready(function(){

	$('.invNameLink').click(function () {
		var whichInv = $(this).attr('data-lbltab');
		$('#dropdown-' + whichInv).trigger('click');
	});


    $('[data-toggle="popover"]').popover(); 
	$('[data-toggle="tooltip"]').tooltip();

	$('.shareButton').click(function () {return false;});
	

	var clipboard = new Clipboard('.btn');

	clipboard.on('success', function(e) {
	    console.info('Action:', e.action);
	    console.info('Text:', e.text);
	    console.info('Trigger:', e.trigger);

		var id = ($(e.trigger).attr('id'));
		$("#" + id).data('original-title', 'Copied!');
		$("#" + id).attr('data-original-title', 'Copied!');
		$("#" + id).attr('title', 'Copied!');
		$("#" + id).tooltip('show');

		$("#" + id).data('original-title', 'Copy the direct login URL to your clipboard');
		$("#" + id).attr('data-original-title', 'Copy the direct login URL to your clipboard');
		$("#" + id).attr('title', 'Copy the direct login URL to your clipboard');

	    e.clearSelection();
		$('.btn').blur();

		$("#" + id + "_input").select();


	});

	clipboard.on('error', function(e) {
	    console.error('Action:', e.action);
	    console.error('Trigger:', e.trigger);
	});




$('input[type=checkbox].assessmentAccess').change(
    function(){

	var gc = $('#gc').val();
	var lbl = $(this).data("lbl");
	var idOfCheckboxAssessmentAccess = $(this).attr('id');
	$("input#" + idOfCheckboxAssessmentAccess).prop("disabled", true);
	var lblType = $(this).data("lbltype");
	var currentAssessmentAccess = $(this).attr("data-status");

  	if (currentAssessmentAccess == "1") {
  		accessResponse = "disabled";
  		$(this).attr("data-status", "0");
  	} else {
  		accessResponse = "enabled";
  		$(this).attr("data-status", "1");
  	}

	ajaxLoader("assessmentAccess-" + lbl + "-Loader", "show");

	$.get( '/tools/updateRcGroupLog<%=gsVersion%>.asp?task=updateAssessmentsAccess&gc=' + gc + '&lbl=' + lbl + '&currentAssessmentAccess=' + currentAssessmentAccess, function( html ){

		setTimeout(function() {
			$.notify({
				title: '<strong>Group Settings Updated<br></strong>',
				message: lblType + ' access for your group has been <strong>' + accessResponse + '</strong>.'
			},{
				type: 'success'
			});
			
			ajaxLoader("assessmentAccess-" + lbl + "-Loader", "hide");



			  var groupClosed = $("#btnGroupCloseOpen").data('groupstatus');
			  //console.log("<br>groupClosed: " + groupClosed)

			  if (groupClosed != "1") {
				$("input#" + idOfCheckboxAssessmentAccess).removeAttr("disabled", false);

			  } else {
			  }					

		}, 1000);

	});	
  });

$("#btnToggleResultsViewing").click(function(){

	var gc = $('#gc').val();
	$("#btnToggleResultsViewing").prop("disabled", true);
   	var resultsAccess = $("#btnToggleResultsViewing").data("resultsaccess");
   	if (resultsAccess == 1) {resultsAccessResponse = "disabled"} else {resultsAccessResponse = "enabled"}
	ajaxLoader("resultsAccessLoader", "show");
	$.get( '/tools/updateRcGroupLog<%=gsVersion%>.asp?task=updateResultsAccess&gc=' + gc + '&resultsAccess=' + resultsAccess, function( html ){

		$.notify({
			title: '<strong>Group Settings Updated<br></strong>',
			message: 'Results access viewing for your group has been <strong>' + resultsAccessResponse + '</strong>.'
		},{
			type: 'success'
		});
	ajaxLoader("resultsAccessLoader", "hide");		
	});

	if (resultsAccess == 1){
		$("#btnToggleResultsViewing").data("resultsaccess","0");
		$('#btnToggleResultsViewing').blur()

		var delayMillis = 2000; //1 second
		setTimeout(function() {
			ajaxLoader("resultsAccessLoader", "hide");
			$( '#btnToggleResultsViewing' ).prop("disabled", false);
			$( '#btnToggleResultsViewing' ).html("Enable Results Viewing");
			$( '#resultsAccessHtml' ).hide().html("<span class='glyphicon glyphicon-remove' style='color:red;'></span> This group may not view their Assessment results online.").fadeIn('slow');
		}, delayMillis);

	} else {
		$( '#btnToggleResultsViewing' ).data("resultsaccess","1");
		$( '#btnToggleResultsViewing' ).blur()

		var delayMillis = 2000; //1 second
		setTimeout(function() {
			ajaxLoader("resultsAccessLoader", "hide");
			$( '#btnToggleResultsViewing' ).html("Disable Results Viewing");
			$("#btnToggleResultsViewing").prop("disabled", false);				
			$( "#resultsAccessHtml" ).hide().html("<span class='glyphicon glyphicon-ok' style='color:green;'></span> This group may currently view their Assessment results online.").fadeIn('slow');
		}, delayMillis);

	}
});

	
$('a[data-toggle="tab"]').on('shown.bs.tab', function (e) {
	var target = $(e.target).attr("href") // activated tab
	if (target != "#tab-groupSummary" &&  target != "#emailsSent") {
		$("#overlayNavbar").show();
	} else {
		$("#overlayNavbar").hide();
	}
	//var target = $(target).data("title");
	//var target = target.substring(0);
});
	

var lblTypesArray = ["13R", "13AR", "13O", "13AO", "13A", "13PA", "13TA", "13EF", "13EM", "13AEF", "13AEM"];
lblTypesLength = lblTypesArray.length;

for (i = 0; i < lblTypesLength; i++) { 

	var lbl = lblTypesArray[i];

	var lblType = $("#tab-" + lbl).data("lbltype");

	if ( lbl == "13R" || lbl == "13AR" || lbl == "13O" || lbl == "13AO" || lbl == "13A" || lbl == "13PA" || lbl == "13TA" ) {
		buildTable_NonEval(lbl,'<%=c%>',i,lblType);
	}

	if ( lbl == "13EF" || lbl == "13EM" || lbl == "13AEF" || lbl == "13AEM" ) {
		buildTable_Eval(lbl,'<%=c%>',i,lblType);
	}
}


$.notifyDefaults({
	allow_dismiss: true,
	timer: 5000	
});

});


</script>
<style>
.fiftyPercent{width:37%!important;}
.twentyPercent{width:12%!important;}
.fivePercent{width:8%!important;padding: 0!important;text-align: center;}
thead .fivePercent.fit{width:3%!important;padding-bottom:4px!important;}
.fivePercent.fit{width:3%!important;}
.table-header-rotated tfoot th.fivePercent{vertical-align:top!important;}
</style>
<script type="text/javascript">
$(document).ready(function() {
	$('#cpGraphColor,#cpGraphOverlayColor').on('input', function() {
		var input=$(this);
		var is_name=input.val();
		if(is_name == '#ffffff' || is_name == '#ffff00'){
			alert('White/Yellow are not recommended');
			$('#cpGraphColor').val('#CCCCCC');
			$('#cpGraphOverlayColor').val('#00FF00');
		}
	});

	var gc = $('#gc').val();
	
	
	$(".selectEmails").on('click', function() {
		//alert('selectEmails');
		//var my_id_value = $("input[name=sendto[]]").val();
		var searchIDs = $("#table-emails input:checkbox:checked").map(function(){
		  return $(this).val();
		}).get(); // <----
		
		if(searchIDs){
			$("#inviteModalPane1.modal-body #emailTo2-tokenfield").val(searchIDs);
		}
	})
	
	$('#example-select-all').on('click', function(){
      // Check/uncheck all checkboxes in the table
      var rows = table.rows({ 'search': 'applied' }).nodes();
      $('input[type="checkbox"]', rows).prop('checked', this.checked);
   });
	
			
	var table = $('#table-emails').DataTable( {
        "ajax": "/tools/getJsonEmailSubscribed.asp?gc=" + gc,
		"order": [[ 2, "desc" ]],
		
		"columns": [
	        //{ "data": "lblVersion" },
			{ "data": "email",
						"render": function ( data, type, row ) {
							return "<input type='checkbox' name='sendto[]' value='" + data + "'>";
						}, className: "fivePercent fit"
			},
	        { "data": "email", className: "fiftyPercent"},
			{ "data": "dateAdded",
						"render": function ( data, type, row ) {
							return NewFormattedDate(row.dateAdded);
						}, className: "twentyPercent"
					},
			{ "data": "formASI", 
						"render": function ( data, type, row ) {
							if(row.formASI == 1){return 'X';}else{return '';}
						}, className: "fivePercent"},
			{ "data": "formOASI", 
						"render": function ( data, type, row ) {
							if(row.formOASI == 1){return 'X';}else{return '';}
						}, className: "fivePercent"},
			{ "data": "formAspASI", 
						"render": function ( data, type, row ) {
							if(row.formAspASI == 1){return 'X';}else{return '';}
						}, className: "fivePercent"},
			{ "data": "formAspOASI", 
						"render": function ( data, type, row ) {
							if(row.formAspOASI == 1){return 'X';}else{return '';}
						}, className: "fivePercent"},
			{ "data": "formTaskASSET", 
						"render": function ( data, type, row ) {
							if(row.formTaskASSET == 1){return 'X';}else{return '';}
						}, className: "fivePercent"},
			{ "data": "formPosASSET", 
						"render": function ( data, type, row ) {
							if(row.formPosASSET == 1){return 'X';}else{return '';}
						}, className: "fivePercent"}
			]
    } );
} );

function NewFormattedDate(d) {
	var curr_month = d.substring(5,7);
	/*var firstIndex = curr_day.substring(0,1);
	var secondIndex = curr_day.substring(1,2);
	if (firstIndex == 0) {curr_day = secondIndex}*/
	var curr_day = d.substring(8,10); //Months are zero based
	var curr_year = d.substring(0,4);
	return curr_month + "/" + curr_day + "/" + curr_year;
}

function ajaxLoader(loaderID,action){
	if (action == "show"){
		$( "#" + loaderID ).fadeIn("slow");
	} else {
		$( "#" + loaderID ).fadeOut("slow");		
	}
}

function updateExpectedUsers(lbl,lblType,received,expected,prevValue,status){
		ajaxLoader("expected-" + lbl + "-Loader","show");
		//console.log(lbl,lblType,received,expected,prevValue);
		var gc = $('#gc').val();
		if (status == "ok")
		{
			$.get( '/tools/updateRcGroupLog<%=gsVersion%>.asp?task=updateExpUsers&gc=' + gc + '&lbl=' + lbl + '&users=' + expected, function( html )
			{
				$.notify({
					title: '<strong>Group Settings Updated<br></strong>',
					message: 'The expected users for the <strong>' + lblType + '</strong> has been changed from <strong>' + prevValue + ' to ' + expected + '</strong>.'
				},{
					type: 'success'
				});
				var newPercent = ((received / expected) * 100) + "%";
				$("#expected-" + lbl + "-Progressbar").attr('aria-valuenow', newPercent).css('width', newPercent);		

			});
		} else {
				$.notify({
					title: '<strong>Invalid Character Entered<br></strong>',
					message: 'Please only enter a number above 0 in this field.'
				},{
					type: 'warning'
				});
		}
		ajaxLoader("expected-" + lbl + "-Loader","hide");
}

function GetFormattedDate(d) {
	var curr_day = d.substring(5,7);
	var firstIndex = curr_day.substring(0,1);
	var secondIndex = curr_day.substring(1,2);
	if (firstIndex == 0) {curr_day = secondIndex}
	var curr_month = d.substring(8); //Months are zero based
	var curr_year = d.substring(0,4);
	return curr_day + "/" + curr_month + "/" + curr_year;
}

function buildTable_EmailSent(){
	$('#table-emails').DataTable( {
	
	});
}

// build table for non-evaluator type assessments
function buildTable_NonEval(lbl,numTables,currentTable,lblType){
	numTables = numTables - 1;
	var gc = $('#gc').val();
	$('#table-' + lbl).DataTable( {

	drawCallback: function() {
		$('[data-toggle="tooltip"]').tooltip();
		$('.popup-marker').clickover(
			{
				html:true,
				global_close: true,
				auto_close: 30000
			}
		);
		//prevent window from jumping to top of page when icon is clicked
		$('.shareButton').click(function () {return false;});
	},
		"lengthMenu": [ [10, 25, 50, -1], [10, 25, 50, "All"] ],
	        dom: 'lBfrtip',
		"bLengthChange" :true,
		"bInfo":true, 

	    "ajax": "/tools/getJsonReceivedAssessments<%=gsVersion%>.asp?gc=" + gc + "&lbl=" + lbl,

        select: false,
        buttons: [
            {
                extend: 'print',
                exportOptions: {
                    columns: [ 1, 3, 4, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18  ]
                }
            },
            {
                extend: 'csvHtml5',
                exportOptions: {
                    columns: [ 1, 3, 4, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18  ]
                }
            },

        ],	

	    "columns": [
	        //{ "data": "lblVersion" },
	        { "data": "ID",
				"render": function ( data, type, row ) {
					var preData = "<span class='overlayLink' data-id='" + data + "'' data-toggle='tooltip' title='Click on this ID number to add it to the Overlay Tool at the top of the page.' onclick=setOverlayIDv2(" + data + ");>";
					var postData = "</span>";

					if ( (row.personalPrivacy == 0) && (row.otherAssessments != "")){
						var otherAssessments = row.otherAssessments;
						var resArr1 = otherAssessments.split(",");
						var fLen1 = resArr1.length;
						var text1 = "";
						var text2 = "";
						for (i = 0; i < fLen1; i++) {
							if (i != 0) {var lineBreak = "<br>"} else {lineBreak = ""}
						    var text1 = resArr1[i];
    						var resArr2 = text1.split(":");
    						var text2 = text2 + lineBreak + "<span data-id=" + data + "  class=overlayLink onclick=setOverlayIDv2(" + data + ");>" + resArr2[0] + " (" + resArr2[1] + ")</span>"

						}						

						return preData + data + postData + " <a data-toggle='popover' title='Other Assessments From This User' data-content='Click an ID to load it in the overlay field.<br />" + text2 + "' data-placement='auto' class='popup-marker'><span class='glyphicon glyphicon-plus-sign'></span></a>";
						//return preData + data + postData;

					} else {
						return  preData + data + postData; 
					}
				}
	         },
	        //{ "data": "activeRecord" },
	        { "data": "ID" },
	        { "data": "firstName" },
	        { "data": "lastName"},
	        { "data": "lblDate",
						"render": function ( data, type, row ) {
							return GetFormattedDate(row.lblDate);
						}
					},
	        { "data": "email" },
	        { "data": "age" },
	        { "data": "sex" },
	        { "data": "completed_education" },
	        { "data": "cMean", className: "cumMean narrowColumn row-header" },
	        { "data": "style1" },
	        { "data": "style2" },
	        { "data": "style3" },
	        { "data": "style4" },
	        { "data": "style5" },
	        { "data": "style6" },
	        { "data": "style7" },
	        { "data": "style8" },
	        { "data": "style9" },
			{ "data": "phoneNum" },
			{ "data": "null",
				"render": function ( data, type, row ) {
					if (row.personalPrivacy == 0){
						var lastNameNotNull = row.lastName;
						var firstNameNotNull = row.firstName;
						String(lastNameNotNull);
						String(firstNameNotNull);

						if (lastNameNotNull != null)
						{
							var lastnameEscaped = lastNameNotNull.replace("&#39;", "\%27");
							var firstnameEscaped = firstNameNotNull.replace("&#39;", "\%27");							
						}

						var email = row.email;
						var task = "email";
						var share = "<div class='btn-group'><a href='#' id='" + row.ID + "' class='btn btn-default shareButton' style='' onclick=requestPdf(" + row.ID + ",'" + lastnameEscaped + "',''); data-toggle='tooltip' title='Download this participant&#39;s feedback report as a PDF'><i class='fa fa-file-pdf-o' id='pdfDownloadIcon_" + row.ID + "'></i><img src='/images/preloaders/ajax-loader.gif' id='pdfSpinner1" + row.ID + "' style='display:none; width:14px; height:14px;' /></a>";
						var share = share + "<a href='#' class='btn btn-default shareButton' id='envelope_" + row.ID + "' onclick=emailReportRequest(" + row.ID + ",'" + firstnameEscaped + "','" + lastnameEscaped + "','" + email + "'); data-toggle='tooltip' title='Email this participant's feedback report as a PDF'><i class='fa fa-envelope-o' aria-hidden='true' id='emailReportIcon_" + row.ID + "'></i><img src='/images/preloaders/ajax-loader.gif' id='pdfSpinner2" + row.ID + "' style='display:none; width:14px; height:14px;' /></a>";

						var share = share + "<a href='#' class='btn btn-default shareButton' id='envelope_" + row.ID + "' onclick=emailLoginID(" + row.ID + ",'" + firstnameEscaped + "','" + lastnameEscaped + "','" + email + "','" + lblType + "'); data-toggle='tooltip' title='Email " + firstnameEscaped + " " + lastnameEscaped + " the instructions and ID# " + row.ID + " required to login and view his/her " + lblType + " results.'><i class='fa fa-key'  aria-hidden='true' id='emailReportIcon_" + row.ID + "'></i><img src='/images/preloaders/ajax-loader.gif' id='pdfSpinner3" + row.ID + "' style='display:none; width:14px; height:14px;' /></a></div>";
						
						//prevent window from jumping to top of page when icon is clicked
						$('.glyphicon-save-file').click(function () {return false;});
						$('.glyphicon-envelope').click(function () {return false;});

						return share;

					} else {
						return " "
					}
				}
			}			
	    ],

		"columnDefs": [
			{ className: "narrowColumn row-header", "targets": [ 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19 ] },
			{ className: "nameColumn", "targets": 3 },
			{ className: "dateColumn", "targets": 4 },
			{ className: "shareColumn", "targets": 20 },
			{ className: "IdColumn", "targets": 0 },
			{ "width": "40%", "targets": 3 },
			{ "visible": false,  "targets": [ 1,2,5,19 ] },
			{ "stripe": false},
			{
				"targets": 20,
				"data": null,
				"defaultContent": ""
				//"defaultContent": "<img src='../images/Adobe_PDF_file_icon_24x24.png' id=''>"
			},
      		{
				"render": function ( data, type, row ) {
/*
						if (row.phoneNum || row.email) {
							if (row.phoneNum && row.email) {
								var contactData = row.phoneNum + "<br />" + row.email;
							} else if (row.phoneNum) {
								var contactData = row.phoneNum;
							} else {
								var contactData = row.email;
							}
							//var userInfoIcon = " <a data-toggle='tooltip' href='#toggleModal_" + row.ID + "' title='" + contactData + "'><span class='glyphicon glyphicon-user'  style='color:#999;'></span></a>";
						}
*/
					if (row.personalPrivacy == "0"){
						var userInfoLinkOpen = "<a href='../instruments/results3.asp?passLevel=results&view=true&ID=" + row.ID + "&lastName=" + row.lastName + "' data-toggle='tooltip' title='View the full feedback report for this user in a new window.' target='_blank'>";
						var userInfoLinkIconClose = " <span class='glyphicon glyphicon-new-window' style='font-size:12px;'></span></a>";
						var fullName = data + ", " + row.firstName

					} else {
						var userInfoLinkOpen = "<span class='userPrivacy'>";
						var userInfoLinkIconClose = "</span>";
						var fullName = "Participant Requested Privacy"
					}
						//var userInfoIcon = "<span class='glyphicon glyphicon-user'></span>";
						return userInfoLinkOpen + ' ' + userInfoLinkOpen + fullName + userInfoLinkIconClose;
				},
				"targets": 3
			}
		]
	
	});

	$('#table-' + lbl).on('draw.dt', function () {
	    if (numTables == currentTable) {
			$('[data-toggle="tooltip"]').tooltip();
			$('.popup-marker').clickover(
				{
					html:true,
					global_close: true,
					auto_close: 30000
				}
			);
	    }

		//prevent window from jumping to top of page when icon is clicked
		$('.glyphicon-save-file').click(function () {return false;});
		$('.glyphicon-envelope').click(function () {return false;});
	});	
}


// build table for evaluator and asp evaluator assessments
function buildTable_Eval(lbl,numTables,currentTable,lblType){
	numTables = numTables - 1;
	var gc = $('#gc').val();
	$('#table-' + lbl).DataTable( {

	drawCallback: function() {
		$('[data-toggle="tooltip"]').tooltip();
		$('.popup-marker').clickover(
			{
				html:true,
				global_close: true,
				auto_close: 30000
			}
		);
	},


		"lengthMenu": [ [10, 25, 50, -1], [10, 25, 50, "All"] ],
	        dom: 'lBfrtip',
		"bLengthChange" :true,
		"bInfo":true, 

	    "ajax": "/tools/getJsonReceivedAssessments<%=gsVersion%>.asp?gc=" + gc + "&lbl=" + lbl,

        select: false,
        buttons: [
            {
                extend: 'print',
                exportOptions: {
                    columns: [ 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17 ]
                }
            },
            {
                extend: 'csvHtml5',
                exportOptions: {
                    columns: [ 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17 ]
                }
            },

        ],	

	    "columns": [
	        //{ "data": "lblVersion" },
	        { "data": "ID",
				"render": function ( data, type, row ) {
					var preData = "<span class='overlayLink' data-id='" + data + "'' data-toggle='tooltip' title='Click on this ID number to add it to the Overlay Tool at the top of the page.' onclick=setOverlayIDv2(" + data + ");>";
					var postData = "</span>";
					return  preData + data + postData;
				}
	         },
	        { "data": "ID" },
	        { "data": "lblDate",
						"render": function ( data, type, row ) {
							return GetFormattedDate(row.lblDate);
						}
					},

	        { "data": "fpSupervisor",
						"render": function ( data, type, row ) {
							if (data == 2) { returnedValue = "&#10003" } else { returnedValue = "" }
							return  returnedValue;
						}
	    			},
	        { "data": "fpPrevSupervisor",
						"render": function ( data, type, row ) {
							if (data == 2) { returnedValue = "&#10003" } else { returnedValue = "" }
							return  returnedValue;
						}
	    			},
	        { "data": "fpPeer",
						"render": function ( data, type, row ) {
							if (data == 2) { returnedValue = "&#10003" } else { returnedValue = "" }
							return  returnedValue;
						}
	    			},
	        { "data": "fpDirectRpt",
						"render": function ( data, type, row ) {
							if (data == 2) { returnedValue = "&#10003" } else { returnedValue = "" }
							return  returnedValue;
						}
	    			},
	        { "data": "fpClient",
						"render": function ( data, type, row ) {
							if (data == 2) { returnedValue = "&#10003" } else { returnedValue = "" }
							return  returnedValue;
						}
	    			},
	        { "data": "cMean", className: "cumMean narrowColumn row-header" },
	        { "data": "style1" },
	        { "data": "style2" },
	        { "data": "style3" },
	        { "data": "style4" },
	        { "data": "style5" },
	        { "data": "style6" },
	        { "data": "style7" },
	        { "data": "style8" },
	        { "data": "style9" }			
	    ],

		"columnDefs": [
			{ className: "narrowColumn row-header", "targets": [ 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17 ] },
			{ className: "dateColumn", "targets": 1 },
			{ className: "IdColumn", "targets": 0 },
			{ "visible": false,  "targets": [ 1 ] },
			{ "stripe": false}
		]
	
	});

	$('#table-' + lbl).on('draw.dt', function () {
	    if (numTables == currentTable) {
			$('[data-toggle="tooltip"]').tooltip();
			$('.popup-marker').clickover(
				{
					html:true,
					global_close: true,
					auto_close: 30000
				}
			);
	    }
	});	
}



function setOverlayIDv2 (subID) {

	var rememberField = $( "#rememberField" ).val();
	var overlayField1 = document.getElementById('overlayRecord1');
	var overlayField2 = document.getElementById('overlayRecord2');
	if(rememberField == "1") {
			$( "#overlayRecord2" ).val(subID);
			$( "#rememberField" ).val("2");

			overlayField2.style.transition = "background 0.8s ease-in-out 0s";				
			overlayField2.style["background-color"] = "red";
			setTimeout(function(){
				overlayField2.style["background-color"] = "#fff";
			}, 1500);

		} else {
			$( "#overlayRecord1" ).val(subID);
			$( "#rememberField" ).val("1");


			overlayField1.style.transition = "background 0.8s ease-in-out 0s";				
			overlayField1.style["background-color"] = "red";
			setTimeout(function(){
				overlayField1.style["background-color"] = "#fff";
			}, 1500);
	}		
}


function randomString() {
	var chars = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXTZabcdefghiklmnopqrstuvwxyz";
	var string_length = 32;
	var randomstring = '';
	for (var i=0; i<string_length; i++) {
		var rnum = Math.floor(Math.random() * chars.length);
		randomstring += chars.substring(rnum,rnum+1);
	}
	return randomstring;
}


function generateNewSinglePdf(ID,firstName,lastName,task,email){

	$.notify({
		title: '<strong>PDF creation in progress.<br></strong>',
		message: 'Please wait, this may take up to a minute.'
	},{
		type: 'info'
	});

	Cookies.set('pdfCreationActive', '1');

	//create new token to use throughout routine as well as for pdfToken value in instruments.userinfo table
	var pdfToken = randomString();


	// pass off to pdfManager
	var ifrm = document.createElement("iframe");
	ifrm.setAttribute("src", "../tools/pdfManager<%=gsVersion%>.asp?ID=" + ID + "&lastName=" + lastName + "&pdfToken=" + pdfToken + "&routineState=0&pdfJob=single");
	ifrm.style.width = "0px";
	ifrm.style.height = "0px";
	document.body.appendChild(ifrm);
	$("#pdfSpinner1" + ID).show();
	$("#pdfDownloadIcon_" + ID).hide();
	$("#" + ID).prop("disabled", true);

	var pdfChecker = setInterval(function() {
		
		//console.log(Cookies.get('routineState' + pdfToken));

		if( Cookies.get('routineState' + pdfToken) == "100%" ) {
			$( "#pdfSpinner1" + ID ).hide();
			$("#" + ID).prop("disabled", false);
			$("#pdfDownloadIcon_" + ID).show();
    		Cookies.set('pdfCreationActive', '0');

			$("#pdfSpinner2" + ID).hide();
			$("#emailReportIcon_" + ID).show();
			$("#envelope_" + ID).prop("disabled", false);

			clearInterval(pdfChecker);
			
			if (task == "email"){
				emailReportRequest(ID,firstName,lastName,email);
			} else {
				requestPdf(ID,lastName,pdfToken);
			}

		}

	}, 5000);
}



function requestPdf(ID,lastName,token){

	if (token != '') {
		// pdfToken exists, proceed to send PDF to browser
			var pdfDlLocation = '/results/pdf/single/' + token + '/' + ID + '.pdf';
		savePDFtoBrowser(pdfDlLocation,lastName,ID);
		$.notify({
			title: '<strong>PDF creation complete.<br></strong>',
			message: 'Please check your downloads folder.'
		},{
			type: 'success'
		});
	} else {			

		if ( Cookies.get('pdfCreationActive') == "1" ){
			$.notify({
				title: '<strong>PDF creation currently in progress.<br></strong>',
				message: 'This may take up to a minute, please wait to create another one'
			},{
				type: 'danger'
			});					
		} else {

			return $.ajax({
			    url : '../tools/getJsonPdfToken.asp',
			    type : 'GET',
			    data : {
			        'ID' : ID
			    },
			    dataType:'text',
			    success : function(data) {
			    	//console.log(data);

			    	if (data == "") {
			    	// no pdfToken exists, proceed to create new pdf
			    		generateNewSinglePdf(ID,'',lastName,'');
			    	} else {
			    		if (data.substring(0,7) == "queued_") {
				    		generateNewSinglePdf(ID,'',lastName,'');
			    		} else {
				    		// pdfToken exists, proceed to send PDF to browser
		   					var pdfDlLocation = '/results/pdf/single/' + data + '/' + ID + '.pdf';
							savePDFtoBrowser(pdfDlLocation,lastName,ID);
							$.notify({
								title: '<strong>PDF Ready For Download<br></strong>',
								message: 'Please check your downloads folder.'
							},{
								type: 'success'
							});							    			
			    		}
			    	}
			    }
			});

		}
	}

}

function getPdfToken(ID){
	$.ajax({
	    url : '../tools/getJsonPdfToken.asp',
	    type : 'GET',
	    data : {
	        'ID' : ID
	    },
	    dataType:'text',
	    success : function(data) {
    		if (data.substring(0,7) == "queued_") {
    			var data = null;
    		}
	    	//console.log(data);
	    }
	});
}

function emailReportRequest(ID,firstName,lastnameEscaped,email){

	if ( Cookies.get('pdfCreationActive') == "1" ){
		$.notify({
			title: '<strong>PDF creation currently in progress.<br></strong>',
			message: 'This may take up to a minute, please wait to send another email.'
		},{
			type: 'danger'
		});
	} else {

		$("#pdfSpinner2" + ID).show();
		$("#emailReportIcon_" + ID).hide();
		Cookies.set('pdfCreationActive', '1');
		$("#envelope_" + ID).prop("disabled", true);

		$.ajax({
		    url : '../tools/getJsonPdfToken.asp',
		    type : 'GET',
		    data : {
		        'ID' : ID
		    },
		    dataType:'text',
		    success : function(data) {
	    		if (data.substring(0,7) == "queued_") {
	    			var data = null;
	    		}

	    		var pdfToken = data;
				if (pdfToken){
					$('#emailModal').modal();
					var lastName = lastnameEscaped.replace("\%27", "'");

					$( '#emailTo' ).tokenfield('setTokens', firstName + ' ' + lastName + '|' + email);
					$( "#emailTo" ).data( "pdfToken", pdfToken );
					$( "#emailTo" ).data( "lastnameEscaped", lastnameEscaped );
					$( "#emailTo" ).data( "ID", ID );

					$("#pdfSpinner2" + ID).hide();
					$("#emailReportIcon_" + ID).show();
		    		Cookies.set('pdfCreationActive', '0');
					$("#envelope_" + ID).prop("disabled", false);


				} else {
					generateNewSinglePdf(ID,firstName,lastnameEscaped,"email",email);
				}

		    }
		});
	}
}


function emailLoginID(ID,firstName,lastnameEscaped,email,lbl){
	lastName = lastnameEscaped.replace("\%27", "&#39;");
	$("#sendLoginCodesName").html(firstName + " " + lastName);
	$("#sendLoginCodesName").data('firstName', firstName);
	$("#sendLoginCodesName").data('lastName', lastName);

	$("#sendLoginCodesEmail").html(email);
	$("#sendLoginCodesEmail").data('email', email);

	$("#sendLoginCodesLBL").html(lbl);
	$("#sendLoginCodesLBL").data('lbl', lbl);

	$("#sendLoginCodesID").html(ID);
	$("#sendLoginCodesID").data('id', ID);

	$('#sendLoginIDModal').modal('show');
	
	}

function sendEmailLoginId(ID,firstName,lastName,email,lbl,urlToUse){
	
	    //var $this = $(this);
	  	$("#sendLoginCodesBtnSend").button('loading');
        $('#sendLoginCodesEmailBtnClose').hide('');				
        $('#iframeSendResultsInstructions').attr('src',urlToUse);

		var sendCodesDone = setInterval(function() {
			
			if( Cookies.get('sendCodesDone') == "good" ) {
				clearInterval(sendCodesDone);
				Cookies.set('sendCodesDone', '');
		        $('#iframeSendResultsInstructions').attr('src','');				
		    	$("#sendLoginCodesBtnSend").button('reset');
		    	$('#sendLoginIDModal').modal('hide');
				$.notify({
					title: '<strong>Login Codes Sent<br></strong>',
					message: 'The instructions & login codes to view the feedback results for <strong>' + lbl + ' #' + ID + '</strong> have been sent to <strong>' + firstName + ' ' + lastName + '</strong> at <strong>' + email + '</strong>.'
				},{
					type: 'success'
				});

			}

		}, 500);
}


$(document).ready(function(){

	$("#btnToggleResultsViewing").click(function(){
		$("[data-toggle='popover']").popover('hide');
	});


	$("#sendLoginCodesBtnSend").click(function(){
		var firstName = $("#sendLoginCodesName").data('firstName');
		var lastName = $("#sendLoginCodesName").data('lastName');
		var lastnameEscaped = lastName.replace("&#39;", "\%27");
		var email = $("#sendLoginCodesEmail").data('email');
		var lbl = $("#sendLoginCodesLBL").data('lbl');
		var id = $("#sendLoginCodesID").data('id');

	  	var urlToUse = 'group_tools7.asp?task=emailPass&';
	  	urlToUse = urlToUse + 'ID=' + id + '&';
	  	urlToUse = urlToUse + 'firstName=' + firstName + '&';
	  	urlToUse = urlToUse + 'lastName=' + lastnameEscaped + '&';
	  	urlToUse = urlToUse + 'groupCode=<%=groupCode%>&';
	  	urlToUse = urlToUse + 'email=' + email;		

		sendEmailLoginId(id,firstName,lastName,email,lbl,urlToUse);
	});



	$('#sendLoginIDModal').on('hidden.bs.modal', function (e) {
        $('#iframeSendResultsInstructions').attr('src','');				
        $('#sendLoginCodesEmailBtnClose').show('');				
	})
});



$(document).ready(function(){

	var msgCode = $("#msgCode").val();
	if (msgCode == "0") {
		//console.log(msgCode);

	    $('#iframeAutoEmails').attr('src','group_tools7.asp?task=autoEmails&gc=<%=groupCode%>');     
	    $("#emailUserSample").val("False");
	    $("#emailUserInfo").val("True");
	    $("#emailLeaderSample").val("False");
	    $("#emailLeaderInfo").val("True");
	    //console.log($("#emailLeaderInfo").val());
	    
	    $("#groupLeaderIntroEmailForm").submit();
	}


	var execPDF = $('#btnDownloadAllPdfs').data("execpdf");
	var groupPdfToken = $('#btnDownloadAllPdfs').data("grouppdftoken");
  	$("#btnDownloadAllPdfs").button('loading');
	  
	  
;
  	//console.log("execPDF: " + execPDF);
	if (execPDF == "1"){
		var getUrlParameter = function getUrlParameter(sParam) {
		    var sPageURL = decodeURIComponent(window.location.search.substring(1)),
		        sURLVariables = sPageURL.split('&'),
		        sParameterName,
		        i;

		    for (i = 0; i < sURLVariables.length; i++) {
		        sParameterName = sURLVariables[i].split('=');

		        if (sParameterName[0] === sParam) {
		            return sParameterName[1] === undefined ? true : sParameterName[1];
		        }
		    }
		};

			//$('#btnPDF').tooltip('show');
			var groupCode = getUrlParameter('gc');
			//var urlToVisit = 'pdfManager.asp?gc=' + groupCode + '&timeStamp=' + token + '&routineState=0&pdfJob=batch';
			var urlToVisit = 'pdfManager<%=gsVersion%>.asp?gc=' + groupCode + '&routineState=0&pdfJob=batch&pdfToken=' + groupPdfToken;
				  alert(urlToVisit)
			console.log("urlToVisit: " + urlToVisit);
			document.getElementById("pdfIframe").src = urlToVisit;
			var i = 0;
			do {
					Cookies.set('routineState' + groupPdfToken, 0)
					var pdfChecker = setInterval(function() {

					switch(Cookies.get('routineState' + groupPdfToken)) {
					    case "100%":
							clearInterval(pdfChecker);
							$( ".pdfSpinner" ).hide();
							//$( '#btnPDF' ).prop("disabled", false);
							$("#btnDownloadAllPdfs").button('reset');
							$( ".delayLoad" ).show();
							$( "#progressBtnText" ).hide();

							$("#btnDownloadAllPdfs").click(function(){
								var pdfGroupZipFile = Cookies.get('timeStampPdfGroupZip' + groupPdfToken);
								var varURL = "../results/zip/<%=groupcode%>/" + groupPdfToken + "/" + pdfGroupZipFile + ".zip";
								savePdfZipToBrowser(varURL);
							});

							
							break;

					    default:
					    	var routineState = (Cookies.get('routineState' + groupPdfToken));
					    	var totalPdfs = (Cookies.get('totalPdfs' + groupPdfToken));
					    	var totalPdfs = Number(totalPdfs);
					    	var totalPdfs = totalPdfs + 1;
					    	var percentLoaded = (routineState / totalPdfs) * 100;
					    	//console.log("-------------");
					    	//console.log("routineState: " + routineState);
					    	//console.log("totalPdfs: " + totalPdfs);
					    	//console.log("percentLoaded: " + percentLoaded);
					    	//var percentLoaded = percentLoaded.toPrecision(2);
					    	var percentLoaded = Math.round(percentLoaded);
					    	
					    	//console.log("routineState: " + routineState);
					    	//console.log("totalPdfs: " + totalPdfs);
							$( "#progressBtnText" ).show();
							$( ".delayLoad" ).hide();


							if ( percentLoaded >= 99.0 ){
								$("#progressBtnText").text("99%");
							} else {
								if (percentLoaded < 1) {
									$("#progressBtnText").text("1%");
								} else {
									$("#progressBtnText").text(" " + percentLoaded + "%");								
								}
							}
					}

					}, 500);
					i = 10;
				}
			while (i <= 0);
	}

	else{
		
		$("#btnDownloadAllPdfs").button('reset');

		$("#btnDownloadAllPdfs").click(function(){
			var varURL = "../results/zip/<%=groupcode%>/" + groupPdfToken + "/<%=pdfGroupZipFile%>";
			savePdfZipToBrowser(varURL);
		});					
	}

});

function savePdfZipToBrowser(varURL){
	$.ajax({
		url: varURL,
		type: "GET",
		dataType: 'binary',
		success: function(result) {
		var url = (window.URL ? URL : webkitURL).createObjectURL(result);
		var $a = $('<a />', {
	  	'href': url,
	  	'download': 'group <%=groupCode%> Feedback Reports.zip',
	  	'text': "click"
		}).hide().appendTo("body")[0].click();
		setTimeout(function() {
		  (window.URL ? URL : webkitURL).revokeObjectURL(url);
		}, 10000);
	}
    });
}

</script>

<script type="text/javascript">
    $(function () {
    	var today = new Date();
		$('#dp').datepicker({
			format: 'm/d/yyyy',
			startDate: today,
			maxViewMode: 2,			
			todayHighlight: true
		})

	.on('changeDate', function(ev){
		ajaxLoader('dateEndLoader','show');

		$('#calendarIcon').removeClass('glyphicon-calendar');
		$('#calendarIcon').html("<%=ajaxLoader%>");

		$('#dp').datepicker('hide');
		var newEndDate = $('#dateEnd').val();
		var newEndDateFormatted = newEndDate.replace(/\//g, "-");
		var gc = $('#groupCode').val();
		
		$.get( '/tools/updateRcGroupLog<%=gsVersion%>.asp?task=updateEndDate&gc=' + gc + '&dateEnd=' + newEndDateFormatted, function( html ){

			$.notify({
				title: '<strong>Group Settings Updated<br></strong>',
				message: 'The <strong>close date</strong> for your group has been changed to <strong>' + newEndDate + '</strong>.'
			},{
				type: 'success'
			});
			//ajaxLoader('dateEndLoader','hide');
			
			// we are setting timeout otherwise loading icon toggles too quick and could confuse user
			setTimeout(function() { 
				$('#calendarIcon').addClass('glyphicon-calendar');
				$('#calendarIcon').html("");
			}, 1000);

		});
	  });				
	});
        
</script>
<iframe id="pdfIframe" style="display: none;" width="800" height="600" src=""></iframe>

<div class="modal fade" tabindex="-1" role="dialog" id="sendLoginIDModal">
  <div class="modal-dialog" role="document">
    <div class="modal-content">
      <div class="modal-header">
        <button type="button" class="close" data-dismiss="modal" aria-label="Close"><span aria-hidden="true">&times;</span></button>
        <h4 class="modal-title">Results Viewing -- Send Login ID & Instructions</h4>
      </div>
      <div class="modal-body">
        <p class="lead">Are you sure you want to email the login ID and instructions for <span class="bg-info"><span id="sendLoginCodesLBL" data-lbl=""></span> Results, ID# <span id="sendLoginCodesID" data-id=""></span></span>, to the following individual?</p>
        <address>
        <p class="text-center"><span class="lead"><strong>
        <span id="sendLoginCodesName" data-firstName=""  data-lastName=""></span>
        </strong></span><br />
        <small><span id="sendLoginCodesEmail" data-email=""></span></small></p>
        </address>

        <iframe scrolling="yes" src="" name="iframeSendResultsInstructions" id="iframeSendResultsInstructions" style="width:100%; height:340px !important; overflow: scroll !important; border:0px; display: none;" ></iframe>       

      </div>
      <div class="modal-footer">
        <button type="button" class="btn btn-default" id="sendLoginCodesEmailBtnClose" data-dismiss="modal">Cancel</button>
        <button type="button" class="btn btn-primary" id="sendLoginCodesBtnSend" data-loading-text="<i class='fa fa-circle-o-notch fa-spin'></i> Sending Email">Send Instructions</button>
      </div>
    </div><!-- /.modal-content -->
  </div><!-- /.modal-dialog -->
</div><!-- /.modal -->

<!-- be sure to change these two values when updating gsVersion -->
<!--#include virtual='/ssi/emailModal5.asp'-->
<!--#include file ='closeGroupModal5.asp'-->

<%

%>
<!--#include virtual='/ssi/responsive/footer.asp'-->
<a id="back-to-top" href="#" class="btn btn-default btn-lg back-to-top" role="button"><span class="glyphicon glyphicon-chevron-up"></span></a> 

</div> <!-- Container -->
</body>
</html>
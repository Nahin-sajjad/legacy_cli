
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


'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com
'	Component ver 1.1 5/4/2006

	Response.Buffer = true
'	required to display foreign language characters in Unicode format
	CodePage = 65001
	Response.CharSet = "utf-8"

'	This page is created as an A-variable which allows these functions:
'	1)	Page create through the autoCreate server scheduled task:
'		(page data assembled and emailed automatically)
'	2)	Page viewed by administrator:
'		(page data assembled and displayed with search and email options)
'	3)	Page emailed by administrator:
'		(page data assembled, extra text added, emailed and then display page with status message and search and email options)

'	Set this page as a scheduled task to run sunday mornings at 1:00 am

	task = Request.QueryString("task")
	if Request.Form("task") <> "" then task = Request.Form("task")
	
	dim hlogID, haloEffect, haloOnOff, haloSubOnOff, groupCode
	groupCode = Request.QueryString("gc")
	SQL = "SELECT infoinfo.logID, infoinfo.haloEffect FROM log.info INNER JOIN log.infoinfo ON info.logID = infoinfo.logID WHERE groupCode='" & groupCode & "'"
	rsDB.Open SQL,logConn,0,1
	if not rsDB.BOF and not rsDB.EOF then
		hlogID = rsDB("logID")
		haloEffect = rsDB("haloEffect")
		if isnull(haloEffect) or haloEffect="" then haloEffect="n"
	end if
	rsDB.Close
	
	autoCreate = false ' use true for testing
	select case task
		case "auto"
			autoCreate = true
			
		case "closeGroup" ' current report requested
			autoCreate = true
			
		case "current" ' current report requested
			autoCreate = true
		'	check for email address
			
		case else ' verify admin logged in
			if not session("passAccess") then
				if not session("memberAccess") and not session("passAccess") then response.Redirect("../" & application("cartFolder") & "/account_login.asp?task=logout")
				if session("memberAccess") and session("accountType") <> 2 then response.Redirect("../" & application("cartFolder") & "/account_login.asp?task=logout")
			end if
	end select

'	function in this page:
'	showOnePlace()
'	createBlock()

'	groupCode = Request.QueryString("gc")
	if groupCode = "" or not isNumeric(groupCode) then Response.Redirect("../" & application("cartFolder") & "/account.asp?msgCode=6&searchText=" & groupCode)
	
	session("menuGroupCode") = groupCode ' for admin nav menu
	if not autoCreate and session("passAccess") then onLoadMenu = "parent.nav.document.menuGroupCode.searchText.value='" & groupCode & "';"

'	if not session("passAccess") and not session("memberAccess")then Response.Redirect("../" & application("cartFolder") & "/account_login.asp?task=logout")
'	if not session("passAccess") and (not session("memberAccess") or session("accountType") <> 2 )then Response.Redirect("account_login.asp?task=logout")

%>

	<!--#include virtual='/ssi/functions_formatting.asp'-->

	<!--#include virtual='/ssi/functions_record_display.asp'-->

	<!--#include virtual='/ssi/display_style_scores.asp'-->

	<!--#include virtual='/ssi/functions_extras.asp'-->
	
	<!--#include virtual='/ssi/asi_record_display.asp'-->
    
   	<!--#include virtual="/includes/stylesheet.asp" -->

	
<%
'	+++++	Define page vars
	frameName = "reports_group_summary2"
	tableWidth = 670
	colSpan = 7
	sdColSpan = 19
	col3Label = "Date<br>Collected"
'	subTableWidth = 
	
	emailTableWidth = tableWidth
	emailColSpan = colSpan
	
	pageSingle = "group"
	pageMultiple = "groups"
	
	personalPrivacyColor = "#666633"
	
	pageTitle = "Group " & groupCode & " Summary"
	basePageTitle = "<a href='../admin/reports.asp' class='linkHeading'>Reports:</a>&nbsp;"
	if not session("passAccess") then basePageTitle = ""

	epochTimeStamp = date2epoch(Now())
	response.cookies("epochTimeStamp") = epochTimeStamp
	
'	Test for group leader access permission
'	if not session("adminAccess") and cStr(groupCode) <> cStr(session("groupCode")) then Response.Redirect("menu_group_leader.asp?msgCode=1")

'	+++++	Common html blocks
	iconCheck = "<img src='" & getServerImageUrl() & "images/system/icon_check.gif'>"
	iconEx = "<img src='" & getServerImageUrl() & "images/system/icon_ex.gif'>"
	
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
	SQL = "SELECT info.*, infoinfo.*, assetInfo.* FROM (log.info INNER JOIN log.infoinfo ON info.logID = infoinfo.logID) LEFT JOIN log.assetInfo ON info.logID=assetInfo.logID WHERE groupCode='" & groupCode & "'"
	
	rsDB.Open SQL,logConn,1,1
	if not rsDB.BOF and not rsDB.EOF then
		logID = rsDB("ID")
		groupName = rsDB("groupName")
		activeRecord = CBool(rsDB("activeRecord")) ' This record will be used by all admin area features

		dateCollected = rsDB("dateCollected")
		if not isDate(dateCollected) then dateCollected = "N/A"
		if isNull(dateCollected) then dateCollected = "N/A"
			
		dateClosed = rsDB("dateClosed") ' 6/8/7
		dateClosedText = dateClosed
		if not isDate(dateClosed) then dateClosedText = "N/A"
		if isNull(dateClosed) then dateClosedText = "N/A"
		dateEnd = rsDB("dateEnd")
		if dateClosedText = "N/A" and activeRecord then dateClosedText = "<font color='#009900'>Group open</font>, closing:" & rsDB("dateEnd")
			
'		dateAdded = rsDB("dateAdded")
'		if not isDate(dateAdded) then dateAdded = "N/A"
'		if isNull(dateAdded) then dateAdded = "N/A"
		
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
		if resultsAccess then resultsAccessHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> view their Inventory results online"
		
'		userPrivacy = rsDB("userPrivacy") ' Participant personal data kept private from Certified Practitioners
		
		asiCount = rsDB("asiCount")
		asiCountM = rsDB("asiCountM")
		asiCountF = rsDB("asiCountF")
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

		eval360Percent = assessmentPercent(evaluatorCount,asi360Users)
		evalAsp360Percent = assessmentPercent(aspEvalCount,aspAsi360Users)
		
		animateStyle = "animation-name: progressbar;        animation-duration: 1s;        animation-timing-function:ease;        animation-delay: 0s;        animation-iteration-count: 1;        animation-direction: normal;        animation-play-state: running;   /* Safari and Chrome: */        -webkit-animation-name: progressbar;        -webkit-animation-duration: 1s;        -webkit-animation-timing-function: ease;        -webkit-animation-delay: 0s;        -webkit-animation-iteration-count: 1;        -webkit-animation-direction: normal;        -webkit-animation-play-state: running;"
		
		asiProgressHtml = "style='width:"&asiPercent&"%;clear:both;float:left;"&animateStyle&"' id='inventory_desc_asi_reverse'"
		aspAsiProgressHtml = "style='width:"&aspasiPercent&"%;clear:both;float:left;"&animateStyle&"' id='inventory_desc_a-asi_reverse'"
		oasiProgressHtml = "style='width:"&oasiPercent&"%;clear:both;float:left;"&animateStyle&"' id='inventory_desc_oasi_reverse'"
		aspOasiProgressHtml = "style='width:"&aspoasiPercent&"%;clear:both;float:left;"&animateStyle&"' id='inventory_desc_a-oasi_reverse'"
		assetProgressHtml = "style='width:"&assetPercent&"%;clear:both;float:left;"&animateStyle&"' id='inventory_desc_asset_reverse'"
		assetTaskProgressHtml = "style='width:"&assetTaskPercent&"%;clear:both;float:left;"&animateStyle&"' id='inventory_desc_asset_reverse'"
		assetPosProgressHtml = "style='width:"&assetPosPercent&"%;clear:both;float:left;"&animateStyle&"' id='inventory_desc_asset_reverse'"
		eval360ProgressHtml = "style='width:"&eval360Percent&"%;2px;clear:both;float:left;"&animateStyle&"' id='inventory_desc_360_reverse'"
		evalAsp360ProgressHtml = "style='width:"&evalAsp360Percent&"%;clear:both;float:left;"&animateStyle&"' id='inventory_desc_A-360_reverse'"

		groupTypeID = rsDB("groupTypeID")
		if groupTypeID <> 2 then
			if asi360Users > 0 then groupTypeID = 2 'activeRecord false or true
		end if
		if groupTypeID <> 2 then
			if aspAsi360Users > 0 then groupTypeID = 2 'activeRecord false or true
		end if

'	*** redirect specific group leaders to new group summary page ***

	'if session("newRC") = 1 then
	Response.Redirect("reports_group_summary4.asp?gc=" & Request.QueryString("gc"))
	'end if



'	*** end redirect group leaders***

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
	end if
	rsDB.Close
	
	'response.write "<br>bhoo=" & Request.Form("btnHaloOnOff") & ", he=" & haloEffect & ", au=" & asiUsers & ", oau=" & oasiUsers & ", gt=" & groupTypeID
'	if (Request.Form("btnHaloOnOff")="Turn On" or Request.Form("btnHaloOnOff")="Turn Off") and asiUsers >0 and oasiUsers >0 and groupTypeID <> 2 then 
'		if haloEffect="y" then
'			rsDB.Open "UPDATE infoInfo SET haloEffect='n' WHERE logID=" & hlogID, logConn, 0, 1
'			haloOnOff="off": haloSubOnOff=" On": haloEffect="n"
'		elseif haloEffect="n" then
'			rsDB.Open "UPDATE infoInfo SET haloEffect='y' WHERE logID=" & hlogID, logConn, 0, 1
'			haloOnOff="on": haloSubOnOff=" Off": haloEffect="y"
'		end if
'	else
'		if haloEffect="y" then
'			haloOnOff="on": haloSubOnOff=" Off"
'		elseif haloEffect="n" then
'			haloOnOff="off": haloSubOnOff=" On"
'		end if
'	end if
	
'	+++++	Assemble group log info html
		if isDate(dateClosedText) then groupInfo = "<tr><td style='background-color:#bbbbbb;padding:3px;' colspan='" & colSpan & "'>This group was opened on " &dateCollected&" and <strong>CLOSED</strong> on "&dateClosedText&"</td></tr>"

'		dateDeleted = rsDB("dateDeleted")
'		if not activeRecord then groupStatusText = "<tr><td style='background-color:#900; padding:3px; font-weight:normal; color:#eeeeee;' colspan='" & emailColSpan & "''>This group was opened on " &dateCollected&" and <strong>DEACTIVATED</strong> on "&dateDeleted&".</td></tr>"

		if activeRecord then groupInfo = "<tr><td style='background-color:#009900;color:#ffffff;padding:3px;font-weight:normal;' colspan='" & colSpan & "'>This group is currently <strong>OPEN</strong> (opened " &dateCollected&") and is set to close on  "& dateEnd&"</td></tr>"

	groupInfo = groupInfo & "<tr><td colspan='" & colSpan & "'>" & chr(10)
'	if groupTypeID = 2 then
		if asi360Users > 0 then
			groupInfo = groupInfo & "<font color='#" & application("graphColor360") & "'><b>Group " & groupCode & " is a 360&deg; feedback group</font></b><br>"
		end if
		if aspAsi360Users > 0 then
			groupInfo = groupInfo & "<font color='#" & application("graphColor360") & "'><b>Group " & groupCode & " is an A-360&deg; feedback group</font></b><br>"
		end if
'	end if
	





	
'	groupInfo = groupInfo & "<div style='display:table; width:100%;'><div style='float:left; margin-bottom:0px;'><b>Group Name:</b> " & groupName & "</div>"
'	groupInfo = groupInfo & "<div style='float:left; margin-bottom:8px; clear:left;'><b>Group Leader:</b> " & leaderName & "</div>"
'	if leaderEmail <> "" then groupInfo = groupInfo & "<div style='float:left; clear:none;'>, " & leaderEmail& "</div>"
'	if leaderPhone <> "" then groupInfo = groupInfo & "<div style='float:left; clear:none;'>, " & leaderPhone& "</div>"
	groupInfo = groupInfo & "</div><div style='clear:both; width:100%; height:1px;'></div>"
'	if asiUsers > 0 or oasiUsers > 0 or assetUsers > 0 or assetTaskUsers > 0 or assetPosUsers > 0 or aspAsiUsers > 0 or aspOasiUsers > 0 then		
'		groupInfo = groupInfo & "<b>Expected participants:</b> " & formatS(asiUsers,"ASI","ASI's")
'		groupInfo = groupInfo & ", " & formatS(oasiUsers,"OASI","OASI's")
'		groupInfo = groupInfo & ", " & formatS(aspAsiUsers,"A-ASI","A-ASI's")
'		groupInfo = groupInfo & ", " & formatS(aspOasiUsers,"A-OASI","A-OASI's")
'		if assetUsers > 0 then
'			groupInfo = groupInfo & ", " & formatS(assetUsers,"ASSET","ASSET's")
'		end if
'		spcs="&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
'		spcs=spcs & "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
'		groupInfo = groupInfo & "<br />" & spcs & " " & formatS(assetTaskUsers,"Asset-T","Asset-T's")
'		groupInfo = groupInfo & ", " & formatS(assetPosUsers,"Asset-P","Asset-P's")
'		if asi360Users > 0 or aspAsi360Users > 0 then
'			groupInfo = groupInfo & ", " & formatS(asi360Users,"360","360's") & ", " & formatS(aspAsi360Users,"A-360","A-360's")
'		end if
'		groupInfo = groupInfo & ", " & formatS(assetUsers,"ASSET","ASSET's")
'		if asi360Users > 0 or aspAsi360Users > 0 then
'			spcs="&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
'			spcs=spcs & "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
'			groupInfo = groupInfo & "<br />" & spcs & " " & formatS(asi360Users,"360","360's") & ", " & formatS(aspAsi360Users,"A-360","A-360's")
'		end if
		'groupInfo = groupInfo & ", Total: " & formatS(asiUsers+oasiUsers+assetUsers,"Inventory","Inventories")
'	end if
'	groupInfo = groupInfo & "<br><b>Actual participants:</b> " & formatS(asiCount,"ASI","ASI's") & " (" & asiCountM & "M|" & asiCountF & "F|" & asiCountU & "U)"
'	groupInfo = groupInfo & ", " & formatS(oasiCount,"OASI","OASI's")
'	groupInfo = groupInfo & ", " & formatS(aspAsiCount,"A-ASI","A-ASI's") & " (" & aspAsiCountM & "M|" & aspAsiCountF & "F|" & aspAsiCountU & "U)"
'	groupInfo = groupInfo & ", " & formatS(aspOasiCount,"A-OASI","A-OASI's")
'	if assetCount > 0 then
'		groupInfo = groupInfo & ", " & formatS(assetCount,"ASSET","ASSET's")
'	end if
'	spcs="&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
'	spcs=spcs & "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
'	groupInfo = groupInfo & "<br />" & spcs & " " & formatS(assetTaskCount,"Asset-T","Asset-T's")
'	groupInfo = groupInfo & ", " & formatS(assetPosCount,"Asset-P","Asset-P's")
'	if asi360Users > 0 or aspAsi360Users > 0 then
'		groupInfo = groupInfo & ", " & formatS(asi360Count,"360","360's") & " (" & asi360CountM & "M|" & asi360CountF & "F|" & asi360CountU & "U)"
'		groupInfo = groupInfo & ", " & formatS(aspAsi360Count,"A-360","A-360's") & " (" & aspAsi360CountM & "M|" & aspAsi360CountF & "F|" & aspAsi360CountU & "U)"
'	end if

'	if groupTypeID = 2 then
'		if asi360Users > 0 then
'			SQL = "select dateAdded, dateUpdated, invEmail, section1OK, section2OK, unemployed from userinvtmp where groupcode=" & groupCode & " and lblversion='13R'"
'			rsDBFocal.Open SQL,instConn,0,1
'			if not rsDBFocal.BOF and not rsDBFocal.EOF then
'				dateAdded = rsDBFocal("dateAdded")
'				dateUpdated = rsDBFocal("dateUpdated")
'				invEmail = rsDBFocal("invEmail")
'				unemployed = rsDBFocal("unemployed")
'				section1OK = rsDBFocal("section1OK")
'				section2OK = rsDBFocal("section2OK")
'				if isNull(unemployed) and not section2OK then
'					focalMsg = "Focal person started taking the assessment on <b>" & dateAdded & "</b> with email <b>" & invEmail & "</b>"
'				else
'					focalMsg = "Focal person completed the assessment on <b>" & dateUpdated & "</b> with email <b>" & invEmail & "</b>"
'				end if
'			else
'				focalMsg = "Focal person has not started the assessment"
'			end if
'			rsDBFocal.close
'
'			groupInfo = groupInfo & "<br><b>Focal Person username / password:</b> " & fpUserName & " / " & fpPassword
'			groupInfo = groupInfo & "<br><b>Evaluator's username / password:</b> " & userName & " / " & password
'			groupInfo = groupInfo & "<font color='#" & application("graphColor360") & "'>"
'			groupInfo = groupInfo & "<br>" & focalMsg
'			groupInfo = groupInfo & "</font>"
'		end if
'		if aspAsi360Users > 0 then
'			SQL = "select dateAdded, dateUpdated, invEmail, section1OK, section2OK, unemployed from userinvtmp where groupcode=" & groupCode & " and lblversion='13AR'"
'			rsDBFocal.Open SQL,instConn,0,1
'			if not rsDBFocal.BOF and not rsDBFocal.EOF then
'				dateAdded = rsDBFocal("dateAdded")
'				dateUpdated = rsDBFocal("dateUpdated")
'				invEmail = rsDBFocal("invEmail")
'				unemployed = rsDBFocal("unemployed")
'				section1OK = rsDBFocal("section1OK")
'				section2OK = rsDBFocal("section2OK")
'				if isNull(unemployed) and not section2OK then
'					focalMsg = "Focal person started taking the assessment on <b>" & dateAdded & "</b> with email <b>" & invEmail & "</b>"
'				else
'					focalMsg = "Focal person completed the assessment on <b>" & dateUpdated & "</b> with email <b>" & invEmail & "</b>"
'				end if
'			else
'				focalMsg = "Focal person has not started the assessment"
'			end if
'			rsDBFocal.close
'
'			if asi360Users > 0 then groupInfo = groupInfo & "<br>&nbsp;"
'			groupInfo = groupInfo & "<br><b>A-Focal Person username / password:</b> " & asiAsp360fpUserName & " / " & asiAsp360fpPassword
'			groupInfo = groupInfo & "<br><b>A-Evaluator's username / password:</b> " & asiAsp360userName & " / " & asiAsp360password
'			groupInfo = groupInfo & "<font color='#" & application("graphColor360") & "'>"
'			groupInfo = groupInfo & "<br>" & focalMsg
'			groupInfo = groupInfo & "</font>"
'		end if
'	else
	groupInfo = groupInfo & "<table class='tableStyle3 tableStyle3m' style='text-align:left; width:100%;' cellspacing='0'><tr><th style='width:70px;'></th><th align='left' style='padding-left:0px !important;padding-right:0px !important;'>Group Username</th><th align='left'>Access Code</th><th align='left'># Received</th><th align='center'>Exp'd</th><th align='center'>Access</th></tr>"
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
			if(IsEven(rowOddEven) = True)then
				rowAlternateBg = ""
				else
'					rowAlternateBg = "style='background-color:#efefef !important;'"
			end if
		end function

if groupTypeID <> 2 then
		if asiUsers > 0 then
			
			call setAlternateBg
			groupInfo = groupInfo & "<tr " & rowAlternateBg & "><td><b>ASI</b></td><td>" & userName & "</td><td>" & password & "</td><td width='150px' style='background-color:#ffffff;'><div  "& asiProgressHtml &"><div class='progressContainer'>" & asiCount & " <font color='#666666'>(" & asiCountM & "M | " & asiCountF & "F | " & asiCountU & "U)</font></div></div></td><td align='center'>" & asiUsers & "</td><td align='center'>" & activeAsiHtml & "</td></tr>"
			rowOddEven = rowOddEven +1
		end if
end if
		if oasiUsers > 0 then
			call setAlternateBg
			groupInfo = groupInfo & "<tr " & rowAlternateBg & "><td><b>OASI</b></td><td>" & userName & "</td><td>" & password & "</td><td width='150px' style='background-color:#ffffff;'><div  "& oasiProgressHtml &"><div class='progressContainer'>" & oasiCount & " <font color='#666666'>(" & oasiCountM & "M | " & oasiCountF & "F | " & oasiCountU & "U)</font></div></div></td><td align='center'>" & oasiUsers & "</td><td align='center'>" & activeOasiHtml & "</td></tr>"
		rowOddEven = rowOddEven +1
		end if

if groupTypeID <> 2 then
		if aspAsiUsers > 0  then
			call setAlternateBg
			groupInfo = groupInfo & "<tr " & rowAlternateBg & "><td><b>A-ASI</b></td><td>" & aspasiuserName & "</td><td>" & aspasipassword & "</td><td width='150px' style='background-color:#ffffff;'><div  "& aspAsiProgressHtml &"><div class='progressContainer'>" & aspAsiCount & " <font color='#666666'>(" & aspAsiCountM & "M | " & aspAsiCountF & "F | " & aspAsiCountU & "U)</font></div></div></td><td align='center'>" & aspAsiUsers & "</td><td align='center'>" & activeaspAsiHtml & "</td></tr>"
		rowOddEven = rowOddEven +1
		end if
end if

		if aspOasiUsers > 0 then
			call setAlternateBg
			groupInfo = groupInfo & "<tr " & rowAlternateBg & "><td><b>A-OASI</b></td><td>" & aspasiuserName & "</td><td>" & aspasipassword & "</td><td width='150px' style='background-color:#ffffff;'><div  "& aspOasiProgressHtml &"><div class='progressContainer'>" & aspOasiCount & " <font color='#666666'>(" & aspOasiCountM & "M | " & aspOasiCountF & "F | " & aspOasiCountU & "U)</font></div></div></td><td align='center'>" & aspOasiUsers & "</td><td align='center'>" & activeaspOasiHtml & "</td></tr>"
		rowOddEven = rowOddEven +1
		end if
		if activeAsset then
			call setAlternateBg
			groupInfo = groupInfo & "<tr " & rowAlternateBg & "><td><b>Asset</b></td><td>" & username & "</td><td>" & password & "</td><td width='150px' style='background-color:#ffffff;'><div  "& assetProgressHtml &"><div class='progressContainer'>" & assetCount & "</div></div></td><td align='center'>" & assetUsers & "</td><td align='center'>" & activeAssetHtml & "</td></tr>"
		rowOddEven = rowOddEven +1
		end if
		
		if assetTaskUsers > 0 then
			call setAlternateBg
			groupInfo = groupInfo & "<tr " & rowAlternateBg & "><td><b>Asset-T</b></td><td>" & assetTaskUsername & "</td><td>" & assetTaskPassword & "</td><td width='150px' style='background-color:#ffffff;'><div  "& assetTaskProgressHtml &"><div class='progressContainer'>" & assetTaskCount & "</div></div></td><td align='center'>" & assetTaskUsers & "</td><td align='center'>" & activeTaskAssetHtml & "</td></tr>"
		rowOddEven = rowOddEven +1
		end if
		
		if assetPosUsers > 0 then
			call setAlternateBg
			groupInfo = groupInfo & "<tr " & rowAlternateBg & "><td><b>Asset-P</b></td><td>" & assetPosUsername & "</td><td>" & assetPosPassword & "</td><td width='150px' style='background-color:#ffffff;'><div  "& assetPosProgressHtml &"><div class='progressContainer'>" & assetPosCount & "</div></div></td><td align='center'>" & assetPosUsers & "</td><td align='center'>" & activePosAssetHtml & "</td></tr>"
		rowOddEven = rowOddEven +1
		end if
'	end if	
'	end if	
	groupInfo = groupInfo & "<br>&nbsp;"
'	if emailReport then groupInfo = groupInfo & "<br>Username and password: " & userName & " / " & password
'	if emailReport then groupInfo = groupInfo & "<br><b>Notes:</b> " & notes 

	if extraLogInfo <> "" then groupInfo = groupInfo & "<br>" & extraLogInfo
'	if activeAsiHtml <> "" then groupInfo = groupInfo & "<br>" & activeAsiHtml
'	if activeOasiHtml <> "" then groupInfo = groupInfo & "<br>" & activeOasiHtml
'	if activeAspAsiHtml <> "" then groupInfo = groupInfo & "<br>" & activeAspAsiHtml
'	if activeAspOasiHtml <> "" then groupInfo = groupInfo & "<br>" & activeAspOasiHtml
'	if activeAssetHtml <> "" then groupInfo = groupInfo & "<br>" & activeAssetHtml
'	if activeTaskAssetHtml <> "" then groupInfo = groupInfo & "<br>" & activeTaskAssetHtml
'	if activePosAssetHtml <> "" then groupInfo = groupInfo & "<br>" & activePosAssetHtml
'	if active360Html <> "" then groupInfo = groupInfo & "<br>" & active360Html
'	if activeAsp360Html <> "" then groupInfo = groupInfo & "<br>" & activeAsp360Html
	
	if resultsAccessHtml <> "" then groupInfo = groupInfo & "<br>" & resultsAccessHtml
	
	'response.write "<br>hoo=" & haloOnOff & ", he=" & haloEffect & ", au=" & asiUsers & ", oau=" & oasiUsers
'	if (haloOnOff="on" or haloOnOff="off") and (haloEffect="y" or haloEffect="n") and (asiUsers > 0 and oasiUsers > 0) and groupTypeID <> 2 then
'		groupInfo = groupInfo & "<form method='post' action='" & frameName & ".asp?gc=" & groupCode & "' name='haloForm' id='haloForm'>" & chr(10)
'		groupInfo = groupInfo & "<br>Halo Effect Lockout is turned " & haloOnOff & "&nbsp;&nbsp;-&nbsp;&nbsp;<input type='submit' name='btnHaloOnOff' value='Turn" & haloSubOnOff & "'>" & chr(10)
'		groupInfo = groupInfo & "</form>"
'	end if
	groupInfo = groupInfo & "</td></tr>" & chr(10)

'	+++++	End same code on tools/reports_group_summary.asp and admin/groups_display.asp
'	+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

'	Email report form fields
	formSubmitted = checkNull(Request.Form("formSubmitted"),"t/f") ' functions_formatting
	defaultSingleEmailSubject = "CLI Group " & groupCode & " Activity Status"' & application("domainName")
	singleEmailSubject = defaultSingleEmailSubject
	singleEmail = leaderEmail
	sortBy = "dateAdded"
	if formSubmitted then ' get form fields
		singleEmail = checkNull(Request.Form("singleEmail"),"memo")
		singleEmailSubject = checkNull(Request.Form("singleEmailSubject"),"memo")
		singleEmailBody = checkNull(Request.Form("singleEmailBody"),"memo")
		if isNull(singleEmailSubject) or singleEmailSubject = "" then singleEmailSubject = defaultSingleEmailSubject
		
		emailReport = checkNull(Request.Form("emailReport"),"t/f") ' functions_formatting
		sortBy = Request.Form("sortBy")
		
	end if ' emailReport
	
	select case sortBy
		case "lastName"
			orderBy = " ORDER BY lastName ASC"
		
		case else ' "dateAdded"
			orderBy = " ORDER BY dateAdded DESC"
	end select
	
'	Response.Write("<br>session(memberID) = " & session("memberID") )


'	+++++	Create report options form html for admin page
	reportFormOpenHtml2 =					  "<form method='post' action='" & frameName & ".asp?gc=" & groupCode & "' name='reportForm2' id='reportForm2'>" & chr(10)
	reportFormOpenHtml2 = reportFormOpenHtml2 & "<input type='hidden' name='formSubmitted' value='true'>" & chr(10)
	reportFormOpenHtml2 = reportFormOpenHtml2 & "<input type='hidden' name='emailReport' value='false'>" & chr(10)
		
	reportFormCloseHtml2 = "</form>" & chr(10)




'	+++++	Create email report to an address form html for admin page
	formOptionsHtml =					"<tr>" & chr(10)
	formOptionsHtml = formOptionsHtml & "  <td colspan='" & colSpan & "' style='border:1px solid #ddd; padding:8px;'>"	
'	formOptionsHtml = formOptionsHtml & "<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;Sort results by:<a href='javascript:document.reportForm.submit();' class='submit'>Sort Results</a>."
	
	formOptionsHtml = formOptionsHtml & "<b style='float:left; margin-right:4px; margin-top:7px;'>Sort records by: </b> " & chr(10)

	formOptionsHtml = formOptionsHtml & "<select name='sortBy' style='float:left; margin-right:4px;padding:6px;'> "
	formOptionsHtml = formOptionsHtml & "<option value='dateAdded'"
	if sortBy = "dateAdded" then formOptionsHtml = formOptionsHtml & " selected='selected'"
	formOptionsHtml = formOptionsHtml & ">Date Record Was Submitted by User</option>"
	
	formOptionsHtml = formOptionsHtml & "<option value='lastName'"
	if sortBy = "lastName" then formOptionsHtml = formOptionsHtml & " selected='selected'"
	formOptionsHtml = formOptionsHtml & ">Last Name</option>"
	formOptionsHtml = formOptionsHtml & "</select>"
	
	formOptionsHtml = formOptionsHtml & "<a href='javascript:document.reportForm2.submit();' class='submit' style='clear:none;float:left;'>Sort Results</a><br>"
	formOptionsHtml = formOptionsHtml & "</td></tr>" & chr(10)
'	formOptionsHtml = formOptionsHtml & getBlockCrLfHtml(colSpan)
	
	pageIconHtml = "<img src='" & getServerImageUrl() & "images/system/icon_system_reports_group.gif' alt='Group Summary Report' width='18' height='18' border='0'>"
'	pageIconHtml = "<img src='" & getServerImageUrl() & "images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">
<link rel="stylesheet" href="../resource_center2.css" type="text/css">

<script language="JavaScript">

	function setOverlayID (subID,fieldNum) {
		if ( fieldNum == 1 ) { var color = "#0F0" } else { var color = "#F00" };
		var overlayField = parent.parent.topborder2.document.getElementById('overlayRecord'+fieldNum);
		var overlayButton = document.getElementById("overlayButton"+fieldNum+"_"+subID);
		var existingID = document.getElementById('overlayButton'+fieldNum+'_'+parent.parent.topborder2.document.getElementById('overlayRecord'+fieldNum).value);
		var overlayMarker = parent.parent.topborder2.document.getElementById("overlayMarker"+fieldNum);
		
		if ( overlayField.value == subID ){
			overlayField.value = "";
			overlayButton.style.transition = "background 0.2s linear 0s";
			overlayButton.style["background-color"] = "#fff";
			overlayButton.style["border-style"] = "outset";		
			overlayButton.style["color"] = "#777";
			overlayMarker.style.transition = "background 0.2s linear 0s";
			overlayMarker.style["background-color"] = "transparent";
			overlayMarker.style["color"] = "#777";			
			} else {				
				if ( existingID ) 	{
					existingID.style.transition = "background 0.2s linear 0s";
					existingID.style["background-color"] = "transparent";
					existingID.style["border-style"] = "outset";
					existingID.style["color"] = "#777";
					
					overlayButton.style.transition = "background 0.2s linear 0s";
					overlayButton.style["background-color"] = color;
					overlayButton.style["border-style"] = "inset";		
					overlayButton.style["color"] = "#fff";
					
					overlayField.value = subID;
					overlayField.style.transition = "background 0.2s ease-in-out 0s";				
					overlayField.style["background-color"] = color;
					setTimeout(function(){
						overlayField.style["background-color"] = "#ccc";
					}, 800);	    return;
				} else {
				overlayMarker.style.transition = "background 0.2s linear 0s";
				overlayMarker.style["background-color"] = color;
				overlayMarker.style["color"] = "#fff";
				
				overlayButton.style.transition = "background 0.2s linear 0s";
				overlayButton.style["background-color"] = color;
				overlayButton.style["border-style"] = "inset";		
				overlayButton.style["color"] = "#fff";

				overlayField.value = subID;
				overlayField.style.transition = "background 0.2s ease-in-out 0s";				
				overlayField.style["background-color"] = color;
				setTimeout(function(){
					overlayField.style["background-color"] = "#ccc";
				}, 800);	    return;
				
			}
		}
	}

	function setOverlayIDv2 (subID) {
		
		var overlayField1 = parent.parent.topborder2.document.getElementById('overlayRecord1');
		var overlayField2 = parent.parent.topborder2.document.getElementById('overlayRecord2');
		var rememberField = parent.parent.topborder2.document.getElementById('rememberField').value;

		switch(rememberField) {
			case "1":
				parent.parent.topborder2.document.getElementById('overlayRecord2').value = subID;
				parent.parent.topborder2.document.getElementById('rememberField').value = "2";
				overlayField2.style.transition = "background 0.2s ease-in-out 0s";				
				overlayField2.style["background-color"] = "red";
				setTimeout(function(){
					overlayField2.style["background-color"] = "#ccc";
				}, 800);	    return;
				
				break;
			case "2":
				parent.parent.topborder2.document.getElementById('overlayRecord1').value = subID;
				parent.parent.topborder2.document.getElementById('rememberField').value = "1";	
				overlayField1.style.transition = "background 0.2s ease-in-out 0s";				
				overlayField1.style["background-color"] = "red";
				setTimeout(function(){
					overlayField1.style["background-color"] = "#ccc";
				}, 800);	    return;
							
				break;
		} 
		
	  	}
		

	
	function hoverOverlayID (subID,fieldNum,color) {
		if ( fieldNum == 1 ) { var color = "#0F0" } else { var color = "#F00" };
		var overlayField = parent.parent.topborder2.document.getElementById('overlayRecord'+fieldNum);
		var overlayButton = document.getElementById("overlayButton"+fieldNum+"_"+subID);
		var overlayMarker = parent.parent.topborder2.document.getElementById("overlayMarker"+fieldNum);
		
		if ( overlayField.value == subID )	{
			}	{
			overlayMarker.style.transition = "background 0.2s linear 0s";
			overlayMarker.style["background-color"] = color;	
			overlayMarker.style["color"] = "#fff";
			overlayButton.style.transition = "background 0.2s linear 0s";
			overlayButton.style["background-color"] = color;
			overlayButton.style["color"] = "#fff";
		}
	}


	function unHoverOverlayID (subID,fieldNum,color) {
		if ( fieldNum == 1 ) { var color = "#0F0" } else { var color = "#F00" };
		var overlayField = parent.parent.topborder2.document.getElementById('overlayRecord'+fieldNum);
		var overlayButton = document.getElementById("overlayButton"+fieldNum+"_"+subID);
		var existingID = document.getElementById('overlayButton'+fieldNum+'_'+parent.parent.topborder2.document.getElementById('overlayRecord'+fieldNum).value);
		var overlayMarker = parent.parent.topborder2.document.getElementById("overlayMarker"+fieldNum);
		
		if ( overlayField.value == subID )	{
		} else {
			if ( existingID )	{
				overlayButton.style.transition = "background 0.2s linear 0s";
				overlayButton.style["background-color"] = "transparent";
				overlayButton.style["border-style"] = "outset";
				overlayButton.style["color"] = "#777";				
			} else {
				overlayMarker.style.transition = "background 0.2s linear 0s";
				overlayMarker.style["background-color"] = "transparent";
				overlayMarker.style["color"] = "#777";
				overlayButton.style.transition = "background 0.2s linear 0s";
				overlayButton.style["background-color"] = "transparent";
				overlayButton.style["border-style"] = "outset";
				overlayButton.style["color"] = "#777";
			}
		}
	}
	


</script>

<script src="/Scripts/js/modernizr.js"></script>





<style>

	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; width: 320px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; width: 320px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}

.spacer{
	height:5px;
}
.progressContainer{
width:150px;
border:2px #dddddd inset;
display:inline-block;	
}

.cd-container {
  width: 90%;
  max-width: 768px;
  margin: 2em auto;
}
.cd-container::after {
  /* clearfix */
  content: '';
  display: table;
  clear: both;
}

.cd-top {
  display: inline-block;
  height: 40px;
  width: 40px;
  position: fixed;
  bottom: 40px;
  right: 10px;
  box-shadow: 0 0 10px rgba(0, 0, 0, 0.05);
  /* image replacement properties */
  overflow: hidden;
  text-indent: 100%;
  white-space: nowrap;
  content: '\f106';
  background: rgba(123, 21, 11, 0.8) url(/images/arrow.png) no-repeat center 50%;
  visibility: hidden;
  opacity: 0;
  -webkit-transition: opacity .3s 0s, visibility 0s .3s;
  -moz-transition: opacity .3s 0s, visibility 0s .3s;
  transition: opacity .3s 0s, visibility 0s .3s;
}
.cd-top.cd-is-visible, .cd-top.cd-fade-out, .cd-top:hover {
  -webkit-transition: opacity .3s 0s, visibility 0s 0s;
  -moz-transition: opacity .3s 0s, visibility 0s 0s;
  transition: opacity .3s 0s, visibility 0s 0s;
}
.cd-top.cd-is-visible {
  /* the button becomes visible */
  visibility: visible;
  opacity: 1;
}
.cd-top.cd-fade-out {
  /* if the user keeps scrolling down, the button is out of focus and becomes less visible */
  opacity: .5;
}
.cd-top:hover {
  background-color: #7b150b;
  opacity: 1;
}
@media only screen and (min-width: 768px) {
  .cd-top {
    right: 20px;
    bottom: 20px;
  }
}
@media only screen and (min-width: 1024px) {
  .cd-top {
    height: 60px;
    width: 60px;
    right: 30px;
    bottom: 30px;
  }
}

.rotate {

/* Safari */
-webkit-transform: rotate(-90deg);
width:20px;
padding-left:10px;

/* Firefox */
-moz-transform: rotate(-90deg);
width:20px;
padding-left:10px;
/* IE */
-ms-transform: rotate(-90deg);
width:20px;
padding-left:10px;

/* Opera */
-o-transform: rotate(-90deg);
width:20px;
padding-left:10px;

/* Internet Explorer */
filter: progid:DXImageTransform.Microsoft.BasicImage(rotation=3);
width:20px;
padding-left:10px;
}

p.blockUI{
font-size: 20px;
text-align: left;
padding:20px;
}

</style>
<script src="https://ajax.googleapis.com/ajax/libs/jquery/1.11.3/jquery.min.js"></script>
<script src="/Scripts/jquery.blockUI.js"></script>

<link href="/Flexible/styles/smart_tab.css" rel="stylesheet" type="text/css"></link>
<script type="text/javascript" src="/Flexible/js/jquery.smartTab.js"></script>

<script type="text/javascript">
    $(document).ready(function(){
  		$('#tab1').smartTab({autoHeight:true,transitionEffect:'hSlide',saveState:true});
	}); 
</script>

<script language="javascript" type="text/javascript">
  function resizeIframe(obj) {
    obj.style.height = obj.contentWindow.document.body.scrollHeight + 'px';
  }
function UrlExists(urlToCheck)
{
$.ajax({
        url:urlToCheck,
        error: function()
        {
           alert('file ' + urlToCheck + ' does not exist');
           return false;
        },
        success: function()
        {
           alert('file ' + urlToCheck + ' exists');
           return true;
        }
    });
}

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

function move(uniqueKey,ID,pdfDlLocation,lastName,pdfChecker){
	var varToCheck = (uniqueKey + '_' + ID);
	//alert(varToCheck + '_move');
	//alert(Cookies.get('phpDone') + '_phpDone');
    if ( Cookies.get('phpDone') == varToCheck ) {
		savePDFtoBrowser(pdfDlLocation,lastName,ID);
    	$.unblockUI();
		i=100;
		clearInterval(pdfChecker);
	}
}
		</script>

<script src="/Scripts/jQuery.Cookie/js.cookie.js"></script>
<script src="/Scripts/jquery.binarytransport.js"></script>
<script type="text/javascript">
function createPdfOutput(lastName,ID,epochTimeStamp,lastNameSan) {
	var uniqueKey = epochTimeStamp
	//alert(uniqueKey + '_createPdfOutput');
	$.blockUI({ message: '<p class="blockUI"><img src="/images/busy.gif" /> Generating PDF, please wait a moment...</p><iframe style="display: none;" src="/instruments/results.asp?task=pdf&type=print&passLevel=results&view=true&lastName=' + lastName + '&ID=' + ID + '&uniqueKey=' + uniqueKey + '"></iframe>' });
	
//	document.getElementById("pdfDivSpinner_"+ID).innerHTML = document.getElementById("pdfDivSpinner_"+ID).innerHTML;
	var i = 0;
	//alert(Cookies.get('phpDone') + 'phpdone');
	var pdfDlLocation = 'https://assess.connectiveleadership.com/classes/dompdf/output/' + ID + '_' + uniqueKey + '_assessmentResults.pdf'
	do {
			var pdfChecker = setInterval(function() {
			      // Do something every 5 seconds
			      move(uniqueKey,ID,pdfDlLocation,lastName,pdfChecker);
			}, 500);
			i = 10;
		}
	while (i <= 0);
/*
	var xmlhttp;
	xmlhttp=new XMLHttpRequest();
	xmlhttp.onreadystatechange=function()
		{
		if (xmlhttp.readyState==4 && xmlhttp.status==200)
			{

			}
		}
*/

	//URL0 = "https://assess.connectiveleadership.com/instruments/results.asp?task=pdf&type=print&passLevel=results&view=true&lastName=" + lastName + "&ID=" + ID + "&uniqueKey=" + uniqueKey + "";
	//xmlhttp.open("GET",URL0,true);
	//xmlhttp.send();
	//$.unblockUI();
	//window.location.assign(URL0);
/*
	URL1 = "/instruments/generatePDF1.php?lastName=" + lastName + "&ID=" + ID + "&uniqueKey=" + uniqueKey + "";
	//window.location.assign(URL1);
	
	var pdfDlLocation = 'https://assess.connectiveleadership.com/classes/dompdf/output/' + lastName + '_' + ID + '_assessmentResults.pdf'
	$.get( URL1, function( data ) {
		//alert( "Data Loaded: " + data );
		var i  = 0;
		//var doesURL=UrlExistsOutput(pdfDlLocation);
		alert( UrlExists(pdfDlLocation) );
		while (i <= 3) {
			if ( UrlExists(pdfDlLocation) == true ){
				savePDFtoBrowser(pdfDlLocation,lastName,ID);
				//alert("There was NO problem generating the PDF after " + i + " attempts!");
				i = 5000;
				$.unblockUI();
			} else {
				
				//setTimeout(function(){ 
					$.get( URL1, function( data ) {});
					savePDFtoBrowser(pdfDlLocation,lastName,ID); 
					i = i + 1;
					
			//}, 3000);
				
			}
		}

		//alert(i + " attempts.");
		$.unblockUI();
	});
*/	
}

</script>    
</head>

<body>

<div style="background-color:#ffffff; width:777px; margin:auto;">

<% if Request.QueryString("type") <> "print" then %>

<!-- Tab 1 -->
  		<div id="tab1">
        <h1 style="font-size:20px">Group <%=groupCode%>: <%=groupName%></h1>
  			<ul>
  				<li><a href="#tabs-1">Group Summary<br />
                <small>Overview, Login Codes, Status</small>
            </a></li>
  				<li><a href="#tabs-2">Received Assessments<br />
                <small>Records</small>
            </a></li>
  				<li><a href="#tabs-3">Commonly Used Graphs<br />
                <small>Overlays, Composites</small>
             </a></li>
  				<li><a href="#tabs-4">Send Emails<br />
                <small>Email, Notices</small>
             </a></li>
  			</ul>
  			<div id="tabs-1">
<% end if %>            
<%
if Request.QueryString("type") = "print" then
%>
<!--#include virtual='/ssi/banner_admin.asp'-->
<%
end if
%>

<div align="center"><center>
<table border="0" cellpadding="0" cellspacing="0" width="100%">
  <tr>
	<td colspan="<%=colspan%>">
<%
'	+++++	Set up html block html
'	Add basePageTitle, pageTitle and pageIconHtml
	reportPageTitle = reportPageTitle & "<tr class='heading1'>" & chr(10)
	reportPageTitle = reportPageTitle & "  <td height='26'>" & basePageTitle & pageTitle & "</td>" & chr(10)
	reportPageTitle = reportPageTitle & "  <td align='right'>" & pageIconHtml & "</td>" & chr(10)
	reportPageTitle = reportPageTitle & "</tr>" & chr(10)
	reportPageTitle = getBlockHtmlOpenTable(emailTableWidth,"tableStyle1a") & reportPageTitle & getBlockHtmlCloseTable()' & "&nbsp;"
	
	autoEmailSubject = application("companyInitials") & " group " & groupCode & " status report"
	
	completeReportPage = "" ' reset.  Will contain all report data in html form
	block1Data = "" ' Group log info
	block2Data = "" ' ASI info
	block3Data = "" ' OASI info
	block4Data = "" ' ASSET info
	block5Data = "" ' Composite info
	block6Data = "" ' Close group link
	block7Data = "" ' 360 evaluator info
	block8Data = "" ' summary detail info

	rCount = 0 ' define global variable
	
'	++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block1Data, group log and leader info
	block1Data = getBlockHtmlOpenTable(emailTableWidth,"") &  groupInfo & getBlockHtmlCloseTable()' & "&nbsp;"

'	++++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block2Data, ASI info
	block2Data = createBlock("13R",emailTableWidth,emailColSpan)
	if rCount = 0 then block2Data = ""

'	++++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block2aData, A-ASI info
	block2aData = createBlock("13AR",emailTableWidth,emailColSpan)
	if rCount = 0 then block2aData = ""
	
'	++++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block3Data, OASI info
	block3Data = createBlock("13O",emailTableWidth,emailColSpan)
	if rCount = 0 then block3Data = ""
	
'	++++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block3aData, A-OASI info
	block3aData = createBlock("13AO",emailTableWidth,emailColSpan)
	if rCount = 0 then block3aData = ""
	
'	++++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block4Data, ASSET info
	block4Data = createBlock("13A",emailTableWidth,emailColSpan)
	if rCount = 0 then block4Data = ""

	block4bData = createBlock("13TA",emailTableWidth,emailColSpan)
	if rCount = 0 then block4bData = ""

	block4cData = createBlock("13PA",emailTableWidth,emailColSpan)
	if rCount = 0 then block4cData = ""
	
'	++++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block5Data, composites info
	block5Data = createBlock("13C",emailTableWidth,emailColSpan)
	if rCount = 0 then block5Data = ""

'	++++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block7Data, 360 evaluators
	block7Data = createBlock("13E",emailTableWidth,emailColSpan)
	if rCount = 0 then block7Data = ""

'	++++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block7aData, A-360 evaluators
	block7aData = createBlock("13AE",emailTableWidth,emailColSpan)
	if rCount = 0 then block7aData = ""

'	++++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block6Data, Extra Links
	block6Data = ""
'	resource center link
	if emailReport or autoCreate then ' display in emailed report only to not confuse asi admins
		block6Data = block6Data & "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
		block6Data = block6Data & "<img src='" & getServerImageUrl() & "images/system/icon_system_intranet.gif' width='18' height='18'>&nbsp;<a href='" & getUrl() & application("cartFolder") & "/account_login.asp' class='linkMed'>Click here to log in to ASI Certified Practitioners' Resource Center</a>."
		block6Data = block6Data & "</td></tr>" & chr(10)
'		View current summary report link
'		block6Data = block6Data & "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
'		block6Data = block6Data & "<img src='" & getServerImageUrl() & "images/system/icon_system_reports_group.gif' alt='Group Summary Report' width='18' height='18'>&nbsp;<a href='" & getUrl() & application("cartFolder") & "/account_login.asp?task=groups&gc=" & groupCode & "' class='linkMed'>Click here to view the current group " & groupCode & " summary report</a>."
'		block6Data = block6Data & "</td></tr>" & chr(10)
'		Email current summary report link
'		block6Data = block6Data & "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
'		block6Data = block6Data & "<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & getUrl() & application("cartFolder") & "/account_login.asp?task=current&gc=" & groupCode & "' class='linkMed'>Click here to email the current group " & groupCode & "<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;summary report directly to " & leaderEmail & "</a>."
'		block6Data = block6Data & "</td></tr>" & chr(10)
'		Close group link
		if not isDate(dateClosed) then
'			block6Data = block6Data & "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
'			block6Data = block6Data & "<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;When data has been gathered from all participants <a href='" & getUrl() & application("cartFolder") & "/account_login.asp?task=close&gc=" & groupCode & "' class='linkMed'>click here to close this group</a> and notify the Institute that you are ready to receive results and graphs."
'			block6Data = block6Data & "</td></tr>" & chr(10)
		end if
	end if ' emailReport

	if Request.QueryString("type") <> "print" then ' display 'printer friendly' link
'sort results block

 	block1aData = getBlockHtmlOpenTable(emailTableWidth,"") & reportFormOpenHtml2 & formOptionsHtml & reportFormCloseHtml2 & getBlockHtmlCloseTable()
' & "&nbsp;"

'		+++++	FAQ link
'		block6Data = block6Data & "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
'		block6Data = block6Data & "<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & getUrl() & "instruments/faq_asi.asp' class='linkMed'>Answers to Frequently Asked Questions can be found here</a>."
'		block6Data = block6Data & "</td></tr>" & chr(10)

'		Web based 'simple' instructions link
		block6Data = block6Data & "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
		block6Data = block6Data & "<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & getUrl() & "instruments/usingtheASI.asp' class='linkMed'>Simple web site based instructions for using a CLI Assessment</a>."
		block6Data = block6Data & "</td></tr>" & chr(10)
			
'		Inventory help document
		block6Data = block6Data & "<tr><td colspan='" & emailColSpan & "'>" & chr(10)
'		block6Data = block6Data & "<img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & getUrl() & application("documentsFolder") & "/instructions_for_taking_inventories.pdf' class='linkMed'>Detailed instructions for using an ASI Inventory</a>. (Adobe .pdf format)"
		block6Data = block6Data & "</td></tr>" & chr(10)

	end if ' print

'	++++++++++++++++++++++++++++++++++++++++++
'	+++++	Create summary detail
	'begin summary detail
	block8Data = "<tr><td colspan='" & emailColSpan & "'><!--summary detail beg-->" & chr(10)
	
	emailList = ""
	totalRecordCount = 0
	
	htmlTableSpacers =					  "<tr  style='background-color:#eeeeee;'>" & chr(10)
	htmlTableSpacers = htmlTableSpacers & "	<!--extraColumn-->"
	htmlTableSpacers = htmlTableSpacers & "	<th width='75' align='center' valign='bottom' style='border-bottom:1px solid #efefef;'>Overlay ID#</td>" & chr(10)' ID
	htmlTableSpacers = htmlTableSpacers & "	<th width='67' align='center' valign='bottom' style='border-bottom:1px solid #efefef;border-left:1px solid #dddddd;'><img src='../images/spacer.gif' height='2' width='67'>Date<br>Collected</td>" & chr(10)' date
	htmlTableSpacers = htmlTableSpacers & "	<th width='44' align='center' valign='bottom' style='border-bottom:1px solid #efefef;border-left:1px solid #dddddd;'>Sex/<br>Age</td>" & chr(10)' sex / age
	htmlTableSpacers = htmlTableSpacers & "	<th width='40' align='center' valign='bottom' style='border-bottom:1px solid #efefef;border-left:1px solid #dddddd;'>Edu.</td>" & chr(10)' education
	htmlTableSpacers = htmlTableSpacers & "	<th width='200' align='center' valign='bottom' style='border-bottom:1px solid #efefef;border-left:1px solid #dddddd;'>Contact Info</td>" & chr(10)' name
'	htmlTableSpacers = htmlTableSpacers & "	<th width='220' align='center' valign='bottom' style='border-bottom:1px solid #efefef;border-left:1px solid #dddddd;'>Email/Phone</td>" & chr(10)' email
'	htmlTableSpacers = htmlTableSpacers & "	<th width='210' align='center' valign='bottom' style='border-bottom:1px solid #efefef;border-left:1px solid #dddddd;'>Phone</td>" & chr(10)' phone
	htmlTableSpacers = htmlTableSpacers & "	<th width='26' align='center' valign='bottom' style='border-bottom:1px solid #efefef;border-left:1px solid #dddddd;'>CM</td>" & chr(10)' CM

	htmlTableSpacers = htmlTableSpacers & "	<th width='20' height='90' align='center' valign='bottom' style='border-bottom:1px solid #efefef;border-left:1px solid #dddddd;'><div class='rotate'>Intrinsic</div></td>" & chr(10)' CM
	htmlTableSpacers = htmlTableSpacers & "	<th width='20' height='90' align='center' valign='bottom' style='border-bottom:1px solid #efefef;border-left:1px solid #dddddd;'><div class='rotate'>Competitive</div></td>" & chr(10)' CM
	htmlTableSpacers = htmlTableSpacers & "	<th width='20' height='90' align='center' valign='bottom' style='border-bottom:1px solid #efefef;border-left:1px solid #dddddd;'><div class='rotate'>Power</div></td>" & chr(10)' CM
	htmlTableSpacers = htmlTableSpacers & "	<th width='20' height='90' align='center' valign='bottom' style='border-bottom:1px solid #efefef;border-left:1px solid #dddddd;'><div class='rotate'>Personal</div></td>" & chr(10)' CM
	htmlTableSpacers = htmlTableSpacers & "	<th width='20' height='90' align='center' valign='bottom' style='border-bottom:1px solid #efefef;border-left:1px solid #dddddd;'><div class='rotate'>Social</div></td>" & chr(10)' CM
	htmlTableSpacers = htmlTableSpacers & "	<th width='20' height='90' align='center' valign='bottom' style='border-bottom:1px solid #efefef;border-left:1px solid #dddddd;'><div class='rotate'>Entrusting</div></td>" & chr(10)' CM
	htmlTableSpacers = htmlTableSpacers & "	<th width='20' height='90' align='center' valign='bottom' style='border-bottom:1px solid #efefef;border-left:1px solid #dddddd;'><div class='rotate'>Collaborative</div></td>" & chr(10)' CM
	htmlTableSpacers = htmlTableSpacers & "	<th width='20' height='90' align='center' valign='bottom' style='border-bottom:1px solid #efefef;border-left:1px solid #dddddd;'><div class='rotate'>Contributory</div></td>" & chr(10)' CM
	htmlTableSpacers = htmlTableSpacers & "	<th width='20' height='90' align='center' valign='bottom' style='border-bottom:1px solid #efefef;border-left:1px solid #dddddd;border-right:1px solid #dddddd;'><div class='rotate'>Vicarious</div></td>" & chr(10)' CM

if Request.QueryString("type") <> "print" then
'	for c = 1 to 9 ' 9 scores 22 * 9 = 198px
'		htmlTableSpacers = htmlTableSpacers & "	<td width='22'><img src='../images/spacer.gif' height='2' width='22'></td>" & chr(10)
'	next
	htmlTableSpacers = htmlTableSpacers & "	<th width='16'><img src='../images/spacer.gif' height='2' width='16'></td>" & chr(10)' graph
	htmlTableSpacers = htmlTableSpacers & "	<th width='20'><img src='../images/spacer.gif' height='2' width='20'></td>" & chr(10)' print
	htmlTableSpacers = htmlTableSpacers & "	<th width='20'><img src='../images/spacer.gif' height='2' width='20'></td>" & chr(10)' pdf
	htmlTableSpacers = htmlTableSpacers & "	<th width='20'><img src='../images/spacer.gif' height='2' width='20'></td>" & chr(10)' delete box
end if
	htmlTableSpacers = htmlTableSpacers & "</tr>" & chr(10)

'	Two table spacings needed, one with the extra colored column	
	htmlTableSpacers1 = replace(htmlTableSpacers,"<!--extraColumn-->","")
	htmlTableSpacers2 = replace(htmlTableSpacers,"<!--extraColumn-->","<td width='20'><img src='../images/spacer.gif' height='2' width='20'></td>")
	
'	Set up table spacing
	'block8Data=block8Data & "<div align='center'><center>" & chr(10)' main table layout
	block8Data=block8Data & "<table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='" & tableWidth & "'>" & chr(10)
'	block8Data=block8Data & "<!--htmlTableSpacers2 beg-->" & htmlTableSpacers2& "<!--htmlTableSpacers2 end-->"
%>

	<!--#include virtual='/ssi/functions_group_summary_detail2.asp'-->
	
<%
'	++++++++++++++++++++++++++++++++++++++++++
'	++++++++++++++  ASI info for summary detail +++++++++++++++++
	selectSQL = "SELECT contact.lblVersion, contact.ID, contact.activeRecord, contact.personalPrivacy, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean, userInfo.phoneNum "
	fromSQL = "FROM (instruments.contact INNER JOIN instruments.demog ON contact.ID = demog.ID) INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID "
	whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13R' AND activeRecord=1"
	
	SQL = selectSQL & fromSQL & whereSQL & orderBy
	rsDB.Open SQL, instConn, 0,1
	block8Data = block8Data & "<!--asi display beg-->"
	asiCount = displaySummaryDetailData(tableWidth,sdColSpan,totalRecordCount) ' display and count asi records
	block8Data = block8Data & "<!--asi display end-->"
	rsDB.Close
	
	if asiCount > 0 then
'		++++++++++++++  ASI Composites info +++++++
		totalRecordCount = totalRecordCount + asiCount
		
		block8Data=block8Data & "<tr><td colspan='" & sdColSpan & "'><img src='../images/spacer_h1.gif' width='" & tableWidth-20 & "' height='2'></td></tr>" & chr(10)
		
		block8Data=block8Data & showCompositeRow("13G",groupCode,asiCount) ' Group ASI
		block8Data=block8Data & showCompositeRow("13M",groupCode,asiCount) ' Group Male ASI
		block8Data=block8Data & showCompositeRow("13F",groupCode,asiCount) ' Group Female ASI

		block8Data=block8Data & "</table></center></div></td></tr>" & chr(10)' asi chart table
		block8Data=block8Data & "<tr><td colspan='" & sdColSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;</td></tr>" & chr(10)
	end if ' asiCount > 0
	
'	++++++++++++++++++++++++++++++++++++++++++
'	++++++++++++++  A-ASI info for summary detail +++++++++++++++++
	selectSQL = "SELECT contact.lblVersion, contact.ID, contact.activeRecord, contact.personalPrivacy, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean, userInfo.phoneNum "
	fromSQL = "FROM (instruments.contact INNER JOIN instruments.demog ON contact.ID = demog.ID) INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID "
	whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13AR' AND activeRecord=1"
	
	SQL = selectSQL & fromSQL & whereSQL & orderBy
	rsDB.Open SQL, instConn, 0,1
	block8Data = block8Data & "<!--A-asi display beg-->"
	aspAsiCount = displaySummaryDetailData(tableWidth,sdColSpan,totalRecordCount) ' display and count A-asi records
	rsDB.Close
	
	if aspAsiCount > 0 then
'		++++++++++++++  A-ASI Composites info +++++++
		totalRecordCount = totalRecordCount + aspAsiCount
		
		block8Data=block8Data & "<tr><td colspan='" & sdColSpan & "'><img src='../images/spacer_h1.gif' width='" & tableWidth-20 & "' height='2'></td></tr>" & chr(10)
		
		block8Data=block8Data & showCompositeRow("13AG",groupCode,aspAsiCount) ' Group A-ASI
		block8Data=block8Data & showCompositeRow("13AM",groupCode,aspAsiCount) ' Group Male A-ASI
		block8Data=block8Data & showCompositeRow("13AF",groupCode,aspAsiCount) ' Group Female A-ASI

		block8Data=block8Data & "</table></center></div></td></tr>" & chr(10)' A-asi chart table
		block8Data=block8Data & "<tr><td colspan='" & sdColSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;</td></tr>" & chr(10)
	end if ' aspAsiCount > 0
	
'	++++++++++++++++++++++++++++++++++++++++++
'	++++++++++++++  OASI info for summary detail ++++++++++++++++
	selectSQL = "SELECT contact.lblVersion, contact.ID, contact.activeRecord, contact.personalPrivacy, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean, userInfo.phoneNum "
	fromSQL = "FROM (instruments.contact INNER JOIN instruments.demog ON contact.ID = demog.ID) INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID "
	whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13O' AND activeRecord=1"

	SQL = selectSQL & fromSQL & whereSQL & orderBy
	rsDB.Open SQL, instConn, 0,1
	oasiCount = displaySummaryDetailData(tableWidth,sdColSpan,totalRecordCount) ' display and count oasi records
	rsDB.Close
	
	if oasiCount > 0 then
'		+++++++++++++  OASI Composite info for summary detail +++++++
		totalRecordCount = totalRecordCount + oasiCount
		
		block8Data=block8Data & "<tr><td colspan='" & sdColSpan & "'><img src='../images/spacer_h1.gif' width='" & tableWidth-20 & "' height='2'></td></tr>" & chr(10)
		
		block8Data=block8Data & showCompositeRow("13GO",groupCode,oasiCount) ' Group OASI
		block8Data=block8Data & showCompositeRow("13MO",groupCode,oasiCount) ' Group Male OASI
		block8Data=block8Data & showCompositeRow("13FO",groupCode,oasiCount)' Group Female OASI
		
		block8Data=block8Data & "</table></center></div></td></tr>" & chr(10)' oasi chart table
		block8Data=block8Data & "<tr><td colspan='" & sdColSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;</td></tr>" & chr(10)
	end if ' oasiCount > 0
	
'	++++++++++++++++++++++++++++++++++++++++++
'	++++++++++++++  A-OASI info for summary detail ++++++++++++++++
	selectSQL = "SELECT contact.lblVersion, contact.ID, contact.activeRecord, contact.personalPrivacy, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean, userInfo.phoneNum "
	fromSQL = "FROM (instruments.contact INNER JOIN instruments.demog ON contact.ID = demog.ID) INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID "
	whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13AO' AND activeRecord=1"

	SQL = selectSQL & fromSQL & whereSQL & orderBy
	rsDB.Open SQL, instConn, 0,1
	aspOasiCount = displaySummaryDetailData(tableWidth,sdColSpan,totalRecordCount) ' display and count A-oasi records
	rsDB.Close
	
	if aspOasiCount > 0 then
'		+++++++++++++  A-OASI Composite info for summary detail +++++++
		totalRecordCount = totalRecordCount + aspOasiCount
		
		block8Data=block8Data & "<tr><td colspan='" & sdColSpan & "'><img src='../images/spacer_h1.gif' width='" & tableWidth-20 & "' height='2'></td></tr>" & chr(10)
		
		block8Data=block8Data & showCompositeRow("13AGO",groupCode,aspOasiCount) ' Group A-OASI
		block8Data=block8Data & showCompositeRow("13AMO",groupCode,aspOasiCount) ' Group Male A-OASI
		block8Data=block8Data & showCompositeRow("13AFO",groupCode,aspOasiCount)' Group Female A-OASI
		
		block8Data=block8Data & "</table></center></div></td></tr>" & chr(10)' A-oasi chart table
		block8Data=block8Data & "<tr><td colspan='" & sdColSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;</td></tr>" & chr(10)
	end if ' aspOasiCount > 0
		
'	++++++++++++++++++++++++++++++++++++++++++
'	++++++++++++++  Asset info for summary detail +++++++++++++++++
	selectSQL = "SELECT contact.lblVersion, contact.ID, contact.activeRecord, contact.personalPrivacy, contact.firstName, contact.lastName, contact.lblDate, contact.assetTitle, contact.email, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean, userInfo.phoneNum "
	fromSQL = "FROM asset.contact INNER JOIN asset.userInfo ON contact.ID = userInfo.ID "
	whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13A' AND activeRecord=1"
	
	SQL = selectSQL & fromSQL & whereSQL' & orderBy
	rsDB.Open SQL, assetConn, 0,1
	assetCount = displaySummaryDetailData(tableWidth,sdColSpan,totalRecordCount) ' display and count records
	rsDB.Close
	
	if assetCount > 0 then
		totalRecordCount = totalRecordCount + assetCount
		
		block8Data=block8Data & "</table></center></div></td></tr>" & chr(10)' chart table
		block8Data=block8Data & "<tr><td colspan='" & sdColSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;</td></tr>" & chr(10)
	end if
		
'	++++++++++++++++++++++++++++++++++++++++++
'	++++++++++++++  Asset-T info for summary detail +++++++++++++++++
	selectSQL = "SELECT contact.lblVersion, contact.ID, contact.activeRecord, contact.personalPrivacy, contact.firstName, contact.lastName, contact.lblDate, contact.assetTitle, contact.email, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean, userInfo.phoneNum "
	fromSQL = "FROM asset.contact INNER JOIN asset.userInfo ON contact.ID = userInfo.ID "
	whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13TA' AND activeRecord=1"
	
	SQL = selectSQL & fromSQL & whereSQL' & orderBy
	rsDB.Open SQL, assetConn, 0,1
	assetTaskCount = displaySummaryDetailData(tableWidth,sdColSpan,totalRecordCount) ' display and count records
	rsDB.Close
	
	if assetTaskCount > 0 then
		totalRecordCount = totalRecordCount + assetTaskCount
		
		block8Data=block8Data & "</table></center></div></td></tr>" & chr(10)' chart table
		block8Data=block8Data & "<tr><td colspan='" & sdColSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;</td></tr>" & chr(10)
	end if
		
'	++++++++++++++++++++++++++++++++++++++++++
'	++++++++++++++  Asset-P info for summary detail +++++++++++++++++
	selectSQL = "SELECT contact.lblVersion, contact.ID, contact.activeRecord, contact.personalPrivacy, contact.firstName, contact.lastName, contact.lblDate, contact.assetTitle, contact.email, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean, userInfo.phoneNum "
	fromSQL = "FROM asset.contact INNER JOIN asset.userInfo ON contact.ID = userInfo.ID "
	whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13PA' AND activeRecord=1"
	
	SQL = selectSQL & fromSQL & whereSQL' & orderBy
	rsDB.Open SQL, assetConn, 0,1
	assetPosCount = displaySummaryDetailData(tableWidth,sdColSpan,totalRecordCount) ' display and count records
	rsDB.Close
	
	if assetPosCount > 0 then
		totalRecordCount = totalRecordCount + assetPosCount
		
		block8Data=block8Data & "</table></center></div></td></tr>" & chr(10)' chart table
		block8Data=block8Data & "<tr><td colspan='" & sdColSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;</td></tr>" & chr(10)
	end if
	
'	++++++++++++++++++++++++++++++++++++++++++
'	++++++++++++++  database composites info for summary detail +++++++++++++++++
	selectSQL = "SELECT composites.lblVersion, composites.activeRecord, composites.compositeID, composites.title, composites.dateAdded, composites.style1, composites.style2, composites.style3, composites.style4, composites.style5, composites.style6, composites.style7, composites.style8, composites.style9, composites.cMean, '' as phoneNum "
	fromSQL = "FROM composites.composites "
	whereSQL = "WHERE composites.groupCode=" & groupCode & " AND lblVersion = '13C' AND activeRecord=1"
	
	SQL = selectSQL & fromSQL & whereSQL' & orderBy
	rsDB.Open SQL, comConn, 0,1
	comCount = displaySummaryDetailData(tableWidth,sdColSpan,totalRecordCount) ' display and count records
	rsDB.Close
	
	if comCount > 0 then
		totalRecordCount = totalRecordCount + comCount
		
		block8Data=block8Data & "</table></center></div></td></tr>" & chr(10)
		block8Data=block8Data & "<tr><td colspan='" & sdColSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;</td></tr>" & chr(10)
	end if

'	++++++++++++++++++++++++++++++++++++++++++
'	++++++++++++++  360 group info for summary detail +++++++++++++++++
	selectSQL = "SELECT contact.lblVersion, contact.ID, contact.activeRecord, contact.personalPrivacy, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean, userInfo.phoneNum "
	fromSQL = "FROM (instruments.contact INNER JOIN instruments.demog ON contact.ID = demog.ID) INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID "
	whereSQL = "WHERE contact.groupCode=" & groupCode & " AND (lblVersion = '13EM' OR lblVersion = '13EF') AND activeRecord=1"
	
	SQL = selectSQL & fromSQL & whereSQL & orderBy
	rsDB.Open SQL, instConn, 0,1
	focusCount = displaySummaryDetailData(tableWidth,sdColSpan,totalRecordCount) ' display and count asi records
	rsDB.Close
	
	if focusCount > 0 then
'		++++++++++++++  360 group info for summary detail +++++++
		totalRecordCount = totalRecordCount + focusCount
		
		block8Data=block8Data & "<tr><td colspan='" & sdColSpan & "'><img src='../images/spacer_h1.gif' width='" & tableWidth-20 & "' height='2'></td></tr>" & chr(10)
		
		block8Data=block8Data & showCompositeRow("13EG",groupCode,focusCount) ' Group ASI
		block8Data=block8Data & showCompositeRow("13EM",groupCode,focusCount) ' Group Male ASI
		block8Data=block8Data & showCompositeRow("13EF",groupCode,focusCount) ' Group Female ASI

		block8Data=block8Data & "</table></center></div></td></tr>" & chr(10)' asi chart table
		block8Data=block8Data & "<tr><td colspan='" & sdColSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;</td></tr>" & chr(10)
	end if ' focusCount > 0

'	++++++++++++++++++++++++++++++++++++++++++
'	++++++++++++++  A-360 group info for summary detail +++++++++++++++++
	selectSQL = "SELECT contact.lblVersion, contact.ID, contact.activeRecord, contact.personalPrivacy, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean, userInfo.phoneNum "
	fromSQL = "FROM (instruments.contact INNER JOIN instruments.demog ON contact.ID = demog.ID) INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID "
	whereSQL = "WHERE contact.groupCode=" & groupCode & " AND (lblVersion = '13AEM' OR lblVersion = '13AEF') AND activeRecord=1"
	
	SQL = selectSQL & fromSQL & whereSQL & orderBy
	rsDB.Open SQL, instConn, 0,1
	focusCount = displaySummaryDetailData(tableWidth,sdColSpan,totalRecordCount) ' display and count asi records
	rsDB.Close
	
	if focusCount > 0 then
'		++++++++++++++  A-360 group info for summary detail +++++++
		totalRecordCount = totalRecordCount + focusCount
		
		block8Data=block8Data & "<tr><td colspan='" & sdColSpan & "'><img src='../images/spacer_h1.gif' width='" & tableWidth-20 & "' height='2'></td></tr>" & chr(10)
		
		block8Data=block8Data & showCompositeRow("13AEG",groupCode,focusCount) ' Group ASI
		block8Data=block8Data & showCompositeRow("13AEM",groupCode,focusCount) ' Group Male ASI
		block8Data=block8Data & showCompositeRow("13AEF",groupCode,focusCount) ' Group Female ASI

		block8Data=block8Data & "</table></center></div></td></tr>" & chr(10)' asi chart table
		block8Data=block8Data & "<tr><td colspan='" & sdColSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;</td></tr>" & chr(10)
	end if ' A-focusCount > 0

'	block8Data=block8Data & "</table>" & chr(10)
	
	block8Data = block8Data & "</td></tr></table>" & chr(10)
	block8Data = block8Data & "<!--summary detail end--></td></tr>" & chr(10)
'	++++++++++++++  end summary detail +++++++

	block6Data = getBlockHtmlOpenTable(emailTableWidth,"") & getBlockCrLfHtml(subColSpan) & block6Data & block8data & getBlockHtmlCloseTable()' & "&nbsp;"

'	+++++++++++++++++++++++++++++++++++++++
'	+++++	Create report options form html for admin page
	reportFormOpenHtml =					  "<form method='post' action='" & frameName & ".asp?gc=" & groupCode & "' name='reportForm' id='reportForm'>" & chr(10)
	reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='formSubmitted' value='true'>" & chr(10)
	reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='emailReport' value='false'>" & chr(10)
		
	reportFormCloseHtml = "</form>" & chr(10)


'	+++++	Create email report to an address form html for admin page
	emailFormHtml = makeEmailFormHtml(ID,frameName,emailColSpan,singleEmail,singleEmailSubject,singleEmailBody) ' functions_formatting

	
'	+++++++++++++++++++++++++++++
'	+++++	Create html for all pages
'	completeReportPage = block1Data & block2Data & block3Data & block4Data & block4bData & block4cData & block5Data & block7Data & block6Data & block8Data
'	completeReportPage = block1Data & block1aData & block2Data & block2aData & block3Data & block3aData & block4Data & block4bData & block4cData & block5Data & block7Data & block7aData & block6Data
'jw	completeReportPage = block1Data & block1aData & block2Data & block2aData & block3Data & block3aData & block7aData & block6Data

'	completeReportPage = block1Data & block1aData & block6Data
	
	if Request.QueryString("type") <> "print" then
		completeReportPage = block1Data
	end if
	response.write(completeReportPage)
	
	%>

        </div> <!--end Tab 1 content -->
  			<div id="tabs-2">

<%
	if Request.QueryString("type") <> "print" then ' display 'printer friendly' link
		printerHtml = printerHtml & "<div style='clear:both;display:table; width:100%; margin:auto auto;'>"
		printerHtml = printerHtml & "<div style='float:right; background-color:#ffffff;'><a class='printer_friendly_button' href='"&frameName&".asp?type=print&amp;gc="&groupCode&"' target='_blank' style='text-decoration:none;'><img src='/images/system/icon_printer_100.png' align='right' height='40' width='40'><p style='margin-top:4px;margin-bottom:0px;margin-left:5px;margin-right:10px;font-size:10px; color:#333;line-height:14px;'>PRINTER<br>FRIENDLY<br>VERSION</p></a></div>"
'		printerHtml = printerHtml & "<div style='float:right; background-color:#ffffff;margin-right:4px;'><a class='printer_friendly_button' href='https://assess.connectiveleadership.com/tools/reports_group_summary2.asp?task=current&gc="&groupCode&"&returnTo=reports_group_summary2.asp' style='text-decoration:none;'><img src='/images/icons/12194.png' align='right' height='40' style='margin-right:4px;'><p style='margin-top:4px;margin-bottom:0px;margin-left:5px;margin-right:10px;font-size:10px; color:#333;'>EMAIL<br>REPORT</p></a></div>"
		printerHtml = printerHtml & "</div><div style='clear:both;display:block;'></div>"
		response.Write(printerHtml)
	end if
%>

<%
	completeReportPage = block1aData & block6Data

	if emailReport then ' email report to a single email address
		if not isNull(parseEmail(singleEmail)) then	' valid email address ' ssi/functions_formatting		
			if isNull(singleEmailSubject) then singleEmailSubject = defaultSingleEmailSubject

			singleEmailBodyHtml =						"<tr>" & chr(10)
			singleEmailBodyHtml = singleEmailBodyHtml & "  <td colspan='" & emailColSpan & "'>&nbsp;<br>" & parseCR(singleEmailBody) & "<br>&nbsp;</td>" & chr(10)
			singleEmailBodyHtml = singleEmailBodyHtml & "</tr>" & chr(10)
			if isNull(singleEmailBody) then singleEmailBodyHtml = ""

'			+++++	Assemble page to email
			htmlEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & reportPageTitle & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & singleEmailBodyHtml & getBlockHtmlCloseTable() & completeReportPage & getBlockHtmlFooter()
'			htmlEmailMessage = getBlockHtmlHead() & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & singleEmailBodyHtml & getBlockHtmlCloseTable() & addFrame( completeReportPage,emailTableWidth,"#eeeeee",true) & getBlockHtmlFooter()
'			Response.Write ( htmlEmailMessage )
		
'			+++++	Email report to single email address
			if sendEmail(singleEmail, Application("companyName")&"<"&Application("mainEmail")&">",singleEmailSubject,htmlEmailMessage,0) then msgCode = 2 ' report emailed ' ssi/functions_formatting
'			+++++	Email copy of report to the site admin
'			call sendEmail(application("adminEmail"), makeValidEmail(singleEmail),singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting
	'		call sendEmail(application("mainEmail"), makeValidEmail(singleEmail),singleEmailSubject,htmlEmailMessage,0) ' ssi/functions_formatting

			else
				msgCode = 1 ' not valid email address
		end if
	end if

'	+++++	Prepare status messages
	select case msgCode
		case "1"
			msgText = "Please enter a valid email address to send this report to.<br>&nbsp;"
		case "2"
			msgText = "The report has been emailed to " & singleEmail & " <font color='#009900'>successfully</font>.<br>&nbsp;"
		case else
			msgText = ""
	end select

'	+++++	Display message text if needed
	if msgText <> "" then
		Response.Write("</td></tr>")
		call displayMsg(msgText) ' functions_extras
		Response.Write("<tr><td colspan='" & colSpan & "' align='center'>" & chr(10))
	end if
	
'	set rsDB = Nothing
	
	if autoCreate then ' do automated task 
'		+++++	Assemble page to email
		autoEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & reportPageTitle & completeReportPage & getBlockHtmlFooter()
'		Response.Write ( autoEmailMessage )

'		+++++	Email copy of report to the site admin
	'	call sendEmail(application("adminEmail"), makeValidEmail(singleEmail),singleEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
'		call sendEmail(application("mainEmail"), makeValidEmail(singleEmail),singleEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
'		call sendEmail("hfraschetti@earthlink.net", Application("adminEmail"),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting

		if task = "current" then ' leader requested single email
'			+++++	Email report to single email address
			msgCode = 1
			if not isNull(parseEmail(leaderEmail)) then
				if sendEmail(leaderEmail,Application("companyName")&"<"&Application("mainEmail")&">",singleEmailSubject,autoEmailMessage,0) then msgCode = 2 ' report emailed ' ssi/functions_formatting
	
		'		call sendEmail(application("adminEmail"), leaderEmail,autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
				if msgCode = 2 then Response.Redirect("group_menu.asp?msgCode=1&gc=" & groupCode)
			end if
		end if
		
		Response.Write("Group " & groupCode & " summary report created") ' scheduled task run response message

		else ' display page in browser with extra report options 
			Response.Write(reportPageTitle & completeReportPage & getBlockCrLfHtml(colSpan))
			
			if Request.QueryString("type") <> "print" then ' display 'printer friendly' link
'				Response.Write(getBlockHtmlOpenTable(emailTableWidth,"fontMed") & reportFormOpenHtml & formOptionsHtml & emailFormHtml & reportFormCloseHtml & getBlockHtmlCloseTable())
'				Response.Write(getBlockHtmlOpenTable(emailTableWidth,"fontMed") & reportFormOpenHtml & emailFormHtml & reportFormCloseHtml & getBlockHtmlCloseTable())
				Response.Write(getBlockHtmlOpenTable(emailTableWidth,"fontMed") & reportFormOpenHtml & reportFormCloseHtml & getBlockHtmlCloseTable())
%>
<!--				<div align="center"><a href="<%=frameName%>.asp?type=print&amp;gc=<%=groupCode%>" target="_blank"><img src="../images/system/icon_printer_friendly.png" border="0"></a></div>-->
<%
			end if
%>

<%
	end if
	
%>
	</td>
  </tr>
</table>	
	
</div>
        </div>                      

		<% if Request.QueryString("type") <> "print" then %>
  			<div id="tabs-3">
            <table style="width:80%;" align="center";>
<%
'if groupTypeID = 2 then ' focus group, graph system under development as of 6/5/2008
'	Response.Write("<tr><td colspan='" & colSpan & "'>The graphing system for 360&deg; feedback groups will be available soon.</td></tr>" & chr(10))
%>
<!--
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>" align="center">
	<table class="fontMed" width="100%" border="0" cellpadding="0" cellspacing="0">
	  <tr>
		<td align="center" width="50" bgColor="#9999cc" valign="middle" class="imageStyle1"><a href="?search=yes&amp;searchFilter=13R"></a><img src="../images/text_360.gif" border="0" WIDTH="18" HEIGHT="80"></td>
		<td align="center"><%=graphLinkHtml("13G",asiCount,0)%></td>
		<td align="center"><%=graphLinkHtml("13M",asiCountM,0)%></td>
		<td align="center"><%=graphLinkHtml("13F",asiCountF,0)%></td>
		<td align="center"><%=graphLinkHtml("13MF",mfCount,0)%></td>
	  </tr>
	</table>
	</td>
  </tr>
 -->
<%
'else ' display the graphing links
	
if asiCount > 0 then
	mfCount = asiCountM
	if asiCountM > asiCountF then mfCount = asiCountF ' use lowest male or female count
%>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>" align="center">
	<table class="fontMed" width="100%" border="0" cellpadding="0" cellspacing="0">
	  <tr>
		<td align="center" width="50" bgColor="#9999cc" valign="middle" class="imageStyle1"><a href="?search=yes&amp;searchFilter=13R"></a><img src="../images/text_asi.gif" border="0" WIDTH="18" HEIGHT="80"></td>
		<td align="center"><%=graphLinkHtml("13G",asiCount,0)%></td>
		<td align="center"><%=graphLinkHtml("13M",asiCountM,0)%></td>
		<td align="center"><%=graphLinkHtml("13F",asiCountF,0)%></td>
		<td align="center"><%=graphLinkHtml("13MF",mfCount,0)%></td>
	  </tr>
	</table>
	</td>
  </tr>
  
<%
end if
if aspAsiCount > 0 then
	amfCount = aspAsiCountM
	if aspAsiCountM > aspAsiCountF then amfCount = aspAsiCountF ' use lowest male or female count
%>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>" align="center">
	<table class="fontMed" width="100%" border="0" cellpadding="0" cellspacing="0">
	  <tr>
		<td align="center" width="50" bgColor="#9999cc" valign="middle" class="imageStyle1"><a href="?search=yes&amp;searchFilter=13AR"></a><img src="../images/text_asp_asi.gif" border="0" WIDTH="18" HEIGHT="80"></td>
		<td align="center"><%=graphLinkHtml("13AG",aspAsiCount,0)%></td>
		<td align="center"><%=graphLinkHtml("13AM",aspAsiCountM,0)%></td>
		<td align="center"><%=graphLinkHtml("13AF",aspAsiCountF,0)%></td>
		<td align="center"><%=graphLinkHtml("13AMF",amfCount,0)%></td>
	  </tr>
	</table>
	</td>
  </tr>
  
<%
end if
%>
<%
if oasiCount > 0 then
%>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>" align="center">
	<table class="fontMed" width="100%" border="0" cellpadding="0" cellspacing="0">
	  <tr>
		<td align="center" width="50" bgColor="#99ff99" valign="middle" class="imageStyle1"><a href="?search=yes&amp;searchFilter=13O"></a><img src="../images/text_oasi.gif" border="0" WIDTH="18" HEIGHT="80"></td>
		<td align="center"><%=graphLinkHtml("13GO",oasiCount,0)%></td>
		<td align="center"><img src='../images/spacer.gif' width='100' height='93'></td>
		<td align="center"><img src='../images/spacer.gif' width='100' height='93'></td>
		<td align="center"><img src='../images/spacer.gif' width='100' height='93'></td>
	  </tr>
	</table>
	</td>
  </tr>
  
<%
end if
if aspOasiCount > 0 then
%>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>" align="center">
	<table class="fontMed" width="100%" border="0" cellpadding="0" cellspacing="0">
	  <tr>
		<td align="center" width="50" bgColor="#99ff99" valign="middle" class="imageStyle1"><a href="?search=yes&amp;searchFilter=13AO"></a><img src="../images/text_asp_oasi.gif" border="0" WIDTH="18" HEIGHT="80"></td>
		<td align="center"><%=graphLinkHtml("13AGO",aspOasiCount,0)%></td>
		<td align="center"><img src='../images/spacer.gif' width='100' height='93'></td>
		<td align="center"><img src='../images/spacer.gif' width='100' height='93'></td>
		<td align="center"><img src='../images/spacer.gif' width='100' height='93'></td>
	  </tr>
	</table>
	</td>
  </tr>
  
<%
end if
%>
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
if oasiCount > 0 and asiCount > 0 then
%>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>" align="center">
	<table class="fontMed" width="100%" border="0" cellpadding="0" cellspacing="0">
	  <tr>
		<td align="center" width="50" background="../images/background_asi_oasi.gif" valign="middle" class="imageStyle1"><img src="../images/text_asi.gif" border="0" WIDTH="18" HEIGHT="80"><img src="../images/text_oasi.gif" border="0" WIDTH="18" HEIGHT="80"></td>
		<td align="center"><%=graphLinkHtml("13ROO",asiCount,0)%></td>
		<td align="center"><%=graphLinkHtml("13MOO",asiCountM,0)%></td>
		<td align="center"><%=graphLinkHtml("13FOO",asiCountF,0)%></td>
		<td align="center"><img src='../images/spacer.gif' width='100' height='93'></td>
	  </tr>
	</table>
	</td>
  </tr>
  
<%
end if
if aspOasiCount > 0 and aspAsiCount > 0 then
%>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>" align="center">
	<table class="fontMed" width="100%" border="0" cellpadding="0" cellspacing="0">
	  <tr>
		<td align="center" width="50" background="../images/background_asi_oasi.gif" valign="middle" class="imageStyle1"><img src="../images/text_asp_asi.gif" border="0" WIDTH="18" HEIGHT="80"><img src="../images/text_asp_oasi.gif" border="0" WIDTH="18" HEIGHT="80"></td>
		<td align="center"><%=graphLinkHtml("13AROO",aspAsiCount,0)%></td>
		<td align="center"><%=graphLinkHtml("13AMOO",aspAsiCountM,0)%></td>
		<td align="center"><%=graphLinkHtml("13AFOO",aspAsiCountF,0)%></td>
		<td align="center"><img src='../images/spacer.gif' width='100' height='93'></td>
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
		
		extraGraphLinkHtml = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & rsDB("ID") & "A' class='linkSmall'>"
		extraGraphLinkHtml = extraGraphLinkHtml & "<img src='../images/graph_sample_asset.gif' class='imageStyle1' border='0'>"
		extraGraphLinkHtml = extraGraphLinkHtml & "<br>" & assetTitle & "</a>"
		
		
%>
		  <tr>
			<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
		  </tr>
		  <tr>
			<td colspan="<%=colSpan%>" align="center">
			<table class="fontMed" width="100%" border="0" cellpadding="0" cellspacing="0">
			  <tr>
				<td align="center" width="50" bgColor="#ffcc99" valign="middle" class="imageStyle1"><a href="?search=yes&amp;searchFilter=13O"></a><img src="../images/text_asset.gif" border="0" WIDTH="18" HEIGHT="80"></td>
				<td width='<%=(tableWidth-50) / 4%>' align="center"><img src='../images/spacer.gif' width='1' height='93'><%=extraGraphLinkHtml%></td>
				<td width='<%=(tableWidth-50) / 4%>' align="center"><%=graphLinkHtml("13SAM",asiCountM,rsDB("ID"))%></td>
				<td width='<%=(tableWidth-50) / 4%>' align="center"><%=graphLinkHtml("13SAF",asiCountF,rsDB("ID"))%></td>
				<td width='<%=(tableWidth-50) / 4%>' align="center"><img src='../images/spacer.gif' width='100' height='93'></td>
			  </tr>
			</table>
			</td>
		  </tr>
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
		
		extraGraphLinkHtml = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & rsDB("ID") & "TA' class='linkSmall'>"
		extraGraphLinkHtml = extraGraphLinkHtml & "<img src='../images/graph_sample_asset.gif' class='imageStyle1' border='0'>"
		extraGraphLinkHtml = extraGraphLinkHtml & "<br>" & assetTitle & "</a>"
		
		
%>
		  <tr>
			<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
		  </tr>
		  <tr>
			<td colspan="<%=colSpan%>" align="center">
			<table class="fontMed" width="100%" border="0" cellpadding="0" cellspacing="0">
			  <tr>
				<td align="center" width="50" bgColor="#ffcc99" valign="middle" class="imageStyle1"><a href="?search=yes&amp;searchFilter=13TA"></a><img src="../images/text_asset.gif" border="0" WIDTH="18" HEIGHT="80"></td>
				<td width='<%=(tableWidth-50) / 4%>' align="center"><img src='../images/spacer.gif' width='1' height='93'><%=extraGraphLinkHtml%></td>
				<td width='<%=(tableWidth-50) / 4%>' align="center"><%=graphLinkHtml("13SAM",asiCountM,rsDB("ID"))%></td>
				<td width='<%=(tableWidth-50) / 4%>' align="center"><%=graphLinkHtml("13SAF",asiCountF,rsDB("ID"))%></td>
				<td width='<%=(tableWidth-50) / 4%>' align="center"><img src='../images/spacer.gif' width='100' height='93'></td>
			  </tr>
			</table>
			</td>
		  </tr>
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
		
		extraGraphLinkHtml = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & rsDB("ID") & "PA' class='linkSmall'>"
		extraGraphLinkHtml = extraGraphLinkHtml & "<img src='../images/graph_sample_asset.gif' class='imageStyle1' border='0'>"
		extraGraphLinkHtml = extraGraphLinkHtml & "<br>" & assetTitle & "</a>"
		
		
%>
		  <tr>
			<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
		  </tr>
		  <tr>
			<td colspan="<%=colSpan%>" align="center">
			<table class="fontMed" width="100%" border="0" cellpadding="0" cellspacing="0">
			  <tr>
				<td align="center" width="50" bgColor="#ffcc99" valign="middle" class="imageStyle1"><a href="?search=yes&amp;searchFilter=13PA"></a><img src="../images/text_asset.gif" border="0" WIDTH="18" HEIGHT="80"></td>
				<td width='<%=(tableWidth-50) / 4%>' align="center"><img src='../images/spacer.gif' width='1' height='93'><%=extraGraphLinkHtml%></td>
				<td width='<%=(tableWidth-50) / 4%>' align="center"><%=graphLinkHtml("13SAM",asiCountM,rsDB("ID"))%></td>
				<td width='<%=(tableWidth-50) / 4%>' align="center"><%=graphLinkHtml("13SAF",asiCountF,rsDB("ID"))%></td>
				<td width='<%=(tableWidth-50) / 4%>' align="center"><img src='../images/spacer.gif' width='100' height='93'></td>
			  </tr>
			</table>
			</td>
		  </tr>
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
		
		extraGraphLinkHtml = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & rsDB("compositeID") & "C' class='linkSmall'>"
		extraGraphLinkHtml = extraGraphLinkHtml & "<img src='../images/graph_sample_dbcomp.gif' class='imageStyle1' border='0'>"
		extraGraphLinkHtml = extraGraphLinkHtml & "<br>" & compTitle & "</a>"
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
'end if

end if ' display the graphing links

%>
</table>
        </div>
<div id="tabs-4">
<h3>Automatically email information to group #<%=groupCode%> leader <%=leaderName%> at <%=leaderEmail%>.</h3>
<iframe scrolling="yes" src="group_tools2.asp?task=autoEmails" style="width:770px; height:500px; margin:auto; border:none;" align="middle" ></iframe>

</div>
        <% 'end if%>
</div>
<br /><br />

    
<div id="emailReportDiv" style="display:none;">
<%
response.Write(emailFormHtml)
%>
</div>
<a href="#0" class="cd-top">Top</a>
<script language="JavaScript">
jQuery(document).ready(function($){
	// browser window scroll (in pixels) after which the "back to top" link is shown
	var offset = 300,
		//browser window scroll (in pixels) after which the "back to top" link opacity is reduced
		offset_opacity = 1200,
		//duration of the top scrolling animation (in ms)
		scroll_top_duration = 700,
		//grab the "back to top" link
		$back_to_top = $('.cd-top');

	//hide or show the "back to top" link
	$(window).scroll(function(){
		( $(this).scrollTop() > offset ) ? $back_to_top.addClass('cd-is-visible') : $back_to_top.removeClass('cd-is-visible cd-fade-out');
		if( $(this).scrollTop() > offset_opacity ) { 
			$back_to_top.addClass('cd-fade-out');
		}
	});

	//smooth scroll to top
	$back_to_top.on('click', function(event){
		event.preventDefault();
		$('body,html').animate({
			scrollTop: 0 ,
		 	}, scroll_top_duration
		);
	});

});
</script>
<!--#include virtual='/ssi/footer_admin.asp'-->
<script type="application/javascript">
//adjust inventory element data so it aligns with rest of page
//var myElements = document.querySelectorAll(".tableStyle2a");
//if (myElements && myElements.length > 2 && myElements[2]) { //inventory element data only
//	myElements[2].style.paddingLeft = '19px';
//}
</script>

</body>
</html>
<%
	function showOnePlace(value) ' turns 5 into 5.0
		if value = "" or isNull(value) then value = 0
		if isNumeric(value) then showOnePlace = formatNumber(value,1,-1,0)
	end function
	
	function createBlock(subLblVersion,subTableWidth,subColSpan)
		emailWidth=subTableWidth-440
		emailCharWidth = cint(emailWidth/7)
		createBlock = "<tr>" & chr(10)
		createBlock = createBlock & "<td width='60'><img src='../images/spacer.gif' height='2' width='60'></td>" & chr(10)
		createBlock = createBlock & "<td width='50'><img src='../images/spacer.gif' height='2' width='50'></td>" & chr(10)
		createBlock = createBlock & "<td width='180'><img src='../images/spacer.gif' height='2' width='180'></td>" & chr(10)
		createBlock = createBlock & "<td width='" & emailWidth & "'><img src='../images/spacer.gif' height='2' width='" & emailWidth & "'></td>" & chr(10)
		createBlock = createBlock & "<td width='90'><img src='../images/spacer.gif' height='2' width='90'></td>" & chr(10)
		createBlock = createBlock & "<td width='20'><img src='../images/spacer.gif' height='2' width='20'></td>" & chr(10)
		createBlock = createBlock & "<td width='20'><img src='../images/spacer.gif' height='2' width='20'></td></tr>" & chr(10)
		createBlock = createBlock & "</tr>" & chr(10)
		
		rCount = 0
		mCount = 0
		fCount = 0
		uCount = 0
			
		select case subLblVersion
			case "13R"
				lblTypeCode = "" ' used in fullNameLink group_user_edit.asp
				inventoryColor = "#0c72dc" ' Use an ASI as the default
				lblInitials = "ASI"
				iconInitials = "ASI"
				lblText = "Individual Inventory (ASI)"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.phoneNum "
				fromSQL = "FROM (instruments.contact INNER JOIN instruments.demog ON contact.ID = demog.ID) INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13R' AND activeRecord=1"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, instConn, 0,1

				case "13AR"
				lblTypeCode = "" ' used in fullNameLink group_user_edit.asp
				'inventoryColor = "#9999cc" ' Use an ASI as the default
				inventoryColor = "#86b9ee" ' Use an A-ASI as the default
				lblInitials = "A-ASI"
				iconInitials = "ASP_ASI"
				lblText = "Aspirational Individual Inventory (A-ASI)"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.phoneNum "
				fromSQL = "FROM (instruments.contact INNER JOIN instruments.demog ON contact.ID = demog.ID) INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13AR' AND activeRecord=1"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, instConn, 0,1
				
			case "13O"
				lblTypeCode = "" ' used in fullNameLink group_user_edit.asp
				inventoryColor = "#99ff99"
				lblInitials = "OASI"
				iconInitials = "OASI"
				lblText = "Organizational Inventory (OASI)"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.phoneNum "
				fromSQL = "FROM (instruments.contact INNER JOIN instruments.demog ON contact.ID = demog.ID) INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13O' AND activeRecord=1"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, instConn, 0,1
				
			case "13AO"
				lblTypeCode = "" ' used in fullNameLink group_user_edit.asp
				'inventoryColor = "#99ff99" 'OASI
				inventoryColor = "#99ff99"
				lblInitials = "A-OASI"
				iconInitials = "ASP_OASI"
				lblText = "Aspirational Organizational Inventory (A-OASI)"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.phoneNum "
				fromSQL = "FROM (instruments.contact INNER JOIN instruments.demog ON contact.ID = demog.ID) INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13AO' AND activeRecord=1"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, instConn, 0,1
	
			case "13E"
				lblTypeCode = "" ' used in fullNameLink group_user_edit.asp
				inventoryColor = application("graphColor360")
				lblInitials = "Evaluator"
				iconInitials = "Evaluator"
				lblText = "Evaluator Inventory (13EM/13EF)"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.phoneNum "
				fromSQL = "FROM (instruments.contact INNER JOIN instruments.demog ON contact.ID = demog.ID) INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND (lblVersion = '13EM' OR lblVersion = '13EF') AND activeRecord=1"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, instConn, 0,1
	
			case "13AE"
				lblTypeCode = "" ' used in fullNameLink group_user_edit.asp
				'inventoryColor = application("graphColor360")
				inventoryColor = application("graphColor360")
				lblInitials = "A-Evaluator"
				iconInitials = "Evaluator"
				lblText = "Aspirational Evaluator Inventory (13AEM/13AEF)"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.phoneNum "
				fromSQL = "FROM (instruments.contact INNER JOIN instruments.demog ON contact.ID = demog.ID) INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND (lblVersion = '13AEM' OR lblVersion = '13AEF') AND activeRecord=1"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, instConn, 0,1
			
			case "13A"
				lblTypeCode = "A" ' used in fullNameLink group_user_edit.asp
				inventoryColor = "#ffcc99"
				lblInitials = "ASSET"
				iconInitials = "ASSET"
				lblText = "Situational Evaluation Technique (ASSET)"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.assetTitle, contact.email, userInfo.phoneNum "
				fromSQL = "FROM asset.contact INNER JOIN asset.userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13A' AND activeRecord=1"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, assetConn, 0,1
			
			case "13TA"
				lblTypeCode = "TA" ' used in fullNameLink group_user_edit.asp
				inventoryColor = "#ffcc99"
				lblInitials = "ASSET"
				iconInitials = "ASSET"
				lblText = "Situational Evaluation Technique (ASSET-T)"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.assetTitle, contact.email, userInfo.phoneNum "
				fromSQL = "FROM asset.contact INNER JOIN asset.userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13TA' AND activeRecord=1"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, assetConn, 0,1
			
			case "13PA"
				lblTypeCode = "PA" ' used in fullNameLink group_user_edit.asp
				inventoryColor = "#ffcc99"
				lblInitials = "ASSET"
				iconInitials = "ASSET"
				lblText = "Situational Evaluation Technique (ASSET-P)"
				selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName, contact.lblDate, contact.assetTitle, contact.email, userInfo.phoneNum "
				fromSQL = "FROM asset.contact INNER JOIN asset.userInfo ON contact.ID = userInfo.ID "
				whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13PA' AND activeRecord=1"
				SQL = selectSQL & fromSQL & whereSQL & orderBy
				rsDB.Open SQL, assetConn, 0,1
					
			case "13C"
				lblTypeCode = "C" ' used in fullNameLink group_user_edit.asp
				inventoryColor = "#999999"
				lblInitials = "Composite"
				iconInitials = "Composite"
				lblText = "Database Composite"
				selectSQL = "SELECT composites.lblVersion, composites.activeRecord, composites.compositeID, composites.title, composites.dateAdded AS lblDate "', composites.phoneNum "
				fromSQL = "FROM composites.composites "
				whereSQL = "WHERE composites.groupCode=" & groupCode & " AND lblVersion = '13C' AND activeRecord=1"
				SQL = selectSQL & fromSQL & whereSQL & " ORDER BY dateAdded DESC" ' orderBy
				rsDB.Open SQL, comConn, 0,1
				
			case else
'				Error
			
		end select
		
		if not rsDB.EOF and not rsDB.BOF then ' records found
			lblVersion = rsDB("lblVersion") ' 13R (ASI), 13O (OASI), 13A ASSET, 13F,13M,13G, 13FO, 13MO, 13GO, 13C db comp.
			
			rowFormat = "tableFont"
			while not rsDB.EOF ' display records
				emailLink = "&nbsp;"
				phoneNum = "&nbsp;"
				lblDate = setDate(rsDB("lblDate"))
			
				if lblVersion = "13C" then 
					ID = rsDB("compositeID")
					fullName = rsDB("title")
					personalPrivacy = false ' default for composites
					else
						ID = rsDB("ID")
						firstName = rsDB("firstName")
						lastName = rsDB("lastName")
						if not isNull(lastName) then lastNameSan=Replace(lastName, "'", "") 'handle escaped URL single quotes

						if isNull(firstName) and isNull(lastName) then firstName = "No name on file"
						fullName = firstName & "&nbsp;" & lastName
						if sortBy = "lastName" then fullName = lastName & ", " & firstName
						
						email = rsDB("email")
						if email <> "" and not isNull(email) and email <> " " then
							emailDisplay = email
							if len(emailDisplay) > emailCharWidth then emailDisplay = left(email,emailCharWidth-1) & ".."
							emailLink = "<a href='mailto:" & email & "?subject=The Achieving Styles Inventory' class='tableLink'>" & emailDisplay & "</a>"
						end if
						phoneNum = rsDB("phoneNum")
						
						personalPrivacy = rsDB("personalPrivacy")						
				end if
				
				if len(fullName) > 38 then fullName = left(fullName,37) & ".."
				if not(CBool(rsDB("activeRecord"))) then fullName = "<strike>" & fullName & "</strike>"
				'fullNameLink = "<a href='group_user_edit.asp?ID=" & ID & lblTypeCode & "' class='tableLink'>" & fullName & "</a>"
				
				'show data in admin screen
				if personalPrivacy then
					if not(session("adminAccess")) then
						fullName = "<font color='" & personalPrivacyColor & "'>Participant requested privacy</font>"
						fullNameLink = fullName
						'if email <> "" and not isNull(email) and email <> " " then emailLink = "private"
						'if phoneNum <> "" and not isNull(phoneNum) and phoneNum <> " " then phoneNum = "private"
						emailLink = "private"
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
				
'				Response.Write("<br>lastName= " & lastName )
'				Response.Write("<br>urlencode= " & server.URLEncode(lastName) )
'				Response.Flush
			
'				Prepare display and link settings - use an ASI				
		'		recDisplay = "&nbsp;"
				graphLink = "&nbsp;"
				printLink = "&nbsp;"
				pdfLink = "&nbsp;"
				lblType = ""

				select case lblVersion ' update any links or images
					case "13A"
						fullName = rsDB("assetTitle")
						fullName = "<font color='#663300'>" & fullName & "</font>"
						
		'				recDisplay = "asset_edit.asp?ID=" & ID
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "A'><img src='" & getServerImageUrl() & "images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						printLink = "<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='" & getServerImageUrl() & "images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
						pdfLink = "<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='" & getServerImageUrl() & "images/system/icon_doctype_pdf.gif' width='18' height='18' alt='Create PDF of the narrative text and graph' border='0'></a>"
						lblType = "A"
					
					case "13TA"
						fullName = rsDB("assetTitle")
						fullName = "<font color='#663300'>" & fullName & "</font>"
						
		'				recDisplay = "asset_edit.asp?ID=" & ID
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "A'><img src='" & getServerImageUrl() & "images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						printLink = "<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='" & getServerImageUrl() & "images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
						pdfLink = "<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='" & getServerImageUrl() & "images/system/icon_doctype_pdf.gif' width='18' height='18' alt='Create PDF of the narrative text and graph' border='0'></a>"
						lblType = "TA"
					
					case "13PA"
						fullName = rsDB("assetTitle")
						fullName = "<font color='#663300'>" & fullName & "</font>"
						
		'				recDisplay = "asset_edit.asp?ID=" & ID
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "A'><img src='" & getServerImageUrl() & "images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						printLink = "<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='" & getServerImageUrl() & "images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
						pdfLink = "<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='" & getServerImageUrl() & "images/system/icon_doctype_pdf.gif' width='18' height='18' alt='Create PDF of the narrative text and graph' border='0'></a>"
						lblType = "PA"
					
					case "13C"
		'				recDisplay = "composites_db_edit.asp?compositeID=" & ID
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "C'><img src='" & getServerImageUrl() & "images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						printLink = "<a href='../instruments/results.asp?passLevel=dbCompResults&view=true&ID=" & ID & "&lastName=" & lastName & "'><img src='" & getServerImageUrl() & "images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
						pdfLink = "<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='" & getServerImageUrl() & "images/system/icon_doctype_pdf.gif' width='18' height='18' alt='Create PDF of the narrative text and graph' border='0'></a>"
						lblType = "C"
						
					case "13G","13F","13M","13GO","13FO","13MO"
						fullName = "<font color='#666666'>" & fullName & "</font>"
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ng=" & groupCode & "&lbl=" & lblVersion & "'><img src='" & getServerImageUrl() & "images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						pdfLink = "<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='" & getServerImageUrl() & "images/system/icon_doctype_pdf.gif' width='18' height='18' alt='Create PDF of the narrative text and graph' border='0'></a>"
						lblType = "C"
						
					case "13AG","13AF","13AM","13AGO","13AFO","13AMO"
						fullName = "<font color='#666666'>" & fullName & "</font>"
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ng=" & groupCode & "&lbl=" & lblVersion & "'><img src='" & getServerImageUrl() & "images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						pdfLink = "<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='" & getServerImageUrl() & "images/system/icon_doctype_pdf.gif' width='18' height='18' alt='Create PDF of the narrative text and graph' border='0'></a>"
						lblType = "C"
					
					case "13EG","13EF"
			'			fullName = "<font color='#666666'>" & fullName & "</font>"
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='" & getServerImageUrl() & "images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						lblType = "E"
					
			'			subGraphVersion = "Group Evaluator Composite"
			'			extraWhereSql = " AND (lblVersion='13EM' OR lblVersion='13EF')" ' calculate composite
			'			subPrintIcon = "&nbsp;"
					
					case "13AEG","13AEF"
			'			fullName = "<font color='#666666'>" & fullName & "</font>"
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='" & getServerImageUrl() & "images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
						lblType = "E"
					
			'			subGraphVersion = "Group Evaluator Composite"
			'			extraWhereSql = " AND (lblVersion='13EM' OR lblVersion='13EF')" ' calculate composite
			'			subPrintIcon = "&nbsp;"
			
					case "13O"
'						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "A'><img src='" & getServerImageUrl() & "images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
				'		graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='" & getServerImageUrl() & "images/system/icon_system_oasi.gif' width='18' height='18' border='0'></a>"
		'				recDisplay = "inventory_display.asp?ID=" & ID
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13o_male.gif' width='18' height='18' border='0'></a>" ' male
						if theSex = "F" then graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13o_female.gif' width='18' height='18' border='0'></a>" ' female
						printLink = "<a href='../instruments/results.asp?passLevel=results&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='" & getServerImageUrl() & "images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
			
					case "13AO"
'						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "A'><img src='" & getServerImageUrl() & "images/system/icon_graph_" & lCase(lblVersion) & ".gif' width='18' height='18' border='0'></a>"
				'		graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='" & getServerImageUrl() & "images/system/icon_system_oasi.gif' width='18' height='18' border='0'></a>"
		'				recDisplay = "inventory_display.asp?ID=" & ID
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13o_male.gif' width='18' height='18' border='0'></a>" ' male
						if theSex = "F" then graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13o_female.gif' width='18' height='18' border='0'></a>" ' female
						printLink = "<a href='../instruments/results.asp?passLevel=results&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='" & getServerImageUrl() & "images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
						pdfLink = "<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='" & getServerImageUrl() & "images/system/icon_doctype_pdf.gif' width='18' height='18' alt='Create PDF of the narrative text and graph' border='0'></a>"
				
					case "13AR"
		'				recDisplay = "inventory_display.asp?ID=" & ID
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_male.gif' width='18' height='18' border='0'></a>" ' male
						if theSex = "F" then graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_female.gif' width='18' height='18' border='0'></a>" ' female
						printLink = "<a href='../instruments/results.asp?passLevel=results&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='" & getServerImageUrl() & "images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
						pdfLink = "<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='" & getServerImageUrl() & "images/system/icon_doctype_pdf.gif' width='18' height='18' alt='Create PDF of the narrative text and graph' border='0'></a>"
				
					case else ' 13R
		'				recDisplay = "inventory_display.asp?ID=" & ID
						graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_male.gif' width='18' height='18' border='0'></a>" ' male
						if theSex = "F" then graphLink = "<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'><img src='../images/system/icon_graph_13r_female.gif' width='18' height='18' border='0'></a>" ' female
						printLink = "<a href='../instruments/results.asp?passLevel=results&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='" & getServerImageUrl() & "images/system/icon_print.gif' width='18' height='18' alt='Print the narrative text and graph' border='0'></a>"
						pdfLink = "<a href='../instruments/results.asp?passLevel=assetResults&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName) & "'><img src='" & getServerImageUrl() & "images/system/icon_doctype_pdf.gif' width='18' height='18' alt='Create PDF of the narrative text and graph' border='0'></a>"
				
				end select
				
				if not CBool(rsDB("activeRecord")) then fullName = "<strike>" & fullName & "</strike>"
				if personalPrivacy then
'					recDisplay = "&nbsp;"
					graphLink = "&nbsp;"
					printLink = "&nbsp;"
					pdfLink = "&nbsp;"
				end if
				
'				Do not display graph and print icons on emailed report, auto report, or if printer friendly version
				if emailReport or autoCreate or Request.QueryString("type") = "print" then
					graphLink = "&nbsp;"
					printLink = "&nbsp;"
					pdfLink = "&nbsp;"
				end if
				
'				+++++  Create list of records block
				createBlock = createBlock & "<tr class='" & rowFormat & "'>" & chr(10)
			'	createBlock = createBlock & "<td>" & ID & lblType & "</a>&nbsp;</td>" & chr(10)' ID
				createBlock = createBlock & "<td height='18' align='center'>" & lblDate & "</td>" & chr(10)' date
				createBlock = createBlock & "<td>&nbsp;&nbsp;" & theSex & theAge & "</td>" & chr(10)' sex / age
			'	createBlock = createBlock & "<td>" & comEdu & "&nbsp;&nbsp;</td>" & chr(10)' education
				createBlock = createBlock & "<td>&nbsp;" & fullNameLink & "</td>" & chr(10)' name
				createBlock = createBlock & "<td>" & emailLink & "&nbsp;</td>" & chr(10)' email
				createBlock = createBlock & "<td align='center'>" & phoneNum & "&nbsp;</td>" & chr(10)' date
				createBlock = createBlock & "<td>" & graphLink & "</td>" & chr(10)' graph icon
				createBlock = createBlock & "<td>" & printLink & "</td>" & chr(10)' print
				createBlock = createBlock & "<td>" & pdfLink & "</td>" & chr(10)' pdf
				createBlock = createBlock & "</tr>" & chr(10)
				
				rsDB.MoveNext
				rCount = rCount + 1
				
				if rowFormat = "tableFont" then
					rowFormat = "tableFont2"
					else
						rowFormat = "tableFont"
				end if
			wend
			createBlock = createBlock & getBlockDivHtml(subTableWidth-20,subColSpan)
'			Add group count info to bottom of list of records
			createBlock = createBlock & "<tr><td colspan='" & subColSpan & "'>&nbsp;<font color='#663300'>" & formatS(rCount,lblInitials & " inventory is",lblInitials & " inventories are") & " in this group. (" & formatS(fCount,"female","females") & ", " & formatS(mCount,"male","males") & ", " & formatS(uCount,"undef.","undefs.") & ")</td></tr>" & chr(10)
		end if
		rsDB.Close
	
'		Prepare heading with counter for the top of the list of records
		subBlockHeading = getBlockHtmlOpenTable(subTableWidth,"tableFont")
'		subBlockHeading = getBlockCrLfHtml(subColSpan) & getBlockHtmlOpenTable(subTableWidth,"tableFont")
		subBlockHeading = subBlockHeading & "<tr class='heading1'>" & chr(10)
		subBlockHeading = subBlockHeading & "  <td class='tableStyle2aDiv' height='26' colspan='" & subColSpan-1 & "'>" & formatS(rCOunt,lblText & "&nbsp;Record",lblText & "&nbsp;Records") & "</td>" & chr(10)
		subBlockHeading = subBlockHeading & "  <td class='tableStyle2aDiv' align='right' width='80'><img src='" & getServerImageUrl() & "images/system/icon_system_" & lCase(iconInitials) & ".gif' width='18' height='18' border='0'></td>" & chr(10)
		subBlockHeading = subBlockHeading & "</tr>" & chr(10)
		subBlockHeading = subBlockHeading & getBlockHtmlCloseTable & chr(10)
		if rCount > 0 then
			frameSetup = getBlockHtmlOpenTable(subTableWidth,"tableFont")
			frameSetup = frameSetup & "<tr>" & chr(10)
			frameSetup = frameSetup & "  <td valign='middle' width='20' bgcolor='" & inventoryColor & "'><img src='" & getServerImageUrl() & "images/text_" & iconInitials & ".gif' border='0'></td>" & chr(10) ' colored column
			frameSetup = frameSetup & "  <td colspan='" & subColSpan & "' width='" & subTableWidth-20 & "'>" & chr(10)
			frameSetup = frameSetup & getBlockHtmlOpenTable(subTableWidth-20,"tableFont")'  <table class='tableFont' border='0' cellpadding='0' cellspacing='0' width='100%'>" & chr(10)
			frameSetup = frameSetup & createBlock & chr(10)
			frameSetup = frameSetup & getBlockHtmlCloseTable & chr(10)
			frameSetup = frameSetup & "  </td>" & chr(10)
			frameSetup = frameSetup & "</tr>" & chr(10)
			frameSetup = frameSetup & getBlockDivHtmlPlus1(subTableWidth,subColSpan)
			frameSetup = frameSetup & getBlockHtmlCloseTable & chr(10)
			createBlock = frameSetup
		end if
		
		createBlock = subBlockHeading & createBlock
	end function

%>

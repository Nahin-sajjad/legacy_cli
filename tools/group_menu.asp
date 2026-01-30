<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
%>

	<!--#include virtual='/ssi/dbconn.asp'-->

	<!--#include virtual='/ssi/functions_extras.asp'-->

	<!--#include virtual='/ssi/functions_record_display.asp'-->

	<!--#include virtual='/ssi/functions_formatting.asp'-->
	
	<!--#include virtual='/ssi/asi_record_display.asp'-->

<%
	set rsDB = Server.CreateObject("ADODB.RecordSet")
	set rsDBFocal = Server.CreateObject("ADODB.Recordset")

	if isNumeric(Request.QueryString("memberID")) and Request.QueryString("memberID") <> "" then
	'if isNumeric(Request.QueryString("gc")) and Request.QueryString("gc") <> "" then
'		Get the ID# of the group being selected and compare it to the currently
'		logged in member.  If passAccess is set allow admin access and set new memberID from group
		session("memberGroupCode") = cInt(Request.QueryString("gc"))
		'testGroupID = getMemberIDfromGroupCode(session("memberGroupCode")) ' functions_extras
		testGroupID = Request.QueryString("memberID")

		if testGroupID = session("memberID") or session("passAccess") then ' admin or leader of group
			session("memberID") = testGroupID ' set if this is an admin coming in
			session("memberName") = getAccountName(session("memberID")) ' set if this is an admin coming in
			session("memberAccess") = true ' set if this is an admin coming in
			session("accountType") = 2 ' set if this is an admin coming in ' group leader by default
			else ' access denied, will catch a leader trying to view a group not in their network
				set rsDB = nothing
				Response.Redirect("account_login.asp?task=logout")
		end if
		
		session("getRCGroupList") = getRCGroupList(session("memberID"))
		if session("passAccess") and Request.QueryString("task") = "full" then Response.Redirect("account_admin.asp")
	
	end if
	
	'Response.Redirect "reports_group_summary6.asp?gc=" & Request.QueryString("gc")
	Response.Redirect "reports_group_summary2.asp?gc=" & session("memberGroupCode")
	
'	if not session("memberAccess") then Response.Redirect("account_login.asp?task=logout")
	if not session("memberAccess") or session("accountType") <> 2 then Response.Redirect("account_login.asp?task=logout")

'	+++++	Define page vars
	frameName = "group_menu"
	extraWidth = 20
	tableWidth = 780 - extraWidth
	colSpan = 2

	pageTitle = "Group " & session("memberGroupCode") & " Details"
	basePageTitle = "<a href='account.asp' class='linkHeading'>CLI Certified Associates' Resource Center:</a>&nbsp;"
	
'	msgCode = Request.QueryString("msgCode")
	select case Request.QueryString("msgCode")
		case "1"
			msgText = "The The Group Status Report has been emailed <font color='#009900'>successfully</font>.<br>&nbsp;"
		case "2" ' group_spss
			msgText = "<font color='#990000'>There has been an error creating the SPSS file.</font><br>The group code was not valid. No actions were taken.<br>&nbsp;"
		case "3" ' group_spss
			msgText = "<font color='#990000'>There has been an error creating the SPSS file.</font><br>The inventory type selection was not valid. No actions were taken.<br>&nbsp;"
				
'			msgText(1) = "Your contact information has been updated <font color='#009900'>successfully</font>.<br>&nbsp;"
'			msgText(2) = "<font color='#990000'>There has been an error processing your order.</font><br>The order was not saved or received by " & Application("companyName") & ".  Please try again or " & application("webmasterLink") & " if the problem continues.</font><br>&nbsp;"
	end select
	
'	+++++	common html blocks
	iconCheck = "<img src='" & getServerImageUrl() & "images/system/icon_check.gif'>"
	iconEx = "<img src='" & getServerImageUrl() & "images/system/icon_ex.gif'>"
	if isNumeric(checkNull(session("memberGroupCode"),"num")) then ' recalculate that groups log count entries
		'add nonbinary 01172020
		rsDB.Open "SELECT info.groupCode, infoInfo.asiCount, infoInfo.asiCountM, infoInfo.asiCountF, infoInfo.asiCountN, infoInfo.asiCountU, infoInfo.oasiCount, infoInfo.assetCount, infoInfo.assetTaskCount, infoInfo.assetPosCount, infoinfo.asi360Count, infoinfo.asi360CountM, infoinfo.asi360CountF, infoinfo.asi360CountU, infoInfo.aspAsiCount, infoInfo.aspAsiCountM, infoInfo.aspAsiCountF, infoInfo.aspAsiCountU, infoInfo.aspOasiCount, infoinfo.aspAsi360Count, infoinfo.aspAsi360CountM, infoinfo.aspAsi360CountF, infoinfo.aspAsi360CountU FROM info INNER JOIN infoInfo ON info.logID = infoInfo.logID WHERE groupCode=" & session("memberGroupCode"), logConn,1,3
		if not rsDB.EOF then call setCount(session("memberGroupCode"),false) ' ../ssi/asi_record_display.asp
		rsDB.Close
	end if

	
'	+++++	Get Group info
'	SQL = "SELECT info.* FROM info WHERE groupCode=" & session("memberGroupCode")
	SQL = "SELECT info.*, infoInfo.*, assetInfo.* FROM (info INNER JOIN infoInfo ON info.logID = infoInfo.logID) LEFT JOIN assetInfo ON info.logID=assetInfo.logID WHERE groupCode=" & session("memberGroupCode")
'	Response.Write("<br>SQL=" & SQL )
	rsDB.Open SQL, logConn,1,1
	if not rsDB.bof and not rsDB.eof then
		groupName = rsDB("groupName")
	'	leaderName = getGroupLeaderName("",rsDB("ID"))
		leaderEmail = getGroupLeaderEmail(rsDB("ID"))
		
		activeRecord = rsDB("activeRecord") ' This record will be used by all admin area features
		
		dateCollected = rsDB("dateCollected")
		if not isDate(dateCollected) then dateCollected = "N/A"
		if isNull(dateCollected) then dateCollected = "N/A"
			
		dateClosed = rsDB("dateClosed")
		if not isDate(dateClosed) then dateClosed = "N/A"
		if isNull(dateClosed) then dateClosed = "N/A"
		if dateClosed = "N/A" and activeRecord then dateClosed = "<font color='#009900'>Currently open</font>"
			
		activeAsiHtml = ""
		activeAsi = rsDB("asiAllowed")
		if activeAsi then activeAsiHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> use the ASI Inventory online"
		
		activeOasiHtml = ""
		activeOasi = rsDB("oasiAllowed")
		if activeOasi then activeOasiHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> use the OASI Inventory online"
		
		activeAssetHtml = ""
		activeAsset = rsDB("assetAllowed")
		if activeAsset then activeAssetHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> use the ASSET Inventory online"
		
		activeTaskAssetHtml = ""
		activeTaskAsset = rsDB("assetTaskAllowed")
		if activeTaskAsset then activeTaskAssetHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> use the ASSET-T Inventory online"
		
		activePosAssetHtml = ""
		activePosAsset = rsDB("assetPosAllowed")
		if activePosAsset then activePosAssetHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> use the ASSET-P Inventory online"
			
		activeAspAsiHtml = ""
		activeAspAsi = rsDB("aspAsiAllowed")
		if activeAspAsi then activeAspAsiHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> use the A-ASI Inventory online"
		
		activeAspOasiHtml = ""
		activeAspOasi = rsDB("aspOasiAllowed")
		if activeAspOasi then activeAspOasiHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> use the A-OASI Inventory online"
			
		resultsAccessHtml = ""
		resultsAccess = rsDB("resultsAccess")
		if resultsAccess then resultsAccessHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> view their Inventory results online"
		
		asi360Users = rsDB("asi360Users")
		if not isNumeric(asi360Users) or asi360Users = "" then asi360Users = 0
		aspAsi360Users = rsDB("aspAsi360Users")
		if not isNumeric(aspAsi360Users) or aspAsi360Users = "" then aspAsi360Users = 0

		groupTypeID = rsDB("groupTypeID")
		if groupTypeID <> 2 then
			if asi360Users > 0 then groupTypeID = 2 'activeRecord false or true
		end if
		if groupTypeID <> 2 then
			if aspAsi360Users > 0 then groupTypeID = 2 'activeRecord false or true
		end if
		
		asiCount = rsDB("asiCount")
		asiCountM = rsDB("asiCountM")
		asiCountF = rsDB("asiCountF")
		'add nonbinary 01172020
		asiCountN = rsDB("asiCountN")
		asiCountU = rsDB("asiCountU")
		oasiCount = rsDB("oasiCount")
		assetCount = rsDB("assetCount")
		assetTaskCount = rsDB("assetTaskCount")
		assetPosCount = rsDB("assetPosCount")
		asi360Count = rsDB("asi360Count")
		asi360CountM = rsDB("asi360CountM")
		asi360CountF = rsDB("asi360CountF")
		asi360CountU = rsDB("asi360CountU")

		aspAsiCount = rsDB("aspAsiCount")
		aspAsiCountM = rsDB("aspAsiCountM")
		aspAsiCountF = rsDB("aspAsiCountF")
		aspAsiCountU = rsDB("aspAsiCountU")
		aspOasiCount = rsDB("aspOasiCount")
		aspAsi360Count = rsDB("aspAsi360Count")
		aspAsi360CountM = rsDB("aspAsi360CountM")
		aspAsi360CountF = rsDB("aspAsi360CountF")
		aspAsi360CountU = rsDB("aspAsi360CountU")
		
'		+++++	Get 360 focal group record count info
		evaluatorCount = 0
'		+++++	Get A-360 focal group record count info
		aspEvalCount = 0
		if groupTypeID = 2 then ' 360 feedback group
			if asi360Users > 0 then
	'			+++++	Get 360 focal group record count info
	'			evaluatorCount = getEvaluatorCount(session("memberGroupCode"),0) ' functions_extras
	'			-1 = not a 360 group, 0 = valid 360 feedback group; no evaluators, 1+ evaluator count
	'			Get evaluatorCountMale and evaluatorCountFemale
				evaluatorCountMale = getEvaluatorCount(groupCode,1) ' functions_extras
				evaluatorCountFemale = getEvaluatorCount(groupCode,2) ' functions_extras
				evaluatorCount = evaluatorCountMale + evaluatorCountFemale
			end if
			if aspAsi360Users > 0 then
	'			+++++	Get A-360 focal group record count info
	'			evaluatorCount = getEvaluatorCount(session("memberGroupCode"),0) ' functions_extras
	'			-1 = not a 360 group, 0 = valid 360 feedback group; no evaluators, 1+ evaluator count
	'			Get evaluatorCountMale and evaluatorCountFemale
				aspEvalCountMale = getAspEvaluatorCount(groupCode,1) ' functions_extras
				aspEvalCountFemale = getAspEvaluatorCount(groupCode,2) ' functions_extras
				aspEvalCount = aspEvalCountMale + aspEvalCountFemale
			end if
		end if
			
		asiUsers = rsDB("asiUsers") ' expected
		if not isNumeric(asiUsers) or asiUsers = "" then asiUsers = 0
		oasiUsers = rsDB("oasiUsers") ' expected
		if not isNumeric(oasiUsers) or oasiUsers = "" then oasiUsers = 0
		aspAsiUsers = rsDB("aspAsiUsers") ' expected
		if not isNumeric(aspAsiUsers) or aspAsiUsers = "" then aspAsiUsers = 0
		aspOasiUsers = rsDB("aspOasiUsers") ' expected
		if not isNumeric(aspOasiUsers) or aspOasiUsers = "" then aspOasiUsers = 0
		assetUsers = rsDB("assetUsers") ' expected
		if not isNumeric(assetUsers) or assetUsers = "" then assetUsers = 0
		assetTaskUsers = rsDB("assetTaskUsers") ' expected
		if not isNumeric(assetTaskUsers) or assetTaskUsers = "" then assetTaskUsers = 0
		assetPosUsers = rsDB("assetPosUsers") ' expected
		if not isNumeric(assetPosUsers) or assetPosUsers = "" then assetPosUsers = 0

'		get any asset comparison info from the log
		prevCompLblVer = rsDB("compLblVer")
		prevCompGroupCode = rsDB("compGroupCode")
		prevCompAssetID = rsDB("compAssetID")
		prevDemandCount = rsDB("compDemandCount")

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
	end if
	rsDB.Close
	
'	+++++	Assemble group log info html
	groupDateInfo = "<b>Date data collected:</b> " & dateCollected
	groupDateInfo = groupDateInfo & "<br><b>Date group closed:</b> " & dateClosed
	
	groupInfo = ""'<tr><td colspan='" & colSpan & "'>" & chr(10)
	if asiUsers > 0 or oasiUsers > 0 or assetUsers > 0 or assetTaskUsers > 0 or assetPosUsers > 0 or aspAsiUsers > 0 or aspOasiUsers > 0 then		
		groupInfo = groupInfo & "<br>&nbsp;<br><b>Expected participants:</b> " & formatS(asiUsers,"ASI","ASI's")
		groupInfo = groupInfo & ", " & formatS(oasiUsers,"OASI","OASI's")
		groupInfo = groupInfo & ", " & formatS(aspAsiUsers,"A-ASI","A-ASI's")
		groupInfo = groupInfo & ", " & formatS(aspOasiUsers,"A-OASI","A-OASI's")
		if assetUsers > 0 then
			groupInfo = groupInfo & ", " & formatS(assetUsers,"ASSET","ASSET's")
		end if
		spcs="&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
		spcs=spcs & "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
		groupInfo = groupInfo & "<br />" & spcs & " " & formatS(assetTaskUsers,"Asset-T","Asset-T's")
		groupInfo = groupInfo & ", " & formatS(assetPosUsers,"Asset-P","Asset-P's")
		if asi360Users > 0 or aspAsi360Users > 0 then
			groupInfo = groupInfo & ", " & formatS(asi360Users,"360","360's") & ", " & formatS(aspAsi360Users,"A-360","A-360's")
		end if
	end if
	'add nonbinary 01172020
	groupInfo = groupInfo & "<br><b>Actual participants:</b> " & formatS(asiCount,"ASI","ASI's") & " (" & asiCountM & "M|" & asiCountF & "F|" & asiCountN & "N|" & asiCountU & "U)"
	groupInfo = groupInfo & ", " & formatS(oasiCount,"OASI","OASI's")
	groupInfo = groupInfo & ", " & formatS(aspAsiCount,"A-ASI","A-ASI's") & " (" & aspAsiCountM & "M|" & aspAsiCountF & "F|" & aspAsiCountN & "N|" & aspAsiCountU & "U)"
	groupInfo = groupInfo & ", " & formatS(aspOasiCount,"A-OASI","A-OASI's")
	if assetCount > 0 then
		groupInfo = groupInfo & ", " & formatS(assetCount,"ASSET","ASSET's")
	end if
	spcs="&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
	spcs=spcs & "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
	groupInfo = groupInfo & "<br />" & spcs & " " & formatS(assetTaskCount,"Asset-T","Asset-T's")
	groupInfo = groupInfo & ", " & formatS(assetPosCount,"Asset-P","Asset-P's")
	if asi360Users > 0 or aspAsi360Users > 0 then
		groupInfo = groupInfo & ", " & formatS(asi360Count,"360","360's") & " (" & asi360CountM & "M|" & asi360CountF & "F|" & asi360CountU & "U)"
		groupInfo = groupInfo & ", " & formatS(aspAsi360Count,"A-360","A-360's") & " (" & aspAsi360CountM & "M|" & aspAsi360CountF & "F|" & aspAsi360CountU & "U)"
	end if
	
	'groupInfo = groupInfo & "<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;" 
	'groupInfo = groupInfo & "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;" 
	'groupInfo = groupInfo & "Total: " & formatS(asiCount+oasiCount+assetCount+assetTaskCount+assetPosCount+evaluatorCount,"Inventory","Inventories")

	'groupInfo = groupInfo & "<br>" & formatS(asiCount,"ASI","ASI's") & " (" & asiCountM & "M|" & asiCountF & "F|" & asiCountN & "N|" & asiCountU & "U)"
	'groupInfo = groupInfo & ", " & formatS(oasiCount,"OASI","OASI's")
	'groupInfo = groupInfo & ", " & formatS(assetCount,"ASSET","ASSET's")
	'if evaluatorCount > -1 then
	'	groupInfo = groupInfo & ", " & formatS(asi360Count,"360","360's") & " (" & asi360CountM & "M|" & asi360CountF & "F|" & asi360CountU & "U)"
	'end if
	'if evaluatorCount > -1 then groupInfo = groupInfo & ", " & formatS(evaluatorCount,"360","360's")
	'if asiUsers > 0 then groupInfo = groupInfo & " | Expected users: " & (asiUsers + oasiUsers + assetUsers)
	
	dim hlogID, haloEffect, haloOnOff, haloSubOnOff, haloEffectAsi, haloOnOffAsi, haloSubOnOffAsi
	groupCode = Request.QueryString("gc")
	SQL = "SELECT infoInfo.logID, infoInfo.haloEffect, haloEffectAsi FROM info INNER JOIN infoInfo ON info.logID = infoInfo.logID WHERE groupCode=" & groupCode
	rsDB.Open SQL,logConn,0,1
	if not rsDB.BOF and not rsDB.EOF then
		hlogID = rsDB("logID")
		haloEffect = rsDB("haloEffect")
		if isnull(haloEffect) or haloEffect="" then haloEffect="n"
		haloEffectAsi = rsDB("haloEffectAsi")
		if isnull(haloEffectAsi) or haloEffectAsi="" then haloEffectAsi="n"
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

	groupInfo = groupInfo & "<br>&nbsp;"
	if groupTypeID = 2 then
		if asi360Users > 0 then
			SQL = "select dateAdded, dateUpdated, invEmail, section1OK, section2OK, unemployed from userinvtmp where groupcode=" & groupCode & " and lblversion='13R'"
			rsDBFocal.Open SQL,instConn,0,1
			if not rsDBFocal.BOF and not rsDBFocal.EOF then
				dateAdded = rsDBFocal("dateAdded")
				dateUpdated = rsDBFocal("dateUpdated")
				invEmail = rsDBFocal("invEmail")
				unemployed = rsDBFocal("unemployed")
				section1OK = rsDBFocal("section1OK")
				section2OK = rsDBFocal("section2OK")
				if isNull(unemployed) and not section2OK then
					focalMsg = "Focal person started taking the assessment on <b>" & dateAdded & "</b> with email <b>" & invEmail & "</b>"
				else
					focalMsg = "Focal person completed the assessment on <b>" & dateUpdated & "</b> with email <b>" & invEmail & "</b>"
				end if
			else
				focalMsg = "Focal person has not started the assessment"
			end if
			rsDBFocal.close

			groupInfo = groupInfo & "<br><b>Focal Person username / password:</b> " & fpUserName & " / " & fpPassword
			groupInfo = groupInfo & "<br><b>Evaluator's username / password:</b> " & userName & " / " & password
			groupInfo = groupInfo & "<font color='#" & application("graphColor360") & "'>"
			groupInfo = groupInfo & "<br>" & focalMsg
			groupInfo = groupInfo & "</font>"
		end if
		if aspAsi360Users > 0 then
			SQL = "select dateAdded, dateUpdated, invEmail, section1OK, section2OK, unemployed from userinvtmp where groupcode=" & groupCode & " and lblversion='13AR'"
			rsDBFocal.Open SQL,instConn,0,1
			if not rsDBFocal.BOF and not rsDBFocal.EOF then
				dateAdded = rsDBFocal("dateAdded")
				dateUpdated = rsDBFocal("dateUpdated")
				invEmail = rsDBFocal("invEmail")
				unemployed = rsDBFocal("unemployed")
				section1OK = rsDBFocal("section1OK")
				section2OK = rsDBFocal("section2OK")
				if isNull(unemployed) and not section2OK then
					focalMsg = "Focal person started taking the assessment on <b>" & dateAdded & "</b> with email <b>" & invEmail & "</b>"
				else
					focalMsg = "Focal person completed the assessment on <b>" & dateUpdated & "</b> with email <b>" & invEmail & "</b>"
				end if
			else
				focalMsg = "Focal person has not started the assessment"
			end if
			rsDBFocal.close

			if asi360Users > 0 then groupInfo = groupInfo & "<br>&nbsp;"
			groupInfo = groupInfo & "<br><b>A-Focal Person username / password:</b> " & asiAsp360fpUserName & " / " & asiAsp360fpPassword
			groupInfo = groupInfo & "<br><b>A-Evaluator's username / password:</b> " & asiAsp360userName & " / " & asiAsp360password
			groupInfo = groupInfo & "<font color='#" & application("graphColor360") & "'>"
			groupInfo = groupInfo & "<br>" & focalMsg
			groupInfo = groupInfo & "</font>"
		end if
	else
		if asiUsers > 0 or oasiUsers > 0 then
			groupInfo = groupInfo & "<br><b>ASI / OASI Login username / password:</b> " & userName & " / " & password
		end if
		if aspOasiUsers > 0 or aspOasiUsers > 0 then
			groupInfo = groupInfo & "<br><b>A-ASI / A-OASI Login username / password:</b> " & aspasiuserName & " / " & aspasipassword
		end if
		if activeAsset then
			groupInfo = groupInfo & "<br><b>Asset Login username / password:</b> " & username & " / " & password
		end if
		if assetTaskUsers > 0 then
			groupInfo = groupInfo & "<br><b>Asset-T Login username / password:</b> " & assetTaskUsername & " / " & assetTaskPassword
		end if
		if assetPosUsers > 0 then
			groupInfo = groupInfo & "<br><b>Asset-P Login username / password:</b> " & assetPosUsername & " / " & assetPosPassword
		end if
	end if	
	groupInfo = groupInfo & "<br>&nbsp;"
	
	if activeAsiHtml <> "" then groupInfo = groupInfo & "<br>" & activeAsiHtml
	if activeOasiHtml <> "" then groupInfo = groupInfo & "<br>" & activeOasiHtml
	if activeAspAsiHtml <> "" then groupInfo = groupInfo & "<br>" & activeAspAsiHtml
	if activeAspOasiHtml <> "" then groupInfo = groupInfo & "<br>" & activeAspOasiHtml
	if activeAssetHtml <> "" then groupInfo = groupInfo & "<br>" & activeAssetHtml
	if activeTaskAssetHtml <> "" then groupInfo = groupInfo & "<br>" & activeTaskAssetHtml
	if activePosAssetHtml <> "" then groupInfo = groupInfo & "<br>" & activePosAssetHtml
	if resultsAccessHtml <> "" then groupInfo = groupInfo & "<br>" & resultsAccessHtml
'	groupInfo = groupInfo & "</td></tr>" & chr(10)
	
	'response.write "<br>hoo=" & haloOnOff & ", he=" & haloEffect & ", au=" & asiUsers & ", oau=" & oasiUsers
'	if (haloOnOff="on" or haloOnOff="off") and (haloEffect="y" or haloEffect="n") and (asiUsers > 0 and oasiUsers > 0) and groupTypeID <> 2 then
'		groupInfo = groupInfo & "<form method='post' action='" & frameName & ".asp?gc=" & groupCode & "' name='haloForm' id='haloForm'>" & chr(10)
'		groupInfo = groupInfo & "<br>Halo Effect Lockout is turned " & haloOnOff & "&nbsp;&nbsp;-&nbsp;&nbsp;<input type='submit' name='btnHaloOnOff' value='Turn" & haloSubOnOff & "'>" & chr(10)
'		groupInfo = groupInfo & "</form>"
'	end if
		
	pageIconHtml = "<img src='../images/system/icon_system_log.gif' width='18' height='18' border='0'>"

	minRecordCount = 3 ' Min. # of records needed to allow a composite to display
	
	function get360userCount(subGroupCode,subSex) ' subSex: 0=both, 1=males, 2=females
		get360userCount = -1 ' default error code
		if isNull(subGroupCode) or subGroupCode = "" then exit function
		
		select case subSex
			case "1" ' males
				subSqlWhere = " AND sex=1"
				
			case "2" ' females
				subSqlWhere = " AND sex=2"				
			
			case else ' both
				subSqlWhere = ""
				
		end select
		
		subSQL = "SELECT COUNT(contact.ID) AS recordsInGroup FROM contact INNER JOIN demog ON contact.ID=demog.ID WHERE (lblVersion='13EM' OR lblVersion='13EF') AND activeRecord=true AND groupCode=" & subGroupCode
		subSQL = subSQL & subSqlWhere	
'		Response.Write("<br>subSQL=" & subSQL)
		
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")		

		rsDBfunction.open subSQL, instConn,0,1
		if not rsDBfunction.eof then
			get360userCount = rsDBfunction("recordsInGroup")
			if get360userCount = "" or isNull(get360userCount) then get360userCount = 0
		end if
		
		rsDBfunction.close				
		set rsDBfunction = nothing
	end function
	
	
	function graphLinkHtml(subLblVer,subCount,subID)
		subGraphAllowed = true ' default always allow graph no matter how many records
		graphLinkHtml = "<a href='../" & application("graphFolder") & "/graph_setup.asp?lbl=" & subLblVer & "' class='linkMed'>"
		
		select case subLblVer
			case "13EG"
				graphVersion = "Evaluator Inventory (360&deg; ASI)"
				subImageName = "graph_sample_asi_group_comp.gif" ' make
				subLblType = "360" ' "Evaluator"
				subGraphAllowed = false
				
			case "13AEG"
				graphVersion = "Aspirational Evaluator Inventory (360&deg; ASI)"
				subImageName = "graph_sample_asi_group_comp.gif" ' make
				subLblType = "360" ' "Evaluator"
				subGraphAllowed = false
				
			case "13EM"
				graphVersion = "Male Evaluator graph (360&deg; ASI)"
				subImageName = "graph_sample_asi_male_comp.gif"
				subLblType = "Male 360"
				subGraphAllowed = false
				
			case "13AEM"
				graphVersion = "Male Aspirational Evaluator graph (360&deg; ASI)"
				subImageName = "graph_sample_asi_male_comp.gif"
				subLblType = "Male 360"
				subGraphAllowed = false
			
			case "13EF"
				graphVersion = "Female Evaluator graph (360&deg; ASI)"
				subImageName = "graph_sample_asi_female_comp.gif"
				subLblType = "Female 360"
				subGraphAllowed = false
			
			case "13AEF"
				graphVersion = "Female Aspirational Evaluator graph (360&deg; ASI)"
				subImageName = "graph_sample_asi_female_comp.gif"
				subLblType = "Female 360"
				subGraphAllowed = false
				
			case "13EMF"' overlay
				graphVersion = "Male / Female Evaluator Overlay graph (360&deg; ASI)"
				subImageName = "graph_sample_asi_m_f_overlay.gif"
				subLblType = "360"
				subGraphAllowed = false
				
			case "13AEMF"' overlay
				graphVersion = "Male / Female Aspirational Evaluator Overlay graph (360&deg; ASI)"
				subImageName = "graph_sample_asi_m_f_overlay.gif"
				subLblType = "360"
				subGraphAllowed = false
				
			case "13R"
				graphVersion = "Individual Inventory (ASI)"
				subImageName = "graph_sample_asi_group_comp.gif" ' make
				subLblType = "ASI"
				
			case "13AR"
				graphVersion = "Individual Aspirational Inventory (ASI)"
				subImageName = "graph_sample_asi_group_comp.gif" ' make
				subLblType = "A-ASI"
				
			case "13O"
				graphVersion = "Organizational Inventory (OASI)"
				subImageName = "graph_sample_oasi_group_comp.gif" ' make
				subLblType = "OASI"
				
			case "13AO"
				graphVersion = "Organizational Aspirational Inventory (OASI)"
				subImageName = "graph_sample_oasi_group_comp.gif" ' make
				subLblType = "A-OASI"
				
			case "13G"
				graphVersion = "Group Composite graph (ASI)"
				subImageName = "graph_sample_asi_group_comp.gif"
				subLblType = "ASI"
				subGraphAllowed = false
				
			case "13AG"
				graphVersion = "Aspirational Group Composite graph (ASI)"
				subImageName = "graph_sample_asi_group_comp.gif"
				subLblType = "A-ASI"
				subGraphAllowed = false
				
			case "13AGO"
				graphVersion = "Aspirational Group Composite graph (OASI)"
				subImageName = "graph_sample_asi_group_comp.gif"
				subLblType = "A-OASI"
				subGraphAllowed = false
				
			case "13M"
				graphVersion = "Male Composite graph (ASI)"
				subImageName = "graph_sample_asi_male_comp.gif"
				subLblType = "Male ASI"
				subGraphAllowed = false
				
			case "13AM"
				graphVersion = "Aspirational Male Composite graph (ASI)"
				subImageName = "graph_sample_asi_male_comp.gif"
				subLblType = "A-Male ASI"
				subGraphAllowed = false
			
			case "13F"
				graphVersion = "Female Composite graph (ASI)"
				subImageName = "graph_sample_asi_female_comp.gif"
				subLblType = "A-Female ASI"
				subGraphAllowed = false
			
			case "13AF"
				graphVersion = "Aspirational Female Composite graph (ASI)"
				subImageName = "graph_sample_asi_female_comp.gif"
				subLblType = "A-Female ASI"
				subGraphAllowed = false
			
			case "13GO"
				graphVersion = "Group Composite graph (OASI)"
				subImageName = "graph_sample_asi_group_comp.gif"
				subLblType = "OASI"
				subGraphAllowed = false
			
			case "13MO"
				graphVersion = "Male Composite graph (OASI)"
				subImageName = "graph_sample_asi_male_comp.gif"
				subLblType = "Male OASI"
				subGraphAllowed = false
				
			case "13FO"
				graphVersion = "Female Composite graph (OASI)"
				subImageName = "graph_sample_asi_female_comp.gif"
				subLblType = "Female OASI"
				subGraphAllowed = false
				
			case "13C"
				graphVersion = "Database Composite"
				subImageName = "graph_sample_dbcomp.gif"
				subLblType = "DBC"
				subGraphAllowed = false
				
			case "13CM"
				graphVersion = "Database Composite and Male Group Composite"
				subImageName = "graph_sample_dbcomp_male.gif"
				subLblType = "Male ASI"
				subGraphAllowed = false
				graphLinkHtml = "<a href='../" & application("graphFolder") & "/graph_setup.asp?subID=" & subID & "C&lbl=" & subLblVer & "' class='linkMed'>"
				
			case "13CF"
				graphVersion = "Database Composite and Female Group Composite"
				subImageName = "graph_sample_dbcomp_female.gif"
				subLblType = "Female ASI"
				subGraphAllowed = false
				graphLinkHtml = "<a href='../" & application("graphFolder") & "/graph_setup.asp?subID=" & subID & "C&lbl=" & subLblVer & "' class='linkMed'>"
						
			case "13A"
				graphVersion = "Situational Inventory (ASSET)"
				subImageName = "graph_sample_asset.gif"
				subLblType = "ASSET"
						
			case "13TA"
				graphVersion = "Situational Inventory (Asset-T)"
				subImageName = "graph_sample_asset.gif"
				subLblType = "ASSET"
						
			case "13PA"
				graphVersion = "Situational Inventory (Asset-P)"
				subImageName = "graph_sample_asset.gif"
				subLblType = "ASSET"
				
			case "13SAM"
				graphVersion = "Situational Inventory (ASSET) and Male Group Composite"
				subImageName = "graph_sample_asset_male.gif"
				subLblType = "Male ASI"
				subGraphAllowed = false
				graphLinkHtml = "<a href='../" & application("graphFolder") & "/graph_setup.asp?subID=" & subID & "A&lbl=" & subLblVer & "' class='linkMed'>"
		
			case "13SAF"
				graphVersion = "Situational Inventory (ASSET) and Female Group Composite"
				subImageName = "graph_sample_asset_female.gif"
				subLblType = "Female ASI"
				subGraphAllowed = false
				graphLinkHtml = "<a href='../" & application("graphFolder") & "/graph_setup.asp?subID=" & subID & "A&lbl=" & subLblVer & "' class='linkMed'>"
		
			case "13MF"' overlay
				graphVersion = "Male / Female Overlay graph (ASI)"
				subImageName = "graph_sample_asi_m_f_overlay.gif"
				subLblType = "ASI"
				subGraphAllowed = false
		'		
			case "13MFO" ' overlay
				graphVersion = "Male / Female Overlay graph (OASI)"
				subImageName = "graph_sample_asi_m_f_overlay.gif"
				subLblType = "OASI"
				subGraphAllowed = false
		
			case "13AMF"' overlay
				graphVersion = "Male / Female Overlay graph (ASI)"
				subImageName = "graph_sample_asi_m_f_overlay.gif"
				subLblType = "A-ASI"
				subGraphAllowed = false
		'		
			case "13AMFO" ' overlay
				graphVersion = "Male / Female Overlay graph (OASI)"
				subImageName = "graph_sample_asi_m_f_overlay.gif"
				subLblType = "A-OASI"
				subGraphAllowed = false
				
			case "13ROO"' overlay
				graphVersion = "ASI Group Composite / OASI Group Composite Overlay"
				subImageName = "graph_sample_asi_oasi_overlay.gif"
				subLblType = "ASI"
				subGraphAllowed = false
				
			case "13MOO"' overlay
				graphVersion = "OASI Group Composite / Male ASI's Overlay"
				subImageName = "graph_sample_oasi_male_overlay.gif"
				subLblType = "Male ASI"
				subGraphAllowed = false
				
			case "13FOO"' overlay
				graphVersion = "OASI Group Composite / Female ASI's Overlay"
				subImageName = "graph_sample_oasi_female_overlay.gif"
				subLblType = "Female ASI"
				subGraphAllowed = false
				
			case "13AROO"' overlay
				graphVersion = "ASI Group Composite / OASI Group Composite Overlay"
				subImageName = "graph_sample_asi_oasi_overlay.gif"
				subLblType = "A-ASI"
				subGraphAllowed = false
				
			case "13AMOO"' overlay
				graphVersion = "OASI Group Composite / Male ASI's Overlay"
				subImageName = "graph_sample_oasi_male_overlay.gif"
				subLblType = "Male A-ASI"
				subGraphAllowed = false
				
			case "13AFOO"' overlay
				graphVersion = "OASI Group Composite / Female ASI's Overlay"
				subImageName = "graph_sample_oasi_female_overlay.gif"
				subLblType = "Female A-ASI"
				subGraphAllowed = false
			end select

		if subCount < minRecordCount then ' not enough records
			if not subGraphAllowed then ' do not link and display X image
				graphLinkHtml = ""
				subImageName = replace(subImageName,".gif","_x.gif")
			end if
		end if

		'added logic when lblver not setup, therefore no image or lbl type
		if subImageName = "" then
			subImageName="spacer.gif"
			if subLblType = "" then subLblType=subLblVer
			graphLinkHtml = ""
			graphLinkHtml = graphLinkHtml & "<img src='../images/" & subImageName & "' height='93' width='100' class='imageStyle1' border='0'>"
		else
			graphLinkHtml = graphLinkHtml & "<img src='../images/" & subImageName & "' class='imageStyle1' border='0'>"
		end if
		graphLinkHtml = graphLinkHtml & "<br><b>" & formatS(subCount,subLblType,subLblType & "'s") & "</b><br></a>"
		'graphLinkHtml = graphLinkHtml & "<br><b>" & formatS(subCount,subLblType,subLblType & "'s") & "-" & subLblVer & "</b><br></a>" 'jw testing
			
	end function
	
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">
<link rel="stylesheet" href="../resource_center.css" type="text/css">

</head>

<body>


<div align="center" style="margin-top:10px;"><center>
<table class="tableStyle1i" width="<%=tableWidth+extraWidth%>" cellpadding="0" cellspacing="0">
  <tr>
    <td align="left" height="26"><%=basePageTitle%><%=pageTitle%></td>
    <td align="right"><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2i" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth+extraWidth%>">
   <!--begin inner frame open-->
  <tr>
	<td>
	<table class="fontMed" width="100%" border="0" cellpadding="0" cellspacing="0">
	<!--end inner frame open-->
<%
	call displayMsg(msgText) ' functions_extras.asp	
%>
  <tr>
	<td valign="top"><font class="fontLarge"><b>Group <%=session("memberGroupCode")%><br><%=groupName%></b></font></td>
	<td align="right"><%=groupDateInfo%></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">
<%
	if groupTypeID = 2 then Response.Write("&nbsp;<br><font color='#" & application("graphColor360") & "'><b>Group " & session("memberGroupCode") & " is a 360&deg; feedback group</font></b>")
%>
	</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><%=groupInfo%></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">
<%
	if session("accountType") = 8 then ' 
		Response.Write("&nbsp;<br>")
	end if
%>
	</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/system/icon_system_reports_group.gif" width="18" height="18">&nbsp;<a href="reports_group_summary.asp?gc=<%=session("memberGroupCode")%>" class="linkMed">View the Group <%=session("memberGroupCode")%> Summary Report and all participants in the group</a></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/system/icon_system_reports_group.gif" width="18" height="18">&nbsp;<a href="reports_group_summary.asp?task=current&amp;gc=<%=session("memberGroupCode")%>" class="linkMed">Email the Group <%=session("memberGroupCode")%> Summary Report to <%=leaderEmail%></a></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/system/icon_system_keywords.gif" width="18" height="18">&nbsp;<a href="group_tools.asp?task=emailPass" class="linkMed">Email a participant in this group the ID# required to log in and view his/her results.</a></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td valign="top" colspan="<%=colSpan%>"><font class="fontLarge"><b>Group <%=session("memberGroupCode")%> Participant Graphs and Text results</b></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer_h1.gif" width="<%=tableWidth%>" height="2"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">Graphs and Narrative Text results are available for all participants who have given permission for their group leader to view their private results.  These results are displayed by viewing the details for a participant found on <a href="reports_group_summary.asp?gc=<%=session("memberGroupCode")%>" class="linkMed">the group <%=session("memberGroupCode")%> Summary Report</a>.</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td valign="top" colspan="<%=colSpan%>"><font class="fontLarge">
	  <b>Commonly Used Graphs For Group <%=session("memberGroupCode")%></b>
	</td>
  </tr>
  <tr>
  	<td valign="top" colspan="<%=colSpan%>">The graphs below are commonly used and have been auto-generated for your convenience. The images displayed on the small icons below are not representative of your actual data, so please be sure to click on each graph to access the accurate data. Be sure to use the "Overlay Graphs" tool located on the left side of your screen to create any custom graph not listed here.</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer_h1.gif" width="<%=tableWidth%>" height="2"></td>
  </tr>

<%
if groupTypeID = 2 then ' focus group, graph system under development as of 6/5/2008
	Response.Write("<tr><td colspan='" & colSpan & "'>The graphing system for 360&deg; feedback groups will be available soon.</td></tr>" & chr(10))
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
		<!-- add nonbinary 01172020 -->
		<td align="center"><%=graphLinkHtml("13N",asiCountN,0)%></td>
		<td align="center"><%=graphLinkHtml("13MF",mfCount,0)%></td>
	  </tr>
	</table>
	</td>
  </tr>
 -->
<%
else ' display the graphing links
	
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
		<!-- add nonbinary 01172020 -->
		<td align="center"><%=graphLinkHtml("13N",asiCountN,0)%></td>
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
		<!-- add nonbinary 01172020 -->
		<td align="center"><%=graphLinkHtml("13NOO",asiCountN,0)%></td>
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
	SQL = "SELECT contact.ID, contact.assetTitle FROM contact WHERE activeRecord=true AND lblVersion='13A' AND contact.groupCode=" & session("memberGroupCode")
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
				<td width='<%=(tableWidth-50) / 5%>' align="center"><img src='../images/spacer.gif' width='1' height='93'><%=extraGraphLinkHtml%></td>
				<td width='<%=(tableWidth-50) / 5%>' align="center"><%=graphLinkHtml("13SAM",asiCountM,rsDB("ID"))%></td>
				<td width='<%=(tableWidth-50) / 5%>' align="center"><%=graphLinkHtml("13SAF",asiCountF,rsDB("ID"))%></td>
				<!-- add nonbinary 01172020 -->
				<td width='<%=(tableWidth-50) / 5%>' align="center"><%=graphLinkHtml("13SAN",asiCountN,rsDB("ID"))%></td>
				<td width='<%=(tableWidth-50) / 5%>' align="center"><img src='../images/spacer.gif' width='100' height='93'></td>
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
	SQL = "SELECT contact.ID, contact.assetTitle FROM contact WHERE activeRecord=true AND lblVersion='13TA' AND contact.groupCode=" & session("memberGroupCode")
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
				<td width='<%=(tableWidth-50) / 5%>' align="center"><img src='../images/spacer.gif' width='1' height='93'><%=extraGraphLinkHtml%></td>
				<td width='<%=(tableWidth-50) / 5%>' align="center"><%=graphLinkHtml("13SAM",asiCountM,rsDB("ID"))%></td>
				<td width='<%=(tableWidth-50) / 5%>' align="center"><%=graphLinkHtml("13SAF",asiCountF,rsDB("ID"))%></td>
				<!-- add nonbinary 01172020 -->
				<td width='<%=(tableWidth-50) / 5%>' align="center"><%=graphLinkHtml("13SAN",asiCountN,rsDB("ID"))%></td>
				<td width='<%=(tableWidth-50) / 5%>' align="center"><img src='../images/spacer.gif' width='100' height='93'></td>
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
	SQL = "SELECT contact.ID, contact.assetTitle FROM contact WHERE activeRecord=true AND lblVersion='13PA' AND contact.groupCode=" & session("memberGroupCode")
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
				<td width='<%=(tableWidth-50) / 5%>' align="center"><img src='../images/spacer.gif' width='1' height='93'><%=extraGraphLinkHtml%></td>
				<td width='<%=(tableWidth-50) / 5%>' align="center"><%=graphLinkHtml("13SAM",asiCountM,rsDB("ID"))%></td>
				<td width='<%=(tableWidth-50) / 5%>' align="center"><%=graphLinkHtml("13SAF",asiCountF,rsDB("ID"))%></td>
				<!-- add nonbinary 01172020 -->
				<td width='<%=(tableWidth-50) / 5%>' align="center"><%=graphLinkHtml("13SAN",asiCountN,rsDB("ID"))%></td>
				<td width='<%=(tableWidth-50) / 5%>' align="center"><img src='../images/spacer.gif' width='100' height='93'></td>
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
	SQL = "SELECT composites.compositeID, composites.title FROM composites WHERE activeRecord=true AND lblVersion = '13C' AND composites.groupCode=" & session("memberGroupCode")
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
				<td width='<%=(tableWidth-50) / 5%>' align="center"><img src='../images/spacer.gif' width='1' height='93'><%=extraGraphLinkHtml%></td>
				<td width='<%=(tableWidth-50) / 5%>' align="center"><%=graphLinkHtml("13CM",asiCountM,rsDB("compositeID"))%></td>
				<td width='<%=(tableWidth-50) / 5%>' align="center"><%=graphLinkHtml("13CF",asiCountF,rsDB("compositeID"))%></td>
				<!-- add nonbinary 01172020 -->
				<td width='<%=(tableWidth-50) / 5%>' align="center"><%=graphLinkHtml("13CN",asiCountN,rsDB("compositeID"))%></td>
				<td width='<%=(tableWidth-50) / 5%>' align="center"><img src='../images/spacer.gif' width='100' height='93'></td>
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
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  	<!--begin inner frame close-->
	</table>
	</td>
  </tr><!--end inner frame close-->
</table>
</center></div>

<!--#include virtual='/ssi/footer.asp'-->

<img src="../images/spacer.gif" width="1" height="400">

</body>
</html>

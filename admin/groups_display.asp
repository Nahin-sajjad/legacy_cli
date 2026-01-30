 <%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com
		
	Response.Buffer = true
'	required to display foreign language characters in Unicode format
	CodePage = 65001
	Response.CharSet = "utf-8"

'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")

	groupCode = ""
'	+++++	Determine search state for nav.asp search
	if Request.QueryString("search") = "yes" then groupCode = Request.Form("searchText") ' look for form field first

	if groupCode = "" then groupCode = Request.QueryString("groupCode")
	if groupCode = "" or not isNumeric(groupCode) then Response.Redirect("inventory.asp?msgCode=9&searchText=" & groupCode)
	
	session("menuGroupCode") = groupCode
	onLoadMenu = "parent.nav.document.menuGroupCode.searchText.value='" & groupCode & "';"

%>

	<!--#include virtual='/ssi/dbconn.asp'-->

	<!--#include virtual='/ssi/functions_record_display.asp'-->

	<!--#include virtual='/ssi/functions_formatting.asp'-->

	<!--#include virtual='/ssi/display_style_scores.asp'-->

	<!--#include virtual='/ssi/functions_extras.asp'-->

<%
'	+++++	Define page vars
	dim userName, password, fpUserName, fpPassword, asi360FName, asi360LName, asiAsp360FName, asiAsp360LName, aspasiuserName, aspasipassword
	dim asiAsp360userName, asiAsp360password, asiAsp360fpUserName, asiAsp360fpPassword, assetTaskUsername, assetTaskPassword, assetPosUsername, assetPosPassword

	frameName = "groups_display"	
	tableWidth = 640
	colSpan = 18
	
	emailTableWidth = tableWidth
	emailColSpan = colSpan
	
	pageSingle = "group"
	pageMultiple = "groups"
	
	personalPrivacyColor = "#666633"
	
	pageTitle = "Group " & groupCode & " Details"
	basePageTitle = "<a href='../kb/menu_inventory.asp' class='linkHeading'>Assessments:</a>&nbsp;"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	set rsAdminWhoOpened = Server.CreateObject("ADODB.Recordset")
	set rsDB6 = Server.CreateObject("ADODB.Recordset")
	set rsDBFocal = Server.CreateObject("ADODB.Recordset")
	
	function showOnePlace(value) ' turns 5 into 5.0
		if value = "" or isNull(value) then value = 0
		if isNumeric(value) then showOnePlace = formatNumber(value,1,-1,0)
	end function


'	+++++	Delete temporary Focal Person (Asp and/or Non-Asp)
if Request.form("task") = "deleteTempFocal" then
	deleteTempFocal_lblversion	= Request.form("deleteTempFocal_lblversion")
	deleteTempFocalEmail		= Request.form("deleteTempFocalEmail")
	SQL = "DELETE FROM instruments.userinvtmp WHERE invEmail='" & deleteTempFocalEmail & "' AND groupcode=" & groupCode & " AND lblversion='" & deleteTempFocal_lblversion & "' AND focalPerson = 1"
	rsDB.Open SQL, instConn, 1, 3
	if deleteTempFocal_lblversion = "13R" then msgText = "The Non-Aspirational Focal Person's Temporary Record Has Been Deleted"
	if deleteTempFocal_lblversion = "13AR" then msgText = "The Aspirational Focal Person's Temporary Record Has Been Deleted"
end if


'	+++++	End delete temporary Focal Person

	
'	+++++	Set up sort for SQL SELECT: ver 2.0 5/1/2005
'	+++++	SortBy may be set by search criteria for SQL SELECT statement setup
	if Request.QueryString("sortBy") <> "" then sortBy = Request.QueryString("sortBy")' check for a sort by re-direct
	if Request.form("sortBy") <> "" then sortBy = Request.form("sortBy") ' check to see if submited thru searchForm first

	lowHigh = Request.form("lowHigh")
	if lowHigh = "" then lowHigh = Request.QueryString("lowHigh") ' check for a sort by re-direct
	if lowHigh = "" then lowHigh = "true"
	select case lowHigh
		case "true"
			sortOrder = "ASC"
		case "false"
			sortOrder = "DESC"
	end select
	
	select case sortBy
		case "ID"
			orderBy = " ORDER BY contact.ID " & sortOrder
		case "date"
			orderBy = " ORDER BY lblDate " & sortOrder
		case "sex"
			orderBy = " ORDER BY sex " & sortOrder & ", age DESC"
		case "age"
			orderBy = " ORDER BY age " & sortOrder
		case "edu"
			orderBy = " ORDER BY completed_education " & sortOrder
		case "lastName"
			orderBy = " ORDER BY lastName " & sortOrder
		case "cMean"
			orderBy = " ORDER BY cMean " & sortOrder
		case "intrinsic"
			orderBy = " ORDER BY style1 " & sortOrder
		case "competitive"
			orderBy = " ORDER BY style2 " & sortOrder
		case "power"
			orderBy = " ORDER BY style3 " & sortOrder
		case "personal"
			orderBy = " ORDER BY style4 " & sortOrder
		case "social"
			orderBy = " ORDER BY style5 " & sortOrder
		case "entrusting"
			orderBy = " ORDER BY style6 " & sortOrder
		case "collaborative"
			orderBy = " ORDER BY style7 " & sortOrder
		case "contributory"
			orderBy = " ORDER BY style8 " & sortOrder
		case "vicarious"
			orderBy = " ORDER BY style9 " & sortOrder
		case else
			orderBy = " ORDER BY contact.ID DESC"	
	end select

'	Test for group leader access permission
	'if not session("adminAccess") and cStr(groupCode) <> cStr(session("groupCode")) then Response.Redirect("menu_group_leader.asp?msgCode=1")
	if not session("adminAccess") and groupCode <> session("groupCode") then Response.Redirect("menu_group_leader.asp?msgCode=1")

'	+++++	common html blocks
	iconCheck = "<img src='" & getServerImageUrl() & "images/system/icon_check.gif'>"
	iconEx = "<img src='" & getServerImageUrl() & "images/system/icon_ex.gif'>"
	
'	+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'	+++++	Get group log info : groupCode variable is always set
'	+++++	Same code on tools/reports_group_summary.asp and admin/groups_display.asp



	ID = 0 ' account.ID
	SQL = "SELECT info.*, infoInfo.*, assetInfo.* FROM (log.info INNER JOIN log.infoInfo ON info.logID = infoInfo.logID) LEFT JOIN log.assetInfo ON info.logID=assetInfo.logID WHERE groupCode=" & groupCode
	'response.write("sql=" & sql)
	rsDB.Open SQL,logConn,1,1
	if not rsDB.BOF and not rsDB.EOF then
		ID = rsDB("ID")
		adminWhoOpenedID = rsDB("adminWhoOpened")

		if adminWhoOpenedID = "" OR isNull(adminWhoOpened) OR adminWhoOpenedID = "0" then
			fullNameAdminWhoOpened = "N/A"
		else
			SQL = "SELECT users.ID, users.firstName, users.lastName FROM admin.users where ID = '" & adminWhoOpenedID & "'"
			rsDB6.Open SQL, adminConn, 0,1
			if not rsDB6.BOF AND not rsDB6.EOF then 'record(s) found
				if rsDB6("firstName") = "" AND rsDB6("lastName") = "" then
					fullNameAdminWhoOpened = "N/A"
				else
					fullNameAdminWhoOpened = rsDB6("firstName") & " " & rsDB6("lastName")
				end if
			end if
			'rsDB6.Close
		end if
		groupName = rsDB("groupName")

		activeRecord = CBool(rsDB("activeRecord")) ' This record will be used by all admin area features

		dateAdded = FormatDateTime(rsDB("dateAdded"),vbgeneraldate)
		if not isDate(dateAdded) then dateAdded = "N/A"
		if isNull(dateAdded) then dateAdded = "N/A"
			
		dateCollected = FormatDateTime(rsDB("dateCollected"),vbgeneraldate)
		if not isDate(dateCollected) then dateCollected = "N/A"
		if isNull(dateCollected) then dateCollected = "N/A"
		
		dateClosed = rsDB("dateClosed")
		

		
		dateEndText = rsDB("dateEnd")
		'dateEndText = FormatDateTime(rsDB("dateEnd"),vbgeneraldate) ' 6/8/7
		if not isDate(dateEndText) then dateEndText = "N/A"
		if isNull(dateEndText) then dateEndText = "N/A"
		if Request.QueryString("type") <> "print" and not isDate(dateClosed) and activeRecord then dateClosedText = dateClosedText & ", close on " & dateEndText

		if not isDate(dateClosed) then groupStatusText = "N/A"
		if isNull(dateClosed) then groupStatusText = "N/A"

		dateDeleted = rsDB("dateDeleted")

		
		groupName = rsDB("groupName")
		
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
		
		companyName = rsDB("companyName")
		notes = rsDB("notes")
		if isNull(notes) or notes = "" then notes = "N/A"
				
		activeAsiHtml = ""
		activeAsi = rsDB("asiAllowed")
		if activeAsi then activeAsiHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> use the ASI Inventory online"
		
		activeOasiHtml = ""
		activeOasi = rsDB("oasiAllowed")
		if activeOasi then activeOasiHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> use the OASI Inventory online"
				
		activeAspAsiHtml = ""
		activeAspAsi = rsDB("aspAsiAllowed")
		if activeAspAsi then activeAspAsiHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> use the Aspirational ASI Inventory online"
		
		activeAspOasiHtml = ""
		activeAspOasi = rsDB("aspOasiAllowed")
		if activeAspOasi then activeAspOasiHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> use the Aspirational OASI Inventory online"
		
		activeAssetHtml = ""
		activeAsset = rsDB("assetAllowed")
		if activeAsset then activeAssetHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> use the ASSET Inventory online"
		
		activeAssetTaskHtml = ""
		activeTaskAsset = rsDB("assetTaskAllowed")
		if activeTaskAsset then activeTaskAssetHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> use the ASSET-T Inventory online"
		
		activeAssetPosHtml = ""
		activePosAsset = rsDB("assetPosAllowed")
		if activePosAsset then activePosAssetHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> use the Asset-P Inventory online"
				
		activeAsi360Html = ""
		activeAsi360 = rsDB("asi360Allowed")
		if activeAsi360 then activeAsi360Html = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> use the ASI 360 online"
				
		activeAspAsi360Html = ""
		activeAspAsi360 = rsDB("aspAsi360Allowed")
		if activeAspAsi360 then activeAspAsi360Html = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> use the Aspirational ASI 360 online"
			
		resultsAccessHtml = ""
		resultsAccess = rsDB("resultsAccess")
		if resultsAccess then resultsAccessHtml = iconCheck & "&nbsp;This group <font color='#009900'>may currently </font> view their Inventory results online"
		
'		userPrivacy = rsDB("userPrivacy") ' Participant personal data kept private from Certified Practitioners
			
		asiCount = rsDB("asiCount")
		asiCountM = rsDB("asiCountM")
		asiCountF = rsDB("asiCountF")
		'added for nonbinary 01172020
		asiCountN = rsDB("asiCountN")
		asiCountU = rsDB("asiCountU")
		oasiCount = rsDB("oasiCount")
		aspAsiCount = rsDB("aspAsiCount")
		aspAsiCountM = rsDB("aspAsiCountM")
		aspAsiCountF = rsDB("aspAsiCountF")
		'added for nonbinary 01182020
		aspAsiCountN = rsDB("aspAsiCountN")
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
		oasiUsers = rsDB("oasiUsers")
		aspAsiUsers = rsDB("aspAsiUsers")
		aspOasiUsers = rsDB("aspOasiUsers")
		assetUsers = rsDB("assetUsers")
		assetTaskUsers = rsDB("assetTaskUsers")
		assetPosUsers = rsDB("assetPosUsers")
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

		'	formUsed = rsDB("formUsed")
	'	coverSheet = rsDB("coverSheet")
	'	extraDemog = rsDB("extraDemog")
	'	codeSheet = rsDB("codeSheet")
	'	printoutFile = rsDB("printoutFile")
		
		extraLogInfo = ""
	'	if not isNull(formUsed) then extraLogInfo = extraLogInfo & "Form used: " & formUsed & ", "
	'	if coverSheet then extraLogInfo = extraLogInfo & "Cover Sheet on file, "
	'	if extraDemog then extraLogInfo = extraLogInfo & "Extra demographics on file, "
	'	if codeSheet then extraLogInfo = extraLogInfo & "Code Sheet on file, "
	'	if printoutFile then extraLogInfo = extraLogInfo & "Print out on file"
	'	if right(extraLogInfo,2) = ", " then extraLogInfo = left(extraLogInfo,len(extraLogInfo)-2)
		
'		get any asset comparison info from the log
		prevCompLblVer = rsDB("compLblVer")
		prevCompGroupCode = rsDB("compGroupCode")
		prevCompAssetID = rsDB("compAssetID")
		prevDemandCount = rsDB("compDemandCount")
		else ' no group found
			rsDB.close
			set rsDB = nothing
		'	Response.Redirect("log.asp?search=yes&searchField=groupCode&searchText=" & groupCode )
			Response.Redirect("log.asp?msgCode=10&search=hold")
	end if
	rsDB.Close
		
	leaderName = getGroupLeaderName("",ID) ' functions_record_display
	if isNull(leaderName) or leaderName = "" then leaderName = "No leader name on file"
	leaderEmail = getGroupLeaderEmail(ID) ' functions_record_display
	leaderPhone = getGroupLeaderPhone(ID) ' functions_record_display

	if adminWhoOpenedID = 48 then
		fullNameAdminWhoOpened = "<a class='linkMed' href='leaders_edit.asp?ID=" & ID & "'>Group Leader (" & leaderName & ")</a>"
	end if

	if isDate(dateClosed) then dateClosedText = FormatDateTime(dateClosed) ' 6/8/7
	if not isDate(dateClosed) then dateClosedText = "N/A"
	if isNull(dateClosed) then dateClosedText = "N/A"

	if isDate(dateClosed) then
		groupStatusText = "<tr><td style='background-color:#bbbbbb;padding:3px;' colspan='" & emailColSpan & "'>This group is closed. It was first opened on <strong>" & dateAdded & "</strong> by " & fullNameAdminWhoOpened & ".</td></tr>"
		groupStatusText = groupStatusText & "<tr><td style='background-color:#eee;color:#333;padding:3px;font-weight:normal;' colspan='" & emailColSpan & "'>Start date: <strong>" & dateCollected & "</strong> / close date: <strong>" & dateClosedText & "</strong></td></tr>"
	end if


	if dateClosedText = "N/A" and activeRecord then dateClosedText = "<font color='#009900'>Group open</font>"	
	if not activeRecord then groupStatusText = "<tr><td style='background-color:#900; padding:3px; font-weight:normal; color:#eeeeee;' colspan='" & emailColSpan & "''>This group was first opened on <strong>" & dateAdded & "</strong> by " & fullNameAdminWhoOpened& " and DEACTIVATED on <strong>" & dateDeleted & "</strong>.</td></tr>"

	if groupStatusText = "N/A" and activeRecord then
		groupStatusText = "<tr><td style='background-color:#009900;color:#ffffff;padding:3px;font-weight:normal;' colspan='" & emailColSpan & "'>This group is currently <strong>OPEN</strong>. Start date: <b>" & dateCollected & "</b> / Close date: <b>" & dateEndText & "</b></td></tr>"
		groupStatusText = groupStatusText & "<tr><td style='background-color:#eee;color:#333;padding:3px;font-weight:normal;' colspan='" & emailColSpan & "'>Group originally opened on " & dateAdded & " by " & fullNameAdminWhoOpened & ".</td></tr>"
	end if

'	+++++	Find invoices & orders associated with the group	
	invoiceInfoHtml = "No invoices or orders linked to this group are on file"
	SQL = "SELECT orders.orderID, orders.orderTypeID, orders.dateAdded, orders.shipDate, orders.datePaid, orders.dateCancelled, orders.invoiceTotal, orders.checkNum FROM records.orders WHERE groupCode=" & groupCode & " ORDER BY shipDate DESC"
'	Response.Write("<br>SQL=" & SQL)
'	Response.flush
	rsDB.Open SQL, recordsConn,1,1
	if not rsDB.BOF and not rsDB.EOF then
		invoiceInfoHtml = "" 'reset
		while not rsDB.EOF
			subID = rsDB("orderID")
			subPreviewHtml = "<a href='orders_display.asp?orderID=" & subID & "' class='linkSmall'>"
			subPreviewIcon = subPreviewHtml & "<img src='../images/system/icon_system_orders_display.gif' width='14' height='14' border='0'></a>"
			
			subEditIcon = "<a href='orders_edit.asp?orderID=" & subID & "' class='linkSmall'><img src='../images/system/icon_system_orders_edit.gif' width='14' height='14' border='0'></a>"
			invoiceTotal = rsDB("invoiceTotal")
			invoiceTotalText = currencyTest(invoiceTotal)
			orderTypeID = rsDB("orderTypeID")
			
			subType = "Order"
			if isDate(rsDB("shipDate")) then subType = "Invoice"
			
			paymentStatus = "Not paid "' & rsDB("datePaid")
			if isDate(rsDB("datePaid")) then
				paymentStatus = "Paid " & rsDB("datePaid")
				if not isNull(rsDB("checkNum")) then paymentStatus = paymentStatus & " by check #" & rsDB("checkNum")
			end if
			
			shipStatus = "Not shipped"
			if isDate(rsDB("shipDate")) then shipStatus = "Shipped " & rsDB("shipDate")
			
			if isDate(rsDB("dateCancelled")) then
				paymentStatus = "Cancelled " & formatDateTime(rsDB("dateCancelled"),vbgeneraldate)
				invoiceTotalText = "<strike>" & invoiceTotalText & "</strike>"
			end if
					
			invoiceInfoHtml = invoiceInfoHtml & "<br>&nbsp;&nbsp;&nbsp;<a href='orders_display.asp?orderID=" & subID & "' class='linkMed'>" & subType & " #" & subID & "</a> on " & formatDateTime(rsDB("dateAdded"),vbgeneraldate) & " for " & invoiceTotalText
			invoiceInfoHtml = invoiceInfoHtml & " | " & paymentStatus & " | " & shipStatus
			rsDB.moveNext
		wend
	end if
	rsDB.Close
		
'	+++++	Assemble group log info html
	groupInfo = "<tr><td colspan='" & colSpan & "'>" & chr(10)
'	if groupTypeID = 2 then
'		if asi360Users > 0 then
'			groupInfo = groupInfo & "<font color='#" & application("graphColor360") & "'>"
'			groupInfo = groupInfo & "<b>Group " & groupCode & " is a 360&deg; feedback group"
'			fspaces = "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
'			groupInfo = groupInfo & fspaces & "Focal Person:&nbsp;" & asi360FName & " " & asi360LName
'			groupInfo = groupInfo & "</font></b><br>&nbsp;<br>"
'		end if
'		if aspAsi360Users > 0 then
'			groupInfo = groupInfo & "<font color='#" & application("graphColor360") & "'>"
'			groupInfo = groupInfo & "<b>Group " & groupCode & " is an Aspirational 360&deg; feedback group"
'			fspaces = "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
'			groupInfo = groupInfo & fspaces & "A-Focal Person:&nbsp;" & asiAsp360FName & " " & asiAsp360LName
'			groupInfo = groupInfo & "</font></b><br>&nbsp;<br>"
'		end if
'	end if

	if Request.QueryString("type") <> "print" then ' display 'printer friendly' link
		groupInfo = groupInfo & "<a id='printer_friendly_button' href='"&frameName&".asp?type=print&amp;groupCode="&groupCode&"' target='_blank' style='float:right;'><img src='/images/system/icon_printer_100.png' align='right' height='40' width='40'><p style='margin-top:5px;margin-bottom:0px;margin-left:5px;font-size:10px; color:#333; text-decoration:none;'>Printer-friendly version<br>(page will open in a new window)</p></a>"
		editGroupHtml = "<a href='log_edit.asp?gc=" & groupCode & "' class='linkMed' style='float:right; clear:right; margin-top:7px;'><img src='../images/system/icon_system_log_edit.gif' alt='Edit group log' width='18' height='18' border='0'>&nbsp;Edit the Group " & groupCode & " Log Entry</a>"
		viewSummaryHtml = "<a href='../" & application("cartFolder") & "/reports_group_summary.asp?gc=" & groupCode & "' class='linkMed' style='float:right; clear:right;'><img src='../images/system/icon_system_reports_group.gif' alt='Group Summary Report' width='18' height='18' border='0'>&nbsp;View the Group " & groupCode & " Summary Report</a>"
		groupInfo = groupInfo & editGroupHtml & viewSummaryHtml

	end if

	groupInfo = groupInfo & "<b>Group Name:</b> " & groupName
'	groupInfo = groupInfo & "<br><b>Group Leader:</b> " & leaderName

	editLeaderHtml = "<a href='leaders_edit.asp?ID=" & ID & "' class='linkMed'><img src='../images/system/icon_system_customers_edit.gif' alt='Edit group log' width='18' height='18' border='0'> " & leaderName & "</a>"
	groupInfo = groupInfo &	"<p style='margin-top:4px; margin-bottom:0px;'><b>Group Leader: </b>" & editLeaderHtml
	
	groupName = Replace(groupName, "'", "&#8217;")
	if leaderEmail <> "" then groupInfo = groupInfo & "<br><a href='mailto:" & leaderEmail & "?subject=[Group: " & groupCode & "] " & groupName & "'>" & leaderEmail & "</a>"
	if leaderPhone <> "" then groupInfo = groupInfo & ", " & leaderPhone
'	groupInfo = groupInfo & "<br>&nbsp;<br><b>Expected participants:</b> " & formatS(asiUsers,"ASI","ASI's")
'	groupInfo = groupInfo & ", " & formatS(oasiUsers,"OASI","OASI's")
'	groupInfo = groupInfo & ", " & formatS(aspAsiUsers,"A-ASI","A-ASI's")
'	groupInfo = groupInfo & ", " & formatS(aspOasiUsers,"A-OASI","A-OASI's")
'	if assetUsers > 0 then
'		groupInfo = groupInfo & ", " & formatS(assetUsers,"ASSET","ASSET's")
'	end if
'	spcs="&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
'	spcs=spcs & "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
'	groupInfo = groupInfo & "<br />" & spcs & " " & formatS(assetTaskUsers,"ASSET-T","ASSET-T's")
'	groupInfo = groupInfo & ", " & formatS(assetPosUsers,"ASSET-P","ASSET-P's")
'response.write "asset Pos Users: " & assetPosUsers & "<br>" & groupInfo

'	if asi360Users > 0 or aspAsi360Users > 0 then
'		groupInfo = groupInfo & ", " & formatS(asi360Users,"360","360's") & ", " & formatS(aspAsi360Users,"A-360","A-360's")
'	end if
	'groupInfo = groupInfo & ", Total: " & formatS(asiUsers+oasiUsers+assetUsers,"Inventory","Inventories")
'	groupInfo = groupInfo & "<br><b>Actual participants:</b>&nbsp;" & formatS(asiCount,"ASI","ASI's") & " (" & asiCountM & "M|" & asiCountF & "F|" & asiCountN & "N|" & asiCountU & "U)"
'	groupInfo = groupInfo & ", " & formatS(oasiCount,"OASI","OASI's")
'	groupInfo = groupInfo & ", " & formatS(aspAsiCount,"A-ASI","A-ASI's") & " (" & aspAsiCountM & "M|" & aspAsiCountF & "F|" & aspAsiCountU & "U)"
'	groupInfo = groupInfo & ", " & formatS(aspOasiCount,"A-OASI","A-OASI's")
'	if assetCount > 0 then
'		groupInfo = groupInfo & ", " & formatS(assetCount,"ASSET","ASSET's")
'	end if
'	spcs="&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
'	spcs=spcs & "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
'	groupInfo = groupInfo & "<br />" & spcs & " " & formatS(assetTaskCount,"ASSET-T","ASSET-T's")
'	groupInfo = groupInfo & ", " & formatS(assetPosCount,"ASSET-P","ASSET-P's")
'	if asi360Users > 0 or aspAsi360Users > 0 then
'		groupInfo = groupInfo & ", " & formatS(asi360Count,"360","360's") & " (" & asi360CountM & "M|" & asi360CountF & "F|" & asi360CountU & "U)"
'		groupInfo = groupInfo & ", " & formatS(aspAsi360Count,"A-360","A-360's") & " (" & aspAsi360CountM & "M|" & aspAsi360CountF & "F|" & aspAsi360CountU & "U)"
'	end if
	'if evaluatorCount > -1 then groupInfo = groupInfo & ", " & formatS(evaluatorCount,"360","360's")
		
	'groupInfo = groupInfo & "<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;" 
	'groupInfo = groupInfo & "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;" 
	'groupInfo = groupInfo & "Total: " & formatS(asiCount+oasiCount+assetCount+evaluatorCount,"Inventory","Inventories")
'	groupInfo = groupInfo & "<p style='margin-top:4px; margin-bottom:0px;'><b>Date group opened:</b> " & dateCollected
'	groupInfo = groupInfo & "<p style='margin-top:4px; margin-bottom:0px;'><b>Date group closed:</b> " & dateClosedText
	groupInfo = groupInfo & "<p style='margin-top:4px; margin-bottom:10px;'><b>Company Name:</b> " & companyName	
	groupInfo = groupInfo & "<br /><b>Notes:</b> " & notes	
'	if Request.QueryString("type") <> "print" and (isNull(dateClosed) or dateClosed = "") then groupInfo = groupInfo & "&nbsp;&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='groups_close.asp?gc=" & groupCode & "' class='linkMed'>Close group</a>"
	
	groupInfo = groupInfo & "<table class='tableStyle2m tableStyle3m' style='text-align:left; width:100%;'><tr><th></th><th>Group Username</th><th align='left'>Access Code</th><th align='left'>Actual</th><th>Exp'd</th><th>Access</th></tr>"
	if groupTypeID = 2 then
		if asi360Users > 0 then
			SQL = "SELECT invEmail,p_id FROM instruments.userInvTmp WHERE groupCode = '" & groupCode & "' AND lblVersion = '13R' AND focalPerson=1"
			rsDBFocal.Open SQL,instConn,1,3
			if not rsDBFocal.BOF and not rsDBFocal.EOF then 'lbl version and group code on file
				do while not rsDBFocal.BOF and not rsDBFocal.EOF
						focalMsg = "<br>The Focal Person, <b>" & asi360FName & " " & asi360LName & "</b>, started taking the assessment on <b>" & dateAdded & "</b> with email <b> " & rsDBFocal("invEmail") & "</b>.<div style='float:right;clear:none;'><button type='button' onclick=""deleteFocal('Non Aspirational','" & asi360FName & " " & asi360LName & "','" & rsDBFocal("invEmail") & "','13R')"">Delete</button></div>"
						focalStatus = 1 'FP started taking ASI but not complete
					rsDBFocal.MoveNext
				loop
			else
						focalMsg = "<br>The Focal Person, <b>" & asi360FName & " " & asi360LName & "</b>, has not started taking the assessment."
						focalStatus = 0 'FP has not started taking ASI or ASI already completed
			end if
			rsDBFocal.Close

			SQL = "SELECT ID,email,dateUpdated FROM instruments.contact WHERE groupCode = '" & groupCode & "' AND lblVersion = '13R' AND activeRecord=1"
			rsDBFocal.Open SQL,instConn,1,3
			if not rsDBFocal.BOF and not rsDBFocal.EOF then 'lbl version and group code on file
				focalMsg = "<br>The Focal Person, <b>" & asi360FName & " " & asi360LName & "</b>, completed the ASI on " & formatDateTime(rsDBFocal("dateUpdated"),vbShortDate) & " with email <b>" & rsDBFocal("email") & ".</b>"
				focalStatus = 2 'FP completed ASI
			end if
			rsDBFocal.Close


			'SQL = "select dateAdded, dateUpdated, invEmail, section1OK, section2OK, unemployed from instruments.userinvtmp where groupcode=" & groupCode & " and lblversion='13R'"
			'rsDBFocal.Open SQL,instConn,0,1
			'if not rsDBFocal.BOF and not rsDBFocal.EOF then
				'dateAdded = rsDBFocal("dateAdded")
				'dateUpdated = rsDBFocal("dateUpdated")
				'invEmail = rsDBFocal("invEmail")
				'unemployed = rsDBFocal("unemployed")
				'section1OK = rsDBFocal("section1OK")
				'section2OK = rsDBFocal("section2OK")
				'if isNull(unemployed) and not section2OK AND activeRecord = 1 then
					'focalMsg = "<div style='float:left;width:90%;'>The Focal Person, <b>" &asi360FName& " " &asi360LName& "</b>, started taking the assessment on <b>" & dateAdded & "</b> with email <b>" & invEmail & "</b></div><div style='float:right;clear:none;'><button type='button' onclick=""deleteFocal('Non Aspirational','" &asi360FName& " " &asi360LName& "','" & invEmail & "','13R')"">Delete</button></div>."
				'elseif activeRecord = 1 then
					'focalMsg = "The Focal Person, <b>" & asi360FName & " " & asi360LName & "</b>, completed the assessment on <b>" & dateUpdated & "</b> with email <b>" & invEmail & "</b>."
				'end if
				'else
					'focalMsg = "The Focal Person, <b>" & asi360FName & " " & asi360LName & "</b>, has not started taking the assessment."
				'end if
			'end if
			'rsDBFocal.close

			groupInfo = groupInfo & "<tr><td><b>ASI Focal Person</b></td><td>" & fpUserName & "</td><td>" & fpPassword & "</td><td>"&asiCount&"</td><td>" & asiUsers & "</td></tr>"
			groupInfo = groupInfo & "<tr><td><b>Evaluator</b></td><td>" & userName & "</td><td>" & password & "</td><td>"& formatS(asi360Count,"360","360's") & " (" & asi360CountM & "M|" & asi360CountF & "F|" & asi360CountU & "U)"&"</td><td>"&asi360Users&"</td></tr>"
			groupInfo = groupInfo & "<tr><td colspan='6'><font color='#" & application("graphColor360") & "'>" & focalMsg & "</font></td></tr>"
		end if

		if aspAsi360Users > 0 then

			SQL = "SELECT invEmail,p_id FROM instruments.userInvTmp WHERE groupCode = '" & groupCode & "' AND lblVersion = '13AR' AND focalPerson=1"
			rsDBFocal.Open SQL,instConn,1,3
			if not rsDBFocal.BOF and not rsDBFocal.EOF then 'lbl version and group code on file
				do while not rsDBFocal.BOF and not rsDBFocal.EOF
						focalMsg = "<br>The Aspirational Focal Person, <b>" & asiAsp360FName & " " & asiAsp360LName & "</b>, started taking the assessment on <b>" & dateAdded & "</b> with email <b> " & rsDBFocal("invEmail") & "</b>.<div style='float:right;clear:none;'><button type='button' onclick=""deleteFocal('Aspirational','" &asiAsp360FName& " " & asiAsp360LName & "','" & rsDBFocal("invEmail") & "','13AR')"">Delete</button></div>"
						focalStatus = 1 'FP started taking ASI but not complete
					rsDBFocal.MoveNext
				loop
			else
						focalMsg = "<br>The Aspirational Focal Person, <b>" & asiAsp360FName & " " & asiAsp360LName & "</b>, has not started taking the assessment."
						focalStatus = 0 'FP has not started taking ASI or ASI already completed
			end if
			rsDBFocal.Close

			SQL = "SELECT ID,email,dateUpdated FROM instruments.contact WHERE groupCode = '" & groupCode & "' AND lblVersion = '13AR' AND activeRecord=1"
			rsDBFocal.Open SQL,instConn,1,3
			if not rsDBFocal.BOF and not rsDBFocal.EOF then 'lbl version and group code on file
				focalMsg = "<br>The Aspirational Focal Person, <b>" & asiAsp360FName & " " & asiAsp360LName & "</b>, completed the A-ASI on " & formatDateTime(rsDBFocal("dateUpdated"),vbShortDate) & " with email <b>" & rsDBFocal("email") & ".</b>"
				focalStatus = 2 'Asp. FP completed ASI
			end if
			rsDBFocal.Close


			if asi360Users > 0 then groupInfo = groupInfo & "<tr><td colspan='6' style='background-color:#fff; margin-top:5px; margin-bottom:5px; height:30px;'><hr style='border:1px solid #ccc;'></td></tr>"
			groupInfo = groupInfo & "<tr><td><div style='white-space: nowrap;'><b>A-ASI Focal Person</b></div></td><td>" & asiAsp360fpUserName & "</td><td>" & asiAsp360fpPassword & "</td><td>"&aspAsiCount&"</td><td>"&aspAsiUsers&"</td></tr>"
			groupInfo = groupInfo & "<tr><td><b>A-Evaluator</b></td><td>" & asiAsp360userName & "</td><td>" & asiAsp360password & "</td><td>"& formatS(aspAsi360Count,"A-360","A-360's") & " (" & aspAsi360CountM & "M|" & aspAsi360CountF & "F|" & aspAsi360CountU & "U)</td><td>"&aspAsi360Users&"</td></tr>"
			groupInfo = groupInfo & "<tr><td colspan='6'><font color='#" & application("graphColor360") & "'>" & focalMsg & "</font></td></tr>"
		end if
	else
		if activeAsi then
			activeAsiHtml = "<font color='green'>enabled</font>"
			else
			activeAsiHtml = "<font color='red'>disabled</font>"
		end if
		if activeOasi then
			activeOasiHtml = "<font color='green'>enabled</font>"
			else
			activeOasiHtml = "<font color='red'>disabled</font>"
		end if
		if activeaspAsi then
			activeaspAsiHtml = "<font color='green'>enabled</font>"
			else
			activeaspAsiHtml = "<font color='red'>disabled</font>"
		end if
		if activeaspOasi then
			activeaspOasiHtml = "<font color='green'>enabled</font>"
			else
			activeaspOasiHtml = "<font color='red'>disabled</font>"
		end if
		if activeAsset then
			activeAssetHtml = "<font color='green'>enabled</font>"
			else
			activeAssetHtml = "<font color='red'>disabled</font>"
		end if
		if activeTaskAsset then
			activeTaskAssetHtml = "<font color='green'>enabled</font>"
			else
			activeTaskAssetHtml = "<font color='red'>disabled</font>"
		end if
		if activePosAsset then
			activePosAssetHtml = "<font color='green'>enabled</font>"
			else
			activePosAssetHtml = "<font color='red'>disabled</font>"
		end if
'		groupInfo = groupInfo & "<table class='tableStyle2m tableStyle3m' style='text-align:left;'><tr><th></th><th>Username</th><th>Password</th><th>Actual</th><th>Expected</th><th>Access</th></tr>"
		if asiUsers > 0 then
			'added for nonbinary 01172020
			groupInfo = groupInfo & "<tr><td><b>ASI</b></td><td>" & userName & "</td><td>" & password & "</td><td>" & formatS(asiCount,"ASI","ASI's") & " <font color='#666666'>(" & asiCountM & "M | " & asiCountF & "F | " & asiCountN & "N | " & asiCountU & "U)</font></td><td>" & asiUsers & "</td><td>" & activeAsiHtml & "</td></tr>"
		end if
		if oasiUsers > 0 then
			groupInfo = groupInfo & "<tr><td><b>OASI</b></td><td>" & userName & "</td><td>" & password & "</td><td>" & formatS(oasiCount,"OASI","OASI's") & " <font color='#666666'>(" & oasiCountM & "M | " & oasiCountF & "F | " & oasiCountN & "N | " & oasiCountU & "U)</font></td><td>" & oasiUsers & "</td><td>" & activeOasiHtml & "</td></tr>"
		end if
		if aspAsiUsers > 0  then
			'added for nonbinary 01182020
			groupInfo = groupInfo & "<tr><td><b>A-ASI</b></td><td>" & aspasiuserName & "</td><td>" & aspasipassword & "</td><td>" & formatS(aspAsiCount,"A-ASI","A-ASI's") & " <font color='#666666'>(" & aspAsiCountM & "M | " & aspAsiCountF & "F | " & aspAsiCountN & "N | " & aspAsiCountU & "U)</font></td><td>" & aspAsiUsers & "</td><td>" & activeaspAsiHtml & "</td></tr>"
		end if
		if aspOasiUsers > 0 then
			groupInfo = groupInfo & "<tr><td><b>A-OASI</b></td><td>" & aspasiuserName & "</td><td>" & aspasipassword & "</td><td>" & formatS(aspOasiCount,"A-OASI","A-OASI's") & " <font color='#666666'>(" & aspOasiCountM & "M | " & aspOasiCountF & "F | " & aspOasiCountN & "N | " & aspOasiCountU & "U)</font></td><td>" & aspOasiUsers & "</td><td>" & activeaspOasiHtml & "</td></tr>"
		end if
		if activeAsset then
			groupInfo = groupInfo & "<tr><td><b>Asset</b></td><td>" & username & "</td><td>" & password & "</td><td>" & formatS(assetCount,"ASSET","ASSET's") & "</td><td>" & assetUsers & "</td><td>" & activeAssetHtml & "</td></tr>"
		end if
		if assetTaskUsers > 0 then
			groupInfo = groupInfo & "<tr><td><b>Asset-T</b></td><td>" & assetTaskUsername & "</td><td>" & assetTaskPassword & "</td><td>" & formatS(assetTaskCount,"ASSET-T","ASSET-T's") & "</td><td>" & assetTaskUsers & "</td><td>" & activeTaskAssetHtml & "</td></tr>"
		end if
		if assetPosUsers > 0 then
			groupInfo = groupInfo & "<tr><td><b>Asset-P</b></td><td>" & assetPosUsername & "</td><td>" & assetPosPassword & "</td><td>" & formatS(assetPosCount,"ASSET-P","ASSET-P's") & "</td><td>" & assetPosUsers & "</td><td>" & activePosAssetHtml & "</td></tr>"
		end if
'		groupInfo = groupInfo & "</table>"		
	end if

	emailAutoEmailsHtml = "<a href='../" & application("cartFolder") & "/group_tools.asp?task=autoEmails&gc=" & groupCode & "' class='linkMed'><img src='../images/system/icon_system_emailer.gif' width='18' height='18' border='0'>&nbsp;Email Group Leader 'Group Leader Introduction and/or Group Log-in Codes'</a>"	
	groupInfo = groupInfo & "<tr><td colspan='6'>"&emailAutoEmailsHtml
	groupInfo = groupInfo & "<br>" & resultsAccessHtml & "</td></tr>"

'	groupInfo = groupInfo & "</table><b>Notes:</b> " & notes
	
	groupInfo = groupInfo & "<br><b>Invoices & Orders:</b> " & invoiceInfoHtml
'	groupInfo = groupInfo & "<br>&nbsp;"
	
'	groupInfo = groupInfo & "</td></tr>" & chr(10)
	if extraLogInfo <> "" then groupInfo = groupInfo & "<br>" & extraLogInfo
'	if activeAsiHtml <> "" then groupInfo = groupInfo & "<br>" & activeAsiHtml
'	if activeOasiHtml <> "" then groupInfo = groupInfo & "<br>" & activeOasiHtml
'	if activeAspAsiHtml <> "" then groupInfo = groupInfo & "<br>" & activeAspAsiHtml
'	if activeAspOasiHtml <> "" then groupInfo = groupInfo & "<br>" & activeAspOasiHtml
	if activeAsi360Html <> "" then groupInfo = groupInfo & "<br>" & activeAsi360Html
	if activeAspAsi360Html <> "" then groupInfo = groupInfo & "<br>" & activeAspAsi360Html
'	if activeAssetHtml <> "" then groupInfo = groupInfo & "<br>" & activeAssetHtml
'	if activeTaskAssetHtml <> "" then groupInfo = groupInfo & "<br>" & activeTaskAssetHtml
'	if activePosAssetHtml <> "" then groupInfo = groupInfo & "<br>" & activePosAssetHtml
'	if resultsAccessHtml <> "" then groupInfo = groupInfo & "<br>" & resultsAccessHtml
	groupInfo = groupInfo & "</td></tr>" & chr(10)

'	+++++	End same code on tools/reports_group_summary.asp and admin/groups_display.asp
'	+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

'	+++++	Date entered / Original ID# column heading check
	col3Label = "Date<br>Collected"
	SQL = "SELECT lblDate FROM instruments.contact WHERE ((contact.groupCode)=" & groupCode & ") AND (lblVersion = '13R')"
	rsDB.Open SQL, instConn, 1,3
	if not rsDB.EOF and not rsDB.BOF then ' no asi's (13R) found
		lblDate = rsDB("lblDate")
		if isNull(lblDate) or lblDate = "" then
			col3Label = "Original<br>ID#"
	'		orderBy = " ORDER BY originalID"
		end if
	end if
	rsDB.close
	
'	editGroupHtml = "<a href='log_edit.asp?gc=" & groupCode & "' class='linkMed'><img src='../images/system/icon_system_log_edit.gif' alt='Edit group log' width='18' height='18' border='0'>&nbsp;Edit the Group " & groupCode & " Log Entry</a>"
'	editLeaderHtml = "<a href='leaders_edit.asp?ID=" & ID & "' class='linkMed'><img src='../images/system/icon_system_leaders_edit.gif' width='18' height='18' border='0'>&nbsp;Group Leader " & leaderName & "</a>"
'	viewSummaryHtml = "<a href='../" & application("cartFolder") & "/reports_group_summary.asp?gc=" & groupCode & "' class='linkMed'><img src='../images/system/icon_system_reports_group.gif' alt='Group Summary Report' width='18' height='18' border='0'>&nbsp;View the Group " & groupCode & " Summary Report</a>"
'	emailSummaryHtml = "<br><a href='../" & application("cartFolder") & "/reports_group_summary.asp?gc=" & groupCode & "#email' class='linkMed'><img src='../images/system/icon_system_emailer.gif' width='18' height='18' border='0'>&nbsp;Email the Group " & groupCode & " Summary Report</a>"
'	emailAutoEmailsHtml = "<a href='../" & application("cartFolder") & "/group_tools.asp?task=autoEmails&gc=" & groupCode & "' class='linkMed'><img src='../images/system/icon_system_emailer.gif' width='18' height='18' border='0'>&nbsp;Email Group Leader 'Email Group Leader Introduction or Group Log-in Codes'</a>"
	
	pageIconHtml = "<img src='" & getServerImageUrl() & "images/system/icon_system_log.gif' width='18' height='18' border='0'>"
'	pageIconHtml = "<img src='" & getServerImageUrl() & "images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"

'	pageInfoNewHtml = "<a href='log_edit.asp?ID=0' class='linkMed'><img src='" & getServerImageUrl() & "images/system/icon_system_log_new.gif' width='18' height='18' border='0'>&nbsp;Add a new " & pageSingle & "</a>"
'	pageInfoNewHtml = "<a href='" & frameName & "_edit.asp?ID=0'><img src='" & getServerImageUrl() & "images/system/icon_system_" & frameName & "_new.gif' width='18' height='18' border='0'></a>&nbsp;<a href='" & frameName & "_edit.asp?ID=0' class='linkMed'>Add a new " & pageSingle & "</a>"

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>
<script src="/Scripts/jquery/js/jquery-1.8.2.js"></script>
<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 320px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 60px; width: 320px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	#wrapper{
		display: none;
	}
</style>

</head>

<body onLoad="<%=onLoadMenu%>" bgproperties="fixed" leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">
<div id="wrapper">
<map name="styles">
	<area shape="rect" coords="0,0,21,65" href="javascript:sortColumn('intrinsic');">
	<area shape="rect" coords="22,0,43,65" href="javascript:sortColumn('competitive');">
	<area shape="rect" coords="44,0,65,65" href="javascript:sortColumn('power');">
	<area shape="rect" coords="66,0,87,65" href="javascript:sortColumn('personal');">
	<area shape="rect" coords="88,0,109,65" href="javascript:sortColumn('social');">
	<area shape="rect" coords="110,0,131,65" href="javascript:sortColumn('entrusting');">
	<area shape="rect" coords="132,0,153,65" href="javascript:sortColumn('collaborative');">
	<area shape="rect" coords="154,0,175,65" href="javascript:sortColumn('contributory');">
	<area shape="rect" coords="176,0,198,65" href="javascript:sortColumn('vicarious');">
</map>

<!--#include virtual='/ssi/banner_admin.asp'-->
<br>
<%
'	if Request.QueryString("type") <> "print" then ' display 'printer friendly' link
%>
<!--		<div align="center">&nbsp;<br><a href="<%=frameName%>.asp?type=print&amp;groupCode=<%=groupCode%>" target="_blank"><img src="../images/system/icon_printer_friendly.png" border="0"></a></div>-->
<%
'	end if
%>


<%
'	+++++	Set up html block html
'	Add basePageTitle, pageTitle and pageIconHtml
	reportPageTitle = extraCssHtml
	reportPageTitle = reportPageTitle & "<tr class='heading1'>" & chr(10)
	reportPageTitle = reportPageTitle & "  <td class='tableStyle2aDiv' height='26' colspan='" & emailColSpan-1 & "'>" & basePageTitle & pageTitle & "</td>" & chr(10)
	reportPageTitle = reportPageTitle & "  <td class='tableStyle2aDiv' align='right'>" & pageIconHtml & "</td>" & chr(10)
	reportPageTitle = reportPageTitle & "</tr>" & chr(10)
	reportPageTitle = reportPageTitle & groupStatusText & chr(10)
	reportPageTitle = getBlockHtmlOpenTable(emailTableWidth,"tableStyle2a") & reportPageTitle & getBlockHtmlCloseTable()' & "&nbsp;"

'	+++++	Display page heading
	Response.Write(reportPageTitle)

%>
<div align="center"><center>
<table class="fontMed" cellpadding="0" cellspacing="0" width="<%=tableWidth%>"">
  <tr>
    <td width="<%=tableWidth%>"><img src="../images/spacer.gif" width="<%=tableWidth%>" height="1"></td><!--  -->
  </tr>
<%
'	+++++	Display message text if needed
	if msgText <> "" then
		call displayMsgV2(msgText) ' functions_extras
	end if

'	+++++	Display assembled group info	
	Response.Write( groupInfo )

	if Request.QueryString("type") <> "print" then
%>
	<tr>
<!--	  <td colspan="<%=colSpan%>">&nbsp;<br><%=editGroupHtml%>&nbsp;&nbsp;&nbsp;&nbsp;<%=editLeaderHtml%><br><%=viewSummaryHtml%><%=emailSummaryHtml%><br><%=emailAutoEmailsHtml%></td>-->
	  <td colspan="<%=colSpan%>">&nbsp;<br><%=emailSummaryHtml%></td>
	</tr>
<%
	end if
%>
</table>
</center></div>

<form method="post" action="inventory_remove.asp?task=remove" id="deleteForm" name="deleteForm">

<%
	emailList = ""
	totalRecordCount = 0
	
	htmlTableSpacers =					  "<tr>" & chr(10)
	htmlTableSpacers = htmlTableSpacers & "	<!--extraColumn-->"
	htmlTableSpacers = htmlTableSpacers & "	<td width='40'><img src='../images/spacer.gif' height='2' width='40'></td>" & chr(10)' ID
	htmlTableSpacers = htmlTableSpacers & "	<td width='60'><img src='../images/spacer.gif' height='2' width='60'></td>" & chr(10)' date
	htmlTableSpacers = htmlTableSpacers & "	<td width='30'><img src='../images/spacer.gif' height='2' width='30'></td>" & chr(10)' sex / age
	htmlTableSpacers = htmlTableSpacers & "	<td width='30'><img src='../images/spacer.gif' height='2' width='30'></td>" & chr(10)' education
	htmlTableSpacers = htmlTableSpacers & "	<td width='180'><img src='../images/spacer.gif' height='2' width='180'></td>" & chr(10)' name
	htmlTableSpacers = htmlTableSpacers & "	<td width='26'><img src='../images/spacer.gif' height='2' width='26'></td>" & chr(10)' CM
	for c = 1 to 9 ' 9 scores 22 * 9 = 198px
		htmlTableSpacers = htmlTableSpacers & "	<td width='22'><img src='../images/spacer.gif' height='2' width='22'></td>" & chr(10)
	next
	htmlTableSpacers = htmlTableSpacers & "	<td width='16'><img src='../images/spacer.gif' height='2' width='16'></td>" & chr(10)' graph
	htmlTableSpacers = htmlTableSpacers & "	<td width='20'><img src='../images/spacer.gif' height='2' width='20'></td>" & chr(10)' print
	htmlTableSpacers = htmlTableSpacers & "	<td width='20'><img src='../images/spacer.gif' height='2' width='20'></td>" & chr(10)' delete box
	htmlTableSpacers = htmlTableSpacers & "</tr>" & chr(10)

'	Two table spacings needed, one with the extra colored column	
	htmlTableSpacers1 = replace(htmlTableSpacers,"<!--extraColumn-->","")
	htmlTableSpacers2 = replace(htmlTableSpacers,"<!--extraColumn-->","<td width='20'><img src='../images/spacer.gif' height='2' width='20'></td>")
	
'	Set up table spacing
	Response.Write("<div align='center'><center>" & chr(10))' main table layout
	Response.Write("<table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='" & tableWidth & "'>" & chr(10))
	Response.Write(htmlTableSpacers2)
%>

	<!--#include virtual='/ssi/functions_group_summary_detail.asp'-->
	
<%
'	++++++++++++++++++++++++++++++++++++++++++
'	++++++++++++++  ASI info +++++++++++++++++
	selectSQL = "SELECT contact.lblVersion, contact.ID, contact.activeRecord, contact.personalPrivacy, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean "
	fromSQL = "FROM (instruments.contact INNER JOIN instruments.demog ON contact.ID = demog.ID) INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID "
	whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13R' AND activeRecord=1"
	
	SQL = selectSQL & fromSQL & whereSQL & orderBy
	rsDB.Open SQL, instConn, 0,1
	asiCount = displayRecordData(tableWidth,colSpan,totalRecordCount) ' display and count asi records
	rsDB.Close
	
	if asiCount > 0 then
'		++++++++++++++  ASI Composites info +++++++
		totalRecordCount = totalRecordCount + asiCount
		
		Response.Write("<tr><td colspan='" & colSpan & "'><img src='../images/spacer_h1.gif' width='" & tableWidth-20 & "' height='2'></td></tr>" & chr(10))
		
		Response.Write(showCompositeRow("13G",groupCode,asiCount)) ' Group ASI
		Response.Write(showCompositeRow("13M",groupCode,asiCount)) ' Group Male ASI
		Response.Write(showCompositeRow("13F",groupCode,asiCount)) ' Group Female ASI

		Response.Write("</table></center></div></td></tr>" & chr(10))' asi chart table
		Response.Write("<tr><td colspan='" & colSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;</td></tr>" & chr(10))
	
	end if ' asiCount > 0
	
'	++++++++++++++++++++++++++++++++++++++++++
'	++++++++++++++  A-ASI info +++++++++++++++++
	selectSQL = "SELECT contact.lblVersion, contact.ID, contact.activeRecord, contact.personalPrivacy, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean "
	fromSQL = "FROM (instruments.contact INNER JOIN instruments.demog ON contact.ID = demog.ID) INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID "
	whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13AR' AND activeRecord=1"
	
	SQL = selectSQL & fromSQL & whereSQL & orderBy
	rsDB.Open SQL, instConn, 0,1
	aspAsiCount = displayRecordData(tableWidth,colSpan,totalRecordCount) ' display and count asi records
	rsDB.Close
	
	if aspAsiCount > 0 then
'		++++++++++++++  A-ASI Composites info +++++++
		totalRecordCount = totalRecordCount + asiCount
		
		Response.Write("<tr><td colspan='" & colSpan & "'><img src='../images/spacer_h1.gif' width='" & tableWidth-20 & "' height='2'></td></tr>" & chr(10))
		
		Response.Write(showCompositeRow("13AG",groupCode,asiCount)) ' Group ASI
		Response.Write(showCompositeRow("13AM",groupCode,asiCount)) ' Group Male ASI
		Response.Write(showCompositeRow("13AF",groupCode,asiCount)) ' Group Female ASI

		Response.Write("</table></center></div></td></tr>" & chr(10))' asi chart table
		Response.Write("<tr><td colspan='" & colSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;</td></tr>" & chr(10))
	
	end if ' asiCount > 0
	
	
'	++++++++++++++++++++++++++++++++++++++++++
'	++++++++++++++  OASI info ++++++++++++++++
	selectSQL = "SELECT contact.lblVersion, contact.ID, contact.activeRecord, contact.personalPrivacy, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean "
	fromSQL = "FROM (instruments.contact INNER JOIN instruments.demog ON contact.ID = demog.ID) INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID "
	whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13O' AND activeRecord=1"

	SQL = selectSQL & fromSQL & whereSQL & orderBy
	rsDB.Open SQL, instConn, 0,1
	oasiCount = displayRecordData(tableWidth,colSpan,totalRecordCount) ' display and count oasi records
	rsDB.Close
	
	if oasiCount > 0 then
'		+++++++++++++  OASI Composite info +++++++
		totalRecordCount = totalRecordCount + oasiCount
		
		Response.Write("<tr><td colspan='" & colSpan & "'><img src='../images/spacer_h1.gif' width='" & tableWidth-20 & "' height='2'></td></tr>" & chr(10))
		
		Response.Write(showCompositeRow("13GO",groupCode,oasiCount)) ' Group OASI
		Response.Write(showCompositeRow("13MO",groupCode,oasiCount)) ' Group Male OASI
		Response.Write(showCompositeRow("13FO",groupCode,oasiCount)) ' Group Female OASI
		
		Response.Write("</table></center></div></td></tr>" & chr(10))' oasi chart table
		Response.Write("<tr><td colspan='" & colSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;</td></tr>" & chr(10))

	end if ' oasiCount > 0
	
'	++++++++++++++++++++++++++++++++++++++++++
'	++++++++++++++  A-OASI info ++++++++++++++++
	selectSQL = "SELECT contact.lblVersion, contact.ID, contact.activeRecord, contact.personalPrivacy, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean "
	fromSQL = "FROM (instruments.contact INNER JOIN instruments.demog ON contact.ID = demog.ID) INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID "
	whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13AO' AND activeRecord=1"

	SQL = selectSQL & fromSQL & whereSQL & orderBy
	rsDB.Open SQL, instConn, 0,1
	aspOasiCount = displayRecordData(tableWidth,colSpan,totalRecordCount) ' display and count oasi records
	rsDB.Close
	
	if aspOasiCount > 0 then
'		+++++++++++++  A-OASI Composite info +++++++
		totalRecordCount = totalRecordCount + oasiCount
		
		Response.Write("<tr><td colspan='" & colSpan & "'><img src='../images/spacer_h1.gif' width='" & tableWidth-20 & "' height='2'></td></tr>" & chr(10))
		
		Response.Write(showCompositeRow("13AGO",groupCode,oasiCount)) ' Group OASI
		Response.Write(showCompositeRow("13AMO",groupCode,oasiCount)) ' Group Male OASI
		Response.Write(showCompositeRow("13AFO",groupCode,oasiCount)) ' Group Female OASI
		
		Response.Write("</table></center></div></td></tr>" & chr(10))' oasi chart table
		Response.Write("<tr><td colspan='" & colSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;</td></tr>" & chr(10))

	end if ' oasiCount > 0
		
'	++++++++++++++++++++++++++++++++++++++++++
'	++++++++++++++  Asset info +++++++++++++++++
	selectSQL = "SELECT contact.lblVersion, contact.ID, contact.activeRecord, contact.personalPrivacy, contact.firstName, contact.lastName, contact.lblDate, contact.assetTitle, contact.email, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean "
	fromSQL = "FROM asset.contact INNER JOIN asset.userInfo ON contact.ID = userInfo.ID "
	whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13A' AND activeRecord=1"
	
	SQL = selectSQL & fromSQL & whereSQL' & orderBy
	rsDB.Open SQL, assetConn, 0,1
	assetCount = displayRecordData(tableWidth,colSpan,totalRecordCount) ' display and count records
	rsDB.Close
	
	if assetCount > 0 then
		totalRecordCount = totalRecordCount + assetCount
		
		Response.Write("</table></center></div></td></tr>" & chr(10))' chart table
		Response.Write("<tr><td colspan='" & colSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;</td></tr>" & chr(10))
	end if
		
'	++++++++++++++++++++++++++++++++++++++++++
'	++++++++++++++  Task Asset info +++++++++++++++++
	selectSQL = "SELECT contact.lblVersion, contact.ID, contact.activeRecord, contact.personalPrivacy, contact.firstName, contact.lastName, contact.lblDate, contact.assetTitle, contact.email, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean "
	fromSQL = "FROM asset.contact INNER JOIN asset.userInfo ON contact.ID = userInfo.ID "
	whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13TA' AND activeRecord=1"
	
	SQL = selectSQL & fromSQL & whereSQL' & orderBy
	rsDB.Open SQL, assetConn, 0,1
	assetTaskCount = displayRecordData(tableWidth,colSpan,totalRecordCount) ' display and count records
	rsDB.Close
	
	if assetTaskCount > 0 then
		totalRecordCount = totalRecordCount + assetTaskCount
		
		Response.Write("</table></center></div></td></tr>" & chr(10))' chart table
		Response.Write("<tr><td colspan='" & colSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;</td></tr>" & chr(10))
	end if
		
'	++++++++++++++++++++++++++++++++++++++++++
'	++++++++++++++  Asset-P info +++++++++++++++++
	selectSQL = "SELECT contact.lblVersion, contact.ID, contact.activeRecord, contact.personalPrivacy, contact.firstName, contact.lastName, contact.lblDate, contact.assetTitle, contact.email, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean "
	fromSQL = "FROM asset.contact INNER JOIN asset.userInfo ON contact.ID = userInfo.ID "
	whereSQL = "WHERE contact.groupCode=" & groupCode & " AND lblVersion = '13PA' AND activeRecord=1"
	
	SQL = selectSQL & fromSQL & whereSQL' & orderBy
	rsDB.Open SQL, assetConn, 0,1
	assetPosCount = displayRecordData(tableWidth,colSpan,totalRecordCount) ' display and count records
	rsDB.Close
	
	if assetPosCount > 0 then
		totalRecordCount = totalRecordCount + assetPosCount
		
		Response.Write("</table></center></div></td></tr>" & chr(10))' chart table
		Response.Write("<tr><td colspan='" & colSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;</td></tr>" & chr(10))
	end if
	
'	++++++++++++++++++++++++++++++++++++++++++
'	++++++++++++++  database composites info +++++++++++++++++
	selectSQL = "SELECT composites.lblVersion, composites.activeRecord, composites.compositeID, composites.title, composites.dateAdded, composites.style1, composites.style2, composites.style3, composites.style4, composites.style5, composites.style6, composites.style7, composites.style8, composites.style9, composites.cMean "
	fromSQL = "FROM composites.composites "
	whereSQL = "WHERE composites.groupCode=" & groupCode & " AND lblVersion = '13C' AND activeRecord=1"
	
	SQL = selectSQL & fromSQL & whereSQL' & orderBy
	rsDB.Open SQL, comConn, 0,1
	comCount = displayRecordData(tableWidth,colSpan,totalRecordCount) ' display and count records
	rsDB.Close
	
	if comCount > 0 then
		totalRecordCount = totalRecordCount + comCount
		
		Response.Write("</table></center></div></td></tr>" & chr(10))
		Response.Write("<tr><td colspan='" & colSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;</td></tr>" & chr(10))
	end if

'	++++++++++++++++++++++++++++++++++++++++++
'	++++++++++++++  360 group info +++++++++++++++++
	selectSQL = "SELECT contact.lblVersion, contact.ID, contact.activeRecord, contact.personalPrivacy, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean "
	fromSQL = "FROM (instruments.contact INNER JOIN instruments.demog ON contact.ID = demog.ID) INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID "
	whereSQL = "WHERE contact.groupCode=" & groupCode & " AND (lblVersion = '13EM' OR lblVersion = '13EF') AND activeRecord=1"
	
	SQL = selectSQL & fromSQL & whereSQL & orderBy
	rsDB.Open SQL, instConn, 0,1
	focusCount = displayRecordData(tableWidth,colSpan,totalRecordCount) ' display and count asi records
	rsDB.Close
	
	if focusCount > 0 then
'		++++++++++++++  360 group info +++++++
		totalRecordCount = totalRecordCount + focusCount
		
		Response.Write("<tr><td colspan='" & colSpan & "'><img src='../images/spacer_h1.gif' width='" & tableWidth-20 & "' height='2'></td></tr>" & chr(10))
		
		Response.Write(showCompositeRow("13EG",groupCode,focusCount)) ' Group ASI
		Response.Write(showCompositeRow("13EM",groupCode,focusCount)) ' Group Male ASI
		Response.Write(showCompositeRow("13EF",groupCode,focusCount)) ' Group Female ASI

		Response.Write("</table></center></div></td></tr>" & chr(10))' asi chart table
		Response.Write("<tr><td colspan='" & colSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;</td></tr>" & chr(10))
	
	end if ' focusCount > 0

'	++++++++++++++++++++++++++++++++++++++++++
'	++++++++++++++  A-360 group info +++++++++++++++++
	selectSQL = "SELECT contact.lblVersion, contact.ID, contact.activeRecord, contact.personalPrivacy, contact.firstName, contact.lastName, contact.lblDate, contact.email, demog.sex, demog.age, demog.completed_education, userInfo.style1, userInfo.style2, userInfo.style3, userInfo.style4, userInfo.style5, userInfo.style6, userInfo.style7, userInfo.style8, userInfo.style9, userInfo.cMean "
	fromSQL = "FROM (instruments.contact INNER JOIN instruments.demog ON contact.ID = demog.ID) INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID "
	whereSQL = "WHERE contact.groupCode=" & groupCode & " AND (lblVersion = '13AEM' OR lblVersion = '13AEF') AND activeRecord=1"
	
	SQL = selectSQL & fromSQL & whereSQL & orderBy
	rsDB.Open SQL, instConn, 0,1
	focusCount = displayRecordData(tableWidth,colSpan,totalRecordCount) ' display and count asi records
	rsDB.Close
	
	if focusCount > 0 then
'		++++++++++++++  A-360 group info +++++++
		totalRecordCount = totalRecordCount + focusCount
		
		Response.Write("<tr><td colspan='" & colSpan & "'><img src='../images/spacer_h1.gif' width='" & tableWidth-20 & "' height='2'></td></tr>" & chr(10))
		
		Response.Write(showCompositeRow("13AEG",groupCode,focusCount)) ' Group ASI
		Response.Write(showCompositeRow("13AEM",groupCode,focusCount)) ' Group Male ASI
		Response.Write(showCompositeRow("13AEF",groupCode,focusCount)) ' Group Female ASI

		Response.Write("</table></center></div></td></tr>" & chr(10))' asi chart table
		Response.Write("<tr><td colspan='" & colSpan + 1 & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>&nbsp;</td></tr>" & chr(10))
	
	end if ' focusCount > 0
	
	
'	Personal contact information remains private from their group leader
	Response.Write("<tr><td colspan='" & colSpan + 1 & "'><font class='fontSmall'>* Names for ASI and OASI records that <font color='" & personalPrivacyColor & "'>display in this color</font> have requested<br>&nbsp;&nbsp;that their personal contact information remain private from their group leader.</font></td></tr>" & chr(10))
	
'	Composite info
	Response.Write("<tr><td colspan='" & colSpan + 1 & "'><font class='fontSmall'>&nbsp;<br>** Group, Male, and Female Composites only display if more than one record is available to create the composite. For example,<br>&nbsp;&nbsp;&nbsp;&nbsp;if there is a group with 8 records in it and there is only one male in the group, a male group composite cannot be created.</font></td></tr>" & chr(10))
	
'	delete selected icon	
	Response.Write("<tr><td colspan='" & colSpan + 1 & "' align='right'><a href='javascript:deleteSelected();' onMouseOver='sendHov();' onMouseOut='sendOut();'><img src='../images/spacer.gif' name='delSelected' width='100' height='22' border='0'></a></td></tr>" & chr(10))
	Response.Write("</table></center></div>" & chr(10))' main table

'	Set up footer links
'	++++++++++++++++++++++++++++++++++++++++++

'	has an asset comparison has been run
	if isNull(prevCompGroupCode) or prevCompGroupCode = "" then
		' nothing
		else
			select case prevCompLblVer
				case "13R"
					lblInitials = "ASI's"
				case "13O"
					lblInitials = "OASI's"
				case "13AR"
					lblInitials = "A-ASI's"
				case "13AO"
					lblInitials = "A-OASI's"
			end select
			assetCompLink = "Group " & prevCompGroupCode & " " & lblInitials & " have been ranked against ASSET ID# " & prevCompAssetID & ".  <img src='../images/nav_dot.gif'>&nbsp;<a href='asset_comparison.asp?ID=" & prevCompAssetID & "&compGroupCode=" & prevCompGroupCode & "' class='linkMed'>View the ranking</a><br>&nbsp;<br>"
	end if
	
'	email list
	if len(emailList) <> 0 then emailList = left(emailList,(len(emailList)-1))
	
	Response.Write("<div align='center'><center>" & chr(10))
	Response.Write("<table class='tableFont' border='0' cellpadding='0' cellspacing='0' width='" & tableWidth & "'>" & chr(10))
	
	if totalRecordCount > 0 then '	show email group and create composite set links
		if Request.QueryString("type") <> "print" then
%>
		  <tr>
			<td align="center"><%=assetCompLink%><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="composites_db_edit.asp?compositeID=0&amp;groupCode=<%=groupCode%>" class="linkMed">Create a new Sub-Group Composite</a>&nbsp;<img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">
			<br>&nbsp;<br><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="mailto:<%=emailList%>?subject=The Achieving Styles Inventory" class="linkMed">Email the group</a>&nbsp;<img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">
			<br>&nbsp;<br><%=editGroupHtml%>&nbsp;&nbsp;&nbsp;&nbsp;<%=editLeaderHtml%><br>&nbsp;<%=viewSummaryHtml%>&nbsp;&nbsp;&nbsp;&nbsp;<%=emailSummaryHtml%><br><%=emailAutoEmailsHtml%><br>&nbsp;</td>
		  </tr>
		</form><!-- deleteForm -->
<%
		end if ' print
		else
			Response.Write(getBlockHtmlOpenTable(tableWidth,"fontMed"))
			Response.Write("<tr><td align='center'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><font color='#663300'><br>There are no records for this group on file.<br></font><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'></td></tr>" & chr(10))
			Response.Write("<tr><td align='center'><img src='../images/spacer.gif' width='1' height='600'></td></tr>" & chr(10))
			Response.Write(getBlockHtmlCloseTable())
	end if
	
	Set rsDB = Nothing
%>

<form method="post" action="<%=frameName%>.asp?search=yes&amp;groupCode=<%=groupCode%>" id="searchForm" name="searchForm">
  <input type="hidden" name="sortBy" value="<%=sortBy%>">
  <input type="hidden" name="lowHigh" value="<%=lowHigh%>">
</form>

</table>
</center></div>
<%
	if Request.QueryString("type") <> "print" then ' display 'printer friendly' link
		printerfriendly = "<div align='center'><a id='printer_friendly_button' href='"&frameName&".asp?type=print&amp;groupCode="&groupCode&"' target='_blank'><img src='/images/system/icon_printer_100.png' align='right' height='40' width='40'><p style='margin-top:5px;margin-bottom:0px;margin-left:5px;font-size:10px; color:#333; text-decoration:none;'>Printer-friendly version<br>(page will open in a new window)</p></a></div>"
	end if
	response.Write(printerfriendly)
%>

<form method="post" action="<%=frameName%>.asp?groupCode=<%=groupCode%>" id="deleteFocalForm" name="deleteFocalForm">
  <input type="hidden" name="task" value="deleteTempFocal">
  <input type="hidden" name="deleteTempFocal_lblversion" id="deleteTempFocal_lblversion" value="">
  <input type="hidden" name="deleteTempFocalEmail" id="deleteTempFocalEmail" value="">
</form>

<script>
function deleteFocal(focalType,focalName,focalEmail,lblversion) { 

    if (confirm('Are you sure you want to delete the TEMPORARY record for the ' + focalType + ' Focal Person?\n\n' + focalName + '\n' + focalEmail + '\n\n***THIS CANNOT BE UNDONE***')){
    	document.getElementById("deleteTempFocal_lblversion").value = lblversion;
    	document.getElementById("deleteTempFocalEmail").value = focalEmail;
    	document.getElementById("deleteFocalForm").submit();
    } else {
    	//do nothing
    }
}
</script>

<!--#include virtual='/ssi/footer_admin.asp'-->


<script type="text/javascript">
$(document).ready(function () {
    $('#wrapper').fadeIn(400).removeClass('hidden');
});
</script>
</div>
</body>
</html>

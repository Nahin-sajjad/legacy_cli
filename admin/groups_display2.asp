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
	set rsDBFocal = Server.CreateObject("ADODB.Recordset")
	
	function showOnePlace(value) ' turns 5 into 5.0
		if value = "" or isNull(value) then value = 0
		if isNumeric(value) then showOnePlace = formatNumber(value,1,-1,0)
	end function


'	+++++	Delete temporary Focal Person (Asp and/or Non-Asp)
if Request.form("task") = "deleteTempFocal" then
	deleteTempFocal_lblversion	= Request.form("deleteTempFocal_lblversion")
	deleteTempFocalEmail		= Request.form("deleteTempFocalEmail")
	SQL = "DELETE FROM userinvtmp where invemail='" & deleteTempFocalEmail & "' and groupcode=" & groupCode & " and lblversion='" & deleteTempFocal_lblversion & "'"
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
	if not session("adminAccess") and cStr(groupCode) <> cStr(session("groupCode")) then Response.Redirect("menu_group_leader.asp?msgCode=1")

'	+++++	common html blocks
	iconCheck = "<img src='" & getServerImageUrl() & "images/system/icon_check.gif'>"
	iconEx = "<img src='" & getServerImageUrl() & "images/system/icon_ex.gif'>"
	
'	+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'	+++++	Get group log info : groupCode variable is always set
'	+++++	Same code on tools/reports_group_summary.asp and admin/groups_display.asp
	ID = 0 ' account.ID
	SQL = "SELECT info.*, infoinfo.* FROM log.info INNER JOIN log.infoinfo ON info.logID = infoinfo.logID WHERE groupCode=" & groupCode
	'response.write("sql=" & sql)
	rsDB.Open SQL,logConn,1,1
	if not rsDB.BOF and not rsDB.EOF then

		

		
'		userPrivacy = rsDB("userPrivacy") ' Participant personal data kept private from Certified Practitioners
		
		asiCount = rsDB("asiCount")
		asiCountM = rsDB("asiCountM")
		asiCountF = rsDB("asiCountF")
		asiCountU = rsDB("asiCountU")
		oasiCount = rsDB("oasiCount")
		aspAsiCount = rsDB("aspAsiCount")
		

		asiUsers = rsDB("asiUsers")
		response.write("asiUsers: " & asiUsers)

		oasiUsers = rsDB("oasiUsers")
		response.write("<br>oasiUsers: " & oasiUsers)

		aspAsiUsers = rsDB("aspAsiUsers")
		response.write("<br>aspAsiUsers: " & aspAsiUsers)

		aspOasiUsers = rsDB("aspOasiUsers")
		response.write("<br>aspOasiUsers: " & aspOasiUsers)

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

	end if
	rsDB.Close
		
%>

</table>
</center></div>





<!--#include virtual='/ssi/footer_admin.asp'-->



</body>
</html>

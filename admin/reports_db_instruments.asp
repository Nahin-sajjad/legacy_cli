<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
	
'	function in this page:
'	addNote()
'	addComma()
'	showCheck()
%>

<!--#include virtual='/ssi/dbconn.asp'-->
<!--#include virtual='/ssi/functions_extras.asp'-->
	
<%
'	+++++	Define page vars
	frameName = "reports"
	tableWidth = 800
	colSpan = 12

	pageTitle = "Inventory Databases Summary"
	basePageTitle = "<a href='reports.asp' class='linkHeading'>Reports:</a>&nbsp;"

	task = Request.Form("task")
	
	Set rsDB = server.CreateObject("ADODB.Recordset")

	set rsDBfunction2 = Server.CreateObject("ADODB.Recordset")
	subSQL = "SELECT groupCode FROM log.info WHERE groupTypeID=2 and fpUserName <> '' GROUP BY groupCode" 'get all groups that are 360's
	rsDBfunction2.open subSQL, logConn,0,1
	groupList360 = ""
	while not rsDBfunction2.eof
		if groupList360 <> "" then groupList360 = groupList360 & ";" 'add separator
		groupList360 = groupList360 & rsDBfunction2("groupCode") 'add group code
		rsDBfunction2.movenext
	wend
	rsDBfunction2.close
	set rsDBfunction2 = nothing

	set rsDBfunction2 = Server.CreateObject("ADODB.Recordset")
	subSQL = "SELECT groupCode FROM instruments.contact INNER JOIN instruments.demog ON contact.ID=demog.ID WHERE (lblVersion='13EM' OR lblVersion='13EF') group by groupCode"
	rsDBfunction2.open subSQL, instConn,0,1
	dim test360
	test360 = ""
	if groupList360 <> "" then test360 = groupList360 & ";" 'add separator
	while not rsDBfunction2.eof
		if inStr(test360,rsDBfunction2("groupCode") & ";") = 0 then
			if groupList360 <> "" then groupList360 = groupList360 & ";" 'add separator
			groupList360 = groupList360 & rsDBfunction2("groupCode") 'add group code
			test360 = test360 & rsDBfunction2("groupCode") & ";"
		end if
		rsDBfunction2.movenext
	wend
	rsDBfunction2.close
	set rsDBfunction2 = nothing

	set rsDBfunction2 = Server.CreateObject("ADODB.Recordset")
	subSQL = "SELECT groupCode FROM log.info WHERE groupTypeID=2 and asiAsp360fpUserName<> '' GROUP BY groupCode" 'get all groups that are A-360's
	rsDBfunction2.open subSQL, logConn,0,1
	groupListAsp360 = ""
	while not rsDBfunction2.eof
		if groupListAsp360 <> "" then groupListAsp360 = groupListAsp360 & ";" 'add separator
		groupListAsp360 = groupListAsp360 & rsDBfunction2("groupCode") 'add group code
		rsDBfunction2.movenext
	wend
	rsDBfunction2.close
	set rsDBfunction2 = nothing

	set rsDBfunction2 = Server.CreateObject("ADODB.Recordset")
	subSQL = "SELECT groupCode FROM instruments.contact INNER JOIN instruments.demog ON contact.ID=demog.ID WHERE (lblVersion='13AEM' OR lblVersion='13AEF') group by groupCode"
	rsDBfunction2.open subSQL, instConn,0,1
	test360 = ""
	if groupListAsp360 <> "" then test360 = groupListAsp360 & ";" 'add separator
	while not rsDBfunction2.eof
		if inStr(test360,rsDBfunction2("groupCode") & ";") = 0 then
			if groupListAsp360 <> "" then groupListAsp360 = groupListAsp360 & ";" 'add separator
			groupListAsp360 = groupListAsp360 & rsDBfunction2("groupCode") 'add group code
			test360 = test360 & rsDBfunction2("groupCode") & ";"
		end if
		rsDBfunction2.movenext
	wend
	rsDBfunction2.close
	set rsDBfunction2 = nothing
	
'	Group 1 to 9999 inventories (Active)
	rsDB.Open "SELECT COUNT(ID) AS totalAsi FROM instruments.contact WHERE (lblVersion='13R') AND groupCode > 0 AND activeRecord=1;", instConn,1,1
	totalAsi = rsDB("totalAsi")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalAspAsi FROM instruments.contact WHERE (lblVersion='13AR') AND groupCode > 0 AND activeRecord=1;", instConn,1,1
	totalAspAsi = rsDB("totalAspAsi")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalOasi FROM instruments.contact WHERE (lblVersion='13O') AND groupCode > 0 AND activeRecord=1;", instConn,1,1
	totalOasi = rsDB("totalOasi")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalAspOasi FROM instruments.contact WHERE (lblVersion='13AO') AND groupCode > 0 AND activeRecord=1;", instConn,1,1
	totalAspOasi = rsDB("totalAspOasi")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalAsset FROM asset.contact WHERE (lblVersion='13A') AND groupCode > 0 AND activeRecord=1;", assetConn,1,1
	totalAsset = rsDB("totalAsset")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalTaskAsset FROM asset.contact WHERE (lblVersion='13TA') AND groupCode > 0 AND activeRecord=1;", assetConn,1,1
	totalTaskAsset = rsDB("totalTaskAsset")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalPosAsset FROM asset.contact WHERE (lblVersion='13PA') AND groupCode > 0 AND activeRecord=1;", assetConn,1,1
	totalPosAsset = rsDB("totalPosAsset")
	rsDB.Close

	'totalAsi360 = getPeriodEvaluatorCount("", "", 0, "", 0, 1, groupList360)
	'response.write("<br /><br />totalAsi360="&totalAsi360)
	rsDB.Open "SELECT COUNT(ID) AS totalAsi360 FROM instruments.contact WHERE (lblVersion='13EM' OR lblVersion='13EF') AND activeRecord=1;", instConn,1,1
	totalAsi360 = rsDB("totalAsi360")
	'response.write("<br />totalAsi360="&totalAsi360)
	rsDB.Close

	'totalAspAsi360 = getPeriodAspEvaluatorCount("", "", 0, "", 0, 1, groupListAsp360)
	rsDB.Open "SELECT COUNT(ID) AS totalAspAsi360 FROM instruments.contact WHERE (lblVersion='13AEM' OR lblVersion='13AEF') AND groupCode > 0 AND activeRecord=1;", instConn,1,1
	totalAspAsi360 = rsDB("totalAspAsi360")
	rsDB.Close

	rsDB.Open "SELECT COUNT(ID) AS totalTotal FROM instruments.contact WHERE (lblVersion='13R' OR lblVersion='13O' OR lblVersion='13AR' OR lblVersion='13AO' OR lblVersion='13EM' OR lblVersion='13EF' OR lblVersion='13AEM' OR lblVersion='13AEF') AND groupCode > 0 AND activeRecord=1;", instConn,1,1
'	totalTotal = rsDB("totalTotal") + totalAsset + totalAsi360
	totalTotal = CLng(rsDB("totalTotal"))
	rsDB.Close
	
'	Group 1 to 8999 inventories (Do for double check)
	rsDB.Open "SELECT COUNT(ID) AS asiUser FROM instruments.contact WHERE lblVersion='13R' AND ( groupCode > 0 AND groupCode < 9000) AND activeRecord=1;", instConn,1,1
	asiUser = rsDB("asiUser")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS aspAsiUser FROM instruments.contact WHERE lblVersion='13AR' AND ( groupCode > 0 AND groupCode < 9000) AND activeRecord=1;", instConn,1,1
	aspAsiUser = rsDB("aspAsiUser")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS oasiUser FROM instruments.contact WHERE lblVersion='13O' AND ( groupCode > 0 AND groupCode < 9000) AND activeRecord=1;", instConn,1,1
	oasiUser = rsDB("oasiUser")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS aspOasiUser FROM instruments.contact WHERE lblVersion='13AO' AND ( groupCode > 0 AND groupCode < 9000) AND activeRecord=1;", instConn,1,1
	aspOasiUser = rsDB("aspOasiUser")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS assetUser FROM asset.contact WHERE (lblVersion='13A') AND ( groupCode > 0 AND groupCode < 9000) AND activeRecord=1;", assetConn,1,1
	assetUser = rsDB("assetUser")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS assetTaskUser FROM asset.contact WHERE (lblVersion='13TA') AND ( groupCode > 0 AND groupCode < 9000) AND activeRecord=1;", assetConn,1,1
	assetTaskUser = rsDB("assetTaskUser")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS assetPosUser FROM asset.contact WHERE (lblVersion='13PA') AND ( groupCode > 0 AND groupCode < 9000) AND activeRecord=1;", assetConn,1,1
	assetPosUser = rsDB("assetPosUser")
	rsDB.Close


	'asiUser360 = getPeriodEvaluatorCount("", "", 0, 9000, 0, 1, groupList360)
	rsDB.Open "SELECT COUNT(ID) AS asiUser360 FROM instruments.contact WHERE (lblVersion='13EM' OR lblVersion='13EF') AND ( groupCode > 0 AND groupCode < 9000) AND activeRecord=1;", instConn,1,1
	asiUser360 = rsDB("asiUser360")
	rsDB.Close

	'aspAsiUser360 = getPeriodAspEvaluatorCount("", "", 0, 9000, 0, 1, groupListAsp360)
	rsDB.Open "SELECT COUNT(ID) AS aspAsiUser360 FROM instruments.contact WHERE (lblVersion='13AEM' OR lblVersion='13AEF') AND ( groupCode > 0 AND groupCode < 9000) AND activeRecord=1;", instConn,1,1
	aspAsiUser360 = rsDB("aspAsiUser360")
	rsDB.Close

	rsDB.Open "SELECT COUNT(ID) AS totalUser FROM instruments.contact WHERE (lblVersion='13R' OR lblVersion='13O' or lblVersion='13AR' OR lblVersion='13AO') AND ( groupCode > 0 AND groupCode < 9000) AND activeRecord=1;", instConn,1,1
	totalUser = CLng(rsDB("totalUser")) + CLng(assetUser) + CLng(assetTaskUser) + CLng(assetPosUser) + CLng(asiUser360) + CLng(aspAsiUser360)
	rsDB.Close
	


'	Group 9000 to 9998 inventories - Administrative series
	rsDB.Open "SELECT COUNT(ID) AS asi9000 FROM instruments.contact WHERE lblVersion='13R' AND ( groupCode >= 9000 AND groupCode < 9999) AND activeRecord=1;", instConn,1,1
	asi9000 = rsDB("asi9000")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS aspAsi9000 FROM instruments.contact WHERE lblVersion='13AR' AND ( groupCode >= 9000 AND groupCode < 9999) AND activeRecord=1;", instConn,1,1
	aspAsi9000 = rsDB("aspAsi9000")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS oasi9000 FROM instruments.contact WHERE lblVersion='13O' AND ( groupCode >= 9000 AND groupCode < 9999) AND activeRecord=1;", instConn,1,1
	oasi9000 = rsDB("oasi9000")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS aspOasi9000 FROM instruments.contact WHERE lblVersion='13AO' AND ( groupCode >= 9000 AND groupCode < 9999) AND activeRecord=1;", instConn,1,1
	aspOasi9000 = rsDB("aspOasi9000")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS asset9000 FROM asset.contact WHERE (lblVersion='13A') AND ( groupCode >= 9000 AND groupCode < 9999) AND activeRecord=1;", assetConn,1,1
	asset9000 = rsDB("asset9000")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS assetTask9000 FROM asset.contact WHERE (lblVersion='13TA') AND ( groupCode >= 9000 AND groupCode < 9999) AND activeRecord=1;", assetConn,1,1
	assetTask9000 = rsDB("assetTask9000")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS assetPos9000 FROM asset.contact WHERE (lblVersion='13PA') AND ( groupCode >= 9000 AND groupCode < 9999) AND activeRecord=1;", assetConn,1,1
	assetPos9000 = rsDB("assetPos9000")
	rsDB.Close
	'asi9000_360 = getPeriodEvaluatorCount("", "", 8999, 9999, 0, 1, groupList360)
	rsDB.Open "SELECT COUNT(ID) AS asi9000_360 FROM instruments.contact WHERE (lblVersion='13EM' OR lblVersion='13EF') AND ( groupCode >= 9000 AND groupCode < 9999 ) AND activeRecord=1;", instConn,1,1
	asi9000_360 = rsDB("asi9000_360")
	rsDB.Close
	'aspAsi9000_360 = getPeriodAspEvaluatorCount("", "", 8999, 9999, 0, 1, groupListAsp360)
	rsDB.Open "SELECT COUNT(ID) AS aspAsi9000_360 FROM instruments.contact WHERE (lblVersion='13AEM' OR lblVersion='13AEF') AND ( groupCode >= 9000 AND groupCode < 9999 ) AND activeRecord=1;", instConn,1,1
	aspAsi9000_360 = rsDB("aspAsi9000_360")
	rsDB.Close	
	rsDB.Open "SELECT COUNT(ID) AS total9000 FROM instruments.contact WHERE (lblVersion='13R' OR lblVersion='13O' or lblVersion='13AR' OR lblVersion='13AO') AND ( groupCode >= 9000 AND groupCode < 9999) AND activeRecord=1;", instConn,1,1
	total9000 = CLng(rsDB("total9000")) + CLng(asset9000) + CLng(assetTask9000) + CLng(assetPos9000) + CLng(asi9000_360) + CLng(aspAsi9000_360)
	rsDB.Close
		
'	Group 9999 inventories
	rsDB.Open "SELECT COUNT(ID) AS asi9999 FROM instruments.contact WHERE lblVersion='13R' AND groupCode = 9999 AND activeRecord=1;", instConn,1,1
	asi9999 = rsDB("asi9999")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS aspAsi9999 FROM instruments.contact WHERE lblVersion='13AR' AND groupCode = 9999 AND activeRecord=1;", instConn,1,1
	aspAsi9999 = rsDB("aspAsi9999")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS oasi9999 FROM instruments.contact WHERE lblVersion='13O' AND groupCode = 9999 AND activeRecord=1;", instConn,1,1
	oasi9999 = rsDB("oasi9999")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS aspOasi9999 FROM instruments.contact WHERE lblVersion='13AO' AND groupCode = 9999 AND activeRecord=1;", instConn,1,1
	aspOasi9999 = rsDB("aspOasi9999")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS asset9999 FROM asset.contact WHERE (lblVersion='13A') AND groupCode = 9999 AND activeRecord=1;", assetConn,1,1
	asset9999 = rsDB("asset9999")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS assetTask9999 FROM asset.contact WHERE (lblVersion='13TA') AND groupCode = 9999 AND activeRecord=1;", assetConn,1,1
	assetTask9999 = rsDB("assetTask9999")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS assetPos9999 FROM asset.contact WHERE (lblVersion='13PA') AND groupCode = 9999 AND activeRecord=1;", assetConn,1,1
	assetPos9999 = rsDB("assetPos9999")
	rsDB.Close
	'asi9999_360 = getPeriodEvaluatorCount("", "", 9998, 10000, 0, 1, groupList360)
	rsDB.Open "SELECT COUNT(ID) AS asi9999_360 FROM instruments.contact WHERE (lblVersion='13EM' OR lblVersion='13EF') AND groupCode = 9999 AND activeRecord=1;", instConn,1,1
	asi9999_360 = rsDB("asi9999_360")
	rsDB.Close
	'aspAsi9999_360 = getPeriodAspEvaluatorCount("", "", 9998, 10000, 0, 1, groupListAsp360)
	rsDB.Open "SELECT COUNT(ID) AS aspAsi9999_360 FROM instruments.contact WHERE (lblVersion='13AEM' OR lblVersion='13AEF') AND groupCode = 9999 AND activeRecord=1;", instConn,1,1
	aspAsi9999_360 = rsDB("aspAsi9999_360")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS total9999 FROM instruments.contact WHERE (lblVersion='13R' OR lblVersion='13O' or lblVersion='13AR' OR lblVersion='13AO') AND groupCode = 9999 AND activeRecord=1;", instConn,1,1
	total9999 = CLng(rsDB("total9999")) + CLng(asset9999) + CLng(assetTask9999) + CLng(assetPos9999) + CLng(asi9999_360) + CLng(aspAsi9999_360)
	rsDB.Close
	

'	Group 1 to 9999 Database Composites
	rsDB.Open "SELECT COUNT(compositeID) AS totalDBcom FROM composites.composites WHERE lblVersion='13C' AND activeRecord=1;", comConn,1,1
	totalDBcom = rsDB("totalDBcom")
	rsDB.Close
	
	totalComAsset = 0
	

'	De-Activated Group 1 to 9999 Composites  - Should always be zero
	rsDB.Open "SELECT COUNT(compositeID) AS totalDBcomDeactivated FROM composites.composites WHERE (lblVersion='13C') AND activeRecord=0;", comConn,1,1
	totalDBcomDeactivated = rsDB("totalDBcomDeactivated")
	rsDB.Close

'	DeActivated Group 1 to 9999 records
	rsDB.Open "SELECT COUNT(ID) AS totalAsiDeActivated FROM instruments.contact WHERE lblVersion='13R' AND groupCode > 0 AND activeRecord=0;", instConn,1,1
	totalAsiDeActivated = rsDB("totalAsiDeActivated")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalAspAsiDeActivated FROM instruments.contact WHERE lblVersion='13AR' AND groupCode > 0 AND activeRecord=0;", instConn,1,1
	totalAspAsiDeActivated = rsDB("totalAspAsiDeActivated")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalOasiDeActivated FROM instruments.contact WHERE lblVersion='13O' AND groupCode > 0 AND activeRecord=0;", instConn,1,1
	totalOasiDeActivated = rsDB("totalOasiDeActivated")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalAspOasiDeActivated FROM instruments.contact WHERE lblVersion='13AO' AND groupCode > 0 AND activeRecord=0;", instConn,1,1
	totalAspOasiDeActivated = rsDB("totalAspOasiDeActivated")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalAssetDeActivated FROM asset.contact WHERE (lblVersion='13A') AND activeRecord=0;", assetConn,1,1
	totalAssetDeActivated = rsDB("totalAssetDeActivated")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalTaskAssetDeActivated FROM asset.contact WHERE (lblVersion='13TA') AND activeRecord=0;", assetConn,1,1
	totalTaskAssetDeActivated = rsDB("totalTaskAssetDeActivated")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalPosAssetDeActivated FROM asset.contact WHERE (lblVersion='13PA') AND activeRecord=0;", assetConn,1,1
	totalPosAssetDeActivated = rsDB("totalPosAssetDeActivated")
	rsDB.Close

	'totalAsiDeActivated360 = getPeriodEvaluatorCount("", "", 0, "", 1, 0, groupList360)
	rsDB.Open "SELECT COUNT(ID) AS totalAsiDeActivated360 FROM instruments.contact WHERE (lblVersion='13EM' OR lblVersion='13EF') AND groupCode > 0 AND activeRecord=0;", instConn,1,1
	totalAsiDeActivated360 = rsDB("totalAsiDeActivated360")
	rsDB.Close

	'totalAspAsiDeActivated360 = getPeriodAspEvaluatorCount("", "", 0, "", 1, 0, groupListAsp360)
	rsDB.Open "SELECT COUNT(ID) AS totalAspAsiDeActivated360 FROM instruments.contact WHERE (lblVersion='13AEM' OR lblVersion='13AEF') AND groupCode > 0 AND activeRecord=0;", instConn,1,1
	totalAspAsiDeActivated360 = rsDB("totalAspAsiDeActivated360")
	rsDB.Close

	rsDB.Open "SELECT COUNT(ID) AS totalDeActivated FROM instruments.contact WHERE (lblVersion='13R' OR lblVersion='13O' OR lblVersion='13AR' OR lblVersion='13AO' OR lblVersion='13EM' OR lblVersion='13EF' OR lblVersion='13AEM' OR lblVersion='13AEF') AND groupCode > 0 AND activeRecord=0;", instConn,1,1
	totalDeActivated = rsDB("totalDeActivated")
	totalTotalDeActivated = totalDeActivated + totalAssetDeActivated + totalTaskAssetDeActivated + totalPosAssetDeActivated
'	totalTotalDeActivated = CLng(rsDB("totalTotalDeActivated")) + CLng(totalAssetDeActivated) + CLng(totalTaskAssetDeActivated) + CLng(totalPosAssetDeActivated)
	'totalTotalDeActivated = CLng(rsDB("totalTotalDeActivated"))
	rsDB.Close
	
'	All Group 1 to 9999 records
	rsDB.Open "SELECT COUNT(ID) AS totalAllAsi FROM instruments.contact WHERE groupCode > 0 AND (lblVersion='13R' OR lblVersion='13G' OR lblVersion='13F' OR lblVersion='13M');", instConn,1,1
	totalAllAsi = rsDB("totalAllAsi")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalAllAspAsi FROM instruments.contact WHERE groupCode > 0 AND (lblVersion='13AR' OR lblVersion='13AG' OR lblVersion='13AF' OR lblVersion='13AM');", instConn,1,1
	totalAllAspAsi = rsDB("totalAllAspAsi")
	rsDB.Close
	
	rsDB.Open "SELECT COUNT(ID) AS totalAllOasi FROM instruments.contact WHERE groupCode > 0 AND (lblVersion='13O' OR lblVersion='13GO' OR lblVersion='13FO' OR lblVersion='13MO');", instConn,1,1
	totalAllOasi = rsDB("totalAllOasi")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalAllAspOasi FROM instruments.contact WHERE groupCode > 0 AND (lblVersion='13AO' OR lblVersion='13AGO' OR lblVersion='13AFO' OR lblVersion='13AMO');", instConn,1,1
	totalAllAspOasi = rsDB("totalAllAspOasi")
	rsDB.Close
	
	rsDB.Open "SELECT COUNT(ID) AS totalAllAsset FROM asset.contact WHERE (lblVersion='13A') AND groupCode > 0;", assetConn,1,1
	totalAllAsset = rsDB("totalAllAsset")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalAllTaskAsset FROM asset.contact WHERE (lblVersion='13TA') AND groupCode > 0;", assetConn,1,1
	totalAllTaskAsset = rsDB("totalAllTaskAsset")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalAllPosAsset FROM asset.contact WHERE (lblVersion='13PA') AND groupCode > 0;", assetConn,1,1
	totalAllPosAsset = rsDB("totalAllPosAsset")
	rsDB.Close

	'totalAllAsi360 = getPeriodEvaluatorCount("", "", 0, "", 0, 1, groupList360) + getPeriodEvaluatorCount("", "", 0, "", 1, 0, groupList360) '360's + deactivated 360's
	rsDB.Open "SELECT COUNT(ID) AS totalAllAsi360 FROM instruments.contact WHERE (lblVersion='13EM' OR lblVersion='13EF');", instConn,1,1 '360's + deactivated 360's
	totalAllAsi360 = rsDB("totalAllAsi360")
	rsDB.Close

	'totalAllAspAsi360 = getPeriodAspEvaluatorCount("", "", 0, "", 0, 1, groupListAsp360) + getPeriodAspEvaluatorCount("", "", 0, "", 1, 0, groupListAsp360) 'A-360's + deactivated A-360's
	rsDB.Open "SELECT COUNT(ID) AS totalAllAspAsi360 FROM instruments.contact WHERE (lblVersion='13AEM' OR lblVersion='13AEF');", instConn,1,1 'A-360's + deactivated A-360's
	totalAllAspAsi360 = rsDB("totalAllAspAsi360")
	rsDB.Close	
	
	totalAllTotal = CLng(totalAllAsi) + CLng(totalAllOasi) + CLng(totalAllAspAsi) + CLng(totalAllAspOasi) + CLng(totalAllAsset) + CLng(totalAllTaskAsset) + CLng(totalAllPosAsset) + CLng(totalAllAsi360) + CLng(totalAllAspAsi360)

	
'	Records in ASSET.mdb
	rsDB.Open "SELECT COUNT(ID) AS assetTableCount FROM asset.contact WHERE ID > 0;", assetConn,1,1
	assetTableCount = rsDB("assetTableCount")
	rsDB.Close
	
'	Records in Composites.mdb
	rsDB.Open "SELECT COUNT(compositeID) AS compositeTableCount FROM composites.composites WHERE compositeID > 0;", comConn,1,1
	compositeTableCount = rsDB("compositeTableCount")
	rsDB.Close
	
'	Records in the contact table
	rsDB.Open "SELECT COUNT(ID) AS contactTableCount FROM instruments.contact WHERE ID > 0;", instConn,1,1
	contactTableCount = rsDB("contactTableCount")
	rsDB.Close
	
'	Records in userInfo table
	rsDB.Open "SELECT COUNT(ID) AS userInfoTableCount FROM instruments.userInfo WHERE ID > 0;", instConn,1,1
	userInfoTableCount = rsDB("userInfoTableCount")
	rsDB.Close
	
'	Records in demog table
	rsDB.Open "SELECT COUNT(ID) AS demogTableCount FROM instruments.demog WHERE ID > 0;", instConn,1,1
	demogTableCount = rsDB("demogTableCount")
	rsDB.Close
	
'	Records in inventory_values table
	rsDB.Open "SELECT COUNT(ID) AS invValuesTableCount FROM instruments.inventory_values WHERE ID > 0;", instConn,1,1
	invValuesTableCount = rsDB("invValuesTableCount")
	rsDB.Close
	
'	Records in stanDev table
'	rsDB.Open "SELECT COUNT(ID) AS stanDevTableCount FROM stanDev WHERE ID > 0;", instConn,1,1
'	stanDevTableCount = rsDB("stanDevTableCount")
'	rsDB.Close


'	+++++	common html blocks
	function getServerImageUrl() ' temp
		getServerImageUrl="../"
	end function
	
	iconCheck = "<img src='" & getServerImageUrl() & "images/system/icon_check.gif'>"
	iconEx = "<img src='" & getServerImageUrl() & "images/system/icon_ex.gif'>"
	
	htmlSpacers =			  "<tr class='tableHeading2'>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='15'><img src='" & getServerImageUrl() & "images/spacer.gif' width='15' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='" & tableWidth-535 & "'><img src='" & getServerImageUrl() & "images/spacer.gif' width='" & tableWidth-535 & "' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='30'><img src='" & getServerImageUrl() & "images/spacer.gif' width='70' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='30'><img src='" & getServerImageUrl() & "images/spacer.gif' width='60' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='30'><img src='" & getServerImageUrl() & "images/spacer.gif' width='60' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='30'><img src='" & getServerImageUrl() & "images/spacer.gif' width='60' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='30'><img src='" & getServerImageUrl() & "images/spacer.gif' width='60' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='30'><img src='" & getServerImageUrl() & "images/spacer.gif' width='65' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='30'><img src='" & getServerImageUrl() & "images/spacer.gif' width='65' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='30'><img src='" & getServerImageUrl() & "images/spacer.gif' width='60' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='30'><img src='" & getServerImageUrl() & "images/spacer.gif' width='60' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='30'><img src='" & getServerImageUrl() & "images/spacer.gif' width='70' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "</tr>" & chr(10)
	
	htmlColumns = htmlColumns & "<tr>" & chr(10)
	htmlColumns = htmlColumns & "  <td height='18' colspan='" & colSpan-10 & "'><img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;<b><!--XXtitleXX--></b>&nbsp;</td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings' align='right'>ASI<img src='" & getServerImageUrl() & "images/spacer.gif' width='10' height='10'></td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings' align='right'>OASI<img src='" & getServerImageUrl() & "images/spacer.gif' width='10' height='10'></td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings' align='right'>A-ASI<img src='" & getServerImageUrl() & "images/spacer.gif' width='10' height='10'></td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings' align='right'>A-OASI<img src='" & getServerImageUrl() & "images/spacer.gif' width='10' height='10'></td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings' align='right'>ASSET<img src='" & getServerImageUrl() & "images/spacer.gif' width='10' height='10'></td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings' align='right'>ASSET-T<img src='" & getServerImageUrl() & "images/spacer.gif' width='10' height='10'></td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings' align='right'>ASSET-P<img src='" & getServerImageUrl() & "images/spacer.gif' width='10' height='10'></td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings' align='right'>360<img src='" & getServerImageUrl() & "images/spacer.gif' width='10' height='10'></td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings' align='right'>A-360<img src='" & getServerImageUrl() & "images/spacer.gif' width='10' height='10'></td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings' align='right'>&nbsp;Total<img src='" & getServerImageUrl() & "images/spacer.gif' width='10' height='10'></td>" & chr(10)
	htmlColumns = htmlColumns & "  <td align='right'>&nbsp;<img src='" & getServerImageUrl() & "images/spacer.gif' width='10' height='10'></td>" & chr(10)
	htmlColumns = htmlColumns & "  <td></td>" & chr(10)
	htmlColumns = htmlColumns & "</tr>" & chr(10)
	
	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.headings {	color: #006699;
	background-color: ffffff;
	text-decoration: underline;
	font-size: 12px;
	font-family: Arial, Helvetica;
	font-weight: bold; }
</style>
</head>

<body>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align="center"><center>
<table class="tableStyle1a" width="<%=tableWidth%>" cellpadding="0" cellspacing="0" border="0">
  <tr class="heading1">
    <td width="<%=tableWidth-50%>"><img src="../images/spacer.gif" width="<%=tableWidth-50%>" height="1"></td>
	<td width="50"><img src="../images/spacer.gif" width="50" height="1"></td>
  </tr>
  <tr class="heading1">
    <td height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td align="right"><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth%>" border="0" cellpadding="0" cellspacing="0">
<%	=htmlSpacers%>
<%	=replace(htmlColumns,"<!--XXtitleXX-->","ASI and OASI Database Summary")%>
  <tr bgColor="#ffffff">
	<td height="20">&nbsp;</td>
	<td>Active ASI/OASI/A-ASI/A-OASI/Eval/A-Eval Inventory Records</td>
	<td align="right"><%=addComma(totalAsi)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalOasi)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalAspAsi)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalAspOasi)%>&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalAsi360)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalAspAsi360)%>&nbsp;&nbsp;</td>
	<td align="right">&nbsp;<%=addComma(totalTotal)%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
  <tr bgColor="#ffffff">
	<td height="20">&nbsp;</td>
	<td>De-Activated Records&nbsp;</td>
	<td align="right"><%=addComma(totalAsiDeActivated)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalOasiDeActivated)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalAspAsiDeActivated)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalAspOasiDeActivated)%>&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalAsiDeActivated360)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalAspAsiDeActivated360)%>&nbsp;&nbsp;</td>
	<td align="right">&nbsp;<%=addComma(totalDeActivated)%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
<%
	totalRecordsASI = CLng(totalAsi)+CLng(totalAsiDeActivated)
	totalRecordsOASI = CLng(totalOasi)+CLng(totalOasiDeActivated)
	totalRecordsAspASI = CLng(totalAspAsi)+CLng(totalAspAsiDeActivated)
	totalRecordsAspOASI = CLng(totalAspOasi)+CLng(totalAspOasiDeActivated)
	totalRecordsASI360 = CLng(totalAsi360)+CLng(totalAsiDeActivated360)
	totalRecordsAspASI360 = CLng(totalAspAsi360)+CLng(totalAspAsiDeActivated360)
	totalRecordsTotal = CLng(totalTotal)+CLng(totalDeActivated)

%>
  <tr bgColor="#eeeeee">
	<td height="20">&nbsp;</td>
	<td>Total ASI & OASI Inventory Records</td>
	<td align="right"><%=addComma(totalRecordsASI)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalRecordsOASI)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalRecordsAspASI)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalRecordsAspOASI)%>&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalRecordsASI360)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalRecordsAspASI360)%>&nbsp;&nbsp;</td>
	<td align="right">&nbsp;<b><%=addComma(totalRecordsASI+totalRecordsOASI+totalRecordsAspASI+totalRecordsAspOASI+totalRecordsASI360+totalRecordsAspASI360)%></b>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="20"></td>
  </tr>
<%	=replace(htmlColumns,"<!--XXtitleXX-->","ASSET Database Summary")%>
  <tr bgColor="#ffffff">
	<td height="20">&nbsp;</td>
	<td>Active ASSET Inventory Records</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalAsset)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalTaskAsset)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalPosAsset)%>&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;<%=addComma(CLng(totalAsset)+CLng(totalTaskAsset)+CLng(totalPosAsset))%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
  <tr bgColor="#ffffff">
	<td height="20">&nbsp;</td>
	<td>De-Activated Records&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalAssetDeActivated)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalTaskAssetDeActivated)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalPosAssetDeActivated)%>&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;<%=addComma(CLng(totalAssetDeActivated)+CLng(totalTaskAssetDeActivated)+CLng(totalPosAssetDeActivated))%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
<%
	totalRecordsAsset = CLng(totalAsset)+CLng(totalAssetDeActivated)
	totalRecordsTaskAsset = CLng(totalTaskAsset)+CLng(totalTaskAssetDeActivated)
	totalRecordsPosAsset = CLng(totalPosAsset)+CLng(totalPosAssetDeActivated)
%>
  <tr bgColor="#eeeeee">
	<td height="20">&nbsp;</td>
	<td>Total ASSET Inventory Records</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalRecordsAsset)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalRecordsTaskAsset)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalRecordsPosAsset)%>&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;<b><%=addComma(CLng(totalRecordsAsset)+CLng(totalRecordsTaskAsset)+CLng(totalRecordsPosAsset))%></b>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="20"></td>
  </tr>
<%	=replace(htmlColumns,"<!--XXtitleXX-->","Composites Database Summary")%>
  <tr bgColor="#ffffff">
	<td height="20">&nbsp;</td>
	<td>Active Database Composites&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;<%=addComma(totalDBcom)%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
  <tr>
	<td height="20">&nbsp;</td>
	<td>De-activated Database Composites&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;<%=addComma(totalDBcomDeactivated)%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
  <tr bgColor="#eeeeee">
	<td height="20">&nbsp;</td>
	<td>Total Database Composites&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<!--<td align="right"><b>&nbsp;<%=addComma(CLng(totalGroupCom)+CLng(totalDBcom)+CLng(totalDBcomDeactivated))%></b>&nbsp;</td>-->
	<td align="right"><b>&nbsp;<%=addComma(CLng(totalDBcom)+CLng(totalDBcomDeactivated))%></b>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="20"></td>
  </tr>
<%	=replace(htmlColumns,"<!--XXtitleXX-->","Inventories Status")%>
  <tr bgColor="#eeeeee">
	<td height="20">&nbsp;</td>
	<td>Total Inventory records&nbsp;</td>
	<td align="right"><%=addComma(totalAllAsi)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalAllOasi)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalAllAspAsi)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalAllAspOasi)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalAllAsset)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalAllTaskAsset)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalAllPosAsset)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalAllAsi360)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalAllAspAsi360)%>&nbsp;&nbsp;</td>
	<td align="right">&nbsp;<%=addComma(totalAllTotal)%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
  <tr>
	<td height="20"></td>
	<td>Group 1 to 8999&nbsp;</td>
	<td align="right"><%=addComma(asiUser)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(oasiUser)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(aspAsiUser)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(aspOasiUser)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(assetUser)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(assetTaskUser)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(assetPosUser)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(asiUser360)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(aspAsiUser360)%>&nbsp;&nbsp;</td>
	<td align="right">&nbsp;<%=addComma(totalUser)%>&nbsp;</td>
	<td></td>
  </tr>
  <tr>
	<td height="20"></td>
	<td>Group 9000 to 9998 (Admin series)&nbsp;</td>
	<td align="right"><%=addComma(asi9000)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(oasi9000)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(aspAsi9000)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(aspOasi9000)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(asset9000)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(assetTask9000)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(assetPos9000)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(asi9000_360)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(aspAsi9000_360)%>&nbsp;&nbsp;</td>
	<td align="right">&nbsp;<%=addComma(total9000)%>&nbsp;</td>
	<td></td>
  </tr>
  <tr>
	<td height="20"></td>
	<td>Group 9999 (Web visitors)&nbsp;</td>
	<td align="right"><%=addComma(asi9999)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(oasi9999)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(aspAsi9999)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(aspOasi9999)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(asset9999)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(assetTask9999)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(assetPos9999)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(asi9999_360)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(aspAsi9999_360)%>&nbsp;&nbsp;</td>
	<td align="right">&nbsp;<%=addComma(total9999)%>&nbsp;</td>
	<td></td>
  </tr>
  <tr>
	<td height="20"></td>
	<td>De-activated records&nbsp;</td>
	<td align="right"><%=addComma(totalAsiDeActivated)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalOasiDeActivated)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalAspAsiDeActivated)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalAspOasiDeActivated)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalAssetDeActivated)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalTaskAssetDeActivated)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalPosAssetDeActivated)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalAsiDeActivated360)%>&nbsp;&nbsp;</td>
	<td align="right"><%=addComma(totalAspAsiDeActivated360)%>&nbsp;&nbsp;</td>
	<td align="right">&nbsp;<%=addComma(totalTotalDeActivated)%>&nbsp;</td>
	<td></td>
  </tr>
<%
	totalAsiCheck = CLng(asiUser)+CLng(asi9000)+CLng(asi9999)+CLng(totalAsiDeActivated)
	totalOasiCheck = CLng(oasiUser)+CLng(oasi9000)+CLng(oasi9999)+CLng(totalOasiDeActivated)
	totalAspAsiCheck = CLng(aspAsiUser)+CLng(aspAsi9000)+CLng(aspAsi9999)+CLng(totalAspAsiDeActivated)
	totalAspOasiCheck = CLng(aspOasiUser)+ CLng(aspOasi9000)+ CLng(aspOasi9999)+CLng(totalAspOasiDeActivated)
	totalAssetCheck = CLng(assetUser)+CLng(asset9000)+CLng(asset9999)+CLng(totalAssetDeActivated)
	totalTaskAssetCheck = CLng(assetTaskUser)+CLng(assetTask9000)+CLng(assetTask9999)+CLng(totalTaskAssetDeActivated)
	totalPosAssetCheck = CLng(assetPosUser)+CLng(assetPos9000)+CLng(assetPos9999)+CLng(totalPosAssetDeActivated)
	totalAsiCheck360 = CLng(asiUser360)+CLng(asi9000_360)+CLng(asi9999_360)+CLng(totalAsiDeActivated360)
	totalAspAsiCheck360 = CLng(aspAsiUser360)+CLng(aspAsi9000_360)+CLng(aspAsi9999_360)+CLng(totalAspAsiDeActivated360)
	totalTotalCheck = CLng(totalUser)+CLng(total9000)+CLng(total9999)+CLng(totalTotalDeActivated)

	check1 = false
	check2 = false
	check3 = false
	check4 = false
	check5 = false
	check6 = false
	check7 = false
	check8 = false
	check9 = false
	check10 = false
	if CLng(totalAllAsi) = CLng(totalAsiCheck) then check1 = true
	if CLng(totalAllOasi) = CLng(totalOasiCheck) then check2 = true
	if CLng(totalAllAspAsi) = CLng(totalAspAsiCheck) then check3 = true
	if CLng(totalAllAspOasi) = CLng(totalAspOasiCheck) then check4 = true
	if CLng(totalAllAsset) = CLng(totalAssetCheck) then check5 = true
	if CLng(totalAllTaskAsset) = CLng(totalTaskAssetCheck) then check6 = true
	if CLng(totalAllPosAsset) = CLng(totalPosAssetCheck) then check7 = true
	if CLng(totalAllAsi360) = CLng(totalAsiCheck360) then check8 = true
	if CLng(totalAllAspAsi360) = CLng(totalAspAsiCheck360) then check9 = true
	if CLng(totalAllTotal) = CLng(totalTotalCheck) then check10 = true
	check1Status = iconCheck
	if not check1 or not check2 or not check3 or not check4 or not check5 or not check6 or not check7 or not check8 or not check9 then check1Status = iconEx
%>
  <tr bgColor="#eeeeee">
	<td height="20">&nbsp;</td>
	<td>Double Check Total Inventory Records&nbsp;</td>
	<td align="right"><%=showCheck(totalAsiCheck,check1)%>&nbsp;&nbsp;</td>
	<td align="right"><%=showCheck(totalOasiCheck,check2)%>&nbsp;&nbsp;</td>
	<td align="right"><%=showCheck(totalAspAsiCheck,check3)%>&nbsp;&nbsp;</td>
	<td align="right"><%=showCheck(totalAspOasiCheck,check4)%>&nbsp;&nbsp;</td>
	<td align="right"><%=showCheck(totalAssetCheck,check5)%>&nbsp;&nbsp;</td>
	<td align="right"><%=showCheck(totalTaskAssetCheck,check6)%>&nbsp;&nbsp;</td>
	<td align="right"><%=showCheck(totalPosAssetCheck,check7)%>&nbsp;&nbsp;</td>
	<td align="right"><%=showCheck(totalAsiCheck360,check8)%>&nbsp;&nbsp;</td>
	<td align="right"><%=showCheck(totalAspAsiCheck360,check9)%>&nbsp;&nbsp;</td>
	<td align="right">&nbsp;<%=showCheck(totalTotalCheck,check10)%>&nbsp;</td>
	<td><%=check1Status%></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="20"></td>
  </tr>
<%	=replace(htmlColumns,"<!--XXtitleXX-->","Database Composites Status")%>
  <tr bgColor="#eeeeee">
	<td height="20">&nbsp;</td>
	<td>Total Database Composites&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;<%=addComma(totalDBcom)%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
  <tr>
	<td height="20">&nbsp;</td>
	<td>De-activated Database Composites&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;<%=addComma(totalDBcomDeactivated)%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
<%
	checkComBoth2 = false
	if CLng(totalDBcom)+CLng(totalDBcomDeactivated) = CLng(compositeTableCount) then checkComBoth2 = true
	checkComBothStatus = iconCheck
	if not checkComBoth2 then checkComBothStatus = iconEx
%>
  <tr bgColor="#eeeeee">
	<td height="20">&nbsp;</td>
	<td>Double Check Total DB Composites&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;&nbsp;</td>
	<td align="right">&nbsp;<%=showCheck(CLng(totalDBcom)+CLng(totalDBcomDeactivated),checkComBoth2)%>&nbsp;</td>
	<td><%=checkComBothStatus%></td>
  </tr>  
<%

	checkContact = false
'	if totalRecordsTotal-totalRecordsAsset = contactTableCount then checkContact = true
	if CLng(totalRecordsTotal) = CLng(contactTableCount) then checkContact = true
	checkContactStatus = iconCheck
	if not checkContact then checkContactStatus = iconEx
	
	checkUserInfo = false
'	if totalRecordsTotal-totalRecordsAsset = userInfoTableCount then checkUserInfo = true
	if CLng(totalRecordsTotal) = CLng(userInfoTableCount) then checkUserInfo = true
	checkUserInfoStatus = iconCheck
	if not checkUserInfo then checkUserInfoStatus = iconEx
	
	checkDemogInfo = false
'	if demogTableCount + totalRecordsAsset = totalRecordsTotal then checkDemogInfo = true
	if CLng(demogTableCount) = CLng(totalRecordsTotal) then checkDemogInfo = true
	checkDemogStatus = iconCheck
	if not checkDemogInfo then checkDemogStatus = iconEx
	
	checkInvValuesInfo = false
'	if invValuesTableCount + totalRecordsAsset = totalRecordsTotal then checkInvValuesInfo = true
	if CLng(invValuesTableCount) = CLng(totalRecordsTotal) then checkInvValuesInfo = true
	checkInvValuesStatus = iconCheck
	if not checkInvValuesInfo then checkInvValuesStatus = iconEx
	
%>
  
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="20"></td>
  </tr>
  <tr><!--Database Tables Status-->
	<td height="18" colspan="<%=colSpan%>"><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<b>Instruments Database Tables Status</b>&nbsp;</td>
  </tr>
  <tr bgColor="#ffffff">
	<td height="20">&nbsp;</td>
	<td colspan="10">Contact table record count&nbsp;&nbsp;&nbsp;<font class="fontSmall">(Total Inventory records minus the ASSET record total)</font></td>
	<td align="right"><%=showCheck(contactTableCount,checkContact)%>&nbsp;</td>
	<td><%=checkContactStatus%></td>
  </tr>
<%
	Response.Write(addNote(checkContact,"The Contact table record count (" & contactTableCount & ") should match the Total Inventory Records minus the ASSET records (" & totalRecordsTotal & ")",colSpan))
%>
  <tr bgColor="#ffffff">
	<td height="20">&nbsp;</td>
	<td colspan="10">UserInfo table record count&nbsp;&nbsp;&nbsp;<font class="fontSmall">(Total Inventory records minus the ASSET record total)</font></td>
	<td align="right"><%=showCheck(userInfoTableCount,checkUserInfo)%>&nbsp;</td>
	<td><%=checkUserInfoStatus%></td>
  </tr>
<%
	Response.Write(addNote(checkUserInfo,"The UserInfo table record count (" & userInfoTableCount & ") should match the Total Inventory Records minus the ASSET records (" & totalRecordsTotal & ")",colSpan))

	if not checkUserInfo then
		Response.Write("<tr><td></td>" & chr (10))
		Response.Write("<td colspan='" & colSpan-1 & "' class='fontSmall'>")

		if CLng(contactTableCount) <> CLng(userInfoTableCount) then ' more contact table records
			
			SQL = "SELECT ID FROM ( SELECT contact.ID FROM instruments.contact UNION ALL SELECT userInfo.ID FROM instruments.userInfo ) as temp GROUP BY ID HAVING COUNT(*) = 1 ORDER BY ID"
			if CLng(contactTableCount) < CLng(userInfoTableCount) then SQL = "SELECT ID FROM ( SELECT userInfo.ID FROM instruments.userInfo UNION ALL SELECT contact.ID FROM instruments.contact ) as temp GROUP BY ID HAVING COUNT(*) = 1 ORDER BY ID"

			missingRecordsCount = 0	
		'	Create an array from the missing records	
			Set cnDB = Server.CreateObject("ADODB.Connection")
			cnDB.Open instConn
			Set rstGetRows = cnDB.Execute(SQL)
			if not rstGetRows.bof and not rstGetRows.eof then
				missingRecords = rstGetRows.GetRows() ' make array (2,x) 0=ID
				rstGetRows.Close
				else
					dim missingRecords(1,1)
			end if
			Set rstGetRows = Nothing
			cnDB.Close
			Set cnDB = Nothing
			
			missingRecordsCount = UBound(missingRecords, 2) + 1 ' add 1 to compensate for starting at 0
			if missingRecordsCount > 0 then
				Response.Write("&nbsp;&nbsp;The following " & missingRecordsCount & " records are missing data in the userInfo table:" & chr(10))
				for c = 0 to missingRecordsCount-1
					ID = missingRecords(0,c)
					Response.Write("<br>&nbsp;&nbsp;<a href='inventory_edit.asp?ID=" & ID & "' class='linkSmall'>ID# " & ID & "</a>")
					
					if task = "removeMissing" then
						Response.Write(" - Deleted")
						rsDB.Open "DELETE FROM contact WHERE ID=" & ID, instConn,1,3
						rsDB.Open "DELETE FROM userInfo WHERE ID=" & ID, instConn,1,3
						rsDB.Open "DELETE FROM demog WHERE ID=" & ID, instConn,1,3
						rsDB.Open "DELETE FROM inventory_values WHERE ID=" & ID, instConn,1,3
						rsDB.Open "DELETE FROM factorA WHERE ID=" & ID, instConn,1,3
						rsDB.Open "DELETE FROM stanDev WHERE ID=" & ID, instConn,1,3
					end if
				next
			end if
			
			if task = "removeMissing" then
				Response.Write("<br>&nbsp;&nbsp;<a href='reports_db_instruments.asp' class='linkSmall'>Refresh this screen</a>" & chr(10))
				else
					Response.Write("<form method='post' action='reports_db_instruments.asp' name='missingForm'>" & chr(10))
					Response.Write("<input type='hidden' name='task' value='removeMissing'>" & chr(10))
					Response.Write("<br>&nbsp;&nbsp;<a href='javascript:document.missingForm.submit();' class='linkSmall'>Permanantly delete these incomplete records</a>" & chr(10))
					Response.Write("</form>" & chr(10))
			end if
		end if
		Response.Write("</font></td></tr>" & chr (10))
	end if
%>
  <tr bgColor="#ffffff">
	<td height="20">&nbsp;</td>
	<td colspan="10">Demog table record count&nbsp;&nbsp;&nbsp;<font class="fontSmall">(Total Inventory records minus the ASSET record total)</font></td>
	<td align="right"><%=showCheck(demogTableCount,checkDemogInfo)%>&nbsp;</td>
	<td><%=checkDemogStatus%></td>
  </tr>
<%
	Response.Write(addNote(checkDemogInfo,"The demog table record count (" & demogTableCount & ") should match the Total Inventory Records minus the ASSET records (" & totalRecordsTotal & ")",colSpan))
%>
  <tr bgColor="#ffffff">
	<td height="20">&nbsp;</td>
	<td colspan="10">Inventory_values table record count&nbsp;&nbsp;&nbsp;<font class="fontSmall">(Total Inventory records minus the ASSET record total)</font></td>
	<td align="right"><%=showCheck(invValuesTableCount,checkInvValuesInfo)%>&nbsp;</td>
	<td><%=checkInvValuesStatus%></td>
  </tr>
<%
	Response.Write(addNote(checkInvValuesInfo,"The inventory_values table record count (" & invValuesTableCount & ") should match the Total Inventory Records minus the ASSET records (" & totalRecordsTotal & ")",colSpan))
%><!--
  <tr bgColor="#ffffff">
	<td height="20">&nbsp;</td>
	<td>StanDev table record count&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td height="20">&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right"><%=showCheck(stanDevTableCount,checkStanDevInfo)%>&nbsp;</td>
	<td><%=checkStanDevStatus%></td>
  </tr>-->
<%
'	Response.Write(addNote(checkStanDevInfo,"The StanDev table record count should match the Total Group Composites total",colSpan))

	if not checkStanDevInfo then
		Response.Write("<tr><td></td>" & chr (10))
		Response.Write("<td colspan='" & colSpan-1 & "' class='fontSmall'>")

		if task="noway" then ' totalGroupCom <> stanDevTableCount then ' more composites than stanDev table records
		'	SQL = "SELECT ID FROM ( SELECT contact.ID FROM contact UNION ALL SELECT userInfo.ID FROM userInfo ) GROUP BY ID HAVING COUNT(*) = 1 ORDER BY ID"
			compTableSQL = "SELECT contact.ID FROM contact WHERE lblVersion='13F' OR lblVersion='13FO' OR lblVersion='13M' OR lblVersion='13MO' OR lblVersion='13G' OR lblVersion='13GO'"
			SQL = "SELECT ID FROM ( SELECT contact.ID FROM (" & compTableSQL & ") UNION ALL SELECT stanDev.ID FROM stanDev ) GROUP BY ID HAVING COUNT(*) = 1 ORDER BY ID"
			if totalGroupCom < stanDevTableCount then 
			'	compTableSQL = "SELECT contact.ID FROM contact WHERE lblVersion='13F' OR lblVersion='13FO' OR lblVersion='13M' OR lblVersion='13MO' OR lblVersion='13G' OR lblVersion='13GO'"
			'	SQL = "SELECT ID FROM ( SELECT stanDev.ID FROM stanDev UNION ALL SELECT contact.ID FROM (" & compTableSQL & ") ) GROUP BY ID HAVING COUNT(*) = 1 ORDER BY ID"
				SQL = "SELECT ID FROM ( SELECT stanDev.ID FROM stanDev UNION ALL SELECT contact.ID FROM (" & compTableSQL & ") ) GROUP BY ID HAVING COUNT(*) = 1 ORDER BY ID"
			
			end if
			
			missingRecords2Count = 0	
		'	Create an array from the missing records	
			Set cnDB = Server.CreateObject("ADODB.Connection")
			cnDB.Open instConn
			Set rstGetRows = cnDB.Execute(SQL)
			if not rstGetRows.bof and not rstGetRows.eof then
				missingRecords2 = rstGetRows.GetRows() ' make array (2,x) 0=ID
				rstGetRows.Close
				else
					dim missingRecords2(2,1)
			end if
			Set rstGetRows = Nothing
			cnDB.Close
			Set cnDB = Nothing
			
			missingRecords2Count = UBound(missingRecords2, 2) + 1 ' add 1 to compensate for starting at 0
	'		Response.Write("<br>missingRecords2Count=" & missingRecords2Count)
	'		Response.Flush
			
			if missingRecords2Count > 0 then
				Response.Write("&nbsp;&nbsp;It is most likely that a stanDev record was never created when a group composite was created for a group. The standard deviation calculation routine was disabled from 3/3/2006 to 9/20/2006 due to a bug. Re-create the group composites to calculate the Standard deviation now." & chr(10))
				Response.Write("<br>&nbsp;&nbsp;The following " & missingRecords2Count & " records are missing data in the stanDev table:" & chr(10))
				for c = 0 to missingRecords2Count-1
					ID = missingRecords2(0,c)
					Response.Write("<br>&nbsp;&nbsp;<a href='inventory_display.asp?ID=" & ID & "' class='linkSmall'>ID# " & ID & "</a>")
					if ID <> "" then
						rsDB.Open "SELECT contact.firstName, contact.lastName, contact.lblVersion, contact.groupCode FROM contact WHERE ID=" & ID, instConn,1,1
						if not rsDB.BOF and not rsDB.EOF then ' record found
							Response.Write(" | <a href='groups_display.asp?groupCode=" & rsDB("groupCode") & "' class='linkSmall'>Group " & rsDB("groupCode"))
							Response.Write(" " & rsDB("lblVersion"))
							Response.Write(" " & rsDB("firstName") & " " & rsDB("lastName") & "</a>")
						end if
						rsDB.close
					
						if task = "removeComposite" then
							Response.Write(" - Deleted")
							rsDB.Open "DELETE FROM contact WHERE ID=" & ID, instConn,1,3
							rsDB.Open "DELETE FROM userInfo WHERE ID=" & ID, instConn,1,3
							rsDB.Open "DELETE FROM demog WHERE ID=" & ID, instConn,1,3
							rsDB.Open "DELETE FROM inventory_values WHERE ID=" & ID, instConn,1,3
							rsDB.Open "DELETE FROM factorA WHERE ID=" & ID, instConn,1,3
							rsDB.Open "DELETE FROM stanDev WHERE ID=" & ID, instConn,1,3
						end if
					end if ' ID <> ""
				next
			end if
	
			if task = "removeComposite" then
				Response.Write("<br>&nbsp;&nbsp;<a href='reports_db_instruments.asp' class='linkSmall'>Refresh this screen</a>" & chr(10))
				else
					Response.Write("<form method='post' action='reports_db_instruments.asp' name='missingForm2'>" & chr(10))
					Response.Write("<input type='hidden' name='task' value='removeComposite'>" & chr(10))
					Response.Write("<br>&nbsp;&nbsp;<a href='javascript:document.missingForm2.submit();' class='linkSmall'>Permanantly delete these stand alone composite records</a>" & chr(10))
					Response.Write("</form>" & chr(10))
			end if
		end if
		Response.Write("</font></td></tr>" & chr (10))
	end if
%>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="20"></td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>

<%
	function addNote(subTrueFalse,subText,subColSpan)
		addNote = ""
		if not subTrueFalse then ' add highlited text
			addNote = "<tr><td></td>" & chr (10)
			addNote = addNote & "<td colspan='" & subColSpan-1 & "' class='fontSmall'><font color='#990000'>&nbsp;&nbsp;("
			addNote = addNote & subText
			addNote = addNote & ")</font></td></tr>" & chr(10)
		end if
	end function

	function addComma(subValue)
		if isNumeric(subValue) then
			if subValue = "" then subValue = 0
			addComma = formatNumber(subValue,0,-1,-1)
			else
				addComma = "N/A"
		end if
	end function
	
	function showCheck(subValue,subOK)
		if isNumeric(subValue) then
			showCheck = formatNumber(subValue,0,0,-1)
			if subValue = 0 then showCheck = 0
			else
				showCheck = "N/A"
		end if
		if subOK then ' green
			showCheck = "<font color='#009900'>" & showCheck & "</font>"
			else ' red - not validated
				showCheck = "<font color='#990000'>" & showCheck & "</font>"
		end if
	end function
	
	set rsDB = nothing
%>
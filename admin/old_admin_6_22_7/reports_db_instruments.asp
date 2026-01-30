<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
	
'	function in this page:
'	addNote()
'	addComma()
'	showCheck()
%>

<!--#include virtual='/ssi/dbconn.asp'-->
	
<%
'	+++++	Define page vars
	frameName = "reports"
	tableWidth = 600
	colSpan = 7

	pageTitle = "Inventory Status:"
	basePageTitle = "<a href='reports.asp' class='linkHeading'>Reports:</a>&nbsp;"

	task = Request.Form("task")
	
	Set rsDB = server.CreateObject("ADODB.Recordset")

'	Group 1 to 9999 inventories (Active)
	rsDB.Open "SELECT COUNT(ID) AS totalAsi FROM contact WHERE (lblVersion='13R') AND groupCode > 0 AND activeRecord=true;", instConn,1,1
	totalAsi = rsDB("totalAsi")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalOasi FROM contact WHERE (lblVersion='13O') AND groupCode > 0 AND activeRecord=true;", instConn,1,1
	totalOasi = rsDB("totalOasi")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalAsset FROM contact WHERE groupCode > 0 AND activeRecord=true;", assetConn,1,1
	totalAsset = rsDB("totalAsset")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalTotal FROM contact WHERE (lblVersion='13R' OR lblVersion='13O') AND groupCode > 0 AND activeRecord=true;", instConn,1,1
	totalTotal = rsDB("totalTotal") + totalAsset
	rsDB.Close
	
'	Group 1 to 8999 inventories (Do for double check)
	rsDB.Open "SELECT COUNT(ID) AS asiUser FROM contact WHERE lblVersion='13R' AND ( groupCode > 0 AND groupCode < 9000) AND activeRecord=true;", instConn,1,1
	asiUser = rsDB("asiUser")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS oasiUser FROM contact WHERE lblVersion='13O' AND ( groupCode > 0 AND groupCode < 9000) AND activeRecord=true;", instConn,1,1
	oasiUser = rsDB("oasiUser")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS assetUser FROM contact WHERE ( groupCode > 0 AND groupCode < 9000) AND activeRecord=true;", assetConn,1,1
	assetUser = rsDB("assetUser")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalUser FROM contact WHERE (lblVersion='13R' OR lblVersion='13O') AND ( groupCode > 0 AND groupCode < 9000) AND activeRecord=true;", instConn,1,1
	totalUser = rsDB("totalUser") + assetUser
	rsDB.Close
	
'	Group 9000 to 9998 inventories - Administrative series
	rsDB.Open "SELECT COUNT(ID) AS asi9000 FROM contact WHERE lblVersion='13R' AND ( groupCode >= 9000 AND groupCode < 9999) AND activeRecord=true;", instConn,1,1
	asi9000 = rsDB("asi9000")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS oasi9000 FROM contact WHERE lblVersion='13O' AND ( groupCode >= 9000 AND groupCode < 9999) AND activeRecord=true;", instConn,1,1
	oasi9000 = rsDB("oasi9000")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS asset9000 FROM contact WHERE ( groupCode >= 9000 AND groupCode < 9999) AND activeRecord=true;", assetConn,1,1
	asset9000 = rsDB("asset9000")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS total9000 FROM contact WHERE (lblVersion='13R' OR lblVersion='13O') AND ( groupCode >= 9000 AND groupCode < 9999) AND activeRecord=true;", instConn,1,1
	total9000 = rsDB("total9000") + asset9000
	rsDB.Close
		
'	Group 9999 inventories
	rsDB.Open "SELECT COUNT(ID) AS asi9999 FROM contact WHERE lblVersion='13R' AND groupCode = 9999 AND activeRecord=true;", instConn,1,1
	asi9999 = rsDB("asi9999")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS oasi9999 FROM contact WHERE lblVersion='13O' AND groupCode = 9999 AND activeRecord=true;", instConn,1,1
	oasi9999 = rsDB("oasi9999")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS asset9999 FROM contact WHERE groupCode = 9999 AND activeRecord=true;", assetConn,1,1
	asset9999 = rsDB("asset9999")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS total9999 FROM contact WHERE (lblVersion='13R' OR lblVersion='13O') AND groupCode = 9999 AND activeRecord=true;", instConn,1,1
	total9999 = rsDB("total9999") + asset9999
	rsDB.Close

'	Group 1 to 9999 Composites (Details)
	rsDB.Open "SELECT COUNT(compositeID) AS totalG FROM composites WHERE lblVersion='13G' AND activeRecord=true;", comConn,1,1
	totalG = rsDB("totalG")
	rsDB.Close
	rsDB.Open "SELECT COUNT(compositeID) AS totalGO FROM composites WHERE lblVersion='13GO' AND activeRecord=true;", comConn,1,1
	totalGO = rsDB("totalGO")
	rsDB.Close
	totalGTotal = totalG + totalGO
	
	rsDB.Open "SELECT COUNT(compositeID) AS totalF FROM composites WHERE lblVersion='13F' AND activeRecord=true;", comConn,1,1
	totalF = rsDB("totalF")
	rsDB.Close
	rsDB.Open "SELECT COUNT(compositeID) AS totalFO FROM composites WHERE lblVersion='13FO' AND activeRecord=true;", comConn,1,1
	totalFO = rsDB("totalFO")
	rsDB.Close
	totalFTotal = totalF + totalFO
	
	rsDB.Open "SELECT COUNT(compositeID) AS totalM FROM composites WHERE lblVersion='13M' AND activeRecord=true;", comConn,1,1
	totalM = rsDB("totalM")
	rsDB.Close
	rsDB.Open "SELECT COUNT(compositeID) AS totalMO FROM composites WHERE lblVersion='13MO' AND activeRecord=true;", comConn,1,1
	totalMO = rsDB("totalMO")
	rsDB.Close
	totalMTotal = totalM + totalMO
	
	rsDB.Open "SELECT COUNT(compositeID) AS totalDB FROM composites WHERE lblVersion='13C' AND activeRecord=true;", comConn,1,1
	totalDB = rsDB("totalDB")
	rsDB.Close
	
	totalComAsi = totalG + totalF + totalM
	totalComOasi = totalGO + totalFO + totalMO
	totalComAsset = 0
	totalGroupCom = totalComAsi + totalComOasi + totalComAsset
	
	
'	De-Activated Group 1 to 9999 Composites  - Should always be zero
	rsDB.Open "SELECT COUNT(compositeID) AS totalComDeactivated FROM composites WHERE (lblVersion='13F' OR lblVersion='13FO' OR lblVersion='13M' OR lblVersion='13MO' OR lblVersion='13G' OR lblVersion='13GO' OR lblVersion='13C') AND activeRecord=false;", comConn,1,1
	totalComDeactivated = rsDB("totalComDeactivated")
	rsDB.Close

'	active and inactive group 0 records
	rsDB.Open "SELECT COUNT(ID) AS totalAsiZero FROM contact WHERE lblVersion='13R' AND groupCode = 0;", instConn,1,1
	totalAsiZero = rsDB("totalAsiZero")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalOasiZero FROM contact WHERE lblVersion='13O' AND groupCode = 0;", instConn,1,1
	totalOasiZero = rsDB("totalOasiZero")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalTotalZero FROM contact WHERE (lblVersion='13R' OR lblVersion='13O') AND groupCode = 0;", instConn,1,1
	totalTotalZero = rsDB("totalTotalZero")
	rsDB.Close
		
'	DeActivated Group 1 to 9999 records
	rsDB.Open "SELECT COUNT(ID) AS totalAsiDeActivated FROM contact WHERE lblVersion='13R' AND groupCode > 0 AND activeRecord=false;", instConn,1,1
	totalAsiDeActivated = rsDB("totalAsiDeActivated")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalOasiDeActivated FROM contact WHERE lblVersion='13O' AND groupCode > 0 AND activeRecord=false;", instConn,1,1
	totalOasiDeActivated = rsDB("totalOasiDeActivated")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalAssetDeActivated FROM contact WHERE activeRecord=false;", assetConn,1,1
	totalAssetDeActivated = rsDB("totalAssetDeActivated")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalTotalDeActivated FROM contact WHERE (lblVersion='13R' OR lblVersion='13O') AND groupCode > 0 AND activeRecord=false;", instConn,1,1
	totalTotalDeActivated = rsDB("totalTotalDeActivated") + totalAssetDeActivated
	rsDB.Close
	
'	All Group 1 to 9999 records
	rsDB.Open "SELECT COUNT(ID) AS totalAllAsi FROM contact WHERE groupCode > 0 AND (lblVersion='13R' OR lblVersion='13G' OR lblVersion='13F' OR lblVersion='13M');", instConn,1,1
	totalAllAsi = rsDB("totalAllAsi")
	rsDB.Close
	
	rsDB.Open "SELECT COUNT(ID) AS totalAllOasi FROM contact WHERE groupCode > 0 AND (lblVersion='13O' OR lblVersion='13GO' OR lblVersion='13FO' OR lblVersion='13MO');", instConn,1,1
	totalAllOasi = rsDB("totalAllOasi")
	rsDB.Close
	
	rsDB.Open "SELECT COUNT(ID) AS totalAllAsset FROM contact WHERE groupCode > 0;", assetConn,1,1
	totalAllAsset = rsDB("totalAllAsset")
	rsDB.Close
	
	totalAllTotal = totalAllAsi + totalAllOasi + totalAllAsset
	
'	Records in ASSET.mdb
	rsDB.Open "SELECT COUNT(ID) AS assetTableCount FROM contact WHERE ID > 0;", assetConn,1,1
	assetTableCount = rsDB("assetTableCount")
	rsDB.Close
	
'	Records in Composites.mdb
	rsDB.Open "SELECT COUNT(compositeID) AS compositeTableCount FROM composites WHERE compositeID > 0;", comConn,1,1
	compositeTableCount = rsDB("compositeTableCount")
	rsDB.Close
	
'	Records in the contact table
	rsDB.Open "SELECT COUNT(ID) AS contactTableCount FROM contact WHERE ID > 0;", instConn,1,1
	contactTableCount = rsDB("contactTableCount")
	rsDB.Close
	
'	Records in userInfo table
	rsDB.Open "SELECT COUNT(ID) AS userInfoTableCount FROM userInfo WHERE ID > 0;", instConn,1,1
	userInfoTableCount = rsDB("userInfoTableCount")
	rsDB.Close
	
'	Records in demog table
	rsDB.Open "SELECT COUNT(ID) AS demogTableCount FROM demog WHERE ID > 0;", instConn,1,1
	demogTableCount = rsDB("demogTableCount")
	rsDB.Close
	
'	Records in inventory_values table
	rsDB.Open "SELECT COUNT(ID) AS invValuesTableCount FROM inventory_values WHERE ID > 0;", instConn,1,1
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
	htmlSpacers = htmlSpacers & "  <td width='" & tableWidth-335 & "'><img src='" & getServerImageUrl() & "images/spacer.gif' width='" & tableWidth-335 & "' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='75'><img src='" & getServerImageUrl() & "images/spacer.gif' width='75' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='75'><img src='" & getServerImageUrl() & "images/spacer.gif' width='75' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='75'><img src='" & getServerImageUrl() & "images/spacer.gif' width='75' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='75'><img src='" & getServerImageUrl() & "images/spacer.gif' width='75' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "  <td width='20'><img src='" & getServerImageUrl() & "images/spacer.gif' width='20' height='1'></td>" & chr(10)
	htmlSpacers = htmlSpacers & "</tr>" & chr(10)
	
	htmlColumns = htmlColumns & "<tr>" & chr(10)
	htmlColumns = htmlColumns & "  <td height='18' colspan='" & colSpan-5 & "'><img src='" & getServerImageUrl() & "images/nav_dot.gif' width='10' height='18'>&nbsp;<b><!--XXtitleXX--></b>&nbsp;</td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings' align='right'>ASI<img src='" & getServerImageUrl() & "images/spacer.gif' width='10' height='10'></td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings' align='right'>OASI<img src='" & getServerImageUrl() & "images/spacer.gif' width='10' height='10'></td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings' align='right'>ASSET<img src='" & getServerImageUrl() & "images/spacer.gif' width='1' height='10'></td>" & chr(10)
	htmlColumns = htmlColumns & "  <td class='headings' align='right'>Total<img src='" & getServerImageUrl() & "images/spacer.gif' width='10' height='10'></td>" & chr(10)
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

<body background="../images/background.gif" bgproperties="fixed" leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align="center"><center>
<table class="tableStyle1a" width="<%=tableWidth%>" cellpadding="0" cellspacing="0">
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
<%	=replace(htmlColumns,"<!--XXtitleXX-->","Instruments Database Summary")%>
  <tr bgColor="#ffffff">
	<td height="20">&nbsp;</td>
	<td>Active ASI & OASI Inventory Records</td>
	<td align="right"><%=addComma(totalAsi)%>&nbsp;</td>
	<td align="right"><%=addComma(totalOasi)%>&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right"><%=addComma(totalTotal)%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
  <tr bgColor="#ffffff">
	<td height="20">&nbsp;</td>
	<td>De-Activated Records&nbsp;</td>
	<td align="right"><%=addComma(totalAsiDeActivated)%>&nbsp;</td>
	<td align="right"><%=addComma(totalOasiDeActivated)%>&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right"><%=addComma(totalTotalDeActivated)%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
<%
	totalRecordsASI = totalAsi+totalAsiDeActivated
	totalRecordsOASI = totalOasi+totalOasiDeActivated
	totalRecordsTotal = totalTotal+totalTotalDeActivated
%>
  <tr bgColor="#eeeeee">
	<td height="20">&nbsp;</td>
	<td>Total ASI & OASI Inventory Records</td>
	<td align="right"><%=addComma(totalRecordsASI)%>&nbsp;</td>
	<td align="right"><%=addComma(totalRecordsOASI)%>&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right"><b><%=addComma(totalRecordsASI+totalRecordsOASI)%></b>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="20"></td>
  </tr>
<%	=replace(htmlColumns,"<!--XXtitleXX-->","Asset Database Summary")%>
  <tr bgColor="#ffffff">
	<td height="20">&nbsp;</td>
	<td>Active ASSET Inventory Records</td>
	<td align="right">&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right"><%=addComma(totalAsset)%>&nbsp;</td>
	<td align="right"><%=addComma(totalAsset)%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
  <tr bgColor="#ffffff">
	<td height="20">&nbsp;</td>
	<td>De-Activated Records&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right"><%=addComma(totalAssetDeActivated)%>&nbsp;</td>
	<td align="right"><%=addComma(totalAssetDeActivated)%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
<%
	totalRecordsAsset = totalAsset+totalAssetDeActivated
%>
  <tr bgColor="#eeeeee">
	<td height="20">&nbsp;</td>
	<td>Total ASSET Inventory Records</td>
	<td align="right">&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right"><%=addComma(totalRecordsAsset)%>&nbsp;</td>
	<td align="right"><b><%=addComma(totalRecordsAsset)%></b>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="20"></td>
  </tr>
<%	=replace(htmlColumns,"<!--XXtitleXX-->","Inventories")%>
  <tr bgColor="#eeeeee">
	<td height="20">&nbsp;</td>
	<td>Total Inventory records&nbsp;</td>
	<td align="right"><%=addComma(totalAllAsi)%>&nbsp;</td>
	<td align="right"><%=addComma(totalAllOasi)%>&nbsp;</td>
	<td align="right"><%=addComma(totalAllAsset)%>&nbsp;</td>
	<td align="right"><%=addComma(totalAllTotal)%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
  <tr>
	<td height="20"></td>
	<td>Group 1 to 8999&nbsp;</td>
	<td align="right"><%=addComma(asiUser)%>&nbsp;</td>
	<td align="right"><%=addComma(oasiUser)%>&nbsp;</td>
	<td align="right"><%=addComma(assetUser)%>&nbsp;</td>
	<td align="right"><%=addComma(totalUser)%>&nbsp;</td>
	<td></td>
  </tr>
  <tr>
	<td height="20"></td>
	<td>Group 9000 to 9998 (Admin series)&nbsp;</td>
	<td align="right"><%=addComma(asi9000)%>&nbsp;</td>
	<td align="right"><%=addComma(oasi9000)%>&nbsp;</td>
	<td align="right"><%=addComma(asset9000)%>&nbsp;</td>
	<td align="right"><%=addComma(total9000)%>&nbsp;</td>
	<td></td>
  </tr>
  <tr>
	<td height="20"></td>
	<td>Group 9999 (Web visitors)&nbsp;</td>
	<td align="right"><%=addComma(asi9999)%>&nbsp;</td>
	<td align="right"><%=addComma(oasi9999)%>&nbsp;</td>
	<td align="right"><%=addComma(asset9999)%>&nbsp;</td>
	<td align="right"><%=addComma(total9999)%>&nbsp;</td>
	<td></td>
  </tr>
  <tr>
	<td height="20"></td>
	<td>De-activated records&nbsp;</td>
	<td align="right"><%=addComma(totalAsiDeActivated)%>&nbsp;</td>
	<td align="right"><%=addComma(totalOasiDeActivated)%>&nbsp;</td>
	<td align="right"><%=addComma(totalAssetDeActivated)%>&nbsp;</td>
	<td align="right"><%=addComma(totalTotalDeActivated)%>&nbsp;</td>
	<td></td>
  </tr>
<%
	totalAsiCheck = asiUser+asi9000+asi9999+totalAsiDeActivated
	totalOasiCheck = oasiUser+oasi9000+oasi9999+totalOasiDeActivated
	totalAssetCheck = assetUser+asset9000+asset9999+totalAssetDeActivated
	totalTotalCheck = totalUser+total9000+total9999+totalTotalDeActivated
	check1 = false
	check2 = false
	check3 = false
	check4 = false
	if totalAllAsi = totalAsiCheck then check1 = true
	if totalAllOasi = totalOasiCheck then check2 = true
	if totalAllAsset = totalAssetCheck then check3 = true
	if totalAllTotal = totalTotalCheck then check4 = true
	check1Status = iconCheck
	if not check1 or not check2 or not check3 or not check4 then check1Status = iconEx
%>
  <tr bgColor="#eeeeee">
	<td height="20">&nbsp;</td>
	<td>Double Check Total Inventory Records&nbsp;</td>
	<td align="right"><%=showCheck(totalAsiCheck,check1)%>&nbsp;</td>
	<td align="right"><%=showCheck(totalOasiCheck,check2)%>&nbsp;</td>
	<td align="right"><%=showCheck(totalAssetCheck,check3)%>&nbsp;</td>
	<td align="right"><%=showCheck(totalTotalCheck,check4)%>&nbsp;</td>
	<td><%=check1Status%></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="20"></td>
  </tr>
<%	=replace(htmlColumns,"<!--XXtitleXX-->","Composites Database Summary")%>
  <tr bgColor="#ffffff">
	<td height="20">&nbsp;</td>
	<td>Active Group Composites&nbsp;</td>
	<td align="right"><%=addComma(totalComASI)%>&nbsp;</td>
	<td align="right"><%=addComma(totalComOASI)%>&nbsp;</td>
	<td align="right"><%=addComma(totalComAsset)%>&nbsp;</td>
	<td align="right"><%=addComma(totalGroupCom)%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
  <tr bgColor="#ffffff">
	<td height="20">&nbsp;</td>
	<td>Active Database Composites&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right"><%=addComma(totalDB)%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
  <tr>
	<td height="20">&nbsp;</td>
	<td>De-activated Composites&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right"><%=addComma(totalComDeactivated)%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
  <tr bgColor="#eeeeee">
	<td height="20">&nbsp;</td>
	<td>Total Group Composites&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right"><b><%=addComma(totalGroupCom+totalDB+totalComDeactivated)%></b>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="20"></td>
  </tr>
<%	=replace(htmlColumns,"<!--XXtitleXX-->","Composites")%>
  <tr>
	<td height="20">&nbsp;</td>
	<td>Entire Group Composites&nbsp;</td>
	<td align="right"><%=addComma(totalG)%>&nbsp;</td>
	<td align="right"><%=addComma(totalGO)%>&nbsp;</td>
	<td align="right">-&nbsp;</td>
	<td align="right"><%=addComma(totalGTotal)%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
  <tr>
	<td height="20">&nbsp;</td>
	<td>Female Group Composites&nbsp;</td>
	<td align="right"><%=addComma(totalF)%>&nbsp;</td>
	<td align="right"><%=addComma(totalFO)%>&nbsp;</td>
	<td align="right">-&nbsp;</td>
	<td align="right"><%=addComma(totalFTotal)%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
  <tr>
	<td height="20">&nbsp;</td>
	<td>Male Group Composites&nbsp;</td>
	<td align="right"><%=addComma(totalM)%>&nbsp;</td>
	<td align="right"><%=addComma(totalMO)%>&nbsp;</td>
	<td align="right">-&nbsp;</td>
	<td align="right"><%=addComma(totalMTotal)%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
  <tr bgColor="#eeeeee">
	<td height="20">&nbsp;</td>
	<td>Total Group Composites&nbsp;</td>
	<td align="right"><%=addComma(totalComASI)%>&nbsp;</td>
	<td align="right"><%=addComma(totalComOASI)%>&nbsp;</td>
	<td align="right">-&nbsp;</td>
	<td align="right"><%=addComma(totalGroupCom)%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
  <tr>
	<td height="20">&nbsp;</td>
	<td>De-activated Composites&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right"><%=addComma(totalComDeactivated)%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
  <tr bgColor="#ffffff">
	<td height="20">&nbsp;</td>
	<td>Total Database Composites&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right"><%=addComma(totalDB)%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
<%
	checkComBoth2 = false
	if totalGroupCom+totalDB = compositeTableCount then checkComBoth2 = true
	checkComBothStatus = iconCheck
	if not checkComBoth2 then checkComBothStatus = iconEx
%>
  <tr bgColor="#eeeeee">
	<td height="20">&nbsp;</td>
	<td>Double Check Total Group Composites&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right"><%=showCheck(totalGroupCom+totalDB,checkComBoth2)%>&nbsp;</td>
	<td><%=checkComBothStatus%></td>
  </tr>
  
<%

	checkContact = false
	if totalRecordsTotal-totalRecordsAsset = contactTableCount then checkContact = true
	checkContactStatus = iconCheck
	if not checkContact then checkContactStatus = iconEx
	
	checkUserInfo = false
	if totalRecordsTotal-totalRecordsAsset = userInfoTableCount then checkUserInfo = true
	checkUserInfoStatus = iconCheck
	if not checkUserInfo then checkUserInfoStatus = iconEx
	
	checkDemogInfo = false
	if demogTableCount + totalRecordsAsset = totalRecordsTotal then checkDemogInfo = true
	checkDemogStatus = iconCheck
	if not checkDemogInfo then checkDemogStatus = iconEx
	
	checkInvValuesInfo = false
	if invValuesTableCount + totalRecordsAsset = totalRecordsTotal then checkInvValuesInfo = true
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
	<td colspan="4">Contact table record count&nbsp;&nbsp;&nbsp;<font class="fontSmall">(Total Inventory records minus the ASSET record total)</font></td>
	<td align="right"><%=showCheck(contactTableCount,checkContact)%>&nbsp;</td>
	<td><%=checkContactStatus%></td>
  </tr>
<%
	Response.Write(addNote(checkContact,"The Contact table record count should match the Total Inventory Records total minus the ASSET record total",colSpan))
%>
  <tr bgColor="#ffffff">
	<td height="20">&nbsp;</td>
	<td colspan="4">UserInfo table record count&nbsp;&nbsp;&nbsp;<font class="fontSmall">(Total Inventory records minus the ASSET record total)</font></td>
	<td align="right"><%=showCheck(userInfoTableCount,checkUserInfo)%>&nbsp;</td>
	<td><%=checkUserInfoStatus%></td>
  </tr>
<%
	Response.Write(addNote(checkUserInfo,"The UserInfo table record count should match the Total Inventory Records total minus the ASSET record total",colSpan))

	if not checkUserInfo then
		Response.Write("<tr><td></td>" & chr (10))
		Response.Write("<td colspan='" & colSpan-1 & "' class='fontSmall'>")

		if contactTableCount <> userInfoTableCount then ' more contact table records
			
			SQL = "SELECT ID FROM ( SELECT contact.ID FROM contact UNION ALL SELECT userInfo.ID FROM userInfo ) GROUP BY ID HAVING COUNT(*) = 1 ORDER BY ID"
			if contactTableCount < userInfoTableCount then SQL = "SELECT ID FROM ( SELECT userInfo.ID FROM userInfo UNION ALL SELECT contact.ID FROM contact ) GROUP BY ID HAVING COUNT(*) = 1 ORDER BY ID"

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
	<td colspan="4">Demog table record count&nbsp;&nbsp;&nbsp;<font class="fontSmall">(Total Inventory records minus the ASSET record total)</font></td>
	<td align="right"><%=showCheck(demogTableCount,checkDemogInfo)%>&nbsp;</td>
	<td><%=checkDemogStatus%></td>
  </tr>
<%
	Response.Write(addNote(checkDemogInfo,"The demog table record count should match the Total Inventory Records total minus the ASSET record total",colSpan))
%>
  <tr bgColor="#ffffff">
	<td height="20">&nbsp;</td>
	<td colspan="4">Inventory_values table record count&nbsp;&nbsp;&nbsp;<font class="fontSmall">(Total Inventory records minus the ASSET record total)</font></td>
	<td align="right"><%=showCheck(invValuesTableCount,checkInvValuesInfo)%>&nbsp;</td>
	<td><%=checkInvValuesStatus%></td>
  </tr>
<%
	Response.Write(addNote(checkInvValuesInfo,"The inventory_values table record count should match the Total Inventory Records total minus the ASSET record total",colSpan))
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
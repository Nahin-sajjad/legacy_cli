<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->
	
<%
'	+++++	Define page vars
	frameName = "reports"
	tableWidth = 600
	colSpan = 3

	pageTitle = "Database Status Report:"
	basePageTitle = "<a href='reports.asp' class='linkHeading'>Reports:</a>&nbsp;"
	
	Set rsDB = server.CreateObject("ADODB.Recordset")

'	All inventory info	
	rsDB.Open "SELECT COUNT(ID) AS asi FROM contact WHERE lblVersion='13R' AND groupCode > 0;", instConn,1,1
	totalASIs = rsDB("asi")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS oasi FROM contact WHERE lblVersion='13O' AND groupCode > 0;", instConn,1,1
	totalOASIs = rsDB("oasi")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalInv FROM contact WHERE (lblVersion='13R' OR lblVersion='13O') AND groupCode > 0", instConn,1,1
	totalInv = rsDB("totalInv")
	rsDB.Close
	
'	9000 - 9998 inventory info	
	rsDB.Open "SELECT COUNT(ID) AS asi9000 FROM contact WHERE lblVersion='13R' AND ( groupCode >= 9000 AND groupCode < 9999);", instConn,1,1
	asi9000 = rsDB("asi9000")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS oasi9000 FROM contact WHERE lblVersion='13O' AND ( groupCode >= 9000 AND groupCode < 9999);", instConn,1,1
	oasi9000 = rsDB("oasi9000")
	rsDB.Close
		
'	9999 inventory info	
	rsDB.Open "SELECT COUNT(ID) AS asi9999 FROM contact WHERE lblVersion='13R' AND groupCode = 9999;", instConn,1,1
	asi9999 = rsDB("asi9999")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS oasi9999 FROM contact WHERE lblVersion='13O' AND groupCode = 9999;", instConn,1,1
	oasi9999 = rsDB("oasi9999")
	rsDB.Close
'	ASSET info
	rsDB.Open "SELECT COUNT(ID) AS totalAsset FROM contact;", assetConn,1,1
	totalAsset = rsDB("totalAsset")
	rsDB.Close
	
'	group composite info
	rsDB.Open "SELECT COUNT(ID) AS totalF FROM contact WHERE lblVersion='13F';", instConn,1,1
	totalF = rsDB("totalF")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalFO FROM contact WHERE lblVersion='13FO';", instConn,1,1
	totalFO = rsDB("totalFO")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalM FROM contact WHERE lblVersion='13M';", instConn,1,1
	totalM = rsDB("totalM")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalMO FROM contact WHERE lblVersion='13MO';", instConn,1,1
	totalMO = rsDB("totalMO")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalG FROM contact WHERE lblVersion='13G';", instConn,1,1
	totalG = rsDB("totalG")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalGO FROM contact WHERE lblVersion='13GO';", instConn,1,1
	totalGO = rsDB("totalGO")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalComposites FROM contact WHERE lblVersion='13F' OR lblVersion='13FO' OR lblVersion='13M' OR lblVersion='13MO' OR lblVersion='13G' OR lblVersion='13GO';", instConn,1,1
	totalComposites = rsDB("totalComposites")
	rsDB.Close
		
'	database composite info
	rsDB.Open "SELECT COUNT(compositeID) AS totalDBc FROM composites;", comConn,1,1
	totalDBc = rsDB("totalDBc")
	rsDB.Close
		
'	group log info
	rsDB.Open "SELECT COUNT(groupCode) AS totalGroup FROM info WHERE activeRecord=true;", logConn,1,1
	totalGroup = rsDB("totalGroup")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalActiveGroup FROM info WHERE inventoryAccess=true AND activeRecord=true;", logConn,1,1
	totalActiveGroup = rsDB("totalActiveGroup")
	rsDB.Close
	rsDB.Open "SELECT COUNT(ID) AS totalAdmin FROM users WHERE activeRecord=true;", adminConn,1,1
	totalAdmin = rsDB("totalAdmin")
	rsDB.Close

'	+++++	Verify group codes from all Inventories exist in the log
	missingASIrecordCount = 0
	missingOASIrecordCount = 0
	missingASSETrecordCount = 0
	missingGroupListHtml = ""
	SQL = "SELECT DISTINCT contact.groupCode AS groupCode FROM contact WHERE groupCode > 0 AND (lblVersion='13R' OR lblVersion='13O') ORDER BY groupCode ASC;"
	rsDB.Open SQL, instConn,0,1
	while not rsDB.EOF
'		Create a list of all records with a missing group
		missingGroupList = missingGroupList & "," & rsDB("groupCode")
		rsDB.MoveNext
	wend
	rsDB.Close
	
	Set rsDB2 = server.CreateObject("ADODB.Recordset")
	missingGroupCount = 0
	missingGroupListArray = split(missingGroupList,",")
	for c = 1 to uBound(missingGroupListArray)
'		missingGroupListHtml = missingGroupListHtml & "<br>" & missingGroupListArray(c)
		SQL = "SELECT info.ID FROM info WHERE groupCode=" & missingGroupListArray(c)
		rsDB2.Open SQL, logConn,0,1
		if rsDB2.BOF and rsDB2.EOF then ' no log entry found
			rsDB2.close
			missingGroupCount = missingGroupCount + 1
			missingGroupListHtml = missingGroupListHtml & "<br>&nbsp;&nbsp;&nbsp;&nbsp;" & missingGroupCount & ")&nbsp;There is no group code " & missingGroupListArray(c) & " log entry but <a href='groups_display.asp?groupCode=" & missingGroupListArray(c) & "' class='linkMed'>group " & missingGroupListArray(c) & " inventories</a> exist."
'			Get record count info for missing records			
			SQL = "SELECT info.ID FROM info WHERE groupCode=" & missingGroupListArray(c)
			rsDB2.Open SQL, logConn,0,1
			if rsDB2.BOF and rsDB2.EOF then
'				ASI inventory info		
				rsDB.Open "SELECT COUNT(ID) AS asi FROM contact WHERE lblVersion='13R' AND groupCode = " & missingGroupListArray(c), instConn,1,1
				missingASICount = rsDB("asi")
				missingASIrecordCount = missingASIrecordCount + missingASICount
				rsDB.Close
'				OASI inventory info		
				rsDB.Open "SELECT COUNT(ID) AS oasi FROM contact WHERE lblVersion='13O' AND groupCode = " & missingGroupListArray(c), instConn,1,1
				missingOASICount = rsDB("oasi")
				missingOASIrecordCount = missingOASIrecordCount + missingOASICount
				rsDB.Close				
'				ASSET info
				rsDB.Open "SELECT COUNT(ID) AS totalAsset FROM contact WHERE groupCode = " & missingGroupListArray(c), assetConn,1,1
				missingASSETCount = rsDB("totalAsset")
				missingASSETrecordCount = missingASSETrecordCount + missingASSETCount
				rsDB.Close

				missingGroupListHtml = missingGroupListHtml & "<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;ASI: " & missingASICount & " | OASI: " & missingOASICount & " | ASSET: " & missingASSETCount
			end if
		end if
		rsDB2.close
	next
	
	set rsDB2 = nothing
	set rsDB = nothing
	
	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle1a' width='<%=tableWidth%>' cellpadding='0' cellspacing='0'>
  <tr class='heading1'>
    <td width="<%=tableWidth-50%>"><img src='../images/spacer.gif' width="<%=tableWidth-50%>" height='1'></td>
	<td width='50'><img src='../images/spacer.gif' width='50' height='1'></td>
  </tr>
  <tr class='heading1'>
    <td align='left' height='24'><%=basePageTitle%><%=pageTitle%></td>
    <td align='right'><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align='center'><center>
<table class='tableStyle2a' width='<%=tableWidth%>' border='0' cellpadding='0' cellspacing='0'>
  <tr class='heading2'>
    <td width="<%=tableWidth-250%>"><img src='../images/spacer.gif' width="<%=tableWidth-250%>" height='1'></td>
	<td width='50'><img src='../images/spacer.gif' width='50' height='1'></td>
	<td width='200'><img src='../images/spacer.gif' width='200' height='1'></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<b>Inventory information</b>&nbsp;</td>
  </tr>
  <tr>
	<td align='right'>ASI inventories (13R):&nbsp;</td>
	<td align='right'><%=addComma(totalASis)%></td>
	<td></td>
  </tr>
  <tr>
	<td align='right'>OASI inventories (13O):&nbsp;</td>
	<td align='right'><%=addComma(totalOASis)%></td>
	<td></td>
  </tr>
  <tr>
	<td align='right'>Total number of inventories (All groups):&nbsp;</td>
	<td align='right'><%=addComma(totalInv)%></td>
	<td></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='5'></td>
  </tr>
  <tr>
	<td align='right'>Number of ASI's in groups 1 to 8999:&nbsp;</td>
	<td align='right'><%=addComma(totalASIs-asi9000-asi9999)%></td>
	<td></td>
  </tr>
  <tr>
	<td align='right'>Number of OASI's in groups 1 to 8999:&nbsp;</td>
	<td align='right'><%=addComma(totalOASIs-oasi9000-oasi9999)%></td>
	<td></td>
  </tr>
  <tr>
	<td align='right'>Number of ASI's in groups 1 to 8999 and 9999:&nbsp;</td>
	<td align='right'><%=addComma(totalASIs-asi9000)%></td>
	<td></td>
  </tr>
  <tr>
	<td align='right'>Number of OASI's in groups 1 to 8999 and 9999:&nbsp;</td>
	<td align='right'><%=addComma(totalOASIs-oasi9000)%></td>
	<td></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='5'></td>
  </tr>
  <tr>
	<td align='right'>Admin (9000 series) ASI inventories (13R):&nbsp;</td>
	<td align='right'><%=addComma(asi9000)%></td>
	<td></td>
  </tr>
  <tr>
	<td align='right'>Admin (9000 series) OASI inventories (13O):&nbsp;</td>
	<td align='right'><%=addComma(oasi9000)%></td>
	<td></td>
  </tr>
  <tr>
	<td align='right'>Total number of Admin inventories:&nbsp;</td>
	<td align='right'><%=addComma(asi9000+oasi9000)%></td>
	<td></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='5'></td>
  </tr>
  <tr>
	<td align='right'>Web visitor (9999) ASI inventories (13R):&nbsp;</td>
	<td align='right'><%=addComma(asi9999)%></td>
	<td></td>
  </tr>
  <tr>
	<td align='right'>Web visitor (9999) OASI inventories (13O):&nbsp;</td>
	<td align='right'><%=addComma(oasi9999)%></td>
	<td></td>
  </tr>
  <tr>
	<td align='right'>Total number of Web visitor inventories:&nbsp;</td>
	<td align='right'><%=addComma(asi9999+oasi9999)%></td>
	<td></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;<br><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<b>ASSET information</b>&nbsp;</td>
  </tr>
  <tr>
	<td align='right'>Total number of ASSETS (13A):&nbsp;</td>
	<td align='right'><%=addComma(totalAsset)%></td>
	<td></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;<br><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<b>Group composite information</b>&nbsp;</td>
  </tr>
  <tr>
	<td align='right'>Female ASI composites (13F):&nbsp;</td>
	<td align='right'><%=addComma(totalF)%></td>
	<td></td>
  </tr>
  <tr>
	<td align='right'>Female OASI composites (13FO):&nbsp;</td>
	<td align='right'><%=addComma(totalFO)%></td>
	<td></td>
  </tr>
  <tr>
	<td align='right'>Male ASI composites (13M):&nbsp;</td>
	<td align='right'><%=addComma(totalM)%></td>
	<td></td>
  </tr>
  <tr>
	<td align='right'>Male OASI composites (13MO):&nbsp;</td>
	<td align='right'><%=addComma(totalMO)%></td>
	<td></td>
  </tr>
  <tr>
	<td align='right'>Group ASI composites (13G):&nbsp;</td>
	<td align='right'><%=addComma(totalG)%></td>
	<td></td>
  </tr>
  <tr>
	<td align='right'>Group OASI composites (13GO):&nbsp;</td>
	<td align='right'><%=addComma(totalGO)%></td>
	<td></td>
  </tr>
  <tr>
	<td align='right'>Total number of composites:&nbsp;</td>
	<td align='right'><%=addComma(totalComposites)%></td>
	<td></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;<br><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<b>Database composite information</b>&nbsp;</td>
  </tr>
  <tr>
	<td align='right'>Total number of database composites:&nbsp;</td>
	<td align='right'><%=addComma(totalDBc)%></td>
	<td></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;<br><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<b>Group log information</b>&nbsp;</td>
  </tr>
  <tr>
	<td align='right'>Total number of groups:&nbsp;</td>
	<td align='right'><%=addComma(totalGroup)%></td>
	<td></td>
  </tr>
  <tr>
	<td align='right'>Groups allowed to use an ASI inventory:&nbsp;</td>
	<td align='right'><%=addComma(totalActiveGroup)%></td>
	<td></td>
  </tr>
  <tr>
	<td align='right'>ASI administrators:&nbsp;</td>
	<td align='right'><%=addComma(totalAdmin)%></td>
	<td></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;<br><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<b>Verify information</b>&nbsp;</td>
  </tr><!--
  <tr>
	<td align='right'>Total number of groups:&nbsp;</td>
	<td align='right'><%=addComma(totalGroup)%></td>
	<td></td>
  </tr>
-->
<%
	if missingGroupCount > 0 then
%>
	  <tr>
		<td align='left' colspan='2'>&nbsp;&nbsp;&nbsp;&nbsp;There are inventories assigned to <%=missingGroupCount%> <br>&nbsp;&nbsp;&nbsp;&nbsp;group codes that do not exist in the group log:</td>
		<td></td>
	  </tr>
	  <tr>
		<td align='left' colspan='3'><%=missingGroupListHtml%></td>
	  </tr>
	  <tr>
		<td align='left' colspan='3'>Missing group code inventory totals:</td>
	  </tr>
	  <tr>
		<td align='left' colspan='3'>ASI:&nbsp;<%=addComma(missingASIrecordCount)%></td>
	  </tr>
	  <tr>
		<td align='left' colspan='3'>OASI:&nbsp;<%=addComma(missingOASIrecordCount)%></td>
	  </tr>
	  <tr>
		<td align='left' colspan='3'>ASSET:&nbsp;<%=addComma(missingASSETrecordCount)%></td>
	  </tr>
<%
	end if
%>

</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
<%
	function addComma(theValue)
		if isNumeric(theValue) then
			addComma = formatNumber(theValue,0,0,-1)
			else
				addComma = "Error finding value"
		end if
	end function
%>
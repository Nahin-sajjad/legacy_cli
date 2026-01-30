<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
'	required to display foreign language characters in Unicode format
	CodePage = 65001
	Response.CharSet = "utf-8"
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
	if not session("adminAccess") then Response.Redirect("groups_display.asp?groupCode=" & session("groupCode"))
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_record_display.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/asi_record_display.asp'-->

<%
'	+++++	Define page vars
	frameName = "recent_inventory"
	tableWidth = 600
	colSpan = 6
	listCount = 10
	
	pageTitle = "Recent Inventory Activity"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	Set rsDB2 = Server.CreateObject("ADODB.Recordset")
	
	pageIconHtml = "<img src='../images/system/icon_system_recent.gif' width='18' height='18' border='0'>"
	pageIcon2Html = "<img src='../images/system/icon_system_asi.gif' width='18' height='18' border='0'>"

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

<script language="javascript">
<!--
	function deleteBadRecord() {
		if (confirm("This will remove this record from the database and this action is permanent. Do you want to proceed?")) {
			document.deleteRecord.submit();
			}
		}// deleteBadRecord()
// -->
</script>

</head>

<body leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth%>" cellpadding="0" cellspacing="0">
  <tr>
	<td width="<%=tableWidth-80%>"><img src="../images/spacer.gif" width="<%=tableWidth-80%>" height="1"></td>
	<td width="80"><img src="../images/spacer.gif" width="80" height="1"></td>
  </tr>
  <tr class="heading1">
    <td class='tableStyle2aDiv' align="left" height='26'><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align="right" valign="bottom"><%=pageIconHtml%><%=pageIcon2Html%></td>
  </tr>
</table>
</center></div>

<img src="../images/spacer.gif" width="10" height="10"><br>

<%
	if session("adminAccess") then
		asiCountRange = 10	
%>
		<div align="center"><center>
		<table border="0" class='fontMed' cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
<%		
		newASIs = 0
		rsDB.Open "SELECT COUNT(ID) AS newASIs FROM instruments.contact WHERE dateAdded >= '" & formatDate(date()-14) & "'", instConn,1,1 '  AND groupCode < 9000
		if not rsDB.EOF AND not rsDB.BOF then newASIs = rsDB("newASIs")
		rsDB.Close
		
		updatedASIs = 0
		rsDB.Open "SELECT COUNT(ID) AS updatedASIs FROM instruments.contact WHERE dateUpdated >= '" & formatDate(date()-14) & "' AND dateAdded <> dateUpdated", instConn,1,1
		if not rsDB.EOF AND not rsDB.BOF then updatedASIs = rsDB("updatedASIs")
		rsDB.Close
		
		deletedASIs = 0
		rsDB.Open "SELECT COUNT(ID) AS deletedASIs FROM instruments.contact WHERE dateAdded >= '" & formatDate(date()-14) & "' AND activeRecord=0", instConn,1,1
		if not rsDB.EOF AND not rsDB.BOF then deletedASIs = rsDB("deletedASIs")
		rsDB.Close
		
		newASIinfo = formatS(newASIs,"new record","new records") & " added"
		updatedASIinfo = formatS(updatedASIs,"record","records") & " updated"
		deletedASIinfo = formatS(deletedASIs,"record","records") & " deleted"
		
		newASIinfoLink = "<a href='inventory.asp?search=yes&searchField=newRecordsAdded' class='tableLink'>" & newASIinfo & "</a>"
		updatedASIinfoLink = "<a href='inventory.asp?search=yes&searchField=updatedRecords' class='tableLink'>" & updatedASIinfo & "</a>"
		deletedASIinfoLink = "<a href='inventory.asp?search=yes&searchField=deletedRecords' class='tableLink'>" & deletedASIinfo & "</a>"
	
		colSpan = 3
%>
		  <tr><!--	Inventory Activity -->
			<td colspan="<%=colSpan-1%>" height='22'><a href='inventory.asp?search=yes&searchField=recentActivity' class='linkHeading'>14 Day ASI & OASI Inventory Activity</a>&nbsp;(<%=date()-14%> to <%=date()%>)</td>
			<td align='right'><img src='../images/system/icon_system_asi.gif' width='18' height='18' border='0'></td>
		  </tr>
		  <tr>
			<td colspan="<%=colSpan%>"><img src="../images/spacer_h1.gif" width="<%=tableWidth%>" height="2"></td>
		  </tr>
		  <tr>
			<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
			<td width="<%=tableWidth-40%>"><img src="../images/spacer.gif" width="<%=tableWidth-40%>" height="1"></td>
			<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
		 </tr>
<%
			rowFormat = "tableFont"
			extraField = "&nbsp;"
			
			Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
			Response.Write("<td height='20' colspan='2'>" & newASIinfoLink & ", " & updatedASIinfoLink & ", " & deletedASIinfoLink & "</td>" & chr(10))
			Response.Write("<td height='20'>" & extraField & "</td>" & chr(10))
			Response.Write("</tr>" & chr(10))			
		
			call closeTable(tableWidth,colSpan)' ../ssi/asi_record_display.asp
		
			Response.Write("<img src='../images/spacer.gif' width='10' height='10'><br>")
	end if ' session("adminAccess")
	
	colSpan = 8
%>
	</table>
	</center></div>
<%	
	
	oldColSpan = 3'colSpan
	oldTableWidth = tableWidth
	
	colSpan = 8
	tableWidth = tableWidth - 20 ' space minus Vertical Name Column
%>

<!-- Inventories -->
<!-- Delete records form -->
<form method="post" action="inventory_remove.asp?task=remove" ID="deleteForm" name="deleteForm">

<div align="center"><center>
<table class="fontMed" border="0" width="<%=oldTableWidth%>" cellpadding="0" cellspacing="0">
  <tr>
	<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
	<td width="<%=oldTableWidth-100%>"><img src="../images/spacer.gif" width="<%=oldTableWidth-100%>" height="1"></td>
	<td width="80"><img src="../images/spacer.gif" width="80" height="1"></td>
  </tr>
  <tr><!--	Inventories	-->
	<td colspan="<%=oldColSpan-1%>" height='22'><a href='../kb/menu_inventory.asp' class='linkHeading'>Inventories</a></td>
	<td align='right'><img src='../images/system/icon_system_asi.gif' width='18' height='18' border='0'><img src='../images/system/icon_system_oasi.gif' width='18' height='18' border='0'><img src='../images/system/icon_system_asset.gif' width='18' height='18' border='0'><img src='../images/system/icon_system_composites_group.gif' width='18' height='18' border='0'></td>
  </tr>
  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer_h1.gif" width="<%=oldTableWidth%>" height="2"></td>
  </tr>
  <tr>
	<td width="20">&nbsp;</td><!-- spacer -->
	<td colspan="<%=oldColSpan-1%>"><!-- headings -->
	<table class="fontMed" width="<%=tableWidth%>" cellpadding="0" cellspacing="0">
<%
	call setUpRecordsSpacers(tableWidth,colSpan) ' Column spacers
%>
	  <tr class='tableHeading'>
		<td align='center' valign='bottom'>ID<br>number</td>
		<td align='center' valign='bottom'>L-BL<br>Date</td>
		<td align='center' valign='bottom'>L-BL<br>version</td>
		<td align='center' valign='bottom'>Group<br>code</td>
		<td align='left' valign='bottom'>&nbsp;User name</td>
		<td align='center' valign='bottom'>&nbsp;</td>
		<td align='center' valign='bottom'>&nbsp;</td>
		<td align='center' valign='bottom'>&nbsp;</td>
	  </tr>
	</table>
	</td>
  </tr>
  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer_h1.gif" width="<%=oldTableWidth%>" height="2"></td>
  </tr>
  <tr>
	<td width="20" bgColor="#0165ff" align="center" valign="middle"><a href="inventory.asp?search=yes&searchFilter=13R"><img src="../images/text_asi.gif" border="0" WIDTH="18" HEIGHT="80"></a></td><!-- Vertical Name column -->
	<td colspan="<%=oldColSpan-1%>"><!-- ASI records -->
	<table border="0" class="tableFont" width="100%" cellpadding="0" cellspacing="0">
<%
		call setUpRecordsSpacers(tableWidth,colSpan) ' ../ssi/asi_record_display.asp

	'	SQL = "SELECT contact.* FROM contact WHERE lblVersion='13R' ORDER BY lblDate DESC, groupCode DESC"
		SQL = "SELECT TOP 20 contact.*, demog.sex FROM instruments.contact INNER JOIN instruments.demog ON contact.ID=demog.ID WHERE lblVersion='13R' ORDER BY dateUpdated DESC, groupCode DESC"
		rsDB.CursorLocation = 3
		rsDB.Open SQL, instConn, 1,3
		call displaySearchData(tableWidth,colSpan,listCount)
		rsDB.Close
	'	call hr() ' ../ssi/functions_record_display.asp
%>
	<table>
	</td>
  </tr>
  
  </table><!-- ???? -->

<!--Begin Asp. Asi table -->
  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer_h1.gif" width="<%=oldTableWidth%>" height="2"></td>
  </tr>
  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer_h1.gif" width="<%=oldTableWidth%>" height="2"></td>
  </tr>
  <tr>
	<td bgColor="#accdff" align="center" valign="middle"><a href="inventory.asp?search=yes&searchFilter=13AR"><img src="../images/text_asp_asi.gif" border="0" WIDTH="18" HEIGHT="80"></a></td><!-- Vertical Name column -->
	<td colspan="<%=oldColSpan-1%>"><!-- OASI records -->
	<table border="0" class="tableFont" width="100%" cellpadding="0" cellspacing="0">
<%
		call setUpRecordsSpacers(tableWidth,colSpan) ' ../ssi/asi_record_display.asp

'		SQL = "SELECT contact.* FROM contact WHERE groupCode > 0 AND (lblVersion='13O') ORDER BY lblDate DESC, groupCode DESC"
		SQL = "SELECT TOP 20 contact.*, demog.sex FROM instruments.contact INNER JOIN instruments.demog ON contact.ID=demog.ID WHERE groupCode > 0 AND (lblVersion='13AR') ORDER BY dateUpdated DESC, groupCode DESC"
		rsDB.CursorLocation = 3
		rsDB.Open SQL, instConn, 1,3
		call displaySearchData(tableWidth,colSpan,listCount)
		rsDB.Close
'		call hr() ' ../ssi/functions_record_display.asp
%>
	<table>
	</td>
  </tr>
  
  </table><!-- ???? -->
 <!--End Asp. Asi table -->

  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer_h1.gif" width="<%=oldTableWidth%>" height="2"></td>
  </tr>
  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer_h1.gif" width="<%=oldTableWidth%>" height="2"></td>
  </tr>
  <tr>
	<td bgColor="#a8302f" align="center" valign="middle"><a href="inventory.asp?search=yes&searchFilter=13O"><img src="../images/text_oasi.gif" border="0" WIDTH="18" HEIGHT="80"></a></td><!-- Vertical Name column -->
	<td colspan="<%=oldColSpan-1%>"><!-- OASI records -->
	<table border="0" class="tableFont" width="100%" cellpadding="0" cellspacing="0">
<%
		call setUpRecordsSpacers(tableWidth,colSpan) ' ../ssi/asi_record_display.asp

'		SQL = "SELECT contact.* FROM contact WHERE groupCode > 0 AND (lblVersion='13O') ORDER BY lblDate DESC, groupCode DESC"
		SQL = "SELECT TOP 20 contact.*, demog.sex FROM instruments.contact INNER JOIN instruments.demog ON contact.ID=demog.ID WHERE groupCode > 0 AND (lblVersion='13O') ORDER BY dateUpdated DESC, groupCode DESC"
		rsDB.CursorLocation = 3
		rsDB.Open SQL, instConn, 1,3
		call displaySearchData(tableWidth,colSpan,listCount)
		rsDB.Close
'		call hr() ' ../ssi/functions_record_display.asp
%>
	<table>
	</td>
  </tr>
  
  </table><!-- ???? -->


 
<!--Begin Asp. Oasi table -->
  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer_h1.gif" width="<%=oldTableWidth%>" height="2"></td>
  </tr>
  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer_h1.gif" width="<%=oldTableWidth%>" height="2"></td>
  </tr>
  <tr>
	<td bgColor="#c98e8c" align="center" valign="middle"><a href="inventory.asp?search=yes&searchFilter=13AO"><img src="../images/text_asp_oasi.gif" border="0" WIDTH="18" HEIGHT="80"></a></td><!-- Vertical Name column -->
	<td colspan="<%=oldColSpan-1%>"><!-- OASI records -->
	<table border="0" class="tableFont" width="100%" cellpadding="0" cellspacing="0">
<%
		call setUpRecordsSpacers(tableWidth,colSpan) ' ../ssi/asi_record_display.asp

'		SQL = "SELECT contact.* FROM contact WHERE groupCode > 0 AND (lblVersion='13O') ORDER BY lblDate DESC, groupCode DESC"
		SQL = "SELECT TOP 20 contact.*, demog.sex FROM instruments.contact INNER JOIN instruments.demog ON contact.ID=demog.ID WHERE groupCode > 0 AND (lblVersion='13AO') ORDER BY dateUpdated DESC, groupCode DESC"
		rsDB.CursorLocation = 3
		rsDB.Open SQL, instConn, 1,3
		call displaySearchData(tableWidth,colSpan,listCount)
		rsDB.Close
'		call hr() ' ../ssi/functions_record_display.asp
%>
	<table>
	</td>
  </tr>
  
  </table><!-- ???? -->
 <!--End Asp. Oasi table -->

<!--Begin Evaluator table -->
  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer_h1.gif" width="<%=oldTableWidth%>" height="2"></td>
  </tr>
  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer_h1.gif" width="<%=oldTableWidth%>" height="2"></td>
  </tr>
  <tr>
	<td bgColor="#336666" align="center" valign="middle"><a href="inventory.asp?search=yes&searchFilter=13EM"><img src="../images/text_evaluator.gif" border="0" WIDTH="18" HEIGHT="80"></a></td><!-- Vertical Name column -->
	<td colspan="<%=oldColSpan-1%>"><!-- OASI records -->
	<table border="0" class="tableFont" width="100%" cellpadding="0" cellspacing="0">
<%
		call setUpRecordsSpacers(tableWidth,colSpan) ' ../ssi/asi_record_display.asp

'		SQL = "SELECT contact.* FROM contact WHERE groupCode > 0 AND (lblVersion='13O') ORDER BY lblDate DESC, groupCode DESC"
		SQL = "SELECT TOP 20 contact.*, demog.sex FROM instruments.contact INNER JOIN instruments.demog ON contact.ID=demog.ID WHERE groupCode > 0 AND (lblVersion='13EM' OR lblVersion='13EF') ORDER BY dateUpdated DESC, groupCode DESC"
		rsDB.CursorLocation = 3
		rsDB.Open SQL, instConn, 1,3
		call displaySearchData(tableWidth,colSpan,listCount)
		rsDB.Close
'		call hr() ' ../ssi/functions_record_display.asp
%>
	<table>
	</td>
  </tr>
  
  </table><!-- ???? -->
 <!--End Evaluator table -->

<!--Begin Asp. Evaluator table -->
  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer_h1.gif" width="<%=oldTableWidth%>" height="2"></td>
  </tr>
  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer_h1.gif" width="<%=oldTableWidth%>" height="2"></td>
  </tr>
  <tr>
	<td bgColor="#336666" align="center" valign="middle"><a href="inventory.asp?search=yes&searchFilter=13EM"><img src="../images/text_asp_evaluator.png" border="0" WIDTH="18" HEIGHT="80"></a></td><!-- Vertical Name column -->
	<td colspan="<%=oldColSpan-1%>"><!-- OASI records -->
	<table border="0" class="tableFont" width="100%" cellpadding="0" cellspacing="0">
<%
		call setUpRecordsSpacers(tableWidth,colSpan) ' ../ssi/asi_record_display.asp

'		SQL = "SELECT contact.* FROM contact WHERE groupCode > 0 AND (lblVersion='13O') ORDER BY lblDate DESC, groupCode DESC"
		SQL = "SELECT TOP 20 contact.*, demog.sex FROM instruments.contact INNER JOIN instruments.demog ON contact.ID=demog.ID WHERE groupCode > 0 AND (lblVersion='13AEM' OR lblVersion='13AEF') ORDER BY dateUpdated DESC, groupCode DESC"
		rsDB.CursorLocation = 3
		rsDB.Open SQL, instConn, 1,3
		call displaySearchData(tableWidth,colSpan,listCount)
		rsDB.Close
'		call hr() ' ../ssi/functions_record_display.asp
%>
	<table>
	</td>
  </tr>
  
  </table><!-- ???? -->
 <!--End Asp. Evaluator table -->


 <!--Begin ASSET table -->

  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer_h1.gif" width="<%=oldTableWidth%>" height="2"></td>
  </tr>
  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer_h1.gif" width="<%=oldTableWidth%>" height="2"></td>
  </tr>
  <tr>
	<td bgColor="#ffcc99" align="center" valign="middle"><a href="inventory.asp?search=yes&searchFilter=13A"><img src="../images/text_asset.gif" border="0" WIDTH="18" HEIGHT="80"></a></td><!-- Vertical Name column -->
	<td colspan="<%=oldColSpan-1%>"><!-- ASSET records -->
	<table class="tableFont" width="100%" cellpadding="0" cellspacing="0">
<%
		call setUpRecordsSpacers(tableWidth,colSpan) ' ../ssi/asi_record_display.asp

	'	SQL = "SELECT contact.* FROM contact WHERE groupCode > 0 ORDER BY lblDate DESC, groupCode DESC"
	'	SQL = "SELECT TOP 20 contact.*, demog.sex FROM contact INNER JOIN demog ON contact.ID=demog.ID WHERE groupCode > 0 ORDER BY dateUpdated DESC, groupCode DESC"
		SQL = "SELECT TOP 20 contact.* FROM asset.contact WHERE groupCode > 0 AND lblVersion='13A' ORDER BY dateUpdated DESC, groupCode DESC"
		rsDB.CursorLocation = 3
		rsDB.Open SQL, assetConn, 1,3
		call displaySearchData(tableWidth,colSpan,listCount)
		rsDB.Close
	'	call hr() ' ../ssi/functions_record_display.asp
%>
	<table>
	</td>
  </tr>
  
  </table><!-- ???? -->
 <!--End ASSET table -->

<!--Begin ASSET-P table -->
  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer_h1.gif" width="<%=oldTableWidth%>" height="2"></td>
  </tr>
  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer_h1.gif" width="<%=oldTableWidth%>" height="2"></td>
  </tr>
  <tr>
	<td bgColor="#ffcc99" align="center" valign="middle"><a href="inventory.asp?search=yes&searchFilter=13PA"><img src="../images/text_asset_p.gif" border="0" WIDTH="18" HEIGHT="80"></a></td><!-- Vertical Name column -->
	<td colspan="<%=oldColSpan-1%>"><!-- ASSET records -->
	<table class="tableFont" width="100%" cellpadding="0" cellspacing="0">
<%
		call setUpRecordsSpacers(tableWidth,colSpan) ' ../ssi/asi_record_display.asp

	'	SQL = "SELECT contact.* FROM contact WHERE groupCode > 0 ORDER BY lblDate DESC, groupCode DESC"
	'	SQL = "SELECT TOP 20 contact.*, demog.sex FROM contact INNER JOIN demog ON contact.ID=demog.ID WHERE groupCode > 0 ORDER BY dateUpdated DESC, groupCode DESC"
		SQL = "SELECT TOP 20 contact.* FROM asset.contact WHERE groupCode > 0 AND lblVersion='13PA' ORDER BY dateUpdated DESC, groupCode DESC"
		rsDB.CursorLocation = 3
		rsDB.Open SQL, assetConn, 1,3
		call displaySearchData(tableWidth,colSpan,listCount)
		rsDB.Close
	'	call hr() ' ../ssi/functions_record_display.asp
%>
	<table>
	</td>
  </tr>
  
  </table><!-- ???? -->
 <!--End ASSET-P table -->

<!--Begin ASSET-T table -->
  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer_h1.gif" width="<%=oldTableWidth%>" height="2"></td>
  </tr>
  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer_h1.gif" width="<%=oldTableWidth%>" height="2"></td>
  </tr>
  <tr>
	<td bgColor="#ffcc99" align="center" valign="middle"><a href="inventory.asp?search=yes&searchFilter=13TA"><img src="../images/text_asset_t.gif" border="0" WIDTH="18" HEIGHT="80"></a></td><!-- Vertical Name column -->
	<td colspan="<%=oldColSpan-1%>"><!-- ASSET records -->
	<table class="tableFont" width="100%" cellpadding="0" cellspacing="0">
<%
		call setUpRecordsSpacers(tableWidth,colSpan) ' ../ssi/asi_record_display.asp

	'	SQL = "SELECT contact.* FROM contact WHERE groupCode > 0 ORDER BY lblDate DESC, groupCode DESC"
	'	SQL = "SELECT TOP 20 contact.*, demog.sex FROM contact INNER JOIN demog ON contact.ID=demog.ID WHERE groupCode > 0 ORDER BY dateUpdated DESC, groupCode DESC"
		SQL = "SELECT TOP 20 contact.* FROM asset.contact WHERE groupCode > 0 AND lblVersion='13TA' ORDER BY dateUpdated DESC, groupCode DESC"
		rsDB.CursorLocation = 3
		rsDB.Open SQL, assetConn, 1,3
		call displaySearchData(tableWidth,colSpan,listCount)
		rsDB.Close
	'	call hr() ' ../ssi/functions_record_display.asp
%>
	<table>
	</td>
  </tr>
  
  </table><!-- ???? -->
 <!--End ASSET-T table -->  
  <tr>
	<td colspan="<%=oldColSpan%>"><img src="../images/spacer_h1.gif" width="<%=oldTableWidth%>" height="2"></td>
  </tr>
  
</table>
</center></div>

</form>

<div align='center'><center>
<table width='<%=tableWidth%>' border='0' cellpadding='0' cellspacing='0'>
  <tr class='fontSmall'>
	<td>* Records are displayed on this page based on the last time a record was updated, not the original creation date.</td>
  </tr>
<%
'	Personal contact information remains private from their group leader
	Response.Write("<tr><td colspan='1'><font class='fontSmall'>* Names for ASI and OASI records that <font color='" & personalPrivacyColor & "'>display in this color</font> have requested<br>&nbsp;&nbsp;that their personal contact information remain private from their group leader.</font></td></tr>" & chr(10))
%>
</table>
</center></div>

<div align="center"><center>
<table border="0" cellpadding="0" cellspacing="0" width="<%=oldTableWidth%>">
  <tr>
    <td width="<%=oldTableWidth%>"><img src="../images/spacer.gif" width="<%=oldTableWidth%>" height="1"></td>
  </tr>
<%	'	delete selected icon
		if session("deleteActive") then Response.Write("<tr><td align='right'><a href='javascript:deleteSelected();' onMouseOver='sendHov();' onMouseOut='sendOut();'><img src='../images/spacer.gif' name='delSelected' width='100' height='22' border='0'></a><br>&nbsp;</td></tr>" & chr(10))
%>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
<%
'	<!--#include virtual='/ssi/functions_formatting.asp'-->
'	+++++	formatS will display a value and the singular or plural text supplied	
	function formatS(subValue,subSingular,subPlural) ' "month","months") ' v2 6/29/5
		if subValue = "" or isNull(subValue) or not isNumeric(subValue) then subValue = 0
		if subValue = 1 then
			
			formatS = formatNumber(subValue,0,-1,0,-1) & " " & subSingular ' v2 6/29/5
			else
				formatS = formatNumber(subValue,0,-1,0,-1) & " " & subPlural ' v2 6/29/5
		end if
	end function
%>
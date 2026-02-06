<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("../login.asp?task=logout")

%>

<!--#include virtual='/ssi/dbconn.asp'-->

<%
'	+++++	Define page vars
	tableWidth = 600
	colSpan = 3
	
	pageTitle = "Group Log"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	
	rsDB.Open "SELECT settings.lowGroup, settings.highGroup FROM admin.settings WHERE ID = " & session("adminID"), adminConn , 0,1
	if not rsDB.BOF and not rsDB.EOF then
		lowGroup = rsDB("lowGroup")
		highGroup = rsDB("highGroup")
	end if
	rsDB.Close
	set rsDB = nothing
	
	pageIconHtml = "<img src='../images/system/icon_system_log.gif' width='18' height='18' border='0'>"

%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 20px; width: 40px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align="center"><center>
<table class='tableStyle2a' border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
    <td width="20"><img src="../images/spacer.gif" width="20" height="1"></td><!--  -->
	<td width="<%=tableWidth-100%>"><img src="../images/spacer.gif" width="<%=tableWidth-100%>" height="1"></td><!--  -->
	<td width="80"><img src="../images/spacer.gif" width="80" height="1"></td><!--  -->
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align='right'><%=pageIconHtml%></td>
  </tr>
  <tr>
	<td colspan='<%=colspan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">The Group Log is used to manage the Inventories saved in the database.  All ASI's, OASI's and ASSET's must have a group code assigned to them or they will not be saved.<br>&nbsp;
	<br>People who find the website and use an inventory that are not part of an assigned group are assigned the group code 9999 automatically.<br>&nbsp;
	<br>All administrators should be assigned a group code in the 9700 series. 9700 series records will be ignored when accessing records from the database for tasks like database composites or SPSS datafiles.<br>&nbsp;</td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/groups_display_open.asp" class="linkMed"><img src="../images/system/icon_system_log_display.gif" width="18" height="18" border='0'></a>&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><a href="../admin/groups_display_open.asp" class="linkMed">View all Open Groups</a></td>
  </tr>
  <!--
  <tr>
	<td align="right" valign="top"><a href="../admin/log.asp?search=yes&searchField=openGroups" class="linkMed"><img src="../images/system/icon_system_log_display.gif" width="18" height="18" border='0'></a>&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><a href="../admin/log.asp?search=yes&searchField=openGroups" class="linkMed">All Open Groups</a></td>
  </tr>
  -->
  <tr>
	<td align="right" valign="top"><a href="../admin/log.asp?search=yes&searchField=closedGroups" class="linkMed"><img src="../images/system/icon_system_log_display.gif" width="18" height="18" border='0'></a>&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><a href="../admin/log.asp?search=yes&searchField=closedGroups" class="linkMed">View all Closed Groups</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/log.asp?search=yes&searchField=closedGroupsRecent" class="linkMed"><img src="../images/system/icon_system_log_display.gif" width="18" height="18" border='0'></a>&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><a href="../admin/log.asp?search=yes&searchField=closedGroupsRecent" class="linkMed">View all Recently Closed Groups</a><br>&nbsp;</td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/log.asp?search=yes&searchField=groupTypeID2" class="linkMed"><img src="../images/system/icon_system_log_display.gif" width="18" height="18" border='0'></a>&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><a href="../admin/log.asp?search=yes&searchField=groupTypeID2" class="linkMed">View all 360 feedback groups</a><br>&nbsp;</td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="javascript:document.recordInfo.submit();" class="linkMed"><img src="../images/system/icon_system_log_display.gif" width="18" height="18" border='0'></a>&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><a href="javascript:document.recordInfo.submit();" class="linkMed">View the Group Log</a><br>All entries in the group code range of <%=lowGroup%> to <%=highGroup%> will be displayed in a framed page where the column headings do not move as the page is scrolled down or <a href="../admin/log_display_printable.asp" class="linkMed">one long page useful for printing is also available</a>.<br>&nbsp;</td>
  </tr>

<form method='post' name='recordInfo' id='recordInfo' action='../admin/log.asp'>
<input type='hidden' name='task' value='newRange'>
  <tr>
	<td align="right" valign="top">&nbsp;</td>
	<td colspan='<%=colSpan-1%>'>Display a new range of groups from <input class='editFormTextFormatShort' type='text' size='6' name='lowGroup' value='<%=lowGroup%>'> to <input class='editFormTextFormatShort' type='text' size='6' name='highGroup' value='<%=highGroup%>'>&nbsp;&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:document.recordInfo.submit();' class='linkMed'>Display This Range</a></td>
  </tr>
</form>
  
<form method="post" action="../admin/inventory.asp?search=yes&sortBy=groupCode" name="groupCodes" target="main">
<input type="hidden" name="searchField" value="groupCode">
  <tr>
	<td align="right" valign="top">&nbsp;</td>
	<td colspan='<%=colSpan-1%>'>Display all records in a single group: <input class='editFormTextFormatShort' type='text' size='6' name='searchText' value='<%=singleGroup%>'>&nbsp;&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:document.groupCodes.submit();' class='linkMed'>Display this group</a></td>
  </tr>
</form>

  <tr>
	<td colspan="<%=colSpan%>">&nbsp;</td>
  </tr>  
  <tr>
	<td align="right" valign="top"><a href="../admin/log_display_printable.asp" class="linkMed"><img src="../images/system/icon_system_log_display.gif" width="18" height="18" border='0'></a>&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><a href="../admin/log_display_printable.asp" class="linkMed">View the <i>printable</i> Group Log</a>&nbsp;&nbsp;<font class='fontSmall'>(The banner and content are on a single html page)</font><br>&nbsp;</td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/log_edit.asp?logID=0" class="linkMed"><img src="../images/system/icon_system_log_new.gif" width="18" height="18" border='0'></a>&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><a href="../admin/log_edit.asp?logID=0" class="linkMed">Add a new Group Log Entry</a><br>&nbsp;</td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/log.asp?search=yes&searchField=asiAllowed" class="linkMed"><img src="../images/system/icon_system_log_display.gif" width="18" height="18" border='0'></a>&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><a href="../admin/log.asp?search=yes&searchField=asiAllowed" class="linkMed">View all Groups allowed to use the ASI online</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/log.asp?search=yes&searchField=oasiAllowed" class="linkMed"><img src="../images/system/icon_system_log_display.gif" width="18" height="18" border='0'></a>&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><a href="../admin/log.asp?search=yes&searchField=oasiAllowed" class="linkMed">View all Groups allowed to use the OASI online</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/log.asp?search=yes&searchField=assetAllowed" class="linkMed"><img src="../images/system/icon_system_log_display.gif" width="18" height="18" border='0'></a>&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><a href="../admin/log.asp?search=yes&searchField=assetAllowed" class="linkMed">View all Groups allowed to use the ASSET online</a><br>&nbsp;</td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/log.asp?search=yes&searchField=resultsAccess" class="linkMed"><img src="../images/system/icon_system_log_display.gif" width="18" height="18" border='0'></a>&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><a href="../admin/log.asp?search=yes&searchField=resultsAccess" class="linkMed">View all Groups allowed to view their results online</a><br>&nbsp;</td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>


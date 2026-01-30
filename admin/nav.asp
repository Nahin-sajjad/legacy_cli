<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")


'	Expandable nav menu topic system
	newItem = Request.QueryString("ni")
	if newItem <> "" then session("menuTree") = session("menuTree") & newItem & ":"
	
	removeItem = Request.QueryString("ri")
	if removeItem <> "" then session("menuTree") = replace(session("menuTree"),":" & removeItem & ":",":")
	if removeItem <> "" then session("menuTree") = replace(session("menuTree"),":" & removeItem & ":",":")

'	+++++	Define page vars
	tableWidthNav = 190
	colSpanNav = 4
	

%>
<!--#include virtual='/ssi/dbconn.asp'-->
<html>
<head>
<title><%=application("baseTitle")%></title>
<script src="/Scripts/jquery/js/jquery-1.8.2.js"></script>
<script src="/Scripts/jQuery.Cookie/js.cookie.js"></script>
<script language="JavaScript">
<!--

	var button_go = new Image(); button_go.src = '../images/system/button_go.gif';
	var button_go_hover = new Image(); button_go_hover.src = '../images/system/button_go_hover.gif';
	
	var nav_ol = new Image ; nav_ol.src = 'images/nav_ol.gif';// ordered list
	var nav_ol_hover = new Image ; nav_ol_hover.src = 'images/nav_ol_hover.gif';
	
	var nav_ol_expand = new Image ; nav_ol_expand.src = 'images/nav_ol_expand.gif';
	var nav_ol_expand_hover = new Image ; nav_ol_expand_hover.src = 'images/nav_ol_expand_hover.gif';
	var nav_ol_expand_highlight = new Image ; nav_ol_expand_highlight.src = 'images/nav_ol_expand_highlight.gif';
	
	var nav_ol_retract = new Image ; nav_ol_retract.src = 'images/nav_ol_retract.gif';
	var nav_ol_retract_hover = new Image ; nav_ol_retract_hover.src = 'images/nav_ol_retract_hover.gif';
	var nav_ol_retract_highlight = new Image ; nav_ol_retract_highlight.src = 'images/nav_ol_retract_highlight.gif';
		
	var icon_overlay_graph_hover = new Image(34,18) ; icon_overlay_graph_hover.src = 'images/icon_overlay_graph_hover.gif';
	
	function validateOverlay() {
		var form = document.overlayRecords;
		if ( form.overlayRecord1.value.length == 0 || form.overlayRecord2.value.length == 0 ) {
			if ( confirm("Overlay graphs are created by drawing polar graphs for two different records on the same page. Any combination of records is allowed and individual (13R), organizational (13O), group composite (13G, 13M, 13F, 13GO, 13MO, 13FO), database composite (13C), and ASSET (13A) record types can be used. Press Cancel to enter ASI ID numbers into both boxes and try again or click OK to view more detailed instructions on creating overlay graphs.") ) { parent.main.location.href='../kb/menu_inventory.asp#overlayInfo'; }
			if ( form.overlayRecord2.value.length == 0 ) { form.overlayRecord2.focus(); }
			if ( form.overlayRecord1.value.length == 0 ) { form.overlayRecord1.focus(); }
			return;
			} else {
				form.submit();
				}
		} // validateOverlay()
			
//-->



</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.inputField1 { background-color: #eeeeee; font-family: arial, helvetica; font-size: 11px; width: 50px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.inputField2 { background-color: #eeeeee; font-family: arial, helvetica; font-size: 11px; width: 45px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.selectField { background-color: #eeeeee; font-family: arial, helvetica; font-size: 11px; width: 240px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	body{
		margin:0px;
		/* Permalink - use to edit and share this gradient: http://colorzilla.com/gradient-editor/#f0f9ff+0,cbebff+47 */
background: #f0f9ff; /* Old browsers */
background: -moz-linear-gradient(top,  #f0f9ff 0%, #cbebff 47%); /* FF3.6-15 */
background: -webkit-linear-gradient(top,  #f0f9ff 0%,#cbebff 47%); /* Chrome10-25,Safari5.1-6 */
background: linear-gradient(to bottom,  #f0f9ff 0%,#cbebff 47%); /* W3C, IE10+, FF16+, Chrome26+, Opera12+, Safari7+ */
filter: progid:DXImageTransform.Microsoft.gradient( startColorstr='#f0f9ff', endColorstr='#cbebff',GradientType=0 ); /* IE6-9 */

	}
</style>

</head>

<body onLoad="<%=onLoad%>">

<div style="margin: 0px 10px;">
<table width="220" cellspacing="0" cellpadding="0" border="0">
  <tr>
	<td><img src='../images/spacer.gif' width="3" height="1"></td>
	<td><img src='../images/spacer.gif' width="12" height="1"></td>
	<td><img src='../images/spacer.gif' width="12" height="1"></td>
	<td><img src='../images/spacer.gif' width="153" height="1"></td>
  </tr>
  <tr>
    <td class="fontSmall" colspan="<%=colSpanNav%>" align="middle"><font color="#000000"><%=session("adminFullName")%><br><%if not session("adminAccess") then Response.Write("group leader ")%> logged in. <a class="linkSmall" href="login.asp?task=logout" target="main">Log Out</a><br><%=now()%><br><img src="images/stats_spacer_black.gif" width="120" height="1"></td>
  </tr>
  <tr>
    <td colspan='<%=colSpanNav%>'><img src="../images/spacer.gif" width="10" height="4"></td>
  </tr><!--
  <tr>
	<td></td>
	<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navSearch"></td>
	<td colspan="2"><a class="nav" href="inventory.asp" target="main" onMouseOut="navSearch.src=nav_ol.src" onMouseOver="navSearch.src=nav_ol_hover.src">Search for Records</a></td>
  </tr>
  -->

  <form method="post" action="groups_display.asp?search=yes" name="menuGroupCode" target="main">
  <input type="hidden" name="searchField" value="groupCode">
  <tr>
	<td height='22'></td>
    <td colspan="3" align="right" style="padding-bottom:5px;"><font class="nav"><a href="../kb/glossary.asp?term=groupCode" class="nav" target="main">Group code</a>:&nbsp;</font><input class='inputField1' name="searchText" size="6" value='<%=session("menuGroupCode")%>'>&nbsp;<a href='javascript:document.menuGroupCode.submit();' onMouseOut='goButton1.src=button_go.src' onMouseOver='goButton1.src=button_go_hover.src'><img name='goButton1' src='../images/system/button_go.gif' width='20' height='15' border='0'></a>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td>
  </tr>
  </form>
    
  <form method="post" action="inventory.asp?search=yes&sortBy=ID" id="menuIdNum" name="menuIdNum" target="main">
  <input type="hidden" name="searchField" value="ID">
  <tr>
	<td height='22'></td>
    <td colspan="3" align="right" style="padding-bottom:5px;"><font class="nav"><a href="../kb/glossary.asp?term=recordID" class="nav" target="main">Record ID#</a>:&nbsp;</font><input class='inputField1' name="searchText" size="6" value='<%=session("menuIdNum")%>'>&nbsp;<a href="javascript:document.menuIdNum.submit();"  onMouseOut='goButton2.src=button_go.src' onMouseOver='goButton2.src=button_go_hover.src'><img name='goButton2' src='../images/system/button_go.gif' width='20' height='15' border='0'></a>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td>
  </tr>
  </form>
    
  <form method="post" action="inventory.asp?search=yes&amp;sortBy=fullName" id="menuFullName" name="menuFullName" target="main">
  <input type="hidden" name="searchField" value="fullName">
  <tr>
	<td height='22'></td>
    <td colspan="3" align="right"><font class="nav"><a href="../kb/glossary.asp?term=nameSearch" class="nav" target="main">Name</a>:&nbsp;</font><input class='inputField1' name="searchText" size="6" value='<%=session("menuFullName")%>'>&nbsp;<a href="javascript:document.menuFullName.submit();" onMouseOut='goButton3.src=button_go.src' onMouseOver='goButton3.src=button_go_hover.src'><img name='goButton3' src='../images/system/button_go.gif' width='20' height='15' border='0'></a>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td>
  </tr>
  </form>
  
  <tr>
    <td colspan="<%=colSpanNav%>"><img src="../images/spacer.gif" width="10" height="4"></td>
  </tr>
<%
	recentMenuText = "Recent Group Activity"
	recentMenuLink = "recent.asp"
	if session("adminAccess") then
%>

	  <!-- recent Inventory activity -->
		
<%'		else
'		recentMenuText = "Group " & session("groupCode") & " Activity"
'		recentMenuLink = "groups_display.asp?groupCode=" & session("groupCode")
	end if
%>
  <tr><!-- recent group activity -->
	<td></td>
	<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navRecent"></td>
	<td colspan="2"><a class="nav" href="<%=recentMenuLink%>" target="main" onMouseOut="navRecent.src=nav_ol.src" onMouseOver="navRecent.src=nav_ol_hover.src"><%=recentMenuText%></a></td>
  </tr>
  <tr><!-- open groups -->
	<td></td>
	<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navOpenGroups"></td>
	<td colspan="2"><a class="nav" href="groups_display_open.asp" target="main" onMouseOut="navOpenGroups.src=nav_ol.src" onMouseOver="navOpenGroups.src=nav_ol_hover.src">Open Groups</a></td>
  </tr>
  <tr><!-- Group Leaders -->
	<td></td>
	<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navLeaders"></td>
	<td colspan="2"><a class="nav" href="leaders.asp" target="main" onMouseOut="navLeaders.src=nav_ol.src" onMouseOver="navLeaders.src=nav_ol_hover.src">Group Leaders</a><a class="nav" href="leaders_edit.asp?ID=0" target="main"><img src="../images/system/icon_system_leaders_new.gif" width="12" height="12" border="0" alt="Add a new group leader"></a></td>
  </tr>

  <tr><!-- Group Leaders Select Menu-->
	<td></td>
	<td></td>
	<td colspan="2">
	<form action="groups_display_open.asp" method="post" style="margin:0px; padding:0px;">
	<%
'	display group leader select drop down menu
	response.write("<select class='editFormSelectFieldFormat' name='ID' id='groupLeaderSelect' style='width:170px;'>" & chr(10))
	Response.Write("<option value=''>- Select a Group Leader</option>" & chr(10))
	set rsDB = Server.CreateObject("ADODB.Recordset")
	SQL = "SELECT account.ID, account.firstName, account.lastName FROM records.account WHERE accountType=2 AND activeRecord=1 ORDER BY lastName"
	rsDB.open SQL, recordsConn, 0, 1
	while not rsDB.eof
		Response.Write("<option value='" & rsDB("ID") & "'")
		if cStr(ID) = cStr(rsDB("ID")) then Response.Write(" selected")
		Response.Write(">" & rsDB("lastName") & ", " & rsDB("firstName") & "</option>" & chr(10))
		rsDB.movenext
	wend
	rsDB.close
	Response.Write("</select>" & chr(10))
	Response.Write("<div style='height:10px; width:10px;display:inline;'><img class='pdfSpinner' src='/images/preloaders/ajax-loader.gif' style='display:none; width:10px; height:10px;'></div>" & chr(10))

	%>

	</form> 
	</td>
  </tr>

  <tr><!-- group log -->
	<td></td>
<%		if inStr(session("menuTree"),":2:") = 0 then ' menu not open	%>
			<td height='22' valign="bottom"><a target="nav" href="nav.asp?ni=2" onMouseOut="navLog.src=nav_ol_expand.src" onMouseOver="navLog.src=nav_ol_expand_highlight.src"><img src="images/nav_ol_expand.gif" width="12" height="20" border="0" name="navLog"></a></td>
			<td colspan="2"><a class="nav" target="main" href="../kb/menu_log.asp" onMouseOut="navLog.src=nav_ol_expand.src" onMouseOver="navLog.src=nav_ol_expand_hover.src">Group Log</a><a class="nav" href="log_edit.asp?logID=0" target="main"><img src="../images/system/icon_system_log_new.gif" width="12" height="12" border="0" alt="Add a new group"></a></td>
<%			else	%>
				<td height='22' valign="bottom"><a target="nav" href="nav.asp?ri=2" onMouseOut="navLog.src=nav_ol_retract.src" onMouseOver="navLog.src=nav_ol_retract_highlight.src"><img src="images/nav_ol_retract.gif" width="12" height="20" border="0" name="navLog"></a></td>
				<td colspan="2"><a class="nav" target="main" href="../kb/menu_log.asp" onMouseOut="navLog.src=nav_ol_retract.src" onMouseOver="navLog.src=nav_ol_retract_hover.src">Group Log</a><a class="nav" href="log_edit.asp?logID=0" target="main"><img src="../images/system/icon_system_log_new.gif" width="12" height="12" border="0" alt="Add a new group"></a></td>
<%		end if	%>

  </tr>
<%		if inStr(session("menuTree"),":2:") > 0 then	%>
		  <tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navViewLog"></td>
			<td><a class="nav" href="log.asp" target="main" onMouseOut="navViewLog.src=nav_ol.src" onMouseOver="navViewLog.src=nav_ol_hover.src">View Group Log</a></td>
		  </tr>
		  <tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navViewPrintableLog"></td>
			<td><a class="nav" href="log_display_printable.asp" target="main" onMouseOut="navViewPrintableLog.src=nav_ol.src" onMouseOver="navViewPrintableLog.src=nav_ol_hover.src">View Printable Log</a></td>
		  </tr>
		  <tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navViewClosed"></td>
			<td><a class="nav" href="log.asp?search=yes&searchField=closedGroupsRecent" target="main" onMouseOut="navViewClosed.src=nav_ol.src" onMouseOver="navViewClosed.src=nav_ol_hover.src">Recently Closed Groups</a></td>
		  </tr>
		  <tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navViewAdmin"></td>
			<td><a class="nav" href="log.asp?search=yes&searchField=adminGroups" target="main" onMouseOut="navViewAdmin.src=nav_ol.src" onMouseOver="navViewAdmin.src=nav_ol_hover.src">View Admin Groups</a></td>
		  </tr>
		  <tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navAddGroup"></td>
			<td><a class="nav" href="log_edit.asp?logID=0" target="main" onMouseOut="navAddGroup.src=nav_ol.src" onMouseOver="navAddGroup.src=nav_ol_hover.src">Add A New Group</a></td>
		  </tr>
		  <tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navActiveGroup"></td>
			<td><a class="nav" href="../admin/log.asp?search=yes&searchField=asiAllowed" target="main" onMouseOut="navActiveGroup.src=nav_ol.src" onMouseOver="navActiveGroup.src=nav_ol_hover.src">Online Access Active</a></td>
		  </tr>
		  <tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navResultsAccessGroup"></td>
			<td><a class="nav" href="../admin/log.asp?search=yes&searchField=resultsAccess" target="main" onMouseOut="navResultsAccessGroup.src=nav_ol.src" onMouseOver="navResultsAccessGroup.src=nav_ol_hover.src">Online Results Active</a></td>
		  </tr>
<%		end if	%>

	  <tr><!-- spacer -->
		<td></td>
		<td height='6' colspan='3'><img src="../images/spacer.gif" width="2" height="6"></td>
	  </tr>
	  <tr><!-- recent Inventory activity -->
		<td></td>
		<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navRecentI"></td>
		<td colspan="2"><a class="nav" href="recent_inventory.asp" target="main" onMouseOut="navRecentI.src=nav_ol.src" onMouseOver="navRecentI.src=nav_ol_hover.src">Recent Inventory Activity</a></td>
	  </tr>
  <tr><!-- Inventories -->
	<td></td>
<%		if inStr(session("menuTree"),":1:") = 0 then ' menu not open	%>
			<td height='22' valign="bottom"><a target="nav" href="nav.asp?ni=1" onMouseOut="navRecords.src=nav_ol_expand.src" onMouseOver="navRecords.src=nav_ol_expand_highlight.src"><img src="images/nav_ol_expand.gif" width="12" height="20" border="0" name="navRecords"></a></td>
			<td colspan="2"><a class="nav" target="main" href="../kb/menu_inventory.asp" onMouseOut="navRecords.src=nav_ol_expand.src" onMouseOver="navRecords.src=nav_ol_expand_hover.src">L-BL Inventories</a><a class="nav" href="inventory_edit.asp?ID=0" target="main"><img src="../images/system/icon_system_asi_new.gif" width="12" height="12" border="0" alt="Add a new ASI"></a>&nbsp;</td>
<%			else	%>
				<td height='22' valign="bottom"><a target="nav" href="nav.asp?ri=1" onMouseOut="navRecords.src=nav_ol_retract.src" onMouseOver="navRecords.src=nav_ol_retract_highlight.src"><img src="images/nav_ol_retract.gif" width="12" height="20" border="0" name="navRecords"></a></td>
				<td colspan="2"><a class="nav" target="main" href="../kb/menu_inventory.asp" onMouseOut="navRecords.src=nav_ol_retract.src" onMouseOver="navRecords.src=nav_ol_retract_hover.src">L-BL Inventories</a><a class="nav" href="inventory_edit.asp?ID=0" target="main"><img src="../images/system/icon_system_asi_new.gif" width="12" height="12" border="0" alt="Add a new ASI"></a>&nbsp;</td>
<%		end if	%>

  </tr>
<%		if inStr(session("menuTree"),":1:") > 0 then	%>
		  
		  <tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navRecordsDisplay"></td>
			<td><a class="nav" href="inventory.asp?search=yes&searchField=blank" target="main" onMouseOut="navRecordsDisplay.src=nav_ol.src" onMouseOver="navRecordsDisplay.src=nav_ol_hover.src">View and Search</a></td>
		  </tr>		  
		  <tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navRecordsNewASI"></td>
			<td><a class="nav" href="inventory_edit.asp?ID=0&lblVersion=13R" target="main" onMouseOut="navRecordsNewASI.src=nav_ol.src" onMouseOver="navRecordsNewASI.src=nav_ol_hover.src">Add A New ASI</a></td>
		  </tr>
		  <tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navRecordsNewOASI"></td>
			<td><a class="nav" href="inventory_edit.asp?ID=0&lblVersion=13O" target="main" onMouseOut="navRecordsNewOASI.src=nav_ol.src" onMouseOver="navRecordsNewOASI.src=nav_ol_hover.src">Add A New OASI</a></td>
		  </tr>
		  <tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navRecordsNewASI"></td>
			<td><a class="nav" href="inventory_edit.asp?ID=0&lblVersion=13AR" target="main" onMouseOut="navRecordsNewASI.src=nav_ol.src" onMouseOver="navRecordsNewASI.src=nav_ol_hover.src">Add A New Asp-ASI</a></td>
		  </tr>
		  <tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navRecordsNewOASI"></td>
			<td><a class="nav" href="inventory_edit.asp?ID=0&lblVersion=13AO" target="main" onMouseOut="navRecordsNewOASI.src=nav_ol.src" onMouseOver="navRecordsNewOASI.src=nav_ol_hover.src">Add A New Asp-OASI</a></td>
		  </tr>
		  <tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navRecordsNewASSET"></td>
			<td><a class="nav" href="asset_edit.asp?ID=0&lblversion=13A" target="main" onMouseOut="navRecordsNewASSET.src=nav_ol.src" onMouseOver="navRecordsNewASSET.src=nav_ol_hover.src">Add A New ASSET</a></td>
		  </tr>
		  <tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navRecordsNewASSET"></td>
			<td><a class="nav" href="asset_edit.asp?ID=0&lblversion=13PA" target="main" onMouseOut="navRecordsNewASSET.src=nav_ol.src" onMouseOver="navRecordsNewASSET.src=nav_ol_hover.src">Add A New Position ASSET</a></td>
		  </tr>
		  <tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navRecordsNewASSET"></td>
			<td><a class="nav" href="asset_edit.asp?ID=0&lblversion=13TA" target="main" onMouseOut="navRecordsNewASSET.src=nav_ol.src" onMouseOver="navRecordsNewASSET.src=nav_ol_hover.src">Add A New Task ASSET</a></td>
		  </tr>
 		  <tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navRecordsNewASI360M"></td>
			<td><a class="nav" href="inventory_edit.asp?ID=0&lblVersion=13EM" target="main" onMouseOut="navRecordsNewASI360M.src=nav_ol.src" onMouseOver="navRecordsNewASI360M.src=nav_ol_hover.src">Add A New ASI Male 360°</a></td>
		  </tr>
 		  <tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navRecordsNewASI360F"></td>
			<td><a class="nav" href="inventory_edit.asp?ID=0&lblVersion=13EF" target="main" onMouseOut="navRecordsNewASI360F.src=nav_ol.src" onMouseOver="navRecordsNewASI360F.src=nav_ol_hover.src">Add A New ASI Female 360°</a></td>
		  </tr>
 		  <tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navRecordsNewASI360AM"></td>
			<td><a class="nav" href="inventory_edit.asp?ID=0&lblVersion=13AEM" target="main" onMouseOut="navRecordsNewASI360AM.src=nav_ol.src" onMouseOver="navRecordsNewASI360AM.src=nav_ol_hover.src">Add Asp-ASI Male 360°</a></td>
		  </tr>
 		  <tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navRecordsNewASI360AF"></td>
			<td><a class="nav" href="inventory_edit.asp?ID=0&lblVersion=13AEF" target="main" onMouseOut="navRecordsNewASI360AF.src=nav_ol.src" onMouseOver="navRecordsNewASI360AF.src=nav_ol_hover.src">Add Asp-ASI Female 360°</a></td>
		  </tr>
 
<%		end if	%>
  <tr><!-- spacer -->
	<td></td>
	<td height='6' colspan='3'><img src="../images/spacer.gif" width="2" height="6"></td>
  </tr>
  <tr><!-- Composites -->
	<td></td>
<%		if inStr(session("menuTree"),":3:") = 0 then ' menu not open	%>
			<td height='22' valign="bottom"><a target="nav" href="nav.asp?ni=3" onMouseOut="navComp.src=nav_ol_expand.src" onMouseOver="navComp.src=nav_ol_expand_highlight.src"><img src="images/nav_ol_expand.gif" width="12" height="20" border="0" name="navComp"></a></td>
			<td colspan="2"><a class="nav" target="main" href="../kb/menu_composites.asp" onMouseOut="navComp.src=nav_ol_expand.src" onMouseOver="navComp.src=nav_ol_expand_hover.src">Composites</a></td>
<%			else	%>
				<td height='22' valign="bottom"><a target="nav" href="nav.asp?ri=3" onMouseOut="navComp.src=nav_ol_retract.src" onMouseOver="navComp.src=nav_ol_retract_highlight.src"><img src="images/nav_ol_retract.gif" width="12" height="20" border="0" name="navComp"></a></td>
				<td colspan="2"><a class="nav" target="main" href="../kb/menu_composites.asp" onMouseOut="navComp.src=nav_ol_retract.src" onMouseOver="navComp.src=nav_ol_retract_hover.src">Composites</a></td>
<%		end if	%>

  </tr>
<%		if inStr(session("menuTree"),":3:") > 0 then	' composites_group.asp%>
		  <tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navGroupComp"></td>
			<td><a class="nav" href="../kb/menu_composites.asp" target="main" onMouseOut="navGroupComp.src=nav_ol.src" onMouseOver="navGroupComp.src=nav_ol_hover.src">Group Composites</a></td>
		  </tr>
		  <tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navDBComp"></td>
			<td><a class="nav" href="composites_db.asp" target="main" onMouseOut="navDBComp.src=nav_ol.src" onMouseOver="navDBComp.src=nav_ol_hover.src">Database Composites</a></td>
		  </tr>
		  <tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navDBCompNew"></td>
			<td><a class="nav" href="composites_db_edit.asp?compositeID=0" target="main" onMouseOut="navDBCompNew.src=nav_ol.src" onMouseOver="navDBCompNew.src=nav_ol_hover.src">Build A New DB Comp.</a></td>
		  </tr>
<%		end if	%>
  
<!--
  <tr>
	<td></td>
	<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navGraphs"></td>
	<td colspan="2"><a class="nav" href="../kb/menu_graphs.asp" target="main" onMouseOut="navGraphs.src=nav_ol.src" onMouseOver="navGraphs.src=nav_ol_hover.src">Graphs</a></td>
  </tr>-->

<form method="post" action="../tools/graph_setup_overlay.asp?navForm=yes" target="main" id="overlayRecords" name="overlayRecords">
  <tr>
	<td></td>
	<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navOverlay"></td>
	<td colspan="2"><a class="nav" href="../kb/menu_graphs.asp" target="main" onMouseOut="navOverlay.src=nav_ol.src" onMouseOver="navOverlay.src=nav_ol_hover.src">Overlay Graphs</a></td>
  </tr>
  <tr>
	<td></td>
	<td></td>
	<td colspan="2" height="20" valign="bottom" class="fontSmall" align="center"><input class='inputField2' type="text" name="overlayRecord1" value='<%=session("overlayRecord1")%>' size="4">&amp;<input class='inputField2' type="text" name="overlayRecord2" value='<%=session("overlayRecord2")%>' size="4">&nbsp;<a href="javascript:validateOverlay();" class="nav" onMouseOver='overlayGraph.src=icon_overlay_graph_hover.src' onMouseOut="overlayGraph.src='images/icon_overlay_graph.gif'"><img name='overlayGraph' src='images/icon_overlay_graph.gif' width='34' height='18' border='0' valign="bottom"></a>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td>
  </tr>
</form>
  <tr><!-- spacer -->
	<td></td>
	<td height='6' colspan='3'><img src="../images/spacer.gif" width="2" height="6"></td>
  </tr>

    <tr><!-- Knowledge base -->
	<td></td>
<%		if inStr(session("menuTree"),":4:") = 0 then ' menu not open	%>
			<td height='22' valign="bottom"><a target="nav" href="nav.asp?ni=4" onMouseOut="navKB.src=nav_ol_expand.src" onMouseOver="navKB.src=nav_ol_expand_highlight.src"><img src="images/nav_ol_expand.gif" width="12" height="20" border="0" name="navKB"></a></td>
			<td colspan="2"><a class="nav" target="main" href="../kb/menu_kb.asp" onMouseOut="navKB.src=nav_ol_expand.src" onMouseOver="navKB.src=nav_ol_expand_hover.src">Knowledge Base</a></td>
<%			else	%>
				<td height='22' valign="bottom"><a target="nav" href="nav.asp?ri=4" onMouseOut="navKB.src=nav_ol_retract.src" onMouseOver="navKB.src=nav_ol_retract_highlight.src"><img src="images/nav_ol_retract.gif" width="12" height="20" border="0" name="navKB"></a></td>
				<td colspan="2"><a class="nav" target="main" href="../kb/menu_kb.asp" onMouseOut="navKB.src=nav_ol_retract.src" onMouseOver="navKB.src=nav_ol_retract_hover.src">Knowledge Base</a></td>
<%		end if	%>
  </tr>
<%		if inStr(session("menuTree"),":4:") > 0 then	%>
		<tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navSearchKB"></td>
			<td colspan="2"><a class="nav" href="../kb/menu_search.asp" target="main" onMouseOut="navSearchKB.src=nav_ol.src" onMouseOver="navSearchKB.src=nav_ol_hover.src">Search the KB</a></td>
		</tr>
		<tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navHelp"></td>
			<td colspan="2"><a class="nav" href="../kb/faq.asp" target="main" onMouseOut="navHelp.src=nav_ol.src" onMouseOver="navHelp.src=nav_ol_hover.src">FAQ's</a></td>
		</tr>
		<tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navGlossary"></td>
			<td colspan="2"><a class="nav" href="../kb/glossary.asp" target="main" onMouseOut="navGlossary.src=nav_ol.src" onMouseOver="navGlossary.src=nav_ol_hover.src">Glossary</a></td>
		</tr>
		<tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navCodes"></td>
			<td colspan="2"><a class="nav" href="../kb/codes_menu.asp" target="main" onMouseOut="navCodes.src=nav_ol.src" onMouseOver="navCodes.src=nav_ol_hover.src">ASI Codes</a></td>
		</tr>
		<tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navDocuments"></td>
			<td colspan="2"><a class="nav" href="../kb/documents.asp" target="main" onMouseOut="navDocuments.src=nav_ol.src" onMouseOver="navDocuments.src=nav_ol_hover.src">ASI Documents</a><a class="nav" href="../kb/documents_edit.asp?ID=0" target="main"><img src="../images/system/icon_new.gif" width="12" height="12" border="0" alt="Add a new ASI document"></a></td>
		</tr>
		<tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navHistory"></td>
			<td colspan="2"><a class="nav" href="../kb/history.asp" target="main" onMouseOut="navHistory.src=nav_ol.src" onMouseOver="navHistory.src=nav_ol_hover.src">Upgrade History</a><a class="nav" href="../kb/history_edit.asp?ID=0" target="main"><img src="../images/system/icon_new.gif" width="12" height="12" border="0" alt="Add a new history update"></a></td>
		</tr>
		<tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navOverview"></td>
			<td colspan="2"><a class="nav" href="../documents/website_setup.asp" target="main" onMouseOut="navOverview.src=nav_ol.src" onMouseOver="navOverview.src=nav_ol_hover.src">Website Setup</a></td>
		</tr>
<%		end if	%>
		  
  <tr>
	<td></td>
	<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navOrders"></td>
	<td colspan="2"><a class="nav" href="orders.asp" target="main" onMouseOut="navOrders.src=nav_ol.src" onMouseOver="navOrders.src=nav_ol_hover.src">Invoices & Orders</a></td>
  </tr>
  <tr>
	<td></td>
	<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navLeads"></td>
	<td colspan="2"><a class="nav" href="leads.asp" target="main" onMouseOut="navLeads.src=nav_ol.src" onMouseOver="navLeads.src=nav_ol_hover.src">New Group Requests</a></td>
  </tr>
  <tr>
	<td></td>
	<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navEmails"></td>
	<td colspan="2"><a class="nav" href="emails.asp" target="main" onMouseOut="navEmails.src=nav_ol.src" onMouseOver="navEmails.src=nav_ol_hover.src">System Emails</a></td>
  </tr>
  <tr>
	<td></td>
	<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navReports"></td>
	<td colspan="2"><a class="nav" href="reports.asp" target="main" onMouseOut="navReports.src=nav_ol.src" onMouseOver="navReports.src=nav_ol_hover.src">Reports</a></td>
  </tr>
  <tr><!-- spacer -->
	<td></td>
	<td height='6' colspan='3'><img src="../images/spacer.gif" width="2" height="6"></td>
  </tr>
  <!-- customers --><!--
  <tr>
	<td></td>
	<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navCustomers"></td>
	<td colspan="2"><a class="nav" href="customers.asp" target="main" onMouseOut="navCustomers.src=nav_ol.src" onMouseOver="navCustomers.src=nav_ol_hover.src">Customers</a><a class="nav" href="customers_edit.asp?ID=0" target="main"><img src="../images/system/icon_system_customers_new.gif" width="12" height="12" border="0" alt="Add a new customers"></a></td>
  </tr>-->
  <tr>
	<td></td>
	<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navSettings"></td>
	<td colspan="2"><a class="nav" href="settings.asp" target="main" onMouseOut="navSettings.src=nav_ol.src" onMouseOver="navSettings.src=nav_ol_hover.src">Settings</a></td>
  </tr>
  <tr>
	<td></td>
	<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navProducts"></td>
	<td colspan="2"><a class="nav" href="products.asp" target="main" onMouseOut="navProducts.src=nav_ol.src" onMouseOver="navProducts.src=nav_ol_hover.src">Products</a></td>
  </tr>
  <tr>
	<td></td>
	<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navTools"></td>
	<td colspan="2"><a class="nav" href="tools.asp" target="main" onMouseOut="navTools.src=nav_ol.src" onMouseOver="navTools.src=nav_ol_hover.src">Tools</a></td>
  </tr>
  <tr><!-- spacer -->
	<td></td>
	<td height='6' colspan='3'><img src="../images/spacer.gif" width="2" height="6"></td>
  </tr>
  <tr>
	<td></td>
	<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navHome"></td>
	<td colspan="2"><a class="nav" href="../index.asp" target="main" onMouseOut="navHome.src=nav_ol.src" onMouseOver="navHome.src=nav_ol_hover.src">Home Page</a></td>
  </tr><!-- Main site links -->
  <!--
  <tr>
	<td></td>
<%		if inStr(session("menuTree"),":5:") = 0 then ' menu not open	%>
			<td height='22' valign="bottom"><a target="nav" href="nav.asp?ni=5" onMouseOut="navSiteLinks.src=nav_ol_expand.src" onMouseOver="navSiteLinks.src=nav_ol_expand_highlight.src"><img src="images/nav_ol_expand.gif" width="12" height="20" border="0" name="navSiteLinks"></a></td>
			<td colspan="2"><a class="nav" target="main" href="../kb/menu_main_site.asp" onMouseOut="navSiteLinks.src=nav_ol_expand.src" onMouseOver="navSiteLinks.src=nav_ol_expand_hover.src">Main Site Links</a></td>
<%			else	%>
				<td height='22' valign="bottom"><a target="nav" href="nav.asp?ri=5" onMouseOut="navSiteLinks.src=nav_ol_retract.src" onMouseOver="navSiteLinks.src=nav_ol_retract_highlight.src"><img src="images/nav_ol_retract.gif" width="12" height="20" border="0" name="navSiteLinks"></a></td>
				<td colspan="2"><a class="nav" target="main" href="../kb/menu_main_site.asp" onMouseOut="navSiteLinks.src=nav_ol_retract.src" onMouseOver="navSiteLinks.src=nav_ol_retract_hover.src">Main Site Links</a></td>
<%		end if	%>

  </tr>
<%		if inStr(session("menuTree"),":5:") > 0 then	%>
		<tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navHome"></td>
			<td colspan="2"><a class="nav" href="../index.asp" target="_parent" onMouseOut="navHome.src=nav_ol.src" onMouseOver="navHome.src=nav_ol_hover.src">Home Page</a></td>
		</tr>
		<tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navBasic"></td>
			<td colspan="2"><a class="nav" href="stats.asp" target="main" onMouseOut="navBasic.src=nav_ol.src" onMouseOver="navBasic.src=nav_ol_hover.src">Web Visitor Stats</a></td>
		</tr>
		<tr>
			<td colspan="2"></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navStats"></td>
			<td colspan="2"><a class="nav" href="http://smarterstats2.webcontrolcenter.com/Login.aspx" target="_blank" onMouseOut="navStats.src=nav_ol.src" onMouseOver="navStats.src=nav_ol_hover.src">Smarter Stats</a></td>
		</tr>
		<tr>
			<td colspan="4" align="center" class="fontSmall">Server ID: 1156<br>Username: website<br>Password: stats</td>
		</tr>
<%		end if

		if session("adminAccess") and ( not isNull(session("groupCode")) or session("groupCode") = "0" ) then
%>
		<tr>
			<td></td>
			<td height='22' valign="bottom"><img src="images/nav_ol.gif" width="12" height="20" border="0" name="navViewGroup"></td>
			<td colspan="2"><a class="nav" href="groups_display.asp?groupCode=<%=session("groupCode")%>" target="main" onMouseOut="navViewGroup.src=nav_ol.src" onMouseOver="navViewGroup.src=nav_ol_hover.src">Linked To Group <%=session("groupCode")%></a></td>
		</tr>
<%
		end if
%>-->
</table>
</div>
<!-- end nav -->
<script type="text/javascript">
$(document).ready(function() {

    var body = $("body", top.frames["main"].document);

    //body.css("display", "none").fadeIn(2000);

	$("#groupLeaderSelect").change(function(event) {
    	//var selected = $(this).val();
   		event.preventDefault();
   		//alert(selected);
   		var selected = $(this).val();
   		body.fadeOut(2000, redirectPage(selected));
   		$( ".pdfSpinner" ).show();

		var i = 0;
		var varToCheck = ("Yes");
		do {
				var pageLoadComplete = setInterval(function() {
					if ( Cookies.get('pageLoadComplete') == varToCheck ) {
						clearInterval(pageLoadComplete);
						$( ".pdfSpinner" ).hide();
						Cookies.set('pageLoadComplete', 'No'); //reset cookie
			          }

				}, 1000);
				i = 10;
			}
		while (i <= 0);

	});



    function redirectPage(selected) {
        top.frames["main"].location = "leaders_edit.asp?ID=" + selected;
    }
});


</script>
<%
startDate = dateSerial(year(date()),month(date()),day(date())-weekday(date())+1-7) ' (Sunday - Saturday) as default
		endDate = dateSerial(year(date()),month(date()),day(date())-weekday(date())+7-7)
%>
startDate
<%=startDate%>
endDate
<%=endDate%>
</body>
</html>
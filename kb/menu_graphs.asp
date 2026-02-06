<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("../login.asp?task=logout")

'	+++++	Define page vars
	frameName = "asi"
	tableWidth = 600
	colSpan = 4
	
	pageTitle = "Overlay Graphs"
	
'	Prepare status message if needed
'	select case Request.QueryString("msgCode")
'		case "1"
'			msgText = "<font color='#990000'>A record with ID# " & Request.QueryString("idNum") & "  could not be found.</font><br>&nbsp;<br>Please look for the correct record number and try to create the graph again.<br>&nbsp;"
'		case "2"
'			msgText = "<font color='#990000'>A record with ID# " & Request.QueryString("idNum") & "  could not be found.</font><br>&nbsp;<br>Please look for the correct record number and try to create the overlay graph again.<br>&nbsp;"
'		case else
'			msgText = ""
'	end select
	
	pageIconHtml = "<img src='../images/system/icon_system_asi.gif' width='18' height='18' border='0'>"
	pageIconHtml = pageIconHtml & "<img src='../images/system/icon_system_oasi.gif' width='18' height='18' border='0'>"
	pageIconHtml = pageIconHtml & "<img src='../images/system/icon_system_asset.gif' width='18' height='18' border='0'>"
	pageIconHtml = pageIconHtml & "<img src='../images/system/icon_system_composites_group.gif' width='18' height='18' border='0'>"
	
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">
	
</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align="center"><center>
<table class='tableStyle2a' border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
    <td width="20"><img src="../images/spacer.gif" width="20" height="1"></td><!--  -->
	<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td><!--  -->
	<td width="<%=tableWidth-120%>"><img src="../images/spacer.gif" width="<%=tableWidth-120%>" height="1"></td><!--  -->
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
	<td colspan="<%=colSpan%>" valign="top" align="center"><%if msgText <> "" then Response.Write("<img src='../images/system/icon_check.gif'>&nbsp;" & msgText & "<br>&nbsp;</td>") %></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/nav.asp?ni=1" target="nav" name="overlayInfo"><img src="../images/system/icon_system_overlay.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/nav.asp?ni=1" target="nav" class="linkMed">Overlay Graphs</a> are created by drawing the polar graph for one record then drawing the polar graph for a second record on top of the first.  Any combination of records is allowed when creating the overlay graph and individual (ASI or 13R), organizational (OASI or 13O), group composite (13G, 13M, 13F, 13GO, 13MO, 13FO), database composite (13C), and ASSET (13A) record types can be used.
	<ul><li>Enter the <a href="glossary.asp?term=recordID" class="linkMed">record ID#'s</a> for the records you would like to overlay in the two fields under the '<a href="../admin/nav.asp?ni=1" target="nav" class="linkMed">Overlay graphs</a>' heading in the 'L-BL Inventories' <a href="glossary.asp?term=subMenu" class="linkMed">sub-menu</a> area of the <a href="glossary.asp?term=navMenu" class="linkMed">navigation menu</a>.</li>
	<li>Click on the '<a href="../admin/nav.asp?ni=1" target="nav" class="linkMed">Overlay graphs</a>' heading or the overlay graph icon<br>to create the overlay graph.</li>
	<li>Use the <a href="glossary.asp?term=asiID" class="linkMed">ASI ID#</a> for ASI, OASI, and group composite records. Ex: 1234, 1567 &amp; 3456.</li>
	<li>Use the <a href="glossary.asp?term=dbID" class="linkMed">db ID#</a> for database composite records. Ex 23C.<br>Make sure to add the 'C' for database composite records.</li>
	<li>Use the <a href="glossary.asp?term=assetID" class="linkMed">ASSET ID#</a> for ASSET Inventories. Ex: 12A.<br>Make sure to add the 'A' for ASSET Inventories.</li>
	<li>To overlay an ASSET with a database composite enter 12A &amp; 23C for example.</li>
	<li>The first entry (12A) will graph in blue and the second (23C) in grey.</li>
	<li>Two individual (13R's) inventories, an individual and an organization (13R &amp; 13O).</li>
	</td>
  </tr>
  <tr>
	<td colspan='<%=colspan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>


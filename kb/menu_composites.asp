<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("../login.asp?task=logout")

'	+++++	Define page vars
	tableWidth = 600
	colSpan = 3
	
	pageTitle = "Composites"
	
	pageIconHtml = "<img src='../images/system/icon_system_composites_group.gif' width='18' height='18' border='0'>"
	pageIconHtml = pageIconHtml & "<img src='../images/system/icon_system_composites_db.gif' width='18' height='18' border='0'>"
	
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background="../images/background.gif" bgproperties="fixed" leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align="center"><center>
<table class="tableStyle2a" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
    <td width="20"><img src="../images/spacer.gif" width="20" height="1"></td><!--  -->
	<td width="<%=tableWidth-100%>"><img src="../images/spacer.gif" width="<%=tableWidth-100%>" height="1"></td><!--  -->
	<td width="80"><img src="../images/spacer.gif" width="80" height="1"></td><!--  -->
  </tr>
  <tr class="heading1">
    <td class="tableStyle2aDiv" colspan="<%=colSpan-1%>" height="26"><%=pageTitle%></td>
    <td class="tableStyle2aDiv" align="right"><%=pageIconHtml%></td>
  </tr>
  <tr>
	<td colspan="<%=colspan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">The nine style score and cumulative mean values from more than one Inventory record can be averaged together and this type of record is called a composite. ASI or OASI Inventories can be selected by different criteria and the computer will mathematically calculate the new composite record.<br>&nbsp;</td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/composites_group.asp" class="linkMed"><img src="../images/system/icon_system_composites_group.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/composites_group.asp" class="linkMed"></a><b>Group Composites</b> are created by averaging the records from an entire single group.  Composite sets for both ASI (13R) and OASI (13O) records can be created as long as ASI and OASI records exist for that group. Three types of group composites are created; one for males (13M &amp; 13MO), a second for females (13F &amp; 13FO) and a third for the males and females combined (13G &amp; 13GO). Group composite records are referenced by the group code and the letter portion of the <a href="../kb/codes.asp?task=codebook" class="linkMed">L-BL version code<a> (13M, 13F, 13G, 13MO, 13FO or 13GO). Examples: 9999G is the group 9999 ASI group composite and 447MO is the group 447 OASI male group composite.
	<br>&nbsp;<br>Group composite records are automatically calculated 'on-the-fly' as needed and not actually saved in any database.  As new records are added to a group they will be immediately included in all group composites. Standard deviation values for group composites are also calculated 'on-the-fly' as needed.  Information about group composites and links to display group composite graphs are displayed on the group display page.<br>&nbsp;</td>
  </tr>

  <tr>
	<td align="right" valign="top"><a href="../admin/composites_db.asp" class="linkMed"><img src="../images/system/icon_system_composites_db.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/composites_db.asp" class="linkMed">Database Composites</a> are created by averaging the records from a group of ASI (13R) or OASI (13O) records based on specific criteria an ASI administrator can determine.<br>
	Database composite records are assigned an ID# (not the same as the ASI ID#'s), given the L-BL version code 13C and saved in a separate database table. Ex: 13C.<br>
	Building a database composite without selecting any build criteria will create a composite from the entire database and takes about 15 minutes.  This database composite, <a href="../admin/composites_db_edit.asp?compositeID=23" class="linkMed">23C</a>, has already been created.<br><a href="../admin/composites_db_edit.asp?compositeID=0" class="linkMed"><img src="../images/system/icon_system_composites_db_new.gif" border="0">&nbsp;Click here to build a new database composite</a>.<br>&nbsp;</td>
  </tr>



</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>

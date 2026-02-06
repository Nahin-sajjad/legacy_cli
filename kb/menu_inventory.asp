<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("../login.asp?task=logout")

'	+++++	Define page vars
	tableWidth = 600
	colSpan = 4
	
	pageTitle = "L-BL Inventories"
	
'	Prepare status message if needed
	select case Request.QueryString("msgCode")
		case "1"
			msgText = "<font color='#990000'>A record with ID# " & Request.QueryString("idNum") & "  could not be found.</font><br>&nbsp;<br>Please look for the correct record number and try to create the graph again.<br>&nbsp;"
		case "2"
			msgText = "<font color='#990000'>A record with ID# " & Request.QueryString("idNum") & "  could not be found.</font><br>&nbsp;<br>Please look for the correct record number and try to create the overlay graph again.<br>&nbsp;"
		case else
			msgText = ""
	end select
	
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
	<td colspan="<%=colSpan%>"><a class="linkMed" href="../admin/inventory.asp?search=yes&searchField=blank">View and Search</a> for Inventories using an ASI ID#, Group Code, or Users Name.<br>These links will display a specific Inventory Type:</td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/inventory.asp?search=yes&searchFilter=13R" target="main"><img src="../images/system/icon_system_asi.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/inventory.asp?search=yes&searchFilter=13R" class="linkMed">View L-BL ASI Inventories</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/inventory.asp?search=yes&searchFilter=13O" target="main"><img src="../images/system/icon_system_oasi.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/inventory.asp?search=yes&searchFilter=13O" class="linkMed">View L-BL OASI Inventories</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/inventory.asp?search=yes&searchFilter=13AR" target="main"><img src="../images/system/icon_system_asi.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/inventory.asp?search=yes&searchFilter=13AR" class="linkMed">View L-BL Aspirational ASI Inventories</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/inventory.asp?search=yes&searchFilter=13AO" target="main"><img src="../images/system/icon_system_oasi.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/inventory.asp?search=yes&searchFilter=13AO" class="linkMed">View L-BL Aspirational OASI Inventories</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/inventory.asp?search=yes&searchFilter=13A" target="main"><img src="../images/system/icon_system_asset.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/inventory.asp?search=yes&searchFilter=13A" class="linkMed">View L-BL ASSET Inventories</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/inventory.asp?search=yes&searchFilter=13PA" target="main"><img src="../images/system/icon_system_asset.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/inventory.asp?search=yes&searchFilter=13PA" class="linkMed">View L-BL Position ASSET Inventories</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/inventory.asp?search=yes&searchFilter=13TA" target="main"><img src="../images/system/icon_system_asset.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/inventory.asp?search=yes&searchFilter=13TA" class="linkMed">View L-BL Task ASSET Inventories</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/inventory.asp?search=yes&searchFilter=13EM" target="main"><img src="../images/system/icon_system_evaluator.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/inventory.asp?search=yes&searchFilter=13EM" class="linkMed">View L-BL Male ASI 360° Inventories</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/inventory.asp?search=yes&searchFilter=13EF" target="main"><img src="../images/system/icon_system_evaluator.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/inventory.asp?search=yes&searchFilter=13EF" class="linkMed">View L-BL Female ASI 360° Inventories</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/inventory.asp?search=yes&searchFilter=13AEM" target="main"><img src="../images/system/icon_system_a-evaluator.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/inventory.asp?search=yes&searchFilter=13AEM" class="linkMed">View L-BL Aspirational Male ASI 360° Inventories</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/inventory.asp?search=yes&searchFilter=13AEF" target="main"><img src="../images/system/icon_system_a-evaluator.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/inventory.asp?search=yes&searchFilter=13AEF" class="linkMed">View L-BL Aspirational Female ASI 360° Inventories</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/composites_group.asp?search=yes&searchField=composites" target="main"><img src="../images/system/icon_system_composites_group.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/composites_group.asp?search=yes&searchField=composites" class="linkMed">View COMPOSITE Inventories created by the system</a></td>
  </tr>
  <tr>
	<td colspan='<%=colspan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">Data can be manually entered for new ASI Individual (13R), OASI Irganizational (13O), and ASSET situational Inventories directly through the ASI Administrative Area.  <b>A group code and the nine style scores and cumulative mean are required to submit an Inventory.</b><br>Section 2 data can be input as the 45 raw question scores entered in a series or the 9 calculated style scores and cumulative mean.<br>Section 3 demographic data can also be entered but is not required.</td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/inventory_edit.asp?ID=0&amp;lblVersion=13R" target="main"><img src="../images/system/icon_system_asi_new.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/inventory_edit.asp?ID=0&amp;lblVersion=13R" class="linkMed">Add a new L-BL ASI (13R) Individual Inventory</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/inventory_edit.asp?ID=0&amp;lblVersion=13O" target="main"><img src="../images/system/icon_system_oasi_new.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/inventory_edit.asp?ID=0&amp;lblVersion=13O" class="linkMed">Add a new L-BL OASI (13O) Organizational Inventory</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/inventory_edit.asp?ID=0&amp;lblVersion=13AR" target="main"><img src="../images/system/icon_system_a-asi_new.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/inventory_edit.asp?ID=0&amp;lblVersion=13AR" class="linkMed">Add a new L-BL Aspirational ASI (13AR) Individual Inventory</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/inventory_edit.asp?ID=0&amp;lblVersion=13AO" target="main"><img src="../images/system/icon_system_a-oasi_new.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/inventory_edit.asp?ID=0&amp;lblVersion=13AO" class="linkMed">Add a new L-BL Aspirational OASI (13AO) Organizational Inventory</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/asset_edit.asp?ID=0" target="main"><img src="../images/system/icon_system_asset_new.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/asset_edit.asp?ID=0" class="linkMed">Add a new L-BL ASSET (13A) Situational Inventory</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/asset_edit.asp?ID=0&amp;lblVersion=13PA" target="main"><img src="../images/system/icon_system_asset_new.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/asset_edit.asp?ID=0&amp;lblVersion=13PA" class="linkMed">Add a new L-BL Position ASSET (13PA) Situational Inventory</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/asset_edit.asp?ID=0&amp;lblVersion=13TA" target="main"><img src="../images/system/icon_system_asset_new.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/asset_edit.asp?ID=0&amp;lblVersion=13TA" class="linkMed">Add a new L-BL Task ASSET (13TA) Situational Inventory</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/inventory_edit.asp?ID=0&amp;lblVersion=13EM" target="main"><img src="../images/system/icon_system_evaluator.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/inventory_edit.asp?ID=0&amp;lblVersion=13EM" class="linkMed">Add a new L-BL Male ASI (13EM) 360° Inventory</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/inventory_edit.asp?ID=0&amp;lblVersion=13EF" target="main"><img src="../images/system/icon_system_evaluator.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/inventory_edit.asp?ID=0&amp;lblVersion=13EF" class="linkMed">Add a new L-BL Female ASI (13EF) 360° Inventory</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/inventory_edit.asp?ID=0&amp;lblVersion=13AEM" target="main"><img src="../images/system/icon_system_a-evaluator.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/inventory_edit.asp?ID=0&amp;lblVersion=13AEM" class="linkMed">Add a new L-BL Aspirational Male ASI (13AEM) 360° Inventory</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../admin/inventory_edit.asp?ID=0&amp;lblVersion=13AEF" target="main"><img src="../images/system/icon_system_a-evaluator.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/inventory_edit.asp?ID=0&amp;lblVersion=13AEF" class="linkMed">Add a new L-BL Aspirational Female ASI (13AEF) 360° Inventory</a></td>
  </tr>
  <tr>
	<td colspan='<%=colspan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">An Inventory can also be entered into the system using the interface a person part of a group would use when using the ASI website.  This may be useful to verify the system is/is not working after a user reports a problem or to 'Demo' the system for someone curious about the Inventories. An ASI administrator that is logged in will bypass the 'Inventory Login' page.</td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../instruments/instrument.asp?lblVersion=13R" target="main"><img src="../images/system/icon_system_asi_new.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../instruments/instrument.asp?lblVersion=13R" class="linkMed">Add a new L-BL ASI (13R) Individual Inventory as a group user would</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../instruments/instrument.asp?lblVersion=13O" target="main"><img src="../images/system/icon_system_oasi_new.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../instruments/instrument.asp?lblVersion=13O" class="linkMed">Add a new L-BL OASI (13O) Organizational Inventory as a group user would</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../instruments/instrument.asp?lblVersion=13AR" target="main"><img src="../images/system/icon_system_a-asi_new.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../instruments/instrument.asp?lblVersion=13AR" class="linkMed">Add a new L-BL Aspirational ASI (13AR) Individual Inventory as a group user would</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../instruments/instrument.asp?lblVersion=13AO" target="main"><img src="../images/system/icon_system_a-oasi_new.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../instruments/instrument.asp?lblVersion=13AO" class="linkMed">Add a new L-BL Aspirational OASI (13AO) Organizational Inventory as a group user would</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../asset/asset.asp?lblVersion=13A" target="main"><img src="../images/system/icon_system_asset_new.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../asset/asset.asp?lblVersion=13A" class="linkMed">Add a new L-BL ASSET (13A) Situational Inventory as a group user would</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../asset/asset.asp?lblVersion=13PA" target="main"><img src="../images/system/icon_system_asset_new.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../asset/asset.asp?lblVersion=13PA" class="linkMed">Add a new L-BL Position ASSET (13PA) Situational Inventory as a group user would</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../asset/asset.asp?lblVersion=13TA" target="main"><img src="../images/system/icon_system_asset_new.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../asset/asset.asp?lblVersion=13TA" class="linkMed">Add a new L-BL Task ASSET (13TA) Situational Inventory as a group user would</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../instruments/instrument.asp?lblVersion=13EM" target="main"><img src="../images/system/icon_system_evaluator.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/inventory_edit.asp?ID=0&amp;lblVersion=13EM" class="linkMed">Add a new L-BL Male ASI (13EM) 360° Inventory as a group user would</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../instruments/instrument.asp?lblVersion=13EF" target="main"><img src="../images/system/icon_system_evaluator.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/inventory_edit.asp?ID=0&amp;lblVersion=13EF" class="linkMed">Add a new L-BL Female ASI (13EF) 360° Inventory as a group user would</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../instruments/instrument.asp?lblVersion=13AEM" target="main"><img src="../images/system/icon_system_a-evaluator.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/inventory_edit.asp?ID=0&amp;lblVersion=13AEM" class="linkMed">Add a new L-BL Aspirational Male ASI (13AEM) 360° Inventory as a group user would</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="../instruments/instrument.asp?lblVersion=13AEF" target="main"><img src="../images/system/icon_system_a-evaluator.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="../admin/inventory_edit.asp?ID=0&amp;lblVersion=13AEF" class="linkMed">Add a new L-BL Aspirational Female ASI (13AEF) 360° Inventory as a group user would</a></td>
  </tr>
  <tr>
	<td align="right" valign="top"><a href="menu_composites.asp" target="main"><img src="../images/system/icon_system_composites_group_new.gif" width="18" height="18" border="0"></a>&nbsp;</td>
	<td colspan="<%=colSpan-1%>"><a href="menu_composites.asp" class="linkMed">Learn about adding new Group and Database Composite Graphs</a></td>
  </tr>
  <tr>
	<td colspan='<%=colspan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>


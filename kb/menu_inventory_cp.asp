<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("adminAccess") and not session("memberAccess") and not session("passAccess") then
		session("memberID") = 0
		session("memberAccess") = false
		session("passAccess") = false
		Response.Redirect("../" & application("cartFolder") & "/account_login.asp?task=logout")
	end if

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
		case "3"
			msgText = "<font color='#990000'>A record with ID# " & Request.QueryString("idNum") & "  is a privacy record.</font><br>&nbsp;<br>Please look for another record number and try to create the overlay graph again.<br>&nbsp;"
		case "4"
			msgText = "<font color='#990000'>A record with ID# " & Request.QueryString("idNum") & "  is not allowed.</font><br>&nbsp;<br>Please look for another record number and try to create the overlay graph again.<br>&nbsp;"
		case "5"
			msgText = "<font color='#990000'>Group# " & Request.QueryString("idNum") & "  is not allowed.</font><br>&nbsp;<br>Please choose another group number and try to create the overlay graph again.<br>&nbsp;"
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
	<td colspan='<%=colspan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>


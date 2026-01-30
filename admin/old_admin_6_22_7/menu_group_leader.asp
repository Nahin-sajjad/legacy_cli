<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com
	
	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
	
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_record_display.asp'-->

<%
'	+++++	Define page vars
	tableWidth = 600
	colSpan = 2

	pageTitle = "Group Leader Menu"
	
'	+++++	Prepare status message if needed
	select case Request.QueryString("msgCode")
		case "1"
			msgText = "<font color='#990000'>Access for your administrator account is restricted to group " & session("groupCode") & " data.</font><br>&nbsp;<br>Please contact an ASI administrator if you believe there is a problem.<br>&nbsp;"
	end select
	
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align="center"><center>
<table class='tableStyle1a' border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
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
	<td colspan="<%=colSpan%>" valign="top" align="center"><%if msgText <> "" then Response.Write("<img src='../images/system/icon_check.gif'>&nbsp;" & msgText & "<br>&nbsp;</td>") %></td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->
	  
</body>
</html>
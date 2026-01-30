<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")

	pageTitle = "Administrative Area"
	
'	defaultPage = "recent_inventory.asp"
'	defaultPage = "recent.asp"
'	defaultPage = "leaders.asp"
'	defaultPage = "log.asp?search=yes&searchField=openGroups"
	defaultPage = "groups_display_open.asp"
	
	refererPath = Request.QueryString("refererPath")
	if refererPath <> "" and inStr(refererPath,".asp") > 0 then defaultPage = refererPath
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--

    if (top != self){ top.location.href = "admin.asp"; } // check for frames
    
// -->
</script>
</head>

<frameset framespacing='0' border='false' cols='240,*' frameborder='0' marginwidth='0' marginheight='0'>
  <frame background='../images/background.gif' src='nav.asp' name='nav' target='main' scrolling='auto' marginwidth='0' marginheight='0' noresize>
  <frame background='../images/background.gif' src='<%=defaultPage%>' name='main' scrolling='auto' marginwidth='0' marginheight='0' noresize>
    <noframes>
	<body background='../images/background.gif'>
	  <p>Page Frame</p>
	</body>
    </noframes>
</frameset>

</html>

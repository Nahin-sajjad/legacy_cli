<%	

'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

Response.Redirect "account.asp"

	Response.Buffer = true
	if not session("memberAccess") and not session("passAccess") then Response.Redirect("account_login.asp?task=logout")
	session("adminAccess") = false 'don't allow admin privileges for Certified Practioner

	msgCode = Request.QueryString("msgCode")

	eCodeInfo = Request.QueryString("eCodeInfo")
	if eCodeInfo <> "" then eCodeInfoURL = "&eCodeInfo=" & eCodeInfo
	
	if Request.QueryString("search") <> "" then searchURL = "&search=" & Request.QueryString("search")	
	if Request.QueryString("searchField") <> "" then searchURL = searchURL & "&searchField=" & Request.QueryString("searchField")
	if Request.QueryString("searchText") <> "" then searchURL = searchURL & "&searchText=" & Request.QueryString("searchText")
	if Request.QueryString("delCount") <> "" then delCountURL = "&delCount=" & Request.QueryString("delCount")
	
	if Request.QueryString("gc") <> "" then gcURL = "&gc=" & Request.QueryString("gc")
	if Request.QueryString("task") <> "" then taskURL = "&task=" & Request.QueryString("task")

	pageTitle = "Resource Center"
	defaultUrl = "account.asp?msgCode=" & msgCode & eCodeInfoURL & searchURL & delCountURL & gcURL & taskURL

'	if Request.QueryString("task") = "login" then defaultUrl = "account.asp"
	if Request.QueryString("task") = "pass" then defaultUrl = "group_tools.asp?task=pass&gc=" & groupCode
	if Request.QueryString("task") = "close" then defaultUrl = "group_close.asp?gc=" & groupCode
	if Request.QueryString("task") = "current" then defaultUrl = "reports_group_summary.asp?task=current&gc=" & groupCode
	if Request.QueryString("task") = "groups" then defaultUrl = "reports_group_summary.asp?gc=" & groupCode
		
	'	if Session("cartItem") > 0 then
	'		response.Redirect("account_edit.asp") ' in cart process
	'	end if
	'	response.Redirect("account.asp")
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>
</head>


<html><head>
<title>Frameset Example Title (Replace this section with your own title)</title>
</head>
<!--
Note the following:
1. Each frame has it's own 'frame' tag.
2. Each frame has a name (eg, name="menu"). This is used for when you need to load one frame from another. For example, your left frame might have links that, when clicked on, loads a new page in the right frame. This is acheived by using 'target="content"' within your links/anchor tags.
3. Each 'frame' tag has a 'src' attribute. This is where you specify the name of the file to be loaded into that frame when the page first loads.
4. You can change the size of the frames by changing the value of the 'cols' and/or 'rows' attribute. A value of "200" sets the frame at 200 pixels. An asterisk (*) specifies that the frame should use up whatever space is left over from the other frames. You can also use percentage values if desired (i.e. 20%,80%)
5. To specify a border, set 'frameborder' and 'border' to "1". I included both attributes for maximum browser compatibility.
6. The 'framespacing' attribute doesn't work in all browsers, but you can set any numeric value you like here.
-->

<frameset rows="57,*" cols="1px" frameborder="0" border="0" framespacing="0">
  <frame name="topborder" src="top_border.asp" scrolling="no" marginwidth="0" marginheight="0" noresize>
<frameset cols="320,*" frameborder="0" border="0" framespacing="0">
	<frame name="nav2" src="nav_leaders.asp" marginheight="0" marginwidth="0" scrolling="no" noresize>
	<frame name="main2" src="<%=defaultUrl%>" marginheight="0" marginwidth="0" scrolling="auto" noresize>

<noframes>
<p>This section (everything between the 'noframes' tags) will only be displayed if the users' browser doesn't support frames. You can provide a link to a non-frames version of the website here. Feel free to use HTML tags within this section.</p>
</noframes>

</frameset>
</frameset>
</html>




<!--<frameset framespacing="0" border="true" cols='320,*' frameborder="1">
  <frame src="top_border.asp" name="topborder" target="main2" scrolling="auto" marginwidth="0" marginheight="0" noresize>
  <frame src="nav_leaders.asp" name="nav2" target="main2" scrolling="auto" marginwidth="0" marginheight="0" noresize>
  <frame src="<%=defaultUrl%>" name="main2" scrolling="auto" marginwidth="0" marginheight="0" noresize>
    <noframes>
	<body>
	  <p>Frames page</p>
	</body>
    </noframes>
</frameset>-->

</html>
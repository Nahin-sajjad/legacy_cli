<%	
'	Ver 3.0 9/20/2006
	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")

	msgCode = Request.QueryString("msgCode")
	
	eCodeInfo = Request.QueryString("eCodeInfo")
	if eCodeInfo <> "" then eCodeInfoURL = "&eCodeInfo=" & eCodeInfo
	
	search = Request.QueryString("search")
	if search <> "" then searchURL = "&search=" & search	
	if Request.QueryString("searchField") <> "" then searchURL = searchURL & "&searchField=" & Request.QueryString("searchField")
	if Request.QueryString("searchText") <> "" then searchURL = searchURL & "&searchText=" & Request.QueryString("searchText")
	if Request.QueryString("sortBy") <> "" then searchURL = searchURL & "&sortBy=" & Request.QueryString("sortBy")
	
	delCount = Request.QueryString("delCount")
	if delCount <> "" then delCountURL = "&delCount=" & delCount
	
'	See if a new range of groups to display has been entered
	if Request.Form("task") = "newRange" or Request.querystring("task") = "newRange" then
		if Request.Form("lowGroup") <> "" then tempLowGroup = Request.Form("lowGroup")
		if Request.Form("highGroup") <> "" then tempHighGroup = Request.Form("highGroup")

		if Request.querystring("lowGroup") <> "" then tempLowGroup = Request.querystring("lowGroup")
		if Request.querystring("highGroup") <> "" then tempHighGroup = Request.querystring("highGroup")

		rangeUrl = "&task=newRange&lowGroup=" & tempLowGroup & "&highGroup=" & tempHighGroup
	end if

	pageTitle = "Group Log"
	
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

</head>

<frameset framespacing="0" border="false" rows="180,*" frameborder="0">
  <frame src="log_display_banner.asp" name="logBanner" target="main" scrolling="auto" marginwidth="0" marginheight="0" noresize>
  <frame src="log_display_content.asp?msgCode=<%=msgCode%><%=eCodeInfoURL%><%=searchURL%><%=delCountURL%><%=rangeUrl%>" name="logContent" scrolling="auto" marginwidth="0" marginheight="0" noresize>
    <noframes>
	<body>
	  <p>Frames page</p>
	</body>
    </noframes>
</frameset>

</html>
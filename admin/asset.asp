<%	
'	Ver 3.0 9/20/2006

'	Asset search/display page not used.
'	Redirect to the inventory.asp page
'	Set searchField=lblVersion and searchText=13A

'	Use standard message codes but add 20.  Ex. msgCode = 21 for not a valid ID

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")

	msgCode = Request.QueryString("msgCode")
	
	eCodeInfo = Request.QueryString("eCodeInfo")
	if eCodeInfo <> "" then eCodeInfoURL = "&eCodeInfo=" & eCodeInfo
	
	search = Request.QueryString("search")
	if search <> "" then searchURL = "&search=" & search
	
	searchField = Request.QueryString("searchField")
	if searchField <> "" then
		searchURL = searchURL & "&searchField=" & searchField
		else
			searchURL = searchURL & "&searchField=lblVersion"
	end if
	
	searchText = Request.QueryString("searchText")
	if searchText <> "" then
		searchURL = searchURL & "&searchText=" & searchText
		else
			searchURL = searchURL & "&searchText=13A"
	end if
	
	delCount = Request.QueryString("delCount")
	if delCount <> "" then delCountURL = "&delCount=" & delCount
	
	extraUrl = eCodeInfoURL & searchURL & delCountURL
'	Response.Write("<br>extraUrl=inventory.asp?msgCode=" & msgCode & extraUrl)
	
	response.Redirect("inventory.asp?msgCode=" & msgCode & extraUrl )

%>
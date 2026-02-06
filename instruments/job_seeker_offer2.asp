<%
'	5/15/2016
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	linkedin user log in
	Response.Buffer = true
	menuName = "inv"
	Dim dbg
	Dim code_var, state_var, action_var
	Dim url, client_id, client_id_arg, redirect_uri, response_type, scope, state
	
	dbg = 1 '0=debug off, 1=debug on
	
' Request responses from linkedin login for Get variables
	code_var = Request.QueryString("code") & ""
	state_var = Request.QueryString("state") & ""
	action_var = Request.QueryString("action") & ""
	
	response.write "<br><b>action=</b>" & action_var
	response.write "<br><b>code=</b>" & code_var
	response.write "<br><b>state=</b>" & state_var
	
	if action_var = "" and code_var = "" and state_var = "" then
		'	Go to linkedin login page for user to log into linkedin
		'		Passing Faction = pkli_login
		'				Returns from LinkedIn login page with "code" agrument = OAuth 2.0 authorization code,
		'				"state" argument to compare against the one that was sent to LinkedIn login page
		'				and "action" argument = pkli_login
		url = "https://www.linkedin.com/uas/oauth2/authorization"
		client_id = "751cg84rxtxzfm"
		client_id_arg = "?client_id=" & client_id
		redirect_uri = "https://assess.connectiveleadership.com/instruments/login_inventory_social.asp%3Faction%3Dpkli_login"
'		redirect_uri = "https://stage.connectiveleadership.com/instruments/login_inventory_social.asp%3Faction%3Dpkli_login"
		redirect_uri_arg = "&redirect_uri=" & redirect_uri
		response_type = "code"
		response_type_arg = "&response_type=" & response_type
		scope = "r_basicprofile+r_emailaddress"
		scope_arg = "&scope=" & scope
		state = "uQ6DZHojR2qN"
		state_arg = "&state=" & state
		url_args1 = url & client_id_arg & redirect_uri_arg
		url_args2 = response_type_arg & scope_arg & state_arg
		response.write "<br><b>url args 1=</b>" & url_args1
		response.write "<br><b>url args 2=</b>" & url_args2
		response.write "<br><b>url 1 and args 2=</b>" & url_arg1 & url_args2
		Response.Redirect(url_args1 & url_args2)
	end if
%>

<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<html>
<head>
<title>Job Seeker Login</title>
</head>
<body>
<p>Job Seeker Login</p>
</body>
</html>

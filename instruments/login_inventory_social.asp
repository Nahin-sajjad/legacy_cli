<!--#include virtual="/instruments/aspJSON1.17.asp" -->
<!--#include virtual='/ssi/dbconn.asp'-->

<%
'	version 8.0 5/14/2004
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	LinkedIn Group user log in
'	5/24/2016

	Response.Buffer = true

	'=====================================================================================================
	' linkedin login logic
	'=====================================================================================================
	'Logic for linkedin login
	'		Go to page: https://assess.connectiveleadership.com/instruments/job_seeker_offer.asp
	'		Click LinkedIn Button which sends GET command:
	'			GET: https://www.linkedin.com/uas/oauth2/authorization
	'			?client_id=751cg84rxtxzfm
	'			&redirect_uri=https://assess.connectiveleadership.com/instruments/login_inventory_social.asp%3Faction%3Dpkli_login
	'			&response_type=code
	'			&scope=r_basicprofile+r_emailaddress
	'			&state=uQ6DZHojR2qN
	'		Returns from LinkedIn login window with with "code" agrument = OAuth 2.0 authorization code
	'			, "state" argument to compare against the one the was sent to LinkedIn login page 
	'			and "action" argument = pkli_login. If error, returns error and error_description arguments.
	'		Send back a POST with authorization code to get access token:
	'			POST: https://www.linkedin.com/uas/oauth2/accessToken
	'			?grant_type=authorization_code
	'			&code=AQRNEeHcTrCSEVytyoY6ltUIX2_eUXETNd-M8YxB80tJwkhRgPCpbsBT9G6eWR007rZ10zGHDM3yXf_OwKdA0Cmg-hi_akqJHfHfLYGq90sa4Np_zA0
	'			&redirect_uri=https://assess.connectiveleadership.com/instruments/login_inventory_social.asp%3Faction%3Dpkli_login
	'			&client_id=751cg84rxtxzfm
	'			&client_secret=UMMRs9xllu2RINAr
	'		Send back a GET with access token for APIs to get user's basic profile and email address
	'			Get basic profile from LinkedIn
	'			GET: https://api.linkedin.com/v1/people/~
	'			?format=json
	'			&access_token=AQXdSP_W41_UPs5ioT_t8HESyODB4FqbkJ8LrV_5mff4gPODzOYR
	'			&token_type=Bearer
				
	Dim dbg, qfItem, state_var_exp, action_var_exp, error_var, error_description_var
	Dim auth_code_var, state_var, action_var, reqAuthCode, getAccessToken
	Dim url, client_id_JSO, client_id_arg, response_type, scope, state, stageFlag
	Dim client_secret_JSO, showall, redirect_uri_JSOP, redirect_uri_JSOS, objXMLHTTP
	Dim AJAXReq, AJAXReq2, atTextResp, access_token_var, expires_in
	Dim bpTextResp, apTextResp, lnIndustry, lnSummary, lnSpecialties, lnPubProfURL
	Dim lnFirstName, lnLastName, lnID, lnHeadline, lnNumConnections, lnPictureURL
	Dim lnEmailAddr, lnSiteStandardProfileRequest, lnLocCountryCode, lnLocName
	dim userid, password, groupCode, rsDB, redirect_uri_JSO, emsg
	dim pObj, pos, posCtr, position, lnTitles, lnCompanies
	Dim dd, mm, yy, hh, nn, ss, resumeDat, assessID, currDateTime
	Dim datevalue, timevalue, dtNow, dtsvalue
	
	Dim lnkdinStartingURL, lnkdinLogoutURL		
	'=====================================================================================================
	' Request response validators from linkedin APIs an other variables used for POST/GET and Debug
		'%3f = "?", %3d = "=", %38 = "&"
	'=====================================================================================================
	stageFlag = "0"	'set to 1 if running from stage and 0 if running from production site
	state_var_exp = "uQ6DZHojR2qN"	' expected state var from previous GET request
	action_var_exp = "pkli_login"		' expected action var from previous GET request
	client_id_JSO = "751cg84rxtxzfm"
	client_secret_JSO = "UMMRs9xIlu2RlNAr"
	if stageFlag = "1" then
		lnkdinStartingURL = "https://stage.connectiveleadership.com/instruments/job_seeker_offer.asp"
		lnkdinLogoutURL = "/instruments/login_inventory_linkedin.asp?task=logout&emsg="	
		redirect_uri_JSOP = "https%3A%2F%2Fstage.connectiveleadership.com%2Finstruments%2Flogin_inventory_social.asp%3Faction%3Dpkli_login"
		redirect_uri_JSO = "https://stage.connectiveleadership.com/instruments/login_inventory_social.asp?action=pkli_login"
	else
		lnkdinStartingURL = "https://www.connectiveleadership.com/job-seeker-offer/"
		lnkdinLogoutURL = "/instruments/login_inventory_linkedin.asp?task=logout&emsg="	
		redirect_uri_JSOP = "https%3A%2F%2Fassess.connectiveleadership.com%2Finstruments%2Flogin_inventory_social.asp%3Faction%3Dpkli_login"
		redirect_uri_JSO = "https://assess.connectiveleadership.com/instruments/login_inventory_social.asp?action=pkli_login"
	end if
	dbg = "1" '0=debug off, 1=debug on
	'=====================================================================================================
	' GET response after Authentication thru LinkedIn login returning Authorization Code
	' and Action and State for validity of response
	'=====================================================================================================
	auth_code_var = Request.QueryString("code") & ""	' oauth2 authorization code
	state_var = Request.QueryString("state") & ""			' state code should match state argument passed
	action_var = Request.QueryString("action") & ""		' should be "pkli_login"
	error_var = Request.QueryString("error") & ""
	error_description_var = Request.QueryString("error_description") & ""

	'=====================================================================================================
	' Other: DEBUGGING ONLY, DBG must be "1" to utililze these variables	'=====================================================================================================
	if dbg = "1" then
		showall = Request.QueryString("showall") & ""
		reqAuthCode = Request.QueryString("reqAuthCode") & ""
'		showall = "1" 'jw debug only
	else
		showall = "0"
		reqAuthCode = "0"
	end if

	'=====================================================================================================
	'show all form and query variables
	'DEBUG MODE ONLY

	'=====================================================================================================
	if showall = "1" and dbg = "1" then
		response.write "<br><b>POST Key-Values:</b>"
		For Each qfItem in Request.Form
			Response.Write "<br>Key: " & qfItem & " = " & Request.Form(qfItem) 
		Next
		response.write "<br>&nbsp;"
		response.write "<br><b>GET Key-Values:</b>"
		For Each qfItem in Request.QueryString
			Response.Write "<br>Key: " & qfItem & " = " & Request.QueryString(qfItem) 
		Next
	end if

	'=====================================================================================================
	' send GET request for Authentication thru LinkedIn login returning GET response w/Authorization Code
	' this code is for DEBUGGING ONLY as page https://assess.connectiveleadership.com/instruments/job_seeker_offer.asp
	' will send request for LinkedIn login page	'=====================================================================================================
	if reqAuthCode = "1" and dbg = "1" then	'sends back Authorization Code after user logs in to LinkedIn
		set objXMLHTTP = Server.CreateObject("Microsoft.XMLHTTP")
		objXMLHTTP.Open "GET", "https://www.linkedin.com/uas/oauth2/authorization?response_type=code&client_id=" & client_id_JSO & "&redirect_uri=" & redirect_uri_JSOP & "&state=" & state_var_exp & "&scope=r_basicprofile+r_emailaddress", false
		objXMLHTTP.Send
		if showall = "1" then Response.Write objXMLHTTP.ResponseText
		Set objXMLHTTP = Nothing
	end if
	
	'=====================================================================================================
	' send POST request for Access Token after receiving Authorization Code after LinkedIn login
	'	and receipt of authorization code; will get JSON response if successful
	'	looking for action_var and state_var to continue as this is passed back from linked login page
	'	along with authorization code
	'=====================================================================================================
	getAccessToken = "0"
	if (action_var = action_var_exp and state_var = state_var_exp and auth_code_var <> "") or error_var <> "" then getAccessToken = "1"

	if getAccessToken = "1" and error_var = "" then
		dataToSend = "client_id=" & client_id_JSO & "&client_secret=" & client_secret_JSO & "&grant_type=authorization_code&code=" & auth_code_var & "&redirect_uri=" & redirect_uri_JSO
		
		'	send AJAX POST request for Access Token after receiving Authorization Code from ASP script
		'	since sending post through any JavaScript library will result in cross-site scripting error
		'	requiring CORS and a much more complex code set - also not as secure as ASP script
		if showall = "1" then Response.Write "<br>&nbsp;<br><b>Sending AJAX request for Access Token</b>"
		Set AJAXReq = Server.CreateObject("MSXML2.ServerXMLHTTP")
		AJAXReq.Open "POST", "https://www.linkedin.com/uas/oauth2/accessToken", false
		AJAXReq.setRequestHeader "Content-Type", "application/x-www-form-urlencoded"
		AJAXReq.Send dataToSend
		If AJAXReq.status = 200 then
			'	200 - valid response, get access token
			'	Get Access token - needed for all APIs and only once in this page do complete the rest
			'	of work that will be required with linkedin login data
			atTextResp = AJAXReq.responseText
			if showall = "1" then Response.Write "<br><b>Text:</b> " & atTextResp
			set oJSON = new aspJSON
			oJSON.loadJSON(atTextResp)
			access_token_var = oJSON.data("access_token") & ""	' access token
			expires_in = oJSON.data("expires_in") & ""	' expiration number of seconds	
			if showall = "1" then
				Response.Write "<br><b>Access Token:</b> " & access_token_var
				Response.Write "<br><b>Expires:</b> " & expires_in
			end if

			'Retrieve basic profile data
			resumeDat = ""
			if showall = "1" then Response.Write "<br>&nbsp;<br><b>Sending AJAX request for Basic Profile data</b>"
			Set AJAXReq2 = Server.CreateObject("MSXML2.ServerXMLHTTP")
			AJAXReq2.Open "GET", "https://api.linkedin.com/v1/people/~?oauth2_access_token=" & access_token_var & "&format=json", false
			AJAXReq2.setRequestHeader "Content-Type", "application/x-www-form-urlencoded"
			AJAXReq2.Send dataToSend
			If AJAXReq2.status = 200 then
				'Get Basic Profile
				bpTextResp = AJAXReq2.responseText
				oJSON.loadJSON(bpTextResp)
				lnFirstName = oJSON.data("firstName") & ""
				lnLastName = oJSON.data("lastName") & ""
				lnID = oJSON.data("id") & ""
				lnHeadline = oJSON.data("headline") & ""
				lnSiteStandardProfileRequestURL = oJSON.data("siteStandardProfileRequest").item("url")
				if showall = "1" then
					Response.Write "<br><b>Basic Profile:</b> " & bpTextResp
					Response.Write "<br><b>First Name:</b> " & lnFirstName
					Response.Write "<br><b>Last Name:</b> " & lnLastName
					Response.Write "<br><b>ID:</b> " & lnID
					Response.Write "<br><b>Headline:</b> " & lnHeadline
					Response.Write "<br><b>Profile URL:</b> " & lnSiteStandardProfileRequestURL
				end if
			Else
				if showall = "1" then
					Response.Write "<br><b>Error BP:</b> " & AJAXReq2.status
				else
					Response.Redirect(lnkdinLogoutURL & "Login_Inventory_Social: AJAX error getting bp: " & AJAXReq2.status) 'error return
				end if
			End If
			Set AJAXReq2 = Nothing			

			'Retrieve additional profile fields - positions
			if showall = "1" then Response.Write "<br>&nbsp;<br><b>Sending AJAX request for Addt'l Profile fields - positions</b>"
			addtlFlds = "positions"
			Set AJAXReq2 = Server.CreateObject("MSXML2.ServerXMLHTTP")
			AJAXReq2.Open "GET", "https://api.linkedin.com/v1/people/~:(" & addtlFlds & ")?oauth2_access_token=" & access_token_var & "&format=json", false
			AJAXReq2.setRequestHeader "Content-Type", "application/x-www-form-urlencoded"
'			AJAXReq2.setRequestHeader "Content-Type", "application/json;charset=UTF-8"
			AJAXReq2.Send dataToSend
			If AJAXReq2.status = 200 then
				'Get Additional Fields
				if showall = "1" then
					Response.Write "<br><b>URL: </b>" & "https://api.linkedin.com/v1/people/~:(" & addtlFlds & ")?oauth2_access_token=" & access_token_var & "&format=json"
					Response.Write "<br><b>Positions:</b> " & AJAXReq2.responseText
				end if
			end if
			Set AJAXReq2 = Nothing

			'Retrieve additional profile fields
			if showall = "1" then Response.Write "<br>&nbsp;<br><b>Sending AJAX request for Addt'l Profile fields</b>"
			addtlFlds = "id,num-connections,picture_url,email-address,location,industry,summary,specialties"
			addtlFlds = addtlFlds & ",public-profile-url,positions"
			Set AJAXReq2 = Server.CreateObject("MSXML2.ServerXMLHTTP")
			AJAXReq2.Open "GET", "https://api.linkedin.com/v1/people/~:(" & addtlFlds & ")?oauth2_access_token=" & access_token_var & "&format=json", false
			AJAXReq2.setRequestHeader "Content-Type", "application/x-www-form-urlencoded"
			AJAXReq2.Send dataToSend
			If AJAXReq2.status = 200 then
				'Get Additional Fields
				apTextResp = AJAXReq2.responseText
				oJSON.loadJSON(apTextResp)
				lnEmailAddr = oJSON.data("emailAddress") & ""
				lnNumConnections = oJSON.data("numConnections") & ""
				lnPictureURL = oJSON.data("pictureUrl") & ""
				lnPubProfURL = oJSON.data("publicProfileUrl") & ""
				lnLocCountryCode = oJSON.data("location").item("country").item("code") & ""
				lnLocName = oJSON.data("location").item("name") & ""
				lnIndustry = oJSON.data("industry") & ""
				lnSummary = oJSON.data("summary") & ""
				lnSpecialties = oJSON.data("specialties") & ""

				posCtr = -1
				lnCompanies = Array()
				lnTitles = Array()
				For Each position in oJSON.data("positions").item("values")
					Set pObj = oJSON.data("positions").item("values").item(position)				
'					Set pObj = oJSON.data("positions").item("values")				
					posCtr = posCtr+1
					Redim PRESERVE lnCompanies(posCtr+1)
					Redim PRESERVE lnTitles(posCtr+1)
					lnCompanies(posCtr) = pObj.item("company").item("name") & ""
					lnTitles(posCtr) = pObj.item("title") & ""
				Next
				if showall = "1" then Response.Write "<br><b>Total:</b> " & posCtr & ""
				if showall = "1" then Response.Write "<br><b>Position 1:</b> " & pObj.item("company").item("name") & ""
				if showall = "1" then Response.Write "<br><b>Position 1:</b> " & oJSON.data("positions").item("values")(0).item("company").item("name") & ""

				resumeDat = """LinkedIn ID"":""" & lnID & """"
				resumeDat = resumeDat & "|""Headline"":""" & lnHeadline & """"
				resumeDat = resumeDat & "|""Profile URL"":""" & lnSiteStandardProfileRequestURL & """"
				resumeDat = resumeDat & "|""Picture URL"":""" & lnPictureURL & """"
				resumeDat = resumeDat & "|""Public Profile URL"":""" & lnPubProfURL & """"
				resumeDat = resumeDat & "|""Connections"":""" & lnNumConnections & """"
				resumeDat = resumeDat & "|""Country Code"":""" & lnLocCountryCode & """"
				resumeDat = resumeDat & "|""Location Name"":""" & lnLocName & """"
				resumeDat = resumeDat & "|""Industry"":""" & lnIndustry & """"
				resumeDat = resumeDat & "|""Summary"":""" & lnSummary & """"
				resumeDat = resumeDat & "|""Specialties"":""" & lnSpecialties & """"
				resumeDat = resumeDat & "|""Company"":""" & lnCompanies(0) & """"
				resumeDat = resumeDat & "|""Title"":""" & lnTitles(0) & """"
				
				if showall = "1" then
					Response.Write "<br><b>Addtl Fields:</b> " & AJAXReq2.responseText 'apTextResp
					Response.Write "<br><b>Email Addr:</b> " & lnEmailAddr
					Response.Write "<br><b>Num Conn:</b> " & lnNumConnections
					Response.Write "<br><b>Picture URL:</b> " & lnPictureURL
					Response.Write "<br><b>Publc Profile URL:</b> " & lnPubProfURL
					Response.Write "<br><b>Loc Country Code:</b> " & lnLocCountryCode
					Response.Write "<br><b>Loc Name:</b> " & lnLocName
					Response.Write "<br><b>Industry:</b> " & lnIndustry
					Response.Write "<br><b>Summary:</b> " & lnSummary
					Response.Write "<br><b>Specialties:</b> " & lnSpecialties
					For pos=0 to posCtr 
						Response.Write "<br><b>Company:</b> " & lnCompanies(pos)
						Response.Write "<br><b>Title:</b> " & lnTitles(pos)
					Next
				end if
			Else
				if showall = "1" then
					Response.Write "<br><b>Error AF:</b> " & AJAXReq2.status
				else
					Response.Redirect(lnkdinLogoutURL & "Login_Inventory_Social: AJAX error parsing bp: " & AJAXReq2.status) 'error return
				end if
			End If
			Set AJAXReq2 = Nothing			
			Set AJAXReq = Nothing
		Else
			if showall = "1" then
				Response.Write "<br><b>Error AT:</b> " & AJAXReq.status
			else
				Response.Redirect(lnkdinLogoutURL & "Login_Inventory_Social: AJAX error getting at: " & AJAXReq2.status) 'error return
			end if
		End If
	elseif error_var <> "" then
		if showall = "1" then 
			Response.Write "<br>&nbsp;<br><b>Authorization Code Request Error</b>"
			Response.Write "<br></b>Error:</b> " & error_var
			Response.Write "<br><b>Error Desc:</b> " & error_description_var
			Response.Write "<br>&nbsp;<br>"
		else
			Response.Redirect(lnkdinLogoutURL & "Login_Inventory_Social: Error: " & error_var) 'error return
		end if
	end if
'=====================================================================================================
'	setup login inventory data
'=====================================================================================================
	if showall = "1" then Response.Write "<br>&nbsp;<br><b>Setting up inventory login info</b>"
	if (Trim(lnEmailAddr) & "") = "" then
		if showall = "1" then
			Response.Write "<br><b>No or invalid email address:</b> " & lnEmailAddr
		else
			Response.Redirect(lnkdinLogoutURL & "Login_Inventory_Social: Email address error") 'error return
		end if
	end if

	groupCode = Request.QueryString("linkedin_group") & ""
	if groupCode = "" then groupCode = 1428
	if showall = "1" then response.write "<br><b>groupcode: " & groupCode
	session("socialLoginGroupCode") = groupCode 'added so that we could retreive group code on final landing page
'=====================================================================================================
' get userid/password credentials for group code
'=====================================================================================================
	userid = ""
	password = ""
	set rsDB = Server.CreateObject("ADODB.Recordset")
	SQL = "select userName, passWord FROM info inner join infoInfo on info.logID=infoInfo.logID WHERE info.groupCode = " & groupCode
	if showall = "1" then Response.Write "<br><b>SQL: </b>" & SQL
	rsDB.Open SQL, logConn,0,1
	if rsDB.EOF and rsDB.BOF then ' no match found
		if showall = "1" then
			Response.Write "<br><b>Can't access group data:</b> " & groupCode
		else
			Response.Redirect(lnkdinLogoutURL & "Login_Inventory_Social: Login error") 'error return
		end if
	end if
	userid = rsDB("userName") & ""
	password = rsDB("passWord") & ""
	if showall = "1" then response.write "<br><b>user&nbsp;/&nbsp;pswd:</b> " & userid & "&nbsp;/&nbsp;" & password
	rsDB.Close
	
	session("instLinkedinEmail") = Trim(lnEmailAddr) & ""
	session("instLinkedinFName") = Trim(lnFirstName) & ""
	session("instLinkedinLName") = Trim(lnLastName) & ""
	session("instLinkedinCountry") = 840 'USA
	session("instLinkedinGroupUserName") = Trim(userid) & ""
	session("instLinkedinPassword") = password & ""
	session("instLinkedinPassLevel") = "inventory"
	session("instLinkedinCheck") = "true"
	session("instLinkedinLblVer") = "13R"
	session("instLinkedinPersonalPrivacy") = "false"
'=====================================================================================================
' update linkedin data from user's account
'=====================================================================================================
	dtNow = Now()
	'Individual date components
	dd = Right("00" & Day(dtNow), 2)
	mm = Right("00" & Month(dtNow), 2)
	yy = Year(dtNow)
	hh = Right("00" & Hour(dtNow), 2)
	nn = Right("00" & Minute(dtNow), 2)
	ss = Right("00" & Second(dtNow), 2)
	'Build the date string in the format yyyy-mm-dd
	datevalue = yy & "-" & mm & "-" & dd
	'Build the time string in the format hh:mm:ss
	timevalue = hh & ":" & nn & ":" & ss
	'Concatenate both together to build the timestamp yyyy-mm-dd hh:mm:ss
	currDateTime = datevalue & " " & timevalue
	if showall = "1" then response.write "<br><b>Curr Date Time: </b>" & currDateTime

	assessID = "No Asessment Completed"
	if resumeDat = "" then resumeDat = "No LinkedIn Data"
	oresumeDat = resumeDat
	resumeDat = Replace(oresumeDat,"'","''")
	if showall = "1" then response.write "<br><b>Resume: </b>" & oresumeDat
	if showall = "1" then response.write "<br><b>Assessment ID: </b>" & assessID
	
'	on error resume next
	SQL = "SELECT * FROM profiles WHERE email='" & lnEmailAddr & "' and groupCode=" & groupCode
	rsDB.Open SQL,linkedinConn,1,3
	if showall = "1" then Response.Write "<br><b>SQL: </b><br>" & SQL
	if rsDB.BOF and rsDB.EOF then
		rsDB.Close
		rsDB.Open "profiles", linkedinConn, 1, 3
		rsDB.AddNew
		rsDB("dateAdded") = currDateTime
		SQL = "INSERT INTO profiles (firstName, lastName, email, resumedat, dateAdded, lastModified, assessmentID, groupCode) VALUES ('" & Trim(lnFirstName) & "','" & Trim(lnLastName) & "','" & lnEmailAddr & "','" & resumeDat & "','" & currDateTime & "','" & currDateTime & "','" & assessID & "'," & groupCode & ")"
		if showall = "1" then response.write "<br><b>New Item = </b>" & SQL
	else
		SQL = "UPDATE profiles SET firstName='" & Trim(lnFirstName) & "',lastName='" & Trim(lnLastName) & "',email='" & lnEmailAddr & "',resumedat='" & resumeDat & "',lastModified='" & currDateTime & "',assessmentID='" & assessID & "' WHERE email='" & lnEmailAddr & "' and groupCode=" & groupCode
		if showall = "1" then response.write "<br><b>Updating Item = </b>" & SQL
	end if
	rsDB("firstName") = Trim(lnFirstName)
	rsDB("lastName") = Trim(lnLastName)
	rsDB("email") = lnEmailAddr
	rsDB("resumedat") = oresumeDat
	rsDB("lastModified") = currDateTime
	rsDB("assessmentID") = assessID
	rsDB("groupCode") = groupCode
	rsDB.Update
	rsDB.Close
'	if err.number <> 0 then Response.Write "<br><font color=""red""><b>" & Err.Description & "</b></font>"
'	on error goto 0
'=====================================================================================================
	
'	dataToSend = "groupUsername=" & server.URLencode(userid) & "&passWord=" & server.URLencode(password) & "&check=true&passLevel=inventory&lnkdinemail=" & server.URLencode(Trim(lnEmailAddr))
'	set objXMLHTTP = server.Createobject("MSXML2.ServerXMLHTTP")
'	objXMLHTTP.Open "POST", "https://assess.connectiveleadership.com/instruments/login_inventory_linkedin.asp", false
'	objXMLHTTP.setRequestHeader "Content-Type", "application/x-www-form-urlencoded"
'	objXMLHTTP.Send	dataToSend
'	Response.Write objXMLHTTP.ResponseText
'	Set objXMLHTTP = Nothing	
	
	Set rsDB = Nothing
	if showall = "1" then response.write "<br>&nbsp;<br>--- done with linkedin logic ---<br>--- redirecting to login_inventory_linkedin.asp ---":Response.end
	response.redirect "login_inventory_linkedin.asp"
'=====================================================================================================
'	end of linkedin logic
'=====================================================================================================
%>
<!DOCTYPE html>
<head>
<title></title>
</head>
<body>
<%if userid = "skip" and password <> "" then%>
<form method="post" action="login_inventory_linkedin.asp" name="form1" id="form1">
<input type="hidden" name="groupUsername" value="<%=server.URLencode(userid)%>">
<input type="hidden" name="passWord" value="<%=server.URLencode(password)%>">
<input type="hidden" name="passLevel" value="inventory">
<input type="hidden" name="check" value="true">
</form>
<script>
<%if showall = "1" then%>//<%end if%>document.getElementById("form1").submit();
</script>
<%end if%>
</body>
</html>
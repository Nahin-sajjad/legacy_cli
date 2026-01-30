<%
'	ver 5.0 2/26/2006
'	ver 6.0 1/15/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	Component version 2.0 4/13/2006, v2.1 2/13/2007

'	This page log in a member
'	If the cart has items in it the member will de-direct to the cart_order_review page
'	If the cart has no items in it member will go to the customer account area

	Response.Buffer = true
	menuName = "groups"
	Session.CodePage = 65001
%>

<!--#include virtual='/ssi/dbconn.asp'-->
<!--#include virtual='/ssi/functions_accounts.asp'-->
<!--#include virtual='/ssi/functions_extras.asp'-->
<!--#include virtual='/ssi/functions_formatting.asp'-->

<%

'	+++++	Define page vars
	frameName = "account_secure"
	extraWidth = 20
	tableWidth = 730 - extraWidth
	colSpan = 4
		
	pageTitle = "CLI Certified Associates' Resource Center -- Secure Login"
	checkOutStep = 1
		
	if Request.QueryString("task") = "logout" then
		%><!--#include virtual="/ssi/reset_sessions.asp"--> <%
		session.Timeout = 20 ' reset to default
'		Response.Redirect("index.asp")
	end if
	
	session("adminAccess") = false 'don't allow admin privileges for Certified Associate
	task = Request.QueryString("task")
	if Request.Form("task") <> "" then task = Request.Form("task")

'	ASI specific
	groupCode = Request.QueryString("gc")
	if Request.Form("groupCode") <> "" then groupCode = Request.Form("groupCode")

	if session("memberAccess") then  ' logged in - re direct
		if Session("cartItem") > 0 then response.Redirect("account_edit.asp") ' in cart process
		
		if session("accountType") = 2 then ' group leader, set up frame
			if task = "login" then response.Redirect("account_admin.asp")
			if task = "pass" then response.Redirect("account_admin.asp?task=pass&gc=" & groupCode) 
			if task = "close" then response.Redirect("account_admin.asp?task=close&gc=" & groupCode) 
			if task = "current" then response.Redirect("account_admin.asp?task=current&gc=" & groupCode) 
			if task = "groups" then response.Redirect("account_admin.asp?gc=" & groupCode) 
			if task = "request" then response.Redirect("group_request.asp") 
			response.Redirect("account.asp") 
		end if
		
		response.Redirect("account.asp")
	end if
	
		
'	Response.Write("<br>task=" & task )
'	Response.Write("<br>groupCode=" & groupCode )
	
'	onLoad = "document.passAccess.userName.focus();document.passAccess.userName.select();"

'secureLoginHideAnnouncement = Request.Cookies("secureLoginHideAnnouncement")
'	if secureLoginHideAnnouncement <> "1" then
'		submitLoginHideAnnouncement = request.Form("submitLoginHideAnnouncement")
'		if submitLoginHideAnnouncement = "1" then
'			Response.Cookies("secureLoginHideAnnouncement") = "1"
'			Response.Cookies("secureLoginHideAnnouncement").Expires = "1/17/2038"
'		end if
'	end if
'secureLoginHideAnnouncement = Request.Cookies("secureLoginHideAnnouncement")

loginStatus = Request.Form("loginStatus")
postTask = Request.Form("postTask")
'loginStatus = "displayLogin"
'if Request.Form("loginStatus") <> "" then loginStatus = Request.Form("loginStatus")
'if Request.Form("loginStatus") = "" then loginStatus = "displayLogin"
'if loginStatus = "wrongPassword" then loginStatus = "wrongPassword"

	Dim captchaResponse	
	captchaResponse = Request.Form("g-recaptcha-response")
	submittedCaptcha = Request.Form("submittedCaptcha")
	captchaStatus = "0"
	if (submittedCaptcha = "1" AND captchaResponse <> "") then
		captchaStatus = "1"
		loginStatus = "displayLogin"		
	end if
'	if (captchaResponse = "") then captchaStatus = 0
	if (submittedCaptcha = "0") then captchaStatus = "1"
	if (submittedCaptcha <> "1") then captchaStatus = "1"
'	if (captchaStatus = "0") Then loginStatus = "badCaptcha"
	
	userName = LCase(Replace(Request.Form("userName"),"'",""))
	if validateEmail(userName) then
	else
		userName = ""
	end if
	passWord = Request.Form("passWord1")

' ------------- FIX: handle forgot-password POST (requestPasswordReset) -------------
If Request.Form("task") = "requestPasswordReset" Then
    ' Default: generic fail
    loginStatus = "passwordRecoveryFail"

    If captchaStatus = "1" Then
        If userName <> "" Then
            Dim rsDBReset, SQLReset
            Set rsDBReset = Server.CreateObject("ADODB.Recordset")

            SQLReset = "SELECT ID, email FROM records.account " & _
                       "WHERE email = '" & userName & "' " & _
                       "AND activeRecord = 1 AND (accountType>0 AND accountType<3)"

            rsDBReset.Open SQLReset, recordsConn, 1, 3

            If rsDBReset.EOF And rsDBReset.BOF Then
                ' No account with this email
                accountID  = "0"
                loginStatus = "passwordRecoverySendEmailNoAccount"
            Else
                accountID  = CStr(rsDBReset("ID"))
                loginStatus = "passwordRecoverySendEmailGood"
            End If

            rsDBReset.Close
            Set rsDBReset = Nothing
        End If
    End If
End If
' ----------- END FIX --------------------------------------------------------------

'	if userName = "" then userName = Request.Cookies (Application("contactCookie"))("email")
'	if userName <> "" then onLoad = "document.passAccess.passWord.focus();"
	
'	Response.Cookies (Application("contactCookie"))("email") = userName
'	Response.Cookies (Application("contactCookie")).Expires = DATE() + 365
	
	Set rsDB = Server.CreateObject("ADODB.Recordset")
	Set rsDB1 = Server.CreateObject("ADODB.Recordset")

if task = "displayNotice" then
	loginStatus = "displayNoticeOnly"
	notice = Request.querystring("notice")
end if
if notice = "msgText1" then msgText = "There was an error processing your request.<br><br><a href='account_login.asp' class='linkLarge'>Please click here to return to the login page and try again.</a>"
if notice = "msgText2" then msgText = "Your account password has been changed and encrypted.  <a href='account_login.asp'>Please click here to login.</a>"

if postTask = "resetPasswordSubmit" then
	loginStatus = "resetPasswordSubmit"
	key = Request.form("key")
	newPassword = Request.form("newPassword")
	newPasswordConfirm = Request.form("newPasswordConfirm")
	if newPassword <> newPasswordConfirm then
		loginStatus = "resetPasswordSubmitConfirmFail"			
	end if

end if


if (request.querystring("task") = "sendRecoveryEmail") then
	loginStatus = "sendRecoveryEmail"
end if

'if (request.Form("task") = "requestPasswordReset") then
'	if captchaStatus = "1" then
'	loginStatus = "changePasswordAllowed"
'	end if
'end if

if (request.querystring("task") = "requestPasswordReset") then
	loginStatus = "requestPasswordReset"
end if

if ( request.Form("task") = "requestPasswordReset" AND loginStatus = "passwordRecoveryFail") then
	loginStatus = "passwordRecoverySendEmailNoAccount"
end if


if(Request.querystring("task") = "recoverAccount") then
	key = Request.querystring("key")
	SQL = "SELECT account.ID, account.email, account.lockout,account.lockoutDate, account.login_attempts, account.lockoutCode, account.lockoutCodeDate FROM records.account WHERE lockoutCode = '" & key & "'"
	rsDB.Open SQL, recordsConn, 1, 3		
	if rsDB.EOF and rsDB.BOF then ' no records found meaning account does not exist or is deactivated
		loginStatus = "reactivateAccountDeny"
	else
		lockoutCodeDate = rsDB("lockoutCodeDate")
		lockoutCodeDateElapsed = DateDiff("h", lockoutCodeDate, Now())
		accountID 	= rsDB("ID")
	
		if lockoutCodeDateElapsed <=24 then
			loginStatus = "reactivateAccountAllow"
			else
			loginStatus = "reactivateAccountDeny"			
		end if
	end if
	
	else
	
	if (loginStatus = "displayLogin" AND captchaStatus = "1") Then ' look up the userName submitted
'		if (captchaStatus = 1) then
'		SQL = "SELECT account.ID, account.accountType, account.firstName, account.lastName, account.login_attempts, account.lockout, groupInfo.orderTypeID FROM account LEFT JOIN groupInfo ON account.ID=groupInfo.ID WHERE (account.email = '" & userName & "' AND account.password = '" & passWord & "') AND activeRecord=true AND (accountType>0 AND accountType<3)"
		SQL = "SELECT ID, email, lockout, login_attempts FROM records.account WHERE email = '" & userName & "' AND activeRecord=1 AND (accountType>0 AND accountType<3)"
		rsDB.Open SQL, recordsConn, 1, 3
		if rsDB.EOF and rsDB.BOF then ' no records found meaning account does not exist or is deactivated
			loginStatus = "noAccount"
			noAccount = true
			else
				noAccount = "false"
				lockout = CBool(rsDB("lockout"))  ' get lockout status
				login_attempts = rsDB("login_attempts")  ' get login attempts
		accountID = rsDB("ID")
		session("accountID") = accountID
		accountIDsession = session("accountID")
		end if
		rsDB.Close
	end if

'	In 2015 Jan, new password strength requirements were added. Encryption by means of salting and hashing was also added.
'	We are going to check to see if the password has been upgraded since these new password upgrades were implemented.
'	If it has not, we will force it to upgrade
	if (noAccount = "false" AND loginStatus = "displayLogin" AND lockout <> "1") then
		SQL = "SELECT ID, email, password, login_attempts, salt, passwordHash FROM records.account WHERE ID = " & accountID & " "
		rsDB.Open SQL, recordsConn, 1, 3
		passwordHash = rsDB("passwordHash")
		if isNull( passwordHash )  Then 'password has not been upgraded since new strength requirements were enacted in 2015
			legacyPassword = rsDB("password")
			if legacyPassword = passWord Then
				loginStatus = "forcePasswordUpgrade"
			else
				loginStatus = "wrongPassword"	
				login_attempts = rsDB("login_attempts")
				rsDB("login_attempts") = (login_attempts + 1)
				rsDB.Update	
			end if
		end if
		rsDB.Close
	end if

'	Attempt to login
	if (noAccount = "false" AND loginStatus = "displayLogin" AND lockout <> "1") then
			SQL = "SELECT ID, email, password, login_attempts, salt, passwordHash FROM records.account WHERE ID = " & accountID & " "
			rsDB.Open SQL, recordsConn, 1, 3
			passwordHash = rsDB("passwordHash")
			salt = rsDB("salt")
			passwordSaltedPassword = salt & passWord
			hashToTest = HashString(passwordSaltedPassword)

			rsDB.Close

			'SQL = "SELECT account.ID, account.accountType, account.firstName, account.lastName, account.dateAdded, account.login_attempts, account.lockout, account.lockoutDate, account.lockoutCode,account.lockoutCodeDate, account.seminarFileAccess, account.seminarType, groupInfo.orderTypeID FROM records.account LEFT JOIN records.groupInfo ON account.ID=groupInfo.ID WHERE (account.email = '" & userName & "' AND account.passwordHash = '" & hashToTest & "') AND activeRecord=1 AND (accountType>0 AND accountType<3)"
			SQL = "SELECT account.ID, account.accountType, account.firstName, account.lastName, account.dateAdded, account.login_attempts, account.lockout, account.lockoutDate, account.lockoutCode,account.lockoutCodeDate, account.seminarFileAccess, account.seminarType FROM records.account LEFT JOIN records.groupInfo ON account.ID=groupInfo.ID WHERE (account.email = '" & userName & "' AND account.passwordHash = '" & hashToTest & "') AND activeRecord=1 AND (accountType>0 AND accountType<3)"
			rsDB.Open SQL, recordsConn, 1, 3
			if rsDB.EOF and rsDB.BOF then ' no match found meaning the username/password combo is wrong
				SQL1 = "SELECT ID, email,login_attempts FROM records.account WHERE email = '" & userName & "'  AND activeRecord=1 AND (accountType>0 AND accountType<3)"	
				rsDB1.Open SQL1, recordsConn, 1, 3
				if rsDB1.EOF and rsDB.BOF then ' no match found meaning the username is wrong
					else ' username is right / password is wrong, update the user's failed login attempts
					loginStatus = "wrongPassword"

					' This is the CLI Certification Training Seminar account, 
					' so we will prevent it from ever being locked out, as students use this account
					' to test out the Resource Center
					if rsDB1("ID") = "2162" then 
						login_attempts = 0
					else
						login_attempts = rsDB1("login_attempts")
					end if
					rsDB1("login_attempts") = (login_attempts + 1)
					rsDB1.Update	
					rsDB1.Close
				end if
				
				
				else ' account exists, credentials are good, check if account is locked out
					
					accountID 	= rsDB("ID")
				if (login_attempts > 7) then  ' account is locked out
					loginStatus = "accountLocked"
				
				else
					loginStatus = "True"  ' account not locked out
'						call reactivateAccount(accountID)
					login_attempts 	= rsDB("login_attempts")
				end if
			end if
		end if

	end if

	submitBtnText = "Login to the Resource Center"
	Select Case loginStatus

		Case "noAccount"
			displayCaptcha = 0   ' was 1, now disabled
			displayLogin = 1
			wipePasswordField = 1
			msgText = "<font color='#7b150b'><b>The username/password combo you entered is not valid.  Please try to login again.</b></font>"
		Case "accountLocked"
			displayCaptcha = 0
			displayLogin = 0
			session("sendRecoveryEmailAccount") = userName
			session("sendRecoveryEmailAccountAccountID") = accountID
			sendRecoveryEmailAccount = session("sendRecoveryEmailAccount")
			msgText = "Error, this account has been locked due to excessive login failures.  Please check your email and follow the instructions to reactivate your account.<br><br><a href='account_login.asp?task=sendRecoveryEmail' class='linkLarge'>Click here if you need the recovery email resent.</a><br><br>If you need further assistance, <a href='https://www.connectiveleadership.com/about/#contact' class='linkMed' style='text-decoration:underline;'>please contact CLI.</a>"
				if lockout <> true then call lockoutAccount(userName,accountID)  ' locks out account & sends email the first time the login attempts threshold is crossed
		Case "wrongPassword"
			displayCaptcha = 0   ' was 1, now disabled
			displayLogin = 1
			wipePasswordField = 1			
			msgText = "<font color='#7b150b'><b>The username/password combo you entered is not valid.  Please try to login again.</b></font>"
'			call penalizeAccount
		Case "badCaptcha"
			displayCaptcha = 0   ' was 1, now disabled
			msgText = "<font color='#7b150b'><b>You did not successfully check the box below, as required.  Please try again.</b></font>"								
			if (displayLoginPasswordRecovery = "1") then
				displayLogin = 0
			else
				displayLogin = 1
				displayLoginPasswordRecovery = "0"
			end if
		Case "True"
			call logUserIn(userName)
		Case "recoverAccount"
			displayLogin = 0
			displayRecoveryLogin = 1
			displayCaptcha = 0   ' was 1, now disabled
			msgText = "This account has been locked due to excessive login failures.<br><br>"
			msgText = msgText &"<b>Please provide the following information to gain access to your account:</b>"
			submitBtnText = "Proceed with Account Reactivation"
			task = "recoverAccount"
		Case "sendRecoveryEmail"
			displayLogin = 0
			displayRecoveryLogin = 0
			displayCaptcha = 0
			sendRecoveryEmailAccount = session("sendRecoveryEmailAccount")
			sendRecoveryEmailAccountAccountID = session("sendRecoveryEmailAccountAccountID")
			msgText = "Instructions for reactivating your account have been sent to the email on file.  Please note that this new email will invalidate any previous recovery emails that may have been generated.  This new email is only valid for 24 hours, so please follow the instructions in it promptly."
			call lockoutAccountEmail(sendRecoveryEmailAccount,sendRecoveryEmailAccountAccountID)
		Case "reactivateAccountAllow"
			call reactivateAccount(accountID)
			msgText = "Your account has been succssfully reactivated.  Please login below."
			displayCaptcha = 0
			displayLogin = 1						
		Case "reactivateAccountDeny"
			msgText = "Error, your account could not be reactivated.  Please note that account reactivation emails expire after 24 hours.<br><br><a href='account_login.asp?task=requestPasswordReset' class='linkMed'>Click here if you forgot your password.</a><br><br><a href='account_login.asp' class='linkMed'>Otherwise, you may try to login again here</a>."
			displayCaptcha = 0
			displayLogin = 0						
		Case "requestPasswordReset"
			msgText = "Password Recovery: please provide your email address to continue."
			submitBtnText = "Proceed with Password Recovery"
			displayCaptcha = 0   ' was 1, now disabled
			displayLogin = 0
			displayLoginPasswordRecovery = "1"
		Case "passwordRecoverySendEmailNoAccount"
			msgText = "If the provided email address exists in our system, then an email has been dispatched to it with further instructions.  <br><br><b>Please check your email at this time.</b>"
			accountID = "0"
			call sendPasswordRecoveryEmail(userName, accountID)
			displayCaptcha = 0
			displayLogin = 0
			displayLoginPasswordRecovery = "0"
		Case "passwordRecoverySendEmailGood"
			msgText = "If the provided email address exists in our system, then an email has been dispatched to it with further instructions.  <br><br><b>Please check your email at this time.</b>"
			call sendPasswordRecoveryEmail(userName, accountID)
			displayCaptcha = 0
			displayLogin = 0
			displayLoginPasswordRecovery = "0"
		Case "passwordRecoveryFail"
			msgText = "If the provided email address exists in our system, an email has been dispatched to it with further instructions.  <br><br><b>Please check your email at this time.</b>"
			displayCaptcha = 0
			displayLogin = 0
			displayLoginPasswordRecovery = "0"
		Case "resetPasswordLoginAllow"
			msgText = "Account verification confirmed!<br><br>Please create a new password.  You may use your own as long as it meets the password requirements.  You may also use the 'Random Password Generator' to have the system create a strong one for you.  Regardless of which method you use, be sure to copy your password to a safe place."
			displayCaptcha = 0
			displayLogin = 0
			displayLoginPasswordRecovery = "0"
			displayLoginPasswordReset = 1
			submitBtnText = "Save New Password"			
		Case "resetPasswordLoginDeny"
			msgText = "This was an error processing this request.  Your login URL may have expired.<br><br>If you are certain the login URL should be working, please go back to your email and copy and paste the full password reset URL to your browser (rather than click the text link).<br><br>If that does not work, please contact CLI, or try to generate another password reset email.<br><br><a href='account_login.asp?task=requestPasswordReset' class='linkLarge'>Go here to reset your password.</a>"
			displayCaptcha = 0
			displayLogin = 0
			displayLoginPasswordRecovery = "0"
			displayLoginPasswordReset = 0

		Case "resetPasswordSubmitConfirmFail"
			msgText = "Your passwords do not match.  Please try again."
			displayCaptcha = 0
			displayLogin = 0
			displayLoginPasswordRecovery = "0"
			displayLoginPasswordReset = 1
			submitBtnText = "Save New Password"														
			
		Case "resetPasswordSubmit"  ' new password has been submited, begin process of upating user's password in the account table
			displayCaptcha = 0
			if testPasswordStrength(newPassword) then
				response.Write(session("accountID"))
'				response.End()
				call updatePassword(newPassword)
				response.Redirect("account_login.asp?task=displayNotice&notice=msgText2")
				loginStatus = "displayLogin"
				displayLogin = 0
				else
				msgText = "Your password does not meet the strength requirements.  Please try again."
				displayCaptcha = 0
				displayLogin = 0
				displayLoginPasswordRecovery = "0"
				displayLoginPasswordReset = 1
				submitBtnText = "Save New Password"									
			
			end if
		Case "displayNoticeOnly"  ' new password has been submited, begin process of upading user's password in the account table
			displayCaptcha = 0
			displayLogin = 0
		Case "forcePasswordUpgrade"
'			Call forcePasswordUpgrade
			msgText = "<h2>Password Update Required</h2>CLI has recently performed security improvements to this website.  As part of this, all users are required to create a new strong password.<br><br><em>Your new password will be encrypted in our system, and as such, CLI staff will not have access to it.</em>"
			displayLoginPasswordReset = 1
			submitBtnText = "Save New Password"			
			response.Write("forcePasswordUpgrade")
'			response.End()
		Case Else
			displayCaptcha = 0
			displayLogin = 1			
	End Select
		
	function logUserIn(userName)
		 ' pass / user found - log in
			session.Timeout = 240 ' 240 minutes
	
	'			session("adminID") = 0 ' re - set admin vars
	'			session("adminFullName") = ""
	'			session("passAccess") = false
	'			session("adminAccess") = false
	'			session("webMasterAccess") = false
		
			session("memberID") = rsDB("ID") ' set account access vars
			session("getRCGroupList") = getRCGroupList(session("memberID"))

			Set rsDBUpdate = Server.CreateObject("ADODB.Recordset")
'			SQL = "SELECT account.ID, account.accountType, account.firstName, account.lastName, account.email, account.login_attempts, account.lockout, account.lockoutDate, account.lockoutCode,account.lockoutCodeDate, account.seminarFileAccess, account.seminarType FROM records.account WHERE account.ID = " & rsDB("ID")
			SQL = "SELECT account.*, accountinfo.*  FROM records.account LEFT JOIN records.accountinfo ON account.ID=accountinfo.ID WHERE account.ID=" & session("memberID")
			rsDBUpdate.Open SQL, recordsConn, 1, 3						
			rsDBUpdate("lockout") = 0
			rsDBUpdate("login_attempts") = 0
			rsDBUpdate("lockoutDate") = Null
			rsDBUpdate("lockoutCode") = ""
			rsDBUpdate("lockoutCodeDate") = Null
			session("memberEmail") = rsDBUpdate("email")
			session("memberPhone") = rsDBUpdate("phoneNum")
			rsDBUpdate.Update
		        rsDBUpdate.Close
            		Set rsDBUpdate= nothing

			session("memberAccess") = true
			session("memberName") = rsDB("firstName") & " " & rsDB("lastName")
			session("firstName") = rsDB("firstName")
			session("lastName") = rsDB("lastName")

			' Safely handle dateAdded to avoid Invalid procedure call or argument: Left
			If Not IsNull(rsDB("dateAdded")) Then
				tmpDateAdded = CStr(rsDB("dateAdded"))
				If Len(tmpDateAdded) > 15 Then
					session("dateAdded") = Left(tmpDateAdded, (Len(tmpDateAdded) - 15))
				Else
					session("dateAdded") = tmpDateAdded
				End If
			Else
				session("dateAdded") = ""
			End If

			session("accountType") = rsDB("accountType")
			'session("orderTypeID") = rsDB("orderTypeID")
			session("seminarFileAccess") = rsDB("seminarFileAccess")
			session("seminarType") = rsDB("seminarType")
			session("memberGroupCode") = getGroupCodefromMemberID(session("memberID")) ' functions_extras
			session("groupMenuHtml") = ""
				
				if session("accountType") = 2 then 
			'		Create session("groupMenuHtml") menu variable
			'		Loop through groups assigned to this leader
					SQL = "SELECT info.groupCode, info.activeRecord, info.groupName, info.dateClosed FROM log.info WHERE ID=" & session("memberID") & " ORDER BY dateClosed ASC, groupCode DESC"
					Set rsDB2 = Server.CreateObject("ADODB.Recordset")
			'		Response.Write("<br>SQL=" & SQL )
					rsDB2.Open SQL, logConn,1,1
					if not rsDB2.BOF and not rsDB2.EOF then ' There are franchisees assigned, display them
						session("groupMenuHtml") = "<div><form method='post' action='' name='newGroup'>"
					'	session("groupMenuHtml") = session("groupMenuHtml") & "<td>"
						session("groupMenuHtml") = session("groupMenuHtml") & "<table><tr><td>"
						session("groupMenuHtml") = session("groupMenuHtml") & "<select name='activeGroupCode' onChange=""parent.main2.location='group_menu.asp?mID=" & session("memberID") & "&gc=' + document.newGroup.activeGroupCode.options[document.newGroup.activeGroupCode.selectedIndex].value;parent.nav2.location='nav_leaders.asp';""  id='groupMenuStyle'>" & chr(10)
						session("groupMenuHtml") = session("groupMenuHtml") & "<option class='groupMenuOptionStyle' value=''  disabled='disabled' selected='selected'>- Select a Group</option>" & chr(10)
							
						while not rsDB2.eof
							extraRecordHtml = ""
							if not CBool(rsDB2("activeRecord")) then extraRecordHtml = " (In-Active)"
							if not isNull(rsDB2("dateClosed")) then extraRecordHtml = extraRecordHtml & " (Closed)"
									
			
							session("groupMenuHtml") = session("groupMenuHtml") & "<option class='groupMenuOptionStyle' value='" &  rsDB2("groupCode") & "'>Group #" &  rsDB2("groupCode") & " | " & rsDB2("groupName") & extraRecordHtml & "</option>" & chr(10)
							rsDB2.MoveNext
						wend
						
						session("groupMenuHtml") = session("groupMenuHtml") & "</select>" & chr(10)
						session("groupMenuHtml") = session("groupMenuHtml") & "</td></tr></table></form></div>" & chr(10)
						
					end if
'				rsDB.Close
					rsDB2.close
					set rsDB2 = nothing

				end if ' session("accountType") = 2
				
				
'				end if

	
	set rsDB = Nothing
'	Set rsDB = Server.CreateObject("ADODB.Recordset")
		
	if session("memberAccess") then  ' logged in - re direct
		if Session("cartItem") > 0 then response.Redirect("account_edit.asp") ' in cart process
		
		if session("accountType") = 2 then ' group leader, set up frame
			if task = "login" then response.Redirect("account_admin.asp") 
			if task = "pass" then response.Redirect("account_admin.asp?task=pass&gc=" & groupCode) 
			if task = "close" then response.Redirect("account_admin.asp?task=close&gc=" & groupCode) 
			if task = "current" then response.Redirect("account_admin.asp?task=current&gc=" & groupCode) 
			if task = "groups" then response.Redirect("account_admin.asp?gc=" & groupCode) 
			if task = "request" then response.Redirect("group_request.asp")

'	*** grant access to new features in RC ***
'	1967 is Yixuan Zhao
'	we are granting Zhao preview access because her group #2185 is too large for old group summary page, causing it to time out

'	847 is Michael Chiarchiaro (CLI staff)
'	2499 is Taylor Sega (CLI staff)
'	1104 is Art Olguin (CA)
'	668 is Chris Cartwright (CA)
'	1079 is Jill Robinson (CA)
'	731 is Maura Harrungton (CA)
'	587 is Sarah Orr (CA)
'	921 is Steve Rapier (CA)

	a = Array(1967,847,2499,1104,668,1079,731,587,921)
	i = 0
	for each x in a
		if session("accountID") = a(i) then
			session("newRC") = 1
		end if
		i = i + 1
	next

'	*** end redirect group leaders***



			response.Redirect("account_admin.asp") 
		end if
		
		response.Redirect("account.asp")
	end if
'	end if

	end function

	function lockoutAccount(userName,accountID)
		Set rsDB3 = Server.CreateObject("ADODB.Recordset")
		SQL3 = "SELECT account.ID,account.lockout,account.lockoutDate FROM records.account WHERE ID = " & accountID & " "
		rsDB3.Open SQL3, recordsConn, 1,3
		lockout = CBool(rsDB3("lockout"))
		lockoutDate	= rsDB3("lockoutDate")
		
		rsDB3("lockout") = BoolToInt(true)  ' too many attempts made to login, lock down account
		rsDB3("lockoutDate") = Date & " " & time24(Now)  ' too many attempts made to login, lock down account
		rsDB3.Update			
		rsDB3.Close
		set rsDB3 = Nothing
		call lockoutAccountEmail(userName,accountID)
	end function
	
	function lockoutAccountEmail(userName,accountID)
		Set rsDB4 = Server.CreateObject("ADODB.Recordset")
		SQL4 = "SELECT account.ID,account.email,account.lockout,account.lockoutDate,account.lockoutCode,account.lockoutCodeDate FROM records.account WHERE ID = " & accountID & " "
		rsDB4.CursorLocation = 3
		rsDB4.Open SQL4, recordsConn, 1,3
			lockoutCodeDate = Date & " " & time24(Now)
			lockoutCode = generatePassword(100)
			rsDB4("lockoutCode") = lockoutCode
			rsDB4("lockoutCodeDate") = lockoutCodeDate
			rsDB4.Update

			lockoutCodeDate = rsDB4("lockoutCodeDate") '''to remove
			lockoutCodeDateElapsed = DateDiff("h", lockoutCodeDate, Now())	'''to remove
			rsDB4.Close
			set rsDB4 = Nothing
			emailSubjectContent = "CLI-Certified Associate Account Locked Out"
			emailBodyContent = "<b>Your Certified Associate Resource Center account has been locked out due to too many failed login attempts.</b><h1><a href='https://" & Application("domainName") & "/tools/account_login.asp?task=recoverAccount&key="& lockoutCode &"'>Click here to restore your account.</a></h1>"
			emailBodyContent = emailBodyContent & "<b>Please note that this email link will expire in 24 hours, and that this email invalidates all previously sent recovery emails.</b>"
			call sendEmail(userName,Application("companyName") & "<" & application("mainEmail") & ">",emailSubjectContent,emailBodyContent,1)
	end function
	
	function reactivateAccount(ID)
		Set rsDBUpdate = Server.CreateObject("ADODB.Recordset")
		SQL = "SELECT account.ID, account.accountType, account.firstName, account.lastName, account.login_attempts, account.lockout, account.lockoutDate, account.lockoutCode,account.lockoutCodeDate, account.seminarFileAccess, account.seminarType FROM records.account WHERE account.ID = " & ID
		rsDBUpdate.Open SQL, recordsConn, 1, 3						
		rsDBUpdate("lockout") = 0
		rsDBUpdate("login_attempts") = 0
		rsDBUpdate("lockoutDate") = Null
		rsDBUpdate("lockoutCode") = ""
		rsDBUpdate("lockoutCodeDate") = Null
		rsDBUpdate.Update
	        rsDBUpdate.Close
       		Set rsDBUpdate= nothing
		loginStatus = "displayLogin"

	end function
	
	function sendPasswordRecoveryEmail(userName, accountID)
		if (accountID <> "0") then
			Set rsDB4 = Server.CreateObject("ADODB.Recordset")
			SQL4 = "SELECT ID,email,passwordRecoveryKey,passwordRecoveryDate FROM records.account WHERE ID = " & accountID & " "
			rsDB4.Open SQL4, recordsConn, 1,3
			passwordRecoveryKey = generatePassword(100)
			rsDB4("passwordRecoveryKey") = passwordRecoveryKey
			rsDB4("passwordRecoveryDate") = Date & " " & time24(Now)
			rsDB4.Update
			rsDB4.Close
			set rsDB4 = Nothing
		end if
		
		emailSubjectContent = "CLI - Certified Associate Account Password Reset"
		emailBodyContent = "<table align='center' style='width:600px; border:1px solid #cccccc;'><tr><td align='center' style='border-bottom:1px solid #cccccc;'><a href='http://www.connectiveleadership.com'><img src='https://" & Application("domainName") & "/images/logo_cli_gradient.jpg'></a></td></tr><tr><td>"		

		if (accountID = "0") then 'account does not exist with this email address.  Send an email to that address with alternate instructions
		emailBodyContent = emailBodyContent& "<p>Someone attempted to generate a password reset from <a href='https://connectiveleadership.com'>Connective Leadership Institute</a>, however, <strong>no CLI account exists with the submitted email address: " & userName & "</strong>.</p><p>If you were the one who attempted the password reset, return to the <a href='https://" & Application("domainName") & "/tools/account_login.asp?task=requestPasswordReset'>'Forgot password?' page</a> and try again with a different email address.</td></tr>"
		else ' account exists, send password reset link to user
		emailBodyContent = emailBodyContent& "<p>A password reset has been generated for the account: " & userName &".  This link is only valid for two hours and then it will expire.  If a new password reset email is generated, this link will no longer be valid.</p><h3><a href='https://" & Application("domainName") & "/tools/account_login.asp?task=resetPassword&key="& passwordRecoveryKey &"'>Click here to reset the password for your CLI Certified Associates' Account.</a></h3></td></tr>"
		emailBodyContent = emailBodyContent& "<tr><td><strong>Full Password Reset URL</strong><br>If the above link does not work correctly, copy and paste the following link to your browser:</td></tr>"
		emailBodyContent = emailBodyContent& "<tr><td style='padding:10px; font-size:10px;'><span>h</span>ttps:<span>//</span>assess<span>.</span>connectiveleadership<span>.</span>com/tools/account_login.asp?task=resetPassword&key="& passwordRecoveryKey &"</td></tr></table>"
		end if
		
		call sendEmail(userName,Application("companyName") & "<" & application("mainEmail") & ">",emailSubjectContent,emailBodyContent,1)
	end function
		
	if Request.QueryString("es") = "true" then ' account_login_help.asp
		msgText = "<b>Your password has been emailed to " & Request.Cookies(Application("contactCookie"))("email") & " <font color='#009900'>successfully</font></b><br>&nbsp;"
	end if


if secureLoginHideAnnouncement <> "1" then
	secureLoginHideAnnouncement = "0"
end if

Dim quotesArray(1,4) 'Fixed size array
quotesArray(0,0) = "With great virtuosity, connective leaders forge everything around them into tools for attacking complex situations. They use themselves as versatile leadership instruments, selecting just the right gestures and the perfect symbols to convey their message."
quotesArray(1,0) = "Jean Lipman-Blumen ~ Connective Leadership"

quotesArray(0,1) = "The role of the leader exists and has always existed to meet the complex pressing needs of the human condition. If leaders didn't exist, we would create them."
quotesArray(1,1) = "Jean Lipman-Blumen ~ Connective Leadership"

quotesArray(0,2) = "Leadership is often treated as action by the leader directed toward or against others. More appropriately, we should view leadership as interaction between leaders and their followers. What goes on between leaders and their supporters is perhaps far more significant for the course of history than simply what leaders do to followers."
quotesArray(1,2) = "Jean Lipman-Blumen ~ The Allure of Toxic Leaders"

quotesArray(0,3) = "The only way you can get out of a crisis is to innovate."
quotesArray(1,3) = "Jean Lipman-Blumen - Connective Leadership Training Seminar, 2015"

quotesArray(0,4) = "Using a very broad set of leadership behaviors, Connective Leaders seek active constituents, not passive followers. They assemble changing coalitions for different tasks. They allow for ambiguity and disagreement. In the process, their constituents discover coherence, even ennoblement, within their daily work and lives."
quotesArray(1,4) = "Jean Lipman-Blumen ~ Connective Leadership"

%>

<html>
<head>
<script src="//ajax.googleapis.com/ajax/libs/jquery/1.11.2/jquery.min.js"></script>
<title><%=application("baseTitle")%><%=pageTitle%></title>
<meta name="description" content>
<meta name="keywords" content>

<script language="JavaScript">
    if (top != self){ top.location.href = "account_login.asp"; } // check for frames
    if (self != parent){ parent.location.href = "account_login.asp"; } // check for frames
</script>
<script src="../Scripts/generatePassword.js"></script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.passAccessTextFormat {
		background-color: #dddddd;
		font-family: Verdana;
		font-size: 11px;
		width: 285px;
		border: #666666;
		border-style: solid;
		border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px;
		margin-right:20px;}
	.passAccessTextFormat_long {
		background-color: #dddddd;
		font-family: Verdana;
		font-size: 11px;
		width: 290px;
		border: #666666;
		border-style: solid;
		border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px;
		margin-right:20px;}
	body{
		margin:0px;
		background-color:#eeeeee;
	}
input:focus {
    border:1px solid #b9d4e9;
    border-top-color:#b6d5ea;
    border-bottom-color:#b8d4ea;
    box-shadow:0 0 5px #b9d4e9;
}
#pswd_info {
    width:200px;
	height:140px;
    padding:15px;
    background:#fefefe;
    font-size:.875em;
    border-radius:1px;
    box-shadow:0 1px 1px #333;
    border:1px solid #ddd;
}
#pswd_info2 {
    width:200px;
	height:140px;
    padding:15px;
    background:#fefefe;
    font-size:.875em;
    border-radius:1px;
    box-shadow:0 1px 1px #333;
    border:1px solid #ddd;
}
#pswd_info h4,#pswd_info2 h4 {
    margin:0 0 10px 0;
    padding:0;
    font-weight:normal;
}
#pswd_info::before,#pswd_info2::before {
    content: "\25B2";
    position:absolute;
    top:-12px;
    left:10%;
    font-size:14px;
    line-height:14px;
    color:#ddd;
    text-shadow:none;
    display:none;
}
.invalid {
    background:url(../images/silkiconset/cross.png) no-repeat 0 50%;
    padding-left:22px;
    line-height:24px;
    color:#ec3f41;
}
.valid {
    background:url(../images/silkiconset/accept.png) no-repeat 0 50%;
    padding-left:22px;
    line-height:24px;
    color:#3a7d34;
}
#pswd_info,#pswd_info2 {
    display:none;
}
ul, li {
    margin:0;
    padding:0;
    list-style-type:none;
}
</style>

<% if wipePasswordField = 1 then
	setPasswordBlank = ""
 %>
	<script type="text/javascript">
	$(document).ready(function(){
		$('input.passWord1').val("");
	});
    </script>
<% end if%>
	<script type="text/javascript">
	$(document).ready(function(){
		if( !$("#userName").val() ) {
			$("#userName").focus();
		}
	});
    </script>

    
<script src='https://www.google.com/recaptcha/api.js'></script>
<script src="../Scripts/jquery.passwordstrengthverification.js"></script>
</head>

<body>
<div style="margin:auto; width:100%; text-align:center; background-color:#fff; color:#7b150b;">
	<div style="width:80%; margin:auto; padding:8px 0px; ">
    <p style="font-style:normal; font-family:'MS Sans Serif', Geneva, sans-serif; font-size:1.1em; line-height:1.2em; margin-top:0px; margin-bottom:0px;">"<%

	Randomize()
	RandNumb = Int((4 * Rnd) + 0)
	
	response.Write quotesArray(0,RandNumb)
	%>"</p><p style="color:#aaa; font-family: 'Trebuchet MS', Helvetica, sans-serif;font-size:1.2em;margin-top:0px;margin-bottom:0px;">
    <%
	response.Write quotesArray(1,RandNumb)

	%>
   </p>
   </div>
</div>

<div style="width:100%; border-top:3px solid #7b150b; display:block;">
<p style="margin-left:5px;"><a href="https://www.connectiveleadership.com" class="linkMed"><< Return to the Connective Leadership Institute home page</a></a>
<!--<br><br><b>Begin Post Data</b><br>-->
<%
response.write(userNameExists)
	extraTitle = ""
	if task = "request" then extraTitle = ": Study Group Request"
%>
<%
dim height_main_div
height_main_div = "100px"
'if secureLoginHideAnnouncement <> "1" then
'height_main_div = "300px" %>
<!-- begin secureLoginHideAnnouncement -->
<!--<div style="width: 700px;  margin: auto; border:3px solid #7b150b; background:#ffffff; color:#333333; font-family:Verdana, Geneva, sans-serif; display:none;" id="secureLoginHideAnnouncement">
<div style="width:100%; text-align:right; display:block;">
<div id="closeAnnouncement"><p style="margin-top:0px; margin-right:10px; margin-bottom:0; font:message-box; font-weight:bold; font-size:26px;">&times;</p></div>
</div>
<div style="width:100px; float:left;clear:none; display:block;">
<img src="../images/info-256.png" style="margin-left:10px; width:100px; margin-bottom:10px;" width="100" height="100">
</div>
<div style="padding-left:10px; padding-right:10px; float:right; clear:none; display:table; width:560px;">
<h4 style="padding:0; margin:0;">Does this page look different?</h4>
<p>It should.  In January of 2015, CLI upgraded security for the Resource Center and a new login page was created.  While your old username and password will work on this new form, if this is your first time logging in with this new form, you will be required to update your password.  Please proceed below.  As always, please <a href="https://www.connectiveleadership.com/about/#contact">contact CLI</a> with any questions or concerns you may have. </p>
</div>
</div>

	<script>
	$(document).ready(function(){

		setTimeout(
  function() 
  {
    $( "#secureLoginHideAnnouncement" ).fadeIn(3000);
	$('#secureLoginHideAnnouncement').css('display', 'table');
	$('#closeAnnouncement').css('cursor', 'pointer');	
    //do something special
  }, 500);
	});
    </script>
    
	<script>
    $( "#closeAnnouncement" ).click(function() {
    $( "#secureLoginHideAnnouncement" ).fadeOut(500);
	$( "#submitLoginHideAnnouncement" ).val( "1" );
	$( "#account_secure_login_div" ).animate({
		top: "150"
		}, 1500, function() {
		// Animation complete.
		});
    });
    </script>-->
<% 'end if %>
<!-- end secureLoginHideAnnouncement -->
<!--<div id="account_secure_login_div" style="width: 710px; height: 400px; margin: auto; position:absolute; top:<%=height_main_div%>; left:0px; right:0px;">-->
<div id="account_secure_login_div" style="width: 710px; height: 400px; margin: auto auto;">
<form method="POST" action="account_login.asp" id="passAccess">
<!--<input type="hidden" name="check" value="true">-->
<input type="hidden" name="key" value="<%=key%>">
<input type="hidden" name="task" value="<%=task%>">
<input type="hidden" name="groupCode" value="<%=groupCode%>">
<input type="hidden" name="submittedCaptcha" value="<%=displayCaptcha%>">
<input type="hidden" name="displayLoginPasswordRecovery" value="<%=displayLoginPasswordRecovery%>">
<input type="hidden" name="submitLoginHideAnnouncement" id="submitLoginHideAnnouncement" value="<%=secureLoginHideAnnouncement%>">
<%
if loginStatus = "" then %>
<input type="hidden" name="loginStatus" value="displayLogin">
<%
	else  %>
	<input type="hidden" name="loginStatus" value="<%=loginStatus%>">

<% end if %>
  <table class="tableStyle1i" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>" style="margin-bottom:0px; border-bottom:0px;">
	  <tr>
		<td height="26"><%=pageTitle%><%=extraTitle%></td>
	  </tr>
	</table>
    <table class="tableStyle2i" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>" style="margin-top:0px;">
    <tr>
    <td colspan="4" align="center" style="padding:10px;">
      <img src='../images/logo_cli_gradient.jpg' border='0'>
      </td>
    </tr>
<%
	call displayMsg(msgText) ' ../ssi/functions_extras
	%>
<% if displayLogin = 1 then
%> 
	<tr>
    	<td colspan="4" style="padding:20px 0 20px 0;" align="center">
        <p>Existing Certified Associates, please use your credentials to login below.</p>
        <p><a href="account_login.asp?task=requestPasswordReset"  class="linkMed">Click here if you are a new Certified Associate who has never used the Resource Center before.</a></p>
        <br>
        <hr style="width:75%; border:1px solid #ccc;">
        </td>
    </tr>
    <tr>
    <td height="22" colspan="4" align="center" style="padding-top:10px;"><div style="display:inline-block; width:100px; text-align:left;">Email address:</div>
      <div style="display:inline-block; width:380px; text-align:left;"><input class="passAccessTextFormat" type="text" name="userName" id="userName" value="<%=userName%>" size="40" style="padding:5px; font-size:15px;"></div></td>
    </tr>
    <tr>
      <td height="22" colspan="4" align="center" style="padding-top:5px;"><div style="display:inline-block; width:100px; text-align:left;">Password:</div>
      <div style="display:inline-block; width:380px; text-align:left;"><input class="passAccessTextFormat" type="password" name="passWord1" id="passWord1" size="50" style="padding:5px;font-size:15px;margin-right: 1;" value="<%=setPasswordBlank%>">
	  <input type="checkbox" onclick="myFunction()">Show</div></td>
    </tr>
    <% if displayCaptcha = 1 then  %>
        <tr>
        <td colspan="4" align="center" valign="middle"><div style="display:inline-block; width:100px; height:80px; text-align:left; vertical-align:middle;">Check this box:</div>
        <div class="g-recaptcha" data-sitekey="6LeSixAUAAAAAKkn-XydgV7MFxEkFOkhZV_fMsJg" style="margin:10px auto; width:380px; height:80px; display:inline-block;"></div>
        </td>
        </tr>
    <% end if' end displayCaptcha %>
    <tr>
    <td colspan="4" align="center">
    <div style="margin:5px 0;"><a href="account_login.asp?task=requestPasswordReset" class="linkSmall">(Forgot your Password?)</a></div>
    </td>
    </tr>
    <tr>
    <td align="center" colspan="4"  style="padding-top:20px;"><input type="submit" class="submit" value="Login to the Resource Center" id="submit" name="submit"></td>
    </tr>
<% end if ' end displayLogin %>

<% if displayRecoveryLogin = 1 then %> 

    <tr><td colspan="4" height="15"></td></tr>
    <tr>
    <td height="22" colspan="2">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Email address:&nbsp;</td>
    <td><input class="passAccessTextFormat" type="text" name="userName" id="userName" value="<%=userName%>" size="40" style="padding:5px; font-size:15px;"></td>
    <td>&nbsp;</td>
    </tr>
    <% if displayCaptcha = 1 then  %>
        <tr>
          <td colspan="5">
            <div class="g-recaptcha" data-sitekey="6LeSixAUAAAAAKkn-XydgV7MFxEkFOkhZV_fMsJg" style="margin:10px auto; width:300px;"></div>          </td>
        </tr>
    <% end if' end displayCaptcha %>
    <tr>
    <td align="center" colspan="4"><input type="submit" class="submit" value="<%=submitBtnText%>" id="submit" name="submit"></td>
    </tr>
<% end if ' end displayRecoveryLogin %>

<% if displayLoginPasswordRecovery = "1" then %> 

    <tr><td colspan="4" height="15"></td></tr>
    <tr>
    <td height="22" colspan="4" align="center"><div style="width:100px; text-align:left; display:inline-block;">Email address:</div>
      <div style="width:380px; display:inline-block;"><input class="passAccessTextFormat" type="text" name="userName" id="userName"  value="<%=userName%>" size="40" style="padding:5px; font-size:15px;"></div></td>
    </tr>
    <% if displayCaptcha = 1 then  %>
        <tr>
        <td colspan="4" align="center" valign="middle"><div style="display:inline-block; width:100px; height:80px; text-align:left; vertical-align:middle;">Check this box:</div>
        <div class="g-recaptcha" data-sitekey="6LeSixAUAAAAAKkn-XydgV7MFxEkFOkhZV_fMsJg" style="margin:10px auto; width:380px; height:80px; display:inline-block;"></div>
        </td>
    <% end if' end displayCaptcha %>
    <tr>
    <td align="center" colspan="4" style="padding-top:10px;">
    <input type="submit" class="submit" value="<%=submitBtnText%>" id="submit" name="submit">
    <br><br>
    <a href="account_login.asp" class="linkSmall">or return to account login</a></td>
    </tr>
<% end if ' end displayLoginPasswordRecovery %>

<% if displayLoginPasswordReset = 1 then 
 %>
<script type="text/javascript">
$(function() {
  $("#newPassword").focus();
});</script>
    <tr><td colspan="4" height="15"></td></tr>
    <tr>
    <td height="22" width="15">&nbsp;</td>
    <td height="22" width="130">New Password:</td>
    <td>
      <div id="container1">
        <span><input class="passAccessTextFormat_long" type="password" name="newPassword" id="newPassword" size="40" style="padding:5px; font-size:15px;"></span>
        </div>
      
    </td>
    <td rowspan="3" width="230" style="height:200px;">
    
    <div id="pswd_info">
    <h4><b>New password must contain</b></h4>
    <ul>
	    <li id="length" class="invalid"><strong>8 - 32 characters</strong></li>
	    <li id="capital" class="invalid"><strong>One uppercase letter</strong></li>
	    <li id="letter" class="invalid"><strong>One lowercase letter</strong></li>
	    <li id="number" class="invalid"><strong>One number</strong></li>
    </ul>
    </div>    
    
      <div id="pswd_info2">
        <h4><b>Confirm password</b> must meet the following requirements:</h4>
        <ul>
          <li id="match" class="invalid">Passwords <strong>must match</strong></li>
          </ul>
        
        </div>    
    
    </td>
    </tr>
    <tr>
      <td height="22" valign="top">&nbsp;</td>
      <td height="22" valign="top" style="padding-top:6px;">Confirm Password:</td>
    <td valign="top">
      <div id="container2">
        <span><input class="passAccessTextFormat_long" type="password" name="newPasswordConfirm" id="newPasswordConfirm" size="40" style="padding:5px; font-size:15px;"></span>
        </div>
      
      <input type="hidden" name="postTask" value="resetPasswordSubmit">
    </td>
    </tr>
    <tr>
    <td height='10' colspan="4" valign="top" style="padding-left:20px; padding-bottom:20px;"><input name="Generate Random Password" onClick="generatePassword()" value="Generate Random Strong Password" type="button"> <input name="Show Password" id="viewPassword" value="Show Password" type="button" onClick="togglePasswordDisplay()" ></td>
    </tr>
    <tr>
      <td height="10" colspan="5">&nbsp;</td>
      </tr>
    <tr>
    <td align="center" colspan="4" style="height:35px;"><input type="submit" class="submit" value="<%=submitBtnText%>" id="submit1" name="submit"></td>
    </tr>
<% end if ' end displayLoginPasswordReset %>

    <tr><td colspan="4" height="15"><div id="myResults">
    </div></td></tr>
</table>
</form>
<%
dim temp_vars
temp_vars = 0
if temp_vars = 1 then
	For Each Item In Request.Form
	 Response.Write Item & ": " & Request.Form(Item) & "<br>"
	Next
	%>
	<%
	response.Write("<br>userName " & userName)
	response.Write("<br>login_attempts " & login_attempts)
	response.Write("<br>loginStatus " & loginStatus)
	response.Write("<br>badCaptcha " & badCaptcha)
	response.Write("<br>displayCaptcha " & displayCaptcha)
	response.Write("<br>submittedCaptcha " & submittedCaptcha)
	'response.Write("<br>captchaResponse " & captchaResponse)
	response.Write("<br>captchaStatus " & captchaStatus)
	response.Write("<br>accountID " & accountID)
	response.Write("<br>noAccount " & noAccount)
	response.Write("<br>lockout " & lockout)
	response.Write("<br>lockoutDate " & lockoutDate)
	response.Write("<br>lockoutCode " & lockoutCode)
	response.Write("<br>lockoutCodeDate " & lockoutCodeDate)
	response.Write("<br>lockoutCodeDateElapsed " & lockoutCodeDateElapsed)
	response.Write("<br>wipePasswordField " & wipePasswordField)
	response.Write("<br>task " & task)
	response.Write("<br>key " & key)
	response.Write("<br>sendRecoveryEmailAccount: " & sendRecoveryEmailAccount)
	response.Write("<br>passwordRecoverySendEmailGood: " & passwordRecoverySendEmailGood)
	response.Write("<br>displayLoginPasswordRecovery: " & displayLoginPasswordRecovery)
end if
%>

</div>
<script>
function myFunction() {
  var x = document.getElementById("passWord1");
  if (x.type === "password") {
    x.type = "text";
  } else {
    x.type = "password";
  }
}
</script>
</body>
</html>

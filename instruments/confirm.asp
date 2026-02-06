<!--#include virtual='/ssi/dbconn.asp'-->
<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->
<!--#include virtual='/ssi/language.asp'-->

<%
'	version 8.0 5/14/2004
'	revised 8/1/2003 - Version 8.0 - foreign language coding added

'	required to display foreign language characters in Unicode format
	CodePage = 65001
	Response.CharSet = "utf-8"

	menuName = "inv"
	passLevel = "inventory" 'used to display which items in navigation banner

	dim p_uid
	p_uid=""
	if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
		p_uid=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
	else
		Response.Redirect("login_inventory.asp?task=assessmentLogOut")
	end if

	session("invTime") = now()
	'call saveTmpInstrumentsData() 'save the session variables	
'response.write "<br><font color='orange'>asiid=" & session("asiID") & "</font>":response.end 'jwdel
	call updFinalTmpInstrumentsData(p_uid, false) 'save the final inventory values
	ID = session("asiID")
	lastName = session("invLastName")
	emailAddress = session("invEmail")
	call saveTmpInstrumentsData() 'save the session variables				
	
	task = Request.QueryString("task")
	if task = "confirm" then ' coming back from Credit Card check - transaction approved confirm screen
		ID = int(Request.Form("user10"))
		lastName = Request.Form("user11")
		appCode = Request.Form("trans_response")
	end if
		
	imgOpen = "<img src='images/" & session("language")
	imgClose = ".gif' border='0'>"
	
	Set rsDB = Server.CreateObject("ADODB.Recordset")
	SQL = "SELECT lblDate, lblTime FROM instruments.contact WHERE ID = " & ID
	rsDB.Open SQL, instConn,0,1
	if not rsDB.BOF and not rsDB.EOF then
		lblDate = rsDB("lblDate")
		lblTime = rsDB("lblTime")
	end if
	rsDB.Close
	Set rsDB = Nothing

	textCount = 42
	dim confirm()
	redim confirm(textCount)
	confirm(1) = "<font class='fontLarge'>Thank you for your payment.</font>"
	confirm(2) = "<font color='#009933'>Your " & cardType & " has been charged $75.00.</font>"
	confirm(3) = "Approval code: " & appCode
	confirm(4) = "<p>" & languageGetText(24, "confirm_4", activeLanguage) & "</p>" 'You may view your results now by clicking the button below.
	confirm(5) = languageGetText(24, "confirm_5", activeLanguage)
	'confirm(5) = "<div id='divSubBtn'><input type='submit' class='submit' value='View your results now' id='submit' name='submit'></div>"
	confirm(6) = languageGetText(24, "confirm_6", activeLanguage)
	confirm(7) = "<strong>" & languageGetText(24, "confirm_7", activeLanguage) & " " & ID & "</strong>"
	confirm(8) = "<strong>" & languageGetText(24, "confirm_8", activeLanguage) & " " & lastName & "</strong>"
	confirm(9) = "To view your results at a later time, return to this website, click the 'Use an ASI<br>Inventory online!' link, then click the 'View your results if you've taken an<br>ASI before.' link, then enter your last name and ASI ID#."
	
	confirm(10) = "Your credit card was not approved."
	confirm(11) = "Please check your account with your bank or<br><a href='pay_by_check.asp' class='linkMed'>click here to pay by check or money order</a>."
	
	confirm(12) = "<font class='fontLarge'><font color='#cc0000'>An error has occured.</font></font>"
	confirm(13) = "Please email the <a href='mailto:webmaster@ConnectiveLeadership.com?subject=Error from the ASI instrument confirmation page' class='linkMed'>webmaster</a> and give us<br>your name so we can search for possible data."
	
	confirm(14) = "Thank you for submitting your<br>L-BL Achieving Styles Individual Inventory."
	confirm(15) = "Thank you for submitting your<br>L-BL Achieving Styles Organizational Inventory."
	'confirm(16) = "The Inventory was <font color='#009933'>submitted properly</font><br>by " & session("invFirstName") & " " & lastName & " on " & session("invTime") & "."
	confirm(17) = languageGetText(24, "confirm_17", activeLanguage) & ": " & session("invEmail")
	confirm(18) = "If you wish to <a href='javascript:document.payByCC.submit();' class='linkMed'>view your results online</a>, right now,<br>you can pay using our secure online credit<br>card server."
	confirm(19) = "The cost for the evaluation results is <b>$75.00 U.S.</b>"
	confirm(20) = "You may also pay by sending a check or<br>money order to the Institute."
	confirm(21) = "<input type='submit' value='Pay by Credit Card' id='submit2' name='submit2'>"
	confirm(22) = "Or"
	confirm(23) = "<input type='button' value='Pay by Check or Money Order' onClick=""location.href='pay_by_check.asp'"" id='button'1 name='button'1>"
	confirm(24) = languageGetText(24, "confirm_24", activeLanguage)
	confirm(25) = languageGetText(24, "confirm_25", activeLanguage)
	confirm(26) = languageGetText(24, "confirm_26", activeLanguage)
	confirm(27) = "<font class='fontLarge'>Thank you for submitting your<br>L-BL Achieving Styles Aspirational Individual Inventory.</font>"
	confirm(28) = "<font class='fontLarge'>Thank you for submitting your<br>L-BL Achieving Styles Aspirational Organizational Inventory.</font>"
	confirm(29) = languageGetText(24, "confirm_29", activeLanguage) ' Thank you for submitting your
	confirm(30) = languageGetText(24, "confirm_30", activeLanguage) ' L-BL Achieving Styles Individual Inventory (ASI)
	confirm(31) = languageGetText(24, "confirm_31", activeLanguage) ' L-BL Achieving Styles Organizational Inventory (OASI)
	confirm(32) = languageGetText(24, "confirm_32", activeLanguage) ' L-BL Aspirational Achieving Styles Individual Inventory (A-ASI)
	confirm(33) = languageGetText(24, "confirm_33", activeLanguage) ' L-BL Aspirational Achieving Styles Organizational Inventory (OASI-ASI)
	confirm(34) = languageGetText(24, "confirm_34", activeLanguage) ' Achieving Styles 360° Feedback Evaluator Inventory (ASI360E)
	confirm(35) = languageGetText(24, "confirm_35", activeLanguage) ' Aspirational Achieving Styles 360° Feedback Evaluator Inventory (A-ASI360E)
	confirm(36) = languageGetText(24, "confirm_36", activeLanguage) ' Thank you for submitting the
	confirm(37) = languageGetText(24, "confirm_37", activeLanguage) ' Achieving Styles Situational Evaluation Technique (ASSET)
	confirm(40) = languageGetText(24, "confirm_40", activeLanguage) ' The Assessment was submitted properly
	confirm(41) = languageGetText(24, "confirm_41", activeLanguage) ' by
	confirm(42) = languageGetText(24, "confirm_42", activeLanguage) ' on
	
	if task = "confirm" then ' coming back from Credit Card check - transaction approved confirm screen
		cardType = Request.Form("cardtype")
		transApp = Request.Form("trans_approved")

'		cardType = "Visa"
'		transApp = "APPROVED"
			
%>
		<html>
		<head>
		<title>ASI - Leadership Styles Test credit card approval</title>
		<link rel="stylesheet" href="../styles.css" type="text/css">
		<script language="javascript">
		   function preventBack(){window.history.forward();}
			setTimeout("preventBack()", 0);
			window.onunload=function(){null};

			function send() {
				var ele=document.getElementById('divSubBtn');
				ele.style.display="none";
				document.body.style.cursor = 'wait';
				return true;
			}
	
			function resetCursorSubmit() {
				var ele=document.getElementById('divSubBtn');
				if (ele) { ele.style.display=""; }
				document.body.style.cursor = 'default';
			}
		</script>
		</head>

		<body onload='resetCursorSubmit();'>

		<!--#include virtual='/ssi/banner.asp'-->

<%		
		if transApp = "APPROVED" then
%>
			<div align="center"><center>
			<table class='tableStyle2m' border="0" cellpadding="0" cellspacing="0" width="680">
			  <tr>
				<td align="center">
				<p><%=confirm(1)%><br><%=confirm(2)%><br><%=confirm(3)%></p>
				<form method="post" action="login_inventory.asp?passLevel=results" id="form1" name="form1" onSubmit="return send();">
				<p><%=confirm(4)%><br>
				<input type="hidden" name="userName" value="<%=ID%>">
				<input type="hidden" name="passWord" value="<%=lastName%>">
				<input type="hidden" name="check" value="true">
				  <%=confirm(5)%>
				</form></p>
				<p><%=confirm(6)%></p>
				<p><%=confirm(7)%><br><%=confirm(8)%></p>
				<p><%=confirm(9)%></p>
				</td>
			  </tr>
			</table>
			</center></div>

<%			else ' transaction not approved	
%>
				<p align="center"><%=confirm(10)%><br>&nbsp;<br><%=confirm(11)%></p>
				<p>&nbsp;</p>
<%		end if' transApp

		else ' task <> confirm
		
		if session("groupCode") = 2705 then
		
			msgDisplay = "<p align='left'>Thank you for completing your registration and PayPal payment to take the <em>Connective Leadership Achieving Styles Inventory (ASI)</em>. You will receive an email within approximately 15 minutes from the Connective Leadership Institute with your login credentials and directions for next steps. This email will be sent to the email address entered on your registration form.</p><p style='text-align: justify; max-width: 680px; margin: 10px auto;'>We look forward to connecting with you.</p><p style='text-align: justify; max-width: 680px; margin: 10px auto 2px;'>In peace,</p><p style='text-align: justify; max-width: 680px; margin: 10px auto;'>The Connective Leadership Institute</p>"
			
			message = "<table cellpadding='3' cellspacing='0' border='0' width='100%'><tbody>"
			message = message & "<tr><td style='text-align:center;' align='center'><img src='https://assess.connectiveleadership.com/images/banner_admin.gif' alt='Go to the CLI home page' border='0' width='600' height='74'></td></tr>" & chr(10)
			message = message & "<tr><td align='center'><table border='0' cellpadding='0' cellspacing='0' width='590'><tbody>" & chr(10)
			message = message & "<tr><td>Thank you for completing the Connective Leadership Institute's <em>Individual Achieving Styles Inventory (ASI)</em> and taking your first step to a better understanding of your personal Achieving Styles Profile. Developing a deeper appreciation of which styles you currently tend to call upon more or less frequently will allow you to be more effective in achieving your goals and functioning as a Connective Leader. If you wish to view your six-page <em>Introductory Feedback Report</em>, please <a style='background: #1d337c; color: #fff; text-decoration: none; padding: 2px 8px;' href='https://assess.connectiveleadership.com/instruments/results_2020.asp?passLevel=results&view=true&ID=" & ID & "&lastName=" & lastName & "'>CLICK HERE</a></p></td></tr>" & chr(10)
			message = message & "<tr><td>If you would prefer to receive a more in-depth analysis (i.e., 23 pages), as well as receive the professional assistance of an executive or leadership coach trained in the Connective Leadership and Achieving Styles Models, either to enhance your understanding of your results or to assist you in behavioral changes, please <a style='background: #1d337c; color: #fff; text-decoration: none; padding: 2px 8px;' href='https://connectiveleadership.com/about-us/?subject=Extended%20Feedback&public'>CLICK HERE</a></p></td></tr>" & chr(10)
			message = message & "<tr><td>If you are interested in finding out more about becoming a Connective Leadership Institute Certified Associate, who can use the Model and the entire catalogue of CLI Assessments in your own organization and/or with your own clients, please <a style='background: #1d337c; color: #fff; text-decoration: none; padding: 2px 8px;' href='https://connectiveleadership.com/about-us/?subject=Become%20a%20Connective%20Leadership%20Institute%20Certified%20Associate&public'>CLICK HERE</a></p></td></tr>" & chr(10)
			message = message & "<tr><td>If you would like to discuss using the Connective Leadership Model and Achieving Styles Assessments in your research or teaching, please <a style='background: #1d337c; color: #fff; text-decoration: none; padding: 2px 8px;' href='https://connectiveleadership.com/about-us/?subject=Become%20a%20Connective%20Leadership%20Institute%20Certified%20Associate&public'>CLICK HERE</a></p></td></tr>" & chr(10)
			message = message & "<tr><td style='border-top: 1px solid; padding-top: 10px;'><strong>Assessment Descriptions</strong></td></tr>" & chr(10)
			message = message & "<tr><td>The Connective Leadership Institute provides a suite of behavioral assessments based upon the Connective Leadership/Achieving Styles Models. These assessments measure the behaviors used to accomplish tasks and/or achieve goals by individuals, as well as those rewarded by organizations. The assessments were developed by Professor Jean Lipman-Blumen, Peter Drucker Graduate School of Management, Claremont Graduate University, and Professor Harold J. Leavitt, Stanford University Graduate School of Business.</td></tr>" & chr(10)
			message = message & "<tr><td>These Achieving Styles assessments measure both <em>current and future preferred</em> behaviors of <em>individuals</em>. They also provide a measure of the <em>current</em> behaviors rewarded by an <em>organization, as well as those the assessment taker would prefer the organization to reward</em>.</td></tr>" & chr(10)
			message = message & "<tr><td>In addition, The CLI Assessment Suite includes an instrument (ASSET) for measuring the fit between the current behavioral profile of any candidate and any specific organizational role under various organizational conditions. It also enables the rank ordering of multiple candidates for any specific role.</td></tr>" & chr(10)
			message = message & "<tr><td style='border:4px solid #1d337c;padding:10px;margin-bottom:20px;'>The <strong><em>Individual Achieving Styles Inventory (ASI)</em></strong> measures the behaviors that individuals <em>currently use</em> to accomplish their tasks and achieve their goals. The results identify an individual's <em>current</em> Achieving Styles/Connective Leadership Profile.</td></tr>" & chr(10)
			message = message & "<tr><td style='border:4px solid #1d337c;padding:10px;margin-bottom:20px;'>The <strong><em>Individual Aspirational Achieving Styles Inventory (A-ASI)</em></strong> measures the behaviors that individuals <em>aspire to use</em> to accomplish their tasks and achieve their goals. Used in conjunction with the ASI, the A-ASI enables individuals to compare their <em>current</em> behaviors to the behaviors they would <em>like to use now</em> and in the <em>future</em>.</td></tr>" & chr(10)
			message = message & "<tr><td style='border:4px solid #1d337c;padding:10px;margin-bottom:20px;'>The <strong><em>Organizational Achieving Styles Inventory (OASI)</em></strong> measures the achieving behaviors that an <em>organization currently</em> values and rewards, as perceived by anyone familiar with the organization.</td></tr>" & chr(10)
			message = message & "<tr><td style='border:4px solid #1d337c;padding:10px;margin-bottom:20px;'>The <strong><em>Aspirational Organizational Achieving Styles Inventory (A-OASI)</em></strong> measures the achieving behaviors that an organization <em>should</em> value and reward <em>now</em> and in the <em>future</em>, as perceived by anyone familiar with the organization.</td></tr>" & chr(10)
			message = message & "<tr><td style='border:4px solid #1d337c;padding:10px;margin-bottom:20px;'><strong><em>ASI 360&deg;</em></strong> consists of two inventories: one that measures the <em>current</em> behaviors of a <em>focal person (ASI)</em>, and another inventory that measures <em>perceptions</em> of that <em>focal</em> person's <em>current</em> behaviors (ASI 360°), as seen <em>by relevant peers, colleagues, direct reports, supervisors, and/or clients/customers</em>. This Inventory combination is useful in executive and leadership coaching, performance evaluation, as well as in conflict management situations.</td></tr>" & chr(10)
			message = message & "<tr><td style='border:4px solid #1d337c;padding:10px;margin-bottom:20px;'><strong><em>A-ASI 360&deg;</em></strong> consists of two inventories: one that measures the behaviors that a <em>focal person aspires</em> to use <em>now</em> and in the <em>future</em> to accomplish his/her tasks and achieve his/her goals (A-ASI) and another inventory that measures the behaviors that relevant others would like the focal person <em>to use now and in the future</em> (A-ASI 360°). Used in conjunction with the ASI 360°, the A-ASI 360° enables individuals to compare their <em>current</em> behaviors to those they aspire to use <em>in the future</em>. In addition, the evaluators' inventory helps the focal person understand how relevant others perceive both their <em>current</em> behaviors and the behaviors they would like the focal person to <em>use in the future</em>.</td></tr>" & chr(10)
			message = message & "<tr><td style='border:4px solid #1d337c;padding:10px;margin-bottom:20px;'><strong><em>ASSET</em></strong> measures any specific role or position in terms of the behaviors that are necessary for success under various organizational circumstances. Used in conjunction with any candidate's ASI, ASSET enables the evaluation of a candidate’s fit with any specific role or position. Administered to <em>multiple</em> candidates for a given position, ASSET can provide a rank ordering of those multiple candidates in terms of their Achieving Styles&trade; fit for that particular role or position.</td></tr><tr><td>&nbsp;<br>Stay Connected!<br><br>Connective Leadership Institute (CLI)<br><a href='mailto:cli@connectiveleadership.com' style='color:#1d337c;'>cli@connectiveleadership.com</a></td></tr>" & chr(10)
			message = message & "</tbody></table></td></tr></tbody></table>" & chr(10)
			'10/14/21; 4:55 pm

			call sendEmail(emailAddress,"info@connectiveleadership.com","Connective Leadership Institute's Achieving Styles Inventory (ASI) - Individual Assessment Results",message,0) ' ssi/functions_formatting
			'for each x in session.contents
			'response.write x & " = " & session.contents(x) & "<br>"
			'next
		else

			select case session("lblVersion")
				case "13EM","13EF"
					lblVersion = "360 Evaluator"
					msgDisplay = confirm(29) & "<br>" & confirm(34)
					session("invLastName") = "" ' reset for evaluators
					session("asiID") = 0 ' reset for evaluators
					
				case "13O"
					lblVersion = "Organizational"
					msgDisplay = confirm(29) & "<br>" & confirm(31)
					
				case "13AEM","13AEF"
					lblVersion = "Aspirational 360 Evaluator"
					msgDisplay = confirm(29) & "<br>" & confirm(35)
					session("invLastName") = "" ' reset for evaluators
					session("asiID") = 0 ' reset for evaluators
					
				case "13AO"
					lblVersion = "Aspirational Organizational"
					msgDisplay = confirm(29) & "<br>" & confirm(33)
					
				case "13AR"
					lblVersion = "Aspirational Individual"
					msgDisplay = confirm(29) & "<br>" & confirm(32)
					
				case else ' "13R"
					lblVersion = "Individual"
					msgDisplay = confirm(29) & "<br>" & confirm(30)
					
			end select
			'call saveTmpInstrumentsData() 'save the session variables
			
		end if
%>

			<html>
			<head>
			<!--#include virtual='/ssi/responsive/head.asp'-->
			<title>ASI - L-BL <%=lblVersion%> Inventory Submission Confirmation</title>
			
			<link rel="stylesheet" href="../styles.css" type="text/css">

			<script language="javascript">
			   function preventBack(){window.history.forward();}
				setTimeout("preventBack()", 0);
				window.onunload=function(){null};

				function send() {
					var ele=document.getElementById('divSubBtn');
					ele.style.display="none";
					document.body.style.cursor = 'wait';
					return true;
				}
		
				function resetCursorSubmit() {
					var ele=document.getElementById('divSubBtn');
					if (ele) { ele.style.display=""; }
					document.body.style.cursor = 'default';
				}
			</script>
			<link href="/css/jumbotron-narrow.css" rel="stylesheet">
			</head>
			
			<body style="background-color: #d7e8fa36;">

			<div class="se-pre-con"></div>
			<% showbsBanner = "1" %>
			<!--#include virtual='/ssi/responsive/banner.asp'-->
			
			<div class="container">
			<!--#include virtual='/ssi/responsive/banner-image.asp'-->
			</div>

			<div class="container">
				<div class="row">
					<div class="col-md-12 text-center">
						<p>
<%
				 if len(lastName) < 2 then
					Response.Write( "<p><strong>" & confirm(12) & "<br>" & confirm(13) & "</strong></p>" & chr(10))' An error has occured.
					Response.Write("&nbsp;<br>" & chr(10))
					else
						Response.Write( "<h3>" & msgDisplay & ".</h3>")

						response.write("<div class='alert alert-success text-center' role='alert'>")						
						Response.Write( confirm(40) & "<br>")'submitted properly
						Response.Write( confirm(41) & " " & session("invFirstName") & " " & lastName)'by
						Response.Write( " " & confirm(42) & " " & FormatDateTime(lblDate,vbShortDate) & " " & FormatDateTime(lblTime,vbLongTime) & ".")'on
						response.write("</div>")

						if (session("invEmail") <> "") And (session("groupCode") <> 2705) then
							Response.Write("<p>" & confirm(17) & "</p>" & chr(10))'We may contact you by Email
						end if
	
						if (session("resultsAccess")) And (session("groupCode") <> 2705) then ' access granted to get instant feedback
							Response.Write("<form method='post' action='login_inventory.asp?passLevel=results' onsubmit='return send();'>" & chr(10))
							Response.Write("<input type='hidden' name='userName' value='" & ID & "'>" & chr(10))
							Response.Write("<input type='hidden' name='accessCode' value='" & ProtectSQL(lastName) & "'>" & chr(10))' use double quotes because a last name could be O'Maley
							Response.Write("<input type='hidden' name='check' value='true'>" & chr(10))
							Response.Write( confirm(7) & "<p>" & confirm(8) & "</p><p>" & confirm(6) & "</p>" & chr(10))' Your ASI ID#, Last name, If you wish to view your results...
							'Response.Write( confirm(4) & "<br>" & chr(10))' view your results now by clicking the button belo
							Response.Write( "<input type='submit' class='btn btn-primary btn-lg' value='" & confirm(5) & "' id='submit' name='submit'>" & chr(10))' View your results now button
							Response.Write("</form>")
						end if
				end if'len(session("invFirstName")) < 2
%>
				</p>
<%			
			if session("groupCode") = "9999" then
%>
				<div align="center"><center>
				<table class='tableStyle2m' border="0" cellpadding="0" cellspacing="0" width="680">
				  <tr>
				    <td align="left" valign="top"><p><%=confirm(18)%><br>&nbsp;<br><%=confirm(19)%><br>&nbsp;<br><%=confirm(20)%></p></td>
					<td width="20"><img src="../images/spacer.gif" width="12" height="2"></td>
					<td align="center">
					<form method="post" action="https://www.creditnet.com/ccard/nph-ccard" TARGET="_top" id="payByCC" name="payByCC">
						<input type="hidden" name="account" value="jeanlipman">
						<input type="hidden" name="trans_amount" value="75.00">
						<input type="hidden" name="user1" value="POST">
						<input type="hidden" name="user2" value="The ASI personal Inventory">
						<input type="hidden" name="next_url" value="https://assess.connectiveleadership.com/instruments/confirm.asp?task=confirm">
						<input type="hidden" name="user3" value="COMMENTS">
						<input type="hidden" name="ALIAS" value="The Achieving Styles Institute">
						<input type="hidden" name="mode" value="remote">
						<input type="hidden" name="firstname" value="<%=session("invFirstName")%>">
						<input type="hidden" name="lastname" value="<%=lastName%>">
						<input type="hidden" name="email" value="<%=session("invEmail")%>">
						<input type="hidden" name="address1" value="<%=session("invAddress")%>">
						<input type="hidden" name="address2" value="<%=session("invAddress2")%>">
						<input type="hidden" name="work_phone" value="<%=session("invPhone")%>">
						<input type="hidden" name="city" value="<%=session("invCity")%>">
						<input type="hidden" name="state" value="<%=session("invState")%>">
						<input type="hidden" name="zip" value="<%=session("invZip")%>">
						<input type="hidden" name="country" value="<%=session("invCountry")%>">
							
						<input type="hidden" name="user10" value="<%=ID%>">
						<input type="hidden" name="user11" value="<%=lastName%>">
							
						<p><a href='javascript:document.payByCC.submit();'><img src='../images/banner_creditcards.gif' alt='pay by credit card' border='0' width='150' height='46'></a><br>
						<%=confirm(21)%></p>
					</form>
					<p><%=confirm(22)%><br><%=confirm(23)%></p></td>
			    </tr>
			  </table>
			  </center></div>
<%			end if ' ASI - display payment options  
	end if' task="confirm"
%>
<p><small><a href="https://assess.connectiveleadership.com"><%=confirm(24)%></a></small></p>
<%	
if session("groupCode") <> 2705 then
%>

<h4 class="help"><%=confirm(25)%></h4><p><a href="https://www.connectiveleadership.com/assessments/#_faq" target="_blank"><%=confirm(26)%></a></p>
<!--<p align="center"><img src="images/pencil.gif" width="270" height="20"></p>-->

<%
end if

	noBack = true
			
	if not session("adminAccess") then ' reset inventory vars if high level admin not logged in
		session("asiAllowed") = false
		session("oasiAllowed") = false
		session("assetAllowed") = false
		session("assetTaskAllowed") = false
		session("assetPosAllowed") = false
		session("aspAsiAllowed") = false
		session("aspOasiAllowed") = false
'		session("resultsAccess") = false
		if not session("resultsAccess") then ' if set leave set
			session("groupName") = ""
			session("groupCode") = 0
		end if
		'call saveTmpInstrumentsData() 'save the session variables				
	end if
%>
<!--#include virtual='/ssi/responsive/footer.asp'-->


</body>
</html>

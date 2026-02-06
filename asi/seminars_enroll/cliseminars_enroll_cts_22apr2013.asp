<!--#include virtual='/../ssi/functions_formatting.asp'-->
<!--#include virtual='/../ssi/functions_extras.asp'-->
<!--#include virtual='/../ssi/functions_accounts.asp'-->
<%
Session("cts_date_formatted")="August 21-23, 2013"
Session("cts_early_bird")="June 21, 2013"

Session("cts_for_profit_single")="$2,995"
Session("cts_govt_single")="$2,695"
Session("cts_non_profit_single")="$2,495"

Session("cts_for_profit_multiple")="$2,695"
Session("cts_govt_multiple")="$2,450"
Session("cts_non_profit_multiple")="$2,250"

if Request.ServerVariables("REQUEST_METHOD")= "POST" then
	message_name = checkNull(Request.Form("FullName"),50)
	message_title = checkNull(Request.Form("Title"),100)
	message_org = checkNull(Request.Form("Organization"),100)
	message_email = checkNull(Request.Form("Email"),100)
	message_email_confirm = checkNull(Request.Form("Email_confirm"),100)
	message_phone = checkNull(Request.Form("Phone"),20)
	message_ad1 = checkNull(Request.Form("Address1"),60)
	message_ad2 = checkNull(Request.Form("Address2"),60)
end if

recaptcha_challenge_field  = Request("recaptcha_challenge_field")
  recaptcha_response_field   = Request("recaptcha_response_field")
  recaptcha_public_key       = "6Ldn890SAAAAABvy8JW9Lm7YnK07sUaQ9ObwHjfu" ' your public key
  recaptcha_private_key      = "6Ldn890SAAAAAFnLCeRueN48CCwGNdp68cJp2ZJC" ' your private key

  ' returns the HTML for the widget
  function recaptcha_challenge_writer()

  recaptcha_challenge_writer = _
  "<script type=""text/javascript"">" & _
  "var RecaptchaOptions = {" & _
  "   theme : 'red'," & _
  "   tabindex : 0" & _
  "};" & _
  "</script>" & _
  "<script type=""text/javascript"" src=""http://www.google.com/recaptcha/api/challenge?k=" & recaptcha_public_key & """></script>" & _
  "<noscript>" & _
	"<iframe src=""http://www.google.com/recaptcha/api/noscript?k=" & recaptcha_public_key & """ frameborder=""1""></iframe><>" & _
	  "<textarea name=""recaptcha_challenge_field"" rows=""3"" cols=""40""></textarea>" & _
	  "<input type=""hidden"" name=""recaptcha_response_field""value=""manual_challenge"">" & _
  "</noscript>"

  end function

  ' returns "" if correct, otherwise it returns the error response
  function recaptcha_confirm(rechallenge,reresponse)

  Dim VarString
  VarString = _
		  "privatekey=" & recaptcha_private_key & _
		  "&remoteip=" & Request.ServerVariables("REMOTE_ADDR") & _
		  "&challenge=" & rechallenge & _
		  "&response=" & reresponse

  Dim objXmlHttp
  Set objXmlHttp = Server.CreateObject("Msxml2.ServerXMLHTTP")
  objXmlHttp.open "POST", "http://www.google.com/recaptcha/api/verify", False
  objXmlHttp.setRequestHeader "Content-Type", "application/x-www-form-urlencoded"
  objXmlHttp.send VarString

  Dim ResponseString
  ResponseString = split(objXmlHttp.responseText, vblf)
  Set objXmlHttp = Nothing

  if ResponseString(0) = "true" then
	'They answered correctly
	 recaptcha_confirm = ""

		Dim mail,message_name,message_title,message_org,message_email,message_phone,message_ad1,message_ad2,message_total,UserIPAddress,seminar
		
		UserIPAddress = Request.ServerVariables("HTTP_X_FORWARDED_FOR")
		If UserIPAddress = "" Then
		  UserIPAddress = Request.ServerVariables("REMOTE_ADDR")
		End If
		
		seminar = Session("cts_date_formatted")
		message_name = Request.Form("FullName")
		message_title = Request.Form("Title")
		message_org = Request.Form("Organization")
		message_email = Request.Form("Email")
		message_phone = Request.Form("Phone")
		message_ad1 = Request.Form("Address1")
		message_ad2 = Request.Form("Address2")
		
		Set mail = Server.CreateObject("CDO.Message")
		mail.To = "cli@connectiveleadership.com"
		mail.From = Request.Form("Email")
		mail.Subject = "CTS Enrollment Form - "&seminar&" - Web Submit"
		message_total = "<table border='1' cellspacing='0' cellpadding='4'><tr><td colspan='2'><h3>CTS Enrollment Form</h3></td></tr><tr><td width='110'><strong>Name:</strong></td><td>" & message_name&"</td></tr><tr><td><strong>Organization:</strong></td><td>"&message_org&"</td></tr><tr><td><strong>Title/Position:</strong></td><td>"&message_title&"</td></tr><tr><td><strong>Email:</strong></td><td>"&message_email&"</td></tr><tr><td><strong>Phone:</strong></td><td>"&message_phone&"</td></tr><tr><td><strong>Address 1:</strong></td><td>"&message_ad1&"</td></tr><tr><td><strong>Address 2:</strong></td><td>"&message_ad2&"</td></tr><tr><td>&nbsp;</td><td>&nbsp;</td></tr><tr><td><strong>IP Address:</strong></td><td>"&UserIPAddress&"</td></tr></table>"
		mail.HTMLBody = message_total
		mail.Send()
		Response.Redirect "cliseminars_enroll_cts_complete.asp"
		'Destroy the mail object!
		Set mail = nothing
	 
  else
	'They answered incorrectly
	 recaptcha_confirm = ResponseString(1)
  end if

  end function

  server_response = ""
  newCaptcha = True
  if (recaptcha_challenge_field <> "" or recaptcha_response_field <> "") then
	server_response = recaptcha_confirm(recaptcha_challenge_field, recaptcha_response_field)
	newCaptcha = False
  end if	
%>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<link rel="stylesheet" type="text/css" media="screen" href="/css/milk.css" />
<link rel="stylesheet" type="text/css" media="screen" href="/css/chili.css" />

<script src="/Scripts/jquery-validation/lib/jquery.js" type="text/javascript"></script>
<script src="/Scripts/jquery-validation/dist/jquery.validate.js" type="text/javascript"></script>
<script id="demo" type="text/javascript">
$(document).ready(function() {
	// validate signup form on keyup and submit
	var validator = $("#signupform").validate({
		rules: {
			FullName: {
				required: true,
				minlength: 5
			},
			Title: {
				required: true,
				minlength: 3
			},
			Organization: {
				required: true,
				minlength: 3
			},
			Email: {
				required: true,
				email: true				
			},
			Email_confirm: {
				required: true,
				equalTo: "#Email"
			},
			Phone: {
				required: true,
				minlength: 10
			},
			Address1: {
				required: true,
				minlength: 10
			},
			Address2: {
				required: true,
				minlength: 10
			}
		},
		messages: {
			FullName: "Enter your name",
			Title: "Enter your title/position",
			Organization: "Enter your organization name",
			Email: {
				required: "Provide an email",
				minlength: "Please enter a valid email address"
			},
			Email_confirm: {
				required: "Repeat your email",
				equalTo: "Enter the same email as above"
			},
			Phone: "Enter your phone number",
			Address1: "Enter your address",
			Address2: "Enter your address"
		},
		// the errorPlacement has to take the table layout into account
		errorPlacement: function(error, element) {
			if ( element.is(":radio") )
				error.appendTo( element.parent().next().next() );
			else if ( element.is(":checkbox") )
				error.appendTo ( element.next() );
			else
				error.appendTo( element.parent().next() );
		},
		// specifying a submitHandler prevents the default submit, good for the demo
/*		submitHandler: function() {
			alert("submitted!");
		}, */
		// set this class to error-labels to indicate valid fields
		success: function(label) {
			// set &nbsp; as text for IE
			label.html("&nbsp;").addClass("checked");
		}
	});
	

});
</script>

<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<title><%=application("baseTitle")%>How the Model and Inventories have been used</title>
<style type="text/css">


.left_column h1 {
	font-family: Calibri;
	font-size: 24px;
	font-weight: bold;
	color: #870d0f;
	text-align:center;
	padding-right:20px;
	margin-bottom:0px;
}

.left_column p {
	font-family: Calibri;
	font-size: 16px;
	font-weight: bold;
	color: #fff;
	padding-left:10px;
	padding-right:10px;
	margin-top:0px;
}

.left_column ul {
	font-family: Calibri;
	font-size: 16px;
	font-weight: bold;
	color: #fff;
	padding-left:40px;
	padding-right:10px;
	margin-top:5px;
}
.left_column li {
	line-height:12px;
}

.right_column p {
	font-family: Calibri;
	font-size: 16px;
	color: #666;
	padding-left:10px;
	padding-right:10px;
}


body {
	background-color: #CCC;
}

 table {
	font-family: Calibri;
	font-size: 18px;
	color: #666;
}

</style>
</head>

<body topmargin="0px">

<div style="width:1000px; height:auto; margin:0px auto; background-color:#fff; background-color:#90a2cb; background-image:url(/images/enrollmentform/leftcolumnbg.png);">


<div style="width:750px;
	background-image:url(/images/enrollmentform/swoosh.png);
    background-repeat:no-repeat;
    float:right;
    background-color:#fff;"
    class="right_column";>
    
  <center><img src="/images/enrollmentform/header.png" width="700" height="73" alt="CLI Header" style="margin-top:50px; margin-bottom:30px;" /></center>
<p style="text-align:center; font-family:Calibri; font-size:28px; font-weight:bold; color:#0057a8; margin-bottom:0px;">Certification Training Seminar (CTS)</p>
<p style="	font-family: Calibri;	font-size: 28px;	font-weight: bold;	color: #870d0f;	text-align:center; margin-top:0px; margin-bottom:0px;"><%Response.Write(Session("cts_date_formatted"))%></p>
<p style="text-align:center; font-family:Calibri; font-size:22px; color:#666666; margin-top:10px; margin-bottom:0px;">California Institute of Technology</p>
<p style="text-align:center; font-family:Calibri; font-size:22px; color:#666666; margin-top:0px; margin-bottom:0px;">Pasadena, CA</p>
<p style="text-align:center; font-family:Calibri; font-size:26px; font-weight:bold; color:#0057a8; margin-bottom:0px; margin-top:0px;">ENROLLMENT FORM</p>

      <div id="signupwrap">
  <p align="center" style="color: #F00">* indicates required  field</p>
    <form id="signupform" method="post" action="cliseminars_enroll_cts.asp">
  <table border="0" cellspacing="0" cellpadding="3" align="center">
      <tr>
        <td class="label">Name:</td>
        <td class="field">
          <span style="color: #F00">*</span>
          <input name="FullName" id="FullName" type="text" size="30" maxlength="50" value="<%=message_name%>" /></td>
        <td class="status">&nbsp;</td>
      </tr>
      <tr>
        <td class="label">Organization:</td>
        <td class="field"><span style="color: #F00">*</span>          <input name="Organization" id="Organization" type="text" size="30" maxlength="100" value="<%=message_org%>" /></td>
        <td class="status">&nbsp;</td>
      </tr>
      <tr>
        <td class="label">Title/Position:</td>
        <td class="field"><span style="color: #F00">*</span>          <input name="Title" id="Title" type="text" size="30" maxlength="100" value="<%=message_title%>" /></td>
        <td class="status">&nbsp;</td>
      </tr>
      <tr>
        <td class="label">Preferred Email:</td>
        <td class="field"><span style="color: #F00">*</span>          <input name="Email" id="Email" type="text" size="30" maxlength="100" value="<%=message_email%>" /></td>
        <td class="status">&nbsp;</td>
      </tr>
      <tr>
        <td class="label">Confirm Email:</td>
        <td class="field"><span style="color: #F00">*</span>          <input name="Email_confirm" id="Email_confirm" type="text" size="30" maxlength="100" value="<%=message_email_confirm%>"/></td>
        <td class="status">&nbsp;</td>
      </tr>
      <tr>
        <td class="label">Phone Number:</td>
        <td class="field"><span style="color: #F00">*</span>          <input name="Phone" id="Phone" type="text" size="30" maxlength="20" value="<%=message_phone%>"/></td>
        <td class="status">&nbsp;</td>
      </tr>
      <tr>
        <td class="label">Address line 1:</td>
        <td class="field"><span style="color: #F00">*</span>          <input name="Address1" id="Address1" type="text" size="30" maxlength="60" value="<%=message_ad1%>"/></td>
        <td class="status">&nbsp;</td>
      </tr>
      <tr>
        <td class="label">Address line 2: </td>
        <td><span style="color: #F00">*</span>
          <input name="Address2" id="Address2" type="text" size="30" maxlength="60" value="<%=message_ad2%>"/></td>
        <td class="status">&nbsp;</td>
      </tr>
      <tr>
        <td class="label">&nbsp;</td>
        <td colspan="2" class="field">
        
                  <% if server_response <> "" or newCaptcha then %>

    <% if newCaptcha = False then %>

      <!-- An error occurred -->
      <strong><span style="color:red;">Please correctly enter the letters in the box below.</span></strong>
<% end if %>

    <!-- Generating the form -->
      <%=recaptcha_challenge_writer()%>

  <% else %>

  <%end if%>
  
  </td>
        </tr>
      <tr>
        <td class="label">&nbsp;</td>
        <td class="field"><input id="signupsubmit" name="signup" type="submit" value="Submit" /></td>
        <td>&nbsp;</td>
      </tr>
</table>
      </form>
      </div>
      <div style="width:600px; margin:0 auto;">
<table border="0" cellspacing="0" cellpadding="3">
    <tr>
    <td width="156" valign="top"><p><span style="font-family:Calibri; font-size:28px; font-weight:bold; color:#0057a8;">Enrollment:</span></p></td>
    <td><p>Please submit your completed <strong>Enrollment Form</strong> by clicking the &quot;Submit&quot; button above. Once you have submitted your enrollment form, please email a <strong>current half-page bio</strong> to <a href="mailto:cli@connectiveleadership.com">cli@connectiveleadership.com</a>.</p></td>
    </tr>
  <tr>
    <td valign="top" width="160"><p><span style="text-align:center; font-family:Calibri; font-size:28px; font-weight:bold; color:#0057a8;">Rates:</span> </p></td>
    <td><table width="100%" border="0" cellspacing="0" cellpadding="0">
      <tr>
        <td width="50%" valign="top"><p><strong>Single Reservation</strong><br />
      For Profit: <%Response.Write(Session("cts_for_profit_single"))%><br />
      Government: <%Response.Write(Session("cts_govt_single"))%><br />
      Non-Profit: <%Response.Write(Session("cts_non_profit_single"))%></td>
        <td valign="top"><p>
      <strong>Multiple Reservations (rates indicated are per person)</strong><br />
      For Profit:
      <%Response.Write(Session("cts_for_profit_multiple"))%><br />
      Government:<%Response.Write(Session("cts_govt_multiple"))%><br />
      Non-Profit: <%Response.Write(Session("cts_non_profit_multiple"))%></td>
      </tr>
      <tr>
        <td colspan="2" valign="top">(This includes a $100 non-refundable security deposit per person).</td>
        </tr>
    </table></td>
    </tr>
  <tr>
    <td valign="top"><p><span style="text-align:center; font-family:Calibri; font-size:28px; font-weight:bold; color:#0057a8;">Early Bird:</span> </p></td>
    <td><p>To receive the <strong>$150 Early Bird Discount</strong>, you must submit your completed Enrollment Form <strong>AND</strong> your Certification Training Seminar (CTS) payment <u>IN FULL</u> by<strong><em>
      <%Response.Write(Session("cts_early_bird"))%></em></strong>.</p></td>
    </tr>
  <tr>
    <td valign="top"><p><span style="text-align:center; font-family:Calibri; font-size:28px; font-weight:bold; color:#0057a8;">Payment:</span> </p></td>
    <td><p>Please send your payment IN FULL via check payable to the <strong>&quot;Connective Leadership Institute&quot;</strong> to:<br /><br /><strong>Connective Leadership Institute<br />
      1520 E. California Blvd.<br />Pasadena, CA 91106</strong></p>
      <p>If you prefer to use a credit card, please call us at +1 (626) 584-5800, and we will process your order through <strong>PayPal</strong>.</p></td>
    </tr>
</table>
</div>
<div align="center" style="clear:both;">
<p><a href="http://assess.connectiveleadership.com">www.connectiveleadership.com</a><br>
&copy; Connective Leadership Institute 2012<br>
Tel: +1 (626) 584-5800 - Fax +1 (626) 584-9500<br>
Email: <a href="mailto:cli@connectiveleadership.com">cli@connectiveleadership.com</a><br>
Pasadena, CA 91106</p>
</div>
</div>

<div class="left_column" style="width:250px; height:1300px; float:left;">

    <img src="/images/enrollmentform/clilogo.png" width="250" height="206" alt="CLI Logo" />
    
    <h1>Who We Are</h1>
    <p>The Connective Leadership Institute is a leadership 
      development &amp; research firm, devoted to enabling leaders to address the key challenges of a world where  groups with
      divergent agendas must live &amp; work interdependently.</p>
    
    <h1>Proven Record</h1>
    <p>CLI's  Leadership Development Training, based on the Connective Leadership Model & its research-based Assessments, has been used successfully by more than 28,000 leaders and managers, in 120+ organizations, and in more than 25 countries.</p>

    
    <h1>Sounding Board</h1>
	<ul>
	  <li><P>Warren G. Bennis</li>
	  <li><p>Frances Hesselbein</li>
	  <li><p>Tom Peters</li>
	  <li><p>Jeffrey Pfeffer</li>
	  <li><p>Robert J. Sternberg</li>
	</ul>

	<img src="/images/enrollmentform/leftglobe.png">
	<h1>Contact Us</h1>
	<p>cli@connectiveleadership.com<br />
	Tel: 1+ (626) 584-5800<br>
	Fax:1+ (626) 584-9500<br>
	www.connectiveleadership.com
</div>

<p>&nbsp;</p>
<div style=" clear:both;"></div>
</div><!--end of main content-->
 
</div> <!--end of main container-->

<script src="/Scripts/jquery-validation/dist/chili-1.7.pack.js" type="text/javascript"></script>
</body>
</html>

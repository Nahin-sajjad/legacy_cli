<%
Session("ats_date_formatted")="August 26-27, 2013"
Session("ats_early_bird")="June 21, 2013"

Session("ats_for_profit")="$1,850"
Session("ats_govt")="$1,665"
Session("ats_non_profit")="$1,535"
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
			Name: {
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
			Name: "Enter your name",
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
<p style="text-align:center; font-family:Calibri; font-size:28px; font-weight:bold; color:#0057a8; margin-bottom:0px;">Advanced Training Seminar (ATS)</p>
<p style="	font-family: Calibri;	font-size: 28px;	font-weight: bold;	color: #870d0f;	text-align:center; margin-top:0px; margin-bottom:0px;">
  <%Response.Write(Session("ats_date_formatted"))%>
</p>
<p style="text-align:center; font-family:Calibri; font-size:22px; color:#666666; margin-top:10px; margin-bottom:0px;">California Institute of Technology</p>
<p style="text-align:center; font-family:Calibri; font-size:22px; color:#666666; margin-top:0px; margin-bottom:0px;">Pasadena, CA</p>
<p style="text-align:center; font-family:Calibri; font-size:26px; font-weight:bold; color:#0057a8; margin-bottom:0px; margin-top:0px;">ENROLLMENT FORM</p>

<div id="signupwrap">
  <p align="center" style="color: #F00">* indicates required  field</p>
    <form id="signupform" method="post" action="cliseminars_enroll_email_ats.asp">
  <table border="0" cellspacing="0" cellpadding="3" align="center">
      <tr>
        <td class="label">Name:</td>
        <td class="field"><label id="lName" for="Name"></label>
          <span style="color: #F00">*</span>
          <input name="Name" id="Name" type="text" size="30" maxlength="50" /></td>
        <td class="status">&nbsp;</td>
      </tr>
      <tr>
        <td class="label">Organization:</td>
        <td class="field"><span style="color: #F00">*</span>          <input name="Organization" id="Organization" type="text" size="30" maxlength="100" /></td>
        <td class="status">&nbsp;</td>
      </tr>
      <tr>
        <td class="label">Title/Position:</td>
        <td class="field"><span style="color: #F00">*</span>          <input name="Title" id="Title" type="text" size="30" maxlength="100" /></td>
        <td class="status">&nbsp;</td>
      </tr>
      <tr>
        <td class="label">Preferred Email:</td>
        <td class="field"><span style="color: #F00">*</span>          <input name="Email" id="Email" type="text" size="30" maxlength="100" /></td>
        <td class="status">&nbsp;</td>
      </tr>
      <tr>
        <td class="label">Confirm Email:</td>
        <td class="field"><span style="color: #F00">*</span>          <input name="Email_confirm" id="Email_confirm" type="text" size="30" maxlength="100" /></td>
        <td class="status">&nbsp;</td>
      </tr>
      <tr>
        <td class="label">Phone Number:</td>
        <td class="field"><span style="color: #F00">*</span>          <input name="Phone" id="Phone" type="text" size="30" maxlength="20" /></td>
        <td class="status">&nbsp;</td>
      </tr>
      <tr>
        <td class="label">Address line 1:</td>
        <td class="field"><span style="color: #F00">*</span>          <input name="Address1" id="Address1" type="text" size="30" maxlength="60" /></td>
        <td class="status">&nbsp;</td>
      </tr>
      <tr>
        <td class="label">Address line 2: </td>
        <td><span class="field"><span style="color: #F00">*</span></span>          <input name="Address2" id="Address2" type="text" size="30" maxlength="60" /></td>
        <td class="status">&nbsp;</td>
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
    <td valign="top"><p><span style="font-family:Calibri; font-size:28px; font-weight:bold; color:#0057a8;">Enrollment:</span></p></td>
    <td><p>Please submit your completed Enrollment Form by clicking the &quot;Submit&quot; button above. Once you have submitted your enrollment form, please email a <strong>current half-page bio</strong> to <a href="mailto:cli@connectiveleadership.com">cli@connectiveleadership.com</a>.</p></td>
    </tr>
  <tr>
    <td valign="top"><p><span style="text-align:center; font-family:Calibri; font-size:28px; font-weight:bold; color:#0057a8;">Rates:</span> </p></td>
    <td><p>
      For Profit: <%Response.Write(Session("ats_for_profit"))%><br />
      Government: <%Response.Write(Session("ats_govt"))%><br />
      Non-Profit: <%Response.Write(Session("ats_non_profit"))%><p>
      (This includes a $100 non-refundable security deposit per person).</td>
    </tr>
  <tr>
    <td valign="top"><p><span style="text-align:center; font-family:Calibri; font-size:28px; font-weight:bold; color:#0057a8;">Payment:</span> </p></td>
    <td><p>Please send your payment IN FULL via check payable to the <strong>&quot;Connective Leadership Institute&quot;</strong> to:<br /><br /><strong>Connective Leadership Institute<br />
      1520 E. California Blvd.<br />Pasadena, CA 91106</strong></p>
      <p>If you prefer to use a credit card, please call us at +1 (626) 584-5800, and we will process your order through <strong>PayPal</strong>.</p></td>
    </tr>
  <tr>
    <td valign="top"><p><span style="text-align:center; font-family:Calibri; font-size:28px; font-weight:bold; color:#0057a8;">Early Bird:</span> </p></td>
    <td><p>To receive the <strong>$150 Early Bird Discount</strong>, you must submit your completed Enrollment Form <strong>AND</strong> your Advanced Training Seminar (ATS) payment <u>IN FULL</u> by<strong><em>
      <%Response.Write(Session("ats_early_bird"))%></em></strong>.</p></td>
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

<div class="left_column"; style="width:250px; height:1300px;
    float:left;
    background-color:#90a2cb;
    background-image:url(/images/enrollmentform/leftcolumnbg.png);
    ">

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
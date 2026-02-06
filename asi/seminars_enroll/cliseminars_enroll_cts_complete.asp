<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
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

<div style="width:1000px; height:auto; margin:0px auto; background-color:#fff;">


<div style="width:750px;
	background-image:url(/images/enrollmentform/swoosh.png);
    background-repeat:no-repeat;
    float:right;" class="right_column";>
    
  <center><img src="/images/enrollmentform/header.png" width="700" height="73" alt="CLI Header" style="margin-top:50px; margin-bottom:30px;" /></center>
<p style="text-align:center; font-family:Calibri; font-size:28px; font-weight:bold; color:#0057a8; margin-bottom:0px;">Certification Training Seminar (CTS)</p>
<p style="	font-family: Calibri;	font-size: 28px;	font-weight: bold;	color: #870d0f;	text-align:center; margin-top:0px; margin-bottom:0px;">
  <%Response.Write(Session("cts_date_formatted"))%>
</p>
<p style="text-align:center; font-family:Calibri; font-size:22px; color:#666666; margin-top:10px; margin-bottom:0px;">California Institute of Technology</p>
<p style="text-align:center; font-family:Calibri; font-size:22px; color:#666666; margin-top:0px; margin-bottom:0px;">Pasadena, CA</p>
<p style="text-align:center; font-family:Calibri; font-size:26px; font-weight:bold; color:#0057a8; margin-bottom:0px; margin-top:0px;">ENROLLMENT FORM</p>

<div style="width:600px; margin:0 auto;">
  <div style="background-color:#FF9;">
  <p align="center"><strong>Thank you for submitting the Enrollment Form for the Certification Training Seminar (CTS).</strong></p>
  <p align="center"><strong>Please follow the instructions below to complete your enrollment.</strong></p>
<p align="center"><strong>Please contact us if you do not have a response  within two business days. </strong></p>
<p align="left">1. Send a current one page bio to <a href="mailto:cli@connectiveleadership.com">cli@connectiveleadership.com</a></p>
<p align="left">2. Make Payment</p></div>
<table border="0" cellspacing="0" cellpadding="3">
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
<p align="center"><a href="http://assess.connectiveleadership.com">www.connectiveleadership.com</a><br>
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
</body>
</html>

<%@ Language=VBScript %>
<%
Response.Status="301 Moved Permanently"
Response.AddHeader "Location","https://www.connectiveleadership.com/about/"
%> 
<%
	menuName = "about"
	submenuName = "abo"
	
%>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<title>CLI - Site info about people - seminars - the L-BL Inventories - articles</title>
<!--#include virtual="/includes/stylesheet.asp" -->
<style>
/* COLORED OUTSET BUTTONS */

.outset-colored {
	font-family: Helvetica, Verdana, Arial, sans-serif;
	font-size: 14px;
	list-style-type: none;
	margin: 10px 0 0 10px;
}

.outset-colored ul { list-style-type: none; display: block; }

.outset-colored li {
	float: left;
	height: 30px;
	margin: 0 8px 7px 0;
}

.outset-colored li a {
	color: #424242;
	float: left;
	font-size: 16px;
	font-weight: bold;
	height: 24px;
	padding-left: 27px;
	padding-top: 6px;
	position: relative;
	text-decoration: none;
	border: 1px solid #bfc1c6;
	border-radius: 5px;
	background-color: #D8D9DD;
	-moz-border-radius: 5px;
	-webkit-borer-radius: 5px;	
}

/* EMAIL */
.outset-colored li a.email {
	background: -moz-linear-gradient(#ff6666, #cc0000 10%, #c40202);
	background: -webkit-gradient(linear,left top,left bottom,color-stop(0, #ff6666),color-stop(.10, #cc0000),color-stop(1, #c40202));
	color: #f3f3f3;
	border: 1px solid #c40202;
}

.outset-colored li a:hover.email {
	background: -moz-linear-gradient(#c40202, #cc0000 1%, #e03434 10%, #e03434);
	background: -webkit-gradient(linear,left top,left bottom,color-stop(0, #c40202),color-stop(.01, #cc0000),color-stop(.10, #e03434),color-stop(1, #e03434));
}

/* LINKEDIN */
.outset-colored li a.linkedin {
	background-color:#38a5dc;
	background: -moz-linear-gradient(#7cd0fb, #38a5dc 10%, #2c83ae);
	background: -webkit-gradient(linear,left top,left bottom,color-stop(0, #7cd0fb),color-stop(.10, #38a5dc),color-stop(1, #2c83ae));
	color: #f3f3f3;
	border: 1px solid #2c83ae;
}

.outset-colored li a:hover.linkedin {
	background: -moz-linear-gradient(#2c83ae, #38a5dc 1%, #41b9f6 10%, #41b9f6);
	background: -webkit-gradient(linear,left top,left bottom,color-stop(0, #2c83ae),color-stop(.01, #38a5dc),color-stop(.10, #41b9f6),color-stop(1, #41b9f6));
}

/* FACEBOOK */
.outset-colored li a.facebook {
	background-color:#4c72c3;
	background: -moz-linear-gradient(#7aa3f7, #4c72c3 10%, #3b5998);
	background: -webkit-gradient(linear,left top,left bottom,color-stop(0, #7aa3f7),color-stop(.10, #4c72c3),color-stop(1, #3b5998));
	color: #f3f3f3;
	border: 1px solid #3b5998;
}

.outset-colored li a:hover.facebook {
	background: -moz-linear-gradient(#3b5998, #4c72c3 1%, #5c8aea 10%, #5c8aea);
	background: -webkit-gradient(linear,left top,left bottom,color-stop(0, #3b5998),color-stop(.01, #4c72c3),color-stop(.10, #5c8aea),color-stop(1, #5c8aea));
}

/* TWITTER */
.outset-colored li a.twitter {
	background-color:#24bce6;
	background: -moz-linear-gradient(#8ae0fd, #24bce6 10%, #1e9ec1);
	background: -webkit-gradient(linear,left top,left bottom,color-stop(0, #8ae0fd),color-stop(.10, #24bce6),color-stop(1, #1e9ec1));
	color: #f3f3f3;
	border: 1px solid #1e9ec1;
}

.outset-colored li a:hover.twitter {
	background: -moz-linear-gradient(#1e9ec1, #24bce6 1%, #33ccff 10%, #33ccff);
	background: -webkit-gradient(linear,left top,left bottom,color-stop(0, #24bce6),color-stop(.01, #33ccff),color-stop(.10, #33ccff),color-stop(1, #33ccff));
}

/* FLICKR */
.outset-colored li a.flickr {
	background: -moz-linear-gradient(#fc75ba, #e10374 10%, #c10263);
	background: -webkit-gradient(linear,left top,left bottom,color-stop(0, #fc75ba),color-stop(.10, #e10374),color-stop(1, #c10263));
	color: #f3f3f3;
	border: 1px solid #c10263;
}

.outset-colored li a:hover.flickr {
	background: -moz-linear-gradient(#c10263, #e10374 1%, #ff0283 10%, #ff0283);
	background: -webkit-gradient(linear,left top,left bottom,color-stop(0, #c10263),color-stop(.01, #e10374),color-stop(.10, #ff0283),color-stop(1, #ff0283));
}

.outset-colored li a img {
	height: 16px;
	left: 7px;
	margin-right: 7px;
	position: absolute;
	top: 7px;
	width: 16px;
   border: none;
}

.outset-colored li a span {
	display: block;
	height: 22px;
	padding-right: 7px;
	overflow: hidden;
	/*width: 70px; Add a width here if you want all the buttons to be the same size.*/
}

span.site { font-size: 14px; line-height: 20px; }
</style>
</head>

<body>
<!--#include virtual="/includes/banner.asp" -->
    
    <div id="main_content">
<!--#include virtual="/includes/asiinfonav.asp" -->


<div id="center_content_fill_with_sidebar">
   
    <h1>About Us</h1>
<div style="float:left;">
<div style="float:right; width:220px; clear:none;">
<div class="outset-colored">
	<ul>
		<li>
			<a href="http://www.linkedin.com/groups/Connective-Leadership-Achieving-Styles-3208135/about" title="CLI LinkedIn Page" class="linkedin" target="_blank">
				<img src="/images/social_media_buttons/linkedin_white.png" alt="LinkedIn icon" />
				<span class="site">CLI on LinkedIn</span>
			</a>
		</li>
		<li>
			<a href="https://www.facebook.com/pages/Connective-Leadership-Institute/186115304737334" title="CLI Facebook Page" class="facebook" target="_blank">
				<img src="/images/social_media_buttons/facebook_white.png" alt="Facebook icon" />
				<span class="site">CLI on Facebook</span>
			</a>
		</li>
		<li>
			<a href="https://twitter.com/ConnectiveLead" title="CLI Twitter Page" class="twitter" target="_blank">
				<img src="/images/social_media_buttons/twitter_white.png" alt="Twitter icon" />
				<span class="site">CLI on Twitter</span>
			</a>
		</li>
	</ul>
</div> 
</div>           
      <p>The Connective Leadership Institute (formerly the Achieving Styles Institute) is a leadership development and research firm. Its mission is to provide leaders globally and locally with visionary, but pragmatic, research–based Connective Leadership&trade; Development programs and strategies for succeeding in a world where interdependent, but diverse, groups must live and work together productively.</p>
      <p>In a world where inclusion is critical and connection inevitable, the Institute offers sound, realistic alternatives for improving leadership practice, stimulating innovation, encouraging &quot;hot groups,&quot; implementing change, and dealing with crisis. The Institute's unique Connective Leadership&trade; Model, based on the underlying behavioral Achieving Styles&trade; Model, offers rigorously-developed assessment tools (ASI, OASI, ASSET, and ASI360).</p>
      <p>The Connective Leadership Institute presents certification seminars to train leadership development experts, organizational consultants, human resource specialists, executive coaches, and professional leaders to use the Connective Leadership&trade;/Achieving Styles&trade; Models and the seven rigorously-designed and tested Achieving Styles&trade; Assessments. The Institute also provides tailor-made organizational consultations, executive seminars, and executive coaching. <br />
</div>
      
      </p>
  <div style="width:30px; float:left; margin-top:18px; clear:both;"><img src="http://assess.connectiveleadership.com/images/system/icon_check.gif"></div>
  <div style="width:570px;; float:left;"><a href="http://assess.connectiveleadership.com/asi/instrument-applications.asp" style="clear:none;"><p>Learn how your group or organization can benefit from our Connective Leadership&trade; Development Program and specifically-tailored consultations.</a></div>
<div style="clear:both;"><p align="center"><strong><img src="/images/div_curly.gif" /></strong></p></div>
          <p align="center"><strong>Connective Leadership Institute Contact Information:</strong><br />
<div style="float:left; width:100%;">
            <p align="center">
            Pasadena, California 91106<br />
<%
	response.Write("Tel.: " &  Application("phoneNum") )
	response.Write("<br>Fax: " &  Application("faxNum"))
%>            
            <br /><a href="javascript:window.location='mail'+'to:'+'cli'+'@'+'ConnectiveLeadership'+'.'+'com';" onmouseover="window.status='mail'+'to:'+'asi'+'@'+'ConnectiveLeadership'+'.'+'com';   return true;" onmouseout="window.status='';return true;"><img src="http://assess.connectiveleadership.com/images/email_main.gif" border="0" height="18" width="200" /></a><br />
            Web site support: <br />
            <a href="javascript:window.location='mail'+'to:'+'tech'+'@'+'ConnectiveLeadership'+'.'+'com';" onmouseover="window.status='mail'+'to:'+'tech'+'@'+'ConnectiveLeadership'+'.'+'com';   return true;" onmouseout="window.status='';return true;"><img src="http://assess.connectiveleadership.com/images/email_admin.gif" border="0" height="18" width="200" /></a></p>
          <p align="center">The CLI Office is Open: Monday - Friday | 9am - 5pm | Closed from 12pm - 1pm For Lunch</p>
    </div>
</div>



    <div style=" clear:both;"></div>
    </div><!--end of main content-->
 

<!--#include virtual="/includes/cli_footer.asp" -->
 
</div> <!--end of main container-->
</body>
</html>

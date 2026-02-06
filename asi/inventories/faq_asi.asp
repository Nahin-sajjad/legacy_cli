<%@ Language=VBScript %>
<%
Response.Status="301 Moved Permanently"
Response.AddHeader "Location","https://www.connectiveleadership.com/assessments/"
%> 
<%
	menuName = "inv"
	submenuName = "info"
%>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<title>CLI - Site info about people - seminars - the L-BL Inventories - articles</title>
<!--#include virtual="/includes/stylesheet.asp" -->
<style>
	#box {
	background-color:#ffffff;
	border: 1px solid #00C;
	margin-top:15px; padding:8px;
	}
</style>
</head>

<body>
<!--#include virtual="/includes/banner.asp" -->
    
    <div id="main_content">
<!--#include virtual="/includes/nav_inventories.asp" -->


<div id="center_content_fill_with_sidebar">
    
      <h1>Frequently Asked Questions</h1>
      <div style="background-color:#ffffff; border: 1px solid #cccccc;">
        <ul>
          <li><a href="faq_asi.asp#login">The username and password I have do not work. 
          What should I do?</a></li>
          <li><a href="faq_asi.asp#valid">How do I get a valid username and password?</a></li>
          <li><a href="faq_asi.asp#submit">How do I submit the inventory?</a></li>
          <li><a href="faq_asi.asp#properly">How do I know the results were submitted properly?</a></li>
          <li><a href="faq_asi.asp#error">What shall I do when there is an error message after clicking the 'submit' button when I am using a <em>non-networked</em> computer?</a></li>
          <li><a href="faq_asi.asp#errornet">What shall I do when there is an error message after clicking the 'submit' button when I am using a <em>networked</em> computer?</a></li>
          <li><a href="faq_asi.asp#browsers">With which internet browsers does the inventory work?</a></li>
          <li><a href="/asi/instrument_results_view.asp">How do I view the results?</a></li>
        </ul>
      </div>
      <div id="box"><h6><a name="login"></a>The username and password I have do not work.  What should I do?</h6>
        <em>Probable cause</em>: The username / password combo is not valid.<br />
<br />
<em>Possible solution</em>: Try re-entering the username / password and type carefully. Watch for 0's (zeros) and the letter 'O'. Usernames and passwords are not case-sensitive.<br />
* Note: The ASI Inventory database was upgraded 4/26/2001, and all ASI ID#'s have changed. If you submitted an inventory before this date, you may email the Iinstitute and request your new ASI ID#.</div>
      <div id="box"><h6><a name="valid" id="valid"></a>How do I get a valid username and password?</h6>
        As part of a group, you have been assigned a username and password that are needed for accessing the Achieving Styles Inventories. If you did not receive them or need them again, please contact the Institute and request the codes. </div>
      <div id="box"><h6><a name="submit" id="submit"></a>How do I submit the inventory?</h6>
      There are three sections to each inventory.  After completing a               section of the inventory, click on the button that asks to submit               that section.  Ex. (submit Section 1)</div>
      <div id="box"><h6><a name="properly" id="properly"></a>How do I know the results were submitted properly?</h6>
        After completing Section 3 of the inventory, click the 'submit   Section 3' button.  There may be a pause as the inventory is processed.  A   confirmation screen will appear confirming that the inventory has been               submitted correctly. The message, &quot;Thank you for submitting   your               Achieving Styles Inventory&quot; will be displayed, as well as   your               name, time submitted, and email address.<br />
        <br />
      If the   confirmation screen does not appear within a minute, check to see that   your internet connection is still working.  Press 'Stop' in your browser   and reconnect if needed.  Press the 'Submit Section 3' button on the   inventory to re-submit the inventory.</div>
      <div id="box"><h6><a name="error" id="error"></a>What shall I do when there is an error message after clicking the 'submit' button when I am using a non-networked computer?</h6>
<em>Probable Cause:</em> Your computer has been disconnected from the  internet.<em><br /><br />
Possible               Solution:</em> Check to see that you are still connected to the               internet.  If you are not, you can re-connect and still submit the inventory. Do this without closing your               internet browser window.  Click the 'submit' button on the inventory when you are re-connected. </div>
      <div id="box"><h6><a name="errornet" id="errornet"></a>What shall I do when there is an error message after clicking the 'Submit' button when I am using a networked computer?</h6>
      <em>Probable Cause:</em> The networked computer in your office uses an   internet security system that is interfering with the processing system   the ASI inventories require. Computers connected to a network may have   security 'firewalls' in place that will not allow certain types of data   transmissions.<em><br /><br />
      Possible               Solution:</em> Try using a computer connected directly to   the               internet and not through a network. The computer / IT   specialist at your office may be able to adjust the internet security   features of your network.</div>
      <div id="box"><h6><a name="browsers" id="browsers"></a>With which internet browsers does the inventory work?</h6>
      The ASI online inventories have been submitted using the <a href="http://www.mozilla.com/en-US/" target="_blank">Mozilla FireFox</a> version 1.5.0.10, Netscape Navigator version 3.0, Microsoft Internet   Explorer version 4.0, and AOL version 4.0 web browsers.  More recent   versions of these browsers will also work.  JavaScript processing is   required and automatic with Mozilla FireFox and Internet Explorer.  The   'Enable JavaScript' setting can be manually adjusted in most browsers   through the 'Tools' or 'Options' menu.</div>
      <p>&nbsp;</p>
</div>

    <div style=" clear:both;"></div>
    </div><!--end of main content-->
 
<!--#include virtual="/includes/cli_footer.asp" -->     

</div> <!--end of main container-->
</body>
</html>

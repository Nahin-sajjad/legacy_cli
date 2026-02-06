<%
	menuName = "inv"
	
'	+++++	Define page vars
	extraWidth = 10
	tableWidth = 680 - extraWidth
	colSpan = 2
	menuWidth = 240
	
	pageTitle = "Frequently Asked Questions"
	basePageTitle = "<a href='../asi/instrument_overview.asp' class='linkHeading'>Inventories:</a>&nbsp;"
	
	pageIconHtml = "<img src='../images/system/icon_system_asi.gif' width='18' height='18' border='0'><img src='../images/system/icon_system_oasi.gif' width='18' height='18' border='0'><img src='../images/system/icon_system_asset.gif' width='18' height='18' border='0'>"
	
%>
<html>
<head>
<title><%=application("baseTitle")%></title>
<meta name="description" content="The Connective Leadership Institute is a management, consulting, training, and research firm whose mission is to assist individuals and organizations in achieving their goals more effectively.">
<meta name="keywords" content="Achieving Styles,achieving,connective leadership,connective,leadership,edge,jean,lipman,blumen,sociology,behaviors,job satisfaction,psycology,interdependent,connective era,organizational,ASI,OASI,ASSET,inventory,instrument">

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background="../images/background.gif">

<!--#include virtual='/ssi/banner.asp'-->

<div align='center'><center>
<table class='tableStyle1m' width='<%=tableWidth+extraWidth%>' cellpadding='0' cellspacing='0'>
  <tr>
    <td align='left' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td align='right'><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class='fontMed' border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth+extraWidth%>">
  <tr>
	<td valign='top'>
	<table class='tableStyle2m' border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth-menuWidth%>">
	  <tr>
		<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
		<td width="<%=tableWidth-20-menuWidth%>"><img src="../images/spacer.gif" width="<%=tableWidth-20-menuWidth%>" height="1"></td>
	  </tr>
	  <tr>
		<td colspan='<%=colSpan%>'><ul>
		  <li><a href="faq_asi.asp#login" class='linkMed'>The username and password I have do not work.<br>What should I do?</a>
		  <li><a href="faq_asi.asp#valid" class='linkMed'>How do I get a valid username and password?</a>
		  <li><a href="faq_asi.asp#submit" class='linkMed'>How do I submit the inventory?</a>
		  <li><a href="faq_asi.asp#properly" class='linkMed'>How do I know the results were submitted properly?</a>
		  <li><a href="faq_asi.asp#error" class='linkMed'>What shall I do when there is an error message after clicking the 'submit' button when I am using a non-networked computer?</a>
		  <li><a href="faq_asi.asp#errornet" class='linkMed'>What shall I do when there is an error message after clicking the 'submit' button when I am using a networked computer?</a>
		  <li><a href="faq_asi.asp#browsers" class='linkMed'>With which internet browsers does the inventory work?</a></li>
		  <li><a href="../asi/instrument_results_view.asp" class="linkMed">How do I view the results?</a></li>
		</ul>
		</td>
	  </tr>
	</table>
	</center></div>

	<div align="center"><center>
	<table class='tableStyle2m' border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth-menuWidth+extraWidth%>">
	  <tr>
	    <td class='fontHeading'>The <a name="login">user</a>name and password I have do not work.&nbsp;&nbsp;What should I do?</td>
	  </tr>
	  <tr>
		<td class='fontMed'><em>&nbsp;&nbsp;Probable cause:</em> The username / password combo is not valid.
		<br>&nbsp;<br>&nbsp;&nbsp;<em>Possible solution:</em> Try re-entering the username / password and type carefully.  Watch for 0's (zeros) and the letter 'O'. Usernames and passwords are not case-sensitive.<br><font color="#cc0000">* Note:</font> The ASI Inventory database was upgraded 4/26/2001 and all ASI ID#'s have changed.  If you submitted an inventory before this date you may email the institute and request the new ASI ID#.</td>
	  </tr>
	  <tr>
	    <td class='fontHeading'>&nbsp;<br>How do I get a <a name="valid">valid</a> username and password?</td>
	  </tr>
	  <tr>
		<td class='fontMed'>&nbsp;&nbsp;As part of a group, you have been 
	            assigned a username and password that are needed for accessing the 
	            Achieving Styles Inventories. If you did not receive them or need 
	            them again <a href='../asi/info_request.asp?a=codes' class='linkMed'>contact the Institute and request the codes.</a></td>
	  </tr>
	</table>
	</td>
	<td valign='top' width="<%=extraWidth%>"><img src="../images/spacer.gif" width="<%=extraWidth%>" height="2"></td>
	<td valign='top'><!--#include virtual='/asi/instrument_nav.asp'--></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class='tableStyle2m' border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth+extraWidth%>">
  <tr>
    <td class='fontHeading'>How do I <a name="submit">submit</a> the inventory?</td>
  </tr>
  <tr>
	<td class='fontMed'>&nbsp;&nbsp;There are three sections to each inventory.&nbsp;&nbsp;After completing a 
            section of the inventory, click on the button that asks to submit 
            that section.&nbsp;&nbsp;Ex. (submit section1)</td>
  </tr>
  <tr>
    <td class='fontHeading'>&nbsp;<br>How do I know the results were submitted <a name="properly">properly</a>?</td>
  </tr>
  <tr>
	<td class='fontMed'>&nbsp;&nbsp;After completing section 3 of the inventory, click the 'submit section3' button.  There may be a pause as the inventory is processed.  A confirmation screen will appear confirming that the inventory has been 
            submitted correctly. The message &quot;Thank you for submitting your 
            Achieving Styles Inventory&quot; will be displayed as well as your 
            name, time submitted, and email address.<br>&nbsp;<br>&nbsp;&nbsp;If the confirmation screen does not appear within a minute check to see that your internet connection is still working.  Press 'Stop' in your browser and reconnect if needed.  Press the 'Submit section 3' button on the inventory to re-submit the inventory.</td>
  </tr>
  <tr>
    <td class='fontHeading'>&nbsp;<br>What shall I do when there is an <a name="error">error</a> message after clicking the 'submit' button when I am using a non-networked computer?</td>
  </tr>
  <tr>
	<td class='fontMed'>&nbsp;&nbsp;<em>Probable cause:</em> Your computer has been disconnected from internet. If your computer uses a modem and the phone line then the dial up connection may have timed out while you were answering the questions on the inventory.
            Some computers automatically disconnect after 15 minutes of modem inactivity while others never do.</p>
    <p>&nbsp;&nbsp;<em>Possible 
            Solution:</em> Check to see that you are still connected to the 
            internet.  If you are not you can re-connect and still submit the inventory. Do this without closing your 
            internet browser window.  Click the 'submit' button on the inventory when you are re-connected.</td>
  </tr>
  <tr>
    <td class='fontHeading'>&nbsp;<br>What shall I do when there is an <a name="errornet">error</a> message after clicking the 'Submit' button when I am using a networked computer?</td>
  </tr>
  <tr>
	<td class='fontMed'>&nbsp;&nbsp;<em>Probable cause:</em> The networked computer in your office uses an internet security system that is interfering with the processing system the ASI instruments require. Computers connected to a network may have security 'firewalls' in place that will not allow certain types of data transmissions.</p>
    <p>&nbsp;&nbsp;<em>Possible 
            Solution:</em> Try using a computer connected directly to the 
            internet and not through a network. The computer / IT specialist at your office may be able to adjust the internet security features of your network. (If you're nice)</td>
  </tr>
  <tr>
    <td class='fontHeading'>&nbsp;<br>With which internet <a name="browsers">browsers</a> does the inventory work?</td>
  </tr>
  <tr>
	<td class='fontMed'>&nbsp;&nbsp;The ASI online inventories have been submitted using the <a href='http://www.mozilla.com/en-US/' class='linkMed' target='_blank'>Mozilla Foxfire</a> version 1.5.0.10, Netscape Navigator version 3.0, Microsoft Internet Explorer version 4.0 and AOL version 4.0 web browsers.  More recent versions of these browsers will also work.  JavaScript processing is required and automatic with Mozilla Foxfire and Internet Explorer.  The 'Enable JavaScript' setting can be manually adjusted in most browsers through the 'Tools' or 'Options' menu.</td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><a href="../instruments/usingtheASI.asp" class="linkMed" onMouseOver="iconNextStep.src=icon_arrow_hover.src" onMouseOut="iconNextStep.src='../images/system/icon_arrow.gif'"><img name="iconNextStep" src="../images/system/icon_arrow.gif" width="32" height="30" align="left" border="0" style="margin-right: 6px;"><b>Learn more,<br>Instructions to use an Inventory</b></a></td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer.asp'-->

</body>
</html>

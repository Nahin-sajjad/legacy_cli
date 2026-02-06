<%
	menuName = "inv"
	
'	+++++	Define page vars
	extraWidth = 10
	tableWidth = 680 - extraWidth
	colSpan = 3
	menuWidth = 230
	
	pageTitle = "Simplified instructions to use an Inventory"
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

<div align="center"><center>
<table class="tableStyle1m" width="<%=tableWidth+extraWidth%>" cellpadding="0" cellspacing="0">
  <tr>
    <td align="left" height="26"><%=basePageTitle%><%=pageTitle%></td>
    <td align="right"><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<form id="form1" name="form1">
	
<div align="center"><center>
<table class="fontMed" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth+extraWidth%>">
  <tr>
	<td valign="top">
	<table class="tableStyle2m" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth-menuWidth%>">
	  <tr>
		<td colspan="<%=colSpan%>">The instructions on this page are a set of <strong>simplified instructions</strong>.<br><a href='../<%=application("documentsFolder")%>/instructions_for_taking_inventories.pdf' class='linkMed' target='_blank'><img src='../images/system/icon_doctype_pdf.gif' width='18' height='18' border='0'>&nbsp;Click here to view detailed instructions for using an Inventory</a><br>&nbsp;</td>
	  </tr>
	  <tr>
		<td colspan="<%=colSpan%>"><strong>Step 1.</strong><br><a href="../instruments/info.asp"><img src="../images/logo_inventories.gif" border="0" align="right" WIDTH="100" HEIGHT="100"></a>Go to the Achieving Styles website at <a href="http://assess.connectiveleadership.com" class="linkMed">www.ConnectiveLeadership.com</a>
		<br>&nbsp;<br><strong>Step 2.</strong><br>Select '<a href="../instruments/info.asp" class="linkMed">Use an ASI inventory online</a>'<br><small>(Or click on the L-BL Inventory graphic image)<br>&nbsp;</td>
	  </tr>
	  <tr>
	    <td colspan="<%=colSpan%>"><strong>Step 3.</strong><br>Select '<a href="../instruments/info_group.asp" class="linkMed">Use an Inventory as part of a pre-paid group</a>'<br>&nbsp;</td>
	  </tr>
	  <tr>
	    <td colspan="<%=colSpan%>"><strong>Step 4.</strong><br>Log In to use an Inventory as part of a pre-paid group:<br>&nbsp;<br>You will be asked to enter the username and password assigned to your group. They are assigned by the ASI and will be provided to you by your group leader or project coordinator. Enter this information and click the <input type="submit" class="submit" value="Login" id="submit2" name="submit2"> button.<br>&nbsp;</td>
	  </tr>
	  <tr>
	    <td colspan="<%=colSpan%>"><strong>Step 5.</strong><br>After sucessfully logging in as part of group you will be asked to choose the Inventory you would like to use.</td>
	  </tr>
	  <tr valign="top">
	    <td align="middle" width="33%"><a href="instrument.asp?lblVersion=13R"><img src="../images/lbl_asi.gif" width="80" height="55" border="0" align="top"></a></td>
	    <td align="middle" width="33%" valign="top"><a href="../instruments/info.asp"><img src="../images/lbl_oasi.gif" width="80" height="55" border="0" align="top"></a></td>
	    <td align="middle" width="33%" valign="top"><a href="../instruments/info.asp"><img src="../images/lbl_asset.gif" width="80" height="55" border="0" align="top"></a></td>
	  </tr>
	  <tr>
	    <td colspan="<%=colSpan%>">In most cases only one Inventory will be available for your group.  If there is more than one option available choose the Inventory you were directed to use by the group leader.</td>
	  </tr>
	</table>
	</center></div>
	</td>
	<td valign="top" width="<%=extraWidth%>"><img src="../images/spacer.gif" width="<%=extraWidth%>" height="2"></td>
	<td valign="top"><!--#include virtual='/asi/instrument_nav.asp'--></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2m" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth+extraWidth%>">
  <tr>
	<td><strong>Step 6.</strong><br>A consent form will be displayed.  Please read the consent form carefully so that you understand how the ASI will use the information you are providing. Click the <input class="submit" type="button" name="accept2" value="I voluntarily consent to participate in this research"> button to accept the terms and continue.<br>&nbsp;</td>
  </tr>
  <tr>
	<td><strong>Step 7.</strong><br>The Individual Achieving Styles Inventory (ASI) - Section 1:
	<br>&nbsp;<br>Enter your personal information. Then click the <img src="images/button_section1.gif" WIDTH="131" HEIGHT="28" align="middle"> button.</td>
  </tr>
  <tr>
	<td><strong>Step 8.</strong><br>Instructions for using Section two of the Inventory will be displayed. Please do not use the 'Back' or 'Previous' button in your browser. Doing so would erase all your answers.
	<br>Review the Section 2 directions. Then click the <img src="images/button_begin2.gif" align="middle" width="131" height="28">&nbsp;button.<br>&nbsp; </td>
  </tr>
  <tr>
	<td><strong>Step 9.</strong><br>The Individual Achieving Styles Inventory (ASI) - Section 2:
	<br>&nbsp;<br>Allow Section 2 to load completely. Then begin answering the questions.<br>After answering all 45 questions, click the <img src="images/button_section2.gif" align="middle" WIDTH="155" HEIGHT="28">button.<br>&nbsp; </td>
  </tr>
  <tr>
	<td><strong>Step 10.</strong><br>The Individual Achieving Styles Inventory (ASI) - Section 3: Demographic Data
	<br>&nbsp;<br>Answer all the questions on this page. Then click the <img src="images/button_section3.gif" align="middle" width="131" height="28">&nbsp;button.
	<br>The information you submitted will now be processed and saved.<br>&nbsp;</td>
  </tr>
  <tr>
	<td><strong>Step 11.</strong><br>The following Inventory confirmation message will display once the Inventory has been processed:<br>&nbsp;</td>
  </tr>
      <tr>
		<td align="middle"><b>Thank you for submitting your<br>L-BL Achieving Styles Individual Inventory.</b><br>
		<br>The Inventory was <font color="#008000">submitted properly</font><br>by FIRST_NAME LAST_NAME on THE_DATE, THE_TIME.<br>&nbsp;</td>
      </tr>
      <tr>
		<td>This indicates that the Institute has received all the data, and you have completed the Inventory.<br>&nbsp;</td>
      </tr>
      <tr>
      <td><strong>Step 12.</strong><br>You may be part of a group that is able to view the results online immediately after using an Inventory. If this is the case, in addition to the message already displayed on the confirmation page you will see a message reading:<br>&nbsp; </td>
    </tr>
    <tr>
      <td align="middle">Your ASI ID# is: ?????<br>Last name: ???????
      <br>&nbsp;<br>Please <b>print this page for your record</b>.
      <br>You will need your ASI ID# to view your results at any future time.
      <br>&nbsp;<br><b>You may view your results now by clicking the button below.</b>
      <br><input type="submit" class="submit" value="View your results now" id="submit3" name="submit3"><br>&nbsp; </td>
    </tr>
    <tr>
      <td>&nbsp;<br>Remember: The ASI ID# assigned to you is unique, and <b>you will need this number to view your results in the future</b>.
      <br>&nbsp;<br>If you provided an email address in Section 1 an email copy of the confirmation message will be sent to that email address. The instructions and Log In codes needed to view your results at any time in the future will be included in the email.</td>
    </tr>
  </table>
  </center></div>

<div align="center"><center>
<table class="tableStyle2m" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth+extraWidth%>">
  <tr>
    <td><strong>Step 13.</strong><br>Printing the results can be done at any time while viewing the results. Use the 'File &gt; Print' option in your browser to print a copy of your results.&nbsp; If you do not wish to print a copy, you can always
    <a href="../instruments/results.asp?passLevel=results" class="linkMed">view your results</a> again online at any time in the future.<br>&nbsp;</td>
  </tr>
  <tr>
    <td><strong>Using the Inventory</strong><br>
    If you are part of a pre-paid group which has been assigned a username and 
            password and are ready to use the Individual Achieving Styles 
            Inventory (ASI),&nbsp; go to step 5 to <a href="login_inventory.asp" class="linkMed">log in and begin the Inventory</a>.<br>&nbsp;</td>
  </tr>
  <tr>
    <td><strong>To View a Submitted Inventory:</strong><br>If you would like 
            to view the results of an inventory you submitted in the past, you 
            will need to enter your last name as you entered it in Section 1 and 
            the ASI ID# assigned to you. <a href="../instruments/results.asp?passLevel=results" class="linkMed">View past results</a>.<br>&nbsp; 
    </td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><a href="../instruments/faq_asi.asp" class="linkMed" onMouseOver="iconNextStep.src=icon_arrow_hover.src" onMouseOut="iconNextStep.src='../images/system/icon_arrow.gif'"><img name="iconNextStep" src="../images/system/icon_arrow.gif" width="32" height="30" align="left" border="0" style="margin-right: 6px;"><b>Learn more,<br>Frequently asked Inventory questions</b></a></td>
 </tr>
</table>
</center></div>

</form>
<!--#include virtual='/ssi/footer.asp'-->

</body>
</html>
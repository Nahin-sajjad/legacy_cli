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
</head>

<body>
<!--#include virtual="/includes/banner.asp" -->
    
    <div id="main_content">
<!--#include virtual="/includes/nav_inventories.asp" -->


<div id="center_content_fill_with_sidebar">
    
      <h1>How to take an Achieving Styles Inventory online</h1>
      <p><img src="/images/check.gif" height="20" width="20" /> Individuals associated with a group who have been assigned a username and password can <a href="/instruments/login_inventory.asp?passLevel=inventory.asp">click here</a>.</p>
      <p><img src="/images/check.gif" height="20" width="20" /> Individuals not associated with a group cannot take the Inventory at   this time. We regret this inconvenience and are working to make the   Inventories available to the public shortly.</p>
      <p>Do you need help?<br />
      The <a href="faq_asi.asp">frequently asked questions</a> page lists common questions and their solutions.</p>
      <p><a href="instrument_background.asp" class="linkMed" onmouseover="iconNextStep.src=icon_arrow_hover.src" onmouseout="iconNextStep.src='/images/system/icon_arrow.gif'"><img src="/images/system/icon_arrow.gif" alt="" name="iconNextStep" width="32" height="30" border="0" align="left" id="iconNextStep" style="margin-right: 6px;" /><b>Learn more,<br />
      Background of the ASI Models and Inventories</b></a></p>
      <p>
</div>

    <div style=" clear:both;"></div>
    </div><!--end of main content-->
 
<!--#include virtual="/includes/cli_footer.asp" -->     

</div> <!--end of main container-->
</body>
</html>

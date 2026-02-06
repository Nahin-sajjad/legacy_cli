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
    
    <h1>Inventories: Request A Study Group</h1>
      <p>Thank you for your interest in requesting a CLI Study  Group. In order to conduct a group through CLI, the group leader must be a CLI  Certified Practitioner (CP). To find a CLI-CP to host your group, please  contact CLI: email: <a href="mailto:cli@connectiveleadership.com">cli@connectiveleadership.com</a>,  Tel: <%response.Write(Application("phoneNum"))%>, Fax: <%response.Write(Application("faxNum")) %>. <br />
        <br />
If you would like to be trained as a CLI-CP, please join us for our upcoming  CLI Leadership Development Certification Training Seminar. Click here for more  information: <a href="http://assess.connectiveleadership.com/asi/cli_seminars.asp">http://assess.connectiveleadership.com/asi/cli_seminars.asp</a></div>

    <div style=" clear:both;"></div>
    </div>
    <!--end of main content-->
 
<!--#include virtual="/includes/cli_footer.asp" --><!--end of main container-->
</body>
</html>

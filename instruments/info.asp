<%@ Language=VBScript %>
<%
Response.Status="301 Moved Permanently"
Response.AddHeader "Location","/instruments/login_inventory.asp"
%> 
<%
'	version 8.0 5/14/2004
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	revised 8/1/2003 - Version 8.0 - foreign language coding added

'	if session("passAccess") <> "Yes" then session("passAccess") = ""

	'do not allow sessions to be active outside of inventory
	if session("resultsAccess") or session("asiAllowed") or session("oasiAllowed") or session("assetAllowed") or session("assetTaskAllowed") or session("assetPosAllowed") or session("aspAsiAllowed") or session("aspOasiAllowed") or session("asi360Allowed") or session("aspsi360Allowed") then
		response.redirect("login_inventory.asp?task=logout")
	end if
	
	'continue with user options
	Session.Timeout = 60' reset
	menuName = "inv"
	submenuName = "links"	

	if Request.QueryString("task") = "error" then
		%>	<!--#include virtual="/ssi/reset_sessions.asp"--><%
	end if
	
	if Request.QueryString("language") <> "" then session("language") = Request.QueryString("language")
	
	if session("language") = "" or isNull(session("language")) then session("language") = "usa"

	showLanguages = true ' for ssi/banner.asp
	imgOpen = "<img src='images/" & session("language") & "/"
	imgClose = ".gif' border='0'>"
	
	textCount = 24
	dim info()
	redim info(textCount)
	if session("language") = "usa" then
		info(1) = "<b>Achieving styles are the behavioral strategies that an individual characteristically uses to accomplish his or her goals.</b>"
		info(2) = "<b>Seven Achieving Styles Assessments have been developed to<br>address <a href='../asi/connective_leadership.asp' class='linkMed'>Connective Leadership</a> and its underlying behaviors;</b>"
		info(3) = "1) The L-BL Achieving Styles Individual Inventory (ASI), measures the nine related Achieving Styles that constitute an individual's connective leadership profile."
		info(4) = "3) The L-BL Organizational Achieving Styles Inventory (OASI), measures the Achieving Styles that an organization values and rewards."
		info(5) = "5) The Achieving Styles Situational Evaluation Technique (ASSET), measures any  specific position or task in terms of the Achieving Styles necessary for success."
		info(7) = "4) The fourth instrument, the Achieving Styles 360&deg; Feedback Inventory (ASI360), measures the individual Achieving Styles Profile of a focal person and the perceptions of that focal person's Achieving Styles Profile as seen by relevant peers, colleagues, direct reports, supervisors, clients/customers, acquaintances, etc."
		info(6) = "All seven assessments are based on the L-BL Model of Achieving Styles that serves as the behavioral foundation for Connective Leadership. These Assessments have been developed over thirty years of research, including fourteen revisions, and more than 25,000 cases from the U.S. and other countries."
		
'		info(8) = "By using these instruments in various combinations,<br>individuals can examine the fit between:"
'		info(8) = "Their own leadership profiles and the leadership expectations and reward structure of their organization;"
'		info(9) = "Their view of themselves and other people's perceptions of them;"
'		info(10) = "Their own leadership profile and those of their colleagues;"
'		info(11) = "The leadership demands of any given task, project, or situation and the leadership capabilities that they and others bring to the table."
'		info(8) = "<ul><li>" & info(8) & "</li><li>" & info(9) & "</li><li>" & info(10) & "</li><li>" & info(11) & "</li></ul>"' create ordered list
		
		info(12) = "Would you like to:"
		info(13) = "Take an Assessment <font face='arial' size='1'>( A password is assigned to you )</font>"
		info(14) = "Use an Inventory for your own personal interest"
		info(15) = "View your results if you've used an Assessment before"
		info(16) = "View your ASSET results if you've used the ASSET before"
		info(17) = "Learn more about the Achieving Styles Assessments"
		info(18) = "Logout from group " & session("groupCode")
		info(19) = "Logout from results viewing"
		info(20) = "<font color='#990000'>There has been an error using the Inventory.</font><br>&nbsp;<br>The error is most likely due to using the 'back' button<br>in your browser or not completing the inventory in 60 minutes.<br>Please try again.<br>&nbsp;"
		info(21) = "2) The Aspirational Achieving Styles Individual Inventory (A-ASI), measures the leadership behaviors that individuals aspire to use in the future to accomplish their goals."
		info(22) = "4) The Aspirational Organizational Achieving Styles Inventory (A-OASI), measures the leadership behaviors that an individual feels their organization should value and reward in the future."
		info(23) = "6) The Achieving Styles 360° Feedback Inventory (ASI360), measures the individual Achieving Styles Profile of a Focal Person and the perceptions of that Focal Person's Achieving Styles Profile as seen by relevant peers, colleagues, direct reports, supervisors, clients/customers, acquaintances, etc."
		info(24) = "7) The Aspirational Achieving Styles 360° Feedback Inventory (A-ASI360), measures the aspired Achieving Styles Profile of a Focal Person as see by that individual and the aspired Achieving Styles Profile a Focal Person as seen by relevant peers, colleagues, direct reports, supervisors, clients/customers, acquaintances, etc."
		else
			for c = 1 to textCount
				info(c) = imgOpen & "/info_" & c & imgClose
			next
			
	'		info(7) = info(7) & "<br>"
	'		info(8) = info(8) & "<br>" & info(9) & "<br>" & info(10) & "<br>" & info(11)
			info(18) = info(18) & " " & session("groupCode")
		
	end if ' session("language") = "usa"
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
    
      <h1><%=info(12)%></h1>
      <div style="background-color:#ffffff; border: 1px solid #cccccc;">
        <ul>
          <li><a href="login_inventory.asp?passLevel=inventory"><%=info(13)%></a></li>
          <li><a href="login_inventory.asp?passLevel=results"><%=info(15)%></a></li>
          <li><a href="/asi/instrument_overview.asp"><%=info(17)%></a></li>
			<%	if session("asiAllowed") or session("oasiAllowed") then %>
          <li><a href="login_inventory.asp?task=logout"><%=info(18)%></a></li>
          <% end if
		  if session("resultsAccess") then %>
          <li><a href="login_inventory.asp?task=logout"><%=info(19)%></a></li>
          <% end if %>
        </ul>
      </div>
	  <p><a href="login_inventory.asp?passLevel=inventory"><img src="/images/logo_inventories.gif" border="0" width="100" height="100" style="float:left; margin-right:15px;"></a>
	  <%=info(1)%>
	  <p><%=info(2)%></span>
      <p>      
      <p><%=info(3)%><br />
        &nbsp;<br />
        <%=info(21)%><br />
        &nbsp;<br />
        <%=info(4)%><br />
        &nbsp;<br />
        <%=info(22)%><br />
        &nbsp;<br />
        <%=info(5)%><br />
        &nbsp;<br />
        <%=info(23)%><br />
        &nbsp;<br />
        <%=info(24)%><br />
        &nbsp;<br />
      <%=info(6)%>                 
</div>

    <div style=" clear:both;"></div>
    </div><!--end of main content-->
 
<!--#include virtual="/includes/cli_footer.asp" -->     

</div> <!--end of main container-->
</body>
</html>

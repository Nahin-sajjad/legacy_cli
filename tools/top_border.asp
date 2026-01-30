<%
Response.Buffer = true

pageIconHtml = "<img src='../images/system/icon_system_intranet.gif' width='18' height='18' border='0'>"

gc=session("memberGroupCode")
%>
<!--#include virtual='/ssi/dbconn.asp'-->
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<link rel="stylesheet" href="../styles.css" type="text/css">
<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<title>Untitled Document</title>
</head>

<body topmargin="0px" bottommargin="0px">
<div style="border-top:3px solid #7b150b; width:100%; display:table; background-color:#7c8fb8; padding:5px;" class="tableStyle1a">
	<div style="float:left; font-size:18px; color:#333; padding-left:15px; padding-top:5px;">
    	<a href="/tools/account_admin.asp" target="_parent"><%=pageIconHtml%></a> <a href="/tools/account_admin.asp" class="linkLarge" target="_parent" style="color:#ffffff !important;">Certified Associates' Resource Center</a>
    	<br /><a href="http://www.connectiveleadership.com" class="linkSmall" target="_parent" style="color:#ffffff !important; padding-left:23px;">Connective Leadership Institute</a>
    </div>
	<div style="float:left; margin-left:20px;">
<%
'	Display groups down menu for leaders
	if session("accountType") = 2 then Response.Write(session("groupMenuHtml"))
	
'  <tr>
'	<td><a href="group_export.asp" class="navI" target="main2">Data Files and SPSS</a></td>
'  </tr>
%>
	</div>
    	
    <div style="float:right; padding-right:20px; padding-top:5px; color:#dddddd !important;">
	    <a href="account_edit.asp" class="linkLarge" target="main2" style="color:#ffffff !important;"><%=session("memberName")%></a>, Certified Associate
    	<br /><a href="account_login.asp?task=logout" class="linkSmall" target="main2" style="color:#ffffff !important; float:right; padding-left:5px;">[Log Out]</a><a href="account_edit.asp" class="linkSmall" target="main2" style="color:#ffffff !important; float:right; padding-right:5px;">[Edit Profile]</a>
	</div>
</div>
</body>
</html>

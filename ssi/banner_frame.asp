<%
	if application("siteDown") then Response.Redirect("../index_down.asp")
	menuName = "asi"
%>
<html>

<head><!-- banner_frame -->
<title></title>
<meta name="description" content="">
<meta name="keywords" content="">

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background="../images/background.gif">

<style>
.bannerMenu {
	font-weight: bold;
	font-size: 14px;
	color: #333333;
	font-family: verdana, helvetica, arial;
	text-decoration: none;
}
.bannerMenu:hover {
	font-weight: bold;
	font-size: 14px;
	color: #9933cc;
	font-family: verdana, helvetica, arial;
	text-decoration: none;
	background-color: #cccccc;
}

.bannerMenuA {
	font-weight: bold;
	font-size: 14px;
	color: #9933cc;
	background-color: #cccccc;
	font-family: verdana, helvetica, arial;
	text-decoration: none;
}
.bannerMenuA:hover {
	font-weight: bold;
	font-size: 14px;
	color: #9933cc;
	font-family: verdana, helvetica, arial;
	text-decoration: none;
	background-color: #cccccc;
}
</style>

<!-- banner -->
<div align='center'><center>
<a href='../index.asp'><img src='../images/banner_asi.gif' alt='Go to the CLI home page' border='0' width='680' height='74'></a><img src='../images/spacer.gif' width='16' height='10'>
</center></div>
<!-- end banner -->
<%
	if menuName <> "" then
%>

<div align='center'><center>
<table width='696' cellspacing='0' cellpadding='0'>
  <tr>
	<td width='680'>
	<table style='background-color:#CBE1FC; border: solid 1px #333333;' width='680' cellspacing='0' cellpadding='0'>
	    <tr>
		<!--<td align='center'><a target='_parent' class='<%if menuName="home" then Response.Write("bannerMenuA") else Response.Write("bannerMenu")%>' href='../index.asp'>Home</a></td>-->
		<td align='center'><a target='_parent' class='<%if menuName="about" then Response.Write("bannerMenuA") else Response.Write("bannerMenu")%>' href='/asi/cli_info.asp'>About Us</a></td>
		<!--<td align='center'><a target='_parent' class='<%if menuName="articles" then Response.Write("bannerMenuA") else Response.Write("bannerMenu")%>' href='../articles/index_articles.asp'>Articles</a></td>-->
		<td align='center'><a target='_parent' class='<%if menuName="asi" then Response.Write("bannerMenuA") else Response.Write("bannerMenu")%>' href='../asi/connective_leadership.asp'>Achieving Styles</a></td>
		<!--<td align='center'><a target='_parent' class='<%if menuName="books" then Response.Write("bannerMenuA") else Response.Write("bannerMenu")%>' href='../leadership/books.asp'>Books</a></td>-->
		<!--<td align='center'><a target='_parent' class='<%if menuName="seminars" then Response.Write("bannerMenuA") else Response.Write("bannerMenu")%>' href='../asi/asiseminars.asp'>Seminars</a></td>-->
		<td align='center'><a target='_parent' class='<%if menuName="inv" then Response.Write("bannerMenuA") else Response.Write("bannerMenu")%>' href='../asi/instrument_overview.asp'>Inventories</a></td><!--instruments_index-->
		<td align='center'><a target='_parent' class='<%if menuName="app" then Response.Write("bannerMenuA") else Response.Write("bannerMenu")%>' href='../asi/instrument_applications.asp'>Applications</a></td>
		<!--<td align='center'><a target='_parent' class='<%if menuName="p" then Response.Write("bannerMenuA") else Response.Write("bannerMenu")%>' href='../tools/group_index.asp'>Practitioners</a></td>-->
		<td align='center'><a target='_parent' class='<%if menuName="start" then Response.Write("bannerMenuA") else Response.Write("bannerMenu")%>' href='../tools/group_index.asp'>Get Started</a></td>
		<!--<td align='center'><a target='_parent' class='<%if menuName="cart" then Response.Write("bannerMenuA") else Response.Write("bannerMenu")%>' href='../<%=application("cartFolder")%>/cart_display.asp'>Cart</a></td>
		-->
	</tr>
	</table>
	</td>
	<td width='16'><img src='../images/spacer.gif' width='16' height='10'></td>
  </tr>
</table>
</center></div>
<%
	end if
%>
<img src='../images/spacer.gif' width='10' height='10'>
</body>
</html>
<!-- end banner -->


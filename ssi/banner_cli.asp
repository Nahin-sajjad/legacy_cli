<%
	if application("siteDown") then Response.Redirect("../index_down.asp")

%>

<!-- banner -->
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

<%
	if application("siteDown") then Response.Redirect("../index_down.asp")

	if showLanguages then
%>
		<!-- instrument banner -->
		<div align='center'><center>
		<img src='../images/banner_asi_flags.gif' useMap='#languageMap' alt='Go to the CLI home page' border='0' width='680' height='74'>
		</center></div>
		<% if IsEmpty(Eval("p_uid")) or IsNull(p_uid) then p_uid="" %>
		<map name="languageMap">
		  <area shape="rect" coords="0,25,681,49" href="../index.asp?task=logout">
		  <area shape="rect" coords="0,49,300,75" href="../index.asp?task=logout">
		  <area shape="rect" coords="0,0,66,75" href="../index.asp?task=logout">
		  <area shape="rect" coords="359,-1,427,20" href="../instruments/language_set.asp?language=usa">
		  <area shape="rect" coords="443,-1,496,20" href="../instruments/language_set.asp?language=thai">
		  <area shape="rect" coords="605,-1,679,20" href="../instruments/language_set.asp?language=chinese">
		  <area shape="rect" coords="511,-1,591,20" href="../instruments/language_set.asp?language=bulgarian">
		</map>
		<!-- end instrument banner -->
<%
		else
%>
			<!-- banner -->
			<div align='center'><center>
			<a href='../index.asp?task=logout'><img src='../images/banner_asi.gif' alt='Go to the CLI home page' border='0' width='680' height='74'></a>
			</center></div>
			<!-- end banner -->
<%
	end if
	
	if menuName <> "" then
%>

<div align='center'><center>
<table style='background-color:#CBE1FC; border: solid 1px #333333;' width='680' cellspacing='0' cellpadding='0'>
  <tr>
	<!--<td align='center'><a class='<%if menuName="home" then Response.Write("bannerMenuA") else Response.Write("bannerMenu")%>' href='../index.asp?task=logout'>Home</a></td>-->
	<td align='center'><a class='<%if menuName="about" then Response.Write("bannerMenuA") else Response.Write("bannerMenu")%>' href='../asi/asiinfo.asp'>About Us</a></td>
	<!--<td align='center'><a class='<%if menuName="articles" then Response.Write("bannerMenuA") else Response.Write("bannerMenu")%>' href='../articles/index_articles.asp'>Articles</a></td>-->
	<td align='center'><a class='<%if menuName="asi" then Response.Write("bannerMenuA") else Response.Write("bannerMenu")%>' href='../asi/connective_leadership.asp'>Achieving Styles</a></td>
	<!--<td align='center'><a class='<%if menuName="books" then Response.Write("bannerMenuA") else Response.Write("bannerMenu")%>' href='../leadership/books.asp'>Books</a></td>-->
	<!--<td align='center'><a class='<%if menuName="seminars" then Response.Write("bannerMenuA") else Response.Write("bannerMenu")%>' href='../asi/asiseminars.asp'>Seminars</a></td>-->
	<td align='center'><a class='<%if menuName="inv" then Response.Write("bannerMenuA") else Response.Write("bannerMenu")%>' href='../asi/instrument_overview.asp'>Inventories</a></td><!--instruments_index-->
	<td align='center'><a class='<%if menuName="app" then Response.Write("bannerMenuA") else Response.Write("bannerMenu")%>' href='../asi/instrument_applications.asp'>Applications</a></td>
	<!--<td align='center'><a class='<%if menuName="p" then Response.Write("bannerMenuA") else Response.Write("bannerMenu")%>' href='../tools/group_index.asp?task=logout'>Practitioners</a></td>-->
	<td align='center'><a class='<%if menuName="start" then Response.Write("bannerMenuA") else Response.Write("bannerMenu")%>' href='../tools/group_index.asp?task=logout'>Get Started</a></td>
	<!--<td align='center'><a class='<%if menuName="cart" then Response.Write("bannerMenuA") else Response.Write("bannerMenu")%>' href='../<%=application("cartFolder")%>/cart_display.asp'>Cart</a></td>
	-->
  </tr>
</table>
</center></div>
<%
	end if
%>
<img src='../images/spacer.gif' width='10' height='10'>
<!-- end banner -->


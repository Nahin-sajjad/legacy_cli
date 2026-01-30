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
		<img src='/images/banner_asi_flags.gif' useMap='#languageMap' alt='Go to the CLI home page' border='0' width='680' height='90'>
		</center></div>
		<% if IsEmpty(Eval("p_uid")) or IsNull(p_uid) then p_uid="" %>
		<map name="languageMap">
		  <area shape="rect" coords="378,-1,446,20" href="../instruments/language_set.asp?language=usa">
		  <area shape="rect" coords="457,-1,510,20" href="../instruments/language_set.asp?language=thai">
		  <area shape="rect" coords="605,-1,679,20" href="../instruments/language_set.asp?language=chinese">
		  <area shape="rect" coords="516,-1,596,20" href="../instruments/language_set.asp?language=bulgarian">
		  <area shape="rect" coords="114,10,131,17" href="../instruments/language_set.asp?language=korean">
		</map>
		<!-- end instrument banner -->
<%
		elseif session("language") = "" or session("language") = "usa" or isNull(session("language")) then
%>
			<!-- banner -->
			<div align='center'><center>
			<a href='../index.asp?task=logout'><img src='/images/banner_asi.gif' alt='Go to the CLI home page' border='0' width='680' height='90'></a>
			</center></div>
			<!-- end banner -->
<%
	end if
%>

<img src='../images/spacer.gif' width='10' height='10'>
<!-- end banner -->
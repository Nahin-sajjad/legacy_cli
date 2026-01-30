<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true

'	+++++	Define page vars
	frameName = "products"
	extraWidth = 12
	tableWidth = 530 - extraWidth
	colSpan = 2
	
	pageTitle = "Product search features"
	searchPage = "../" & application("cartFolder") & "/products_redirect.asp"
	
	productsMetaDescription = application("companyName") & " offers professional management training and consulting."
	
'	Get static items_featured.htm file
'	defaultDetailsHtml = "" ' No featured listings found"
'	set fs = CreateObject("Scripting.FileSystemObject")
'	serverFileName = server.MapPath("\" & application("generatedFilesFolder") & "\items_featured.htm")
'	Response.Write("<br>serverFileName = " & serverFileName)
'	if fs.FileExists(serverFileName) then ' get file
'		set f = fs.OpenTextFile(serverFileName, 1) ' for reading				
'		featuredDetailsHtml = f.readAll
'		set f = nothing
'		else
'			featuredDetailsHtml = defaultDetailsHtml
'	end if
'	set fs = nothing
'	if featuredDetailsHtml = "" then featuredDetailsHtml = defaultDetailsHtml
	
%>

<html>
<head>

<title><%=application("baseTitle")%><%=application("companyName")%> offers professional management training and consulting</title>
<meta name="description" content="<%=productsMetaDescription%>">
<meta name="keywords" content="">

<link rel="stylesheet" type="text/css" href="../styles.css">

<style>
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 220px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body>

<!--#include virtual='/ssi/banner_cprc.asp'-->

<div align='center'><center>
<table class='tableStyle1m' width='<%=tableWidth+extraWidth%>' cellpadding='0' cellspacing='0'>
  <tr>
    <td align='left' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td align='right'><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2m" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
 <!--  <tr>	<td width='130'><img src='../images/spacer.gif' width='130' height='1'></td>	<td width='<%=tableWidth-130-80%>'><img src='../images/spacer.gif' width='<%=tableWidth-130-80%>' height='1'></td>	<td width='80'><img src='../images/spacer.gif' width='80' height='1'></td>  </tr>  -->
  <!--begin inner frame open-->
  <tr>
	<td>
	<table class='fontMed' width="100%" border="0" cellpadding="0" cellspacing="0">
	<!--end inner frame open-->
  <tr>
	<td colspan="<%=colSpan%>" width="<%=tableWidth%>"><img src="../images/spacer.gif" width="<%=tableWidth%>" height="1"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>" valign="top"><font class="fontLarge"><b>Welcome to <%=application("domainName")%></b></font><br></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan-1%>" valign="top">&nbsp;<br>This site features</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan-1%>">&nbsp;</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>" valign="top"></td>
  </tr><!--begin inner frame close-->
	</table>
	</td>
  </tr><!--end inner frame close-->
</table>
</center></div>


<%=featuredDetailsHtml%>


<!--#include virtual='/ssi/footer.asp'-->

<img src="../images/spacer.gif" width="1" height="400">

</body>
</html>
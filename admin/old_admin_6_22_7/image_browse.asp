<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	Upload component ver 4.0 1/20/2006 - Will resize main image and create a thumbnail, size to height or width, and thumbnail creator

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")

'	+++++	Define page vars
	pageSingle = "image"
	pageMultiple = "image"
	tableWidth = 600
	colSpan = 2
	
	pageTitle = "Image Upload"
	createThumbnail = true
	
'	Standard width and height of product images
'	Update in admin/image_browse.asp, admin/image_upload.asp and admin/tools.asp pages
	imageX = 200
	imageY = 240
	thumbX = 120
	thumbY = 140
	
	iName = Request.QueryString("iName")
'	Response.Write("<br>iName=" & iName)
	
	if inStr(iName,"thumbnail") > 0 then selectThumbnail = " selected"
	if inStr(iName,"thumbnail") > 0 then createThumbnail = false
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel='stylesheet' href='../styles.css' type='text/css'>

<style>
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 220px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body background='../images/background.gif' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_popup.asp'-->

<div align="center"><center>
<table class="tableStyle2a" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr class="heading1">
	<td width="20"><img src='../images/spacer.gif' width="20" height="1"></td>
	<td width="<%=tableWidth-20%>"><img src='../images/spacer.gif' width="<%=tableWidth-20%>" height="1"></td>
  </tr>
  <tr class="heading1">
	<td colspan='<%=colSpan%>' class="tableStyle2aDiv" height='26'><%=pageTitle%></td>
  </tr>
  
<form method='post' enctype="multipart/form-data" action="image_upload.asp?fieldName=<%=fieldName%>&orgFileName=<%=orgFileName%>&iName=<%=iName%>" id="uploadFile" name="uploadFile">

  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
  <tr>
	<td height='22'></td>
	<td colspan='<%=colSpan-1%>'>Click 'Browse' to find a .gif or .jpg image file on your computer then 'Upload' to copy it to the web server.<br>&nbsp;</td>
  </tr>
  <tr>
	<td height='22'></td>
	<td colspan='<%=colSpan-1%>'><input type="file" name="imageName" size='60'></td>
  </tr>
  <tr>
	<td height='22'></td>
	<td colspan='<%=colSpan-1%>'>Re-size image size:&nbsp;<select class='editFormSelectFieldFormat' name="imageReSize" size='1'>
		<option value='1'>Main image (<%=imageX%> x <%=imageY%> max)</option>
		<option value='2'<%=selectThumbnail%>>Thumbnail image (<%=thumbX%> x <%=thumbY%> max)</option>
		<option value='no'>Do not resize</option>
		</select><br><img src='../images/spacer.gif' width='170' height='1'><font class='fontSmall'>(width & height in pixels)</td>
  </tr>
  <tr>
	<td height='22'></td>
	<td colspan='<%=colSpan-1%>'>Create a thumbnail image from this image also:&nbsp;<input type='checkbox' name='createThumbnail' value='true'<%if createThumbnail then Response.Write(" checked")%>>&nbsp;Yes</td>
  </tr>
  <tr>
	<td height='22'></td>
	<td colspan='<%=colSpan-1%>' align='center' class='fontSmall'><font color='#990000'>(Only .jpg images may be resized and thumbnail images will<br>only be automatically created from .jpg images)</td>
  </tr>
  <tr>
	<td height='22' align='center' colspan='<%=colSpan%>'>&nbsp;<br><input type="submit" class='submit' name="submit" value="Upload" onClick="document.uploadFile.submit.value='Please wait while the file is uploaded'"></td>
  </tr>
  <tr>
	<td align='center' colspan='<%=colSpan%>'>&nbsp;<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href="javascript:opener.window.focus();window.close();" class='linkMed'>Close this window</a>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
</table>

</form>

<p>&nbsp;</p>

</body>
</html>

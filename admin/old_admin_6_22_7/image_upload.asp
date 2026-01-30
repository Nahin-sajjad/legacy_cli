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
	
	pageTitle = "Image Upload Status"
	
'	Standard width and height of product images
'	Update in admin/image_browse.asp, admin/image_upload.asp and admin/tools.asp pages
	imageX = 200
	imageY = 240
	thumbX = 120
	thumbY = 140
	
	iName = Request.QueryString("iName")
'	Response.Write("<br>iName=" & iName)

'	+++++++		SoftArtisans FTP SA-Fileup component must be installed on the server
	set upl = server.CreateObject("SoftArtisans.FileUp")
	set fs = CreateObject("Scripting.FileSystemObject")
	createThumbnail = upl.Form("createThumbnail")' checkbox
	
	tmpFileName = upl.Form("fileName") ' .tmp file name: Upl creates a .tmp loc. on the users machine
	userFileName = lcase(upl.userFileName) ' upl code: Get actual text entered in 'file' form field
	imageReSize = upl.Form("imageReSize") ' drop down menu resize options
	if imageReSize <> "no" then reSize = true
	
	if userFileName <> "" and inStr(userFileName,".") > 1 then ' new file entered
'		+++++++		Parse file name
		fileName = mid(userFileName, InstrRev(userFileName, "\") + 1)' remove path
		fileName = left(fileName, InstrRev(fileName, ".") - 1 ) ' remove extension
			
		fileExt = mid(userFileName, InstrRev(userFileName, ".") + 1)' get file extension
		parsedImageName = ""
			
		for c = 1 to len(fileName)' parse all but letters and numbers out
			charCode = mid(fileName,c,1)
			if not isNull(charCode) and charCode <> "" then
				charCode = asc(charCode)' keep only numbers and letters
				if charCode < 48 then charCode = 95 ' _
				if charCode > 58 and charCode < 65 then charCode = 95
				if charCode > 90 and charCode < 97 then charCode = 95
				if charCode > 122 then charCode = 95
				else
					charCode = 95
			end if
			parsedImageName = parsedImageName & chr(charCode)
		next

	'	fileName = parsedImageName & "." & fileExt' fileName now parsed
		fileName = iName & "." & fileExt ' fileName created from db id# (Ex: image_1.jpg)
		
'		+++++++		fileName parsed, fileExt created
		eCode = ""
		select case fileExt
			case "jpg","gif" '	upload an image
				serverFileName = server.MapPath("/" & application("cartImagesFolder") & "/" & fileName )' image path and name on server
'				response.write("<br>serverFileName=" & serverFileName )
				
				if fs.FileExists(serverFileName) then'  Remove existing image from server
					fs.DeleteFile(serverFileName)
					imageDeleted = true
				end if

				upl.Path = tmpFileName' upload the file to the server : location on users computer - .tmp name

'				if upl.TotalBytes > 100000 then eCode = eCode & "2"' file size too large - cannot reformat				
				if upl.IsEmpty then eCode = eCode & "3"' file that you uploaded was empty
				if upl.ContentDisposition <> "form-data" then eCode = eCode & "4"' browser does not support

				if eCode = "" then				
					on error resume next
					upl.SaveAs serverFileName'--- this uses .Path property - must be set
					if Err <> 0 then eCode = eCode & "5"' File permissions not set?
				end if
								
				if fileExt = "jpg" then
'					Server Objects AspImage component needed
					set aspImage = Server.CreateObject("AspImage.Image")
					
					if reSize then ' resize if needed
						if aspImage.loadimage( serverFileName ) then' Get image
							select case imageReSize
								case "1" ' resize main image to max dims
									width = aspImage.maxX
									height = aspImage.maxY
									if width > imageX or height > imageY then ' resize image
										widthRatio = imageX / width
										heightRatio = imageY / height
										if widthRatio < heightRatio then ' resize making the width the max dim.
											newX = imageX
											newY = int(height*widthRatio)
											else ' resize making the height the max dim.
												newX = int(width*heightRatio)
												newY = imageY
										end if
										aspImage.ResizeR newX,newY
										else ' no resize needed
											newX = width
											newY = height
									end if ' resize image

								case "2" ' resize thumbnail to max thumbnail dims
									createThumbnail = "false" ' do not create another thumbnail
									width = aspImage.maxX
									height = aspImage.maxY
									if width > thumbX or height > thumbY then ' resize thumbnail
										widthRatio = thumbX / width
										heightRatio = thumbY / height
										if widthRatio < heightRatio then ' resize making the width the max dim.
											newX = thumbX
											newY = int(height*widthRatio)
											else' resize making the height the max dim.
												newX = int(width*heightRatio)
												newY = thumbY
										end if
										aspImage.ResizeR newX,newY
										else ' no resize needed
											newX = width
											newY = height
									end if ' resize thumbnail
							end select
								
							aspImage.filename = serverFileName
							if fs.FileExists(serverFileName) then fs.DeleteFile(serverFileName)
								
							aspImage.AutoClear = false' keep image in memory after save	
							if aspImage.saveimage then
								reSizeOK = true
								else
									eCode = eCode & "6" ' image not saved properly
							end if
								
							else
								eCode = eCode & "7" ' image not loaded properly
						end if ' aspImage.loadimage
					end if ' resize

	'				Create thumbnail if needed
					if createThumbnail = "true" and reSize then
						if inStr(iName,"image_") > 0 then
							thumbnailName = replace(iName,"image_","thumbnail_") & "." & fileExt' fileName created from db id# & image extension
							serverThumbnailName = server.MapPath("/" & application("cartImagesFolder") & "/" & thumbnailName )'  new thumbnail path and name on server
	'						Response.Write("serverThumbnailName=" & serverThumbnailName )

							width = aspImage.maxX ' current image dim
							height = aspImage.maxY ' current image dim
							if width > thumbX or height > thumbY then ' resize thumbnail if height or width greater than allowable dims.
								widthRatio = thumbX / width
								heightRatio = thumbY / height
								if widthRatio < heightRatio then ' resize making the width the max dim.
									newThumbX = thumbX
									newThumbY = int(height*widthRatio)
									else ' resize making the height the max dim.
										newThumbX = int(width*heightRatio)
										newThumbY = thumbY
								end if
								aspImage.ResizeR newThumbX,newThumbY
								else ' no resize needed
									newThumbX = width
									newThumbY = height
							end if ' resize thumbnail
										
							aspImage.filename = serverThumbnailName
										
							if fs.FileExists(serverThumbnailName) then fs.DeleteFile(serverThumbnailName)
								
							if aspImage.saveimage then
								reSizeThumbnailOK = true
								else
									eCode = eCode & "8" ' thumbnail not saved properly
							end if
					end if ' inStr(iName) = "_image"
				end if ' thumbnail creation
					
				set aspImage = nothing
				
				end if ' fileExt = jpg
				
			case else ' not a .jpg or .gif image
				eCode = "0"
		end select
		
		else
			eCode = "0"
	end if ' userFileName <> ""
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--
//	rev1.1 5/9/2006
	function updateForm(fileName,ID) {
		opener.window.focus();
		window.close();
	}
	
	function submitForm(fileName) {
		opener.document.editForm.submit();
		opener.window.focus();
		window.close();
	}
//-->
</script>

<link rel='stylesheet' href='../styles.css' type='text/css'>

</head>

<body background='../images/background.gif' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<div align="center"><center>
<table align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
	<td><img src="../images/spacer.gif" width="10" height="10" border="0" alt=""></td>
  </tr>
  <tr>
	<td align="center"><a href="javaScript:opener.window.focus();window.close();" name="pageTop"><img src="../images/banner_emailer.gif" border="0" alt="" WIDTH="604" HEIGHT="70"></a></td>
  </tr>
  <tr>
	<td><img src="../images/spacer.gif" width="10" height="10" border="0" alt=""></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2a" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr class="heading1">
	<td width="20"><img src='../images/spacer.gif' width="20" height="1"></td>
	<td width="<%=tableWidth-20%>"><img src='../images/spacer.gif' width="<%=tableWidth-20%>" height="1"></td>
  </tr>
  <tr class="heading1">
	<td colspan='<%=colSpan%>' class="tableStyle2aDiv" height='26'><%=pageTitle%></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>

<%	
	if eCode <> "" then ' error reported
		contactUsHtml = "<br>Please " & application("webmasterLink") & " and notify the webmaster if the problem persists."
		
		dim eText(10)
		eText(0) = "You must select a .gif or .jpg image on your computer to upload. <br>Please <a href='javascript:history.back()' class='linkMed'>go back</a> and select an appropriate file to upload."
		eText(1) = "Images on the web must be in either the .jpg or .gif file format. Please use an image editor to resave the image in one of these formats then try again."
		eText(2) = "The image you are trying to upload is " & upl.TotalBytes & " bytes long.  Please reduce the size to under 100,000 bytes."
		eText(3) = "The image you tried to upload was empty. The filename field was probably blank. Please try again."
		eText(4) = "Your upload did not succeed, most likely because your browser does not support upload via the RFC 1867 FTP method.<br>&nbsp;<br>Both <a href='http://www.netscape.com' target='_blank' class='linkMed'>Netscape Navigator</a> version 3.0+ and Internet Explorer version 3.02+ web browsers support this standard."
		eText(5) = "An error occurred when saving the image to the server. It is possible the filename " & fileName & " has an unacceptable character or more likely that <b>file permissions do not allow writing to the specified folder</b> on the web server." & contactUsHtml
		eText(6) = "An error occurred and the ASP image component could not save the re-sized image properly." & contactUsHtml
		eText(7) = "An error occurred and the ASP image component could not load the image properly." & contactUsHtml
		eText(8) = "An error occurred and the ASP image component could not save the re-sized thumbnail image properly." & contactUsHtml
		eText(9) = "An error occurred and the ASP image component could not load the image to use for the thumbnail properly." & contactUsHtml
		
		Response.write("<tr><td colspan='" & colSpan & "' align='center'><img src='../images/system/icon_ex.gif'>&nbsp;<font color='#990000'>Unsuccessful</font><br>&nbsp;</td></tr>" & chr(10))
		
		for c = 1 to len(eCode)
			Response.write("<tr><td align='right' valign='top'><img src='../images/nav_dot_td.gif' width='10' height='18'>&nbsp;</td>" & chr(10))
			Response.write("<td valign='top'>" & eText(cInt(mid(eCode,c,1))) & "</td></tr>" & chr(10))
		next
			
		else ' file upload successful
			Response.write("<tr><td colspan='" & colSpan & "' align='center'><img src='../images/system/icon_check.gif'>&nbsp;<font color='#009900'>Successful</font><br>&nbsp;</td></tr>" & chr(10))
			
			Response.write("<tr><td align='right' valign='top'><img src='../images/nav_dot_td.gif' width='10' height='18'>&nbsp;</td>" & chr(10))
			Response.write("<td valign='top'>The image has been saved to the web server properly.<br>&nbsp;</td></tr>" & chr(10))
		
			if reSizeOK then
				Response.write("<tr><td align='right' valign='top'><img src='../images/nav_dot_td.gif' width='10' height='18'>&nbsp;</td>" & chr(10))
				Response.write("<td valign='top'>The image has been resized properly.<br>&nbsp;</td></tr>" & chr(10))
			end if
			
			if reSizeThumbnailOK then
				Response.write("<tr><td align='right' valign='top'><img src='../images/nav_dot_td.gif' width='10' height='18'>&nbsp;</td>" & chr(10))
				Response.write("<td valign='top'>A thumbnail image has been created properly.<br>&nbsp;</td></tr>" & chr(10))
			end if
			
			if imageDeleted then
				Response.write("<tr><td align='right' valign='top'><img src='../images/nav_dot_td.gif' width='10' height='18'>&nbsp;</td>" & chr(10))
				Response.write("<td valign='top'>There was an image on the web server named " & fileName & " <br>and it has been replaced with the new image.<br>&nbsp;</td></tr>" & chr(10))
			end if
			
			if reSize and fileExt = "gif" then
				Response.write("<tr><td align='right' valign='top'><img src='../images/nav_dot_td.gif' width='10' height='18'>&nbsp;</td>" & chr(10))
				Response.write("<td valign='top'>The image was saved but <font color='#990000'>not resized</font>.  Only .jpg images will resize.<br>If the image is too large please convert it to a .jpg or re-size it manually then re-upload it.<br>&nbsp;</td></tr>" & chr(10))
			end if
			
			if createThumbnail = "true" and reSize and right(fileName,3) = "gif" then
				Response.write("<tr><td align='right' valign='top'><img src='../images/nav_dot_td.gif' width='10' height='18'>&nbsp;</td>" & chr(10))
				Response.write("<td valign='top'>A thumbnail image <font color='#990000'>was not created</font>.  Thumbnail images can only be automatically created from .jpg images.  Please convert this image to a .jpg and try again or create a thumbnail manually then upload it.<br>&nbsp;</td></tr>" & chr(10))
			end if
			
			Response.write("<tr><td></td><td>Remember to click the 'Save Information' button to update<br>the database after <a href=""javaScript:updateForm('" & fileName & "')"" class='linkMed'>closing this window</a>.</td></tr>" & chr(10))
'			Response.write("<tr><td></td><td><a href=""javaScript:submitForm('" & fileName & "')"" class='linkMed'>Click here</a> to close this window and update the database directly.</td></tr>" & chr(10))' using this method bypasses the form validation
			
'			Display images
			imagePath = "../" & application("cartImagesFolder") & "/" & fileName	
			Response.write("<tr><td></td><td>&nbsp;<br>")
			if right(fileName,3) <> "gif" and reSize then Response.Write("Image resized:<br>Width=" & newX & ", height=" & newY & "<br>")
'			Response.Write("<br>imagePath=" & imagePath )
			Response.Write("<img src='" & imagePath & "'></td></tr>" & chr(10))
			
			if reSizeThumbnailOK then ' display resized thumbnail also
				thumbnailPath = "../" & application("cartImagesFolder") & "/" & thumbnailName	
'				Response.Write("<br>thumbnailPath=" & thumbnailPath )
				Response.write("<tr><td></td><td>&nbsp;<br>Thumbnail created:<br>Width=" & newThumbX & ", height=" & newThumbY & "<br><img src='" & thumbnailPath & "'></td></tr>" & chr(10))
			end if	
			
	end if ' eCode <> ""
	
	set fs = nothing
	set upl = nothing
	
%>
  <tr>
	<td colspan='<%=colSpan%>' align='center'>&nbsp;<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href="javaScript:updateForm('<%=fileName%>');" class='linkMed'>Close this window</a>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
</table>

<p>&nbsp;</p>

</body>
</html>
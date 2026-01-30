<%
'	version 8.0 5/14/2004
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	<!--#include virtual='/ssi/graph.asp'-->

'	Style names and headings replaced with images for foreign language compatibility
'	vars needed:
'	ID must be set - used in graph filename
'	scores(1,1-9) :  styles 1 - 9 

	set rsDBfunction = Server.CreateObject("ADODB.Recordset")
	
'	if session("adminID") = "" then session("adminID") = 0
'	rsDBfunction.Open "SELECT settings.graphColor, settings.graphOverlayColor FROM settings WHERE ID=" & session("adminID") , adminConn, 0,1
'	if not rsDBfunction.BOF and not rsDBfunction.EOF then
'		graphColor = rsDBfunction("graphColor")
'	end if
'	rsDBfunction.Close
	
'	set rsDBfunction = nothing
	if isNull(graphColor) or graphColor = "" then graphColor = "0099FF" ' lighter blue

'	special case colored graphs for Diana Roper: 4/27/5
'	if ID = 23847 then graphColor = "FFFF00" ' Naya Bloom - Yellow
'	if ID = 23853 then graphColor = "FF9900" ' Mary Brown - Orange
'	if ID = 23831 then graphColor = "99CC33" ' Chris Dominski - Green

	function getColor(subColor) ' subColor is a 6 char. hex RGB color
		getColor = RGB(00,153,255) ' lighter blue
		if not isNull(subColor) and len(subColor) = 6 then
			getColor = RGB(CLng("&H" & left(subColor,2)),CLng("&H" & mid(subColor,3,2)),CLng("&H" & right(subColor,2)))
		end if
	end function
	
	function setX(angle,distance)
		rads = Cdbl(angle * (3.1415/180))
		setX = int(Sin(rads) * distance)
	end function

	function setY(angle,distance)
		rads = Cdbl(angle * (3.1415/180))
		setY = int(Cos(rads) * distance)
	end function

	select case graphType
		case "small"
			maxX = 100
			maxY = 82
			sizer = 4'13
			cX = 50 '170 + 14
			cY = 30' 126 ' center of graph
			graphNameBase = "gs"
	
			lgFont = 5
			medFont = 4
			smFont = 2
			
		case "medium"
			maxX = 340
			maxY = 276
			sizer = 13
			cX = 170 + 14
			cY = 126 ' center of graph
			graphNameBase = "gmed"
	
			lgFont = 12
			medFont = 10
			smFont = 8
			
		case else ' large
			graphType = ""
			maxX = 590
			maxY = 480
			sizer = 24
			cX = 295
			cY = 220 ' center of graph
			graphNameBase = "g"
			
			lgFont = 18
			medFont = 15'16
			smFont = 10
	end select
	
	graphName = graphNameBase & ID & ".gif" ' use record ID#
	if ID = "" then graphName = graphNameBase & lblVersion & ".gif"
	if lblVersion = "13C" then graphName = graphNameBase & ID & "c.gif" ' custom record ID#
			
	dim zLen(8)
	for c = 0 to 8
		zLen(c) = scores(1,c+1) * sizer
	next

	dim borderPts(9,1)' individuals x,y coords
	dim sText(8,1)' coords for nine style labels and results
	for c = 0 to 8
		borderPts(c,0) = cX + setX(20+(c*40),zLen(c))
		borderPts(c,1) = cY - setY(20+(c*40),zLen(c))
		sText(c,0) = cX + setX(20+(c*40),sizer*8.2)
		sText(c,1) = cY - setY(20+(c*40),sizer*8.2)
	next

	borderPts(9,0) = borderPts(0,0)
	borderPts(9,1) = borderPts(0,1)
	sText(1,0) = sText(1,0) + 27 ' Competitive
	sText(2,0) = sText(2,0) + 10 ' power
	sText(3,0) = sText(3,0) + 36 ' personal : 16 px added for thai
	sText(5,0) = sText(5,0) - 20 ' entrust
	sText(6,0) = sText(6,0) - 38 ' Collab
	sText(7,0) = sText(7,0) - 24 ' Contrib
		
	Set Image = Server.CreateObject("AspImage.Image")
'	graphPath = "d:\inetpub\ConnectiveLeadership\results\graphs\"
'	imagePath = "d:\inetpub\ConnectiveLeadership\instruments\images\"
'	if session("language") <> "usa" then imagePath = "d:\inetpub\ConnectiveLeadership\instruments\images\" & session("language") & "\"
	graphPath = server.MapPath("/results/graphs") & "/"
	imagePath = server.MapPath("/instruments/images") & "/"
	if session("language") <> "usa" then imagePath = server.MapPath("/instruments/images/" & session("language")) & "/"
	
'	setup image	
    Image.FileName = graphPath & graphName
    Image.ImageFormat = 5 ' gif format
    
	Image.MaxX = maxX
    Image.MaxY = maxY
    Image.PadSize = 0 
    
'	Insert 9 style name images for large graph
	if graphType = "" then ' full size image
		Image.AddImage imagePath & "results_intrinsic.bmp",302,12
		Image.AddImage imagePath & "results_competitive.bmp",434,98
		Image.AddImage imagePath & "results_power.bmp",441,232
		Image.AddImage imagePath & "results_personal.bmp",398,347
		Image.AddImage imagePath & "results_social.bmp",235,393
		Image.AddImage imagePath & "results_entrusting.bmp",87,347
		Image.AddImage imagePath & "results_collaborative.bmp",4,232
		Image.AddImage imagePath & "results_contributory.bmp",39,98		
		Image.AddImage imagePath & "results_vicarious.bmp",168,12
	end if
    
    Image.PenWidth = 2
	Image.PenStyle = 0
	Image.SetPixel 0,0,vbWhite
	
'	draw blue fill polygon
	Image.BrushStyle = 0 ' 4 for hatched
	Image.BrushColor = getColor(graphColor) ' RGB color in hex ' RGB(00,153,255)  lighter blue
	Image.BeginPath
	Image.Polygon borderPts 
	Image.EndPath
	Image.FillPath
	
'	draw black individual outline
	Image.PenColor = RGB(00,00,00)
	Image.PenWidth = 2
	Image.X = borderPts(0,0)
	Image.Y = borderPts(0,1)
	for c = 1 to 9
		Image.LineTo borderPts(c,0), borderPts(c,1)
	next

'	draw chart circles
	Image.BrushStyle = 1 ' set brush style to "clear" rather than 0 which is "solid".
    Image.PenWidth = 1
 	for count = 1 to 7
		Image.Ellipse cX-(count*sizer),cY-(count*sizer),cX+(count*sizer),cY+(count*sizer)
	next

'	draw 9 spokes
	for c = 0 to 8
		Image.X = cX
		Image.Y = cY
		Image.LineTo cX + setX((c*40),sizer*7), cY - setY((c*40),sizer*7)
	next

'	draw 9 circles at each score point
	if graphType <> "small" then
		Image.BrushStyle = 0
		for c = 0 to 8
			sX = borderPts(c,0)
			sY = borderPts(c,1)
			Image.PenColor = vbBlack
			Image.BrushColor = vbBlack
			Image.Ellipse sX-4, sY-4, sX+4, sY+4
			Image.PenColor = RGB(80,80,80)
			Image.BrushColor = RGB(80,80,80)
			Image.Ellipse sX-2, sY-2, sX+2, sY+2
		next
	end if
	
'	draw red 3 category divider
	dim divPts(9,1)
	divPts(0,0) = cX-1
	divPts(0,1) = cY-(sizer*8)' upper left of center spoke
	divPts(1,0) = cX+2
	divPts(1,1) = cY-(sizer*8)
	divPts(2,0) = cX+2
	divPts(2,1) = cY-2
	divPts(3,0) = cX + setX(60,sizer*8)
	divPts(3,1) = (cY-1) + setY(60,sizer*8)' lower right
	divPts(4,0) = (cX-2) + setX(60,sizer*8)
	divPts(4,1) = (cY+2) + setY(60,sizer*8)
	divPts(5,0) = cX
	divPts(5,1) = cY+1
	divPts(6,0) = (cX+2) + setX(300,sizer*8)' lower left
	divPts(6,1) = (cY+2) + setY(300,sizer*8)
	divPts(7,0) = (cX) + setX(300,sizer*8)
	divPts(7,1) = (cY-1) + setY(300,sizer*8)
	divPts(8,0) = (cX-1)
	divPts(8,1) = (cY-2)
	divPts(9,0) = (cX-1)
	divPts(9,1) = cY-(sizer*8)
    
	Image.BrushStyle = 0
	Image.BrushColor = RGB(80,00,00)
	Image.BeginPath
	Image.Polygon divPts 
	Image.EndPath
	Image.FillPath

	if graphType = "" then ' draw 3 main styles
		Image.AntiAliasText = true
		Image.FontColor = RGB(80,00,00)
		Image.FontName = "Arial"
		Image.FontSize = lgFont
'		Image.Bold = True' upgrade has issues ?
'		Image.TextOut "INSTRUMENTAL", cX-90, (cY-44) + sizer*11, false
'		Image.TextOut "DIRECT", (cX - 41) + setX(60,sizer*10), (cY-50) - setY(60,sizer*10), false
'		Image.TextOut "RELATIONAL", (cX-75) + setX(240,sizer*10), (cY-50) + setY(240,sizer*10), false
		Image.AddImage imagePath & "results_r.bmp",0,48
		Image.AddImage imagePath & "results_d.bmp",410,48
		Image.AddImage imagePath & "results_i.bmp",205,440 ' was 185
	end if
	
'	draw numbers 1 - 7
	if graphType <> "small" then
		Image.AntiAliasText = false
		Image.FontColor = vbBlack
	    Image.FontSize = smFont
	'   Image.Bold = False' upgrade has issues ?
		for c = 1 to 7
			Image.TextOut Cstr(c),cX+4,(cY-(c*sizer))+1, false
		next
	end if
	
'	draw date
	if graphType <> "small" then
		Image.FontSize = smFont
		dText = now() & " MST"
		Image.TextOut dText,int(cX-((Image.TextWidth( dText )) / 2)),Image.maxY-14,false
	end if
	
'	draw 9 style scores and comparison scores
'	Image.FontName = "Times new roman"' upgrade has issues ?
'	Image.Bold = True' upgrade has issues ?
    for c = 0 to 8
		Image.FontSize = medFont' style names
		Image.FontColor = vbBlack
		iText = scores(0,c+1)
		if graphType = "medium" then
			Image.TextOut iText, sText(c,0) - (Image.TextWidth(iText) / 2),sText(c,1) - Image.TextHeight(iText) + 3,false
		end if
		
		Image.FontSize = (smFont + 2)' style scores
		Image.FontColor = RGB(00,102,255) ' lighter blue		
		iStyle = "(" & scores(1,c+1) & ")"
		if graphType <> "small" then
			Image.TextOut iStyle, sText(c,0) - (Image.TextWidth(iStyle) / 2),sText(c,1),false
'			Image.Bold = False' upgrade has issues ?
		end if
	next

    if Image.SaveImage then ' The image was saved so write the <img src> tag out for the browser to pick up
		imageUrl = "../" ' local web
		if session("onWeb") then imageUrl = "http://www." & application("domainName") & "/"
		newGraphUrl = imageUrl & "results/graphs/" & graphName
	'	Response.Write ("<img src='" & imageUrl & "results/graphs/" & graphName & "' border='0'>")
	'	Response.Write ("<img src='http://assess.connectiveleadership.com/results/graphs/" & graphName & "' border='0'>")
		else
'			Something happened and we couldn't save the image so just use an HTML header
'			We need to debug the script and find out what went wrong
			newGraphUrl = ""
		'	Response.Write ("</a><p align = 'center'>")
		'	Response.Write ("<h2>Error!</h2></p><a>")
    end if
%>
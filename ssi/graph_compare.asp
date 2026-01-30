<%
'	vars needed
'	ID must be set - used in graph filename

'	version 8.0 5/14/2004
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	<!--#include virtual='/ssi/graph_compare.asp'-->

'	set rsDBfunction = Server.CreateObject("ADODB.Recordset")
'	if session("adminID") = "" then session("adminID") = 0
'	rsDBfunction.Open "SELECT settings.graphColor, settings.graphOverlayColor FROM settings WHERE ID=" & session("adminID") , adminConn, 0,1
'	if not rsDBfunction.BOF and not rsDBfunction.EOF then
'		graphColor = rsDBfunction("graphColor")
'		graphOverlayColor = rsDBfunction("graphOverlayColor")
'	end if
'	rsDBfunction.Close
'	set rsDBfunction = nothing
	if isNull(graphColor) or graphColor = "" then graphColor = "0099FF" ' lighter blue
	if isNull(graphOverlayColor) or graphOverlayColor = "" then graphOverlayColor = "CCCCCC" ' 80% grey
	
	function getColor(subColor) ' subColor is a 6 char. hex RGB color
		getColor = RGB(204,204,204) ' 80% grey default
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

	PGRAPH = 99 'JWTEMP
	if PGRAPH=99 then
		graphColor2=graphOverlayColor
		graphImgTag = createPolarGraphImgTagOvl(graphColor,graphOverlayColor,graphColor2,graphOverlayColor2,brushStyle,brushStyle2,"large","t")
		ljust=""
'		for c=1 to 12
'			ljust = ljust & "&nbsp;"
'		next
		response.write ljust & graphImgTag
	else
		sizer = 24
		cX=295
		cY=220 ' center of graph
		
		lgFont = 18
		medFont = 15'16
		smFont = 10
				
		dim zLen(8)
		dim zComLen(8)
		for c = 0 to 8
			zComLen(c) = scores(2,c+1) * sizer
			zLen(c) = scores(1,c+1) * sizer
		next

		dim borderPts(9,1)' individuals x,y coords
		dim comBorderPts(9,1)' comparison x,y coords
		dim sText(8,1)' coords for nine style labels and results
		for c = 0 to 8
			borderPts(c,0) = cX + setX(20+(c*40),zLen(c))
			borderPts(c,1) = cY - setY(20+(c*40),zLen(c))
			comBorderPts(c,0) = cX + setX(20+(c*40),zComLen(c))
			comBorderPts(c,1) = cY - setY(20+(c*40),zComLen(c))
			sText(c,0) = cX + setX(20+(c*40),sizer*8.2)
			sText(c,1) = cY - setY(20+(c*40),sizer*8.2)
		next
		borderPts(9,0) = borderPts(0,0)
		borderPts(9,1) = borderPts(0,1)
		comBorderPts(9,0) = comBorderPts(0,0)
		comBorderPts(9,1) = comBorderPts(0,1)
		sText(1,0) = sText(1,0) + 24 ' Competitive
		sText(2,0) = sText(2,0) + 10 ' power
		sText(3,0) = sText(3,0) + 20 ' personal
		sText(5,0) = sText(5,0) - 20 ' entrust
		sText(6,0) = sText(6,0) - 38 ' Collab
		sText(7,0) = sText(7,0) - 24 ' Contrib
		
		Set Image = Server.CreateObject("AspImage.Image")
	'	graphPath = Server.MapPath("images/graphs")
	'   graphPath = "d:\inetpub\ConnectiveLeadership\results\graphs\"' crystaltech server
		graphPath = server.MapPath("/results/graphs") & "/"
		
		graphName = "g" & lblVersion & ID & "x" & comID & ".gif" ' use record ID# and lblVersion
		
		Image.FileName = graphPath & graphName
		Image.ImageFormat = 5 ' gif format
		
		Image.MaxX = 590
		Image.MaxY = 480
		Image.PadSize = 0  

		Image.PenWidth = 2
		Image.PenStyle = 0
		Image.SetPixel 0,0,vbWhite

	'	draw grey comparison scores polygon 
		Image.BrushStyle = 0 ' 4 for hatched
		Image.BrushColor = getColor(graphOverlayColor) ' RGB color in hex ' RGB(makeDecimalRGB(graphOverlayColor)) ' RGB(204,204,204) ' 80% grey : RGB(153,153,153) 60% grey
		Image.BeginPath
		Image.Polygon comBorderPts 
		Image.EndPath
		Image.FillPath
		
	'	draw blue fill polygon
		Image.BrushStyle = 0 ' 4 for hatched
		Image.BrushColor = getColor(graphColor) ' RGB color in hex ' RGB(00,153,255)  lighter blue
		Image.BeginPath
		Image.Polygon borderPts 
		Image.EndPath
		Image.FillPath

	'	draw black comparison outline
		Image.PenColor = RGB(153,153,00)
		Image.PenWidth = 2
		Image.X = comBorderPts(0,0)
		Image.Y = comBorderPts(0,1)
		for c = 1 to 9
			Image.LineTo comBorderPts(c,0), comBorderPts(c,1)
		next
		
	'	draw black individual outline
		Image.PenColor = RGB(00,00,00)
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
		divPts(6,0) = (cX+2) + setX(300,sizer*8)' lower right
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

	'	draw 3 main styles
		Image.AntiAliasText = true
		Image.FontColor = RGB(80,00,00)
		Image.FontName = "Arial"
		Image.FontSize = lgFont
	'   Image.Bold = True' upgrade has issues ?
		Image.TextOut "INSTRUMENTAL", cX-90, (cY-44) + sizer*11, false
		Image.TextOut "DIRECT", (cX - 41) + setX(60,sizer*10), (cY-50) - setY(60,sizer*10), false
		Image.TextOut "RELATIONAL", (cX-75) + setX(240,sizer*10), (cY-50) + setY(240,sizer*10), false
		
	'	draw scale numbers 1 - 7
		Image.AntiAliasText = false
		Image.FontColor = vbBlack
		Image.FontSize = smFont
	'   Image.Bold = False' upgrade has issues ?
		for c = 1 to 7
			Image.TextOut Cstr(c),cX+4,(cY-(c*sizer))+1, false
		next

	'	draw date
		Image.FontSize = 8
		dText = now() & " MST"
		Image.TextOut dText,int(cX-((Image.TextWidth( dText )) / 2)),Image.maxY-14,false
		
	' draw 9 style names, scores and comparison scores
	'	Image.FontName = "Times new roman"' upgrade has issues ?
		for c = 0 to 8
			Image.FontSize = medFont
			Image.FontColor = vbBlack
			
			iText = scores(0,c+1)
			Image.TextOut iText, sText(c,0) - (Image.TextWidth(iText) / 2),sText(c,1) - Image.TextHeight(iText) + 3,false
			
	'		Image.Bold = true' upgrade has issues ?
			Image.FontSize = 12
	'		Image.FontColor = RGB(00,102,255) ' lighter blue
			
	'		iStyle = "(" & scores(1,c+1) & ")"
			iStyle = scores(1,c+1)
			Image.TextOut iStyle, sText(c,0) - Image.TextWidth(iStyle),sText(c,1),false
			
	'		Image.FontColor = RGB(102,102,102) ' 80% grey
			
			Image.TextOut "(" & scores(2,c+1) & ")",sText(c,0) + 2,sText(c,1),false
	'		Image.Bold = false' upgrade has issues ?
		next

		if Image.SaveImage then'The image was saved so write the <img src> tag out for the browser to pick up
			Response.Write ("<img src='//" & Application("domainName") & "/results/graphs/" & graphName & "' border='0'>")
			else
	'			Something happened and we couldn't save the image so just use an HTML header
	'			We need to debug the script and find out what went wrong
				Response.Write ("</a><p align = 'center'>")
				Response.Write ("<h2>Error!</h2></p><a>")
		end if
	end if
%>
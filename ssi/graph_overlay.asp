<%
'	version 8.0 2/20/2007
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	<!--#include virtual='/ssi/graph_overlay.asp'-->

'	Style names and headings replaced with images for foreign language compatibility
'	vars needed:
'	ID must be set - used in graph filename
'	scores(1,1-9) :  styles 1 - 9 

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
	
'	Will create a polar graph img tag
	function createPolarGraphImgTagOvl(subColor,subOverlayColor,subColor2,subOverlayColor2,subBrushStyle,subBrushStyle2,subGraphType,ret) ' graph base color, m/f color, m/f hatch style, graph size

		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		subAdminID = 0 ' override standard ASI colors of admin settings are different
		if session("passAccess") then subAdminID = session("adminID")
		rsDBfunction.Open "SELECT settings.graphColor, settings.graphOverlayColor FROM admin.settings WHERE ID = " & subAdminID, adminConn,0,1
		if not rsDBfunction.BOF and not rsDBfunction.EOF then ' record found
			if not isNull(rsDBfunction("graphColor")) then subColor = rsDBfunction("graphColor")
			if not isNull(rsDBfunction("graphOverlayColor")) then subOverlayColor = rsDBfunction("graphOverlayColor")
		end if
		rsDBfunction.Close
		set rsDBfunction = nothing
		
		if isNull(subColor) or subColor = "" then subColor = application("graphColorDefault")
		if replace(subColor,"#","")="FFFFFF" then subColor="CCCCCC" 'cannot see white
		if isNull(subColor2) or subColor2 = "" then subColor2 = application("graphColorComposite")
		if replace(subColor2,"#","")="FFFFFF" then subColor2="CCCCCC" 'cannot see white
		if isNull(subBrushStyle) or subBrushStyle = "" then subBrushStyle = 0 ' solid
				
		if isNull(subOverlayColor) or subOverlayColor = "" then subOverlayColor = application("graphColorComposite") ' 80% grey
		if replace(subOverlayColor,"#","")="FFFFFF" then subOverlayColor="CCCCCC" 'cannot see white
		if isNull(subOverlayColor2) or subOverlayColor2 = "" then subOverlayColor2 = application("graphColorComposite") ' 80% grey
		if replace(subOverlayColor2,"#","")="FFFFFF" then subOverlayColor2="CCCCCC" 'cannot see white
		if isNull(subBrushStyle2) or subBrushStyle2 = "" then subBrushStyle2 = 0 ' solid
		
		pgScore=""
		pgScore2=""
		for c = 0 to 8
			pgScore = pgScore & scores(1,c+1)
			pgScore2 = pgScore2 & scores(2,c+1)
			if c < 8 then pgScore = pgScore & "," : pgScore2 = pgScore2 & ","
		next
	
		select case subGraphType
			case "small"
				gWidth = 104
				gHeight = 86
				gsz = "sm"
			case "medium"
				gWidth = 344
				gHeight = 280
				gsz = "med"
			case else ' large
				gWidth = 594
				gHeight = 480
				gsz = "lg"
		end select

		'subColor="ff0000" : subColor2="008000" 'jwtemp
		if ret = "t" then 'tag
			createPolarGraphImgTagOvl = "<img style=""-webkit-user-select: none;"" src=""https://" & Application("domainName") & "/tools/createPolarGraph.php?type=" & gsz & "&score=" & pgScore & "&color=" & subColor & "&score2=" & pgScore2 & "&color2=" & subColor2 & """ width=""" & gWidth & """ height=""" & gHeight & """>"
		else 'url
			createPolarGraphImgTagOvl = "https://" & Application("domainName") & "/tools/createPolarGraph.php?type=" & gsz & "&score=" & pgScore & "&color=" & subColor & "&score2=" & pgScore2 & "&color2=" & subColor2 & """"
		end if
		legendImage1url = "https://" & Application("domainName") & "/tools/createPolarGraph.php?type=legend&color=" & subColor & """"
		legendImage2url = "https://" & Application("domainName") & "/tools/createPolarGraph.php?type=legend&color=" & subColor2 & """"
	end function
	
'	Will create a graph and the graph legend_ image blocks and return the .gif graph name
	function createGraph(subColor,subOverlayColor,subColor2,subOverlayColor2,subBrushStyle,subBrushStyle2,subGraphType) ' graph base color, m/f color, m/f hatch style, graph size
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		subAdminID = 0 ' override standard ASI colors of admin settings are different
		if session("passAccess") then subAdminID = session("adminID")
		rsDBfunction.Open "SELECT settings.graphColor, settings.graphOverlayColor FROM settings WHERE ID = " & subAdminID, adminConn,0,1
		if not rsDBfunction.BOF and not rsDBfunction.EOF then ' record found
			if not isNull(rsDBfunction("graphColor")) then subColor = rsDBfunction("graphColor")
			if not isNull(rsDBfunction("graphOverlayColor")) then subOverlayColor = rsDBfunction("graphOverlayColor")
		end if
		rsDBfunction.Close
		set rsDBfunction = nothing
	
		if isNull(subColor) or subColor = "" then subColor = application("graphColorDefault") ' lighter blue
		if isNull(subColor2) or subColor2 = "" then subColor2 = application("graphColorDefault") ' lighter blue
		if isNull(subBrushStyle) or subBrushStyle = "" then subBrushStyle = 0 ' solid
		
		if isNull(subOverlayColor) or subOverlayColor = "" then subOverlayColor = application("graphColorComposite") ' 80% grey
		if isNull(subOverlayColor2) or subOverlayColor2 = "" then subOverlayColor2 = application("graphColorComposite") ' 80% grey
		if isNull(subBrushStyle2) or subBrushStyle2 = "" then subBrushStyle2 = 0 ' solid
	
		select case subGraphType
			case "small"
				maxX = 100
				maxY = 82
				sizer = 4'13
				cX = 50 '170 + 14
				cY = 30' 126 ' center of graph
				graphNameBase = "gos"
	
				lgFont = 5
				medFont = 4
				smFont = 2
				
			case "medium"
				maxX = 340
				maxY = 276
				sizer = 13
				cX = 170 + 14
				cY = 126 ' center of graph
				graphNameBase = "gomed"
	
				lgFont = 12
				medFont = 10
				smFont = 8
				
			case else ' large
				subGraphType = ""
				maxX = 590
				maxY = 480
				sizer = 24
				cX = 295
				cY = 220 ' center of graph
				graphNameBase = "go"
				
				lgFont = 18
				medFont = 15'16
				smFont = 10
		end select
					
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
	
'		+++++	Setup image path info
		set Image = Server.CreateObject("AspImage.Image")
		graphPath = server.MapPath("/results/graphs") & "/"
		instrumentImagePath = server.MapPath("/instruments/images") & "/"
		if session("language") <> "usa" then instrumentImagePath = server.MapPath("/instruments/images/" & session("language")) & "/"
	
'		+++++	Setup random character sequence for image name
		randomize()
		randomChar1 = chr((Int((26) * Rnd)) + 97) ' 97=letter 'a'
		randomChar2 = chr((Int((26) * Rnd)) + 97)
		randomChar3 = chr((Int((26) * Rnd)) + 97)
		randomChar4 = chr((Int((26) * Rnd)) + 97)
		randomCharCode = "_" & randomChar1 & randomChar2 & randomChar3 & randomChar4
'		Response.Write("<br>randomCharCode=" & randomCharCode)
 
'		+++++	Setup image	and graph name
		graphName = "asi_" & graphNameBase & randomCharCode & ".gif" ' do not use record ID#
		Image.FileName = graphPath & graphName
		Image.ImageFormat = 5 ' gif format    
		Image.MaxX = maxX
		Image.MaxY = maxY
		Image.PadSize = 0
    
'		Insert 9 style name images for large graph
		if subGraphType = "" then ' full size image
			Image.AddImage instrumentImagePath & "results_intrinsic.bmp",302,12
			Image.AddImage instrumentImagePath & "results_competitive.bmp",434,98
			Image.AddImage instrumentImagePath & "results_power.bmp",441,232
			Image.AddImage instrumentImagePath & "results_personal.bmp",398,347
			Image.AddImage instrumentImagePath & "results_social.bmp",235,393
			Image.AddImage instrumentImagePath & "results_entrusting.bmp",87,347
			Image.AddImage instrumentImagePath & "results_collaborative.bmp",4,232
			Image.AddImage instrumentImagePath & "results_contributory.bmp",39,98
			Image.AddImage instrumentImagePath & "results_vicarious.bmp",168,12
		end if

		Image.PenWidth = 2
		Image.PenStyle = 0
		Image.SetPixel 0,0,vbWhite

'		+++++	Shaded comparison graph on the 'bottom'
'		Draw initial comparison fill polygon
		Image.BrushStyle = 0 ' 4 for hatched
		Image.BrushColor = getColor(subOverlayColor) ' RGB color in hex ' RGB(makeDecimalRGB(subOverlayColor)) ' RGB(204,204,204) ' 80% grey : RGB(153,153,153) 60% grey
		Image.BeginPath
		Image.Polygon comBorderPts 
		Image.EndPath
		Image.FillPath
	
'		Draw hatched composite fill polygon
		if subBrushStyle2 > 0 then
			Image.BrushStyle = subBrushStyle2 ' 4 for hatched, 45-degree downward, left-to-right hatch
			Image.BrushColor = getColor(subOverlayColor2) ' RGB color in hex ' RGB(00,153,255)  lighter blue
			Image.BeginPath
			Image.Polygon comBorderPts 
			Image.EndPath
			Image.FillPath
		end if	
	
'		+++++	Shaded graph on the 'top'
'		Draw initial fill polygon
		Image.BrushStyle = 0 ' 4 for hatched
		Image.BrushColor = getColor(subColor) ' RGB color in hex ' RGB(00,153,255)  lighter blue
		Image.BeginPath
		Image.Polygon borderPts 
		Image.EndPath
		Image.FillPath
	
'		Draw hatched composite fill polygon
		if subBrushStyle > 0 then
			Image.BrushStyle = subBrushStyle ' 4 for hatched, 45-degree downward, left-to-right hatch
			Image.BrushColor = getColor(subColor2) ' RGB color in hex ' RGB(00,153,255)  lighter blue
			Image.BeginPath
			Image.Polygon borderPts 
			Image.EndPath
			Image.FillPath
		end if

'		Draw brown comparison outline
		Image.PenColor = RGB(153,153,00)
		Image.PenWidth = 2
		Image.X = comBorderPts(0,0)
		Image.Y = comBorderPts(0,1)
		for c = 1 to 9
			Image.LineTo comBorderPts(c,0), comBorderPts(c,1)
		next
	
'		Draw black individual outline
		Image.PenColor = RGB(00,00,00)
		Image.PenWidth = 2
		Image.X = borderPts(0,0)
		Image.Y = borderPts(0,1)
		for c = 1 to 9
			Image.LineTo borderPts(c,0), borderPts(c,1)
		next
	
'		draw chart circles
		Image.BrushStyle = 1 ' set brush style to "clear" rather than 0 which is "solid".
		Image.PenWidth = 1
 		for count = 1 to 7
			Image.Ellipse cX-(count*sizer),cY-(count*sizer),cX+(count*sizer),cY+(count*sizer)
		next

'		draw 9 spokes
		for c = 0 to 8
			Image.X = cX
			Image.Y = cY
			Image.LineTo cX + setX((c*40),sizer*7), cY - setY((c*40),sizer*7)
		next

'		draw 9 circles at each score point
		if subGraphType <> "small" then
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

'		draw red 3 category divider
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

		if subGraphType = "" then ' draw 3 main styles
			Image.AntiAliasText = true
		    Image.FontColor = RGB(80,00,00)
		    Image.FontName = "Arial"
		    Image.FontSize = lgFont
'			Image.Bold = True' upgrade has issues ?
'			Image.TextOut "INSTRUMENTAL", cX-90, (cY-44) + sizer*11, false
'			Image.TextOut "DIRECT", (cX - 41) + setX(60,sizer*10), (cY-50) - setY(60,sizer*10), false
'			Image.TextOut "RELATIONAL", (cX-75) + setX(240,sizer*10), (cY-50) + setY(240,sizer*10), false
			Image.AddImage instrumentImagePath & "results_r.bmp",0,48
			Image.AddImage instrumentImagePath & "results_d.bmp",410,48
			Image.AddImage instrumentImagePath & "results_i.bmp",205,440 ' was 185
		end if

'		draw scale numbers 1 - 7
		if subGraphType <> "small" then
			Image.AntiAliasText = false
			Image.FontColor = vbBlack
		    Image.FontSize = smFont
'			Image.Bold = False' upgrade has issues ?
			for c = 1 to 7
				Image.TextOut Cstr(c),cX+4,(cY-(c*sizer))+1, false
			next
		end if
	
'		draw todays date
		if subGraphType <> "small" then
			Image.FontSize = smFont
			dText = now() & " MST"
			Image.TextOut dText,int(cX-((Image.TextWidth( dText )) / 2)),Image.maxY-14,false
		end if

'		Adjust text for light grey, graph already drawn using colors so display text darker
		legendColor = subColor
		if lCase(subColor) = "cccccc" then subColor = "666666"
		if lCase(subColor) = "999999" then subColor = "666666"
		if lCase(subColor) = "ffffff" then subColor = "cccccc"
		legendOverlayColor = subOverlayColor
		if lCase(subOverlayColor) = "cccccc" then subOverlayColor = "666666"
		if lCase(subOverlayColor) = "999999" then subOverlayColor = "666666"
		if lCase(subOverlayColor) = "ffffff" then subOverlayColor = "cccccc"
		
		if subColor = subOverlayColor then
			if subOverlayColor2 <> "" then
				subOverlayColor = subOverlayColor2
				else
					if subColor2 <> "" then
						subColor = subColor2
					end if
			end if
		end if
		'
'		draw 9 style scores and comparison scores
'		Image.FontName = "Times new roman"' upgrade has issues ?
'		Image.Bold = True' upgrade has issues ?
		for c = 0 to 8
			Image.FontSize = medFont ' style names
			Image.FontColor = vbBlack		
			iText = scores(0,c+1)
			if subGraphType = "medium" then
				Image.TextOut iText, sText(c,0) - (Image.TextWidth(iText) / 2),sText(c,1) - Image.TextHeight(iText) + 3,false
			end if
			
'			Image.Bold = true' upgrade has issues ?
			Image.FontSize = (smFont + 2)' style scores
			Image.FontColor = getColor(subColor) ' RGB(00,102,255) ' lighter blue		
			iStyle = scores(1,c+1) ' iStyle = "(" & scores(1,c+1) & ")"
			if subGraphType <> "small" then
				Image.TextOut iStyle, sText(c,0) - Image.TextWidth(iStyle),sText(c,1),false
'				Image.FontColor = RGB(102,102,102) ' 80% grey
				Image.FontColor = getColor(subOverlayColor) ' RGB(00,102,255) ' lighter blue		
				Image.TextOut "(" & scores(2,c+1) & ")",sText(c,0) + 2,sText(c,1),false
			end if
'			Image.Bold = False' upgrade has issues ?
		next

		if Image.SaveImage then ' The image was saved so write the <img src> tag out for the browser to pick up
			imageUrl = "../" ' local web
			if session("onWeb") then imageUrl = "//" & application("domainName") & "/"
			URLArray = Split(Request.ServerVariables("URL"), "/")
			if URLArray(1) = "_stage" then imageUrl = imageUrl & URLArray(1) & "/"
			newGraphUrl = imageUrl & "results/graphs/" & graphName
'			Response.Write ("<br>graphName=" & graphName)
'			Response.Write ("<br>newGraphUrl=" & newGraphUrl)
		
'			Setup legendImage1
			Image.Resize 60,60
			Image.BrushStyle = 0 ' 4 for hatched, 45-degree downward, left-to-right hatch
			Image.BrushColor = getColor(legendColor) ' RGB color in hex ' RGB(00,153,255)  lighter blue
			Image.FillRect 0,0,60,60
	
'			Draw hatched composite fill if needed
			if subBrushStyle > 0 then
				Image.BrushStyle = 4'subBrushStyle ' 4 for hatched, 45-degree downward, left-to-right hatch
				Image.BrushColor = getColor(subColor2) ' RGB color in hex ' RGB(00,153,255)  lighter blue
				Image.FloodFill 20,20,RGB(00,153,255),1
			end if
		
			legendImage1url = "bad_url"
			Image.FileName = graphPath & "legend_" & graphName
			if Image.SaveImage then
				legendImage1url = imageUrl & "results/graphs/legend_" & graphName
			end if
		
'			Setup legendImage2
			Image.Resize 60,60
			Image.BrushStyle = 0 ' 4 for hatched, 45-degree downward, left-to-right hatch
			Image.BrushColor = getColor(legendOverlayColor) ' RGB color in hex ' RGB(00,153,255)  lighter blue
			Image.FillRect 0,0,60,60
	
'			Draw hatched composite fill if needed
			if subBrushStyle2 > 0 then
				Image.BrushStyle = subBrushStyle2 ' 4 for hatched, 45-degree downward, left-to-right hatch
				Image.BrushColor = getColor(subOverlayColor2) ' RGB color in hex ' RGB(00,153,255)  lighter blue
				Image.FloodFill 20,20,RGB(00,153,255),1
			end if
		
			legendImage2url = "bad_url"
			Image.FileName = graphPath & "legend2_" & graphName
			if Image.SaveImage then
				legendImage2url = imageUrl & "results/graphs/legend2_" & graphName
			end if
		
			else
'				Something happened and we couldn't save the image so just use an HTML header
'				We need to debug the script and find out what went wrong
				newGraphUrl = ""
			'	Response.Write ("</a><p align = 'center'>")
			'	Response.Write ("<h2>Error!</h2></p><a>")
		end if
    
		set Image = nothing
		createGraph = graphName
    
    end function
%>
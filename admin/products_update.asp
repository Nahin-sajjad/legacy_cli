<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_static.asp'-->

<!--#include virtual='/ssi/functions_products.asp'-->
<!-- needed to create static files -->

<%
'	+++++	Define page vars
	pageSingle = "item"
	frameName = "products"
	subExtraWidth = 12
	subTableWidth = 530 - subExtraWidth ' Used for static files

	set rsDB = Server.CreateObject("ADODB.Recordset")
	
	if Request.QueryString("task") = "remove" then ' remove selected record(s)
		set fs = CreateObject("Scripting.FileSystemObject")
		for c = 1 to Request.Form.Count
			ID = Request.Form.Item(c)
			if isNumeric(ID) and inStr(Request.Form.key(c),"box") > 0 then ' remove item images from server			
'				Item de-activated - do not delete images
'				call removeImage( server.MapPath("/" & application("cartImagesFolder") & "/image_" & ID & ".jpg" ) )
'				call removeImage( server.MapPath("/" & application("cartImagesFolder") & "/image_" & ID & ".gif" ) )
					
'				call removeImage( server.MapPath("/" & application("cartImagesFolder") & "/thumbnail_" & ID & ".jpg" ) )
'				call removeImage( server.MapPath("/" & application("cartImagesFolder") & "/thumbnail_" & ID & ".gif" ) )

'				rsDB.Open "DELETE FROM items WHERE itemID=" & ID, productsConn,0,1 ' delete 
				rsDB.Open "UPDATE products.items SET activeRecord=0 WHERE itemID=" & ID, productsConn,0,1 ' de-activate
				delCount = delCount + 1

'				Delete item display static pages
				staticFileName = server.MapPath("/" & application("itemDisplayFolder")) & "/item_" & ID & ".asp"
				'response.write "<p>del path=" & staticFileName & "<br />" 'jwdel
				if fs.FileExists(staticFileName) then fs.DeleteFile (staticFileName)
				
				staticFileName = server.MapPath("/" & application("generatedFilesFolder")) & "/summary/summary_" & ID & ".htm"
				'response.write "<p>del path2=" & staticFileName & "<br />" 'jwdel
				if fs.FileExists(staticFileName) then fs.DeleteFile (staticFileName)
		
				staticFileName = server.MapPath("/" & application("generatedFilesFolder")) & "/details/details_" & ID & ".htm"
				if fs.FileExists(staticFileName) then fs.DeleteFile (staticFileName)

'				Update effected static pages
				catID = 0
'				depID = 0
'				manID = 0
				rsDB.open "SELECT items.catID, items.depID, items.manID FROM products.items WHERE itemID=" & ID,productsConn,0,1
'				rsDB.open "SELECT items.catID FROM items WHERE itemID=" & ID,productsConn,0,1
				if not rsDB.bof and not rsDB.eof then
					catID = rsDB("catID")
					depID = rsDB("depID")
					manID = rsDB("manID")
				end if
				rsDB.close
				
				call updateListPages() ' products_update

			end if
		next
		
		set fs = nothing
		set rsDB = nothing
		if instr(lcase(Request.Form("pricingSchedule")), "pricing_schedule") > 0 then
			Response.Redirect( "pricing_schedule.asp?task=productList&msgCode=4&search=hold&delCount=" & delCount & "&searchText=" & searchText & "&searchField=" & searchField )
		else
			Response.Redirect( frameName & ".asp?msgCode=4&search=hold&delCount=" & delCount & "&searchText=" & searchText & "&searchField=" & searchField )
		end if
	
	end if ' task = "remove"
	
	sub updateImage(subImagePath,itemID) ' renames image from new product ( ID was 0 but is now assigned )
'		Response.Write("<br>subImagePath=" & subImagePath )
		if fs.FileExists(subImagePath) then
			newSubImagePath = replace(subImagePath,"_0.","_" & itemID & ".")
			fs.CopyFile subImagePath , newSubImagePath
			fs.DeleteFile (subImagePath)
			iCount = iCount + 1
		end if
	end sub
	
	sub removeImage(subImagePath)
'		Response.Write("<br>subImagePath=" & subImagePath )
		if fs.FileExists(subImagePath) then
			fs.DeleteFile (subImagePath)
			iCount = iCount + 1
		end if
	end sub
	
	itemID = Request.QueryString("itemID")
	if instr(lcase(Request.Form("pricingSchedule")), "pricing_schedule") > 0 then
		if itemID = "" or not isNumeric(itemID) then Response.Redirect("pricing_schedule.asp?task=productList&msgCode=1")
	else
		if itemID = "" or not isNumeric(itemID) then Response.Redirect(frameName & ".asp?msgCode=1&search=hold")
	end if
	itemID = cInt(itemID)

	makeFiles = checkNull(Request.Form("makeFiles"),"t/f")

	dateAdded = checkNull(Request.Form("dateAdded"),"date")
	if isNull(dateAdded) then dateAdded = date()
	activeRecord = convertTF_to_01(Request.Form("activeRecord"))
	featuredItem = convertTF_to_01(Request.Form("featuredItem"))
	dropShip = convertTF_to_01(Request.Form("dropShip"))
	
	itemNum = checkNull(Request.Form("itemNum"),50)
	itemName = checkNull(Request.Form("itemName"),100)
	itemStock = checkNull(Request.Form("itemStock"),"num")
	digitalMedium = Request.Form("digitalMedium")
		
	depID = 1'checkNull(Request.Form("depID"),"int")
	catID = checkNull(Request.Form("catID"),"int")
	supplierID = checkNull(Request.Form("supplierID"),"int")
	manID = 1'checkNull(Request.Form("manID"),"int")
	description = checkNull(Request.Form("description"),"memo")
	description2 = checkNull(Request.Form("description2"),"memo")

	itemRetailPrice = checkNull(Request.Form("itemRetailPrice"),"num")
	itemPrice2 = checkNull(Request.Form("itemPrice2"),"num")
	itemPrice3 = checkNull(Request.Form("itemPrice3"),"num")
	itemPrice4 = checkNull(Request.Form("itemPrice4"),"num")
	itemPrice5 = checkNull(Request.Form("itemPrice5"),"num")
	itemPrice6 = checkNull(Request.Form("itemPrice6"),"num")
		
	itemWholesaleCost = checkNull(Request.Form("itemWholesaleCost"),"num")
	shipCost = checkNull(Request.Form("shipCost"),"num")
	if isNull(shipCost) then shipCost = 0
	sortOrder = checkNull(Request.Form("sortOrder"),"num")
	if isNull(sortOrder) or Not(isNumeric(sortOrder)) or sortOrder = "" then sortOrder = 999
	if isNumeric(sortOrder) then sortOrder = cInt(sortOrder)
	itemWeight = checkNull(Request.Form("itemWeight"),"longInt")' grams
	if isNull(itemWeight) then itemWeight = 1
	itemWeightOzs = checkNull(Request.Form("itemWeightOzs"),"int")' ounces
	if not isNull(itemWeightOzs) then itemWeight = itemWeightOzs * 28 ' convert ounces to grams
	
	clearancePrice = checkNull(Request.Form("clearancePrice"),"num")
	clearanceItem = convertTF_to_01(Request.Form("clearanceItem"))
	
'	manPartNum = checkNull(Request.Form("manPartNum"),50)
		
'	++++++++++++++++++++  start form validaton  +++++++++++++++++++++++++++
	eCode = 0
	if not isNull(itemNum) then ' remove spaces from around dashes (-) used in item numbers
		itemNum = replace(itemNum," - ","-")
		itemNum = replace(itemNum,"- ","-")
		itemNum = replace(itemNum," -","-")
		itemNum = uCase(itemNum)
	end if
	
'	if not isNull(manPartNum) then ' remove spaces from around dashes (-) used in item numbers
'		manPartNum = replace(manPartNum," - ","-")
'		manPartNum = replace(manPartNum,"- ","-")
'		manPartNum = replace(manPartNum," -","-")
'		manPartNum = uCase(manPartNum)
'	end if
	
	if itemID = 0 then ' check if new itemNum is valid
		SQL = "SELECT items.itemNum FROM products.items WHERE itemNum = '" & itemNum & "'"
		rsDB.Open SQL,productsConn,0,1 '	search for duplicate
		if not rsDB.BOF and not rsDB.EOF then ' that itemNum is already being used
			eCode = 1
		end if
		rsDB.Close
	end if
	
'	++++++++++++++++++++  end validaton  ++++++++++++++++++++++++++++++++++

	if eCode = 0 then
		if itemID = 0 then ' add a new record if needed
			newRecord = true
			rsDB.CursorLocation = 3
			rsDB.Open "products.items", productsConn, 1, 3
			rsDB.Addnew
			rsDB("dateAdded") = date()
			rsDB.Update
			itemID = rsDB("itemID")' auto num field
			rsDB.Close
			
			set fs = CreateObject("Scripting.FileSystemObject")	' update image names
			call updateImage( server.MapPath("/" & application("cartImagesFolder") & "/image_0.gif" ),itemID)
			call updateImage( server.MapPath("/" & application("cartImagesFolder") & "/image_0.jpg" ),itemID)
			
			call updateImage( server.MapPath("/" & application("cartImagesFolder") & "/thumbnail_0.gif" ),itemID)
			call updateImage( server.MapPath("/" & application("cartImagesFolder") & "/thumbnail_0.jpg" ),itemID)
			set fs = nothing	
		end if

'		Update items table
		SQL = "SELECT items.* FROM products.items WHERE itemID = " & itemID
		rsDB.Open SQL, productsConn, 1, 3
		rsDB("dateUpdated") = date()
		rsDB("activeRecord") = activeRecord
		rsDB("featuredItem") = featuredItem
		rsDB("dropShip") = dropShip
	
		rsDB("itemName") = itemName
		rsDB("itemNum") = itemNum
		rsDB("itemStock") = itemStock
		rsDB("digitalMedium") = digitalMedium
		
		rsDB("depID") = depID
		rsDB("catID") = catID
		rsDB("supplierID") = supplierID
		rsDB("manID") = manID

		rsDB("description") = checkNull(description,250)
		rsDB("description2") = checkNull(description2,250)
		
		rsDB("itemRetailPrice") = itemRetailPrice
		rsDB("itemPrice2") = itemPrice2
		rsDB("itemPrice3") = itemPrice3
		rsDB("itemPrice4") = itemPrice4
		rsDB("itemPrice5") = itemPrice5
		rsDB("itemPrice6") = itemPrice6
		
		rsDB("itemWholesaleCost") = itemWholesaleCost
		rsDB("shipCost") = shipCost
		rsDB("sortOrder") = sortOrder
		rsDB("itemWeight") = itemWeight
		rsDB("itemWeightOzs") = itemWeightOzs
		rsDB("clearancePrice") = clearancePrice
		rsDB("clearanceItem") = clearanceItem
			
'		rsDB("manPartNum") = manPartNum
	
		rsDB.Update
		rsDB.Close
		
		if Session("searchField") = "" then
			Session("searchField") = "itemName"
		end if
		Session("searchText") = itemName
		
'		+++++	Update static files
		if makeFiles then 				
			set fs = CreateObject("Scripting.FileSystemObject")
		
			SQL = "SELECT items.itemID, items.activeRecord, items.proPrice, items.itemNum, items.itemName, items.itemStock, items.itemRetailPrice, items.clearanceItem, items.clearancePrice, items.description, items.description2, items.shipCost, items.sortOrder, items.catID, items.itemWeight, items.itemWeightOzs, items.manPartNum, items.manID, items.material, category.categoryName, manufacturers.manName FROM (products.items LEFT JOIN products.category ON category.catID=items.catID) LEFT JOIN products.manufacturers ON items.manID=manufacturers.manID"
			whereSQL = " WHERE itemID=" & itemID
'			Response.Write("SQL=" & SQL & whereSQL & orderBy)
		
			rsDB.Open SQL & whereSQL, productsConn, 1,1
			if not rsDB.BOF and not rsDB.EOF then
				fullListingHtml = getItemSourceHtml(itemID,true) ' true = show details : false = product summary	
'				Save details/details_xx.htm file to server
				serverFileName = server.MapPath("/" & application("generatedFilesFolder")) & "/details/details_" & itemID & ".htm"' path and name on server
'				Response.Write("<br>1serverFileName=" & serverFileName ) 'jwt
				call saveFileToServer(serverFileName,fullListingHtml) ' functions_static
	
'				Set up <title> tag attributes for full page item display
				categoryName = getCategoryName(catID)
				departmentName = getDepartmentName(depID)
				manName = getManufacturerName(manID)
			
				productsTitleTag = prepareTitle(manName & " : " & itemName & " " & categoryName & " " & currencyTest(itemPrice) ) '  ../ssi/functions_products
				productsMetaDescription = prepareTitle(manName & " " & itemName & " " & categoryName & " : " & currencyTest(itemPrice) & " : " & description) '  ../ssi/functions_products
				productsMetaKeywords = prepareKeywords(manName & " " & itemName & " " & categoryName & " " & description)' ../ssi/functions_products
		
				fullPageHeadHtml = getFullPageHeadHtml(productsTitleTag,productsMetaDescription,productsMetaKeywords) ' functions_static
					
				fullPageHeadHtml = fullPageHeadHtml & "<script language='javascript' type='text/javascript'>" & chr(10)
				fullPageHeadHtml = fullPageHeadHtml & "<!--" & chr(10)
				fullPageHeadHtml = fullPageHeadHtml & "var add_hover = new Image();add_hover.src = '../" & application("cartFolder") & "/images/cart/cart_add_hover.gif';" & chr(10)
				fullPageHeadHtml = fullPageHeadHtml & "//-->" & chr(10)
				fullPageHeadHtml = fullPageHeadHtml & "</script>" & chr(10)
	
'				Add <html> <head> and ssi's to fullListingHtml to create full html page with banner and nav
				itemPageHtml = getFullPageHtml(fullPageHeadHtml,fullListingHtml,true) ' functions_static

'				Save item_xx.asp file to server			
				serverFileName = server.MapPath("/" & application("itemDisplayFolder")) & "/item_" & itemID & ".asp"' path and name on server
'				Response.Write("<br>2serverFileName=" & serverFileName ) 'jwt
				call saveFileToServer(serverFileName,itemPageHtml) ' functions_static

				fullListingHtml = getItemSourceHtml(itemID,false) ' true = show details : false = product summary	
'				Save summary/summary_xx.htm file to server
				serverFileName = server.MapPath("/" & application("generatedFilesFolder")) & "/summary/summary_" & itemID & ".htm"' path and name on server
'				Response.Write("<br>3serverFileName=" & serverFileName ) 'jwt
				call saveFileToServer(serverFileName,fullListingHtml) ' functions_static

			end if
			rsDB.close
	
			call updateListPages() ' products_update / products_quick_update
	
			set fs = nothing
			
		end if
'		+++++	End Update static files

		set rsDB = Nothing
		
		if instr(lcase(Request.Form("pricingSchedule")), "pricing_schedule") > 0 then
			if newRecord then Response.Redirect( "pricing_schedule.asp?task=productList&msgCode=3" )' new record added
			Response.Redirect( "pricing_schedule.asp?task=productList&msgCode=2" )' record updated
		else
			if newRecord then Response.Redirect( frameName & ".asp?msgCode=3&makeFiles=" & makeFiles & "&search=yes&searchField=catID&searchText=" & catID)' new record added
			Response.Redirect( frameName & ".asp?msgCode=2&makeFiles=" & makeFiles & "&search=yes&searchField=catID&searchText=" & catID )' record updated
		end if
		
		else ' form validation error -- create form to pass info back to _edit.asp page
			Response.Write("<html><head></head><body background='../images/background.gif' topmargin='10' marginheight='10' onLoad='document.forms[0].submit();'>" & chr(10))
			Response.Write("<div align='center'><a href='../index.asp' name='pageTop'><img src='../images/banner.gif' border='0'></a><br><img src='../images/spacer.gif' width='10' height='800'></div>" & chr(10))
			Response.Write("<form method='post' action='" & frameName & "_edit.asp?itemID=" & itemID & "&eCode=" & eCode & "' id='form1' name='form1'>" & chr(10))
			Response.Write("<input type='hidden' name='makeFiles' value=""" & makeFiles & """>" & chr(10))
			Response.Write("<input type='hidden' name='eCodeInfo' value=""" & eCodeInfo & """>" & chr(10))
			Response.Write("<input type='hidden' name='dateAdded' value=""" & dateAdded & """>" & chr(10))
			Response.Write("<input type='hidden' name='activeRecord' value=""" & activeRecord & """>" & chr(10))
			Response.Write("<input type='hidden' name='featuredItem' value=""" & featuredItem & """>" & chr(10))
			Response.Write("<input type='hidden' name='dropShip' value=""" & dropShip & """>" & chr(10))

			Response.Write("<input type='hidden' name='itemNum' value=""" & itemNum & """>" & chr(10))
			Response.Write("<input type='hidden' name='itemName' value=""" & itemName & """>" & chr(10))
			Response.Write("<input type='hidden' name='itemStock' value=""" & itemStock & """>" & chr(10))
			Response.Write("<input type='hidden' name='digitalMedium' value=""" & digitalMedium & """>" & chr(10))
			
'			Response.Write("<input type='hidden' name='depID' value=""" & depID & """>" & chr(10))
			Response.Write("<input type='hidden' name='catID' value=""" & catID & """>" & chr(10))
			Response.Write("<input type='hidden' name='supplierID' value=""" & supplierID & """>" & chr(10))
'			Response.Write("<input type='hidden' name='manID' value=""" & manID & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='itemRetailPrice' value=""" & itemRetailPrice & """>" & chr(10))
			Response.Write("<input type='hidden' name='itemPrice2' value=""" & itemPrice2 & """>" & chr(10))
			Response.Write("<input type='hidden' name='itemPrice3' value=""" & itemPrice3 & """>" & chr(10))
			Response.Write("<input type='hidden' name='itemPrice4' value=""" & itemPrice4 & """>" & chr(10))
			Response.Write("<input type='hidden' name='itemPrice5' value=""" & itemPrice5 & """>" & chr(10))
			Response.Write("<input type='hidden' name='itemPrice6' value=""" & itemPrice6 & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='itemWholesaleCost' value=""" & itemWholesaleCost & """>" & chr(10))
			Response.Write("<input type='hidden' name='shipCost' value=""" & shipCost & """>" & chr(10))
			Response.Write("<input type='hidden' name='sortOrder' value=""" & sortOrder & """>" & chr(10))
			Response.Write("<input type='hidden' name='itemWeight' value=""" & itemWeight & """>" & chr(10))
			Response.Write("<input type='hidden' name='itemWeightOzs' value=""" & itemWeightOzs & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='clearancePrice' value=""" & clearancePrice & """>" & chr(10))
			Response.Write("<input type='hidden' name='clearanceItem' value=""" & clearanceItem & """>" & chr(10))
			
'			Response.Write("<input type='hidden' name='manPartNum' value=""" & manPartNum & """>" & chr(10))
		
			Response.Write("<input type='hidden' name='description' value='" & request.Form("description") & "'>" & chr(10))
			Response.Write("<input type='hidden' name='description2' value='" & request.Form("description2") & "'>" & chr(10))
			
			Response.Write("<noscript><input type='submit' class='submit' value='Validation error - Click here to return to the form' id='submit1' name='submit1'></noscript>" & chr(10))
			Response.Write("</form>" & chr(10))
			Response.Write("</body></html>" & chr(10))
			Response.flush

			set rsDB = Nothing
	end if ' eCode = 0
		
	sub updateListPages() ' 2/19/2006 ' used on a/products_update.asp and a/products_quick_update.asp pages
		listingPageHtml = getCategoryPageHtml(catID,0) ' functions_static
		if listingPageHtml <> "" then ' Save file to server
	'		counter = counter + 1	
			serverFileName = server.MapPath("/" & application("itemListsFolder") & "/category_" & catID & ".asp")' path and name on server
'			Response.Write("<br>4serverFileName=" & serverFileName) 'jwt
			call saveFileToServer(serverFileName,listingPageHtml) ' true if saved
		end if
		
		listingPageHtml = getDepartmentPageHtml(depID,0) ' functions_static
		if listingPageHtml <> "" then ' Save file to server
	'		counter = counter + 1	
			serverFileName = server.MapPath("/" & application("itemListsFolder") & "/department_" & depID & ".asp")' path and name on server
'			Response.Write("<br>5serverFileName=" & serverFileName) 'jwt
			call saveFileToServer(serverFileName,listingPageHtml) ' true if saved
		end if
		
		listingPageHtml = getManufacturerPageHtml(manID,0) ' functions_static
		if listingPageHtml <> "" then ' Save file to server
	'		counter = counter + 1
			serverFileName = server.MapPath("/" & application("itemListsFolder") & "/manufacturer_" & manID & ".asp")' path and name on server
'			Response.Write("<br>6serverFileName=" & serverFileName) 'jwt
			call saveFileToServer(serverFileName,listingPageHtml) ' true if saved
		end if
		
		call createProductsIndexListPage() ' products_index_list.asp
	end sub
	
%>
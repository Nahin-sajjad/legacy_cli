<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	<!--#include virtual='/ssi/functions_products.asp'-->
	
'	Functions:
'	getDepartmentName()
'	getCategoryName()
'	getSupplierName()
'	getManufacturerName()
'	getCatID()
'	getItemNum()
'	getItemName()
'	getImageHtml()
'	makeNumeric()
'	getPrice()
'	getPriceText()
'	getBothPricesText()
'	prepareTitle()
'	prepareKeywords()

'	Subs:
'	
	function getDepartmentName ( subRecordID )
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		getDepartmentName = ""' default
		if isNumeric(subRecordID) and subRecordID <> "" then
			rsDBfunction.open "SELECT departments.departmentName FROM products.departments WHERE depID=" & subRecordID,productsConn,0,1
			if not rsDBfunction.eof then getDepartmentName = rsDBfunction("departmentName")
			rsDBfunction.close
		end if
		set rsDBfunction = nothing
	end function
		
	function getCategoryName ( subRecordID )
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		getCategoryName = ""' default
		if isNumeric(subRecordID) and subRecordID <> "" then
			rsDBfunction.open "SELECT category.categoryName FROM products.category WHERE catID=" & subRecordID,productsConn,0,1
			if not rsDBfunction.eof then getCategoryName = rsDBfunction("categoryName")
			rsDBfunction.close
		end if
		set rsDBfunction = nothing
	end function
		
	function getSupplierName ( subRecordID )
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		getSupplierName = ""' default
		if isNumeric(subRecordID) and subRecordID <> "" then
			rsDBfunction.open "SELECT suppliers.supplierName FROM products.suppliers WHERE supplierID=" & subRecordID,productsConn,0,1
			if not rsDBfunction.eof then getSupplierName = rsDBfunction("supplierName")
			rsDBfunction.close
		end if
		set rsDBfunction = nothing
	end function
		
	function getManufacturerName ( subRecordID )
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		getManufacturerName = ""' default
		if isNumeric(subRecordID) and subRecordID <> "" then
			rsDBfunction.open "SELECT manufacturers.manName FROM products.manufacturers WHERE manID=" & subRecordID,productsConn,0,1
			if not rsDBfunction.eof then getManufacturerName = rsDBfunction("manName")
			rsDBfunction.close
		end if
		set rsDBfunction = nothing
	end function

	function getCatID ( theItemID )
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		getCatID = ""' default
		if isNumeric(theItemID) and theItemID <> "" then
			rsDBfunction.open "SELECT items.catID FROM products.items WHERE itemID=" & theItemID,productsConn,0,1
			if not rsDBfunction.eof then getCatID = rsDBfunction("catID")
			rsDBfunction.close
		end if
		set rsDBfunction = nothing
'		Response.Write("theItemID=" & theItemID)
	end function
	
	function getItemNum( theItemID )
		Set rsDBfunction = Server.CreateObject("ADODB.Recordset")	
	'	Response.Write("theItemID=" & theItemID)
		getItemNum = "0"' default
		if isNumeric(theItemID) and theItemID <> "" then
			rsDBfunction.open "SELECT items.itemNum FROM products.items WHERE itemID=" & theItemID,productsConn,0,1
			if not rsDBfunction.eof then getItemNum = rsDBfunction("itemNum")
			rsDBfunction.close
		end if
		Set rsDBfunction = nothing
'		Response.Write("getItemNum=" & getItemNum)
	end function
	
	function getItemName( theItemID )
		Set rsDBfunction = Server.CreateObject("ADODB.Recordset")	
	'	Response.Write("theItemID=" & theItemID)
		getItemName = "" ' default
		if isNumeric(theItemID) and theItemID <> "" then
			rsDBfunction.open "SELECT items.itemName FROM products.items WHERE itemID=" & theItemID,productsConn,0,1
			if not rsDBfunction.eof then getItemName = rsDBfunction("itemName")
			rsDBfunction.close
		end if
		Set rsDBfunction = nothing
'		Response.Write("getItemName=" & getItemName)
	end function
	
	function getImageHtml(subID,subImageName,subAltText,subBorder) ' 2/2/2006 prep .jpg or .gif logo image
		subBorderStyle = ""
		if subBorder then subBorderStyle = "imageStyle1"
		
		getImageHtml = "<img class='" & subBorderStyle & "' src='../images/image_missing.gif' alt='Item ID" & subID & " image missing'>"
		if isNumeric(subID) then
			set subFS = CreateObject("Scripting.FileSystemObject")
			subImageName = application("cartImagesFolder") & "\" & subImageName ' no extension yet
			subServerFileName = server.MapPath("/" & subImageName)
		'	Response.Write("<br>subServerFileName=" & subServerFileName )		
			if subFS.FileExists(subServerFileName & ".jpg") then
		'		imgSrc = "../" & subImageName & ".jpg"
		'		Response.Write("<br>imgSrc=" & imgSrc )		
			
			
				getImageHtml = "<a href='../" & application("itemDisplayFolder") & "/item_" & subID & ".asp'><img class='" & subBorderStyle & "' src='../" & subImageName & ".jpg' border='0' alt='" & subAltText & "' border='0'></a>"
	'			getImageHtml = "<a href='../" & application("cartFolder") & "/cart_item_review.asp?itemID=" & subID & "'><img class='" & subBorderStyle & "' src='../" & subImageName & ".jpg' border='0' alt='" & subAltText & "' border='0'></a>"
			end if
			if subFS.FileExists(subServerFileName & ".gif") then
				getImageHtml = "<a href='../" & application("itemDisplayFolder") & "/item_" & subID & ".asp'><img class='" & subBorderStyle & "' src='../" & subImageName & ".gif' border='0' alt='" & subAltText & "' border='0'></a>"
	'			getImageHtml = "<a href='../" & application("cartFolder") & "/cart_item_review.asp?itemID=" & subID & "'><img class='" & subBorderStyle & "' src='../" & subImageName & ".gif' border='0' alt='" & subAltText & "' border='0'></a>"
			end if
			set subFS = nothing
		end if		
	end function ' end prep logo image

'	+++++	Price display functions
	function makeNumeric(theNumber) ' 10/10/2001 - used in Price display functions
		If not isNumeric(theNumber) then theNumber = 0
		makeNumeric = theNumber
	end function
	
	function getPrice(itemPrice,clearanceItem,clearancePrice,proPrice)
		getPrice = currencyTest(itemPrice)
		if clearanceItem then getPrice = currencyTest(clearancePrice)
		if session("proForm") and isNumeric(proPrice) then ' use pro-form price if less than clearance price
			getPrice = currencyTest(proPrice)
			if clearanceItem and makeNumeric(proPrice) > makeNumeric(clearancePrice) then getPrice = currencyTest(clearancePrice)
		end if
	end function
	
	function getPriceText(itemPrice,clearanceItem,clearancePrice,proPrice)
		getPriceText = currencyTest(itemPrice)
		if clearanceItem then getPriceText = "<font color='#009900'>" & currencyTest(clearancePrice) & "</font>"
		if session("proForm") and isNumeric(proPrice) then ' use pro-form price if less than clearance price
			getPriceText = "<font color='#cc9933'>" & currencyTest(proPrice) & "</font>"
			if clearanceItem and makeNumeric(proPrice) > makeNumeric(clearancePrice) then getPriceText = "<font color='#009900'>" & currencyTest(clearancePrice) & "</font>"
		end if
	end function
	
	function getBothPricesText(itemPrice,clearanceItem,clearancePrice,proPrice)
		getBothPricesText = currencyTest(itemPrice)
		if clearanceItem then getBothPricesText = "<strike>" & currencyTest(itemPrice) & "</strike>&nbsp;<font color='#009900'>" & currencyTest(clearancePrice) & " on sale</font>"
		if session("proForm") and isNumeric(proPrice) then ' use pro-form price if less than clearance price
			getBothPricesText = "<strike>" & currencyTest(itemPrice) & "</strike>&nbsp;<font color='#cc9933'>" & currencyTest(proPrice) & " pro-form price</font>"
			if clearanceItem and makeNumeric(proPrice) > makeNumeric(clearancePrice) then getBothPricesText = "<strike>" & currencyTest(itemPrice) & "</strike>&nbsp;<font color='#009900'>" & currencyTest(clearancePrice) & " sale price</font>"
		end if
	end function
'	+++++	End Price display functions	

	function prepareTitle(theText) ' 4/12/2006
		theText = replace(theText,"&amp;"," ")
		theText = replace(theText,"&","")
		theText = replace(theText," - "," ")
		theText = replace(theText,"-"," ")
		theText = replace(theText,"<br>"," ")
		theText = replace(theText,"<","")
		theText = replace(theText,">","")
		theText = replace(theText,"'","")' remove '
		theText = replace(theText,chr(34),"")' remove "
		theText = replace(theText," / "," ")
		theText = replace(theText,"/"," ")
		theText = replace(theText,",,,",", ")
		theText = replace(theText,",,",", ")
		theText = replace(theText,",",", ")
		theText = replace(theText,",  ",", ")
		theText = replace(theText,"  "," ")
		theText = replace(theText,"   "," ")
		theText = replace(theText,":  : ",": ")
		theText = replace(theText,":  :",": ")
		prepareTitle = left(theText,150)
	end function
	
	function prepareKeywords(metaKeywords) ' 4/12/2006
		if not isNull(metaKeywords) then
			metaKeywords = lCase(metaKeywords)
			metaKeyWords = replace(metaKeyWords,"&amp;",",")
			metaKeyWords = replace(metaKeyWords," with "," , ")
			metaKeyWords = replace(metaKeyWords," can "," , ")
			metaKeyWords = replace(metaKeyWords," and "," , ")
			metaKeyWords = replace(metaKeyWords," the "," , ")
			metaKeyWords = replace(metaKeyWords," or "," , ")
			metaKeyWords = replace(metaKeyWords," of "," , ")
			metaKeyWords = replace(metaKeyWords," our "," , ")
			metaKeyWords = replace(metaKeyWords," that "," , ")
			metaKeyWords = replace(metaKeyWords," has "," , ")
			metaKeyWords = replace(metaKeyWords," to "," , ")
			metaKeyWords = replace(metaKeyWords," any "," , ")
			metaKeyWords = replace(metaKeyWords," on "," , ")
			metaKeyWords = replace(metaKeyWords," for "," , ")
			metaKeyWords = replace(metaKeyWords," is "," , ")
			metaKeyWords = replace(metaKeyWords," in "," , ")
			metaKeyWords = replace(metaKeyWords," from "," , ")
			metaKeyWords = replace(metaKeyWords," other "," , ")
			metaKeyWords = replace(metaKeyWords," a "," , ")
			metaKeyWords = replace(metaKeyWords,"&",",")
			metaKeyWords = replace(metaKeyWords," - ",",")
			metaKeyWords = replace(metaKeyWords,"-",",")
			metaKeyWords = replace(metaKeyWords,".","")
			metaKeyWords = replace(metaKeyWords,"'","")' remove '
			metaKeyWords = replace(metaKeyWords,chr(34),"")' remove "
			metaKeyWords = replace(metaKeyWords," / ",",")
			metaKeyWords = replace(metaKeyWords,"/",",")
			metaKeyWords = replace(metaKeyWords,"   ",",")
			metaKeyWords = replace(metaKeyWords,"  ",",")
			metaKeyWords = replace(metaKeyWords," ",",")
			metaKeyWords = replace(metaKeyWords,",,,",",")
			metaKeyWords = replace(metaKeyWords,",,",",")
			metaKeyWords = replace(metaKeyWords,",,",",")
			metaKeyWords = replace(metaKeyWords,",",", ")
			metaKeyWords = replace(metaKeyWords,",  ",", ")
			metaKeyWords = replace(metaKeyWords,":,",", ")
			metaKeyWords = replace(metaKeyWords,", ",",")
			if right(metaKeyWords,2) = ", " then metaKeyWords = left(metaKeyWords,len(metaKeyWords)-2)
	'		add parse for '1, ' , '2, ', 'a, ' , 'b, ', etc
			prepareKeywords = left(metaKeyWords,300)
			else
				prepareKeywords = "N/A"
		end if
	end function
%>
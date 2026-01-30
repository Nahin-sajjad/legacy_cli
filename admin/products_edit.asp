<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

	<!--#include virtual='/ssi/dbconn.asp'-->

	<!--#include virtual='/ssi/functions_extras.asp'-->

<%
	CodePage = 65001
	Response.CharSet = "8859-1"

'	+++++	Define page vars
	pageSingle = "item"
	frameName = "products"
	tableWidth = 600
	colSpan = 3
	
	pageTitle = "Product Management"

	Set rsDB = Server.CreateObject("ADODB.Recordset")
	
	if Request.QueryString("task") = "deleteImage" or Request.QueryString("task") = "deleteThumbnail" then ' delete image and thumbnail icon routine
		ID = Request.QueryString("ID") ' listing ID
		set fs = CreateObject("Scripting.FileSystemObject")
			
		if Request.QueryString("task") = "deleteImage" then
			if fs.FileExists(server.MapPath("/" & application("cartImagesFolder") & "/image_" & ID & ".jpg")) then fs.DeleteFile (server.MapPath("/" & application("cartImagesFolder") & "/image_" & ID & ".jpg"))
			if fs.FileExists(server.MapPath("/" & application("cartImagesFolder") & "/image_" & ID & ".gif")) then fs.DeleteFile (server.MapPath("/" & application("cartImagesFolder") & "/image_" & ID & ".gif"))
		end if
			
		if Request.QueryString("task") = "deleteThumbnail" then
			if fs.FileExists(server.MapPath("/" & application("cartImagesFolder") & "/thumbnail_" & ID & ".jpg")) then fs.DeleteFile (server.MapPath("/" & application("cartImagesFolder") & "/thumbnail_" & ID & ".jpg"))
			if fs.FileExists(server.MapPath("/" & application("cartImagesFolder") & "/thumbnail_" & ID & ".gif")) then fs.DeleteFile (server.MapPath("/" & application("cartImagesFolder") & "/thumbnail_" & ID & ".gif"))
		end if
			
		set fs = nothing
		Response.Redirect( frameName & "_edit.asp?itemID=" & ID )
	end if

	eCode = Request.QueryString("eCode")

	itemID = Request.QueryString("itemID")
	if itemID = "" or not isNumeric(itemID) then Response.Redirect( frameName & ".asp?msgCode=1&search=hold")
	itemID = cInt(itemID)
	
	if itemID > 0 then
		if eCode = "" then ' no error - first time to page - set fields from db
			SQL = "SELECT items.*, manufacturers.manName FROM products.items LEFT JOIN products.manufacturers ON items.manID=manufacturers.manID WHERE itemID = " & itemID
			rsDB.Open SQL, productsConn,0,1
			if rsDB.BOF and rsDB.EOF then ' no records found
				rsDB.Close
				set rsDB = Nothing
				Response.Redirect(frameName & ".asp?msgCode=0&search=hold")	
			end if

			makeFiles = false ' disable static files by deafult
			
			dateAdded = setDateV2(rsDB("dateAdded"))
			if not isDate(dateAdded) then dateAdded = date()
			activeRecord = rsDB("activeRecord")
			featuredItem = rsDB("featuredItem")
			dropShip = rsDB("dropShip")
			
			itemName = rsDB("itemName")
			itemNum = rsDB("itemNum")
			itemStock = rsDB("itemStock")
			digitalMedium = rsDB("digitalMedium")
			
'			depID = rsDB("depID")
			catID = rsDB("catID")
			supplierID = rsDB("supplierID")
'			manID = rsDB("manID")
		
			description = rsDB("description")
			description2 = rsDB("description2")
		
			itemRetailPrice = rsDB("itemRetailPrice")
			itemPrice2 = rsDB("itemPrice2")
			itemPrice3 = rsDB("itemPrice3")
			itemPrice4 = rsDB("itemPrice4")
			itemPrice5 = rsDB("itemPrice5")
			itemPrice6 = rsDB("itemPrice6")
		
			itemWholesaleCost = rsDB("itemWholesaleCost")
			clearancePrice = rsDB("clearancePrice")
			clearanceItem = rsDB("clearanceItem")
			
			shipCost = rsDB("shipCost") ' 'flatFee' shipping system cost
			sortOrder = rsDB("sortOrder") ' 'sortOrder' for display
			if isNull(sortOrder) or Not(isNumeric(sortOrder)) or sortOrder = "" then sortOrder = 999
			if isNumeric(sortOrder) then sortOrder = cInt(sortOrder)
			itemWeight = rsDB("itemWeight") ' 'weight' shipping system : base rate + weight calculation cost
			itemWeightOzs = rsDB("itemWeightOzs")' 'weight' shipping system : base rate + weight calculation cost
			if not isNull(itemWeightOzs) then itemWeight = "" ' hide grams if entry is in lbs.

'			manPartNum = rsDB("manPartNum")
		
			rsDB.Close
			
		end if ' if eCode = ""
		
		pageInfo = "<img src='../images/system/icon_system_" & frameName & "_edit.gif' width='18' height='18'>&nbsp;<b><font class='fontMed'>Editing " & pageSingle & " #" & itemID & ", " & itemName & "</font></b>"
		pageInfoDeleteHtml = "<img src='../images/system/icon_system_" & frameName & "_delete.gif' width='18' height='18'>&nbsp;<a href='javascript:deleteRecord();' class='linkMed'>Delete this " & pageSingle & "</a>&nbsp;&nbsp;&nbsp;"
		
		viewStoreHtml = "<img src='../images/system/icon_system_products_display.gif' width='18' height='18'>&nbsp;<a href=""javascript:openPopupWindow('../" & application("itemDisplayFolder") & "/item_" & itemID & ".asp',600,800);"" class='linkMed'>View the store front page for this " & pageSingle & "</a>"
'		viewStoreHtml = "<img src='../images/system/icon_preview.gif' width='18' height='18'>&nbsp;<a href=""javascript:openPopupWindow('../" & application("cartFolder") & "/cart_item_review.asp?itemID=" & itemID & "',600,800);"" class='linkMed'>View the store front page for this " & pageSingle & "</a>"
		if not activeRecord then viewStoreHtml = "&nbsp;"
		
		else ' itemID = 0 : new record
			pageInfo = "<img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18'>&nbsp;<b><font class='fontMed'>Adding a new " & pageSingle & "</font></b>"
			if eCode = "" then ' set defaults
				makeFiles = false ' disable static file creator by default
				dateAdded = date()
				activeRecord = 1
				dropShip = false
				itemStock = 1
				shipCost = 0
				sortOrder = 999
				itemWeight = 0
				itemWeightOzs = 0
				digitalMedium = 1
			end if
	end if ' itemID > 0
	
	pageInfoSaveHtml = "&nbsp;&nbsp;&nbsp;<img src='../images/system/icon_system_save.gif' width='18' height='18'>&nbsp;<a href='javascript:send();' class='linkMed'>Save Information</a>&nbsp;"
	if instr(lcase(Request.ServerVariables("HTTP_REFERER")), "pricing_schedule.asp") > 0 then
		pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='" & "pricing_schedule.asp?task=productList' class='linkMed'>Exit Without Saving</a>"
	else
		pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='" & frameName & ".asp?search=hold' class='linkMed'>Exit Without Saving</a>"
	end if

'	formatName = true
	onLoad = "document.editForm.itemName.focus();"
	if eCode <> "" then ' error - retrieve entered fields
		makeFiles = Request.Form("makeFiles")
		eCodeInfo = Request.Form("eCodeInfo")
		dateAdded = Request.Form("dateAdded")
		activeRecord = Request.Form("activeRecord")
		featuredItem = Request.Form("featuredItem")
		dropShip = Request.Form("dropShip")

		itemName = Request.Form("itemName")
		itemNum = Request.Form("itemNum")
		itemStock = Request.Form("itemStock")
		digitalMedium = Request.Form("digitalMedium")

'		depID = Request.Form("depID")
		catID = Request.Form("catID")
		supplierID = Request.Form("supplierID")
'		manID = Request.Form("manID")
		
		description = Request.Form("description")
		description2 = Request.Form("description2")
		
		itemRetailPrice = Request.Form("itemRetailPrice")
		itemPrice2 = Request.Form("itemPrice2")
		itemPrice3 = Request.Form("itemPrice3")
		itemPrice4 = Request.Form("itemPrice4")
		itemPrice5 = Request.Form("itemPrice5")
		itemPrice6 = Request.Form("itemPrice6")
		
		itemWholesaleCost = Request.Form("itemWholesaleCost")
		clearancePrice = Request.Form("clearancePrice")
		clearanceItem = Request.Form("clearanceItem")				
		
		shipCost = Request.Form("shipCost") ' ' flatFee' shipping system cost
		sortOrder = Request.Form("sortOrder") ' ' sortOrder' for display
		if isNull(sortOrder) or Not(isNumeric(sortOrder)) or sortOrder = "" then sortOrder = 999
		if isNumeric(sortOrder) then sortOrder = cInt(sortOrder)
		itemWeight = Request.Form("itemWeight") ' 'weight' shipping system : base rate + weight calculation cost
		itemWeightOzs = Request.Form("itemWeightOzs") ' 'weight' shipping system : base rate + weight calculation cost
	'	if not isNull(itemWeightOzs) then itemWeight = ""' hide grams if entry is in lbs.
		
'		manPartNum = Request.Form("manPartNum")
		
'		Validation error codes
		dim msgText(1) 
			msgText(1) = "That item number is already in use, please select a different one for this item."
	
		select case (right(eCode,1))
			case 1
				onLoad = "document.editForm.itemNum.focus()"

		end select
	end if

	if not isDate(dateAdded) then dateAdded = date()
	
	imageName1 = findImageName(server.MapPath("/" & application("cartImagesFolder") & "/image_" & itemID),"image_" & itemID) ' functions_extra
	imageName2 = findImageName(server.MapPath("/" & application("cartImagesFolder") & "/thumbnail_" & itemID),"thumbnail_" & itemID) ' functions_extra
'	Response.Write("<br>imageName1=" & imageName1)
'	Response.Write("<br>imageName2=" & imageName2)
	
	itemName = Replace(itemName,chr(34),chr(39)) ' replace " with '
	
'	if isNumeric(depID) then depID = cInt(depID)
	if isNumeric(catID) then catID = cInt(catID)
	if isNumeric(supplierID) then supplierID = cInt(supplierID)
'	if isNumeric(manID) then manID = cInt(manID)
	
	infoText1 = "<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;Item added on " & dateAdded
	if itemID > 0 then infoText2 = "<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;Number sold:&nbsp;" & qtySold
	if itemID > 0 then infoText3 = "<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='reports_products_item.asp?itemID=" & itemID & "' class='linkMed'>View the sales history</a>"
'	infoText4 = "<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href=""javascript:opener.window.location.href='reports_products_item.asp?itemID=" & itemID & "';opener.window.focus();"" class='linkMed'>View the sales history</a>"
	
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--
	function textCounter(field, countfield, maxlimit) {
		if (field.value.length > maxlimit) {
			field.value = field.value.substring(0, maxlimit);
			} else {
				countfield.value = maxlimit - field.value.length;
				}
		} // textCounter
		
	function send() {
		if (validate()) { document.editForm.submit(); }  // Submit form
	    return;
		}// send

	function validate() {
		form = document.editForm;	
		// itemNum
		var itemNum = (form.itemNum.value)
		if ( itemNum.length < 3 ) {
			alert("Please enter an item number for this item ( min 3 chars.)");
			form.itemNum.focus();
			form.itemNum.select();
			return (false);
			}

		// catID
		var catID = (form.catID)
		if ( catID.options[catID.selectedIndex].value == 0) {// validate drop down selection
			alert("Please choose a category this item will belong in from the drop down menu.");
			catID.focus();
			return (false);
			}
		
/*		// depID
		var depID = (form.depID)
		if ( depID.options[depID.selectedIndex].value == 0) {// validate drop down selection
			alert("Please choose a department this item will belong in from the drop down menu.");
			depID.focus();
			return (false);
			}
*/
		// itemName
		var itemName = (form.itemName.value)
		if ( itemName.length < 3 ) {
			alert("Please enter a name for this item ( min 3 chars.)");
			form.itemName.focus();
			form.itemName.select();
			return (false);
			}
<%
	if application("stockSystem") <> "noTrack" then
%>							
		// itemStock
		var itemStock = (form.itemStock.value)
		if ( itemStock >= 0 && itemStock <= 500 ) {
			//ok
			//alert("itemStock = " + itemStock)
			} else {
				alert("Please enter a stock number between 0 and 500.");
				form.itemStock.focus();
				form.itemStock.select();
				return (false);
				}	
		if ( itemStock == "" ) {
			form.itemStock.value = "0"
			}
<%
	end if
%>
			// itemRetailPrice
			var itemRetailPrice = (form.itemRetailPrice.value)
			if ( (itemRetailPrice >= .1 && itemRetailPrice <= 10000) || itemRetailPrice == -1 || itemRetailPrice == -2 ) {
				//ok
				} else {
					alert("Please enter a <%=getOrderType(1,"")%> price between $0.10 and $10,000.00.");
					form.itemRetailPrice.focus();
					form.itemRetailPrice.select();
					return (false);
					}
			
			// itemPrice2
			var itemPrice2 = (form.itemPrice2.value)
			if ( (itemPrice2 >= .1 && itemPrice2 <= 10000) || itemPrice2 == -1 || itemPrice2 == -2 ) {
				//ok
				} else {
					alert("Please enter a <%=getOrderType(2,"")%> price between $0.10 and $10,000.00.");
					form.itemPrice2.focus();
					form.itemPrice2.select();
					return (false);
					}
			
			// itemPrice3
			var itemPrice3 = (form.itemPrice3.value)
			if ( (itemPrice3 >= .1 && itemPrice3 <= 10000) || itemPrice3 == -1 || itemPrice3 == -2 ) {
				//ok
				} else {
					alert("Please enter a <%=getOrderType(3,"")%> price between $0.10 and $10,000.00.");
					form.itemPrice3.focus();
					form.itemPrice3.select();
					return (false);
					}
			
			// itemPrice4
			var itemPrice4 = (form.itemPrice4.value)
			if ( (itemPrice4 >= .1 && itemPrice4 <= 10000) || itemPrice4 == -1 || itemPrice4 == -2 ) {
				//ok
				} else {
					alert("Please enter a <%=getOrderType(4,"")%> price between $0.10 and $10,000.00.");
					form.itemPrice4.focus();
					form.itemPrice4.select();
					return (false);
					}
			
			// itemPrice5
			var itemPrice5 = (form.itemPrice5.value)
			if ( (itemPrice5 >= .1 && itemPrice5 <= 10000) || itemPrice5 == -1 || itemPrice5 == -2 ) {
				//ok
				} else {
					alert("Please enter a <%=getOrderType(5,"")%> price between $0.10 and $10,000.00.");
					form.itemPrice5.focus();
					form.itemPrice5.select();
					return (false);
					}
			
			// itemPrice6
			var itemPrice6 = (form.itemPrice6.value)
			if ( (itemPrice6 >= .1 && itemPrice6 <= 10000) || itemPrice6 == -1 || itemPrice6 == -2 ) {
				//ok
				} else {
					alert("Please enter a <%=getOrderType(6,"")%> price between $0.10 and $10,000.00.");
					form.itemPrice6.focus();
					form.itemPrice6.select();
					return (false);
					}
/*			
			// itemRetailPrice
			var itemRetailPrice = (form.itemRetailPrice.value)
			if ( itemRetailPrice >= .1 && itemRetailPrice <= 10000 ) {
				//ok
				} else {
					alert("Please enter a retail price between $0.10 and $10,000.00.");
					form.itemRetailPrice.focus();
					form.itemRetailPrice.select();
					return (false);
					}
			
			// itemWholesaleCost
			var itemWholesaleCost = (form.itemWholesaleCost.value)
			if ( itemWholesaleCost >= .1 && itemWholesaleCost <= 10000 ) {
				//ok
				} else {
					alert("Please enter a wholesale price between $0.10 and $10,000.00.");
					form.itemWholesaleCost.focus();
					form.itemWholesaleCost.select();
					return (false);
				}
*/						
<%
	if application("shippingSystem") = "flatFee" then
%>					
			// shipCost
			var shipCost = (form.shipCost.value)
			if ( shipCost >= 1 && shipCost <= 500 ) {
				//ok
				} else {
					if ( form.digitalMedium[1].checked ) {
						alert("Please enter a shipping cost between $1.00 and $500.00.");
						form.shipCost.focus();
						form.shipCost.select();
						return (false);
						} // if
					} // else
<%
	end if

	if application("shippingSystem") = "weight" then
%>					
			var itemWeight = (form.itemWeight.value)
			var itemWeightOzs = (form.itemWeightOzs.value)
/*			
			// itemWeight
			if ( itemWeightOzs == '' ) {
				if ( itemWeight > 0 && itemWeight <= 224000 ) { // 500 pounds ( 44800 grams per 100 lbs.)
					//ok
					} else {
						alert("Please enter a weight between 1 and 224000 grams (500 lbs.) for this item.  It will be used to calculate shipping costs.");
						form.itemWeight.focus();
						form.itemWeight.select();
						return (false);
						}
				}
				
			// itemWeightOzs
			if ( itemWeight == '' ) {
				if ( itemWeightOzs > 0 && itemWeightOzs <= 8000 ) {
					//ok
					} else {
						alert("Please enter a weight between 1 and 8000 ounces (500 lbs.) for this item.  It will be used to calculate shipping costs.");
						form.itemWeightOzs.focus();
						form.itemWeightOzs.select();
						return (false);
						}					
				}
*/	
			// itemWeight & itemWeightOzs
			if ( itemWeight.length >= 1 && itemWeightOzs >= 1 ) {
				alert("Please enter a weight in grams or ounces, not both.");
				form.itemWeight.focus();
				form.itemWeight.select();
				return (false);
				}
<%
	end if
%>
					
		// clearancePrice
		var clearancePrice = (form.clearancePrice.value)
		if ( form.clearanceItem.checked ) {
			if ( clearancePrice >= .1 && clearancePrice <= 10000 ) {
				//ok
				} else {
					alert("Please enter a sale price between $0.10 and $10,000.00.");
					form.clearancePrice.focus();
					form.clearancePrice.select();
					return (false);
					}
			}
	
		// description
		var description = (form.description.value)
		if ( description.length > 250 ) {
			alert("The description text you entered is " + description.length + " characters long.  Please limit it to 250 characters.");
			form.description.focus();
			form.description.select();
			return (false);
			}
			
		// description2
		var description2 = (form.description2.value)
		if ( description2.length > 250 ) {
			alert("The more details text you entered is " + description2.length + " characters long.  Please limit it to 250 characters.");
			form.description2.focus();
			form.description2.select();
			return (false);
			}
			
		return true;
		}// validate
		
	function poundsToOunces() {// weight entered in lbs.
		var form = document.editForm
		var itemWeightLbs2 = form.itemWeightLbs2.value;
		
		if ( itemWeightLbs2 == "" ) { // no weight
			alert("Please enter a weight in pounds to convert to ounces.");
			form.itemWeightLbs2.focus();
			form.itemWeightLbs2.select();
			return;
			}

			if ( itemWeightLbs2 >= 1 ) {//lbs filled in - calculate ounces
				var inOunces = (parseFloat(itemWeightLbs2) * 16);
				form.itemWeightOzs.value = inOunces;
				form.itemWeightLbs2.value = "";
				} else {
					alert("Please enter a weight greater than 1 pound.");
					form.itemWeightLbs2.focus();
					form.itemWeightLbs2.select();
					return;
						}// itemWeightLbs2 >= 1
	} // function poundsToOunces() 

	function gramsToOunces() {// weight entered in grams.
		var form = document.editForm
		var itemWeightGrams = form.itemWeightGrams.value;
		
		if ( itemWeightGrams == "" ) { // no weight
			alert("Please enter a weight in grams to convert to ounces.");
			form.itemWeightGrams.focus();
			form.itemWeightGrams.select();
			return;
			}

			if ( itemWeightGrams >= 28 ) {//grams filled in - calculate ounces
				var inOunces = Math.round(itemWeightGrams / 28);
		//		var inOunces = itemWeightGrams / 28;
				
				form.itemWeightOzs.value = inOunces;
				form.itemWeightGrams.value = "";
				} else {
					alert("Please enter a weight greater than 28 grams.");
					form.itemWeightGrams.focus();
					form.itemWeightGrams.select();
					return;
						}// itemWeightLbs2 >= 1
	} // function gramsToOunces() 
	
	function poundsToGrams() {// weight entered in lbs.
		var form = document.editForm
		var itemWeightLbs = form.itemWeightLbs.value;
		
		if ( itemWeightLbs == "" ) { // no weight
			alert("Please enter a weight in pounds to convert to grams.");
			form.itemWeightLbs.focus();
			form.itemWeightLbs.select();
			return;
			}

			if ( itemWeightLbs >= 1 ) {//lbs filled in - calculate grams
				var inGrams = (parseFloat(itemWeightLbs) * 448);
				form.itemWeight.value = inGrams;
				form.itemWeightLbs.value = "";
				} else {
					alert("Please enter a weight greater than 1 pound.");
					form.itemWeightLbs.focus();
					form.itemWeightLbs.select();
					return;
						}// itemWeightLbs >= 1
	} // function poundsToGrams() 

	function ouncesToGrams() {// weight entered in ounces
		var form = document.editForm
		var itemWeightOz = form.itemWeightOz.value
		if ( itemWeightOz == "") { // no weight
			alert("Please enter a weight in ounces to convert to grams.");
			form.itemWeightOz.focus();
			form.itemWeightOz.select();
			return;
			}

			if ( itemWeightOz >= 1 ) {//ounces filled in - calculate grams
				var inGrams = (parseFloat(itemWeightOz) * 28);
				form.itemWeight.value = inGrams;
				form.itemWeightOz.value = "";
				} else {
					alert("Please enter a weight greater than 1 gram.");
					form.itemWeightOz.focus();
					form.itemWeightOz.select();
					return;
						}// itemWeightOz >= 1
	} // function ouncesToGrams() 


//	image_upload.asp system code
	function deleteImage( ID ) {
		if ( confirm("This will remove this image from the database and web server.  Do you wish to proceed?") ) {
			location.href = '<%=frameName%>_edit.asp?task=deleteImage&ID=' + ID ;
			}
		}
		
//	image_upload.asp system code
	function deleteThumbnail( ID ) {
		if ( confirm("This will remove this thumbnail image from the database and web server.  Do you wish to proceed?") ) {
			location.href = '<%=frameName%>_edit.asp?task=deleteThumbnail&ID=' + ID ;
			}
		}
		
	function deleteRecord() {
		if (confirm("You are about to delete this <%=pageSingle%> and the action is permanent. Do you wish to proceed?")) {
			document.deleteForm.submit();
			}
		}// deleteRecord()
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
</style>

</head>

<body onLoad="document.editForm.charCount1.value=250-document.editForm.description.value.length;document.editForm.charCount2.value=250-document.editForm.description2.value.length;<%=onLoad%>" background="../images/background.gif" bgproperties="fixed" leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align="center"><center>
<table class="tableStyle2a" border="0" cellspacing="0" cellpadding="0" width="<%=tableWidth%>">
  <tr class="heading1">
    <td width="160"><img src="../images/spacer.gif" width="160" height="1"></td>
    <td width="<%=tableWidth-160-195%>"><img src="../images/spacer.gif" width="<%=tableWidth-160-195%>" height="1"></td>
	<td width="195"><img src="../images/spacer.gif" width="195" height="1"></td>
  </tr>
  <tr class="heading1">
    <td class="tableStyle2aDiv" colspan="<%=colSpan-1%>" height="26"><br /><%=pageTitle%></td>
    <td class="tableStyle2aDiv" align="right"><%=pageInfoSaveHtml%></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="<%=tableWidth%>" height="2"><br><%=pageInfo%><br><%=pageInfoDeleteHtml%><%=pageInfoExitHtml%><br><%=viewStoreHtml%><br>&nbsp;</td>
  </tr>
  
<form method="post" action="<%=frameName%>_update.asp?itemID=<%=itemID%>" id="editForm" name="editForm">
<%
	call displayValidationMsg(eCode,true) ' false = multiMessage: ../ssi/functions_extras.asp
%>

<%	if itemID > 0 then	%>
	  <tr class="formField">
		<td height="22" colspan="<%=colSpan%>">&nbsp;This product is item ID#&nbsp;<%=itemID%> and was added to the database on <%=dateAdded%></td>
	  </tr>
<%	end if	%>
    <tr class="formField">
      <td height="22">&nbsp;Item name:&nbsp;<font class="formFieldReq">*</font></td>
      <td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormatLong" name="itemName" size="50" maxlength="100" value="<%=itemName%>"></td>
    </tr>
    <tr class="formField">
      <td height="22">&nbsp;Item number:&nbsp;<font class="formFieldReq">*</font></td>
      <td colspan="<%=colSpan-1%>"><%
		if itemID = 0 then%>
			<input type="text" name="itemNum" class="editFormTextFormat" size="16" maxlength="50" value="<%=itemNum%>">
			<%else%>
				<%=itemNum%>&nbsp;&nbsp;&nbsp;&nbsp;<img src="../images/nav_dot.gif" width="5" height="9">&nbsp;<a href="<%=frameName%>_item_num_change.asp?itemID=<%=itemID%>&amp;itemNum=<%=server.URLEncode(itemNum)%>" class="linkSmall">Change item number</a>
				<input type="hidden" name="itemNum" value="<%=itemNum%>"></font>
		<%end if%>&nbsp;&nbsp;<font class="formFieldReq">* Required fields</font></td>
    </tr>
    <tr class="formField">
      <td height="22">&nbsp;Item medium:&nbsp;</td>
      <td colspan="<%=colSpan-1%>"><input type="radio" name="digitalMedium" value="1" <%if digitalMedium then Response.Write(" checked")%>>Digital product
      <br><input type="radio" name="digitalMedium" value="0" <%if digitalMedium = 0 then Response.Write(" checked")%>>Physical product</td>
    </tr>
    <tr class="formField">
      <td height="22">&nbsp;Category:&nbsp;<font class="formFieldReq">*</font></td>
      <td colspan="<%=colSpan-1%>">
        <select class="editFormSelectFieldFormat" name="catID" size="1">
		<option value="0">- Select a category</option>
<%
		SQL = "SELECT category.catID, category.categoryName FROM products.category ORDER BY categoryName"
		rsDB.Open SQL, productsConn, 0,1
		while not rsDB.EOF
			Response.Write("<option value='" & rsDB("catID") & "'" )
			If catID = rsDB("catID") then Response.Write(" selected") end if
			Response.Write(">" & rsDB("categoryName") & "</option>" & chr(10))
			rsDB.MoveNext
		wend
		rsDB.Close
	
%>	  </select>&nbsp;<img src="../images/nav_dot.gif" width="5" height="9">&nbsp;<a href="javascript:openPopupWindow('popup_table_display.asp?tableName=category',500,300);" class="linkSmall">Modify the category list</a>
	  </td>	  
    </tr>
    <tr class="formField">
      <td height="22">&nbsp;Supplier:&nbsp;</td>
      <td colspan="<%=colSpan-1%>">
		<select class="editFormSelectFieldFormat" name="supplierID" size="1">
		<option value="0">- Select a supplier</option>
<%
		SQL = "SELECT suppliers.supplierName, suppliers.supplierID FROM products.suppliers ORDER BY supplierName"
		rsDB.Open SQL, productsConn, 1, 3
		while not rsDB.EOF
			Response.Write("<option value='" & rsDB("supplierID") & "'" )
			If supplierID = rsDB("supplierID") then Response.Write(" selected") end if
			Response.Write(">" & rsDB("supplierName") & "</option>" & chr(10))
			rsDB.MoveNext
		wend
		rsDB.Close
		set rsDB = Nothing

%>		</select>&nbsp;<img src="../images/nav_dot.gif" width="5" height="9">&nbsp;<a href="javascript:openPopupWindow('popup_table_display.asp?tableName=suppliers',500,300);" class="linkSmall">Modify the supplier list</a>
	  </td>
    </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth+4%>" border="0" cellpadding="0" cellspacing="0">
    <tr class="tableHeading2">
      <td height="22">Create pages for store&nbsp;</td>
      <td><input type="checkbox" name="makeFiles" value="1" <%if makeFiles then Response.Write(" checked")%>>&nbsp;Yes, update all store pages for this item when saved.</td>
      <td align="right">&nbsp;<a name="fileHelpItem" href="#fileHelp"><img src="../images/system/icon_help.gif" border="0"></a></td>
    </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth%>" border="0" cellpadding="0" cellspacing="0">
  <tr class="heading2">
    <td width="160"><img src="../images/spacer.gif" width="160" height="1"></td>
    <td width="<%=tableWidth-160-195%>"><img src="../images/spacer.gif" width="<%=tableWidth-160-195%>" height="1"></td>
	<td width="195"><img src="../images/spacer.gif" width="195" height="1"></td>
  </tr>
  <tr class="heading2" valign="top">
	<td colspan="<%=colSpan-1%>" height="22">Item status and pricing</td>
	<td align="right" style="line-height:1px;"><i><font size="-2"><img src="../images/nav_dot.gif" width="10" height="16">(Enter -1 for N/A)<img src="../images/spacer.gif" width="18" height="1" border="0"><br /><img src="../images/nav_dot.gif" width="10" height="16">(Enter -2 for Incl w/Instr)</font></i><img src="../images/spacer.gif" width="18" height="1" border="0"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
    <tr class="formField">
      <td height="22">&nbsp;Active item:&nbsp;</td>
      <td colspan="<%=colSpan-1%>"><input type="checkbox" name="activeRecord" value="1" <%if (activeRecord = 1) then Response.Write(" checked")%>>Yes, display this <%=pageSingle%> to customers</td>
    </tr>
<%
	if application("stockSystem") <> "noTrack" then ' 0 = stock not tracked
%> 
		<tr class="formField">
		  <td height="22">&nbsp;Items in stock:&nbsp;<font class="formFieldReq">*</font></td>
		  <td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormatShort" name="itemStock" size="4" value="<%=itemStock%>"></td>
		</tr>
<%
		else
			Response.Write("<input type='hidden' name='itemStock' value='1'>" & chr(10))
	end if
%>
    <tr class="formField"><!--full Retail - for profit price ( consultant) -->
      <td height="22">&nbsp;<%=left(getOrderType(1,""),10)%> price:&nbsp;$&nbsp;<font class="formFieldReq">*</font></td>
      <td colspan="<%=colSpan-2%>"><input type="text" class="editFormTextFormatShort" name="itemRetailPrice" size="10" value="<%=itemRetailPrice%>"></td>
      <td colspan="<%=colSpan-2%>"><%=infoText1%></td>
    </tr>
    <tr class="formField"><!-- non profit price -->
      <td height="22">&nbsp;<%=getOrderType(2,"")%> price:&nbsp;$&nbsp;<font class="formFieldReq">*</font></td>
      <td colspan="<%=colSpan-2%>"><input type="text" class="editFormTextFormatShort" name="itemPrice2" size="10" value="<%=itemPrice2%>"></td>
      <td colspan="<%=colSpan-2%>"><%=infoText2%></td>
    </tr>
    <tr class="formField"><!-- Government price -->
      <td height="22">&nbsp;<%=getOrderType(3,"")%> price:&nbsp;$&nbsp;<font class="formFieldReq">*</font></td>
      <td colspan="<%=colSpan-2%>"><input type="text" class="editFormTextFormatShort" name="itemPrice3" size="10" value="<%=itemPrice3%>"></td>
      <td colspan="<%=colSpan-2%>"><%=infoText3%></td>
    </tr>
    <tr class="formField"><!-- CGU Student -->
      <td height="22">&nbsp;CGU Student<%'=getOrderType(4,"")
	  %> price:&nbsp;$&nbsp;<font class="formFieldReq">*</font></td>
      <td colspan="<%=colSpan-2%>"><input type="text" class="editFormTextFormatShort" name="itemPrice4" size="10" value="<%=itemPrice4%>"></td>
      <td colspan="<%=colSpan-2%>"><%=infoText4%></td>
    </tr>
    <tr class="formField"><!-- Researcher (non consultant) price -->
      <td height="22">&nbsp;Researcher<%'=left(getOrderType(5,""),12)
	  %> price:&nbsp;$&nbsp;<font class="formFieldReq">*</font></td>
      <td colspan="<%=colSpan-2%>"><input type="text" class="editFormTextFormatShort" name="itemPrice5" size="10" value="<%=itemPrice5%>"></td>
      <td colspan="<%=colSpan-2%>"></td>
    </tr>
    <tr class="formField"><!-- non-CGU Student -->
      <td height="22">&nbsp;Non-CGU Students<%'=getOrderType(6,"")
	  %>:&nbsp;$&nbsp;<font class="formFieldReq">*</font></td>
      <td colspan="<%=colSpan-2%>"><input type="text" class="editFormTextFormatShort" name="itemPrice6" size="10" value="<%=itemPrice6%>"></td>
      <td colspan="<%=colSpan-2%>"></td>
    </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
    <tr class="formField">
      <td height="22">&nbsp;Wholesale price:&nbsp;$&nbsp;<font class="formFieldReq"></font></td>
      <td colspan="<%=colSpan-2%>"><input type="text" class="editFormTextFormatShort" name="itemWholesaleCost" size="10" value="<%=itemWholesaleCost%>"></td>
      <td colspan="<%=colSpan-2%>"></td>
    </tr>
	<tr class="formField">
	  <td height="22">&nbsp;Sale price:&nbsp;$</td>
	  <td colspan="<%=colSpan-2%>"><input type="text" class="editFormTextFormatShort" name="clearancePrice" size="10" value="<%=clearancePrice%>"></td>
      <td colspan="<%=colSpan-2%>"></td>
	</tr>
    <tr class="formField">
      <td height="22">&nbsp;Item on sale:&nbsp;</td>
      <td colspan="<%=colSpan-1%>"><input type="checkbox" name="clearanceItem" value="1" <%if clearanceItem then Response.Write(" checked")%>>Yes, display the sale price for this item</td>
    </tr>
    <tr class="formField">
      <td height="22">&nbsp;Featured item:&nbsp;</td>
      <td colspan="<%=colSpan-1%>"><input type="checkbox" name="featuredItem" value="1" <%if featuredItem then Response.Write(" checked")%>>Yes, display this item on the featured items page</td>
    </tr>
    <tr class="formField">
      <td height="22">&nbsp;Drop Ship item:&nbsp;</td>
      <td colspan="<%=colSpan-1%>"><input type="checkbox" name="dropShip" value="1" <%if dropShip then Response.Write(" checked")%>>Yes, this item typically drop shipped to customer</td>
    </tr>
<%
'	the hidden form fields are here to preserve any
'	old data if the shipping system has been changed

	if application("shippingSystem") = "flatFee" then
%>
		<tr class="formField">
		  <td height="22">&nbsp;Shipping cost:&nbsp;$&nbsp;<font class="formFieldReq">*</font></td>
		  <td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormatShort" name="shipCost" size="10" value="<%=shipCost%>"></td>
		</tr>
		<tr class="formField">
		  <td height="22">&nbsp;Sort Order:&nbsp;<font class="formFieldReq">*</font></td>
		  <td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormatShort" name="sortOrder" size="10" value="<%=sortOrder%>"></td>
		</tr>
		<input type="hidden" name="itemWeight" value="<%=itemWeight%>">
		<input type="hidden" name="itemWeightOzs" value="<%=itemWeightOzs%>">
<%
	end if
%>

  <tr class="formField">
	  <td colspan="<%=colSpan%>" align="center">&nbsp;<br><input type="button" class="submit" onClick="javascript:send();" value="Save Information" id="button1" name="button1"><br>&nbsp;</td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth%>" border="0" cellpadding="0" cellspacing="0">
  <tr class="heading2">
    <td width="160"><img src="../images/spacer.gif" width="160" height="1"></td>
    <td width="<%=tableWidth-160-195%>"><img src="../images/spacer.gif" width="<%=tableWidth-160-195%>" height="1"></td>
	<td width="195"><img src="../images/spacer.gif" width="195" height="1"></td>
  </tr>
  <tr class="heading2">
	<td colspan="<%=colSpan-1%>" height="22">&nbsp;Item details</a></td>
	<td align="right"><img src="../images/spacer.gif" width="18" height="18" border="0"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr><!--    <tr class="formField">      <td height="22">&nbsp;Manufacturer part #:&nbsp;</td>      <td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormat" name="manPartNum" size="16" maxlength="50" value="<%=manPartNum%>"></td>    </tr>-->
<%
	if application("shippingSystem") = "weight" then
%>
		<tr class="formField">
		  <td height="22">&nbsp;Item weight (grams):&nbsp;<font class="formFieldReq">*</font></td>
		  <td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormatSmall" name="itemWeight" size="10" value="<%=itemWeight%>">&nbsp;
		  <img src="../images/spacer.gif" width="40" height="10">Convert:&nbsp;<img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="javascript:poundsToGrams();" class="linkMed">Lbs.:</a>&nbsp;<input type="text" class="editFormTextFormatSmall" size="5" name="itemWeightLbs">&nbsp;
		  &nbsp;&nbsp;<img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="javascript:ouncesToGrams();" class="linkMed">Ounces:&nbsp;</a><input type="text" class="editFormTextFormatSmall" size="5" name="itemWeightOz"></td>
		</tr>
		<tr class="formField">
		  <td height="22">&nbsp;Item weight (ounces):&nbsp;<font class="formFieldReq">*</font></td>
		  <td colspan="<%=colSpan-1%>"><input type="text" class="editFormTextFormatSmall" name="itemWeightOzs" size="10" value="<%=itemWeightOzs%>">&nbsp;
		  <img src="../images/spacer.gif" width="40" height="10">Convert:&nbsp;<img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="javascript:poundsToOunces();" class="linkMed">Lbs.:</a>&nbsp;<input type="text" size="5" class="editFormTextFormatSmall" name="itemWeightLbs2">&nbsp;
		  &nbsp;&nbsp;<img src="../images/nav_dot.gif" width="10" height="18">&nbsp;&nbsp;&nbsp;<a href="javascript:gramsToOunces();" class="linkMed">Grams:&nbsp;</a><input type="text" class="editFormTextFormatSmall" size="5" name="itemWeightGrams"></td>
		</tr>
		
		<input type="hidden" name="shipCost" value="<%=shipCost%>">
<%
	end if

	if application("shippingSystem") = "perItem" then
		Response.Write("<input type='hidden' name='shipCost' value=""" & shipCost & """>")
		Response.Write("<input type='hidden' name='itemWeight' value=""" & itemWeight & """>")
		Response.Write("<input type='hidden' name='itemWeightOzs' value=""" & itemWeightOzs & """>")
	end if
%>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
  <tr class="formField">
	<td colspan="<%=colSpan%>" align="center">Description:&nbsp;<font class="fontSmall">(250 characters max.)</font></td>
  </tr>
  <tr class="formField">
	<td colspan="<%=colSpan%>" align="center">
	<textarea class="editFormTextAreaFormat" id rows="5" cols="54" wrap="virtual" maxlength="250" onKeyUp="textCounter(this.form.description,this.form.charCount1,250)" onKeyDown="textCounter(this.form.description,this.form.charCount1,250)" name="description"><%=description%></textarea>
	<br>Characters left: &nbsp;<input type="text" style="{ background-color: #ffffff; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 40px; border: #000000; border-style: none; border-width: 1px;}" size="4" maxlength="4" readonly name="charCount1" value="250"></td>
  </tr>
  <tr class="formField">
	<td colspan="<%=colSpan%>" align="center"><small>&nbsp;</small><br>More details:&nbsp;<font class="fontSmall">(Appears on the item review page only. 250 characters max.)</font></td>
  </tr>
  <tr class="formField">
	<td colspan="<%=colSpan%>" align="center">
	<textarea class="editFormTextAreaFormat" id rows="5" cols="54" wrap="virtual" maxlength="250" onKeyUp="textCounter(this.form.description2,this.form.charCount2,250)" onKeyDown="textCounter(this.form.description2,this.form.charCount2,250)" name="description2"><%=description2%></textarea>
	<br>Characters left: &nbsp;<input type="text" style="{ background-color: #ffffff; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 40px; border: #000000; border-style: none; border-width: 1px;}" size="4" maxlength="4" readonly name="charCount2" value="250"></td>
  </tr>
  <tr class="formField">
	<td colspan="<%=colSpan%>" align="center">&nbsp;<br><input type="button" class="submit" onClick="javascript:send();" value="Save Information" id="button1" name="button1"><br>&nbsp;</td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth%>" border="0" cellpadding="0" cellspacing="0">
  <tr class="heading2">
    <td width="160"><img src="../images/spacer.gif" width="160" height="1"></td>
    <td width="<%=tableWidth-160-195%>"><img src="../images/spacer.gif" width="<%=tableWidth-160-195%>" height="1"></td>
	<td width="195"><img src="../images/spacer.gif" width="195" height="1"></td>
  </tr>
    
  <tr class="heading2">
	<td colspan="<%=colSpan-1%>" height="22">Images</a></td>
	<td align="right"><img src="../images/spacer.gif" width="18" height="18" border="0"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
  </tr>
    <!-- main image -->
<%
	if itemID <> 0 and imageName1 <> "" then ' image exists
		imageHtml = "<img src='../" & application("cartImagesFolder") & "/" & imageName1 & "'>"
		
		Response.Write("<tr class='formField'><td align='right'>Current image:&nbsp;</td>" & chr(10))
		Response.Write("<td colspan='" & colspan-1 & "'>" & imageHtml & "</td></tr>" & chr(10))
		else
			Response.Write("<tr class='formField'><td align='center' colspan='" & colspan & "'>Add an image for this item by clicking 'Add A New Image'.<br>&nbsp;</td></tr>" & chr(10))
	end if
%>
	<tr>
	  <td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
	</tr>
	<tr>
	  <td colspan="<%=colSpan%>" align="center"><input type="button" class="submit" name="newImage1" value="Add A New Image" onClick="javaScript:openPopupWindow('image_browse.asp?iName=<%="image_" & itemID%>',400,640);"><%
	  if itemID > 0 then Response.Write("&nbsp;&nbsp;&nbsp;&nbsp;<input type='button' class='submit' name='db1' value='Delete This Image' onClick='deleteImage(" & itemID & ");'>")%>
	  </td>
	</tr>
	<tr>
	  <td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
	</tr>
	
	<!-- end main image -->
    
  	<tr>
	  <td colspan="<%=colSpan%>"><img src="../images/spacer_h1.gif" width="<%=tableWidth%>" height="2"></td>
	</tr>
	<tr>
	  <td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
	</tr>
    
    <!-- thumbnail image -->
<%
	if itemID <> 0 and imageName2 <> "" then ' image exists
		imageHtml = "<img src='../" & application("cartImagesFolder") & "/" & imageName2 & "'>"
		
		Response.Write("<tr class='formField'><td align='right'>Current thumbnail:&nbsp;</td>" & chr(10))
		Response.Write("<td colspan='" & colspan-1 & "'>" & imageHtml & "</td></tr>" & chr(10))
		else
			Response.Write("<tr class='formField'><td align='center' colspan='" & colspan & "'>Add a thumbnail image for this item by clicking 'Add A New Thumbnail'.<br>&nbsp;</td></tr>" & chr(10))
	end if
	
%>
	<tr>
	  <td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
	</tr>
	<tr class="formField">
	  <td colspan="<%=colSpan%>" align="center"><input type="button" class="submit" name="newImage2" value="Add A New Thumbnail" onClick="javaScript:openPopupWindow('image_browse.asp?iName=<%="thumbnail_" & itemID%>',400,640);"><%
	  if itemID > 0 then Response.Write("&nbsp;&nbsp;&nbsp;&nbsp;<input type='button' class='submit' name='db2' value='Delete This Thumbnail' onClick='deleteThumbnail(" & itemID & ");'>")%>
	  </td>
	</tr>
	<tr>
	  <td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="10"></td>
	</tr>
	 	
	<!-- end thumbnail image -->

</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth%>" border="0" cellpadding="0" cellspacing="0">
  <tr class="heading1">
	<td colspan="2" width="<%=tableWidth%>"><img src="../images/spacer.gif" width="<%=tableWidth%>" height="1"></td>
  </tr>
  <tr class="heading1">
    <td height="26"><font class="fontHeading"><%=pageInfoExitHtml%></font></td>
    <td align="right"><%=pageInfoSaveHtml%></td>
  </tr>
</table>
</center></div>
  
<div align="center"><center>
<table class="fontSmall" width="<%=tableWidth+4%>" border="0" cellpadding="0" cellspacing="0">
    <tr>
      <td><a name="fileHelp" href="#fileHelpItem"><img src="../images/system/icon_help.gif" border="0" align="left" WIDTH="20" HEIGHT="20"></a>Each individual item will have several web pages displaying it to customers including the detailed description and the summary description that appears on category, department, and manufacturer lists. The web pages can be created when the item is saved or the whole set of web pages needed for all items can be created in one shot by clicking the 'Create store pages' link in the 'Products' navigation heading sub menu.<br>
      &nbsp;<br>It takes time to create all the pages an individual item will be included on so if only one or two items are being edited create the pages, otherwise it will be quicker to make all the product changes then <a href="tools_static.asp?task=auto" class="linkSmall">'Create store pages'</a> to make a complete set for all items.<br>
      &nbsp;<br><a href="#fileHelpItem" class="linkSmall">Go back to the form</a></td>
    </tr>
</table>
</center></div>
<%if instr(lcase(Request.ServerVariables("HTTP_REFERER")), "pricing_schedule.asp") > 0 then%>
	<input type="hidden" name="pricingSchedule" value="pricing_schedulex">
<%end if%>
</form>

<form method="post" action="<%=frameName%>_update.asp?task=remove" id="deleteForm" name="deleteForm">
	<input type="hidden" name="box1" value="<%=itemID%>">
<%if instr(lcase(Request.ServerVariables("HTTP_REFERER")), "pricing_schedule.asp") > 0 then%>
	<input type="hidden" name="pricingSchedule" value="pricing_schedulex">
<%end if%>
</form>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>

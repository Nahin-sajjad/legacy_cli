<%
'   ver 5.0 2/26/2006  (updated for SQL Server schema + null-safety)
'   All code property of Relief in the World
'   Not to be reused without written permission from www.reliefintheworld.com

Response.Buffer = true
If Not Session("passAccess") Then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->
<!--#include virtual='/ssi/functions_record_display.asp'-->
<!--#include virtual='/ssi/functions_extras.asp'-->
<!--#include virtual='/ssi/functions_formatting.asp'-->
<!--#include virtual='/ssi/functions_products.asp'-->

<%
' ---------- Null-safe helpers (added) ----------
Function SafeStr(v)
    If IsNull(v) Then
        SafeStr = ""
    Else
        SafeStr = CStr(v)
    End If
End Function

Function SafeLeft(v, n)
    If IsNull(v) Then
        SafeLeft = ""
    Else
        SafeLeft = Left(CStr(v), n)
    End If
End Function

Function SafeLen(v)
    If IsNull(v) Then
        SafeLen = 0
    Else
        SafeLen = Len(CStr(v))
    End If
End Function
' -----------------------------------------------

task = Request.QueryString("task")

' +++++ Standard width and height of product images
' Update in admin/image_browse.asp, admin/image_upload.asp and admin/tools.asp pages
imageX = 200 ' max width allowed
imageY = 240 ' max height allowed
thumbX = 120 ' max thumbnail image width allowed
thumbY = 140 ' max thumbnail image height allowed

Server.ScriptTimeout = 1200 ' 10 minutes

' +++++ Define page vars
frameName = "tools"
tableWidth = 600
colSpan = 2

pageTitle = "Tools"
If task <> "" Then pageTitle = "<a href='tools.asp' class='linkHeading'>Tools:</a>&nbsp;"

Set rsDB = Server.CreateObject("ADODB.Recordset")

Sub removeImage(imagePath)
    If fs.FileExists(imagePath) Then
        fs.DeleteFile (imagePath)
        iCount = iCount + 1
    End If
End Sub

pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
%>
<html>
<head>
<title><%=Application("baseTitle")%><%=pageTitle%></title>

<script language="javascript">
function verifyReset(){
  if(confirm("You are about to reset the session variables used by this website to their default values.  This will cause you to be logged out of the admin area. Do you wish to proceed?")){
    location.href='../ssi/reset_sessions.asp?redirecturl=../index.asp';
  }
}
function verify60dayOldAccountDelete(){
  if(confirm('This will delete these customer accounts from the database and this action is permanent.  Do you want to proceed?')){
    window.location.href = 'tools.asp?task=delete60dayOldAccounts';
  }
}
function verifyUnpaidOrdersDelete(){
  if(confirm('This will delete these orders from the database and this action is permanent.  Do you want to proceed?')){
    window.location.href = 'tools.asp?task=deleteUnpaidOrders';
  }
}
function verifyZeroStockProductsDelete(){
  if(confirm('This will delete these products from the database and this action is permanent.  Do you want to proceed?')){
    window.location.href = 'tools.asp?task=deleteZeroStockProducts';
  }
}
function verifyInactiveAccountDelete(){
  if(confirm('Accounts deleted through the Admin > Customer management system have been set as in-active and not completely removed from the system. This utility will permanently remove all customer information from the database for all customers marked as in-active and this action is permanent.  Do you want to proceed?')){
    window.location.href = 'tools.asp?task=deleteInactiveAccounts';
  }
}
function verifyCancelledOrdersDelete(){
  if(confirm('This will delete all orders that have been marked as cancelled from the database and this action is permanent.  Do you want to proceed?')){
    window.location.href = 'tools.asp?task=deleteCancelledOrders';
  }
}
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">
</head>

<body bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<%
If task = "productList" Then ' List all products and prices
    tableWidth = 800
    colSpan = 6
%>
<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth%>" cellpadding="0" cellspacing="0">
  <tr class="heading1">
    <td width="<%=tableWidth-20%>"><img src='../images/spacer.gif' width="<%=tableWidth-20%>" height="1"></td>
    <td width="20"><img src='../images/spacer.gif' width="20" height="1"></td>
  </tr>
  <tr class="heading1">
    <td align="left" height='26'><%=pageTitle%>&nbsp;Product and price list</td>
    <td align="right" valign="bottom"><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align='center'><center>
<table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
<tr>
  <td colspan="<%=colSpan%>"><font class="fontHeading"><%=Application("companyName")%> product list:</font>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<font class="fontSmall">(Print in landscape orientation)</font><br><img src="../images/spacer_h1.gif" width="<%=tableWidth%>" height="2"><br>&nbsp;</td>
</tr>
<tr>
  <td width="40"><img src='../images/spacer.gif' width="40" height="1"></td><!-- orderID -->
  <td width="122"><img src='../images/spacer.gif' width="122" height="1"></td><!-- itemNum -->
  <td><img src='../images/spacer.gif' width="10" height="1"></td><!-- itemName -->
  <td width="66"><img src='../images/spacer.gif' width="66" height="1"></td><!-- Price  -->
  <td width="30"><img src='../images/spacer.gif' width="30" height="1"></td><!-- Stock -->
  <td width="90"><img src='../images/spacer.gif' width="90" height="1"></td><!-- Category -->
</tr>
<tr class="tableHeading">
  <td align="left" valign="bottom">ID#</td>
  <td align="left" valign="bottom">Item #</td>
  <td align="left" valign="bottom">Item name</td>
  <td align="right" valign="bottom">Price&nbsp;&nbsp;&nbsp;</td>
  <td align="center" valign="bottom">Stock</td>
  <td align="center" valign="bottom">Category</td>
</tr>
<tr>
  <td colspan="<%=colSpan%>"><img src="../images/spacer_h1.gif" width="<%=tableWidth%>" height="2"></td>
</tr>
<%
    ' SQL Server: use schema prefixes
    SQL = ""
    SQL = SQL & "SELECT i.itemID, i.itemNum, i.itemName, i.itemWholesaleCost, i.itemRetailPrice, "
    SQL = SQL & "       i.itemStock, c.categoryName, i.manID, m.manName, i.supplierID, s.supplierName "
    SQL = SQL & "FROM (((products.items i "
    SQL = SQL & "LEFT JOIN products.category c ON c.catID = i.catID) "
    SQL = SQL & "LEFT JOIN products.manufacturers m ON i.manID = m.manID) "
    SQL = SQL & "LEFT JOIN products.suppliers s ON i.supplierID = s.supplierID) "
    SQL = SQL & "ORDER BY m.manName, i.itemNum"

    rsDB.CursorLocation = 3
    rsDB.Open SQL, productsConn, 1, 1
    rCount = rsDB.RecordCount
    bg = "tableFont"
    oldManName = ""

    Do While Not rsDB.EOF
        itemID = rsDB("itemID")
        IDlink = "<a href='products_edit.asp?itemID=" & itemID & "' class='tableLink'>" & itemID & "</a>"

        categoryName = rsDB("categoryName")
        categoryName = SafeLeft(categoryName, 12)

        itemNum = rsDB("itemNum")
        itemNumLink = "<a href='products_edit.asp?itemID=" & itemID & "' class='tableLink'>" & SafeStr(itemNum) & "</a>"

        itemName = rsDB("itemName")
        itemNameLink = "<a href='products_edit.asp?itemID=" & itemID & "' class='tableLink'>" & SafeStr(itemName) & "</a>"

        rCost = currencyTest(rsDB("itemRetailPrice"))
        itemStock = rsDB("itemStock")

        manID = rsDB("manID")
        manName = rsDB("manName")
        If Not IsNull(manName) Then
            manNameLink = "<a href='manufacturers_edit.asp?ID=" & manID & "' class='tableHeadingLink'>" & SafeStr(manName) & "</a>"
        Else
            manName = "Manufacturer unknown"
            manNameLink = "Manufacturer unknown"
        End If
        manNameLink = "" ' ASI specific (keep as-is)

        supplierID = rsDB("supplierID")
        supplierName = rsDB("supplierName")
        If Not IsNull(supplierName) Then
            supplierNameLink = "<a href='suppliers_edit.asp?ID=" & supplierID & "' class='tableLink'>" & SafeLeft(supplierName, 9) & "</a>"
        Else
            supplierNameLink = "n/a"
        End If

        If bg = "tableFont" Then
            bg = "tableFont2"
        Else
            bg = "tableFont"
        End If

        If SafeStr(manName) <> oldManName Then
            Response.Write("<tr><td colspan='" & colSpan & "' class='fontSmall'>&nbsp;<br><font class='tableHeading'><b>" & manNameLink & "</b></font><br><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'></td></tr>" & vbCrLf)
            oldManName = SafeStr(manName)
            bg = "tableFont"
        End If
%>
<tr class="<%=bg%>">
    <td align="right" height="18"><%=IDlink%>&nbsp;</td>
    <td><%=itemNumLink%></td>
    <td><%=itemNameLink%></td>
    <td align="right"><%=rCost%>&nbsp;</td>
    <td align="right"><%=itemStock%></td>
    <td>&nbsp;<%=categoryName%></td>
</tr>
<%
        rsDB.MoveNext
    Loop
    rsDB.Close
    Set rsDB = Nothing
%>
<tr>
  <td colspan="<%=colSpan%>" class="fontMed"><img src="../images/spacer_h1.gif" width="<%=tableWidth%>" height="2"><br>There are <%=rCount%> products in the database.<br>&nbsp;<br></td>
</tr>
</table></center></div>
<%
End If ' task=productList
%>

<%
If task = "findOrders" Then ' display unpaid orders 60 days or older
    toolTopic = "Unpaid orders 60 days or older"
    noOrderCount = 0
    SQL = "SELECT o.ID, o.orderID, o.dateAdded, a.firstName, a.lastName " & _
          "FROM records.orders o LEFT JOIN records.account a ON o.ID = a.ID " & _
          "WHERE o.datePaid IS NULL AND o.dateAdded < '" & formatDate(DateSerial(Year(Date), Month(Date()) - 2, Day(Date()))) & "' " & _
          "ORDER BY o.dateAdded DESC"
    rsDB.Open SQL, recordsConn, 0, 1
    If Not rsDB.BOF And Not rsDB.EOF Then
        msgText = "These orders are older than " & DateSerial(Year(Date), Month(Date()) - 2, Day(Date())) & " (60 days) and have not been paid for:<br>&nbsp;"
        Do While Not rsDB.EOF
            fullName = SafeStr(rsDB("firstName")) & " " & SafeStr(rsDB("lastName"))
            If Trim(fullName) = "" Then
                fullNameLink = "Unknown"
            Else
                fullNameLink = "<a href='accounts_edit.asp?ID=" & rsDB("ID") & "' class='linkMed'>" & fullName & "</a>"
            End If
            msgText = msgText & "<br><a href='orders_edit.asp?orderID=" & rsDB("orderID") & "' class='linkMed'>Order # " & rsDB("orderID") & "</a> from " & rsDB("dateAdded") & " for " & fullNameLink
            noOrderCount = noOrderCount + 1
            rsDB.MoveNext
        Loop
        msgText = msgText & "<br>&nbsp;<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:verifyUnpaidOrdersDelete();' class='linkMed'>Click here to delete these " & noOrderCount & " orders permanently</a>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>"
    Else
        msgText = msgText & "There are no unpaid orders older than 60 days.<br><font color='#990000'>No actions were taken.</font>"
    End If
    rsDB.Close
End If ' findOrders
%>

<%
If task = "deleteUnpaidOrders" Then ' delete unpaid orders 60 days or older
    toolTopic = "Unpaid orders 60 days or older deleted"
    Set rsDB2 = Server.CreateObject("ADODB.RecordSet")
    SQL = "SELECT o.ID, o.orderID, o.dateAdded, a.firstName, a.lastName " & _
          "FROM records.orders o LEFT JOIN records.account a ON o.ID = a.ID " & _
          "WHERE o.datePaid IS NULL AND o.dateAdded < '" & formatDate(DateSerial(Year(Date), Month(Date()) - 2, Day(Date()))) & "' " & _
          "ORDER BY o.dateAdded DESC"
    rsDB.Open SQL, recordsConn, 0, 1
    If Not rsDB.BOF And Not rsDB.EOF Then
        msgText = "These unpaid orders have been deleted <font color='#009900'>successfully</font>:<br>&nbsp;"
        Do While Not rsDB.EOF
            orderID = rsDB("orderID")
            rsDB2.Open "DELETE FROM records.orderDetails WHERE orderID=" & orderID, recordsConn, 0, 1
            fullNameLink = SafeStr(rsDB("firstName")) & " " & SafeStr(rsDB("lastName"))
            If Trim(fullNameLink) = "" Then fullNameLink = "Unknown"
            msgText = msgText & "<br>Order# " & rsDB("orderID") & " from " & rsDB("dateAdded") & " for " & fullNameLink
            rsDB.MoveNext
        Loop
        rsDB2.Open "DELETE FROM records.orders WHERE datePaid IS NULL and dateAdded < '" & formatDate(DateSerial(Year(Date), Month(Date()) - 2, Day(Date()))) & "'", recordsConn, 0, 1
    End If
    rsDB.Close
    Set rsDB2 = Nothing
End If ' deleteUnpaidOrders
%>

<%
If task = "find60dayOldAccounts" Then ' display 60 day old accounts with no orders
    toolTopic = "60 day old accounts with no orders"
    noOrderCount = 0
    Set rsDB2 = Server.CreateObject("ADODB.RecordSet")
    SQL = "SELECT a.ID, a.dateAdded, a.firstName, a.lastName " & _
          "FROM records.account a " & _
          "WHERE a.dateAdded < '" & formatDate(DateSerial(Year(Date), Month(Date()) - 2, Day(Date()))) & "' AND a.accountType=1 " & _
          "ORDER BY a.dateAdded DESC"
    rsDB.Open SQL, recordsConn, 0, 1
    If Not rsDB.BOF And Not rsDB.EOF Then
        Do While Not rsDB.EOF
            ID = rsDB("ID")
            rsDB2.Open "SELECT orderID FROM records.orders WHERE ID=" & ID, recordsConn, 0, 1
            If rsDB2.BOF And rsDB2.EOF Then
                If noOrderCount = 0 Then
                    msgText = "These accounts are older than " & DateSerial(Year(Date), Month(Date()) - 2, Day(Date())) & " (60 days) and have no orders:<br>&nbsp;"
                End If
                fullNameLink = SafeStr(rsDB("firstName")) & " " & SafeStr(rsDB("lastName"))
                If Trim(fullNameLink) = "" Then
                    fullNameLink = "Unknown"
                Else
                    fullNameLink = "<a href='accounts_edit.asp?ID=" & ID & "' class='linkMed'>" & fullNameLink & "</a>"
                End If
                msgText = msgText & "<br><a href='accounts_edit.asp?ID=" & ID & "' class='linkMed'>Account# " & ID & "</a> opened " & rsDB("dateAdded") & " by " & fullNameLink
                noOrderCount = noOrderCount + 1
            End If
            rsDB2.Close
            rsDB.MoveNext
        Loop
    End If

    If noOrderCount = 0 Then
        msgText = "There are no accounts older than 60 days with no orders.<br><font color='#990000'>No actions were taken.</font>"
    Else
        msgText = msgText & "<p>&nbsp;</p><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:verify60dayOldAccountDelete();' class='linkMed'>Click here to delete these " & noOrderCount & " accounts permanently</a>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>"
    End If
    rsDB.Close
End If ' find60dayOldAccounts
%>

<%
If task = "delete60dayOldAccounts" Then ' delete 60 day old accounts with no orders
    toolTopic = "60 day old accounts with no orders deleted"
    noOrderCount = 0
    Set rsDB2 = Server.CreateObject("ADODB.RecordSet")
    SQL = "SELECT a.ID, a.dateAdded, a.firstName, a.lastName, a.email, a.acceptOffers " & _
          "FROM records.account a " & _
          "WHERE a.dateAdded < '" & formatDate(DateSerial(Year(Date), Month(Date()) - 2, Day(Date()))) & "' AND a.accountType=1 " & _
          "ORDER BY a.dateAdded DESC"
    rsDB.Open SQL, recordsConn, 0, 1
    If Not rsDB.BOF And Not rsDB.EOF Then
        Do While Not rsDB.EOF
            ID = rsDB("ID")
            rsDB2.Open "SELECT o.orderID FROM records.orders o WHERE o.ID=" & ID, recordsConn, 0, 1
            If rsDB2.BOF And rsDB2.EOF Then
                If noOrderCount = 0 Then
                    msgText = "These accounts have been deleted <font color='#009900'>successfully</font>:<br>&nbsp;"
                End If
                fullNameLink = SafeStr(rsDB("firstName")) & " " & SafeStr(rsDB("lastName"))
                If Trim(fullNameLink) = "" Then fullNameLink = "Unknown"
                msgText = msgText & "<br>Account# " & ID & "</a> opened " & rsDB("dateAdded") & " by " & fullNameLink
                rsDB2.Close

                ' Save email to mailingListEmails
                email = rsDB("email")
                acceptOffers = rsDB("acceptOffers")
                If Not IsNull(email) And email <> "" Then
                    rsDB2.Open "INSERT INTO records.mailingListEmails (email, mailingListCategory, acceptOffers) VALUES ('" & email & "', 2, " & IIf(acceptOffers, "1", "0") & ")", recordsConn, 1, 3
                End If

                rsDB2.Open "DELETE FROM records.account WHERE ID=" & ID, recordsConn, 0, 1
                rsDB2.Open "DELETE FROM records.accountInfo WHERE ID=" & ID, recordsConn, 0, 1

                noOrderCount = noOrderCount + 1
            Else
                rsDB2.Close
            End If
            rsDB.MoveNext
        Loop
    Else
        msgText = "There are no accounts older than 60 days with no orders.<br><font color='#990000'>No actions were taken.</font>"
    End If
    rsDB.Close
    Set rsDB2 = Nothing
End If ' delete60dayOldAccounts
%>

<%
If task = "findZeroStockProducts" Then ' display products with 0 quantity
    toolTopic = "Products with 0 quantity in stock"
    noOrderCount = 0
    SQL = "SELECT i.itemID, i.itemName FROM products.items i WHERE i.itemStock = 0 ORDER BY i.itemID"
    rsDB.Open SQL, productsConn, 0, 1
    If Not rsDB.BOF And Not rsDB.EOF Then
        msgText = "These products have a quantity of zero:<br>&nbsp;"
        Do While Not rsDB.EOF
            itemName = rsDB("itemName")
            If IsNull(itemName) Then
                productLink = "Unknown"
            Else
                productLink = "<a href='products_edit.asp?itemID=" & rsDB("itemID") & "' class='linkMed'>" & SafeStr(itemName) & "</a>"
            End If
            msgText = msgText & "<br>ID # " & rsDB("itemID") & " : " & productLink
            noOrderCount = noOrderCount + 1
            rsDB.MoveNext
        Loop
        msgText = msgText & "<p>&nbsp;</p><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:verifyZeroStockProductsDelete();' class='linkMed'>Click here to delete these " & noOrderCount & " products permanently</a>.&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>"
    Else
        msgText = "There are no products with a quantity of zero on file.<br><font color='#990000'>No actions were taken.</font>"
    End If
    rsDB.Close
End If ' findZeroStockProducts
%>

<%
If task = "deleteZeroStockProducts" Then ' delete products with 0 quantity
    toolTopic = "Products with 0 quantity in stock deleted"
    iCount = 0
    Set fs = CreateObject("Scripting.FileSystemObject")
    SQL = "SELECT i.itemID FROM products.items i WHERE i.itemStock = 0"
    rsDB.CursorLocation = 3
    rsDB.Open SQL, productsConn, 1, 1
    pCount = rsDB.RecordCount
    Do While Not rsDB.EOF
        Call removeImage(Server.MapPath("/" & Application("cartImagesFolder") & "/image_" & rsDB("itemID") & ".jpg"))
        Call removeImage(Server.MapPath("/" & Application("cartImagesFolder") & "/image_" & rsDB("itemID") & ".gif"))
        Call removeImage(Server.MapPath("/" & Application("cartImagesFolder") & "/thumbnail_" & rsDB("itemID") & ".jpg"))
        Call removeImage(Server.MapPath("/" & Application("cartImagesFolder") & "/thumbnail_" & rsDB("itemID") & ".gif"))
        rsDB.MoveNext
    Loop
    rsDB.Close

    rsDB.Open "DELETE FROM products.items WHERE itemStock = 0", productsConn, 0, 1

    Set fs = Nothing

    msgText = pCount & " products with a quantity of zero and " & iCount & " images have been deleted <font color='#009900'>successfully</font>:<br>&nbsp;"
End If ' deleteZeroStockProducts
%>

<%
If task = "deleteCancelledOrders" Then ' delete cancelled orders
    toolTopic = "Remove all cancelled orders"
    SQL = "SELECT o.ID, o.orderID, o.dateAdded, a.firstName, a.lastName " & _
          "FROM records.orders o LEFT JOIN records.account a ON o.ID = a.ID " & _
          "WHERE o.dateCancelled IS NOT NULL ORDER BY o.dateAdded DESC"
    rsDB.Open SQL, recordsConn, 0, 1
    If Not rsDB.BOF And Not rsDB.EOF Then
        Set rsDB2 = Server.CreateObject("ADODB.RecordSet")
        msgText = "These cancelled orders have been deleted <font color='#009900'>successfully</font>:<br>&nbsp;"
        Do While Not rsDB.EOF
            orderID = rsDB("orderID")

            ' Look up product ID to decrease the item tracking qtySold field
            itemID = 0 : itemQuantity = 0
            rsDB2.Open "SELECT od.itemID, od.itemQuantity FROM records.orderDetails od WHERE od.orderID=" & orderID, recordsConn, 0, 1
            If Not rsDB2.BOF And Not rsDB2.EOF Then
                itemID = rsDB2("itemID")
                If IsNull(itemID) Or itemID = "" Then itemID = 0
                itemQuantity = rsDB2("itemQuantity")
                If IsNull(itemQuantity) Or itemQuantity = "" Then itemQuantity = 0
                rsDB2.Close

                rsDB2.Open "UPDATE products.items SET qtySold = qtySold + " & itemQuantity & " WHERE itemID=" & itemID, productsConn, 1, 3
            Else
                rsDB2.Close
            End If

            ' Delete orderDetails record permanently
            rsDB2.Open "DELETE FROM records.orderDetails WHERE orderID=" & orderID, recordsConn, 0, 1
            fullNameLink = SafeStr(rsDB("firstName")) & " " & SafeStr(rsDB("lastName"))
            If Trim(fullNameLink) = "" Then fullNameLink = "Unknown"

            msgText = msgText & "<br>Order# " & rsDB("orderID") & " from " & rsDB("dateAdded") & " for " & fullNameLink
            rsDB.MoveNext
        Loop
        rsDB2.Open "DELETE FROM records.orders WHERE dateCancelled IS NOT NULL", recordsConn, 0, 1
        Set rsDB2 = Nothing
    Else
        msgText = "No cancelled orders were found in the database.<br><font color='#990000'>No actions were taken.</font>"
    End If
    rsDB.Close
End If ' deleteCancelledOrders
%>

<%
If task = "resizeImages" Then ' resize all .jpg product images
    toolTopic = ".jpg product image summary"
    folderPath = Server.MapPath("/" & Application("cartImagesFolder"))

    imageCount = 0
    lastItemID = 0
    SQL = "SELECT MAX(i.itemID) AS lastItemID FROM products.items i WHERE i.activeRecord = 1"
    rsDB.Open SQL, productsConn, 0, 1
    If Not rsDB.BOF And Not rsDB.EOF Then lastItemID = rsDB("lastItemID")
    rsDB.Close

    If lastItemID > 0 Then
        Set fs = CreateObject("Scripting.FileSystemObject")

        For itemCount = 1 To lastItemID
            imageName = findImageName(Server.MapPath("/" & Application("cartImagesFolder") & "/image_" & itemCount), "image_" & itemCount)
            If SafeLen(imageName) > 4 Then
                If LCase(Right(imageName, 3)) = "jpg" Then imageCount = imageCount + 1
            End If
        Next

        resizeCount = 0 : saveCount = 0 : badSaveCount = 0
        If Request.QueryString("apply") = "true" Then
            toolTopic = "All .jpg product images re-sized"
            Set aspImage = Server.CreateObject("AspImage.Image")

            For itemCount = 1 To lastItemID
                imageName = findImageName(Server.MapPath("/" & Application("cartImagesFolder") & "/image_" & itemCount), "image_" & itemCount)
                If LCase(Right(SafeStr(imageName), 3)) = "jpg" Then
                    imagePath = folderPath & "/" & imageName
                    If aspImage.LoadImage(imagePath) Then
                        currentWidth = aspImage.maxX
                        currentHeight = aspImage.maxY

                        If (currentWidth > imageX) Or (currentHeight > imageY) Then
                            widthRatio = imageX / currentWidth
                            heightRatio = imageY / currentHeight
                            If widthRatio < heightRatio Then
                                newImageX = imageX
                                newImageY = Int(currentHeight * widthRatio)
                            Else
                                newImageX = Int(currentWidth * heightRatio)
                                newImageY = imageY
                            End If
                            aspImage.ResizeR newImageX, newImageY
                            resizeCount = resizeCount + 1

                            aspImage.Filename = imagePath
                            If fs.FileExists(imagePath) Then fs.DeleteFile(imagePath)
                            If aspImage.SaveImage Then
                                saveCount = saveCount + 1
                                msgText = msgText & "<br>Resized: " & imagePath
                            Else
                                badSaveCount = badSaveCount + 1
                            End If
                        End If
                    End If
                End If
            Next

            Set aspImage = Nothing

            msgText = msgText & "<br>&nbsp;<br>"
            msgText = msgText & "There are " & imageCount & " .jpg product images in the folder: " & folderPath & "."
            msgText = msgText & "<br>&nbsp;<br>New maximum width = " & imageX
            msgText = msgText & "<br>New maximum height = " & imageY
            msgText = msgText & "<br>&nbsp;<br>Images re-sized: " & resizeCount
            msgText = msgText & "<br>Images re-saved: " & saveCount
            msgText = msgText & "<br>Images not able to save: " & badSaveCount
        Else
            msgText = msgText & "There are " & imageCount & " .jpg product images that can be resized in the folder: " & folderPath & "."
            msgText = msgText & "<br>&nbsp;<br>New maximum width = " & imageX
            msgText = msgText & "<br>New maximum height = " & imageY
            msgText = msgText & "<br>&nbsp;<br>The images will be enlarged proportionally.<br><strong>Images will not be stretched in one direction only or cropped</strong>."
            msgText = msgText & "<br><br><strong>Images will not be enlarged if under " & imageX & " X " & imageY & " pixels</strong>."
            msgText = msgText & "<br>&nbsp;<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='tools.asp?task=resizeImages&apply=true' class='linkMed'>Do the resize ( This can take some time )</a>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>"
        End If
        Set fs = Nothing
    End If
End If ' resizeImages
%>

<%
If task = "createThumbs" Then ' create .jpg product thumbnail images
    toolTopic = "Thumbnail .jpg product image creation summary"
    folderPath = Server.MapPath("/" & Application("cartImagesFolder"))

    imageCount = 0
    lastItemID = 0
    SQL = "SELECT MAX(i.itemID) AS lastItemID FROM products.items i WHERE i.activeRecord = 1"
    rsDB.Open SQL, productsConn, 0, 1
    If Not rsDB.BOF And Not rsDB.EOF Then lastItemID = rsDB("lastItemID")
    rsDB.Close

    If lastItemID > 0 Then
        Set fs = CreateObject("Scripting.FileSystemObject")

        For itemCount = 1 To lastItemID
            imageName = findImageName(Server.MapPath("/" & Application("cartImagesFolder") & "/image_" & itemCount), "image_" & itemCount)
            If SafeLen(imageName) > 4 Then
                If LCase(Right(imageName, 3)) = "jpg" Then imageCount = imageCount + 1
            End If
        Next

        resizeCount = 0 : saveCount = 0 : badSaveCount = 0
        If Request.QueryString("apply") = "true" Then
            toolTopic = "Thumbnail product images re-sized"
            Set aspImage = Server.CreateObject("AspImage.Image")

            For itemCount = 1 To lastItemID
                imageName = findImageName(Server.MapPath("/" & Application("cartImagesFolder") & "/image_" & itemCount), "image_" & itemCount)
                If LCase(Right(SafeStr(imageName), 3)) = "jpg" Then
                    thumbnailName = "thumbnail_" & itemCount & ".jpg"
                    imagePath = folderPath & "/" & imageName
                    thumbnailPath = folderPath & "/" & thumbnailName
                    If aspImage.LoadImage(imagePath) Then
                        currentWidth = aspImage.maxX
                        currentHeight = aspImage.maxY
                        If (currentWidth > thumbX) Or (currentHeight > thumbY) Then
                            widthRatio = thumbX / currentWidth
                            heightRatio = thumbY / currentHeight
                            If widthRatio < heightRatio Then
                                newThumbX = thumbX
                                newThumbY = Int(currentHeight * widthRatio)
                            Else
                                newThumbX = Int(currentWidth * heightRatio)
                                newThumbY = thumbY
                            End If
                            aspImage.ResizeR newThumbX, newThumbY
                            resizeCount = resizeCount + 1

                            aspImage.Filename = thumbnailPath
                            If fs.FileExists(thumbnailPath) Then fs.DeleteFile(thumbnailPath)
                            If aspImage.SaveImage Then
                                saveCount = saveCount + 1
                                msgText = msgText & "<br>Created: " & thumbnailPath
                            Else
                                badSaveCount = badSaveCount + 1
                            End If
                        End If
                    End If
                End If
            Next

            Set aspImage = Nothing

            msgText = msgText & "<br>&nbsp;<br>"
            msgText = msgText & "There are " & imageCount & " .jpg product images in the folder: " & folderPath & "."
            msgText = msgText & "<br>&nbsp;<br>Maximum thumbnail width = " & thumbX
            msgText = msgText & "<br>Maximum thumbnail height = " & thumbY
            msgText = msgText & "<br>&nbsp;<br>Thumbnails re-sized: " & resizeCount
            msgText = msgText & "<br>Thumbnails saved: " & saveCount
            msgText = msgText & "<br>Thumbnails not able to save: " & badSaveCount
        Else
            msgText = msgText & "There are " & imageCount & " .jpg product images that can be used for thumbnails in the folder: " & folderPath & "."
            msgText = msgText & "<br>&nbsp;<br>Maximum thumbnail width = " & thumbX
            msgText = msgText & "<br>Maximum thumbnail height = " & thumbY
            msgText = msgText & "<br>&nbsp;<br>The thumbnail will be trimmed proportionally.<br><strong>Images will not be stretched in one direction only or cropped</strong>."
            msgText = msgText & "<br>&nbsp;<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='tools.asp?task=createThumbs&apply=true' class='linkMed'>Create thumbnails ( This can take some time )</a>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>"
        End If
        Set fs = Nothing
    End If
End If ' createThumbs
%>

<%
If task = "resizeThumbs" Then ' resize all .jpg product thumbnail images
    toolTopic = "Re-size thumbnail .jpg product images"
    folderPath = Server.MapPath("/" & Application("cartImagesFolder"))

    imageCount = 0
    lastItemID = 0
    SQL = "SELECT MAX(i.itemID) AS lastItemID FROM products.items i WHERE i.activeRecord = 1"
    rsDB.Open SQL, productsConn, 0, 1
    If Not rsDB.BOF And Not rsDB.EOF Then lastItemID = rsDB("lastItemID")
    rsDB.Close

    If lastItemID > 0 Then
        Set fs = CreateObject("Scripting.FileSystemObject")

        For itemCount = 1 To lastItemID
            thumbnailName = findImageName(Server.MapPath("/" & Application("cartImagesFolder") & "/thumbnail_" & itemCount), "thumbnail_" & itemCount)
            If SafeLen(thumbnailName) > 4 Then
                If LCase(Right(thumbnailName, 3)) = "jpg" Then imageCount = imageCount + 1
            End If
        Next

        resizeCount = 0 : saveCount = 0 : badSaveCount = 0
        If Request.QueryString("apply") = "true" Then
            Set aspImage = Server.CreateObject("AspImage.Image")

            For itemCount = 1 To lastItemID
                thumbnailName = findImageName(Server.MapPath("/" & Application("cartImagesFolder") & "/thumbnail_" & itemCount), "thumbnail_" & itemCount)
                If LCase(Right(SafeStr(thumbnailName), 3)) = "jpg" Then
                    imagePath = folderPath & "/" & thumbnailName
                    If aspImage.LoadImage(imagePath) Then
                        currentWidth = aspImage.maxX
                        currentHeight = aspImage.maxY

                        If (currentWidth > thumbX) Or (currentHeight > thumbY) Then
                            widthRatio = thumbX / currentWidth
                            heightRatio = thumbY / currentHeight
                            If widthRatio < heightRatio Then
                                newThumbX = thumbX
                                newThumbY = Int(currentHeight * widthRatio)
                            Else
                                newThumbX = Int(currentWidth * heightRatio)
                                newThumbY = thumbY
                            End If
                            aspImage.ResizeR newThumbX, newThumbY
                            resizeCount = resizeCount + 1

                            aspImage.Filename = imagePath
                            If fs.FileExists(imagePath) Then fs.DeleteFile(imagePath)

                            If aspImage.SaveImage Then
                                saveCount = saveCount + 1
                                Response.Write("<br>Updated: " & imagePath)
                            Else
                                badSaveCount = badSaveCount + 1
                            End If
                        End If
                    End If
                End If
            Next
            Response.Write("</td></tr>")

            Set aspImage = Nothing

            msgText = msgText & "<br>&nbsp;<br>"
            msgText = msgText & "There are " & imageCount & " .jpg product thumbnail images in the folder: " & folderPath & "."
            msgText = msgText & "<br>&nbsp;<br>New maximum width = " & thumbX
            msgText = msgText & "<br>New maximum height = " & thumbY
            msgText = msgText & "<br>&nbsp;<br>Images re-sized: " & resizeCount
            msgText = msgText & "<br>Images re-saved: " & saveCount
            msgText = msgText & "<br>Images not able to save: " & badSaveCount
        Else
            msgText = msgText & "There are " & imageCount & " .jpg product thumbnail images that can be resized in the folder: " & folderPath & "."
            msgText = msgText & "<br>&nbsp;<br>New maximum width = " & thumbX
            msgText = msgText & "<br>New maximum height = " & thumbY
            msgText = msgText & "<br>&nbsp;<br>The thumbnail images will be enlarged proportionally.<br><strong>Images will not be stretched in one direction only or cropped</strong>."
            msgText = msgText & "<br><br><strong>Thumbnail images will not be enlarged if under " & thumbX & " X " & thumbY & " pixels</strong>."
            msgText = msgText & "<br>&nbsp;<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='tools.asp?task=resizeImages&apply=true' class='linkMed'>Do the resize ( This can take some time )</a>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>"
        End If
        Set fs = Nothing
    End If
End If ' resizeThumbs
%>

<%
If task = "activeAcctType2" Then ' create csv file for all active type 2 accounts
    toolTopic = "Active Type 2 Accounts"
    noOrderCount = 0

    ' SQL Server (ISNULL + schema prefixes). Also bracket the [2letter] column.
    SQL = ""
    SQL = SQL & "SELECT "
    SQL = SQL & "  ISNULL(ac.firstName,'') AS firstName, "
    SQL = SQL & "  ISNULL(ac.lastName,'')  AS lastName, "
    SQL = SQL & "  ISNULL(ac.email,'')     AS email, "
    SQL = SQL & "  ISNULL(ai.billAdd,'')   AS billAdd, "
    SQL = SQL & "  ISNULL(ai.billAdd2,'')  AS billAdd2, "
    SQL = SQL & "  ISNULL(ai.billCity,'')  AS billCity, "
    SQL = SQL & "  ISNULL(ai.billState,'') AS billState, "
    SQL = SQL & "  ISNULL(ai.billZip,'')   AS billZip, "
    SQL = SQL & "  ISNULL(ct.[2letter],'') AS billCountry "
    SQL = SQL & "FROM (records.account ac "
    SQL = SQL & "LEFT OUTER JOIN records.accountInfo ai ON ac.ID = ai.ID) "
    SQL = SQL & "LEFT OUTER JOIN records.countries ct ON ai.billCountry = ct.countryCode "
    SQL = SQL & "WHERE ac.activeRecord = 1 AND ac.accountType = 2 "
    SQL = SQL & "ORDER BY ac.lastName, ac.firstName"

    rsDB.Open SQL, recordsConn, 0, 1
    If Not rsDB.BOF And Not rsDB.EOF Then
        csvURL = Request.ServerVariables("url")
        csvFile = "ActiveType2Accts_" & Session("adminID") & ".csv"
        csvFilePath = Server.MapPath("/results") & "\spss\" & csvFile

        Set fs = Server.CreateObject("Scripting.FileSystemObject")
        fs.CreateTextFile csvFilePath
        Set f = fs.GetFile(csvFilePath)
        Set ts = f.OpenAsTextStream(2, -2) ' overwrite

        csvColumnHead = "firstName,lastName,email,billAdd,billAdd2,billCity,billState,billZip,billCountry"
        ts.WriteLine(csvColumnHead)

        Do While Not rsDB.EOF
            csvRow = """" & Replace(SafeStr(rsDB("firstName")),"""","`") & """," & _
                     """" & Replace(SafeStr(rsDB("lastName")) ,"""","`") & """," & _
                     """" & SafeStr(rsDB("email"))      & """," & _
                     """" & SafeStr(rsDB("billAdd"))    & """," & _
                     """" & SafeStr(rsDB("billAdd2"))   & """," & _
                     """" & SafeStr(rsDB("billCity"))   & """," & _
                     """" & SafeStr(rsDB("billState"))  & """," & _
                     """" & SafeStr(rsDB("billZip"))    & """," & _
                     """" & SafeStr(rsDB("billCountry"))& """"
            ts.WriteLine(csvRow)
            noOrderCount = noOrderCount + 1
            rsDB.MoveNext
        Loop
        ts.Close
        Set fs = Nothing
        Set f  = Nothing
        Set ts = Nothing
    Else
        msgText = "There are no records for Active Type 2 accounts.<br><font color='#990000'>No actions were taken.</font>"
    End If
    rsDB.Close

    msgText = "There are " & noOrderCount & " records for Active Type 2 accounts."
    msgText = msgText & "<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & Mid(csvURL,1,InStr(csvURL,"/admin")) & "results/spss/" & csvFile & "' class='linkMed'>Click HERE to download Active Type 2 accounts file.</a>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>"
End If ' activeAcctType2
%>

<%
colSpan = 2
tableWidth = 600
%>

<div align='center'><center>
<table class='tableStyle1a' width='<%=tableWidth%>' cellpadding='0' cellspacing='0'>
  <tr class='heading1'>
    <td width='<%=tableWidth-20%>'><img src='../images/spacer.gif' width='<%=tableWidth-20%>' height='1'></td>
    <td width='20'><img src='../images/spacer.gif' width='20' height='1'></td>
  </tr>
  <tr class='heading1'>
    <td align='left' height='26'><%=pageTitle%></td>
    <td align='right'><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="fontMed" width="<%=tableWidth%>" border="0" cellpadding="0" cellspacing="0">
<%
If msgText <> "" Then msgText = msgText & "<br>&nbsp;"
Call displayMsg(msgText) ' ../ssi/functions_extras.asp
%>
</table>
</center></div>

<div align='center'><center>
<table class='tableStyle2a' width='<%=tableWidth%>' border='0' cellpadding='0' cellspacing='0'>
  <tr class='heading2'>
    <td width="20"><img src='../images/spacer.gif' width="20" height="1"></td>
    <td width='<%=tableWidth-20%>'><img src='../images/spacer.gif' width='<%=tableWidth-20%>' height='1'></td>
  </tr>

<% If Session("adminAccess") Then %>
  <tr class="heading2"><td colspan="<%=colSpan%>" height="22">ASI Tools</td></tr>
  <tr><td height="22" colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="groups_close.asp" class="linkMed">Close a group</a></td></tr>
  <tr><td height="22" colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="tools_export.asp" class="linkMed">Export instrument data to a raw data file (Can be used by SPSS)</a></td></tr>
  <tr><td height="22" colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="tools_merge.asp" class="linkMed">Create mail merge file for mailing labels</a></td></tr>
  <tr><td height="22" colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="tools_recalc.asp?task=recalc" class="linkMed">Recalculate group log counts (Male, female and unknown)</a></td></tr>
  <tr>
    <td height="22"></td>
    <td colspan='<%=colSpan-1%>' class='fontSmall'>
      This fuction is set as a Scheduled Task and is automatically performed each morning at 2:00 am Mountain Time. (https://assess.connectiveleadership.com/admin/tools_recalc.asp?task=all)
    </td>
  </tr>
  <tr><td height="22" colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="tools_transfer.asp?task=enter" class="linkMed">Data transfer tools</a></td></tr>
  <tr><td height="22" colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="tools_soc_convert.asp?task=SOC" class="linkMed">Convert SOC codes</a></td></tr>
  <tr><td height="22" colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="tools_naics_convert.asp" class="linkMed">Convert NAICS codes</a></td></tr>
  <tr><td height="22" colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="Instructions for Updating SPSS Master Database.doc" class="linkMed">Download Instructions for Updating SPSS Master Database (Word Doc)</a></td></tr>
<% End If %>

<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth%>" border="0" cellpadding="0" cellspacing="0">
  <tr class='heading2'>
    <td width="20"><img src='../images/spacer.gif' width="20" height="1"></td>
    <td width='<%=tableWidth-20%>'><img src='../images/spacer.gif' width='<%=tableWidth-20%>' height='1'></td>
  </tr>
  <tr class="heading2">
    <td colspan="<%=colSpan%>" height="22">Product Tools</td>
  </tr>
  <tr>
    <td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="tools.asp?task=productList" class="linkMed">Display all products and prices as a printable list</a></td>
  </tr>
<% If Session("adminAccess") Then %>
  <tr><td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="pricing_schedule.asp?task=productList" class="linkMed">Display Pricing Schedule</a></td></tr>
  <tr><td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="products.asp?search=yes&amp;searchField=zeroStockProducts&amp;searchText=" class="linkMed">View all products with a stock quantity of zero in the database</a></td></tr>
<% End If %>
  <tr>
    <td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="reports.asp?task=qtySold" class="linkMed">Re-calculate all product quantity sold values</a>&nbsp;<small>(This can take two to four minutes, please be patient)</small></td>
  </tr>
<% If Session("webMasterAccess") Then %>
  <tr><td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="tools.asp?task=resizeImages" class="linkMed">Resize .jpg product images. (<%=imageX%> width X <%=imageY%> height max.)</a></td></tr>
  <tr><td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="tools.asp?task=createThumbs" class="linkMed">Create thumbnail images (<%=thumbX%> X <%=thumbY%>) from .jpg product images</a></td></tr>
  <tr><td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="tools.asp?task=resizeThumbs" class="linkMed">Resize .jpg thumbnail images. (<%=thumbX%> width X <%=thumbY%> height max.)</a></td></tr>
<% End If %>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth+4%>" border="0" cellpadding="0" cellspacing="0">
  <tr class='heading2'>
    <td width="20"><img src='../images/spacer.gif' width="20" height="1"></td>
    <td width='<%=tableWidth-20%>'><img src='../images/spacer.gif' width='<%=tableWidth-20%>' height='1'></td>
  </tr>
  <tr class="heading2">
    <td colspan="<%=colSpan%>" height="22">Account Tools</td>
  </tr>
<% If Session("adminAccess") Then %>
  <tr><td height="22" colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="tools.asp?task=activeAcctType2" class="linkMed">Export active account type 2 data to a CSV data file</a></td></tr>
  <tr><td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="tools.asp?task=find60dayOldAccounts" class="linkMed">Find 60 day old accounts with no orders and batch delete if needed</a></td></tr>
  <tr><td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="customers.asp?search=yes&amp;searchField=oldAccountsNoOrders&amp;searchText=" class="linkMed">View all 60 day old accounts with no orders</a></td></tr>
<% End If %>

<% If Session("webMasterAccess") Then %>
  <tr><td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="customers.asp?search=yes&amp;searchField=inActiveRecord&amp;searchText=" class="linkMed">View all in-active accounts</a>&nbsp;&nbsp;&nbsp;<img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="javascript:verifyInactiveAccountDelete();" class="linkMed">Delete all in-active accounts</a></td></tr>
<% End If %>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth+4%>" border="0" cellpadding="0" cellspacing="0">
  <tr class='heading2'>
    <td width="20"><img src='../images/spacer.gif' width="20" height="1"></td>
    <td width='<%=tableWidth-20%>'><img src='../images/spacer.gif' width='<%=tableWidth-20%>' height='1'></td>
  </tr>
  <tr class="heading2">
    <td colspan="<%=colSpan%>" height="22">Order Tools</td>
  </tr>
<% If Session("adminAccess") Then %>
  <tr><td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="tools.asp?task=findOrders" class="linkMed">Find unpaid orders 60 days or older and batch delete if needed</a></td></tr>
<% End If %>
  <tr><td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="orders.asp?search=yes&amp;searchField=oldUnpaidOrders&amp;searchText=" class="linkMed">View all unpaid orders 60 days or older</a></td></tr>
<% If Session("webMasterAccess") Then %>
  <tr><td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="orders.asp?search=yes&amp;searchField=allCancelledOrders&amp;searchText=" class="linkMed">View all cancelled orders</a>&nbsp;&nbsp;&nbsp;<img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="javascript:verifyCancelledOrdersDelete();" class="linkMed">Delete all cancelled orders</a></td></tr>
<% End If %>
  <tr><td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="http://www.ups.com/WebTracking/track?loc=en_US" class="linkMed">Track an order shipped by UPS.</a></td></tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth+4%>" border="0" cellpadding="0" cellspacing="0">
  <tr class='heading2'>
    <td width="20"><img src='../images/spacer.gif' width="20" height="1"></td>
    <td width='<%=tableWidth-20%>'><img src='../images/spacer.gif' width='<%=tableWidth-20%>' height='1'></td>
  </tr>
  <tr class="heading2">
    <td colspan="<%=colSpan%>" height="22">Miscellaneous Tools</td>
  </tr>
<% If Session("webMasterAccess") Then %>
  <tr><td height="22" colspan="<%=colSpan%>"><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="tools_sqledit.asp" class="linkMed">Sql Editor</a></td></tr>
  <tr><td height="22" colspan="<%=colSpan%>"><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="tools_db.asp" class="linkMed">Database Tools</a></td></tr>
<% End If %>
  <tr><td colspan="<%=colSpan%>" height="22"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="tools_static.asp" class="linkMed">File system based static file tools</a></td></tr>
  <tr><td height="22" colspan="<%=colSpan%>"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="javascript:verifyReset();" class="linkMed">Reset session variables</a></td></tr>
  <tr><td height="22" colspan="<%=colSpan%>"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="tools_fixuser.asp" class="linkMed">Rebuild User Inventories</a></td></tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>

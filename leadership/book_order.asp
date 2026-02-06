<%
'	4/20/1 Version 7.0
	menuName = "books"
	tableWidth = 670

	if Request.QueryString("task") = "confirm" then ' coming back from Credit Card check

'		cardType = "Visa"
'		transApp = "APPROVED"
'		appCode = "12356789"

		cardType = Request.Form("cardtype")
		transApp = Request.Form("trans_approved")
		appCode = Request.Form("trans_response")

%>

<html>

<head>
<title>ASI: Connective Edge Book Ordering With Credit Card</title>

<body background="../images/background.gif">

<!--#include virtual='/ssi/banner.asp'-->

		<%if transApp = "APPROVED" then %>
			<p align="center" class="fontLarge">Thank you for your order.<br>&nbsp;<br>We will notify you when the book has shipped.</p>
			<p>&nbsp;</p>
<%			
			
			else%>
				<p align="center" class="fontLarge">Your credit card was not approved<br>and a book will not be shipped.<br>&nbsp;<br>Please check your account with your bank.</p>
				<p>&nbsp;</p>
<%		end if

		else'  "confirm"%>

<script language="JavaScript">
<!--
var Total;

var shipFirst = new Array(2)
	shipFirst[0] = 5;
	shipFirst[1] = 7;
	shipFirst[2] = 9;
var shipSecond = new Array(2);
	shipSecond[0] = 2;
	shipSecond[1] = 3;
	shipSecond[2] = 4;
var shipFedex = new Array(2)
	shipFedex[0] = 34;
	shipFedex[1] = 38;
	shipFedex[2] = 42;

function newInfo (){
	var form = document.BookOrder;
	var books = form.Price.selectedIndex;
	form.Shipping.options[0].text = "First Class Mail ...................................$" + shipFirst[books] + ".00";
	form.Shipping.options[0].value = shipFirst[books];

//	form.Shipping.options[1].text = "Third Class Mail....... $" + shipSecond[books] + ".00";
//	form.Shipping.options[1].value = shipSecond[books];

	form.Shipping.options[1].text = "Federal Express (by 10:30 am) ..$" + shipFedex[books] + ".00";
	form.Shipping.options[1].value = shipFedex[books];
	}

function totalBook () {  // Create total (price + shipping) and update document total
	var form = document.BookOrder;
	var Price = parseFloat(form.Price.options[form.Price.selectedIndex].value , 10); //retrieve and convert to Decimal

	var ShipIndex = form.Shipping.selectedIndex; //which ship method selected
	var Ship = parseFloat(form.Shipping.options[ShipIndex].value , 10); //retrieve and convert to Decimal

	form.user10.value = form.Shipping.options[ShipIndex].text ; //field on email to identify shipping method

	Total = (Price + Ship) + "";
	
		if (Total.length - Total.indexOf(".") == 2) { // add a zero to total to be displayed
		Total = Total + "0";
		}
	form.trans_amount.value = Total; // Change total to be submitted to CCN to new amount
	form.totalCost.value = "$" + Total;
	}

function send () {
	totalBook ();
	document.forms[0].submit();  // Submit form
	}

//-->
</script>
</head>

<link rel="stylesheet" href="../styles.css" type="text/css">

<body background="../images/background.gif" onLoad="totalBook();">

<!--#include virtual='/ssi/banner.asp'-->

<%
'	<form name="BookOrder" method="post" action="https://www.creditnet.com/ccard/nph-ccard" onSubmit="send();">
%>
  <input type="hidden" name="account" value="jeanlipman">
  <input type="hidden" name="mode" value="remote">
  <input type="hidden" name="PHONE" value="YES">  
  <input type="hidden" name="ALIAS" value="The Achieving Styles Institute">
  <input type="hidden" name="trans_amount" value="24.95">
  <input type="hidden" name="next_url" value="http://www.<%=application("domainName")%>/book_order.asp?task=confirm">
  <input type="hidden" name="user1" value="POST">
  <input type="hidden" name="user2" value="The Connective Edge">
  <input type="hidden" name="user3" value="COMMENTS">
  <input type="hidden" name="user4" value="SHIPPING">
  <input type="hidden" name="user10" value="shipMethod">
  <div align="center"><center>
  <table class='tableStyle2m' border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
    <tr>
	  <td colspan="2" align="left" class="fontLarge">&nbsp;</td>
    </tr>
    <tr>
      <td align="center" colspan="3" class="fontMed"><font class="fontLarge"><em><u>The Connective Edge:</u> Leading in an Interdependent World</em></font><br>
      (San Francisco: Jossey-Bass, 1996) ISBN: 0787902438, Hardcover - 401 pages<br>&nbsp;</td>
    </tr>
    <tr>
      <td align="right" rowspan="5" width="200"><img src="../images/3dbook_conn_edge.gif" WIDTH="100" HEIGHT="120"> &nbsp;&nbsp;&nbsp;&nbsp; </td>
      <td align="right" valign="top" width="150">&nbsp; </td>
      <td valign="top" width="250">&nbsp; </td>
    </tr>
    <tr>
      <td align="right" valign="top"><font class="fontLarge">List Price: </font></td>
      <td valign="top"><font class="fontLarge">$<strike>28.50</strike></big></font></td>
    </tr>
    <tr>
      <td align="right" valign="top"><font class="fontLarge">Our Price: </big></font></td>
      <td valign="top"><font class="fontLarge">$19.95</big></font></td>
    </tr>
    <tr>
      <td align="right" valign="top"><font class="fontLarge">You Save:&nbsp;</big></font></td>
      <td valign="top"><font class="fontLarge">$8.55 !&nbsp; (30%)</big></font></td>
    </tr>
    <tr>
      <td align="right" valign="top"></td>
      <td valign="top">&nbsp; </td>
    </tr>
    <tr>
      <td colspan="3" align="center" class="fontMed"><br><!--This book may be purchased directly from the Institute.<br>
      --><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="http://www.amazon.com" class="linkMed">Purchase this book</a><!--<a href="book_order_form.asp" class="linkMed">Use this order form to pay by check or money order</a>-->&nbsp;<img src="../images/nav_dot.gif" width="10" height="18"><br>
  <!-- 7/13/5 credit card disable
      &nbsp;<br><b>Use the form below to pay by credit card on our secure online server.</b><br>

      <noscript>
      &nbsp; <hr width="500" size="3">
      <div align="center"><center><font color="#FF0000">JavaScript Notice!</font>
      </center></div><p>The browser you are using is not JavaScript enabled. You will only be
      able to order one book, shipped First Class mail for a total cost of $24.95<br></font></p>
      <hr width="500" size="3">
      <p>&nbsp;</p>
      </noscript></td>
    </tr>
    <tr>
      <td colspan="2" align="right" valign="middle" height="40" width="350" class="fontMed">How many copies would you like ?&nbsp; </font></td>
      <td align="left" valign="middle" width="250" class="fontMed"><select name="Price" size="1" onChange="newInfo();totalBook()">
        <option selected value="19.95">One $19.95</option>
        <option value="39.90">Two $39.90</option>
        <option value="59.85">Three $59.85</option>
      </select></font></td>
    </tr>
    <tr>
      <td colspan="2" align="right" valign="middle" height="40" class="fontMed">Please choose a shipping method:&nbsp; </font></td>
      <td align="left" valign="middle" height="40" class="fontMed"><select name="Shipping" size="1" onChange="totalBook()">
        <option selected value="5">First Class Mail ...................................$5.00</option>
  -->
  
  <!--      <option value="2">Third Class Mail....... $2.00</option>-->
  
  <!-- 7/13/5 credit card disable
        <option value="34">Federal Express (by 10:30 am) ..$34.00</option>
      </select></font></td>
    </tr>
    <tr>
      <td colspan="2" align="right" valign="middle" height="40" class="fontMed">Total:&nbsp; </font></td>
      <td align="left" valign="middle" height="40"><input type="text" name="totalCost" onChange="totalBook()" size="10"></font></td>
    </tr>
    -->
    
    <!--
    <tr>
      <td colspan="3" align="center" valign="middle" height="40">
        <input type='submit' class='submit' value="Click here to pay by credit card"></font><br>
        <a href="javascript:send();"><img src="../images/banner_creditcards.gif" alt="Order by credit card" border="0" WIDTH="150" HEIGHT="46"></td>
    </tr>
    -->
    
    <!-- 7/13/5 credit card disable
    <tr>
      <td colspan="3" align="center" valign="middle" height="40">
        <input type='submit' class='submit' value="Credit card ordering has been disabled" id=submit1 name=submit1></font><br>
        <a href="javascript:send();"><img src="../images/banner_creditcards.gif" alt="Order by credit card" border="0" WIDTH="150" HEIGHT="46"></td>
    </tr>
    -->
    <tr>
      <td colspan="3" class="fontMed"><div align="center"><center><p><font color="#0000cc"><br>
      ** People who bought this book also bought these: **</font> </p>
      </center></div><ul>
        <li><strong><em>Why Leaders Can't Lead: The Unconscious Conspiracy Continues,</em></strong>
          Warren G. Bennis</li>
        <li><strong><em>On Leadership,</em></strong> John William Gardner</li>
        <li><strong><em>Leading Minds: An Anatomy of Leadership,</em></strong> Howard E. Gardner
          with Emma Laskin (Contributor)</li>
        <li><strong><em>Collaborative Leadership: How Citizens and Civic Leaders Can Make a
          Difference</em></strong>, David D. Chrislip and Carl E. Larson</li>
        <li><strong><em>March of Folly: From Troy to Vietnam,</em></strong> Barbara W. Tuchman</li>
        <li><strong><em>The Functions of the Executive,</em></strong> Chester Irving Barnard<br>
          &nbsp;&nbsp;</li>
      </ul>
      </td>
    </tr>
  </table>
  </center></div>
</form>

<%	end if%>

<!--#include virtual='/ssi/footer.asp'-->

</body>
</html>
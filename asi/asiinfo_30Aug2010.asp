<%
	menuName = "about"
%>
<html>

<head><!-- 4/20/1 : ver 7.0 : K.M.S -->
<title>CLI - Site info about people - seminars - the L-BL Inventories - articles</title>
<meta name="description" content="The Connective Leadership Institute is a management, consulting, training, and research firm whose mission is to assist individuals and organizations in achieving their goals more effectively.">
<meta name="keywords" content="Achieving Styles,achieving,styles,connective leadership,connective,leadership,edge,jean,lipman,blumen,lipman-blumen,harold,leavitt,sociology,behaviors,job satisfaction,psycology,interdependent,connective era,organizational,ASI,OASI,ASSET,inventory,instrument">

<link rel="stylesheet" href="../styles.css" type="text/css">

<script language="javascript">
<!--
	var asi_media_hover = new Image (); asi_media_hover.src = "../images/asi_media_hover.gif";
//-->
</script>

</head>

<body background="../images/background.gif">
<!--#include virtual='/ssi/banner.asp'-->
<div align="center"><center>

<table class="tableStyle2m" border="0" cellpadding="0" width="680" cellspacing="0">
  <tr>
    <td colspan="2" align="left" class="fontMed" valign="top"><p align="left"><img src="../images/logo_asi.gif" style="margin-right:8px;" alt="Learn about the Connective Leadership Institute" border="0" width="85" height="75" align="left">The Connective Leadership Institute is a management, consulting, training, and research firm whose
    mission is to assist individuals and organizations in achieving their goals more
    effectively. The Institute focuses much of its attention on issues of leadership,
    particularly connective leadership, for individuals and organizations.</p>
    <p align="left"><a href="media.asp"><img src="../images/banner_media.gif" name="mediaImage" class="imageStyle1" align="right" border="0" onMouseOver="mediaImage.src=asi_media_hover.src" onMouseOut="mediaImage.src='../images/banner_media.gif'"></a>The Institute
    offers sound, research-based alternatives for improving leadership, increasing
    productivity, stimulating innovation, and implementing change. The Institute&#146;s unique
    Connective Leadership orientation, based on the underlying behavioral Achieving Styles
    Model, emphasizes a positive and focused approach.</p>
    <p align="left">The Connective Leadership Institute provides organizational consultation,
    executive seminars, executive coaching, consultants&#146; certification seminars, and
    workshops. The Institute designs every consultation and program to fit the specific needs
    of each client. </p></td>
  </tr>
  <tr>
    <td colspan="2">&nbsp;</td>
  </tr>
  <tr>
    <td colspan="2"><a href="../asi/instrument_applications.asp" class="linkMed"><img src="../images/system/icon_check.gif" width="18" height="18" border="0">&nbsp;<b>Learn how your group or organization would benefit from Connective Leadership</b></a></td>
  </tr>
  <tr>
    <td colspan="2">&nbsp;</td>
  </tr>
  <tr>
	<td align="center" class="fontMed" valign="top">    
    <p align="center"><img src="../images/div_curly.gif" WIDTH="40" HEIGHT="19"></p>
    <p align="center"><strong>Connective Leadership Institute <a name="contact">Contact</a> Information:</strong><br>
    <%'Application("companyAddress")%><br>
    <%=Application("cityStateZip")%><br>
    Phone:&nbsp;<%=Application("phoneNum")%><br>
    Fax:&nbsp;<%=Application("faxNum")%><br>
    <a href="javascript:window.location=&quot;mail&quot;+&quot;to:&quot;+&quot;cli&quot;+&quot;@&quot;+&quot;ConnectiveLeadership&quot;+&quot;.&quot;+&quot;com&quot;;" onMouseOver="window.status=&quot;mail&quot;+&quot;to:&quot;+&quot;asi&quot;+&quot;@&quot;+&quot;ConnectiveLeadership&quot;+&quot;.&quot;+&quot;com&quot;; return true;" onMouseOut="window.status=&quot;&quot;;return true;"><img src="../images/email_main.gif" WIDTH="200" HEIGHT="18" border="0"></a><br>
    Web site support:&nbsp;</font><br><a href="javascript:window.location=&quot;mail&quot;+&quot;to:&quot;+&quot;tech&quot;+&quot;@&quot;+&quot;ConnectiveLeadership&quot;+&quot;.&quot;+&quot;com&quot;;" onMouseOver="window.status=&quot;mail&quot;+&quot;to:&quot;+&quot;tech&quot;+&quot;@&quot;+&quot;ConnectiveLeadership&quot;+&quot;.&quot;+&quot;com&quot;; return true;" onMouseOut="window.status=&quot;&quot;;return true;"><img src="../images/email_admin.gif" WIDTH="200" HEIGHT="18" border="0"></a></td>
    
    <td width="280" align="center" class="fontMed" valign="top">
    <a href="people.asp"><img src="../images/banner_team.gif" alt="Learn about the people at the CLI" border="0" width="200" height="42"></a>
 <!--   <br><a href="people.asp#Blumen" class="linkMed">Prof. Jean Lipman-Blumen</a></li>    <br><a href="people.asp#Leavitt" class="linkMed">Prof. Harold J. Leavitt</a></li>    -->
    <br><a href="asiseminars.asp" class="linkMed"><img src="../images/banner_seminars.gif" alt="Seminars from the CLI" border="0" WIDTH="200" HEIGHT="42"></a>
    <br><a href="../asi/instrument_overview.asp" class="linkMed"><img src="../images/banner_inventory.gif" alt="Learn about the ASI instruments and take one online" border="0" WIDTH="200" HEIGHT="42"></a>
    <br><a href="../articles/index_articles.asp" class="linkMed"><img src="../images/banner_articles.gif" alt="Read Published Atricles about Connective Leadership" border="0" WIDTH="200" HEIGHT="42"></a>
    <br><a href="../leadership/books.asp" class="linkMed"><img src="../images/banner_books.gif" alt="See Books relating to Connective Leadership" border="0" WIDTH="200" HEIGHT="42"></a></td>
  </tr>
  <tr>
    <td colspan="2">&nbsp;</td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer.asp'-->

</body>
</html>

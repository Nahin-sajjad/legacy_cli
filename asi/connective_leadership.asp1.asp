<%
	if application("siteDown") then Response.Redirect("index_down.asp")

	menuName = "app"
	
	pageTitle = "How the Model and Inventories can be used"
	basePageTitle = "<a href='instrument_applications.asp' class='linkHeading'>Applications:</a>&nbsp;"
		
	dim info(12)
	info(7) = "By using the Inventories in various combinations, individuals can examine the fit between:"
	info(8) = "Their own leadership profiles and the leadership expectations and reward structure of their organization;"
	info(9) = "Their view of themselves and other people's perceptions of them;"
	info(10) = "Their own leadership profile and those of their colleagues;"
	info(11) = "The leadership demands of any given task, project, or situation and the leadership capabilities that they and others bring to the table."
	info(8) = "<ul><li>" & info(8) & "</li><li>" & info(9) & "</li><li>" & info(10) & "</li><li>" & info(11) & "</li></ul>"' create ordered list
	
	pageIconHtml = "<img src='../images/system/icon_system_asi.gif' width='18' height='18' border='0'><img src='../images/system/icon_system_oasi.gif' width='18' height='18' border='0'><img src='../images/system/icon_system_asset.gif' width='18' height='18' border='0'>"

%>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<title><%=application("baseTitle")%>How the Model and Inventories have been used</title>
<!--#include virtual="/includes/stylesheet.asp" -->
</head>

<body>
<!--#include virtual="/includes/banner.asp" -->
    
    <div id="main_content">


<div id="center_content_fill_with_sidebar_full">
  <h1>Connective Leadership and Achieving Styles</h1>
<div style="float:left; width:350px; height:auto; border:1px #cccccc solid; background-color:#ffffff; padding:10px; margin-right:12px;"><img src="../images/connectivemodel.gif" width="350" height="350" /></div>
<p>Connective Leadership offers an important perspective   for bringing together diverse, even conflicting, groups that exist in an   interdependent environment. Achieving Styles are the nine underlying   behavioral strategies that individuals characteristically call upon to   achieve their goals.</p>
<p>The Connective Leadership/Achieving Styles Model   includes three sets of Achieving Styles: Direct, Instrumental, and   Relational. Each set comprises three individual styles, resulting in a   nine-fold repertoire.</p>
<p>&nbsp;</p>
<ul>
  <li><strong>Direct Set</strong> - People who prefer the direct set   of behavioral styles tend to confront their own tasks individually and   directly (hence the &quot;direct&quot; label). The three styles within the direct   set emphasize deriving intrinsic satisfaction from mastering the task,   outdoing others through competitive action, and using power to take   charge and coordinate everyone and everything. These are the styles most   closely linked to diversity and its various expressions of   individualism. </li>
  <li><strong>Relational Set</strong> - People who prefer to   work on group tasks or to help others attain their goals draw on   behaviors described in the relational set. The three relational styles   emphasize taking vicarious satisfaction from facilitating and observing   the accomplishments of others, as mentors do; taking a secondary or   contributory role to help others accomplish their tasks; and working in a   collaborative or team mode on a group task. </li>
  <li><strong>Instrumental Set</strong>- The instrumental set   reflects those behaviors described in the accompanying article as   &quot;denatured Machiavellianism.&quot; The political savvy embedded in the   instrumental styles helps to diminish the sparks created by the friction   among people and groups with different agendas. The three instrumental   styles emphasize using one's personal strengths to attract supporters,   creating and working through social networks and alliances, and   entrusting various aspects of one's vision to others. Individuals who   use themselves and others as instruments for accomplishing   organizational goals prefer the instrumental styles. </li>
</ul>
<p>No individual style is intrinsically better than any   other. Rather, the purpose of the Connective Leadership/Achieving Styles   Model is to identify leadership strategies based on Achieving Styles   and to call attention to the wide range of behaviors available to all   leaders. Those leaders who employ the broadest and most flexible   leadership repertoire are most likely to meet the complex challenges of   the Connective Era.</p>
<p>&nbsp;</p>
<p>&nbsp;</p>
</div>

        


    <div style=" clear:both;"></div>
    </div><!--end of main content-->
 

     <div id="footer">
    	<div class="footer_links"> 
        <a href="#">About us</a>
         <a href="#">Privacy policy</a> 
        <a href="#">Contact us</a></div>
    
    
  </div>  
 
   

</div> <!--end of main container-->
</body>
</html>

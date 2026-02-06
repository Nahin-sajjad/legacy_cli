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
    <div style="float:right; width:320px; height:auto; border:1px #cccccc solid; background-color:#ffffff; padding:10px; margin-left:12px;">
        	  <p align="justify" style="line-height:14px;">View the case studies below to see recent applications of the   Achieving Styles Inventories.</p>
    	  <ul>
            <li style="line-height:14px; padding-bottom:8px;"><a href="http://assess.connectiveleadership.com/asi/project_summary_hawaii_comm_college.pdf" target="_blank">Leadership Skill Development of   Vocational Training Faculty and Staff</a></li>
    	    <li style="line-height:14px; padding-bottom:8px;"><a href="http://assess.connectiveleadership.com/asi/project_summary_leadership_education.pdf" target="_blank">Leadership &amp; Organizational   Structures for Intercultural Education</a></li>
    	    <li style="line-height:14px;"><a href="http://assess.connectiveleadership.com/asi/project_summary_pbs_volunteer.pdf" target="_blank">Volunteer Leadership in a Public   Broadcasting Station</a></li>
  	    </ul>

    </div>
        <h1>Applications: How the Model and Inventories can be used</h1>
      <p><strong>By using the Inventories in various combinations, individuals can   examine the fit between:</strong></p>
    	  <ul>
    	    <li>Their own leadership profiles and the leadership expectations   and reward structure of their organization;</li>
    	    <li>Their view of   themselves and other people's perceptions of them;</li>
    	    <li>Their own   leadership profile and those of their colleagues;</li>
    	    <li>The leadership   demands of any given task, project, or situation and the leadership   capabilities that they and others bring to the table.</li>
  	    </ul>
    	  <p><strong>The Connective Leadership/Achieving Styles Model and Inventories can   be used to improve:</strong></p>
          <img src="http://assess.connectiveleadership.com/images/miniconnectivemodel.gif" style="float:left; padding-right:0px;" height="120" width="120" /><div style="float:left;">
    	  <ul>
            <li>An individual’s Connective Leadership capacity</li>
    	    
            <li>Individual and organizational fit and effectiveness</li>
    	    <li>Intra-organizational communication</li>
    	    <li>Organizational culture and merging cultures</li>
    	    <li>Diversity in an interdependent world</li>
    	    <li>Executive coaching</li>
    	    <li>“Hot Groups” </li>
    	    <li>Interpersonal and inter-group conflicts</li>
  	    </ul>
        </div>
    	  <p style="clear:left;">By aggregating the profiles of the               individuals in any group, the Inventory can provide a   Connective               Leadership Group Profile. Composite polar graphs can also be   developed to               display the profile of an entire group or any subgroup   (e.g., male,               female, senior or mid-level managers, etc.) within it.</p>
    	  <h1>Applications: How the Model and Inventories have   been used</h1>
   	  <p>The Achieving Styles associated with Connective Leadership are the   underlying, pragmatic behavioral strategies individuals use to achieve   personal and organizational goals. Developing access to the full   repertoire of Achieving Styles, as well as diagnosing the appropriate   combination of styles for specific circumstances, can spell the   difference between success and failure.</p>
    	  <p>The Connective Leadership Institute can help your group maximize their   Connective Leadership skills. A thorough understanding of Connective   Leadership and Achieving Styles, coupled with the administration of   instruments for measuring and analyzing organizational members'   Achieving Styles, will increase participants'effectiveness, and improve   organizational productivity.</p>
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

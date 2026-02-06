<%
	menuName = "asi"


	if application("siteDown") then Response.Redirect("index_down.asp")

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
<p><img src="../images/connectivemodel.gif" width="350" height="350" border="0" usemap="#Map2" style="float:right; border:1px solid #cccccc; margin-left:5px;" />
  <map name="Map2" id="Map2"><area shape="rect" coords="116,71,172,95" href="#VICARIOUS" alt="Vicarious Relational" /><area shape="rect" coords="57,120,135,145" href="#CONTRIBUTORY" alt="Contributory Relational" /><area shape="rect" coords="41,183,119,208" href="#COLLABORATIVE" alt="Collaborative Relational" /><area shape="rect" coords="85,233,143,258" href="#ENTRUSTING" alt="Entrusting Instrumental" /><area shape="rect" coords="149,251,200,278" href="#SOCIAL" alt="Social Instrumental" /><area shape="rect" coords="210,232,265,261" href="#PERSONAL" alt="Personal Instrumental" /><area shape="rect" coords="237,177,302,205" href="#POWER" alt="Power Direct" /><area shape="rect" coords="225,116,290,144" href="#COMPETITIVE" alt="Competetive Direct" />
    <area shape="rect" coords="178,68,235,97" href="#INTRINSIC" alt="Intrinsic Direct" />
  </map>
  Connective Leadership offers an important perspective   for bringing together diverse, even conflicting, groups that exist in an   interdependent environment. Achieving Styles are the nine underlying   behavioral strategies that individuals characteristically call upon to   achieve their goals.</p>
<p>The Connective Leadership/Achieving Styles Model   includes three sets of Achieving Styles: Direct, Instrumental, and   Relational. Each set comprises three individual styles, resulting in a   nine-fold repertoire.</p>
<ul>
  <li><strong>Direct Set</strong> - People who prefer the direct set   of behavioral styles tend to confront their own tasks individually and   directly (hence the &quot;direct&quot; label). The three styles within the direct   set emphasize deriving intrinsic satisfaction from mastering the task,   outdoing others through competitive action, and using power to take   charge and coordinate everyone and everything. These are the styles most   closely linked to diversity and its various expressions of   individualism. </li>
  <li><strong>Relational Set</strong> - People who prefer to   work on group tasks or to help others attain their goals draw on   behaviors described in the relational set. The three relational styles   emphasize taking vicarious satisfaction from facilitating and observing   the accomplishments of others, as mentors do; taking a secondary or   contributory role to help others accomplish their tasks; and working in a   collaborative or team mode on a group task. </li>
  <li><strong>Instrumental Set</strong>- The instrumental set   reflects those behaviors described in the accompanying article as   &quot;denatured Machiavellianism.&quot; The political savvy embedded in the   instrumental styles helps to diminish the sparks created by the friction   among people and groups with different agendas. The three instrumental   styles emphasize using one's personal strengths to attract supporters,   creating and working through social networks and alliances, and   entrusting various aspects of one's vision to others. Individuals who   use themselves and others as instruments for accomplishing   organizational goals prefer the instrumental styles. </li>
</ul>
<center></center>

<p style="clear:both">No individual style is intrinsically better than any   other. Rather, the purpose of the Connective Leadership/Achieving Styles   Model is to identify leadership strategies based on Achieving Styles   and to call attention to the wide range of behaviors available to all   leaders. Those leaders who employ the broadest and most flexible   leadership repertoire are most likely to meet the complex challenges of   the Connective Era.</p>
<p><strong><a name="INTRINSIC"></a>INTRINSIC DIRECT</strong><br />
  People who prefer this style are very self-motivated. They do not wait for others to help them. They look within themselves both for motivation and for standards of excellence. Even when others assure them that the job they have done is good enough, they are often dissatisfied, particularly if they do not feel they have given it their best shot. They enjoy the sense of autonomy that comes from not having to rely on others. Being in control of themselves and how they do the task gives them a sense of intellectual and creative freedom. They look within themselves for the resources to perform any given task. Tasks that represent a real challenge interest them regardless of whether or not they will receive any external reward. Doing a task well is reward enough for them. They know what needs to be done, and they usually can articulate that vision for others.</p>
<p><strong><a name="COMPETITIVE"></a>COMPETITIVE DIRECT</strong><br />
  People who prefer this style get tremendous satisfaction from performing a task better than anybody else. Being &quot;number one&quot; is what counts for them. Competition motivates them to do their best. It turns them on. Oftentimes, if a situation does not involve a competitive element, they lose interest. To avoid this, they frequently try to turn non-competitive situations into contests. If they do not come in first, they are disappointed, but not discouraged. They go back again and again, until they finally succeed.</p>
<p><strong><a name="POWER"></a>POWER DIRECT</strong><br />
  People who prefer this style like to be in charge of everything: the agenda, the task, events, people, and resources. Leadership positions attract them and give zest and meaning to their activities. They have much less interest in situations that require them to be a follower, since they usually feel that they can do better than the current leader. They are very good at coordinating and organizing people and events. They know how to commandeer resources and use them to take control and get things done. Most of the time, they understand and act upon the need for delegating tasks to others. When they delegate, however, they tend to keep control of the end result. Since they do not relinquish responsibility for the task, they tend to monitor the delegated activity rather closely.</p>
<p><strong><a name="PERSONAL"></a>PERSONAL INSTRUMENTAL</strong><br />
  People who prefer this style tend to rely on themselves, using their personality, intelligence, wit, humor, charm, personal appearance, family background, and previous achievements as instruments for further success. They enjoy public speaking and usually can convince others to help in their task. They have a flair for dramatic gestures and symbolism, selecting just the right symbol to convey the core meaning and importance of their task. Their knack for taking counter-intuitive, or unexpected, action takes both their supporters and opponents by surprise and captivates their imaginations. They have a highly-developed sense of timing. They know how to use ritual and costume to communicate their message. They are very persuasive and use well-honed negotiating skills to resolve conflicts.</p>
<p><strong><a name="SOCIAL"></a>SOCIAL INSTRUMENTAL</strong><br />
  People who prefer this style tend to accomplish things by involving other people whose special skills or experience are relevant to the task at hand. They like to do things through other people, and they always recognize the connections between people and tasks. They keep good mental notes about the specific talents, knowledge, and contacts of all their associates and easily link them to appropriate tasks. They have strong political and networking skills, which they call upon comfortably. They keep in touch with a large network of people, who feel remembered, liked, and ready to help them. They gladly put associates who need assistance in touch with just the right helper. They are more likely to pick up the telephone and call someone for information than to go to the library or database to dig it out for themselves. Their network is their database.</p>
<p><strong><a name="ENTRUSTING"></a>ENTRUSTING INSTRUMENTAL</strong><br />
  People who prefer this style tend to know how to make other people feel that they are counting on them. Their confidence in others makes them feel they can do the task, even if they have no specifically relevant experience. They entrust their goals and tasks to others and believe that those others can accomplish the task as well as, or even better than, they can on their own. When they entrust a task to an associate, they generally expect that person to come through with minimal supervision. Their entrusting style usually has the effect of empowering those on whom they rely, although, at the outset, the people they select may quietly wish for more explicit directions and advice. Nonetheless, people who prefer this style are very good at bringing out the best in others. In most cases, they simply expect everyone around them to help with their tasks. They engage in leadership through expectation. They are less concerned than the social achiever/leader about selecting just the right person for a specific task, because they simply believe that people will reach within themselves to live up to their high expectations.</p>
<p><strong><a name="COLLABORATIVE"></a>COLLABORATIVE RELATIONAL</strong><br />
  People who prefer this style enjoy accomplishing a task by doing it with others, from a single collaborator to a team. Faced with a task, their first response is to call on one or several others to participate in the project. They feel an added surge of enthusiasm and creativity when they do things with others. Working in isolation rarely turns them on, and they usually try to avoid it. People who prefer this style enjoy the camaraderie of working with others and feel devoted to the group and its goals. They are willing to do their portion of the work, but they also expect to receive their fair share of the prize. If the team does not succeed, they accept their proper measure of responsibility.</p>
<p><strong><a name="CONTRIBUTORY"></a>CONTRIBUTORY RELATIONAL</strong><br />
  People who prefer this style like to work behind the scenes to help others accomplish their tasks. They take satisfaction from doing their part well so that the other person or group is successful. They know that their contribution has made a difference to the other party's success, and this gives them a satisfying sense of accomplishment. They see themselves as a partner in the other person's task, but they also understand that the major accomplishment belongs to the other person. They are pleased to participate in important undertakings and often volunteer to help others whose goals they respect.</p>
<p><strong><a name="VICARIOUS"></a>VICARIOUS RELATIONAL</strong><br />
  People who prefer this style derive a real sense of accomplishment from the success of others with whom they identify. They know how to be a good mentor, offering encouragement and guidance to others. They are happy to support other individuals and groups with reassurance, direction, and praise, but they do not get into the act themselves. They feel very comfortable as a spectator or supporter of someone who is the main achiever, rather than as a direct participant in the task. Their sense of pride in the success of others is sufficient reward; they do not need to take credit for their accomplishments.
<h1>THE ACHIEVING STYLE INVENTORIES</h1>
  <p>The Connective Leadership Institute has developed three instruments for measuring Achieving Styles and Connective Leadership profiles. One for an individual's leadership repertoire, a second for measuring the leadership behaviors that an organization values and rewards, and a third instrument for evaluating a given situation, task, or project in terms of the Achieving Styles required for success:
  </p>
  <p> <strong>The L-BL Achieving Styles Individual Leadership Inventory (ASI):</strong><br />
  Measures nine categories of leadership behaviors that individuals use to accomplish their goals. Taken together, the nine categories constitute an individual's Connective Leadership Profile.<br />
  <strong>The L-BL Achieving Styles Organizational Inventory (OASI):</strong><br />
  Measures the leadership behaviors that an organization rewards. Used in conjunction with the ASI, the Organizational Inventory can determine the fit between an individual's leadership behavior and the leadership behavior valued and rewarded by a particular organization. The OASI also may be used as a measure of organizational culture by providing a picture of the degree to which the organization values the various behaviors that constitute Connective Leadership.<br />
  <strong>The Achieving Styles Situational Evaluation Technique (ASSET):</strong><br />
  Measures a specific task or project in terms of the Achieving Styles that are necessary for success. Used in conjunction with the ASI, ASSET can aid in the selection of the appropriate individuals to participate in any particular task or project.<br />
  <strong>The Achieving Styles 360° Feedback Inventory (ASI360):</strong><br />
  Measures the individual Achieving Styles Profile of a focal person and the perceptions of that focal person's Achieving Styles Profile as seen by relevant peers, colleagues, direct reports, supervisors, clients/customers, acquaintances, etc. The ASI360 is useful in executive and leadership coaching, as well as in conflict management situations.<br />
</p>
<p> <a href="/asi/instrument_overview.asp">Learn more about the inventories and how to take them online here.</a></p>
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

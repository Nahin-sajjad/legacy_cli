<%@ Language=VBScript %>
<%
Response.Status="301 Moved Permanently"
Response.AddHeader "Location","https://www.connectiveleadership.com/achieving-styles/"
%> 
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
<script src="http://ajax.googleapis.com/ajax/libs/jquery/1.6.2/jquery.min.js"></script>
<script src="/asi/asi_imagemap/jquery.imagemapster.min.js"></script>
<script type="text/javascript">
var INTRINSIC = "People who prefer this style are very self-motivated. They do not wait for others to help them. They look within themselves, both for motivation and for standards of excellence. Even when others assure them that the job they have done is good enough, they are often dissatisfied, particularly if they do not feel they have given it their best shot. They enjoy the sense of autonomy that comes from not having to rely on others. Being in control of themselves and how they do the task gives them a sense of intellectual and creative freedom. They look within themselves for the resources to perform any given task. Tasks that represent a real challenge interest them, regardless of whether or not they will receive any external reward. Doing a task well is reward enough for them. They know what needs to be done, and they usually can articulate that vision for others.";
var COMPETITIVE = "People who prefer this style get great satisfaction from performing a task better than anybody else. Being “number one” is what counts for them. Competition motivates them to do their best. It turns them on. Oftentimes, if a situation does not involve a competitive element, they lose interest. To avoid this, they frequently turn non-competitive situations into contests. If they do not come in first, they are disappointed, but not discouraged. They go back again and again, until they finally succeed.";
var POWER = "People who prefer this style like to be in charge of everything: the agenda, the task, events, people, and resources. Leadership positions attract them and give zest and meaning to their activities. They have much less interest in situations that require them to be a follower, since they usually feel that they can do better than the current leader. They are very good at coordinating and organizing people and events. They know how to commandeer resources and use them to take charge and get things done. Most of the time, they understand and act upon the need for delegating tasks to others. When they delegate, however, they tend to keep control of the end result. Since they do not relinquish responsibility for the task, they tend to monitor the delegated activity rather closely.";
var PERSONAL = "People who prefer this style tend to use their personality, intelligence, wit, humor, charm, personal appearance, family background, and previous achievements as instruments for further success. Their charm usually convinces others to help in their task. They have a flair for public speaking, dramatic gestures, symbolism, timing, and costume, selecting just the right symbols and presentation of self to convey the core meaning and importance of their task. Their knack for making counter-intuitive, or unexpected, gestures takes both their supporters and opponents by surprise, often overriding others’ rational resistance and zeroing in on their emotions. People who prefer the Personal Instrumental Style are often perceived as charismatic because their personal charm and wit attract others to their cause. Usually, they are very persuasive, using well-honed negotiating and mediating skills to resolve conflicts.";
var SOCIAL = "People who prefer this style tend to accomplish things by involving other people whose special skills or experience are relevant to the task at hand. They like to do things through other people, and they always recognize the connections between people and tasks. They keep good mental notes about the specific talents, knowledge, and contacts of everyone they meet and easily link them to appropriate tasks. They have strong political and networking skills, which they call upon comfortably. They keep in touch with a large network of people, who feel remembered, liked, and ready to help them. They gladly put associates who need assistance in touch with just the right helper. They are more likely to pick up the telephone and call someone for information than to go to the library or database to dig it out for themselves. Their network is their database.";
var ENTRUSTING = "People who prefer this style tend to know how to make other people feel that they are counting on them. Their confidence in others makes those selected feel they can do the task, even if they have no specifically relevant experience. People who prefer the Entrusting Instrumental Style entrust their goals and tasks to others and believe that those others can accomplish the task as well as, or even better than, they can on their own. When they entrust a task to an associate, they generally expect that person to come through with minimal supervision. Their entrusting behavior usually has the effect of empowering those on whom they rely, although, at the outset, the people they select may quietly wish for more explicit directions and advice. Nonetheless, people who prefer this style excel at bringing out the best in others. In most cases, they simply expect everyone around them to help with their tasks. They engage in “leadership by expectation” They are less concerned than the Social Instrumental achiever/leader with selecting just the right person for a specific task, because they believe that people will reach within themselves to live up to their high expectations.";
var COLLABORATIVE = "People who prefer this style enjoy accomplishing a task by doing it with others, from a single collaborator to a team. Faced with a task, their first response is to call upon one or several others to participate in the project. They feel an added surge of enthusiasm and creativity when they do things with others. Working in isolation rarely turns them on, and they usually try to avoid it. People who prefer this style enjoy the camaraderie of working with others and feel devoted to the group and its goals. They are willing to do their portion of the work, but they also expect to receive their fair share of the prize. If the team does not succeed, they stalwartly accept their proper measure of responsibility.";
var CONTRIBUTORY = "People who prefer this style like to work behind the scenes to help others accomplish their tasks. They take satisfaction from doing their part well so that the “front” person or group is successful. They know that their contribution has made a difference to the other party's success, and this gives them a satisfying sense of accomplishment. They see themselves as a partner in the other person's task, but they also understand that the major accomplishment belongs to the other person. They are pleased to participate in important undertakings and often volunteer to help others whose goals they respect.";
var VICARIOUS = "People who prefer this style derive a real sense of accomplishment from the success of others with whom they identify. They know how to be a good mentor, offering encouragement and guidance to others. They are happy to support other individuals and groups with reassurance, direction, and praise, but they do not get into the act themselves, even behind the scenes. They feel very comfortable as spectators or supporters of others who are the main achievers, rather than as a direct participant in the task. Their sense of pride in the success of others is sufficient reward; they do not need to take credit for their accomplishments.";
</script> 
<style>
#instrumental_set{
width:262px;
float:left;
clear:none;

background: #ff0509; /* Old browsers */
/* IE9 SVG, needs conditional override of 'filter' to 'none' */
background: url(data:image/svg+xml;base64,PD94bWwgdmVyc2lvbj0iMS4wIiA/Pgo8c3ZnIHhtbG5zPSJodHRwOi8vd3d3LnczLm9yZy8yMDAwL3N2ZyIgd2lkdGg9IjEwMCUiIGhlaWdodD0iMTAwJSIgdmlld0JveD0iMCAwIDEgMSIgcHJlc2VydmVBc3BlY3RSYXRpbz0ibm9uZSI+CiAgPGxpbmVhckdyYWRpZW50IGlkPSJncmFkLXVjZ2ctZ2VuZXJhdGVkIiBncmFkaWVudFVuaXRzPSJ1c2VyU3BhY2VPblVzZSIgeDE9IjAlIiB5MT0iMCUiIHgyPSIwJSIgeTI9IjEwMCUiPgogICAgPHN0b3Agb2Zmc2V0PSIwJSIgc3RvcC1jb2xvcj0iI2ZmMDUwOSIgc3RvcC1vcGFjaXR5PSIxIi8+CiAgICA8c3RvcCBvZmZzZXQ9IjQ0JSIgc3RvcC1jb2xvcj0iI2JmMDMwNiIgc3RvcC1vcGFjaXR5PSIxIi8+CiAgICA8c3RvcCBvZmZzZXQ9IjEwMCUiIHN0b3AtY29sb3I9IiM2ZDAwMTkiIHN0b3Atb3BhY2l0eT0iMSIvPgogIDwvbGluZWFyR3JhZGllbnQ+CiAgPHJlY3QgeD0iMCIgeT0iMCIgd2lkdGg9IjEiIGhlaWdodD0iMSIgZmlsbD0idXJsKCNncmFkLXVjZ2ctZ2VuZXJhdGVkKSIgLz4KPC9zdmc+);
background: -moz-linear-gradient(top,  #ff0509 0%, #bf0306 44%, #6d0019 100%); /* FF3.6+ */
background: -webkit-gradient(linear, left top, left bottom, color-stop(0%,#ff0509), color-stop(44%,#bf0306), color-stop(100%,#6d0019)); /* Chrome,Safari4+ */
background: -webkit-linear-gradient(top,  #ff0509 0%,#bf0306 44%,#6d0019 100%); /* Chrome10+,Safari5.1+ */
background: -o-linear-gradient(top,  #ff0509 0%,#bf0306 44%,#6d0019 100%); /* Opera 11.10+ */
background: -ms-linear-gradient(top,  #ff0509 0%,#bf0306 44%,#6d0019 100%); /* IE10+ */
background: linear-gradient(to bottom,  #ff0509 0%,#bf0306 44%,#6d0019 100%); /* W3C */
filter: progid:DXImageTransform.Microsoft.gradient( startColorstr='#ff0509', endColorstr='#6d0019',GradientType=0 ); /* IE6-8 */
}
#relational_set{
	width:262px;
	float:left;
	clear:none;
	margin-right:24px;	
	background: #1505ff; /* Old browsers */
/* IE9 SVG, needs conditional override of 'filter' to 'none' */
background: url(data:image/svg+xml;base64,PD94bWwgdmVyc2lvbj0iMS4wIiA/Pgo8c3ZnIHhtbG5zPSJodHRwOi8vd3d3LnczLm9yZy8yMDAwL3N2ZyIgd2lkdGg9IjEwMCUiIGhlaWdodD0iMTAwJSIgdmlld0JveD0iMCAwIDEgMSIgcHJlc2VydmVBc3BlY3RSYXRpbz0ibm9uZSI+CiAgPGxpbmVhckdyYWRpZW50IGlkPSJncmFkLXVjZ2ctZ2VuZXJhdGVkIiBncmFkaWVudFVuaXRzPSJ1c2VyU3BhY2VPblVzZSIgeDE9IjAlIiB5MT0iMCUiIHgyPSIwJSIgeTI9IjEwMCUiPgogICAgPHN0b3Agb2Zmc2V0PSIwJSIgc3RvcC1jb2xvcj0iIzE1MDVmZiIgc3RvcC1vcGFjaXR5PSIxIi8+CiAgICA8c3RvcCBvZmZzZXQ9IjQ0JSIgc3RvcC1jb2xvcj0iIzAzMDZiNSIgc3RvcC1vcGFjaXR5PSIxIi8+CiAgICA8c3RvcCBvZmZzZXQ9IjEwMCUiIHN0b3AtY29sb3I9IiMwMDBjOTMiIHN0b3Atb3BhY2l0eT0iMSIvPgogIDwvbGluZWFyR3JhZGllbnQ+CiAgPHJlY3QgeD0iMCIgeT0iMCIgd2lkdGg9IjEiIGhlaWdodD0iMSIgZmlsbD0idXJsKCNncmFkLXVjZ2ctZ2VuZXJhdGVkKSIgLz4KPC9zdmc+);
background: -moz-linear-gradient(top,  #1505ff 0%, #0306b5 44%, #000c93 100%); /* FF3.6+ */
background: -webkit-gradient(linear, left top, left bottom, color-stop(0%,#1505ff), color-stop(44%,#0306b5), color-stop(100%,#000c93)); /* Chrome,Safari4+ */
background: -webkit-linear-gradient(top,  #1505ff 0%,#0306b5 44%,#000c93 100%); /* Chrome10+,Safari5.1+ */
background: -o-linear-gradient(top,  #1505ff 0%,#0306b5 44%,#000c93 100%); /* Opera 11.10+ */
background: -ms-linear-gradient(top,  #1505ff 0%,#0306b5 44%,#000c93 100%); /* IE10+ */
background: linear-gradient(to bottom,  #1505ff 0%,#0306b5 44%,#000c93 100%); /* W3C */
filter: progid:DXImageTransform.Microsoft.gradient( startColorstr='#1505ff', endColorstr='#000c93',GradientType=0 ); /* IE6-8 */
}
#direct_set{
	width:262px;
	float:left;
	clear:none;
	margin-right:24px;

background: #ffff05; /* Old browsers */
/* IE9 SVG, needs conditional override of 'filter' to 'none' */
background: url(data:image/svg+xml;base64,PD94bWwgdmVyc2lvbj0iMS4wIiA/Pgo8c3ZnIHhtbG5zPSJodHRwOi8vd3d3LnczLm9yZy8yMDAwL3N2ZyIgd2lkdGg9IjEwMCUiIGhlaWdodD0iMTAwJSIgdmlld0JveD0iMCAwIDEgMSIgcHJlc2VydmVBc3BlY3RSYXRpbz0ibm9uZSI+CiAgPGxpbmVhckdyYWRpZW50IGlkPSJncmFkLXVjZ2ctZ2VuZXJhdGVkIiBncmFkaWVudFVuaXRzPSJ1c2VyU3BhY2VPblVzZSIgeDE9IjAlIiB5MT0iMCUiIHgyPSIwJSIgeTI9IjEwMCUiPgogICAgPHN0b3Agb2Zmc2V0PSIwJSIgc3RvcC1jb2xvcj0iI2ZmZmYwNSIgc3RvcC1vcGFjaXR5PSIxIi8+CiAgICA8c3RvcCBvZmZzZXQ9IjQ0JSIgc3RvcC1jb2xvcj0iI2M5YzIwNCIgc3RvcC1vcGFjaXR5PSIxIi8+CiAgICA8c3RvcCBvZmZzZXQ9IjEwMCUiIHN0b3AtY29sb3I9IiM3ZDg0MDAiIHN0b3Atb3BhY2l0eT0iMSIvPgogIDwvbGluZWFyR3JhZGllbnQ+CiAgPHJlY3QgeD0iMCIgeT0iMCIgd2lkdGg9IjEiIGhlaWdodD0iMSIgZmlsbD0idXJsKCNncmFkLXVjZ2ctZ2VuZXJhdGVkKSIgLz4KPC9zdmc+);
background: -moz-linear-gradient(top,  #ffff05 0%, #c9c204 44%, #7d8400 100%); /* FF3.6+ */
background: -webkit-gradient(linear, left top, left bottom, color-stop(0%,#ffff05), color-stop(44%,#c9c204), color-stop(100%,#7d8400)); /* Chrome,Safari4+ */
background: -webkit-linear-gradient(top,  #ffff05 0%,#c9c204 44%,#7d8400 100%); /* Chrome10+,Safari5.1+ */
background: -o-linear-gradient(top,  #ffff05 0%,#c9c204 44%,#7d8400 100%); /* Opera 11.10+ */
background: -ms-linear-gradient(top,  #ffff05 0%,#c9c204 44%,#7d8400 100%); /* IE10+ */
background: linear-gradient(to bottom,  #ffff05 0%,#c9c204 44%,#7d8400 100%); /* W3C */
filter: progid:DXImageTransform.Microsoft.gradient( startColorstr='#ffff05', endColorstr='#7d8400',GradientType=0 ); /* IE6-8 */

}
#style_inset{
	background-color:#fff;
	padding:5px;
-webkit-box-shadow: inset 0px 0px 2px 2px #999999;
        
        box-shadow: inset 0px 0px 2px 2px #999999;
		
		}
</style>
</head>

<body>
<!--#include virtual="/includes/banner.asp" -->
    
    <div id="main_content">


<div id="center_content_fill_with_sidebar_full">
  <h1 style="float:left;">Achieving Styles&trade;</h1>
<div style="float:left; width:300px; clear:both;"><p>Connective Leadership&trade; offers an important perspective   for bringing together diverse, even conflicting, groups that exist in an   interdependent environment.<strong> Achieving Styles&trade; are the nine underlying   behavioral strategies that individuals characteristically call upon to   achieve their goals</strong>.</p>
  <p>The Connective Leadership&trade;/Achieving Styles&trade; Model   includes three sets of Achieving Styles&trade;: Direct, Instrumental, and   Relational. Each set comprises three individual styles, resulting in a   nine-fold repertoire.</p>
  <p><span style="clear:both">No individual style is intrinsically better than any   other. Rather, the purpose of the Connective Leadership&trade;/Achieving Styles&trade;   Model is to identify leadership strategies based on Achieving Styles&trade;   and to call attention to the wide range of behaviors available to all   leaders. Those leaders who employ the broadest and most flexible   leadership repertoire are most likely to meet the complex challenges of   the Connective Era.</span></p>
</div>
<div style="float:right; clear:none;">
  <img src="/images/interactive_asi_model/spiky_stock_500w.png" width="500" height="499" id="spiky" usemap="#spiky-map" style="border:1px solid #cccccc; margin-left:5px; padding:5px; background-color:#fff;" border="0" />
  <script>
$(document).ready(function ()
{

 var inArea,
            map = $('#spiky'),
            captions = {
                intrinsic: ["Intrinsic Direct", INTRINSIC],
                vicarious: ["Vicarious Relational", VICARIOUS],
                contributory: ["Contributory Relational", CONTRIBUTORY],
                competitive: ["Competitive Direct", COMPETITIVE],
                collaborative: ["Collaborative Relational", COLLABORATIVE],
                entrusting: ["Entrusting Instrumental", ENTRUSTING],
                social: ["Social Instrumental", SOCIAL],
                personal: ["Personal Instrumental", PERSONAL],
                power: ["Power Direct", POWER],
					
            },
            single_opts = {
				fill : true,
				altImage : '/asi/asi_imagemap/spiky_color_500w.png',
                fillOpacity: 1,
                stroke: false,
                strokeColor: 'ff0000',
				singleSelect : true,
                strokeWidth: 2
            },
            all_opts = {
                fillColor: 'ffffff',
                fillOpacity: 0,
                stroke: false,
                strokeWidth: 2,
                strokeColor: 'ffffff'
            },
            initial_opts = {
                mapKey: 'data-name',
                isSelectable: true,
                onMouseover: function (data) {
                    inArea = true;
                    $('#beatles-caption-header').text(captions[data.key][0]);
                    $('#beatles-caption-text').text(captions[data.key][1]);
                    $('#beatles-caption').show();
                },
//                onMouseout: function (data) {
//                   inArea = false;
//                   $('#beatles-caption').hide();
//                }
            };
        opts = $.extend({}, all_opts, initial_opts, single_opts);


        // Bind to the image 'mouseover' and 'mouseout' events to activate or deactivate ALL the areas, like the
        // original demo. Check whether an area has been activated with "inArea" - IE<9 fires "onmouseover" 
        // again for the image when entering an area, so all areas would stay highlighted when entering
        // a specific area in those browsers otherwise. It makes no difference for other browsers.

        map.mapster('unbind')
            .mapster(opts)
            .bind('mouseover', function () {
                if (!inArea) {
                    map.mapster('set_options', all_opts)
                       .mapster('set', true, 'all')
                       .mapster('set_options', single_opts);
                }
            }).bind('mouseout', function () {
                if (!inArea) {
                    map.mapster('set', false, 'all');
                }
            });
            });

</script>
  <map name="spiky-map"><area shape="poly" data-name="personal,all" coords="390,335,388,418,310,407,280,331,299,321,312,308,321,295" href="#" />
    <area shape="poly" data-name="intrinsic,all" coords="354,121,321,43,248,87,249,156,256,160,279,168,291,177,305,177" href="#"/>
    <area shape="poly" data-name="vicarious,all" coords="245,160,244,83,173,43,142,119,190,179,216,165,229,163" href="#"/>
    <area shape="poly" data-name="competitive,all" coords="309,182,355,126,438,142,412,219,335,233,323,207" href="#" />
    <area shape="poly" data-name="contributory,all" coords="139,124,190,179,173,196,167,212,158,231,82,219,59,142" href="#" />
    <area shape="poly" data-name="collaborative,all" coords="84,223,33,288,103,332,169,294,161,276,155,254,154,235" href="#" />
    <area shape="poly" data-name="entrusting,all" coords="216,331,187,407,108,417,106,336,173,297,182,308,200,323" href="#" />
    <area shape="poly" data-name="social,all" coords="273,333,302,408,248,468,193,409,222,334,242,338,268,332" href="#" />
    
    <area shape="poly" data-name="power,all" coords="334,238,412,225,463,289,396,331,322,290,329,278,332,263,335,247" href="#" />
  </map>

  

</div>  
<div id="beatles-caption" class="master_div" style="width: 880px; float:right; clear:both; margin-top:20px;">
     <div id="beatles-caption-header" style="font-style: italic; font-weight: bold; margin-bottom: 12px;">
       <h1>Hover your mouse over the image above to explore each style</h1>
       <h1>&nbsp;</h1>
     </div>
     <div id="beatles-caption-text"></div>

  </div>     

<div style="clear:both; float:left">
<div class="master_div" id="direct_set">
	<div id="style_inset">
<strong>Direct Set</strong> - People who prefer the direct set   of behavioral styles tend to confront their own tasks individually and   directly (hence the &quot;direct&quot; label). The three styles within the direct   set emphasize deriving intrinsic satisfaction from mastering the task,   outdoing others through competitive action, and using power to take   charge and coordinate everyone and everything. These are the styles most   closely linked to diversity and its various expressions of   individualism.
</div></div>
<div class="master_div" id="relational_set">
	<div id="style_inset">
	<strong>Relational Set</strong> - People who prefer to   work on group tasks or to help others attain their goals draw on   behaviors described in the relational set. The three relational styles   emphasize taking vicarious satisfaction from facilitating and observing   the accomplishments of others, as mentors do; taking a secondary or   contributory role to help others accomplish their tasks; and working in a   collaborative or team mode on a group task.
</div></div>
<div class="master_div" id="instrumental_set">
	<div id="style_inset">
	<strong>Instrumental Set</strong>- The instrumental set   reflects those behaviors described in the accompanying article as   &quot;denatured Machiavellianism.&quot; The political savvy embedded in the   instrumental styles helps to diminish the sparks created by the friction   among people and groups with different agendas. The three instrumental   styles emphasize using one's personal strengths to attract supporters,   creating and working through social networks and alliances, and   entrusting various aspects of one's vision to others. Individuals who   use themselves and others as instruments for accomplishing   organizational goals prefer the instrumental styles.
</div></div>
<center></center>
<div style="clear:both;"></div>

<p><strong><a name="INTRINSIC"></a>INTRINSIC DIRECT</strong><br />
<script>
document.write(INTRINSIC);
</script>
</p>
<p><strong><a name="COMPETITIVE"></a>COMPETITIVE DIRECT</strong><br />
<script>
document.write(COMPETITIVE);
</script>
<p><strong><a name="POWER"></a>POWER DIRECT</strong><br />
<script>
document.write(POWER);
</script>
<p><strong><a name="PERSONAL"></a>PERSONAL INSTRUMENTAL</strong><br />
<script>
document.write(PERSONAL);
</script>
<p><strong><a name="SOCIAL"></a>SOCIAL INSTRUMENTAL</strong><br />
<script>
document.write(SOCIAL);
</script>
<p><strong><a name="ENTRUSTING"></a>ENTRUSTING INSTRUMENTAL</strong><br />
<script>
document.write(ENTRUSTING);
</script>
<p><strong><a name="COLLABORATIVE"></a>COLLABORATIVE RELATIONAL</strong><br />
<script>
document.write(COLLABORATIVE);
</script>
<p><strong><a name="CONTRIBUTORY"></a>CONTRIBUTORY RELATIONAL</strong><br />
<script>
document.write(CONTRIBUTORY);
</script>
<p><strong><a name="VICARIOUS"></a>VICARIOUS RELATIONAL</strong><br />
<script>
document.write(VICARIOUS);
</script>
<h1>THE SEVEN Achieving Styles&trade; ASSESSMENTS</h1>
  <p>The Connective Leadership  Institute has developed seven instruments, or assessments, for measuring Achieving Styles&trade;, the  underlying 9-factor behavioral repertoire of Connective Leadership&trade;. </p>
  <ul>
    <li>The <em>L-BL Achieving Styles&trade;  Inventory </em>(ASI) measures an  individual's behavioral leadership repertoire; </li>
    <li>The <em>L-BL</em> <em>Organizational Achieving Styles&trade; Inventory  (OASI)</em> measures the leadership behaviors that an organization values and  rewards;<ul>
      <li>(The ASI  and the OASI measure the same behavioral dimensions and, thus, can be used to  examine the fit between an individual and an organization using identical  behavioral categories.)</li>
      
    </ul>
    </li>
  <li> The <em>Achieving Styles&trade;  Situational Evaluation Technique (ASSET</em>) evaluates a task or position in terms of the  Achieving Styles&trade; required for success and then matches to 
        that profile selected candidates, in rank  order from best to least fit.</li>
  <li>The <em>Achieving Styles&trade; 360° (ASI 360°)</em>  measures perceptions  that relevant other individuals have of a focal person's  leadership behavior.</li>
  </ul>
  In addition, there are three <em>Aspirational  Achieving Styles&trade; Assessments</em>: one each for the individual inventory (Aspirational  ASI), the organizational inventory (Aspirational OASI), and the ASI 360°  inventory (Aspirational ASI 360°). The three <em>Aspirational Achieving Styles&trade; Assessments</em> are designed to be used  in conjunction with the ASI, OASI, and ASI 360°, respectively, to establish a  future desired state, along with a strategy for achieving it.

  <p><a href="/asi/inventories/instrument_overview.asp">Learn more about the Assessments and how to take them online here.</a><br />
</p>
<p>&nbsp;</p>
</div></div>

        


    <div style=" clear:both;"></div>
    </div><!--end of main content-->
 

<!--#include virtual="/includes/cli_footer.asp" -->
    
    
 
   

</div> <!--end of main container-->
</body>
</html>

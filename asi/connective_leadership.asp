<%@ Language=VBScript %>
<%
Response.Status="301 Moved Permanently"
Response.AddHeader "Location","https://www.connectiveleadership.com/connective-leadership/"
%> 
<%
	menuName = "conlead"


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
var INTRINSIC = "People who prefer this style are very self-motivated. They do not wait for others to help them. They look within themselves both for motivation and for standards of excellence. Even when others assure them that the job they have done is good enough, they are often dissatisfied, particularly if they do not feel they have given it their best shot. They enjoy the sense of autonomy that comes from not having to rely on others. Being in control of themselves and how they do the task gives them a sense of intellectual and creative freedom. They look within themselves for the resources to perform any given task. Tasks that represent a real challenge interest them regardless of whether or not they will receive any external reward. Doing a task well is reward enough for them. They know what needs to be done, and they usually can articulate that vision for others.";
var COMPETITIVE = "People who prefer this style get great satisfaction from performing a task better than anybody else. Being “number one” is what counts for them. Competition motivates them to do their best. It turns them on. Oftentimes, if a situation does not involve a competitive element, they lose interest. To avoid this, they frequently turn non-competitive situations into contests. If they do not come in first, they are disappointed, but not discouraged. They go back again and again, until they finally succeed.";
var POWER = "People who prefer this style like to be in charge of everything: the agenda, the task, events, people, and resources. Leadership positions attract them and give zest and meaning to their activities. They have much less interest in situations that require them to be a follower, since they usually feel that they can do better than the current leader. They are very good at coordinating and organizing people and events. They know how to commandeer resources and use them to take charge and get things done. Most of the time, they understand and act upon the need for delegating tasks to others. When they delegate, however, they tend to keep control of the end result. Since they do not relinquish responsibility for the task, they tend to monitor the delegated activity rather closely.";
var PERSONAL = "People who prefer this style tend to rely on themselves, using their personality, intelligence, wit, humor, charm, personal appearance, family background, and previous achievements as instruments for further success. They enjoy public speaking and usually can convince others to help in their task. They have a flair for dramatic gestures, symbolism, timing, and costume, selecting just the right symbols and presentation of self to convey the core meaning and importance of their task. Their knack for making counter-intuitive, or unexpected, gestures takes both their supporters and opponents by surprise, often overriding others’ rational resistance and zeroing in on their emotional response. People who prefer the Personal Instrumental Style are often perceived as charismatic because their personal charm and wit attract others to their cause. Usually, they are very persuasive, using well-honed negotiating skills to resolve conflicts.";
var SOCIAL = "People who prefer this style tend to accomplish things by involving other people whose special skills or experience are relevant to the task at hand. They like to do things through other people, and they always recognize the connections between people and tasks. They keep good mental notes about the specific talents, knowledge, and contacts of everyone they meet and easily link them to appropriate tasks. They have strong political and networking skills, which they call upon comfortably. They keep in touch with a large network of people, who feel remembered, liked, and ready to help them. They gladly put associates who need assistance in touch with just the right helper. They are more likely to pick up the telephone and call someone for information than to go to the library or database to dig it out for themselves. Their network is their database.";
var ENTRUSTING = "People who prefer this style tend to know how to make other people feel that they are counting on them. Their confidence in others makes those selected feel they can do the task, even if they have no specifically relevant experience. People who prefer the Entrusting Instrumental Style entrust their goals and tasks to others and believe that those others can accomplish the task as well as, or even better than, they can on their own. When they entrust a task to an associate, they generally expect that person to come through with minimal supervision. Their entrusting behavior usually has the effect of empowering those on whom they rely, although, at the outset, the people they select may quietly wish for more explicit directions and advice. Nonetheless, people who prefer this style excel at bringing out the best in others. In most cases, they simply expect everyone around them to help with their tasks. They engage in “leadership through expectation” They are less concerned than the Social Instrumental achiever/leader with selecting just the right person for a specific task, because they believe that people will reach within themselves to live up to their high expectations.";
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
  <h1 style="float:left;">Connective Leadership&trade;</h1>
  <p>&nbsp;</p>
  <a href="http://assess.connectiveleadership.com/asi/books/book_connective_edge.asp"><img src="/images/books/connective_leadership_large.jpg" width="260" height="400" style="float:right; margin-left:10px; background-color:#fff" /></a>
  <p><strong>The Connective Leadership&trade;/Achieving Styles&trade; Model</strong></p>
    <p>The Connective Leadership&trade; Model represents a  leadership&nbsp;model&nbsp;designed for the current Connective Era, an era  marked by the tensions between interdependence and diversity.<sup><a href="#footnote1">1</a></sup> The Connective  Era calls for new leadership strategies to enable&nbsp;individuals and groups with  diverse – and potentially conflicting - backgrounds, talents, and agendas to  live and work together productively, creatively, and harmoniously&nbsp;for  their mutual benefit.</p>
    <p>In  the Connective Era, technology, exemplified by the internet, continues to  expose and intensify the connections between&nbsp;everyone and everything. These  tight and tightening connections result in&nbsp;interdependence, best served by  collaboration and other forms of joint action. In this&nbsp;challenging&nbsp;environment,  leaders who can identify the mutual concerns and needs of diverse groups – no  matter how&nbsp;seemingly&nbsp;limited&nbsp;– can help them to build bonds of  understanding and initiate productive collaborative&nbsp;enterprises.</p>
    <p>Connective  leaders bring precisely these leadership strengths to the table. They have the  insight and skills to help divergent, even adversarial, individuals and groups  come together initially around limited areas of mutuality. Then, gradually,  they encourage these cautious collaborators to broaden the scope of their&nbsp;shared&nbsp;concerns  to address more complex, even contentious, issues.</p>
    <p>Connective  leaders plant and nourish the seeds of understanding among their constituents,  using a nine-fold repertoire of behavioral strategies. We call these behavioral  strategies &ldquo;Achieving Styles&trade;&rdquo; to draw attention not to past achievements, but  to the on-going process and the different ways in which individuals accomplish  their tasks (Lipman-Blumen, Handley-Isaksen, and Leavitt, 1983).<sup><a href="#footnote2">2</a></sup>&nbsp;More  specifically, Achieving Styles&trade; are those learned, characteristic behaviors that  we&nbsp;all&nbsp;call upon repeatedly to achieve our goals.</p>
    <p>Reinforced  by past successes, most individuals tend to rely upon a limited set of  comfortable, &ldquo;no fail&rdquo; Achieving Styles&trade;. By contrast, connective leaders  routinely draw upon the entire nine-fold behavioral repertoire that the Achieving Styles&trade; Model delineates. Guided by situational cues, connective leaders select  the most appropriate combination of behavioral strategies to achieve the  particular goal on which they are&nbsp;currently&nbsp;focused.</p>
    <div style="border-top:1px solid #999;">
  <p>Footnotes:</p>
<ol>
  <li><a name="footnote1" id="footnote1"></a>Lipman-Blumen, J.  (2000).&nbsp;<em>Connective Leadership: Managing in a Changing World</em>. (New  York: Oxford University Press).</li>
  <li><a name="footnote2" id="footnote2"></a>Lipman-Blumen, J.,  Handley-Isaksen, A., Leavitt, H. J. (1983). &ldquo;Achieving Styles in Men and Women:  A Model, an Instrument, and Some Findings.&rdquo; In Janet T. Spence (Ed.),&nbsp;<em>Achievement  and Achievement Motives: Psychological and Sociological Approaches</em>,  pp.147-204. (San Francisco: W. H. Freeman and Company).</li>
</ol>
</div>
  <div style="float:right; clear:none;"><script>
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

</script></div>
</div>

        


    <div style=" clear:both;"></div>
    </div><!--end of main content-->
 

<!--#include virtual="/includes/cli_footer.asp" -->
    
    
 
   

</div> <!--end of main container-->
</body>
</html>

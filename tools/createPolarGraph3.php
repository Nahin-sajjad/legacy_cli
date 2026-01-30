<?PHP
//jw - 2014
//creates and outputs polar image graph and overlays along with supportive text and scores

 error_reporting(E_ALL);
 ini_set('display_errors', 1);
// bool imagearc ( resource $image, int $cx, int $cy, int $width, int $height, int $start, int $end, int $color )
// imagearc() draws an arc of circle centered at the given coordinates.
//Parameters
//  image
//    An image resource, returned by one of the image creation functions, such as imagecreatetruecolor().
//  cx
//    x-coordinate of the center.
//  cy
//    y-coordinate of the center.
//  width
//    The arc width.
//  height
//    The arc height.
//  start
//    The arc start angle, in degrees.
//  end
//    The arc end angle, in degrees. 0° is located at the three-o'clock position, and the arc is drawn clockwise.
//  color
//    A color identifier created with imagecolorallocate().

//resource imagecreate ( int $width , int $height )
//Parameters
//  width
//    image width
//  height
//    image height

//bool imageline ( resource $image , int $x1 , int $y1 , int $x2 , int $y2 , int $color )
//Draws a line between the two given points.
//Parameters
//  image
//    An image resource
//  x1
//    x-coordinate for first point.
//  y1
//    y-coordinate for first point.
//  x2
//    x-coordinate for second point.
//  y2
//    y-coordinate for second point.
//  color
//    The line color. A color identifier created with imagecolorallocate().

//bool imagefilledpolygon ( resource $image , array $points , int $num_points , int $color )
//imagefilledpolygon() creates a filled polygon in the given image.
//Parameters
//  image
//    An image resource, returned by one of the image creation functions, such as imagecreatetruecolor().
//  points
//    An array containing the x and y coordinates of the polygons vertices consecutively.
//  num_points
//    Total number of vertices, which must be at least 3.
//  color
//    A color identifier created with imagecolorallocate().
//imagepolygon($im, $points, $num_of_points, $colour);
//	draw out an empty polygon

//bool imagepolygon  ( resource $image , array $points , int $num_points , int $color )
//draw out an empty polygon

//bool imagestring ( resource $image , int $font , int $x , int $y , string $string , int $color )
//Draws a string at the given coordinates.
//Parameters
//  image
//    An image resource, returned by one of the image creation functions, such as imagecreatetruecolor().
//  font
//    Can be 1, 2, 3, 4, 5 for built-in fonts in latin2 encoding (where higher numbers corresponding to larger fonts) or any of your own font identifiers registered with imageloadfont().
//  x
//    x-coordinate of the upper left corner.
//  y
//    y-coordinate of the upper left corner.
//  string
//    The string to be written.
//  color
//    A color identifier created with imagecolorallocate().

//int imageloadfont ( string $file )
//imageloadfont() loads a user-defined bitmap and returns its identifier.
//$font = imageloadfont('./04b.gdf');
//int imagefontwidth ( int $font )
//font can be 1, 2, 3, 4, 5 for built-in fonts in latin2 encoding (where higher numbers corresponding to larger fonts) or any of your own font identifiers registered with imageloadfont().
//imagefontwidth(4);
//int imagefontheight ( int $font )
//Returns the pixel height of a character in the specified font.
//font can be 1, 2, 3, 4, 5 for built-in fonts in latin2 encoding (where higher numbers corresponding to larger fonts) or any of your own font identifiers registered with imageloadfont().
//imagefontheight(4);

//array imagettftext ( resource $image , float $size , float $angle , int $x , int $y , int $color , string $fontfile , string $text )
//Writes the given text into the image using TrueType fonts.
//Parameters
//  image
//    An image resource, returned by one of the image creation functions, such as imagecreatetruecolor().
//  size
//    The font size. Depending on your version of GD, this should be specified as the pixel size (GD1) or point size (GD2).
//  angle
//    The angle in degrees, with 0 degrees being left-to-right reading text. Higher values represent a counter-clockwise rotation. For example, a value of 90 would result in bottom-to-top reading text.
//  x
//    The coordinates given by x and y will define the basepoint of the first character (roughly the lower-left corner of the character). This is different from the imagestring(), where x and y define the upper-left corner of the first character. For example, "top left" is 0, 0.
//  y
//    The y-ordinate. This sets the position of the fonts baseline, not the very bottom of the character.
//  color
//    The color index. Using the negative of a color index has the effect of turning off antialiasing. See imagecolorallocate().
//  fontfile
//    The path to the TrueType font you wish to use.
//Depending on which version of the GD library PHP is using, when fontfile does not begin with a leading / then .ttf will be appended to the filename and the library will attempt to search for that filename along a library-defined font path.
//When using versions of the GD library lower than 2.0.18, a space character, rather than a semicolon, was used as the 'path separator' for different font files. Unintentional use of this feature will result in the warning message: Warning: Could not find/open font. For these affected versions, the only solution is moving the font to a path which does not contain spaces.
//In many cases where a font resides in the same directory as the script using it the following trick will alleviate any include problems.

//bool imagefilledellipse ( resource $image , int $cx , int $cy , int $width , int $height , int $color )
//  Draws an ellipse centered at the specified coordinate on the given image.
//Parameters:
//  image
//  An image resource, returned by one of the image creation functions, such as imagecreatetruecolor().
//  cx
//  x-coordinate of the center.
//  cy
//  y-coordinate of the center.
//  width
//  The ellipse width.
//  height
//  The ellipse height.
//  color
//  The fill color. A color identifier created with imagecolorallocate().

// get parameters
if(!isset($_GET["type"]) || empty($_GET["type"]) || $_GET["type"] === null || trim($_GET["type"]) === "") return;
$type=$_GET["type"];//lg=large, med=medium, sm=small

if(!isset($_GET["colorStyle"]) || empty($_GET["colorStyle"]) || $_GET["colorStyle"] === null || trim($_GET["colorStyle"]) === "") {
	$colorStyle=''; //multiple colored areas off
} else {
	$colorStyle=strval($_GET["colorStyle"]); //multiple colored areas on
	$colorStyle = preg_replace('/\s+/', '', $colorStyle); //remove white space
}

//test if getting legend color for color square legend only
if ($type=='legend') {
	// create image
	$img = imageCreateTransparent(62, 62);
	//get colors
	if(!isset($_GET["color"]) || empty($_GET["color"]) || $_GET["color"] === null || trim($_GET["color"]) === "") {
		$color=''; //default color
	} else {
		$color=strval($_GET["color"]); //color1
		$color = preg_replace('/\s+/', '', $color); //remove white space
	}
	if ($color==='' && $colorStyle==='') { $color=imagecolorallocate($img,255,0,0); } else {
//		if ($colorStyle != '') {
//			$colorStyles = explode(',',$colorStyle);
//			for ($i=0;i<colorStyles.length;$i++) {
//			$i=0;
//			foreach ($colorStyles as $colori) {
//				$i++;
//				$colori=$colorStyles[$i];
//				if (strtoupper(str_replace("#", "", $colori))=='FFFFFF') { $colori='CCCCCC'; } //cannot see white, make lt gray
//				$rgbArray=hex2rgb($colori);
//				if ($rgbArray[0] >= 0 and $rgbArray[0] <= 255 && $rgbArray[1] >= 0 && $rgbArray[1] <= 255 && $rgbArray[2] >= 0 && $rgbArray[2] <= 255) {
//					$colori=imagecolorallocate($img,$rgbArray[0],$rgbArray[1],$rgbArray[2]);
//				} else {
//					$colori=imagecolorallocate($img,255,0,0);
//				}
//				$imgStyles[]=$colori;
//				$color=$colori; //default for now
//$colorStyle = array($white, $red); //alternate line pattern
//$colorStyle = array($white, $white, $white, $white, $white, 
//               $red, $red, $red, $red, $red); //large alternate line pattern
//ImageSetStyle($img, $colorStyle);
//ImageFilledPolygon($img, $points, $numPoints, IMG_COLOR_STYLED);				
//			}
//		} else {
			if (strtoupper(str_replace("#", "", $color))=='FFFFFF') { $color='CCCCCC'; } //cannot see white, make lt gray
			$rgbArray=hex2rgb($color);
			if ($rgbArray[0] >= 0 and $rgbArray[0] <= 255 && $rgbArray[1] >= 0 && $rgbArray[1] <= 255 && $rgbArray[2] >= 0 && $rgbArray[2] <= 255) {
				$color=imagecolorallocate($img,$rgbArray[0],$rgbArray[1],$rgbArray[2]);
			} else {
				$color=imagecolorallocate($img,255,0,0);
			}
//		}
	}
	// set background
//	$rgbArray=hex2rgb('ff0000');
//	$color2=imagecolorallocate($img,$rgbArray[0],$rgbArray[1],$rgbArray[2]);
//	$rgbArray=hex2rgb('00ff00');
//	$color1=imagecolorallocate($img,$rgbArray[0],$rgbArray[1],$rgbArray[2]);
//	$colorStyle = array($color1, $color1, $color1, $color1, $color1, $color1, $color2, $color2, $color2, $color2, $color2);
//	ImageSetStyle($img, $colorStyle);
	ImageFillToBorder($img, 0, 0, $color, $color);
//	ImageFillToBorder($img, 0, 0, $color2, IMG_COLOR_STYLED);
//	$temp=$color2; $color2=$color1; $color1=$temp;
//	$colorStyle = array($color1, $color1, $color1, $color1, $color1, $color1, $color2, $color2, $color2, $color2, $color2);
//	ImageSetStyle($img, $colorStyle);
//	ImageFillToBorder($img, 100, 100, $color1, IMG_COLOR_STYLED);
	// output image
	header("Content-type: image/png");
	imagepng($img);
	// free memory
	imagedestroy($img);
	return;
}

if(!isset($_GET["score"]) || empty($_GET["score"]) || $_GET["score"] === null || trim($_GET["score"]) === "") return;
$score=$_GET["score"]; //9 style scores separated by ","
if(!isset($_GET["score2"]) || empty($_GET["score2"]) || $_GET["score2"] === null || trim($_GET["score2"]) === "") {
	$score2='';
	$overlay=false;
} else {
	$score2=$_GET["score2"]; //9 style scores separated by ","
	$overlay=true;
}

//put scores in array (must be 9)
$scores=explode(',',$score);
if (count($scores) != 9) return;
if ($overlay) { $scores2=explode(',',$score2); if (count($scores2) != 9) return; }

//get color, should be in hex format with or without leading "#"
if(!isset($_GET["color"]) || empty($_GET["color"]) || $_GET["color"] === null || trim($_GET["color"]) === "") {
	$color=''; //default color
} else {
	$color=strval($_GET["color"]); //color1
}
if ($overlay) {
	if(!isset($_GET["color2"]) || empty($_GET["color2"]) || $_GET["color2"] === null || trim($_GET["color2"]) === "") {
		$color2=''; //default color2
	} else {
		$color2=strval($_GET["color2"]); //color2
	}
}

//currently, no brush values
if(!isset($_GET["brush"]) || empty($_GET["brush"]) || $_GET["brush"] === null || trim($_GET["brush"]) === "") {
	$brush=''; //default brush
} else {
	$brush=$_GET["brush"];
}
if ($overlay) {
	if(!isset($_GET["brush2"]) || empty($_GET["brush2"]) || $_GET["brush2"] === null || trim($_GET["brush2"]) === "") {
		$brush2=''; //default brush
	} else {
		$brush2=$_GET["brush2"];
	}
}

$activeLanguage=$_GET["activeLanguage"];

// setup image size parameters
if ($type=='lg') { //large
//	$width=594; //526
//	$height=484; //429
	$width=650; //526
	$height=530; //429
	$arcWidth=336; //diamateter of circle
	$sizer=24; //sizer for determining xy coordinates for scores
	$heightOffset=24; //to center within rectangle image
	$widthOffset=12; //to center within rectangle image
	$fontStyleSize=15.5;
	$fontStyleSetSize=19.5;
	$fontScoreSize=11;
	$fontDateSize=10;
	$ptSize=7;
	//$cX=295; //center
	//$xY=220; //center
	//$lgFont = 18;
	//$medFont = 15;
	//$smFont = 10;
} elseif ($type=='med') { //medium
	$width=594; //526
	$height=484; //429
	$arcWidth=336; //diamateter of circle
	$sizer=24; //sizer for determining xy coordinates for scores
	$heightOffset=24; //to center within rectangle image
	$widthOffset=12; //to center within rectangle image
	$fontStyleSize=16.5;
	$fontScoreSize=11;
	$fontDateSize=10;
	$ptSize=10;
	//$width=344;
	//$height=280;
	//$arcWidth=194; //diamateter of circle
	//$sizer=13; //sizer for determining xy coordinates for scores
	//$heightOffset=13; //to center within rectangle image
	//$widthOffset=6.5; //to center within rectangle image
	//$fontStyleSize=16.5;
	$fontStyleSetSize=19.5;
	//$fontScoreSize=11;
	//$fontDateSize=10;
	//$cX=184; //center
	//$xY=126; //center
	//$lgFont = 12;
	//$medFont = 10;
	//$smFont = 8;
} elseif ($type=='sm') { //small
	$width=104;
	$height=86;
	$arcWidth=58; //diamateter of circle
	$sizer=4; //sizer for determining xy coordinates for scores
	$heightOffset=4; //to center within rectangle image
	$widthOffset=2; //to center within rectangle image
	$fontStyleSize=16.5;
	$fontScoreSize=11;
	$fontDateSize=10;
	$ptSize=7;
	//$cX=50; //center
	//$xY=30; //center
	//$lgFont = 5;
	//$medFont = 4;
	//$smFont = 2;
} else { return; }
// create image
$img = imageCreateTransparent($width, $height);
//$img = imagecreatetruecolor($width, $height);
//$img = imagecreate($width, $height);

// allocate colors
$gray   = imagecolorallocate($img, 192, 192, 192);
$veryltgray = imagecolorallocate($img, 240, 240, 240);
$brown  = imagecolorallocate($img, 101,  67,  33);
$redbrown  = imagecolorallocate($img, 80,  0,  0);

// allocate CLI polygon colors
$ltblue=imagecolorallocate($img, 0, 153, 255);//0099FF - Lt Blue * (ASI default 1)
$aqua=imagecolorallocate($img, 0, 255, 255);//00FFFF - Aqua
$teal=imagecolorallocate($img, 0, 128, 128);//008080 - Teal
$blue=imagecolorallocate($img, 0, 0, 255);//0000FF - Blue
$navy=imagecolorallocate($img, 0, 0, 128);//000080 - Navy
$dkblue=imagecolorallocate($img, 0, 0, 153);//000099 - Dk BLue
$purple=imagecolorallocate($img, 128, 0, 128);//800080 - Purple
$yellow=imagecolorallocate($img, 255, 255, 0);//FFFF00 - Yellow
$orange=imagecolorallocate($img, 255, 153, 0);//FF9900 - Orange
$lime=imagecolorallocate($img, 0, 255, 0);//00FF00 - Lime
$green=imagecolorallocate($img, 0, 128, 0);//008000 - Green
$olive=imagecolorallocate($img, 128, 128, 0);//808000 - Olive
$dkgreen=imagecolorallocate($img, 40, 150, 6);//289606 - Dk Green
$white=imagecolorallocate($img, 255, 255, 255);//FFFFFF - White
$silver=imagecolorallocate($img, 192, 192, 192);//C0C0C0 - Silver
$ltgray=imagecolorallocate($img, 204, 204, 204);//CCCCCC - Lt Gray * (ASI default 2)
$medgray=imagecolorallocate($img, 120, 120, 120);//787878 - Med Gray
$dkgray=imagecolorallocate($img, 51, 51, 51);//333333 - Dk Gray
$black=imagecolorallocate($img, 0, 0, 0);//000000 - Black
$red=imagecolorallocate($img, 255, 0, 0);//FF0000 - Red * (ASI default 2)
$fuchsia=imagecolorallocate($img, 255, 0, 255);//FF00FF - Fuchsia
$custom=imagecolorallocate($img, 245, 245, 245);//e7e7e7 - White

//set colors
if ($color=='') { $color=$ltblue; } else {
	if (strtoupper(str_replace("#", "", $color))=='FFFFFF') { $color='CCCCCC'; } //cannot see white, use Lt Gray
	$rgbArray=hex2rgb($color);
	if ($rgbArray[0] >= 0 and $rgbArray[0] <= 255 && $rgbArray[1] >= 0 && $rgbArray[1] <= 255 && $rgbArray[2] >= 0 && $rgbArray[2] <= 255) {
		$color=imagecolorallocate($img,$rgbArray[0],$rgbArray[1],$rgbArray[2]);
	} else {
		$color=$ltblue;
	}
}
if ($overlay) {
	if ($color2=='') { $color2=$red; } else {
		if (strtoupper(str_replace("#", "", $color2))=='FFFFFF') { $color2='CCCCCC'; } //cannot see white
		$rgbArray=hex2rgb($color2);
		if ($rgbArray[0] >= 0 and $rgbArray[0] <= 255 && $rgbArray[1] >= 0 and $rgbArray[1] <= 255 & $rgbArray[2] >= 0 and $rgbArray[2] <= 255) {
			$color2=imagecolorallocate($img,$rgbArray[0],$rgbArray[1],$rgbArray[2]);
		} else {
			$color2=$red;
		}
	}
}
$borderColor=$black; //for topmost polygon, otherwise color of overlayed graph
$ptColor=$black; //for topmost polygon, otherwise color of overlayed graph
$circleColor=$black;
$lineColor=$black;
$grpLineColor=$redbrown; //for 3 thick spokes
$textColor=$black;
$grpTextColor=$redbrown;

// set background
ImageFillToBorder($img, 0, 0, $white, $white);
//ImageFillToBorder($img, 0, 0, $veryltgray, $veryltgray); //test only
// setup outer circle and inner circle dimensions
$arcHeight=$arcWidth;
$innerArcDiff=$arcWidth/7;
$width2=($width/2)+$widthOffset; //circle center - x
$height2=($height/2)-$heightOffset; //circle enter - y

//==============================================================================
//http://localhost/graph%20software/pChart2.1.4/tools/createPolarGraph.php?type=lg&score=6.2,4.6,6.4,3.2,5.4,3.8,5.4,5.6,4.4&color=&brush=&score2=4.2,4.6,3.4,5.2,3.4,6.8,3.4,4.6,3.4&color2=&brush2=
if ($overlay) {
	// create polygon image 2 based on style scores
	// get xy points for scores of polygon image 2
	$borderPts2=array(); //array to store xy coordinates
	for ($c=0;$c<9;$c++) {
		$zLen=$scores2[$c]*$sizer;//adjust score
		$borderPts2[$c][0] = $width2 + setX(20+($c*40),$zLen);//create x-coor
		$borderPts2[$c][1] = $height2 - setY(20+($c*40),$zLen);//create y-corr
	}
	// the number of vertices for our polygon image 2 (four as it is a diamond
	$numPoints2 = 9;
	//  create an array of xy coordinates for each point of polygon image 2
	$points2=array($borderPts2[0][0], $borderPts2[0][1], $borderPts2[1][0], $borderPts2[1][1], $borderPts2[2][0], $borderPts2[2][1], $borderPts2[3][0], $borderPts2[3][1], $borderPts2[4][0], $borderPts2[4][1], $borderPts2[5][0], $borderPts2[5][1], $borderPts2[6][0], $borderPts2[6][1], $borderPts2[7][0], $borderPts2[7][1], $borderPts2[8][0], $borderPts2[8][1]);
	// draw colored polygon image 2
	ImageFilledPolygon($img, $points2, $numPoints2, $color2);
	// draw empty polygon image 2 for border
	imagesetthickness($img, 2); //add thickness to border of top image
	ImagePolygon($img, $points2, $numPoints2, $borderColor); //add border color to img 2
	imagesetthickness($img, 1); //reset thickness to border
	// draw single display point for each of the 9 style scores on polygon image 2
	for ($c=0;$c<9;$c++) {
		imagefilledellipse($img, $borderPts2[$c][0], $borderPts2[$c][1], $ptSize, $ptSize, $ptColor);
	}
}
//==============================================================================

//==============================================================================
//http://localhost/graph%20software/pChart2.1.4/tools/createPolarGraph.php?type=lg&score=6.2,4.6,6.4,3.2,5.4,3.8,5.4,5.6,4.4&color=fe1005&brush=
// create polygon image 1 based on style scores
// get xy points for scores of polygon image 1
$borderPts=array(); //array to store xy coordinates
for ($c=0;$c<9;$c++) {
	$zLen=$scores[$c]*$sizer;//adjust score
	$borderPts[$c][0] = $width2 + setX(20+($c*40),$zLen);//create x-coor
	$borderPts[$c][1] = $height2 - setY(20+($c*40),$zLen);//create y-corr
}
// the number of vertices for our polygon image 1 (four as it is a diamond
$numPoints = 9;
//  create an array of xy coordinates for each point of polygon image 1
$points=array($borderPts[0][0], $borderPts[0][1], $borderPts[1][0], $borderPts[1][1], $borderPts[2][0], $borderPts[2][1], $borderPts[3][0], $borderPts[3][1], $borderPts[4][0], $borderPts[4][1], $borderPts[5][0], $borderPts[5][1], $borderPts[6][0], $borderPts[6][1], $borderPts[7][0], $borderPts[7][1], $borderPts[8][0], $borderPts[8][1]);
// draw colored polygon image 1

//$colorStyle = array($white, $red); //alternate line pattern
//$colorStyle = array($white, $white, $white, $white, $white, 
//               $red, $red, $red, $red, $red); //large alternate line pattern
//ImageSetStyle($img, $colorStyle);
//ImageFilledPolygon($img, $points, $numPoints, IMG_COLOR_STYLED);
//ImageFilledRectangle($image, 0, 0, 49, 49, IMG_COLOR_STYLED);
//$brush = imagecreatefrompng("http://www.libpng.org/pub/png/images/smile.happy.png");
//$w2 = imagecolorallocate($brush, 255, 255, 255);
//imagecolortransparent($brush, $w2);
//imagesetbrush($im, $brush);
//imageline($im, 100, 0, 0, 100, IMG_COLOR_STYLEDBRUSHED);

//$colorStyle = array($white, $white, $white, $white, $white, $red, $red, $red, $red, $red, $green, $green, $green, $green, $green);
//$colorStyle = array($white, $white, $red, $red, $green, $green);
//$colorStyle = array($red);
//$colorStyle = array($white, $red, $green);
//ImageSetStyle($img, $colorStyle);
//ImageFilledPolygon($img, $points, $numPoints, IMG_COLOR_STYLED);
ImageFilledPolygon($img, $points, $numPoints, $color);
// draw empty polygon image 1 for border
imagesetthickness($img, 2); //add thickness to border of top image
ImagePolygon($img, $points, $numPoints, $borderColor); //add border color
imagesetthickness($img, 1); //reset thickness to border
if ($overlay) {
	// draw empty polygon image 2 for border of image 2 on top of image 1 for see through
	imagesetthickness($img, 2); //add thickness to overlay border
	ImagePolygon($img, $points2, $numPoints2, $color2); //add border color to img 2
	imagesetthickness($img, 1); //reset thickness to border
	// draw single display point for each of the 9 style scores on polygon image 2
	for ($c=0;$c<9;$c++) {
		imagefilledellipse($img, $borderPts2[$c][0], $borderPts2[$c][1], $ptSize, $ptSize, $color2);
	}
}
//==============================================================================
// draw single display point for each of the 9 style scores on polygon image 1
for ($c=0;$c<9;$c++) {
	imagefilledellipse($img, $borderPts[$c][0], $borderPts[$c][1], $ptSize, $ptSize, $ptColor);
}
//==============================================================================

// draw outer circle and inner circles
for ($c=0; $c<7; $c++) {
	$arcDiam=$arcWidth-($innerArcDiff*$c);
	imagearc($img, $width2, $height2, $arcDiam, $arcDiam,  0, 360, $circleColor);
}
// draw 3 major spokes + 6 minor spokes for 9 minor styles and 3 major style groups
if ($type=='lg' || $type=='med') {
	// lg : 594 X 484
	// x=0=297 (width/2); y=0=242 (height/2); 24 between inner circles
	// Coordinate Point Degrees:
	// 0 @ 6, 90 @ 9, 180@ 12, 270@ 3, radius=168
	// degrees are inserted counter-clockwise starting at top with angle for 0 deg at 12 o'clock, angle to 40 deg at 11 o'clock, angle for 80 deg at 10 o'clock and so on
	//http://www.cncexpo.com/CircleCoord.aspx - get circle coordinates based on size
	imagelinethick($img, $width2, $height2, $width2, $height2-291, $grpLineColor, 3.25);//#1
	imagelinethick($img, $width2, $height2, $width2+108, $height2-129, $lineColor, 1);//#2
	imagelinethick($img, $width2, $height2, $width2+165, $height2-29, $lineColor, 1);//#3
	imagelinethick($img, $width2, $height2, $width2+368, $height2+196, $grpLineColor, 3.25);//#4:
	imagelinethick($img, $width2, $height2, $width2+57, $height2+158, $lineColor, 1);//#5
	imagelinethick($img, $width2, $height2, $width2-57, $height2+158, $lineColor, 1);//#6
//	imagelinethick($img, $width2, $height2, $width2-168, $height2+97, $grpLineColor, 3.25);//#7:
	imagelinethick($img, $width2, $height2, $width2-310, $height2+170, $grpLineColor, 3.25);//#7:
	imagelinethick($img, $width2, $height2, $width2-165, $height2-29, $lineColor, 1);//#8
	imagelinethick($img, $width2, $height2, $width2-108, $height2-129, $lineColor, 1);//#9
} else {
	imagelinethick($img, $width2, $height2, $width2, $height2-101, $grpLineColor, 3);//#1
	imagelinethick($img, $width2, $height2, $width2+65, $height2-77, $lineColor, 1);//#2
	imagelinethick($img, $width2, $height2, $width2+99, $height2-18, $lineColor, 1);//#3
	imagelinethick($img, $width2, $height2, $width2+87, $height2+50.5, $grpLineColor, 3.25);//#4:
	imagelinethick($img, $width2, $height2, $width2+35, $height2+95, $lineColor, 1);//#5
	imagelinethick($img, $width2, $height2, $width2-35, $height2+95, $lineColor, 1);//#6
	imagelinethick($img, $width2, $height2, $width2-87, $height2+50.5, $grpLineColor, 3.25);//#7:
	imagelinethick($img, $width2, $height2, $width2-99, $height2-18, $lineColor, 1);//#8
	imagelinethick($img, $width2, $height2, $width2-65, $height2-77, $lineColor, 1);//#9
}
// draw numbers within inner circles
for ($c=1; $c<=7; $c++) {
	imagestring($img, 5, $width2+3, $height2-((23*$c)+($c)), $c, $textColor);// string #'s
}

Function languageGetText($pageID,$sectionCode,$languageSelect){
	$connectionInfo = array("UID" => "clidbuser@cliassessdb", "pwd" => "{fasfDhfdFVcsdf&s&kijuhy}", "Database" => "language", "LoginTimeout" => 30, "Encrypt" => 1, "TrustServerCertificate" => 0, "CharacterSet" => "UTF-8");
	$serverName = "tcp:cliassessdb.database.windows.net,1433";
	$conn = sqlsrv_connect($serverName, $connectionInfo);

	if ($languageSelect == "") {
		$languageSelect = "lang_usa";
	};
	$sql = "SELECT * FROM language.foreign_text WHERE section_code = '" . $sectionCode . "' AND page_id = " . $pageID . " ";
	$result = sqlsrv_query($conn, $sql);
	if ($result === false) {
	    die(print_r(sqlsrv_errors(), true));
	}
	
	while($row = sqlsrv_fetch_array($result, SQLSRV_FETCH_ASSOC)) {
		$languageGetText = $row[$languageSelect];
			if ( $languageGetText == "" OR is_Null($languageGetText)) {
				$languageGetText = $row["lang_usa"];
			}
		return $languageGetText;
	}
}

if ($activeLanguage == "lang_chinese" or $activeLanguage == "lang_korean") {$font = './fonts/microsoft-yahei.ttf';}else{$font = '../classes/mpdf/ttfonts/AvenirLT45Book.ttf';};


// draw style names and text scores for each style (dual scores for overlays)
switch ($activeLanguage) {
    case "lang_chinese":
        $xPositionVicarious = 5;
        $xPositionIntrinsic = 12;
        $xPositionContributory = 6;
        $xPositionCompetetive = 6;
        $xPositionCollaborative = 1;
        $xPositionPower = 9;
        $xPositionEntrusting = 9;
        $xPositionPersonal = 3;
        $xPositionSocial = 3;

		$font = './fonts/microsoft-yahei.ttf';
        break;
    case "lang_dutch":
        $xPositionVicarious = 5;
        $xPositionIntrinsic = 12;
        $xPositionContributory = 6;
        $xPositionCompetetive = 6;
        $xPositionCollaborative = 1;
        $xPositionPower = 9;
        $xPositionEntrusting = 11;
        $xPositionPersonal = 3;
        $xPositionSocial = 12;

		$font = '../classes/mpdf/ttfonts/AvenirLT45Book.ttf';
        break;
    case "lang_korean":
        $xPositionVicarious = 5;
        $xPositionIntrinsic = 12;
        $xPositionContributory = 6;
        $xPositionCompetetive = 6;
        $xPositionCollaborative = 1;
        $xPositionPower = 9;
        $xPositionEntrusting = 9;
        $xPositionPersonal = 3;
        $xPositionSocial = 3;
 		$font = './fonts/batang.ttc';

	    break;
    default: // lang_usa
        $xPositionVicarious = 5;
        $xPositionIntrinsic = 12;
        $xPositionContributory = 6;
        $xPositionCompetetive = 6;
        $xPositionCollaborative = 5;
        $xPositionPower = 9;
        $xPositionEntrusting = 9;
        $xPositionPersonal = 3;
        $xPositionSocial = 3;

		$font = '../classes/mpdf/ttfonts/AvenirLT45Book.ttf';
}

// Vicarious
	$text=languageGetText("23","results_heading9",$activeLanguage);
	imagettftext($img, $fontStyleSize, 0, $width2-(24*$xPositionVicarious), $height2-((7*24)+18), $textColor, $font, $text);
	if ($overlay) {
		$text='('.$scores[8].')';
		imagettftext($img, $fontScoreSize, 0, $width2-(24*4.8), $height2-((7*24)+3), $color, $font, $text);
		$text='('.$scores2[8].')';
		imagettftext($img, $fontScoreSize, 0, $width2-(24*3.2), $height2-((7*24)+3), $color2, $font, $text);
	} else {
		$text='('.$scores[8].')';
		imagettftext($img, $fontScoreSize, 0, $width2-(24*4), $height2-((7*24)+3), $color, $font, $text);
	}

// Intrinsic
$text=languageGetText("23","results_heading1",$activeLanguage);
imagettftext($img, $fontStyleSize, 0, $width2+((24*1)+$xPositionIntrinsic), $height2-((7*24)+18), $textColor, $font, $text);
if ($overlay) {
	$text='('.$scores[0].')';
	imagettftext($img, $fontScoreSize, 0, $width2+((24*1.2)+6), $height2-((7*24)+3), $color, $font, $text);
	$text='('.$scores2[0].')';
	imagettftext($img, $fontScoreSize, 0, $width2+((24*2.8)+6), $height2-((7*24)+3), $color2, $font, $text);
} else {
	$text='('.$scores[0].')';
	imagettftext($img, $fontScoreSize, 0, $width2+((24*2)+6), $height2-((7*24)+3), $color, $font, $text);
}

// Contributory
	$text=languageGetText("23","results_heading8",$activeLanguage);
	imagettftext($img, $fontStyleSize, 0, $width2-((24*11)-$xPositionContributory), $height2-(4*24), $textColor, $font, $text);
	if ($overlay) {
		$text='('.$scores[7].')';
		imagettftext($img, $fontScoreSize, 0, $width2-((24*9.8)+6), $height2-(4*24)+15, $color, $font, $text);
		$text='('.$scores2[7].')';
		imagettftext($img, $fontScoreSize, 0, $width2-((24*8.2)+6), $height2-(4*24)+15, $color2, $font, $text);
	} else {
		$text='('.$scores[7].')';
		imagettftext($img, $fontScoreSize, 0, $width2-((24*9)+6), $height2-(4*24)+15, $color, $font, $text);
	}

// Competetive
	$text=languageGetText("23","results_heading2",$activeLanguage);
	imagettftext($img, $fontStyleSize, 0, $width2+((24*6)+$xPositionCompetetive), $height2-(4*24), $textColor, $font, $text);
	if ($overlay) {
		$text='('.$scores[1].')';
		imagettftext($img, $fontScoreSize, 0, $width2+((24*6.2)+16), $height2-(4*24)+15, $color, $font, $text);
		$text='('.$scores2[1].')';
		imagettftext($img, $fontScoreSize, 0, $width2+((24*7.8)+16), $height2-(4*24)+15, $color2, $font, $text);
	} else {
		$text='('.$scores[1].')';
		imagettftext($img, $fontScoreSize, 0, $width2+((24*7)+16), $height2-(4*24)+15, $color, $font, $text);
	}

// Collaborative
	$text=languageGetText("23","results_heading7",$activeLanguage);
	imagettftext($img, $fontStyleSize, 0, $width2-((24*12)+$xPositionCollaborative), $height2+((1*24)+12), $textColor, $font, $text);
	if ($overlay) {
		$text='('.$scores[6].')';
		imagettftext($img, $fontScoreSize, 0, $width2-((24*11.8)-13), $height2+((2*24)+3), $color, $font, $text);
		$text='('.$scores2[6].')';
		imagettftext($img, $fontScoreSize, 0, $width2-((24*10.2)-13), $height2+((2*24)+3), $color2, $font, $text);
	} else {
		$text='('.$scores[6].')';
		imagettftext($img, $fontScoreSize, 0, $width2-((24*11)-13), $height2+((2*24)+3), $color, $font, $text);
	}

// Power
	$text=languageGetText("23","results_heading3",$activeLanguage);
	imagettftext($img, $fontStyleSize, 0, $width2+((24*7)+$xPositionPower), $height2+((1*24)+12), $textColor, $font, $text);
	if ($overlay) {
		$text='('.$scores[2].')';
		imagettftext($img, $fontScoreSize, 0, $width2+((24*6.4)+18), $height2+((2*24)+3), $color, $font, $text);
		$text='('.$scores2[2].')';
		imagettftext($img, $fontScoreSize, 0, $width2+((24*8.0)+18), $height2+((2*24)+3), $color2, $font, $text);
	} else {
		$text='('.$scores[2].')';
		imagettftext($img, $fontScoreSize, 0, $width2+((24*7)+18), $height2+((2*24)+3), $color, $font, $text);
	}

// Entrusting
	$text=languageGetText("23","results_heading6",$activeLanguage);
	imagettftext($img, $fontStyleSize, 0, $width2-(24*$xPositionEntrusting), $height2+(6*24), $textColor, $font, $text);
	if ($overlay) {
		$text='('.$scores[5].')';
		imagettftext($img, $fontScoreSize, 0, $width2-(24*8.8), $height2+(6*24)+16, $color, $font, $text);
		$text='('.$scores2[5].')';
		imagettftext($img, $fontScoreSize, 0, $width2-(24*7.2), $height2+(6*24)+16, $color2, $font, $text);
	} else {
		$text='('.$scores[5].')';
		imagettftext($img, $fontScoreSize, 0, $width2-(24*8), $height2+(6*24)+16, $color, $font, $text);
	}

// Personal
	$text=languageGetText("23","results_heading4",$activeLanguage);
	imagettftext($img, $fontStyleSize, 0, $width2+((24*5)+$xPositionPersonal), $height2+(6*24), $textColor, $font, $text);
	if ($overlay) {
		$text='('.$scores[3].')';
		imagettftext($img, $fontScoreSize, 0, $width2+((24*5.2)), $height2+(6*24)+16, $color, $font, $text);
		$text='('.$scores2[3].')';
		imagettftext($img, $fontScoreSize, 0, $width2+((24*6.8)), $height2+(6*24)+16, $color2, $font, $text);
	} else {
		$text='('.$scores[3].')';
		imagettftext($img, $fontScoreSize, 0, $width2+((24*6)), $height2+(6*24)+16, $color, $font, $text);
	}

//Social
	$text=languageGetText("23","results_heading5",$activeLanguage);
	imagettftext($img, $fontStyleSize, 0, $width2-((1*24)+$xPositionSocial), $height2+((8*24)+0), $textColor, $font, $text);
	if ($overlay) {
		$text='('.$scores[4].')';
		imagettftext($img, $fontScoreSize, 0, $width2-((2+24)+17), $height2+((8*24)+16), $color, $font, $text);
		$text='('.$scores2[4].')';
		imagettftext($img, $fontScoreSize, 0, $width2-((3)), $height2+((8*24)+16), $color2, $font, $text);
	} else {
		$text='('.$scores[4].')';
		imagettftext($img, $fontScoreSize, 0, $width2-((1*24)-10), $height2+((8*24)+16), $color, $font, $text);
	}

function imagettftextarc($image, $size, $angle, $x, $y, $r, $color, $fontfile, $text, $dir){
    $sbox=imagettfbbox($size, 0, $fontfile, ' ');
    $sbox=($sbox[2]-$sbox[0])*0.1;
    $angle=$angle*M_PI/180;
    foreach(preg_split('//u', $text) AS $t){
        $px=$x+$r*cos($angle);
        $py=$y+$r*sin($angle);
        $dirangle=(360-(M_PI/2+$angle)*180/M_PI+($dir?180:0))%360;
        imagettftext($image, $size, $dirangle, $px, $py, $color, $fontfile, $t);
        $box=imagettfbbox($size, 0, $fontfile, $t);
        $dx=$box[2]-$box[0];
        $da=abs(asin(($dx+$sbox)/$r));
        if($dir){
            $angle-=$da;
        }else{
            $angle+=$da;
        }
    }
}

function formatStyleSetName($text,$activeLanguage){
	if ($activeLanguage == "lang_chinese" or $activeLanguage == "lang_korean") {
	} else {
		$text = strtoupper($text); //convert string to uppercase
		$text = implode(' ',str_split($text)); //add a space in between each character to increase spacing		
	}
	return $text;
}


switch ($activeLanguage) {
    case "lang_chinese":
        $angleRelational = 200;
        $angleDirect = 318;
        $angleInstrumental = 100;
        $yPositionInstrumental = 228;
		$font = './fonts/microsoft-yahei.ttf';
        break;
    case "lang_dutch":
        $angleRelational = 183;
        $angleDirect = 318;
        $angleInstrumental = 115;
        $yPositionInstrumental = 231;
		$font = '../classes/mpdf/ttfonts/AvenirLT45Book.ttf';

        break;
    case "lang_korean":
        $angleRelational = 183;
        $angleDirect = 318;
        $angleInstrumental = 115;
        $yPositionInstrumental =  231;    
		$font = './fonts/batang.ttc';
      break;
    default:
        $angleRelational = 183;
        $angleDirect = 318;
        $angleInstrumental = 115;
        $yPositionInstrumental = 231;        
		$font = '../classes/mpdf/ttfonts/AvenirLT45Book.ttf';
}

//draw style group text


// RELATIONAL
$text = languageGetText("23","results_heading11",$activeLanguage); // get the correct text in the chosen language
$text = formatStyleSetName($text,$activeLanguage);
imagettftextarc($img,$fontStyleSetSize,$angleRelational,338,234,299,$grpTextColor,$font,$text,false);


// DIRECT
$text = languageGetText("23","results_heading12",$activeLanguage); // get the correct text in the chosen language
$text = formatStyleSetName($text,$activeLanguage);
imagettftextarc($img,$fontStyleSetSize,$angleDirect,338,234,299,$grpTextColor,$font,$text,false);


// INSTRUMENTAL
$text = languageGetText("23","results_heading13",$activeLanguage); // get the correct text in the chosen language
$text = formatStyleSetName($text,$activeLanguage);
imagettftextarc($img,$fontStyleSetSize,$angleInstrumental,338,$yPositionInstrumental,299,$grpTextColor,$font,$text,true);


//draw date time
date_default_timezone_set('America/Los_Angeles');
//date_default_timezone_set('America/New_York');
//date_default_timezone_set('America/Phoenix');
$today=date("m/d/y  h:i:s A T");
$text=$today;
imagettftext($img, $fontDateSize, 0, $width2-((4*24)+0), $height2+((10*24)+0), $textColor, $font, $text);
// output image
header("Content-type: image/png");
imagepng($img);
// free memory
imagedestroy($img);
//jw echo 'done<br>';//jw 

// Creates a transparent image rather than the default black image
function imageCreateTransparent($x, $y) { 
	$imageOut = imagecreate($x, $y);
	$colourBlack = imagecolorallocate($imageOut, 0, 0, 0);
	imagecolortransparent($imageOut, $colourBlack);
	return $imageOut;
}
// Creates a thick line based on $thick variable
function imagelinethick($image, $x1, $y1, $x2, $y2, $color, $thick = 1)
{
	/* this way it works well only for orthogonal lines
	imagesetthickness($image, $thick);
	return imageline($image, $x1, $y1, $x2, $y2, $color);
	*/
	$thick = 1; //force thickness for spoke/guide lines
	imagesetthickness($image, $thick);
	if ($thick == 1) {
		return imageline($image, $x1, $y1, $x2, $y2, $color);
	}
	$t = $thick / 2 - 0.5;
	if ($x1 == $x2 || $y1 == $y2) {
		return imagefilledrectangle($image, round(min($x1, $x2) - $t), round(min($y1, $y2) - $t), round(max($x1, $x2) + $t), round(max($y1, $y2) + $t), $color);
	}
	$k = ($y2 - $y1) / ($x2 - $x1); //y = kx + q
	$a = $t / sqrt(1 + pow($k, 2));
	$points = array(
		round($x1 - (1+$k)*$a), round($y1 + (1-$k)*$a),
		round($x1 - (1-$k)*$a), round($y1 - (1+$k)*$a),
		round($x2 + (1+$k)*$a), round($y2 - (1-$k)*$a),
		round($x2 + (1-$k)*$a), round($y2 + (1+$k)*$a),
	);
	imagefilledpolygon($image, $points, 4, $color);
	return imagepolygon($image, $points, 4, $color);
}
//set x-coordinate of point for polygon
function setX($angle,$distance) {
	$rads = floatval($angle * (3.1415/180));
	return intval(sin($rads) * $distance);
}
//set y-coordinate of point for polygon
function setY($angle,$distance) {
	$rads = floatval($angle * (3.1415/180));
	return intval(cos($rads) * $distance);
}
//convert hex color codes to RGB array
function hex2rgb($hex) {
	$hex = str_replace("#", "", $hex);

	if(strlen($hex) == 3) { //#fec type turns into #ffeecc
	  $r = hexdec(substr($hex,0,1).substr($hex,0,1));
	  $g = hexdec(substr($hex,1,1).substr($hex,1,1));
	  $b = hexdec(substr($hex,2,1).substr($hex,2,1));
	} else { //#ffeecc type
	  $r = hexdec(substr($hex,0,2));
	  $g = hexdec(substr($hex,2,2));
	  $b = hexdec(substr($hex,4,2));
	}
	$rgb = array($r, $g, $b);
	//return implode(",", $rgb); // returns the rgb values separated by commas
	return $rgb; // returns an array with the rgb values
}

/*
 notes for graphing style scores
 ===============================
 styles order
select * FROM (demog INNER JOIN contact ON demog.ID=contact.ID) INNER JOIN userInfo ON demog.ID=userInfo.ID where groupcode=1289 and demog.id=33577

select * FROM (demog INNER JOIN contact ON demog.ID=contact.ID) INNER JOIN userInfo ON demog.ID=userInfo.ID where groupcode=1289 and demog.id=33486

style1, style2, style3, style4,... style9, cmean <== userinfo table
style1 = intrinsic
style2 = competitive
style3 = power
style4 = personal
style5 = social
style6 = entrusting
style7 = collaborative
style8 = contributory
style9 = vicarious
cmean
*/

<div class="wikidoc">
<p>SharpLightReporting involves two steps for report creation. The <B>first step is template creation</B> and the <B>second step involves data model creation</B>.&nbsp;</p>
<p><strong>DONATE USD 5 &nbsp; &nbsp; &nbsp; &nbsp; &nbsp; &nbsp;</strong><a href="https://www.paypal.com/cgi-bin/webscr?cmd=_s-xclick&hosted_button_id=2AY3UKWS94SGN"><img src="https://www.paypal.com/en_US/i/btn/btn_donate_LG.gif" alt="Donate" width="80" height="21">
</a></p>
<p><strong>DONATE USD 10 &nbsp; &nbsp; &nbsp; &nbsp; &nbsp;</strong><a href="https://www.paypal.com/cgi-bin/webscr?cmd=_s-xclick&hosted_button_id=VUNNZYGHXUKQN"><img src="https://www.paypal.com/en_US/i/btn/btn_donate_LG.gif" alt="Donate" width="80" height="21">
</a></p>
<p><strong>DONATE USD 25 &nbsp; &nbsp; &nbsp; &nbsp; &nbsp;</strong><a href="https://www.paypal.com/cgi-bin/webscr?cmd=_s-xclick&hosted_button_id=JWHHT228Z8L5Y"><img src="https://www.paypal.com/en_US/i/btn/btn_donate_LG.gif" alt="Donate" width="80" height="21">
</a></p>
<p><strong>DONATE USD 50 &nbsp; &nbsp; &nbsp; &nbsp; &nbsp;</strong><a href="https://www.paypal.com/cgi-bin/webscr?cmd=_s-xclick&hosted_button_id=QAQBYL3T635E4"><img src="https://www.paypal.com/en_US/i/btn/btn_donate_LG.gif" alt="Donate" width="80" height="21">
</a></p>
<p><strong>DONATE USD 100 &nbsp; &nbsp; &nbsp; &nbsp;</strong><a href="https://www.paypal.com/cgi-bin/webscr?cmd=_s-xclick&hosted_button_id=M59N3RAYGTEFA"><img src="https://www.paypal.com/en_US/i/btn/btn_donate_LG.gif" alt="Donate" width="80" height="21">
</a></p>
</div><div class="ClearBoth"></div>
<p>&nbsp;</p>
<p><em>Sample project could be downloaded from&nbsp;
https://github.com/himanshukodwani/sharplightreporting/blob/master/Sample.zip . 
Also, please change the referenced assembly in the sample project to the latest one. Easiest way is through Nuget.</em></p>
<p><strong>TemplateCreation</strong></p>
<p>To create a template, open any existing excel worksheet or create a new one. Add all the static data and formatting into the spreadsheet and leave the gap for dynamic data. Please keep in mind that the report engine parser flows downwards and then towards the right.
 This means it parses a row only once but each column is parsed for each and every row, parser flows to. &nbsp; In simple words report engine starts from the first cell of the row and moves towards the right then it goes to next row and then again it moves towards
 right.</p>
<p>The tags that SharpLightReporting define are as follows:</p>
<p>1)Report Tag(defines the bounds of the report).</p>
<p>2)Variable Tag(defines the name of the property whose value will be placed at the tags position).</p>
<p>3)Method Tag(defines the name of the parameter less method that will be called when the SharpLightReporting engine encounters this tag).</p>
<p>4)Vertical Repeater Tag(repeats defined portion of the spread sheet vertically down below).</p>
<p>5)Horizontal Repeater Tag(repeats defined portion of the spread sheet horizontally towards right).</p>
<p>6)CellFormat Tag (tells the reporting engine to set the basic data formatting of the cell when dynamic data is inserted or the cells position is changed).</p>
<p>7)Picture Tag(this tag informs the reporting engine when a dynamic picture needs to be added to the report and also the image source and type etc.).</p>
<p>8)Chart Tag (this tag helps to add charts dynamically to the report).</p>
<p>9)PageBreak Tag (Adds custom page break so that template designer can control what portion of the report needs to be shifted to next page).</p>
<p>10)Custom Tag (When SharpLightReporting engine encounters this tag it calls an event with position of this tag and base SLDocument as parameters, users can do whatever they want with the report document using underneath SpreadsheetLight spreadsheet automation).</p>
<p>11)DeleteRow Tag (deletes a row after report processing).</p>
<p>12)DeleteCol Tag (deletes a col after report processing).</p>
<p><strong>Report Data Model Creation</strong></p>
<p>Report data model creation is very simple. Just create any .Net class and implement IReportModel interface. This is a blank interface so involves no extra coding. Define all the variables(properties, not fields), methods that you have put inside the template.
 Make them fetch and transform data the way you want it and that is it.</p>
<p><strong>Running The Reporting Engine</strong></p>
<p>Create a new instance of SharpLightReporting.ReportEngine class and call the method ProcessReport with the parameters :template file (file name as string or file as stream) and output file name or stream and the ReportDataModel. It's done. !!!</p>
<p>******************************************************************************</p>
<p><strong><span style="font-size:14.0pt">Template Tag Reference</span></strong></p>
<p><em>Rules : Tags should be defined exactly as mentioned in the example: &lt;variable is not same as &lt; variable i.e . space after and before angular brackets are not allowed.
</em></p>
<p><em>Try using all tags in lower case except the name of the property or method in variable and method tags. Name of property and method should be in the same case as defined in the report data model class.</em> &nbsp;</p>
<p><em>Tags may appear as xml but they are not xml and their values are not enclosed within double quotes.</em></p>
<p><em>Attributes within a tag are separated by comma. Forgetting a comma is a common mistake which you should avoid.</em></p>
<p><em>Rows and columns are refered with positive &nbsp;integer number values and start with index 1. Tags that work with rows and columns have
<strong>top</strong> and <strong>bottom</strong> attributes to hold row numbers and
<strong>left</strong> and <strong>right</strong> attributes to hold column numbers.</em></p>
<p><em>Repeater tags when defined within the bounds of another such tags should not have their bounds pointing outside the bounds of parent tags.</em></p>
<p><em>Templates must be saved in .xlsx format. This format is supported by excel 2007 and above and also by various open source and free office solutions. &nbsp;&nbsp;&nbsp;&nbsp;</em></p>
<p><em>##### in the examples below, means that you should put your own values in it&rsquo;s place.</em></p>
<p>1)<span style="font-size:7pt">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; </span>Report Tag : Report tag should be placed in the very first cell of the template spreadsheet. Report tag defines the bounds of the template and this is the minimum area that SharpLightReport
 engine parses. If this tag is not mentioned in the very first row and the first column of the spread sheet template that the sheet will not be parsed.</p>
<p>&nbsp;</p>
<p>Syntax: &nbsp;&lt;report left=#####, right=#####, top=#####, bottom=#####/&gt; &nbsp;e.g. &lt;report left=1, right=20, top=2, bottom=42/&gt;</p>
<p>&nbsp;</p>
<p>2)<span style="font-size:7pt">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; </span>Variable Tag : Variable tag holds the name of the property whose value is pushed into the section of the report template that defines this tag. Please note that it defines the name of the
 property and not the field. This tag could be used as a value placeholder within another tag also. Please see vertical repeater tag example below. &nbsp;</p>
<p>Syntax : &lt;variable name=#####/&gt; &nbsp;e.g. &lt;variable name=InvoiceNo/&gt;</p>
<p>3)<span style="font-size:7pt">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; </span>Method Tag : This tag defines a name of a parameter less method that returns void. The method this tag defines is called whenever the report engine encounters this tag. Method name should
 be exactly as defined in code.</p>
<p>&nbsp;</p>
<p>Syntax: &lt;method name=##### /&gt; e.g. &lt;method name=MoveToNextRecord /&gt;</p>
<p>&nbsp;</p>
<p>4)<span style="font-size:7pt">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; </span>&nbsp;Cell format tag : Cell format tag defines the format of the cell that should be enforced when ever the reporting engine encounters this tag. This tag could be put inside a report cell
 along side any other tag or static value. This provides certain control over the format of the cell value when the value of such cell is copied or moved. This tag ensures that the formatting is kept intact.</p>
<p>&nbsp;</p>
<p>Syntax : &lt;cellformat =#####/&gt; e.g. &lt;cellformat =decimal /&gt;</p>
<p>&nbsp;</p>
<p><em>Other &nbsp;values that this tag can contain are : <strong>number, datetime, currency, decimal, bool, text</strong>. Default is text when cell format could not be correctly evaluated or not defined.</em></p>
<p>&nbsp;</p>
<p>5)<span style="font-size:7pt">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; </span>Delete row tag : SharpLightReport engine deletes the row defining this tag after completely processing the report &nbsp;template.</p>
<p>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; Syntax: &lt;deleterow/&gt;</p>
<p>6)<span style="font-size:7pt">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; </span>&nbsp;Delete column tag: Same as delete row tag but deletes the column instead.</p>
<p>&nbsp;</p>
<p>Syntax: &lt;deletecol/&gt;</p>
<p>&nbsp;</p>
<p>7)<span style="font-size:7pt">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; </span>Vertical repeater tag: This tags repeats the defined bounds vertically. Attributes that are part of this tag are
<strong>top</strong>, <strong>bottom</strong>(which define top index and bottom index of the rows which contain the section that has to be repeated),<strong>left</strong> and
<strong>right</strong>(define left index and right index of the columns that contain the section that needs to be repeated. These attributes are mandatory along with the
<strong>frequency</strong> attribute. <strong>Mode</strong> attribute defines how the section will be repeated i.e by
<strong>insert</strong>ing new rows below or by <strong>shift</strong>ing the values of the cells below or by
<strong>overwrit</strong>ing the values of the cells below. &nbsp;Please note that any kind of repeater when defined within another repeater should not point outside the bounds of parent repeater.</p>
<p>&nbsp;</p>
<p>Syntax: &lt;vertrepeat top=####, bottom=#####, left=#####, right=#####, frequency=#####, mode=#####&nbsp; /&gt;</p>
<p>e.g.</p>
<p>&lt;vertrepeat top=12, bottom=15, left=1, right=10, frequency=5, mode=shift&nbsp; /&gt;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
<strong>or</strong></p>
<p>&lt;vertrepeat top=12, bottom=15, left=1, right=10, frequency=&lt;variable name=Count/&gt;, mode=shift&nbsp; /&gt;</p>
<p><em>Mode attribute can hold <strong>shift, insert, overwrite </strong>as values. Default for vertical repeater &nbsp;is insert and for horizontal repeater is shift.</em></p>
<p><em>&nbsp;</em></p>
<p>8)<span style="font-size:7pt">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; </span>Horizontal repeater tag: This tag is similar to vertical repeater tag but repeats the defined bounds horizontally . Default mode of this tag is shift unless specified otherwise.</p>
<p>Syntax : &lt;horizrepeat top=#####, bottom=#####, left=#####, right =#####, frequency = #####, mode=##### /&gt;</p>
<p>e.g.</p>
<p>&lt;horizrepeat top=21, bottom=24, left=3, right =3, frequency = 2, mode=overwrite /&gt;</p>
<p>9)<span style="font-size:7pt">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; </span>Custom page break tag : This tag puts a custom page break&nbsp; on top and left edge of the cell that defines it.</p>
<p>&nbsp;</p>
<p>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; Syntax: &lt;pagebreak/&gt;</p>
<p>&nbsp;</p>
<p>10)<span style="font-size:7pt">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</span>Picture tag : This tag is used to put a dynamic image on the report. Image data could come from a class property, file reference or a web reference. One can also define the size of the image.&nbsp;
 Picture size could be defined in cms, inches or emu. Position of the image is relative to the position of the tag. &nbsp;This tag defines following attributes:</p>
<p>&nbsp;</p>
<p>name : This is optional attribute. One can provide a name to a picture for programmatic access to it.</p>
<p>ref: This holds the complete file reference or web reference or property name from where the picture data has to be fetched.</p>
<p>reftype: This tells the reporting engine that the value that ref attribute holds is a property or a local file or a web address. Values that this attribute holds are
<strong>file, prop, web.</strong></p>
<p>format: This attribute informs the reporting engine about the picture format. It can have following values: jpeg, wmf, tif, png, pcx, ico, gif, emf.</p>
<p>widthcm or widthemu or widthinch: This attributes holds the width of the image.</p>
<p>heightcm &nbsp;or heightemu or heightinch: This attribute holds the height of the image.</p>
<p>addtocolpos : Contains a decimal number which will be added to the current column position of the picture. E.g. 2.5 will add two and half columns to the current picture position.</p>
<p>addtorowpos: Contains a decimal number which will be added to the current row position of the picture. E.g. 2.5 will add two and half rows to the current picture position.</p>
<p>&nbsp;</p>
<p>Syntax:</p>
<p>&lt;pic name=#####, ref=#####, reftype=#####, format=#####, widthcm=#####, heightcm=#####, addtocolpos=#####, addtorowpos=##### /&gt;</p>
<p>e.g.</p>
<p>&lt;pic name=itempic, ref=clothes.jpg, reftype=file, format=jpeg, widthcm=14.29, heightcm=10.58, addtocolpos=1.5, addtorowpos=2.5 /&gt;</p>
<p>&nbsp;</p>
<p>1)<span style="font-size:7pt">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; </span>Chart tag : This tag helps to create a dynamic chart within the report. Position of the chart is relative to the situation of the tag in the template. Bounds described within the tag determine
 the data zone for which the chart will be created. &nbsp;Attributes used within this tag are as follows :</p>
<p>name: This attribute gives a meaningful name to the chart. It could be used in conjunction with a variable tag. The name attribute is very handy when one needs to change chart type programmatically by prescribing to
<em>&ldquo;</em><em><span style="font-size:9.5pt">SetChartTypeAndStyle&rdquo;</span></em><span style="font-size:9.5pt"> event.</span></p>
<p><span style="font-size:9.5pt">charttype: This attribute describes the type of chart that needs to be created. Underlying SpreadsheetLight library supports many different types of charts and their customization.But in the present version of SharpLightReporting
 we can add only these charttype through template tag, although one can subscribe to SetChartTypeAndStyle event and change the chart type programmatically to any chart type that SpreadsheetLight supports. Values that this attribute can take are:
<strong><em>pie, bar, line, area, bubble, doughnut, surface and radar</em></strong>. If you do not put this attribute into the chart tag than by default
<strong><em>clustered bar</em></strong> chart will be created. </span></p>
<p><span style="font-size:9.5pt">&nbsp;</span></p>
<p><span style="font-size:9.5pt">style: It is a positive integer value starting from
<strong><em>1 to 48</em></strong>. This means any of the chart type described above can be rendered in 48 different ways.</span></p>
<p><span style="font-size:9.5pt">&nbsp;</span></p>
<p><span style="font-size:9.5pt">width: Chart width in columns</span></p>
<p><span style="font-size:9.5pt">height: Chart height in rows</span></p>
<p><span style="font-size:9.5pt">&nbsp;</span></p>
<p><span style="font-size:9.5pt">top, bottom : chart&rsquo;s data zone&rsquo;s top and bottom row.</span></p>
<p><span style="font-size:9.5pt">left, right: chart&rsquo;s data zone&rsquo;s left and right column.</span></p>
<p><span style="font-size:9.5pt">&nbsp;</span></p>
<p><span style="font-size:9.5pt">addtorowpos: Adds mentioned floating point value to the charts top-left starting row position. This value is in rows and not in cms/emu/inches. (supported in version 1.0.2 and above)</span></p>
<p><span style="font-size:9.5pt">addtocolpos: Adds mentioned floating point value to the charts top-left starting column position. This value is in columns and not in cms/emu/inches. (supported in version 1.0.2 and above)</span></p>
<p><span style="font-size:9.5pt">&nbsp;</span></p>
<p><span style="font-size:9.5pt">&nbsp;&nbsp;&nbsp;</span></p>
<p><span style="font-size:9.5pt">Syntax:</span></p>
<p><span style="font-size:9.5pt">&nbsp;</span></p>
<p><span style="font-size:9.5pt">&lt;chart name=#####, width= #####, height=#####, top=#####, bottom=#####, left=#####, right=#####, type=#####, &nbsp;style=#####, addtorowpos=#####, addtocolpos=##### /&gt;</span></p>
<p><span style="font-size:9.5pt">&nbsp;</span></p>
<p><span style="font-size:9.5pt">e.g.</span></p>
<p><span style="font-size:9.5pt">&nbsp;</span></p>
<p><span style="font-size:9.5pt">&lt;chart name=test, width= 8, height=15, top=20, bottom=24, left=1, right=7, style=48, addtorowpos=1.5, addtocolpos=2.5 /&gt;</span></p>
<p><strong><span style="font-size:9.5pt">Or</span></strong></p>
<p><span style="font-size:9.5pt">&lt;chart name=test, width= 8, height=15, top=20, bottom=24, left=1, right=7,style=48/&gt;</span></p>
<p><strong><span style="font-size:9.5pt">Or</span></strong></p>
<p><span style="font-size:9.5pt">&lt;chart name=test, width= 8, height=15, top=20, bottom=24, left=1, right=7, type=pie, &nbsp;style=48, addtorowpos=1.5, addtocolpos=2.5 /&gt;</span></p>
<p><span style="font-size:9.5pt">Starting from version 1.0.70 you can directly mention SpreadsheetLight's enum value as&nbsp;type parameter of chart tag to get access to so many more different types of charts
<br>
eg:<br>
&lt;chart name=test, width= 8, height=15, top=20, bottom=24, left=1, right=7, type=<em><strong>SLBarChartType.StackedHorizontalCone</strong></em>, &amp;nbsp;style=48, addtorowpos=1.5, addtocolpos=2.5&nbsp;&gt;</span></p>
<p><span style="font-size:9.5pt">Please check the enums available as below :</span></p>
<p>&nbsp;</p>
<pre><span>SLAreaChartType<br></span></pre>
<table id="memberList" frame="lhs" cellpadding="2">
<tbody>
<tr>
<td><span>Area</span></td>
<td>0</td>
<td>Area.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>StackedArea</span></td>
<td>1</td>
<td>Stacked Area.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>StackedAreaMax</span></td>
<td>2</td>
<td>100% Stacked Area.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>Area3D</span></td>
<td>3</td>
<td>3D Area.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>StackedArea3D</span></td>
<td>4</td>
<td>Stacked Area in 3D.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>StackedAreaMax3D</span></td>
</tr>
</tbody>
</table>
<pre><span>SLBarChartType<br><br></span></pre>
<table id="memberList" frame="lhs" cellpadding="2">
<tbody>
<tr>
<td>&nbsp;</td>
<td><span>ClusteredBar</span></td>
<td>0</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>StackedBar</span></td>
<td>1</td>
<td>Stacked Bar.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>StackedBarMax</span></td>
<td>2</td>
<td>100% Stacked Bar.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>ClusteredBar3D</span></td>
<td>3</td>
<td>Clustered Bar in 3D.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>StackedBar3D</span></td>
<td>4</td>
<td>Stacked Bar in 3D.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>StackedBarMax3D</span></td>
<td>5</td>
<td>100% Stacked Bar in 3D.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>ClusteredHorizontalCylinder</span></td>
<td>6</td>
<td>Clustered Horizontal Cylinder.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>StackedHorizontalCylinder</span></td>
<td>7</td>
<td>Stacked Horizontal Cylinder.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>StackedHorizontalCylinderMax</span></td>
<td>8</td>
<td>100% Stacked Horizontal Cylinder.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>ClusteredHorizontalCone</span></td>
<td>9</td>
<td>Clustered Horizontal Cone.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>StackedHorizontalCone</span></td>
<td>10</td>
<td>Stacked Horizontal Cone.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>StackedHorizontalConeMax</span></td>
<td>11</td>
<td>100% Stacked Horizontal Cone.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>ClusteredHorizontalPyramid</span></td>
<td>12</td>
<td>Clustered Horizontal Pyramid.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>StackedHorizontalPyramid</span></td>
<td>13</td>
<td>Stacked Horizontal Pyramid.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>StackedHorizontalPyramidMax</span></td>
<td>14</td>
<td>100% Stacked Horizontal Pyramid.&nbsp;</td>
</tr>
</tbody>
</table>
<pre><span>SLBubbleChartType<br><br></span></pre>
<table id="memberList" frame="lhs" cellpadding="2">
<tbody>
<tr>
<td><span>Bubble</span></td>
<td>0</td>
<td>Bubble.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>Bubble3D</span></td>
<td>1</td>
<td>Bubble with a 3D effect.&nbsp;</td>
</tr>
</tbody>
</table>
<p>&nbsp;</p>
<pre><span>SLPieChartType<br><br></span></pre>
<table id="memberList" frame="lhs" cellpadding="2">
<tbody>
<tr>
<td><span>Pie</span></td>
<td>0</td>
<td>Pie.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>Pie3D</span></td>
<td>1</td>
<td>Pie in 3D.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>PieOfPie</span></td>
<td>2</td>
<td>Pie of Pie.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>ExplodedPie</span></td>
<td>3</td>
<td>Exploded Pie.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>ExplodedPie3D</span></td>
<td>4</td>
<td>Exploded Pie in 3D.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>BarOfPie</span></td>
<td>5</td>
<td>Bar of Pie&nbsp;</td>
</tr>
</tbody>
</table>
<pre><span>&nbsp;</span></pre>
<pre><span>SLLineChartType<br><br></span></pre>
<table id="memberList" frame="lhs" cellpadding="2">
<tbody>
<tr>
<td><span>Line</span></td>
<td>0</td>
<td>Line.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>StackedLine</span></td>
<td>1</td>
<td>Stacked Line.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>StackedLineMax</span></td>
<td>2</td>
<td>100% Stacked Line.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>LineWithMarkers</span></td>
<td>3</td>
<td>Line with Markers.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>StackedLineWithMarkers</span></td>
<td>4</td>
<td>Stacked Line with Markers.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>StackedLineWithMarkersMax</span></td>
<td>5</td>
<td>100% Stacked Line with Markers.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>Line3D</span></td>
<td>6</td>
<td>3D Line.&nbsp;</td>
</tr>
</tbody>
</table>
<p>&nbsp;</p>
<pre><span>SLDoughnutChartType<br><br></span></pre>
<table id="memberList" frame="lhs" cellpadding="2">
<tbody>
<tr>
<td><span>Doughnut</span></td>
<td>0</td>
<td>Doughnut.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>ExplodedDoughnut</span></td>
<td>1</td>
<td>Exploded Doughnut.&nbsp;</td>
</tr>
</tbody>
</table>
<p>&nbsp;</p>
<pre><span>SLSurfaceChartType<br><br></span></pre>
<table id="memberList" frame="lhs" cellpadding="2">
<tbody>
<tr>
<td><span>Surface3D</span></td>
<td>0</td>
<td>3D Surface.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>WireframeSurface3D</span></td>
<td>1</td>
<td>Wiredframe 3D Surface.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>Contour</span></td>
<td>2</td>
<td>Contour.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>WireframeContour</span></td>
<td>3</td>
<td>Wireframe Contour.</td>
</tr>
</tbody>
</table>
<p>&nbsp;</p>
<pre><span>SLRadarChartType<br><br></span></pre>
<table id="memberList" frame="lhs" cellpadding="2">
<tbody>
<tr>
<td><span>Radar</span></td>
<td>0</td>
<td>Radar.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>RadarWithMarkers</span></td>
<td>1</td>
<td>Radar with Markers.</td>
</tr>
<tr>
<td>&nbsp;</td>
<td><span>FilledRadar</span></td>
<td>2</td>
<td>Filled Radar.&nbsp;</td>
</tr>
</tbody>
</table>

Understanding the program structure->
This programming library(SharpLightReporting) reads the excel template and data model provided to it and generates the spreadsheet report using another program library called spreadsheetlight(used for reading, writing and modifying spreadsheet file). The generated report can be viewed by any spreadsheet viewer/application or developers may use unvell.Reogrid control in their applications to render the output to the end-user.
SharpLightReporting is a reporting tool that handles above tags and understands report design, fetches and reads the data provided to it and fills out the report template. It also calls methods in the data model which might help a developer to control the flow of the data to the report.

<p>*******************************************************************************************</p>
<p><strong>DONATE USD 5 &nbsp; &nbsp; &nbsp; &nbsp; &nbsp; &nbsp;</strong><a href="https://www.paypal.com/cgi-bin/webscr?cmd=_s-xclick&hosted_button_id=2AY3UKWS94SGN"><img src="https://www.paypal.com/en_US/i/btn/btn_donate_LG.gif" alt="Donate" width="80" height="21">
</a></p>
<p><strong>DONATE USD 10 &nbsp; &nbsp; &nbsp; &nbsp; &nbsp;</strong><a href="https://www.paypal.com/cgi-bin/webscr?cmd=_s-xclick&hosted_button_id=VUNNZYGHXUKQN"><img src="https://www.paypal.com/en_US/i/btn/btn_donate_LG.gif" alt="Donate" width="80" height="21">
</a></p>
<p><strong>DONATE USD 25 &nbsp; &nbsp; &nbsp; &nbsp; &nbsp;</strong><a href="https://www.paypal.com/cgi-bin/webscr?cmd=_s-xclick&hosted_button_id=JWHHT228Z8L5Y"><img src="https://www.paypal.com/en_US/i/btn/btn_donate_LG.gif" alt="Donate" width="80" height="21">
</a></p>
<p><strong>DONATE USD 50 &nbsp; &nbsp; &nbsp; &nbsp; &nbsp;</strong><a href="https://www.paypal.com/cgi-bin/webscr?cmd=_s-xclick&hosted_button_id=QAQBYL3T635E4"><img src="https://www.paypal.com/en_US/i/btn/btn_donate_LG.gif" alt="Donate" width="80" height="21">
</a></p>
<p><strong>DONATE USD 100 &nbsp; &nbsp; &nbsp; &nbsp;</strong><a href="https://www.paypal.com/cgi-bin/webscr?cmd=_s-xclick&hosted_button_id=M59N3RAYGTEFA"><img src="https://www.paypal.com/en_US/i/btn/btn_donate_LG.gif" alt="Donate" width="80" height="21">
</a></p>
</div><div class="ClearBoth"></div>

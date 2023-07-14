We'll be deep diving into the functions defined in the code as well as the variables that are defined in each function. 

Each function will have it's own table of variables defined in it along with it's data type and usecase. This will help the users understand all the different modules of the code.



## 1. Global Variables

* THe following are the set of variables initially defined which will be used throughout the code


<html xmlns:v="urn:schemas-microsoft-com:vml"
xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:x="urn:schemas-microsoft-com:office:excel"
xmlns="http://www.w3.org/TR/REC-html40">

<head>

<meta name=ProgId content=Excel.Sheet>
<meta name=Generator content="Microsoft Excel 15">
<link id=Main-File rel=Main-File
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip.htm">
<link rel=File-List
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip_filelist.xml">
<!--table
	{mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";}
@page
	{margin:.75in .7in .75in .7in;
	mso-header-margin:.3in;
	mso-footer-margin:.3in;}
tr
	{mso-height-source:auto;}
col
	{mso-width-source:auto;}
br
	{mso-data-placement:same-cell;}
td
	{padding-top:1px;
	padding-right:1px;
	padding-left:1px;
	mso-ignore:padding;
	color:black;
	font-size:12.0pt;
	font-weight:400;
	font-style:normal;
	text-decoration:none;
	font-family:Calibri, sans-serif;
	mso-font-charset:0;
	mso-number-format:General;
	text-align:general;
	vertical-align:bottom;
	border:none;
	mso-background-source:auto;
	mso-pattern:auto;
	mso-protection:locked visible;
	white-space:nowrap;
	mso-rotate:0;}
.xl65
	{color:black;
	font-size:11.0pt;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
.xl66
	{color:black;
	font-size:11.0pt;
	font-weight:700;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
-->
</head>
<body link="#0563C1" vlink="#954F72">


Variable | Type | Remarks | Definition
-- | -- | -- | --
`marico_df` | pandas dataframe | |  to store the details of Marico's retailers
`gmap_df` | pandas dataframe | | to store the details of retailers fetched from Google Maps
`sql_credential` | dictionary | | stores the login credentials used for accessing snowflake database
`conn` | sqlalchemy engine | | sqlalchemy instance of a snowflake engine which will be used to connect to our database
`st.session_state` | streamlit component | | a session state instance in streamlit which will keep track of value changes in variables
`input_df` | pandas dataframe | | to store the retailer codes of the retailers to be compared; base for the data to be displayed on streamlit
`row` | int | | dynamically stores the number of rows in `input_df`
`col` | int | | stores the number of columns in `input_df`
`i` | int | | acts as a count to iterate through the different values in `input_df`
`matching_df` | pandas dataframe | | stores the details of the retailers who ARE a match according to the user
`not_matching_df` | pandas dataframe | | stores the details of the retailers who are NOT a match according to the user
`maybe_df` | pandas dataframe | | stores the details of the retailers who MIGHT be a match according to the user
`placeholder` | streamlit component | | defined as a blank space on screen (similar to < div > in HTML)
`btn_match` | streamlit component | | a button defined in streamlit to be displayed / clicked
`btn_nomatch` | streamlit component | | a button defined in streamlit to be displayed / clicked
`btn_maybe` | streamlit component | | a button defined in streamlit to be displayed / clicked
`btn_submit` | streamlit component | | a button defined in streamlit to be displayed / clicked

</body>
</html>


## 2. def _display_tables(marico_i, gmap_i, color, value)_

* This function displays the different attributes of the retailers in a tabular format along with a predicted Match Percent for the 2 retailers

### <ins>Variables</ins>

<html xmlns:v="urn:schemas-microsoft-com:vml"
xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:x="urn:schemas-microsoft-com:office:excel"
xmlns="http://www.w3.org/TR/REC-html40">

<head>

<meta name=ProgId content=Excel.Sheet>
<meta name=Generator content="Microsoft Excel 15">
<link id=Main-File rel=Main-File
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip.htm">
<link rel=File-List
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip_filelist.xml">
<!--table
	{mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";}
@page
	{margin:.75in .7in .75in .7in;
	mso-header-margin:.3in;
	mso-footer-margin:.3in;}
tr
	{mso-height-source:auto;}
col
	{mso-width-source:auto;}
br
	{mso-data-placement:same-cell;}
td
	{padding-top:1px;
	padding-right:1px;
	padding-left:1px;
	mso-ignore:padding;
	color:black;
	font-size:12.0pt;
	font-weight:400;
	font-style:normal;
	text-decoration:none;
	font-family:Calibri, sans-serif;
	mso-font-charset:0;
	mso-number-format:General;
	text-align:general;
	vertical-align:bottom;
	border:none;
	mso-background-source:auto;
	mso-pattern:auto;
	mso-protection:locked visible;
	white-space:nowrap;
	mso-rotate:0;}
.xl65
	{color:black;
	font-size:11.0pt;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
.xl66
	{color:black;
	font-size:11.0pt;
	font-weight:700;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
-->
</head>
<body link="#0563C1" vlink="#954F72">


Variable | Type | Remarks | Definition
-- | -- | -- | --
`marico_i` | int | | index variable pointing to the row of which the data in `marico_df` is to be displayed
`gmap_i` | int | | index variable pointing to the row of which the data in `gmap_df` is to be displayed
`value` | int | | the predicted match percent between the two retailers displayed from a model
`color` | string | | a CSS element; text color for the content displayed on the screen depending on the match percent `value`
`table_header` | string | | stores the HTML code which displays a table along with images
`streamlit_css` | string | | stores the CSS code which will be used to render the table
`hide_streamlit_style` | string | | code to hide the footer in streamlit
`marico_ret_code` | string | | stores the current retailer code from Marico's list of retailers; acts as an index pointer
`marico_index` | int | | index variable pointing to the row of which the data in `marico_df` is to be displayed
`place_id` | string | | stores the current retailer code from Google Maps's list of retailers; acts as an index pointer
`gmap_index` | int | | index variable pointing to the row of which the data in `gmap_df` is to be displayed


</body>
</html>


## 3. def _onMatch()_

* Function which runs when the `Match` button is clicked; stores the details of the matched retailers in a database

### <ins>Variables</ins>

<html xmlns:v="urn:schemas-microsoft-com:vml"
xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:x="urn:schemas-microsoft-com:office:excel"
xmlns="http://www.w3.org/TR/REC-html40">

<head>

<meta name=ProgId content=Excel.Sheet>
<meta name=Generator content="Microsoft Excel 15">
<link id=Main-File rel=Main-File
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip.htm">
<link rel=File-List
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip_filelist.xml">
<!--table
	{mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";}
@page
	{margin:.75in .7in .75in .7in;
	mso-header-margin:.3in;
	mso-footer-margin:.3in;}
tr
	{mso-height-source:auto;}
col
	{mso-width-source:auto;}
br
	{mso-data-placement:same-cell;}
td
	{padding-top:1px;
	padding-right:1px;
	padding-left:1px;
	mso-ignore:padding;
	color:black;
	font-size:12.0pt;
	font-weight:400;
	font-style:normal;
	text-decoration:none;
	font-family:Calibri, sans-serif;
	mso-font-charset:0;
	mso-number-format:General;
	text-align:general;
	vertical-align:bottom;
	border:none;
	mso-background-source:auto;
	mso-pattern:auto;
	mso-protection:locked visible;
	white-space:nowrap;
	mso-rotate:0;}
.xl65
	{color:black;
	font-size:11.0pt;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
.xl66
	{color:black;
	font-size:11.0pt;
	font-weight:700;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
-->
</head>
<body link="#0563C1" vlink="#954F72">


Variable | Type | Remarks | Definition
-- | -- | -- | --
`value` | int | | the predicted match percent between the two retailers displayed from a model
`color` | string | | a CSS element; text color for the content displayed on the screen depending on the match percent `value`
`marico_ret_code` | string | | stores the current retailer code from Marico's list of retailers; acts as an index pointer
`marico_index` | int | | index variable pointing to the row of which the data in `marico_df` is to be displayed
`place_id` | string | | stores the current retailer code from Google Maps's list of retailers; acts as an index pointer
`gmap_index` | int | | index variable pointing to the row of which the data in `gmap_df` is to be displayed

</body>
</html>


## 4. def _onNoMatch()_

* Function which runs when the `Not a match` button is clicked; stores the details of the un-matched retailers in a database


### <ins>Variables</ins>

<html xmlns:v="urn:schemas-microsoft-com:vml"
xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:x="urn:schemas-microsoft-com:office:excel"
xmlns="http://www.w3.org/TR/REC-html40">

<head>

<meta name=ProgId content=Excel.Sheet>
<meta name=Generator content="Microsoft Excel 15">
<link id=Main-File rel=Main-File
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip.htm">
<link rel=File-List
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip_filelist.xml">
<!--table
	{mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";}
@page
	{margin:.75in .7in .75in .7in;
	mso-header-margin:.3in;
	mso-footer-margin:.3in;}
tr
	{mso-height-source:auto;}
col
	{mso-width-source:auto;}
br
	{mso-data-placement:same-cell;}
td
	{padding-top:1px;
	padding-right:1px;
	padding-left:1px;
	mso-ignore:padding;
	color:black;
	font-size:12.0pt;
	font-weight:400;
	font-style:normal;
	text-decoration:none;
	font-family:Calibri, sans-serif;
	mso-font-charset:0;
	mso-number-format:General;
	text-align:general;
	vertical-align:bottom;
	border:none;
	mso-background-source:auto;
	mso-pattern:auto;
	mso-protection:locked visible;
	white-space:nowrap;
	mso-rotate:0;}
.xl65
	{color:black;
	font-size:11.0pt;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
.xl66
	{color:black;
	font-size:11.0pt;
	font-weight:700;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
-->
</head>
<body link="#0563C1" vlink="#954F72">


Variable | Type | Remarks | Definition
-- | -- | -- | --
`value` | int | | the predicted match percent between the two retailers displayed from a model
`color` | string | | a CSS element; text color for the content displayed on the screen depending on the match percent `value`
`marico_ret_code` | string | | stores the current retailer code from Marico's list of retailers; acts as an index pointer
`marico_index` | int | | index variable pointing to the row of which the data in `marico_df` is to be displayed
`place_id` | string | | stores the current retailer code from Google Maps's list of retailers; acts as an index pointer
`gmap_index` | int | | index variable pointing to the row of which the data in `gmap_df` is to be displayed


</body>
</html>



## 5. def _onMaybe()_

* Function which runs when the `Maybe` button is clicked; stores the details of these retailers in a database in a seperate database.


### <ins>Variables</ins>

<html xmlns:v="urn:schemas-microsoft-com:vml"
xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:x="urn:schemas-microsoft-com:office:excel"
xmlns="http://www.w3.org/TR/REC-html40">

<head>

<meta name=ProgId content=Excel.Sheet>
<meta name=Generator content="Microsoft Excel 15">
<link id=Main-File rel=Main-File
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip.htm">
<link rel=File-List
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip_filelist.xml">
<!--table
	{mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";}
@page
	{margin:.75in .7in .75in .7in;
	mso-header-margin:.3in;
	mso-footer-margin:.3in;}
tr
	{mso-height-source:auto;}
col
	{mso-width-source:auto;}
br
	{mso-data-placement:same-cell;}
td
	{padding-top:1px;
	padding-right:1px;
	padding-left:1px;
	mso-ignore:padding;
	color:black;
	font-size:12.0pt;
	font-weight:400;
	font-style:normal;
	text-decoration:none;
	font-family:Calibri, sans-serif;
	mso-font-charset:0;
	mso-number-format:General;
	text-align:general;
	vertical-align:bottom;
	border:none;
	mso-background-source:auto;
	mso-pattern:auto;
	mso-protection:locked visible;
	white-space:nowrap;
	mso-rotate:0;}
.xl65
	{color:black;
	font-size:11.0pt;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
.xl66
	{color:black;
	font-size:11.0pt;
	font-weight:700;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
-->
</head>
<body link="#0563C1" vlink="#954F72">


Variable | Type | Remarks | Definition
-- | -- | -- | --
`value` | int | | the predicted match percent between the two retailers displayed from a model
`color` | string | | a CSS element; text color for the content displayed on the screen depending on the match percent `value`
`marico_ret_code` | string | | stores the current retailer code from Marico's list of retailers; acts as an index pointer
`marico_index` | int | | index variable pointing to the row of which the data in `marico_df` is to be displayed
`place_id` | string | | stores the current retailer code from Google Maps's list of retailers; acts as an index pointer
`gmap_index` | int | | index variable pointing to the row of which the data in `gmap_df` is to be displayed

</body>
</html>


## 6. def _onSubmit()_

* Function which runs when the `Submit` button is clicked; user's responses are stored in the database and cannot be rolled back


### <ins>Variables</ins>

<html xmlns:v="urn:schemas-microsoft-com:vml"
xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:x="urn:schemas-microsoft-com:office:excel"
xmlns="http://www.w3.org/TR/REC-html40">

<head>

<meta name=ProgId content=Excel.Sheet>
<meta name=Generator content="Microsoft Excel 15">
<link id=Main-File rel=Main-File
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip.htm">
<link rel=File-List
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip_filelist.xml">
<!--table
	{mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";}
@page
	{margin:.75in .7in .75in .7in;
	mso-header-margin:.3in;
	mso-footer-margin:.3in;}
tr
	{mso-height-source:auto;}
col
	{mso-width-source:auto;}
br
	{mso-data-placement:same-cell;}
td
	{padding-top:1px;
	padding-right:1px;
	padding-left:1px;
	mso-ignore:padding;
	color:black;
	font-size:12.0pt;
	font-weight:400;
	font-style:normal;
	text-decoration:none;
	font-family:Calibri, sans-serif;
	mso-font-charset:0;
	mso-number-format:General;
	text-align:general;
	vertical-align:bottom;
	border:none;
	mso-background-source:auto;
	mso-pattern:auto;
	mso-protection:locked visible;
	white-space:nowrap;
	mso-rotate:0;}
.xl65
	{color:black;
	font-size:11.0pt;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
.xl66
	{color:black;
	font-size:11.0pt;
	font-weight:700;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
-->
</head>
<body link="#0563C1" vlink="#954F72">

Variable | Type | Remarks | Definition
-- | -- | -- | --
`value` | int | | the predicted match percent between the two retailers displayed from a model
`color` | string | | a CSS element; text color for the content displayed on the screen depending on the match percent `value`
`marico_ret_code` | string | | stores the current retailer code from Marico's list of retailers; acts as an index pointer
`marico_index` | int | | index variable pointing to the row of which the data in `marico_df` is to be displayed
`place_id` | string | | stores the current retailer code from Google Maps's list of retailers; acts as an index pointer
`gmap_index` | int | | index variable pointing to the row of which the data in `gmap_df` is to be displayed
`input_df_copy` | pandas dataframe | | a replica of the `input_df`; defined so that original dataframe isn't altered; ultimately, this is the data that is pushed into snowflake

</body>
</html>



## 7. def _run_query(data, table)_

* Function to push `data` to snowflake.
* It establishes a sqlalchemy instance to connect to snowflake and passes the data in chunks.


### <ins>Variables</ins>

<html xmlns:v="urn:schemas-microsoft-com:vml"
xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:x="urn:schemas-microsoft-com:office:excel"
xmlns="http://www.w3.org/TR/REC-html40">

<head>

<meta name=ProgId content=Excel.Sheet>
<meta name=Generator content="Microsoft Excel 15">
<link id=Main-File rel=Main-File
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip.htm">
<link rel=File-List
href="file:////Users/aishwaryaverma/Library/Group%20Containers/UBF8T346G9.Office/TemporaryItems/msohtmlclip/clip_filelist.xml">
<!--table
	{mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";}
@page
	{margin:.75in .7in .75in .7in;
	mso-header-margin:.3in;
	mso-footer-margin:.3in;}
tr
	{mso-height-source:auto;}
col
	{mso-width-source:auto;}
br
	{mso-data-placement:same-cell;}
td
	{padding-top:1px;
	padding-right:1px;
	padding-left:1px;
	mso-ignore:padding;
	color:black;
	font-size:12.0pt;
	font-weight:400;
	font-style:normal;
	text-decoration:none;
	font-family:Calibri, sans-serif;
	mso-font-charset:0;
	mso-number-format:General;
	text-align:general;
	vertical-align:bottom;
	border:none;
	mso-background-source:auto;
	mso-pattern:auto;
	mso-protection:locked visible;
	white-space:nowrap;
	mso-rotate:0;}
.xl65
	{color:black;
	font-size:11.0pt;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
.xl66
	{color:black;
	font-size:11.0pt;
	font-weight:700;
	text-align:left;
	border:.5pt solid black;
	white-space:normal;}
-->
</head>
<body link="#0563C1" vlink="#954F72">


Variable | Type | Remarks | Definition
-- | -- | -- | --
`data` | pandas dataframe | | stores the data which is going to be pushed
`table` | string | | stores the table name in snowflake to which `data` is to be passed
`df` | pandas dataframe | | a copy of `data` so that original values aren't altered
`snowflake_table_name` | string | | stores the table name in snowflake to which `data` is to be passed
`df_array` | numpy array | | `df` divided into chunks of 15000 sot hat snowflake server isn't overloaded
`current_chunk` | int | | keeps a track of the current chunk being pushed into snowflake


</body>
</html>

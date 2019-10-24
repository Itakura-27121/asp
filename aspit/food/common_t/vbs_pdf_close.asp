<%@ Language=VBScript %>
<% Option Explicit %>
<!-- pdf_close.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../food/common_t/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, maximum-scale=1" />
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<script src="../../food/common/javascript/jquery.js"></script>
<script src="../../food/common/javascript/tablet.js"></script>
<style type="text/css" media="all">
#header {
    width: 100%;
    height: 80px;
    vertical-align:middle;
    background: -webkit-gradient(linear, center top, center bottom, from(ghostwhite), to(gainsboro));
    margin:0px;
    padding:0px;
}

</style>
</head>
<body>
<div id="header">
    <table height="100%" width="100%" valign="middle">
    <tr>
		<td width="10px"></td>
        <td align="left" valign="middle">
			<input type="button" value="•Â‚¶‚é" onclick="top.window.close();"
			 style="font-size:14pt;width:120px;height:50px;" id=button1 name=button1>
        </td>
    </tr>
    </table>
</div>
</body>
</html>

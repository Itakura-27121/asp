<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../../food/common/include.asp"-->
<%
	Call csSetCookie
	Call csGetCookie
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="../../../common/ss_fm.css">

<script Language="JavaScript">
<!--
//クッキー保存
function asjSetCookie(){
	csSetCookie('PopDispNum',document.frmSearch.selHyoujiKensuList.selectedIndex);
}

//クッキー保存値取得
function asjGetCookie(){

	var selIdx = "";
	selIdx = csGetCookie("PopDispNum");
	if (selIdx == "") {
		selIdx = "1";
	}
	document.frmSearch.selHyoujiKensuList.selectedIndex = selIdx;
}
-->
</script>
</head>

<%
	'メイン
	Call asMain

Sub asMain()
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'HTML文作成
%>
<body bgcolor="papayawhip" onload="asjGetCookie();">
<form onsubmit="javascript:asjSetCookie();" action="../../fmf050/maker/body.asp?txtMakerNm=<%=Request.QueryString("txtMakerNm")%>" method="post" name="frmSearch" target="fraBody">
<input type="hidden" name="hidKensakuHoukou" value="0">
<input type="hidden" name="hidRcdNumber" value="0">
<table width="320px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
<!--メーカー名検索タイトル-->
<tr>
	<td  width="320px"  colspan="2" align="center" class="tdHead">
		<font color="white">メーカー選択</font>
	</td>
</tr>

<!--表示件数ラベル-->
<tr>
	<td WIDTH="60px" class="tdHead" >
		<font color="white">表示件数</font>
	</td>
<!--表示件数セレクトボックス-->
	<td WIDTH="260px" align="left" >
		<select name="selHyoujiKensuList" size="1" style="WIDTH:40px">	
		    <option value="5">5</option>
		    <option value="10" selected>10</option>
		    <option value="15">15</option>
		    <option value="20">20</option>
		    <option value="25">25</option>
		</select>
		<font color="white">件</font>
    </td>
</tr>

<!--名称-->				
<tr>		
	<td NOWRAP WIDTH="60px" align="left" class="tdHead">
		<font color="white">名称</font>
	</td>
    <td WIDTH="260px">	
        ＊ <input type="text" name="txtKana" style=" width:210px" onfocus="this.focus();" maxlength="50"> ＊
    </td>
<input type="hidden" name="hidKbn" value="<% = Request("hidKbn") %>">
</table>
</form>
</body>
</html>
<%
End Sub
%>

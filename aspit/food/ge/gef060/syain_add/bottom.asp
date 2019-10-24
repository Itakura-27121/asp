<%@ Language=VBScript %>
<% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　　: bottom.asp
'*  機能概要　　　: ｺﾏﾝﾄﾞ部の表示
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 11.10.4 新規作成 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../../common/ss_subwin.css">
</head>

<body>
<form name="fraClear" action="body.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&amp;apstrKigyo=<%=Request.QueryString("apstrKigyo")%>" target="fraBody">
</form>
<form name="frmBottom">
	<input type="hidden" id="text1" name="hidCd">
	<input type="hidden" id="text2" name="hidNm">
	<table width="100%">
		<tr>
			<td align="left">
				<input type="button" value="検索" style="height:25px; width:70px;" id="button1" name="btnSerch"
				 onclick="if(ChkSearch()){parent.fraHed.document.frmSearch.submit();}">
				<input type="button" value="クリア" style="height:25px; width:70px;" id="button1" name="btnReset"
				 onclick="document.fraClear.submit();parent.fraHed.document.frmSearch.reset();">
			</td>
			<td align="right">
				<input type="button" value="閉じる" name="btnClose" style="height:25px; width:70px;" onclick="parent.close()">
			</td>
		</tr>
	</table>
</form>
</body>
</html>

<script language="JavaScript">
//検索内容のチェック
function ChkSearch()
{	
	//全角から半角へ変更(From)
	<% csToHankaku "parent.fraHed.document.frmSearch.txtFrom" %>
	//数値チェック(From)
	<% csIsNumeric "parent.fraHed.document.frmSearch.txtFrom" %>
	//全角から半角へ変更(To)
	<% csToHankaku "parent.fraHed.document.frmSearch.txtTo" %>
	//数値チェック(To)
	<% csIsNumeric "parent.fraHed.document.frmSearch.txtTo" %>
	//大小比較チェック
	<% csNumcompare "parent.fraHed.document.frmSearch.txtFrom","parent.fraHed.document.frmSearch.txtTo" %>
	//名称検索SQLチェック
	<% csChkSQL "parent.fraHed.document.frmSearch.txtKana" %>
	
	//管理区分ﾁｪｯｸ
	if (afChkKanriKubun()==false){return false;}
	
	return true;
}

//管理区分入力ﾁｪｯｸ
function afChkKanriKubun(){

	//管理区分の選択数は最大3つまで
	//ただし選択無しが含まれる場合はﾁｪｯｸOK、選択無しは数に含まれない
	var jObject = parent.fraHed.document.frmSearch.selKanriKubun
	var jLength = jObject.length;
	var jIdx
	var jCount = 0
	var jNoSelect = false;
	for (jIdx = 0; jIdx < jLength; jIdx++){
		if (jObject.options[jIdx].selected == true){
			if (jObject.options[jIdx].value != 'NOSELECT'){
				jCount = jCount + 1
			}else{
				jNoSelect = true;
			}
		}
	}
	if (jCount > 3 && jNoSelect == false){
		alert('管理区分は最大3件まで選択できます。');
		jObject.focus();
		return false;
	}
	return true;
}

-->
</script>
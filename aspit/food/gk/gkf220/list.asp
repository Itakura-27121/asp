<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 買掛締承認の検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2010/08/30 Ver 001 版数を001とする  by 樋野
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">

<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
// クッキーに値を保存

function asSetCookie()
{
	csSetCookie("DefaultSyonin", document.frmKensaku.hidSyonin.value);
}

function afGetCookie() {
	var apIdx;
	var jchecked;	
	jchecked = csGetCookie("DefaultSyonin");	
	for (apIdx = 0; apIdx < frmSearch.rdoSyonin.length; apIdx++) {
		if (frmSearch.rdoSyonin[apIdx].value == jchecked) {
			frmSearch.rdoSyonin[apIdx].checked = true;
		}
	}
}

function asReset() {
	frmSearch.reset();
	afGetCookie();
}

//window close
function asWindowCls()
{

	parent.fraCommand.asWindowChk();

}

-->
</script>
</head>
</head>
<%

	Dim agstrTblData()				'検索結果データ
	Dim aglngTotalData				'検索データ総数
	Dim agblnResultFlg				'検索結果フラグ
	
	Dim aglngKigyoCd				'引継企業コード
	Dim agstrUserId					'引継ﾕｰｻﾞID	
	
	Dim aglngShimePatern			'締日パターン
	Dim aglngShimePaternArrow		'締日パターン配列
	Dim agstrShimeYM				'締年月
	Dim agstrCommandPhase			'引継ﾌｪｲｽﾞ

	Call csGetCookie()

	'メイン
	call Main

Sub Main()
	Dim aplngYear_Y					'年始め
	Dim aplngYear_M					'年終わり
	Dim aplngShorikai				'処理回
	Dim aplngShorikai_Max			'現在処理回

	'セッションチェック
	if not cfSessionChk then exit sub

	'引継情報を変数に格納
	aglngKigyoCd = Session("wk_ComCD")
	agstrUserId = Session("LogonID")
%>	
	
	<center>
	<body onload="afGetCookie();document.frmSearch.Shime_Year.focus();afCommandRedraw();" onUnload="asWindowCls();">
	<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
	<input type="hidden" name="hidUserId" value="<%=agstrUserId%>">
	<p>
	<table height="100%" width="100%" valign="middle" align=center><tr><td>
	<table WIDTH="310px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2"
		bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>"
		bordercolordark="<% = BUYING_TABLE_BORDERCOLORDARK %>"
		bordercolorlight="<% = BUYING_TABLE_BORDERCOLORLIGHT %>">
<%		'締年月	
			call asSet_ShimeYM 
%>
		<!-- 優先出力コード -->
		<tr>
			<td nowrap width="100px" bgcolor="<%= BUYING_TABLE_TITLE %>">
				<font color="white">承認</font>
			</td>
			<td nowrap width="230px" bgcolor="<%= BUYING_TABLE_FIELD %>" colspan="2">
				<input type="radio" name="rdoSyonin" value="0" checked>未承認
				<input type="radio" name="rdoSyonin" value="1">承認済み
				<input type="radio" name="rdoSyonin" value="2">全て
			</td>
		</tr>
	</table>
	</td></tr></table>
	</form>
	</center>
	</body>
	</html>		
		
<%
	
end sub
%>



<%
Sub asSet_ShimeYM()
'************************************************************************
'*  関数名　　: Sub asSet_ShimeYM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の締年月データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: デフォルト値：システム日付～システム日付の1ヶ月後
'*  更新履歴　: 2010/08/30 Ver 001 版数を001とする  by 樋野
'************************************************************************
	Dim aplngYear_First		'年始め
	Dim aplngYear_Last		'年終わり
	Dim aplngIdx			'ループカウンタ

	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-2,now))
	aplngYear_Last  = DatePart("yyyy",dateadd("yyyy",2,now))
%>	
	<tr>
		<td NOWRAP WIDTH="100px" HEIGHT="20px" bgcolor="<% = BUYING_TABLE_TITLE %>">
		<font color="white">締年月</font>
		</td>
		<td noWrap width="230px" HEIGHT="20px" bgcolor="<% = BUYING_TABLE_FIELD %>">
	<%'年Fromセット%>
			<select id="Shime_Year" name="Shime_Year" style="HEIGHT: 20px; WIDTH: 55px">
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = DatePart("yyyy",now) then	'システム年か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
	<%'月Fromセット%>
			<select id="Shime_Month" name="Shime_Month" style="HEIGHT: 20px; WIDTH: 40px">
			<%
			for aplngIdx = 1 to  12
				if aplngIdx = DatePart("m",now) then	'システム月か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			月
		</td>
		<td bgcolor="<%= BUYING_TABLE_FIELD %>" style="width:100%">
			<input type="button" value="入力リセット" style="WIDTH: 80px" id="reset1" name="resClear" onclick="asReset();">
		</td>
	</tr>
<%
end sub
%>


<%
Sub asErrorHTML_ShiiresakiNM(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_UserTenpoNM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/22 Ver 001 版数を001とする  by 中本
'************************************************************************

	'HTML作成
	
%>
	<script language="JavaScript">
	<!--
	function asShiiresakiM_NONE_HTML(apintError)
	{
		if (apintError == <%= SQL_DATA_NONE%>) { 
			parent.location.href="data_none.asp?xMsg=企業仕入先マスタにデータがありませんでした";
		}else{
			parent.location.href="data_none.asp?xMsg=処理がタイムアウトになりました<br>時間をおいて再度実行してください";
		}
	}
	-->
	</script>
	<body onload="asShiiresakiM_NONE_HTML(<%=apintErrorNumber%>);">
	</body>
	</html>
<%	
end sub
%>





<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//検索画面初期時のコマンド画面、明細画面の変更処理
function afCommandRedraw()
{
	parent.fraMeisai.location.href="../null.asp";
	parent.fraCommand.location.href="command.asp";
}

//検索画面初期時のコマンド画面、明細画面の変更処理（実行中）
function afCommandRedraw_Execute()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=2";
	parent.fraList.frmSearch.submit();
}

//検索画面初期時のコマンド画面、明細画面の変更処理（前回エラー有り）
function afCommandRedraw_Error_LastTime()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
	parent.fraList.frmSearch.submit();
}

-->
</script>
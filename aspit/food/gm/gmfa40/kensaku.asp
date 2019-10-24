<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 003
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/01/23 Ver 001 版数を001とする  by 山村
'*          　    : 2016/08/04 No.16_042 表示件数に「100、300」追加 by 佐藤
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

var subWin;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}

//サブウィンドウから食材名表示 
function afSyokuzaiNmSet(apstrSyoCd,apstrSyoNm,apstrGyoshokuCd)
{
	frmKensaku.txtShokuzaiCD.value	= apstrSyoCd;
	idSyokuNm.innerText	= apstrSyoNm;
}

//-->
</script>

<%
'変数宣言
Dim agstrSessionID				'セッションID
Dim agstrUserId					'ﾕｰｻﾞID
Dim aglngKigyoCd				'企業CD
Dim agintKbn					'使用食材選択単位

	'セッションチェック
	if cfSessionChk then 	
		'DB接続
		if (cfConnectDatabase()) then
			call asMain()
			'DB切断
			call cfCloseDatabase
		end if
	end if
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
	
	aglngKigyoCd = Session("wk_ComCD")
	agstrUserId  = Session("LogonID")
	agstrSessionID	= session.SessionID
			
	'検索条件の使用食材設定単位データ取得
	if Not (afGetKbn()) then
		exit sub
	end if
	
	call csOpenKigyoSyokuzaiSubWin()	
	'HTML作成
	call asMakeHTML

End Sub
%>


<%
function afGetKbn()
'************************************************************************
'*  関数名　　: afGetKbn() 
'*  版数　　　: 001
'*  機能概要　: 使用食材設定単位取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/26 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql
Dim xTemp()
Dim xCnt

	afGetKbn = false
	
	xSql = "SELECT 使用食材設定区分 FROM M_企業修正 WHERE 企業CD = " & aglngKigyoCd
	
	select case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_SUCCESS
		agintKbn = xTemp(0,0)
	end select

	afGetKbn = true
	
End function
%>


<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 企業側起動時HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'*          　: 2016/08/04 No.16_042 表示件数に「100、300」追加 by 佐藤
'************************************************************************
Dim xIdx
Dim xReset
Dim xDisable

	if agintKbn="9" then
		xReset="rdoSort[1].disabled=true;rdoSort[2].disabled=true;"
		xDisable="disabled"
	else
		xReset=""
		xDisable=""
	end if
%>
<!--HTML本文開始-->
<body onUnload="asWindowChk();">

	<form action="meisai.asp" method="POST" name="frmKensaku" target="fraMeisai" onsubmit="return false">
	<table height="100%" width="100%" align="center">
		<tr><td>
		<!--検索条件-->
		<table WIDTH="280px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align="center">
		<!--表示件数-->
		<tr>
			<td NOWRAP WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">表示件数</font></td>
			<td NOWRAP WIDTH="220px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selKensu" style="WIDTH:55px">
					<option value="5">5</option>
					<option value="10" selected>10</option>
					<option value="15">15</option>
					<option value="20">20</option>
					<option value="25">25</option>
                    <option value="100">100</option>
                    <option value="300">300</option>
				</select>件</td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" align="center">
				<input type="button" value="入力リセット" style="WIDTH: 90px" name="resClear" 
				 onclick="reset();frmKensaku.txtShokuzaiCD.value='';idSyokuNm.innerText='&nbsp;';<%=xReset%>"></td></tr>
		<tr>
			<td WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="1" nowrap>
				<font color="white">食材名</font></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>"><font id="idSyokuNm">&nbsp;</font></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" align="center">
				<input type="button" value="食材検索" style="WIDTH: 90px" name="btnOpenSyoku" 
				 onclick="csOpenKigyoSyokuzaiSubWin('parent.opener.afSyokuzaiNmSet(apstrSyoCd,apstrSyoNm,apstrGyoshokuCd)')">
<%	select case agintKbn
	case "9"
%>		</td></tr>	
		<tr>
			<td WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="1" nowrap>
				<font color="white">検索条件</font></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input type="radio" value="0" name="rdoJyoken" checked onclick="rdoSort[0].checked=true;rdoSort[1].disabled=true;rdoSort[2].disabled=true;">業態
				<input type="radio" value="1" name="rdoJyoken" onclick="rdoSort[1].disabled=false;rdoSort[2].disabled=false;">店舗</td></tr>		
<%	case else	%>
				<input type="hidden" value="<%=agintKbn%>" name="rdoJyoken" ></td></tr>
<%	end select	%>	
<%	if agintKbn<>"0" then	%>
		<tr>
			<td WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="1" nowrap>
				<font color="white">ソート順</font></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input type="radio" value="0" name="rdoSort" checked>業態
				<input type="radio" value="1" name="rdoSort" <%=xDisable%>>地区
				<input type="radio" value="2" name="rdoSort" <%=xDisable%>>店舗
			</td></tr>		
<%	else	%>			
				<input type="hidden" value="0" name="rdoSort">
<%	end if	%>			
		</table>	
		<input type="hidden" name="txtShokuzaiCD" value="">
		<input type="hidden" name="hidKensakuHoukou" value="0">
		<input type="hidden" name="hidRcdNumber" value="0">
		<input type="hidden" name="hidPhase" value="0">
	</form>
	</td></tr>
	</table>	
		
</body>
</html>
<%

End Sub
%>

<%
Sub asErrorHTML(pErrCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "error.asp?errorCd=<% = pErrCd %>";
}
//-->
</script>
<body OnLoad="GotoError();"></body>
<%
End Sub
%>
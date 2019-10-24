<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/11/13 Ver 001 版数を001とする  by 土井
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

// クッキーに値を保存
function asSetCookie()
{
	csSetCookie("DefaultKeihiHyoujiKbn", document.frmKensaku.hidKeihiHyoujiKbn.value);
	csSetCookie("DefaultJinkenhiHyoujiKbn", document.frmKensaku.hidJinkenhiHyoujiKbn.value);
	csSetCookie("DefaultSyuuKei", document.frmKensaku.hidSyuuKei.value);
}

// クッキー値を取得
function asGetCookie()
{
	// 経費表示区分
	document.frmKensaku.rdoKeihiHyoujiKbn.value = csGetCookie("DefaultKeihiHyoujiKbn");
	document.frmKensaku.hidKeihiHyoujiKbn.value = csGetCookie("DefaultKeihiHyoujiKbn");
	if(document.frmKensaku.rdoKeihiHyoujiKbn.value == 1) {
		document.frmKensaku.rdoKeihiHyoujiKbn(1).checked = true;
	}
	else {
		document.frmKensaku.rdoKeihiHyoujiKbn(0).checked = true;
	}
}
//-->
</script>


</head>

<%
'変数宣言
Dim aglngKigyoCd				'所属企業コード
Dim aglngTenpoCd				'所属店舗コード
Dim agstrSessionID				'セッションID

Dim agintError					'エラー処理コード
Dim agstrSysDate				'システム日付
Dim apstrTemp()
Dim agstrToday
Dim agstrMonth

	Call csSetCookie
	Call csGetCookie
	call asMain()

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/13 Ver 001 版数を001とする  by 土井
'************************************************************************
	
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	agstrSessionID = session.SessionID
	
	'セッションチェック
	if not cfSessionChk then exit sub

	if not(asGetData()) then exit sub

	'システム日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)

	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/13 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim apintYear_First		'年始め
Dim apintYear_Last		'年終わり
Dim aplngIdx			'ループカウンタ
Dim apStrStart
Dim apStrEnd
Dim apstrSQL 
Dim apWk
Dim apintYear					
Dim apintMonth
Dim apintTemp
Dim apstrTempDay
Dim apSimebi
Dim apGFlg	

	apintYear=DatePart("yyyy",now)			'当年
	apintMonth=DatePart("m",now)			'当月
	
%>

	<!--HTML本文開始-->
	<!--<body onload="frmKensaku.Taisho_Month.focus();"> -->
	<body>
	<form action="meisai.asp" method="POST" name="frmKensaku" target="fraMeisai">

	<!--検索条件ヘッダ-->
	<table align="center" height="100%" width="100%">
	<tr><td>

	<!--検索条件-->
	<table ALIGN="center" WIDTH="420px" BORDER="1" CELLSPACING="1" CELLPADDING="2"
		bordercolor="<% = GF_TABLE_BORDERCOLOR %>"
		bordercolordark="<% = GF_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GF_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td WIDTH="100px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
			<font color="white">締年月</font>
		</td>

		<td noWrap HEIGHT="20px" bgcolor="<% = GF_TABLE_FIELD %>" >
		
			<!--年-->
			<select name="Taisho_Year" style="HEIGHT: 22px; WIDTH: 60px">
				<option value="<%=apintYear-2%>"><%=apintYear-2%></option>
				<option value="<%=apintYear-1%>"><%=apintYear-1%></option>
				<option value="<%=apintYear%>" selected><%=apintYear%></option>
				<option value="<%=apintYear+1%>"><%=apintYear+1%></option>
				<option value="<%=apintYear+2%>"><%=apintYear+2%></option>
			</select>&nbsp;年&nbsp;
			<!--月-->
			<select size="1" name="Taisho_Month" style="HEIGHT: 20px; WIDTH: 60px">
			<%
			for aplngIdx = 1 to  12
		
				if (aplngIdx = apintMonth) then	%>
					<option value="<%=right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			月度
		</td>
		<td bgcolor="<% = GF_TABLE_FIELD %>" align="right" width="100px">
			<input type="button" style="WIDTH: 98%" name="btnReset" value="入力リセット" onclick="reset();"></td></tr>	
	</tr>
	<tr>
		<td WIDTH="100px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
			<font color="white">処理</font>
		</td>
		<td colspan=2 HEIGHT="20px" bgcolor="<% = GF_TABLE_FIELD %>" >
			<input type="radio" name="rdoShime" value="0" checked>締処理
			&nbsp;&nbsp;&nbsp;&nbsp;
			<input type="radio" name="rdoShime" value="1">締解除処理
		</td>
	</tr>
	</table>
		<input type="hidden" name="hidShimeDD" value="<%=apstrTemp(0,0)%>">
	</form>
	</body>

	</html>

<%
End Sub
%>

<%
function asGetData() 
'************************************************************************
'*  関数名　　: asGetData
'*  版数　　　: 001
'*  機能概要　: マスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2008/11/13 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim apstrSQL 
Dim apintTemp
Dim apstrTempDay
Dim apstrShime
Dim apstrGetudoFlg
	
	asGetData = false	'初期化

	apstrSQL = "SELECT 締日,月度ﾌﾗｸﾞ FROM M_小口現金基本 WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(apstrSQL,apintTemp,apstrTemp,true)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(1)
		exit function
	end select
	apstrGetudoFlg=apstrTemp(1,0)
	apstrShime=apstrTemp(0,0)
	apstrTempDay=cfSetDatetime
	
	'call csGetTodayDate(apstrTempDay,apstrTemp(0,0),agstrToday)			'当日度取得
	call csGetGetudo(apstrTempDay,apstrShime,apstrGetudoFlg,agstrMonth)	'月度取得

	agstrMonth=dateadd("m",-1,agstrMonth)

	asGetData = true	'戻値ｾｯﾄ
			
end function
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/13 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "小口現金基本マスタが登録されていません"
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "data_none.asp?xMsg=<% = apstrMsg %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
	
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/21 Ver 001 版数を001とする  by 姫原
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "data_none.asp?xMsg=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

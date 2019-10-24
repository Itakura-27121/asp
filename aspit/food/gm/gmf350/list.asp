<%@ Language=VBScript %>
<% Option Explicit %>
<%

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 仕入先カレンダーマスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2000/02/28 Ver 001 版数を001とする  by 中本
'*				  : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*				  : 2007/03/13 Rev 7.3.14 仕入先検索機能追加　by 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajSettei(){
	asWindowChk();
	if (frmSearch.radSettei[0].checked){
		idTenpo.style.visibility="visible";
		idTenpo.style.display="block";
		idShiire.style.visibility="hidden";
		idShiire.style.display="none";
	}
	else{
		idShiire.style.visibility="visible";
		idShiire.style.display="block";
		idTenpo.style.visibility="hidden";
		idTenpo.style.display="none";
	}
}

//表示件数セット
function asSetDispCnt()
{
	csSetCookie("DefaultKensu",frmSearch.selKensu.value);
}
//デフォルト表示順設定
function asSetKensu()
{
	var jchkNo
	jchkNo = csGetCookie("DefaultKensu");
	if (jchkNo==""){jchkNo=10}
	frmSearch.selKensu.value=jchkNo;	
}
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

//-->
</script>
<%
Dim apstrTenpoMData()		'店舗マスタデータ
Dim aplngTenpoCnt			'店舗データ総数
Dim apstrShiireData()		'企業仕入先マスタデータ
Dim aplngShiireCnt			'店舗データ総数
	
Dim aglngKigyoCd			'引継企業コード
dim agstrUserId				'引継ﾕｰｻﾞID
Dim aglngHyojiKensu			'検索結果表示件数
Dim agstrFrom				'検索FROM
Dim agstrTo					'検索To
Dim aglngShiiresakiCd		'仕入先コード	
'Const CON_DEBUG="Debug"
Const CON_DEBUG=""

	call csGetCookie
	call csSetCookie
	call csOpenTenpoSubWin
	call csOpenSiireSubWin
	
	'メイン
	call Main
	'DB接続解除
	call cfCloseDatabase


Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'DB接続
	if Not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(list.asp)" & err.Description, "Error","gmf350")
		exit sub
	end if

	'引継情報を変数に格納
	aglngKigyoCd = Session("wk_ComCD")
	agstrUserId = Session("LogonID")

	'店舗マスタを検索し、データを配列に格納
	if afSelect_TenpoM() = false then exit sub
	'仕入先マスタを検索し、データを配列に格納
	if afSelect_ShiireM() = false then exit sub
%>
<center>
<body onload="ajSettei();asSetKensu();" onunload="asWindowChk();">

	<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<table align="center" width="100%" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<%	'検索結果表示件数%>
	<tr height="25px">
		<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">表示件数</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<select name="selKensu" style="WIDTH:45px">
				<option value=5>5</option>
				<option value=10 selected>10</option>
				<option value=15>15</option>
				<option value=20>20</option>
				<option value=25>25</option>
				<option value=50>50</option>
				<option value=100>100</option>
			</select>件</td>
		<td NOWRAP WIDTH="100px" bgcolor="<% = MASTER_TABLE_FIELD %>" align="center">
			<input type="button" value="入力リセット" style="WIDTH: 90px" id="reset1" name="resClear" onclick="reset();ajSettei();asSetKensu();"></td></tr>
	<tr height="25px">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">設定基準</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<input type="radio" name="radSettei" value="1" checked onclick="ajSettei();">店舗指定
			<input type="radio" name="radSettei" value="2" onclick="ajSettei();">仕入先指定</td></tr>
	<tr height="25px" id="idTenpo">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">店舗名</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<select id="selTenpoList" name="selTenpoList" style="WIDTH:100%">
			<%call csMakeList(apstrTenpoMData,0,1,null,false,aplngTenpoCnt)%>
			</select></td>
		<td NOWRAP WIDTH="100px" bgcolor="<% = MASTER_TABLE_FIELD %>"  align="center">
			<INPUT type="button" value="店舗検索" name="btnSearchTenpo" style="WIDTH: 90px" onclick="csOpenTenpoSubWin('frmSearch.selTenpoList',<%=aglngKigyoCd%>)"></td></tr>
	<tr height="25px" id="idShiire">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">仕入先名</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<select id="selShiireList" name="selShiireList" style="WIDTH:100%">
			<%call csMakeList(apstrShiireData,0,1,null,false,aplngShiireCnt)%>
			</select></td>
		<td NOWRAP WIDTH="100px" bgcolor="<% = MASTER_TABLE_FIELD %>" align="center">
			<INPUT type="button" value="仕入先検索" name="btnSearchShiire" style="WIDTH: 90px" onclick="csOpenSiireSubWin('frmSearch.selShiireList',null)"></td></tr>
	</table>
	
	</form>
	</center>
</body>
</html>
<%
end sub
%>



<%
function afSelect_TenpoM()
'************************************************************************
'*  関数名　　: Sub afSelect_TenpoM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の店舗名データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/28 Ver 001 版数を001とする  by 中本
'************************************************************************

	afSelect_TenpoM = false

	'HTML作成		
	xStr = "SELECT 店舗CD,店舗名称 FROM M_店舗 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd  
	xStr = xStr & " ORDER BY 店舗CD"

	'検索データの取得
	select case cfMkArraySearchData(xStr,aplngTenpoCnt,apstrTenpoMData,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(2)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afSelect_TenpoM(list.asp)" & err.Description, "Error","gmf350")
		call asErrorHTML(SQL_NG)
		exit function
	end select

	afSelect_TenpoM = true
	
end function
%>

<%
function afSelect_ShiireM()
'************************************************************************
'*  関数名　　: Sub afSelect_ShiireM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の仕入先名のデータセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/28 Ver 001 版数を001とする  by 中本
'************************************************************************

	afSelect_ShiireM = false

	'HTML作成		
	xStr = "SELECT 仕入先CD,仕入先略称 FROM M_企業仕入先 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd  
	xStr = xStr & " ORDER BY 仕入先CD"

	'検索データの取得
	select case cfMkArraySearchData(xStr,aplngShiireCnt,apstrShiireData,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(1)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afSelect_ShiireM(list.asp)" & err.Description, "Error","gmf350")
		call asErrorHTML(SQL_NG)
		exit function
	end select

	afSelect_ShiireM = true
	
end function
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/22 Ver 001 版数を001とする  by 中本
'************************************************************************
Dim xMsg

	select case cint(pErr)
	case 2
		xMsg="店舗マスタにデータがありませんでした"
	case 1
		xMsg="企業仕入先マスタにデータがありませんでした"
	case else
		xMsg="データベースエラー(管理者に問い合わせてください)"
	end select

	'HTML作成
%>
<script language="JavaScript">
<!--
function asTenpoM_NONE_HTML()
{
	parent.location.href="data_none.asp?xMsg=<%=xMsg%>";
}
//-->
</script>

<body onload="asTenpoM_NONE_HTML();">
</body>
</html>
<%	
end sub
%>


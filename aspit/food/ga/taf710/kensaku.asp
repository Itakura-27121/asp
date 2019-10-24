<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 小口現金入金入力の検索画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2008/03/12 Rev 8.3.12 新規作成  by 姫原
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
<link rel="StyleSheet" type="text/css" href="<% = SELL_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function asReset()
{
	frmSearch.reset();
}

function afKensakuChk()
{
	if (frmSearch.hidHonbuFlg.value=="1") {
	
		if (frmSearch.selTenpo.value==""){
			alert("店舗を選択してください") 
		}	
	}
	
	if (frmSearch.selBusyo.value==""){
		alert("部署を選択してください") 
	}
	
	return true;
}

//-->
</script>

<%

call csGetCookie
call csSetCookie
	
	Dim agstrGetTenpoData()		'検索結果データ　店舗
	Dim aglngTotalTenpoData		'検索データ総数　店舗
	Dim agstrGetBusyoData()		'検索結果データ　部署
	Dim aglngTotalBusyoData		'検索データ総数　部署
	Dim agstrSysDate			'システム日付
	Dim agintYear				'システム日付(年)
	Dim agintMonth				'システム日付(月)
	Dim agintDay				'システム日付(日)
	Dim xIdx
	Dim agintError
	Dim HonbuFlg				'1:本部 0:店舗起動
	
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
		
	'システム日付取得
	agstrSysDate=cfSetDatetime
	
	agintYear=Cint(datepart("yyyy",agstrSysDate))
	agintMonth=Cint(datepart("m",agstrSysDate))
	agintDay=Cint(datepart("d",agstrSysDate))
	
	'データベース接続
	if not(cfConnectDatabase) then
		exit sub
	end if
	
	'店舗データ取得
	if not(afGetTenpo()) then
		exit sub
	end if

	'部署データ取得
	if not(afGetBusyo()) then
		exit sub
	end if

	'HTML文作成
	call asEdithtml
	
	call cfCloseDatabase
	
end sub
%>
<%
function afGetTenpo()
'************************************************************************
'*  関数名	     : function afGetTenpo() 
'*  版数	     : 001
'*  機能概要	 : 検索データ取得
'*  引数		 : 無し
'*  戻り値		 : 無し
'*  備考		 :
'*  更新履歴　	 : 2008/03/12 Rev 8.3.12 新規作成  by 姫原
'************************************************************************
'HTML作成
Dim xStr	'ﾎﾞﾀﾝ制御用
	
	afGetTenpo=false

	'本部か
	xStr = "SELECT 店舗区分 "
	xStr = xStr & "from M_店舗 "
	xStr = xStr & " where 企業CD= " & Session("WK_ComCD") & " and 店舗CD=" & Session("Wk_BrcCd")
	select case  cfMkArraySearchData(xStr,aglngTotalTenpoData,agstrGetTenpoData,false)
		case SQL_NG
			call csOutputLogTxt(Err.Number,"afGetTenpo(kensaku.asp):" & Err.Description & "【SQL】" & xStr, "Error", "taf710")
			agintError = 99
			call asErrorHTML()
			call cfCloseDatabase
			exit function
	end select
	
	if agstrGetTenpoData(0,0) = "1" then
		HonbuFlg="1"
	else
		HonbuFlg="0"	
	end if
	
	'リストボックス用店舗データ取得
	xStr = "select 店舗CD,店舗名称 "
	xStr = xStr & " from M_店舗 "
	xStr = xStr & " where 企業CD= " & Session("WK_ComCD") & " and 店舗区分=0 "
	xStr = xStr & " order by 店舗CD"

	select case  cfMkArraySearchData(xStr,aglngTotalTenpoData,agstrGetTenpoData,false)
		case SQL_DATA_DEL,SQL_DATA_NONE
			agintError = 1
			call asErrorHTML()
			call cfCloseDatabase
			exit function
		case SQL_NG
			call csOutputLogTxt(Err.Number,"afGetTenpo(kensaku.asp):" & Err.Description & "【SQL】" & xStr, "Error", "taf710")
			agintError = 99
			call asErrorHTML()
			call cfCloseDatabase
			exit function
	end select
	
	afGetTenpo=true
	
end function
%>
<%
function afGetBusyo()
'************************************************************************
'*  関数名	     : function afGetBusyo() 
'*  版数	     : 001
'*  機能概要	 : 検索データ取得
'*  引数		 : 無し
'*  戻り値		 : 無し
'*  備考		 :
'*  更新履歴　	 : 2008/03/12 Rev 8.3.12 新規作成  by 姫原
'************************************************************************
'HTML作成
Dim xStr	'ﾎﾞﾀﾝ制御用
	
	afGetBusyo=false

	xStr = "select 部署CD,部署名称 "
	xStr = xStr & " from M_部署 "
	xStr = xStr & " where 企業CD= " & Session("WK_ComCD") 
	xStr = xStr & " order by 部署CD"
	
	select case  cfMkArraySearchData(xStr,aglngTotalBusyoData,agstrGetBusyoData,false)
		case SQL_DATA_DEL,SQL_DATA_NONE
			agintError = 2
			call asErrorHTML()
			call cfCloseDatabase
			exit function
		case SQL_NG
			call csOutputLogTxt(Err.Number,"afGetBusyo(kensaku.asp):" & Err.Description & "【SQL】" & xStr, "Error", "taf710")
			agintError = 99
			call asErrorHTML()
			call cfCloseDatabase
			exit function
	end select
	
	afGetBusyo=true
	
end function
%>
<%
Sub asEdithtml()
'************************************************************************
'*  関数名	     : Sub asEdithtml() 
'*  版数	     : 001
'*  機能概要	 : 検索データ表示HTML文作成
'*  引数		 : 無し
'*  戻り値		 : 無し
'*  備考		 :
'*  更新履歴　	 : 2008/03/12 Rev 8.3.12 新規作成  by 姫原
'************************************************************************
'HTML作成
		%>
		<body onload="">
		<center>
			<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai">
			<table WIDTH="440px" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
				<!--日付範囲時-->
				<!--	<td NOWRAP height="44px" WIDTH="90px" bgcolor="<% = SELL_TABLE_TITLE %>">-->
				<%if HonbuFlg="1" then %>
				<tr><td width=88px bgcolor=<%=SELL_TABLE_TITLE%>><font color=white>店舗名</font></td>
					<td colspan=2 bgcolor='<% = SELL_TABLE_FIELD %>'>
					<select name=selTenpo style='WIDTH: 100%;'size=4  multiple>
					    <option value="NOSELECT" selected>選択なし</option>
					<% for xIdx=0 to aglngTotalTenpoData-1	%>
						<option value=<%=agstrGetTenpoData(0,xIdx)%>><%=agstrGetTenpoData(1,xIdx)%></option>
					<% next	%>	
					</select></td></tr>
				<%end if%>	
				<tr><td width=88px bgcolor=<%=SELL_TABLE_TITLE%>><font color=white>部署名</font></td>
					<td colspan=2 bgcolor='<% = SELL_TABLE_FIELD %>'>
					<select name=selBusyo style='WIDTH: 100%;'size=4  multiple>
					    <option value="NOSELECT" selected>選択なし</option>
					<% for xIdx=0 to aglngTotalBusyoData-1	%>
						<option value=<%=agstrGetBusyoData(0,xIdx)%>><%=agstrGetBusyoData(1,xIdx)%></option>
					<% next	%>	
					</select></td></tr>
				<tr><td width=88px bgcolor=<%=SELL_TABLE_TITLE%>><font color=white>従業員区分</font></td>
				<td bgcolor='<%=SELL_TABLE_FIELD %>'>
				<input type="radio" name="rdoStaff" value="0" >社員
				<input type="radio" name="rdoStaff" value="1" >ＰＡ
				<input type="radio" name="rdoStaff" value="2" checked >全て
				<input type="hidden" name="hidHonbuFlg" value="<%=HonbuFlg%>">
			</table>
			</form>
		</center>
		</body>
		</html>
		<%
end sub
%>
<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/12 Rev 8.3.12 新規作成 by 姫原
'************************************************************************

	'HTML作成	
%>
	<script language="JavaScript">
	<!--
	function afDATA_NONE_HTML()
	{
		parent.location.href = "error.asp?errorCd=<% = agintError %>&Phase=0";
	}
	-->
	</script>
	<body onload="afDATA_NONE_HTML();">
	</body>
	</html>
<%	
end sub
%>


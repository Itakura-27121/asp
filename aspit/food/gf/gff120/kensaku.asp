<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 小口現金入金入力の検索画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2008/03/04 Rev 8.3.4 新規作成  by 姫原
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
<link rel="StyleSheet" type="text/css" href="<% = GF_StyleSheet %>">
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
	<% csChkDate "frmSearch.kensakuYear","frmSearch.kensakuMonth","frmSearch.kensakuDay" %>

	if (frmSearch.selTaisyo.value==""){
		alert("店舗を選択してください") 
	}
	
	return true;
}

//-->
</script>

<%

call csGetCookie
call csSetCookie
	
	Dim aglngFrom				'検索範囲From
	Dim aglngTo					'検索範囲To
	Dim agstrGetGyotaiData()	'検索結果データ
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalGyotaiData	'検索データ総数
	Dim agstrGetTenpoData()		'検索結果データ
	Dim aglngTotalTenpoData		'検索データ総数
	Dim aglngCnt				'カウンタ
	Dim agstrKensakuNm			'検索条件名称
	Dim agintHyoujiKensu		'表示件数
	Dim agstrSysDate			'システム日付
	Dim agintYear				'システム日付(年)
	Dim agintMonth				'システム日付(月)
	Dim agintDay				'システム日付(日)
	Dim xIdx
	Dim agstrKensakuFromDate	'日付指定開始日
	Dim agstrKensakuToDate		'日付指定終了日
	Dim agintSetteiTaisyo		'設定対象(0:業態,1:店舗,2:全店,3:ﾁﾗｼ毎)
	Dim agintError
	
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
	
	if not(afGetMeisai()) then
		exit sub
	end if

	'HTML文作成
	call asEdithtml
	
	call cfCloseDatabase
	
end sub
%>
<%
function afGetMeisai()
'************************************************************************
'*  関数名	     : function afGetMeisai() 
'*  版数	     : 001
'*  機能概要	 : 検索データ取得
'*  引数		 : 無し
'*  戻り値		 : 無し
'*  備考		 :
'*  更新履歴　	 : 2008/03/04 Rev 8.3.4 新規作成  by 姫原
'************************************************************************
'HTML作成
Dim xStr	'ﾎﾞﾀﾝ制御用
	
	afGetMeisai=false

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
			call csOutputLogTxt(Err.Number,"asGetMeisai(kensaku.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmff00")
			agintError = 99
			call asErrorHTML()
			call cfCloseDatabase
			exit function
	end select
	
	afGetMeisai=true
	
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
'*  更新履歴　	 : 2007/11/07 Rev 7.11.7 新規作成  by 姫原
'************************************************************************
'HTML作成
		%>
		<body onload="">
		<center>
			<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai">
			<table WIDTH="440px" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GF_TABLE_BORDERCOLOR %>" bordercolordark="<% = GF_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GF_TABLE_BORDERCOLORLIGHT %>">
				<!--日付範囲時-->
				<!--	<td NOWRAP height="44px" WIDTH="90px" bgcolor="<% = GF_TABLE_TITLE %>">-->
					<td NOWRAP height="22px" WIDTH="90px" bgcolor="<% = GF_TABLE_TITLE %>">
						<font color="white">入金日</font></td>
				<!--	<td NOWRAP bgcolor="<% = GF_TABLE_FIELD %>" size="2">-->
					<td colspan=2 NOWRAP bgcolor="<% = GF_TABLE_FIELD %>">
						<select name="kensakuYear" style="HEIGHT: 22px; WIDTH: 60px" id = "kensakuYear">
							<option value="<%=agintYear-2%>"><%=agintYear-2%></option>
							<option value="<%=agintYear-1%>"><%=agintYear-1%></option>
							<option value="<%=agintYear%>" selected><%=agintYear%></option>
							<option value="<%=agintYear+1%>"><%=agintYear+1%></option>
							<option value="<%=agintYear+2%>"><%=agintYear+2%></option>
						</select>&nbsp;年&nbsp;
						<select name="kensakuMonth" style="HEIGHT: 22px; WIDTH: 40px" id="selMonth" >
							<option value=""></option>
							<% for xIdx = 1 to 12	%>
								<% if (xIdx = agintMonth) then %>
									<option value="<%=xIdx%>" selected><%=xIdx%></option>
								<%else%>
									<option value="<%=xIdx%>"><%=xIdx%></option>
								<% end if %>		
							<% next %>
						</select>&nbsp;月&nbsp;
						<select name="kensakuDay" style="HEIGHT: 22px; WIDTH: 40px">
							<option value=""></option>
							<% for xIdx = 1 to 31	%>
								<% if (xIdx = agintDay) then %>
									<option value="<%=xIdx%>" selected><%=xIdx%></option>
								<%else%>
									<option value="<%=xIdx%>"><%=xIdx%></option>
								<% end if %>		
							<% next %>
						</select>&nbsp;日
					</td>
				</tr>
				<tr><td width=88px bgcolor=<%=GF_TABLE_TITLE%>><font color=white>店舗名</font></td>
					<td colspan=2 bgcolor='<% = GF_TABLE_FIELD %>'>
					<select name=selTaisyo style='WIDTH: 100%;'size=4  multiple>
					    <option value="NOSELECT" selected>選択なし</option>
					<% for xIdx=0 to aglngTotalTenpoData-1	%>
						<option value=<%=agstrGetTenpoData(0,xIdx)%>><%=agstrGetTenpoData(1,xIdx)%></option>
					<% next	%>	
					</select></td></tr>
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
'*  更新履歴　: 2008/03/04 Rev 8.3.4 新規作成 by 姫原
'************************************************************************

	'HTML作成	
%>
	<script language="JavaScript">
	<!--
	function afDATA_NONE_HTML()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>&Phase=0";
	}
	-->
	</script>
	<body onload="afDATA_NONE_HTML();">
	</body>
	</html>
<%	
end sub
%>


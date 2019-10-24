<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 販促チラシの検索画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2007/11/07 Rev 7.11.7 新規作成  by 田村
'*  更新履歴　	  : 2009/07/02 Rev 9.7.2 ポケットフーズ2次フェーズ対応 by M.Iiduka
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
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//表示件数セット
function asSetDispCnt(chkNo)
{
	csSetCookie("DefaultKensu",chkNo);
}
function asSetKensu()
{
	var jchkNo
	jchkNo = csGetCookie("DefaultKensu");
	if (jchkNo==""){jchkNo=10}
	frmSearch.selHyoujiKensuList.value=jchkNo;	
	
	for (xjIdx=0;xjIdx<frmSearch.selHyoujiKensuList.length;xjIdx++){
		if (frmSearch.selHyoujiKensuList[xjIdx].value==frmSearch.selHyoujiKensuList.value){
			frmSearch.selHyoujiKensuList[xjIdx].selected=true
			break;
		}
	}
}
function asReset()
{
	afjWinClose();
	asSetKensu();
	frmSearch.reset();
}

//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}
//-->
</script>

<%

call csGetCookie
call csSetCookie

'複数店舗選択用ｻﾌﾞｳｨﾝﾄﾞｳOPEN関数書き出し
call csOpenTenpoSubWinS_multiChk()
	
	'変数宣言
	Dim aglngKigyoCd			'所属企業ｺｰﾄﾞ
	Dim agstrBaseDate           '閉店非表示基点日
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
	
	aglngKigyoCd = Session("WK_ComCD")
	
	'データベース接続
	if not(cfConnectDatabase) then
		exit sub
	end if
	
	if not(afGetMeisai()) then
		exit sub
	end if

	'HTML文作成
	call asEdithtml
	
	call asEditInnerHtml
	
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
'*  更新履歴　	 : 2007/11/07 Rev 7.11.7 新規作成  by 田村
'*  更新履歴　	 : 2009/07/02 Rev 9.7.2 閉店店舗対応 by M.Iiduka
'************************************************************************
'HTML作成
Dim xStr	'ﾎﾞﾀﾝ制御用
Dim xTempDay
Dim xTempData()
Dim xTemp
Dim xTempGatsudo
	
	afGetMeisai=false

	'◆◆◆業態データ取得◆◆◆◆◆◆◆◆◆
	xStr = "select 業態CD,業態名称 "
	xStr = xStr & " from M_業態 "
	xStr = xStr & " where 企業CD= " & aglngKigyoCd
	xStr = xStr & " order by 業態CD"
		
	select case  cfMkArraySearchData(xStr,aglngTotalGyotaiData,agstrGetGyotaiData,false)
		case SQL_DATA_DEL,SQL_DATA_NONE
			agintError = 0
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
	
	'◆◆◆店舗データ取得◆◆◆◆◆◆◆◆◆
	xStr = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aglngKigyoCd
	select case cfMkArraySearchData(xStr,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(Err.Number,"asGetMeisai(kensaku.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmff00")
		agintError = 99
		call asErrorHTML()
		exit function
	end select

	call csGetGetudo(agstrSysDate,xTempData(0,0),xTempData(1,0),xTempGatsudo)	'月度取得
	call csGetGetudoDate(xTempGatsudo,xTempData(0,0),xTempData(1,0),agstrBaseDate,xTempDay) '月度開始日取得
	
	xStr = "select M_店舗.店舗CD,M_店舗.店舗名称 "
	xStr = xStr & " from M_店舗 "
	xStr = xStr & " left join M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & " left join M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	xStr = xStr & " where M_店舗.企業CD= " & aglngKigyoCd & " and 店舗区分=0 "
	xStr = xStr & " and (case when M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xStr = xStr & " then CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xStr = xStr & " else '9999/99/99' END)>='" & agstrBaseDate & "'"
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
'*  更新履歴　	 : 2007/11/07 Rev 7.11.7 新規作成  by 田村
'************************************************************************
'HTML作成
		%>
		<body onload="document.frmSearch.txtFrom.focus();afTaisyoDataSet(1);asSetKensu();" onunload="afjWinClose();">
		<center>
			<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai">
			<table WIDTH="440px" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td NOWRAP WIDTH="90px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">表示件数</font></td>
					<td width="250px" NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
						<%	
						for aglngCnt=5 to 25 step 5
							if aglngCnt=cint(agintHyoujiKensu) then	%>
							<option value="<%=aglngCnt%>" selected><%=aglngCnt%></option>
							<%else%>
							<option value="<%=aglngCnt%>"><%=aglngCnt%></option>
							<%end if
						next
						%>
						</select>件</td>
					<td  bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="button" align="right" value="入力リセット" style="HEIGHT: 25px; WIDTH: 80px" id="reset1" name="reset1" onclick="afTaisyoDataSet(1);asReset();"></td>
					</td>
							</tr>
				<tr>
					<td NOWRAP WIDTH="90px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">チラシ識別番号</font></td>
					<td colspan=2 NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength="8" style="text-align:right">
						～
						<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength="8" style="text-align:right"></td></tr>
				<tr>
					<td NOWRAP WIDTH="90px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">チラシ名称</font></td>
					<td colspan=2 NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
					＊<input type="text" name="txtTirasiNm" style="HEIGHT: 22px; WIDTH: 200px" maxlength="50">＊</td></tr>
								<tr>
					<td NOWRAP height="22px" WIDTH="90px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">ﾁﾗｼ設定区分</font>
					</td>
					<td colspan=2 bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="radio" name="rdoSetteiTaisyo" value="0" onclick="afTaisyoDataSet(0)">業態&nbsp;
						<input type="radio" name="rdoSetteiTaisyo" value="1" onclick="afTaisyoDataSet(1)"checked>店舗&nbsp;
						<input type="radio" name="rdoSetteiTaisyo" value="2" onclick="afTaisyoDataSet(2)">全店&nbsp;
						<input type="radio" name="rdoSetteiTaisyo" value="3" onclick="afTaisyoDataSet(3)">全て
						<input type="hidden" name="hidTirasiSetteiKbn" value="1">
					</td>
				</tr>				<tr>
				<!--日付範囲時-->
				<!--	<td NOWRAP height="44px" WIDTH="90px" bgcolor="<% = MASTER_TABLE_TITLE %>">-->
					<td NOWRAP height="22px" WIDTH="90px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">日付</font></td>
				<!--	<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" size="2">-->
					<td colspan=2 NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="text" name="txtYear" value="<%=agintYear%>" style="text-align:right; HEIGHT: 20px; WIDTH: 40px"maxlength="4">
						年&nbsp;
						<select name="selMonth" style="HEIGHT: 22px; WIDTH: 40px">
							<option value=""></option>
							<% for xIdx = 1 to 12	%>
								<% if (xIdx = agintMonth) then %>
									<option value="<%=xIdx%>" selected><%=xIdx%></option>
								<%else%>
									<option value="<%=xIdx%>"><%=xIdx%></option>
								<% end if %>		
							<% next %>
						</select>&nbsp;月&nbsp;
						<select name="selDay" style="HEIGHT: 22px; WIDTH: 40px">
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
				</table>
				<div id="idTaisyoData" ></div>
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
'*  更新履歴　: 2007/11/07 Rev 7.11.7 新規作成 by 田村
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

<%
Sub asEditInnerHtml()
'************************************************************************
'*  関数名      : Sub asEditInnerHtml() 
'*  版数        : 001
'*  機能概要    : innerHTML作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/11/07 Ver 001 新規作成 By 田村
'*  更新履歴　	: 2009/07/02 Rev 9.7.2 ポケットフーズ2次フェーズ対応 by M.Iiduka
'************************************************************************
Dim apintIdx
%>
<script Language="JavaScript">
<!--

function afTaisyoDataSet(xValue)
{
// innerHTML初期表示
var xHTML = ""

	if(xValue != 0){
		xHTML = "<table WIDTH=440px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=2 bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>";
		xHTML=xHTML+ "<tr><td width=88px bgcolor=<%=MASTER_TABLE_TITLE%>><font color=white>店舗名</font></td>"
		xHTML=xHTML+ "<td colspan=2 bgcolor='<% = MASTER_TABLE_FIELD %>'>"
		xHTML=xHTML+ "<select name=selTaisyo style='WIDTH: 100%;'size=4  multiple>"
	<% for xIdx=0 to aglngTotalTenpoData-1	%>
		xHTML=xHTML+ "<option value=<%=agstrGetTenpoData(0,xIdx)%>><%=agstrGetTenpoData(1,xIdx)%></option>"
	<% next	%>	
		xHTML = xHTML + "</select>"
		xHTML = xHTML + "</td>"
		xHTML = xHTML + "<td WIDTH='70px'  bgcolor='<% = SELL_TABLE_FIELD %>'>"
		xHTML = xHTML + "<input type='button' value='店舗検索' style='width:100%' name='btnTenpoSubWin' "
		xHTML = xHTML + "  onclick=parent.fraCommand.asWinClose();csOpenTenpoSubWinS_multiChk('frmSearch.selTaisyo',<%=aglngKigyoCd%>,'<%=agstrBaseDate%>',0,0)>"
		xHTML = xHTML + "</td>"		
		xHTML = xHTML + "</tr>"
		xHTML = xHTML + "</table>"
		idTaisyoData.innerHTML=xHTML
	}
	
	switch(xValue){
		case 0:
			xHTML = "<table WIDTH=440px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=2 bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>";
			xHTML=xHTML+ "<tr><td width=88px bgcolor=<%=MASTER_TABLE_TITLE%>><font color=white>業態名</font></td>"
			xHTML=xHTML+ "<td colspan=2 bgcolor='<% = MASTER_TABLE_FIELD %>'>"
			xHTML=xHTML+ "<select name=selTaisyo style=' WIDTH: 100%;'size=4  multiple>"
		<% for xIdx=0 to aglngTotalGyotaiData-1	%>
			xHTML=xHTML+ "<option value=<%=agstrGetGyotaiData(0,xIdx)%>><%=agstrGetGyotaiData(1,xIdx)%></option>"
		<% next	%>	
			xHTML=xHTML+ "</select></td></tr></table>"
			idTaisyoData.innerHTML=xHTML				
			break;		
		case 1:		
			frmSearch.btnTenpoSubWin.disabled = false;
			break;
		case 2:
			frmSearch.selTaisyo.value ="ZenTenpo";
			frmSearch.selTaisyo.disabled = true;
			frmSearch.btnTenpoSubWin.disabled = true;
			break;	
		case 3:
			frmSearch.selTaisyo.value ="NOSELECT";
			frmSearch.selTaisyo.disabled = true;
			frmSearch.btnTenpoSubWin.disabled = true;
			break;	
	}
	frmSearch.hidTirasiSetteiKbn.value=xValue

}
-->
</script>
<%
end sub
%>

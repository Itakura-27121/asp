<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="<% = SUBWIN_STYLESHEET %>">
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/calender.js"></script>
<script Language="JavaScript">
<!--
// ==========================================
// 機能概要: 曜日名表示
// ==========================================
function afGetYoubi()
{
	
	<% csGetDayname "document.frmSearch.Taisyo_Year", _
					"document.frmSearch.Taisyo_Month", _
					"document.frmSearch.Taisyo_Day","Youbi" %>
	return true;
}

// ==========================================
// 機能概要: 検索条件Cookie読込
// ==========================================
function afGetCookie()
{
var xValue;

	//表示件数
	xValue = csGetCookie("DefaultKensuG_orderbook");
	if (xValue=="") {
		xValue=10;
	}
	for (var apIdx = 0; apIdx < frmSearch.selHyoujiKensuList.length; apIdx++) {
		if (frmSearch.selHyoujiKensuList[apIdx].value == xValue) {
			frmSearch.selHyoujiKensuList[apIdx].selected = true;
		} else {
			frmSearch.selHyoujiKensuList[apIdx].selected = false;
		}
	}
	
	//取扱食材
	xValue = csGetCookie("DispExpireG_orderbook");
	if (xValue == "") {
		xValue = "0";
	}
	$("input[name=rdoDispExpire]").val([xValue]);

	//企業未認証
	xValue = csGetCookie("ShoninG_orderbook");
	if (xValue == "") {
		xValue = "0";
	}
	$("input[name=rdoShonin]").val([xValue]);
		
	//オーダーブック
	xValue = csGetCookie("OrderBookG_orderbook");
	if (xValue == "") {
		xValue = "0";
	}
	$("input[name=rdoOrderBook]").val([xValue]);
	
	
//alert(parent.fraKensaku.frmKensaku.hidShokuzaiCd.value)
	
}

// ==========================================
// 機能概要: 検索条件のCookie保存
// ==========================================
function afSetCookie()
{

	var apintKensu = frmSearch.selHyoujiKensuList[frmSearch.selHyoujiKensuList.selectedIndex].value;
	csSetCookie("DefaultKensuG_orderbook",apintKensu);
	csSetCookie("DispExpireG_orderbook",$("input[name=rdoDispExpire]:checked").val());
	csSetCookie("ShoninG_orderbook",$("input[name=rdoShonin]:checked").val());
	csSetCookie("OrderBookG_orderbook",$("input[name=rdoOrderBook]:checked").val());
	
	return true;
}
-->
</script>
</head>

<%	
Dim apintYear
Dim apintMonth
Dim apintDate

	Call csSetCookie
	Call csGetCookie
	'メイン
	call asMain

Sub asMain()
Dim apintidx

	if (afGetMaxDate=false) then
		call asErrorHTML
		exit sub
	end if
	

	'HTML文作成
	%>
	<body bgcolor="papayawhip" onload="afGetCookie();afGetYoubi();">
	<div id="divCalender" height="100%" align="center" style="display:none; width:350px; z-index:3;position:absolute; top:0px; background-color:white;">
	</div>

	<form action="body.asp?cgintSiireCd=<%=Request.QueryString("cgintSiireCd")%>&amp;cgstrProc=<%=Request.QueryString("cgstrProc")%>" method="post" name="frmSearch" target="fraBody">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<table WIDTH="420px" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>" align="center">
		<tr bgcolor="<% = SUBWIN_TABLE_TITLE %>">
			<td ALIGN="center"><font color="white">業者食材選択</font></td>
		</tr>
	</table>
			
	<table WIDTH="420px" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>" align="center">
		<tr>
			<td NOWRAP WIDTH="80px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
				<font color="white">表示件数</font>
			</td>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
				<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
					<option value="5">5</option>
					<option value="10" selected>10</option>
					<option value="15">15</option>
					<option value="20">20</option>
					<option value="25">25</option>
				</select>件
			</td>
		</tr>
		<tr>
			<td NOWRAP WIDTH="80px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
				<font color="white">コード</font>
			</td>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
				<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 100px" maxlength="13" style="text-align:left">
				～
				<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 100px" maxlength="13" style="text-align:left">
			</td>
		</tr>
		<tr>
			<td NOWRAP WIDTH="80px" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">食材名称</font></td>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
				＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 185px">＊
			</td>
		</tr>
		<tr>
			<td NOWRAP WIDTH="80px" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">取扱食材</font></td>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
			    <input type="radio" value="0" name="rdoDispExpire" id="rdoDispExpire0" checked><label for="rdoDispExpire0">全て</label>
			    <input type="radio" value="1" name="rdoDispExpire" id="rdoDispExpire1"><label for="rdoDispExpire1">取扱中</label>
			    <input type="radio" value="2" name="rdoDispExpire" id="rdoDispExpire2"><label for="rdoDispExpire2">取扱終了</label>
			</td>
		</tr>
		<tr>
			<td NOWRAP WIDTH="80px" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">企業未承認</font></td>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
				<input type="radio" value="0" name="rdoShonin" id="rdoShonin0" checked><label for="rdoShonin0">含まない</label>
				<input type="radio" value="1" name="rdoShonin" id="rdoShonin1"><label for="rdoShonin1">含む</label>
			</td>
		</tr>
		<tr>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_TITLE %>" width="80px" height="10px" nowrap>
				<font color="white">最終更新日</font>
			</td>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>" height="10px" nowrap>
				<select size='1' name='Taisyo_Year' id="idTaisyo_Year" style='HEIGHT: 15px; WIDTH: 55px' onclick='afGetYoubi();'>
					<option value='0'>　</option>
				<%for apintidx = cint(year(now)) - URIAGE_YEARRANGE to year(now)%>	
					<%if apintidx = apintYear then%>
					<option value='<% = apintIdx %>' selected><%=apintIdx%></option>
					<%else%>
					<option value='<% = apintIdx %>'><%=apintIdx%></option>
					<%end if%>
				<%next%>
				</select>年
				<select size='1' name='Taisyo_Month' id="idTaisyo_Month" style='HEIGHT: 15px; WIDTH: 40px' onclick='afGetYoubi();'>
					<option value='0'>　</option>
				<%for apintIdx = 1 to 12%>
					<%if apintidx = apintMonth then%>
					<option value='<% = cfZeroFmt(apintIdx,2) %>' selected><%=apintIdx%></option>
					<%else%>
					<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>
					<%end if%>
				<%next%>
				</select>月
				<select size='1' name='Taisyo_Day' id="idTaisyo_Day" style='HEIGHT: 15px; WIDTH: 40px' onclick='afGetYoubi();'>
					<option value='0'>　</option>
				<%for apintIdx = 1 to 31%>
					<%if apintidx = apintDate then%>
					<option value='<% = cfZeroFmt(apintIdx,2) %>' selected><%=apintIdx%></option>
					<%else%>
					<option value='<% = cfZeroFmt(apintIdx,2) %>'><%=apintIdx%></option>
					<%end if%>
				<%next%>
				</select>日<font id='Youbi'></font>以降

				<img src="../../gm/images/calender.gif" valign="middle" class="point" width="15px" height="16px" alt="カレンダーを表示します"
				 onclick="csSetCalender('idTaisyo_Year','idTaisyo_Month','idTaisyo_Day','最終更新日',null,afGetYoubi,'<%=Cint(year(now)) - URIAGE_YEARRANGE%>','<%=year(now)%>');">
				<INPUT type="button" value="指定なし" name=btnSearchblank style="HEIGHT: 22px; WIDTH: 65px" 
					onclick="document.frmSearch.Taisyo_Year.value=0;
							 document.frmSearch.Taisyo_Month.value=0;
							 document.frmSearch.Taisyo_Day.value=0;
							 afGetYoubi();">
			</td>

		</tr>
		<tr>
			<td NOWRAP WIDTH="80px" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">オーダーブック</font></td>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
			    <input type="radio" value="0" name="rdoOrderBook" id="rdoOrderBook0" checked><label for="rdoOrderBook0">全て</label>
			    <input type="radio" value="1" name="rdoOrderBook" id="rdoOrderBook1"><label for="rdoOrderBook1">設定済</label>
			    <input type="radio" value="2" name="rdoOrderBook" id="rdoOrderBook2"><label for="rdoOrderBook2">未設定</label>
			</td>
		</tr>		
		
		
	</table>

	</form>
	</body>
	</html>
<%
end sub


function afGetMaxDate()
'************************************************************************
'*  関数名　　: function afGetMaxDate() 
'*  版数　　　: 001
'*  機能概要　: 最終更新日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev.13.5.15 新規作成 by 佐藤
'************************************************************************
Dim xSql
Dim xMaxUpdateDate
	afGetMaxDate = false
	
	
	'オーダーブックマスタから最終更新日を取得
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & "		MAX(更新日付) AS オーダーブック最終更新日時 "
	xSql = xSql & "FROM ( "
	xSql = xSql & "		SELECT"
	xSql = xSql & "			更新日付"
	xSql = xSql & "		FROM"
	xSql = xSql & "			M_ｵｰﾀﾞﾌﾞｯｸ WITH (NOLOCK)"
	xSql = xSql & "		WHERE"
	xSql = xSql & "			企業CD = " & Request("cgintSiireCd")
	xSql = xSql & "		UNION ALL"
	xSql = xSql & "		SELECT"
	xSql = xSql & "			更新日付"
	xSql = xSql & "		FROM"
	xSql = xSql & "			M_業態ｵｰﾀﾞﾌﾞｯｸ WITH (NOLOCK)"
	xSql = xSql & "		WHERE"
	xSql = xSql & "			企業CD = " & Request("cgintSiireCd")
	xSql = xSql & "		) TEMP_更新日付"
	
		 
	select case cfGetSearchData(xSql,xMaxUpdateDate,true)
	case SQL_NG
	'エラー
		exit function
	case SQL_DATA_NONE
	'検索データ無し
	end select
	
	if isnull(xMaxUpdateDate) or (xMaxUpdateDate = "") then
		apintYear = 0
		apintMonth = 0
		apintDate = 0
	else
		apintYear = cint(left(xMaxUpdateDate,4))
		apintMonth = cint(mid(xMaxUpdateDate,6,2))
		apintDate = cint(mid(xMaxUpdateDate,9,2))	
	end if

	
	afGetMaxDate = true

End function

Sub asErrorHTML()
'************************************************************************
'*  関数名　　: asErrorHTML 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev.13.5.15 新規作成 by 佐藤
'************************************************************************
	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">データベースエラー(管理者に問い合わせてください)</font></strong>
	</center>
	</body>
	</html>
	<%
end sub
%>

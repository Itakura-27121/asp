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
'*  ファイル名  : kensaku.asp
'*  機能概要    : 検索画面を表示
'*  備考        :
'*  更新履歴    : 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//プレビューボタン押下時チェック
function afNengetuChk()
{
	var xStartDate = new Date(frmKensaku.selHizuke_StartY.value,frmKensaku.selHizuke_StartM.value,frmKensaku.selHizuke_StartD.value)
	var xEndDate = new Date(frmKensaku.selHizuke_EndY.value,frmKensaku.selHizuke_EndM.value,frmKensaku.selHizuke_EndD.value)
	var xhidDate = frmKensaku.hidDate.value
	var xToday = new Date(parseFloat(xhidDate.substr(0,4)),parseFloat(xhidDate.substr(5,2)),parseFloat(xhidDate.substr(8,2)) )

	//日付妥当性チェック
	<% csChkDate "frmKensaku.selHizuke_StartY","frmKensaku.selHizuke_StartM","frmKensaku.selHizuke_StartD" %>
	<% csChkDate "frmKensaku.selHizuke_EndY","frmKensaku.selHizuke_EndM","frmKensaku.selHizuke_EndD" %>

	//開始日 <= 終了日
	<% csDatecompare "frmKensaku.selHizuke_StartY", "frmKensaku.selHizuke_StartM", "frmKensaku.selHizuke_StartD", _
				     "frmKensaku.selHizuke_EndY","frmKensaku.selHizuke_EndM","frmKensaku.selHizuke_EndD" %>
	//終了日 <= 本日	
	xEndDate = frmKensaku.selHizuke_EndY.value +"/" 
			   + ("0" + frmKensaku.selHizuke_EndM.value).substr(0,2) + "/" 
			   + ("0" + frmKensaku.selHizuke_EndD.value).substr(0,2);
	if (xEndDate > xhidDate) {
		alert("未来データの入力はできません");
		return false;
	}		
	return true;		
}

//開始日 曜日セット
function afGetYoubi_Start()
{
	<% csGetDayname "document.frmKensaku.selHizuke_StartY", _
					"document.frmKensaku.selHizuke_StartM", _
					"document.frmKensaku.selHizuke_StartD","idYoubi_Start" %>
}
//終了日 曜日セット
function afGetYoubi_End()
{
	<% csGetDayname "document.frmKensaku.selHizuke_EndY", _
					"document.frmKensaku.selHizuke_EndM", _
					"document.frmKensaku.selHizuke_EndD","idYoubi_End" %>
}

//クッキー取得、ラジオボタンセット
function asjGetCookie()
{
	var xrdoNewPg = csGetCookie("RdoNewPg");
	var xrdoUriage = csGetCookie("RdoUriage");
	var xrdoZei = csGetCookie("RdoZei");
	
	// 改頁条件
	if (xrdoNewPg==""){xrdoNewPg=1}
	frmKensaku.rdoNewPage[xrdoNewPg].checked = true
	frmKensaku.hidNewPage.value = xrdoNewPg
	// 総売上/純売上
	if (xrdoUriage==""){xrdoUriage=1}
	frmKensaku.rdoUriage[xrdoUriage].checked = true
	frmKensaku.hidUriage.value = xrdoUriage
	// 税抜/税込
	if (xrdoZei==""){xrdoZei=0}
	frmKensaku.rdoZei[xrdoZei].checked = true
	frmKensaku.hidZei.value = xrdoZei
}
//クッキー保存
function asjSetCookie()
{
	csSetCookie("RdoNewPg",frmKensaku.hidNewPage.value);
	csSetCookie("RdoUriage",frmKensaku.hidUriage.value);
	csSetCookie("RdoZei",frmKensaku.hidZei.value);
}
-->
</script>

</head>

<%
'クッキー関数呼び出し
call csGetCookie
call csSetCookie
'変数宣言
Dim aglngKigyoCd				'所属企業コード
Dim aglngTenpoCd				'所属店舗コード
Dim agstrSessionID				'セッションID
Dim agstrPrcID                  'プロシージャID（GAR640;通常 or GAR643;SVR）

Dim agvalTblData()				'検索結果データ
Dim agvalTblCnt					'検索結果件数

Dim agintError					'エラー処理コード
Dim agstrSysDate				'システム日付
Dim agintTenpoKbn				'店舗区分（0:店舗 1:本部 2:配送部門）

Dim agstrAllTenpoCd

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
'*  更新履歴　: 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'************************************************************************
	
	'ログイン情報から変数に格納
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	agstrSessionID = session.SessionID
	agstrPrcID     = Session("PROCID")   '（GAR640;通常 or GAR643;SVR）
	
	'システム日付取得
	agstrSysDate=cfSetDatetime

	'店舗区分取得（0:店舗 1:本部 2:配送部門）
	if (agstrPrcID = "GAR640") then
		if Not (afGetTenpoKbn()) then
			call asErrorHTML
			exit sub
		end if
	end if

	'本部またはSVRにてログイン時
	if  (agintTenpoKbn = "1") or (agstrPrcID = "GAR643")then
		'検索条件の店舗データ取得
		if Not (afGetTenpo()) then
			call asErrorHTML
			exit sub
		end if
	end if

	'HTML作成
	call asEditHTML
	
End Sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名      : Sub asEditHTML() 
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
Dim xIdx
Dim xSql 
Dim xstrTemp()
Dim xintTemp
Dim xstrTempDay
Dim xstrMonth      '月度
Dim xstrStartDate  '月度開始日
Dim xstrEndDate    '月度終了日
Dim	xintStartY     '月度開始日（年）
Dim	xintStartM     '月度開始日（月）
Dim	xintStartD     '月度開始日（日）
	
	'決算日・月度ﾌﾗｸﾞ取得
	xSql = "SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(xSql,xintTemp,xstrTemp,true)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asEditHTML(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar640")
		agintError = 99
		call asErrorHTML
		exit sub
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 2
		call asErrorHTML
		exit sub
	end select
	
	call csGetGetudo(agstrSysDate,xstrTemp(0,0),xstrTemp(1,0),xstrMonth)	'月度取得
	call csGetGetudoDate(xstrMonth,xstrTemp(0,0),xstrTemp(1,0),xstrStartDate,xstrEndDate)

	'対象期間 開始日デフォルト値	
	xintStartY = cint(DatePart("yyyy",xstrStartDate))
	xintStartM = cint(DatePart("m",xstrStartDate))
	xintStartD= cint(DatePart("d",xstrStartDate))
%>

<!--HTML本文開始-->
	<body onload="asjGetCookie();afGetYoubi_Start();afGetYoubi_End();">
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">

	<table align="center" height="100%" width="100%">
	<tr><td>
	<table ALIGN="center" WIDTH="430px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr>
<!--対象期間 開始日デフォルト;月初(決算日より)-->
		<td WIDTH="25%" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">対象期間</font>
		</td>
		<td noWrap HEIGHT="22px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">	
			<select size='1' name='selHizuke_StartY' style='HEIGHT:20px; WIDTH:55px' onchange='afGetYoubi_Start();'>
		<% for xIdx = datepart("yyyy",agstrSysDate)-2 to  datepart("yyyy",agstrSysDate)	%>
			<% if ( xIdx = xintStartY) then	%>
				<option value='<%=xIdx%>' selected><%=xIdx%></option>
			<%else%>
				<option value='<%=xIdx%>'><%=xIdx%></option>
			<% end if %>		
		<% next %>
			</select> 年 
		<select size='1' name='selHizuke_StartM' style='HEIGHT:20px; WIDTH:40px' onchange='afGetYoubi_Start();'>
		<% for xIdx = 1 to 12	%>
			<% if (xIdx = xintStartM ) then %>
				<option value='<%=xIdx%>' selected><%=xIdx%></option>
			<%else%>
				<option value='<%=xIdx%>'><%=xIdx%></option>
			<% end if %>		
		<% next %>
			</select> 月 	
			<select size='1' name='selHizuke_StartD' style='HEIGHT:20px; WIDTH:40px' onchange='afGetYoubi_Start();'>
		<% for xIdx = 1 to 31 %>
			<% if (xIdx = xintStartD ) then %>
				<option value='<%=xIdx%>' selected><%=xIdx%></option>
			<%else%>
				<option value='<%=xIdx%>'><%=xIdx%></option>
			<% end if %>		
		<% next %>
			</select> 日
			<font id='idYoubi_Start'></font>&nbsp;～</br> 
<!--対象期間 終了日デフォルト;システム日付-->
			<select size='1' name='selHizuke_EndY' style='HEIGHT:20px; WIDTH:55px' onchange='afGetYoubi_End();'>
		<% for xIdx = datepart("yyyy",agstrSysDate)-2 to  datepart("yyyy",agstrSysDate)	%>
			<% if (xIdx = datepart("yyyy",agstrSysDate)) then	%>
				<option value='<%=xIdx%>' selected><%=xIdx%></option>
			<%else%>
				<option value='<%=xIdx%>'><%=xIdx%></option>
			<% end if %>		
		<% next %>
			</select> 年 
			<select size='1' name='selHizuke_EndM' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi_End();'>
		<% for xIdx = 1 to 12	%>
			<% if (xIdx = datepart("m",agstrSysDate)) then %>
				<option value='<%=xIdx%>' selected><%=xIdx%></option>
			<%else%>
				<option value='<%=xIdx%>'><%=xIdx%></option>
			<% end if %>		
		<% next %>
			</select> 月
			<select size='1' name='selHizuke_EndD' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi_End();'>
		<% for xIdx = 1 to 31 %>
			<% if (xIdx = datepart("d",agstrSysDate)) then %>
				<option value='<%=xIdx%>' selected><%=xIdx%></option>
			<%else%>
				<option value='<%=xIdx%>'><%=xIdx%></option>
			<% end if %>		
		<% next %>
			</select> 日
			<font id='idYoubi_End'></font>
		</td>
		<td width="80px" align="center" bgcolor="<%=SELL_TABLE_FIELD%>">
			<input align="center" type="button" width="120px" value="入力リセット" name="btnReset" onclick="reset();asjGetCookie();afGetYoubi_Start();afGetYoubi_End();">
		</td>
	</tr>
	
<!--店舗-->
<%
	'本部ログイン時のみ店舗セレクトボックス表示
	if (agintTenpoKbn = "1") or (agstrPrcID = "GAR643") then
%>
	<tr>
		<td WIDTH="25%" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">店舗名</font>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			<select name="selTenpo" style="WIDTH:100%" multiple size="3">
				<option selected value="NOSELECT">選択無し</option>
			<% for xIdx=0 to agvalTblCnt-1 %>
					<option value="<%= agvalTblData(0,xIdx) %>"><% = agvalTblData(1,xIdx) %></option>
			<% next %>
			</select>
		</td>
	</tr>
<%
	end if
%>
<!--改頁条件-->
	<tr height="22px">
		<td WIDTH="25%" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">改頁条件</font>
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
			<input type="radio" name="rdoNewPage" value="0" onclick="hidNewPage.value=this.value">店舗単位
			<input type="radio" name="rdoNewPage" value="1" onclick="hidNewPage.value=this.value" checked>なし
			<input type="hidden" name="hidNewPage" value="0" >
		</td>
	</tr>
<!--売上金額-->
	<tr height="22px">
		<td WIDTH="25%" bgcolor="<%= SELL_TABLE_TITLE %>">
			<font color="white">売上金額</font>
		</td>
		<td WIDTH="180px" bgcolor="<%= SELL_TABLE_FIELD %>" >
			<input type="radio" name="rdoUriage" value="0" onclick="hidUriage.value=this.value">総売上
			<input type="radio" name="rdoUriage" value="1" onclick="hidUriage.value=this.value" checked>純売上
			<input type="hidden" name="hidUriage" value="0" >
		</td>
		<td nowrap bgcolor="<%= SELL_TABLE_FIELD %>" colspan="2">
			<input type="radio" name="rdoZei" value="0" onclick="hidZei.value=this.value">税抜
			<input type="radio" name="rdoZei" value="1" onclick="hidZei.value=this.value" checked>税込
			<input type="hidden" name="hidZei" value="0" >
		</td>
	</tr>
	</table>
	</td>
	</tr>
	</table>
		<input type="hidden" name="hidUserId" value="<% = Session("LogonID") %>">
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
		<input type="hidden" name="hidSessionId" value="<% = agstrSessionID %>">
		<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
		<input type="hidden" name="hidDate" value="<%=agstrSysDate%>">
		<input type="hidden" name="selKigyoList" value="<%=aglngKigyoCd%>">
		<input type="hidden" name="hidAllTenpoCd" value="<%=agstrAllTenpoCd%>">
	</form>

	</body>
	</html>
<%	
End Sub
%>

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: ログイン情報の店舗区分取得（0:店舗 1:本部 2:配送部門）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'************************************************************************
Dim xSql

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	xSql = "SELECT M_店舗.店舗区分 FROM M_店舗" _
			 & " WHERE M_店舗.企業CD = " & aglngKigyoCd _
			 & " AND   M_店舗.店舗CD = " & aglngTenpoCd
			 
	select case cfGetSearchData(xSql,agintTenpoKbn,True)
	case SQL_NG
	'エラー
		agintError = 99
		call csOutputLogTxt(err.number, "afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar640")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select
	
	afGetTenpoKbn = true
	
End function
%>
<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'************************************************************************
Dim xSql	'SQL文
Dim xIdx

	afGetTenpo = false

	'店舗マスタからデータ取得	
	select case agstrPrcID
	case "GAR640"           '通常
		xSql = "SELECT 店舗CD, 店舗名称 FROM M_店舗"
		xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd & " AND 店舗区分 = 0 ORDER BY 店舗CD"
	case "GAR643"           'SVR
		xSql = "SELECT right('000000' + convert(varchar,M_店舗.企業CD),8) +  right('0000' + convert(varchar,M_店舗.店舗CD),4), "
		xSql = xSql & " CASE WHEN M_店舗.企業CD = M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD " 
		xSql = xSql & "   THEN M_店舗.店舗名称 "
		xSql = xSql & "   ELSE M_店舗.店舗名称 + '(' +M_企業.企業略称+')' end, "
		xSql = xSql & " CASE WHEN M_店舗.企業CD = M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD "
		xSql = xSql & "   THEN 0 "
		xSql = xSql & "   ELSE M_店舗.企業CD END  AS ORD企業CD " 
		xSql = xSql & " FROM M_店舗 "
		xSql = xSql & " INNER JOIN M_SVR担当店舗 "
		xSql = xSql & "   ON  M_店舗.企業CD = M_SVR担当店舗.企業CD AND "
		xSql = xSql & "       M_店舗.店舗CD = M_SVR担当店舗.店舗CD "
		xSql = xSql & " INNER JOIN M_企業 "
		xSql = xSql & "   ON  M_企業.企業CD = M_SVR担当店舗.企業CD "
		xSql = xSql & " WHERE M_店舗.店舗区分 = 0 AND "
		xSql = xSql & "       M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & aglngKigyoCd & " AND "
		xSql = xSql & "       M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") &"' "
		xSql = xSql & " ORDER BY ORD企業CD, M_店舗.店舗CD "
	end select
	
	select case cfMkArraySearchData(xSql,agvalTblCnt,agvalTblData,True)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar640")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select
	
	'全抽出店舗格納
	for xIdx = 0 to agvalTblCnt-1
		if xIdx = 0 then
			agstrAllTenpoCd = agvalTblData(0,xIdx)
		else
			agstrAllTenpoCd =  agstrAllTenpoCd &", "& agvalTblData(0,xIdx)
		end if		
	next
	
	afGetTenpo = true
	
End function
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
'*  更新履歴　: 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>
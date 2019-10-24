<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2007/11/19 Rev 7.11.19 新規作成  by 弥富
'*          　　　: 2009/06/08 Rev 9.6.8   PF2次フェーズ対応 by 北原
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">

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
	//店舗未選択時			     
	if (frmKensaku.selTenpo.value==""){
		alert("店舗を選択してください")
		return false;
	}
	//by Seike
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
	var xrdoJouken = csGetCookie("RdoJouken");
	
	// 出力条件
	if (xrdoJouken==""){xrdoJouken=0}
	frmKensaku.rdoJouken[xrdoJouken].checked = true
	frmKensaku.hidJouken.value = xrdoJouken
}
//クッキー保存
function asjSetCookie()
{
	csSetCookie("RdoJouken",frmKensaku.hidJouken.value);

}
//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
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

Dim apHaihuTbl()				'配布方法データ
Dim apHaihuCnt					'配布方法データ件数

Dim agstrKitenbi		        '基点日
Dim agintFcKubun		        'FC区分
Dim agintLength		            '店舗ｺｰﾄﾞ長

Dim apstrTenpoData		'全店舗ｺｰﾄﾞ格納文字列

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
'*  更新履歴　: 2007/11/19 Rev 7.11.19 新規作成  by 弥富
'************************************************************************
	
	'ログイン情報から変数に格納
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	agstrSessionID = session.SessionID
	agstrPrcID     = Session("PROCID")   '（GAR640;通常 or GAR643;SVR）
	
	'システム日付取得
	agstrSysDate=cfSetDatetime
	
	'データベース接続
	if not cfConnectDatabase then
		'接続ｴﾗｰ
		call asErrorHTML(99)
		exit sub
	end if

	'店舗区分取得（0:店舗 1:本部 2:配送部門）
	if (agstrPrcID = "GQR010") then
		if Not (afGetTenpoKbn()) then
			call asErrorHTML
			exit sub
		end if
	end if

	'本部またはSVRにてログイン時
	if  (agintTenpoKbn = "1") or (agstrPrcID = "GQR013")then
		'検索条件の店舗データ取得
		if Not (afGetTenpo()) then
			call asErrorHTML
			exit sub
		end if
	end if

	'検索条件の配布方法データ取得
	if afGetHaihu() = false then
		call asErrorHTML
		exit sub
	end if
	
    'データベース接続解除
	call cfCloseDatabase

	'HTML作成
	call asEditHTML
	
End Sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/19 Rev 7.11.19 新規作成  by 弥富 → 山村
'*          　: 2009/06/08 Rev 9.6.8   店舗検索ウィンドウの追加 by 北原
'************************************************************************

Dim xIdx		   'ｶｳﾝﾀ
Dim aplngIdx	   'ｶｳﾝﾀ

Dim	xintStartY     '対象期間開始日（年）
Dim	xintStartM     '対象期間開始日（月）
Dim	xintStartD     '対象期間開始日（日）
Dim	xintEndY	   '対象期間終了日（年）
Dim	xintEndM       '対象期間終了日（月）
Dim	xintEndD	   '対象期間終了日（日）
Dim xSysTime   'システム日付

	'システム時刻取得
	xSysTime = cfSetDatetime
	
	'対象期間 開始日デフォルト値	
	xintStartY = cint(DatePart("yyyy",xSysTime))
	xintStartM = cint(DatePart("m",xSysTime))
	xintStartD = cint(DatePart("d",xSysTime))
	xintEndY = cint(DatePart("yyyy",xSysTime))
	xintEndM = cint(DatePart("m",xSysTime))
	xintEndD = cint(DatePart("d",xSysTime))

%>

<!--HTML本文開始-->
<body onload="asjGetCookie();afGetYoubi_Start();afGetYoubi_End();" onunload="afjWinClose();">

	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">
	<table align="center" height="100%" width="100%">
	<tr><td>
		<table ALIGN="center" WIDTH="530px" BORDER="1" CELLSPACING="1" CELLPADDING="2" 
			bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
		<tr HEIGHT="22px">
			<td WIDTH="25%" bgcolor="<% = GI_TABLE_TITLE %>">
				<font color="white">対象期間</font></td>
			<td noWrap bgcolor="<% = GI_TABLE_FIELD %>" colspan="2">	
				<select size='1' name='selHizuke_StartY' style='HEIGHT:20px; WIDTH:55px' onchange='afGetYoubi_Start();'>
<%	 
	for xIdx = datepart("yyyy",agstrSysDate)-2 to  datepart("yyyy",agstrSysDate)+1 
		if ( xIdx = xintStartY) then	
%>
					<option value='<%=xIdx%>' selected><%=xIdx%></option>
	<%	else	%>
					<option value='<%=xIdx%>'><%=xIdx%></option>
<%
		end if		
	next 
%>
				</select>年 
				<select size='1' name='selHizuke_StartM' style='HEIGHT:20px; WIDTH:40px' onchange='afGetYoubi_Start();'>
<%
	for xIdx = 1 to 12	
		if (xIdx = xintStartM ) then %>
					<option value='<%=xIdx%>' selected><%=xIdx%></option>
	<%	else	%>
					<option value='<%=xIdx%>'><%=xIdx%></option>
<% 
		end if 	
	next 
%>
				</select>月 	
				<select size='1' name='selHizuke_StartD' style='HEIGHT:20px; WIDTH:40px' onchange='afGetYoubi_Start();'>
<%
	for xIdx = 1 to 31	
		if (xIdx = xintStartD ) then %>
					<option value='<%=xIdx%>' selected><%=xIdx%></option>
	<%	else	%>
					<option value='<%=xIdx%>'><%=xIdx%></option>
<% 
		end if 	
	next 
%>
				</select>日<font id='idYoubi_Start'></font>&nbsp;～</br> 
				<select size='1' name='selHizuke_EndY' style='HEIGHT:20px; WIDTH:55px' onchange='afGetYoubi_End();'>
<%	 
	for xIdx = datepart("yyyy",agstrSysDate)-2 to  datepart("yyyy",agstrSysDate)+1 
		if ( xIdx = xintStartY) then	
%>
					<option value='<%=xIdx%>' selected><%=xIdx%></option>
	<%	else	%>
					<option value='<%=xIdx%>'><%=xIdx%></option>
<%
		end if		
	next 
%>
				</select>年 
				<select size='1' name='selHizuke_EndM' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi_End();'>
<%
	for xIdx = 1 to 12	
		if (xIdx = xintStartM ) then %>
					<option value='<%=xIdx%>' selected><%=xIdx%></option>
	<%	else	%>
					<option value='<%=xIdx%>'><%=xIdx%></option>
<% 
		end if 	
	next 
%>
				</select>月 	
				<select size='1' name='selHizuke_EndD' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi_End();'>
<%
	for xIdx = 1 to 31	
		if (xIdx = xintStartD ) then %>
					<option value='<%=xIdx%>' selected><%=xIdx%></option>
	<%	else	%>
					<option value='<%=xIdx%>'><%=xIdx%></option>
<% 
		end if 	
	next 
%>
				</select>日<font id='idYoubi_End'></font></td>
			<td align="center" bgcolor="<%=GI_TABLE_FIELD%>">
				<input align="center" type="button" width="120px" value="入力リセット" name="btnReset" 
				onclick="reset();asjGetCookie();afGetYoubi_Start();afGetYoubi_End();afjWinClose();">
			</td>
		</tr>
<%
	'本部ログイン時,SVR時のみ店舗セレクトボックス表示
	if (agintTenpoKbn = "1") or (agstrPrcID = "GQR013") then
%>
		<tr height="25px">
			<td WIDTH="25%" bgcolor="<% = GI_TABLE_TITLE %>">
				<font color="white">店舗名</font></td>
			<td nowrap bgcolor="<% = GI_TABLE_FIELD %>" colspan="2">
				<select name="selTenpo" style="WIDTH:100%" multiple size="3">
<%				call csMakeList(agvalTblData,0,1,"NOSELECT",true,agvalTblCnt) %>
				</select></td>
			<td nowrap bgcolor="<% = GI_TABLE_FIELD %>">
			<!--<input align="center" type="button" width="120px" name="btnTenpo" value="店 舗 検 索" onclick="afjWinClose();csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo',<%=aglngKigyoCd%>,'<%=agstrKitenbi%>',0,<%=agintFcKubun%>,'','undefined');">-->
				<input align="center" type="button" width="120px" name="btnTenpo" value="店 舗 検 索" onclick="afjWinClose();csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo',<%=aglngKigyoCd%>,'<%=agstrKitenbi%>',0,<%=agintFcKubun%>,'','undefined',<%=agintLength%>);"></td>			
			</tr>
<%	else	%>
				<input type="hidden" name="selTenpo" value="<% = aglngTenpoCd %>">

<%
	end if
%>
		<tr height="25px">
			<td WIDTH="25%" bgcolor="<% = GI_TABLE_TITLE %>">
				<font color="white">出力条件</font></td>
			<td nowrap bgcolor="<% = GI_TABLE_FIELD %>" >
				<input type="radio" name="rdoJouken" value="0" onclick="hidJouken.value=this.value" checked>エリア別
				<input type="radio" name="rdoJouken" value="1" onclick="hidJouken.value=this.value">日別
				<input type="radio" name="rdoJouken" value="2" onclick="hidJouken.value=this.value">配布方法別</td>
			<td WIDTH="25%" align="left" bgcolor="<% = GI_TABLE_TITLE %>">
				<font color="white">帳票種別</font></td>
			<td align="left" bgcolor="<% = GI_TABLE_FIELD %>">
					反応率<input type="checkbox" name="chkReaction" value="1" checked></td></tr>
		<tr height="25px">
			<td width=* align="left" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">チラシ絞込</font></td>
			<td colspan="3" bgcolor="<% = GI_TABLE_FIELD %>">
				*<input type="text" name="txtChirashi" maxlength="30" style="WIDTH: 250px">*</td></tr>
		<tr height="25px">
			<td width=* align="left" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">配布方法</font></td>
			<td colspan="3" bgcolor="<% = GI_TABLE_FIELD %>" >
				<select name="selHaihu" style="WIDTH: 130px">
<%				call csMakeList(apHaihuTbl,0,1,null,true,apHaihuCnt) %>
				</select>
			</td></tr>
		</table>
		<input type="hidden" name="hidDate" value="<% = agstrSysDate %>">
		<input type="hidden" name="hidJouken">
		<input type="hidden" name="hidProcId" value="<%=agstrPrcID%>">
		<input type="hidden" name="selKigyo" value="<%=aglngKigyoCd%>">
	</td></tr>
	</table>
	</form>

</body>
</html>
<%
	call csOpenTenpoSubWinS_multiChk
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
			 
	select case cfGetSearchData(xSql,agintTenpoKbn,false)
	case SQL_NG
	'エラー
		agintError = 99
		call csOutputLogTxt(err.number, "afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gqr010")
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
'*  更新履歴　: 2007/11/19 Rev 7.8.16 新規作成  by 弥富
'*          　: 2009/06/08 Rev 9.6.8  閉店店舗対応・FC区分/店舗コード長追加 by 北原
'************************************************************************
Dim xSql	'SQL文
Dim xIdx
Dim xToday
Dim xTo
Dim xGatsudo
Dim xTemp
Dim xTempData()
Dim apstrTenpoResult

	afGetTenpo = false
	
	'本日月度の最終日取得(決算日より求める)
	xToday = format(cfSetdatetime(),"yyyy/mm/dd")			'日付取得
	
	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aglngKigyoCd
	select case cfMkArraySearchData(xSql,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gqr010")
		agintError = 99
		exit function
	end select

	call csGetGetudo(xToday,xTempData(0,0),xTempData(1,0),xGatsudo)	'月度取得
	call csGetGetudoDate(xGatsudo,xTempData(0,0),xTempData(1,0),agstrKitenbi,xTo)

	'店舗マスタからデータ取得	
	select case agstrPrcID
	case "GQR010"          '通常
		xSql = "SELECT M_店舗.店舗CD, M_店舗.店舗名称 FROM M_店舗"
		xSql = xSql & " LEFT JOIN M_企業 ON M_企業.企業CD=M_店舗.企業CD"
	    xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	    xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
		xSql = xSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd & " AND 店舗区分 = 0"
		xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	    xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	    xSql = xSql & " ELSE '9999/99/99' END)>='" & agstrKitenbi & "'"
		xSql = xSql & " ORDER BY M_店舗.店舗CD"
'	case "GQR013"           'SVR
'		xSql = "SELECT right('000000' + convert(varchar,M_店舗.企業CD),8) +  right('0000' + convert(varchar,M_店舗.店舗CD),4), "
'		xSql = xSql & " CASE WHEN M_店舗.企業CD = M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD " 
'		xSql = xSql & "   THEN M_店舗.店舗名称 "
'		xSql = xSql & "   ELSE M_店舗.店舗名称 + '(' +M_企業.企業略称+')' end, "
'		xSql = xSql & " CASE WHEN M_店舗.企業CD = M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD "
'		xSql = xSql & "   THEN 0 "
'		xSql = xSql & "   ELSE M_店舗.企業CD END  AS ORD企業CD " 
'		xSql = xSql & " FROM M_店舗 "
'		xSql = xSql & " INNER JOIN M_SVR担当店舗 "
'		xSql = xSql & "   ON  M_店舗.企業CD = M_SVR担当店舗.企業CD AND "
'		xSql = xSql & "       M_店舗.店舗CD = M_SVR担当店舗.店舗CD "
'		xSql = xSql & " INNER JOIN M_企業 "
'		xSql = xSql & "   ON  M_企業.企業CD = M_SVR担当店舗.企業CD "
'		xSql = xSql & " LEFT JOIN M_企業 ON M_企業.企業CD=M_店舗.企業CD"
'	    xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
'	    xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
'		xSql = xSql & " WHERE M_店舗.店舗区分 = 0 AND "
'		xSql = xSql & "       M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & aglngKigyoCd & " AND "
'		xSql = xSql & "       M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") &"' "
'		xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
'	    xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
'	    xSql = xSql & " ELSE '9999/99/99' END)>='" & agstrKitenbi & "'"
'		xSql = xSql & " ORDER BY ORD企業CD, M_店舗.店舗CD "
'	end select
	
	select case cfMkArraySearchData(xSql,agvalTblCnt,agvalTblData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gqr010")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select
	
case "GQR013"           'SVR	
	
	apstrTenpoResult = cfGetTenpoSVR(aglngKigyoCd, Session("LogonID"), agstrKitenbi, 0, agvalTblCnt, agvalTblData, false)
	select case apstrTenpoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		agintError = 1
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):" & err.Description, "Error",Session("PROCID"))
		agintError = 99
		exit function
	end select

	'全取得企業CD+店舗CDのCSVを生成
	apstrTenpoData = ""
	For xIdx = 0 To agvalTblCnt - 1
		If apstrTenpoData <> "" Then
			apstrTenpoData = apstrTenpoData & ","
		End If
		apstrTenpoData = apstrTenpoData & "'" & LEFT(Trim(CStr(agvalTblData(0,xIdx))),8) & "'"
	Next

end select
	
	'FC区分/店舗コード長のセット
	select case agstrPrcID
	case "GQR010"
		agintFcKubun = 0
		agintLength = 4
	case "GQR013" 
		agintFcKubun = 3
		agintLength = 12
	end select
	
	afGetTenpo = true
	
End function
%>

<%
function afGetHaihu()
'************************************************************************
'*  関数名　　: function afGetHaihu() 
'*  版数　　　: 001
'*  機能概要　: 配布方法を取得する
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2007/11/19 Ver 7.11.19  by 弥富 → 山村
'************************************************************************
Dim xSql

on error resume next

	afGetHaihu = false
	
	xSql = "SELECT 配布方法区分,配布方法"
	xSql = xSql & " FROM M_ﾁﾗｼ配布方法"
	
	select case agstrPrcID
	case "GQR010"          '通常
	xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
	case "GQR013"   
	xSql = xSql & " where 企業CD in (" & apstrTenpoData & ")"
	end select
	xSql = xSql & " GROUP BY 配布方法区分,配布方法" 
	xSql = xSql & " ORDER BY 配布方法区分"
	select case cfMkArraySearchData(xSql,apHaihuCnt,apHaihuTbl,false)
	case SQL_DATA_NONE
		agintError = 99
		exit function
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetHaihu(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gqr010")
		agintError = SQL_NG
		exit function	
	end select
	
	afGetHaihu = true
	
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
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
'*  ファイル名	: search.asp
'*  機能概要		: 検索条件を表示
'*  備考			:
'*  更新履歴		: 2001/11/29 Ver 001 版数を001とする  by 山村
'*                  : 2008/01/11 Ver 8.1.11 新環境バグ対応＊asErrorHTML修正 by 飯塚
'*          		: 2009/12/16 Rev 9.12.16 閉店店舗対応 by Seike
'*          		: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//検索範囲From＆Toのチェック
function afChkFromTo()
{	
	//全角から半角へ変更(From)
	<% csToHankaku "document.frmSearch.txtFrom" %>
	//数値チェック(From)
	<% csIsCode "document.frmSearch.txtFrom" %>
	//全角から半角へ変更(To)
	<% csToHankaku "document.frmSearch.txtTo" %>
	//数値チェック(To)
	<% csIsCode "document.frmSearch.txtTo" %>
	//大小比較チェック
	<% csNumcompare "document.frmSearch.txtFrom","document.frmSearch.txtTo" %>
	asSetDispCnt(frmSearch.selHyoujiKensuList.value);
	parent.fraCommand.imgKensaku.setAttribute("disabled", true);
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi_disable.gif";
	frmSearch.submit();
	return true;
}
//デフォルト表示件数の取得
function asSetKensu()
{
	var apintKensu = csGetCookie("DefaultKensu");
	if (apintKensu==""){
		apintKensu=10;
		}		
	frmSearch.selHyoujiKensuList.value=apintKensu;
	
}
//表示件数セット
function asSetDispCnt(chkNo)
{
	csSetCookie("DefaultKensu",chkNo);
}
//-->
</script>
</head>

<%
	call csGetCookie
	call csSetCookie

	Dim agstrResultFlg      '検索結果フラグ
	Dim agstrKigyoData()	'企業データ
	Dim aglngKigyoCnt
	Dim aglngTenpoCnt		'店舗数
	Dim agstrTenpoData()	'店舗データ
	Dim apintKbn			'管理区分
	Dim apstrKbnData()		'管理区分データ
	Dim apintSyoninKbn

'メイン
	call asMain
	
	'データベース接続解除
	call cfCloseDatabase

Sub asMain()
Dim xTemp			'Temp変数
Dim xTempData()		'Tempデータ
Dim apintIndx		'ｶｳﾝﾄ
Dim xResult

'▼Rev 9.12.16	add▼
Dim agstrSysDate	'システム日付
Dim xTempGatsudo	'月度
Dim agstrBaseDate	'閉店基準日
Dim xTempDay		'日
'▲by Seike		end▲

	'セッションチェック
	if not cfSessionChk then exit sub

	'データベース接続
	if not(cfConnectDatabase) then 
		call asErrorHTML(99)
		'□■　エラーログ追加　■□
		call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(search.asp)" & err.Description, "Error","gmf671")
		exit sub
	end if
	
	xStr = "SELECT 企業CD,企業名称 FROM M_企業"
	xStr = xStr & " WHERE 企業CD IN "
	xStr = xStr & " (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & Session("WK_ComCD") & ")"
	xStr = xStr & " ORDER BY 企業CD" 

	'検索データの取得
	select case cfMkArraySearchData(xStr,aglngKigyoCnt,agstrKigyoData,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(1)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		'□■　エラーログ追加　■□
		call csOutputLogTxt(err.number, "asMain(search.asp):" & err.Description & "【SQL】" & xStr, "Error","gmf671")
		exit sub
	end select

	'店舗区分セット
	xStr = "SELECT 本部承認区分 FROM M_勤怠基本"
	xStr = xStr & " WHERE 企業CD IN "
	xStr = xStr & " (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & Session("WK_ComCD") & ")"
	xStr = xStr & " AND 本部承認区分=1"
	select case cfMkArraySearchData(xStr,xTemp,xTempData,false)
	case SQL_SUCCESS
		apintSyoninKbn = xTempData(0,0)
	case SQL_DATA_NONE
		apintSyoninKbn = 0
	case SQL_NG
		call asErrorHTML(99)
		'□■　エラーログ追加　■□
		call csOutputLogTxt(err.number, "asMain(search.asp):" & err.Description & "【SQL】" & xStr, "Error","gmf671")
		exit sub
	end select


	'▼Rev 9.12.16	upd▼
	'■閉店店舗対応■
	'☆★システム日付取得★☆
	agstrSysDate=left(cfSetDatetime(),10)
	'☆★月度データを取得★☆
	xStr = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & Session("WK_ComCD")
	select case cfMkArraySearchData(xStr,xTemp,xTempData,false)
	case SQL_NG
		'□■　エラーログ追加　■□
		call csOutputLogTxt(err.number, "asMain(search.asp):" & err.Description & "【SQL】" & xStr, "Error","gmf671")
		agintError = SQL_NG
		exit sub
	end select
	'☆★月度取得★☆
	call csGetGetudo(agstrSysDate,xTempData(0,0),xTempData(1,0),xTempGatsudo)
	'☆★月度開始日取得★☆
	call csGetGetudoDate(xTempGatsudo,xTempData(0,0),xTempData(1,0),agstrBaseDate,xTempDay)
	'☆★閉店店舗を考慮してデータ取得★☆
	xStr = "SELECT M_店舗.企業CD,M_店舗.店舗CD,M_店舗.店舗名称 FROM M_店舗"
	xStr = xStr & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	xStr = xStr & " WHERE FCｵｰﾅｰ企業CD = " & Session("WK_ComCD")
	xStr = xStr & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xStr = xStr & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xStr = xStr & " ELSE '9999/99/99' END)>='" & agstrBaseDate & "'"
	xStr = xStr & " ORDER BY M_店舗.企業CD,M_店舗.店舗CD"
	'▲by Seike		end▲
	'検索データの取得
	xResult = cfMkArraySearchData(xStr,aglngTenpoCnt,agstrTenpoData,false)
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(1)
		exit sub
	case SQL_NG
	'DBエラー時処理
		call asErrorHTML(99)
		'□■　エラーログ追加　■□
		call csOutputLogTxt(err.number, "asMain(search.asp):" & err.Description & "【SQL】" & xStr, "Error","gmf671")
		exit sub
	case else
		cgstrSecondValueNm	= "valTenpo"								'仕入先リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtTenpo"									'仕入先リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntTenpo"								'仕入先リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(agstrKigyoData,cgintFirst)						'配列セット(企業)
		call csMoveArray(agstrTenpoData,cgintSecond)					'配列セット(店舗)
		call csMakeSecondArray(xResult,aglngKigyoCnt,0,0,1,2)			'Java配列セット

	end select

	xStr = "SELECT 企業CD,管理区分CD,管理区分名称 FROM M_管理区分"
	xStr = xStr & " WHERE 企業CD IN "
	xStr = xStr & " (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & Session("WK_ComCD") & ")"
	xStr = xStr & " ORDER BY 企業CD,管理区分CD"
	'検索データの取得
	xResult = cfMkArraySearchData(xStr,apintKbn,apstrKbnData,false)
	select case xResult
	case SQL_NG
	'DBエラー時処理
		call asErrorHTML(99)
		'□■　エラーログ追加　■□
		call csOutputLogTxt(err.number, "asMain(search.asp):" & err.Description & "【SQL】" & xStr, "Error","gmf671")
		exit sub
	case else
		cgstrSecondValueNm	= "valKanri"								'仕入先リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtKanri"									'仕入先リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntKanri"								'仕入先リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(apstrKbnData,cgintSecond)						'配列セット(店舗)
		call csMakeSecondArray(xResult,aglngKigyoCnt,0,0,1,2)			'Java配列セット
	end select
	
	call csChgSecondListValue

'HTML文作成
	%>
<body onload="asSetKensu();frmSearch.txtFrom.focus();
              csChgSecondListValue(frmSearch.selTenpoList,frmSearch.selKigyoR.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);
              csChgSecondListValue(frmSearch.selKanriKbn,frmSearch.selKigyoR.selectedIndex,null,false,true,valKanri,txtKanri,cntKanri);">
<center>
	<form action="../gmf670/list.asp" method="post" name="frmSearch" target="fraList">
	<table width="420px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="22px">
		<td nowrap width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">表示件数</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" width="250px">
			<select size="1" name="selHyoujiKensuList" style="WIDTH:50px">
<%	
	for apintIndx=5 to 25 step 5
		if apintIndx=10 then	%>
		<option value="<%=apintIndx%>" selected><%=apintIndx%></option>
		<%else%>
		<option value="<%=apintIndx%>"><%=apintIndx%></option>
		<%end if
	next
%>
			</select>件</td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" rowspan="8" width="80px" align="center">
			<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear" onclick="reset();asSetKensu();
			              csChgSecondListValue(frmSearch.selTenpoList,frmSearch.selKigyoR.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);
						  csChgSecondListValue(frmSearch.selKanriKbn,frmSearch.selKigyoR.selectedIndex,null,false,true,valKanri,txtKanri,cntKanri);">
		</td></tr>
	<tr height="22px">
		<td NOWRAP WIDTH="90px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">企業名称(R)</font></td>
		<td NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="TenpoList" name="selKigyoR" style="WIDTH:100%" ALIGN="center"
			onchange="csChgSecondListValue(frmSearch.selTenpoList,frmSearch.selKigyoR.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);
				      csChgSecondListValue(frmSearch.selKanriKbn,frmSearch.selKigyoR.selectedIndex,null,false,true,valKanri,txtKanri,cntKanri);">
<%			call csMakeList(agstrKigyoData,0,1,null,false,aglngKigyoCnt)%>
			</select></td></tr>
	<tr height="22px">
		<td NOWRAP WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
		<td NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="TenpoList" name="selTenpoList" style="WIDTH:100%" ALIGN="center">
			</select></td></tr>
	<tr height="22px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
		<font color="white">従業員区分</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="radio" name="cbxJugyoin" value="0" onclick="rdoJugyoin.value=this.value">社員
			<input type="radio" name="cbxJugyoin" value="1" onclick="rdoJugyoin.value=this.value">ＰＡ
			<input type="radio" name="cbxJugyoin" value="2" checked onclick="rdoJugyoin.value=this.value">全員
			<input type="hidden" name="rdoJugyoin" value="2">
		</td></tr>
	<tr height="22px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
		<font color="white">管理区分</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="idKanri" name="selKanriKbn" style="WIDTH:100%" ALIGN="center">				
		</select></td></tr>
<%	if apintSyoninKbn="1" then	%>
	<tr height="22px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
		<font color="white">本部承認</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="radio" name="radSyonin" value="0">未
			<input type="radio" name="radSyonin" value="1">済
			<input type="radio" name="radSyonin" value="2" checked>全員</td></tr>
<%	end if	%>
	<tr height="22px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
		<font color="white">従業員コード</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
		<input type="text" name="txtFrom" style="HEIGHT:21px; WIDTH: 70px" maxlength="8" style="text-align:right" onfocus="this.focus();">
		～
		<input type="text" name="txtTo" style="HEIGHT:21px; WIDTH: 70px" maxlength="8" style="text-align:right" onfocus="this.focus();"></td></tr>
	<tr height="22px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
		<font color="white">退職者</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="radio" name="cbxTaisyoku" value="0" onclick="rdoTaisya.value=this.value">表示
			<input type="radio" name="cbxTaisyoku" value="1" checked onclick="rdoTaisya.value=this.value">非表示
			<input type="hidden" name="rdoTaisya" value="1"></td></tr>
	</table>
	</form>
	</center>
</body>
</html>

<%
end sub
%>

<%
Sub asErrorHTML(apErrorCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML(apErrorCd) 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: apErrorCd:ｴﾗｰCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/29 Ver 001 版数を001とする  by 山村
'*            : 2008/01/11 Ver 8.1.11 新環境バグ対応 by 飯塚
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function afGotoError()
	{
		top.location.href = "../gmf670/error.asp?errorCd=<% = apErrorCd %>";
	}
	//-->
	</script>
	<body OnLoad="afGotoError();"></body>
<%
End Sub
%>
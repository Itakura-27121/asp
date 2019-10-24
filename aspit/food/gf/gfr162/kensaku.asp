<%@ Language=VBScript %>
<% Option Explicit %>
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
'*  ファイル名	: kensaku.asp
'*  版数		: 001
'*  機能概要	: 検索画面を表示
'*  備考		: FCｻﾞｰ機能
'*  更新履歴	: 2010/03/26 Ver 001 新規作成 by 鈴木
'************************************************************************
	'■ 変数宣言
	Dim aplngKigyoCd		'企業コード
	Dim apintTenpoCd		'店舗コード
	Dim apstrKitenbi		'基点日
	Dim apintErrCd			'エラーコード
	Dim apintYear			'システム年度
	Dim apintMonth			'システム月度
	'企業選択用データ
	Dim aparrKigyoDataTbl()	'企業名格納配列
	Dim apintKigyoDataCnt	'企業件数
	'店舗選択用データ
	Dim aparrTenpoDataTbl()	'店舗名格納配列
	Dim apintTenpoDataCnt	'店舗件数
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">
<script Language="JavaScript">
<!--

var subWin
// ｻﾌﾞｳｨﾝﾄﾞｳのｸﾛｰｽﾞ
function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}

// ブラウザの戻るボタンを無効化
history.forward();

// 明細表示区分ラジオボタン選択地設定
function asSetMeisaiKbn(apValue)
{
	document.frmKensaku.hidMeisaiKbn.value = apValue;
}

// クッキー値をセット(command.aspから呼び出し)
function asjSetCookie()
{
	asWindowClose();
	
	//明細出力
	csSetCookie("Meisai", frmKensaku.hidMeisai.value);
}

// クッキー値を取得
function asjGetCookie()
{
	//明細出力
	var xMeisai = csGetCookie("Meisai")
	if (xMeisai == "") {xMeisai = 0;}
	frmKensaku.hidMeisai.value = xMeisai;
	frmKensaku.rdoMeisai[parseInt(xMeisai)].checked = true;
}

// 店舗セレクトボックスを『選択なし』のみ選択状態にする
function asTenpoListNoSelect()
{
	var i
	for (i = 0; i < frmKensaku.selTenpo.length - 1; i++) {
		if (frmKensaku.selTenpo.options[i].value == "NOSELECT") {
			frmKensaku.selTenpo.options[i].selected = true;
		} else {
			frmKensaku.selTenpo.options[i].selected = false;
		}
	}
}

// 店舗検索ボタン押下時処理
function asOnClickSearchTenpo(vOwnerKigyoCd, vKitenbi)
{
	asWindowClose();
	var jKigyouCd = frmKensaku.selKigyo.options[frmKensaku.selKigyo.selectedIndex].value
	if (jKigyouCd == 0) {
		jKigyouCd = ''
	}
	csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo', vOwnerKigyoCd, vKitenbi, 0, 2, jKigyouCd, undefined, 12)
}

//-->
</script>
</head>
<%
	'店舗選択ウィンドウ
	Call csOpenTenpoSubWinS_multiChk()
	'クッキー操作関数呼び出し
	Call csGetCookie
	Call csSetCookie
	'親子セレクトボックス
	Call csChgSecondListValue
	
	'主処理
	Call asMain()

%>

<%
Sub asMain
'************************************************************************
'*  関数名		: Sub asMain() 
'*  版数		: 001
'*  機能概要	: メイン処理
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2010/03/26 Ver 001 新規作成 by 鈴木
'************************************************************************
	
	'ｾｯｼｮﾝ値取得
	aplngKigyoCd   = CLng(Trim(CStr(Session("wk_ComCD"))))
	apintTenpoCd   = CInt(Trim(CStr(Session("wk_BrcCD"))))
	
	'DB接続
	If Not cfConnectDatabase() then
		Call csOutputLogTxt(err.number, "asMain(kensaku.asp):DB接続ｴﾗｰ(" & err.Description & ")", "Error", "gfr162")
		apintErrCd = 99
		Call asErrorHTML()
		Exit Sub
	End If
	
	'検索条件の企業データ取得
	If Not afGetKigyo() Then
		Call asErrorHTML()
		Exit Sub
	End If
	
	'日付取得
	If Not afGetHiduke() Then
		Call asErrorHTML()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'店舗データ取得
	If Not afGetTenpo() Then
		Call asErrorHTML()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'HTML作成
	Call asMakeHTML
	
	'DB接続解除
	Call cfCloseDatabase
	
End Sub
%>

<%
Function afGetKigyo()
'************************************************************************
'*  関数名		: Function afGetKigyo() 
'*  版数　　	: 001
'*  機能概要	: 検索条件の企業ﾃﾞｰﾀ取得
'*  引数　　	: 無し
'*  戻り値　	: True:成功、False:失敗
'*  備考		: FCｻﾞｰ企業を検索
'*  更新履歴	: 2010/03/26 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
	
	afGetKigyo = False
	
	'基準日取得
	Select Case cfGetKijunbi(aplngKigyoCd, apstrKitenbi, False)
		Case SQL_NG, SQL_DATA_NONE
			Call csOutputLogTxt(err.number, "afGetKigyo(kensaku.asp):基準日取得ｴﾗｰ(" & err.Description & ")", "Error","gfr162")
			apintErrCd = 99
			Exit Function
	End Select
	
	'企業配列取得
	Select Case cfGetKigyoE(aplngKigyoCd, apstrKitenbi, 0, apintKigyoDataCnt, aparrKigyoDataTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyo(kensaku.asp):企業配列取得エラー(" & err.Description & ")", "Error","gfr162")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintErrCd = 3
			Exit Function
	End Select
	
	'正常終了
	afGetKigyo = True
End Function
%>

<%
Function afGetHiduke()
'************************************************************************
'*  関数名		: function afGetHiduke() 
'*  版数		: 001
'*  機能概要	: 月度・年度ﾃﾞｰﾀ取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2010/03/26 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xKigyoCd
	Dim xShimeDay
	Dim xGetsudoFlg
	Dim xstrTempDate
	Dim xarrTempDataTbl()
	Dim xintTempDataCnt
	Dim xMonth
	
	afGetHiduke = False
	
	'M_小口現金基本のデータを取得
	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "     , 締日"
	xSql = xSql & "     , 月度ﾌﾗｸﾞ"
	xSql = xSql & "  FROM M_小口現金基本"
	xSql = xSql & " WHERE 企業CD IN ("
	For xIdx = 0 To apintKigyoDataCnt - 1
		If xIdx <> 0 Then
			xSql = xSql & ","
		End If
		xSql = xSql & aparrKigyoDataTbl(0, xIdx)
	Next
	xSql = xSql & ")"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       CASE WHEN 企業CD = " & aplngKigyoCd & " THEN 0 ELSE 企業CD END"
	Select Case cfMkArraySearchData(xSql, xintTempDataCnt, xarrTempDataTbl, False)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gfr162")
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 2
			Exit Function
	End Select
	xKigyoCd    = xarrTempDataTbl(0,0)
	xShimeDay   = xarrTempDataTbl(1,0)
	xGetsudoFlg = xarrTempDataTbl(2,0)
	
	
	'設定する最終締年月を取得
	xSql = " SELECT MAX(締年月日) FROM F_小口現金締F WHERE 企業CD = " & xKigyoCd
	Select Case cfMkArraySearchData(xSql, xintTempDataCnt, xarrTempDataTbl, False)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gfr162")
			Exit Function
		Case SQL_DATA_NONE
			xstrTempDate = Left(cfSetDatetime(), 7)
		Case Else
			If IsNull(xarrTempDataTbl(0, 0)) Then
				xstrTempDate = Left(cfSetDatetime(), 7)
			Else	
				xstrTempDate = Left(xarrTempDataTbl(0, 0) ,7)
			End If
	End Select
	Call csGetGetudo(xstrTempDate, xShimeDay, xGetsudoFlg, xMonth)
	
	apintYear  = CInt(Year(xMonth)) 
	apintMonth = CInt(Month(xMonth))
	
	'正常終了
	afGetHiduke = True
End Function
%>

<%
Function afGetTenpo()
'************************************************************************
'*  関数名		: Function afGetTenpo() 
'*  版数		: 001
'*  機能概要	: 検索条件の店舗データ取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2010/03/26 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	
	afGetTenpo = False
	
	'店舗配列取得
	Select Case cfGetTenpoE(aplngKigyoCd, apstrKitenbi, 0, apintTenpoDataCnt, aparrTenpoDataTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):店舗一覧取得ｴﾗｰ(" & err.Description & ")", "Error","gfr162")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE, SQL_DATA_DEL
			apintErrCd = 1
			Exit Function
	End Select
	
	'企業 - 店舗セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valTenpo"								'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm   = "txtTenpo"								'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'店舗リスト店舗毎カウント JAVA格納配列名
	Call csMoveArray(aparrKigyoDataTbl, cgintFirst)					'配列セット(企業)
	Call csMoveArray(aparrTenpoDataTbl, cgintSecond)				'配列セット(店舗)
	Call csMakeSecondArray(SQL_SUCCESS,apintKigyoDataCnt,2,3,1,2)	'Java配列セット
	
	'正常終了
	afGetTenpo = True
End function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名		: Sub asMakeHTML() 
'*  版数		: 001
'*  機能概要	: HTML文作成
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2010/03/26 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
	Dim xChgSelTenpo
	
	'セレクトボックス自動生成処理を設定
	xChgSelTenpo = "csChgSecondListValue(frmKensaku.selTenpo, frmKensaku.selKigyo.selectedIndex, null, false, true, valTenpo, txtTenpo, cntTenpo);"
	
%>
<body onload="asjGetCookie();<%=xChgSelTenpo%>" onunload="asWindowClose();">
<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	<table align="center" height="100%" width="100%">
	<tr>
		<td>
			<table align="center" width="420px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GF_TABLE_BORDERCOLOR %>" bordercolordark="<% = GF_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GF_TABLE_BORDERCOLORLIGHT %>">
			<%'対象月(Taisho_Year、Taisho_Month)、入力リセットボタン%>
			<tr>
				<td nowrap width="70px" bgcolor="<% = GF_TABLE_TITLE %>">
					<font color="white">対象月</font>
				</td>
				<td nowrap width="260px" bgcolor="<% = GF_TABLE_FIELD %>" >
					<select name="Taisho_Year" style="width:60px;">
						<%For xIdx = apintYear - 2 To apintYear + 2%>
						<option value="<%= xIdx%>" <%If xIdx = apintYear Then Response.Write("selected") End If%>><%= xIdx%></option>
						<%Next%>
					</select>&nbsp;年&nbsp;
					<select name="Taisho_Month" style="width:50px;">
						<%For xIdx = 1 To  12%>
						<option value="<%= Right("00" & xIdx, 2)%>" <%If xIdx = apintMonth Then Response.Write("selected") End If%>><%=xIdx%></option>
						<%Next%>
					</select>月度
				</td>
				<td nowrap width="90px" bgcolor="<% = GF_TABLE_FIELD %>">
					<input type="button" style="width:100%" name="btnReset" value="入力リセット" onclick="asWindowClose();reset();asjGetCookie();asTenpoListNoSelect();">
				</td>
			</tr>
			<%'企業名(selKigyoList) - 0:選択なし、その他:選択企業CD%>
			<tr>
				<td bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
					<font color="white">企業名(E)</font>
				</td>
				<td nowrap bgcolor="<% = GF_TABLE_FIELD %>" colspan="2">
					<select name="selKigyo" style="width:100%" onchange="<%= xChgSelTenpo%>asWindowClose();asTenpoListNoSelect();">
						<%Call csMakeList(aparrKigyoDataTbl, 0, 1, Null, False, apintKigyoDataCnt)%>
					</select>
				</td>
			</tr>
			<%'店舗名(selTenpo) - NOSELECT:選択無し、その他:選択店舗CD%>
			<tr>
				<td bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
					<font color="white">店舗名</font>
				</td>
				<td nowrap bgcolor="<% = GF_TABLE_FIELD %>">
					<select name="selTenpo" style="width:100%" multiple size="4">
					</select>
				</td>
				<td nowrap bgcolor="<% = GF_TABLE_FIELD %>">
					<input type="button" value="店舗検索" style="width:100%" name="btnSearchTenpo" onclick="asOnClickSearchTenpo(<%= aplngKigyoCd%>,'<%=apstrKitenbi%>')">
				</td>
			</tr>
			<%'明細出力(selTenpo) - NOSELECT:選択無し、その他:選択店舗CD%>
			<tr>
				<td nowrap bgcolor="<% = GF_TABLE_TITLE %>">
					<font color="white">明細出力</font>
				</td>
				<td nowrap bgcolor="<% = GF_TABLE_FIELD %>" colspan="2">
					<input type="hidden" name="hidMeisai" value="0">
					<input type="radio" name="rdoMeisai" value="0" onclick="frmKensaku.hidMeisai.value=0" checked>無
					<input type="radio" name="rdoMeisai" value="1" onclick="frmKensaku.hidMeisai.value=1">有
				</td>
			</tr>
			</table>
		</td>
	</tr>
	<%'hidden項目%>
	<input type="hidden" name="hidSessionId"    value="<%= Session.SessionID%>">
	<input type="hidden" name="hidUserId"       value="<%= Session("LogonID")%>">
	<input type="hidden" name="hidProcId"       value="<%= Session("PROCID")%>">
	<input type="hidden" name="hidLogonKigyoCd" value="<%= aplngKigyoCd %>">
	<input type="hidden" name="hidLogonTenpoCd" value="<%= apintTenpoCd %>">
	<input type="hidden" name="hidLogonComType" value="<%= Session("wk_ComType")%>">
	</table>
</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名		: Sub asErrorHTML() 
'*  版数		: 001
'*  機能概要	: エラーHTML文作成
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2010/03/26 Ver 001 新規作成 by 鈴木
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "../gfr160/error.asp?errorCd=<% = apintErrCd %>";
}
-->
</script>
<body OnLoad="GotoError();">
</body>
<%
End Sub
%>

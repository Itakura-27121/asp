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
'*  版数		: 003
'*  機能概要	: 検索画面を表示
'*  備考		:
'*  更新履歴	: 2008/03/21 Ver 001 版数を001とする  by 姫原
'*				: 2008/12/04 Ver 8.11.18 CSVダウンロードの追加/閉店店舗対応 by 北原
'*				: 2010/03/26 Ver 003 帳票SVF化対応、ｼﾞｰ/ｻﾞｰ/SVR機能追加、閉店店舗対応 by 鈴木
'************************************************************************
	'■ 変数宣言
	Dim aplngKigyoCd		'企業コード
	Dim apintTenpoCd		'店舗コード
	Dim apstrTenpoKbn		'店舗区分
	Dim apstrKitenbi		'基点日
	Dim apintErrCd			'エラーコード
	Dim apintYear			'システム年度
	Dim apintMonth			'システム月度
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

// ブラウザの戻るボタンを無効化
history.forward();

var subWin
// ｻﾌﾞｳｨﾝﾄﾞｳのｸﾛｰｽﾞ
function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}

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

//-->
</script>
</head>
<%
	'店舗検索ウィンドウ
	Call csOpenTenpoSubWinS_multiChk()
	'クッキー操作関数呼び出し
	Call csGetCookie
	Call csSetCookie
	
	'主処理
	Call asMain()

%>

<%
Sub asMain
'************************************************************************
'*  関数名		: Sub asMain() 
'*  版数		: 002
'*  機能概要	: メイン処理
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2008/03/21 Ver 001 版数を001とする  by 姫原
'*				: 2010/03/26 Ver 002 帳票SVF化対応、ｼﾞｰ/ｻﾞｰ/SVR機能追加、閉店店舗対応 by 鈴木
'************************************************************************
	
	'ｾｯｼｮﾝ値取得
	aplngKigyoCd   = CLng(Trim(CStr(Session("wk_ComCD"))))
	apintTenpoCd   = CInt(Trim(CStr(Session("wk_BrcCD"))))
	
	'DB接続
	If Not cfConnectDatabase() then
		Call csOutputLogTxt(err.number, "asMain(kensaku.asp):DB接続ｴﾗｰ(" & err.Description & ")", "Error", "gfr160")
		apintErrCd = 99
		Call asErrorHTML()
		Exit Sub
	End If
	
	'日付取得
	If Not afGetHiduke() Then
		Call asErrorHTML()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'店舗区分取得
	If Not afGetTenpoKbn() Then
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
Function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 月度・年度ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/03/26 Rev 10.3.26 SVF対応(asMakeHTML()より関数化) by 鈴木
'************************************************************************
	Dim xSql
	Dim xShimeDay
	Dim xGetsudoFlg
	Dim xstrTempDate
	Dim xarrTempDataTbl()
	Dim xintTempDataCnt
	Dim xMonth
	
	afGetHiduke = False
	
	'M_小口現金基本のデータを取得
	xSql = "SELECT 締日,月度ﾌﾗｸﾞ FROM M_小口現金基本 WHERE 企業CD = " & aplngKigyoCd
	Select Case cfMkArraySearchData(xSql, xintTempDataCnt, xarrTempDataTbl, False)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gfr160")
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 2
			Exit Function
	End Select
	xShimeDay   = xarrTempDataTbl(0,0)
	xGetsudoFlg = xarrTempDataTbl(1,0)
	
	
	'設定する最終締年月を取得
	xSql = " SELECT MAX(締年月日) FROM F_小口現金締F WHERE 企業CD = " & aplngKigyoCd
	Select Case cfMkArraySearchData(xSql, xintTempDataCnt, xarrTempDataTbl, False)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gfr160")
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
Function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: Function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: ログインユーザの店舗区分取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2008/03/21 Ver 001 版数を001とする  by 姫原
'************************************************************************
	Dim xSql

	afGetTenpoKbn = False
	
	'店舗マスタからデータ取得
	xSql = ""
	xSql = xSql & "SELECT 店舗区分"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND 店舗CD = " & apintTenpoCd
	'SQL実行
	Select Case cfGetSearchData(xSql, apstrTenpoKbn, False)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gfr160")
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 1
			Exit Function
	End Select
	
	afGetTenpoKbn = True
	
End Function
%>

<%
Function afGetTenpo()
'************************************************************************
'*  関数名		: Function afGetTenpo() 
'*  版数		: 003
'*  機能概要	: 検索条件の店舗データ取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2008/03/21 Ver 001 版数を001とする  by 姫原
'*				: 2008/12/04 Ver 8.11.18 閉店店舗対応 by 北原
'*				: 2010/03/26 Ver 003 店舗配列取得処理変更(共通関数) by 鈴木
'************************************************************************
	Dim xSql
	
	afGetTenpo = False
	
	If apstrTenpoKbn <> "1" Then
		'本部以外の場合、店舗取得処理を行わない
		afGetTenpo = True
		Exit Function
	End If
	
	'基準日取得
	Select Case cfGetKijunbi(aplngKigyoCd, apstrKitenbi, False)
		Case SQL_NG, SQL_DATA_NONE
			Call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):基準日取得ｴﾗｰ(" & err.Description & ")", "Error","gfr160")
			apintErrCd = 99
			Exit Function
	End Select
	
	'店舗配列取得
	Select Case cfGetTenpo(aplngKigyoCd, apstrKitenbi, 0, apintTenpoDataCnt, aparrTenpoDataTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):店舗一覧取得ｴﾗｰ(" & err.Description & ")", "Error","gfr160")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE, SQL_DATA_DEL
			apintErrCd = 1
			Exit Function
	End Select
	
	'正常終了
	afGetTenpo = true
End function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名		: Sub asMakeHTML() 
'*  版数		: 003
'*  機能概要	: HTML文作成
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2008/03/21 Ver 001 版数を001とする  by 姫原
'*				: 2008/12/03 Ver 8.11.18 CSVダウンロードの追加 by 北原
'*				: 2010/03/26 Ver 003 帳票SVF化対応、FCｼﾞｰ機能・FCｻﾞｰ機能・SVR機能対応 by 鈴木
'************************************************************************
	Dim xIdx
	
%>
<body onload="asjGetCookie();" onunload="asWindowClose();">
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
					<input type="button" style="width:100%" name="btnReset" value="入力リセット" onclick="asWindowClose();reset();asjGetCookie();">
				</td>
			</tr>
			<%'店舗名(selTenpo) - NOSELECT:選択無し、その他:選択店舗CD%>
			<%If apstrTenpoKbn = "1" Then%>
			<tr>
				<td bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
					<font color="white">店舗名</font>
				</td>
				<td nowrap bgcolor="<% = GF_TABLE_FIELD %>">
					<select name="selTenpo" style="width:100%" multiple size="4">
						<%Call csMakeList(aparrTenpoDataTbl, 0, 1, "NOSELECT", True, apintTenpoDataCnt)%>
					</select>
				</td>
				<td nowrap bgcolor="<% = GF_TABLE_FIELD %>">
					<input type="button" value="店舗検索" style="width:100%" name="btnSearchTenpo" onclick="asWindowClose();csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo',<%=aplngKigyoCd%>,'<%=apstrKitenbi%>',0,0)">
				</td>
			</tr>
			<%Else%>
			<input type="hidden" name="selTenpo" value="<%= apintTenpoCd%>">
			<%End If%>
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
	<input type="hidden" name="selKigyo"        value="<%= aplngKigyoCd %>">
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
	top.location.href = "../gfr160/error.asp?errorCd=<% = apintErrCd %>";
}
-->
</script>
<body OnLoad="GotoError();">
</body>
<%
End Sub
%>

<%@ Language=VBScript %>
<%Option Explicit%>
<%Response.Buffer = TRUE%>
<%
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : 帳票プレビュー表示
'*  備考        :
'*  更新履歴    : 2008/03/12 Ver 8.3.12 新規作成 by 大庭
'*              : 2010/03/24 Ver 002 SVF化、ｼﾞｰｻﾞｰSVR機能追加 by 鈴木
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
	
	'■ 変数宣言
	Dim apintErrCd			'ｴﾗｰｺｰﾄﾞ
	Dim aplngKigyoCd		'ﾛｸﾞｵﾝ企業CD
	Dim apstrSysDate		'ｼｽﾃﾑ日時
	'前画面入力値
	Dim apstrReqDateFrom	'購入日From
	Dim apstrReqDateTo		'購入日To
	Dim apstrReqSelKigyoCd	'選択企業CD(0:選択無し)
	Dim apstrReqSelTenpoCd	'選択店舗CD(NOSELECT:選択無し) ※通常機能以外の場合、企業CD+店舗CD
	Dim apstrReqSelKamokuCd	'選択科目CD(NOSELECT:選択無し)
	Dim apintReqMeisai		'明細表示(0:無し 1:有り)
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_StyleSheet %>">
<script language="javascript">
<!--

// ブラウザの戻るボタンを無効化
history.forward();

// プレビューボタン使用可能に
function ajPrevOn()
{
	parent.fraCommand.imgPreview.removeAttribute("disabled");
	parent.fraCommand.imgPreview.src="../images/preview.gif";
}

//-->
</script>
<%	
	'主処理
	Call asMain
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'************************************************************************

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'ｾｯｼｮﾝ値取得
	apstrSysDate = cfSetDatetime()
	aplngKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	
	'前画面入力値の取得
	apstrReqDateFrom    = cfFormatDate(Trim(CStr(Request("selFromY"))), Trim(CStr(Request("selFromM"))), Trim(CStr(Request("selFromD"))))
	apstrReqDateTo      = cfFormatDate(Trim(CStr(Request("selToY"))), Trim(CStr(Request("selToM"))), Trim(CStr(Request("selToD"))))
	apstrReqSelKigyoCd  = Trim(CStr(Request("selKigyo")))
	apstrReqSelTenpoCd  = Trim(CStr(Request("selTenpo")))
	apstrReqSelKamokuCd = Trim(CStr(Request("selKamoku")))
	apintReqMeisai      = CInt(Trim(CStr(Request("hidMeisai"))))
	
'☆☆☆☆　Status表示　☆☆☆☆
	Call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆☆　Status表示　☆☆☆☆	
	
	'DB接続
	If Not cfConnectDatabase Then
		Call csOutputLogTxt(err.number, "asMain(crw.asp):DB接続ｴﾗｰ(" & err.Description & ")", "Error", "gfr150")
		apintErrCd = 99
		Call asMsgHTML()
		Exit Sub
	End If
	
	'操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, apstrSysDate)
	End If
	
'☆☆☆☆　Status表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(5)
'☆☆☆☆　Status表示　☆☆☆☆
	
	'対象データ取得
	If Not afGetData() Then
		Call cfCloseDatabase
		Call asMsgHTML()
		Exit Sub
	End If
	
'☆☆☆☆　Status表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(5)
'☆☆☆☆　Status表示　☆☆☆☆
	
	'レポート表示	
	If Not afOpenRpt() Then
		Call cfCloseDatabase
		Call asMsgHTML()
		Exit Sub
	End If
	
	'DB接続解除
	Call cfCloseDatabase

End Sub
%>

<%
Function afGetData()
'************************************************************************
'*  関数名		: Function afGetData
'*  版数		: 002
'*  機能概要	: 処理対象のデータをワークにinsert
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2008/03/12 Ver 8.3.12 新規作成 by 大庭
'*				: 2010/03/24 Ver 002 SVF化、ｼﾞｰｻﾞｰSVR機能追加 by 鈴木
'************************************************************************
	Dim xSql 
	Dim xstrTenpoCSV
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM
	
On Error Resume Next
		
	afGetData = False
	
	'抽出対象店舗のCSVを生成
	xstrTenpoCSV = apstrReqSelTenpoCd
	'店舗選択無しの場合、全店舗分のCSV文字列を取得する
	If InStr(xstrTenpoCSV, "NOSELECT") <> 0 Then
		If Not cfGetTenpoCSV(aplngKigyoCd, Session("LogonId"), 0, Right(Session("PROCID"),1), xstrTenpoCSV, True, True, "", False) Then
			Call csOutputLogTxt(err.number, "afGetData(crw.asp):店舗CSV取得ｴﾗｰ(" & err.Description & ")", "Error", "gfr150")
			apintErrCd = 99
			Exit Function
		End If
	Else
		'各コードをｼﾝｸﾞﾙｸｫｰﾄで囲う(SQL実行時のｵｰﾊﾞｰﾌﾛｰ回避のため)
		xstrTenpoCSV = "'" & Replace(xstrTenpoCSV, ",", "','") & "'"
	End If
	
	'ワークデータ登録
	xSql = ""
	xSql = xSql & "INSERT INTO SVF_小口現金支出一覧表"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 年月日"
	xSql = xSql & "     , 科目CD"
	xSql = xSql & "     , 科目名称"
	xSql = xSql & "     , 伝票番号"
	xSql = xSql & "     , 行番号"
	xSql = xSql & "     , 品目"
	xSql = xSql & "     , 購入金額"
	xSql = xSql & "     , 明細出力"
	xSql = xSql & "     , 対象期間"
	xSql = xSql & "     ) "
	xSql = xSql & "SELECT '" & Session.SessionID & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     , F_小口現金出金F.企業CD"
	xSql = xSql & "     , F_小口現金出金F.店舗CD"
	xSql = xSql & "     , F_小口現金出金F.年月日"
	xSql = xSql & "     , F_小口現金出金F.科目CD"
	xSql = xSql & "     , M_小口現金科目.科目名称"
	If apintReqMeisai = 0 Then
		'明細出力有り
		xSql = xSql & "     , 0"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , ''"
		xSql = xSql & "     , SUM(F_小口現金出金F.金額)"
	Else
		'明細出力無し
		xSql = xSql & "     , F_小口現金出金F.伝票番号"
		xSql = xSql & "     , F_小口現金出金F.行番号"
		xSql = xSql & "     , F_小口現金出金F.品目"
		xSql = xSql & "     , F_小口現金出金F.金額"
	End If
	xSql = xSql & "     , " & apintReqMeisai
	If apstrReqDateFrom = apstrReqDateTo Then
		'FromとToが同一日
		xSql = xSql & "     , '" & Format(apstrReqDateFrom, "yyyy年mm月dd日") & "（" & Format(apstrReqDateFrom,"aaa") & "）'"
	Else
		xSql = xSql & "     , '" & Format(apstrReqDateFrom, "yyyy年mm月dd日") & "（" & Format(apstrReqDateFrom,"aaa") & "）' + ' ～ ' + "
		xSql = xSql & "       '" & Format(apstrReqDateTo, "yyyy年mm月dd日") & "（" & Format(apstrReqDateTo,"aaa") & "）'"
	End If
	xSql = xSql & "  FROM F_小口現金出金F"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_小口現金科目"
	xSql = xSql & "    ON F_小口現金出金F.企業CD = M_小口現金科目.企業CD"
	xSql = xSql & "   AND F_小口現金出金F.科目CD = M_小口現金科目.科目CD"
	xSql = xSql & "	WHERE F_小口現金出金F.科目CD <> 0"
	xSql = xSql & "   AND F_小口現金出金F.年月日 BETWEEN '" & apstrReqDateFrom & "' AND '" & apstrReqDateTo & "'"
	If apstrReqSelKamokuCd <> "NOSELECT" Then
		xSql = xSql & "   AND F_小口現金出金F.科目CD = " & apstrReqSelKamokuCd
	End If
	'企業、店舗の絞込みは機能別に行う
	Select Case Right(Trim(CStr(SESSION("PROCID"))), 1)
		Case "0"
			'通常機能の場合
			xSql = xSql & "   AND F_小口現金出金F.企業CD = " & apstrReqSelKigyoCd
			If apstrReqSelTenpoCd <> "NOSELECT" Then
				xSql = xSql & "   AND F_小口現金出金F.店舗CD = " & apstrReqSelTenpoCd
			End If
		Case Else
			'通常機能以外の場合
			If apstrReqSelKigyoCd <> "0" Then
				xSql = xSql & " AND F_小口現金出金F.企業CD = " & apstrReqSelKigyoCd
			End If
			xSql = xSql & " AND Right('0000000' + Convert(Varchar, F_小口現金出金F.企業CD) ,8)"
			xSql = xSql & "     + Right('000' + Convert(Varchar, F_小口現金出金F.店舗CD), 4) IN (" & xstrTenpoCSV & ")"
	End Select
	If apintReqMeisai = 0 Then	
		'明細出力無しの場合
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       F_小口現金出金F.企業CD"
		xSql = xSql & "     , F_小口現金出金F.店舗CD"
		xSql = xSql & "     , F_小口現金出金F.年月日"
		xSql = xSql & "     , F_小口現金出金F.科目CD"
		xSql = xSql & "     , M_小口現金科目.科目名称"
	End If
	'SQL実行
	objConn.execute xSql
	If err <> 0 then
		Call csOutputLogTxt(err.number, "afGetData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gfr150")
		apintErrCd = 99
		Exit Function
	End If
	
	
	
	'帳票表示設定を取得
	If Not cfGetRptDispConf(aplngKigyoCd, Session("wk_BrcCd"), Session("wk_ComType"), "SVF_小口現金支出一覧表", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afGetData(crw.asp):帳票表示設定取得ｴﾗｰ(" & err.Description & ")", "Error","gfr150")
		apintErrCd = 99
		Exit Function
	End If
	
	'帳票表示名称を設定
	xSql = ""
	xSql = xSql & "UPDATE SVF_小口現金支出一覧表"
	xSql = xSql & "   SET 企業CDL   = " & xstrItemKigyoCD_L
	xSql = xSql & "     , 企業名称L = " & xstrItemKigyoNM_L
	xSql = xSql & "     , 店舗名称  = " & xstrItemTenpoNM
	xSql = xSql & "     , 企業名称R = " & xstrItemKigyoDisp_R
	xSql = xSql & "  FROM SVF_小口現金支出一覧表"
	xSql = xSql & "     " & xstrJoinSql
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	objConn.execute xSql
	If err <> 0 then
		Call csOutputLogTxt(err.number, "afGetData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gfr150")
		apintErrCd = 99
		Exit Function
	End If
	
	'正常終了
	afGetData = True
End Function
%>

<%
Function afOpenRpt()
'************************************************************************
'*  関数名　　: Function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2008/03/12 Ver 8.3.12 新規作成 by 大庭
'************************************************************************
	Dim xSql
	Dim xobjSvf
	
On Error Resume Next
	
	afOpenRpt = False
	
	'ワークデータ抽出SQL
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "     , Right('0000000' + Convert(Varchar, 企業CD) ,8) + Right('000' + Convert(Varchar, 店舗CD), 4) AS 改ページキー"
	xSql = xSql & "  FROM SVF_小口現金支出一覧表"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"	
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       CASE WHEN 企業CD = " & aplngKigyoCd & " THEN 0 ELSE 企業CD END"
	xSql = xSql & "     , 店舗CD, 科目CD, 年月日, 伝票番号, 行番号"
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gfr150")
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 1
			Exit Function
	End Select
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gfr150.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	'xobjSvf.AddItemAssign "対象年月"     , apintYear & "年" & apintMonth & "月度"
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview();")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afReportHTML = True
End Function
%>


<%
Sub asMsgHTML()
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/12 Ver 8.3.12 新規作成 by 大庭
'************************************************************************
	Dim xMsg
	
'☆☆☆☆　Status非表示　☆☆☆☆
	Call csClsPGSTATUS()
'☆☆☆☆　Status非表示　☆☆☆☆	
	
	Select Case apintErrCd
		Case 1
			xMsg = "検索データはありませんでした"
		Case 99
			xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select
	
%>
<body OnLoad="ajPrevOn();">
<center>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center">
	<td NOWRAP align="center">
	<center>
		<font color="red"><strong><%= xMsg%></strong></font>
	</center>
	</td>
</tr>
</table>
</center>
</body>
</html>
<%
End Sub
%>
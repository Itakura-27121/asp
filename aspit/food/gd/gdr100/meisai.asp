<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 検索結果表示
'*  備考        :
'*  更新履歴    : 2010/10/26 Rev 10.10.26 新規作成(gdr060流用) by M.Iiduka
'*              : Rev 22.1.6   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 23.07.26 V2A9-467 アスピットからの請求書におけるレイアウト変更(s-1211) by 山下
'*              : Rev 24.2.6  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
	Dim apintErrCd		'エラーコード
	
	Dim agvalTblData()		'検索結果データ
	Dim agintRcdCnt			'検索データ総数
	Dim agintResultFlg      '検索結果フラグ
	
	'前画面入力値
	Dim apintSelDispKbn		'選択表示区分(3：企業 2：業者 6：ﾒｰｶｰ)
	Dim apstrSelYM_From		'選択請求年月FROM
	Dim apstrSelYM_To		'選択請求年月TO
	Dim apstrInKigyoCd_From	'入力コードFROM
	Dim apstrInKigyoCd_To	'入力コードTO
	Dim apstrInSeiNo_From	'入力請求書番号FROM
	Dim apstrInSeiNo_To		'入力請求書番号TO
	Dim apstrInKigyoNM		'入力企業名称
	Dim apintSelDispNum		'選択表示件数
	Dim apintZeroFlg		'０円を含む
	Dim apintWebFukumuFlg	'WEB発行含む
	Dim apintWebNomiFlg		'WEB発行のみ
	Dim apintYusenzyuni		'優先順位
	Dim apstrInvoiceStartDate'[M_ｺﾝﾄﾛｰﾙ].[適格請求書開始日]
	Dim apZeroSeikyuSyoStopMonth	'ゼロ円請求書発行停止年月
	
	Dim apWkTime
	Dim apRcdNum
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

var Win;

//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (Win==null){
		return true;
	}
	if (Win.closed){
		return true;
	}else{
		Win.close();
	}
}
-->
</script>
</head>
<%

	Call csGetCookie
	
	'メイン
	Call asMain

	'DB接続解除
	Call cfCloseDataBase
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csClsPGSTATUS()	'異常終了時対応
'☆☆☆　Satus表示　☆☆☆☆
	
	
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2010/10/26 Rev 10.10.26 新規作成(gdr060流用) by M.Iiduka
'*           : Rev 24.2.6  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'******* 進捗バー 初期化 *******
	apcntStatus=20
	Call csSetPGSTATUS_H()
	
	
	'前画面からの引継値を取得
	apintSelDispKbn     = SESSION("wk_ComType")              	'企業区分(2:業者 3:本部/店舗 6:ﾒｰｶｰ)
	if CStr(apintSelDispKbn) = "4" then
		apintSelDispKbn = 3
	end if
	
	apstrSelYM_From     = Trim(CStr(Request("hidSeiYMF")))		'請求対象月FROM
	If apstrSelYM_From = "" Then
		apstrSelYM_From = Trim(CStr(Request("TaishoFrom_Year"))) & "/" & Trim(CStr(Request("TaishoFrom_Month")))
	End If
	apstrSelYM_To       = Trim(CStr(Request("hidSeiYMT")))		'請求対象月TO
	If apstrSelYM_To = "" Then
		apstrSelYM_To = Trim(CStr(Request("TaishoTo_Year")))   & "/" & Trim(CStr(Request("TaishoTo_Month")))
	End If
	apstrInSeiNo_From   = Trim(CStr(Request("txtSeiNoFrom")))	'開始請求書番号

	apintSelDispNum     = CInt(Trim(CStr(Request("selHyoujiKensuList"))))
	apRcdNum            = Request("hidRecNum")
	apWkTime            = Request("hidWkTime")
	If apWkTime = "" Then
		apWkTime = cfSetDatetime()
	End If

	apZeroSeikyuSyoStopMonth = Request("hidZeroSeikyuSyoStopMonth")

	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'DB接続
	If Not cfConnectDatabase() Then
		Call csOutputLogTxt(err.number, "asMain(meisai.asp):DB接続ｴﾗｰ(" & err.Description & ")", "Error", SESSION("PROCID"))
		apintErrCd = 99
		Call csSetPGSTATUS_F()
		Call asMsgHTML()
		Exit Sub
	End If
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'ワークデータの更新処理
	Select Case Request("hidPhase")
		Case "1", "2"
			'ページ移動時、プレビュー押下時
			If Not afUpdData() Then
				Call csSetPGSTATUS_F()
				Call asMsgHTML()
				Exit Sub
			End If
		Case Else
			'初期表示時
			If Not afSetData() Then
				Call csSetPGSTATUS_F()
				Call asMsgHTML()
				Exit Sub
			End If
	End Select
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'データ取得
	If Not afGetData() Then
		Call asMsgHTML()
		Exit Sub
	End If
	
	'******* 進捗バー +1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'HTML作成
	Call asEditHTML
	
End Sub
%>

<%
Function afUpdData()
'************************************************************************
'*  関数名　　: Function afUpdData() 
'*  版数　　　: 001
'*  機能概要　: 処理対象ﾃﾞｰﾀの更新
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/10/26 Rev 10.10.26 新規作成(gdr060流用) by M.Iiduka
'************************************************************************
	Dim xSql

On Error Resume Next
	
	afUpdData = False
	
	'表示された請求書の選択ﾌﾗｸﾞを一度全て"0"にする
	If Trim(CStr(Request("hidSentakuAll"))) <> "" Then
		xSql = ""
		xSql = xSql & "UPDATE WD_請求書再発行"
		xSql = xSql & "   SET 選択ﾌﾗｸﾞ = 0"
		xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & apWkTime & "'"
		xSql = xSql & "   AND 請求書番号 IN (" & Request("hidSentakuAll") & ")"
		'SQL実行
		objConn.execute xSql
		If Err <> 0 Then
			Call csOutputLogTxt(err.number, "afUpdData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		End If
	End If
	
	'選択された請求書の選択ﾌﾗｸﾞのみ"1"にする
	If Trim(CStr(Request("chkSentaku"))) <> "" Then
		xSql = ""
		xSql = xSql & "UPDATE WD_請求書再発行"
		xSql = xSql & "   SET 選択ﾌﾗｸﾞ = 1"
		xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & apWkTime & "'"
		xSql = xSql & "   AND 請求書番号 IN (" & Request("chkSentaku") & ")"
		'SQL実行
		objConn.execute xSql
		If Err <> 0 Then
			Call csOutputLogTxt(err.number, "afUpdData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		End If
	End If
	
	'正常終了
	afUpdData = True	
	
End Function
%>

<%
Function afSetData()
'************************************************************************
'*  関数名　　: Function afSetData()
'*  版数　　　: 001
'*  機能概要　: 企業食材マスタよりデータ取得しワークへ格納
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: 
'*  更新履歴　: 2010/10/26 Rev 10.10.26 新規作成(gdr060流用) by M.Iiduka
'*            : Rev 23.07.26 V2A9-467 アスピットからの請求書におけるレイアウト変更(s-1211) by 山下
'*            : Rev 24.2.6  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
Dim xSql
Dim apstrSeiYMDF		'開始請求対象月末日
Dim apstrSeiYMDT		'終了請求対象月末日
Dim aplngSeiMonths		'請求対象月数
Dim apstrSeiYMD			'請求対象月末日(ループ用)
Dim aplngSimeIDF		'開始締ID(企業区分&請求対象月&末日)
Dim aplngSimeIDT		'終了締ID(企業区分&請求対象月&末日)
Dim aplngSimeID			'締ID(ループ用)
Dim ix

On Error Resume Next
	
	afSetData = False
	
	'M_コントロール.適格請求書開始日取得
	Call afGetInvoiceStartDate()
	
	apstrSeiYMDF = cstr(DATEADD("d",-1,cstr(DATEADD("m",1,apstrSelYM_From & "/01"))))	'開始請求対象月末日
	apstrSeiYMDT = cstr(DATEADD("d",-1,cstr(DATEADD("m",1,apstrSelYM_To & "/01"))))	'終了請求対象月末日
	aplngSeiMonths = DATEDIFF("m",apstrSeiYMDF,apstrSeiYMDT)
	aplngSimeIDF = apintSelDispKbn & LEFT(apstrSelYM_From,4) & MID(apstrSelYM_From,6,2) _
				  & RIGHT(DATEADD("d",-1,DATEADD("m",1,apstrSelYM_From & "/01")),2)	'開始締ID
	aplngSimeIDT = apintSelDispKbn & LEFT(apstrSelYM_To,4) & MID(apstrSelYM_To,6,2) _
				  & RIGHT(DATEADD("d",-1,DATEADD("m",1,apstrSelYM_To & "/01")),2)	'終了締ID
	
	apstrSeiYMD = apstrSeiYMDF	'まずは開始請求対象月末日をセット
	aplngSimeID = aplngSimeIDF	'まずは開始締IDをセット
	for ix=0 to aplngSeiMonths

	'【SQL文】
	xSql=""
	xSql=xSql & "INSERT INTO WD_請求書再発行"
	xSql=xSql & "     ( SESSIONID"
	xSql=xSql & "     , 作成日時"
	xSql=xSql & "     , 請求書番号"
	xSql=xSql & "     , 締ID"
	xSql=xSql & "     , 企業CD"
	xSql=xSql & "     , 企業名称"
	xSql=xSql & "     , 店舗CD"
	xSql=xSql & "     , 店舗名称"
	xSql=xSql & "     , 請求金額"
	xSql=xSql & "     , 選択ﾌﾗｸﾞ"
	xSql=xSql & "     , 残高"
	xSql=xSql & "     , WEB発行済ﾌﾗｸﾞ"
	xSql=xSql & "     , ゼロ円請求書ﾌﾗｸﾞ"
	xSql=xSql & "     ) "
	
	'企業(店舗) or 仕入先(営業所あり) ⇒ 請求個別マスタから
	if CStr(SESSION("wk_ComType")) = "4" or (CStr(SESSION("wk_ComType")) = "2" and CStr(SESSION("wk_BrcCD")) <> "0") then
		xSql=xSql & "SELECT '" & Session.SessionID & "' "
		xSql=xSql & "     , '" & apWkTime & "'"
		xSql=xSql & "     , D_請求書履歴.請求書番号"
		xSql=xSql & "     , D_請求書履歴.締ID"
		xSql=xSql & "     ," & SESSION("wk_ComCD") 
		xSql=xSql & "     , LEFT(D_請求書履歴.締名称,10)"
		xSql=xSql & "     ," & SESSION("wk_BrcCD") 
		xSql=xSql & "     , ''"
		xSql=xSql & ",CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
		xSql=xSql & "     D_請求書履歴.計算列_標準税率対象合計+D_請求書履歴.計算列_標準税率消費税 "
		xSql=xSql & " ELSE "
        xSql=xSql & "     D_請求書履歴.当月請求金額+D_請求書履歴.当月消費税 "
        xSql=xSql & " End AS 請求金額 "
		xSql=xSql & "     ,0 "
		xSql=xSql & ",CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
		xSql=xSql & "     IsNull(WK_請求書履歴.前月残高,0)-IsNull(D_入金前回.入金金額,0)-IsNull(D_入金前回.値引金額,0)-IsNull(D_入金前回.振込手数料金額,0)"
        xSql=xSql & "- (IsNull(D_入金.入金金額,0) +"
        xSql=xSql & " IsNull(D_入金.値引金額,0) +"
        xSql=xSql & " IsNull(D_入金.振込手数料金額,0))"
        xSql=xSql & " + D_請求書履歴.計算列_標準税率対象合計 "
        xSql=xSql & " + D_請求書履歴.計算列_標準税率消費税"
	    xSql=xSql & " ELSE "
	    xSql=xSql & "     IsNull(WK_請求書履歴.前月残高,0)-IsNull(D_入金前回.入金金額,0)-IsNull(D_入金前回.値引金額,0)-IsNull(D_入金前回.振込手数料金額,0)"
	    xSql=xSql & "+ D_請求書履歴.前月課金差額 + D_請求書履歴.前月課金税差額 "
	    xSql=xSql & "- (IsNull(D_入金.入金金額,0) +"
	    xSql=xSql & "IsNull(D_入金.値引金額,0) +"
	    xSql=xSql & "IsNull(D_入金.振込手数料金額,0))"
	    xSql=xSql & " + D_請求書履歴.当月請求金額+D_請求書履歴.当月消費税"
	    xSql=xSql & " End AS 残高 "
		xSql=xSql & "     , D_請求書履歴.WEB発行済ﾌﾗｸﾞ"
		xSql=xSql & "     , D_請求書履歴.計算列_ゼロ円請求書ﾌﾗｸﾞ"
		xSql=xSql & "  FROM (SELECT WEB発行不可年月 FROM D_請求ｺﾝﾄﾛｰﾙ WHERE ID=0 ) D_ｺﾝﾄﾛｰﾙ ,D_請求個別"
		xSql=xSql & " INNER JOIN"
		xSql=xSql & "       D_請求"
		xSql=xSql & "    ON D_請求個別.企業区分 = D_請求.企業区分"
		xSql=xSql & "   AND D_請求個別.企業CD = D_請求.企業CD"
		xSql=xSql & "  LEFT JOIN"
		xSql=xSql & "       (SELECT *"
		xSql=xSql & "          FROM D_請求書履歴 "
		xSql=xSql & "         WHERE D_請求書履歴.企業区分 = " & apintSelDispKbn
		xSql=xSql & "           AND 締ID = " & aplngSimeID
		xSql=xSql & "           AND 店舗CD=" & SESSION("wk_BrcCD") 
		xSql=xSql & "       ) D_請求書履歴"
		xSql=xSql & "    ON D_請求個別.企業区分 = D_請求書履歴.企業区分"
		xSql=xSql & "   AND D_請求個別.企業CD = D_請求書履歴.企業CD"
		xSql=xSql & "   AND D_請求個別.店舗CD = D_請求書履歴.店舗CD"
		xSql=xSql & "  LEFT JOIN "
		xSql=xSql & "       (SELECT D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号,SUM(入金金額) AS 入金金額,SUM(値引金額) AS 値引金額,SUM(振込手数料金額) AS 振込手数料金額"
		xSql=xSql & "       FROM D_入金 "
		xSql=xSql & "       LEFT JOIN (SELECT 企業CD,企業区分,店舗CD,MAX(締日) 前回締日 FROM D_請求書履歴 "
		xSql=xSql & "                  WHERE D_請求書履歴.企業区分= " & apintSelDispKbn & " AND 締ID<" & aplngSimeID & " AND 店舗CD=" & SESSION("wk_BrcCD") 
		xSql=xSql & "                  GROUP BY 企業CD,企業区分,店舗CD) WK_前回締"
		xSql=xSql & "            ON D_入金.企業区分 =WK_前回締.企業区分"
		xSql=xSql & "           AND D_入金.企業CD = WK_前回締.企業CD"
		xSql=xSql & "           AND D_入金.店舗CD = WK_前回締.店舗CD"
		xSql=xSql & "       WHERE (D_入金.入金日付 <= WK_前回締.前回締日 OR D_入金.対象締年月 IS NULL) AND D_入金.店舗CD=" & SESSION("wk_BrcCD") 
		xSql=xSql & "       GROUP BY D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号) AS D_入金前回"
		xSql=xSql & "   ON  D_請求個別.企業CD = D_入金前回.企業CD"
		xSql=xSql & "  AND D_請求個別.企業区分 = D_入金前回.企業区分"
		xSql=xSql & "  AND D_請求個別.店舗CD = D_入金前回.店舗CD"
		xSql=xSql & " LEFT JOIN "
		xSql=xSql & "      (SELECT D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号,SUM(入金金額) AS 入金金額,SUM(値引金額) AS 値引金額,SUM(振込手数料金額) AS 振込手数料金額"
		xSql=xSql & "       FROM D_入金 "
		xSql=xSql & "       LEFT JOIN (SELECT 企業CD,企業区分,店舗CD,MAX(締日) 前回締日 FROM D_請求書履歴 "
		xSql=xSql & "                  WHERE D_請求書履歴.企業区分= " & apintSelDispKbn & " AND 締ID<" & aplngSimeID & " AND 店舗CD=" & SESSION("wk_BrcCD") 
		xSql=xSql & "                  GROUP BY 企業CD,企業区分,店舗CD) WK_前回締"
		xSql=xSql & "            ON D_入金.企業区分 =WK_前回締.企業区分"
		xSql=xSql & "           AND D_入金.企業CD = WK_前回締.企業CD"
		xSql=xSql & "           AND D_入金.店舗CD = WK_前回締.店舗CD"
		xSql=xSql & "       WHERE ((D_入金.入金日付 > WK_前回締.前回締日 AND D_入金.入金日付<= '" & apstrSeiYMD & "') OR D_入金.対象締年月 IS NULL) AND D_入金.店舗CD=" & SESSION("wk_BrcCD") 
		xSql=xSql & "       GROUP BY D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号) AS D_入金"
		xSql=xSql & "   ON  D_請求個別.企業CD = D_入金.企業CD"
		xSql=xSql & "  AND D_請求個別.企業区分 = D_入金.企業区分"
		xSql=xSql & "  AND D_請求個別.店舗CD = D_入金.店舗CD"
		xSql=xSql & " LEFT JOIN ( "
		xSql=xSql & "   SELECT D_請求書履歴.企業区分,D_請求書履歴.企業CD,D_請求書履歴.店舗CD,"
		xSql=xSql & "      (SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
		xSql=xSql & "           D_請求書履歴.計算列_標準税率対象合計 "
		xSql=xSql & "       ELSE "
		xSql=xSql & "           D_請求書履歴.当月請求金額 "
		xSql=xSql & "       End ) "
		xSql=xSql & "       + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
		xSql=xSql & "           D_請求書履歴.計算列_標準税率消費税 "
		xSql=xSql & "       ELSE "
		xSql=xSql & "           D_請求書履歴.当月消費税 "
		xSql=xSql & "       End ) "
		xSql=xSql & "       + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
		xSql=xSql & "       0 "
		xSql=xSql & "       ELSE "
		xSql=xSql & "           D_請求書履歴.前月課金差額 "
		xSql=xSql & "       End ) "
		xSql=xSql & "       + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
		xSql=xSql & "       0 "
		xSql=xSql & "       ELSE "
		xSql=xSql & "           D_請求書履歴.前月課金税差額 "
		xSql=xSql & "       End )) AS 前月残高 "
		xSql=xSql & "   FROM D_請求書履歴 "
		xSql=xSql & "   WHERE D_請求書履歴.締日<'" & apstrSeiYMD & "' AND 店舗CD=" & SESSION("wk_BrcCD") 
		xSql=xSql & "   GROUP BY D_請求書履歴.企業区分,D_請求書履歴.企業CD,D_請求書履歴.店舗CD"
		xSql=xSql & " ) AS WK_請求書履歴 "
		xSql=xSql & " ON  D_請求個別.企業区分 = WK_請求書履歴.企業区分"
		xSql=xSql & " AND D_請求個別.企業CD = WK_請求書履歴.企業CD"
		xSql=xSql & " AND D_請求個別.店舗CD = WK_請求書履歴.店舗CD"
		xSql=xSql & " WHERE D_請求書履歴.企業区分= " & apintSelDispKbn & " "
		xSql=xSql & "   AND D_ｺﾝﾄﾛｰﾙ.WEB発行不可年月 < SUBSTRING(CONVERT(VARCHAR,D_請求書履歴.締ID),2,4) + '/' + SUBSTRING(CONVERT(VARCHAR,D_請求書履歴.締ID),6,2) "
		xSql=xSql & "   AND D_請求書履歴.WEB発行済ﾌﾗｸﾞ=1 "
		xSql=xSql & "   AND D_請求書履歴.企業CD = " & SESSION("WK_ComCD") & " "
		xSql=xSql & "   AND D_請求書履歴.店舗CD=" & SESSION("wk_BrcCD") 
		if apstrInSeiNo_From <>"" then
			xSql=xSql & " AND   CONVERT(numeric,D_請求書履歴.請求書番号) = " & apstrInSeiNo_From & " "
		end if
		xSql=xSql & " GROUP BY "
		xSql=xSql & " D_請求書履歴.請求書番号,D_請求書履歴.締ID,D_請求書履歴.当月請求金額,D_請求書履歴.当月消費税,D_請求書履歴.締名称"
	    xSql=xSql & ",WK_請求書履歴.前月残高,D_入金前回.入金金額,D_入金前回.値引金額,D_入金前回.振込手数料金額"
		xSql=xSql & ",D_請求書履歴.前月課金差額,D_請求書履歴.前月課金税差額,D_入金.入金金額"
		xSql=xSql & ",D_入金.値引金額,D_入金.振込手数料金額,D_請求書履歴.WEB発行済ﾌﾗｸﾞ"
		xSql=xSql & ",D_請求書履歴.締日,D_請求書履歴.計算列_標準税率対象合計, D_請求書履歴.計算列_標準税率消費税, D_請求書履歴.計算列_ゼロ円請求書ﾌﾗｸﾞ"
	else
	'企業(本部) or 仕入先(営業所なし) or ﾒｰｶｰ ⇒ 請求マスタから
		xSql=xSql & "SELECT '" & Session.SessionID & "' "
		xSql=xSql & "     , '" & apWkTime & "'"
		xSql=xSql & "     , D_請求書履歴.請求書番号"
		xSql=xSql & "     , D_請求書履歴.締ID"
		xSql=xSql & "     ," & SESSION("wk_ComCD") 
		xSql=xSql & "     , LEFT(D_請求書履歴.締名称,10)"
		xSql=xSql & "     ," & SESSION("wk_BrcCD") 
		xSql=xSql & "     , ''"
		xSql=xSql & ",CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
		xSql=xSql & "     D_請求書履歴.計算列_標準税率対象合計+D_請求書履歴.計算列_標準税率消費税 "
		xSql=xSql & " ELSE "
		xSql=xSql & "     D_請求書履歴.当月請求金額+D_請求書履歴.当月消費税 "
		xSql=xSql & " End AS 請求金額 "
		xSql=xSql & "     , 0 "
		xSql=xSql & ",CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
		xSql=xSql & "     IsNull(WK_請求書履歴.前月残高,0)-IsNull(D_入金前回.入金金額,0)-IsNull(D_入金前回.値引金額,0)-IsNull(D_入金前回.振込手数料金額,0)"
        xSql=xSql & "- (IsNull(D_入金.入金金額,0) +"
        xSql=xSql & " IsNull(D_入金.値引金額,0) +"
        xSql=xSql & " IsNull(D_入金.振込手数料金額,0))"
        xSql=xSql & " + D_請求書履歴.計算列_標準税率対象合計 "
        xSql=xSql & " + D_請求書履歴.計算列_標準税率消費税"
	    xSql=xSql & " ELSE "
	    xSql=xSql & "IsNull(WK_請求書履歴.前月残高,0)-IsNull(D_入金前回.入金金額,0)-IsNull(D_入金前回.値引金額,0)-IsNull(D_入金前回.振込手数料金額,0)"
	    xSql=xSql & "+ D_請求書履歴.前月課金差額 + D_請求書履歴.前月課金税差額 "
	    xSql=xSql & "- (IsNull(D_入金.入金金額,0) +"
	    xSql=xSql & "IsNull(D_入金.値引金額,0) +"
	    xSql=xSql & "IsNull(D_入金.振込手数料金額,0))"
	    xSql=xSql & " + D_請求書履歴.当月請求金額+D_請求書履歴.当月消費税"
	    xSql=xSql & " End AS 残高 "
		xSql=xSql & "     , D_請求書履歴.WEB発行済ﾌﾗｸﾞ"
		xSql=xSql & "     , D_請求書履歴.計算列_ゼロ円請求書ﾌﾗｸﾞ"
		xSql=xSql & " FROM (SELECT WEB発行不可年月 FROM D_請求ｺﾝﾄﾛｰﾙ WHERE ID=0 ) D_ｺﾝﾄﾛｰﾙ ,D_請求"
		xSql=xSql & " LEFT JOIN (SELECT * FROM D_請求書履歴 "
		xSql=xSql & "            WHERE D_請求書履歴.企業区分= " & apintSelDispKbn & " AND 締ID=" & aplngSimeID & " AND 店舗CD=0"
		xSql=xSql & " ) D_請求書履歴"
		xSql=xSql & "   ON D_請求.企業区分 = D_請求書履歴.企業区分"
		xSql=xSql & "  AND D_請求.企業CD = D_請求書履歴.企業CD"
		xSql=xSql & " LEFT JOIN "
		xSql=xSql & "      (SELECT D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号,SUM(入金金額) AS 入金金額,SUM(値引金額) AS 値引金額,SUM(振込手数料金額) AS 振込手数料金額"
		xSql=xSql & "       FROM D_入金 "
		xSql=xSql & "       LEFT JOIN (SELECT 企業CD,企業区分,店舗CD,MAX(締日) 前回締日 FROM D_請求書履歴 "
		xSql=xSql & "                  WHERE D_請求書履歴.企業区分= " & apintSelDispKbn & " AND 締ID<" & aplngSimeID & " AND 店舗CD=0"
		xSql=xSql & "                  GROUP BY 企業CD,企業区分,店舗CD) WK_前回締"
		xSql=xSql & "            ON D_入金.企業区分 =WK_前回締.企業区分"
		xSql=xSql & "           AND D_入金.企業CD = WK_前回締.企業CD"
		xSql=xSql & "           AND D_入金.店舗CD = WK_前回締.店舗CD"
		xSql=xSql & "       WHERE (D_入金.入金日付 <= WK_前回締.前回締日 OR D_入金.対象締年月 IS NULL) AND D_入金.店舗CD=0"
		xSql=xSql & "       GROUP BY D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号) AS D_入金前回"
		xSql=xSql & "   ON  D_請求.企業CD = D_入金前回.企業CD"
		xSql=xSql & "  AND D_請求.企業区分 = D_入金前回.企業区分"
		xSql=xSql & " LEFT JOIN "
		xSql=xSql & "      (SELECT D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号,SUM(入金金額) AS 入金金額,SUM(値引金額) AS 値引金額,SUM(振込手数料金額) AS 振込手数料金額"
		xSql=xSql & "       FROM D_入金 "
		xSql=xSql & "       LEFT JOIN (SELECT 企業CD,企業区分,店舗CD,MAX(締日) 前回締日 FROM D_請求書履歴 "
		xSql=xSql & "                  WHERE D_請求書履歴.企業区分= " & apintSelDispKbn & " AND 締ID<" & aplngSimeID & " AND 店舗CD=0"
		xSql=xSql & "                  GROUP BY 企業CD,企業区分,店舗CD) WK_前回締"
		xSql=xSql & "            ON D_入金.企業区分 =WK_前回締.企業区分"
		xSql=xSql & "           AND D_入金.企業CD = WK_前回締.企業CD"
		xSql=xSql & "           AND D_入金.店舗CD = WK_前回締.店舗CD"
		xSql=xSql & "       WHERE ((D_入金.入金日付 > WK_前回締.前回締日 AND D_入金.入金日付<= '" & apstrSeiYMD & "') OR D_入金.対象締年月 IS NULL) AND D_入金.店舗CD=0"
		xSql=xSql & "       GROUP BY D_入金.企業CD,D_入金.店舗CD,D_入金.企業区分,請求書番号) AS D_入金"
		xSql=xSql & "   ON  D_請求.企業CD = D_入金.企業CD"
		xSql=xSql & "  AND D_請求.企業区分 = D_入金.企業区分"
		xSql=xSql & " LEFT JOIN ( "
		xSql=xSql & "   SELECT D_請求書履歴.企業区分,D_請求書履歴.企業CD,D_請求書履歴.店舗CD,"
		xSql=xSql & "      (SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
		xSql=xSql & "           D_請求書履歴.計算列_標準税率対象合計 "
		xSql=xSql & "       ELSE "
		xSql=xSql & "           D_請求書履歴.当月請求金額 "
		xSql=xSql & "       End ) "
		xSql=xSql & "       + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
		xSql=xSql & "           D_請求書履歴.計算列_標準税率消費税 "
		xSql=xSql & "       ELSE "
		xSql=xSql & "           D_請求書履歴.当月消費税 "
		xSql=xSql & "       End ) "
		xSql=xSql & "       + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
		xSql=xSql & "       0 "
		xSql=xSql & "       ELSE "
		xSql=xSql & "           D_請求書履歴.前月課金差額 "
		xSql=xSql & "       End ) "
		xSql=xSql & "       + SUM( CASE WHEN D_請求書履歴.締日 >= '" & apstrInvoiceStartDate & "' Then "
		xSql=xSql & "       0 "
		xSql=xSql & "       ELSE "
		xSql=xSql & "           D_請求書履歴.前月課金税差額 "
		xSql=xSql & "       End )) AS 前月残高 "
		xSql=xSql & "   FROM D_請求書履歴 "
		xSql=xSql & "   WHERE D_請求書履歴.締日<'" & apstrSeiYMD & "' AND 店舗CD=0"
		xSql=xSql & "   GROUP BY D_請求書履歴.企業区分,D_請求書履歴.企業CD,D_請求書履歴.店舗CD"
		xSql=xSql & " ) AS WK_請求書履歴 "
		xSql=xSql & " ON  D_請求.企業区分 = WK_請求書履歴.企業区分"
		xSql=xSql & " AND D_請求.企業CD = WK_請求書履歴.企業CD"
		xSql=xSql & " WHERE D_請求書履歴.企業区分= " & apintSelDispKbn & " "
		xSql=xSql & "   AND D_ｺﾝﾄﾛｰﾙ.WEB発行不可年月 < SUBSTRING(CONVERT(VARCHAR,D_請求書履歴.締ID),2,4) + '/' + SUBSTRING(CONVERT(VARCHAR,D_請求書履歴.締ID),6,2) "
		xSql=xSql & "   AND D_請求書履歴.WEB発行済ﾌﾗｸﾞ=1 "
		xSql=xSql & "   AND D_請求書履歴.企業CD = " & SESSION("WK_ComCD") & " "
		xSql=xSql & "   AND D_請求書履歴.店舗CD=0 "
		if apstrInSeiNo_From <>"" then
			xSql=xSql & " AND   CONVERT(numeric,D_請求書履歴.請求書番号) = " & apstrInSeiNo_From & " "
		end if
		xSql=xSql & " GROUP BY "
		xSql=xSql & " D_請求書履歴.請求書番号,D_請求書履歴.締ID,D_請求書履歴.当月請求金額,D_請求書履歴.当月消費税,D_請求書履歴.締名称"
	    xSql=xSql & ",WK_請求書履歴.前月残高,D_入金前回.入金金額,D_入金前回.値引金額,D_入金前回.振込手数料金額"
		xSql=xSql & ",D_請求書履歴.前月課金差額,D_請求書履歴.前月課金税差額,D_入金.入金金額"
		xSql=xSql & ",D_入金.値引金額,D_入金.振込手数料金額,D_請求書履歴.WEB発行済ﾌﾗｸﾞ"
		xSql=xSql & ",D_請求書履歴.締日,D_請求書履歴.計算列_標準税率対象合計, D_請求書履歴.計算列_標準税率消費税, D_請求書履歴.計算列_ゼロ円請求書ﾌﾗｸﾞ"
	end if
	
	xSql=xSql & " ORDER BY RIGHT('00000000000' + D_請求書履歴.請求書番号,11) DESC"
	
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afSetData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		'Call asDisplayMsg(99)
		apintErrCd = 99
		Exit Function
	End If
		'請求対象月末日の次月をセット
		apstrSeiYMD = cstr(DATEADD("d",-1,cstr(DATEADD("m",2,LEFT(apstrSeiYMD,7) & "/01"))))
		'締IDの次月をセット
		aplngSimeID = apintSelDispKbn & LEFT(apstrSeiYMD,4) & MID(apstrSeiYMD,6,2) & RIGHT(apstrSeiYMD,2)
	next
	
	'正常終了
	afSetData = True

End Function
%>

<%
Function afGetData()
'************************************************************************
'*  関数名　　: Function afGetData()
'*  版数　　　: 001
'*  機能概要　: ワークよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/10/26 Rev 10.10.26 新規作成(gdr060流用) by M.Iiduka
'*            : Rev.17.5.26 No.17_024  請求業務改善（WEB割の自動処理）(s-664) by 西野
'************************************************************************
	Dim xSql
	
	afGetData = False
	
	xSql=""
	xSql=xSql & "SELECT WD_請求書再発行.選択ﾌﾗｸﾞ,WD_請求書再発行.請求書番号"
	xSql=xSql & ",WD_請求書再発行.企業名称,WD_請求書再発行.残高,D_WEB請求発行.更新日付"
	xSql=xSql & "  FROM WD_請求書再発行 "
	xSql=xSql & "  LEFT JOIN (SELECT * FROM D_WEB請求発行 WHERE 企業区分=" & apintSelDispKbn &") D_WEB請求発行 "
	xSql=xSql & "   ON WD_請求書再発行.請求書番号=D_WEB請求発行.請求書番号 "
	xSql=xSql & "  AND WD_請求書再発行.企業CD=D_WEB請求発行.企業CD "
	xSql=xSql & " WHERE SESSIONID = '" & Session.SessionID & "'" 
	xSql=xSql & "   AND 作成日時  = '" & apWkTime & "'" 
	'SQL実行
	agintResultFlg = cfMkSearchTbl(xSql, Request("hidPageHoukou"), CInt(apintSelDispNum), apRcdNum, agintRcdCnt, agvalTblData, False)

'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
'☆☆☆　Satus表示　☆☆☆☆

	Select Case agintResultFlg
		Case SQL_DATA_NONE, SQL_DATA_DEL
			apintErrCd = 1
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
	End Select
	
	afGetData = True

End Function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名      : Sub asEditHTML() 
'*  機能概要    : 明細表示HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2010/10/26 Rev 10.10.26 新規作成(gdr060流用) by M.Iiduka
'*              : Rev.17.5.26 No.17_024  請求業務改善（WEB割の自動処理）(s-664) by 西野
'*              : Rev 22.1.6   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 24.2.6  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
	Dim xButtonNext
	Dim xButtonBack
	Dim xIdx
	Dim xWidth
	Dim xSeikyusyo

	'改ページボタン表示判別
	select case agintResultFlg
		case BUTTON_NONE	'ボタン無し
			xButtonBack = "&nbsp;"
			xButtonNext = "&nbsp;"
		case BUTTON_NEXT	'次へボタン
			xButtonBack = "&nbsp;"
			xButtonNext = "<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmIchiran.hidPageHoukou.value=1;frmIchiran.submit();'>"
		case BUTTON_BACK	'前へボタン
			xButtonBack = "<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmIchiran.hidPageHoukou.value=2;frmIchiran.submit();'>"
			xButtonNext = "&nbsp;"
		case BUTTON_BOTH	'両ボタン
			xButtonBack = "<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmIchiran.hidPageHoukou.value=2;frmIchiran.submit();'>"
			xButtonNext = "<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmIchiran.hidPageHoukou.value=1;frmIchiran.submit();'>"
	end select
	
	'HTML作成
%>
<%If Request("hidPhase") = "2" Then%>
<body onload="asOpenRpt();" onUnload="asWindowChk();">
<%Else%>
<body onload="parent.fraCommand.imgKensaku4();" onUnload="asWindowChk();">
<%End If%>
<script language="JavaScript">
<!--

function afPreview()
{
	frmIchiran.hidPhase.value=2;
	MovePage(frmIchiran.selPage.value);
}
	
function afSetCnt()
{
	var apintCnt
	apintCnt = 0

	if (frmMeisai.chkSentaku.length == null) {
		if (frmMeisai.chkSentaku.checked == true) {
			apintCnt=1;
		}
	}else{
		for (var i = 0;i<=<%=ubound(agvalTblData,2)%>;i++){
			if (frmMeisai.chkSentaku[i].checked == true){
				apintCnt = apintCnt + 1
			}
		}		
	}
		
	if (apintCnt==0){
		alert("出力明細を選択してください")
		return false;
	}else{
		frmMeisai.hidMeisaiCnt.value = apintCnt
		if(apintCnt>300){
			alert("明細は300件以内で選択してください");
			return false;}

		parent.fraCommand.document.imgHakko.disabled=true;
		parent.fraCommand.document.imgHakko.src="images/hakko_disable.gif";
		parent.fraCommand.document.imgSaihakko.disabled=true;
		parent.fraCommand.document.imgSaihakko.src="images/saihakko_disable.gif";
		frmMeisai.btnUp(2).disabled=true;
		return true;
	}
}

//出力用aspをオープンする
function asOpenRpt()
{	
	var url;

	url = '../gdr060/crw.asp?hidPage='+ csGetCookie('hidPage') + 
		'&hidDate=' + csGetCookie('hidDate') + 
		'&hidTime=' + csGetCookie('hidTime') + 
		'&hidSessionId=<%=Request("hidSessionId")%>' + 
		'&hidWkTime=<%=Request("hidWkTime")%>' + 
		'&hidHakkoKbn=1' + 
		'&hidUserId=<%=Request("hidUserId")%>' + 
		'&hidKigyoKbn=<%=apintSelDispKbn%>' + 
		'&hidSeiYMF=<%=apstrSelYM_From%>' + 
		'&hidSeiYMT=<%=apstrSelYM_To%>' + 
		'&hidKigyoCdF=<%=apstrInKigyoCd_From%>' + 
		'&hidKigyoCdT=<%=apstrInKigyoCd_To%>' + 
		'&hidSeiNoF=<%=apstrInSeiNo_From%>' + 
		'&hidSeiNoT=<%=apstrInSeiNo_To%>' + 
		'&hidKigyoNM=<%=apstrInKigyoNM%>' + 
		'&hidZero=<%=apintZeroFlg%>' + 
		'&hidWebHakkouFukumu=<%=apintWebFukumuFlg%>' + 
		'&hidWebHakkouNomi=<%=apintWebNomiFlg%>' + 
		'&hidYusenzyuni=<%=apintYusenzyuni%>' +
		'&hidWebFlg=1'+
		'&hidZeroSeikyuSyoStopMonth=<%=apZeroSeikyuSyoStopMonth%>';
	//RptWinは第3ｳｲﾝﾄﾞｳの名前
	Win = window.open(url,"RptFrame","toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
//		window.location.target = 'RptFrame';
}

//指定ページへ移動
function MovePage(xNum)
{
	frmIchiran.action="meisai.asp";
	frmIchiran.hidPageHoukou.value=1;
	frmIchiran.hidRecNum.value=<% = apintSelDispNum%> * (xNum - 2);
	frmIchiran.submit();
}

//全選択解除
function Sentakukaisyo()
{
	if (<% = ubound(agvalTblData,2) + 1%>==1){
		document.frmIchiran.elements["chkSentaku"].checked = false;
	}else{
		for (i=0; i<<% = ubound(agvalTblData,2) + 1%>; i++){
		document.frmIchiran.elements["chkSentaku"][i].checked = false;}
	}
}
//全選択
function Sentaku()
{
	if (<% = ubound(agvalTblData,2) + 1%>==1){
		document.frmIchiran.elements["chkSentaku"].checked = true;
	}else{
		for (i=0; i<<% = ubound(agvalTblData,2) + 1%>; i++){
		document.frmIchiran.elements["chkSentaku"][i].checked = true;}
	}
}
//-->
</script>
<center>
<table WIDTH="100%" ALIGN="center" height="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr height="23px">
	<td style="vertical-align: top">
		<!--データ更新フォーム-->
		<form action="meisai.asp" method="post" name="frmIchiran" target="fraMeisai" onsubmit="return false">
			<div id="Layer_Top" style="position:relative; width:100%; height:100%; z-index:2;top: 0px;left:0px;">
				<table WIDTH="100%" ALIGN="left" BORDER="0" CELLSPACING="1" CELLPADDING="0">
				<tr height="28px" valign="bottom">
					<!-- ボタン表示(ボタン全使用可) -->
					<td width="35%" align="left">
						
							<input type="button" value="ﾌﾟﾚﾋﾞｭｰ"    name="btnUp" style="WIDTH:55px" onclick="hidPhase.value=2;MovePage(frmIchiran.selPage.value);">
							&nbsp;
							<input type="button" value="全選択"     name="button2"  style="WIDTH:50px" onclick="Sentaku();">
							&nbsp;
							<INPUT type="button" value="全選択解除" name="button1"  style="WIDTH:70px" onclick="Sentakukaisyo();">
							<input type="hidden" name="hidPageHoukou" value="0">
							<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>">
							<input type="hidden" name="hidPhase" value="1">
							<input type="hidden" name="hidRecNum" value="<%=apRcdNum%>">
							<input type="hidden" name="hidWkTime" value="<%=apWkTime%>">
					</td>
					<td width="15%" align="right">
						<%=xButtonBack%>
					</td>
					<td nowrap align="center" width="35%">
						<table align="center" border="1" cellPadding="0" cellSpacing="0" width="100%">
						<tr>
							<td NOWRAP bgcolor="<% = GD_TABLE_TITLE %>" height="21px" align="center">
								<font color="white">件数：</font>
								<font color="white"><strong><% = agintRcdCnt %></strong></font>
								<font color="white">件（</font>
								<select name="selPage" style="WIDTH: 45px" onchange="MovePage(frmIchiran.selPage.value);">
									<%For xIdx = 1 To (CLng(agintRcdCnt)+CLng(apintSelDispNum)-1)\CLng(apintSelDispNum)%>
									<%If xIdx = CLng(apRcdNum)/CLng(apintSelDispNum)+1 Then%>
									<option value="<%=xIdx%>" selected><%=xIdx%></option>
									<%Else%>
									<option value="<%=xIdx%>"><%=xIdx%></option>
									<%End If%>
									<%Next%>
								</select>
								<font color="white"> / <% = (CLng(agintRcdCnt)+CLng(apintSelDispNum)-1)\CLng(apintSelDispNum) %>ページ）
								</font>
							</td>
						</tr>
						</table>
					</td>
					<td align="left" width="15%">
						<%=xButtonNext%>
					</td>
				</tr>
				<tr height="20px" valign="bottom">
					<td nowrap align="left" width="100%" colspan="4">
						<!--見出し・明細部-->
						<table WIDTH="100%" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
						<tr bgcolor="<% = GD_TABLE_TITLE %>">
							<td width="5%" height="14px" align="center">
								<font color="white">出力</font>
							</td>
							<td width="15%" height="14px" align="center">
								<font color="white">請求書番号</font>
							</td>
							<td width="30%" height="14px" align="center">
								<font color="white">請求年月</font>
							</td>
							<td width="20%" height="14px" align="center">
								<font color="white">合計請求金額</font>
							</td>
							<td width="30%" height="14px" align="center">
								<font color="white">発行日時</font>
							</td>						
						</tr>
						<%For xIdx = 0 To UBound(agvalTblData,2)%>
						<tr height="10px" bgcolor="<% = GD_TABLE_FIELD %>">
							<!--出力-->
							<td width="5%" align="center">
								<%If CInt(agvalTblData(0,xIdx)) = 0 then %>
								<input name="chkSentaku" type="checkbox" value="'<% = agvalTblData(1,xIdx) %>'">
								<%Else%>
								<input name="chkSentaku" type="checkbox" value="'<% = agvalTblData(1,xIdx) %>'" checked>
								<%End If %>
								<input type="hidden" name="hidSentakuAll" value="'<% = agvalTblData(1,xIdx) %>'"></td>
							<!--請求書番号-->
							<td width="20%" align="right" ><%= agvalTblData(1,xIdx) %></td>
							<!--請求年月-->
							<td width="30%"><%= cfSetSpace(agvalTblData(2,xIdx)) %></td>
							<!--請求金額-->
							<td width="20%" align="right"><%= formatnumber(CLng(agvalTblData(3,xIdx)),0,-1,0,-1) %></td>
							<!--発行日時-->
							<td width="30%" align="center"><%= cfSetSpace(agvalTblData(4,xIdx)) %></td>
						</tr>
						<%Next%>
						</table>
					</td>
				</tr>
				</table>
			</div>
			<input type="hidden" name="hidSessionId" value="<%= Request("hidSessionId")%>">
			<input type="hidden" name="hidUserId"    value="<%= Request("hidUserId")%>">
			<input type="hidden" name="hidHakkoKbn"  value="1">
			<input type="hidden" name="rdoKbn"       value="<%= apintSelDispKbn%>">
			<input type="hidden" name="hidSeiYMF"    value="<%= apstrSelYM_From%>">
			<input type="hidden" name="hidSeiYMT"    value="<%= apstrSelYM_To%>">
			<input type="hidden" name="txtFrom"      value="<%= apstrInKigyoCd_From%>">
			<input type="hidden" name="txtTo"        value="<%= apstrInKigyoCd_To%>">
			<input type="hidden" name="txtSeiNoFrom" value="<%= apstrInSeiNo_From%>">
			<input type="hidden" name="txtSeiNoTo"   value="<%= apstrInSeiNo_To%>">
			<input type="hidden" name="txtKana"      value="<%= apstrInKigyoNM%>">
			
			<input type="hidden" name="chkZero"      value="<%= apintZeroFlg%>">
			<input type="hidden" name="chkWebHakkouFukumu" value="<%= apintWebFukumuFlg%>">
			<input type="hidden" name="chkWebHakkouNomi"   value="<%= apintWebNomiFlg%>">
			<input type="hidden" name="rdoYusenzyuni"      value="<%= apintYusenzyuni%>">
			<input type="hidden" name="hidZeroSeikyuSyoStopMonth" value="<%=Request("hidZeroSeikyuSyoStopMonth")%>">

			<input type="hidden" name="hidMeisaiCnt">
		</form>
	</td>
</tr>
</table>
</center>
</body>
</html>
<%

	Call csChkChgVal("frmMeisai.chkSentaku")

End Sub
%>

<%
Function afGetInvoiceStartDate()
'************************************************************************
'*  関数名    : Function afGetInvoiceStartDate() 
'*  機能概要  : [M_ｺﾝﾄﾛｰﾙ].[適格請求書開始日]を取得
'*  引数      : 無し
'*  戻り値    : True:成功 False:失敗
'*  備考      : 無し
'*  更新履歴  : Rev 23.07.26 V2A9-467 アスピットからの請求書におけるレイアウト変更(s-1211) by 山下
'************************************************************************
    Dim xSql
    
    afGetInvoiceStartDate = False
    
    xSql = "SELECT CONVERT(Varchar, DATEADD(Month, -1, 適格請求書開始日), 111) FROM [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK) WHERE [ID] = 1"
    Call csWriteDebugLog("afGetInvoiceStartDate(meisai.asp)", "【SQL】" & xSql)
    
    'SQL実行
    Select Case cfGetSearchData(xSql, apstrInvoiceStartDate, False)
    Case SQL_SUCCESS
        'OK
        apstrInvoiceStartDate = CStr(apstrInvoiceStartDate)
    Case Else
        'SQL_DATA_NONE,SQL_NG
        apintErrCd = 99
        Call csOutputLogTxt(err.number, "afGetInvoiceStartDate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gdr060")
        Exit Function
    End Select
    
    afGetInvoiceStartDate = True
    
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
'*  更新履歴　: 2010/10/26 Rev 10.10.26 新規作成(gdr060流用) by M.Iiduka
'************************************************************************
	Dim xMsg
	
	Select Case apintErrCd
		Case 1
			xMsg = "検索データがありません"
		Case 99
			xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select
%>
<body onload="parent.fraCommand.imgKensaku4();">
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

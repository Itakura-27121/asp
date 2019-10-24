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
'*  ファイル名　　: list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　: SVR機能
'*  更新履歴　　　: 2010/02/25 Ver 001 版数を001とする by 鈴木
'*                : Rev 14.3.19 出力単位追加対応 by 酒匂 
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</head>
<%
	
    '■ 変数宣言
	Dim apLogonKigyoCd		'ﾛｸﾞｵﾝ企業CD
	Dim apLogonUserId		'ﾛｸﾞｵﾝﾕｰｻﾞID
	Dim apLogonKigyouKbn	'ﾛｸﾞｵﾝ企業区分
	Dim apintError			'ｴﾗｰ処理ｺｰﾄﾞ
	Dim apintBunruiTanaKbn  '分類別棚卸区分
	Dim apstrKitenbi		'基点日
	'店舗選択用配列/件数
    Dim aparrTenpoDataTbl()
    Dim apintTenpoDataCnt
	Dim apstrTenpoData		'全企業・店舗ｺｰﾄﾞ格納文字列
	'部門選択用配列/件数
    Dim aparrBumonDataTbl()
    Dim apintBumonDataCnt
	'発注分類選択用配列/件数
    Dim aparrHattyuuBunruiDataTbl()
    Dim apintHattyuuBunruiDataCnt
	'大分類選択用配列/件数
    Dim aparrDaiBunruiDataTbl()
    Dim apintDaiBunruiDataCnt
    '中分類選択用配列/件数
    Dim aparrTyuuBunruiDataTbl()
    Dim apintTyuuBunruiDataCnt
	
	'■ 関数呼び出し
    '店舗検索ｳｨﾝﾄﾞｳ
    Call csOpenTenpoSubWin
    '親子セレクトボックス
    Call csChgSecondListValue
	Call csChgThirdListValue
    'クッキー処理
	Call csSetCookie
	Call csGetCookie
	
	
    '主処理
	Call asMain()
%>
    
<%
Sub asMain
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴  : 2010/02/25 Ver 001 版数を001とする by 鈴木
'************************************************************************

	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	'セッション値の取得
	apLogonKigyoCd   = Session("wk_ComCD")
	apLogonUserId    = Session("LogonID")
	apLogonKigyouKbn = Session("wk_ComType")

    'DB接続
	If Not cfConnectDatabase() Then
		Call csOutputLogTxt(err.number, "asMain(list.asp):DB接続エラー(" & err.Description & ")", "Error", "ggr213")
		apintError = 99
		Call asErrorHTML()
		Exit Sub
	End If
	
	'店舗マスタの情報取得
	If Not afGetTenpo() Then
		Call cfCloseDatabase
		Call asErrorHTML()
		Exit Sub
	End If
	
	'部門マスタの情報取得
	If Not afGetBumon() Then
		Call cfCloseDatabase
		Call asErrorHTML()
		Exit Sub
	End If
	
	'発注分類マスタの情報取得
	If Not afGetHattyuuBunrui() Then
		Call cfCloseDatabase
		Call asErrorHTML()
		Exit Sub
	End If

	'大分類マスタの情報取得
	If Not afGetDaiBunrui() Then
		Call cfCloseDatabase
		Call asErrorHTML()
		Exit Sub
	End If

	'中分類マスタの情報取得
	If Not afGetTyuuBunrui() Then
		Call cfCloseDatabase
		Call asErrorHTML()
		Exit Sub
	End If
	
	'在庫コントロールの存在チェック
	If Not afChkZaikoControl() Then
		Call asErrorHTML()
		Exit Sub
	End If

    'HTML作成
	Call asMakeHTML
	
	'DB切断
	Call cfCloseDatabase
	
End Sub
%>


<%
Function afGetTenpo()
'************************************************************************
'*  関数名　　: Function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴  : 2010/02/25 Ver 001 版数を001とする by 鈴木
'************************************************************************
    Dim xIdx
	
	afGetTenpo = False
	
	'基点日の取得
	Select Case cfGetKijunbi(apLogonKigyoCd, apstrKitenbi, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpo(list.asp):基点日取得エラー(" & err.Description & ")", "Error", "ggr213")
			apintError = 99
			Exit Function
		Case SQL_DATA_NONE
			apintError = 10
			Exit Function
	End Select
	
	'店舗配列取得
	Select Case cfGetTenpoSVR(apLogonKigyoCd, apLogonUserId, apstrKitenbi, 0, apintTenpoDataCnt, aparrTenpoDataTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpo(list.asp):店舗配列取得エラー(" & err.Description & ")", "Error","ggr213")
			apintError = 99
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintError = 0
			Exit Function
	End Select
	
	'全取得企業CD+店舗CDのCSVを生成
	apstrTenpoData = ""
	For xIdx = 0 To apintTenpoDataCnt - 1
		If apstrTenpoData <> "" Then
			apstrTenpoData = apstrTenpoData & ","
		End If
		apstrTenpoData = apstrTenpoData & "'" & Trim(CStr(aparrTenpoDataTbl(0,xIdx))) & "'"
	Next

	afGetTenpo = True
End Function
%>

<%
Function afGetBumon()
'************************************************************************
'*  関数名　　: Function afGetBumon() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の部門データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴  : 2010/02/25 Ver 001 版数を001とする by 鈴木
'************************************************************************
    Dim xSql

	afGetBumon = False
	
	xSql = ""
	xSql = xSql & "SELECT M_部門.企業CD"
	xSql = xSql & "     , RIGHT('0000000' + CONVERT(Varchar, M_部門.企業CD), 8)"
	xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_部門.店舗CD), 4) AS 企業店舗CD"
	xSql = xSql & "     , 部門CD"
	xSql = xSql & "     , 部門名称"
	xSql = xSql & "     , CASE WHEN M_部門.企業CD = " & apLogonKigyoCd
	xSql = xSql & "            THEN 0"
	xSql = xSql & "            ELSE M_部門.企業CD"
	xSql = xSql & "        END AS 表示順"
	xSql = xSql & "  FROM M_部門"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_部門.企業CD = M_店舗.企業CD"
	xSql = xSql & "   AND M_部門.店舗CD = M_店舗.店舗CD"
	xSql = xSql & " WHERE RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
	xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) IN (" & apstrTenpoData & ")"
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT M_店舗.企業CD"
	xSql = xSql & "     , RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
	xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) AS 企業店舗CD"
	xSql = xSql & "     , 0 AS 部門CD"
	xSql = xSql & "     , '未設定' AS 部門名称"
	xSql = xSql & "     , CASE WHEN M_店舗.企業CD = " & apLogonKigyoCd
	xSql = xSql & "            THEN 0"
	xSql = xSql & "            ELSE M_店舗.企業CD"
	xSql = xSql & "        END AS 表示順"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
	xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) IN (" & apstrTenpoData & ")"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       表示順"
	xSql = xSql & "     , 企業店舗CD"
	xSql = xSql & "     , 部門CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintBumonDataCnt, aparrBumonDataTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetBumon(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ggr213")
			apintError = 99
			Exit Function
		Case SQL_DATA_NONE
			apintError = 1
			Exit Function
	End Select
	
    '親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valBumon"								        '部門リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtBumon"									        '部門リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntBumon"								        '部門リスト組織上位毎カウント JAVA格納配列名
	Call csMoveArray(aparrTenpoDataTbl,cgintFirst)					        '配列セット(店舗)
	Call csMoveArray(aparrBumonDataTbl,cgintSecond)					        '配列セット(部門)
	Call csMakeSecondArray(SQL_SUCCESS,apintTenpoDataCnt,0,1,2,3)	        'Java配列セット
	
	afGetBumon = True
End Function
%>

<%
Function afGetHattyuuBunrui()
'************************************************************************
'*  関数名　　: Function afGetHattyuuBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の発注分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴  : 2010/02/25 Ver 001 版数を001とする by 鈴木
'************************************************************************
    Dim xSql
    Dim xIdx
    Dim apstrTempTbl()
    
	afGetHattyuuBunrui = False
	
	xSql = ""
	xSql = xSql & "SELECT M_発注分類.企業CD"
	xSql = xSql & "     , RIGHT('0000000' + CONVERT(Varchar, M_発注分類.企業CD), 8)"
	xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_発注分類.店舗CD), 4) AS 企業店舗CD"
	xSql = xSql & "     , 発注分類CD"
	xSql = xSql & "     , 発注分類名称"
	xSql = xSql & "     , CASE WHEN M_発注分類.企業CD = " & apLogonKigyoCd
	xSql = xSql & "            THEN 0"
	xSql = xSql & "            ELSE M_発注分類.企業CD"
	xSql = xSql & "        END AS 表示順"
	xSql = xSql & "     , 0 AS SORT"
	xSql = xSql & "  FROM M_発注分類"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗 "
	xSql = xSql & "    ON M_発注分類.企業CD = M_店舗.企業CD"
	xSql = xSql & "   AND M_発注分類.店舗CD = M_店舗.店舗CD"
	xSql = xSql & " WHERE RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
	xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) IN (" & apstrTenpoData & ")"
	xSql = xSql & " UNION ALL "
	xSql = xSql & "SELECT M_業態発注分類.企業CD"
	xSql = xSql & "     , RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
	xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) AS 企業店舗CD"
	xSql = xSql & "     , 発注分類CD"
	xSql = xSql & "     , 発注分類名称"
	xSql = xSql & "     , CASE WHEN M_業態発注分類.企業CD = " & apLogonKigyoCd
	xSql = xSql & "            THEN 0"
	xSql = xSql & "            ELSE M_業態発注分類.企業CD"
	xSql = xSql & "        END AS 表示順"
	xSql = xSql & "     , 1 AS SORT"
	xSql = xSql & "  FROM M_業態発注分類"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗 "
	xSql = xSql & "    ON M_業態発注分類.企業CD = M_店舗.企業CD"
	xSql = xSql & "   AND M_業態発注分類.業態CD = M_店舗.業態CD"
	xSql = xSql & " WHERE RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
	xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) IN (" & apstrTenpoData & ")"
	xSql = xSql & " UNION ALL "
	xSql = xSql & "SELECT M_店舗.企業CD"
	xSql = xSql & "     , RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)"
	xSql = xSql & "       + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) AS 企業店舗CD"
	xSql = xSql & "     , 0 AS 発注分類CD"
	xSql = xSql & "     , '未設定' AS 発注分類名称"
	xSql = xSql & "     , CASE WHEN M_店舗.企業CD = " & apLogonKigyoCd
	xSql = xSql & "            THEN 0"
	xSql = xSql & "            ELSE M_店舗.企業CD"
	xSql = xSql & "        END AS 表示順"
	xSql = xSql & "     , -1 AS SORT"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
	xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) IN (" & apstrTenpoData & ")"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       表示順"
	xSql = xSql & "     , 企業店舗CD"
	xSql = xSql & "     , SORT"
	xSql = xSql & "     , 発注分類CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintHattyuuBunruiDataCnt, apstrTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetHattyuuBunrui(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ggr213")
			apintError = 99
			Exit Function
		Case SQL_DATA_NONE
		    afGetHattyuuBunrui = True
		    Exit Function
	End Select
	
	'業態発注分類の発注分類CD、名称に接頭語を付加
	ReDim aparrHattyuuBunruiDataTbl(4,Ubound(apstrTempTbl,2))
	For xIdx = 0 To UBound(apstrTempTbl, 2)
		If CInt(apstrTempTbl(5,xIdx)) = 1 Then
			'業態発注分類
			aparrHattyuuBunruiDataTbl(0,xIdx) = apstrTempTbl(0,xIdx)
			aparrHattyuuBunruiDataTbl(1,xIdx) = apstrTempTbl(1,xIdx)
			aparrHattyuuBunruiDataTbl(2,xIdx) = "G" & apstrTempTbl(2,xIdx)
			aparrHattyuuBunruiDataTbl(3,xIdx) = "(業態)" & apstrTempTbl(3,xIdx)
			aparrHattyuuBunruiDataTbl(4,xIdx) = apstrTempTbl(4,xIdx)
		Else
			'発注分類
			aparrHattyuuBunruiDataTbl(0,xIdx) = apstrTempTbl(0,xIdx)
			aparrHattyuuBunruiDataTbl(1,xIdx) = apstrTempTbl(1,xIdx)
			aparrHattyuuBunruiDataTbl(2,xIdx) = apstrTempTbl(2,xIdx)
			aparrHattyuuBunruiDataTbl(3,xIdx) = apstrTempTbl(3,xIdx)
			aparrHattyuuBunruiDataTbl(4,xIdx) = apstrTempTbl(4,xIdx)
		End If
	Next
	
    '親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valHattyuuBunrui"								'発注分類リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtHattyuuBunrui"									'発注分類リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntHattyuuBunrui"								'発注分類リスト組織上位毎カウント JAVA格納配列名
	Call csMoveArray(aparrHattyuuBunruiDataTbl,cgintSecond)					'配列セット(発注分類)
	Call csMakeSecondArray(SQL_SUCCESS,apintTenpoDataCnt,0,1,2,3)	        'Java配列セット
	
	afGetHattyuuBunrui = True
End Function
%>

<%
Function afGetDaiBunrui()
'************************************************************************
'*  関数名　　: Function afGetDaiBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の大分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴  : 2010/02/25 Ver 001 版数を001とする by 鈴木
'************************************************************************
    Dim xResult
    Dim xSql
	
	afGetDaiBunrui = False
	
	'大分類マスタからデータ取得
	xSql = ""
	xSql = xSql & "SELECT M_大分類.企業CD"
	xSql = xSql & "     , RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
	xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) AS 企業店舗CD"
	xSql = xSql & "     , M_大分類.大分類CD"
	xSql = xSql & "     , M_大分類.大分類名称 "
	xSql = xSql & "     , CASE WHEN M_店舗.企業CD = " & apLogonKigyoCd
	xSql = xSql & "            THEN 0"
	xSql = xSql & "            ELSE M_店舗.企業CD"
	xSql = xSql & "        END AS 表示順"
	xSql = xSql & "  FROM M_大分類"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗 "
	xSql = xSql & "    ON M_大分類.企業CD = M_店舗.企業CD"
	xSql = xSql & " WHERE RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
	xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) IN (" & apstrTenpoData & ")"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       表示順"
	xSql = xSql & "     , 企業店舗CD"
	xSql = xSql & "     , 大分類CD"
	'SQL実行
	xResult = cfMkArraySearchData(xSql, apintDaiBunruiDataCnt, aparrDaiBunruiDataTbl, False)
	Select Case xResult
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetDaiBunrui(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ggr213")
			apintError = 99
			Exit Function
	End Select

    '親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valDBunrui"								    '大分類リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtDBunrui"									'大分類リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntDBunrui"								    '大分類リストカウント JAVA格納配列名
	Call csMoveArray(aparrDaiBunruiDataTbl,cgintSecond)					'配列セット(大分類)
	Call csMakeSecondArray(xResult,apintTenpoDataCnt,0,1,2,3)			'Java配列セット
	
	afGetDaiBunrui = True
End Function
%>

<%
Function afGetTyuuBunrui()
'************************************************************************
'*  関数名　　: Function afGetTyuuBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の中分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴  : 2010/02/25 Ver 001 版数を001とする by 鈴木
'************************************************************************
    Dim xSql
    Dim xResult

	afGetTyuuBunrui = False
	
	If apintDaiBunruiDataCnt = 0 Then
		afGetTyuuBunrui = True
		Exit Function
	End If
	
	'中分類マスタからデータ取得
	xSql = ""
	xSql = xSql & "SELECT M_中分類.企業CD"
	xSql = xSql & "     , RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
	xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) AS 企業店舗CD"
	xSql = xSql & "     , M_中分類.大分類CD"
	xSql = xSql & "     , M_中分類.中分類CD"
	xSql = xSql & "     , M_中分類.中分類名称 "
	xSql = xSql & "     , CASE WHEN M_店舗.企業CD = " & apLogonKigyoCd
	xSql = xSql & "            THEN 0"
	xSql = xSql & "            ELSE M_店舗.企業CD"
	xSql = xSql & "        END AS 表示順"
	xSql = xSql & "  FROM M_中分類"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗 "
	xSql = xSql & "    ON M_中分類.企業CD = M_店舗.企業CD"
	xSql = xSql & " WHERE RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
	xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) IN (" & apstrTenpoData & ")"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       表示順"
	xSql = xSql & "     , 企業店舗CD"
	xSql = xSql & "     , 大分類CD"
	xSql = xSql & "     , 中分類CD"
	'SQL実行
	xResult = cfMkArraySearchData(xSql,apintTyuuBunruiDataCnt,aparrTyuuBunruiDataTbl,false)
	Select Case xResult
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTyuuBunrui(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ggr213")
			apintError = 99
			Exit Function
	End Select
	
	'親子ドロップダウンリスト用配列作成
	cgstrThirdValueNm	= "valTyuuBunrui"								        '中分類リストボックスVALUE JAVA格納配列名
	cgstrThirdTextNm = "txtTyuuBunrui"									        '中分類リストボックスTEXT JAVA格納配列名
	cgstrThirdCountNm	= "cntTyuuBunrui"								        '中分類リスト組織上位毎カウント JAVA格納配列名
	Call csMoveArray(aparrTyuuBunruiDataTbl,cgintThird)							'配列セット(中分類)
	Call csMakeThirdArray(xResult,apintTenpoDataCnt,0,1,2,1,2,3,4)				'Java配列セット
    
	afGetTyuuBunrui = True
End Function
%>

<%
Function afChkZaikoControl()
'************************************************************************
'*  関数名　　: Function afChkZaikoControl() 
'*  版数　　　: 001
'*  機能概要　: 在庫締年月の取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴  : 2010/02/25 Ver 001 版数を001とする by 鈴木
'************************************************************************
    Dim xSql
    Dim xTemp

    afChkZaikoControl = False
    
    xSql = ""
	xSql = xSql & "SELECT 締年月"
	xSql = xSql & "  FROM M_在庫ｺﾝﾄﾛｰﾙ"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗 "
	xSql = xSql & "    ON M_在庫ｺﾝﾄﾛｰﾙ.企業CD = M_店舗.企業CD"
	xSql = xSql & " WHERE RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
	xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) IN (" & apstrTenpoData & ")"
    'SQL実行
    Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_DATA_NONE
			apintError = 2
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afChkZaikoControl(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ggr213")
			apintError = 99
			Exit Function
    End Select
    
    '分類別棚卸区分を取得
	xSql = xSql & "   AND 分類別棚卸区分 = 1"
    'SQL実行
    Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_NG
			apintError = 99
			Call csOutputLogTxt(err.number, "afChkZaikoControl(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ggr213")
			Exit Function
		Case SQL_SUCCESS
			apintBunruiTanaKbn = 1
		Case SQL_DATA_NONE
			apintBunruiTanaKbn = 0
    End Select
    
    afChkZaikoControl = True
End Function        
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2010/02/25 Ver 001 版数を001とする by 鈴木
'*            : Rev 14.3.19 出力単位追加対応 by 酒匂 
'************************************************************************
	Dim xIdx
	Dim xintY
	Dim xintM
	Dim xintD
	
	'初期表示年月日を取得
	xintY = CInt(DatePart("yyyy",Now))
    xintM = CInt(DatePart("m",Now))
    xintD = CInt(DatePart("d",Now))
    
%>
<body onload="csChgSecondListValue(frmSearch.selBumon        ,frmSearch.selTenpo.selectedIndex, null, true, true, valBumon, txtBumon, cntBumon);
			  csChgSecondListValue(frmSearch.selHattyuuBunrui,frmSearch.selTenpo.selectedIndex, null, true, true, valHattyuuBunrui, txtHattyuuBunrui, cntHattyuuBunrui);
			  csChgSecondListValue(frmSearch.selDaiBunrui    ,frmSearch.selTenpo.selectedIndex, null, true, true, valDBunrui, txtDBunrui, cntDBunrui);
			  csChgThirdListValue(frmSearch.selTyuuBunrui, frmSearch.selTenpo.selectedIndex, frmSearch.selDaiBunrui.selectedIndex, null, true, true, true, valTyuuBunrui, txtTyuuBunrui, cntTyuuBunrui, 1);
			  afChgKensakuJyouken();
			  frmSearch.radKensakuJyouken[0].focus();
			  afGetYoubi();
			  asjGetCookie();
			 "
	  onunload="afjWinClose()">
<form action="../ggr210/crw.asp" method="post" name="frmSearch" target="fraPreview" onsubmit="return false">	
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr>
		<td nowrap>
			<table width="680px" border="1" cellspacing="1" cellpadding="2" align="center" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
			<%'検索条件(hidKensakuJyouken) - 0:コード順、1:分類順%>
			<%'入力リセットボタン%>
			<tr>
			    <td nowrap bgcolor="<% = GG_TABLE_TITLE %>" width="80px">
			    	<font color="white">検索条件</font>
			    </td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="310px" colspan="2">
					<input type="hidden" name="hidKensakuJyouken" value="0">
					<input type="radio" name="radKensakuJyouken" value="0" onclick="frmSearch.hidKensakuJyouken.value=0;afChgKensakuJyouken();" checked>コード順
					<input type="radio" name="radKensakuJyouken" value="1" onclick="frmSearch.hidKensakuJyouken.value=1;afChgKensakuJyouken();">分類順
				</td>
				<td nowrap width="290px" colspan="2" bgcolor="<% = GG_TABLE_FIELD %>" align="center">
					<input type="button" value="入力リセット" style="height:20x; width:90px" id="reset1" name="btnReset" onclick="reset();asjGetCookie();afGetYoubi();">
				</td>
			</tr>
			<%'棚卸日選択(selYear, selMonth, selDay)%>
		    <tr>
			    <td nowrap bgcolor="<% = GG_TABLE_TITLE %>">
			    	<font color="white">棚卸実施日</font>
			    </td>
			    <td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="4">
					<select name="selYear" size="1" style="height:20px; width:55px" onchange="afGetYoubi();">
						<%For xIdx = (xintY - ZAIKO_YEARRANGE) To xintY%>
						<option value="<%= xIdx%>" <%If xIdx = xintY Then Response.Write("selected") End If%>><%= xIdx%></option>
						<%Next%>
					</select>年
					<select name="selMonth" size="1" style="height:20px; width:40px" onchange="afGetYoubi();">
						<%For xIdx = 1 To 12%>
						<option value="<%= Right("00" & xIdx, 2)%>" <%If xIdx = xintM Then Response.Write("selected") End If%>><%= xIdx%></option>
						<%Next%>
					</select>月
					<select name="selDay" size="1" style="height:20px; width:40px" onchange="afGetYoubi();">
						<%For xIdx = 1 To 31%>
						<option value="<%= Right("00" & xIdx, 2)%>" <%If xIdx = xintD Then Response.Write("selected") End If%>><%= xIdx%></option>
						<%Next%>
					</select>日
					<font id="lblYoubi"></font>
				</td>
			</tr>
			<%'出力条件(hidSyuturyokuJyoken) - 0:企業単位、1:店舗単位%>
			<tr>
			    <td nowrap bgcolor="<% = GG_TABLE_TITLE %>">
			    	<font color="white">出力条件</font>
			    </td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
					<input type="hidden" name="hidSyuturyokuJyoken" value="0">
					<input type="radio" name="radSyuturyokuJyoken" value="0" onclick="frmSearch.hidSyuturyokuJyoken.value=0;afChgSyuturyokuJyouken()">企業単位
					<input type="radio" name="radSyuturyokuJyoken" value="1" onclick="frmSearch.hidSyuturyokuJyoken.value=1;afChgSyuturyokuJyouken()" checked>店舗単位
				</td>
			<%'出力単位(hidSyuturyokuTani) - 0:発注分類単位、1:入力分全件%>
			    <td nowrap bgcolor="<% = GG_TABLE_TITLE %>">
			    	<font color="white">出力単位</font>
			    </td>			
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="1">
					<input type="hidden" name="hidSyuturyokuTani" value="0">
					<input type="radio" name="radSyuturyokuTani" value="0" onclick="frmSearch.hidSyuturyokuTani.value=0;" checked>発注分類単位
					<input type="radio" name="radSyuturyokuTani" value="1" onclick="frmSearch.hidSyuturyokuTani.value=1;">入力分全件
				</td>					
			</tr>
			<%'店舗選択(selTenpo) - NOSELECT:選択無し、その他:選択店舗CD%>
			<%'部門名選択(selBumon) - NOSELECT:選択無し、その他:選択部門CD%>
			<tr>
				<td nowrap bgcolor="<% = GG_TABLE_TITLE %>">
					<font color="white">店舗名</font>
				</td> 
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="245px">
					<select name="selTenpo" style="width:100%" size="1" onchange="afChgTenpo();">
					<%Call csMakeList(aparrTenpoDataTbl, 0, 1, "NOSELECT", True, apintTenpoDataCnt) %>
					</select>
				</td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="65px">
					<input type="button" name="btnTenpo" value="店舗検索" style="height:20x; width:60px" 
						   onclick="csOpenTenpoSubWinSFC('frmSearch.selTenpo',<%=apLogonKigyoCd%>,'<%=apstrKitenbi%>',0,3,0,'afChgTenpo()')">
				</td>
				<td nowrap bgcolor=<% = GG_TABLE_TITLE %> width="80px">
					<font color="white">部門名</font>
				</td>
				<td nowrap bgcolor=<% = GG_TABLE_FIELD %> width="210px">
					<select name="selBumon" style="width:100%" size="1">
					</select>
				</td>
			</tr>
			<%'食材大分類(selDaiBunrui) - NOSELECT:選択無し、その他:選択大分類CD%>
			<%'発注分類(selHattyuuBunrui) - NOSELECT:選択無し、その他:選択発注分類CD%>
			<tr> 
				<td nowrap bgcolor='<% = GG_TABLE_TITLE %>'>
					<font color="white">食材大分類</font>
				</td>
				<td nowrap bgcolor='<% = GG_TABLE_FIELD %>' colspan="2">
					<select name='selDaiBunrui' style='width:100%' size="1"
							onchange="csChgThirdListValue(frmSearch.selTyuuBunrui, frmSearch.selTenpo.selectedIndex, frmSearch.selDaiBunrui.selectedIndex, null, true, true, true, valTyuuBunrui, txtTyuuBunrui, cntTyuuBunrui, 1);">
						<%Call csMakeList(aparrDaiBunruiDataTbl, 0, 1, "NOSELECT", True, apintDaibunruiDataCnt) %>
					</select>
				</td>
				<td nowrap bgcolor=<% = GG_TABLE_TITLE %> rowspan="2">
					<font color="white">発注分類</font>
				</td>
				<td nowrap bgcolor=<% = GG_TABLE_FIELD %> rowspan="2">
					<select name="selHattyuuBunrui" style='width:100%' multiple size="3">
					</select>
				</td>
			</tr>
			<%'食材中分類(selTyuuBunrui) - NOSELECT:選択無し、その他:選択中分類CD%>
			<tr>
				<td nowrap bgcolor="<% = GG_TABLE_TITLE %>">
					<font color="white">食材中分類</font>
				</td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
					<select name="selTyuuBunrui" style="WIDTH:100%" size="1">
						<option value="NOSELECT" selected>選択なし</option>
					</select>
				</td>
			</tr>
			<%'数量表示区分(hidSuryoKbn) - 0:ゼロ表示あり、1:ゼロ表示無し%>
			<tr>
			    <td nowrap bgcolor="<% = GG_TABLE_TITLE %>">
			    	<font color="white">数量表示区分</font>
			    </td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="4">
					<input type="hidden" name="hidSuryoKbn" value="0">
					<input type="radio" name="radSuryoKbn" value="0" onclick="frmSearch.hidSuryoKbn.value=0;" checked>０表示無し
					<input type="radio" name="radSuryoKbn" value="1" onclick="frmSearch.hidSuryoKbn.value=1;">０表示有り
				</td>
			</tr>
			<%If apintBunruiTanaKbn = 1 Then%>
			<!--出力区分(hidSyuturyokuKbn) - 0:分類単位 1:集計値-->
			<tr>
			    <td nowrap bgcolor="<% = GG_TABLE_TITLE %>">
			    	<font color="white">出力区分</font>
			    </td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="4">
					<input type="hidden" name="hidSyuturyokuKbn" value="0">
					<input type="radio" name="radSyuturyokuKbn" value="0" onclick="frmSearch.hidSyuturyokuKbn.value=0;afDisabledTani();" checked>発注分類単位
					<input type="radio" name="radSyuturyokuKbn" value="1" onclick="frmSearch.hidSyuturyokuKbn.value=1;afDisabledTani();">集計値
				</td>
			</tr>
			<%Else%>	    
		    <input type="hidden" name="hidSyuturyokuKbn" value="1">
			<%End If%>
			<input type="hidden" name="selkigyo" value="0">
			</table>
		</td>
	</tr>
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
'*  更新履歴  : 2010/02/25 Ver 001 版数を001とする by 鈴木
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "../ggr210/error.asp?errorCd=<%= apintError%>";
}
-->
</script>
<body OnLoad="GotoError();">
</body>
<%
End Sub
%>

<script language="JavaScript">
<!--
// 検索実行(command.aspから呼び出し)
function afSearch()
{
	asjSetCookie();	
    if (afErrorChk() == false){return;}
	parent.fraList.frmSearch.submit();
	return true;
}

// 検索実行
function afErrorChk()
{
	// 棚卸日の妥当性チェック
	if (asChkDate(frmSearch.selYear,frmSearch.selMonth,frmSearch.selDay)==false){return false;}
	
	// 未来日付は指定出来ない
    var apstrDate = frmSearch.selYear.value + "/" + frmSearch.selMonth.value + "/" + frmSearch.selDay.value;
    if (apstrDate > "<%=Format(now,"yyyy/mm/dd")%>"){
        alert("未来日付は指定できません");
        frmSearch.selYear.focus();
        return false;
    }
	
	return true;
}

//日付妥当性チェック
function asChkDate(apstrYear,apstrMonth,apstrDay)
{
	//日付チェック
	<% csChkDate "apstrYear","apstrMonth","apstrDay" %>
}

// 検索条件変更時、発注分類の表示・非表示を切り替える
function afChgKensakuJyouken()
{
    afDisabledTani();
    
	if (frmSearch.hidSyuturyokuJyoken.value == 0) {
		return;
	}
	
	// 発注分類の表示・非表示を切り替える
	if (frmSearch.hidKensakuJyouken.value  == 0) {
		// コード順選択時、発注分類は選択可能
		frmSearch.selHattyuuBunrui.disabled = false;
    }else{
		// 類選択時は発注分類を選択なしにする
		frmSearch.selHattyuuBunrui.selectedIndex = 0;
		frmSearch.selHattyuuBunrui.disabled = true;
    }
    
    return;
}

//出力条件変更時処理
function afChgSyuturyokuJyouken()
{
	afjWinClose();
	
	if (frmSearch.hidSyuturyokuJyoken.value == 0) {
		// 企業単位選択時 - 店舗名/部門名/食材大分類/食材中分類/発注分類/出力区分を入力不可
		// 初期値化
		frmSearch.selTenpo.selectedIndex         = 0;
		frmSearch.selBumon.selectedIndex         = 0;
		frmSearch.selDaiBunrui.selectedIndex     = 0;
		frmSearch.selHattyuuBunrui.selectedIndex = 0;
		frmSearch.selTyuuBunrui.selectedIndex    = 0;
<%If apintBunruiTanaKbn = "1" Then%>
		frmSearch.hidSyuturyokuKbn.value         = 0;
		frmSearch.radSyuturyokuKbn[0].checked    = true;
<%End If%>
		// Disabled
		frmSearch.selTenpo.disabled            = true;
		frmSearch.selBumon.disabled            = true;
		frmSearch.selDaiBunrui.disabled        = true;
		frmSearch.selHattyuuBunrui.disabled    = true;
		frmSearch.selTyuuBunrui.disabled       = true;
		frmSearch.btnTenpo.disabled            = true;
<%If apintBunruiTanaKbn = "1" Then%>
		frmSearch.radSyuturyokuKbn[0].disabled = true;
		frmSearch.radSyuturyokuKbn[1].disabled = true;
<%End If%>
	} else {
		// 企業単位選択時 - 上記の入力不可を解除
		frmSearch.selTenpo.disabled            = false;
		frmSearch.selBumon.disabled            = false;
		frmSearch.selDaiBunrui.disabled        = false;
		frmSearch.selHattyuuBunrui.disabled    = (frmSearch.hidKensakuJyouken.value == 1);
		frmSearch.selTyuuBunrui.disabled       = false;
		frmSearch.btnTenpo.disabled            = false;
<%If apintBunruiTanaKbn = "1" Then%>
		frmSearch.radSyuturyokuKbn[0].disabled = false;
		frmSearch.radSyuturyokuKbn[1].disabled = false;
<%End If%>
	}
	
	frmSearch.selTenpo.onchange();
	frmSearch.selDaiBunrui.onchange();
	afDisabledTani();
    return;
}

//出力単位の制御
function afDisabledTani(){
    if ( (frmSearch.hidKensakuJyouken.value == 0) 
      && (frmSearch.hidSyuturyokuJyoken.value == 1)
    <%If apintBunruiTanaKbn = "1" Then%>
	  && (frmSearch.hidSyuturyokuKbn.value == 1) 
    <%End If%>
    ){
        frmSearch.radSyuturyokuTani[0].disabled = false;
		frmSearch.radSyuturyokuTani[1].disabled = false;
    }else{
        frmSearch.radSyuturyokuTani[0].disabled = true;
		frmSearch.radSyuturyokuTani[1].disabled = true;
    }
}

//店舗変更時
function afChgTenpo()
{
    //親子コンボ
	csChgSecondListValue(frmSearch.selBumon        ,frmSearch.selTenpo.selectedIndex, null, true, true, valBumon, txtBumon, cntBumon);
	csChgSecondListValue(frmSearch.selHattyuuBunrui,frmSearch.selTenpo.selectedIndex, null, true, true, valHattyuuBunrui, txtHattyuuBunrui, cntHattyuuBunrui);
	csChgSecondListValue(frmSearch.selDaiBunrui    ,frmSearch.selTenpo.selectedIndex, null, true, true, valDBunrui, txtDBunrui, cntDBunrui);
	frmSearch.selDaiBunrui.onchange();
}

//棚卸日の曜日取得
function afGetYoubi()
{
	<% csGetDayname "document.frmSearch.selYear", "document.frmSearch.selMonth", "document.frmSearch.selDay", "lblYoubi" %>
	return true;
}

//クッキー保存
function asjSetCookie(){
	//出力条件
	csSetCookie("SyuturyokuJyoken", frmSearch.hidSyuturyokuJyoken.value);
}

//クッキー保存値取得
function asjGetCookie(){
	// 出力条件
	var xJyoken = "";
	xJyoken = csGetCookie("SyuturyokuJyoken");
	if (xJyoken == ""){xJyoken = 0;}
	frmSearch.radSyuturyokuJyoken[parseInt(xJyoken)].checked = true;
	frmSearch.hidSyuturyokuJyoken.value = xJyoken;
	
	afChgSyuturyokuJyouken();
}

//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}
-->
</script>
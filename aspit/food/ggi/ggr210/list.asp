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
'*  ファイル名  : list.asp
'*  機能概要    : 検索画面を表示
'*  備考        :
'*  更新履歴    : 2002/01/28 Ver 001 版数を001とする  by 田代
'*              : 2004/11/10 Ver 002 FC対応版と動作を一致させる  by toho大森
'*              : Rev 8.8.22 棚卸単位変換対応、rpx対応、FC統合(ggf270→ggf210) by 大庭
'*              : Rev 9.5.27 分類別棚卸対応 by 田中
'*              : Rev 10.2.25 企業計出力区分の追加 by 鈴木
'*              : Rev 12.4.20 在庫基本マスタの分類別棚卸区分が実施しない かつ 複数発注分類に属する食材が存在する場合に "コード順"、"企業単位"出力の棚卸数量が異常値となるバグ修正 by 鈴木
'*            : Rev 14.3.19 出力単位追加対応 by 酒匂 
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
	Dim aplngKigyoCd		'ﾛｸﾞｵﾝ企業コード
    Dim aplngTenpoCd		'ﾛｸﾞｵﾝ店舗コード
    Dim apstrTenpoNm		'ﾛｸﾞｵﾝ店舗名
	Dim apintError			'ｴﾗｰ処理ｺｰﾄﾞ
	Dim apstrTenpoKbn		'店舗区分(0：店舗 1：本部)
	Dim apstrKitenbi		'基点日
	Dim apintBunruiTanaKbn  '分類別棚卸区分
	'店舗選択用配列/件数
	Dim aparrTenpoDataTbl()
    Dim apintTenpoDataCnt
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
'*  更新履歴　: 2002/01/28 Ver 001 版数を001とする  by 田代
'************************************************************************

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'セッション値の取得
	aplngKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngTenpoCd = CLng(Trim(CStr(Session("wk_BrcCD"))))
    apstrTenpoNm = Trim(CStr(Session("wk_BrcName")))
    
    'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "asMain(list.asp):DB接続エラー(" & err.Description & ")", "Error", "ggr210")
		apintError = 99
		Call asErrorHTML()
		Exit Sub
	End If
    
    '在庫ｺﾝﾄﾛｰﾙﾏｽﾀの存在チェック
	If Not afChkZaikoControl() Then
		Call asErrorHTML()
		Exit Sub
	End If
	
	'店舗区分を取得
	If Not afGetTenpoKbn() Then
		Call asErrorHTML()
		Exit Sub
	End If
	
	'店舗マスタの情報取得
	If Not afGetTenpo() Then
		Call asErrorHTML()
		Exit Sub
	End If

	'部門マスタの情報取得
	If Not afGetBumon() Then
		Call asErrorHTML()
		Exit Sub
	End If
	
	'発注分類マスタの情報取得
    If Not afGetHattyuuBunrui() Then
		Call asErrorHTML()
		Exit Sub
	End If
	
	'大分類マスタの情報取得
	If Not afGetDaiBunrui() Then
		Call asErrorHTML()
		Exit Sub
	End If
	
	'中分類マスタの情報取得
	If Not afGetTyuuBunrui() Then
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
Function afChkZaikoControl()
'************************************************************************
'*  関数名　　: Function afChkZaikoControl() 
'*  版数　　　: 001
'*  機能概要　: 在庫締年月の取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/18 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim xSql
	
    afChkZaikoControl = False
    
    xSql = "SELECT 分類別棚卸区分 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD = " & aplngKigyoCd
    
    Select Case cfGetSearchData(xSql, apintBunruiTanaKbn, False)
		Case SQL_NG
			apintError = 99
			Call csOutputLogTxt(err.number, "afChkZaikoControl(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ggr210")
			Exit Function
		Case SQL_DATA_NONE
			apintError = 2
			Exit Function
    End Select
    
    afChkZaikoControl = True
End Function        
%>

<%
Function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: Function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/28 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim xSql
    Dim xTemp
	
	afGetTenpoKbn = False
	
	'店舗マスタからデータ取得
	xSql = ""
	xSql = xSql & "SELECT M_店舗.店舗区分"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE M_店舗.企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND M_店舗.店舗CD = " & aplngTenpoCd
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_NG
			apintError = 99
			Call csOutputLogTxt(err.number, "afGetTenpoKbn(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ggr210")
			Exit Function
		Case SQL_DATA_NONE
			apintError = 0
			Exit Function
	End Select
	
	apstrTenpoKbn = CStr(xTemp)
	
	afGetTenpoKbn = True
End Function
%>


<%
Function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 003
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/28 Ver 001 版数を001とする  by 田代
'*			  : 2008/08/22 Ver 002 閉店店舗非表示対応 by 大庭
'*			  : 2010/02/25 Ver 003 共通処理化 by 鈴木
'************************************************************************
	Dim xIdx

	afGetTenpo = False
	
	If (apstrTenpoKbn = "1") then
		'本部ログインの場合
	
		'基準日取得
		Select Case cfGetKijunbi(aplngKigyoCd, apstrKitenbi, False)
			Case SQL_NG, SQL_DATA_NONE
				Call csOutputLogTxt(err.number, "afGetTenpo(list.asp):基準日取得エラー(" & err.Description & ")", "Error","ggr210")
				apintError = 99
				Exit Function
		End Select
	
		'店舗配列取得
		Select Case cfGetTenpo(aplngKigyoCd, apstrKitenbi, "", apintTenpoDataCnt, aparrTenpoDataTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number,"afGetTenpo(kensaku.asp):店舗配列取得エラー(" & err.Description & ")", "Error", "gar210")
				apintError = 99
				Exit Function
			Case SQL_DATA_NONE,SQL_DATA_DEL
				apintError = 0
				Exit Function
		End Select
	
	Else
		'店舗ログインの場合
		Redim aparrTenpoDataTbl(1,0)
	    aparrTenpoDataTbl(0,0) = aplngTenpoCd
	    aparrTenpoDataTbl(1,0) = apstrTenpoNm
        apintTenpoDataCnt = 1
	End If
	
	afGetTenpo = True
End Function
%>

<%
Function afGetBumon()
'************************************************************************
'*  関数名　　: function afGetBumon() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の部門データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/28 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim xSql

	afGetBumon = False
	
	'企業仕入先マスタからデータ取得
	xSql = ""
	xSql = xSql & "SELECT 店舗CD"
	xSql = xSql & "     , 部門CD"
	xSql = xSql & "     , 部門名称"
	xSql = xSql & "  FROM M_部門"
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT 店舗CD"
	xSql = xSql & "     , 0 AS 部門CD"
	xSql = xSql & "     , '未設定' AS 部門名称"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       店舗CD"
	xSql = xSql & "     , 部門CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql,apintBumonDataCnt,aparrBumonDataTbl,false)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetBumon(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ggr210")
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
	Call csMakeSecondArray(SQL_SUCCESS,apintTenpoDataCnt,0,0,1,2)	        'Java配列セット
	
	afGetBumon = True
End Function
%>

<%
function afGetHattyuuBunrui()
'************************************************************************
'*  関数名　　: function afGetHattyuuBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の発注分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim xSql
    Dim xIdx
    Dim apstrTempTbl()
    
	afGetHattyuuBunrui = False
	
	xSql = ""
	xSql = xSql & "SELECT 店舗CD"
	xSql = xSql & "     , 発注分類CD"
	xSql = xSql & "     , 発注分類名称"
	xSql = xSql & "     , 0 AS SORT"
	xSql = xSql & "  FROM M_発注分類"
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	If apstrTenpoKbn <> "1" Then
		xSql = xSql & "   AND 店舗CD = " & aplngTenpoCd
	End If
	xSql = xSql & " UNION ALL "
	xSql = xSql & "SELECT M_店舗.店舗CD"
	xSql = xSql & "     , M_業態発注分類.発注分類CD"
	xSql = xSql & "     , M_業態発注分類.発注分類名称"
	xSql = xSql & "     , 1 AS SORT"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_業態発注分類"
	xSql = xSql & "    ON M_店舗.企業CD = M_業態発注分類.企業CD"
	xSql = xSql & "   AND M_店舗.業態CD = M_業態発注分類.業態CD"
	xSql = xSql & " WHERE M_業態発注分類.企業CD = " & aplngKigyoCd
	If apstrTenpoKbn <> "1" Then
		xSql = xSql & "   AND M_店舗.店舗CD = " & aplngTenpoCd
	End If
	xSql = xSql & " UNION ALL "
	xSql = xSql & "SELECT 店舗CD"
	xSql = xSql & "     , 0 AS 発注分類CD"
	xSql = xSql & "     , '未設定' AS 発注分類名称"
	xSql = xSql & "     , -1 AS SORT"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	If apstrTenpoKbn <> "1" Then
		xSql = xSql & "   AND 店舗CD = " & aplngTenpoCd
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       店舗CD"
	xSql = xSql & "     , SORT"
	xSql = xSql & "     , 発注分類CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintHattyuuBunruiDataCnt, apstrTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetHattyuuBunrui(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ggr210")
			apintError = 99
			Exit Function
		Case SQL_DATA_NONE
			afGetHattyuuBunrui = True
			Exit Function
	End Select
	
	ReDim aparrHattyuuBunruiDataTbl(2,Ubound(apstrTempTbl,2))
	For xIdx = 0 To UBound(apstrTempTbl, 2)
		If CInt(apstrTempTbl(3,xIdx)) = 1 then
			'業態発注分類
			aparrHattyuuBunruiDataTbl(0,xIdx) = apstrTempTbl(0,xIdx)
			aparrHattyuuBunruiDataTbl(1,xIdx) = "G" & apstrTempTbl(1,xIdx)
			aparrHattyuuBunruiDataTbl(2,xIdx) = "(業態)" & apstrTempTbl(2,xIdx)
		Else
			'発注分類
			aparrHattyuuBunruiDataTbl(0,xIdx) = apstrTempTbl(0,xIdx)
			aparrHattyuuBunruiDataTbl(1,xIdx) = apstrTempTbl(1,xIdx)
			aparrHattyuuBunruiDataTbl(2,xIdx) = apstrTempTbl(2,xIdx)
		End If
	Next
	
    '親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valHattyuuBunrui"								'発注分類リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtHattyuuBunrui"									'発注分類リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntHattyuuBunrui"								'発注分類リスト組織上位毎カウント JAVA格納配列名
	Call csMoveArray(aparrTenpoDataTbl,cgintFirst)					        '配列セット(店舗)
	Call csMoveArray(aparrHattyuuBunruiDataTbl,cgintSecond)					'配列セット(発注分類)
	Call csMakeSecondArray(SQL_SUCCESS,apintTenpoDataCnt,0,0,1,2)	        'Java配列セット

	afGetHattyuuBunrui = True
End Function
%>

<%
Function afGetDaiBunrui()
'************************************************************************
'*  関数名　　: function afGetDaiBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の大分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim xSql

	afGetDaiBunrui = False
	
	xSql = ""
	xSql = xSql & "SELECT 大分類CD"
	xSql = xSql & "     , 大分類名称"
	xSql = xSql & "  FROM M_大分類"
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       大分類CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintDaiBunruiDataCnt, aparrDaiBunruiDataTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetDaiBunrui(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ggr210")
			apintError = 99
			Exit Function
	End Select
	
	afGetDaiBunrui = True
End Function
%>

<%
Function afGetTyuuBunrui()
'************************************************************************
'*  関数名　　: function afGetTyuuBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の中分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 田代
'*  更新履歴　: 2002/04/17 Ver 002 中分類がなくてもOK  by みやぎ
'************************************************************************
    Dim xSql
    Dim apstrKekka

	afGetTyuuBunrui = False
	
	If apintDaiBunruiDataCnt = 0 Then
		afGetTyuuBunrui = True
		Exit Function
	End If
	
	xSql = ""
	xSql = xSql & "SELECT 大分類CD"
	xSql = xSql & "     , 中分類CD"
	xSql = xSql & "     , 中分類名称"
	xSql = xSql & "  FROM M_中分類"
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       大分類CD"
	xSql = xSql & "     , 中分類CD"
	'SQL実行
	apstrKekka = cfMkArraySearchData(xSql, apintTyuuBunruiDataCnt, aparrTyuuBunruiDataTbl, False)
	Select Case apstrKekka
		Case SQL_NG
			call csOutputLogTxt(err.number, "afGetTyuuBunrui(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ggr210")
			apintError = 99
			Exit Function
	End Select
	
    '親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valTyuuBunrui"								        '中分類リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTyuuBunrui"									        '中分類リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTyuuBunrui"								        '中分類リスト組織上位毎カウント JAVA格納配列名
	Call csMoveArray(aparrDaiBunruiDataTbl,cgintFirst)					        '配列セット(大分類)
	Call csMoveArray(aparrTyuuBunruiDataTbl,cgintSecond)					    '配列セット(中分類)
	Call csMakeSecondArray(apstrKekka,apintDaiBunruiDataCnt,0,0,1,2)	        'Java配列セット
    
	afGetTyuuBunrui = True
End Function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 003
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/28 Ver 001 版数を001とする  by 田代
'*			  : 2008/08/22 Ver 002 FC統合(ggf270→ggf210) 店舗検索POPUP機能追加 by 大庭
'*			  : 2010/02/25 Ver 003 企業計出力区分の追加 by 鈴木
'*            : Rev 14.3.19 出力単位追加対応 by 酒匂 
'************************************************************************
	Dim xIdx
	Dim xstrFlgList
	Dim xintY
	Dim xintM
	Dim xintD

	If apstrTenpoKbn = "1" Then 	
		xstrFlgList = "true"
	Else
		xstrFlgList = "false"
	End If
	
	'初期表示年月日を取得
	xintY = CInt(DatePart("yyyy",Now))
    xintM = CInt(DatePart("m",Now))
    xintD = CInt(DatePart("d",Now))
	
%>
<body onload="csChgSecondListValue(frmSearch.selBumon        , '0', null, <%= xstrFlgList%>, true, valBumon, txtBumon, cntBumon);
			  csChgSecondListValue(frmSearch.selHattyuuBunrui, '0', null, <%= xstrFlgList%>, true, valHattyuuBunrui, txtHattyuuBunrui, cntHattyuuBunrui);
			  csChgSecondListValue(frmSearch.selTyuuBunrui   , '0', null, <%= xstrFlgList%>, true, valTyuuBunrui, txtTyuuBunrui, cntTyuuBunrui);
			  afChgKensakuJyouken();
			  frmSearch.radKensakuJyouken[0].focus();
			  afGetYoubi();
			  asjGetCookie();
			 "
      onunload="afjWinClose()">
<form action="crw.asp" method="post" name="frmSearch" target="fraPreview" onsubmit="return false">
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
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="230px" align="center">
					<input type="button" value="入力リセット" style="HEIGHT:20x; WIDTH:80px;" name="btnReset" onclick="reset();asjGetCookie();afGetYoubi();">
				</td>
			</tr>
			<%'棚卸日選択(selYear, selMonth, selDay)%>
		    <tr>
			    <td nowrap bgcolor="<% = GG_TABLE_TITLE %>">
			    	<font color="white">棚卸実施日</font>
			    </td>
			    <td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="3">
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
			<%If apstrTenpoKbn = "1" Then%>
			<tr>
			    <td nowrap bgcolor="<% = GG_TABLE_TITLE %>">
			    	<font color="white">出力条件</font>
			    </td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="1">
					<input type="hidden" name="hidSyuturyokuJyoken" value="0">
					<input type="radio" name="radSyuturyokuJyoken" value="0" onclick="frmSearch.hidSyuturyokuJyoken.value=0;afChgSyuturyokuJyouken()">企業単位
					<input type="radio" name="radSyuturyokuJyoken" value="1" onclick="frmSearch.hidSyuturyokuJyoken.value=1;afChgSyuturyokuJyouken()" checked>店舗単位
				</td>	
			<%Else%>
			<input type="hidden" name="hidSyuturyokuJyoken" value="1">
			<%End If%>
			<%'出力単位(hidSyuturyokuTani) - 0:発注分類単位、1:入力分全件%>
			<%If apstrTenpoKbn = "1" Then%>
			    <td nowrap bgcolor="<% = GG_TABLE_TITLE %>">
			    	<font color="white">出力単位</font>
			    </td>			
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="1">
			<%Else%>
			<tr>	
				<td nowrap bgcolor="<% = GG_TABLE_TITLE %>">
			    	<font color="white">出力単位</font>
			    </td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="4">
			<%End If%>
					<input type="hidden" name="hidSyuturyokuTani" value="0">
					<input type="radio" name="radSyuturyokuTani" value="0" onclick="frmSearch.hidSyuturyokuTani.value=0;" checked>発注分類単位
					<input type="radio" name="radSyuturyokuTani" value="1" onclick="frmSearch.hidSyuturyokuTani.value=1;">入力分全件
				</td>				
			</tr>	
			
			<%'店舗選択(selTenpo) - NOSELECT:選択無し、その他:選択店舗CD%>
			<%'部門名選択(selBumon) - NOSELECT:選択無し、その他:選択部門CD%>
			<tr>
				<td nowrap bgcolor=<% = GG_TABLE_TITLE %>>
					<font color="white">店舗名</font>
				</td> 
				<%If apstrTenpoKbn = "1" Then%>				
				<td nowrap bgcolor=<% = GG_TABLE_FIELD %> width="290px">
					<table width="100%" border="0" cellspacing="0" cellpadding="0">
					<tr>
						<td width="225px">
							<select name="selTenpo" style="width:100%" size="1" onchange="afChgTenpo();">
							<%Call csMakeList(aparrTenpoDataTbl, 0, 1, "NOSELECT", True, apintTenpoDataCnt) %>
							</select>
						</td>
						<td width="65px">
							<input type="button" name="btnTenpo" value="店舗検索" style="width:100%" onclick="csOpenTenpoSubWinS('frmSearch.selTenpo',<%=aplngKigyoCd%>,'<%=apstrKitenbi%>','afChgTenpo()')"> 
						</td>
					</tr>
					</table>
	            </td>
				<%Else%>
				<td bgcolor=<% = GG_TABLE_FIELD %> width="290px">  
	                <%=apstrTenpoNm%>
	                <input type="hidden" name="selTenpo" value=<%=aplngTenpoCd%>>    
				</td>
				<%End If%>
				<td nowrap bgcolor=<% = GG_TABLE_TITLE %> width="80px">
					<font color="white">部門名</font>
				</td>
				<td nowrap bgcolor=<% = GG_TABLE_FIELD %> width="230px">
					<select name="selBumon" style="width:100%" size="1">
					</select>
				</td>
			</tr>
			<%'食材大分類(selDaiBunrui) - NOSELECT:選択無し、その他:選択大分類CD%>
			<%'発注分類(selHattyuuBunrui) - NOSELECT:選択無し、その他:選択発注分類CD%>
			<tr>
				<td nowrap bgcolor="<% = GG_TABLE_TITLE %>">
					<font color="white">食材大分類</font>
				</td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>">
					<select name="selDaiBunrui" style="width:100%" size="1"
							onchange="csChgSecondListValue(frmSearch.selTyuuBunrui,frmSearch.selDaiBunrui.selectedIndex,null,true,true,valTyuuBunrui,txtTyuuBunrui,cntTyuuBunrui);">
						<%Call csMakeList(aparrDaiBunruiDataTbl, 0, 1, "NOSELECT", True, apintDaibunruiDataCnt) %>
					</select>
				</td>
				<td nowrap bgcolor=<% = GG_TABLE_TITLE %> rowspan="2">
					<font color="white">発注分類</font>
				</td>
				<td nowrap bgcolor=<% = GG_TABLE_FIELD %> rowspan="2">
					<select name="selHattyuuBunrui" style="width:100%" multiple size="3">
					</select>
				</td>
			</tr>
			<%'食材中分類(selTyuuBunrui) - NOSELECT:選択無し、その他:選択中分類CD%>
			<tr>
				<td nowrap bgcolor="<% = GG_TABLE_TITLE %>">
					<font color="white">食材中分類</font>
				</td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>">
					<select name="selTyuuBunrui" style="width:100%" size="1">
					</select>
				</td>
			</tr>
			<%'数量表示区分(hidSuryoKbn) - 0:ゼロ表示あり、1:ゼロ表示無し%>
			<tr>
			    <td nowrap bgcolor="<% = GG_TABLE_TITLE %>">
			    	<font color="white">数量表示区分</font>
			    </td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="3">
					<input type="hidden" name="hidSuryoKbn" value="0">
					<input type="radio" name="radSuryoKbn" value="0" onclick="frmSearch.hidSuryoKbn.value=0;" checked>０表示無し
					<input type="radio" name="radSuryoKbn" value="1" onclick="frmSearch.hidSuryoKbn.value=1;">０表示有り
				</td>
			</tr>
			<%If apintBunruiTanaKbn = "1" Then%>
			<%'出力区分(hidSyuturyokuKbn) - 0:発注分類単位、1:集計値%>
			<tr>
			    <td nowrap bgcolor="<% = GG_TABLE_TITLE %>">
			    	<font color="white">出力区分</font>
			    </td>
				<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="3">
					<input type="hidden" name="hidSyuturyokuKbn" value="0">
					<input type="radio" name="radSyuturyokuKbn" value="0" onclick="frmSearch.hidSyuturyokuKbn.value=0;afDisabledTani()" checked>発注分類単位
					<input type="radio" name="radSyuturyokuKbn" value="1" onclick="frmSearch.hidSyuturyokuKbn.value=1;afDisabledTani()">集計値
				</td>
			</tr>
			<%Else%>	    
		    <input type="hidden" name="hidSyuturyokuKbn" value="2">
			<%End If%>
	        <input type="hidden" name="selKigyo" value="<%= aplngKigyoCd%>">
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
'*  更新履歴　: 2002/01/28 Ver 001 版数を001とする  by 田代
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = apintError%>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>


<script language="JavaScript">
<!--
// 検索実行(command.aspから呼び出し)
function afSearch()
{
	asjSetCookie();	
    if (afErrorChk() == false){return false;}
	parent.fraList.frmSearch.submit();
	return true;
}

//検索実行
function afErrorChk()
{
	//棚卸日の妥当性チェック
	if (asChkDate(frmSearch.selYear,frmSearch.selMonth,frmSearch.selDay)==false){return false;}
	
	//未来日付は指定出来ない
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

// 出力条件変更時処理()
function afChgSyuturyokuJyouken()
{
	afjWinClose();
	
	if (frmSearch.hidSyuturyokuJyoken.value == 0) {
		// 企業単位選択時 - 店舗名/部門名/食材大分類/食材中分類/発注分類入力不可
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
		// 店舗単位選択時 - 上記の入力不可を解除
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
	<%if apstrTenpoKbn = "1" then%>
    // 選択解除
    var selHattyuuBunrui = frmSearch.selHattyuuBunrui;
    for (idx = 0; idx < selHattyuuBunrui.options.length; idx++) {
	    if (selHattyuuBunrui.options[idx].selected) {
		    selHattyuuBunrui.options[idx].selected = false;
	    }
    }
    //親子コンボ
	csChgSecondListValue(frmSearch.selBumon,frmSearch.selTenpo.selectedIndex,null,true,true,valBumon,txtBumon,cntBumon);
	csChgSecondListValue(frmSearch.selHattyuuBunrui,frmSearch.selTenpo.selectedIndex,null,true,true,valHattyuuBunrui,txtHattyuuBunrui,cntHattyuuBunrui); 
    <%end if%>
}

//棚卸日の曜日取得
function afGetYoubi()
{
	<% csGetDayname "document.frmSearch.selYear", _
					"document.frmSearch.selMonth", _
					"document.frmSearch.selDay","lblYoubi" %>
	return true;
}

//クッキー保存
function asjSetCookie(){
	<%If apstrTenpoKbn = "1" Then%>
	//出力条件
	csSetCookie('SyuturyokuJyoken', frmSearch.hidSyuturyokuJyoken.value);
	<%End If%>
}

//クッキー保存値取得
function asjGetCookie(){
	<%If apstrTenpoKbn = "1" Then%>
	// 出力条件
	var xJyoken = "";
	xJyoken = csGetCookie("SyuturyokuJyoken");
	if (xJyoken == ""){xJyoken = 0;}
	frmSearch.radSyuturyokuJyoken[parseInt(xJyoken)].checked = true;
	frmSearch.hidSyuturyokuJyoken.value = xJyoken;
	
	afChgSyuturyokuJyouken();
	<%End If%>
}

//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}

-->
</script>
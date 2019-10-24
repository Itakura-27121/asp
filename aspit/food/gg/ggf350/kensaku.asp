<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名　  : Kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2009/11/24 Rev 9.11.24 新規作成  by Seike
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp" -->
<!--#INCLUDE FILE="./apcommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<title>在庫実績ダウンロード</title>
</head>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
'グローバル定数定義
Const TABLE_WIDTH = "500px"
Const BGCOLOR_TABLE_GTITLE = "Indigo"

'グローバル変数定義
Dim aplngKigyoCd				'所属企業コード
Dim aplngTenpoCd				'所属店舗コード
Dim apintComType				'ComType(ログイン情報 3:本部,4:店舗)
Dim apstrFCZeeData()			'検索結果(FCジー企業)データ
Dim apintFCZeeCnt				'検索結果(FCジー企業)データ
Dim apstrChikuData()			'検索結果(地区)データ
Dim apintChikuCnt				'検索結果(地区)データ
Dim apstrChikuResult			'検索結果(地区)データ
Dim apstrGyotaiData()			'検索結果(業態)データ
Dim apintGyotaiCnt				'検索結果(業態)データ
Dim apintGyotaiResult			'検索結果(業態)データ
Dim apstrTenpoData()			'検索結果(店舗)データ
Dim apintTenpoCnt				'検索結果(店舗)データ
Dim apintTenpoResult			'検索結果(店舗)データ
Dim apstrBumonData()			'検索結果(部門)データ
Dim apintBumonCnt				'検索結果(部門)データ
Dim apintBumonResult			'検索結果(部門)データ
Dim apstrDBunruiData()			'検索結果(大分類)データ
Dim apintDBunruiCnt				'検索結果(大分類)データ
Dim apintDBunruiResult			'検索結果(大分類)データ
Dim apstrDLSyukeiData()		' 検索結果(DL集計ﾟﾀｰﾝ)
Dim apintDLSyukeiCnt		' 検索結果(DL集計ﾟﾀｰﾝ) 件数
Dim apintDLSyukeiResult		' 検索結果(DL集計ﾟﾀｰﾝ) 検索結果
Dim apstrFromDate
Dim apstrToDate
	Call asMain()
	
Sub asMain
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/11/24 Ver 001 版数を001とする  by Seike
'************************************************************************
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．Session変数取得
	aplngKigyoCd   = Session("wk_ComCD")
	aplngTenpoCd   = Session("wk_BrcCD")
	apintComType   = Session("wk_ComType")
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．DB接続
	If Not(cfConnectDatabase) Then
		Call asErrorHTML(99)
		Exit Sub
	End If
	
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．企業,店舗データ取得
	If Not(afGetData()) Then
		Exit Sub
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ５．HTML作成
	Call asMakeHTML
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９．DB接続解除
	Call cfCloseDatabase
	
End Sub


Function afGetData()
'************************************************************************
'*  関数名      : Function afGetData()
'*  版数        : 001
'*  機能概要    : 検索条件のデータ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        : FCジー企業データ,地区マスタデータ,業態マスタデータ
'*              : 店舗マスタデータ,部門マスタデータ,科目マスタデータ
'*              : 仕入先マスタデータ,分類マスタデータを取得するが、
'*              : 本部ユーザ（Zee企業あり）か、
'*              : 本部ユーザ（Zee企業なし）か、
'*              : 店舗ユーザのいずれなのかによって、取得データが一部異なる。
'*  更新履歴    : 2009/11/24 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xSql
Dim xKigyoData()
Dim xTempFCZeeData()
Dim xTempFCZee()
Dim xTempintFCZeeCnt
Dim xTemp
Dim xMonth
Dim xstrKigyoList
Dim xIdx
Dim xTempKigyoCd

	afGetData = False
	
	apintFCZeeCnt = 0
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．企業マスタより決算日,月度ﾌﾗｸﾞを取得
	xSql = "SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aplngKigyoCd
	'検索データの取得
	'Call asHTMLDEBUGtextarea("企業マスタ", xSql, 76, 2, False)
	Select Case cfMkArraySearchData(xSql,xTemp,xKigyoData,False)
	Case SQL_DATA_NONE
		Call csOutputLogtxt(Err.Number, "afGetData(kensaku.asp) " & Err.Description & "：" & xSql, "Error", "GGF350")
		asHTMLDEBUGComment(xSql)
		Call asErrorHTML(1)
		Exit Function
	Case SQL_NG
		Call csOutputLogtxt(Err.Number, "afGetData(kensaku.asp) " & Err.Description & "：" & xSql, "Error", "GGF350")
		asHTMLComment(xSql)
		Call asErrorHTML(99)
		Exit Function
	End Select
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．仕入日(From,To)初期値の取得
	apstrToDate=Format(now,"yyyy/mm/dd")
	Call csGetGetudo(apstrToDate,xKigyoData(0,0),xKigyoData(1,0),xMonth)
	Call csGetGetudoDate(xMonth,xKigyoData(0,0),xKigyoData(1,0),apstrFromDate,xTemp)
	
	'本部起動時のみFCジー企業、地区、業態データ取得
	If afIsHonbuUser() Then
		If SESSION("PROCID") = "GGF352" Then
			'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．FCジー企業データ取得
			xSql = "SELECT M_企業.企業CD,企業略称 FROM M_企業"
			xSql = xSql & " INNER JOIN"
			xSql = xSql & " (SELECT 企業CD FROM M_店舗"
			xSql = xSql & " WHERE FCｻﾞｰ企業CD=" & aplngKigyoCd
			xSql = xSql & " AND 企業CD<>" & aplngKigyoCd
			xSql = xSql & " GROUP BY 企業CD" 
			xSql = xSql & ") AS W_店舗" 
			xSql = xSql & " ON W_店舗.企業CD=M_企業.企業CD" 
			xSql = xSql & " ORDER BY M_企業.企業CD" 
			'検索データの取得
			'Call asHTMLDEBUGtextarea("FCジー企業データ取得", xSql, 76, 4, False)
			Select Case cfMkArraySearchData(xSql,apintFCZeeCnt,apstrFCZeeData,False)
			Case SQL_DATA_NONE
				'FCなし
				apintFCZeeCnt = 0
			Case SQL_NG
				Call csOutputLogtxt(Err.Number, "afGetData(kensaku.asp) " & Err.Description & "：" & xSql, "Error", "GGF350")
				asHTMLComment(xSql)
				Call asErrorHTML(99)
				Exit Function
			Case SQL_SUCCESS
				Redim xTempFCZee(1, UBound(apstrFCZeeData, 2)+1)
				xTempFCZee(0, 0) = 0
				xTempFCZee(1, 0) = "（自社）"
				xstrKigyoList = aplngKigyoCd
				xTempKigyoCd = ""
				For xIdx = 0 to UBound(apstrFCZeeData, 2)
					If xTempKigyoCd <> CStr(apstrFCZeeData(0,xIdx)) Then
						xstrKigyoList = xstrKigyoList & "," & apstrFCZeeData(0,xIdx)
						xTempKigyoCd = CStr(apstrFCZeeData(0,xIdx))
					End If
					xTempFCZee(0, xIdx+1) = apstrFCZeeData(0,xIdx)
					xTempFCZee(1, xIdx+1) = apstrFCZeeData(1,xIdx)
				Next
				xTempintFCZeeCnt = apintFCZeeCnt + 1
			End Select
		End If
		
		'@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．地区マスタからデータ取得
		If apintFCZeeCnt > 0 Then
			xSql = "SELECT (CASE M_地区.企業CD WHEN " & aplngKigyoCd & " THEN 0 ELSE M_地区.企業CD END) AS 企業CD"
			xSql = xSql & ",M_地区.地区CD,地区名称 FROM M_地区"
			xSql = xSql & " INNER JOIN"
			xSql = xSql & " (SELECT 企業CD,地区CD FROM M_店舗"
			xSql = xSql & " WHERE FCｻﾞｰ企業CD=" & aplngKigyoCd
			xSql = xSql & " OR 企業CD=" & aplngKigyoCd
			xSql = xSql & " GROUP BY 企業CD,地区CD" 
			xSql = xSql & ") AS W_店舗" 
			xSql = xSql & " ON W_店舗.企業CD=M_地区.企業CD AND W_店舗.地区CD=M_地区.地区CD" 
			xSql = xSql & " ORDER BY 企業CD,M_地区.地区CD"
		Else
			xSql = "SELECT 地区CD,地区名称 FROM M_地区"
			xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
			xSql = xSql & " ORDER BY 地区CD"
		End If
		'検索データの取得
		'Call asHTMLDEBUGtextarea("地区マスタ", xSql, 76, 6, False)
		apstrChikuResult = cfMkArraySearchData(xSql,apintChikuCnt,apstrChikuData,False)
		Select Case apstrChikuResult
		Case SQL_NG
		'エラー
			Call csOutputLogtxt(Err.Number, "afGetData(kensaku.asp) " & Err.Description & "：" & xSql, "Error", "GGF350")
			asHTMLComment(xSql)
			Call asErrorHTML(99)
			Exit Function
		Case SQL_DATA_NONE
		'検索データ無し
			asHTMLDEBUGComment(xSql)
			Call asErrorHTML(3)
			Exit Function
		End Select
		
		'@@@@@@@@@@@@@@@@@@@@@@@@@@ ５．業態マスタからデータ取得
		If apintFCZeeCnt > 0 Then
			xSql = "SELECT (CASE M_業態.企業CD WHEN " & aplngKigyoCd & " THEN 0 ELSE M_業態.企業CD END) AS 企業CD"
			xSql = xSql & ",M_業態.業態CD,業態名称 FROM M_業態"
			xSql = xSql & " INNER JOIN"
			xSql = xSql & " (SELECT 企業CD,業態CD FROM M_店舗"
			xSql = xSql & " WHERE FCｻﾞｰ企業CD=" & aplngKigyoCd
			xSql = xSql & " OR 企業CD=" & aplngKigyoCd
			xSql = xSql & " GROUP BY 企業CD,業態CD" 
			xSql = xSql & ") AS W_店舗" 
			xSql = xSql & " ON W_店舗.企業CD=M_業態.企業CD AND W_店舗.業態CD=M_業態.業態CD" 
			xSql = xSql & " ORDER BY 企業CD,M_業態.業態CD"
		Else
			xSql = "SELECT 業態CD,業態名称 FROM M_業態"
			xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
			xSql = xSql & " ORDER BY 業態CD"
		End If
		'検索データの取得
		'Call asHTMLDEBUGtextarea("業態マスタ", xSql, 76, 6, False)
		apintGyotaiResult = cfMkArraySearchData(xSql,apintGyotaiCnt,apstrGyotaiData,False)
		Select Case apintGyotaiResult
		Case SQL_NG
		'エラー
			Call csOutputLogtxt(Err.Number, "afGetData(kensaku.asp) " & Err.Description & "：" & xSql, "Error", "GGF350")
			asHTMLComment(xSql)
			Call asErrorHTML(99)
			Exit Function
		Case SQL_DATA_NONE
		'検索データ無し
			asHTMLDEBUGComment(xSql)
			Call asErrorHTML(4)
			Exit Function
		End Select
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ６．店舗マスタからデータ取得
	If afIsHonbuUser() Then
		If apintFCZeeCnt > 0 Then
			xSql = "SELECT (CASE M_店舗.企業CD WHEN " & aplngKigyoCd & " THEN 0 ELSE M_店舗.企業CD END) AS 企業CD"
			xSql = xSql & ",M_店舗.店舗CD,店舗名称 FROM M_店舗"
			xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
			xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
			xSql = xSql & " WHERE ( FCｻﾞｰ企業CD=" & aplngKigyoCd
			xSql = xSql & " OR M_店舗.企業CD=" & aplngKigyoCd & " ) "
			xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
			xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
			xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrFromDate & "'"
			xSql = xSql & " ORDER BY 企業CD,店舗CD"
		Else
			xSql = "SELECT M_店舗.店舗CD,店舗名称 FROM M_店舗"
			xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
			xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
			xSql = xSql & " WHERE M_店舗.企業CD=" & aplngKigyoCd
			xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
			xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
			xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrFromDate & "'"
			xSql = xSql & " ORDER BY 店舗CD"
		End If
	Else
		'店舗ユーザ
		xSql = "SELECT M_店舗.店舗CD,店舗名称,M_店舗.業態CD,業態名称,M_店舗.地区CD,地区名称 FROM M_店舗"
		xSql = xSql & " LEFT JOIN M_業態 ON M_店舗.企業CD=M_業態.企業CD AND M_店舗.業態CD=M_業態.業態CD"
		xSql = xSql & " LEFT JOIN M_地区 ON M_店舗.企業CD=M_地区.企業CD AND M_店舗.地区CD=M_地区.地区CD"
		xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
		xSql = xSql & " WHERE M_店舗.企業CD=" & aplngKigyoCd
		xSql = xSql & " AND M_店舗.店舗CD = " & aplngTenpoCd
		xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrFromDate & "'"
	End If

	'検索データの取得
	'Call asHTMLDEBUGtextarea("店舗マスタ", xSql, 76, 5, False)
	apintTenpoResult = cfMkArraySearchData(xSql,apintTenpoCnt,apstrTenpoData,False)
	Select Case apintTenpoResult
	Case SQL_NG
	'エラー
		Call csOutputLogtxt(Err.Number, "afGetData(kensaku.asp) " & Err.Description & "：" & xSql, "Error", "GGF350")
		asHTMLComment(xSql)
		Call asErrorHTML(99)
		Exit Function
	Case SQL_DATA_NONE
	'検索データ無し
		asHTMLDEBUGComment(xSql)
		Call asErrorHTML(2)
		Exit Function
	End Select
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ７．部門マスタからデータ取得
	If apintFCZeeCnt > 0 Then
		xSql = "SELECT (CASE M_部門.企業CD WHEN " & aplngKigyoCd & " THEN 0 ELSE M_部門.企業CD END) AS 企業CD"
		xSql = xSql & ",LEFT('000'+CONVERT(VARCHAR,部門CD),4) + 部門名称,'(' + convert(varchar,部門CD) + ')' + 部門名称"
		xSql = xSql & " FROM M_部門"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & " (SELECT 企業CD,店舗CD FROM M_店舗"
		xSql = xSql & " WHERE FCｻﾞｰ企業CD=" & aplngKigyoCd
		xSql = xSql & " OR 企業CD=" & aplngKigyoCd
		xSql = xSql & " GROUP BY 企業CD,店舗CD" 
		xSql = xSql & ") AS W_店舗" 
		xSql = xSql & " ON W_店舗.企業CD=M_部門.企業CD AND W_店舗.店舗CD=M_部門.店舗CD" 
		xSql = xSql & " GROUP BY M_部門.企業CD,部門CD,部門名称"
		xSql = xSql & " ORDER BY 企業CD,部門CD"
	Else
		xSql = "SELECT LEFT('000'+CONVERT(VARCHAR,部門CD),4) + 部門名称,'(' + convert(varchar,部門CD) + ')' + 部門名称"
		xSql = xSql & " FROM M_部門"
		xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
		If afIsTenpoUser() Then
			xSql = xSql & " AND 店舗CD = " & aplngTenpoCd
		End If
		xSql = xSql & " GROUP BY 部門CD,部門名称"
		xSql = xSql & " ORDER BY 部門CD"
	End If
	'検索データの取得
	'Call asHTMLDEBUGtextarea("部門マスタ", xSql, 76, 7, False)
	apintBumonResult = cfMkArraySearchData(xSql,apintBumonCnt,apstrBumonData,False)
	Select Case apintBumonResult
	Case SQL_NG
	'エラー
		Call csOutputLogtxt(Err.Number, "afGetData(kensaku.asp) " & Err.Description & "：" & xSql, "Error", "GGF350")
		asHTMLComment(xSql)
		Call asErrorHTML(99)
		Exit Function
	Case SQL_DATA_NONE
	'検索データ無し
	End Select
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ８．分類マスタからデータ取得
	If apintFCZeeCnt > 0 Then
		xSql = "SELECT (CASE 企業CD WHEN " & aplngKigyoCd & " THEN 0 ELSE 企業CD END) AS 企業CD"
		xSql = xSql & ",大分類CD,大分類名称 FROM M_大分類"
		xSql = xSql & " WHERE 企業CD IN (" & xstrKigyoList & ")"
		xSql = xSql & " ORDER BY 1,2,3"
	Else
		xSql = "SELECT 大分類CD,大分類名称 FROM M_大分類"
		xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
		xSql = xSql & " ORDER BY 1,2"
	End If
	'検索データの取得
	'Call asHTMLDEBUGtextarea("分類マスタ", xSql, 76, 10, True)
	apintDBunruiResult = cfMkArraySearchData(xSql,apintDBunruiCnt,apstrDBunruiData,False)
	Select Case apintDBunruiResult
	Case SQL_NG
	'エラー
		Call csOutputLogtxt(Err.Number, "afGetData(kensaku.asp) " & Err.Description & "：" & xSql, "Error", "GGF350")
		asHTMLComment(xSql)
		Call asErrorHTML(99)
		Exit Function
	Case SQL_DATA_NONE
	'検索データ無し
		asHTMLDEBUGComment(xSql)
		Call asErrorHTML(6)
		Exit Function
	End Select
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９　ダウンロードパターン取得
	xSql = "select 企業CD, 更新ﾕｰｻﾞID, ﾊﾟﾀｰﾝID, ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & ", 集計_企業, 集計_地区, 集計_業態, 集計_店舗, 集計_部門 "
	xSql = xSql & ", 集計_大分類, 集計_中分類 ,集計_食材 "
	xSql = xSql & " from M_在庫実績集計ﾊﾟﾀｰﾝ管理 "
	xSql = xSql & " where 企業CD = " & aplngKigyoCd
	xSql = xSql & " and 更新ﾕｰｻﾞID = '" & Session("LogonID") & "' "
	xSql = xSql & " order by ﾊﾟﾀｰﾝ名称 "
	apintDLSyukeiResult = cfMkArraySearchData(xSql, apintDLSyukeiCnt, apstrDLSyukeiData, false)
	Select Case apintDLSyukeiResult
		Case SQL_SUCCESS
			apintDLSyukeiCnt = apintDLSyukeiCnt - 1
		Case SQL_DATA_NONE
			' ダウンロードパターンの登録が無い場合
			Redim Preserve apstrDLSyukeiData(16, 0)
			apintDLSyukeiCnt = -1
		Case SQL_NG
			Call csOutputLogtxt(Err.Number, "afGetData(kensaku.asp) " & Err.Description & "：" & xSql, "Error", "GGF350")
			Call asErrorHTML(99)
			Exit Function
	End Select
	If apintFCZeeCnt > 0 Then
		'@@@@@@@@@@@@@@@@@@@@@@@@@@ １０．JavaScriptコード生成
		'地区データ用JavaScript配列生成
		call asMakeJavaScriptArray("valChiku","txtChiku","cntChiku", _
				xTempFCZee,apstrChikuData,apstrChikuResult,xTempintFCZeeCnt)
		'業態データ用JavaScript配列生成
		call asMakeJavaScriptArray("valGyotai","txtGyotai","cntGyotai", _
				xTempFCZee,apstrGyotaiData,apintGyotaiResult,xTempintFCZeeCnt)
		'店舗データ用JavaScript配列生成
		call asMakeJavaScriptArray("valTenpo","txtTenpo","cntTenpo", _
				xTempFCZee,apstrTenpoData,apintTenpoResult,xTempintFCZeeCnt)
		'部門データ用JavaScript配列生成
		call asMakeJavaScriptArray("valBumon","txtBumon","cntBumon", _
				xTempFCZee,apstrBumonData,apintBumonResult,xTempintFCZeeCnt)
		'分類データ用JavaScript配列生成
		call asMakeJavaScriptArray("valDBunrui","txtDBunrui","cntDBunrui", _
				xTempFCZee,apstrDBunruiData,apintDBunruiResult,xTempintFCZeeCnt)
		'JavaScript関数csChgSecondListValue生成
		Call csChgSecondListValue
	End If
	
	afGetData = true
		
End Function


Sub asMakeJavaScriptArray(apValueNm,apTextNm,apCountNm,asstrFirstTblNm(),asstrSecondTblNm(),apintResultFlg,apintFirstRecCnt)
'************************************************************************
'*  関数名      : Sub asMakeJavaScriptArray()
'*  版数        : 001
'*  機能概要    : JavaScript配列生成用サブルーチン
'************************************************************************
On Error Resume Next
	cgstrSecondValueNm	= apValueNm						'リストボックスVALUE JavaScript格納配列名
	cgstrSecondTextNm = apTextNm						'リストボックスTEXT JavaScript格納配列名
	cgstrSecondCountNm	= apCountNm						'リストカウント JavaScript格納配列名
	call csMoveArray(asstrFirstTblNm,cgintFirst)		'配列セット（第１コンボボックス用：企業）
	call csMoveArray(asstrSecondTblNm,cgintSecond)		'配列セット(第２コンボボックス)
	call csMakeSecondArray(apintResultFlg,apintFirstRecCnt,0,0,1,2)	'JavaScript配列セット
	Err.Clear
End Sub


Sub asMakeHTML()
'************************************************************************
'*  関数名      : Sub asMakeHTML()
'*  版数        : 001
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/11/24 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xYear_F
Dim xMonth_F
Dim xDay_F
Dim xYear_T
Dim xMonth_T
Dim xDay_T
Dim shiboriRow

Dim xIdx
Dim xDisabled

	xYear_F  = cint(DatePart("yyyy",apstrFromDate))
	xMonth_F = cint(DatePart("m",apstrFromDate))
	xDay_F   = cint(DatePart("d",apstrFromDate))

	xYear_T  = cint(DatePart("yyyy",apstrToDate))
	xMonth_T = cint(DatePart("m",apstrToDate))
	xDay_T   = cint(DatePart("d",apstrToDate))

	xDisabled = ""
	If CStr(Session("ComType")) = "1" Then
		' 管理者の場合DLﾊﾟﾀｰﾝ選択、DLﾊﾟﾀｰﾝ削除は不可
		xDisabled = "disabled"
	End If
%>
<script Language="JavaScript">
<!--
//曜日名表示
function afGetDateFrom()
{
	frmKensaku.hidFromDate.value=frmKensaku.selFromYear.value + "/" + frmKensaku.selFromMonth.value;
	return true;
}

function afGetDateTo()
{
	frmKensaku.hidToDate.value=frmKensaku.selToYear.value + "/" + frmKensaku.selToMonth.value;
	return true;
}
<%
	If apintFCZeeCnt > 0 Then
%>
// FCジー企業変更
function ajChgZeeKigyoCd(xIdxFcZee)
{
	csChgSecondListValue(frmKensaku.selChiku,xIdxFcZee,null,true,true,valChiku,txtChiku,cntChiku)
	csChgSecondListValue(frmKensaku.selGyotai,xIdxFcZee,null,true,true,valGyotai,txtGyotai,cntGyotai)
	csChgSecondListValue(frmKensaku.selTenpo,xIdxFcZee,null,true,true,valTenpo,txtTenpo,cntTenpo)
	csChgSecondListValue(frmKensaku.selBumon,xIdxFcZee,null,true,true,valBumon,txtBumon,cntBumon)
	csChgSecondListValue(frmKensaku.selDBunrui,xIdxFcZee,null,true,true,valDBunrui,txtDBunrui,cntDBunrui)
	frmKensaku.selChiku[0].selected = true
	frmKensaku.selGyotai[0].selected = true
	frmKensaku.selTenpo[0].selected = true
	frmKensaku.selBumon[0].selected = true
	frmKensaku.selDBunrui[0].selected = true
}
<%
	End If
%>
function ajSubmit()
{
	if (afTaishobiChk()==false){
		return false;
	}
	frmKensaku.submit();
}
//対象日チェック(プレビューボタン押下時)
function afTaishobiChk()
{
	//大小比較チェック
	<% csDatecompare "document.frmKensaku.selFromYear","document.frmKensaku.selFromMonth","document.frmKensaku.selFromMonth","document.frmKensaku.selToYear","document.frmKensaku.selToMonth","document.frmKensaku.selToMonth" %>
	//SQL不正文字を削除する
	<% csChkSQL "document.frmKensaku.txtSyokuFrom" %>
	<% csChkSQL "document.frmKensaku.txtSyokuTo" %>
	<% csChkSQL "document.frmKensaku.txtSyokuNm" %>
	return true;
}

// 初期化処理
function afInitialize()
{
	afGetDateFrom();
	afGetDateTo();
<%
	If apintFCZeeCnt > 0 Then
		Response.Write vbTab & "ajChgZeeKigyoCd(0);"
	End If
%>
}

// リセットボタン押下時の処理処理
function afReset()
{
	frmKensaku.reset();
	afInitialize();
}

var DeleteWindow;
// ダウンロードパターン削除画面ポップアップ呼出
function afPopupDelWindow() {

	// ダウンロードパターン削除画面をポップアップ呼出
	DeleteWindow = window.open("", "DeleteWindow", "width=450px,height=500px,toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
	frmDeleteWindow.hidPopKigyoCd.value = <%= aplngKigyoCd %>;
	frmDeleteWindow.hidPopUserId.value = "<%= Session("LogonID") %>";
	frmDeleteWindow.submit();
}
// ポップアップウィンドウクローズ
function afCloseWindow() {
	if(DeleteWindow == null) {
		return true;
	} else {
		DeleteWindow.close();
	}
}

// ダウンロードパターンリストボックス変更
function afChangeSyukeiTani(apValue) {
	if(apValue == 0) {
		// 企業
		frmKensaku.chkSoshikiK.value = 1;
		frmKensaku.chkSoshikiK.checked = false;
		// 地区
		frmKensaku.chkSoshikiC.value = 1;
		frmKensaku.chkSoshikiC.checked = false;
		// 業態
		frmKensaku.chkSoshikiG.value = 1;
		frmKensaku.chkSoshikiG.checked = false;
		// 店舗
		frmKensaku.chkSoshikiT.value = 1;
		frmKensaku.chkSoshikiT.checked = false;
		// 部門
		frmKensaku.chkSoshikiB.value = 1;
		frmKensaku.chkSoshikiB.checked = false;
		// 大分類
		frmKensaku.chkSyokuzaiD.value = 1;
		frmKensaku.chkSyokuzaiD.checked = false;
		// 中分類
		frmKensaku.chkSyokuzaiC.value = 1;
		frmKensaku.chkSyokuzaiC.checked = false;
		// 食材
		frmKensaku.chkSyokuzaiS.value = 1;
		frmKensaku.chkSyokuzaiS.checked = false;
	} else {
<%		Dim xIndex %>
<%		For xIndex = 0 To apintDLSyukeiCnt %>
			if(Number(frmKensaku.selDLPattern[apValue].value.substr(0, 3)) == <%= CLng(apstrDLSyukeiData(2, xIndex)) %>) {
				// 企業
				if(<%= apstrDLSyukeiData(4, xIndex)%> == 1) {
					frmKensaku.chkSoshikiK.value = 0;
					frmKensaku.chkSoshikiK.checked = true;
				} else {
					frmKensaku.chkSoshikiK.value = 1;
					frmKensaku.chkSoshikiK.checked = false;
				}
				// 地区
				if(<%= apstrDLSyukeiData(5, xIndex)%> == 1) {
					frmKensaku.chkSoshikiC.value = 0;
					frmKensaku.chkSoshikiC.checked = true;
				} else {
					frmKensaku.chkSoshikiC.value = 1;
					frmKensaku.chkSoshikiC.checked = false;
				}
				// 業態
				if(<%= apstrDLSyukeiData(6, xIndex)%> == 1) {
					frmKensaku.chkSoshikiG.value = 0;
					frmKensaku.chkSoshikiG.checked = true;
				} else {
					frmKensaku.chkSoshikiG.value = 1;
					frmKensaku.chkSoshikiG.checked = false;
				}
				// 店舗
				if(<%= apstrDLSyukeiData(7, xIndex)%> == 1) {
					frmKensaku.chkSoshikiT.value = 0;
					frmKensaku.chkSoshikiT.checked = true;
				} else {
					frmKensaku.chkSoshikiT.value = 1;
					frmKensaku.chkSoshikiT.checked = false;
				}
				// 部門
				if(<%= apstrDLSyukeiData(8, xIndex)%> == 1) {
					frmKensaku.chkSoshikiB.value = 0;
					frmKensaku.chkSoshikiB.checked = true;
				} else {
					frmKensaku.chkSoshikiB.value = 1;
					frmKensaku.chkSoshikiB.checked = false;
				}
				// 大分類
				if(<%= apstrDLSyukeiData(9, xIndex)%> == 1) {
					frmKensaku.chkSyokuzaiD.value = 0;
					frmKensaku.chkSyokuzaiD.checked = true;
				} else {
					frmKensaku.chkSyokuzaiD.value = 1;
					frmKensaku.chkSyokuzaiD.checked = false;
				}
				// 中分類
				if(<%= apstrDLSyukeiData(10, xIndex)%> == 1) {
					frmKensaku.chkSyokuzaiC.value = 0;
					frmKensaku.chkSyokuzaiC.checked = true;
				} else {
					frmKensaku.chkSyokuzaiC.value = 1;
					frmKensaku.chkSyokuzaiC.checked = false;
				}
				// 食材
				if(<%= apstrDLSyukeiData(11, xIndex)%> == 1) {
					frmKensaku.chkSyokuzaiS.value = 0;
					frmKensaku.chkSyokuzaiS.checked = true;
				} else {
					frmKensaku.chkSyokuzaiS.value = 1;
					frmKensaku.chkSyokuzaiS.checked = false;
				}
			}
<%		Next %>
	}
}
var subWin;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk(){
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}

<%If apintFCZeeCnt > 0 Then%>
//店舗検索ボタン押下時処理
function asOnClickSearchTenpo(vZerKigyoCd, vKitenbi)
{
	asWindowChk();
	
	var jKigyouCd = frmKensaku.selKigyo.options[frmKensaku.selKigyo.selectedIndex].value
	if (jKigyouCd == 0) {
		jKigyouCd = ''
	}
	csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo', vZerKigyoCd, vKitenbi, 9, 2, jKigyouCd, undefined, 4)
}
function ajDisabledbtn(xSelect)
{
	if(xSelect==0){
		frmKensaku.btnSerch.disabled=true;
	}else{
		frmKensaku.btnSerch.disabled=false;
	}
}
<%else%>
//店舗検索ボタン押下時処理
function asOnClickSearchTenpo(vKigyoCd, vKitenbi)
{	
	asWindowChk();
	
	csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo', vKigyoCd, vKitenbi, 9, 0, 0, undefined, 4);
}
<%end if%>
-->

</script>
<body onload="afInitialize();frmReload.submit();" onunload="afCloseWindow();">
	<!---->
	<form action="meisai.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraDL">
	<!--検索条件-->
	<table WIDTH="<% = TABLE_WIDTH %>" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" BORDERCOLOR="<% = GG_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = GG_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = GG_TABLE_BORDERCOLORLIGHT %>">
	<colgroup BGCOLOR="<% =BGCOLOR_TABLE_GTITLE %>" ALIGN="center" WIDTH="3%"></colgroup>
	<colgroup BGCOLOR="<% =GG_TABLE_TITLE %>" WIDTH="13%"></colgroup>
	<colgroup BGCOLOR="<% =GG_TABLE_FIELD %>"></colgroup>
	<colgroup BGCOLOR="<% =GG_TABLE_TITLE %>"></colgroup>
	<colgroup></colgroup>
	<colgroup BGCOLOR="<% =GG_TABLE_FIELD %>"></colgroup>
	<!--☆☆☆☆☆集計単位☆☆☆☆☆-->
	<tr height="22px">
		<td rowspan="4" BGCOLOR="<% =BGCOLOR_TABLE_GTITLE %>" ALIGN="center" WIDTH="3%">
			<font color="white">集計単位</font>
		</td>
		<td nowrap bgcolor="<%= GG_TABLE_TITLE %>" width="13%" align="center">
			<font color="white">DLパターン</font>
		</td>
		<td nowrap colspan="2" bgcolor="<% =GG_TABLE_FIELD %>">
			<select name="selDLPattern" style="width:90%" onchange="afChangeSyukeiTani(this.selectedIndex);" <%= xDisabled %>>
				<option value="000" selected>選択なし</option>
<%	For xIdx = 0 To apintDLSyukeiCnt %>
				<option value="<%= right("000" & apstrDLSyukeiData(2, xIdx), 3) & apstrDLSyukeiData(3, xIdx) %>"><%= apstrDLSyukeiData(3, xIdx) %></option>
<%	Next %>
			</select>
		</td>
	</tr>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =GG_TABLE_TITLE %>" WIDTH="13%" align="center">
			<font color="white">組織</font>
		</td>
		<td nowrap colspan="2" BGCOLOR="<% =GG_TABLE_FIELD %>">
			<input type="checkbox" name="chkSoshikiK" value="1">企業
			<input type="checkbox" name="chkSoshikiC" value="1">地区
			<input type="checkbox" name="chkSoshikiG" value="1">業態
			<input type="checkbox" name="chkSoshikiT" value="1">店舗
			<input type="checkbox" name="chkSoshikiB" value="1">部門
		</td>
	</tr>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =GG_TABLE_TITLE %>" align="center">
			<font color="white">食材</font>
		</td>
		<td nowrap colspan="2" BGCOLOR="<% =GG_TABLE_FIELD %>">
			<input type="checkbox" name="chkSyokuzaiD" value="1">大分類
			<input type="checkbox" name="chkSyokuzaiC" value="1">中分類
			<input type="checkbox" name="chkSyokuzaiS" value="1">食材
		</td>
	</tr>
	<tr height="22px">
		<td colspan="3" BGCOLOR="white" align="left">
			&nbsp;上記設定は集計項目の選択支援です。ダウンロード項目を初期段階で絞り込みます。<br>
			&nbsp;｢項目表示≫｣を押した後も集計単位を変更することができます。
		</td>
	</tr>
	<!--☆☆☆☆☆絞込条件☆☆☆☆☆-->
	<tr width="22px">
<%
	If apintFCZeeCnt > 0 Then
		shiboriRow = 10
	Else
		shiboriRow = 9
	End If
%>	
		<td rowspan="<%=shiboriRow%>" BGCOLOR="<% =BGCOLOR_TABLE_GTITLE %>" ALIGN="center" WIDTH="3%">
			<font color="white">絞込み条件</font>
		</td>
		<td BGCOLOR="<% =GG_TABLE_TITLE %>" WIDTH="10%" align="center">
			<font color="white" id="idDate">年月</font>
		</td>
		<td nowrap colspan="2" BGCOLOR="<% =GG_TABLE_FIELD %>">
			<!--年From-->
			<select size="1" name="selFromYear" style="HEIGHT: 20px; WIDTH: 55px" onchange="afGetDateFrom()">
<%
	For xIdx = xYear_F-2 To xYear_F
		Response.Write vbTab & vbTab & vbTab & vbTab
		If CInt(xIdx) = CInt(xYear_F) Then
			Response.Write "<option value=""" & xIdx & """ selected>" & xIdx & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & xIdx & """>" & xIdx & "</option>" & vbCRLF
		End If
	Next
%>			</select>年
			<!--月From-->
			<select size="1" name="selFromMonth" style="HEIGHT: 20px; WIDTH: 40px" onchange="afGetDateFrom()">
<%
	For xIdx = 1 To 12
		Response.Write vbTab & vbTab & vbTab & vbTab
		If CInt(xIdx) = CInt(xMonth_F) Then
			Response.Write "<option value=""" & cfZeroFmt(xIdx,2) & """ selected>" & xIdx & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & cfZeroFmt(xIdx,2) & """>" & xIdx & "</option>" & vbCRLF
		End If
	Next
%>			</select>月　～
			<!--年To-->
			<select size="1" name="selToYear" style="HEIGHT: 20px; WIDTH: 55px" onchange="afGetDateTo()">
<%
	For xIdx = xYear_T-2 To xYear_T
		Response.Write vbTab & vbTab & vbTab & vbTab
		If CInt(xIdx) = CInt(xYear_T) Then
			Response.Write "<option value=""" & xIdx & """ selected>" & xIdx & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & xIdx & """>" & xIdx & "</option>" & vbCRLF
		End If
	Next
%>			</select>年
			<!--月To-->
			<select size="1" name="selToMonth" style="HEIGHT: 20px; WIDTH: 40px" onchange="afGetDateTo()">
<%
	For xIdx = 1 To 12
		Response.Write vbTab & vbTab & vbTab & vbTab
		If CInt(xIdx) = CInt(xMonth_T) Then
			Response.Write "<option value=""" & cfZeroFmt(xIdx,2) & """ selected>" & xIdx & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & cfZeroFmt(xIdx,2) & """>" & xIdx & "</option>" & vbCRLF
		End If
	Next
%>			</select>月
		</td>
	</tr>
<%
	If apintFCZeeCnt > 0 Then
%>	<tr height="22px">
		<td nowrap BGCOLOR="<% =GG_TABLE_TITLE %>" align="center">
			<font color="white">企業(E)</font></td>
		<td nowrap colspan="2" BGCOLOR="<% =GG_TABLE_FIELD %>">
			<select name="selKigyo" style="width:100%" onchange="ajDisabledbtn(this.selectedIndex),ajChgZeeKigyoCd(this.selectedIndex)">
<%
		Call csMakeList2(apstrFCZeeData,0,1,"NOSELECT",True,aplngKigyoCd,apintFCZeeCnt,4)
%>			</select>
		</td>
	</tr>
<%
	Else
		'敢えて企業CD=aplngKigyoCd=Session("wk_ComCD")を渡さない
%>	<input type="hidden" name="selKigyo" value="">
<%
	End If
%>	<tr height="22px">
		<td nowrap BGCOLOR="<% =GG_TABLE_TITLE %>" align="center">
			<font color="white">地区</font></td>
		<td nowrap colspan="2" BGCOLOR="<% =GG_TABLE_FIELD %>">
<%
	If afIsHonbuUser() Then
%>			<select name="selChiku" size="3" style="width:100%" multiple>
<%
		If apintFCZeeCnt = 0 Then
			Call csMakeList2(apstrChikuData,0,1,"NOSELECT",True,NULL,apintChikuCnt,4)
		End If
%>			</select>
<%
	Else
%>			<input type="hidden" name="selChiku" value="<%=apstrTenpoData(4,0)%>">&nbsp;<%=apstrTenpoData(5,0)%>
<%
	End If
%>		</td>
	</tr>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =GG_TABLE_TITLE %>" WIDTH="10%" align="center">
			<font color="white">業態</font>
		</td>
		<td nowrap colspan="2" BGCOLOR="<% =GG_TABLE_FIELD %>">
<%
	If afIsHonbuUser() Then
%>			<select name="selGyotai" size="3" style="width:100%" multiple>
<%
		If apintFCZeeCnt = 0 Then
			Call csMakeList2(apstrGyotaiData,0,1,"NOSELECT",True,NULL,apintGyotaiCnt,4)
		End If
%>			</select>
<%
	Else
%>			<input type="hidden" name="selGyotai" value="<%=apstrTenpoData(2,0)%>">&nbsp;<%=apstrTenpoData(3,0)%>
<%
	End If
%>		</td>
	</tr>	
	<tr height="22px">
		<td nowrap BGCOLOR="<% =GG_TABLE_TITLE %>" align="center">
			<font color="white">店舗</font>
<%
	If afIsHonbuUser() Then
%>
			<br>
			<%If apintFCZeeCnt = 0 Then%>
				<%'▼通常版▼%>
				<input type="button" value="店舗検索" name="btnSerch" onclick="asOnClickSearchTenpo(<%=aplngKigyoCd%>,'<%=apstrFromDate%>');">
			<%else%>
				<%'▼Fc版▼%>
				<input type="button" value="店舗検索" name="btnSerch" onclick="asOnClickSearchTenpo(<%=aplngKigyoCd%>,'<%=apstrFromDate%>');" disabled>
			<%end if%>
<%
	End If
%>		
		</td>
		<td nowrap colspan="2" BGCOLOR="<% =GG_TABLE_FIELD %>">
<%
	If afIsHonbuUser() Then
%>			<select name="selTenpo" size="3" style="width:100%" multiple>
<%
		If apintFCZeeCnt = 0 Then
			Call csMakeList2(apstrTenpoData,0,1,"NOSELECT",True,NULL,apintTenpoCnt,4)
		End If
%>			</select>
<%
	Else
%>			<input type="hidden" name="selTenpo" value="<%=apstrTenpoData(0,0)%>">&nbsp;<%=apstrTenpoData(1,0)%>
<%
	End If
%>		</td>
	</tr>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =GG_TABLE_TITLE %>" align="center">
			<font color="white">部門</font>
		</td>
		<td nowrap colspan="2" BGCOLOR="<% =GG_TABLE_FIELD %>">
			<select name="selBumon" size="3" style="width:100%" multiple>
<%
		If apintFCZeeCnt = 0 Then
			Call csMakeList2(apstrBumonData,0,1,"NOSELECT",True,NULL,apintBumonCnt,4)
		End If
%>			</select>
		</td>
	</tr>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =GG_TABLE_TITLE %>" align="center">
			<font color="white">大分類</font></td>
		<td nowrap colspan="2" BGCOLOR="<% =GG_TABLE_FIELD %>">
			<select name="selDBunrui" size="3" style="width:100%" multiple>
<%
		If apintFCZeeCnt = 0 Then
			Call csMakeList2(apstrDBunruiData,0,1,"NOSELECT",True,NULL,apintDBunruiCnt,4)
		End If
%>			</select>
		</td>
	</tr>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =GG_TABLE_TITLE %>" align="center">
			<font color="white">食材ｺｰﾄﾞ</font>
		</td>
		<td nowrap colspan="2" BGCOLOR="<% =GG_TABLE_FIELD %>">
			<input type="text" name="txtSyokuFrom" style="width:130px" maxlength="13">～
			<input type="text" name="txtSyokuTo" style="width:130px" maxlength="13">
		</td>
	</tr>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =GG_TABLE_TITLE %>" align="center">
			<font color="white">食材名</font>
		</td>
		<td nowrap colspan="2" BGCOLOR="<% =GG_TABLE_FIELD %>">
			＊<input type="text" name="txtSyokuNm" style="width:250px" maxlength="50">＊
		</td>
	</tr>
	<tr height="22px">
		<td colspan="3" BGCOLOR="white" align="left">
			&nbsp;上記絞込条件はダウンロード項目選択後も変更することができます。
		</td>
	</tr>
	</table>
	<center>
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="hidToDate">
		<input type="hidden" name="hidFromDate">
		<input type="button" name="btnDelDLPattern" value="DLﾊﾟﾀｰﾝ削除" style="width:120px" onclick="afPopupDelWindow();" <%= xDisabled %>>
		<input type="button" name="btnReset" value="リセット" style="width:120px" onclick="afReset();idDate.innerText='年月';">
		<input type="button" name="btnSubmit" value="項目選択≫" style="width:120px" onclick="ajSubmit();">
	</center>
</form>
	<form action="popdelete.asp" method="post" name="frmDeleteWindow" target="DeleteWindow">
		<input type="hidden" name="hidPopKigyoCd">
		<input type="hidden" name="hidPopUserId">
	</form>
	<form action="../null.asp" method="post" name="frmReload" onsubmit="return false;" target="fraDL">
	</form>
</body>

</html>
<%
call csOpenTenpoSubWinS_multiChk()
End Sub
%>


<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名      : asErrorHTML()
'*  版数        : 001
'*  機能概要    : エラーHTML文作成
'*  引数        : pErr:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/11/24 Ver 001 版数を001とする  by Seike
'************************************************************************
	If afIsDebug() Then
		Call asDisplayMsg(pErr)
		Exit Sub
	End If
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = pErr %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub

Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成（gsf170では開発時のみ使用）
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/09/14 Ver 6.9.14 FC対応＆店舗利用対応  by T.Yoshimura
'************************************************************************
Dim apstrMsg

	apstrMsg = afGetMessage(apintMsgCd)
	
%>
<body>
	<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td NOWRAP ALIGN="center">
			<font color="red"><strong><%=apstrMsg%></strong></font><!--<%=apintMsgCd%>-->
		</td>
	</tr>
	</table>
</body>
<!-- <% =Err.Number %> : <% =Err.Description %> -->
</html>
<%
End Sub
%>
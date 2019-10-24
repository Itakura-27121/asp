<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="./apcommon.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名	: kensaku.asp
'*  機能概要	: 検索条件を表示
'*  備考		:
'*  更新履歴	: 2004/09/30 Rev 4.9.30 新規登録 by やまむら
'*				: 2004/11/09 Rev 4.11.9 処理ステータス見直し by やまむら
'*				: 2006/09/14 Ver 6.9.14 FC対応＆店舗利用対応  by T.Yoshimura
'*				: 2007/04/03 Rev 7.4.4 DLパターン機能追加 by 安倍
'*				: 2011/01/12 Ver 11.1.12 年始に仕入日に本日年が指定できないバグ修正 by M.Iiduka
'*				: 2011/02/09 Rev 11.2.9 消費税項目追加対応 by 鈴木
'*				: 2011/03/17 Rev 11.3.17 SVR対応 by 樋野
'*				: Rev 12.5.31 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村 
'*				: 2013/01/29 Ver 13.1.29 納品先追加対応(広島駅弁当) by 渡邉
'************************************************************************
	'定数定義
	Const TABLE_WIDTH = "550px"
	Const BGCOLOR_TABLE_GTITLE = "Indigo"

	'変数定義
	Dim aplngKigyoCd			'所属企業コード
	Dim aplngUserId				'ユーザーコード
	Dim aplngTenpoCd			'所属店舗コード
	Dim apintComType			'ComType(ログイン情報 3:本部,4:店舗)
	Dim apstrFCZeeData()		'検索結果(FCジー企業)データ
	Dim apintFCZeeCnt			'検索結果(FCジー企業)データ
	Dim apstrChikuData()		'検索結果(地区)データ
	Dim apintChikuCnt			'検索結果(地区)データ
	Dim apstrChikuResult		'検索結果(地区)データ
	Dim apstrGyotaiData()		'検索結果(業態)データ
	Dim apintGyotaiCnt			'検索結果(業態)データ
	Dim apintGyotaiResult		'検索結果(業態)データ
	Dim apstrTenpoData()		'検索結果(店舗)データ
	Dim apintTenpoCnt			'検索結果(店舗)データ
	Dim apintTenpoResult		'検索結果(店舗)データ
	Dim apstrBumonData()		'検索結果(部門)データ
	Dim apintBumonCnt			'検索結果(部門)データ
	Dim apintBumonResult		'検索結果(部門)データ
	Dim apstrShireData()		'検索結果(仕入先)データ
	Dim apintShireCnt			'検索結果(仕入先)データ
	Dim apintShireResult		'検索結果(仕入先)データ
	Dim apstrKamokuData()		'検索結果(科目)データ
	Dim apintKamokuCnt			'検索結果(科目)データ
	Dim apintKamokuResult		'検索結果(科目)データ
	Dim apstrDBunruiData()		'検索結果(大分類)データ
	Dim apintDBunruiCnt			'検索結果(大分類)データ
	Dim apintDBunruiResult		'検索結果(大分類)データ
	Dim apstrDLSyukeiData()		'検索結果(DL集計ﾟﾀｰﾝ)
	Dim apintDLSyukeiCnt		'検索結果(DL集計ﾟﾀｰﾝ) 件数
	Dim apintDLSyukeiResult		'検索結果(DL集計ﾟﾀｰﾝ) 検索結果
	Dim apstrFromDate
	Dim apstrToDate

	Dim apstrKitenbi			'基点日
	Dim aparrTenpoDataTbl()
    Dim apintTenpoDataCnt
    Dim apstrTenpoDataCsv			'全店舗ｺｰﾄﾞ格納文字列
    Dim apstrKigyoDataCsv			'SVR企業ｺｰﾄﾞ格納文字列
    
	Dim apstrLblShiireDate		'仕入日ラベル

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<title>仕入実績ダウンロード</title>
</head>
<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
	'主処理
	Call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  関数名		: Sub asMain()
'*  機能概要	: メイン処理
'*  引数		: 無し
'*  備考		:
'*  更新履歴    : 2004/09/29 Ver 001 版数を001とする  by 山村
'*				: 2006/09/14 Ver 6.9.14 FC対応＆店舗利用対応  by T.Yoshimura
'************************************************************************
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'Session変数取得
	aplngKigyoCd = Session("wk_ComCD")
	aplngTenpoCd = Session("wk_BrcCD")
	apintComType = Session("wk_ComType")
	aplngUserId  = Session("LogonId")
	
	'DB接続
	If Not(cfConnectDatabase) Then
		Call asErrorHTML(99)
		Exit Sub
	End If
	
	'企業,店舗データ取得
	If Not(afGetData()) Then
		Exit Sub
	End If
	
	'HTML作成
	Call asMakeHTML
	
	'DB接続解除
	Call cfCloseDatabase
	
End Sub

Function afGetData()
'************************************************************************
'*  関数名		: Function afGetData()
'*  機能概要	: 検索条件のデータ取得
'*  引数		: 無し
'*  戻り値		: True:成功、False:失敗
'*  備考		: FCジー企業データ,地区マスタデータ,業態マスタデータ
'*				: 店舗マスタデータ,部門マスタデータ,科目マスタデータ
'*				: 仕入先マスタデータ,分類マスタデータを取得するが、
'*				: 本部ユーザ（Zee企業あり）か、
'*				: 本部ユーザ（Zee企業なし）か、
'*				: 店舗ユーザのいずれなのかによって、取得データが一部異なる。
'*  更新履歴    : 2004/09/29 Ver 001 版数を001とする  by 山村
'*				: 2006/09/14 Ver 6.9.14 FC対応＆店舗利用対応  by T.Yoshimura
'*				: 2011/03/17 Ver 10.3.17 SVF対応  by 樋野
'*				: Rev 12.5.31 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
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
		Call csOutputLogtxt(Err.Number, "afGetData(kensaku.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
		asHTMLDEBUGComment(xSql)
		Call asErrorHTML(1)
		Exit Function
	Case SQL_NG
		Call csOutputLogtxt(Err.Number, "afGetData(kensaku.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
		asHTMLComment(xSql)
		Call asErrorHTML(99)
		Exit Function
	End Select
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．仕入日(From,To)初期値の取得
	apstrToDate=Format(now,"yyyy/mm/dd")
	Call csGetGetudo(apstrToDate,xKigyoData(0,0),xKigyoData(1,0),xMonth)
	Call csGetGetudoDate(xMonth,xKigyoData(0,0),xKigyoData(1,0),apstrFromDate,xTemp)


	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ６．店舗マスタからデータ取得
	SELECT CASE SESSION("PROCID")
	CASE "GSF173"	
		If (afGetTenpo = False) Then
			Call asErrorHTML
			Exit Function
		End If
	CASE "GSF170"
		If afIsHonbuUser() Then
			xSql = "SELECT M_店舗.店舗CD,店舗名称 FROM M_店舗"
			xSql = xSql & " LEFT JOIN M_企業修正"
			xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
			xSql = xSql & " LEFT JOIN M_店舗詳細"
			xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
			xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
			xSql = xSql & " WHERE M_店舗.企業CD=" & aplngKigyoCd
			xSql = xSql & " AND CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99'"
			xSql = xSql & "     THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
			xSql = xSql & "     ELSE '9999/99/99'"
			xSql = xSql & "     END >= '" & apstrFromDate & "'"
			xSql = xSql & " ORDER BY M_店舗.店舗CD"
		Else
			'店舗ユーザ
			xSql = "SELECT M_店舗.店舗CD,店舗名称,M_店舗.業態CD,業態名称,M_店舗.地区CD,地区名称 FROM M_店舗"
			xSql = xSql & " LEFT JOIN M_業態 ON M_店舗.企業CD=M_業態.企業CD AND M_店舗.業態CD=M_業態.業態CD"
			xSql = xSql & " LEFT JOIN M_地区 ON M_店舗.企業CD=M_地区.企業CD AND M_店舗.地区CD=M_地区.地区CD"
			xSql = xSql & " WHERE M_店舗.企業CD=" & aplngKigyoCd
			xSql = xSql & " AND M_店舗.店舗CD = " & aplngTenpoCd
		End If
		'Call csOutputLogtxt(Err.Number, "afGetData(kensaku.asp) " & Err.Description & "：" & xSql, "Debug", SESSION("PROCID"))
		'検索データの取得
		apintTenpoResult = cfMkArraySearchData(xSql,apintTenpoCnt,apstrTenpoData,False)
		Select Case apintTenpoResult
		Case SQL_NG
		'エラー
			Call csOutputLogtxt(Err.Number, "afGetData(kensaku.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
			asHTMLComment(xSql)
			Call asErrorHTML(99)
			Exit Function
		Case SQL_DATA_NONE
		'検索データ無し
			asHTMLDEBUGComment(xSql)
			Call asErrorHTML(2)
			Exit Function
		End Select
	CASE "GSF172"
	End Select
	
	
	'本部起動時のみFCジー企業、地区、業態データ取得
	If afIsHonbuUser() Then
		SELECT CASE SESSION("PROCID")
		Case "GSF170"
		Case "GSF172"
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
					Call csOutputLogtxt(Err.Number, "afGetData(kensaku.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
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
				
				'店舗データ選択
				If afIsHonbuUser() Then
					If apintFCZeeCnt > 0 Then
						xSql = "SELECT (CASE M_店舗.企業CD WHEN " & aplngKigyoCd & " THEN 0 ELSE M_店舗.企業CD END) AS 企業CD"
						xSql = xSql & ",M_店舗.店舗CD,店舗名称 FROM M_店舗"
						xSql = xSql & " LEFT JOIN M_企業修正"
						xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
						xSql = xSql & " LEFT JOIN M_店舗詳細"
						xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
						xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
						xSql = xSql & " WHERE (FCｻﾞｰ企業CD=" & aplngKigyoCd & " OR M_店舗.企業CD=" & aplngKigyoCd & ")"
						xSql = xSql & " AND CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99'"
						xSql = xSql & "     THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
						xSql = xSql & "     ELSE '9999/99/99'"
						xSql = xSql & "     END >= '" & apstrFromDate & "'"
						xSql = xSql & " ORDER BY M_店舗.企業CD,M_店舗.店舗CD"
					Else
						xSql = "SELECT M_店舗.店舗CD,店舗名称 FROM M_店舗"
						xSql = xSql & " LEFT JOIN M_企業修正"
						xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
						xSql = xSql & " LEFT JOIN M_店舗詳細"
						xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
						xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
						xSql = xSql & " WHERE M_店舗.企業CD=" & aplngKigyoCd
						xSql = xSql & " AND CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99'"
						xSql = xSql & "     THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
						xSql = xSql & "     ELSE '9999/99/99'"
						xSql = xSql & "     END >= '" & apstrFromDate & "'"
						xSql = xSql & " ORDER BY M_店舗.店舗CD"
					End If
				Else
					'店舗ユーザ
					xSql = "SELECT M_店舗.店舗CD,店舗名称,M_店舗.業態CD,業態名称,M_店舗.地区CD,地区名称 FROM M_店舗"
					xSql = xSql & " LEFT JOIN M_業態 ON M_店舗.企業CD=M_業態.企業CD AND M_店舗.業態CD=M_業態.業態CD"
					xSql = xSql & " LEFT JOIN M_地区 ON M_店舗.企業CD=M_地区.企業CD AND M_店舗.地区CD=M_地区.地区CD"
					xSql = xSql & " WHERE M_店舗.企業CD=" & aplngKigyoCd
					xSql = xSql & " AND M_店舗.店舗CD = " & aplngTenpoCd
				End If
				'Call csOutputLogtxt(Err.Number, "afGetData(kensaku.asp) " & Err.Description & "：" & xSql, "Debug", SESSION("PROCID"))
				'検索データの取得
				apintTenpoResult = cfMkArraySearchData(xSql,apintTenpoCnt,apstrTenpoData,False)
				Select Case apintTenpoResult
				Case SQL_NG
				'エラー
					Call csOutputLogtxt(Err.Number, "afGetData(kensaku.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
					asHTMLComment(xSql)
					Call asErrorHTML(99)
					Exit Function
				Case SQL_DATA_NONE
				'検索データ無し
					asHTMLDEBUGComment(xSql)
					Call asErrorHTML(2)
					Exit Function
				End Select
		Case "GSF173"
		End Select
		
		'@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．地区マスタからデータ取得
		SELECT CASE SESSION("PROCID")
		CASE "GSF170"
			xSql = "SELECT 地区CD,地区名称 FROM M_地区"
			xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
			xSql = xSql & " ORDER BY 地区CD"		
		CASE "GSF172"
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
		End Select
		'検索データの取得
		'Call asHTMLDEBUGtextarea("地区マスタ", xSql, 76, 6, False)
		apstrChikuResult = cfMkArraySearchData(xSql,apintChikuCnt,apstrChikuData,False)
		Select Case apstrChikuResult
		Case SQL_NG
		'エラー
			Call csOutputLogtxt(Err.Number, "afGetData(kensaku.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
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
		SELECT CASE SESSION("PROCID")
		CASE "GSF170"
			xSql = "SELECT 業態CD,業態名称 FROM M_業態"
			xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
			xSql = xSql & " ORDER BY 業態CD"		
		CASE "GSF172"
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
		End Select
		'検索データの取得
		'Call asHTMLDEBUGtextarea("業態マスタ", xSql, 76, 6, False)
		apintGyotaiResult = cfMkArraySearchData(xSql,apintGyotaiCnt,apstrGyotaiData,False)
		Select Case apintGyotaiResult
		Case SQL_NG
		'エラー
			Call csOutputLogtxt(Err.Number, "afGetData(kensaku.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
			asHTMLComment(xSql)
			Call asErrorHTML(99)
			Exit Function
		Case SQL_DATA_NONE
		'検索データ無し
			asHTMLDEBUGComment(xSql)
			Call asErrorHTML(4)
			Exit Function
		End Select
	Else
		If SESSION("PROCID") = "GSF173"	Then
		'地区
			xSql = "SELECT M_地区.地区CD,M_地区.地区名称 "
			xSql = xSql & " FROM M_地区 INNER JOIN M_店舗 ON M_地区.企業CD = M_店舗.企業CD AND M_地区.地区CD = M_店舗.地区CD"
			xSql = xSql & " INNER JOIN (SELECT 企業CD,店舗CD FROM M_SVR担当店舗 "
			xSql = xSql & "              WHERE ﾛｸﾞｲﾝ企業CD = " & aplngKigyoCd
			xSql = xSql & "                AND ﾛｸﾞｲﾝﾕｰｻﾞID = '" & aplngUserId & "') AS M_SVR担当店舗"
			xSql = xSql & " ON M_SVR担当店舗.企業CD = M_店舗.企業CD AND M_SVR担当店舗.店舗CD = M_店舗.店舗CD"
			xSql = xSql & " GROUP BY M_地区.地区CD, M_地区.地区名称,M_地区.企業CD"
			xSql = xSql & " ORDER BY M_地区.地区CD"
			'検索データの取得
			apstrChikuResult = cfMkArraySearchData(xSql,apintChikuCnt,apstrChikuData,False)
			Select Case apstrChikuResult
			Case SQL_NG
			'エラー
				Call csOutputLogtxt(Err.Number, "afGetData(kensaku.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
				asHTMLComment(xSql)
				Call asErrorHTML(99)
				Exit Function
			Case SQL_DATA_NONE
			'検索データ無し
				asHTMLDEBUGComment(xSql)
				Call asErrorHTML(3)
				Exit Function
			End Select			
		'業態
			xSql = "SELECT DISTINCT Right('0000000' + Convert(Varchar, M_業態.企業CD) ,8)"
			xSql = xSql & "  + Right('000' + Convert(Varchar, M_業態.業態CD), 4)"
			xSql = xSql & " ,M_業態.業態名称,M_業態.企業CD,M_業態.業態CD "
			xSql = xSql & "FROM M_業態 "
			xSql = xSql & "INNER JOIN "
			xSql = xSql & "  M_店舗 "
			xSql = xSql & "  ON M_業態.企業CD = M_店舗.企業CD"
			xSql = xSql & "  AND M_業態.業態CD = M_店舗.業態CD "
			xSql = xSql & "INNER JOIN "
			xSql = xSql & "  M_SVR担当店舗 "
			xSql = xSql & "  ON M_店舗.企業CD = M_SVR担当店舗.企業CD"  
			xSql = xSql & "  AND M_店舗.店舗CD = M_SVR担当店舗.店舗CD"
			xSql = xSql & " WHERE Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
			xSql = xSql & "  + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & apstrTenpoDataCsv & ")"
			xSql = xSql & "ORDER BY 1 "	
			apintGyotaiResult = cfMkArraySearchData(xSql,apintGyotaiCnt,apstrGyotaiData,False)
			Select Case apintGyotaiResult
			Case SQL_NG
			'エラー
				Call csOutputLogtxt(Err.Number, "afGetData(kensaku.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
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
	End If
	

	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ７．部門マスタからデータ取得
	SELECT CASE SESSION("PROCID")
	CASE "GSF170"
		xSql = "SELECT LEFT('000'+CONVERT(VARCHAR,部門CD),4) + 部門名称,'(' + convert(varchar,部門CD) + ')' + 部門名称"
		xSql = xSql & " FROM M_部門"
		xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
		If afIsTenpoUser() Then
			xSql = xSql & " AND 店舗CD = " & aplngTenpoCd
		End If
		xSql = xSql & " AND NOT EXISTS ("
		xSql = xSql &	" SELECT *"
		xSql = xSql &	" FROM M_店舗詳細"
		xSql = xSql &	" LEFT JOIN M_企業修正"
		xSql = xSql &	" ON M_店舗詳細.企業CD = M_企業修正.企業CD"
		xSql = xSql &	" WHERE M_店舗詳細.企業CD = M_部門.企業CD"
		xSql = xSql &	" AND M_店舗詳細.店舗CD = M_部門.店舗CD"
		xSql = xSql &	" AND CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99'"
		xSql = xSql &	"     THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql &	"     ELSE '9999/99/99'"
		xSql = xSql &	"     END < '" & apstrFromDate & "'"
		xSql = xSql & ")"
		xSql = xSql & " GROUP BY 部門CD,部門名称"
		xSql = xSql & " ORDER BY 部門CD"
	CASE "GSF172"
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
			xSql = xSql & " WHERE NOT EXISTS ("
			xSql = xSql &	" SELECT *"
			xSql = xSql &	" FROM M_店舗詳細"
			xSql = xSql &	" LEFT JOIN M_企業修正"
			xSql = xSql &	" ON M_店舗詳細.企業CD = M_企業修正.企業CD"
			xSql = xSql &	" WHERE M_店舗詳細.企業CD = M_部門.企業CD"
			xSql = xSql &	" AND M_店舗詳細.店舗CD = M_部門.店舗CD"
			xSql = xSql &	" AND CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99'"
			xSql = xSql &	"     THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
			xSql = xSql &	"     ELSE '9999/99/99'"
			xSql = xSql &	"     END < '" & apstrFromDate & "'"
			xSql = xSql & ")"
			xSql = xSql & " GROUP BY M_部門.企業CD,部門CD,部門名称"
			xSql = xSql & " ORDER BY 企業CD,部門CD"
		Else
			xSql = "SELECT LEFT('000'+CONVERT(VARCHAR,部門CD),4) + 部門名称,'(' + convert(varchar,部門CD) + ')' + 部門名称"
			xSql = xSql & " FROM M_部門"
			xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
			If afIsTenpoUser() Then
				xSql = xSql & " AND 店舗CD = " & aplngTenpoCd
			End If
			xSql = xSql & " AND NOT EXISTS ("
			xSql = xSql &	" SELECT *"
			xSql = xSql &	" FROM M_店舗詳細"
			xSql = xSql &	" LEFT JOIN M_企業修正"
			xSql = xSql &	" ON M_店舗詳細.企業CD = M_企業修正.企業CD"
			xSql = xSql &	" WHERE M_店舗詳細.企業CD = M_部門.企業CD"
			xSql = xSql &	" AND M_店舗詳細.店舗CD = M_部門.店舗CD"
			xSql = xSql &	" AND CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99'"
			xSql = xSql &	"     THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
			xSql = xSql &	"     ELSE '9999/99/99'"
			xSql = xSql &	"     END < '" & apstrFromDate & "'"
			xSql = xSql & ")"
			xSql = xSql & " GROUP BY 部門CD,部門名称"
			xSql = xSql & " ORDER BY 部門CD"		
		End If
	CASE "GSF173"
		xSql = ""
		xSql = "SELECT LEFT('000'+CONVERT(VARCHAR,部門CD),4) + 部門名称,'(' + convert(varchar,部門CD) + ')' + 部門名称"
		xSql = xSql & "  FROM M_部門"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_店舗"
		xSql = xSql & "    ON M_部門.企業CD = M_店舗.企業CD"
		xSql = xSql & "   AND M_部門.店舗CD = M_店舗.店舗CD"
		xSql = xSql & " WHERE RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
		xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) IN (" & apstrTenpoDataCsv & ")"
		xSql = xSql & " AND NOT EXISTS ("
		xSql = xSql &	" SELECT *"
		xSql = xSql &	" FROM M_店舗詳細"
		xSql = xSql &	" LEFT JOIN M_企業修正"
		xSql = xSql &	" ON M_店舗詳細.企業CD = M_企業修正.企業CD"
		xSql = xSql &	" WHERE M_店舗詳細.企業CD = M_部門.企業CD"
		xSql = xSql &	" AND M_店舗詳細.店舗CD = M_部門.店舗CD"
		xSql = xSql &	" AND CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99'"
		xSql = xSql &	"     THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql &	"     ELSE '9999/99/99'"
		xSql = xSql &	"     END < '" & apstrFromDate & "'"
		xSql = xSql & ")"
		xSql = xSql & " ORDER BY"
		xSql = xSql & "       M_部門.企業CD"
		xSql = xSql & "     , M_部門.店舗CD"
		xSql = xSql & "     , M_部門.部門CD"		
	End Select	
	'検索データの取得
	'Call asHTMLDEBUGtextarea("部門マスタ", xSql, 76, 7, False)
	apintBumonResult = cfMkArraySearchData(xSql,apintBumonCnt,apstrBumonData,False)
	Select Case apintBumonResult
	Case SQL_NG
	'エラー
		Call csOutputLogtxt(Err.Number, "afGetData(kensaku.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
		asHTMLComment(xSql)
		Call asErrorHTML(99)
		Exit Function
	Case SQL_DATA_NONE
	'検索データ無し
	End Select
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ８．仕入先マスタからデータ取得
	SELECT CASE SESSION("PROCID")
	CASE "GSF170"
		xSql = "SELECT M_企業仕入先.仕入先CD,仕入先略称 FROM M_企業仕入先"
		xSql = xSql & " INNER JOIN M_店舗仕入先選択"
		xSql = xSql & " ON M_企業仕入先.企業CD=M_店舗仕入先選択.企業CD"
		xSql = xSql & " AND M_企業仕入先.仕入先CD=M_店舗仕入先選択.仕入先CD"
		xSql = xSql & " WHERE M_企業仕入先.企業CD=" & aplngKigyoCd
		If afIsTenpoUser() Then
			xSql = xSql & " AND M_店舗仕入先選択.店舗CD = " & aplngTenpoCd
		End If
		xSql = xSql & " GROUP BY M_企業仕入先.仕入先CD,仕入先略称"
		xSql = xSql & " ORDER BY M_企業仕入先.仕入先CD"	
	CASE "GSF172"
		If apintFCZeeCnt > 0 Then
			xSql = "SELECT (CASE M_企業仕入先.企業CD WHEN " & aplngKigyoCd & " THEN 0 ELSE M_企業仕入先.企業CD END) AS 企業CD"
			xSql = xSql & ",M_企業仕入先.仕入先CD,仕入先略称 FROM M_企業仕入先"
			xSql = xSql & " INNER JOIN"
			xSql = xSql & " (SELECT 企業CD,店舗CD FROM M_店舗"
			xSql = xSql & " WHERE FCｻﾞｰ企業CD=" & aplngKigyoCd
			xSql = xSql & " OR 企業CD=" & aplngKigyoCd
			xSql = xSql & " GROUP BY 企業CD,店舗CD" 
			xSql = xSql & ") AS W_店舗" 
			xSql = xSql & " ON W_店舗.企業CD=M_企業仕入先.企業CD" 
			xSql = xSql & " INNER JOIN M_店舗仕入先選択"
			xSql = xSql & " ON M_店舗仕入先選択.企業CD=M_企業仕入先.企業CD"
			xSql = xSql & " AND M_店舗仕入先選択.店舗CD=W_店舗.店舗CD"
			xSql = xSql & " AND M_店舗仕入先選択.仕入先CD=M_企業仕入先.仕入先CD"
			xSql = xSql & " GROUP BY M_企業仕入先.企業CD,M_企業仕入先.仕入先CD,仕入先略称"
			xSql = xSql & " ORDER BY 企業CD,M_企業仕入先.仕入先CD"
		Else
			xSql = "SELECT M_企業仕入先.仕入先CD,仕入先略称 FROM M_企業仕入先"
			xSql = xSql & " INNER JOIN M_店舗仕入先選択"
			xSql = xSql & " ON M_企業仕入先.企業CD=M_店舗仕入先選択.企業CD"
			xSql = xSql & " AND M_企業仕入先.仕入先CD=M_店舗仕入先選択.仕入先CD"
			xSql = xSql & " WHERE M_企業仕入先.企業CD=" & aplngKigyoCd
			If afIsTenpoUser() Then
				xSql = xSql & " AND M_店舗仕入先選択.店舗CD = " & aplngTenpoCd
			End If
			xSql = xSql & " GROUP BY M_企業仕入先.仕入先CD,仕入先略称"
			xSql = xSql & " ORDER BY M_企業仕入先.仕入先CD"			
		End If
	CASE "GSF173"
		xSql = ""
		'M_店舗仕入先選択から仕入先取得(店舗選択時のみ)
		xSql = "SELECT CONVERT(varchar,仕入先CD) + '.' + 仕入先略称"	'0
		xSql = xSql & ",仕入先略称"										'1
		xSql = xSql & ",仕入先CD AS ForOrder"							'2
		xSql = xSql & " FROM M_企業仕入先"
		xSql = xSql & " INNER JOIN M_店舗"
		xSql = xSql & " ON M_店舗.企業CD=M_企業仕入先.企業CD"
		xSql = xSql & " WHERE RIGHT('0000000' + CONVERT(Varchar, M_店舗.企業CD), 8)"
		xSql = xSql & "       + RIGHT('000' + CONVERT(Varchar, M_店舗.店舗CD), 4) IN (" & apstrTenpoDataCsv & ")"
		xSql = xSql & " GROUP BY 仕入先CD,仕入先略称"
		xSql = xSql & " ORDER BY ForOrder"
	End Select
	'検索データの取得
	'Call asHTMLDEBUGtextarea("仕入先マスタ", xSql, 76, 9, False)
	apintShireResult = cfMkArraySearchData(xSql,apintShireCnt,apstrShireData,False)
	Select Case apintShireResult
	Case SQL_NG
	'エラー
		Call csOutputLogtxt(Err.Number, "afGetData(kensaku.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
		asHTMLComment(xSql)
		Call asErrorHTML(7)
		Exit Function
	Case SQL_DATA_NONE
	'検索データ無し
		asHTMLDEBUGComment(xSql)
		Call asErrorHTML(7)
		Exit Function
	End Select
	Call csMoveArray(apstrShireData,cgintSecond)		
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９．科目マスタからデータ取得
	SELECT CASE SESSION("PROCID")
	CASE "GSF170"
		xSql = "SELECT 科目CD,科目名称 FROM M_科目"
		xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd & " AND 集計区分<>1"
		xSql = xSql & " ORDER BY 科目CD"
	CASE "GSF172"
		If apintFCZeeCnt > 0 Then
			xSql = "SELECT (CASE 企業CD WHEN " & aplngKigyoCd & " THEN 0 ELSE 企業CD END) AS 企業CD"
			xSql = xSql & ",科目CD,科目名称 FROM M_科目"
			xSql = xSql & " WHERE 企業CD IN (" & xstrKigyoList & ") AND 集計区分<>1"
			xSql = xSql & " ORDER BY 企業CD,科目CD"
		Else
			xSql = "SELECT 科目CD,科目名称 FROM M_科目"
			xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd & " AND 集計区分<>1"
			xSql = xSql & " ORDER BY 科目CD"			
		End If
	CASE "GSF173"
		xSql = ""
		xSql = xSql & "SELECT M_科目.科目CD, M_科目.科目名称 "
		xSql = xSql & " FROM M_科目 "
		xSql = xSql & " WHERE M_科目.企業CD IN (" & apstrKigyoDataCsv & ") "
		xSql = xSql & " AND M_科目.集計区分 <> 1 "
		xSql = xSql & " ORDER BY M_科目.企業CD,M_科目.科目CD "
	End Select
	'検索データの取得
	'Call asHTMLDEBUGtextarea("科目マスタ", xSql, 76, 5, False)
	apintKamokuResult = cfMkArraySearchData(xSql,apintKamokuCnt,apstrKamokuData,False)
	Select Case apintKamokuResult
	Case SQL_NG
	'エラー
		Call csOutputLogtxt(Err.Number, "afGetData(kensaku.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
		asHTMLComment(xSql)
		Call asErrorHTML(99)
		Exit Function
	Case SQL_DATA_NONE
	'検索データ無し
		asHTMLDEBUGComment(xSql)
		Call asErrorHTML(5)
		Exit Function
	End Select
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １０．分類マスタからデータ取得
	SELECT CASE SESSION("PROCID")
	CASE "GSF170"
		xSql = "SELECT 大分類CD*10000,大分類名称 FROM M_大分類"
		xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
		xSql = xSql & " UNION"
		xSql = xSql & " SELECT M_中分類.大分類CD*10000+中分類CD,大分類名称 + '　【' + 中分類名称+ '】'"
		xSql = xSql & " FROM M_中分類 INNER JOIN M_大分類"
		xSql = xSql & " ON M_中分類.企業CD = M_大分類.企業CD AND M_中分類.大分類CD = M_大分類.大分類CD"
		xSql = xSql & " WHERE M_中分類.企業CD=" & aplngKigyoCd
		xSql = xSql & " ORDER BY 1,2"
	CASE "GSF172"
		If apintFCZeeCnt > 0 Then
			xSql = "SELECT (CASE 企業CD WHEN " & aplngKigyoCd & " THEN 0 ELSE 企業CD END) AS 企業CD"
			xSql = xSql & ",大分類CD*10000,大分類名称 FROM M_大分類"
			xSql = xSql & " WHERE 企業CD IN (" & xstrKigyoList & ")"
			xSql = xSql & " UNION"
			xSql = xSql & " SELECT (CASE M_中分類.企業CD WHEN " & aplngKigyoCd & " THEN 0 ELSE M_中分類.企業CD END) AS 企業CD"
			xSql = xSql & ",M_中分類.大分類CD*10000+中分類CD,大分類名称 + '　【' + 中分類名称+ '】'"
			xSql = xSql & " FROM M_中分類 INNER JOIN M_大分類"
			xSql = xSql & " ON M_中分類.企業CD = M_大分類.企業CD AND M_中分類.大分類CD = M_大分類.大分類CD"
			xSql = xSql & " WHERE M_中分類.企業CD IN (" & xstrKigyoList & ")"
			xSql = xSql & " ORDER BY 1,2,3"
		Else
			xSql = "SELECT 大分類CD*10000,大分類名称 FROM M_大分類"
			xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
			xSql = xSql & " UNION"
			xSql = xSql & " SELECT M_中分類.大分類CD*10000+中分類CD,大分類名称 + '　【' + 中分類名称+ '】'"
			xSql = xSql & " FROM M_中分類 INNER JOIN M_大分類"
			xSql = xSql & " ON M_中分類.企業CD = M_大分類.企業CD AND M_中分類.大分類CD = M_大分類.大分類CD"
			xSql = xSql & " WHERE M_中分類.企業CD=" & aplngKigyoCd
			xSql = xSql & " ORDER BY 1,2"			
		End If	
	CASE "GSF173"
		xSql = "SELECT 大分類CD*10000,大分類名称 FROM M_大分類"
		xSql = xSql & " WHERE 企業CD IN (" & apstrKigyoDataCsv & ")"
		xSql = xSql & " UNION"
		xSql = xSql & " SELECT M_中分類.大分類CD*10000+中分類CD,大分類名称 + '　【' + 中分類名称+ '】'"
		xSql = xSql & " FROM M_中分類 INNER JOIN M_大分類"
		xSql = xSql & " ON M_中分類.企業CD = M_大分類.企業CD AND M_中分類.大分類CD = M_大分類.大分類CD"
		xSql = xSql & " WHERE M_中分類.企業CD IN (" & apstrKigyoDataCsv & ")"
		xSql = xSql & " ORDER BY 1,2"
	End Select

	'検索データの取得
	'Call asHTMLDEBUGtextarea("分類マスタ", xSql, 76, 10, True)
	apintDBunruiResult = cfMkArraySearchData(xSql,apintDBunruiCnt,apstrDBunruiData,False)
	Select Case apintDBunruiResult
	Case SQL_NG
	'エラー
		Call csOutputLogtxt(Err.Number, "afGetData(kensaku.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
		asHTMLComment(xSql)
		Call asErrorHTML(99)
		Exit Function
	Case SQL_DATA_NONE
	'検索データ無し
		asHTMLDEBUGComment(xSql)
		Call asErrorHTML(6)
		Exit Function
	End Select

	'ダウンロードパターン取得
	xSql = "select 企業CD, 更新ﾕｰｻﾞID, ﾊﾟﾀｰﾝID, ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & ", 集計_企業, 集計_地区, 集計_業態, 集計_店舗, 集計_部門, 集計_日付, 集計_仕入先 "
	xSql = xSql & ", 集計_科目, 集計_伝票, 集計_伝票明細, 集計_大分類, 集計_中分類, 集計_食材 "
	xSql = xSql & " from M_仕入実績集計ﾊﾟﾀｰﾝ管理 "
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
			Call csOutputLogtxt(Err.Number, "afGetData(kensaku.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
			Call asErrorHTML(99)
			Exit Function
	End Select

	If apintFCZeeCnt > 0 Then
		'@@@@@@@@@@@@@@@@@@@@@@@@@@ １１．JavaScriptコード生成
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
		'仕入先データ用JavaScript配列生成
		call asMakeJavaScriptArray("valShiire","txtShiire","cntShiire", _
				xTempFCZee,apstrShireData,apintShireResult,xTempintFCZeeCnt)
		'科目データ用JavaScript配列生成
		call asMakeJavaScriptArray("valKamoku","txtKamoku","cntKamoku", _
				xTempFCZee,apstrKamokuData,apintKamokuResult,xTempintFCZeeCnt)
		'分類データ用JavaScript配列生成
		call asMakeJavaScriptArray("valDBunrui","txtDBunrui","cntDBunrui", _
				xTempFCZee,apstrDBunruiData,apintDBunruiResult,xTempintFCZeeCnt)
		'JavaScript関数csChgSecondListValue生成
		Call csChgSecondListValue
	End If
	
	'仕入日ラベル取得
	If Not afGetLblShiireDate() Then
		Call asErrorHTML(99)
		Exit Function
	End If
	
	'正常終了
	afGetData = True
		
End Function

Function afGetLblShiireDate()
'************************************************************************
'*  関数名		: Function asGetLblShiireDate()
'*  機能概要	: 仕入日ラベル取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*				: Rev 12.5.31 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult
	
	afGetLblShiireDate = False
	
	'M_部門検索
	xSql = ""
	xSql = xSql & "SELECT 置換ﾗﾍﾞﾙ"
	xSql = xSql & "  FROM MNT_特別ﾗﾍﾞﾙ置換"
	xSql = xSql & " WHERE 企業区分=3"
	xSql = xSql & "   AND 企業CD=" & SESSION("WK_ComCD")
	xSql = xSql & "   AND 元ﾗﾍﾞﾙ='仕入日'"
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetLblShiireDate(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			apstrLblShiireDate = "仕入日"
		Case SQL_SUCCESS
			apstrLblShiireDate = xTemp
	End Select
	
	'正常終了
	afGetLblShiireDate = True
	
End Function

Function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得(SVR用)
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴  : 2011/03/17 Ver 001 版数を001とする by 樋野
'************************************************************************
    Dim xIdx
	
	afGetTenpo = False

	'基点日の取得
	Select Case cfGetKijunbi(aplngKigyoCd, apstrKitenbi, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):基点日取得エラー(" & err.Description & ")", "Error", "gsf173")
			Call cfCloseDatabase
			Call asErrorHTML(99)
			Exit Function
		Case SQL_DATA_NONE
			Call cfCloseDatabase
			Call asErrorHTML(6)
			Exit Function
	End Select
		
	'店舗配列取得
	Select Case cfGetTenpoSVR(aplngKigyoCd, aplngUserId, apstrKitenbi, "", apintTenpoDataCnt, apstrTenpoData, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):店舗配列取得エラー(" & err.Description & ")", "Error","gsf173")
			Call asErrorHTML(99)
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			Call asErrorHTML(6)
			Exit Function
	End Select
	
	'店舗CDのCSVを生成
	apstrTenpoDataCsv = ""
	For xIdx = 0 To apintTenpoDataCnt - 1
		If apstrTenpoDataCsv <> "" Then
			apstrTenpoDataCsv = apstrTenpoDataCsv & ","
		End If
		apstrTenpoDataCsv = apstrTenpoDataCsv & "'" & Trim(CStr(apstrTenpoData(0,xIdx))) & "'"
	Next
	'企業CDのみのCSVを作成
	apstrKigyoDataCsv = ""
	For xIdx = 0 To UBound(apstrTenpoData,2)
		If apstrKigyoDataCsv = "" Then
			apstrKigyoDataCsv = apstrKigyoDataCsv & "'" & CLng(Left(apstrTenpoData(0,xIdx),8)) & "'"
		ElseIf Left(apstrTenpoData(0,xIdx-1),8) <> Left(apstrTenpoData(0,xIdx),8) Then
			apstrKigyoDataCsv = apstrKigyoDataCsv & ",'" & CLng(Left(apstrTenpoData(0,xIdx),8)) & "'"
		End If
	Next

	afGetTenpo = True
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
'*  関数名		: Sub asMakeHTML()
'*  機能概要	: HTML文作成
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: 2004/09/29 Ver 001 版数を001とする  by 山村
'*				: 2006/09/14 Ver 6.9.14 FC対応＆店舗利用対応  by T.Yoshimura
'*				: 2011/01/12 Ver 11.1.12 年始に仕入日に本日年が指定できないバグ修正 by M.Iiduka
'*				: Rev 12.5.31 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*				: 2013/01/29 Ver 13.1.29 納品先追加対応(広島駅弁当) by 渡邉
'************************************************************************
	Dim xYear_F
	Dim xMonth_F
	Dim xDay_F
	Dim xYear_T
	Dim xMonth_T
	Dim xDay_T
	Dim xTodayYear
	Dim xIdx
	Dim xDisabled
	
'	Dim xSetSelBumon
'	Dim xSetSelKamoku
'	Dim xSetSelShiire


	xTodayYear = Left(cfSetDatetime(),4)
	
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

<%
	Call csFuncChkSyokuzaiCd
	Call csFuncNumcompare
	Call csFuncChkLength
	Call csFuncToHankaku
	Call csFuncChkSQL
%>


//曜日名表示
function afGetYoubiFrom()
{
	frmKensaku.hidFromDate.value=frmKensaku.selFromYear.value + "/" + frmKensaku.selFromMonth.value + "/" + frmKensaku.selFromDay.value;
	<% csGetDayname "document.frmKensaku.selFromYear","document.frmKensaku.selFromMonth","document.frmKensaku.selFromDay","YoubiFrom" %>
	return true;
}

function afGetYoubiTo()
{
	frmKensaku.hidToDate.value=frmKensaku.selToYear.value + "/" + frmKensaku.selToMonth.value + "/" + frmKensaku.selToDay.value;
	<% csGetDayname "document.frmKensaku.selToYear","document.frmKensaku.selToMonth","document.frmKensaku.selToDay","YoubiTo" %>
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
	csChgSecondListValue(frmKensaku.selShiire,xIdxFcZee,null,true,true,valShiire,txtShiire,cntShiire)
	csChgSecondListValue(frmKensaku.selKamoku,xIdxFcZee,null,true,true,valKamoku,txtKamoku,cntKamoku)
	csChgSecondListValue(frmKensaku.selDBunrui,xIdxFcZee,null,true,true,valDBunrui,txtDBunrui,cntDBunrui)
	frmKensaku.selChiku[0].selected = true
	frmKensaku.selGyotai[0].selected = true
	frmKensaku.selTenpo[0].selected = true
	frmKensaku.selBumon[0].selected = true
	frmKensaku.selShiire[0].selected = true
	frmKensaku.selKamoku[0].selected = true
	frmKensaku.selDBunrui[0].selected = true
}
<%
	End If
%>
function ajSubmit() {
	if (!afValidate()) {
		return false;
	}
	frmKensaku.submit();
}
//入力チェック
function afValidate() {
	<% csIsBlank "document.frmKensaku.selFromYear","検索日付(FROM)" %>
	csFuncToHankaku(document.frmKensaku.selFromYear);
	<% csIsNumeric "document.frmKensaku.selFromYear" %>
	if (document.frmKensaku.selFromYear.value < 1900 || document.frmKensaku.selFromYear.value > 2999){
		alert("1900～2999を入力してください。");
		document.frmKensaku.selFromYear.focus();
		return false;
	}
	<% csIsBlank "document.frmKensaku.selToYear","検索日付(TO)" %>
	csFuncToHankaku(document.frmKensaku.selToYear);
	<% csIsNumeric "document.frmKensaku.selToYear" %>
	if (document.frmKensaku.selToYear.value < 1900 || document.frmKensaku.selToYear.value > 2999){
		alert("1900～2999を入力してください。");
		document.frmKensaku.selToYear.focus();
		return false;
	}
	<%' 対象日：日付の妥当性チェック %>
	<% csChkDate "document.frmKensaku.selFromYear","document.frmKensaku.selFromMonth","document.frmKensaku.selFromDay" %>
	<% csChkDate "document.frmKensaku.selToYear","document.frmKensaku.selToMonth","document.frmKensaku.selToDay" %>
	
	<%' 対象日：大小比較チェック %>
	<% csDatecompare "document.frmKensaku.selFromYear","document.frmKensaku.selFromMonth","document.frmKensaku.selFromDay","document.frmKensaku.selToYear","document.frmKensaku.selToMonth","document.frmKensaku.selToDay" %>
	
	if (document.frmKensaku.selChiku) {
		if (document.frmKensaku.selChiku.tagName.toLowerCase() == "select") {
			if (document.frmKensaku.selChiku.selectedIndex < 0) {
				alert("地区を選択してください。");
				frmKensaku.selChiku.focus();
				return false;
			}
		}
	}
	if (document.frmKensaku.selChiku) {
		if (document.frmKensaku.selChiku.tagName.toLowerCase() == "select") {
			if (document.frmKensaku.selGyotai.selectedIndex < 0) {
				alert("業態を選択してください。");
				frmKensaku.selGyotai.focus();
				return false;
			}
		}
	}
	if (document.frmKensaku.selTenpo) {
		if (document.frmKensaku.selTenpo.tagName.toLowerCase() == "select") {
			if (document.frmKensaku.selTenpo.selectedIndex < 0) {
				alert("店舗を選択してください。");
				frmKensaku.selTenpo.focus();
				return false;
			}
		}
	}
	if (document.frmKensaku.selBumon) {
		if (document.frmKensaku.selBumon.tagName.toLowerCase() == "select") {
			if (document.frmKensaku.selBumon.selectedIndex < 0) {
				alert("部門を選択してください。");
				frmKensaku.selBumon.focus();
				return false;
			}
		}
	}
	if (document.frmKensaku.selShiire) {
		if (document.frmKensaku.selShiire.tagName.toLowerCase() == "select") {
			if (document.frmKensaku.selShiire.selectedIndex < 0) {
				alert("仕入先を選択してください。");
				frmKensaku.selShiire.focus();
				return false;
			}
		}
	}
	if (document.frmKensaku.selKamoku) {
		if (document.frmKensaku.selKamoku.tagName.toLowerCase() == "select") {
			if (document.frmKensaku.selKamoku.selectedIndex < 0) {
				alert("科目を選択してください。");
				frmKensaku.selKamoku.focus();
				return false;
			}
		}
	}
	if (document.frmKensaku.selDBunrui) {
		if (document.frmKensaku.selDBunrui.tagName.toLowerCase() == "select") {
			if (document.frmKensaku.selDBunrui.selectedIndex < 0) {
				alert("食材分類を選択してください。");
				frmKensaku.selDBunrui.focus();
				return false;
			}
		}
	}
	
	<%' 食材コード：半角チェック・食材コードチェック・大小チェック） %>
	<% csToHankaku "frmKensaku.txtSyokuFrom" %>
	<% csToHankaku "frmKensaku.txtSyokuTo" %>
	if (frmKensaku.txtSyokuFrom.value != ""){
	    <% csChkSyokuzaiCd "frmKensaku.txtSyokuFrom","食材コード(From)" %>
	}
	if (frmKensaku.txtSyokuTo.value != ""){
	    <% csChkSyokuzaiCd "frmKensaku.txtSyokuTo","食材コード(To)" %>
	}
	if (frmKensaku.txtSyokuFrom.value !="" && frmKensaku.txtSyokuTo.value !="") {
		if (frmKensaku.txtSyokuFrom.value > frmKensaku.txtSyokuTo.value){
			alert("範囲指定が誤っています");
			frmKensaku.txtSyokuFrom.focus();
			return false;
		}
	}
	
	<%' 食品名：SQLチェック・桁数チェック） %>
	<% csChkSQL "frmKensaku.txtSyokuNm" %>
	<% csChkLength "frmKensaku.txtSyokuNm", 50 %>
	
	return true;
}

// 初期化処理
function afInitialize()
{
	afGetYoubiFrom();
	afGetYoubiTo();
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
	DeleteWindow = window.open("", "DeleteWindow", "width=450px,height=500px,toolbar=no,menubar=no,scrollbars=yes,status=no,location=no,resizable=yes");
	frmDeleteWindow.hidPopKigyoCd.value = <%= aplngKigyoCd %>;
	frmDeleteWindow.hidPopUserId.value = "<%= Session("LogonID") %>";
	frmDeleteWindow.submit();
}
// ポップアップウィンドウクローズ
function afCloseWindow() {
	if(DeleteWindow == null) {
		return true;
	} else {
		if(DeleteWindow.closed == false){
			DeleteWindow.close();
		}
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
		// 日付
		frmKensaku.chkDenpyoH.value = 1;
		frmKensaku.chkDenpyoH.checked = false;
		// 仕入先
		frmKensaku.chkDenpyoS.value = 1;
		frmKensaku.chkDenpyoS.checked = false;
		// 科目
		frmKensaku.chkDenpyoK.value = 1;
		frmKensaku.chkDenpyoK.checked = false;
		// 伝票
		frmKensaku.chkDenpyoD.value = 1;
		frmKensaku.chkDenpyoD.checked = false;
		// 伝票明細
		frmKensaku.chkDenpyoDM.value = 1;
		frmKensaku.chkDenpyoDM.checked = false;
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
				// 日付
				if(<%= apstrDLSyukeiData(9, xIndex)%> == 1) {
					frmKensaku.chkDenpyoH.value = 0;
					frmKensaku.chkDenpyoH.checked = true;
				} else {
					frmKensaku.chkDenpyoH.value = 1;
					frmKensaku.chkDenpyoH.checked = false;
				}
				// 仕入先
				if(<%= apstrDLSyukeiData(10, xIndex)%> == 1) {
					frmKensaku.chkDenpyoS.value = 0;
					frmKensaku.chkDenpyoS.checked = true;
				} else {
					frmKensaku.chkDenpyoS.value = 1;
					frmKensaku.chkDenpyoS.checked = false;
				}
				// 科目
				if(<%= apstrDLSyukeiData(11, xIndex)%> == 1) {
					frmKensaku.chkDenpyoK.value = 0;
					frmKensaku.chkDenpyoK.checked = true;
				} else {
					frmKensaku.chkDenpyoK.value = 1;
					frmKensaku.chkDenpyoK.checked = false;
				}
				// 伝票
				if(<%= apstrDLSyukeiData(12, xIndex)%> == 1) {
					frmKensaku.chkDenpyoD.value = 0;
					frmKensaku.chkDenpyoD.checked = true;
				} else {
					frmKensaku.chkDenpyoD.value = 1;
					frmKensaku.chkDenpyoD.checked = false;
				}
				// 伝票明細
				if(<%= apstrDLSyukeiData(13, xIndex)%> == 1) {
					frmKensaku.chkDenpyoDM.value = 0;
					frmKensaku.chkDenpyoDM.checked = true;
				} else {
					frmKensaku.chkDenpyoDM.value = 1;
					frmKensaku.chkDenpyoDM.checked = false;
				}
				// 大分類
				if(<%= apstrDLSyukeiData(14, xIndex)%> == 1) {
					frmKensaku.chkSyokuzaiD.value = 0;
					frmKensaku.chkSyokuzaiD.checked = true;
				} else {
					frmKensaku.chkSyokuzaiD.value = 1;
					frmKensaku.chkSyokuzaiD.checked = false;
				}
				// 中分類
				if(<%= apstrDLSyukeiData(15, xIndex)%> == 1) {
					frmKensaku.chkSyokuzaiC.value = 0;
					frmKensaku.chkSyokuzaiC.checked = true;
				} else {
					frmKensaku.chkSyokuzaiC.value = 1;
					frmKensaku.chkSyokuzaiC.checked = false;
				}
				// 食材
				if(<%= apstrDLSyukeiData(16, xIndex)%> == 1) {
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
-->
</script>
<body onload="afInitialize();frmReload.submit();" onunload="afCloseWindow();">
	
	<form action="meisai.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraDL">
	<!--検索条件-->
	<table WIDTH="<% = TABLE_WIDTH %>" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0"
	 BORDERCOLOR="<% = PURCHASE_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = PURCHASE_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
	<colgroup BGCOLOR="<% =BGCOLOR_TABLE_GTITLE %>" ALIGN="center" WIDTH="3%"></colgroup>
	<colgroup BGCOLOR="<% =PURCHASE_TABLE_TITLE %>" WIDTH="13%"></colgroup>
	<colgroup BGCOLOR="<% =PURCHASE_TABLE_FIELD %>"></colgroup>
	<colgroup BGCOLOR="<% =PURCHASE_TABLE_TITLE %>"></colgroup>
	<colgroup></colgroup>
	<colgroup BGCOLOR="<% =PURCHASE_TABLE_FIELD %>"></colgroup>
	<!--☆☆☆☆☆集計単位☆☆☆☆☆-->
	<tr height="22px">
		<td rowspan="5" BGCOLOR="<% =BGCOLOR_TABLE_GTITLE %>" ALIGN="center" WIDTH="3%">
			<font color="white">集計単位</font>
		</td>
		<td nowrap bgcolor="<%= PURCHASE_TABLE_TITLE %>" width="13%">
			<font color="white">DLパターン</font>
		</td>
		<td nowrap colspan="4" bgcolor="<% =PURCHASE_TABLE_FIELD %>">
			<select name="selDLPattern" style="width:90%" onchange="afChangeSyukeiTani(this.selectedIndex);" <%= xDisabled %>>
				<option value="000" selected>選択なし</option>
				<%For xIdx = 0 To apintDLSyukeiCnt%>
				<option value="<%= right("000" & apstrDLSyukeiData(2, xIdx), 3) & apstrDLSyukeiData(3, xIdx) %>"><%= apstrDLSyukeiData(3, xIdx) %></option>
				<%Next%>
			</select>
		</td>
	</tr>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>" WIDTH="13%">
			<font color="white">組織</font>
		</td>
		<td nowrap colspan="4" BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			<label for="chkSoshikiK"><input type="checkbox" name="chkSoshikiK" id="chkSoshikiK" value="1">企業</label>
			<label for="chkSoshikiC"><input type="checkbox" name="chkSoshikiC" id="chkSoshikiC" value="1">地区</label>
			<label for="chkSoshikiG"><input type="checkbox" name="chkSoshikiG" id="chkSoshikiG" value="1">業態</label>
			<label for="chkSoshikiT"><input type="checkbox" name="chkSoshikiT" id="chkSoshikiT" value="1">店舗</label>
			<label for="chkSoshikiB"><input type="checkbox" name="chkSoshikiB" id="chkSoshikiB" value="1">部門</label>
		</td>
	</tr>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">伝票</font>
		</td>
		<td nowrap colspan="4" BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			<label for="chkDenpyoH"><input type="checkbox" name="chkDenpyoH" id="chkDenpyoH" value="1">日付</label>
			<label for="chkDenpyoS"><input type="checkbox" name="chkDenpyoS" id="chkDenpyoS" value="1">仕入先</label>
			<label for="chkDenpyoK"><input type="checkbox" name="chkDenpyoK" id="chkDenpyoK" value="1">科目</label>
			<label for="chkDenpyoD"><input type="checkbox" name="chkDenpyoD" id="chkDenpyoD" value="1">伝票</label>
			<label for="chkDenpyoDM"><input type="checkbox" name="chkDenpyoDM" id="chkDenpyoDM" value="1">伝票明細</label>
		</td>
	</tr>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">食材</font>
		</td>
		<td nowrap colspan="4" BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			<label for="chkSyokuzaiD"><input type="checkbox" name="chkSyokuzaiD" id="chkSyokuzaiD" value="1">大分類</label>
			<label for="chkSyokuzaiC"><input type="checkbox" name="chkSyokuzaiC" id="chkSyokuzaiC" value="1">中分類</label>
			<label for="chkSyokuzaiS"><input type="checkbox" name="chkSyokuzaiS" id="chkSyokuzaiS" value="1">食材</label>
		</td>
	</tr>
	<tr height="22px">
		<td colspan="5" BGCOLOR="white">
			&nbsp;上記設定は集計項目の選択支援です。ダウンロード項目を初期段階で絞り込みます。<br>
			&nbsp;｢項目表示≫｣&nbsp;を押した後も集計単位を変更することができます。
		</td>
	</tr>
	<!--☆☆☆☆☆絞込条件☆☆☆☆☆-->
	<tr width="42px">
		<%If apintFCZeeCnt > 0 Then%>
		<td rowspan="11" BGCOLOR="<% =BGCOLOR_TABLE_GTITLE %>" ALIGN="center">
		<%Else%>
		<td rowspan="10" BGCOLOR="<% =BGCOLOR_TABLE_GTITLE %>" ALIGN="center">
		<%End If%>
			<font color="white">絞込条件</font>
		</td>
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">検索日付</font>
		</td>
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_FIELD %>" WIDTH="20%">
			<label for="rdoDatePtn_0">
				<input type="radio" name="rdoDatePtn" id="rdoDatePtn_0" value="発注日"
				 onclick="idDate.innerText='発注日'">発注日
			</label>
			<label for="rdoDatePtn_1">
				<input type="radio" name="rdoDatePtn" id="rdoDatePtn_1" value="仕入日"
				 onclick="idDate.innerText='<% = apstrLblShiireDate %>'" checked><% = apstrLblShiireDate %>
			</label>
			<br>
			<label for="rdoDatePtn_2">
				<input type="radio" name="rdoDatePtn" id="rdoDatePtn_2" value="精算仕入日"
				 onclick="idDate.innerText='精算<% = apstrLblShiireDate %>'">精算<% = apstrLblShiireDate %>
			</label>
		</td>
		<td BGCOLOR="<% =PURCHASE_TABLE_TITLE %>" WIDTH="10%">
			<font color="white" id="idDate"><% = apstrLblShiireDate %></font>
		</td>
		<td nowrap colspan="2" BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			<!--年月日From-->
				<%If Cstr(Session("ComType")) <> CON_ASPIT Then
				'管理者以外%>
					<select size="1" name="selFromYear" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiFrom();">
						<%For xIdx = xTodayYear-2 To xTodayYear%>
							<option value="<%= cfZeroFmt(xIdx,4)%>" <%If CInt(xIdx) = CInt(xYear_F) Then Response.Write("selected") End If%>><%= xIdx%></option>
						<%Next%>	
					</select>
				<%Else
				'管理者ﾛｸﾞｲﾝ%>
					<input type="text" name="selFromYear" style="HEIGHT: 20px; WIDTH: 35px; ime-mode:disabled;"  maxlength="4" onchange="afGetYoubiFrom();" value="<%=Cint(xYear_F)%>">
				<%End If%>
			</select>年
			<select size="1" name="selFromMonth" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiFrom();">
				<%For xIdx = 1 To 12%>
				<option value="<%= cfZeroFmt(xIdx,2)%>" <%If CInt(xIdx) = CInt(xMonth_F) Then Response.Write("selected") End If%>><%= xIdx%></option>
				<%Next%>
			</select>月
			<select size="1" name="selFromDay" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiFrom();">
				<%For xIdx = 1 To 31%>
				<option value="<%= cfZeroFmt(xIdx,2)%>" <%If CInt(xIdx) = CInt(xDay_F) Then Response.Write("selected") End If%>><%= xIdx%></option>
				<%Next%>
			</select>日
			<font id="YoubiFrom"></font>&nbsp;～　
			<input type="hidden" name="hidFromDate" value="<%=apstrFromDate%>">
			<br>
			<!--年月日To-->	
				<%If Cstr(Session("ComType")) <> CON_ASPIT Then
				'管理者以外%>
					<select size="1" name="selToYear"  style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiTo();">
						<%For xIdx = xTodayYear-2 To xTodayYear%>
						<option value="<%= cfZeroFmt(xIdx,4)%>" <%If CInt(xIdx) = CInt(xYear_T) Then Response.Write("selected") End If%>><%= xIdx%></option>
						<%Next%>	
					</select>
				<%Else
				'管理者ﾛｸﾞｲﾝ%>
					<input type="text" name="selToYear" style="HEIGHT: 20px; WIDTH: 35px; ime-mode:disabled;" maxlength="4" onchange="afGetYoubiTo();" value="<%=Cint(xYear_T)%>">
				<%End If%>
			</select>年
			<select size="1" name="selToMonth" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
				<%For xIdx = 1 To 12%>
				<option value="<%= cfZeroFmt(xIdx,2)%>" <%If CInt(xIdx) = CInt(xMonth_T) Then Response.Write("selected") End If%>><%= xIdx%></option>
				<%Next%>
			</select>月
			<select size="1" name="selToDay" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
				<%For xIdx = 1 To 31%>
				<option value="<%= cfZeroFmt(xIdx,2)%>" <%If CInt(xIdx) = CInt(xDay_T) Then Response.Write("selected") End If%>><%= xIdx%></option>
				<%Next%>
			</select>日
			<font id="YoubiTo"></font>
			<input type="hidden" name="hidToDate" value="<%=apstrToDate%>">
		</td>
	</tr>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">伝票</font>
		</td>
		<td nowrap colspan="4" BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			<label for="rdoDenpyo_0"><input type="radio" name="rdoDenpyo" id="rdoDenpyo_0" value="0" checked>全伝票</label>
			<label for="rdoDenpyo_1"><input type="radio" name="rdoDenpyo" id="rdoDenpyo_1" value="1">発注入力分</label>
			<label for="rdoDenpyo_4"><input type="radio" name="rdoDenpyo" id="rdoDenpyo_4" value="4">新規伝票</label>
			<label for="rdoDenpyo_2"><input type="radio" name="rdoDenpyo" id="rdoDenpyo_2" value="2">追加伝票</label>
			<label for="rdoDenpyo_3"><input type="radio" name="rdoDenpyo" id="rdoDenpyo_3" value="3">返品伝票</label>
		</td>
	</tr>
	<tr height="22px">
		<td colspan="5" BGCOLOR="white">
			&nbsp;全伝票＝発注入力分＋新規伝票<br>
			&nbsp;新規伝票＝追加伝票(伝票区分が『仕入』)＋返品伝票(伝票区分が『返品』)
		</td>
	</tr>
	<%If apintFCZeeCnt > 0 Then%>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">企業(E)</font></td>
		<td nowrap colspan="4" BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			<select name="selKigyo" style="width:100%" onchange="ajChgZeeKigyoCd(this.selectedIndex)">
				<%Call csMakeList2(apstrFCZeeData,0,1,"NOSELECT",True,aplngKigyoCd,apintFCZeeCnt,4)%>
			</select>
		</td>
	</tr>
	<%Else%>
	<%'敢えて企業CD=aplngKigyoCd=Session("wk_ComCD")を渡さない%>
	<input type="hidden" name="selKigyo" value="">
	<%End If%>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">地区</font></td>
		<td nowrap colspan="2" BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			<%If SESSION("PROCID") = "GSF173" Then%>
				<select name="selChiku" size="3" style="width:100%" multiple>
				<%Call csMakeList2(apstrChikuData,0,1,"NOSELECT",True,NULL,apintChikuCnt,4)%>
			<%Else%>
				<%If afIsHonbuUser() Then%>
				<select name="selChiku" size="3" style="width:100%" multiple>
					<%
					If apintFCZeeCnt = 0 Then
						Call csMakeList2(apstrChikuData,0,1,"NOSELECT",True,NULL,apintChikuCnt,4)
					End If
					%>
				</select>
				<%Else%>
				<input type="hidden" name="selChiku" value="<%=apstrTenpoData(4,0)%>">&nbsp;<%=apstrTenpoData(5,0)%>
				<%End If%>
			<%End If%>
		</td>
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>" WIDTH="10%">
			<font color="white">業態</font>
		</td>
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			<%If SESSION("PROCID") = "GSF173" Then%>
				<select name="selGyotai" size="3" style="width:100%" multiple>
				<option selected value="NOSELECT">選択なし</option>
				<%For xIdx = 0 To apintGyotaiCnt-1%>
					<option value="<% = apstrGyotaiData(3,xIdx) %>"><% = apstrGyotaiData(1,xIdx) %></option>
				<%Next%>
			<%Else%>
				<%If afIsHonbuUser() Then%>
				<select name="selGyotai" size="3" style="width:100%" multiple>
					<%
					If apintFCZeeCnt = 0 Then
						Call csMakeList2(apstrGyotaiData,0,1,"NOSELECT",True,NULL,apintGyotaiCnt,4)
					End If
					%>
				</select>
				<%Else%>
				<input type="hidden" name="selGyotai" value="<%=apstrTenpoData(2,0)%>">&nbsp;<%=apstrTenpoData(3,0)%>
				<%End If%>
			<%End If%>
		</td>
	</tr>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">店舗</font>
		</td>
		<td nowrap colspan="2" BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			<%If SESSION("PROCID") = "GSF173" Then%>
				<select name="selTenpo" size="3" style="width:100%" multiple >
				<option selected value="NOSELECT">選択なし</option>
				<%For xIdx = 0 To apintTenpoDataCnt-1%>
					<option value="<% = Right(apstrTenpoData(0,xIdx),4) %>"><% = apstrTenpoData(1,xIdx) %></option>
				<%Next%>
				</select>
			<%Else%>
				<%If afIsHonbuUser() Then%>
				<select name="selTenpo" size="3" style="width:100%" multiple>
					<%
					If apintFCZeeCnt = 0 Then
						Call csMakeList2(apstrTenpoData,0,1,"NOSELECT",True,NULL,apintTenpoCnt,4)
					End If
					%>
				</select>
				<%Else%>
					<input type="hidden" name="selTenpo" value="<%=apstrTenpoData(0,0)%>">&nbsp;<%=apstrTenpoData(1,0)%>
				<%End If%>
			<%End If%>
		</td>
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">部門</font>
		</td>
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			<select name="selBumon" size="3" style="width:100%" multiple>
				<%If SESSION("PROCID") = "GSF173" Then%>
					<option selected value="NOSELECT">選択なし</option>
					<%For xIdx = 0 To apintBumonCnt-1%>
						<option value="<% = apstrBumonData(0,xIdx) %>"><% = apstrBumonData(1,xIdx) %></option>		
					<%Next%>					
				<%Else%>
					<%
					If apintFCZeeCnt = 0 Then
						Call csMakeList2(apstrBumonData,0,1,"NOSELECT",True,NULL,apintBumonCnt,4)
					End If
					%>
				<%End If%>
			</select>
		</td>
	</tr>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">仕入先</font>
		</td>
		<td nowrap colspan="2" BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			<select name="selShiire" size="3" style="width:100%" multiple>
				<%If SESSION("PROCID") = "GSF173" Then%>
					<option selected value="NOSELECT">選択なし</option>
					<%For xIdx = 0 To apintShireCnt-1%>
						<option value="<% = Right(apstrShireData(2,xIdx),8) %>"><% = apstrShireData(1,xIdx) %></option>
					<%Next%>				
				<%Else%>
					<%
					If apintFCZeeCnt = 0 Then
						Call csMakeList2(apstrShireData,0,1,"NOSELECT",True,NULL,apintShireCnt,4)
					End If
					%>
				<%End If%>
			</select>
		</td>
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">科目</font>
		</td>
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			<select name="selKamoku" size="3" style="width:100%" multiple>
				<% If SESSION("PROCID") ="GSF173"	Then %>
					<option selected value="NOSELECT">選択なし</option>
					<%For xIdx = 0 To apintKamokuCnt-1%>
						<option value="<% = apstrKamokuData(0,xIdx) %>"><% = apstrKamokuData(1,xIdx) %></option>
					<%Next%>		
				<%Else%>
					<%
					If apintFCZeeCnt = 0 Then
						Call csMakeList2(apstrKamokuData,0,1,"NOSELECT",True,NULL,apintKamokuCnt,4)
					End If
					%>
				<%End If%>
			</select>
		</td>
	</tr>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">食材分類<br>【】中分類</font></td>
		<td nowrap colspan="4" BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			<select name="selDBunrui" size="3" style="width:100%" multiple>
				<%If SESSION("PROCID") = "GSF173" Then%>
					<%Call csMakeList2(apstrDBunruiData,0,1,"NOSELECT",True,NULL,apintDBunruiCnt,4) %>
				<%Else%>
					<%
					If apintFCZeeCnt = 0 Then
						Call csMakeList2(apstrDBunruiData,0,1,"NOSELECT",True,NULL,apintDBunruiCnt,4)
					End If
					%>
				<%End If%>
			</select>
		</td>
	</tr>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">食材ｺｰﾄﾞ</font>
		</td>
		<td nowrap colspan="4" BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			<input type="text" name="txtSyokuFrom" style="width:130px;ime-mode: disabled;" maxlength="13">～
			<input type="text" name="txtSyokuTo" style="width:130px;ime-mode: disabled;" maxlength="13">
		</td>
	</tr>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">食材名</font>
		</td>
		<td nowrap colspan="4" BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			＊<input type="text" name="txtSyokuNm" style="width:250px;ime-mode: active;" maxlength="50">＊
		</td>
	</tr>
	<tr height="22px">
		<td colspan="5" BGCOLOR="white">
			&nbsp;上記絞込条件はダウンロード項目選択後も変更することができます。
		</td>
	</tr>
	</table>
	<br>
	<center>
		<input type="hidden" name="hidPhase" value="0">
		<%If SESSION("PROCID") = "GSF173" Then%>
			<input type="hidden" name="hidKigyoCsv" value="<% = apstrKigyoDataCsv %>">
			<input type="hidden" name="hidTenpoCsv" value="<% = apstrTenpoDataCsv %>">
		<%End If %>
		<input type="button" name="btnDelDLPattern" value="DLﾊﾟﾀｰﾝ削除" style="width:120px" onclick="afPopupDelWindow();" <%= xDisabled %>>
		<input type="button" name="btnReset" value="リセット" style="width:120px" onclick="afReset();idDate.innerText='<% = apstrLblShiireDate %>';">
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
'*  更新履歴    : 2004/09/29 Ver 001 版数を001とする  by 山村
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
%>

<%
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

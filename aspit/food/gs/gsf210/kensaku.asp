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
<%
'************************************************************************
'*  ファイル名  : kensaku.asp
'*  機能概要    : 検索条件を表示
'*  備考        :
'*  更新履歴    : 2010/06/11 Rev 10.6.11 新規登録 by oisi
'*              : 2011/01/12 Ver 11.1.12 年始に仕入日に本日年が指定できないバグ修正 by M.Iiduka
'*              : Rev 12.2.1 出荷確定ﾌﾗｸﾞを追加 by 神田
'*              : Rev 13.1.29 納品先追加対応(広島駅弁当) by 福岡
'*              : Rev 22.1.6   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<title>未検品伝票ダウンロード</title>
</head>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
'グローバル定数定義
Const TABLE_WIDTH = "550px"
Const BGCOLOR_TABLE_GTITLE = "Indigo"

'グローバル変数定義
Dim aplngKigyoCd			'所属企業コード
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
Dim apstrDLSyukeiData()		' 検索結果(DL集計ﾟﾀｰﾝ)
Dim apintDLSyukeiCnt		' 検索結果(DL集計ﾟﾀｰﾝ) 件数
Dim apintDLSyukeiResult		' 検索結果(DL集計ﾟﾀｰﾝ) 検索結果
Dim apstrFromDate
Dim apstrToDate
'Add -S- Rev 13.1.29 Fukuoka
Dim apblnDenpyoOutputPtnFlg	'M_伝票抽出設定_ﾊﾟﾀｰﾝ有無
'Add -E- Rev 13.1.29 Fukuoka
	
	Call asMain()
	
Sub asMain
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/09/29 Ver 001 版数を001とする  by 山村
'*              : 2006/09/14 Ver 6.9.14 FC対応＆店舗利用対応  by T.Yoshimura
'*              : Rev 13.1.29 納品先追加対応(広島駅弁当) by 福岡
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

	'Add -S- Rev 13.1.29 Fukuoka
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ６．M_伝票抽出設定_ﾊﾟﾀｰﾝ取得
	'apblnDenpyoOutputPtnFlgのセット
	If Not(afGetDenpyoOutputPtn()) Then
		Exit Sub
	End If
	'Add -E- Rev 13.1.29 Fukuoka
	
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
'*  更新履歴    : 2004/09/29 Ver 001 版数を001とする  by 山村
'*              : 2006/09/14 Ver 6.9.14 FC対応＆店舗利用対応  by T.Yoshimura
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
	
	'本部起動時のみFCジー企業、地区、業態データ取得
	If afIsHonbuUser() Then
		If SESSION("PROCID") = "GSF212" Then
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
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ６．店舗マスタからデータ取得
	If afIsHonbuUser() Then
		If apintFCZeeCnt > 0 Then
			xSql = "SELECT (CASE M_店舗.企業CD WHEN " & aplngKigyoCd & " THEN 0 ELSE M_店舗.企業CD END) AS 企業CD"
			xSql = xSql & ",M_店舗.店舗CD "
			xSql = xSql & ",M_店舗.店舗名称 "
			xSql = xSql & "  FROM M_店舗 "
			xSql = xSql & "  LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
			xSql = xSql & "  LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
			xSql = xSql & " WHERE (M_店舗.FCｻﾞｰ企業CD=" & aplngKigyoCd
			xSql = xSql & "     OR M_店舗.企業CD=" & aplngKigyoCd & ")"
			xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
			xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
			xSql = xSql & "             ELSE '9999/99/99' END) >= '" & apstrFromDate & "'"
			xSql = xSql & " ORDER BY M_店舗.企業CD,M_店舗.店舗CD"
		Else
			xSql = "SELECT  M_店舗.店舗CD "
			xSql = xSql & ",M_店舗.店舗名称 "
			xSql = xSql & " FROM M_店舗 "
			xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
			xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
			xSql = xSql & " WHERE M_店舗.企業CD=" & aplngKigyoCd
			xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
			xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
			xSql = xSql & "             ELSE '9999/99/99' END) >= '" & apstrFromDate & "'"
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
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ７．部門マスタからデータ取得
	If apintFCZeeCnt > 0 Then
		xSql = "SELECT (CASE M_部門.企業CD WHEN " & aplngKigyoCd & " THEN 0 ELSE M_部門.企業CD END) AS 企業CD"
		xSql = xSql & ",LEFT('000'+CONVERT(VARCHAR,部門CD),4) + 部門名称,'(' + convert(varchar,部門CD) + ')' + 部門名称"
		xSql = xSql & "  FROM M_部門"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "      (SELECT M_店舗.企業CD,M_店舗.店舗CD "
		xSql = xSql & "         FROM M_店舗"
		xSql = xSql & "         LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xSql = xSql & "         LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
		xSql = xSql & "        WHERE (M_店舗.FCｻﾞｰ企業CD=" & aplngKigyoCd
		xSql = xSql & "            OR M_店舗.企業CD=" & aplngKigyoCd & ")"
		xSql = xSql & "          AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xSql = xSql & "                    THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & "                    ELSE '9999/99/99' END) >= '" & apstrFromDate & "'"
		xSql = xSql & "        GROUP BY M_店舗.企業CD,M_店舗.店舗CD" 
		xSql = xSql & "      ) AS W_店舗" 
		xSql = xSql & "    ON W_店舗.企業CD=M_部門.企業CD AND W_店舗.店舗CD=M_部門.店舗CD"
		xSql = xSql & " WHERE ISNULL(M_部門.終了日付,'9999/99/99') > = '" & Format(now,"yyyy/mm/dd") & "'"
		xSql = xSql & " GROUP BY M_部門.企業CD,M_部門.部門CD,M_部門.部門名称"
		xSql = xSql & " ORDER BY M_部門.企業CD,M_部門.部門CD"
	Else
		xSql = "SELECT LEFT('000'+CONVERT(VARCHAR,部門CD),4) + 部門名称,'(' + convert(varchar,部門CD) + ')' + 部門名称"
		xSql = xSql & "  FROM M_部門"

		xSql = xSql & " INNER JOIN"
		xSql = xSql & "      (SELECT M_店舗.企業CD,M_店舗.店舗CD "
		xSql = xSql & "         FROM M_店舗"
		xSql = xSql & "         LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xSql = xSql & "         LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
		xSql = xSql & "        WHERE M_店舗.企業CD = " & aplngKigyoCd
		xSql = xSql & "          AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xSql = xSql & "                    THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & "                    ELSE '9999/99/99' END) >= '" & apstrFromDate & "'"
		xSql = xSql & "        GROUP BY M_店舗.企業CD,M_店舗.店舗CD" 
		xSql = xSql & "      ) AS W_店舗" 
		xSql = xSql & "    ON W_店舗.企業CD=M_部門.企業CD AND W_店舗.店舗CD=M_部門.店舗CD" 

		xSql = xSql & " WHERE M_部門.企業CD=" & aplngKigyoCd
		If afIsTenpoUser() Then
			xSql = xSql & " AND M_部門.店舗CD = " & aplngTenpoCd
		End If
		xSql = xSql & "   AND ISNULL(M_部門.終了日付,'9999/99/99') > = '" & Format(now,"yyyy/mm/dd") & "'"
		xSql = xSql & " GROUP BY M_部門.部門CD,M_部門.部門名称"
		xSql = xSql & " ORDER BY M_部門.部門CD"
	End If
	'検索データの取得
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
	If apintFCZeeCnt > 0 Then
		xSql = "SELECT (CASE M_企業仕入先.企業CD WHEN " & aplngKigyoCd & " THEN 0 ELSE M_企業仕入先.企業CD END) AS 企業CD"
		xSql = xSql & ",M_企業仕入先.仕入先CD,仕入先略称 FROM M_企業仕入先"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT 企業CD,店舗CD FROM M_店舗"
		xSql = xSql & "         WHERE FCｻﾞｰ企業CD=" & aplngKigyoCd
		xSql = xSql & "            OR 企業CD=" & aplngKigyoCd
		xSql = xSql & "         GROUP BY 企業CD,店舗CD" 
		xSql = xSql & "       ) AS W_店舗" 
		xSql = xSql & "    ON W_店舗.企業CD=M_企業仕入先.企業CD" 
		xSql = xSql & " INNER JOIN M_店舗仕入先選択"
		xSql = xSql & "    ON M_店舗仕入先選択.企業CD=M_企業仕入先.企業CD"
		xSql = xSql & "   AND M_店舗仕入先選択.店舗CD=W_店舗.店舗CD"
		xSql = xSql & "   AND M_店舗仕入先選択.仕入先CD=M_企業仕入先.仕入先CD"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "      (SELECT M_店舗.企業CD,M_店舗.店舗CD "
		xSql = xSql & "         FROM M_店舗"
		xSql = xSql & "         LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xSql = xSql & "         LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
		xSql = xSql & "        WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xSql = xSql & "                    THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & "                    ELSE '9999/99/99' END) >= '" & apstrFromDate & "'"
		xSql = xSql & "        GROUP BY M_店舗.企業CD,M_店舗.店舗CD" 
		xSql = xSql & "      ) AS W_閉店店舗" 
		xSql = xSql & "    ON W_閉店店舗.企業CD=M_店舗仕入先選択.企業CD AND W_閉店店舗.店舗CD=M_店舗仕入先選択.店舗CD"
		xSql = xSql & " GROUP BY M_企業仕入先.企業CD,M_企業仕入先.仕入先CD,仕入先略称"
		xSql = xSql & " ORDER BY 企業CD,M_企業仕入先.仕入先CD"
	Else
		xSql = "SELECT M_企業仕入先.仕入先CD,仕入先略称 FROM M_企業仕入先"
		xSql = xSql & " INNER JOIN M_店舗仕入先選択"
		xSql = xSql & "    ON M_企業仕入先.企業CD=M_店舗仕入先選択.企業CD"
		xSql = xSql & "   AND M_企業仕入先.仕入先CD=M_店舗仕入先選択.仕入先CD"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "      (SELECT M_店舗.企業CD,M_店舗.店舗CD "
		xSql = xSql & "         FROM M_店舗"
		xSql = xSql & "         LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xSql = xSql & "         LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
		xSql = xSql & "        WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xSql = xSql & "                    THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & "                    ELSE '9999/99/99' END) >= '" & apstrFromDate & "'"
		xSql = xSql & "        GROUP BY M_店舗.企業CD,M_店舗.店舗CD" 
		xSql = xSql & "      ) AS W_店舗" 
		xSql = xSql & "    ON W_店舗.企業CD=M_店舗仕入先選択.企業CD AND W_店舗.店舗CD=M_店舗仕入先選択.店舗CD"
		xSql = xSql & " WHERE M_企業仕入先.企業CD=" & aplngKigyoCd
		If afIsTenpoUser() Then
			xSql = xSql & " AND M_店舗仕入先選択.店舗CD = " & aplngTenpoCd
		End If
		xSql = xSql & " GROUP BY M_企業仕入先.仕入先CD,仕入先略称"
		xSql = xSql & " ORDER BY M_企業仕入先.仕入先CD"
	End If
	'検索データの取得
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
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９．科目マスタからデータ取得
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
	'検索データの取得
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
	'検索データの取得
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

	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １１．ダウンロードパターン取得
	xSql = "select 企業CD, 更新ﾕｰｻﾞID, ﾊﾟﾀｰﾝID, ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & ", 集計_企業, 集計_地区, 集計_業態, 集計_店舗, 集計_部門, 集計_日付, 集計_仕入先 "
	xSql = xSql & ", 集計_科目, 集計_伝票, 集計_伝票明細, 集計_大分類, 集計_中分類, 集計_食材 "
	xSql = xSql & " from M_未検品伝票集計ﾊﾟﾀｰﾝ管理 "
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
		'@@@@@@@@@@@@@@@@@@@@@@@@@@ １２．JavaScriptコード生成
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

'Add -S- Rev 13.1.29 Fukuoka
Function afGetDenpyoOutputPtn()
'************************************************************************
'*  関数名      : Function afGetDenpyoOutputPtn()
'*  版数        : 001
'*  機能概要    : M_伝票抽出設定_ﾊﾟﾀｰﾝ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        : 
'*  更新履歴    : 2013/01/29 Ver 001 版数を001とする  by 福岡
'************************************************************************
Dim xSql
Dim xTemp
Dim xDenpyoOutputPtnData()

	afGetDenpyoOutputPtn = False
	
	'M_伝票抽出設定_ﾊﾟﾀｰﾝよりﾊﾟﾀｰﾝIDを取得
	xSql = "SELECT ﾊﾟﾀｰﾝID FROM M_伝票抽出設定_ﾊﾟﾀｰﾝ WHERE 企業CD=" & aplngKigyoCd
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,xTemp,xDenpyoOutputPtnData,False)
	Case SQL_DATA_NONE
		apblnDenpyoOutputPtnFlg = False	'M_伝票抽出設定_ﾊﾟﾀｰﾝ = 無
	Case SQL_NG
		Call csOutputLogtxt(Err.Number, "afGetDenpyoOutputPtn(kensaku.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
		asHTMLComment(xSql)
		Call asErrorHTML(99)
		Exit Function
	Case Else
		apblnDenpyoOutputPtnFlg = True	'M_伝票抽出設定_ﾊﾟﾀｰﾝ = 有
	End Select
	
	afGetDenpyoOutputPtn = True	

End Function
'Add -E- Rev 13.1.29 Fukuoka

Sub asMakeHTML()
'************************************************************************
'*  関数名      : Sub asMakeHTML()
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2004/09/29 Ver 001 版数を001とする  by 山村
'*              : 2006/09/14 Ver 6.9.14 FC対応＆店舗利用対応  by T.Yoshimura
'*              : 2011/01/12 Ver 11.1.12 年始に仕入日に本日年が指定できないバグ修正 by M.Iiduka
'*              : Rev 13.1.29 納品先追加対応(広島駅弁当) by 福岡
'*              : Rev 22.1.6   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
Dim xYear_F
Dim xMonth_F
Dim xDay_F
Dim xYear_T
Dim xMonth_T
Dim xDay_T
Dim shiboriRow
Dim xTodayYear

Dim xIdx
Dim xDisabled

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
function ajSubmit()
{
	if (afKensakuCheck()==false){
		return false;
	}
	frmKensaku.submit();
}

// Add -S- Rev 13.1.29 Fukuoka
function ajSubmitDL()
{
	frmOutputedDL.submit();
}
// Add -E- Rev 13.1.29 Fukuoka

//対象日チェック(プレビューボタン押下時)
function afKensakuCheck()
{
//日付チェック
// Add -S- Rev 13.1.29 Fukuoka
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
// Add -E- Rev 13.1.29 Fukuoka
	//妥当性チェック
	<% csChkDate "document.frmKensaku.selFromYear","document.frmKensaku.selFromMonth","document.frmKensaku.selFromDay" %>
	<% csChkDate "document.frmKensaku.selToYear","document.frmKensaku.selToMonth","document.frmKensaku.selToDay" %>
	//大小比較チェック
	<% csDatecompare "document.frmKensaku.selFromYear","document.frmKensaku.selFromMonth","document.frmKensaku.selFromDay","document.frmKensaku.selToYear","document.frmKensaku.selToMonth","document.frmKensaku.selToDay" %>

//食材コードチェック
	//全角→半角
	csFuncToHankaku(document.frmKensaku.txtSyokuFrom);
	csFuncToHankaku(document.frmKensaku.txtSyokuTo);
	//英数値ﾁｪｯｸ
	if (csFuncChkSyokuzaiCd(document.frmKensaku.txtSyokuFrom,'食材コード',true)==false){return false};
	if (csFuncChkSyokuzaiCd(document.frmKensaku.txtSyokuTo,'食材コード',true)==false){return false};
	//桁数ﾁｪｯｸ
	if (csFuncChkLength(document.frmKensaku.txtSyokuFrom,13)==false){return false};
	if (csFuncChkLength(document.frmKensaku.txtSyokuTo,13)==false){return false};
	//大小ﾁｪｯｸ
	if (csFuncNumcompare(document.frmKensaku.txtSyokuFrom,document.frmKensaku.txtSyokuTo)==false){return false;};

//食材名称
	//Byteﾁｪｯｸ
	if (csFuncChkLength(document.frmKensaku.txtSyokuNm,50)==false){return false};
	//SQLﾁｪｯｸ(不正文字が入力されてないか)
	if (csFuncChkSQL(document.frmKensaku.txtSyokuNm)==false){return false};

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
		if(DeleteWindow.closed == false) {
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
<%
'Add -S- Rev 13.1.29 Fukuoka
If apblnDenpyoOutputPtnFlg = True Then
%>
<body onload="afInitialize();frmReload.submit();frmOutputedDL.submit();" onunload="afCloseWindow();">
<%
Else
'Add -E- Rev 13.1.29 Fukuoka
%>		
<body onload="afInitialize();frmReload.submit();" onunload="afCloseWindow();">
<%
'Add -S- Rev 13.1.29 Fukuoka
End If
'Add -E- Rev 13.1.29 Fukuoka
%>	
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
<%	For xIdx = 0 To apintDLSyukeiCnt %>
				<option value="<%= right("000" & apstrDLSyukeiData(2, xIdx), 3) & apstrDLSyukeiData(3, xIdx) %>"><%= apstrDLSyukeiData(3, xIdx) %></option>
<%	Next %>
			</select>
		</td>
	</tr>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>" WIDTH="13%">
			<font color="white">組織</font>
		</td>
		<td nowrap colspan="4" BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			<input type="checkbox" name="chkSoshikiK" id="idchkSoshikiK" value="1"><label for="idchkSoshikiK">企業</label>
			<input type="checkbox" name="chkSoshikiC" id="idchkSoshikiC" value="1"><label for="idchkSoshikiC">地区</label>
			<input type="checkbox" name="chkSoshikiG" id="idchkSoshikiG" value="1"><label for="idchkSoshikiG">業態</label>
			<input type="checkbox" name="chkSoshikiT" id="idchkSoshikiT" value="1"><label for="idchkSoshikiT">店舗</label>
			<input type="checkbox" name="chkSoshikiB" id="idchkSoshikiB" value="1"><label for="idchkSoshikiB">部門</label>
		</td>
	</tr>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">伝票</font>
		</td>
		<td nowrap colspan="4" BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			<input type="checkbox" name="chkDenpyoH"  id="idchkDenpyoH"  value="1"><label for="idchkDenpyoH">日付</label>
			<input type="checkbox" name="chkDenpyoS"  id="idchkDenpyoS"  value="1"><label for="idchkDenpyoS">仕入先</label>
			<input type="checkbox" name="chkDenpyoK"  id="idchkDenpyoK"  value="1"><label for="idchkDenpyoK">科目</label>
			<input type="checkbox" name="chkDenpyoD"  id="idchkDenpyoD"  value="1"><label for="idchkDenpyoD">伝票</label>
			<input type="checkbox" name="chkDenpyoDM" id="idchkDenpyoDM" value="1"><label for="idchkDenpyoDM">伝票明細</label>
		</td>
	</tr>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">食材</font>
		</td>
		<td nowrap colspan="4" BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			<input type="checkbox" name="chkSyokuzaiD" id="idchkSyokuzaiD" value="1"><label for="idchkSyokuzaiD">大分類</label>
			<input type="checkbox" name="chkSyokuzaiC" id="idchkSyokuzaiC" value="1"><label for="idchkSyokuzaiC">中分類</label>
			<input type="checkbox" name="chkSyokuzaiS" id="idchkSyokuzaiS" value="1"><label for="idchkSyokuzaiS">食材</label>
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
<%
	If apintFCZeeCnt > 0 Then
		shiboriRow = 12
	Else
		shiboriRow = 11
	End If
%>		<td rowspan="<% = shiboriRow %>" BGCOLOR="<% =BGCOLOR_TABLE_GTITLE %>" ALIGN="center">
			<font color="white">絞込条件</font>
		</td>
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">検索日付</font>
		</td>
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_FIELD %>" WIDTH="20%">
			<input type="radio" name="rdoDatePtn" id="idrdoDatePtn_0" value="発注日" onclick="idDate.innerText=this.value">
				<label for="idrdoDatePtn_0">発注日</label>
			<input type="radio" name="rdoDatePtn" id="idrdoDatePtn_1" value="仕入日" onclick="idDate.innerText=this.value" checked>
				<label for="idrdoDatePtn_1">仕入日</label>
			<br>
			<input type="radio" name="rdoDatePtn" id="idrdoDatePtn_2" value="精算仕入日" onclick="idDate.innerText=this.value">
				<label for="idrdoDatePtn_2">精算仕入日</label>
		</td>
		<td BGCOLOR="<% =PURCHASE_TABLE_TITLE %>" WIDTH="10%">
			<font color="white" id="idDate">仕入日</font>
		</td>
		<td nowrap colspan="2" BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
<%
'Add -S- Rev 13.1.29 Fukuoka
	'管理者以外の年はセレクトボックス
	If Cstr(Session("ComType")) <> CON_ASPIT Then
%>
			<!--年From-->
			<select size="1" name="selFromYear" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiFrom();">
<%
'Upd -S- Rev 13.1.29 Fukuoka
'	For xIdx = xTodayYear-2 To xTodayYear
	For xIdx = xTodayYear-2 To xTodayYear+1
'Upd -E- Rev 13.1.29 Fukuoka
		Response.Write vbTab & vbTab & vbTab & vbTab
		If CInt(xIdx) = CInt(xYear_F) Then
			Response.Write "<option value=""" & xIdx & """ selected>" & xIdx & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & xIdx & """>" & xIdx & "</option>" & vbCRLF
		End If
	Next
%>			</select>年
<%
'Add -S- Rev 13.1.29 Fukuoka
	'管理者の年はテキストボックス
	Else
%>
			<!--年From-->
			<input type="text" name="selFromYear" style="HEIGHT: 20px; WIDTH: 40px; ime-mode:disabled;" value="<%=xTodayYear%>" maxlength="4" onChange="afGetYoubiFrom();">年
<%
	End If
'Add -E- Rev 13.1.29 Fukuoka
%>
			<!--月From-->
			<select size="1" name="selFromMonth" style="HEIGHT: 20px; WIDTH: 42px" onChange="afGetYoubiFrom();">
<%
	For xIdx = 1 To 12
		Response.Write vbTab & vbTab & vbTab & vbTab
		If CInt(xIdx) = CInt(xMonth_F) Then
			Response.Write "<option value=""" & cfZeroFmt(xIdx,2) & """ selected>" & xIdx & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & cfZeroFmt(xIdx,2) & """>" & xIdx & "</option>" & vbCRLF
		End If
	Next
%>			</select>月
			<!--日From-->
			<select size="1" name="selFromDay" style="HEIGHT: 20px; WIDTH: 42px" onChange="afGetYoubiFrom();">
<%
	For xIdx = 1 To 31
		Response.Write vbTab & vbTab & vbTab & vbTab
		If CInt(xIdx) = CInt(xDay_F) Then
			Response.Write "<option value=""" & cfZeroFmt(xIdx,2) & """ selected>" & xIdx & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & cfZeroFmt(xIdx,2) & """>" & xIdx & "</option>" & vbCRLF
		End If
	Next
%>			</select>日
			<font id="YoubiFrom"></font>&nbsp;～　
			<input type="hidden" name="hidFromDate" value="<%=apstrFromDate%>">
			<br>
<%			
'Add -S- Rev 13.1.29 Fukuoka
	'管理者以外の年はセレクトボックス
	If Cstr(Session("ComType")) <> CON_ASPIT Then
%>
			<!--年To-->
			<select size="1" name="selToYear" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiTo();">
<%
'Upd -S- Rev 13.1.29 Fukuoka
'	For xIdx = xTodayYear-2 To xTodayYear
	For xIdx = xTodayYear-2 To xTodayYear+1
'Upd -E- Rev 13.1.29 Fukuoka
		Response.Write vbTab & vbTab & vbTab & vbTab
		If CInt(xIdx) = CInt(xYear_T) Then
			Response.Write "<option value=""" & xIdx & """ selected>" & xIdx & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & xIdx & """>" & xIdx & "</option>" & vbCRLF
		End If
	Next
%>			</select>年
<%
'Add -S- Rev 13.1.29 Fukuoka
	'管理者の年はテキストボックス
	Else
%>
			<!--年From-->
			<input type="text" name="selToYear" style="HEIGHT: 20px; WIDTH: 40px; ime-mode:disabled;" value="<%=xTodayYear%>" maxlength="4" onChange="afGetYoubiTo();">年
<%
	End If
'Add -E- Rev 13.1.29 Fukuoka
%>
			<!--月To-->
			<select size="1" name="selToMonth" style="HEIGHT: 20px; WIDTH: 42px" onChange="afGetYoubiTo();">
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
			<!--日To-->
			<select size="1" name="selToDay" style="HEIGHT: 20px; WIDTH: 42px" onChange="afGetYoubiTo();">
<%
	For xIdx = 1 To 31
		Response.Write vbTab & vbTab & vbTab & vbTab
		If CInt(xIdx) = CInt(xDay_T) Then
			Response.Write "<option value=""" & cfZeroFmt(xIdx,2) & """ selected>" & xIdx & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & cfZeroFmt(xIdx,2) & """>" & xIdx & "</option>" & vbCRLF
		End If
	Next
%>			</select>日
			<font id="YoubiTo"></font>
			<input type="hidden" name="hidToDate" value="<%=apstrToDate%>">
		</td>
	</tr>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">出荷確定</font>
		</td>
		<td nowrap colspan="4" BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			<input type="radio" name="rdoShukka" id="rdoShukka_0" value="0"><label for="rdoShukka_0">済</label>
			<input type="radio" name="rdoShukka" id="rdoShukka_1" value="1"><label for="rdoShukka_1">未</label>
			<input type="radio" name="rdoShukka" id="rdoShukka_2" value="2" checked><label for="rdoShukka_2">全て</label>
		</td>
	</tr>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">伝票</font>
		</td>
		<td nowrap colspan="4" BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			<input type="radio" name="rdoDenpyo" id="rdoDenpyo_0" value="0" checked><label for="rdoDenpyo_0">全伝票</label>
			<input type="radio" name="rdoDenpyo" id="rdoDenpyo_1" value="1"><label for="rdoDenpyo_1">発注入力分</label>
			<input type="radio" name="rdoDenpyo" id="rdoDenpyo_2" value="4"><label for="rdoDenpyo_2">新規伝票</label>
			<input type="radio" name="rdoDenpyo" id="rdoDenpyo_3" value="2"><label for="rdoDenpyo_3">追加伝票</label>
			<input type="radio" name="rdoDenpyo" id="rdoDenpyo_4" value="3"><label for="rdoDenpyo_4">返品伝票</label>
		</td>
	</tr>
	<tr height="22px">
		<td colspan="5" BGCOLOR="white">
			&nbsp;全伝票＝発注入力分＋新規伝票<br>
			&nbsp;新規伝票＝追加伝票(伝票区分が『仕入』)＋返品伝票(伝票区分が『返品』)
		</td>
	</tr>
<%
	If apintFCZeeCnt > 0 Then
%>	<tr height="22px">
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">企業(E)</font>
		</td>
		<td nowrap colspan="4" BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			<select name="selKigyo" style="width:100%" onchange="ajChgZeeKigyoCd(this.selectedIndex)">
<%		Call csMakeList2(apstrFCZeeData,0,1,"NOSELECT",True,aplngKigyoCd,apintFCZeeCnt,4)%>
			</select>
		</td>
	</tr>
<%
	Else
		'敢えて企業CD=aplngKigyoCd=Session("wk_ComCD")を渡さない
%>	<input type="hidden" name="selKigyo" value="">
<%
	End If
%>	<tr height="22px">
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">地区</font></td>
		<td nowrap colspan="2" BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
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
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>" WIDTH="10%">
			<font color="white">業態</font>
		</td>
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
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
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">店舗</font>
		</td>
		<td nowrap colspan="2" BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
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
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">部門</font>
		</td>
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			<select name="selBumon" size="3" style="width:100%" multiple>
<%
		If apintFCZeeCnt = 0 Then
			Call csMakeList2(apstrBumonData,0,1,"NOSELECT",True,NULL,apintBumonCnt,4)
		End If
%>			</select>
		</td>
	</tr>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">仕入先</font>
		</td>
		<td nowrap colspan="2" BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			<select name="selShiire" size="3" style="width:100%" multiple>
<%
		If apintFCZeeCnt = 0 Then
			Call csMakeList2(apstrShireData,0,1,"NOSELECT",True,NULL,apintShireCnt,4)
		End If
%>			</select>
		</td>
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">科目</font>
		</td>
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			<select name="selKamoku" size="3" style="width:100%" multiple>
<%
		If apintFCZeeCnt = 0 Then
			Call csMakeList2(apstrKamokuData,0,1,"NOSELECT",True,NULL,apintKamokuCnt,4)
		End If
%>			</select>
		</td>
	</tr>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">食材分類<br>【】中分類</font></td>
		<td nowrap colspan="4" BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			<select name="selDBunrui" size="3" style="width:100%" multiple>
<%
		If apintFCZeeCnt = 0 Then
			Call csMakeList2(apstrDBunruiData,0,1,"NOSELECT",True,NULL,apintDBunruiCnt,4)
		End If
%>			</select>
		</td>
	</tr>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">食材ｺｰﾄﾞ</font>
		</td>
		<td nowrap colspan="4" BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			<input type="text" name="txtSyokuFrom" style="width:130px; ime-mode:disabled;" maxlength="13">～
			<input type="text" name="txtSyokuTo"   style="width:130px; ime-mode:disabled;" maxlength="13">
		</td>
	</tr>
	<tr height="22px">
		<td nowrap BGCOLOR="<% =PURCHASE_TABLE_TITLE %>">
			<font color="white">食材名</font>
		</td>
		<td nowrap colspan="4" BGCOLOR="<% =PURCHASE_TABLE_FIELD %>">
			＊<input type="text" name="txtSyokuNm" style="width:250px; ime-mode:active;" maxlength="50">＊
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
		<input type="button" name="btnDelDLPattern" value="DLﾊﾟﾀｰﾝ削除" style="width:120px" onclick="afPopupDelWindow();" <%= xDisabled %>>
		<input type="button" name="btnReset" value="リセット" style="width:120px" onclick="afReset();idDate.innerText='仕入日';">
		<input type="button" name="btnSubmit" value="項目選択≫" style="width:120px" onclick="ajSubmit();">
		<%'Add -S- Rev 13.1.29 Fukuoka%>
		<input type="hidden" name="hidSubmit" value="0"><%'0 = frmKensakuからSubmit%>
<%
		If apblnDenpyoOutputPtnFlg = True Then
%>		
		<input type="button" name="btnOutputedDL" value="抽出済ﾀﾞｳﾝﾛｰﾄﾞ≫" style="width:120px" onclick="ajSubmitDL();">
<%
		End If
%>		
		<%'Add -E- Rev 13.1.29 Fukuoka%>
	</center>
</form>
	<form action="popdelete.asp" method="post" name="frmDeleteWindow" target="DeleteWindow">
		<input type="hidden" name="hidPopKigyoCd">
		<input type="hidden" name="hidPopUserId">
	</form>
	<form action="../null.asp" method="post" name="frmReload" onsubmit="return false;" target="fraDL">
	</form>
	<%'Add -S- Rev 13.1.29 Fukuoka%>
	<form action="meisai.asp" method="POST" name="frmOutputedDL" target="fraDL">
		<input type="hidden" name="hidSubmit" value="1"><%'1 = frmOutputedDLからSubmit%>
	</form>
	<%'Add -E Rev 13.1.29 Fukuoka%>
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


Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成（GSF210では開発時のみ使用）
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

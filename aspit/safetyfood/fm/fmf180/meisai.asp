<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面表示
'*  備考        :
'*  更新履歴    : 2010/10/14 Ver 001 新規作成  by 神田
'*              : 2012/02/10 Rev 12.2.10  関連有無の条件にASPIT使用期間を追加 by 酒匂
'*              : 2014/06/27 Rev 14.6.27 カレンダー追加  by 樋野
'*              : Rev 15.5.13 商品関連は、M_FDB商品情報_商品基本他 も存在して商品関連有りとする様修正 by tamura
'*              : Rev 16.7.21 上記修正は、M_FDB商品関連_企業 には不要な条件であったため修正 by 土井
'*              : Rev 22.1.11  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.1.14 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type"  Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>

<%
'▼▼変数・定数宣言▼▼

Dim apintUpFlg			'更新ﾌﾗｸﾞ
Dim apstrSessionID		'SESSIONID
Dim apstrDateTime		'引継日時
Dim aplngKigyoCd		'引継企業CD
Dim aplngGyoshaCd		'引継業者CD
Dim aplngShokuzaiCdFrom	'引継企業食材ｺｰﾄﾞFrom
Dim aplngShokuzaiCdTo	'引継企業食材ｺｰﾄﾞTo
Dim apstrShokuzaiNm		'引継企業食材名称
Dim aplngShokuDate		'引継企業食材更新
Dim apintFdbumu			'引継関連商品有無
Dim apstrTblData()		'検索結果ﾃﾞｰﾀ
Dim apblnResultFlg		'検索結果ﾌﾗｸﾞ
Dim aplngTotalData		'検索ﾃﾞｰﾀ総数
Dim apintHyojiKensu		'明細部に表示件数
Dim apintErrorpFlg		'ｴﾗｰｽｷｯﾌﾟﾌﾗｸﾞ
Dim apintSkipFlg		'ｽｷｯﾌﾟﾌﾗｸﾞ
Dim apintRcdNum			'ﾚｺｰﾄﾞﾅﾝﾊﾞｰ
Dim aplngSelGShokuCd	'選択業者食材ｺｰﾄﾞ
Dim aplngSelGShokuNm	'選択業者食材名称
Dim aplngSelGyoshaCd	'選択業者CD
Dim aplngSelGyoshaNm	'選択業者名(仕入名称)
Dim aplngSelectIndex	'選択INDEX
Dim aplngSelKShokuCd	'選択企業食材ｺｰﾄﾞ
Dim aplngSelKShokuNm	'選択企業食材名称

'** WM取得情報 **
Const P_CON_KSHOKUCD	= 0	'企業食材CD
Const P_CON_KSHOKUNM	= 1	'企業食材名称
Const P_CON_KIKAKU		= 2	'企業食材規格
Const P_CON_GYOSHANM	= 3	'業者名称
Const P_CON_GYOSHACD	= 4	'業者CD
Const P_CON_GSHOKUCD	= 5	'業者食材CD
Const P_CON_GSHOKUNM	= 6	'業者食材名称
Const P_CON_SELECTFLG	= 7	'選択ﾌﾗｸﾞ
Const P_CON_MAKERCD		= 8 'ﾒｰｶｰｺｰﾄﾞ
Const P_CON_MAKERPCD	= 9 'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
Const P_CON_KYOTUCD		= 10'共通商品ｺｰﾄﾞ
Const P_CON_FDBFLG		= 11'FDBFLG
Const P_CON_FDBSHOHINNM = 12'FDB商品名称
Const P_CON_KANRENFLG	= 13'企業関連ﾌﾗｸﾞ【1:M_FDB商品関連_企業に登録されている / 0:M_FDB商品関連に登録or関連付無し】
Const P_CON_SHOHINFLG	= 14'企業商品ﾌﾗｸﾞ【1:自社(企業)登録商品 / 0:自社登録商品でない】

'▲▲変数・定数宣言▲▲

	'ﾒｲﾝ
	Call Main
	
Sub Main()

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub

	'DB接続
	If Not cfConnectDatabase Then 
		Call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(meisai.asp)" & err.Description, "Error","fmf180")
		Exit Sub
	End If
	
	'更新ﾌﾗｸﾞ
	apintUpFlg=Request("hidUpFlg")
	
	'ｾｯｼｮﾝID/現在日時
	If apintUpFlg <> "" Then
		apstrSessionID=request("hidSessionID")
		apstrDateTime=request("hidDateTime")
	Else
		apstrSessionID = session.SessionID
		apstrDateTime  = cfSetDatetime	
	End If
	
	'企業CD
	aplngKigyoCd = Session("Wk_ComCD")
	'表示件数				
	apintHyojiKensu = Request("selKensu")
	'検索開始レコード位置設定
	apintRcdNum = clng(Request("hidRcdNumber"))

'検索部の引継情報↓
	'業者CD(仕入先ｺｰド)
	If InStr(Request("selShiire"), "NOSELECT") > 0 Then
	    Redim aplngGyoshaCd(0)
	    aplngGyoshaCd(0) = "NOSELECT"
	Else
		aplngGyoshaCd = Split(Request("selShiire"),", ")
	End If
	'企業食材ｺｰドFrom
	aplngShokuzaiCdFrom = Request("txtShokuzaiCdFrom")	
	'企業食材ｺｰドTo
	aplngShokuzaiCdTo = Request("txtShokuzaiCdTo")	
	'企業食材名称
	apstrShokuzaiNm = Request("txtShokuzaiNm")
	'業者食材更新
	If Request("selDateY") <> "99" And Request("selDateY") <> "" Then
		aplngShokuDate = format(Request("selDateY") & "/" & Request("selDateM") & "/" & Request("selDateD"),"yyyy/mm/dd")
	End If
	'FDB関連商品有無
	apintFdbumu = Request("rdoFdbumu")
	
	
	'ｴﾗｰ時Javascriptを書出さない
	apintErrorpFlg=False
	 
	Select Case apintUpFlg
	'**前／次ﾍﾟｰｼﾞﾎﾞﾀﾝ押下時（更新無）**
    Case "0"
		'明細表示
		Call asMeisaiHTML
	
	'**前／次ﾍﾟｰｼﾞﾎﾞﾀﾝ押下時（更新有)**
	Case "1"
		'WKﾃﾞｰﾀ更新
		If Not(afWKUpdate) Then Exit Sub
		'明細表示
		Call asMeisaiHTML
	
	'**FDB関連付けﾎﾞﾀﾝ押下時**
	Case "5"
		'WKﾃﾞｰﾀ更新
		If Not(afWKUpdate) Then Exit Sub
		'選択ﾁｪｯｸ
		If Not(afSelectCheck) Then Exit Sub
		'明細表示
		Call asMeisaiHTML
	
	'**FDB関連付け削除ﾎﾞﾀﾝ押下時**
	Case "6"
		'WKﾃﾞｰﾀ更新
		If Not(afWKUpdate) Then Exit Sub
		'ﾃﾞｰﾀ削除
		If Not(afDelete) Then Exit Sub		
		'明細表示
		Call asMeisaiHTML
	
	'**FDB関連付け削除ﾎﾞﾀﾝ押下後(画面表示)**
	Case "7"
		'SessionIDと作成日時をｾｯﾄ
		apstrSessionID = session.SessionID		
		apstrDateTime  = cfSetDatetime
		'ﾜｰｸﾃｰﾌﾞﾙ作成
		If Not(afInsdate) Then Exit Sub
		'ﾜｰｸﾃｰﾌﾞﾙ(選択ﾌﾗｸﾞ)の更新
		If Not(afUpdateSelectFlg) Then Exit Sub
		'明細表示
		Call asMeisaiHTML

   	'**初期表示**
	Case Else
	    'ﾜｰｸﾃｰﾌﾞﾙ作成
        If Not(afInsdate) Then Exit Sub
		'明細表示
		Call asMeisaiHTML
	End Select
	
	'ｴﾗｰ時Javascriptを書出さない
	If apintErrorpFlg=False Then
		'javascript書出
		Call asJavascript()
	End If
	
	'DB接続解除
	Call cfCloseDatabase
End Sub
%>

<%
Function afInsdate()
'************************************************************************
'*  関数名　　: Function afInsdate() 
'*  版数　　　: 002
'*  機能概要　: ﾜｰｸﾃｰﾌﾞﾙ(WM_FDB商品企業食材情報)の作成
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/10/14 Ver 001 新規作成  by 神田
'*            : 2014/06/27 Ver 002 承認済みを条件追加  by 樋野
'*            : Rev 15.5.13 商品関連は、M_FDB商品情報_商品基本他 も存在して商品関連有りとする様修正 by tamura
'*            : Rev 16.7.21 上記修正は、M_FDB商品関連_企業 には不要な条件であったため修正 by 土井
'************************************************************************
Dim xSql
Dim xIdx
Dim xCnt
on error resume next

	afInsdate = False
	
	'ﾜｰｸの削除
	xSql = xSql & " DELETE FROM WM_FDB商品企業食材情報"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrDateTime & "'"
	objConn.execute xSql ,xCnt
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afInsdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf180")
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If
	
	'SQL文作成
	xSql = "INSERT INTO WM_FDB商品企業食材情報 "
	'**** SELECT項目 ****
	xSql = xSql & "SELECT "
	xSql = xSql & "'" &  apstrSessionID & "' AS SESSIONID"
	xSql = xSql & ",'" & apstrDateTime & "' AS 作成日時"
	xSql = xSql & ","  & aplngKigyoCd & " AS 企業CD"
	xSql = xSql & ",M_業者企業食材.企業食材CD"
	xSql = xSql & ",M_業者企業食材.企業食材名称"
	xSql = xSql & ",M_業者企業食材.規格"
	xSql = xSql & ",M_業者企業食材.業者CD"
	xSql = xSql & ",M_仕入先.仕入先略称"
	xSql = xSql & ",M_業者企業食材.業者食材CD"
	xSql = xSql & ",M_業者企業食材.業者食材名称"
	xSql = xSql & ",M_業者企業食材.規格"
	xSql = xSql & ",ISNULL(M_関連.ﾒｰｶｰｺｰﾄﾞ,'')"
	xSql = xSql & ",ISNULL(M_関連.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ,'')"
	xSql = xSql & ",ISNULL(M_関連.共通商品ｺｰﾄﾞ,'')"
	xSql = xSql & ",ISNULL(M_関連.FDBFLG,0)"
	xSql = xSql & ",ISNULL(M_関連.商品名・長,'')"
	xSql = xSql & ",0 AS 選択ﾌﾗｸﾞ"
	xSql = xSql & ",ISNULL(M_関連.企業関連ﾌﾗｸﾞ,0)"	
	'**** FROMﾃｰﾌﾞﾙ ****
	xSql = xSql & " FROM M_業者企業食材 "
	' M_企業選択のJOIN 
	xSql = xSql & " INNER JOIN M_企業選択"
	xSql = xSql & "  ON  M_業者企業食材.業者CD=M_企業選択.仕入先CD"
	xSql = xSql & "  AND M_業者企業食材.企業CD=M_企業選択.企業CD "
	' M_仕入先のJOIN
	xSql = xSql & " LEFT JOIN M_仕入先"
	xSql = xSql & "  ON M_業者企業食材.業者CD = M_仕入先.仕入先CD"
	' 商品関連ﾃｰﾌﾞﾙと商品情報のJOIN
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql &			" SELECT ISNULL(WK_関連_企業.業者CD,WK_関連.業者CD) AS 業者CD"
	xSql = xSql &			" ,ISNULL(WK_関連_企業.企業CD,WK_関連.企業CD) AS 企業CD"
	xSql = xSql &			" ,ISNULL(WK_関連_企業.業者食材CD,WK_関連.業者食材CD) AS 業者食材CD"
	xSql = xSql &			" ,ISNULL(WK_関連_企業.ﾒｰｶｰｺｰﾄﾞ,WK_関連.ﾒｰｶｰｺｰﾄﾞ) AS ﾒｰｶｰｺｰﾄﾞ"
	xSql = xSql &			" ,ISNULL(WK_関連_企業.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ,WK_関連.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ) AS ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ"
	xSql = xSql &			" ,ISNULL(WK_関連_企業.共通商品ｺｰﾄﾞ,WK_関連.共通商品ｺｰﾄﾞ) AS 共通商品ｺｰﾄﾞ"
	xSql = xSql &			" ,ISNULL(WK_関連_企業.ITFｺｰﾄﾞ,WK_関連.ITFｺｰﾄﾞ) AS ITFｺｰﾄﾞ"
	xSql = xSql &			" ,ISNULL(WK_関連_企業.FDBFLG,WK_関連.FDBFLG) AS FDBFLG"
	xSql = xSql &			" ,ISNULL(WK_関連_企業.商品情報有無,WK_関連.商品情報有無) AS 商品情報有無"
	xSql = xSql &			" ,ISNULL(WK_関連_企業.商品名・長,WK_関連.商品名・長) AS 商品名・長"
	xSql = xSql &			" ,CASE WHEN WK_関連_企業.企業CD IS NULL THEN 0 ELSE 1 END AS 企業関連ﾌﾗｸﾞ"
	xSql = xSql &			" FROM"
	xSql = xSql &			" ("
	xSql = xSql &				" SELECT M_FDB商品関連.*"
	xSql = xSql &				"      , CASE WHEN M_FDB商品情報_商品基本他.業者CD Is Not Null "
	xSql = xSql &				"             THEN 1"
	xSql = xSql &				"             ELSE 0 END As 商品情報有無"
	xSql = xSql &				"      , ISNULL(M_FDB商品情報_商品基本他.商品名・長,'') AS 商品名・長"
	xSql = xSql &				" FROM M_FDB商品関連"
	xSql = xSql &				" INNER JOIN"
	xSql = xSql &				"        (SELECT MAX(企業CD) AS 企業CD,業者CD , 業者食材CD"
	xSql = xSql &				"         FROM M_FDB商品関連"
	xSql = xSql &				"         WHERE (企業CD = " & aplngKigyoCd & " OR 企業CD = 0)"
	xSql = xSql &				"         GROUP BY 業者CD , 業者食材CD"
	xSql = xSql &				"        ) WK_TBL"
	xSql = xSql &				"   ON M_FDB商品関連.企業CD = WK_TBL.企業CD"
	xSql = xSql &				"  AND M_FDB商品関連.業者CD = WK_TBL.業者CD"
	xSql = xSql &				"  AND M_FDB商品関連.業者食材CD = WK_TBL.業者食材CD"
	xSql = xSql &				" INNER JOIN"
	xSql = xSql &				" M_FDB商品情報_商品基本他"
	xSql = xSql &				"   ON M_FDB商品関連.ﾒｰｶｰｺｰﾄﾞ = M_FDB商品情報_商品基本他.ﾒｰｶｰｺｰﾄﾞ"
	xSql = xSql &				"  AND M_FDB商品関連.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = M_FDB商品情報_商品基本他.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ"
	xSql = xSql &				"  AND M_FDB商品関連.共通商品ｺｰﾄﾞ = M_FDB商品情報_商品基本他.共通商品ｺｰﾄﾞ"
	xSql = xSql &               "  AND M_FDB商品情報_商品基本他.業者CD = (SELECT CASE WHEN M_FDB商品関連.FDBFLG = 1 THEN 0 ELSE M_FDB商品関連.業者CD END )"
	xSql = xSql &				" LEFT JOIN"
	xSql = xSql &				" M_FDBASPIT使用期間 WITH(NOLOCK)" 'ASPIT使用期間考慮
	xSql = xSql &				"   ON M_FDB商品情報_商品基本他.業者CD = M_FDBASPIT使用期間.業者CD"
	xSql = xSql &				"  AND M_FDB商品情報_商品基本他.メーカーコード = M_FDBASPIT使用期間.メーカーコード"
	xSql = xSql &				"  AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
	xSql = xSql &				"  AND M_FDB商品情報_商品基本他.共通商品コード = M_FDBASPIT使用期間.共通商品コード"
	xSql = xSql &				" WHERE (M_FDB商品関連.企業CD = " & aplngKigyoCd & " OR M_FDB商品関連.企業CD = 0)"
	xSql = xSql &               "   AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用開始日, '') = ''"
	xSql = xSql &               "         THEN '0000/00/00'"
	xSql = xSql &               "         ELSE M_FDBASPIT使用期間.ASPIT使用開始日"
	xSql = xSql &               "       END <= '" & Format(now(),"yyyy/mm/dd") & "'"
	xSql = xSql &               "   AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用終了日, '') = ''"
	xSql = xSql &               "         THEN '9999/99/99'"
	xSql = xSql &               "         ELSE M_FDBASPIT使用期間.ASPIT使用終了日"
	xSql = xSql &               "       END >= '" & Format(DateAdd("yyyy",-1,now()),"yyyy/mm/dd") & "'"	'終了日＋1年まで
	xSql = xSql &			" ) WK_関連"
	xSql = xSql &			" FULL OUTER JOIN"
	xSql = xSql &			" ("
	xSql = xSql &				" SELECT M_FDB商品関連_企業.*"
	xSql = xSql &				"      , CASE WHEN M_FDB商品情報_商品基本他.業者CD Is Not Null OR M_FDB商品情報_商品基本他_企業.企業CD Is Not Null"
	xSql = xSql &				"             THEN 1"
	xSql = xSql &				"             ELSE 0 END As 商品情報有無"
	xSql = xSql &				"      , ISNULL(M_FDB商品情報_商品基本他_企業.商品名・長,ISNULL(M_FDB商品情報_商品基本他.商品名・長,'')) AS 商品名・長"
	xSql = xSql &				" FROM M_FDB商品関連_企業"
	xSql = xSql &				" INNER JOIN"
	xSql = xSql &					"        (SELECT MAX(企業CD) AS 企業CD,業者CD , 業者食材CD"
	xSql = xSql &					"           FROM M_FDB商品関連_企業"
	xSql = xSql &					"          WHERE (企業CD = " & aplngKigyoCd & " OR 企業CD = 0)"
	xSql = xSql &					"         GROUP BY 業者CD , 業者食材CD"
	xSql = xSql &					"        ) WK_TBL"
	xSql = xSql &				"   ON M_FDB商品関連_企業.企業CD = WK_TBL.企業CD"
	xSql = xSql &				"  AND M_FDB商品関連_企業.業者CD = WK_TBL.業者CD"
	xSql = xSql &				"  AND M_FDB商品関連_企業.業者食材CD = WK_TBL.業者食材CD"
	xSql = xSql &				" LEFT JOIN"
	xSql = xSql &				" M_FDB商品情報_商品基本他"
	xSql = xSql &				"  ON M_FDB商品関連_企業.ﾒｰｶｰｺｰﾄﾞ = M_FDB商品情報_商品基本他.ﾒｰｶｰｺｰﾄﾞ"
	xSql = xSql &				"  AND M_FDB商品関連_企業.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = M_FDB商品情報_商品基本他.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ"
	xSql = xSql &				"  AND M_FDB商品関連_企業.共通商品ｺｰﾄﾞ = M_FDB商品情報_商品基本他.共通商品ｺｰﾄﾞ"
	xSql = xSql &				"  AND M_FDB商品情報_商品基本他.業者CD = (SELECT CASE WHEN M_FDB商品関連_企業.FDBFLG = 1 THEN 0 ELSE M_FDB商品関連_企業.業者CD END )"
	xSql = xSql &				" LEFT JOIN"
	xSql = xSql &				" M_FDB商品情報_商品基本他_企業"
	xSql = xSql &				"   ON M_FDB商品関連_企業.企業CD = M_FDB商品情報_商品基本他_企業.企業CD"
	xSql = xSql &				"  AND M_FDB商品関連_企業.ﾒｰｶｰｺｰﾄﾞ = M_FDB商品情報_商品基本他_企業.ﾒｰｶｰｺｰﾄﾞ"
	xSql = xSql &				"  AND M_FDB商品関連_企業.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = M_FDB商品情報_商品基本他_企業.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ"
	xSql = xSql &				"  AND M_FDB商品関連_企業.共通商品ｺｰﾄﾞ = M_FDB商品情報_商品基本他_企業.共通商品ｺｰﾄﾞ"
	xSql = xSql &				"  AND M_FDB商品情報_商品基本他_企業.企業CD = (SELECT CASE WHEN M_FDB商品関連_企業.FDBFLG = 1 THEN 0 ELSE M_FDB商品関連_企業.企業CD END )"
	xSql = xSql &				" LEFT JOIN"
	xSql = xSql &				" M_FDBASPIT使用期間_企業 M_FDBASPIT使用期間 WITH(NOLOCK)" 'ASPIT使用期間考慮
	xSql = xSql &				"   ON ISNULL(M_FDB商品情報_商品基本他_企業.企業CD,M_FDB商品情報_商品基本他.業者CD) = M_FDBASPIT使用期間.企業CD"
	xSql = xSql &				"  AND M_FDB商品関連_企業.メーカーコード = M_FDBASPIT使用期間.メーカーコード"
	xSql = xSql &				"  AND M_FDB商品関連_企業.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
	xSql = xSql &				"  AND M_FDB商品関連_企業.共通商品コード = M_FDBASPIT使用期間.共通商品コード"	
	xSql = xSql &				" WHERE (M_FDB商品関連_企業.企業CD = " & aplngKigyoCd & " OR M_FDB商品関連_企業.企業CD = 0)"
	xSql = xSql &               "   AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用開始日, '') = ''"
	xSql = xSql &               "         THEN '0000/00/00'"
	xSql = xSql &               "         ELSE M_FDBASPIT使用期間.ASPIT使用開始日"
	xSql = xSql &               "       END <= '" & Format(now(),"yyyy/mm/dd") & "'"
	xSql = xSql &               "   AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用終了日, '') = ''"
	xSql = xSql &               "         THEN '9999/99/99'"
	xSql = xSql &               "         ELSE M_FDBASPIT使用期間.ASPIT使用終了日"
	xSql = xSql &               "       END >= '" & Format(now(),"yyyy/mm/dd") & "'" '終了日当日まで
	xSql = xSql &			" ) WK_関連_企業"
	xSql = xSql &			"  ON WK_関連.業者CD = WK_関連_企業.業者CD"
	xSql = xSql &			"  AND WK_関連.業者食材CD = WK_関連_企業.業者食材CD"
	xSql = xSql & " ) M_関連"
	xSql = xSql & "  ON M_業者企業食材.業者食材CD = M_関連.業者食材CD"
	xSql = xSql & " AND M_業者企業食材.業者CD = M_関連.業者CD"
	xSql = xSql & " AND (M_業者企業食材.企業CD = M_関連.企業CD OR M_関連.企業CD = 0)"	
	'**** 条件式 ****
	xSql = xSql & " WHERE M_業者企業食材.企業CD = " & aplngKigyoCd
	xSql = xSql & " AND M_業者企業食材.商品情報管理区分 = 0 "
	xSql = xSql & " AND M_業者企業食材.企業反映日付 IS NOT NULL "			
	' 業者ｺｰﾄﾞ(仕入先ｺｰﾄﾞ)
	If aplngGyoshaCd(0) <> "NOSELECT" Then 
		For xIdx = 0 To Ubound(aplngGyoshaCd,1)
		    If Ubound(aplngGyoshaCd,1) = 0 Then
				xSql = xSql & " AND M_業者企業食材.業者CD = " & aplngGyoshaCd(xIdx)
				Exit For
		    End If
			Select Case xIdx
			Case 0
				xSql = xSql & " AND ( M_業者企業食材.業者CD = " & aplngGyoshaCd(xIdx)
			Case Ubound(aplngGyoshaCd,1)
				xSql = xSql & " OR M_業者企業食材.業者CD = " & aplngGyoshaCd(xIdx) & " ) "
			Case Else
				xSql = xSql & " OR M_業者企業食材.業者CD = " & aplngGyoshaCd(xIdx) 
			End Select
		Next
	End If
	' 企業食材ｺｰﾄﾞFrom
	If aplngShokuzaiCdFrom <> "" Then
		xSql = xSql & " AND M_業者企業食材.企業食材CD >='" & aplngShokuzaiCdFrom & "' "
	End If
	' 企業食材コードTo
	If aplngShokuzaiCdTo <> "" Then
		xSql = xSql & " AND M_業者企業食材.企業食材CD <='" & aplngShokuzaiCdTo & "' "
	End If
	' 企業食材名称
	If apstrShokuzaiNm <> "" Then
		xSql = xSql & " AND M_業者企業食材.企業食材名称 Like '%" & apstrShokuzaiNm & "%' "
	End If
	' 食材更新
	If aplngShokuDate <> "" Then
		xSql = xSql & " AND ( M_業者企業食材.修正日付 >= '" & aplngShokuDate & "' "
		xSql = xSql & " OR    M_業者企業食材.登録日付 >= '" & aplngShokuDate & "' ) "
	End If
	' FDB関連商品有無
	Select Case apintFdbumu
	Case "0"
		xSql = xSql & " AND M_関連.業者食材CD IS NULL "
	Case "1"
		xSql = xSql & " AND M_関連.業者食材CD IS NOT NULL "
	End Select
	
	'**** 表示順 ****
	xSql = xSql & " ORDER BY M_業者企業食材.企業食材CD,M_仕入先.仕入先CD"
 
    objConn.execute xSql

	If err<>0 Then
		Call csOutputLogTxt(err.number, "afInsdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf180")
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If
	
	afInsdate = True
		
End Function
%>

<%
Function afSelectWKData()
'************************************************************************
'*  関数名　　: Function afSelectWKData()
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/10/14 Ver 001 新規作成  by 神田
'************************************************************************
Dim xSql

	afSelectWKData = False

	'SQL文作成
	xSql = " SELECT"
	xSql = xSql &  " WM_FDB商品企業食材情報.企業食材CD"
	xSql = xSql & " ,WM_FDB商品企業食材情報.企業食材名称"
	xSql = xSql & " ,WM_FDB商品企業食材情報.企業食材規格"
	xSql = xSql & " ,WM_FDB商品企業食材情報.業者名称"
	xSql = xSql & " ,WM_FDB商品企業食材情報.業者CD"
	xSql = xSql & " ,WM_FDB商品企業食材情報.業者食材CD"
	xSql = xSql & " ,WM_FDB商品企業食材情報.業者食材名称"
	xSql = xSql & " ,WM_FDB商品企業食材情報.選択ﾌﾗｸﾞ"
	xSql = xSql & " ,WM_FDB商品企業食材情報.ﾒｰｶｰｺｰﾄﾞ"
	xSql = xSql & " ,WM_FDB商品企業食材情報.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ"
	xSql = xSql & " ,WM_FDB商品企業食材情報.共通商品ｺｰﾄﾞ"
	xSql = xSql & " ,WM_FDB商品企業食材情報.FDBFLG"
	xSql = xSql & " ,WM_FDB商品企業食材情報.FDB商品名称"
	xSql = xSql & " ,WM_FDB商品企業食材情報.企業関連ﾌﾗｸﾞ"
	xSql = xSql & " ,CASE WHEN M_FDB商品情報_商品基本他_企業.企業CD IS NOT NULL "
	xSql = xSql &		 " AND WM_FDB商品企業食材情報.FDBFLG = 0 "
	xSql = xSql &		 " AND WM_FDB商品企業食材情報.企業関連ﾌﾗｸﾞ = 1"
	xSql = xSql &		 " THEN 1 ELSE 0 END AS 企業商品ﾌﾗｸﾞ"
	xSql = xSql & " FROM WM_FDB商品企業食材情報"
	'**** 企業登録商品かﾁｪｯｸ ****
	xSql = xSql & " LEFT JOIN M_FDB商品情報_商品基本他_企業"
	xSql = xSql & " ON  M_FDB商品情報_商品基本他_企業.企業CD = WM_FDB商品企業食材情報.企業CD" 
	xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.ﾒｰｶｰｺｰﾄﾞ = WM_FDB商品企業食材情報.ﾒｰｶｰｺｰﾄﾞ"
	xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = WM_FDB商品企業食材情報.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ"
	xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.共通商品ｺｰﾄﾞ = WM_FDB商品企業食材情報.共通商品ｺｰﾄﾞ"
	'**** 条件式 ****
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrDateTime & "'"	
	'**** 表示順 ****
	xSql = xSql & " ORDER BY WM_FDB商品企業食材情報.企業食材CD,WM_FDB商品企業食材情報.業者CD"
		
	'検索データの取得
	apblnResultFlg = cfMkSearchTbl(xSql,Request("hidKensakuHoukou"),apintHyojiKensu,apintRcdNum,aplngTotalData,apstrTblData,false)
	Select Case apblnResultFlg
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理 
		Call asErrorHTML(SQL_DATA_NONE)
		apintErrorpFlg = True
		Exit Function
	Case SQL_NG
	'エラー
		Call asErrorHTML(SQL_NG)
		Call csOutputLogTxt(err.number, "afSelectWKData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf180")
		apintErrorpFlg = True
		Exit Function
	Case Else
	End Select

	afSelectWKData = True

End Function
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索ﾃﾞｰﾀ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/14 Ver 001 新規作成  by 神田
'************************************************************************
Dim xButtonBack
Dim xButtonNext
Dim xIdx		'ｲﾝﾃﾞｯｸｽ
Dim xtitleKey	'ﾀｲﾄﾙｷｰ
Dim xKikaku		'規格

'****** WKﾃﾞｰﾀ取得 ******
	If Not(afSelectWKData) Then Exit Sub

	
'****** 改ﾍﾟｰｼﾞﾎﾞﾀﾝ表示判別 ******

	Select Case apblnResultFlg
	Case BUTTON_NONE
	'ボタン無し
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"
	Case BUTTON_NEXT
	'次へボタン
	xButtonBack="&nbsp;"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(1," & ubound(apstrTblData,2)+1 & ");'>"
	Case BUTTON_BACK
	'前へボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(2," & ubound(apstrTblData,2)+1 & ");'>"
		xButtonNext="&nbsp;"
	Case BUTTON_BOTH
	'両ボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(2," & ubound(apstrTblData,2)+1 & ");'>"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(1," & ubound(apstrTblData,2)+1 & ");'>"
	End Select

'****** HTML作成 ******
%>

<%If apintSkipFlg = True Then %>
<body onload="frmIchiran.hidOldKensu.value=frmIchiran.selPage.value;ajFdbWindowChk();ajDetWindowChk();ajShokuzaiInsWindowChk();alert('1つ以上選択チェックボックスにチェックを入れてください');" onunload="ajFdbWindowChk();ajDetWindowChk();ajShokuzaiInsWindowChk();">
<%ElseIf apintUpFlg ="5" Then '関連付け画面の呼出%>
<body onload="asFdbWindowOpen();ajShokuzaiInsWindowChk();" onunload="ajFdbWindowChk();ajDetWindowChk();ajShokuzaiInsWindowChk();">
<%ElseIf apintUpFlg ="6" Then '削除時の呼出%>
<body onload="frmIchiran.hidOldKensu.value=frmIchiran.selPage.value;ajFdbWindowChk();ajDetWindowChk();ajShokuzaiInsWindowChk();
	afFdbDelAfter('<%=apstrSessionID%>','<%=apstrDateTime%>');" 
	onunload="ajFdbWindowChk();ajDetWindowChk();ajShokuzaiInsWindowChk();">
<%ElseIf apintUpFlg ="7" Then '削除時はhidUpFlgを初期化%>
<body onload="frmIchiran.hidOldKensu.value=frmIchiran.selPage.value;ajFdbWindowChk();ajDetWindowChk();ajShokuzaiInsWindowChk();parent.fraKensaku.frmSearch.hidUpFlg.value='';" onunload="ajFdbWindowChk();ajDetWindowChk();ajShokuzaiInsWindowChk();">
<%Else%>
<body onload="frmIchiran.hidOldKensu.value=frmIchiran.selPage.value;ajFdbWindowChk();ajDetWindowChk();ajShokuzaiInsWindowChk();" onunload="ajFdbWindowChk();ajDetWindowChk();ajShokuzaiInsWindowChk();">
<%End If%>
    <center>
	<form action="meisai.asp" method="post" name="frmIchiran" target="fraMeisai" onsubmit="return false"> 
	<table align="center">
	<tr height="21px">
		<td nowrap align="right" width="80px">
			<%=xButtonBack%>
		</td>
		<td nowrap width="260px">
			<table align="center" class="tblTitle" width="100%">
			<tr height="21px" class="tdHead font01">
				<td nowrap align="center" width="100%" border="1" >
					件数：
					<strong><%=aplngTotalData%></strong>
					件（
					<select name="selPage" style="width: 45px" onchange="MovePage(this.value,<%=Ubound(apstrTblData,2)+1%>);">
					<%For xIdx=1 To (Clng(aplngTotalData)+Clng(apintHyojiKensu)-1)\Clng(apintHyojiKensu)
						If xIdx = Clng(apintRcdNum)/Clng(apintHyojiKensu)+1 Then
							%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
						Else
							%><option value="<%=xIdx%>"><%=xIdx%></option><%
						End If
					Next%>
					</select>
					/ <%=(Clng(aplngTotalData)+Clng(apintHyojiKensu)-1)\Clng(apintHyojiKensu)%>ページ）
				</td>
			</tr>
			</table>
		</td>
		<input type="hidden" name="hidOldKensu">
		<td nowrap align="left" width="80px">
			<%=xButtonNext%>
		</td>
	</tr>
	</table>
	<table class="tblTitle" align="center">
	<tr height="25px" class="tdHead font01">
		<td nowrap width="200px" align="center">仕入先名称</td>
		<td nowrap width="100px" align="center">業者食材コード</td>
		<td nowrap width="300px" align="center">業者食材名称</td>
		<td nowrap width="60px" align="center">選択</td>
		<td nowrap width="100px" align="center">現関連商品情報</td>
		<td nowrap width="60px" align="center">関連</td>
		<td nowrap width="60px" align="center">削除</td>
	</tr>

<%'件数分Loop%>
<%For xIdx = 0 To Ubound(apstrTblData,2)%>

    <!--タイトル行(企業食材ｺｰﾄﾞ+企業食材名称が異なればﾀｲﾄﾙ行の表示)-->
	<%If apstrTblData(P_CON_KSHOKUCD,xIdx)+apstrTblData(P_CON_KSHOKUNM,xIdx)<>xtitleKey Then%>
	<tr height="25px" class="tblList tdCategory">
	<!--企業食材ｺｰﾄﾞ＆企業食材名称 ＆ 企業規格-->
		<td nowrap align="left" colspan="7">
			<%'規格名の存在ﾁｪｯｸ
			If apstrTblData(P_CON_KIKAKU,xIdx) <> "" Then
				xKikaku = "(" & apstrTblData(P_CON_KIKAKU,xIdx) & ")"
			Else
				xKikaku = ""
			End If%>
			<<企業食材>>　<%=apstrTblData(P_CON_KSHOKUCD,xIdx)%> ： <%=apstrTblData(P_CON_KSHOKUNM,xIdx)%>　<%=xKikaku%>
		</td>
	</tr>
	<%End If%>
    
    <!--データ行-->
    <tr height="25px" class="tblList">
		<!--仕入先名称-->
		<td nowrap align="left">
			<%=apstrTblData(P_CON_GYOSHANM,xIdx)%>
			<%xtitleKey = apstrTblData(P_CON_KSHOKUCD,xIdx) & apstrTblData(P_CON_KSHOKUNM,xIdx)%>
		</td>
		<!--業者食材ｺｰﾄﾞ-->
		<td nowrap align="left" >
			<%=apstrTblData(P_CON_GSHOKUCD,xIdx)%>
		</td>
		<!--業者食材名称-->
		<td nowrap align="left" >
			<%=apstrTblData(P_CON_GSHOKUNM,xIdx)%>
		</td>
		<!--選択-->	
		<td nowrap align="center">
		<%If apstrTblData(P_CON_SELECTFLG,xIdx)="1" Then%>
			<input type="checkbox" name="chkSelect" value="1" onclick="asjSetSelect(<%=Cint(xIdx)%>,<%=Ubound(apstrTblData,2)%>);" onchange="frmIchiran.hidUpdPhase.value=1;" checked>
		<%Else%>
			<input type="checkbox" name="chkSelect" value="0" onclick="asjSetSelect(<%=Cint(xIdx)%>,<%=Ubound(apstrTblData,2)%>);" onchange="frmIchiran.hidUpdPhase.value=1;">
		<%End If%>
		</td>
		<!--FDB商品-->	
		<td nowrap align="center">
			<input type="button" name="btnFdb" value="関連付け" style="width:70px" onclick="asFdbCall(<%=Cint(xIdx)%>,<%=Ubound(apstrTblData,2)%>);">
		</td>
		<!--FDB関連-->	
		<td nowrap align="center">
		<%If apstrTblData(P_CON_MAKERCD,xIdx)<>"" Then%>
		    <a href="javascript:asjDetWindowOpen(2,'<%=apstrTblData(P_CON_FDBFLG,xIdx)%>','<%=apstrTblData(P_CON_GYOSHACD,xIdx)%>','<%=apstrTblData(P_CON_MAKERCD,xIdx)%>','<%=apstrTblData(P_CON_MAKERPCD,xIdx)%>',
												'<%=apstrTblData(P_CON_KYOTUCD,xIdx)%>','<%=apstrTblData(P_CON_SHOHINFLG,xIdx)%>')">有</a>
		<%End If%>
		</td>
		<!--削除-->	
		<td nowrap align="center">
		<%'M_FDB商品関連_企業に関連付されてる場合のみ削除ﾎﾞﾀﾝ有%>
		<%If Cstr(apstrTblData(P_CON_KANRENFLG,xIdx)) = "1" Then%>
			<input type="button" name="btnFdbDelete" value="削除" style="width:50px" onclick="afFdbDel('<%=xIdx%>','<%=apstrTblData(P_CON_FDBFLG,xIdx)%>');">
		<%End If%>
		</td>
	</tr>
	<!--隠し項目-->
		<input type="hidden" name="hidKShokuCd"		value="<%=apstrTblData(P_CON_KSHOKUCD,xIdx)%>">		<%'企業食材CD%>
		<input type="hidden" name="hidKShokuNm"		value="<%=apstrTblData(P_CON_KSHOKUNM,xIdx)%>">		<%'企業食材名称%>
		<input type="hidden" name="hidGyoshaCd"		value="<%=apstrTblData(P_CON_GYOSHACD,xIdx)%>">		<%'業者CD%>
		<input type="hidden" name="hidGShokuCd"		value="<%=apstrTblData(P_CON_GSHOKUCD,xIdx)%>">		<%'業者食材CD%>
		<input type="hidden" name="hidGShokuNm"		value="<%=apstrTblData(P_CON_GSHOKUNM,xIdx)%>">		<%'業者食材名称%>
		<input type="hidden" name="hidSelectFlg"	value="<%=apstrTblData(P_CON_SELECTFLG,xIdx)%>">	<%'選択ﾌﾗｸﾞ%>
<%Next%>

	<!--引継項目-->	
		<input type="hidden" name="hidSessionID"		value="<%=apstrSessionID%>">
		<input type="hidden" name="hidDateTime"			value="<%=apstrDateTime%>">	
		<input type="hidden" name="hidUpFlg"			value="0">
		<input type="hidden" name="selKensu"			value="<%=apintHyojiKensu%>">			
		<input type="hidden" name="hidKensakuHoukou">				
		<input type="hidden" name="hidRcdNumber"		value="<%=apintRcdNum%>">
		<input type="hidden" name="hidDispKensu"		value="<%=ubound(apstrTblData,2)+1%>">
		<input type="hidden" name="hidUpdPhase"			value="0">
		<input type="hidden" name="hidIndex">
		<input type="hidden" name="hidDelFdbFlg">
    </table>
	</form>
	</center>
	</body>
	<script language="JavaScript">
	<!--

		parent.fraCommand.afDisOffKensaku();
        
	//-->
	</script>
	</html>

<%
End Sub
%>

<%
Function afWKUpdate()
'************************************************************************
'*  関数名　　: function afWKUpdate()
'*  版数　　　: 001
'*  機能概要　: WK選択ﾌﾗｸﾞの更新処理
'*  引数　　　: 無し
'*  戻り値　　: True:更新成功 / False:更新失敗
'*  備考　　　:
'*  更新履歴　: 2010/10/14 Ver 001 新規作成  by 神田
'************************************************************************
Dim xSql			'SQL文
Dim xIdx			'添字
Dim xUpdShokuzaiCd	'業者食材CD
Dim xUpdShokuzaiNm	'業者食材名称
Dim xUpdKigyoCd		'企業CD
Dim xUpdSelect		'選択
Dim xUpdAllSelect	'全企業選択
Dim xKigyoCd		'企業CD
Dim xKShokuCd		'企業食材CD
Dim xGyoshaCd		'業者CD
Dim xGShokuCd		'業者食材CD
Dim xGShokuNm		'業者食材名称
Dim xSelectFlg		'選択ﾌﾗｸﾞ
On Error Resume Next

	afWKUpdate = False

	xKigyoCd	= aplngKigyoCd						'企業CD
	xKShokuCd	= Split(Request("hidKShokuCd"),",")	'企業食材CD
	xGyoshaCd	= Split(Request("hidGyoshaCd"),",")	'業者CD
	xGShokuCd	= Split(Request("hidGShokuCd"),",")	'業者食材CD
	xGShokuNm	= Split(Request("hidGShokuNm"),",")	'業者食材名称
	xSelectFlg	= Split(Request("hidSelectFlg"),",")'選択ﾌﾗｸﾞ
	
	objConn.BeginTrans
	
	For xIdx=0 To Ubound(xKShokuCd)
					
		'**** 選択ﾌﾗｸﾞの更新 ****
		xSql = "UPDATE WM_FDB商品企業食材情報 SET "
		xSql = xSql & "選択ﾌﾗｸﾞ=" & Trim(xSelectFlg(xIdx)) & " "
		xSql = xSql & "WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & " AND 作成日時 = '" & apstrDateTime & "'"
		xSql = xSql & " AND 企業CD = " & aplngKigyoCd
		xSql = xSql & " AND 企業食材CD = '" & Trim(xKShokuCd(xIdx)) & "'"
		xSql = xSql & " AND 業者CD = " & Trim(xGyoshaCd(xIdx))
		xSql = xSql & " AND 業者食材CD = '" & Trim(xGShokuCd(xIdx)) & "'"
		xSql = xSql & " AND 業者食材名称 = '" & Trim(xGShokuNm(xIdx)) & "'"
		objConn.execute xSql
		If err<>0 Then
			Call csOutputLogTxt(err.number, "afWKUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf180")
			Call asErrorHTML(SQL_NG)
			objConn.RollbackTrans 'ロールバック
			Exit Function
		End If				
	Next
	
	objConn.CommitTrans

	afWKUpdate = True
	
End Function
%>

<%
Function afSelectCheck()
'************************************************************************
'*  関数名　　: Function afSelectCheck()
'*  版数　　　: 001
'*  機能概要　: 選択ﾌﾗｸﾞの存在ﾁｪｯｸ
'*  引数　　　: 無し
'*  戻り値　　: apintSkipFlg=True;次の処理を行なわない / false;次の処理続行
'*　　　　　　: afSelectCheck=True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: 2010/10/14 Ver 001 新規作成  by 神田
'************************************************************************
Dim xCnt
Dim xData()
Dim xIdx
Dim xWhere
Dim xSql
Dim xGyoshaCd	'選択業者CD
Dim xGShokuCd	'選択業者食材CD

    afSelectCheck= False
    apintSkipFlg = False
    
    aplngSelectIndex = Trim(Request("hidIndex"))
	
	aplngSelKShokuCd = Split(Request("hidKShokuCd"),",")	'選択企業食材ｺｰﾄﾞ
	aplngSelKShokuNm = Split(Request("hidKShokuNm"),",")	'選択企業食材名称
	xGyoshaCd		 = Split(Request("hidGyoshaCd"),",")	'選択業者ｺｰﾄﾞ
	xGShokuCd		 = Split(Request("hidGShokuCd"),",")	'選択業者ｺｰﾄﾞ
							
	'**** 選択ﾌﾗｸﾞの存在ﾁｪｯｸ ****
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & " CASE WHEN 業者CD IS NOT NULL THEN 業者CD END AS 業者CD ,"
	xSql = xSql & " CASE WHEN 業者食材CD IS NOT NULL THEN 業者食材CD END AS 業者食材CD"
	xSql = xSql & " FROM WM_FDB商品企業食材情報"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrDateTime & "'"
	xSql = xSql & " AND 選択ﾌﾗｸﾞ= 1 "
	xSql = xSql & " AND 企業食材CD = '" & Trim(aplngSelKShokuCd(aplngSelectIndex)) & "'"
	xSql = xSql & " AND 企業食材名称 = '" & Trim(aplngSelKShokuNm(aplngSelectIndex)) & "'"
	xSql = xSql & " AND 業者CD = " & Trim(xGyoshaCd(aplngSelectIndex))
	xSql = xSql & " AND 業者食材CD = '" & Trim(xGShokuCd(aplngSelectIndex)) & "'"
	
	Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
	Case SQL_NG
	'エラー
		Call asErrorHTML(SQL_NG)
		Call csOutputLogTxt(err.number, "afSelectCheck(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf180")
		Exit Function
	Case SQL_DATA_NONE
	'検索データ無し
	    apintSkipFlg = True
	    afSelectCheck = True
		Exit Function
	End Select

	'**** 同一企業食材でﾁｪｯｸしている業者食材をｾﾚｸﾄ ****
	xSql = ""
	xSql = xSql & " SELECT 業者CD,業者食材CD"
	xSql = xSql & " FROM WM_FDB商品企業食材情報"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrDateTime & "'"
	xSql = xSql & " AND 選択ﾌﾗｸﾞ= 1 "
	xSql = xSql & " AND 企業食材CD = '" & Trim(aplngSelKShokuCd(aplngSelectIndex)) & "'"
	xSql = xSql & " AND 企業食材名称 = '" & Trim(aplngSelKShokuNm(aplngSelectIndex)) & "'"
	
	Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
	Case SQL_NG
	'エラー
		Call asErrorHTML(SQL_NG)
		Call csOutputLogTxt(err.number, "afSelectCheck(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf180")
		Exit Function
	Case SQL_DATA_NONE
	'検索データ無し
	    apintSkipFlg = True
	    afSelectCheck = True
		Exit Function
	End Select
										
	If xCnt > 0 Then
		afSelectCheck = True
		'関連付けのﾁｪｯｸの場合選択企業を格納する
		If apintUpFlg = "5" Then
			For xIdx = 0 To Ubound(xData,2)
				aplngSelGyoshaCd = aplngSelGyoshaCd & xData(0,xIdx) & ","
				aplngSelGShokuCd = aplngSelGShokuCd & xData(1,xIdx) & ","
			Next
			If right(aplngSelGyoshaCd,1) = "," Then
				aplngSelGyoshaCd = Mid(aplngSelGyoshaCd,1,Int(Len(aplngSelGyoshaCd))-1)
			End If
			If right(aplngSelGShokuCd,1) = "," Then
				aplngSelGShokuCd = Mid(aplngSelGShokuCd,1,Int(Len(aplngSelGShokuCd))-1)
			End If
			Call asFdbWindowJavascript
		End If
	End If
	
End Function
%>

<%
Function afDelete()
'************************************************************************
'*  関数名　　: Function afDelete()
'*  版数　　　: 001
'*  機能概要　: FDB商品関連付けの削除処理
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: 2010/10/14 Ver 001 新規作成  by 神田
'************************************************************************
Dim xDelGyoshaCd	'業者CD
Dim xDelGShokuCd	'業者食材CD
Dim xDelKigyoCd		'企業CD
Dim xDelFdbFlg		'FdbFlg
Dim xDelIndex		'添字
Dim xSql			'SQL文

On Error Resume Next

	afDelete = False
	
	xDelGyoshaCd	= Split(Request("hidGyoshaCd"),",")	'業者CD
	xDelGShokuCd	= Split(Request("hidGShokuCd"),",")	'業者食材CD
	xDelKigyoCd		= aplngKigyoCd						'企業CD
	xDelFdbFlg		= Trim(Request("hidDelFdbFlg"))		'FDBFLG
	xDelIndex		= Trim(Request("hidIndex"))

	objConn.BeginTrans

	'**** M_FDB商品関連_企業の削除 ****
	xSql = ""
	xSql = xSql & " DELETE FROM M_FDB商品関連_企業"
	xSql = xSql & " WHERE 業者食材CD = '" & Trim(xDelGShokuCd(xDelIndex)) & "'" 
	xSql = xSql & " AND 業者CD = " & Trim(xDelGyoshaCd(xDelIndex)) 
	xSql = xSql & " AND 企業CD = " & xDelKigyoCd
	xSql = xSql & " AND FDBFLG = " & xDelFdbFlg
	objConn.execute xSql
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afDelete(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf180")
		Call csInsLog(0,xSql,0,err.number,err.Description,false)
		Call asErrorHTML(SQL_NG)
		objConn.RollbackTrans 'ロールバック
		Exit Function
	Else
		Call csInsLog(0,xSql,1,err.number,err.Description,false)
	End If
						
	objConn.CommitTrans

	afDelete = True
	
End Function
%>

<%
Function afUpdateSelectFlg()
'************************************************************************
'*  関数名　　: Function afUpdateSelectFlg()
'*  版数　　　: 001
'*  機能概要　: FDB商品関連付けの削除処理
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: 2010/10/14 Ver 001 新規作成  by 神田
'************************************************************************
Dim xSql			'SQL文
Dim xCnt			'検索結果件数
Dim xData()			'検索結果ﾃﾞｰﾀ
Dim xBeforeId		'前回WKのSESSIONID
Dim xBeforeDate		'前回WKの作成日時
Dim xIdx

On Error Resume Next

	afUpdateSelectFlg = False
	
	xBeforeId = Cstr(Trim(Request("hidBeforeID")))		'前回SESSIONID
	xBeforeDate = Cstr(Trim(Request("hidBeforeDate")))	'前回作成日時
	
	'前回のﾜｰｸ情報を取得
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " 業者食材CD,業者CD,企業CD,選択ﾌﾗｸﾞ"
	xSql = xSql & " FROM WM_FDB商品企業食材情報"
	xSql = xSql & " WHERE SESSIONID = '" & xBeforeId & "'"
	xSql = xSql & " AND 作成日時 = '" & xBeforeDate & "'"
	Select Case cfMkArraySearchData(xSql,xCnt,xData,false)
	Case SQL_NG
	'エラー
		Call asErrorHTML(SQL_NG)
		Call csOutputLogTxt(err.number, "afUpdateSelectFlg(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf180")
		Exit Function
	Case SQL_SUCCESS
		'前回のﾜｰｸの分だけ更新処理
		For xIdx = 0 To Ubound(xData,2)
			xSql = ""
			xSql = xSql & " UPDATE WM_FDB商品企業食材情報 SET"
			xSql = xSql & " 選択ﾌﾗｸﾞ = " & xData(3,xIdx)
			xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
			xSql = xSql & " AND 作成日時 = '" & apstrDateTime & "'"
			xSql = xSql & " AND 業者食材CD = '" & xData(0,xIdx) & "'"
			xSql = xSql & " AND 業者CD = " & xData(1,xIdx)
			xSql = xSql & " AND 企業CD = " & xData(2,xIdx)
			objConn.execute xSql				
			If err<>0 Then
				Call csOutputLogTxt(err.number, "afUpdateSelectFlg(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf180")
				Call asErrorHTML(SQL_NG)
				Exit Function
			End If			
		Next
	End Select

	afUpdateSelectFlg = True
	
End Function
%>

<%
Sub asJavascript()
'************************************************************************
'*  関数名　　: Sub asJavascript() 
'*  版数　　　: 001
'*  機能概要　: JavaScript関数呼び出し
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/14 Ver 001 新規作成  by 神田
'************************************************************************
    
    Call cfFormatNumber
    Call csGetCookie	 'クッキー取得関数の呼び出し

%>

<script language="JavaScript">
<!--

<%  Call csFuncIsNumeric2
    Call csFuncToHankaku
    Call csFuncChkDate()   %>
    
    history.forward();

//ページボタン押下時
function MovePage(xNum)
{
var xNumber;
    frmIchiran.action='meisai.asp'
    frmIchiran.target='fraMeisai'
	xNumber=frmIchiran.hidRcdNumber.value;
	frmIchiran.hidRcdNumber.value=<% = apintHyojiKensu%> * (xNum - 2);
	if(afNextUpdateMsg(1,<%=ubound(apstrTblData,2)+1%>)==false){
		frmIchiran.selPage.value=frmIchiran.hidOldKensu.value;
		frmIchiran.hidRcdNumber.value=xNumber;
		return true;
	}
	parent.fraCommand.afDisable();
}

//ページボタン押下時の更新フラグのセット
function afNextUpdateMsg(jFlg,jCnt)
{
    frmIchiran.action='meisai.asp'
    frmIchiran.target='fraMeisai'
	frmIchiran.hidKensakuHoukou.value=jFlg;
	if(frmIchiran.hidUpdPhase.value==1){
		frmIchiran.hidUpFlg.value=1;}
	//２重クリック防止
	parent.fraCommand.afDisable();
	frmIchiran.submit();
	return;
}

var apShokuzaiInsWin;

//食材登録ｳｲﾝﾄﾞｳを閉じる
function ajShokuzaiInsWindowChk()
{
	if (apShokuzaiInsWin==null){
		return true;	}
	if (apShokuzaiInsWin.closed){
		return true;
	}else{	
		apShokuzaiInsWin.close();}
}

//FDB関連関数の呼出
function asFdbCall(xIdx,xRow){

    ajShokuzaiInsWindowChk();
    
    frmIchiran.action='meisai.asp'
    frmIchiran.target='fraMeisai'
	frmIchiran.hidUpFlg.value=5;
	frmIchiran.hidIndex.value=xIdx;
	frmIchiran.hidKensakuHoukou.value=0;
	parent.fraCommand.afDisable();
	frmIchiran.submit();
}
	
//FDB関連付ｳｲﾝﾄﾞｳを閉じる
var apFdbWin;
function ajFdbWindowChk()
{
	if (apFdbWin==null){
		return true;	}
	if (apFdbWin.closed){
		return true;
	}else{
		apFdbWin.close();}
}

//詳細画面ｳｲﾝﾄﾞｳを開く
var apDetWin;
var apDisplyFlg;
function asjDetWindowOpen(xDisplyFlg,xFdbFlg,xGyosyaCd,xMakerCD,xMakerPriCd,xComItemCd,xShohinFlg)
{
var url
var option
var xPrm
var xNewGyosyaCd

   	//FDB商品のときは0,それ以外のときは登録業者CDを業者CDに渡す
	if (xFdbFlg=='1'){
		xNewGyosyaCd = 0;
	}else{
		xNewGyosyaCd = xGyosyaCd;
	}

	ajDetWindowChk();
	
	//表示ﾌﾗｸﾞ(apDisplyFlg)1;更新ﾓｰﾄﾞ 2;閲覧ﾓｰﾄﾞ
	xPrm ="GyosyaCd=" + xNewGyosyaCd
	xPrm = xPrm + "&HyojiFlg=" + xDisplyFlg
	xPrm = xPrm + "&MakerCd=" + xMakerCD
	xPrm = xPrm + "&MakerPrvCd=" + xMakerPriCd
	xPrm = xPrm + "&CmGoodsCd=" + xComItemCd
	xPrm = xPrm + "&OwnRegistFlg=" + xShohinFlg	
	url = '../fmf020/default.asp?' + xPrm

	option = 'width=1010,height=650,' 
	option = option + 'status=yes, toolbar=no, location=no, menubar=no, scrollbars=yes, resizable=yes'
	option = option + ',left=0,top=0'
	
	apDetWin = window.open(url,'DetWin',option)
}

//詳細画面ｳｲﾝﾄﾞｳを閉じる
function ajDetWindowChk()
{
	if (apDetWin==null){
		return true;	}
	if (apDetWin.closed){
		return true;
	}else{
		apDetWin.close();}
}

//ﾃﾞｰﾀ行選択値ｾｯﾄ(ﾃﾞｰﾀ数複数行/1行)
function asjSetSelect(xIdx,xRow){
	if (xRow!=0){
		if (frmIchiran.chkSelect[xIdx].checked==true){
			frmIchiran.hidSelectFlg[xIdx].value="1";
		}else{
			frmIchiran.hidSelectFlg[xIdx].value="0";
		}
	}else{
		if (frmIchiran.chkSelect.checked==true){
			frmIchiran.hidSelectFlg.value="1";
		}else{
			frmIchiran.hidSelectFlg.value="0";
		}
	}
}


//FDB関連削除ﾎﾞﾀﾝ押下時
function afFdbDel(xIdx,xFdbFlg)
{
    if (confirm("関連付けを削除しますか？")){
        frmIchiran.action='meisai.asp'
		frmIchiran.target='fraMeisai'
		frmIchiran.hidUpFlg.value=6;
		frmIchiran.hidIndex.value=xIdx;
		frmIchiran.hidDelFdbFlg.value=xFdbFlg;
		frmIchiran.hidKensakuHoukou.value=0;
		parent.fraCommand.afDisable();
		frmIchiran.submit();
    }
}

//FDB関連削除ﾎﾞﾀﾝ押下後処理(画面表示)
function afFdbDelAfter(xSessionID,xCreateDate)
{
	parent.fraKensaku.frmSearch.hidBeforeID.value		= xSessionID;
	parent.fraKensaku.frmSearch.hidBeforeDate.value		= xCreateDate;
	parent.fraKensaku.frmSearch.hidUpFlg.value			=7;
	parent.fraCommand.afDisable();
	
	parent.fraKensaku.frmSearch.submit();
}

//-->
</script>

<%
end sub
%>

<%
Sub asFdbWindowJavascript()
'************************************************************************
'*  関数名      : Sub asFdbWindowJavascript() 
'*  機能概要    : JavaScript関数呼び出し
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2010/10/14 Ver 001 新規作成  by 神田
'*              : Rev 22.1.11  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************

Dim xUserAgent
Dim xWidth
    xUserAgent = LCase(Request.ServerVariables("HTTP_USER_AGENT"))
    If InStr(xUserAgent, "msie") > 0 Or InStr(xUserAgent, "trident") > 0 Then
        xWidth = "1010"
    Else
        xWidth = "1050"
    End If

%>

<script language="JavaScript">
<!--
    //FDB関連付ｳｲﾝﾄﾞｳを開く
var xPrmShokuzaiNm
function asFdbWindowOpen()
{
var url
var option
var xPrm
var xPrmShokuzaiCd
//var xPrmShokuzaiNm
var xPrmSelectKigyoCd

	ajFdbWindowChk();

	xPrmShokuzaiCd = '<%=Trim(aplngSelKShokuCd(aplngSelectIndex))%>';
	//xPrmShokuzaiNm = '<%=Trim(aplngSelKShokuNm(aplngSelectIndex))%>';
	xPrmSelectKigyoCd='<%=aplngKigyoCd%>';

	cfReplaceFunc('<%=Trim(aplngSelKShokuNm(aplngSelectIndex))%>');

    //ｳｨﾝﾄﾞｳOpen
		//hidGyosyaCd:業者CD(複数有) hidShokuzaiCd:業者食材CD hidShokuzaiNm:業者食材名称
		//hidSelectKigyoCd:企業CD hidKigyoShokuCd:企業食材CD
	xPrm ="hidGyosyaCd=" + '<%=aplngSelGyoshaCd%>'
	     +"&hidShokuzaiCd=" + '<%=aplngSelGShokuCd%>' + "&hidShokuzaiNm="
	     +"&hidSelectKigyoCd=" + xPrmSelectKigyoCd + "&hidTransFlg=2" 
	     + "&hidKigyoShokuCd=" + xPrmShokuzaiCd + "&hidKigyoShokuNm=" + xPrmShokuzaiNm

	url = 'defaultkanren.asp?' + xPrm
	option = 'width=<%=xWidth%>,height=685,'
	option = option + 'status=yes,location=no,resizable=yes,scrollbar=no'
	apFdbWin = window.open(url,'FdbdWin',option)
	apFdbWin.moveTo(0,0);
	
}

function cfReplaceFunc(txtBox) 
{
    //&  →  ＆
    while (txtBox.search("[&]") != -1) {
        txtBox = txtBox.replace("&", "＆");
    }
    xPrmShokuzaiNm = txtBox;
    return true;
}

-->
</script>

<%
End Sub
%>

<%
Sub asErrorHTML(pNum)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: DBｴﾗｰ時のHTML文作成
'*  引数　　　: pNum:ｴﾗｰの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/14 Ver 001 新規作成  by 神田
'*  　　　　　: Rev 22.1.14 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
Dim xMsg		'エラーメッセージ

	'HTML作成
	Select Case pNum
	Case 1
		xMsg = "正常に更新しました"
	Case SQL_DATA_NONE 
		xMsg = "検索データはありませんでした"
	Case Else
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select
	
%>
<body> 
	<table class="tblCommand" align="center" height="100%" width="100%">
		<tr align="center">
			<td nowrap align="center">
				<font color="red"><strong><%=xMsg%><strong></font>
			</td>
		</tr>
	</table>
</body>
<script language="JavaScript">
<!--
	parent.fraCommand.document.imgKensaku.src="../images/kensakukaishi.gif"
	parent.fraCommand.document.imgKensaku.removeAttribute("disabled");
//-->
</script>
</html>
<%
End Sub
%>

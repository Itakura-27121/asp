<%@ Language=VBScript %>
<% Option Explicit %>
<!-- copy_meisai.asp -->

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<%
Response.Buffer = TRUE
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名: copy_meisai.asp
'*  機能概要　: 複写登録の明細画面
'*  備考　　　:
'*  更新履歴　: Rev12.11.7 新規作成 by 井上
'*  　　　　　: Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'************************************************************************

'************************************************************************
' ■変数宣言 
'************************************************************************
Dim aplngKigyoCd                        '企業CD

Dim apintSearchCopy_CopyMotoSetteiTani  '複写元設定単位
Dim apstrSearchCopy_CopyMotoGyotai      '複写元業態
Dim apintSearchCopy_CopyMotoTenpo       '複写元店舗
Dim apintSearchCopy_DisplayCount        '表示件数
Dim apintSearchCopy_Houkou              '検索方向
Dim aplngSearchCopy_RcdNumber           'レコードナンバー
Dim apintSearchCopy_CopyHouhou          '複写方法
Dim apintSearchCopy_CopySakiSetteiTani  '複写先設定単位
Dim apstrSearchCopy_CopySakiGyotai      '複写先業態
Dim apstrSearchCopy_CopySakiTenpo       '複写先店舗
Dim apintSearchCopy_CopySettei          '設定

Dim apintSearchCopy_CopyMotoCnt         '複写元検索結果件数
Dim apintSearchCopy_CopyMotoTbl()       '複写元検索結果データ

Dim apintSearchCopy_CopySakiResult		'複写先検索結果
Dim apintSearchCopy_CopySakiCnt		    '複写先検索結果件数
Dim apintSearchCopy_CopySakiTbl()		'複写先検索結果データ
Dim apstrSearchCopy_CopySakiTarget
Dim apstrSql

	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
	Call asMain

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain
'*	機能概要		: ﾒｲﾝ処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 12.11.7  新規作成 by 井上
'************************************************************************
Dim xResult
Dim xStr

	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If

	'----------------------------------------------
	'　セッション値の取得
	'----------------------------------------------
	aplngKigyoCd        = Trim(CStr(Session("wk_ComCD")))                      '企業CD
	
	'----------------------------------------------
	'　引継ぎ項目値の取得、初期値設定など
	'----------------------------------------------
	apintSearchCopy_CopyMotoSetteiTani = CInt(Trim(CStr(Request("CopyMotoSetteiTani"))))
	apstrSearchCopy_CopyMotoGyotai     = Trim(CStr(Request("CopyMotoGyotai")))
	apintSearchCopy_CopyMotoTenpo      = CInt(Trim(CStr(Request("CopyMotoTenpo"))))
	apintSearchCopy_DisplayCount       = CInt(Trim(CStr(Request("DisplayCount"))))
	apintSearchCopy_Houkou             = CInt(Trim(CStr(Request("Houkou"))))
	aplngSearchCopy_RcdNumber          = CLng(Trim(CStr(Request("RcdNumber"))))
	apintSearchCopy_CopyHouhou         = CInt(Trim(CStr(Request("CopyHouhou"))))
	apintSearchCopy_CopySakiSetteiTani = CInt(Trim(CStr(Request("CopySakiSetteiTani"))))
	apstrSearchCopy_CopySakiGyotai     = Trim(CStr(Request("CopySakiGyotai")))
	apstrSearchCopy_CopySakiTenpo      = Trim(CStr(Request("CopySakiTenpo")))
	apintSearchCopy_CopySettei         = CInt(Trim(CStr(Request("CopySettei"))))

	'■DB接続	
	IF cfConnectDatabase = False Then Exit Sub

	'■複写元件数データの取得
	Select Case apintSearchCopy_CopyMotoSetteiTani
		Case 1
			xStr = afGetMotoKensuKigyoSql()	
		Case 2
			xStr = afGetMotoKensuGyotaiSql()
		Case 3
			xStr = afGetMotoKensuTenpoSql()
	End Select
	xResult = cfMkArraySearchData(xStr,apintSearchCopy_CopyMotoCnt,apintSearchCopy_CopyMotoTbl,False)
	Select Case xResult	
	Case SQL_DATA_NONE
	'該当データ無し
		Call asMakeErrorhtml(MSG_INF007)
		Exit Sub	
	Case SQL_NG
	'エラー時
		Call csOutputLogTxt(err.number, "asMain(copy_meisai.asp):" & err.Description & "【SQL】" & xStr, "Error", SESSION("PROCID"))
		Call asMakeErrorhtml(MSG_ERR001)
		Exit Sub	
	End Select
	
	
	'■複写先一覧用データの取得
	Select Case apintSearchCopy_CopySakiSetteiTani
		Case 2
			xStr = afGetSakiDataGyotaiSql()
		Case 3
			xStr = afGetSakiDataTenpoSql()
	End Select
	'SQL実行
	apintSearchCopy_CopySakiResult = cfMkSearchTbl(xStr, _
											apintSearchCopy_Houkou, _
											apintSearchCopy_DisplayCount, _
											aplngSearchCopy_RcdNumber, _
											apintSearchCopy_CopySakiCnt, _
											apintSearchCopy_CopySakiTbl, _
											False)
	apstrSql = xStr
	
	Call asMakehtml
	
End Sub

Function afGetMotoKensuKigyoSql()
'************************************************************************
'*  関数名　　　　: Function afGetMotoKensuKigyoSql
'*  機能概要　　　: 複写元件数データ取得SQLの処理(企業用)
'*  引数　　　　　: なし
'*  戻り値　　　　: SQL文字列
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.11.7  新規作成 by 井上
'*  　　　　　　　: Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'************************************************************************
	
	'SQL文
	xStr = ""
	xStr = xStr & "SELECT '' "
	xStr = xStr & "     , ISNULL(TBL_食材管理設定.発注支援計算方法, 0) AS 発注支援計算方法 "
	xStr = xStr & "     , ISNULL(TBL_食材管理設定.件数, 0) AS 件数 "
	xStr = xStr & "  FROM M_企業 WITH(NOLOCK) "
	xStr = xStr & "  LEFT JOIN "
	xStr = xStr & "      (SELECT 企業CD "
	xStr = xStr & "            , 発注支援計算方法 "
	xStr = xStr & "            , COUNT(*) AS 件数 "
	xStr = xStr & "         FROM M_食材管理設定 WITH(NOLOCK) "
	xStr = xStr & "        WHERE 発注支援計算方法 IN (1, 2, 3, 4) "
	xStr = xStr & "          AND 業態CD = 0 "
	xStr = xStr & "          AND 店舗CD = 0 "
	xStr = xStr & "        GROUP BY 企業CD, 業態CD, 店舗CD, 発注支援計算方法 "
	xStr = xStr & "      ) TBL_食材管理設定 "
	xStr = xStr & "    ON M_企業.企業CD = TBL_食材管理設定.企業CD "
	xStr = xStr & " WHERE M_企業.企業CD = " & aplngKigyoCd

	afGetMotoKensuKigyoSql = xStr
	
End Function

Function afGetMotoKensuGyotaiSql()
'************************************************************************
'*  関数名　　　　: Function afGetMotoKensuGyotaiSql
'*  機能概要　　　: 複写元件数データ取得SQLの処理(業態用)
'*  引数　　　　　: なし
'*  戻り値　　　　: SQL文字列
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.11.7  新規作成 by 井上
'*  　　　　　　　: Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'************************************************************************
	
	'SQL文
	xStr = ""
	xStr = xStr & "SELECT M_業態.業態名称 "
	xStr = xStr & "     , ISNULL(TBL_食材管理設定.発注支援計算方法, 0) AS 発注支援計算方法 "
	xStr = xStr & "     , ISNULL(TBL_食材管理設定.件数, 0) AS 件数 "
	xStr = xStr & "  FROM M_業態 WITH(NOLOCK) "
	xStr = xStr & "  LEFT JOIN "
	xStr = xStr & "      (SELECT 企業CD "
	xStr = xStr & "            , 業態CD "
	xStr = xStr & "            , 発注支援計算方法 "
	xStr = xStr & "            , COUNT(*) AS 件数 "
	xStr = xStr & "         FROM M_食材管理設定 WITH(NOLOCK) "
	xStr = xStr & "        WHERE 発注支援計算方法 IN (1, 2, 3, 4) "
	xStr = xStr & "          AND 店舗CD = 0 "
	xStr = xStr & "        GROUP BY 企業CD, 業態CD, 店舗CD, 発注支援計算方法 "
	xStr = xStr & "      ) TBL_食材管理設定 "
	xStr = xStr & "    ON M_業態.企業CD = TBL_食材管理設定.企業CD "
	xStr = xStr & "   AND M_業態.業態CD = TBL_食材管理設定.業態CD "
	xStr = xStr & " WHERE M_業態.企業CD = " & aplngKigyoCd
	xStr = xStr & "   AND M_業態.業態CD = " & CInt(Right(apstrSearchCopy_CopyMotoGyotai, 4))

	afGetMotoKensuGyotaiSql = xStr
	
End Function

Function afGetMotoKensuTenpoSql()
'************************************************************************
'*  関数名　　　　: Function afGetMotoKensuTenpoSql
'*  機能概要　　　: 複写元件数データ取得SQLの処理(店舗用)
'*  引数　　　　　: なし
'*  戻り値　　　　: SQL文字列
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.11.7  新規作成 by 井上
'*  　　　　　　　: Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'************************************************************************

	'SQL文
	xStr = ""
	xStr = xStr & "SELECT MT_店舗選択表示.表示名称 "
	xStr = xStr & "     , ISNULL(TBL_食材管理設定.発注支援計算方法, 0) AS 発注支援計算方法 "
	xStr = xStr & "     , ISNULL(TBL_食材管理設定.件数, 0) AS 件数 "
	xStr = xStr & "  FROM MT_店舗選択表示 WITH(NOLOCK) "
	xStr = xStr & "  LEFT JOIN "
	xStr = xStr & "      (SELECT 企業CD "
	xStr = xStr & "            , 店舗CD "
	xStr = xStr & "            , 発注支援計算方法 "
	xStr = xStr & "            , COUNT(*) AS 件数 "
	xStr = xStr & "         FROM M_食材管理設定 WITH(NOLOCK) "
	xStr = xStr & "        WHERE 発注支援計算方法 IN (1, 2, 3, 4) "
	xStr = xStr & "          AND 業態CD = 0 "
	xStr = xStr & "        GROUP BY 企業CD, 業態CD, 店舗CD, 発注支援計算方法 "
	xStr = xStr & "      ) TBL_食材管理設定"
	xStr = xStr & "    ON MT_店舗選択表示.表示企業CD = TBL_食材管理設定.企業CD"
	xStr = xStr & "   AND MT_店舗選択表示.表示店舗CD = TBL_食材管理設定.店舗CD"
	xStr = xStr & " WHERE MT_店舗選択表示.表示企業CD = " & aplngKigyoCd
	xStr = xStr & "   AND MT_店舗選択表示.表示順 = " & apintSearchCopy_CopyMotoTenpo

	afGetMotoKensuTenpoSql = xStr
	
End Function

Function afGetSakiDataGyotaiSql()
'************************************************************************
'*  関数名　　　　: Function afGetSakiDataGyotaiSql
'*  機能概要　　　: 複写先一覧用データ取得SQLの処理(業態用)
'*  引数　　　　　: なし
'*  戻り値　　　　: SQL文字列
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.11.7  新規作成 by 井上
'*  　　　　　　　: Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'************************************************************************
Dim xGyotaiList
Dim xGyotaiListStr
Dim xIdx
	xGyotaiList = Split(apstrSearchCopy_CopySakiGyotai, ",")
	For xIdx = 0 To UBound(xGyotaiList)
		If xIdx = 0 Then
			xGyotaiListStr = CStr(CInt(RIGHT(xGyotaiList(xIdx), 4)))
		Else
			xGyotaiListStr = xGyotaiListStr & "," & CStr(CInt(RIGHT(xGyotaiList(xIdx), 4)))
		End If
	Next

	'SQL文
	xStr = "SELECT"
	xStr = xStr & " M_業態.業態CD"
	xStr = xStr & ",M_業態.業態名称"
	xStr = xStr & ",TBL_業態計算.件数"
	xStr = xStr & ",TBL_業態定量.件数"
	xStr = xStr & ",TBL_業態発注適正.件数"
	xStr = xStr & ",TBL_業態発注定量.件数"
	xStr = xStr & "  FROM M_業態 WITH(NOLOCK)"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "      (SELECT 企業CD"
	xStr = xStr & "             ,業態CD"
	xStr = xStr & "             ,COUNT(*) AS 件数"
	xStr = xStr & "         FROM M_食材管理設定 WITH(NOLOCK)"
	xStr = xStr & "        WHERE 企業CD = " & aplngKigyoCd
	xStr = xStr & "          AND 業態CD <> 0"
	xStr = xStr & "          AND 店舗CD = 0"
	xStr = xStr & "          AND 発注支援計算方法 = 2"
	xStr = xStr & "        GROUP BY 企業CD,業態CD,店舗CD"
	xStr = xStr & "      ) TBL_業態計算"
	xStr = xStr & "    ON M_業態.企業CD = TBL_業態計算.企業CD"
	xStr = xStr & "   AND M_業態.業態CD = TBL_業態計算.業態CD"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "      (SELECT 企業CD"
	xStr = xStr & "             ,業態CD"
	xStr = xStr & "             ,COUNT(*) AS 件数"
	xStr = xStr & "         FROM M_食材管理設定 WITH(NOLOCK)"
	xStr = xStr & "        WHERE 企業CD = " & aplngKigyoCd
	xStr = xStr & "          AND 業態CD <> 0"
	xStr = xStr & "          AND 店舗CD = 0"
	xStr = xStr & "          AND 発注支援計算方法 = 1"
	xStr = xStr & "        GROUP BY 企業CD,業態CD,店舗CD"
	xStr = xStr & "      ) TBL_業態定量"
	xStr = xStr & "    ON M_業態.企業CD = TBL_業態定量.企業CD"
	xStr = xStr & "   AND M_業態.業態CD = TBL_業態定量.業態CD"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "      (SELECT 企業CD"
	xStr = xStr & "             ,業態CD"
	xStr = xStr & "             ,COUNT(*) AS 件数"
	xStr = xStr & "         FROM M_食材管理設定 WITH(NOLOCK)"
	xStr = xStr & "        WHERE 企業CD = " & aplngKigyoCd
	xStr = xStr & "          AND 業態CD <> 0"
	xStr = xStr & "          AND 店舗CD = 0"
	xStr = xStr & "          AND 発注支援計算方法 = 3"
	xStr = xStr & "        GROUP BY 企業CD,業態CD,店舗CD"
	xStr = xStr & "      ) TBL_業態発注適正"
	xStr = xStr & "    ON M_業態.企業CD = TBL_業態発注適正.企業CD"
	xStr = xStr & "   AND M_業態.業態CD = TBL_業態発注適正.業態CD"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "      (SELECT 企業CD"
	xStr = xStr & "             ,業態CD"
	xStr = xStr & "             ,COUNT(*) AS 件数"
	xStr = xStr & "         FROM M_食材管理設定 WITH(NOLOCK)"
	xStr = xStr & "        WHERE 企業CD = " & aplngKigyoCd
	xStr = xStr & "          AND 業態CD <> 0"
	xStr = xStr & "          AND 店舗CD = 0"
	xStr = xStr & "          AND 発注支援計算方法 = 4"
	xStr = xStr & "        GROUP BY 企業CD,業態CD,店舗CD"
	xStr = xStr & "      ) TBL_業態発注定量"
	xStr = xStr & "    ON M_業態.企業CD = TBL_業態発注定量.企業CD"
	xStr = xStr & "   AND M_業態.業態CD = TBL_業態発注定量.業態CD"
	xStr = xStr & " WHERE M_業態.企業CD = " & aplngKigyoCd
	If xGyotaiListStr <> "0" Then
		xStr = xStr & "   AND M_業態.業態CD IN (" & xGyotaiListStr & ")"
	End If
	If apintSearchCopy_CopyMotoSetteiTani = 2 Then
		xStr = xStr & "   AND M_業態.業態CD <> " & CInt(right(apstrSearchCopy_CopyMotoGyotai,4))
	End If
	Select Case apintSearchCopy_CopySettei
	Case 1
		xStr = xStr & " AND EXISTS ("
		xStr = xStr & "  SELECT 'X' FROM M_食材管理設定 WITH(NOLOCK)"
		xStr = xStr & "  WHERE M_業態.企業CD = M_食材管理設定.企業CD"
		xStr = xStr & "    AND M_業態.業態CD = M_食材管理設定.業態CD"
		xStr = xStr & " )"
	Case 2
		xStr = xStr & " AND NOT EXISTS ("
		xStr = xStr & "  SELECT 'X' FROM M_食材管理設定 WITH(NOLOCK)"
		xStr = xStr & "  WHERE M_業態.企業CD = M_食材管理設定.企業CD"
		xStr = xStr & "    AND M_業態.業態CD = M_食材管理設定.業態CD"
		xStr = xStr & " )"
	End Select
	xStr = xStr & " ORDER BY M_業態.業態CD"
	
	afGetSakiDataGyotaiSql = xStr
	
End Function

Function afGetSakiDataTenpoSql()
'************************************************************************
'*  関数名　　　　: Function afGetSakiDataTenpoSql
'*  機能概要　　　: 複写先一覧用データ取得SQLの処理(店舗用)
'*  引数　　　　　: なし
'*  戻り値　　　　: SQL文字列
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.11.7  新規作成 by 井上
'*  　　　　　　　: Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'************************************************************************
Dim xTenpoList
Dim xTenpoListStr
Dim xIdx
	xTenpoList = Split(apstrSearchCopy_CopySakiTenpo, ",")
	For xIdx = 0 To UBound(xTenpoList)
		If xIdx = 0 Then
			xTenpoListStr = CStr(CInt(xTenpoList(xIdx)))
		Else
			xTenpoListStr = xTenpoListStr & "," & CStr(CInt(xTenpoList(xIdx)))
		End If
	Next

	'SQL文
	xStr = "SELECT"
	xStr = xStr & " MT_店舗選択表示.表示店舗CD"
	xStr = xStr & ",MT_店舗選択表示.表示名称"
	xStr = xStr & ",TBL_店舗計算.件数"
	xStr = xStr & ",TBL_店舗定量.件数"
	xStr = xStr & ",TBL_店舗発注適正.件数"
	xStr = xStr & ",TBL_店舗発注定量.件数"
	xStr = xStr & "  FROM MT_店舗選択表示 WITH(NOLOCK)"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "      (SELECT 企業CD"
	xStr = xStr & "             ,店舗CD"
	xStr = xStr & "             ,COUNT(*) AS 件数"
	xStr = xStr & "         FROM M_食材管理設定 WITH(NOLOCK)"
	xStr = xStr & "        WHERE 企業CD = " & aplngKigyoCd
	xStr = xStr & "          AND 業態CD = 0"
	xStr = xStr & "          AND 店舗CD <> 0"
	xStr = xStr & "          AND 発注支援計算方法 = 2"
	xStr = xStr & "        GROUP BY 企業CD,業態CD,店舗CD"
	xStr = xStr & "      ) TBL_店舗計算"
	xStr = xStr & "    ON MT_店舗選択表示.表示企業CD = TBL_店舗計算.企業CD"
	xStr = xStr & "   AND MT_店舗選択表示.表示店舗CD = TBL_店舗計算.店舗CD"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "      (SELECT 企業CD"
	xStr = xStr & "             ,店舗CD"
	xStr = xStr & "             ,COUNT(*) AS 件数"
	xStr = xStr & "         FROM M_食材管理設定 WITH(NOLOCK)"
	xStr = xStr & "        WHERE 企業CD = " & aplngKigyoCd
	xStr = xStr & "          AND 業態CD = 0"
	xStr = xStr & "          AND 店舗CD <> 0"
	xStr = xStr & "          AND 発注支援計算方法 = 1"
	xStr = xStr & "        GROUP BY 企業CD,業態CD,店舗CD"
	xStr = xStr & "      ) TBL_店舗定量"
	xStr = xStr & "    ON MT_店舗選択表示.表示企業CD = TBL_店舗定量.企業CD"
	xStr = xStr & "   AND MT_店舗選択表示.表示店舗CD = TBL_店舗定量.店舗CD"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "      (SELECT 企業CD"
	xStr = xStr & "             ,店舗CD"
	xStr = xStr & "             ,COUNT(*) AS 件数"
	xStr = xStr & "         FROM M_食材管理設定 WITH(NOLOCK)"
	xStr = xStr & "        WHERE 企業CD = " & aplngKigyoCd
	xStr = xStr & "          AND 業態CD = 0"
	xStr = xStr & "          AND 店舗CD <> 0"
	xStr = xStr & "          AND 発注支援計算方法 = 3"
	xStr = xStr & "        GROUP BY 企業CD,業態CD,店舗CD"
	xStr = xStr & "      ) TBL_店舗発注適正"
	xStr = xStr & "    ON MT_店舗選択表示.表示企業CD = TBL_店舗発注適正.企業CD"
	xStr = xStr & "   AND MT_店舗選択表示.表示店舗CD = TBL_店舗発注適正.店舗CD"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "      (SELECT 企業CD"
	xStr = xStr & "             ,店舗CD"
	xStr = xStr & "             ,COUNT(*) AS 件数"
	xStr = xStr & "         FROM M_食材管理設定 WITH(NOLOCK)"
	xStr = xStr & "        WHERE 企業CD = " & aplngKigyoCd
	xStr = xStr & "          AND 業態CD = 0"
	xStr = xStr & "          AND 店舗CD <> 0"
	xStr = xStr & "          AND 発注支援計算方法 = 4"
	xStr = xStr & "        GROUP BY 企業CD,業態CD,店舗CD"
	xStr = xStr & "      ) TBL_店舗発注定量"
	xStr = xStr & "    ON MT_店舗選択表示.表示企業CD = TBL_店舗発注定量.企業CD"
	xStr = xStr & "   AND MT_店舗選択表示.表示店舗CD = TBL_店舗発注定量.店舗CD"
	xStr = xStr & " WHERE MT_店舗選択表示.表示企業CD = " & aplngKigyoCd
	If xTenpoListStr <> "0" Then
		xStr = xStr & "   AND MT_店舗選択表示.表示順 IN (" & xTenpoListStr & ")"
	End If
	If apintSearchCopy_CopyMotoSetteiTani = 3 Then
		xStr = xStr & "   AND MT_店舗選択表示.表示順 <> " & apintSearchCopy_CopyMotoTenpo
	End If
	xStr = xStr & " AND 表示切替日 >= '" & left(cfSetDatetime(),10) & "'"
	Select Case apintSearchCopy_CopySettei
	Case 1
		xStr = xStr & " AND EXISTS ("
		xStr = xStr & "  SELECT 'X' FROM M_食材管理設定 WITH(NOLOCK)"
		xStr = xStr & "  WHERE MT_店舗選択表示.表示企業CD = M_食材管理設定.企業CD"
		xStr = xStr & "    AND MT_店舗選択表示.表示店舗CD = M_食材管理設定.店舗CD"
		xStr = xStr & " )"
	Case 2
		xStr = xStr & " AND NOT EXISTS ("
		xStr = xStr & "  SELECT 'X' FROM M_食材管理設定 WITH(NOLOCK)"
		xStr = xStr & "  WHERE MT_店舗選択表示.表示企業CD = M_食材管理設定.企業CD"
		xStr = xStr & "    AND MT_店舗選択表示.表示店舗CD = M_食材管理設定.店舗CD"
		xStr = xStr & " )"
	End Select
	xStr = xStr & " ORDER BY MT_店舗選択表示.表示店舗CD"

	afGetSakiDataTenpoSql = xStr
	
End Function

Sub asMakehtml()
'************************************************************************
'*  関数名　　　　: Sub asMakehtml
'*  機能概要　　　: Html作成
'*  引数　　　　　: 無し
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.11.7  新規作成 by 井上
'*  　　　　　　　: Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'************************************************************************
Dim xCopyMotoSetteiTaniNm
Dim xLabelMoto
Dim xCopyMotoNm
Dim xCopyMotoKeisan
Dim xCopyMotoTeiryo
Dim xCopyMotoHacchuTekisei
Dim xCopyMotoHacchuTeiryo
Dim xCopyMotoTmp
Dim xCopyHouhouNm
Dim xCopySakiSetteiTaniNm
Dim xLabelSaki
Dim xPage				'現在ページ
Dim xPageMax			'総ページ数
Dim xPageInfomation	    'ページ情報
Dim xVisibleBtnPrev		'前のデータボタン表示スタイル
Dim xVisibleBtnNext		'次のデータボタン表示スタイル
Dim xIdx
Dim xDispCnt

	'複写元の情報を設定
	Select Case apintSearchCopy_CopyMotoSetteiTani
	Case 1
		xCopyMotoSetteiTaniNm = "企業"
		xLabelMoto            = ""
	Case 2
		xCopyMotoSetteiTaniNm = "業態"
		xLabelMoto            = "業態名"
	Case 3
		xCopyMotoSetteiTaniNm = "店舗"
		xLabelMoto            = "店舗名"
	End Select
	'  初期値
	xCopyMotoKeisan        = "0件"
	xCopyMotoTeiryo        = "0件"
	xCopyMotoHacchuTekisei = "0件"
	xCopyMotoHacchuTeiryo  = "0件"
	For xIdx = 0 To Ubound(apintSearchCopy_CopyMotoTbl, 2)
		xCopyMotoNm  = Trim(CStr(cfNullToDefault(apintSearchCopy_CopyMotoTbl(0,0),"")))
		xCopyMotoTmp = cfChgKingaku(Trim(CStr(cfNullToZero(apintSearchCopy_CopyMotoTbl(2,xIdx))))) & "件"
		Select Case CStr(apintSearchCopy_CopyMotoTbl(1, xIdx))
			Case "2"
				xCopyMotoKeisan        = xCopyMotoTmp
			Case "1"
				xCopyMotoTeiryo        = xCopyMotoTmp
			Case "3"
				xCopyMotoHacchuTekisei = xCopyMotoTmp
			Case "4"
				xCopyMotoHacchuTeiryo  = xCopyMotoTmp
		End Select
	Next


	If apintSearchCopy_CopyHouhou = 0 Then
		xCopyHouhouNm = "内容確認後複写"
	Else
		xCopyHouhouNm = "一括複写"
	End If

	If apintSearchCopy_CopySakiResult <> SQL_DATA_NONE and apintSearchCopy_CopySakiResult <> SQL_DATA_DEL and apintSearchCopy_CopySakiResult <> SQL_NG Then

		If apintSearchCopy_CopySakiSetteiTani = 2 Then
			xCopySakiSetteiTaniNm = "業態"
			xLabelSaki            = "業態名"
		Else
			xCopySakiSetteiTaniNm = "店舗"
			xLabelSaki            = "店舗名"
		End If

		' 現在ページ
		xPage = CInt(aplngSearchCopy_RcdNumber/CInt(apintSearchCopy_DisplayCount)) + 1
		' 総ページ数
		xPageMax = (apintSearchCopy_CopySakiCnt + CInt(apintSearchCopy_DisplayCount) - 1) \ CInt(apintSearchCopy_DisplayCount)
		' ページ情報
		xPageInfomation = "（<select id=""selPage_Copy"" class=""selNum2"" onchange=""asjMovePage_Copy(this.value)"">"
			For xIdx = 1 To xPageMax
			If xIdx = xPage Then
				xPageInfomation = xPageInfomation & "<option value=""" & xIdx & """ selected>" & xIdx & "</option>"
			Else
				xPageInfomation = xPageInfomation & "<option value=""" & xIdx & """>" & xIdx & "</option>"
			End If
		Next
		xPageInfomation = xPageInfomation & "</select>/" & xPageMax & "ページ）"
	
		'ページ遷移ボタン表示制御
		If apintSearchCopy_CopySakiResult = BUTTON_BACK Or apintSearchCopy_CopySakiResult = BUTTON_BOTH Then
			xVisibleBtnPrev = "visible"
		Else
			xVisibleBtnPrev = "hidden"
		End If
		If apintSearchCopy_CopySakiResult = BUTTON_NEXT Or apintSearchCopy_CopySakiResult = BUTTON_BOTH Then
			xVisibleBtnNext = "visible"
		Else
			xVisibleBtnNext = "hidden"
		End If
	
	End If
%>
	<div id="divCopyMoto">
		<table class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin tablewidth">
		<colgroup>
			<col width="80px">
			<col width="80px">
			<col width="320px">
		</colgroup>
		<tr>
			<td class="sub_cell_header common_search_cell_title" style="padding:0" colspan="3">■複写元</td>
		</tr>
		<tr>
			<td class="sub_cell_header">設定単位</td>
			<td class="sub_cell_field" colspan="2"><%= xCopyMotoSetteiTaniNm %></td>
		</tr>
		<tr id="trLabelMoto">
			<td class="sub_cell_header"><%= xLabelMoto %></td>
			<td class="sub_cell_field" colspan="2"><%= xCopyMotoNm %></td>
		</tr>
		<tr>
			<td class="sub_cell_header" rowspan="2" >設定件数</td>
			<td class="sub_cell_header cell_center">適正(発注点)</td>
			<td class="sub_cell_field"><%= xCopyMotoHacchuTekisei %></td>
		</tr>
		<tr>
			<td class="sub_cell_header cell_center">定量(発注点)</td>
			<td class="sub_cell_field"><%= xCopyMotoHacchuTeiryo %></td>
		</tr>
<!-- Rev 13.2.19により、コメントアウト
		<tr>
			<td class="sub_cell_header" rowspan="2" >設定件数</td>
			<td class="sub_cell_header cell_center">計算</td>
			<td class="sub_cell_field"><%= xCopyMotoKeisan %></td>
		</tr>
		<tr>
			<td class="sub_cell_header cell_center">定量</td>
			<td class="sub_cell_field"><%= xCopyMotoTeiryo %></td>
		</tr>
-->
		</table>
	</div>
	<br>
	<div id="divSaiKensaku" style="margin-top: 10px;margin-bottom: 0px">
		<table width="510px">
		<tr>
			<td>
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH_AGAIN %>" id="imgSearchAgain_Copy" alt="再検索" class="img_right img_button">
			</td>
		</tr>
		</table>
	</div>
<%
	Select Case apintSearchCopy_CopySakiResult
	Case SQL_DATA_NONE	
		Call asMakeErrorhtml(MSG_INF007)
		Exit Sub
	Case SQL_DATA_DEL
		Call asMakeErrorhtml(MSG_ERR002)
		Exit Sub
	Case SQL_NG
		Call csOutputLogTxt(err.number, "asMakehtml(copy_meisai.asp):" & err.Description & "【SQL】" & apstrSql, "Error", SESSION("PROCID"))
		Call asMakeErrorhtml(MSG_ERR001)
		Exit Sub
	End Select
%>
	<div id="divKensakuKekkaPage">
		<table class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin tablewidth">
		<tr>
			<td class="sub_cell_header" style="padding:0">
				<table width="100%">
				<tr>
					<td width="97px" class="common_search_cell_title">
						<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="btnSearchCopyPrev" alt="前のデータ" class="img_button"
						 onclick="asjMovePrevPage_Copy();" style="visibility:<% = xVisibleBtnPrev %>;" />
					</td>
					<td class="common_search_cell_title"><% = xPageInfomation %></td>
					<td width="97px" class="common_search_cell_title">
						<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="btnSearchCopyNext" alt="次のデータ" class="img_button"
						 onclick="asjMoveNextPage_Copy();" style="visibility:<% = xVisibleBtnNext %>;" />
					</td>
				</tr>
				</table>
			</td>
		</tr>
		</table>
		<table class="tbl_radius tbl_shadow tbl_border tablewidth" style="margin-left : 12px;margin-right: 20px;">
		<colgroup>
			<col width="80px">
			<col >
		</colgroup>
		<tr>
			<td class="sub_cell_header common_search_cell_title" style="padding:0" colspan="2">■複写先</td>
		</tr>
		<tr>
			<td class="sub_cell_header">複写方法</td>
			<td class="sub_cell_field cell_left"><%=xCopyHouhouNm %></td>
		</tr>
		<tr>
			<td class="sub_cell_header">設定単位</td>
			<td class="sub_cell_field cell_left"><%=xCopySakiSetteiTaniNm %></td>
		</tr>
		</table>
		<table class="tbl_radius tbl_shadow tbl_border tablewidth" style="margin-left : 12px;margin-right: 20px;">
		<colgroup>
			<col width="350px">
			<col width="50px">
			<col width="50px">
			<col width="30px">
		</colgroup>
		<tr>
			<td class="sub_cell_header cell_center"><%=xLabelSaki %></td>
			<td class="sub_cell_header cell_center">適正<br>(発注点)</td>
			<td class="sub_cell_header cell_center">定量<br>(発注点)</td>
<!-- Rev 13.2.19により、コメントアウト
			<td class="sub_cell_header cell_center">計算</td>
			<td class="sub_cell_header cell_center">定量</td>
-->
			<td class="sub_cell_header cell_center">複写</td>
		</tr>
<%
	xDispCnt = 0	
	Dim xCopyTargetList
	Dim xTmp
	apstrSearchCopy_CopySakiTarget = Trim(CStr(Request("CopyTarget")))
	xCopyTargetList                = Split(apstrSearchCopy_CopySakiTarget, ",")
	If apintSearchCopy_CopySakiCnt > 0 Then
		Dim xCd
		Dim xName
		Dim xKeisan
		Dim xTeiryo
		Dim xHacchuTekisei
		Dim xHacchuTeiryo
		Dim xCheckedFlg
		
		xDispCnt = UBound(apintSearchCopy_CopySakiTbl, 2) 
		
		For xIdx = 0 To xDispCnt
			xCd     = CInt(cfNullToZero(apintSearchCopy_CopySakiTbl(0,xIdx)))
			xName   = Trim(CStr(cfNullToDefault(apintSearchCopy_CopySakiTbl(1,xIdx),"")))
			xKeisan = cfChgKingaku(Trim(CStr(cfNullToZero(apintSearchCopy_CopySakiTbl(2,xIdx)))))
			xTeiryo = cfChgKingaku(Trim(CStr(cfNullToZero(apintSearchCopy_CopySakiTbl(3,xIdx)))))
			xHacchuTekisei = cfChgKingaku(Trim(CStr(cfNullToZero(apintSearchCopy_CopySakiTbl(4,xIdx)))))
			xHacchuTeiryo  = cfChgKingaku(Trim(CStr(cfNullToZero(apintSearchCopy_CopySakiTbl(5,xIdx)))))
			xCheckedFlg = 0
			If IsArray(xCopyTargetList) Then
				For xTmp = 0 To UBound(xCopyTargetList)
					If CStr(xCopyTargetList(xTmp)) = CStr(xCd) Then
						xCheckedFlg = 1
						Exit For
					End If
				Next
			End If
%>
		<tr>
			<td class="sub_cell_field cell_left" ><%= xName %></td>
			<td class="sub_cell_field cell_right"><%= xHacchuTekisei %></td>
			<td class="sub_cell_field cell_right"><%= xHacchuTeiryo %></td>
<!-- Rev 13.2.19により、コメントアウト
			<td class="sub_cell_field cell_right"><%= xKeisan %></td>
			<td class="sub_cell_field cell_right"><%= xTeiryo %></td>
-->
			<td class="sub_cell_field cell_center">
				<input type="checkbox" id="idchkCopy_<%= xIdx %>" name="chkCopy_<%= xIdx %>" class="chkCopyTarget" value="<%= xCd %>" <% If apintSearchCopy_CopyHouhou = 0 Then %> checked disabled <% ElseIf xCheckedFlg = 1 Then %> checked <% End If %>/>
				<input type="hidden"   id="hidchkCopy_<%= xIdx %>" value="<%= xCd %>" />
			</td>
		</tr>
<%
		Next
	End If
%>
		</table>
		<input type="hidden" id="hidSearchCopy_DisplayCount" value="<% = apintSearchCopy_DisplayCount %>" />
		<input type="hidden" id="hidSearchCopy_RcdNumber"    value="<% = aplngSearchCopy_RcdNumber %>" />
		<input type="hidden" id="hidSearchCopy_DispCnt"      value="<% = xDispCnt %>" />
		<input type="hidden" id="hidCopyTarget"              value="<% = apstrSearchCopy_CopySakiTarget %>" />
	</div>
<%
End Sub

Sub asMakeErrorhtml(vMessage)
'************************************************************************
'*	関数名			: Sub asMakeErrorhtml
'*	機能概要		: エラーHtml作成
'*	引数			: vMessage：メッセージ
'*	備考			:
'*	更新履歴		: Rev 12.11.7  新規作成 by 井上
'************************************************************************
%>
	<table width="90%" height="200px">
	<tr>
		<td width="90%" height="200px" align="center" valign="middle">
			<span class="forMessage"><% = vMessage %></span>
		</td>
	</tr>
	</table>
<%
End Sub
%>

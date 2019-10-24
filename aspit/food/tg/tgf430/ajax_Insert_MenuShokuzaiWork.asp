<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../common/vbs_vbscript.asp"-->
<!--#INCLUDE FILE="../tgf430/const.asp"-->
<!--#INCLUDE FILE="../tgf430/default_html.asp"-->
<!--#INCLUDE FILE="../tgf430/default_vbs.asp"-->
<!--#INCLUDE FILE="../tgf430/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->
<%

'--------------------------------------------------------
' セッションチェック
'--------------------------------------------------------
If Not cfValidateSessionConnection() Then
	Response.End
End If

'--------------------------------------------------
' DB接続
'--------------------------------------------------
If cfConnectDatabase = False Then
	Response.End
End If

'--------------------------------------------------------
' メイン処理実行
'--------------------------------------------------------
Response.Clear
Call  asInsert_MenuShokuzaiWork()

'--------------------------------------------------
' DB切断
'--------------------------------------------------
cfCloseDatabase

'************************************************************************
'*  ファイル名	: ajax_Insert_MenuShokuzaiWork.asp
'*  機能概要	: メニュー検索レイヤーで選択したﾒﾆｭ-の食材をワークテーブルに登録
'*  備考		:
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*            　: Rev 14.5.21 レシピ展開DLLオブジェクト作成処理変更 by 福岡
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function asInsert_MenuShokuzaiWork()
	Dim objBASP
	Dim xIdx
	Dim xSql
	Dim xParameterList
	Dim xintResult
    Dim xintEdaCounter
    Dim xRecCnt
    Dim xResultCode
    	
	Dim xMaxGyouBangouCnt       '最大行番号取得用　レコード件数
	Dim xMaxGyouBangouTbl()     '最大行番号取得用　最大行番号
	Dim xMaxGyouBangou          '最大行番号+1
	
	Dim xTempShokuzaiInfoCnt    '登録するﾒﾆｭｰに登録されている食材情報レコード件数
	Dim xTempShokuzaiInfoTbl()  '登録するﾒﾆｭｰに登録されている食材情報
	
	'ﾒﾆｭｰ検索情報保持配列
	' 列0 : 企業ﾒﾆｭｰCD
	' 列1 : 企業ﾒﾆｭｰ名
    ' 列2 : 単価
	Dim apMenuSearchTbl()       'ﾒﾆｭｰ情報格納
	Dim apMenuSearchCnt         'ﾒﾆｭｰ情報レコード件数
	
	' 【パラメータ格納変数】
	Dim xlngLogonKigyoCd        'ログイン企業CD
	
	'-- 検索条件情報
	Dim xstrFurikaebi           '振替日
	Dim xstrMenuCd              'ﾒﾆｭｰｺｰﾄﾞ
	Dim xintMenuBaika           '売価
	
	Dim xGyoutaiCdCnt           '業態CD情報件数
	Dim xGyoutaiCdTbl()         '業態CD情報格納
	Dim xGyoutaiCd              '業態CD
	Dim xlngTenpoCD             '店舗CD追加
	Dim xlngBumonCD             '部門CD
	
	Dim xFurikaeSuryo
	Dim xKingaku
	Dim xMenuGenka
	
	Dim xMonth
	
	Dim agstrSysDate
	agstrSysDate = left(cfSetDatetime(),10)
    
    Dim xObjArgument
    '共通SQL関数用オブジェクト生成
    Set xObjArgument = New Argument_TenpoShiyoShokuzai

    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
    xObjArgument.Select_BaikaItem = True
	
	Set objBASP = Server.CreateObject("BASP21")

	'--------------------------------------------------
	' POSTされた値を取得
	'　※JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
	'--------------------------------------------------
	apstrLogName         = cfRequestToCStr("strLogName")
	xlngLogonKigyoCd     = cfTryCLng(Trim(Session("wk_ComCd")), 0)
	xstrFurikaebi        = cfRequestToCStrWithBASP("strFurikaebi", objBASP)
	xstrMenuCd           = Trim(CStr(Request("strMenuCd")))
	xintMenuBaika        = Trim(Clng(Request("intMenuBaika")))
	apstrStartUpDateTime = cfRequestToCStrWithBASP("strStartUpDateTime", objBASP)
	xlngTenpoCD          =  cfTryCLng(Clng(Request("lngMotoTenpoCD")), 0)
	xlngBumonCD          = cfTryCLng(Clng(Request("lngMotoBumonCD")), 0)
	
	
	'--------------------
	' --前処理--
	'--------------------
	' ■■同一ﾒﾆｭｰがすでにワークテーブルに存在するかの所在確認■■
	Set xParameterList = New ParameterList
	xSql = ""	
	xSql = xSql & "SELECT [WTS_振替伝票MF_ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
	xSql = xSql & "  FROM [WTS_振替伝票MF_ﾒﾆｭｰ]"
	xSql = xSql & " WHERE [WTS_振替伝票MF_ﾒﾆｭｰ].[SESSIONID] =  '" & Session.SessionID & "'" 
	xSql = xSql & "   AND [WTS_振替伝票MF_ﾒﾆｭｰ].[作成日時] =  '" & apstrStartUpDateTime & "'"
	xSql = xSql & "   AND [WTS_振替伝票MF_ﾒﾆｭｰ].[企業CD] =  " & xlngLogonKigyoCd
	xSql = xSql & "   AND [WTS_振替伝票MF_ﾒﾆｭｰ].[ﾒﾆｭｰCD] =  '" & xstrMenuCd & "'"
	'SQL実行
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "asInsert_MenuShokuzaiWork(ajax_Insert_MenuShokuzaiWork.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		' 所在が確認できたら何もせず終了
    	Set xParameterList = Nothing
		Response.Write("NON_ACTION")
		Exit Function
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
    	Set xParameterList = Nothing
        Response.Write(cfIIf(cfSystemRetryPossible(xResultCode),"TIMEOUT","ERROR"))
        Exit Function
    End Select

	Set xParameterList = Nothing
	
	' ■■ワークテーブルの最大行番取得■■
	Set xParameterList = New ParameterList
	xSql = ""	
	xSql = xSql & "SELECT MAX([行番号])"
	xSql = xSql & "  FROM [WTS_振替伝票MF_ﾒﾆｭｰ食材]"
	xSql = xSql & " WHERE [WTS_振替伝票MF_ﾒﾆｭｰ食材].[SESSIONID] =  '" & Session.SessionID & "'" 
	xSql = xSql & "   AND [WTS_振替伝票MF_ﾒﾆｭｰ食材].[作成日時] =  '" & apstrStartUpDateTime & "'"
	xSql = xSql & "   AND [WTS_振替伝票MF_ﾒﾆｭｰ食材].[企業CD] =  " & xlngLogonKigyoCd
	'SQL実行
    xResultCode = cfSelectPageData_CPT(xSql,xParameterList,0, 5,0, xMaxGyouBangouCnt, xMaxGyouBangouTbl,"Get_GyouBangou(ajax_Insert_MenuShokuzaiWork.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
		xintResult = P_CON_MEISAI_KENSAKU_SUCCESS
		' 最大行番号を取得
		If IsNull(xMaxGyouBangouTbl(0,0)) Then
				xMaxGyouBangou = 1
		Else
			xMaxGyouBangou = Clng(xMaxGyouBangouTbl(0,0))
			xMaxGyouBangou = xMaxGyouBangou + 1
			' 最大行番号は、最大値が99なので100以上の場合はエラーとする
			If xMaxGyouBangou > 99 Then
				xintResult = P_CON_MEISAI_KENSAKU_ERROR
				Exit Function
			End If
		End If
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("asInsert_MenuShokuzaiWork(ajax_Insert_MenuShokuzaiWork.asp):SQL_DATA_NONE", xSql, xParameterList)
		Set xParameterList = Nothing
		Response.Write("SQL_DATA_NONE")
		Exit Function
	Case Else
		Set xParameterList = Nothing
		Response.Write(cfIIf(cfSystemRetryPossible(xResultCode),"TIMEOUT","ERROR"))
		Exit Function
	End Select

	Set xParameterList = Nothing
	
	
	'--------------------------------------------------
	' 業態CD取得(振替元店舗の業態CDを取得)
	'--------------------------------------------------
	Set xParameterList = New ParameterList
	xSql = ""	
	xSql = xSql & "SELECT [M_店舗].[業態CD]"
	xSql = xSql & "  FROM [M_店舗] "
	xSql = xSql & " WHERE [M_店舗].[企業CD] = " & xlngLogonKigyoCd
	xSql = xSql & "   AND [M_店舗].[店舗CD] = " & xlngTenpoCD
	'SQL実行
    xResultCode = cfSelectPageData_CPT(xSql,xParameterList,0, 5,0, xGyoutaiCdCnt, xGyoutaiCdTbl,"asInsert_MenuShokuzaiWork(ajax_Insert_MenuShokuzaiWork.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
		If xGyoutaiCdCnt > 0 Then
			xGyoutaiCd = xGyoutaiCdTbl(0,0)
		End If
	Case SQL_DATA_NONE
		xintResult = P_CON_MEISAI_KENSAKU_NONE
		Set xParameterList = Nothing
		xGyoutaiCd = ""
	Case Else
		Set xParameterList = Nothing
		Response.Write(cfIIf(cfSystemRetryPossible(xResultCode),"TIMEOUT","ERROR"))
        Exit Function
    End Select

	
    '該当振替日の月度を取得
	Call csGetGetudo(xstrFurikaebi,apintKessanDay,apintGatsudoFlg,xMonth)
	
	Set xParameterList = Nothing
	
	
	' ■ メニューのレシピ展開処理を実行
	If cfEsecExpandRecipe(G_CON_RECIPE_MENU, apstrStartUpDateTime, xlngLogonKigyoCd, xlngTenpoCD, xGyoutaiCd, xstrMenuCd) = False Then
		Response.Write(cfIIf(apblnRetryPossible_tg, "TIMEOUT", "ERROR"))
		Call csDisposeObjRecipeDll  'レシピ展開DLLオブジェクトの解放
	    Exit Function
	End If

	' ■ 生成されたレシピ展開情報が他処理から削除されるのを防ぐためにロック取得
	If cfLockRecipe(G_CON_RECIPE_MENU, xlngLogonKigyoCd, xlngTenpoCD, xstrMenuCd, agstrSysDate, 0) = False Then
		Response.Write(cfIIf(apblnRetryPossible_tg, "TIMEOUT", "ERROR"))
		Call csDisposeObjRecipeDll  'レシピ展開DLLオブジェクトの解放
	    Exit Function
	End If
	
    Call csDisposeObjRecipeDll  'レシピ展開DLLオブジェクトの解放
	
	'--------------------------------------------------
	' メニューデータ取得
	'--------------------------------------------------
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "		[企業食材CD]"
	xSql = xSql & "		,[企業食材名称]"
	xSql = xSql & "		,[単位名称]"
	xSql = xSql & "		,[単価]"
	xSql = xSql & "		,[ﾒﾆｭｰCD]"
	xSql = xSql & "		,SUM([食材利用量])"
	xSql = xSql & "		,[調理倍率]"
	xSql = xSql & "FROM ( "
	xSql = xSql & "SELECT DISTINCT [TMP_レシピ展開_メニュー].[企業食材CD]"
	xSql = xSql & "     , [M_企業食材].[企業食材名称]"
	xSql = xSql & "     , [M_単位].[単位名称]"
	xSql = xSql & "     , " & cfGetSqlJissekiTanka(xstrFurikaebi,1,1) & " AS [単価]"
	xSql = xSql & "     , [TMP_レシピ展開_メニュー].[ﾒﾆｭｰCD]"
	xSql = xSql & "     , [TMP_レシピ展開_メニュー].[食材利用量]"
	xSql = xSql & "     , [M_企業食材].[調理倍率]"
	xSql = xSql & "  FROM [TMP_レシピ展開_メニュー]"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       [M_企業食材] "
	xSql = xSql & "    ON [TMP_レシピ展開_メニュー].[企業CD] = [M_企業食材].[企業CD] "
	xSql = xSql & "   AND [TMP_レシピ展開_メニュー].[企業食材CD] = [M_企業食材].[企業食材CD] "
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument)
	xSql = xSql & "       ) AS SYOKUZAI "
	xSql = xSql & "    ON [TMP_レシピ展開_メニュー].[企業CD] = SYOKUZAI.企業CD"
	xSql = xSql & "   AND [TMP_レシピ展開_メニュー].[店舗CD] = SYOKUZAI.店舗CD"
	xSql = xSql & "   AND [TMP_レシピ展開_メニュー].[企業食材CD] = SYOKUZAI.企業食材CD"
	xSql = xSql & "	  AND SYOKUZAI.開始日 <= '" & xstrFurikaebi & "'"
	xSql = xSql & "	  AND SYOKUZAI.終了日 > '" & xstrFurikaebi & "'"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       [M_単位] "
	xSql = xSql & "    ON SYOKUZAI.[調理単位CD] = [M_単位].[単位CD] "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT CASE WHEN 年月='" & xMonth & "' THEN 当月末本部最終仕入単価 ELSE 翌月末本部最終仕入単価 END as 本部単価"
	xSql = xSql & "             , CASE WHEN 年月='" & xMonth & "' THEN 当月末最終仕入単価 ELSE 翌月末最終仕入単価 END as 店舗単価"
	xSql = xSql & "             , 企業CD,店舗CD,部門CD,企業食材CD"
	xSql = xSql & "          FROM G_在庫F "
	xSql = xSql & "         WHERE 企業CD = " & aplngLogonKigyoCd
	xSql = xSql & "           AND 店舗CD = " & xlngTenpoCD 
	if ccur(xlngBumonCD)=-1 then
		xSql = xSql & "           AND 部門CD = 0"
	else
		xSql = xSql & "           AND 部門CD = " & xlngBumonCD
	end if
	xSql = xSql & "       ) AS WK"
	xSql = xSql & "    ON SYOKUZAI.企業CD =  WK.企業CD "
	xSql = xSql & "   AND SYOKUZAI.店舗CD =  WK.店舗CD "
	xSql = xSql & "   AND SYOKUZAI.企業食材CD =  WK.企業食材CD "
	xSql = xSql & " WHERE [TMP_レシピ展開_メニュー].[開始日] <= '" &  xstrFurikaebi & "'"
	xSql = xSql & "   AND [TMP_レシピ展開_メニュー].[終了日] >= '" &  xstrFurikaebi & "'"
	xSql = xSql & "   AND [TMP_レシピ展開_メニュー].[企業CD] = " & aplngLogonKigyoCd
	xSql = xSql & "   AND [TMP_レシピ展開_メニュー].[店舗CD] = " & xlngTenpoCD
	xSql = xSql & "   AND [TMP_レシピ展開_メニュー].[ﾒﾆｭｰCD] = '" & xstrMenuCd & "'"
	xSql = xSql & "	  AND [TMP_レシピ展開_メニュー].[出庫対象フラグ] = 1"
	xSql = xSql & " ) AS 食材情報"
	xSql = xSql & "	GROUP BY [企業食材CD]"
	xSql = xSql & "			,[企業食材名称]"
	xSql = xSql & "			,[単価]"
	xSql = xSql & "			,[単位名称]"
	xSql = xSql & "			,[ﾒﾆｭｰCD]"
	xSql = xSql & "			,[調理倍率]"	
	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempShokuzaiInfoCnt, xTempShokuzaiInfoTbl, "asInsert_MenuShokuzaiWork(ajax_Insert_MenuShokuzaiWork.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
		Response.Write("SQL_DATA_NONE")
		Exit Function
	Case Else
		Set xParameterList = Nothing
		Response.Write(cfIIf(cfSystemRetryPossible(xResultCode),"TIMEOUT","ERROR"))
		Exit Function

    End Select

	Set xParameterList = Nothing
	
	
	'--------------------------------------------------
	' ワークデータ登録
	'--------------------------------------------------
	If xTempShokuzaiInfoCnt > 0 Then
		xMenuGenka = 0
		xintEdaCounter = 1
		
		'■『WTS_振替伝票MF_ﾒﾆｭｰ食材』登録
		xSql = ""
		xSql = xSql & "INSERT INTO [WTS_振替伝票MF_ﾒﾆｭｰ食材]"
		xSql = xSql & " ( [WTS_振替伝票MF_ﾒﾆｭｰ食材].[SESSIONID]"
		xSql = xSql & " , [WTS_振替伝票MF_ﾒﾆｭｰ食材].[作成日時]"
		xSql = xSql & " , [WTS_振替伝票MF_ﾒﾆｭｰ食材].[企業CD]"
		xSql = xSql & " , [WTS_振替伝票MF_ﾒﾆｭｰ食材].[行番号]"
		xSql = xSql & " , [WTS_振替伝票MF_ﾒﾆｭｰ食材].[枝番号]"
		xSql = xSql & " , [WTS_振替伝票MF_ﾒﾆｭｰ食材].[ﾒﾆｭｰCD]"
		xSql = xSql & " , [WTS_振替伝票MF_ﾒﾆｭｰ食材].[企業食材CD]"
		xSql = xSql & " , [WTS_振替伝票MF_ﾒﾆｭｰ食材].[企業食材名称]"
		xSql = xSql & " , [WTS_振替伝票MF_ﾒﾆｭｰ食材].[振替数量]"
		xSql = xSql & " , [WTS_振替伝票MF_ﾒﾆｭｰ食材].[単位名称]"
		xSql = xSql & " , [WTS_振替伝票MF_ﾒﾆｭｰ食材].[食材利用量]"
		xSql = xSql & " , [WTS_振替伝票MF_ﾒﾆｭｰ食材].[調理倍率]"
		xSql = xSql & " , [WTS_振替伝票MF_ﾒﾆｭｰ食材].[単価]"
		xSql = xSql & " , [WTS_振替伝票MF_ﾒﾆｭｰ食材].[金額]"
		xSql = xSql & " , [WTS_振替伝票MF_ﾒﾆｭｰ食材].[摘要]"
		xSql = xSql & ") VALUES "
		For xIdx = 0 To UBound(xTempShokuzaiInfoTbl, 2)
			xFurikaeSuryo = 0
			xKingaku = 0
			xMenuGenka = xMenuGenka + CDbl(xTempShokuzaiInfoTbl(3,xIdx)) * CDbl(xTempShokuzaiInfoTbl(5,xIdx))
			If xIdx = 0 Then
				xSql = xSql & "  ("
			Else
				xSql = xSql & "  ,("
			End If
			xSql = xSql & "  '" & Session.SessionID & "'"                '-- セッションID
			xSql = xSql & " ,'" & apstrStartUpDateTime & "'"            '-- 作成日時
			xSql = xSql & " , " & aplngLogonKigyoCd                      '-- ログイン企業CD
			xSql = xSql & " , " & xMaxGyouBangou                         '-- 行番号
			xSql = xSql & " , " & xintEdaCounter                         '-- 枝番号
			xSql = xSql & " ,'" & xTempShokuzaiInfoTbl(4,xIdx) & "'"    '-- ﾒﾆｭｰCD
			xSql = xSql & " ,'" & xTempShokuzaiInfoTbl(0,xIdx) & "'"    '-- 企業食材CD
			xSql = xSql & " ,'" & xTempShokuzaiInfoTbl(1,xIdx) & "'"    '-- 企業食材名称
			xSql = xSql & " , " & xFurikaeSuryo                         '-- 振替数量
			xSql = xSql & " ,'" & xTempShokuzaiInfoTbl(2,xIdx) & "'"    '-- 単位名称
			xSql = xSql & " , " &  xTempShokuzaiInfoTbl(5,xIdx)          '-- 食材利用量
			xSql = xSql & " , " &  xTempShokuzaiInfoTbl(6,xIdx)          '-- 調理倍率
			xSql = xSql & " , " & xTempShokuzaiInfoTbl(3,xIdx)           '-- 単価
			xSql = xSql & " , " & xKingaku                               '-- 金額
			xSql = xSql & " ,''"                                        '-- 摘要
			xSql = xSql & ")"
			xintEdaCounter = xintEdaCounter + 1
		Next
		'INSERT実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "asInsert_MenuShokuzaiWork(ajax_Insert_MenuShokuzaiWork.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
			Set xParameterList = Nothing
			Response.Write(cfIIf(cfSystemRetryPossible(xResultCode),"TIMEOUT","ERROR"))
			Exit Function        
        End If

		'原価を四捨五入
		xMenuGenka = Round(xMenuGenka, 2)
		
		'■『WTS_振替伝票MF_ﾒﾆｭｰ』登録
		xSql = ""
		xSql = xSql & "INSERT INTO [WTS_振替伝票MF_ﾒﾆｭｰ]"
		xSql = xSql & " ( [WTS_振替伝票MF_ﾒﾆｭｰ].[SESSIONID]"
		xSql = xSql & " , [WTS_振替伝票MF_ﾒﾆｭｰ].[作成日時]"
		xSql = xSql & " , [WTS_振替伝票MF_ﾒﾆｭｰ].[企業CD]"
		xSql = xSql & " , [WTS_振替伝票MF_ﾒﾆｭｰ].[行番号]"
		xSql = xSql & " , [WTS_振替伝票MF_ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
		xSql = xSql & " , [WTS_振替伝票MF_ﾒﾆｭｰ].[振替数量]"
		xSql = xSql & " , [WTS_振替伝票MF_ﾒﾆｭｰ].[売価]"
		xSql = xSql & " , [WTS_振替伝票MF_ﾒﾆｭｰ].[売価金額]"
		xSql = xSql & " , [WTS_振替伝票MF_ﾒﾆｭｰ].[原価]"
		xSql = xSql & " , [WTS_振替伝票MF_ﾒﾆｭｰ].[原価金額]"
		xSql = xSql & ") VALUES ("
		xSql = xSql & "   '" & Session.SessionID & "'"            '-- セッションID
		xSql = xSql & " , '" & apstrStartUpDateTime & "'"        '-- 作成日時
		xSql = xSql & " ,  " & aplngLogonKigyoCd                  '-- ログイン企業CD
		xSql = xSql & " ,  " & xMaxGyouBangou                     '-- 行番号
		xSql = xSql & " , '" & xstrMenuCd & "'"                  '-- ﾒﾆｭｰCD
		xSql = xSql & " , 0"                                     '-- 振替数量
		xSql = xSql & " ,  " & xintMenuBaika              '-- 売価
		xSql = xSql & " , 0"                                     '-- 売価金額
		xSql = xSql & " ,  " & xMenuGenka                        '-- 原価
		xSql = xSql & " , 0"                                     '-- 原価金額
		xSql = xSql & ")"
		'INSERT実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "asInsert_MenuShokuzaiWork(ajax_Insert_MenuShokuzaiWork.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
			Set xParameterList = Nothing
			Response.Write(cfIIf(cfSystemRetryPossible(xResultCode),"TIMEOUT","ERROR"))
			Exit Function        
        End If
	End If
	
	'--------------------------------------------------
	' 正常終了
	'--------------------------------------------------
	Response.Write("SUCCESS," & xMenuGenka)

End function
%>
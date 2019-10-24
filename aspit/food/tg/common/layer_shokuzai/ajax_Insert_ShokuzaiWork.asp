<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common/vbs_vbscript.asp"-->


<%
Call  csInsert_ShokuzaiWork()

'************************************************************************
'*  ファイル名	: ajax_Insert_ShokuzaiWork.asp
'*  機能概要	: 食材検索レイヤーで選択した食材をワークテーブルに登録
'*  備考		:
'*  更新履歴	: Rev 15.2.11 新規作成 by 末永
'*              : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function csInsert_ShokuzaiWork()

	Dim objBASP
	Dim xIdx
	Dim xSql
	Dim xSecond
	Dim xParameterList
	Dim xintResult
    Dim xintEdaCounter
    Dim xRecCnt
    Dim xMaxGyouBangouCnt       '-- 最大行番号取得用　レコード件数
	Dim xMaxGyouBangouTbl()     '-- 最大行番号取得用　最大行番号
    Dim xstrStartUpDateTime
	
	' 【パラメータ格納変数】
	Dim xlngLogonKigyoCd        'ログイン企業CD
	
	'-- 検索条件情報
	Dim xstrShokuzaiCd          '-- 食材CD
	Dim xstrShokuzaiNm          '-- 食材名称
	Dim xstrShokuzaiTaniNm      '-- 食材単位名称
	Dim xintShokuzaiTanka       '-- 食材単位
	Dim xintMaxGyouBangou		'-- 最大行番号
	Dim xstrFurikaebi			'-- 振替日
	Dim xintTenpoCd				'-- 店舗CD
	Dim xintBumonCd				'-- 部門CD
	Dim xintSenniFlg			'-- 在庫照会からの遷移フラグ
    Dim xResultCode
	Dim xObjArgument

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End
	End If

    '共通SQL関数用オブジェクト生成
    Set xObjArgument = New Argument_TenpoShiyoShokuzai

    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
    xObjArgument.Select_BaikaItem = True

	
	Set objBASP = Server.CreateObject("BASP21")
    Set xParameterList = New ParameterList

	'--------------------------------------------------
	' POSTされた値を取得
	'　※JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
	'--------------------------------------------------
    
    xstrStartUpDateTime     = cfRequestToCStrWithBASP("strStartUpDateTime", objBASP) '-- アプリケーション起動日時
    xlngLogonKigyoCd        = cfTryCLng(Trim(Session("wk_ComCd")), 0)                '-- ログオン企業CD
    xstrShokuzaiCd          = Trim(CStr(Request("strShokuzaiCd")))                   '-- 企業食材CD
    xstrShokuzaiNm          = cfRequestToCStrWithBASP("strShokuzaiNm", objBASP)      '-- 食材名称
    xstrShokuzaiTaniNm      = cfRequestToCStrWithBASP("strShokuzaiTaniNm", objBASP)  '-- 食材単位名称
    xintShokuzaiTanka       = cfRequestToCCur("intShokuzaiTanka",0)                  '-- 単価
    xintMaxGyouBangou       = Trim(CInt(Request("xintMaxGyouBangou")))               '-- 行番号
    xstrFurikaebi			= Trim(CStr(Request("strFurikaebi")))					 '-- 振替日
    xintTenpoCd				= cfRequestToCInt("intTenpoCd",0)						 '-- 店舗CD
    xintBumonCd				= cfRequestToCInt("intBumonCd",0)						 '-- 部門CD
    xintSenniFlg			= cfRequestToCInt("xintSenniFlg",0)						 '-- 遷移フラグ


    '--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------
	' --前処理--
	'--------------------
	' ■■同一食材がすでにワークテーブルに存在するかの所在確認■■
	xSql = ""	
	' SELECT
	xSql = xSql & " SELECT "
	xSql = xSql & " [WTS_振替伝票MF_食材].[企業食材CD]"
	' FROM
	xSql = xSql & " FROM "
	xSql = xSql & " [WTS_振替伝票MF_食材]"
	' WHERE
	xSql = xSql & " WHERE "
	xSql = xSql & " [WTS_振替伝票MF_食材].[SESSIONID] =  '" & Session.SessionID & "'" 
	xSql = xSql & " AND [WTS_振替伝票MF_食材].[作成日時] =  '" & xstrStartUpDateTime & "'"
	xSql = xSql & " AND [WTS_振替伝票MF_食材].[企業CD] =  " & xlngLogonKigyoCd
	xSql = xSql & " AND [WTS_振替伝票MF_食材].[企業食材CD] =  '" & xstrShokuzaiCd & "'"
	
	'SQL実行
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "Exist_ShokuzaiCd(ajax_Insert_ShokuzaiWork.asp)", "tg_layer_shokuzai", False)
    Select Case xResultCode
    Case SQL_SUCCESS
	    ' 所在が確認できたら何もせず終了
		Response.Clear  
	    Response.Write("NON_ACTION")
		Exit Function
    Case SQL_DATA_NONE

    Case Else
        'SQL_NG
		Response.Clear  
	    Response.Write(cfIIf(cfSystemRetryPossible(xResultCode), "TIMEOUT", "ERROR"))
		Exit Function
    End Select

	Set xParameterList = Nothing
	Set xParameterList = New ParameterList
	
	
	' ■■ワークテーブルの最大行番取得■■
	xSql = ""	
	' SELECT
	xSql = xSql & " SELECT "
	xSql = xSql & " MAX([行番号])"
	' FROM
	xSql = xSql & " FROM "
	xSql = xSql & " [WTS_振替伝票MF_食材]"
	' WHERE
	xSql = xSql & " WHERE "
	xSql = xSql & " [WTS_振替伝票MF_食材].[SESSIONID] =  '" & Session.SessionID & "'" 
	xSql = xSql & " AND [WTS_振替伝票MF_食材].[作成日時] =  '" & xstrStartUpDateTime & "'"
	xSql = xSql & " AND [WTS_振替伝票MF_食材].[企業CD] =  " & xlngLogonKigyoCd
	
	'SQL実行

    xResultCode = cfSelectPageData_CPT(xSql,xParameterList,0, 5,0, xMaxGyouBangouCnt, xMaxGyouBangouTbl,"Get_GyouBangou(ajax_Insert_MenuShokuzaiWork.asp)", "tg_layer_shokuzai", False)
    Select Case xResultCode
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
		xintResult = 1
		' 最大行番号を取得
		If IsNull(xMaxGyouBangouTbl(0,0)) Then
		    xintMaxGyouBangou = 1
		Else
		    xintMaxGyouBangou = CInt(xMaxGyouBangouTbl(0,0))
		    xintMaxGyouBangou = xintMaxGyouBangou + 1
		    ' 最大行番号は、最大値が99なので100以上の場合はエラーとする
		    If xintMaxGyouBangou > 99 Then
		        xintResult = 99
			    Exit Function
		    End If
		End If
    Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("asInsert_MenuShokuzaiWork(ajax_Insert_MenuShokuzaiWork.asp):SQL_DATA_NONE", xSql, xParameterList)
		Set xParameterList = Nothing
        Response.Clear  
		Response.Write("SQL_DATA_NONE")
		Exit Function
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Response.Clear  
		Response.Write(cfIIf(cfSystemRetryPossible(xResultCode),"TIMEOUT","ERROR"))
		Exit Function
    End Select

	xParameterList.Clear
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	If xintSenniFlg = 1 Then
		xSql = ""
		xSql = xSql & " SELECT "
		xSql = xSql & " CASE WHEN 店舗区分 = 2"
		xSql = xSql & "		 THEN " & cfGetSqlJissekiTanka(xstrFurikaebi,0,1)
		xSql = xSql & "		 ELSE " & cfGetSqlJissekiTanka(xstrFurikaebi,1,1)
		xSql = xSql & "	END AS 単価"
		xSql = xSql & " FROM  (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS SYOKUZAI "
		xSql = xSql & " LEFT JOIN M_店舗"
		xSql = xSql & " ON [M_店舗].[企業CD] = [SYOKUZAI].[企業CD]"  
		xSql = xSql & " AND [M_店舗].[店舗CD] = [SYOKUZAI].[店舗CD]"
		xSql = xSql & " LEFT JOIN"
		xSql = xSql &      " (SELECT "
		xSql = xSql &        "  CASE WHEN 年月 = dbo.fn_GetGetsudo('" & xstrFurikaebi & "',決算日,月度ﾌﾗｸﾞ) THEN 当月末本部最終仕入単価 ELSE 翌月末本部最終仕入単価 END as 本部単価"
		xSql = xSql &        " ,CASE WHEN 年月 = dbo.fn_GetGetsudo('" & xstrFurikaebi & "',決算日,月度ﾌﾗｸﾞ) THEN 当月末最終仕入単価 ELSE 翌月末最終仕入単価 END as 店舗単価"
		xSql = xSql &        " ,M_企業.企業CD,店舗CD,部門CD,企業食材CD FROM G_在庫F "
		xSql = xSql &		 "		  LEFT JOIN M_企業"
		xSql = xSql &		 "		  ON M_企業.企業CD = G_在庫F.企業CD"
		xSql = xSql &      " WHERE G_在庫F.企業CD = " & xlngLogonKigyoCd & " AND 店舗CD = " & xintTenpoCd & " AND 部門CD = " & xintBumonCd
		xSql = xSql & ") as WK"
		xSql = xSql & " ON SYOKUZAI.企業CD =  WK.企業CD "
		xSql = xSql & " AND SYOKUZAI.店舗CD =  WK.店舗CD "
		xSql = xSql & " AND SYOKUZAI.企業食材CD =  WK.企業食材CD "
		xSql = xSql & " AND NOT ("
		xSql = xSql & "      [SYOKUZAI].[ロス管理対象区分] = 0 AND "
		xSql = xSql & "      [SYOKUZAI].[半製品区分] = 1 "

		xSql = xSql & "     )"
		' WHERE
		xSql = xSql & " WHERE"
		xSql = xSql & " [SYOKUZAI].[企業CD] = " & xlngLogonKigyoCd
		xSql = xSql & " AND [SYOKUZAI].[店舗CD] = " & xintTenpoCd
		xSql = xSql & " AND [SYOKUZAI].[企業食材CD] = '" & xstrShokuzaiCd & "'"
		xSql = xSql & " AND [SYOKUZAI].[開始日] <= '" & xstrFurikaebi & "'"
		xSql = xSql & " AND [SYOKUZAI].[終了日] > '" & xstrFurikaebi & "'"	
		
		'SQL実行
        xResultCode = cfSelectFirstData_CPT(xSql,xParameterList, xintShokuzaiTanka,"Get_GyouBangou(ajax_Insert_MenuShokuzaiWork.asp)", "tg_layer_shokuzai", False)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
			xintShokuzaiTanka = 0
        Case Else
            'SQL_NG
            Set xParameterList = Nothing
            Response.Clear
			Response.Write(cfIIf(cfSystemRetryPossible(xResultCode),"TIMEOUT","ERROR"))
			Exit Function
        End Select

	End If

	xParameterList.Clear
	xSql = ""
    'ワークデータ登録SQL文
    xSql = xSql & "  INSERT INTO [WTS_振替伝票MF_食材]"
    xSql = xSql & "  ("
    xSql = xSql & "  [WTS_振替伝票MF_食材].[SESSIONID]"
    xSql = xSql & " ,[WTS_振替伝票MF_食材].[作成日時]"
    xSql = xSql & " ,[WTS_振替伝票MF_食材].[企業CD]"
    xSql = xSql & " ,[WTS_振替伝票MF_食材].[行番号]"
    xSql = xSql & " ,[WTS_振替伝票MF_食材].[企業食材CD]"
    xSql = xSql & " ,[WTS_振替伝票MF_食材].[企業食材名称]"
    xSql = xSql & " ,[WTS_振替伝票MF_食材].[振替数量]"
    xSql = xSql & " ,[WTS_振替伝票MF_食材].[単位名称]"
    xSql = xSql & " ,[WTS_振替伝票MF_食材].[単価]"
    xSql = xSql & " ,[WTS_振替伝票MF_食材].[金額]"
    xSql = xSql & " ,[WTS_振替伝票MF_食材].[摘要]"
    xSql = xSql & ")"
        
    xSql = xSql & "  VALUES"
    xSql = xSql & "  ("
    xSql = xSql & " '" & Session.SessionID & "'"            '-- セッションID
    xSql = xSql & " ,'" & xstrStartUpDateTime & "'"        '-- 作成日時
    xSql = xSql & " ," & xlngLogonKigyoCd                  '-- ログイン企業CD
    xSql = xSql & " ," & xintMaxGyouBangou                  '-- 行番号
    xSql = xSql & " ,'" & xstrShokuzaiCd & "'"              '-- 企業食材CD
    xSql = xSql & " ,'" & xstrShokuzaiNm & "'"              '-- 企業食材名称
    xSql = xSql & " ,0"                                     '-- 振替数量
    xSql = xSql & " ,'" & xstrShokuzaiTaniNm & "'"          '-- 単位名称
    xSql = xSql & " ," & xintShokuzaiTanka                  '-- 単価
    xSql = xSql & " ,0"                                     '-- 金額
    xSql = xSql & " ,''"                                    '-- 摘要
    xSql = xSql & ")"
    
    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "asInsert_MenuShokuzaiWork(ajax_Insert_MenuShokuzaiWork.asp)", "tg_layer_shokuzai", False)
    Select Case xResultCode
    Case SQL_SUCCESS
        Response.Clear  
        Response.Write("SUCCESS," & xintMaxGyouBangou & "," & xintShokuzaiTanka)
    Case Else
        'SQL_NG
        Response.Clear  
        Response.Write(cfIIf(cfSystemRetryPossible(xResultCode),"TIMEOUT","ERROR"))
    End Select

    Set xParameterList = Nothing
    '--------------------------------------------------
	' DB切断
	'--------------------------------------------------
	cfCloseDatabase

End function
%>
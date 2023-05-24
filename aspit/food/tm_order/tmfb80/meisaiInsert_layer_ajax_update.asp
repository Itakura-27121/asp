<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->


<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfb80/const.asp"-->
<!--#INCLUDE FILE="../tmfb80/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmfb80/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisaiInsert_layer_ajax_update.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'*  更新履歴    : Rev 23.5.11  V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
'************************************************************************
	'■変数宣言
	Dim apstrInsertDate             'データ登録日時(システム日付)
	Dim apintResultCode				'結果コード
	Dim apstrWorkCreateDate			'ワーク作成日
	Dim apRequestDataMap
	Dim xstrSessionID
	
	Dim xintSetteiKbn
    Dim xstrShiteibi
    Dim xintHaisoBumonCD
    Dim xintHaisoPatternCD
    Dim xintUpdHyojKbn
	
	Dim xHacchubi
	Dim xHacchubi_Y
	Dim xHacchubi_M
	Dim xHacchubi_D
	
	Dim xRetShimejikan
	
	Dim xShimejikanCnt
	Dim xShimejikanList()

    Dim apListTblCnt                    'ワークテーブルの該当レコード数
    Dim apListTblHaisoShimejikan()      'ワークテーブルのデータ格納用配列
    Dim xstrErrorTenpoName              'アラート作成用店舗名称
    Dim xNohinbiAdd1Day                 'アラート作成用納品日
    Dim xIsExecuteRollBack              'ロールバック処理を実行するかのステータス  
    apListTblCnt = 0  
    xstrErrorTenpoName = ""
    xIsExecuteRollBack = False
	
	Dim xArrSearchTaisho
    'xArrSearchTaisho(0)   地区CD
    'xArrSearchTaisho(1)   店舗CD
    'xArrSearchTaisho(2)   配送ﾊﾟﾀｰﾝCD
    'xArrSearchTaisho(3)   配送部門CD
    'xArrSearchTaisho(4)   地区店舗区分(0:全地区 1:地区 2:店舗)
    'xArrSearchTaisho(5)   休日区分(0:休日設定 1:追加配送 9:締時間)
    'xArrSearchTaisho(6)   設定区分(0:設定解除処理 1:設定処理)
	
	Const P_CON_CHIKU_CD        = 0
	Const P_CON_TENPO_CD        = 1
	Const P_CON_HAISO_PT_CD     = 2
	Const P_CON_HAISO_BUMON_CD  = 3
	Const P_CON_CHIKU_TENPO_KBN = 4
	Const P_CON_KYUJITU_KBN     = 5
	Const P_CON_SETTEI_KBN      = 6
	
	Const P_CON_COL_UPD_CHIKU_CD        = 0
	Const P_CON_COL_UPD_TENPO_CD        = 1
	Const P_CON_COL_UPD_KYUJITU_KBN     = 2
	Const P_CON_COL_UPD_HACCHUBI        = 3
	Const P_CON_COL_UPD_SHIMEJIKAN      = 4
	Const P_CON_COL_UPD_KYUJITU_KIKAN   = 5
	Const P_CON_COL_UPD_MEISAI_FLG      = 6

    Const P_CON_ERROR_DATA_ROLLBACK     = 10    'meisaiInsert_layer_js.aspでのアラート判断用定数
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrLogName		= apRequestDataMap.GetStr("strLogName")
	xHacchubi_Y			= apRequestDataMap.GetStr("dateHacchubi_Y")
	xHacchubi_M			= apRequestDataMap.GetStr("dateHacchubi_M")
	xHacchubi_D			= apRequestDataMap.GetStr("dateHacchubi_D")
	xArrSearchTaisho    = Split(apRequestDataMap.GetStr("idKensakuHacchuDate-TempID"), "_")
	'発注日(YYYY/MM/DD)
	xHacchubi = xHacchubi_Y & "/" & xHacchubi_M & "/" & xHacchubi_D

	xstrSessionID		= Session.SessionID
    'WM_配送ｶﾚﾝﾀﾞの作成日時
    apstrInsertDate     = cfSetDatetime()
	apstrWorkCreateDate	= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", "0")
	xintSetteiKbn       = apRequestDataMap.GetInt("hidLayerSettei", P_CON_SETTEI_HAISO)
    xstrShiteibi		= apRequestDataMap.GetStr("hidLayerShiteibi")
    xintHaisoBumonCD    = apRequestDataMap.GetInt("hidLayerHaisoBumonCD", 0)
    xintHaisoPatternCD  = apRequestDataMap.GetLng("hidLayerHaisoPatternCD", 0)
    xintUpdHyojKbn      = apRequestDataMap.GetInt("hidLayerHyojiKbn", 0)
    
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	If apstrWorkCreateDate = "0" Then
	    '--------------------------------------------------
	    ' 締時間取得処理
	    '--------------------------------------------------
	    Call asGet_Shimejikan()
    Else
	    '--------------------------------------------------
	    ' 更新処理
	    '--------------------------------------------------
    	Call asMain_MeisaiUpdate()
    End If
    
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	If apstrWorkCreateDate = "0" Then
	    Response.Clear()
	    Response.Write(apintResultCode & "," & xRetShimejikan)
        Response.End
    Else
        If apintDefault_ErrCd = P_CON_ERROR_DATA_ROLLBACK Then
            'アラート用のデータ作成
            Call asCreateHtml_CreateAlertMessageHtml(xstrErrorTenpoName, xNohinbiAdd1Day)
        End If
    	Call asCreateHTML_UpdateMessage()
    End If

Sub asGet_Shimejikan()
'************************************************************************
'*  関数名      : Sub asGet_Shimejikan()
'*  機能概要    : 発注締時間取得処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
	
    Dim xSql
    Dim xParameterList
    Dim xRecCnt
    Dim xIdx

	Set xParameterList = New ParameterList

	xSql = ""
    xSql = xSql & "SELECT TOP 1 TOP_締時間.* FROM "
    xSql = xSql & "("

	'臨時締時間
	xSql = xSql & "SELECT "
	xSql = xSql & "      0 AS 表示用ﾌﾗｸﾞ "
	xSql = xSql & "     ,発注締時間 "
	xSql = xSql & "FROM M_発注締時間配送 "	
	xSql = xSql & "WHERE 企業CD = ? "
	xSql = xSql & "  AND 配送部門CD = ? "
	xSql = xSql & "  AND 配送ﾊﾟﾀｰﾝCD = ? "
	xSql = xSql & "  AND 発注日 = ? "
	xSql = xSql & "  AND 発注曜日 = 0 "
	xSql = xSql & "  AND 当日納品区分 = 0 "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		                    '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_HAISO_BUMON_CD), 4, 0)	'配送部門CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_HAISO_PT_CD), 4, 0)	    '配送ﾊﾟﾀｰﾝCD:Numeric(8, 0)
	Call xParameterList.AddVarchar(xHacchubi, 10)                                   '発注日
	
	If xArrSearchTaisho(P_CON_CHIKU_TENPO_KBN) = 0 Then
	    xSql = xSql & "  AND 地区CD = 0 "
	    xSql = xSql & "  AND 店舗CD = 0 "
	ElseIf xArrSearchTaisho(P_CON_CHIKU_TENPO_KBN) = 1 Then
	    xSql = xSql & "  AND 地区CD = ? "
	    xSql = xSql & "  AND 店舗CD = 0 "
        Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_CHIKU_CD), 4, 0)	    '地区CD:Numeric(8, 0)
	Else
	    xSql = xSql & "  AND 地区CD = 0 "
	    xSql = xSql & "  AND 店舗CD = ? "
        Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_TENPO_CD), 4, 0)	    '店舗CD:Numeric(8, 0)
	End If

	'基本締時間
	xSql = xSql & "UNION "
	xSql = xSql & "SELECT "
	xSql = xSql & "      1 AS 表示用ﾌﾗｸﾞ "
	xSql = xSql & "     ,発注締時間 "
	xSql = xSql & "FROM M_発注締時間配送 "	
	xSql = xSql & "WHERE 企業CD = ? "
	xSql = xSql & "  AND 配送部門CD = ? "
	xSql = xSql & "  AND 配送ﾊﾟﾀｰﾝCD = ? "
	xSql = xSql & "  AND 発注日 = '9999/99/99' "
	xSql = xSql & "  AND 発注曜日 = ? "
	xSql = xSql & "  AND 当日納品区分 = 0 "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		                    '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_HAISO_BUMON_CD), 4, 0)	'配送部門CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_HAISO_PT_CD), 4, 0)	    '配送ﾊﾟﾀｰﾝCD:Numeric(8, 0)
    Call xParameterList.AddNumeric(Weekday(xHacchubi), 1, 0)                        '発注曜日
	
	If xArrSearchTaisho(P_CON_CHIKU_TENPO_KBN) = 0 Then
	    xSql = xSql & "  AND 地区CD = 0 "
	    xSql = xSql & "  AND 店舗CD = 0 "
	ElseIf xArrSearchTaisho(P_CON_CHIKU_TENPO_KBN) = 1 Then
	    xSql = xSql & "  AND 地区CD = ? "
	    xSql = xSql & "  AND 店舗CD = 0 "
        Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_CHIKU_CD), 4, 0)	    '地区CD:Numeric(8, 0)
	Else
	    xSql = xSql & "  AND 地区CD = 0 "
	    xSql = xSql & "  AND 店舗CD = ? "
        Call xParameterList.AddNumeric(xArrSearchTaisho(P_CON_TENPO_CD), 4, 0)	    '店舗CD:Numeric(8, 0)
	End If

    xSql = xSql & ") TOP_締時間 "
    
    xSql = xSql & "ORDER BY "
    xSql = xSql & "TOP_締時間.表示用フラグ"

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xShimejikanCnt, xShimejikanList, "asGet_Shimejikan(meisaiInsert_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
        xRetShimejikan = "99:99"
        
	Case SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NO_DATA
        xRetShimejikan = "99:99"

	Case Else
		'SQL_SUCCESS
        xRetShimejikan = Cstr(xShimejikanList(1, 0))
    End Select
    
	Set xParameterList = Nothing

End Sub
	
Sub asMain_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiUpdate()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'*  更新履歴    : Rev 23.5.11  V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
'************************************************************************

	Dim xSql
	Dim xParameterList
	Dim xWM_TblCnt
	Dim xWM_TblList()
	Dim xWM_DelTblCnt
	Dim xWM_DelTblList()
	Dim xDelInsCnt
	Dim xIdx
	Dim xIdxKikan
	Dim xstrShiteibi_Wk     '休日期間ループ用指定日WK

	Set xParameterList = New ParameterList
	
	'--------------------------------------------------------
	' データ削除用ワークテーブル取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & " SELECT "	
	xSql = xSql & "      0 AS 地区CD "	
	xSql = xSql & "     ,0 AS 店舗CD "	
	xSql = xSql & "     ,全地区_休日区分 AS 休日区分 "	
	xSql = xSql & "     ,全地区_発注日 AS 発注日 "	
	xSql = xSql & "     ,全地区_締時間 AS 締時間 "	
	xSql = xSql & "     ,全地区_休日期間 AS 休日期間 "	
	xSql = xSql & " FROM WM_配送ｶﾚﾝﾀﾞ "	
	xSql = xSql & " WHERE SESSIONID = ? "	
	xSql = xSql & "   AND 作成日時 = ? "	
	xSql = xSql & "   AND 企業CD = ? "	
	xSql = xSql & "   AND 地区CD = 0 "	
	xSql = xSql & "   AND 店舗CD = 0 "	
	xSql = xSql & "   AND 全地区_更新ﾌﾗｸﾞ = 1 "	
	Call xParameterList.AddVarchar(xstrSessionID, 20)           'SessionID
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     'ワーク作成日時
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)

	xSql = xSql & " UNION "	
	xSql = xSql & " SELECT "	
	xSql = xSql & "      地区CD "	
	xSql = xSql & "     ,0 AS 店舗CD "	
	xSql = xSql & "     ,地区_休日区分 AS 休日区分 "	
	xSql = xSql & "     ,地区_発注日 AS 発注日 "	
	xSql = xSql & "     ,地区_締時間 AS 締時間 "	
	xSql = xSql & "     ,地区_休日期間 AS 休日期間 "	
	xSql = xSql & " FROM WM_配送ｶﾚﾝﾀﾞ "	
	xSql = xSql & " WHERE SESSIONID = ? "	
	xSql = xSql & "   AND 作成日時 = ? "	
	xSql = xSql & "   AND 企業CD = ? "	
	xSql = xSql & "   AND 地区CD <> 0 "	
	xSql = xSql & "   AND 店舗CD <> 0 "	
	xSql = xSql & "   AND 地区_更新ﾌﾗｸﾞ = 1 "	
	Call xParameterList.AddVarchar(xstrSessionID, 20)           'SessionID
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     'ワーク作成日時
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
	xSql = xSql & " GROUP BY 地区CD, 地区_休日区分, 地区_発注日, 地区_休日期間, 地区_締時間 "	

    If xintUpdHyojKbn = P_CON_HYOJI_ALL Then
        '表示区分が全ての場合のみ追加
	    xSql = xSql & " UNION "	
	    xSql = xSql & " SELECT "	
	    xSql = xSql & "      0 AS 地区CD "	
	    xSql = xSql & "     ,店舗CD "	
	    xSql = xSql & "     ,店舗_休日区分 AS 休日区分 "	
	    xSql = xSql & "     ,店舗_発注日 AS 発注日 "	
	    xSql = xSql & "     ,店舗_締時間 AS 締時間 "	
	    xSql = xSql & "     ,店舗_休日期間 AS 休日期間 "
	    xSql = xSql & " FROM WM_配送ｶﾚﾝﾀﾞ "	
	    xSql = xSql & " WHERE SESSIONID = ? "	
	    xSql = xSql & "   AND 作成日時 = ? "	
	    xSql = xSql & "   AND 企業CD = ? "	
	    xSql = xSql & "   AND 地区CD <> 0 "	
	    xSql = xSql & "   AND 店舗CD <> 0 "	
    	xSql = xSql & "   AND 店舗_更新ﾌﾗｸﾞ = 1 "	
	    Call xParameterList.AddVarchar(xstrSessionID, 20)           'SessionID
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     'ワーク作成日時
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
	    xSql = xSql & " GROUP BY 店舗CD, 店舗_休日区分, 店舗_発注日, 店舗_休日期間, 店舗_締時間 "	
    End If
    
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xWM_DelTblCnt, xWM_DelTblList, "asMain_MeisaiUpdate(meisaiInsert_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG
    	Set xParameterList = Nothing
    	Exit Sub

	Case Else
		'SQL_SUCCESS
        xParameterList.Clear()
	End Select

	objConn.BeginTrans
	
	'データ削除
	If xWM_DelTblCnt > 0 Then
	    For xIdx = 0 To UBound(xWM_DelTblList, 2)
            If xintSetteiKbn = P_CON_SETTEI_HAISO Then
                '配送設定
                '配送設定削除
        	        
    	        If ISNULL(xWM_DelTblList(P_CON_COL_UPD_KYUJITU_KBN, xIdx)) = false Then
	                xstrShiteibi_Wk = xstrShiteibi
	                '休日期間分ループ(追加配送は常に1度のみ)
	                For xIdxKikan = 0 To CInt(xWM_DelTblList(P_CON_COL_UPD_KYUJITU_KIKAN, xIdx))
                        xSql = ""	
                        xSql = xSql & " DELETE FROM M_配送ｶﾚﾝﾀﾞ "	
                        xSql = xSql & " WHERE 企業CD = ? "	
                        xSql = xSql & "   AND 配送部門CD = ? "	
                        xSql = xSql & "   AND 配送ﾊﾟﾀｰﾝCD = ? "	
                        xSql = xSql & "   AND 納品日 = ? "	
                        xSql = xSql & "   AND 地区CD = ? "	
                        xSql = xSql & "   AND 店舗CD = ? "	
                        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
                        Call xParameterList.AddNumeric(xintHaisoBumonCD, 8, 0)	    '配送部門CD:Numeric(8, 0)
                        Call xParameterList.AddNumeric(xintHaisoPatternCD, 8, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(8, 0)
    	                Call xParameterList.AddVarchar(xstrShiteibi_Wk, 10)         '指定日
                        Call xParameterList.AddNumeric(xWM_DelTblList(P_CON_COL_UPD_CHIKU_CD, xIdx), 4, 0)	'地区CD:Numeric(4, 0)
                        Call xParameterList.AddNumeric(xWM_DelTblList(P_CON_COL_UPD_TENPO_CD, xIdx), 4, 0)	'店舗CD:Numeric(4, 0)

                        'DELETE実行
                        If Not cfExecSql_Param(xSql, xParameterList, xDelInsCnt, "asMain_MeisaiUpdate(meisaiInsert_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
	                        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        	                objConn.RollbackTrans
                            Set xParameterList = Nothing
                            Exit Sub
                        Else
        	                call csInsLog_Param(1, xSql, xParameterList, xDelInsCnt)
                            xParameterList.Clear()
                        End If

                        '指定日を+1日
                        xstrShiteibi_Wk = DateAdd("d", 1, xstrShiteibi_Wk)
                        
                    Next

                        
	                '締時間設定削除
	                If CInt(xWM_DelTblList(P_CON_COL_UPD_KYUJITU_KBN, xIdx)) = 1 and IsNull(xWM_DelTblList(P_CON_COL_UPD_SHIMEJIKAN, xIdx)) = False Then
	                    '追加配送設定時のみ削除を行う
                        xSql = ""	
                        xSql = xSql & " DELETE FROM M_発注締時間配送 "	
                        xSql = xSql & " WHERE 企業CD = ? "	
                        xSql = xSql & "   AND 配送部門CD = ? "	
                        xSql = xSql & "   AND 配送ﾊﾟﾀｰﾝCD = ? "	
                        xSql = xSql & "   AND 発注日 = ? "	
                        xSql = xSql & "   AND 地区CD = ? "	
                        xSql = xSql & "   AND 店舗CD = ? "	
                        xSql = xSql & "   AND 発注曜日 = 0 "	
                        xSql = xSql & "   AND 当日納品区分 = 0 "	
                        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
                        Call xParameterList.AddNumeric(xintHaisoBumonCD, 4, 0)	    '配送部門CD:Numeric(4, 0)
                        Call xParameterList.AddNumeric(xintHaisoPatternCD, 5, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(5, 0)
        	            Call xParameterList.AddVarchar(xWM_DelTblList(P_CON_COL_UPD_HACCHUBI, xIdx), 10)            '指定日
                        Call xParameterList.AddNumeric(xWM_DelTblList(P_CON_COL_UPD_CHIKU_CD, xIdx), 4, 0)	'地区CD:Numeric(4, 0)
                        Call xParameterList.AddNumeric(xWM_DelTblList(P_CON_COL_UPD_TENPO_CD, xIdx), 4, 0)	'店舗CD:Numeric(4, 0)

                        'DELETE実行
                        If Not cfExecSql_Param(xSql, xParameterList, xDelInsCnt, "asMain_MeisaiUpdate(meisaiInsert_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		                    apintDefault_ErrCd = G_CON_RESULT_CODE_NG
            	            objConn.RollbackTrans
	                        Set xParameterList = Nothing
                            Exit Sub
                        Else
            	            call csInsLog_Param(1, xSql, xParameterList, xDelInsCnt)
                            xParameterList.Clear()
                        End If
                    End If
	            End If
            Else
                '締時間設定
                xSql = ""	
                xSql = xSql & " DELETE FROM M_発注締時間配送 "	
                xSql = xSql & " WHERE 企業CD = ? "	
                xSql = xSql & "   AND 配送部門CD = ? "	
                xSql = xSql & "   AND 配送ﾊﾟﾀｰﾝCD = ? "	
                xSql = xSql & "   AND 発注日 = ? "	
                xSql = xSql & "   AND 地区CD = ? "	
                xSql = xSql & "   AND 店舗CD = ? "	
                xSql = xSql & "   AND 発注曜日 = 0 "	
                xSql = xSql & "   AND 当日納品区分 = 0 "	
                Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
                Call xParameterList.AddNumeric(xintHaisoBumonCD, 4, 0)	    '配送部門CD:Numeric(4, 0)
                Call xParameterList.AddNumeric(xintHaisoPatternCD, 5, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(5, 0)
    	        Call xParameterList.AddVarchar(xstrShiteibi, 10)            '指定日
                Call xParameterList.AddNumeric(xWM_DelTblList(P_CON_COL_UPD_CHIKU_CD, xIdx), 4, 0)	'地区CD:Numeric(4, 0)
                Call xParameterList.AddNumeric(xWM_DelTblList(P_CON_COL_UPD_TENPO_CD, xIdx), 4, 0)	'店舗CD:Numeric(4, 0)

                'DELETE実行
                If Not cfExecSql_Param(xSql, xParameterList, xDelInsCnt, "asMain_MeisaiUpdate(meisaiInsert_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
	                apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        	        objConn.RollbackTrans
                    Set xParameterList = Nothing
                    Exit Sub
                Else
                    xParameterList.Clear()
                End If
            End If
	    Next
    End If
    	
	'--------------------------------------------------------
	' データ更新用ワークテーブル取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & " SELECT "	
	xSql = xSql & "      0 AS 地区CD "	
	xSql = xSql & "     ,0 AS 店舗CD "	
	xSql = xSql & "     ,全地区_休日区分 AS 休日区分 "	
	xSql = xSql & "     ,全地区_発注日 AS 発注日 "	
	xSql = xSql & "     ,全地区_締時間 AS 締時間 "	
	xSql = xSql & "     ,全地区_休日期間 AS 休日期間 "	
	xSql = xSql & "     ,明細ﾌﾗｸﾞ "	
	xSql = xSql & " FROM WM_配送ｶﾚﾝﾀﾞ "	
	xSql = xSql & " WHERE SESSIONID = ? "	
	xSql = xSql & "   AND 作成日時 = ? "	
	xSql = xSql & "   AND 企業CD = ? "	
	xSql = xSql & "   AND 地区CD = 0 "	
	xSql = xSql & "   AND 店舗CD = 0 "	
	xSql = xSql & "   AND 明細ﾌﾗｸﾞ = 0 "
	xSql = xSql & "   AND 全地区_更新ﾌﾗｸﾞ = 1 "	
	Call xParameterList.AddVarchar(xstrSessionID, 20)           'SessionID
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     'ワーク作成日時
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
	xSql = xSql & " GROUP BY 全地区_休日区分, 全地区_発注日, 全地区_休日期間, 全地区_締時間, 明細ﾌﾗｸﾞ "	

	xSql = xSql & " UNION "	
	xSql = xSql & " SELECT "	
	xSql = xSql & "      地区CD "	
	xSql = xSql & "     ,0 AS 店舗CD "	
	xSql = xSql & "     ,地区_休日区分 AS 休日区分 "	
	xSql = xSql & "     ,地区_発注日 AS 発注日 "	
	xSql = xSql & "     ,地区_締時間 AS 締時間 "	
	xSql = xSql & "     ,地区_休日期間 AS 休日期間 "	
	xSql = xSql & "     ,明細ﾌﾗｸﾞ "	
	xSql = xSql & " FROM WM_配送ｶﾚﾝﾀﾞ "	
	xSql = xSql & " WHERE SESSIONID = ? "	
	xSql = xSql & "   AND 作成日時 = ? "	
	xSql = xSql & "   AND 企業CD = ? "	
	xSql = xSql & "   AND 地区CD <> 0 "	
	xSql = xSql & "   AND 店舗CD <> 0 "	
	xSql = xSql & "   AND 明細ﾌﾗｸﾞ = 1 "	
	xSql = xSql & "   AND 地区_更新ﾌﾗｸﾞ = 1 "	
	Call xParameterList.AddVarchar(xstrSessionID, 20)           'SessionID
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     'ワーク作成日時
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
	xSql = xSql & " GROUP BY 地区CD, 地区_休日区分, 地区_発注日, 地区_休日期間, 地区_締時間, 明細ﾌﾗｸﾞ "	

    If xintUpdHyojKbn = P_CON_HYOJI_ALL Then
        '表示区分が全ての場合のみ追加
	    xSql = xSql & " UNION "	
	    xSql = xSql & " SELECT "	
	    xSql = xSql & "      0 AS 地区CD "	
	    xSql = xSql & "     ,店舗CD "	
	    xSql = xSql & "     ,店舗_休日区分 AS 休日区分 "	
	    xSql = xSql & "     ,店舗_発注日 AS 発注日 "	
	    xSql = xSql & "     ,店舗_締時間 AS 締時間 "	
	    xSql = xSql & "     ,店舗_休日期間 AS 休日期間 "	
	    xSql = xSql & "     ,明細ﾌﾗｸﾞ "	
	    xSql = xSql & " FROM WM_配送ｶﾚﾝﾀﾞ "	
	    xSql = xSql & " WHERE SESSIONID = ? "	
	    xSql = xSql & "   AND 作成日時 = ? "	
	    xSql = xSql & "   AND 企業CD = ? "
	    xSql = xSql & "   AND 地区CD <> 0 "	
	    xSql = xSql & "   AND 店舗CD <> 0 "	
	    xSql = xSql & "   AND 明細ﾌﾗｸﾞ = 2 "	
    	xSql = xSql & "   AND 店舗_更新ﾌﾗｸﾞ = 1 "	
	    Call xParameterList.AddVarchar(xstrSessionID, 20)           'SessionID
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     'ワーク作成日時
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
	    xSql = xSql & " GROUP BY 店舗CD, 店舗_休日区分, 店舗_発注日, 店舗_休日期間, 店舗_締時間, 明細ﾌﾗｸﾞ "	
    End If

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xWM_TblCnt, xWM_TblList, "asMain_MeisaiUpdate(meisaiInsert_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG
	    objConn.RollbackTrans
    	Set xParameterList = Nothing
    	Exit Sub

	Case SQL_DATA_NONE
	    '登録対象なしの場合は処理終了
	    Set xParameterList = Nothing
	    objConn.CommitTrans
    	Exit Sub

	Case Else
		'SQL_SUCCESS
        xParameterList.Clear()
	End Select

	'データ登録
	If xWM_TblCnt > 0 Then
	    For xIdx = 0 To UBound(xWM_TblList, 2)
            If xintSetteiKbn = P_CON_SETTEI_HAISO Then
                '配送設定
                If ISNULL(xWM_TblList(P_CON_COL_UPD_KYUJITU_KBN, xIdx)) = False Then
                    If CInt(xWM_TblList(P_CON_COL_UPD_KYUJITU_KBN, xIdx)) <> 9 Then
    	                xstrShiteibi_Wk = xstrShiteibi

                        For  xIdxKikan = 0 To CInt(xWM_TblList(P_CON_COL_UPD_KYUJITU_KIKAN, xIdx))
                            xSql = ""	
                            xSql = xSql & " INSERT INTO M_配送ｶﾚﾝﾀﾞ ("	
                            xSql = xSql & "      企業CD "	
                            xSql = xSql & "     ,配送部門CD "	
                            xSql = xSql & "     ,配送ﾊﾟﾀｰﾝCD "	
                            xSql = xSql & "     ,納品日 "	
                            xSql = xSql & "     ,地区CD "	
                            xSql = xSql & "     ,店舗CD "	
                            xSql = xSql & "     ,発注日 "	
                            xSql = xSql & "     ,ﾕｰｻﾞID "	
                            xSql = xSql & "     ,更新日付 "	
                            xSql = xSql & " ) VALUES ( "
                            xSql = xSql & "      ? "	
                            xSql = xSql & "     ,? "
                            xSql = xSql & "     ,? "
                            xSql = xSql & "     ,? "
                            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
                            Call xParameterList.AddNumeric(xintHaisoBumonCD, 8, 0)	    '配送部門CD:Numeric(8, 0)
                            Call xParameterList.AddNumeric(xintHaisoPatternCD, 8, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(8, 0)
        	                Call xParameterList.AddVarchar(xstrShiteibi_Wk, 10)         '納品日
	                        Select Case CInt(xWM_TblList(P_CON_COL_UPD_MEISAI_FLG, xIdx))
	                        Case 0  '全地区
                                xSql = xSql & "     ,0 "	
                                xSql = xSql & "     ,0 "	
	                        Case 1  '地区
                                xSql = xSql & "     ,? "	
                                xSql = xSql & "     ,0 "	
                                Call xParameterList.AddNumeric(xWM_TblList(P_CON_COL_UPD_CHIKU_CD, xIdx), 4, 0)	'地区CD:Numeric(4, 0)
	                        Case 2  '店舗
                                xSql = xSql & "     ,0 "	
                                xSql = xSql & "     ,? "	
                                Call xParameterList.AddNumeric(xWM_TblList(P_CON_COL_UPD_TENPO_CD, xIdx), 4, 0)	'店舗CD:Numeric(4, 0)
	                        End Select
                            xSql = xSql & "     ,? "
                            xSql = xSql & "     ,? "
                            xSql = xSql & "     ,? "
                            xSql = xSql & " ) "
        	                Call xParameterList.AddVarchar(xWM_TblList(P_CON_COL_UPD_HACCHUBI, xIdx), 10)       '発注日
        	                Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ユーザID
        	                Call xParameterList.AddVarchar(apstrInsertDate, 19)         'システム日付
                            
                            'INSERT実行
                            If Not cfExecSql_Param(xSql, xParameterList, xDelInsCnt, "asMain_MeisaiUpdate(meisaiInsert_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		                        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
            	                objConn.RollbackTrans
	                            Set xParameterList = Nothing
                                Exit Sub
                            Else
                	            call csInsLog_Param(1, xSql, xParameterList, xDelInsCnt)
                                xParameterList.Clear()
                            End If
                            
                            '指定日を+1日
                            xstrShiteibi_Wk = DateAdd("d", 1, xstrShiteibi_Wk)
        	            Next

                        '締時間設定
                        If ISNULL(xWM_TblList(P_CON_COL_UPD_SHIMEJIKAN, xIdx)) = False Then
                            xSql = ""	
                            xSql = xSql & " INSERT INTO M_発注締時間配送 ("	
                            xSql = xSql & "      企業CD "	
                            xSql = xSql & "     ,配送部門CD "	
                            xSql = xSql & "     ,地区CD "	
                            xSql = xSql & "     ,店舗CD "	
                            xSql = xSql & "     ,発注曜日 "	
                            xSql = xSql & "     ,発注日 "	
                            xSql = xSql & "     ,当日納品区分 "	
                            xSql = xSql & "     ,配送ﾊﾟﾀｰﾝCD "	
                            xSql = xSql & "     ,発注締時間 "	
                            xSql = xSql & "     ,ﾕｰｻﾞID "	
                            xSql = xSql & "     ,更新日付 "	
                            xSql = xSql & " ) VALUES ( "	
                            xSql = xSql & "      ? "	
                            xSql = xSql & "     ,? "
                            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
                            Call xParameterList.AddNumeric(xintHaisoBumonCD, 4, 0)	    '配送部門CD:Numeric(4, 0)
	                        Select Case CInt(xWM_TblList(P_CON_COL_UPD_MEISAI_FLG, xIdx))
	                        Case 0  '全地区
                                xSql = xSql & "     ,0 "	
                                xSql = xSql & "     ,0 "	
	                        Case 1  '地区
                                xSql = xSql & "     ,? "	
                                xSql = xSql & "     ,0 "	
                                Call xParameterList.AddNumeric(xWM_TblList(P_CON_COL_UPD_CHIKU_CD, xIdx), 4, 0)	'地区CD:Numeric(4, 0)
	                        Case 2  '店舗
                                xSql = xSql & "     ,0 "	
                                xSql = xSql & "     ,? "	
                                Call xParameterList.AddNumeric(xWM_TblList(P_CON_COL_UPD_TENPO_CD, xIdx), 4, 0)	'店舗CD:Numeric(4, 0)
	                        End Select
                            xSql = xSql & "     ,0 "    '発注曜日：0固定	
                            xSql = xSql & "     ,? "	
        	                Call xParameterList.AddVarchar(xWM_TblList(P_CON_COL_UPD_HACCHUBI, xIdx), 10)            '指定日
                            xSql = xSql & "     ,0 "	'当日納品区分：0固定
                            xSql = xSql & "     ,? "	
                            xSql = xSql & "     ,? "	
                            xSql = xSql & "     ,? "	
                            xSql = xSql & "     ,? "
                            xSql = xSql & " ) "
                            Call xParameterList.AddNumeric(xintHaisoPatternCD, 5, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(5, 0)
        	                Call xParameterList.AddVarchar(xWM_TblList(P_CON_COL_UPD_SHIMEJIKAN, xIdx), 5)      '締時間
        	                Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ユーザID
        	                Call xParameterList.AddVarchar(apstrInsertDate, 19)         'システム日付
                            
                            'INSERT実行
                            If Not cfExecSql_Param(xSql, xParameterList, xDelInsCnt, "asMain_MeisaiUpdate(meisaiInsert_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		                        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
            	                objConn.RollbackTrans
	                            Set xParameterList = Nothing
                                Exit Sub
                            Else
                	            call csInsLog_Param(1, xSql, xParameterList, xDelInsCnt)
                                xParameterList.Clear()
                            End If
    	                End If
	                End If
                End If
            Else
                '締時間設定
                If ISNULL(xWM_TblList(P_CON_COL_UPD_SHIMEJIKAN, xIdx)) = False Then
                    xSql = ""	
                    xSql = xSql & " INSERT INTO M_発注締時間配送 ("	
                    xSql = xSql & "      企業CD "	
                    xSql = xSql & "     ,配送部門CD "	
                    xSql = xSql & "     ,地区CD "	
                    xSql = xSql & "     ,店舗CD "	
                    xSql = xSql & "     ,発注曜日 "	
                    xSql = xSql & "     ,発注日 "	
                    xSql = xSql & "     ,当日納品区分 "	
                    xSql = xSql & "     ,配送ﾊﾟﾀｰﾝCD "	
                    xSql = xSql & "     ,発注締時間 "	
                    xSql = xSql & "     ,ﾕｰｻﾞID "	
                    xSql = xSql & "     ,更新日付 "	
                    xSql = xSql & " ) VALUES ( "	
                    xSql = xSql & "      ? "	
                    xSql = xSql & "     ,? "
                    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
                    Call xParameterList.AddNumeric(xintHaisoBumonCD, 4, 0)	    '配送部門CD:Numeric(4, 0)
                    Select Case CInt(xWM_TblList(P_CON_COL_UPD_MEISAI_FLG, xIdx))
                    Case 0  '全地区
                        xSql = xSql & "     ,0 "	
                        xSql = xSql & "     ,0 "	
                    Case 1  '地区
                        xSql = xSql & "     ,? "	
                        xSql = xSql & "     ,0 "	
                        Call xParameterList.AddNumeric(xWM_TblList(P_CON_COL_UPD_CHIKU_CD, xIdx), 4, 0)	'地区CD:Numeric(4, 0)
                    Case 2  '店舗
                        xSql = xSql & "     ,0 "	
                        xSql = xSql & "     ,? "	
                        Call xParameterList.AddNumeric(xWM_TblList(P_CON_COL_UPD_TENPO_CD, xIdx), 4, 0)	'店舗CD:Numeric(4, 0)
                    End Select
                    xSql = xSql & "     ,0 "    '発注曜日：0固定	
                    xSql = xSql & "     ,? "	
    	            Call xParameterList.AddVarchar(xstrShiteibi, 10)        '発注日
                    xSql = xSql & "     ,0 "	'当日納品区分：0固定
                    xSql = xSql & "     ,? "	
                    xSql = xSql & "     ,? "	
                    xSql = xSql & "     ,? "	
                    xSql = xSql & "     ,? "
                    xSql = xSql & " ) "
                    Call xParameterList.AddNumeric(xintHaisoPatternCD, 5, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(5, 0)
    	            Call xParameterList.AddVarchar(xWM_TblList(P_CON_COL_UPD_SHIMEJIKAN, xIdx), 5)      '締時間
    	            Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ユーザID
    	            Call xParameterList.AddVarchar(apstrInsertDate, 19)         'システム日付
                    
                    'INSERT実行
                    If Not cfExecSql_Param(xSql, xParameterList, xDelInsCnt, "asMain_MeisaiUpdate(meisaiInsert_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
	                    apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        	            objConn.RollbackTrans
                        Set xParameterList = Nothing
                        Exit Sub
                    Else
        	            call csInsLog_Param(1, xSql, xParameterList, xDelInsCnt)
                        xParameterList.Clear()
                    End If
                End If
            End If
        Next
    End If
    
	Set xParameterList = Nothing

	'ストアドプロシージャ[PM_WM_配送締時間設定_配送部門作成]の実行
    If Not afExecuteProcedure_ShimeTime_Setting(xWM_TblCnt - 1, xWM_TblList) Then
        xIsExecuteRollBack = True
    End If

    If Not xIsExecuteRollBack Then
        'ﾘｰﾄﾞﾀｲﾑと発注締時間の組み合わせを取得
        If Not afCheckHaisoShimejikanSQL() Then
            xIsExecuteRollBack = True
        End If
    End If

    If xIsExecuteRollBack Then
        objConn.RollbackTrans           'ロールバック
        apintDefault_ErrCd = P_CON_ERROR_DATA_ROLLBACK
    Else
        objConn.CommitTrans             'コミット
    End If

    'ワークデータの削除
    If Not afDeleteWorkDataSQL() Then
        Exit Sub
    End If
	
End Sub

Function afExecuteProcedure_ShimeTime_Setting(vCnt, vList)
'************************************************************************
'*  関数名      : Function afExecuteProcedure_ShimeTime_Setting
'*  機能概要    : ストアドプロシージャ「PM_WM_配送締時間設定_配送部門作成」の実行
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 23.5.11 新規作成 V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
'************************************************************************
    Dim xCommand
    Dim xIdx
    Dim xIsReset
    Dim xstrChikuCDList
    Dim xstrTenpoCDList

    xstrChikuCDList = ""
    xstrTenpoCDList = ""
    xIsReset = False
	
	afExecuteProcedure_ShimeTime_Setting = False

    '地区CDをカンマ区切りの文字列に
    For xIdx = 0 to vCnt
        If xstrChikuCDList <> "" Then
            xstrChikuCDList = xstrChikuCDList & ","
        End If
        xstrChikuCDList = xstrChikuCDList & vList(P_CON_COL_UPD_CHIKU_CD, xIdx)
        If vList(P_CON_COL_UPD_CHIKU_CD, xIdx) = "0" Then
            xIsReset = True
        End If
    Next
    '1つでも0を含む場合はパラメータ省略のため空文字に
    If xIsReset Then
        xstrChikuCDList = ""
    End If

    xIsReset = False

    '店舗CDをカンマ区切りの文字列に
    For xIdx = 0 to vCnt
        If xstrTenpoCDList <> "" Then
            xstrTenpoCDList = xstrTenpoCDList & ","
        End If
        xstrTenpoCDList = xstrTenpoCDList & vList(P_CON_COL_UPD_TENPO_CD, xIdx)
        If vList(P_CON_COL_UPD_TENPO_CD, xIdx) = "0" Then
            xIsReset = True
        End If
    Next
    '1つでも0を含む場合はパラメータ省略のため空文字に
    If xIsReset Then
        xstrTenpoCDList = ""
    End If
	
	Set xCommand = Server.CreateObject ("ADODB.Command")
	
	With xCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定
		.CommandText = "PM_WM_配送締時間設定_配送部門作成"
		
		'ﾊﾟﾗﾒｰﾀ設定
        .Parameters.Append .CreateParameter("varCreateDateTime", 200, 1, 26, apstrWorkCreateDate)	            '作成日時
        .Parameters.Append .CreateParameter("varAspitID", 200, 1, 60, SESSION("AspitID"))	                    'AspitID
    	.Parameters.Append .CreateParameter("numKigyoCode",3,1,,aplngLogonKigyoCd)                              '企業CD
        .Parameters.Append .CreateParameter("varHaisouBumonCodes",200,1,Len(xintHaisoBumonCD),xintHaisoBumonCD) '配送部門CD
        '地区CD
        If xstrChikuCDList <> "" Then
            .Parameters.Append .CreateParameter("varChikuCodes",200,1,Len(xstrChikuCDList),xstrChikuCDList)
        Else
            .Parameters.Append .CreateParameter("varChikuCodes",200,1,1,"")
        End If
        '店舗CD
        If xstrTenpoCDList <> "" Then
            .Parameters.Append .CreateParameter("varTenpoCodes",200,1,Len(xstrTenpoCDList),xstrTenpoCDList)
        Else 
            .Parameters.Append .CreateParameter("varTenpoCodes",200,1,1,"")
        End If
        .Parameters.Append .CreateParameter("numHaisouPatternCode",3,1,,xintHaisoPatternCD) '配送パターンCD
		'実行
		.Execute
		
	End With
	
	Set xCommand = Nothing
	
	afExecuteProcedure_ShimeTime_Setting = True
	
End Function

Function afCheckHaisoShimejikanSQL()
'************************************************************************
'*	関数名		: Function afCheckHaisoShimejikanSQL()
'*	機能概要	: ﾘｰﾄﾞﾀｲﾑ = 0 かつ 発注締時間が24:00～28:00のデータをチェックする
'*  引数        : 無し
'*  戻り値      : True:不正データ存在無し、False:異常時または不正データ存在有り
'*  備考        : 無し
'*  更新履歴    : Rev 23.5.11 新規作成 V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
'************************************************************************
	Dim xSql
    Dim xIdx
	Dim xParameterList

	afCheckHaisoShimejikanSQL = False

	Set xParameterList = New ParameterList
	
	xSql = xSql & " SELECT "
    xSql = xSql & " [M_店舗].[店舗名称] "
    xSql = xSql & " , MAX( "
    xSql = xSql & "     FORMAT( "
    xSql = xSql & "         DATEADD(DAY, 1 "
    xSql = xSql & "             , ( "
    xSql = xSql & "                 CASE "
    xSql = xSql & "                     WHEN [WM_配送締時間設定_配送部門].[納品日] = '9999/99/99' "
    xSql = xSql & "                         THEN '2000/1/1' "
    xSql = xSql & "                     ELSE [WM_配送締時間設定_配送部門].[納品日] "
    xSql = xSql & "                     END "
    xSql = xSql & "             ) "
    xSql = xSql & "         ) "
    xSql = xSql & "         , 'yyyy年M月d日' "
    xSql = xSql & "     ) "
    xSql = xSql & " ) AS [納品日の翌日] "

    xSql = xSql & " FROM "
    xSql = xSql & "     [WM_配送締時間設定_配送部門] WITH (NOLOCK) "
    xSql = xSql & "     LEFT JOIN [M_店舗] WITH (NOLOCK) "
    xSql = xSql & "         ON [WM_配送締時間設定_配送部門].[企業CD] = [M_店舗].[企業CD] "
    xSql = xSql & "         AND [WM_配送締時間設定_配送部門].[店舗CD] = [M_店舗].[店舗CD] "
	xSql = xSql & " WHERE "
	xSql = xSql & "     [AspitID] = ? "
	xSql = xSql & "     AND [作成日時] = ? "
    xSql = xSql & "     AND [リードタイム] = 0 "
    xSql = xSql & "     AND [発注締時間] BETWEEN '00:00' AND '04:00' "
    xSql = xSql & " GROUP BY "
    xSql = xSql & "     [M_店舗].[企業CD] "
    xSql = xSql & "     , [M_店舗].[店舗CD] "
    xSql = xSql & "     , [M_店舗].[店舗名称] "

    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)	        'AspitID …Varchar(60)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 26)	        '作成日時…Varchar(26)

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apListTblCnt, apListTblHaisoShimejikan, "afCheckHaisoShimejikanSQL(meisaiInsert_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
    	apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        Exit Function
    Case SQL_DATA_NONE
    Case Else
	    'SQL_SUCCESS
        '不正なデータが存在する場合ロールバック処理へ
        asCreateAlertData()
        Exit Function
    End Select
        
	Set xParameterList = Nothing

    afCheckHaisoShimejikanSQL	= True

End Function

Sub asCreateAlertData()
'************************************************************************
'*	関数名		: Function asCreateAlertData()
'*	機能概要	: アラート文言用の店舗名称と日付を作成する
'*  引数        : 無し
'*  備考        : ﾘｰﾄﾞﾀｲﾑと締時間の不正な組み合わせがある場合のみ使用する
'*  更新履歴    : Rev 23.5.11 新規作成 V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
'************************************************************************
    Dim xIdx

    For xIdx = 0 to apListTblCnt - 1
        If xstrErrorTenpoName <> "" Then
            xstrErrorTenpoName = xstrErrorTenpoName & ","
        End If
        xstrErrorTenpoName = xstrErrorTenpoName & apListTblHaisoShimejikan(0, xIdx)
    Next

    '該当納品日の翌日の日付をセット
    xNohinbiAdd1Day = apListTblHaisoShimejikan(1, 0)

End Sub

Function afDeleteWorkDataSQL()
'************************************************************************
'*	関数名		: Function afDeleteWorkDataSQL()
'*	機能概要	: [WM_配送締時間設定_配送部門]のレコード削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 23.5.11 新規作成 V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
'************************************************************************
    Dim xSql
	Dim xParameterList
    Dim xRecCnt

	afDeleteWorkDataSQL = False

	Set xParameterList = New ParameterList

	xSql = ""	
    xSql = xSql & " DELETE FROM [WM_配送締時間設定_配送部門] "
    xSql = xSql & " WHERE "
	xSql = xSql & "     [AspitID] = ? "
	xSql = xSql & "     AND [作成日時] = ? "

    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)	        'AspitID …Varchar(60)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 26)	        '作成日時…Varchar(26)

    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "afDeleteWorkDataSQL(meisaiInsert_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
    	call csInsLog_Param(1,xSql,xParameterList,0)
        Set xParameterList = Nothing
        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        Exit Function
    Else
        call csInsLog_Param(1,xSql,xParameterList,xRecCnt)
    End If

    afDeleteWorkDataSQL = True

End Function

Sub asCreateHTML_UpdateMessage()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_ErrorLayer()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************

Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
    <div id="idUpdateMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
	    <div class="forMessage" id="spanJyokenMessageUpdate" style="width:900px; text-align:center;"></div>
    </div>

    <input type="hidden" id="hidUpdateSearchResult" value="<% = apintDefault_ErrCd %>" />
<%	
End Sub

Sub asCreateHtml_CreateAlertMessageHtml(ByVal vText, ByVal vDate)
'************************************************************************
'*  関数名      : Sub asCreateHtml_CreateAlertMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vText : 「,」区切りの不正データ該当店舗名称
'*              : ByVal vDate : 不正データの納品日の翌日の日付
'*  備考        : 
'*  更新履歴    : Rev 23.5.11 新規作成 V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
'************************************************************************
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<div>
    <input type="hidden" id="hidAlertTenpoName" value="<%=vText %>">
    <input type="hidden" id="hidAlertNohinbi" value="<%=vDate %>">
</div>
<%
End Sub

%>

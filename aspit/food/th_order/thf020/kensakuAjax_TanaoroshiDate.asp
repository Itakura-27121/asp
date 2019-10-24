<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <%'VBScript標準関数ファイル（HTML用機能）'%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->   <%'マルチデバイス対応'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../thf020/const.asp"-->
<!--#INCLUDE FILE="../thf020/common.asp"-->
<!--#INCLUDE FILE="../thf020/UserActionLog.asp"-->
<!--#INCLUDE FILE="../thf020/function_TuikaHatchu_vbs.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_TanaoroshiDate.asp
'*  機能概要    : 棚卸日取得
'*  備考        : 
'*  更新履歴    : Rev 16.9.9 新規作成 by 力久
'************************************************************************
    Dim aplngTenpoCode
    Dim aplngBumonCode
    Dim apstrHatchuSoteibi
    Dim apRequestDataMap
    Dim aplngResultCode

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName         = apRequestDataMap.GetStr("strLogName")
    aplngTenpoCode         = apRequestDataMap.GetLng("intTenpoCD", 0)
    aplngBumonCode         = apRequestDataMap.GetLng("intBumonCD", 0)
    apstrHatchuSoteibi     = apRequestDataMap.GetStr("strHatchuSoteibi")
    aplngResultCode      = G_CON_RESULT_CODE_NG
    
    Call csCollectOperationLog("明細データ登録")
    
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateJSON_MeisaiUpdate()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.9 新規作成 by 力久
'************************************************************************
    
    If afGetTanaoroshiDate() Then
        Exit Sub
    End If
    
End Sub

Function afGetTanaoroshiDate()
'************************************************************************
'*  関数名      : Function afMainTransLogic()
'*  機能概要    : トランザクション主処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.9.9 新規作成 by 力久
'************************************************************************
    
    afGetTanaoroshiDate = False

    '最終棚卸日と発注棚卸差異日数の取得
	If Not afGetHatchuTanaoroshiDifference(apstrTanaoroshiDate, apintHatchuTanaoroshiDifDayCnt_Master, apintHatchuTanaoroshiDifDayCnt_Fact,aplngTenpoCode ,aplngBumonCode, apstrHatchuSoteibi ) Then
		Exit Function
	End If


    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    afGetTanaoroshiDate = True
    
End Function
    
'************************************************************************
'*  関数名      : afGetHatchuTanaoroshiDifference
'*  機能概要    : 最終棚卸日と[M_発注棚卸差異日数].[差異日数]の取得
'*  引数        : ByRef rstrTanaoroshiDate：最終棚卸日(OUT)
'*              : ByRef rintDayCnt_Master ：マスタ設定値(OUT)
'*              : ByRef rintDayCnt_Fact   ：実際の差異日数(OUT)
'*              : ByRef vTenpoCd          ：店舗CD(IN)
'*              : ByRef vBumonCd          ：部門CD(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 棚卸日と発注日の差異が設定値を超えた場合、検索実行前の入力チェックでアラートを出す
'*  更新履歴    : Rev 14.12.24 新規作成 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.9.9   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'************************************************************************
Function afGetHatchuTanaoroshiDifference(ByRef rstrTanaoroshiDate, ByRef rintDayCnt_Master, ByRef rintDayCnt_Fact, ByVal vTenpoCd, ByVal vBumonCd, ByVal vHatchuSoteibi)
    Dim xSql
	Dim xParameterList
	Dim xstrHatchuDate
	Dim xstrTanaoroshiDate
	Dim xTemp
    Dim xResultCode
	
	afGetHatchuTanaoroshiDifference = False

    Set xParameterList = New ParameterList
	
	'【1.棚卸日を取得】
	xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    MAX([年月日]) AS 最終棚卸日 "
    xSql = xSql & "FROM [G_棚卸F] WITH (NOLOCK) "
    xSql = xSql & "WHERE [企業CD] = ? "
    xSql = xSql & "AND [店舗CD] = ? "
    xSql = xSql & "AND [部門CD] = ? "
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)       '企業CD
	Call xParameterList.AddNumeric(vTenpoCd, 4, 0)	        '店舗CD    
    Call xParameterList.AddNumeric(vBumonCd, 4, 0)	        '部門CD
    
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afGetHatchuTanaoroshiDifference(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        xstrTanaoroshiDate = cfTryCstr(xTemp)  '棚卸日
    Case SQL_DATA_NONE
        xstrTanaoroshiDate = ""
    Case Else
        'SQL_NG
	    Set xParameterList = Nothing
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Function
    End Select

	If xstrTanaoroshiDate = "" Then
	    '棚卸のデータが無い場合はアラートを出さない
	    rstrTanaoroshiDate= ""
	    rintDayCnt_Master = 0
	    rintDayCnt_Fact   = 0
	    Set xParameterList = Nothing
	    afGetHatchuTanaoroshiDifference = True
	    Exit Function
	Else
	    xstrTanaoroshiDate = cfFormatDateYMD(xstrTanaoroshiDate)
	    rstrTanaoroshiDate = xstrTanaoroshiDate
	End If
	
	xParameterList.Clear()
	
	
	'【2.マスタの設定値を取得】
	xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & " [差異日数] "
    xSql = xSql & " FROM [M_発注棚卸差異日数] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_発注棚卸差異日数].[企業CD] = ?"
    xSql = xSql & " AND [M_発注棚卸差異日数].[店舗CD] = ?"
    
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(vTenpoCd, 4, 0)	    '店舗CD
    
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afGetHatchuTanaoroshiDifference(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rintDayCnt_Master = cfTryCLng(xTemp, 0)
    Case SQL_DATA_NONE
        rintDayCnt_Master = 0
    Case Else
        'SQL_NG
	    Set xParameterList = Nothing
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Function
    End Select

	Set xParameterList = Nothing
	
	'【3.実際の差異日数を求める】
	xstrHatchuDate = cfFormatDateYMD(vHatchuSoteibi)
	xTemp = DateDiff("d", xstrTanaoroshiDate, xstrHatchuDate)
	rintDayCnt_Fact = cfTryCLng(xTemp, 0)
	
	afGetHatchuTanaoroshiDifference = True

End Function

Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.9 新規作成 by 力久
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"登録が終了しました。"
        xMessage = MSG_INF001
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"サーバーエラーです。"
        xMessage = MSG_ERR057
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"                        : <% cwStr(aplngResultCode) %>
,"strTanaoroshiDate"                    : "<% Response.Write apstrTanaoroshiDate %>"
,"lngHatchuTanaoroshiDifDayCnt_Fact"    : "<% Response.Write apintHatchuTanaoroshiDifDayCnt_Fact %>"
,"lngtHatchuTanaoroshiDifDayCnt_Master" : "<% Response.Write apintHatchuTanaoroshiDifDayCnt_Master %>"
,"strResultMessage"                     : "<% Response.Write xMessage %>"
}
<%
End Sub
%>

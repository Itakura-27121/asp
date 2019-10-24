<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tafa60/default_Common.asp"-->
<!--#INCLUDE FILE="../tafa60/default_Control.asp"-->

<%
'************************************************************************
'*  ファイル名  : download_ChkTenpoDateCnt_Ajax
'*  機能概要    : 店舗日付件数制御の相関チェック
'*  備考        : 
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'*  　　　　    : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'************************************************************************
Dim aplngResultCode             '結果コード
Dim apintPatternCd              'ﾊﾟﾀｰﾝCD
Dim apRequestDataMap
Dim aplngKigyoCode           '選択企業CD
Dim apstrTenpoCodeCsv           '選択店舗CD
Dim apstrGyotaiCodeCsv          '選択業態CD
Dim apstrChikuCodeCsv           '選択地区CD
Dim apstrBunsekiGroupCodeCsv    '選択分析ｸﾞﾙｰﾌﾟCD
Dim aplngChkOKFlg               'チェックOKかどうか( 0:チェック失敗  ,  1:チェックOK)
Dim aplngTenpoDateCntControl     '店舗日付件数制御
Dim aplngTaishoTenpoCnt         '対象店舗件数
Dim aplngTaishoKikanShiteiMethod
Dim aplngTaishoKikanShiteiRange
Dim apstrTaishoKikanFrom
Dim apstrTaishoKikanTo

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.Status = "error"
   		Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName             = apRequestDataMap.GetStr("strLogName")
    apintFcMode              = apRequestDataMap.GetLng("idSelect_Common_Mode", 0)
    apintPatternCd           = apRequestDataMap.GetLng("selDLPattern", 0)
    Select Case apintFcMode
    Case G_CON_FC_MODE_NORMAL
        aplngKigyoCode        = apstrLogonKigyoCd
    Case G_CON_FC_MODE_SEE
        aplngKigyoCode        = apRequestDataMap.GetLng("idKigyoSelector",0)
    Case G_CON_FC_MODE_SER
        aplngKigyoCode        = apRequestDataMap.GetLng("idKigyoSelector",0)
    Case G_CON_FC_MODE_SVR
        aplngKigyoCode        = 0
    End Select
    apstrTenpoCodeCsv        = apRequestDataMap.GetStr("idTenpoSelector")
    apstrGyotaiCodeCsv       = apRequestDataMap.GetStr("idGyotaiSelector")
    apstrChikuCodeCsv        = apRequestDataMap.GetStr("idChikuSelector")
    apstrBunsekiGroupCodeCsv = apRequestDataMap.GetStr("idBunsekiSelector")
    aplngTaishoKikanShiteiMethod = apRequestDataMap.GetLng("rdoDateJyoken", P_CON_DATEKIKAN_DATEKUBUN_DATE)
    aplngTaishoKikanShiteiRange  = apRequestDataMap.GetLng("rdoDateKikan", P_CON_DATEKIKAN_TANJITSU)
    aplngTenpoDateCntControl = apRequestDataMap.GetLng("hidSelected_TenpoDateCntControl", 0)
    aplngChkOKFlg            = 0

    apstrMessage = ""
    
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
        apstrMessage = MSG_ERR001
    End If
    
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        apstrMessage = MSG_ERR001
    Case Else
        '"サーバーエラーです。"
        apstrMessage = MSG_ERR057
    End Select

    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Response.Write "{""strMessage"" : """ & apstrMessage & """"
    Response.Write ",""lngChkOKFlg"" : """ & aplngChkOKFlg & """"
    Response.Write "}"
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'************************************************************************

    '--------------------------------------------------
    ' 該当ﾊﾟﾀｰﾝCDの
    '--------------------------------------------------
    If Not afChkTenpoDateCntControl() Then
        Exit Sub
    End If
    
End Sub

Function afChkTenpoDateCntControl()
'************************************************************************
'*  関数名      : Function afChkTenpoDateCntControl
'*  機能概要    : 店舗日付件数制御値より対象店舗数が多いかどうかをチェックする
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
Dim xDateDiff
    afChkTenpoDateCntControl = False

    '店舗日付件数制御が0であった場合、件数未制限の意でチェック正常とする
    If aplngTenpoDateCntControl = 0 Then
        aplngChkOKFlg = 1
        afChkTenpoDateCntControl = True
        Exit Function
    End If

    '--------------------------------------------------
    ' 対象店舗件数取得
    '--------------------------------------------------
    If Not afGetTaishoTenpoCnt() Then
        Exit Function
    End If

    '--------------------------------------------------
    ' 対象期間From / to (対象日数)の取得
    '--------------------------------------------------
    If Not afGetTaishoKikanFromAndTo(aplngTaishoKikanShiteiMethod,aplngTaishoKikanShiteiRange,apstrTaishoKikanFrom,apstrTaishoKikanTo) Then
        apstrMessage = MSG_ERR001
        Exit Function
    End If
    xDateDiff = DateDiff("d",apstrTaishoKikanFrom,apstrTaishoKikanTo) + 1

    '対象店舗数×日数＞[店舗日付件数制御]の場合NG
    If aplngTaishoTenpoCnt * xDateDiff > aplngTenpoDateCntControl Then
        aplngChkOKFlg = 0
    Else
        aplngChkOKFlg = 1
    End If

    afChkTenpoDateCntControl = True
End Function

Function afGetTaishoTenpoCnt()
'************************************************************************
'*	関数名			: Function afGetTaishoTenpoCnt
'*	機能概要		: 対象店舗件数取得
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴	    : Rev 16.8.18  新規作成 by 藤本
'*                  : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'************************************************************************
Dim xParameterList
Dim xResultCode
Dim xSql
Dim xDBResult
Dim xValues
Dim xIdx
	
	afGetTaishoTenpoCnt = False


	If Not apblnIsTenpo Then

        Set xParameterList = New ParameterList
        'SQL文(件数取得)
        xSql = ""
	    xSql = xSql & " SELECT COUNT(*) "
	    xSql = xSql & "   FROM ( "
        xSql = xSql & afGetTaishoTenpoSubQuery(apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,aplngKigyoCode _
                                                ,apstrTenpoCodeCsv,apstrGyotaiCodeCsv,apstrChikuCodeCsv,apstrBunsekiGroupCodeCsv,False,xParameterList)
	    xSql = xSql & "   ) WK_対象店舗 "
    
        Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetTaishoTenpoCnt(download_ChkTenpoDateCnt_Ajax.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            aplngTaishoTenpoCnt = CLng(xDBResult.FirstData)
        Case Else
            'SQL_NG & SQL_DATA_NONE
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select

        Set xParameterList = Nothing

    Else
        '店舗ログインであれば固定で1店舗なので1をセット
        aplngTaishoTenpoCnt = 1
    End If

	afGetTaishoTenpoCnt = True
	
End Function
%>

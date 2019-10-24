<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tzf900/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_registLayer.asp
'*  機能概要    : 案件管理レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    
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
    aplngRegistMode            = apRequestDataMap.GetStr("lngRegistMode")
    apstrSaisyuAnkenNum_Layer  = apRequestDataMap.GetStr("strSaisyuAnkenNum_Layer")
    aplngResultCode            = G_CON_RESULT_CODE_SUCCESSFUL
    aplngDisplayCount          = apRequestDataMap.GetLng("lngDisplayCount", -1)
    aplngCurrentPage           = apRequestDataMap.GetLng("lngCurrentPage", 1)
    aplngPageHoukou            = apRequestDataMap.GetLng("lngPageHoukou", 0) 
    apstrAnkenNum_Layer        = apRequestDataMap.GetStr("strAnkenNumText_Layer")
    aplngReleasePhase_Layer    = apRequestDataMap.GetLng("lngReleasePhase_Layer",1)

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
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_KensakuRegistLayer_Error()
    End If
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"

    If (Cint(aplngRegistMode) = P_CON_SHORI_MODE_INSERT ) or (Cint(aplngRegistMode) = P_CON_REGIST_MODE_RESETINSERT)Then
        Call asCreateJSON_InsertLayer()
    Else
        Call asCreateJSON_UpdataLayer()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    
    '--------------------------------------------------------
    ' データ取得処理が何かあれば
    '--------------------------------------------------------
    'とりあえずエラー判定入れておく
    If apRequestDataMap.GetBool("blnIsError") Then
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If

    If Cint(aplngRegistMode) = P_CON_SHORI_MODE_INSERT Then
        '◆新規登録モード
        P_CON_MAX_ANKEN_NUM = 0
        P_CON_MAX_ANKEN_NUM = right(Year(Now),2)
        apstrSaisyuAnkenNum  = P_CON_MAX_ANKEN_NUM
        '最終案件用処理       
        If Not afMaxAnkenNum() Then
           Exit Sub
        End If
        If apstrSaisyuAnkentuban = "" Then
           apstrSaisyuAnkentuban = "　"
        End If
    End If  

    If Cint(aplngRegistMode) = P_CON_REGIST_MODE_RESETINSERT Then
        '◆再表示モード
    If Len(apstrSaisyuAnkenNum_Layer) = 2 Then
        P_CON_MAX_ANKEN_NUM = apstrSaisyuAnkenNum_Layer
        apstrSaisyuAnkenNum  = P_CON_MAX_ANKEN_NUM
    Else
        apstrSaisyuAnkentuban = "***"
        Exit sub
    End If   
        '最終案件用処理
        If Not afMaxAnkenNum() Then
           Exit Sub
        End If
        If apstrSaisyuAnkentuban = "" Then
           apstrSaisyuAnkentuban = "***"
        End If
    End If   

    If Cint(aplngRegistMode) = P_CON_SHORI_MODE_UPDATE Then
        '◆リンクからの登録モード
        Call afGetKanriAnkenMaster_ForLayer()
    End If

End Sub

Function afGetKanriAnkenMaster_ForLayer()
'************************************************************************
'*  関数名      : Function afGetKanriAnkenMaster_ForLayer
'*  機能概要    : 管理_案件マスタからレイヤに必要な項目情報を取ってくる
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afGetKanriAnkenMaster_ForLayer = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & " ISNULL([管理_案件マスタ].[KintoneID],'') "
    xSql = xSql & ",ISNULL([管理_案件マスタ].[案件名],'') "
    xSql = xSql & ",ISNULL([管理_案件マスタ].[主担当者名],'') "
    xSql = xSql & ",[管理_案件マスタ].[案件保守区分] "
    xSql = xSql & ",ISNULL(REPLACE([管理_案件マスタ].[案件内容説明], CHAR(10), '\n'),'') "
    xSql = xSql & ",[管理_案件マスタ].[標準個別区分] "
    xSql = xSql & ",ISNULL([管理_案件マスタ].[結合リリース日],'') "
    xSql = xSql & ",ISNULL([管理_案件マスタ].[テストリリース日],'') "
    xSql = xSql & ",ISNULL([管理_案件マスタ].[デモリリース日],'') "
    xSql = xSql & ",ISNULL([管理_案件マスタ].[本番リリース日],'') "
    xSql = xSql & " FROM [管理_案件マスタ] WITH(NOLOCK) "
    xSql = xSql & " WHERE [管理_案件マスタ].[案件NO]  = ? "
    Call xParameterList.AddVarchar(apstrAnkenNum_Layer, 6) 
    xSql = xSql & "   AND [管理_案件マスタ].[リリースフェーズ]   = ? "        
    Call xParameterList.AddVarchar(aplngReleasePhase_Layer, 1)

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetKanriAnkenMaster_ForLayer(kensakuLoad_registLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS

        apstrKintoneID_Layer            = xDBResult.RecordTbl(0,0)
        apstrAnkenName_Layer            = xDBResult.RecordTbl(1,0)
        apstrTantoName_Layer            = xDBResult.RecordTbl(2,0)
        aplngAnkenHoshuKubun_Layer      = xDBResult.RecordTbl(3,0)
        apstrAnkenNaiyou_Layer          = xDBResult.RecordTbl(4,0)
        aplngHyoujyunKobetsuKubun_Layer = xDBResult.RecordTbl(5,0)
        apKetugouDate                   = xDBResult.RecordTbl(6,0)
        apTestDate                      = xDBResult.RecordTbl(7,0)
        apDemoDate                      = xDBResult.RecordTbl(8,0)
        apHonbanDate                    = xDBResult.RecordTbl(9,0)

    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    afGetKanriAnkenMaster_ForLayer = true
    
End Function

Sub asCreateJSON_InsertLayer()
'************************************************************************
'*  関数名      : Sub asCreateJSON_InsertLayer()
'*  機能概要    : 結果JSON返却処理(新規登録用)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
%>       
{     
"lngResultCode"                :<% cwStr(aplngResultCode) %> 
,"strSaisyuAnkentuban"         :"<% cwStr(apstrSaisyuAnkentuban) %> "
,"strResultMessage"         :"<% cwStr(aplngResultMessage) %> "
}
<%
End Sub

Sub asCreateJSON_UpdataLayer()
'************************************************************************
'*  関数名      : Sub asCreateJSON_UpdataLayer()
'*  機能概要    : 結果JSON返却処理(リンク用)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_UPDATED_OTHER
        '"データが削除されています"
        xMessage = "他ユーザーにより既に削除されています。"
    Case G_CON_RESULT_CODE_NG
        '"データが...."
        xMessage = MSG_ERR057
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"アクセスが集中...."
        xMessage = MSG_ERR001
    End Select
%>       
{     
"lngResultCode"                        :<% cwStr(aplngResultCode) %> 
,"strAnkenNumText_Layer"               :"<% cwStr(apstrAnkenNum_Layer) %>"
,"lngReleasePhase_Layer"               :"<% cwStr(aplngReleasePhase_Layer) %>"
,"strKintoneID_Layer"                  :"<% cwStr(apstrKintoneID_Layer) %>"
,"strAnkenName_Layer"                  :"<% cwStr(apstrAnkenName_Layer) %>"
,"strTantoName_Layer"                  :"<% cwStr(apstrTantoName_Layer) %>"
,"lngAnkenHoshuKubun_Layer"            :<% cwStr(aplngAnkenHoshuKubun_Layer) %> 
,"strAnkenNaiyou_Layer"                :"<% cwStr(apstrAnkenNaiyou_Layer) %>" 
,"lngHyoujyunKobetsuKubun_Layer"       :<% cwStr(aplngHyoujyunKobetsuKubun_Layer) %> 
,"strKetugouDay_Layer"                 :"<% cwStr(apKetugouDate) %>"
,"strTestDay_Layer"                    :"<% cwStr(apTestDate) %>"
,"strDemoDay_Layer"                    :"<% cwStr(apDemoDate) %>"
,"strHonbanDay_Layer"                  :"<% cwStr(apHonbanDate) %>"
,"strKetugouDate"                    : "<% cwStr(apKetugouDate) %>"
,"strTestDate"                       : "<% cwStr(apTestDate) %>"
,"strDemoDate"                       : "<% cwStr(apDemoDate) %>"
,"strHonbanDate"                     : "<% cwStr(apHonbanDate) %>"
,"strResultMessage"                  : "<% Response.Write xMessage %>"
}
<%
End Sub
%>
<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
'************************************************************************
    
    Call csCollectOperationLog("初期表示")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "検索画面")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    aplngHaikiKubun              = P_CON_HAIKIKUBUN_ALL
    apstrHaikiRiyuuCodeFrom      = ""
    apstrHaikiRiyuuCodeTo        = ""
    aplngHaikiRiyuuCodeMethod    = G_CON_SHITEI_METHOD_VALUE
    apstrHaikiRiyuuName          = ""
    aplngDisplayCount            = csLoadCookieInt("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    aplngCurrentPage             = 1
    aplngRcdNumber               = 0
    aplngPageHoukou              = 0
    aplngRegistMode              = P_CON_REGIST_MODE_INIT
    aplngHaikiKubun_Regist       = P_CON_HAIKIKUBUN_MENU
    apstrHaikiRiyuuCode_Regist   = ""
    apstrHaikiRiyuuName_Regist   = ""
    aplngSyokiHyojiFlag_Regist   = 0
    
    '--------------------------------------------------
    'M_廃棄理由を取得
    '--------------------------------------------------
    If Not afGetHaikiRiyuuMaster() Then
        aplngErrorCode = aplngResultCode
        Exit Sub
    End If
    
    If apblnMasterExistFlag = False Then
        '--------------------------------------------------
        '廃棄理由区分ごとの初期表示データを取得（廃棄理由設定画面用）
        '--------------------------------------------------
        If Not afGetSyokiHyojiHaikiRiyuuMaster() Then
            aplngErrorCode = aplngResultCode
            Exit Sub
        End If
    End If

End Sub
%>

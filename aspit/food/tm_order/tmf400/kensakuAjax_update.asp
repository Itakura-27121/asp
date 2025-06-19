<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmf400/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_update.asp
'*  機能概要    : 明細更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.7.13  引き継ぎ製造 by 藤本
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev 16.5.9   センターフィー設定の項目追加と全企業オープン（No.15_086 仕入データアップロード） by 高木
'*              : Rev 16.9.16  [残高管理][科目違い伝票登録否認区分]項目追加（No.16_043 科目チェック機能強化(#623)） by 酒匂
'*              : Rev 17.3.23  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*        　　　: Rev 17.9.5   No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'*        　　　: Rev 18.11.21 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'*        　　　: Rev 19.3.27 No.18_015 軽減税率対応(s-57) by 藤本
'*              : Rev 22.5.26 V2A9-300 ファームバンキング対応（s-1133） by 川上
'*              : Rev 23.2.7　V2A9-458 請求システムID発行・紐付け機能（s-1203）by メーダーヴィ
'*              : Rev 23.4.16　V2A9-488トーホー様買掛システム（1次フェーズ）by 徳永
'*              : Rev 23.6.12 V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'*              : Rev 23.12.18 V2A9-847 請求書システムへのマスタ連携仕様変更対応（s-1258）by メーダーヴィ
'*              : Rev 24.2.26 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'*              : Rev 24.3.15 V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285） by 伊藤
'*              : Rev 24.6.13 V2A9-1000 調整伝票における科目CD、部門CD指定の件（s-1308） by 山下
'*              : Rev 24.12.13 V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by メーダーヴィ
'*              : Rev 25.2.19 V2A9-1126 請求書システムのFC対応(営業所出力パターン追加)（s-1376） by 戸田
'*              : Rev 25.4.9 V2A9-937 事業者登録番号出力先 設定仕様の変更（s-1281） by 伊藤
'*              : Rev 25.6.18 V2A9-1118 請求書システムへのマスタ同期対応(支払情報)（s-1368） by 伊藤
'************************************************************************
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfValidateSessionConnection) Then
        Response.End
    End If
    
    Call csCollectOperationLog("更新")

    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate         = cfSetDatetime()

    apstrSourceId                           = apRequestDataMap.GetStr("strSourceId")
    aplngShiiresakiCode                     = apRequestDataMap.GetLng("lngShiiresakiCode",0)
    apstrShiiresakiRyakuName                = apRequestDataMap.GetStr("strShiiresakiRyakuName")
    apstrJishaShiiresakCode                 = apRequestDataMap.GetStr("strJishaShiiresakCode")
    apintShimebi                            = apRequestDataMap.GetInt("selShimebiList",99)
    apintShiharaiSite                       = apRequestDataMap.GetInt("selShiharaiSite",0)
    apintShiharaibi                         = apRequestDataMap.GetInt("selShiharaibiList",0)
    apintShiharaiKubun                      = apRequestDataMap.GetInt("intShiharaiKubun",P_CON_SHIHARAI_KUBUN_UNRELATED)
    apintShiharaiHouhou                     = apRequestDataMap.GetInt("selShiharaiHouhou",P_CON_SHIHARAI_HOUHOU_FURIKOMI)
    apintGokeiHasuKetasu                    = apRequestDataMap.GetInt("selGokeiHasuKetasu",P_CON_HASU_KETA_1)
    apintGokeiHasuShoriKubun                = apRequestDataMap.GetInt("selGokeiHasuShoriKubun",P_CON_HASU_SHORIKUBUN_KIRISUTE)
    apintShohizeiKubun                      = apRequestDataMap.GetInt("selShohizeiKubun",P_CON_SHOHIZEI_KUBUN_SOTOZEI)
    aplngDaihyoTaxKubun                     = apRequestDataMap.GetLng("lngDaihyoTaxrateKubun",G_CON_TAXRATE_KUBUN_REDUCED)
    apintSetteiKengenKubun                  = apRequestDataMap.GetInt("intSetteiKengenKubun",P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO)
    apblnDaihyoTaxKubunUpdateFlg            = (apRequestDataMap.GetLng("hidRadioExistsFlg_DaihyoTaxrateKubun", 0) = 1)
    apintShohizeiKeisanKubun                = apRequestDataMap.GetInt("selShohizeiKeisanKubun",P_CON_SHOHIZEI_KEISAN_KUBUN_KIGYO)
    apstrSeikyuSystemSyutsuryokuKubun       = apRequestDataMap.GetStr("strSeikyuSystemSyutsuryokuKubun")
    apintShohizeiHasuKetasu                 = apRequestDataMap.GetInt("selShohizeiHasuKetasu",P_CON_HASU_KETA_1)
    apintShohizeiHasuShoriKubun             = apRequestDataMap.GetInt("selShohizeiHasuShoriKubun",P_CON_HASU_SHORIKUBUN_KIRISUTE)
    apstrTaxKeisanHouhouKirikaeGatsudo      = apRequestDataMap.GetStrNullToDefault("selTaxKeisanHouhouKirikaeGatsudo","")
    aplngTaxKeisanHouhouKubun               = apRequestDataMap.GetLng("lngTaxKeisanHouhouKubun",G_CON_TAX_CALC_METHOD_KUBUN_EXCLUDE_TAX)
    apintHacchuKubun                        = apRequestDataMap.GetInt("intHacchuKubun",P_CON_HACCHU_KUBUN_EOS)
    apintShiharaiTuuchishoMeisaiKubun       = apRequestDataMap.GetInt("selShiharaiTuuchishoMeisaiKubun",P_CON_SHIHARAI_TUUCHISHO_KUBUN_NASHI)
    apintDenpyoControlKubun                 = apRequestDataMap.GetInt("selDenpyoControlKubun",P_CON_DENPYO_CONTROL_KUBUN_NASHI)
    apintSoubahinUseKubun                   = apRequestDataMap.GetInt("selSoubahinUseKubun",P_CON_SOUBAHIN_USE_KUBUN_OFF)
    apintGyoshaInin                         = apRequestDataMap.GetInt("selGyoshaInin",P_CON_GYOSHA_ININ_OFF)
    apintKaikakeshimeShoninKubun            = apRequestDataMap.GetInt("selKaikakeshimeShoninKubun",P_CON_KAIKAKESHIME_SHONIN_KUBUN_NASHI)
    apintShokuzaiJidoShoninKubun            = apRequestDataMap.GetInt("selShokuzaiJidoShoninKubun",P_CON_SHOKUZAI_JIDO_KUBUN_NASHI)
    apintMasterTankaJidoHaneiKubun          = apRequestDataMap.GetInt("selMasterTankaJidoHaneiKubun",P_CON_MASTER_TANKA_JIDO_HANEI_KUBUN_MIKENPIN)
    apintMasterTenpoShiireTankaSetteiKubun  = apRequestDataMap.GetInt("selTenpoShiireTankaSetteiKubun",P_CON_TENPOSHIIRE_TANKA_KUBUN_NASHI)
    apintOBmaintKubun                       = apRequestDataMap.GetInt("selOBmaintKubun",P_CON_OB_MAINT_KUBUN_OK)
    apintChoseiDenpyoOutputTenpo            = apRequestDataMap.GetInt("selChoseiDenpyoOutputTenpo",0)
    apintChoseiDenpyoOutputBumon            = apRequestDataMap.GetInt("selChoseiDenpyoOutputBumon",0)
    apintChoseiDenpyoOutputKamoku           = apRequestDataMap.GetInt("selChoseiDenpyoOutputKamoku",0)
    apintHacchuMishiyoKubun                 = apRequestDataMap.GetInt("selHacchuMishiyoKubun",P_CON_HACCHU_MISHIYO_KUBUN_SHIYO)
    apintTenpoTankaKyoseiKubun              = apRequestDataMap.GetInt("rdoTenpoTankaKyoseiKubun",P_CON_TENPOTANKA_KYOSEI_KUBUN_OFF)
    apintDenpyoTankaControlKubun            = apRequestDataMap.GetInt("selDenpyoTankaControlKubun",P_CON_DENPYO_TANKA_CONTROL_KUBUN_MISHONIN_TANKA_OK)
    apintShokuzaiJidoKirikaeKubun           = cfIIf( apintShokuzaiJidoShoninKubun = P_CON_SHOKUZAI_JIDO_KUBUN_ARI_ALL , _
                                                     apRequestDataMap.GetInt("selShokuzaiJidoKirikaeKubun",P_CON_SHOKUZAI_JIDO_KIRIKAE_OFF) , P_CON_SHOKUZAI_JIDO_KIRIKAE_OFF )
    apintShokuchiToriatukaiKubun            = apRequestDataMap.GetInt("selShokuchiToriatukaiKubun",P_CON_SHOKUCHI_TORIATUKAI_KUBUN_OFF)
    apstrShokuzaiCode_Shokuchi              = cfIIf( apintShokuchiToriatukaiKubun =P_CON_SHOKUCHI_TORIATUKAI_KUBUN_ON , apRequestDataMap.GetStr("strShokuzaiCode_Shokuchi") , "")
    aplngShiiresakiUseShokuzaiSettingKubun  = apRequestDataMap.GetLng("rdoShiiresakiUseShokuzaiSettingKubun",P_CON_SHIIRESAKI_USE_SHOKUZAI_SETTING_KUBUN_NG)
    aplngShokuzaiShoninRouteUseKubun        = apRequestDataMap.GetLng("rdoShokuzaiShoninRouteUseKubun",P_CON_SHOKUZAI_SHONIN_ROUTE_SETTING_KUBUN_OFF)
    aplngInvoiceRegistrationNumberOutputKubun = apRequestDataMap.GetLng("lngTekikakuSeikyushoJigyoshaNumberOutputKubun",G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOTHING)
    apblnDisplay_Invoice_ShiiresakiRegistrationNumber = (apRequestDataMap.GetLng("hidTextBoxExistsFlg_KigyoTekikakuSeikyusho_ShiiresakiTourokuNumber", 0) = 1)
    apstrInvoice_ShiiresakiRegistrationNumber  = apRequestDataMap.GetStrNullToDefault("strKigyoTekikakuSeikyusho_ShiiresakiTourokuNumber","")
    apstrInvoice_ShiiresakiRegistrationNumber  = cfIIf(apstrInvoice_ShiiresakiRegistrationNumber > "" , G_CON_CHAR_REGISTRATION_NUMBER_INITIAL & apstrInvoice_ShiiresakiRegistrationNumber, "")
    apblnDisplay_Invoice_DateShinZigyosyaKubun = (apRequestDataMap.GetLng("hidSelectBoxExistsFlg_KigyoTekikakuSeikyusho_DateShinZigyosyaKubun", 0) = 1)
    apstrInvoice_DateShinZigyosyaKubun         = apRequestDataMap.GetStr("lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun")
    apblnDisplay_Invoice_ZigyosyaKubun      = (apRequestDataMap.GetLng("hidSelecttBoxExistsFlg_KigyoTekikakuSeikyusho_ZigyosyaKubun", 0) = 1)
    aplngInvoice_ZigyosyaKubun              = apRequestDataMap.GetLng("selKigyoTekikakuSeikyusho_ZigyosyaKubun", P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_NON)
    apblnDisplay_Invoice_ShinZigyosyaKubun      = (apRequestDataMap.GetLng("hidSelecttBoxExistsFlg_KigyoTekikakuSeikyusho_ShinZigyosyaKubun", 0) = 1)
    aplngInvoice_ShinZigyosyaKubun              = apRequestDataMap.GetLng("selKigyoTekikakuSeikyusho_ShinZigyosyaKubun", P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_NON)
    apblnDisplay_Invoice_TaxSanteiKubun     = (apRequestDataMap.GetLng("hidRadioBottunExistsFlg_KigyoTekikakuSeikyusho_TaxSanteiKubun", 0) = 1)
    aplngInvoice_TaxSanteiKubun             = apRequestDataMap.GetLng("intKigyoTekikakuSeikyusho_TaxSanteiKubun", P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_GENERAL)
    apblnDisplay_Invoice_ShinTaxSanteiKubun     = (apRequestDataMap.GetLng("hidRadioBottunExistsFlg_KigyoTekikakuSeikyusho_ShinTaxSanteiKubun", 0) = 1)
    aplngInvoice_ShinTaxSanteiKubun             = apRequestDataMap.GetLng("intKigyoTekikakuSeikyusho_ShinTaxSanteiKubun", P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_GENERAL)
    apblnDisplay_Invoice_DateZigyosyaNo     = (apRequestDataMap.GetLng("hidSelectBoxExistsFlg_KigyoTekikakuSeikyusho_DateZigyosyaNo", 0) = 1)
    apstrInvoice_DateZigyosyaNo             = apRequestDataMap.GetStr("lngKigyoTekikakuSeikyusho_DateZigyosyaNo")
    apstrTekikakuSeikyuStartDate            = apRequestDataMap.GetStr("hidTekikakuSeikyuStartDate")
    apstrInvoice_Message                  = apRequestDataMap.GetStrNullToDefault("strKigyoTekikakuSeikyusho_Message","")
    aplngZenginFormatTesuryoKubun         = apRequestDataMap.GetLng("rdoZenginFormatTesuryoKubun",P_CON_ZENGIN_FORMAT_TESURYO_KUBUN_TOHO)
    aplngRebateSettingsUseKubun             = apRequestDataMap.GetLng("lngRebateSettingsUseKubun",P_CON_REBATE_SETTINGS_USE_KUBUN_OFF)
    aplngRebateKingakuTaxRateKubun          = apRequestDataMap.GetLng("lngRebateKingakuTaxrateKubun", P_CON_REBATE_KINGAKU_TAXRATE_KUBUN_STANDARD)
    aplngRebateDenpyoCreateKubun            = apRequestDataMap.GetLng("lngRebateDenpyoCreateKubun", P_CON_REBATE_DENPYO_CREATE_KUBUN_OFF)
    aplngRebateDenpyoOutputKubun            = apRequestDataMap.GetLng("lngRebateDenpyoOutputKubun", P_CON_REBATE_DENPYO_OUTPUT_KUBUN_SHITEI_TENPO)
    apstrShokuzaiCode_CenterFee_Normal      = apRequestDataMap.GetStrNullToDefault("strShokuzaiCode_CenterFee_Normal","")
    apstrShokuzaiCode_CenterFee_Keigen      = apRequestDataMap.GetStrNullToDefault("strShokuzaiCode_CenterFee_Keigen","")
    apstrShokuzaiCode_CenterFee_Hikazei     = apRequestDataMap.GetStrNullToDefault("strShokuzaiCode_CenterFee_Hikazei","")
    aplngTenpoIndex_RebateDenpyo            = apRequestDataMap.GetCur("lngTenpo",0)
    aplngBumonCode_RebateDenpyo             = apRequestDataMap.GetCur("lngBumon",0)    
    aplngRebateCalculateTiming              = apRequestDataMap.GetLng("lngRebateCalculateTiming", P_CON_REBATE_CALCULATE_TIMING_SHIME_ONLY) 
    aplngRebateTankaKetaSu                  = apRequestDataMap.GetLng("lngRebateTankaKetaSu",P_CON_REBATE_TANKA_KETA_SHOSU_1)
    aplngRebateTankaHasuShori               = apRequestDataMap.GetLng("lngRebateTankaHasuShori", 0)
    aplngRebateKingakuCalculateTanni        = apRequestDataMap.GetLng("lngRebateKingakuCalculateTanni", 0)
    aplngRebateKingakuHasuShori             = apRequestDataMap.GetLng("lngRebateKingakuHasuShori", 0)
    aplngShiireDataUpLoadAutoSyukkaKubun    = apRequestDataMap.GetCur("intAutoSyukkaKubun",P_CON_SHIIREDATA_UL_AUTO_SYUKKA_SHINAI)
    aplngTenpogotoTankaUseKubun             = apRequestDataMap.GetLng("rdoTenpogotoTankaUseKubun",P_CON_TENPOGOTO_TANKA_USE_KUBUN_NG)
    
    apintNewDenpyoInsertKubun               = apRequestDataMap.GetInt("rdoNewDenpyoInsertControlKubun",0)

    apintZandakaKanri                       = apRequestDataMap.GetInt("intZandakaKanri",P_CON_ZANDAKAKANRI_OFF)
    apintKamokuHininKubun                   = apRequestDataMap.GetInt("intKamokuHininKubun",P_CON_KAMOKU_HININ_KBN_OK)
    aplngKenpinControlKubun                 = apRequestDataMap.GetLng("rdoKenpinControlKubun",P_CON_KENPIN_CONTROL_KBN_NOT_EXIST)
    apintSetteiKengenKubun_BeforeChange     = apRequestDataMap.GetInt("intSetteiKengenKubun_BeforeChange",P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO)

    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL

    '--------------------------------------------------------
    ' メイン処理
    '--------------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        Response.End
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
'*  更新履歴    : Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************
    
    'トランザクション前処理
    If Not afPreTransLogic() Then
        Exit Sub
    End If

    'トランザクション主処理
    objConn.BeginTrans
    If afMain_Update() Then
        objConn.CommitTrans
    Else
        objConn.RollbackTrans
        Exit Sub
    End If

End Sub

Function afPreTransLogic()
'************************************************************************
'*  関数名      : Function afPreTransLogic()
'*  機能概要    : トランザクション前処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************
    
    afPreTransLogic = False

    If apstrSourceId = "imgSetting_Delete" Then
        '未締め発注データチェック
        If Not afCheckMishimeHacchuData() Then
            Exit Function
        End If
    End If
    
    afPreTransLogic = True
    
End Function
    
Function afMain_Update()
'************************************************************************
'*  関数名      : Function afMain_Update()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.7.13  引き継ぎ製造 by 藤本
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev 16.5.9   センターフィー設定の項目追加と全企業オープン（No.15_086 仕入データアップロード） by 高木
'*        　　　: Rev 18.11.21 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'*        　　　: Rev 19.3.27  No.18_015 軽減税率対応(s-57) by 藤本
'*              : Rev 24.2.26 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'*              : Rev 24.6.13 V2A9-1000 調整伝票における科目CD、部門CD指定の件（s-1308） by 山下
'*              : Rev 25.4.9 V2A9-937 事業者登録番号出力先 設定仕様の変更（s-1281） by 伊藤
'************************************************************************
    Dim xResultCode

    afMain_Update = False

    '--------------------------------------------------------
    ' 他ユーザにより更新が行われていないかをチェック
    '--------------------------------------------------------
    xResultCode = afValidate_Exist_UpdateOtherUser() 
    Select Case xResultCode
    Case SQL_SUCCESS
        '他ユーザによる更新あり
        apintResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
        Exit Function
    Case SQL_DATA_NONE
        'OK
    Case Else
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Function
    End Select
    
    If apstrSourceId = "imgSetting_Insert" Then
        '--------------------------------------------------------
        ' 諸口区分をセレクトボックスの値と食材コードより、DB用の値に置き換える
        '--------------------------------------------------------
        If apintShokuchiToriatukaiKubun = P_CON_SHOKUCHI_TORIATUKAI_KUBUN_ON Then
            If apstrShokuzaiCode_Shokuchi <> "" Then
                '食材設定あり
                apintShokuchiToriatukaiKubun = P_CON_DBVAL_SHOKUCHI_TORIATUKAI_KUBUN_ON_SHOKUZAI_ARI
            Else
                apintShokuchiToriatukaiKubun = P_CON_DBVAL_SHOKUCHI_TORIATUKAI_KUBUN_ON_SHOKUZAI_NASHI
            End If
        Else
            apintShokuchiToriatukaiKubun = P_CON_DBVAL_SHOKUCHI_TORIATUKAI_KUBUN_OFF
        End If

        '--------------------------------------------------------
        ' 各マスタの存在フラグ取得
        '--------------------------------------------------------
        If Not afExistTable() Then
            Exit Function
        End If

        '--------------------------------------------------------
        ' M_企業仕入先  登録/更新
        '--------------------------------------------------------
        
        '引継値の店舗Indexから店舗CDを取得する(調整伝票出力店舗)
        aplngTenpoCode_ChoseiDenpyo = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, apintChoseiDenpyoOutputTenpo, apblnConst_DebugMode)

        If apblnExistMaster_KigyoShiiresaki Then
            '更新
            If Not afUpdateTable_KigyoShiiresaki() Then
                Exit Function
            End If
        Else
            '新規登録
            If Not afInsertTable_KigyoShiiresaki() Then
                Exit Function
            End If
        End If

        '--------------------------------------------------------
        ' M_取引設定  登録/更新 (代表消費税区分がラベル表示では無かった場合のみ)
        '--------------------------------------------------------
        If apblnDaihyoTaxKubunUpdateFlg Then
            If Not afMergeTable_TorihikiSettings() Then
                Exit Function
            End If
        End If

        '--------------------------------------------------------
        ' M_ｾﾝﾀｰﾌｨｰ  登録/更新
        '--------------------------------------------------------
        If apblnExistMaster_CenterFee Then
            '更新
            If Not afUpdateTable_CenterFee() Then
                Exit Function
            End If
        Else
            '新規登録
            If Not afInsertTable_CenterFee() Then
                Exit Function
            End If
        End If    

        '--------------------------------------------------------
        ' M_割戻基本設定  登録/更新/削除
        '--------------------------------------------------------
        If aplngRebateSettingsUseKubun = P_CON_REBATE_SETTINGS_USE_KUBUN_ON Then

            '引継値の店舗Indexから店舗CDを取得する(割戻伝票出力店舗)
            aplngTenpoCode_RebateDenpyo = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, aplngTenpoIndex_RebateDenpyo, apblnConst_DebugMode)

            If apblnExistMaster_RebateSettings Then
                '更新
                If Not afUpdateTable_RebateSettings() Then
                    Exit Function
                End If
            Else
                '新規登録
                If Not afInsertTable_RebateSettings() Then
                    Exit Function
                End If
            End If
        Else
            If apblnExistMaster_RebateSettings Then
                '削除
                If Not afDeleteTable_RebateSettings() Then
                    Exit Function
                End If
            End If
        End If

        '-------------------------------------------------------------
        ' L_ﾒｰﾙF 登録 （更新かつ特定項目設定権限区分が変更された場合のみ）
        '-------------------------------------------------------------
        If apblnExistMaster_KigyoShiiresaki AND apintSetteiKengenKubun_BeforeChange <> apintSetteiKengenKubun Then
            If Not afInsertTable_Mail() Then
                Exit Function
            End If
        End If
    Else
        
        apblnExistMaster_KigyoShiiresaki = True

        '--------------------------------------------------------
        ' 実テーブルの削除(M_企業仕入先)
        '--------------------------------------------------------
        If Not afDeleteTable_KigyoShiiresaki() Then
            Exit Function
        End If
        '--------------------------------------------------------
        ' 実テーブルの削除(M_ｾﾝﾀｰﾌｨｰ)
        '--------------------------------------------------------
        If Not afDeleteTable_CenterFee() Then
            Exit Function
        End If
        '--------------------------------------------------------
        ' 実テーブルの削除(M_割戻基本設定)
        '--------------------------------------------------------
        If Not afDeleteTable_RebateSettings() Then
            Exit Function
        End If

    End If

        '--------------------------------------------------------
        ' M_請求書発行個別設定  更新
        '--------------------------------------------------------
        '更新
        If Not afUpdateToSeikyuDB_SeikyuHakkkoKobetsuSettei() Then
            Exit Function
        End If

    afMain_Update = True
         
    
End Function

Function afProcedureSeikyuKeiyaku()
'************************************************************************
'*  関数名      : function afProcedureSeikyuKeiyaku()
'*  機能概要    : プロシージャ実行して(aspitdbext2012.aspit_seikyu.dbo.M_請求書契約)データ登録
'*  引数        : 無し
'*  戻り値      : True : 成功  ,  False : 失敗
'*  備考        :
'*  更新履歴    : Rev 23.2.7　V2A9-458 請求システムID発行・紐付け機能（s-1203）by メーダーヴィ
'************************************************************************
	Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xResultCode

    afProcedureSeikyuKeiyaku = false
    Set xParameterList = New ParameterList
   
    On Error Resume Next

	'プロシージャを実行
	xSql = ""
	xSql = xSql & "EXEC [dbo].[PM_請求システム連携_請求書契約] "
	xSql = xSql & " @numUserKbn=2"
	xSql = xSql & ",@numKaisou1Cd= ?" 
    Call xParameterList.AddNumeric(aplngShiiresakiCode, 8,0) '仕入先CD, numeric(8, 0)
	xSql = xSql & ",@numUketoriUserKbn=3"  
	xSql = xSql & ",@numUketoriKaisou1Cd= ?" 
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0)   '企業CD  , numeric(8, 0)
	xSql = xSql & ",@numInsertFlg=1"

   xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afProcedureSeikyuKeiyaku(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        Call csInsLog_Param(1,xSql,xParameterList,0)
        Call csInsErrLog(2, "請求システムマスタ連携_異常終了。[PM_請求システム連携_請求書契約]の再実行が必要です。【SQL】："& xSql)
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Call csInsLog_Param(1,xSql,xParameterList,xRcdCount)

    Set xParameterList = Nothing


    afProcedureSeikyuKeiyaku = true

End function


Function afValidate_Exist_UpdateOtherUser()
'************************************************************************
'*  関数名      : Function afValidate_Exist_UpdateOtherUser
'*  機能概要    : 他ユーザにより更新が行われていないかをチェック
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.7.13  引き継ぎ製造 by 藤本
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
        
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * FROM [M_企業仕入先]"
    xSql = xSql & " WHERE   [企業CD] = ? "
    xSql = xSql & "   AND [仕入先CD] = ? "
    xSql = xSql & "   AND [更新日付] > ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0)   '企業CD  , numeric(8, 0)
    Call xParameterList.AddNumeric(aplngShiiresakiCode, 8,0) '仕入先CD, numeric(8, 0)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)  '更新日付, varchar(19)
    afValidate_Exist_UpdateOtherUser = cfIsExistData_CPT(xSql, xParameterList, "afValidate_Exist_UpdateOtherUser(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Set xParameterList = Nothing
    
End Function


Function afDeleteTable_KigyoShiiresaki()
'************************************************************************
'*  関数名      : Function afDeleteTable
'*  機能概要    : M_企業仕入先の削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.7.13   新規作成 by 藤本
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xResultCode

    afDeleteTable_KigyoShiiresaki = False

    '--------------------------------------------------------
    ' M_企業仕入先の削除
    '--------------------------------------------------------
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE [M_企業仕入先] "
    xSql = xSql & " WHERE   [企業CD] = ? "
    xSql = xSql & "   AND [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0)   '企業CD  , numeric(8, 0)
    Call xParameterList.AddNumeric(aplngShiiresakiCode, 8,0) '仕入先CD, numeric(8, 0)
    
    'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afDeleteTable(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        Call csInsLog_Param(1,xSql,xParameterList,0)
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

    Call csInsLog_Param(1,xSql,xParameterList,xRcdCount)

    Set xParameterList = Nothing
    afDeleteTable_KigyoShiiresaki = True

End Function


Function afDeleteTable_CenterFee()
'************************************************************************
'*  関数名      : Function afDeleteTable
'*  機能概要    : M_ｾﾝﾀｰﾌｨｰの削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.7.13   新規作成 by 藤本
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xResultCode

    afDeleteTable_CenterFee = False

    '--------------------------------------------------------
    ' M_ｾﾝﾀｰﾌｨｰの削除
    '--------------------------------------------------------
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE [M_ｾﾝﾀｰﾌｨｰ] "
    xSql = xSql & " WHERE   [企業CD] = ? "
    xSql = xSql & "   AND [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0)   '企業CD  , numeric(8, 0)
    Call xParameterList.AddNumeric(aplngShiiresakiCode, 8,0) '仕入先CD, numeric(8, 0)
    
    'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afDeleteTable(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        Call csInsLog_Param(1,xSql,xParameterList,0)
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Call csInsLog_Param(1,xSql,xParameterList,xRcdCount)
    
    Set xParameterList = Nothing

    afDeleteTable_CenterFee = True

End Function


Function afDeleteTable_RebateSettings()
'************************************************************************
'*  関数名      : Function afDeleteTable_RebateSettings
'*  機能概要    : M_割戻基本設定の削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴　　: Rev 18.11.21 新規作成 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afDeleteTable_RebateSettings = False

    '--------------------------------------------------------
    ' M_ｾﾝﾀｰﾌｨｰの削除
    '--------------------------------------------------------
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE [M_割戻基本設定] "
    xSql = xSql & " WHERE   [企業CD] = ? "
    xSql = xSql & "   AND [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0)   '企業CD  , numeric(8, 0)
    Call xParameterList.AddNumeric(aplngShiiresakiCode, 8,0) '仕入先CD, numeric(8, 0)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTable_RebateSettings(kensakuAjax_update.asp)")
    If xDBResult.Code <> SQL_SUCCESS Then
        Call csInsLog_Param(1,xSql,xParameterList,0)
        apintResultCode = cfIIf(xDBResult.IsSystemRetryPossible(), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Call csInsLog_Param(1,xSql,xParameterList,xDBResult.RecordCnt)
    
    Set xParameterList = Nothing

    afDeleteTable_RebateSettings = True

End Function


Function afExistTable()
'************************************************************************
'*  関数名      : Function afExistTable
'*  機能概要    : 実テーブル(M_企業仕入先とM_ｾﾝﾀｰﾌｨｰとM_割戻基本設定)の存在チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.7.13   新規作成 by 藤本
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'*        　　　: Rev 18.11.21 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afExistTable = False
    
    Set xParameterList = New ParameterList

    '--------------------------------------------------------
    ' M_企業仕入先の存在チェック
    '--------------------------------------------------------
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT  "
    xSql = xSql & "    ISNULL((SELECT 1 WHERE EXISTS (SELECT * FROM [M_企業仕入先] WITH(NOLOCK)"
    xSql = xSql & "                                   WHERE 企業CD = パラメータ.企業CD AND 仕入先CD = パラメータ.仕入先CD)),0) "
    xSql = xSql & "  , ISNULL((SELECT 1 WHERE EXISTS (SELECT * FROM [M_ｾﾝﾀｰﾌｨｰ] WITH(NOLOCK)"
    xSql = xSql & "                                   WHERE 企業CD = パラメータ.企業CD AND 仕入先CD = パラメータ.仕入先CD)),0) "
    xSql = xSql & "  , ISNULL((SELECT 1 WHERE EXISTS (SELECT * FROM [M_割戻基本設定] WITH(NOLOCK)"
    xSql = xSql & "                                   WHERE 企業CD = パラメータ.企業CD AND 仕入先CD = パラメータ.仕入先CD)),0) "
    xSql = xSql & " FROM ( SELECT ? AS 企業CD , ? AS 仕入先CD ) パラメータ "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0)   '企業CD  , numeric(8, 0)
    Call xParameterList.AddNumeric(aplngShiiresakiCode, 8,0) '仕入先CD, numeric(8, 0)

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afExistTable(kensakuAjax_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apblnExistMaster_KigyoShiiresaki = (xDBResult.RecordTbl(0, 0) = "1")
        apblnExistMaster_CenterFee       = (xDBResult.RecordTbl(1, 0) = "1")
        apblnExistMaster_RebateSettings  = (xDBResult.RecordTbl(2, 0) = "1")
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select

    Set xParameterList = Nothing

    afExistTable = True
End Function


Function afInsertTable_KigyoShiiresaki()
'************************************************************************
'*  関数名      : Function afInsertTable_KigyoShiiresaki
'*  機能概要    : M_企業仕入先の新規登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.7.13   新規作成 by 藤本
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev 16.9.16  [残高管理][科目違い伝票登録否認区分]項目追加（No.16_043 科目チェック機能強化(#623)） by 酒匂
'*              : Rev 17.3.23  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*        　　　: Rev 18.11.21 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'*        　　　: Rev 19.3.27  No.18_015 軽減税率対応(s-57) by 藤本
'*              : Rev 23.4.16　V2A9-488トーホー様買掛システム（1次フェーズ）by 徳永
'*              : Rev 23.6.12 V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'*              : Rev 24.2.26 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'*              : Rev 24.3.15 V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285） by 伊藤
'*              : Rev 25.4.9 V2A9-937 事業者登録番号出力先 設定仕様の変更（s-1281） by 伊藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xResultCode

    afInsertTable_KigyoShiiresaki = False

    '--------------------------------------------------------
    ' M_企業仕入先のINSERT
    '--------------------------------------------------------
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [M_企業仕入先] ( "
    xSql = xSql & " [企業CD] "
    xSql = xSql & ",[仕入先CD] "
    xSql = xSql & ",[仕入先略称] "
    xSql = xSql & ",[自社仕入先CD] "
    xSql = xSql & ",[締日] "
    xSql = xSql & ",[支払ｻｲﾄ] "
    xSql = xSql & ",[支払日] "
    xSql = xSql & ",[支払区分] "
    xSql = xSql & ",[支払方法] "
    xSql = xSql & ",[合計端数桁数] "
    xSql = xSql & ",[合計端数処理区分] "
    xSql = xSql & ",[消費税区分] "
    xSql = xSql & ",[消費税計算区分] "
    xSql = xSql & ",[消費税端数桁数] "
    xSql = xSql & ",[消費税端数処理区分] "
    xSql = xSql & ",[発注区分] "
    xSql = xSql & ",[支払通知書明細区分] "
    xSql = xSql & ",[伝票制御区分] "
    xSql = xSql & ",[相場品使用区分] "
    xSql = xSql & ",[業者委任ﾌﾗｸﾞ] "
    xSql = xSql & ",[買掛締承認区分] "
    xSql = xSql & ",[食材自動承認区分] "
    xSql = xSql & ",[ﾏｽﾀ単価自動反映区分] "
    xSql = xSql & ",[店舗仕入単価設定区分] "
    xSql = xSql & ",[OBﾒﾝﾃ区分] "
    xSql = xSql & ",[調整伝票出力店舗] "
    xSql = xSql & ",[調整伝票出力部門] "
    xSql = xSql & ",[調整伝票出力科目] "
    xSql = xSql & ",[発注未使用区分] "
    xSql = xSql & ",[店舗単価強制自動反映区分] "
    xSql = xSql & ",[伝票単価制御区分] "
    xSql = xSql & ",[食材自動切換区分] "
    xSql = xSql & ",[諸口企業食材CD取扱区分] "
    xSql = xSql & ",[諸口企業食材CD] "
    xSql = xSql & ",[新規伝票登録制御区分]"
    xSql = xSql & ",[仕入先使用食材設定可否区分]"
    xSql = xSql & ",[残高管理区分]"
    xSql = xSql & ",[科目違い伝票登録否認区分]"
    xSql = xSql & ",[検品制御区分]"
    xSql = xSql & ",[食材承認ルート使用有無区分]"
    xSql = xSql & ",[割戻設定使用区分]"
    xSql = xSql & ",[請求システム出力区分]"
    xSql = xSql & ",[特定項目設定権限区分]"

    '消費税計算方法切替月度がラベル表示だった場合は変数値では登録しない(DB既定値で登録させる)
    If apstrTaxKeisanHouhouKirikaeGatsudo <> "" Then
        xSql = xSql & ",[消費税計算方法切替月度]"
    End If

    xSql = xSql & ",[消費税計算方法区分]"
    xSql = xSql & ",[適格請求書発行事業者登録番号出力区分]"

    '企業発行適格請求書_仕入先登録番号が非表示項目だった場合は変数値では登録しない(DB既定値で登録させる)
    If apblnDisplay_Invoice_ShiiresakiRegistrationNumber Then
        xSql = xSql & ",[企業発行適格請求書_仕入先登録番号]"
    End If
    
    '企業発行適格請求書_事業者区分が非表示項目だった場合は変数値では登録しない(DB既定値で登録させる)
    If apblnDisplay_Invoice_ZigyosyaKubun Then
        xSql = xSql & ",[企業発行適格請求書_事業者区分]"
    End If

    '企業発行適格請求書_税額算定区分が非表示項目だった場合は変数値では登録しない(DB既定値で登録させる)
    If apblnDisplay_Invoice_TaxSanteiKubun Then
        xSql = xSql & ",[企業発行適格請求書_税額算定区分]"
    End If

    '企業発行適格請求書_事業者登録番号出力適用日が非表示項目だった場合は変数値では登録しない(DB既定値で登録させる)
    If apblnDisplay_Invoice_DateZigyosyaNo Then
        xSql = xSql & ",[企業発行適格請求書_事業者登録番号出力適用日]"
    End If

    '企業発行適格請求書_新事業者区分が非表示項目だった場合は変数値では登録しない(DB既定値で登録させる)
    If apblnDisplay_Invoice_ShinZigyosyaKubun Then
        xSql = xSql & ",[企業発行適格請求書_新事業者区分]"
    End If

    '企業発行適格請求書_新税額算定区分が非表示項目だった場合は変数値では登録しない(DB既定値で登録させる)
    If apblnDisplay_Invoice_ShinTaxSanteiKubun Then
        xSql = xSql & ",[企業発行適格請求書_新税額算定区分]"
    End If

    '企業発行適格請求書_新事業者区分が非表示項目だった場合は変数値では登録しない(DB既定値で登録させる)
    If apblnDisplay_Invoice_DateShinZigyosyaKubun Then
        xSql = xSql & ",[企業発行適格請求書_新事業者区分開始日]"
    End If

    xSql = xSql & ",[企業発行適格請求書_確認メッセージ]"
    xSql = xSql & ",[全銀フォーマット手数料区分]"
    xSql = xSql & ",[ﾕｰｻﾞID] "
    xSql = xSql & ",[更新日付] "
    xSql = xSql & ",[店舗毎単価使用区分] "
    xSql = xSql & ") VALUES ( "
    xSql = xSql & "  ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0)                  '企業CD           , numeric(8, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngShiiresakiCode, 8,0)                '仕入先CD         , numeric(8, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(apstrShiiresakiRyakuName,30)             '仕入先略称       , varchar(30)
    xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(apstrJishaShiiresakCode,8)               '自社仕入先コード , varchar(8)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintShimebi, 2, 0)                      '締日             , numeric(2, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintShiharaiSite, 1, 0)                 '支払いｻｲﾄ        , numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintShiharaibi, 2, 0)                   '支払日           , numeric(2, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintShiharaiKubun, 1, 0)                '支払区分         , numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintShiharaiHouhou, 1, 0)               '支払方法         , numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintGokeiHasuKetasu, 1, 0)              '合計端数桁数     , numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintGokeiHasuShoriKubun, 1, 0)          '合計端数処理区分 , numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintShohizeiKubun, 1, 0)                '消費税区分       , numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintShohizeiKeisanKubun, 1, 0)          '消費税計算区分   , numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintShohizeiHasuKetasu, 1, 0)           '消費税端数桁数   , numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintShohizeiHasuShoriKubun, 1, 0)       '消費税端数端数処理区分 , numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintHacchuKubun, 1, 0)                  '発注区分         , numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintShiharaiTuuchishoMeisaiKubun, 1, 0) '支払通知書明細区分 , numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintDenpyoControlKubun, 1, 0)           '伝票制御区分     , numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintSoubahinUseKubun, 1, 0)             '相場品使用区分   , numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintGyoshaInin, 1, 0)                   '業者委任ﾌﾗｸﾞ     , numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintKaikakeshimeShoninKubun, 1, 0)      '買掛締承認区分   , numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintShokuzaiJidoShoninKubun, 1, 0)      '食材自動承認区分 , numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintMasterTankaJidoHaneiKubun, 1, 0)    'マスタ単価自動反映区分   , numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintMasterTenpoShiireTankaSetteiKubun, 1, 0)    'マスタ店舗仕入単価設定区分   , numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintOBmaintKubun, 1, 0)                 'OBﾒﾝﾃ区分        , numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngTenpoCode_ChoseiDenpyo, 4, 0)       '調整伝票出力店舗 , numeric(4, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintChoseiDenpyoOutputBumon, 4, 0)      '調整伝票出力部門 , numeric(4, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintChoseiDenpyoOutputKamoku, 4, 0)     '調整伝票出力科目 , numeric(4, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintHacchuMishiyoKubun, 1, 0)           '発注未使用区分   , numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintTenpoTankaKyoseiKubun, 1, 0)        '店舗単価強制自動反映区分 , numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintDenpyoTankaControlKubun, 1, 0)      '伝票単価制御区分 , numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintShokuzaiJidoKirikaeKubun, 1, 0)     '食材自動切替区分 , numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintShokuchiToriatukaiKubun, 1, 0)      '諸口企業食材CD取扱区分 , numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(apstrShokuzaiCode_Shokuchi,13)           '諸口企業食材CD   , varchar(13)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintNewDenpyoInsertKubun, 1, 0)         '新規伝票登録制御区分 , numeric(1,0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngShiiresakiUseShokuzaiSettingKubun, 1, 0) '仕入先使用食材設定可否区分 , numeric(1,0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintZandakaKanri, 1, 0)                 '残高管理区分 , numeric(1,0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintKamokuHininKubun, 1, 0)             '科目違い伝票登録否認区分 , numeric(1,0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngKenpinControlKubun, 1, 0)           '検品制御区分 , numeric(1,0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngShokuzaiShoninRouteUseKubun, 1, 0)  '食材承認ルート使用有無区分 , numeric(1,0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngRebateSettingsUseKubun, 1, 0)       '割戻設定使用区分 , numeric(1,0)
    xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(apstrSeikyuSystemSyutsuryokuKubun, 1)       '請求システム出力区分 , varchar(1)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(apintSetteiKengenKubun, 1, 0)       '特定項目設定権限区分 , numeric(1,0)

    If apstrTaxKeisanHouhouKirikaeGatsudo <> "" Then
        xSql = xSql & " ,? "
        Call xParameterList.AddVarchar(apstrTaxKeisanHouhouKirikaeGatsudo, 7)   '消費税計算方法切替月度 , varchar(7)
    End If

    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngTaxKeisanHouhouKubun, 1, 0)         '消費税計算方法区分 , numeric(1,0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngInvoiceRegistrationNumberOutputKubun, 1, 0)    '適格請求書発行事業者登録番号出力区分 , numeric(1,0)
    
    If apblnDisplay_Invoice_ShiiresakiRegistrationNumber Then
        xSql = xSql & " ,? "
        Call xParameterList.AddVarchar(apstrInvoice_ShiiresakiRegistrationNumber, 14)       '企業発行適格請求書_仕入先登録番号 , varchar(14)
    End If
    
    If apblnDisplay_Invoice_ZigyosyaKubun And apblnDisplay_Invoice_TaxSanteiKubun And apblnDisplay_Invoice_DateZigyosyaNo _
        AND apblnDisplay_Invoice_ShinZigyosyaKubun AND apblnDisplay_Invoice_ShinTaxSanteiKubun AND apblnDisplay_Invoice_DateShinZigyosyaKubun Then
        xSql = xSql & " ,? "    '企業発行適格請求書_事業者区分
        xSql = xSql & " ,? "    '企業発行適格請求書_税額算定区分
        xSql = xSql & " ,? "    '企業発行適格請求書_事業者登録番号出力適用日
        xSql = xSql & " ,? "    '企業発行適格請求書_新事業者区分
        xSql = xSql & " ,? "    '企業発行適格請求書_新税額算定区分
        xSql = xSql & " ,? "    '企業発行適格請求書_新事業者区分開始日
        Select Case aplngInvoice_ZigyosyaKubun
            Case 0
                '企業発行適格請求書_事業者区分が未設定の場合
                Call xParameterList.AddNumeric(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_NON, 1, 0)             '企業発行適格請求書_事業者区分 , numeric(1,0)
                Call xParameterList.AddNumeric(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_GENERAL, 1, 0)       '企業発行適格請求書_税額算定区分 , numeric(1,0)
            Case 2
                '企業発行適格請求書_事業者区分が免税事業者の場合
                Call xParameterList.AddNumeric(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_MENZEI, 1, 0)          '企業発行適格請求書_事業者区分 , numeric(1,0)
                Call xParameterList.AddNumeric(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_GENERAL, 1, 0)       '企業発行適格請求書_税額算定区分 , numeric(1,0)
            Case Else
                Call xParameterList.AddNumeric(aplngInvoice_ZigyosyaKubun, 1, 0)       '企業発行適格請求書_事業者区分 , numeric(1,0)
                Call xParameterList.AddNumeric(aplngInvoice_TaxSanteiKubun, 1, 0)      '企業発行適格請求書_税額算定区分 , numeric(1,0)
        End Select

        if aplngInvoice_ZigyosyaKubun <> 1 AND aplngInvoice_ShinZigyosyaKubun <> 1 Then
            Call xParameterList.AddVarchar(apstrTekikakuSeikyuStartDate, 10)       '企業発行適格請求書_事業者登録番号出力適用日 , varchar(10)
        Else 
            Call xParameterList.AddVarchar(apstrInvoice_DateZigyosyaNo, 10)        '企業発行適格請求書_事業者登録番号出力適用日 , varchar(10)
        End If
        
        
        Select Case aplngInvoice_ShinZigyosyaKubun
            Case 0
                '企業発行適格請求書_新事業者区分が未設定の場合
                Call xParameterList.AddNumeric(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_NON, 1, 0)             '企業発行適格請求書_新事業者区分 , numeric(1,0)
                Call xParameterList.AddNumeric(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_GENERAL, 1, 0)       '企業発行適格請求書_新税額算定区分 , numeric(1,0)
            Case 2
                '企業発行適格請求書_新事業者区分が免税事業者の場合
                Call xParameterList.AddNumeric(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_MENZEI, 1, 0)          '企業発行適格請求書_新事業者区分 , numeric(1,0)
                Call xParameterList.AddNumeric(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_GENERAL, 1, 0)       '企業発行適格請求書_新税額算定区分 , numeric(1,0)
            Case Else
                Call xParameterList.AddNumeric(aplngInvoice_ShinZigyosyaKubun, 1, 0)   '企業発行適格請求書_新事業者区分 , numeric(1,0)
                Call xParameterList.AddNumeric(aplngInvoice_ShinTaxSanteiKubun, 1, 0)  '企業発行適格請求書_新税額算定区分 , numeric(1,0)
        End Select
        If apstrInvoice_DateShinZigyosyaKubun = "" Then
            apstrInvoice_DateShinZigyosyaKubun = "9999/99/99"
        End If
        Call xParameterList.AddVarchar(apstrInvoice_DateShinZigyosyaKubun, 10)         '企業発行適格請求書_新事業者区分開始日 , varchar(10)
    End If
    
    xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(apstrInvoice_Message, 100)     '企業発行適格請求書_確認メッセージ , varchar(100)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngZenginFormatTesuryoKubun, 1, 0) '全銀フォーマット手数料区分 , numeric(1,0)
    xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(apstrLogonUserId,8)                      'ﾕｰｻﾞID           , varchar(8)
    xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate,19)                  '更新日時         , varchar(19)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngTenpogotoTankaUseKubun, 1, 0)                  '店舗毎単価使用区分         , numeric(1,0)
    xSql = xSql & ")  "
    
    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertTable_KigyoShiiresaki(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        Call csInsLog_Param(1,xSql,xParameterList,0)
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Call csInsLog_Param(1,xSql,xParameterList,xRcdCount)

    Set xParameterList = Nothing

    afInsertTable_KigyoShiiresaki = True

End Function

Function afInsertTable_CenterFee()
'************************************************************************
'*  関数名      : Function afInsertTable_CenterFee
'*  機能概要    : M_ｾﾝﾀｰﾌｨｰの新規登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.7.13   新規作成 by 藤本
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev 16.5.9   センターフィー設定の項目追加と全企業オープン（No.15_086 仕入データアップロード） by 高木
'*        　　　: Rev 19.3.27 No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xResultCode

    afInsertTable_CenterFee = False

    Set xParameterList = New ParameterList

    '--------------------------------------------------------
    ' M_ｾﾝﾀｰﾌｨｰのINSERT
    '--------------------------------------------------------
    xParameterList.Clear()
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [M_ｾﾝﾀｰﾌｨｰ] ( "
    xSql = xSql & " [企業CD] "
    xSql = xSql & ",[仕入先CD] "
    xSql = xSql & ",[企業食材CD_標準税率]"
    xSql = xSql & ",[企業食材CD_軽減税率]"
    xSql = xSql & ",[企業食材CD_非課税]"
    xSql = xSql & ",[仕入ﾃﾞｰﾀUL自動出荷区分] "
    xSql = xSql & ",[ﾕｰｻﾞID] "
    xSql = xSql & ",[更新日付] "
    xSql = xSql & ") VALUES ( "
    xSql = xSql & "  ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0)                          '企業CD        , numeric(8, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngShiiresakiCode, 8,0)                        '仕入先CD      , numeric(8, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(apstrShokuzaiCode_CenterFee_Normal,13)           '企業食材CD_標準税率    , varchar(13)
    xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(apstrShokuzaiCode_CenterFee_Keigen,13)           '企業食材CD_軽減税率    , varchar(13)
    xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(apstrShokuzaiCode_CenterFee_Hikazei,13)          '企業食材CD_非課税      , varchar(13)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngShiireDataUpLoadAutoSyukkaKubun, 1, 0)      '仕入ﾃﾞｰﾀUL自動出荷区分 , numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(apstrLogonUserId,8)                              'ﾕｰｻﾞID        , varchar(8)
    xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate,19)                          '更新日時      , varchar(19)
    xSql = xSql & ")  "
    
    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertTable_CenterFee(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then 
        Call csInsLog_Param(1,xSql,xParameterList,0)
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Call csInsLog_Param(1,xSql,xParameterList,xRcdCount)

    Set xParameterList = Nothing

    afInsertTable_CenterFee = True
End Function

Function afInsertTable_RebateSettings()
'************************************************************************
'*  関数名      : Function afInsertTable_RebateSettings
'*  機能概要    : M_割戻基本設定の新規登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴　　: Rev 18.11.21 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'*        　　　: Rev 19.3.27  No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afInsertTable_RebateSettings = False

    Set xParameterList = New ParameterList

    '--------------------------------------------------------
    ' M_割戻基本設定のINSERT
    '--------------------------------------------------------
    xParameterList.Clear()
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [M_割戻基本設定] ("
    xSql = xSql & "    [企業CD]"
    xSql = xSql & "  , [仕入先CD]"
    xSql = xSql & "  , [割戻伝票作成区分]"
    xSql = xSql & "  , [割戻伝票出力区分]"
    xSql = xSql & "  , [割戻伝票出力店舗CD]"
    xSql = xSql & "  , [割戻伝票出力部門CD]"
    xSql = xSql & "  , [割戻計算区分]"
    xSql = xSql & "  , [割戻単価桁数]"
    xSql = xSql & "  , [割戻単価端数処理]"
    xSql = xSql & "  , [割戻金額計算単位]"
    xSql = xSql & "  , [割戻金額端数処理]"
    xSql = xSql & "  , [割戻金額税率区分]"
    xSql = xSql & "  , [ﾕｰｻﾞID]"
    xSql = xSql & "  , [更新日付]"
    xSql = xSql & ")"
    xSql = xSql & "VALUES ("
    xSql = xSql & "    ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0)                          '企業CD             , numeric(8, 0)
    xSql = xSql & "  , ? "
    Call xParameterList.AddNumeric(aplngShiiresakiCode, 8,0)                        '仕入先CD           , numeric(8, 0)
    xSql = xSql & "  , ? "
    Call xParameterList.AddNumeric(aplngRebateDenpyoCreateKubun, 1,0)               '割戻伝票作成区分   , numeric(1, 0)
    xSql = xSql & "  , ? "
    Call xParameterList.AddNumeric(aplngRebateDenpyoOutputKubun, 1,0)               '割戻伝票出力区分   , numeric(1, 0)
    xSql = xSql & "  , ? "
    Call xParameterList.AddNumeric(aplngTenpoCode_RebateDenpyo, 4,0)                '割戻伝票出力店舗CD , numeric(4, 0)
    xSql = xSql & "  , ? "
    Call xParameterList.AddNumeric(aplngBumonCode_RebateDenpyo, 4,0)                '割戻伝票出力部門CD , numeric(4, 0)
    xSql = xSql & "  , ? "
    Call xParameterList.AddNumeric(aplngRebateCalculateTiming, 1,0)                 '割戻計算区分       , numeric(1, 0)
    xSql = xSql & "  , ? "
    Call xParameterList.AddNumeric(aplngRebateTankaKetaSu, 1,0)                     '割戻単価桁数       , numeric(1, 0)
    xSql = xSql & "  , ? "
    Call xParameterList.AddNumeric(aplngRebateTankaHasuShori, 1,0)                  '割戻単価端数処理   , numeric(1, 0)
    xSql = xSql & "  , ? "
    Call xParameterList.AddNumeric(aplngRebateKingakuCalculateTanni, 1,0)           '割戻金額計算単位   , numeric(1, 0)
    xSql = xSql & "  , ? "
    Call xParameterList.AddNumeric(aplngRebateKingakuHasuShori, 1,0)                '割戻金額端数処理   , numeric(1, 0)
    xSql = xSql & "  , ? "
    Call xParameterList.AddNumeric(aplngRebateKingakuTaxRateKubun, 1,0)             '割戻金額税率区分   , numeric(1, 0)
    xSql = xSql & "  , ? "
    Call xParameterList.AddVarchar(apstrLogonUserId,8)                              'ﾕｰｻﾞID             , varchar(8)
    xSql = xSql & "  , ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate,19)                          '更新日時           , varchar(19)
    xSql = xSql & ")  "
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTable_CenterFee(kensakuAjax_update.asp)")
    If xDBResult.Code <> SQL_SUCCESS Then
        Call csInsLog_Param(1,xSql,xParameterList,0)
        apintResultCode = cfIIf(xDBResult.IsSystemRetryPossible(), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Call csInsLog_Param(1,xSql,xParameterList,xDBResult.RecordCnt)

    Set xParameterList = Nothing

    afInsertTable_RebateSettings = True

End Function

Function afUpdateTable_KigyoShiiresaki()
'************************************************************************
'*  関数名      : Function afUpdateTable_KigyoShiiresaki
'*  機能概要    : M_企業仕入先の更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.7.13   新規作成 by 藤本
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev 16.9.16  [残高管理][科目違い伝票登録否認区分]項目追加（No.16_043 科目チェック機能強化(#623)） by 酒匂
'*              : Rev 17.3.23  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*        　　　: Rev 18.11.21 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'*        　　　: Rev 19.3.27  No.18_015 軽減税率対応(s-57) by 藤本
'*              : Rev 24.2.26 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'*              : Rev 24.3.15 V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285） by 伊藤
'*              : Rev 25.4.9 V2A9-937 事業者登録番号出力先 設定仕様の変更（s-1281） by 伊藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xResultCode

    afUpdateTable_KigyoShiiresaki = False

    '--------------------------------------------------------
    ' M_企業仕入先のUpdate
    '--------------------------------------------------------
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [M_企業仕入先] SET "
    xSql = xSql & " [仕入先略称] = ?  "
    Call xParameterList.AddVarchar(apstrShiiresakiRyakuName,30)             '仕入先略称       , varchar(30)
    xSql = xSql & ",[自社仕入先CD] = ?  "
    Call xParameterList.AddVarchar(apstrJishaShiiresakCode,8)               '自社仕入先コード , varchar(8)
    xSql = xSql & ",[締日] = ?  "
    Call xParameterList.AddNumeric(apintShimebi, 2, 0)                      '締日             , numeric(2, 0)
    xSql = xSql & ",[支払ｻｲﾄ] = ?  "
    Call xParameterList.AddNumeric(apintShiharaiSite, 1, 0)                 '支払いｻｲﾄ        , numeric(1, 0)
    xSql = xSql & ",[支払日] = ?  "
    Call xParameterList.AddNumeric(apintShiharaibi, 2, 0)                   '支払日           , numeric(2, 0)
    xSql = xSql & ",[支払区分] = ?  "
    Call xParameterList.AddNumeric(apintShiharaiKubun, 1, 0)                '支払区分         , numeric(1, 0)
    xSql = xSql & ",[支払方法] = ?  "
    Call xParameterList.AddNumeric(apintShiharaiHouhou, 1, 0)               '支払方法         , numeric(1, 0)
    xSql = xSql & ",[合計端数桁数] = ?  "
    Call xParameterList.AddNumeric(apintGokeiHasuKetasu, 1, 0)              '合計端数桁数     , numeric(1, 0)
    xSql = xSql & ",[合計端数処理区分] = ?  "
    Call xParameterList.AddNumeric(apintGokeiHasuShoriKubun, 1, 0)          '合計端数処理区分 , numeric(1, 0)
    xSql = xSql & ",[消費税区分] = ?  "
    Call xParameterList.AddNumeric(apintShohizeiKubun, 1, 0)                '消費税区分       , numeric(1, 0)
    xSql = xSql & ",[消費税計算区分] = ?  "
    Call xParameterList.AddNumeric(apintShohizeiKeisanKubun, 1, 0)          '消費税計算区分   , numeric(1, 0)
    xSql = xSql & ",[消費税端数桁数] = ?  "
    Call xParameterList.AddNumeric(apintShohizeiHasuKetasu, 1, 0)           '消費税端数桁数   , numeric(1, 0)
    xSql = xSql & ",[消費税端数処理区分] = ?  "
    Call xParameterList.AddNumeric(apintShohizeiHasuShoriKubun, 1, 0)       '消費税端数端数処理区分 , numeric(1, 0)
    xSql = xSql & ",[発注区分] = ?  "
    Call xParameterList.AddNumeric(apintHacchuKubun, 1, 0)                  '発注区分         , numeric(1, 0)
    xSql = xSql & ",[支払通知書明細区分] = ?  "
    Call xParameterList.AddNumeric(apintShiharaiTuuchishoMeisaiKubun, 1, 0) '支払通知書明細区分 , numeric(1, 0)
    xSql = xSql & ",[伝票制御区分] = ?  "
    Call xParameterList.AddNumeric(apintDenpyoControlKubun, 1, 0)           '伝票制御区分     , numeric(1, 0)
    xSql = xSql & ",[相場品使用区分] = ?  "
    Call xParameterList.AddNumeric(apintSoubahinUseKubun, 1, 0)             '相場品使用区分   , numeric(1, 0)
    xSql = xSql & ",[業者委任ﾌﾗｸﾞ] = ?  "
    Call xParameterList.AddNumeric(apintGyoshaInin, 1, 0)                   '業者委任ﾌﾗｸﾞ     , numeric(1, 0)
    xSql = xSql & ",[買掛締承認区分] = ?  "
    Call xParameterList.AddNumeric(apintKaikakeshimeShoninKubun, 1, 0)      '買掛締承認区分   , numeric(1, 0)
    xSql = xSql & ",[食材自動承認区分] = ?  "
    Call xParameterList.AddNumeric(apintShokuzaiJidoShoninKubun, 1, 0)      '食材自動承認区分 , numeric(1, 0)
    xSql = xSql & ",[ﾏｽﾀ単価自動反映区分] = ?  "
    Call xParameterList.AddNumeric(apintMasterTankaJidoHaneiKubun, 1, 0)    'マスタ単価自動反映区分   , numeric(1, 0)
    xSql = xSql & ",[店舗仕入単価設定区分] = ?  "
    Call xParameterList.AddNumeric(apintMasterTenpoShiireTankaSetteiKubun, 1, 0)    'マスタ店舗仕入単価設定区分   , numeric(1, 0)
    xSql = xSql & ",[OBﾒﾝﾃ区分] = ?  "
    Call xParameterList.AddNumeric(apintOBmaintKubun, 1, 0)                 'OBﾒﾝﾃ区分        , numeric(1, 0)
    xSql = xSql & ",[調整伝票出力店舗] = ?  "
    Call xParameterList.AddNumeric(aplngTenpoCode_ChoseiDenpyo, 4, 0)       '調整伝票出力店舗 , numeric(4, 0)
    xSql = xSql & ",[調整伝票出力部門] = ?  "
    Call xParameterList.AddNumeric(apintChoseiDenpyoOutputBumon, 4, 0)      '調整伝票出力部門 , numeric(4, 0)
    xSql = xSql & ",[調整伝票出力科目] = ?  "
    Call xParameterList.AddNumeric(apintChoseiDenpyoOutputKamoku, 4, 0)     '調整伝票出力科目 , numeric(4, 0)
    xSql = xSql & ",[発注未使用区分] = ?  "
    Call xParameterList.AddNumeric(apintHacchuMishiyoKubun, 1, 0)           '発注未使用区分   , numeric(1, 0)
    xSql = xSql & ",[店舗単価強制自動反映区分] = ?  "
    Call xParameterList.AddNumeric(apintTenpoTankaKyoseiKubun, 1, 0)        '店舗単価強制自動反映区分 , numeric(1, 0)
    xSql = xSql & ",[伝票単価制御区分] = ?  "
    Call xParameterList.AddNumeric(apintDenpyoTankaControlKubun, 1, 0)      '伝票単価制御区分 , numeric(1, 0)
    xSql = xSql & ",[食材自動切換区分] = ?  "
    Call xParameterList.AddNumeric(apintShokuzaiJidoKirikaeKubun, 1, 0)     '食材自動切替区分 , numeric(1, 0)
    xSql = xSql & ",[諸口企業食材CD取扱区分] = ?  "
    Call xParameterList.AddNumeric(apintShokuchiToriatukaiKubun, 1, 0)      '諸口企業食材CD取扱区分 , numeric(1, 0)
    xSql = xSql & ",[諸口企業食材CD] = ?  "
    Call xParameterList.AddVarchar(apstrShokuzaiCode_Shokuchi,13)           '諸口企業食材CD   , varchar(13)
    xSql = xSql & ",[新規伝票登録制御区分] = ?  "
    Call xParameterList.AddNumeric(apintNewDenpyoInsertKubun, 1, 0)         '新規伝票登録制御区分 , numeric(1, 0)
    xSql = xSql & ",[仕入先使用食材設定可否区分] = ?  "
    Call xParameterList.AddNumeric(aplngShiiresakiUseShokuzaiSettingKubun, 1, 0) '仕入先使用食材設定可否区分 , numeric(1,0)
    xSql = xSql & ",[残高管理区分] = ?  "
    Call xParameterList.AddNumeric(apintZandakaKanri, 1, 0)                 '残高管理区分 , numeric(1, 0)
    xSql = xSql & ",[科目違い伝票登録否認区分] = ?  "
    Call xParameterList.AddNumeric(apintKamokuHininKubun, 1, 0)             '科目違い伝票登録否認区分 , numeric(1, 0)
    xSql = xSql & ",[検品制御区分] = ?  "
    Call xParameterList.AddNumeric(aplngKenpinControlKubun, 1, 0)           '検品制御区分 , numeric(1, 0)
    xSql = xSql & ",[食材承認ルート使用有無区分] = ?  "
    Call xParameterList.AddNumeric(aplngShokuzaiShoninRouteUseKubun, 1, 0)  '食材承認ルート使用有無区分 , numeric(1,0)
    xSql = xSql & ",[割戻設定使用区分] = ? "
    Call xParameterList.AddNumeric(aplngRebateSettingsUseKubun, 1, 0)       '割戻設定使用区分 , numeric(1,0)
    xSql = xSql & ",[請求システム出力区分] = ? "
    Call xParameterList.AddVarchar(apstrSeikyuSystemSyutsuryokuKubun, 1)       '請求システム出力区分 , varchar(1)
    xSql = xSql & ",[特定項目設定権限区分] = ? "
    Call xParameterList.AddNumeric(apintSetteiKengenKubun, 1, 0)       '特定項目設定権限区分 , numeric(1,0)

    '消費税計算方法切替月度がラベル表示だった場合は更新しない
    If apstrTaxKeisanHouhouKirikaeGatsudo <> "" Then
        xSql = xSql & ",[消費税計算方法切替月度] = ? "
        Call xParameterList.AddVarchar(apstrTaxKeisanHouhouKirikaeGatsudo, 7)   '消費税計算方法切替月度 , varchar(7)
    End If

    xSql = xSql & ",[消費税計算方法区分] = ? "
    Call xParameterList.AddNumeric(aplngTaxKeisanHouhouKubun, 1, 0)         '消費税計算方法区分 , numeric(1,0)
    xSql = xSql & ",[適格請求書発行事業者登録番号出力区分] = ? "
    Call xParameterList.AddNumeric(aplngInvoiceRegistrationNumberOutputKubun, 1, 0)    '適格請求書発行事業者登録番号出力区分 , numeric(1,0)
    '企業発行適格請求書_仕入先登録番号が非表示項目だった場合は更新しない
    If apblnDisplay_Invoice_ShiiresakiRegistrationNumber Then
        xSql = xSql & ",[企業発行適格請求書_仕入先登録番号] = ? "
        Call xParameterList.AddVarchar(apstrInvoice_ShiiresakiRegistrationNumber, 14)       '企業発行適格請求書_仕入先登録番号 , varchar(14)
    End If

    If apblnDisplay_Invoice_ZigyosyaKubun And apblnDisplay_Invoice_TaxSanteiKubun And apblnDisplay_Invoice_DateZigyosyaNo _
        AND apblnDisplay_Invoice_ShinZigyosyaKubun AND apblnDisplay_Invoice_ShinTaxSanteiKubun AND apblnDisplay_Invoice_DateShinZigyosyaKubun Then
        xSql = xSql & ",[企業発行適格請求書_事業者区分] = ? "
        xSql = xSql & ",[企業発行適格請求書_税額算定区分] = ? "
        xSql = xSql & ",[企業発行適格請求書_事業者登録番号出力適用日] = ? "
        xSql = xSql & ",[企業発行適格請求書_新事業者区分] = ? "
        xSql = xSql & ",[企業発行適格請求書_新税額算定区分] = ? "
        xSql = xSql & ",[企業発行適格請求書_新事業者区分開始日] = ? "
        Select Case aplngInvoice_ZigyosyaKubun
            Case 0
                '企業発行適格請求書_事業者区分が未設定の場合
                Call xParameterList.AddNumeric(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_NON, 1, 0)             '企業発行適格請求書_事業者区分 , numeric(1,0)
                Call xParameterList.AddNumeric(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_GENERAL, 1, 0)       '企業発行適格請求書_税額算定区分 , numeric(1,0)
            Case 2
                '企業発行適格請求書_事業者区分が免税事業者の場合
                Call xParameterList.AddNumeric(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_MENZEI, 1, 0)          '企業発行適格請求書_事業者区分 , numeric(1,0)
                Call xParameterList.AddNumeric(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_GENERAL, 1, 0)       '企業発行適格請求書_税額算定区分 , numeric(1,0)
            Case Else
                Call xParameterList.AddNumeric(aplngInvoice_ZigyosyaKubun, 1, 0)       '企業発行適格請求書_事業者区分 , numeric(1,0)
                Call xParameterList.AddNumeric(aplngInvoice_TaxSanteiKubun, 1, 0)      '企業発行適格請求書_税額算定区分 , numeric(1,0)
        End Select

        if aplngInvoice_ZigyosyaKubun <> 1 AND aplngInvoice_ShinZigyosyaKubun <> 1 Then
            Call xParameterList.AddVarchar(apstrTekikakuSeikyuStartDate, 10)       '企業発行適格請求書_事業者登録番号出力適用日 , varchar(10)
        Else 
            Call xParameterList.AddVarchar(apstrInvoice_DateZigyosyaNo, 10)        '企業発行適格請求書_事業者登録番号出力適用日 , varchar(10)
        End If
        
        
        Select Case aplngInvoice_ShinZigyosyaKubun
            Case 0
                '企業発行適格請求書_新事業者区分が未設定の場合
                Call xParameterList.AddNumeric(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_NON, 1, 0)             '企業発行適格請求書_新事業者区分 , numeric(1,0)
                Call xParameterList.AddNumeric(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_GENERAL, 1, 0)       '企業発行適格請求書_新税額算定区分 , numeric(1,0)
            Case 2
                '企業発行適格請求書_新事業者区分が免税事業者の場合
                Call xParameterList.AddNumeric(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_MENZEI, 1, 0)          '企業発行適格請求書_新事業者区分 , numeric(1,0)
                Call xParameterList.AddNumeric(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_GENERAL, 1, 0)       '企業発行適格請求書_新税額算定区分 , numeric(1,0)
            Case Else
                Call xParameterList.AddNumeric(aplngInvoice_ShinZigyosyaKubun, 1, 0)   '企業発行適格請求書_新事業者区分 , numeric(1,0)
                Call xParameterList.AddNumeric(aplngInvoice_ShinTaxSanteiKubun, 1, 0)  '企業発行適格請求書_新税額算定区分 , numeric(1,0)
        End Select
        If apstrInvoice_DateShinZigyosyaKubun = "" Then
            apstrInvoice_DateShinZigyosyaKubun = "9999/99/99"
        End If
        Call xParameterList.AddVarchar(apstrInvoice_DateShinZigyosyaKubun, 10)         '企業発行適格請求書_新事業者区分開始日 , varchar(10)
    End If
    
    xSql = xSql & ",[企業発行適格請求書_確認メッセージ] = ? "
    Call xParameterList.AddVarchar(apstrInvoice_Message, 100)     '企業発行適格請求書_確認メッセージ , varchar(100)
    
    xSql = xSql & ",[全銀フォーマット手数料区分] = ?  "
    Call xParameterList.AddNumeric(aplngZenginFormatTesuryoKubun, 1, 0) '全銀フォーマット手数料区分 , numeric(1,0)

    xSql = xSql & ",[ﾕｰｻﾞID] = ?  "
    Call xParameterList.AddVarchar(apstrLogonUserId,8)                      'ﾕｰｻﾞID           , varchar(8)
    xSql = xSql & ",[更新日付] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate,19)                  '更新日時         , varchar(19)

    xSql = xSql & ",[店舗毎単価使用区分] = ?  "
    Call xParameterList.AddNumeric(aplngTenpogotoTankaUseKubun, 1, 0) '店舗毎単価使用区分 , numeric(1,0)

    xSql = xSql & " WHERE   [企業CD] = ? "
    xSql = xSql & "   AND [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0)   '企業CD  , numeric(8, 0)
    Call xParameterList.AddNumeric(aplngShiiresakiCode, 8,0) '仕入先CD, numeric(8, 0)

    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateTable_KigyoShiiresaki(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        Call csInsLog_Param(1,xSql,xParameterList,0)
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

    Call csInsLog_Param(1,xSql,xParameterList,xRcdCount)

    Set xParameterList = Nothing

    afUpdateTable_KigyoShiiresaki = True
End Function

Function afUpdateTable_CenterFee()
'************************************************************************
'*  関数名      : Function afUpdateTable_CenterFee
'*  機能概要    : M_ｾﾝﾀｰﾌｨｰの更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : R\ev 15.7.13   新規作成 by 藤本
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev 16.5.9   センターフィー設定の項目追加と全企業オープン（No.15_086 仕入データアップロード） by 高木
'*        　　　: Rev 19.3.27  No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    DIm xResultCode

    afUpdateTable_CenterFee = False

    Set xParameterList = New ParameterList

    '--------------------------------------------------------
    ' M_ｾﾝﾀｰﾌｨｰのUpdate
    '--------------------------------------------------------
    xParameterList.Clear()
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [M_ｾﾝﾀｰﾌｨｰ] SET "
    xSql = xSql & " [企業食材CD_標準税率] = ? "
    Call xParameterList.AddVarchar(apstrShokuzaiCode_CenterFee_Normal,13)           '企業食材CD_標準税率    , varchar(13)
    xSql = xSql & ",[企業食材CD_軽減税率] = ? "
    Call xParameterList.AddVarchar(apstrShokuzaiCode_CenterFee_Keigen,13)           '企業食材CD_軽減税率    , varchar(13)
    xSql = xSql & ",[企業食材CD_非課税] = ? "
    Call xParameterList.AddVarchar(apstrShokuzaiCode_CenterFee_Hikazei,13)          '企業食材CD_非課税      , varchar(13)
    xSql = xSql & ",[仕入ﾃﾞｰﾀUL自動出荷区分] = ?  "
    Call xParameterList.AddNumeric(aplngShiireDataUpLoadAutoSyukkaKubun, 1, 0)      '仕入ﾃﾞｰﾀUL自動出荷区分 , numeric(1, 0)
    xSql = xSql & ",[ﾕｰｻﾞID] = ?  "
    Call xParameterList.AddVarchar(apstrLogonUserId,8)                              'ﾕｰｻﾞID        , varchar(8)
    xSql = xSql & ",[更新日付] = ?  "
    Call xParameterList.AddVarchar(apstrWorkCreateDate,19)                          '更新日時      , varchar(19)
    
    xSql = xSql & " WHERE   [企業CD] = ? "
    xSql = xSql & "   AND [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0)   '企業CD  , numeric(8, 0)
    Call xParameterList.AddNumeric(aplngShiiresakiCode, 8,0) '仕入先CD, numeric(8, 0)

    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateTable_CenterFee(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        Call csInsLog_Param(1,xSql,xParameterList,0)
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

    Call csInsLog_Param(1,xSql,xParameterList,xRcdCount)

    Set xParameterList = Nothing

    afUpdateTable_CenterFee = True
End Function


Function afUpdateTable_RebateSettings()
'************************************************************************
'*  関数名      : Function afUpdateTable_RebateSettings
'*  機能概要    : M_割戻基本設定の更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴　　: Rev 18.11.21 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'*        　　　: Rev 19.3.27  No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afUpdateTable_RebateSettings = False

    Set xParameterList = New ParameterList

    '--------------------------------------------------------
    ' M_割戻基本設定のUPDATE
    '--------------------------------------------------------
    xParameterList.Clear()
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [M_割戻基本設定] SET "
    xSql = xSql & "    [割戻伝票作成区分] = ?  "
    Call xParameterList.AddNumeric(aplngRebateDenpyoCreateKubun, 1,0)               '割戻伝票作成区分   , numeric(1, 0)
    xSql = xSql & "  , [割戻伝票出力区分] = ?  "
    Call xParameterList.AddNumeric(aplngRebateDenpyoOutputKubun, 1,0)               '割戻伝票出力区分   , numeric(1, 0)
    xSql = xSql & "  , [割戻伝票出力店舗CD] = ?  "
    Call xParameterList.AddNumeric(aplngTenpoCode_RebateDenpyo, 4,0)                '割戻伝票出力店舗CD , numeric(4, 0)
    xSql = xSql & "  , [割戻伝票出力部門CD] = ?  "
    Call xParameterList.AddNumeric(aplngBumonCode_RebateDenpyo, 4,0)                '割戻伝票出力部門CD , numeric(4, 0)
    xSql = xSql & "  , [割戻計算区分] = ?  "
    Call xParameterList.AddNumeric(aplngRebateCalculateTiming, 1,0)                 '割戻計算区分       , numeric(1, 0)
    xSql = xSql & "  , [割戻単価桁数] = ?  "
    Call xParameterList.AddNumeric(aplngRebateTankaKetaSu, 1,0)                     '割戻単価桁数       , numeric(1, 0)
    xSql = xSql & "  , [割戻単価端数処理] = ?  "
    Call xParameterList.AddNumeric(aplngRebateTankaHasuShori, 1,0)                  '割戻単価端数処理   , numeric(1, 0)
    xSql = xSql & "  , [割戻金額計算単位] = ?  "
    Call xParameterList.AddNumeric(aplngRebateKingakuCalculateTanni, 1,0)           '割戻金額計算単位   , numeric(1, 0)
    xSql = xSql & "  , [割戻金額端数処理] = ?  "
    Call xParameterList.AddNumeric(aplngRebateKingakuHasuShori, 1,0)                '割戻金額端数処理   , numeric(1, 0)
    xSql = xSql & "  , [割戻金額税率区分] = ? "
    Call xParameterList.AddNumeric(aplngRebateKingakuTaxRateKubun, 1,0)             '割戻金額税率区分   , numeric(1, 0)
    xSql = xSql & "  , [ﾕｰｻﾞID] = ?  "
    Call xParameterList.AddVarchar(apstrLogonUserId,8)                              'ﾕｰｻﾞID             , varchar(8)
    xSql = xSql & "  , [更新日付] = ?  "
    Call xParameterList.AddVarchar(apstrWorkCreateDate,19)                          '更新日時           , varchar(19)

    xSql = xSql & " WHERE [企業CD]   = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0)                          '企業CD             , numeric(8, 0)
    xSql = xSql & "   AND [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngShiiresakiCode, 8,0)                        '仕入先CD           , numeric(8, 0)
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateTable_RebateSettings(kensakuAjax_update.asp)")
    If xDBResult.Code <> SQL_SUCCESS Then
        Call csInsLog_Param(1,xSql,xParameterList,0)
        apintResultCode = cfIIf(xDBResult.IsSystemRetryPossible(), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Call csInsLog_Param(1,xSql,xParameterList,xDBResult.RecordCnt)

    Set xParameterList = Nothing

    afUpdateTable_RebateSettings = True

End Function


Function afUpdateToSeikyuDB_SeikyuHakkkoKobetsuSettei()
'************************************************************************
'*  関数名      : Function afUpdateToSeikyuDB_SeikyuHakkkoKobetsuSettei()
'*  機能概要    : 請求DBのM_請求書発行個別設定の更新
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 24.2.26 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'*              : Rev 24.12.13 V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by メーダーヴィ
'*              : Rev 25.2.19 V2A9-1126 請求書システムのFC対応(営業所出力パターン追加)（s-1376） by 戸田
'*              : Rev 25.6.18 V2A9-1118 請求書システムへのマスタ同期対応(支払情報)（s-1368） by 伊藤
'************************************************************************
Dim xSql
Dim xMessage
Dim xobjConn

    afUpdateToSeikyuDB_SeikyuHakkkoKobetsuSettei = False

On Error Resume Next
    '・DB接続
    Set xobjConn = CreateObject("ADODB.Connection")
    xobjConn.Provider = "SQLOLEDB"
    xobjConn.ConnectionString = DB_CONNECTSTRING_MSSQL_SEIKYU
    xobjConn.Open
    If err <> 0 Then
        'DB接続失敗
        Call csOutputLogTxt(err.number, "afUpdateToSeikyuDB_SeikyuHakkkoKobetsuSettei(kensakuAjax_update.asp):DB接続失敗:" & xMessage, "Error","MNT")
        Exit Function
    End If

    '--------------------------------------------------------
    ' M_請求書発行個別設定のUPDATE
    '--------------------------------------------------------
    'SQL文
    xSql = "UPDATE [dbo].[M_請求書発行個別設定] SET"
    Select Case apintShohizeiKubun
    Case 0
        xSql = xSql & "[消費税計算区分] = 1 "
    Case 1
        xSql = xSql & "[消費税計算区分] = 2 "
    Case Else
        xSql = xSql & "[消費税計算区分] = 0 "
    End Select
    xSql = xSql & ",[消費税端数処理区分] =" & (apintShohizeiHasuShoriKubun + 1)
    Select Case apintShohizeiKeisanKubun
    Case P_CON_SHOHIZEI_KEISAN_KUBUN_KIGYO
        xSql = xSql & ",[消費税計算単位] = 1 "
    Case P_CON_SHOHIZEI_KEISAN_KUBUN_DENPYO
        xSql = xSql & ",[消費税計算単位] = 3 "
    Case P_CON_SHOHIZEI_KEISAN_KUBUN_EIGYOUSYO
        if(apstrSeikyuSystemSyutsuryokuKubun = P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_D ) or (apstrSeikyuSystemSyutsuryokuKubun = P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_J ) then
          xSql = xSql & ",[消費税計算単位] = 1 "
        else
          xSql = xSql & ",[消費税計算単位] = 2 "
        end if
    Case Else
        xSql = xSql & ",[消費税計算単位] = 2 "
    End Select
    xSql = xSql & ",[請求締日] = " & apintShimebi
    Select Case apintShiharaiSite
        Case P_CON_SHIHARAI_SITE_TOUGETSU
            xSql = xSql & ",[入金サイト区分] = 1 "
        Case P_CON_SHIHARAI_SITE_ONE_MONTH
            xSql = xSql & ",[入金サイト区分] = 2 "
        Case P_CON_SHIHARAI_SITE_TWO_MONTHS
            xSql = xSql & ",[入金サイト区分] = 3 "
        Case P_CON_SHIHARAI_SITE_THREE_MONTHS
            xSql = xSql & ",[入金サイト区分] = 4 "
    End Select
    xSql = xSql & ",[入金サイト日付] = " & apintShiharaibi
    Select Case apintShiharaiHouhou
        Case P_CON_SHIHARAI_HOUHOU_FURIKOMI
            xSql = xSql & ",[入金方法] = 0 "
        Case P_CON_SHIHARAI_HOUHOU_GENKIN
            xSql = xSql & ",[入金方法] = 3 "
        Case P_CON_SHIHARAI_HOUHOU_KOGITTE
            xSql = xSql & ",[入金方法] = 5 "
        Case P_CON_SHIHARAI_HOUHOU_TEGATA
            xSql = xSql & ",[入金方法] = 6 "
        Case P_CON_SHIHARAI_HOUHOU_SOUSAI
            xSql = xSql & ",[入金方法] = 7 "
    End Select
    xSql = xSql & ",[請求書出力ﾊﾟﾀｰﾝ] ='" & apstrSeikyuSystemSyutsuryokuKubun &"'"
    xSql = xSql & ",[更新ﾕｰｻﾞID] ='" & apstrLogonUserId &"'"
    xSql = xSql & ",[更新日時] ='" & apstrWorkCreateDate &"'"
    xSql = xSql & "  WHERE [利用者区分] = 2"
    xSql = xSql & "  AND [階層1CD] = " & aplngShiiresakiCode
    xSql = xSql & "  AND [請求書書式] = 0"
    xSql = xSql & "  AND [受取利用者区分] = 3"
    xSql = xSql & "  AND [受取階層1CD] = " & aplngLogonKigyoCd

    'UPDATE実行
    xobjConn.execute xSql
    If err <> 0 Then
        'エラー
        xMessage = err.Description
        Call csOutputLogTxt(err.number, "afUpdateToSeikyuDB_SeikyuHakkkoKobetsuSettei(kensakuAjax_update.asp):" & xMessage & "【SQL】" & xSql, "Error","TMF400")
        Call csInsErrLog(2, xMessage & "【SQL】" & xSql)
        apintResultCode = cfIIf(err, G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        xobjConn.Close
        Set xobjConn = Nothing
        Exit Function
    End If
    xobjConn.Close
    Set xobjConn = Nothing

    afUpdateToSeikyuDB_SeikyuHakkkoKobetsuSettei = True

End Function


Function afMergeTable_TorihikiSettings()
'************************************************************************
'*  関数名      : Function afMergeTable_TorihikiSettings
'*  機能概要    : M_取引設定の登録/更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴　　: Rev 19.3.27 No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afMergeTable_TorihikiSettings = False

    Set xParameterList = New ParameterList

    '--------------------------------------------------------
    ' M_取引設定のMERGE
    '--------------------------------------------------------
    xParameterList.Clear()
    'SQL文
    xSql = ""
    xSql = xSql & " MERGE INTO [M_取引設定] "
    xSql = xSql & " USING ( "
    xSql = xSql & "    SELECT ? AS 企業CD"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0)                          '企業CD             , numeric(8, 0)
    xSql = xSql & "         , ? AS 仕入先CD "
    Call xParameterList.AddNumeric(aplngShiiresakiCode, 8,0)                        '仕入先CD           , numeric(8, 0)
    xSql = xSql & "         , ? AS 消費税率区分 "
    Call xParameterList.AddNumeric(aplngDaihyoTaxKubun, 1 , 0)                      '消費税率区分   , numeric(1, 0)
    xSql = xSql & "         , ? AS ﾕｰｻﾞID "
    Call xParameterList.AddVarchar(apstrLogonUserId,8)                              'ﾕｰｻﾞID             , varchar(8)
    xSql = xSql & "         , ? AS 更新日付 "
    Call xParameterList.AddVarchar(apstrWorkCreateDate,19)                          '更新日時           , varchar(19)
    xSql = xSql & " ) AS パラメータ "
    xSql = xSql & "  ON [M_取引設定].[企業CD]   = パラメータ.企業CD "
    xSql = xSql & " AND [M_取引設定].[仕入先CD] = パラメータ.仕入先CD "
    
    xSql = xSql & " WHEN MATCHED THEN "

    xSql = xSql & "      UPDATE SET "
    xSql = xSql & "             [消費税率区分] = パラメータ.消費税率区分 "
    xSql = xSql & "           , [ﾕｰｻﾞID]       = パラメータ.ﾕｰｻﾞID       "
    xSql = xSql & "           , [更新日付]     = パラメータ.更新日付     "
    
    xSql = xSql & " WHEN NOT MATCHED THEN "

    xSql = xSql & "      INSERT ( "
    xSql = xSql & "          企業CD "
    xSql = xSql & "        , 仕入先CD "
    xSql = xSql & "        , 消費税率区分 "
    xSql = xSql & "        , ﾕｰｻﾞID "
    xSql = xSql & "        , 更新日付 "
    xSql = xSql & "      ) VALUES ( "
    xSql = xSql & "          パラメータ.企業CD "
    xSql = xSql & "        , パラメータ.仕入先CD "
    xSql = xSql & "        , パラメータ.消費税率区分 "
    xSql = xSql & "        , パラメータ.ﾕｰｻﾞID "
    xSql = xSql & "        , パラメータ.更新日付 "
    xSql = xSql & "      ); "

    'MERGE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afMergeTable_TorihikiSettings(kensakuAjax_update.asp)")
    If xDBResult.Code <> SQL_SUCCESS Then
        Call csInsLog_Param(1,xSql,xParameterList,0)
        apintResultCode = cfIIf(xDBResult.IsSystemRetryPossible(), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Call csInsLog_Param(1,xSql,xParameterList,xDBResult.RecordCnt)

    Set xParameterList = Nothing

    afMergeTable_TorihikiSettings = True
End Function

Function afInsertTable_Mail()
'************************************************************************
'*  関数名      : Function afInsertTable_Mail
'*  機能概要    : L_ﾒｰﾙFの登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴　　: Rev 25.4.9 V2A9-937 事業者登録番号出力先 設定仕様の変更（s-1281） by 伊藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xMessageTbl(2)
    Dim xResultData
    Dim xResultCode

    Set xParameterList = New ParameterList
    xParameterList.Clear()

    afInsertTable_Mail = False	

    'SQL文
    xSql = ""
    xSql = xSql & " SELECT [ﾒｰﾙｱﾄﾞﾚｽ]"
    xSql = xSql & " FROM [M_お客様更新情報送信先] WITH(NOLOCK)"
    
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xResultData, "afGetKigyoShiiresakiInfoList(kensakuAjax_registLayer.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        If xResultData = "" Then 
            Exit Function
        End If
    Case SQL_DATA_NONE
        Exit Function
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Function
    End Select
	
    'メッセージ内容
	xMessageTbl(0) = "【ASPIT】お客様情報更新のお知らせ"
	xMessageTbl(1) = "以下企業仕入先間で特定項目設定権限区分が変更されました。"
    If apintSetteiKengenKubun_BeforeChange < apintSetteiKengenKubun Then
        '企業 → 仕入先へ変更した場合
        xMessageTbl(2) = "設定権限：企業  " & Session("wk_ComName") & "（" & aplngLogonKigyoCd & "） → 仕入先 " & apstrShiiresakiRyakuName & "（" & aplngShiiresakiCode & "）"
    Else
        '仕入先 → 企業へ変更した場合
        xMessageTbl(2) = "設定権限：仕入先  " & apstrShiiresakiRyakuName & "（" & aplngShiiresakiCode & "） → 企業 " & Session("wk_ComName") & "（" & aplngLogonKigyoCd & "）"
    End If
	

    Set xParameterList = New ParameterList
    xParameterList.Clear()

    '--------------------------------------------------------
    ' L_ﾒｰﾙFのINSERT
    '--------------------------------------------------------
    xSql = ""
	For xIdx = 0 To 2
		xSql = xSql & " INSERT INTO [L_ﾒｰﾙF] ("
		xSql = xSql & " [ﾒｰﾙｱﾄﾞﾚｽ]"
		xSql = xSql & ",[ProgramID]"
		xSql = xSql & ",[ﾌｧｲﾙ名]"
		xSql = xSql & ",[行番号]"
		xSql = xSql & ",[企業名]"
		xSql = xSql & ",[ﾒｯｾｰｼﾞ]"
		xSql = xSql & ") VALUES ("
		xSql = xSql & " ?"
		Call xParameterList.AddVarchar(xResultData,50)	'ﾒｰﾙｱﾄﾞﾚｽ…Varchar(50)
		xSql = xSql & ",'tmf400'"
		xSql = xSql & ",''"
		xSql = xSql & ",?"
		If xIdx = 2 Then
			Call xParameterList.AddNumeric(99999,5,0)		'行番号
		Else
			Call xParameterList.AddNumeric(xIdx,5,0)	'行番号
		End If
		xSql = xSql & ",''"
		xSql = xSql & ",?"
		Call xParameterList.AddVarchar(xMessageTbl(xIdx),2500)	'ﾒｯｾｰｼﾞ…Varchar(2500)
		xSql = xSql & ")"
    Next
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTable_Mail(kensakuAjax_update.asp)")
    If xDBResult.Code <> SQL_SUCCESS Then
        Call csInsLog_Param(1,xSql,xParameterList,0)
        apintResultCode = cfIIf(xDBResult.IsSystemRetryPossible(), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Call csInsLog_Param(1,xSql,xParameterList,xDBResult.RecordCnt)

    Set xParameterList = Nothing
	
	afInsertTable_Mail = True
    
End Function

Function afCheckMishimeHacchuData()
'************************************************************************
'*  関数名      : Function afCheckMishimeHacchuData
'*  機能概要    : 未締め発注データチェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode

    afCheckMishimeHacchuData = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT TOP 1 企業CD"
    xSql = xSql & " FROM H_発注F"
    xSql = xSql & " WHERE 企業CD = ?"
    xSql = xSql & " AND 仕入先CD = ?"
    xSql = xSql & " AND 発注締ﾌﾗｸﾞ = 0"
    xSql = xSql & " AND 発注数量 > 0"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0)   '企業CD  , numeric(8, 0)
    Call xParameterList.AddNumeric(aplngShiiresakiCode, 8,0) '仕入先CD, numeric(8, 0)
    
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afCheckMishimeHacchuData(kensakuAjax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apintResultCode = P_CON_RESULT_CODE_MISHIME_HACCHU_DATA_EXIST
    Case SQL_DATA_NONE
        afCheckMishimeHacchuData = True
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
End Function

Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'*        　　　: Rev 17.9.5   No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************
    Dim xMessage
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"更新が終了しました。"
        xMessage = MSG_INF003
    Case G_CON_RESULT_CODE_UPDATED_OTHER
        '"他ユーザからの更新があったため更新できませんでした。<br />検索処理から再度行ってください。"
        xMessage = MSG_ERR052
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        'タイムアウトメッセージ
        xMessage = MSG_ERR001
    Case P_CON_RESULT_CODE_MISHIME_HACCHU_DATA_EXIST
        xMessage = "該当の仕入先へ未締の発注データが存在します。<br>発注を取り消すか、締め時間が過ぎてから改めて削除してください。"
    Case Else
        'サーバーエラーメッセージ
        xMessage = MSG_ERR057
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"    : <% cwStr(apintResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
,"lngNewMasterRegistFlg" : <% cwStr(cfIIf(Not apblnExistMaster_KigyoShiiresaki, 1, 0)) %>
,"lngShokuzaiShoninRouteUseKubun" : <% cwStr(aplngShokuzaiShoninRouteUseKubun) %>
}
<%
End Sub
%>

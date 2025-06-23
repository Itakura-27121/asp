<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfd90/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_kigyoSettingUpdate.asp
'*  機能概要    : 取引設定情報更新処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 19.3.15 No.18_015 軽減税率対応(s-57) 消費税率区分追加 by 田原
'*              : Rev 24.3.6 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'*              : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'*              : Rev 24.12.13 V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by メーダーヴィ
'*              : Rev 25.2.19 V2A9-1126 請求書システムのFC対応(営業所出力パターン追加)（s-1376） by 戸田
'*              : Rev 25.4.9 V2A9-937 事業者登録番号出力先 設定仕様の変更（s-1281） by 伊藤
'*              : Rev 25.6.23 V2A9-1118 請求書システムへのマスタ同期対応(支払情報)（s-1368） by 伊藤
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
    agstrLogName                        = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate                 = apRequestDataMap.GetStr("strKigyoSettingWorkCreateDate")
    aplngSelectedKigyoCode              = apRequestDataMap.GetStr("lngSelectedKigyoCode")
    aplngExistsSelectedKigyoSetting     = apRequestDataMap.Getlng("lngExistsSelectedKigyoSetting", P_CON_KIGYO_SETTING_UPDATE)
    apblnEigyoshoInfoTempUpdateFlg      = apRequestDataMap.GetBool("lngEigyoshoInfoTempUpdateFlg")
    apblnEigyoshoTempUpdateFlg          = apRequestDataMap.GetBool("lngEigyoshoTempUpdateFlg")
    apblnJishaKanriCodeTempUpdateFlg    = apRequestDataMap.GetBool("lngJishaKanriCodeTempUpdateFlg")
    apstrKigyoName_Mail                 = apRequestDataMap.GetStr("strKigyoName_Mail")

    ' 取引設定情報タブPOST値
    aplngKigyoJidoSyukkaKbn                 = apRequestDataMap.GetLng("idJidoSyukkaKbn", P_CON_KIGYO_SETTING_DATA_VALUE_JIDO_SYUKKA_NON)
    ' 管理者判定
    IF apblnISAspit THEN
        aplngKigyoOroshizaikoKbn            = apRequestDataMap.GetLng("idOroshizaikoKbn", P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)
    ELSE
        aplngKigyoOroshizaikoKbn            = apRequestDataMap.GetLng("hidOroshizaikoKbn", P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)
    END IF
    aplngKigyoFtpDataKbn                    = apRequestDataMap.GetLng("idFtpDataKbn", P_CON_KIGYO_SETTING_DATA_VALUE_FTP_JISYA)
    aplngKigyoHacchuCommentKbn              = apRequestDataMap.GetLng("idHacchuCommentKbn", P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)
    aplngKigyoHacchuMailKbn                 = apRequestDataMap.GetLng("idHacchuMailKbn", P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)
    aplngKigyoTsuikaHaisoKbn                = apRequestDataMap.GetLng("idTsuikaHaisoKbn", P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)
    aplngKigyoNKaUseKbn                     = apRequestDataMap.GetLng("idNKaUseKbn", P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)
    aplngKigyoKigyoEigyoshoKbn              = apRequestDataMap.GetLng("idKigyoEigyoshoKbn", P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)
    aplngKigyoSyukkaDataAutoSyokuzaiCdKbn   = apRequestDataMap.GetLng("idSyukkaDataAutoSyokuzaiCdKbn", P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)
    apintTaxRateKubun                       = apRequestDataMap.GetLng("idDaihyoTaxRateKbn", P_CON_KIGYO_SETTING_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_BASE_CONFORM)
    apintSetteiKengenKubun                  = apRequestDataMap.GetInt("intSetteiKengenKubun",P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO)
    apintShimebi                            = apRequestDataMap.GetInt("selShimebiList",99)
    apintShiharaiSite                       = apRequestDataMap.GetInt("selShiharaiSite",0)
    apintShiharaibi                         = apRequestDataMap.GetInt("selShiharaibiList",0)
    apintShiharaiKubun                      = apRequestDataMap.GetInt("intShiharaiKubun",0)
    apintShiharaiHouhou                     = apRequestDataMap.GetInt("selShiharaiHouhou",0)
    apintShohizeiKubun                      = apRequestDataMap.GetInt("selShohizeiKubun",P_CON_SHOHIZEI_KUBUN_SOTOZEI)
    apintShohizeiKeisanKubun                = apRequestDataMap.GetInt("selShohizeiKeisanKubun",P_CON_SHOHIZEI_KEISAN_KUBUN_KIGYO)
    apstrSeikyuSystemSyutsuryokuKubun       = apRequestDataMap.GetStr("strSeikyuSystemSyutsuryokuKubun")
    apintShohizeiHasuShoriKubun             = apRequestDataMap.GetInt("selShohizeiHasuShoriKubun",P_CON_HASU_SHORIKUBUN_KIRISUTE)
    apintJishaKanriCodeUseKubun             = apRequestDataMap.GetInt("idJishaKanriCodeUseKbn",P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)
    aplngInvoiceRegistrationNumberOutputKubun = apRequestDataMap.GetLng("lngTekikakuSeikyushoJigyoshaNumberOutputKubun",G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOTHING)
    apintSetteiKengenKubun_BeforeChange     = apRequestDataMap.GetInt("intSetteiKengenKubun_BeforeChange",P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO)

    ' 請求先情報タブPOST値
    aplngKigyoSakiNameDisplayKbn            = apRequestDataMap.GetLng("idSakiNameDisplayKbn", P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)
    apstrKigyoSakiName                      = apRequestDataMap.GetStr("idSakiName")
    aplngKigyoSakiAddressDisplayKbn         = apRequestDataMap.GetLng("idSakiAddressDisplayKbn", P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)
    apstrKigyoSakiZipCode                   = apRequestDataMap.GetStr("idSakiZipCode")
    apstrKigyoSakiAddress1                  = apRequestDataMap.GetStr("idSakiAddress1")
    apstrKigyoSakiAddress2                  = apRequestDataMap.GetStr("idSakiAddress2")
    aplngKigyoSakiFcKbn                     = apRequestDataMap.GetLng("idSakiFcKbn", P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)

    ' 請求元情報タブPOST値
    aplngKigyoMotoNameDisplayKbn            = apRequestDataMap.GetLng("idMotoNameDisplayKbn", P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)
    apstrKigyoMotoName                      = apRequestDataMap.GetStr("idMotoName")
    aplngKigyoMotoAddressDisplayKbn         = apRequestDataMap.GetLng("idMotoAddressDisplayKbn", P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)
    apstrKigyoMotoZipCode                   = apRequestDataMap.GetStr("idMotoZipCode")
    apstrKigyoMotoAddress1                  = apRequestDataMap.GetStr("idMotoAddress1")
    apstrKigyoMotoAddress2                  = apRequestDataMap.GetStr("idMotoAddress2")
    apstrKigyoMotoTel                       = apRequestDataMap.GetStr("idMotoTel")
    apstrKigyoMotoFax                       = apRequestDataMap.GetStr("idMotoFax")
    aplngKigyoMotoFurikomiDisplayKbn        = apRequestDataMap.GetLng("idMotoFurikomiDisplayKbn", P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF)
    aplngKigyoMotoBankCd                    = apRequestDataMap.GetLng("idBank_Kigyo", P_CON_BANK_SELECT_NON)
    aplngKigyoMotoBankBranchCd              = apRequestDataMap.GetLng("idBankBranch_Kigyo", P_CON_BANK_BRANCH_SELECT_NON)
    aplngKigyoMotoYokinType                 = apRequestDataMap.GetLng("idMotoYokinType", P_CON_DATA_VALUE_YOKIN_TYPE_NON)
    apstrKigyoMotoBankAccountNumber         = apRequestDataMap.GetStr("idMotoBankAccountNumber")
    apstrKigyoMotoBankAccountName           = apRequestDataMap.GetStr("idMotoBankAccountName")
    aplngKigyoMotoEigyoshoOutputKbn         = apRequestDataMap.GetLng("idMotoEigyoshoOutputKbn", P_CON_KIGYO_SETTING_DATA_VALUE_MOTO_EIGYOSHO_OUTPUT_EIGYOSHO)

    ' 表示制御ﾌﾗｸﾞPOST値
    apbolKigyoSakiNameUpdateFlg             = apRequestDataMap.GetBool("lngSakiNameUpdateFlg")
    apbolKigyoSakiAddressUpdateFlg          = apRequestDataMap.GetBool("lngSakiAddressUpdateFlg")
    apbolKigyoMotoNameUpdateFlg             = apRequestDataMap.GetBool("lngMotoNameUpdateFlg")
    apbolKigyoMotoAddressUpdateFlg          = apRequestDataMap.GetBool("lngMotoAddressUpdateFlg")
    apbolKigyoMotoBankUpdateFlg             = apRequestDataMap.GetBool("lngMotoBankUpdateFlg")

    ' 表示制御による更新内容の編集
    IF aplngKigyoSakiNameDisplayKbn = P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF THEN
        apstrKigyoSakiName = ""
    ELSEIF aplngKigyoSakiNameDisplayKbn = P_CON_KIGYO_SETTING_DATA_VALUE_BLANK_KIGYO_NAME THEN
        aplngKigyoSakiNameDisplayKbn = P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON
        apstrKigyoSakiName = " "
    ELSEIF apbolKigyoSakiNameUpdateFlg = false THEN
        apstrKigyoSakiName = ""
    END IF

    IF aplngKigyoSakiAddressDisplayKbn = P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF THEN
        apstrKigyoSakiZipCode = ""
        apstrKigyoSakiAddress1 = ""
        apstrKigyoSakiAddress2 = ""
    ELSEIF apbolKigyoSakiAddressUpdateFlg = false THEN
        apstrKigyoSakiZipCode = ""
        apstrKigyoSakiAddress1 = ""
        apstrKigyoSakiAddress2 = ""
    END IF

    IF aplngKigyoMotoNameDisplayKbn = P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF THEN
        apstrKigyoMotoName = ""
    ELSEIF aplngKigyoMotoNameDisplayKbn = P_CON_KIGYO_SETTING_DATA_VALUE_BLANK_JISYA_NAME THEN
        aplngKigyoMotoNameDisplayKbn = P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON
        apstrKigyoMotoName = " "
    ELSEIF apbolKigyoMotoNameUpdateFlg = false THEN
        apstrKigyoMotoName = ""
    END IF

    IF aplngKigyoMotoAddressDisplayKbn = P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF THEN
        apstrKigyoMotoZipCode = ""
        apstrKigyoMotoAddress1 = ""
        apstrKigyoMotoAddress2 = ""
        apstrKigyoMotoTel = ""
        apstrKigyoMotoFax = ""
    ELSEIF apbolKigyoMotoAddressUpdateFlg = false THEN
        apstrKigyoMotoZipCode = ""
        apstrKigyoMotoAddress1 = ""
        apstrKigyoMotoAddress2 = ""
        apstrKigyoMotoTel = ""
        apstrKigyoMotoFax = ""
    END IF

    IF aplngKigyoMotoFurikomiDisplayKbn = P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF THEN
        aplngKigyoMotoBankCd = P_CON_BANK_SELECT_NON
        aplngKigyoMotoBankBranchCd = P_CON_BANK_BRANCH_SELECT_NON
        aplngKigyoMotoYokinType = P_CON_DATA_VALUE_YOKIN_TYPE_NON
        apstrKigyoMotoBankAccountNumber = ""
        apstrKigyoMotoBankAccountName = ""
    ELSEIF apbolKigyoMotoBankUpdateFlg = false THEN
        aplngKigyoMotoBankCd = P_CON_BANK_SELECT_NON
        aplngKigyoMotoBankBranchCd = P_CON_BANK_BRANCH_SELECT_NON
        aplngKigyoMotoYokinType = P_CON_DATA_VALUE_YOKIN_TYPE_NON
        apstrKigyoMotoBankAccountNumber = ""
        apstrKigyoMotoBankAccountName = ""
    END IF

    aplngResultCode = G_CON_RESULT_CODE_NG
    
    Call csCollectOperationLog("取引設定更新")
    
    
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
    Call asCreateJSON()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    
    'トランザクション主処理 ※トランザクション範囲は仕様に合わせて実装を調整すること
    objConn.BeginTrans
    If afMainTransLogic() Then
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
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    
    afPreTransLogic = False
    
    '--------------------------------------------------------
    ' 画面の内容をワークテーブルに反映
    '--------------------------------------------------------
    If Not afUpdateWork_Input() Then
        Exit Function
    End If
    
    afPreTransLogic = True
    
End Function

Function afMainTransLogic()
'************************************************************************
'*  関数名      : Function afMainTransLogic()
'*  機能概要    : トランザクション主処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 24.3.6 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'*              : Rev 25.4.9 V2A9-937 事業者登録番号出力先 設定仕様の変更（s-1281） by 伊藤
'************************************************************************

    afMainTransLogic = False
    
    '--------------------------------------------------------
    ' M_取引設定のマージ
    '--------------------------------------------------------
    ' 他ユーザー更新チェック
    IF NOT afValidate_Exist_UpdateOtherUser() THEN
        Exit Function
    END IF

    ' 既存データ取得
    IF NOT afGetTorihikiKigyoData() THEN
        Exit Function
    END IF

    ' 処理モードチェック
    IF NOT afValidate_ExecuteMode() THEN
        Exit Function
    END IF
    
    IF aplngKigyoExecuteMode = P_CON_KIGYO_SETTING_INSERT THEN
        ' 取引設定ﾏｽﾀの登録
        IF NOT afInsertTorihikiSrtting() THEN
            Exit Function
        END IF
    ELSE
        ' 取引設定ﾏｽﾀの更新
        IF NOT afUpdateTorihikiSrtting() THEN
            Exit Function
        END IF
    END IF

    If apblnEigyoshoInfoTempUpdateFlg = true Then
        '--------------------------------------------------------
        ' M_取引設定_営業所情報の削除
        '--------------------------------------------------------
        If Not afDeleteTorihikiSrttingEigyosho() Then
            Exit Function
        End If

        '--------------------------------------------------------
        ' M_取引設定_営業所情報の登録
        '--------------------------------------------------------
        If Not afInsertTorihikiSrttingEigyosho() Then
            Exit Function
        End If
    End If

    If apblnEigyoshoTempUpdateFlg = true Then
        '--------------------------------------------------------
        ' 全ての営業所のチェックの有無の取得
        '--------------------------------------------------------
        IF NOT afGetWork_FTPEigyoshoCheckAll() THEN
            Exit Function
        END IF
    
        If aplngEigyoshoCheckAll = 1 Then
            '--------------------------------------------------------
            ' M_FTP出荷ﾃﾞｰﾀ営業所設定の削除（全ての営業所のチェックあり）
            '--------------------------------------------------------
            If Not afDeleteFTPEigyoshoAll() Then
                Exit Function
            End If
        ELSE
            '--------------------------------------------------------
            ' M_FTP出荷ﾃﾞｰﾀ営業所設定の削除（全ての営業所のチェックなし）
            '--------------------------------------------------------
            If Not afDeleteFTPEigyosho() Then
                Exit Function
            End If
        End If

        '--------------------------------------------------------
        ' M_FTP出荷ﾃﾞｰﾀ営業所設定の登録
        '--------------------------------------------------------
        If Not afInsertFTPEigyosho() Then
            Exit Function
        End If
    End If

    '--------------------------------------------------------
    ' M_仕入先自社管理コードの登録・更新・削除
    '--------------------------------------------------------    
    If apintJishaKanriCodeUseKubun = 1 Then
        '使用する設定の場合は更新処理を行う 
        If apblnJishaKanriCodeTempUpdateFlg Then
            If Not afUpdateJishaKanriCode() Then
                Exit Function
            End If
        End If
    Else
        '使用しない設定の場合はマスタ設定も削除する
        If Not afDeleteJishaKanriCode() Then
            Exit Function
        End If    
    End If

       '--------------------------------------------------------
       ' M_企業仕入先 更新
       '--------------------------------------------------------
       '更新
       If Not afUpdateTable_KigyoShiiresaki() Then
           Exit Function
       End If

       '--------------------------------------------------------
       ' M_請求書発行個別設定  更新
       '--------------------------------------------------------
       '更新
       If Not afUpdateToSeikyuDB_SeikyuHakkkoKobetsuSettei() Then
           Exit Function
       End If

    '-------------------------------------------------------------
    ' L_ﾒｰﾙF 登録 （特定項目設定権限区分が変更された場合のみ）
    '-------------------------------------------------------------
    If apintSetteiKengenKubun_BeforeChange <> apintSetteiKengenKubun Then
        If Not afInsertTable_Mail() Then
            Exit Function
        End If
    End If

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    afMainTransLogic = True
    
End Function

Function afUpdateTorihikiSrtting()
'************************************************************************
'*  関数名      : Function afUpdateTorihikiSrtting
'*  機能概要    : M_取引設定の更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 19.3.15 No.18_015 軽減税率対応(s-57) 消費税率区分追加 by 田原
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateTorihikiSrtting = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " UPDATE M_取引設定 "
    xSql = xSql & " SET "
    xSql = xSql & "      M_取引設定.自動出荷区分 = ? "
    Call xParameterList.AddNumeric(aplngKigyoJidoSyukkaKbn, 1,0)                    '自動出荷区分, numeric(1, 0)
    xSql = xSql & "     ,M_取引設定.卸在庫管理使用区分 = ? "
    Call xParameterList.AddNumeric(aplngKigyoOroshizaikoKbn, 1,0)                   '卸在庫管理使用区分, numeric(1, 0)
    xSql = xSql & "     ,M_取引設定.FTP出荷ﾃﾞｰﾀ更新区分 = ? "
    Call xParameterList.AddNumeric(aplngKigyoFtpDataKbn, 1,0)                       'FTP出荷ﾃﾞｰﾀ更新区分, numeric(1, 0)
    xSql = xSql & "     ,M_取引設定.発注時ｺﾒﾝﾄ使用区分 = ? "
    Call xParameterList.AddNumeric(aplngKigyoHacchuCommentKbn, 1,0)                 '発注時ｺﾒﾝﾄ使用区分, numeric(1, 0)
    xSql = xSql & "     ,M_取引設定.発注ｺﾒﾝﾄﾒｰﾙ受信区分 = ? "
    Call xParameterList.AddNumeric(aplngKigyoHacchuMailKbn, 1,0)                    '発注ｺﾒﾝﾄﾒｰﾙ受信区分, numeric(1, 0)
    xSql = xSql & "     ,M_取引設定.N価使用区分 = ? "
    Call xParameterList.AddNumeric(aplngKigyoNKaUseKbn, 1,0)                        'N価使用区分, numeric(1, 0)
    xSql = xSql & "     ,M_取引設定.企業営業所設定区分 = ? "
    Call xParameterList.AddNumeric(aplngKigyoKigyoEigyoshoKbn, 1,0)                 '企業営業所設定区分, numeric(1, 0)
    xSql = xSql & "     ,M_取引設定.出荷ﾃﾞｰﾀ自動企業食材CD設定区分 = ? "
    Call xParameterList.AddNumeric(aplngKigyoSyukkaDataAutoSyokuzaiCdKbn, 1,0)      '出荷ﾃﾞｰﾀ自動企業食材CD設定区分, numeric(1, 0)
    xSql = xSql & "     ,M_取引設定.追加配送区分 = ? "
    Call xParameterList.AddNumeric(aplngKigyoTsuikaHaisoKbn, 1,0)                   '追加配送区分, numeric(1, 0)
    xSql = xSql & "     ,M_取引設定.自社表示名称 = ? "
    Call xParameterList.AddVarchar(apstrKigyoMotoName, 50)                          '自社表示名称, varchar(50)
    xSql = xSql & "     ,M_取引設定.企業表示名称 = ? "
    Call xParameterList.AddVarchar(apstrKigyoSakiName, 50)                          '企業表示名称, varchar(50)
    xSql = xSql & "     ,M_取引設定.FCｵｰﾅｰ企業名称表示区分 = ? "
    Call xParameterList.AddNumeric(aplngKigyoSakiFcKbn, 1,0)                        'FCｵｰﾅｰ企業名称表示区分, numeric(1, 0)
    xSql = xSql & "     ,M_取引設定.自社表示区分 = ? "
    Call xParameterList.AddNumeric(aplngKigyoMotoNameDisplayKbn, 1,0)               '自社表示区分, numeric(1, 0)
    xSql = xSql & "     ,M_取引設定.企業表示区分 = ? "
    Call xParameterList.AddNumeric(aplngKigyoSakiNameDisplayKbn, 1,0)               '企業表示区分, numeric(1, 0)
    xSql = xSql & "     ,M_取引設定.自社所在地表示区分 = ? "
    Call xParameterList.AddNumeric(aplngKigyoMotoAddressDisplayKbn, 1,0)            '自社所在地表示区分, numeric(1, 0)
    xSql = xSql & "     ,M_取引設定.企業所在地表示区分 = ? "
    Call xParameterList.AddNumeric(aplngKigyoSakiAddressDisplayKbn, 1,0)            '企業所在地表示区分, numeric(1, 0)
    xSql = xSql & "     ,M_取引設定.自社振込先表示区分 = ? "
    Call xParameterList.AddNumeric(aplngKigyoMotoFurikomiDisplayKbn, 1,0)           '自社振込先表示区分, numeric(1, 0)
    xSql = xSql & "     ,M_取引設定.請求先所在地郵便番号 = ? "
    Call xParameterList.AddVarchar(apstrKigyoSakiZipCode, 8)                        '請求先所在地郵便番号, varchar(8)
    xSql = xSql & "     ,M_取引設定.請求先所在地1 = ? "
    Call xParameterList.AddVarchar(apstrKigyoSakiAddress1, 50)                      '請求先所在地1, varchar(50)
    xSql = xSql & "     ,M_取引設定.請求先所在地2 = ? "
    Call xParameterList.AddVarchar(apstrKigyoSakiAddress2, 50)                      '請求先所在地2, varchar(50)
    xSql = xSql & "     ,M_取引設定.請求元所在地郵便番号 = ? "
    Call xParameterList.AddVarchar(apstrKigyoMotoZipCode, 8)                        '請求元所在地郵便番号, varchar(8)
    xSql = xSql & "     ,M_取引設定.請求元所在地1 = ? "
    Call xParameterList.AddVarchar(apstrKigyoMotoAddress1, 50)                      '請求元所在地1, varchar(50)
    xSql = xSql & "     ,M_取引設定.請求元所在地2 = ? "
    Call xParameterList.AddVarchar(apstrKigyoMotoAddress2, 50)                      '請求元所在地2, varchar(50)
    xSql = xSql & "     ,M_取引設定.請求元電話番号 = ? "
    Call xParameterList.AddVarchar(apstrKigyoMotoTel, 13)                           '請求元電話番号, varchar(13)
    xSql = xSql & "     ,M_取引設定.請求元FAX番号 = ? "
    Call xParameterList.AddVarchar(apstrKigyoMotoFax, 13)                           '請求元FAX番号, varchar(13)
    xSql = xSql & "     ,M_取引設定.請求元取引銀行CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoMotoBankCd, 4,0)                       '請求元取引銀行CD, numeric(4, 0)
    xSql = xSql & "     ,M_取引設定.請求元取引銀行支店CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoMotoBankBranchCd, 4,0)                 '請求元取引銀行支店CD, numeric(4, 0)
    xSql = xSql & "     ,M_取引設定.請求元預金種別 = ? "
    Call xParameterList.AddNumeric(aplngKigyoMotoYokinType, 1,0)                    '請求元預金種別, numeric(1, 0)
    xSql = xSql & "     ,M_取引設定.請求元口座番号 = ? "
    Call xParameterList.AddVarchar(apstrKigyoMotoBankAccountNumber, 7)              '請求元口座番号, varchar(7)
    xSql = xSql & "     ,M_取引設定.請求元口座名 = ? "
    Call xParameterList.AddVarchar(apstrKigyoMotoBankAccountName, 50)               '請求元口座名, varchar(50)
    xSql = xSql & "     ,M_取引設定.営業所指定出力時設定区分 = ? "
    Call xParameterList.AddNumeric(aplngKigyoMotoEigyoshoOutputKbn, 1,0)            '営業所指定出力時設定区分, numeric(1, 0)
    If apintTaxRateKubun = P_CON_KIGYO_SETTING_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_BASE_CONFORM Then
        xSql = xSql & "     ,M_取引設定.消費税率区分 = NULL "
    Else
        xSql = xSql & "     ,M_取引設定.消費税率区分 = ? "
        Call xParameterList.AddNumeric(apintTaxRateKubun, 1,0)                      '消費税率区分, numeric(1, 0)
    End If
    xSql = xSql & "     ,M_取引設定.自社管理コード使用フラグ = ? "
    Call xParameterList.AddNumeric(apintJishaKanriCodeUseKubun, 1,0)                '自社管理コード使用フラグ, numeric(1, 0)

    xSql = xSql & "     ,M_取引設定.ﾕｰｻﾞID = ? "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)                           'ﾕｰｻﾞID, varchar(8)
    xSql = xSql & "     ,M_取引設定.更新日付 = ? "
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)                             '更新日付, varchar(19)
    xSql = xSql & " WHERE "
    xSql = xSql & "     企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)                     '企業CD, numeric(8, 0)
    xSql = xSql & " AND 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)                     '仕入先CD, numeric(8, 0)

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateTorihikiSrtting(kensakuAjax_kigyoSettingUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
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
    
    afUpdateTorihikiSrtting = True
    
End Function

Function afUpdateTable_KigyoShiiresaki()
'************************************************************************
'*  関数名      : Function afUpdateTable_KigyoShiiresaki
'*  機能概要    : M_企業仕入先の更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.3.6 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'*             : Rev 25.4.9 V2A9-937 事業者登録番号出力先 設定仕様の変更（s-1281） by 伊藤
'*             : Rev 25.6.23 V2A9-1118 請求書システムへのマスタ同期対応(支払情報)（s-1368） by 伊藤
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
    xSql = xSql & " [締日] = ?  "
    Call xParameterList.AddNumeric(apintShimebi, 2, 0)                      '締日             , numeric(2, 0)
    xSql = xSql & ",[支払ｻｲﾄ] = ?  "
    Call xParameterList.AddNumeric(apintShiharaiSite, 1, 0)                 '支払ｻｲﾄ          , numeric(1, 0)
    xSql = xSql & ",[支払日] = ?  "
    Call xParameterList.AddNumeric(apintShiharaibi, 2, 0)                   '支払日           , numeric(2, 0)
    xSql = xSql & ",[支払区分] = ?  "
    Call xParameterList.AddNumeric(apintShiharaiKubun, 1, 0)                '支払区分         , numeric(1, 0)
    xSql = xSql & ",[支払方法] = ?  "
    Call xParameterList.AddNumeric(apintShiharaiHouhou, 1, 0)               '支払方法         , numeric(1, 0)
    xSql = xSql & ",[消費税区分] = ?  "
    Call xParameterList.AddNumeric(apintShohizeiKubun, 1, 0)                '消費税区分       , numeric(1, 0)
    xSql = xSql & ",[消費税計算区分] = ?  "
    Call xParameterList.AddNumeric(apintShohizeiKeisanKubun, 1, 0)          '消費税計算区分   , numeric(1, 0)
    xSql = xSql & ",[消費税端数処理区分] = ?  "
    Call xParameterList.AddNumeric(apintShohizeiHasuShoriKubun, 1, 0)       '消費税端数端数処理区分 , numeric(1, 0)
    xSql = xSql & ",[適格請求書発行事業者登録番号出力区分] = ?  "
    Call xParameterList.AddNumeric(aplngInvoiceRegistrationNumberOutputKubun, 1, 0)       '適格請求書発行事業者登録番号出力区分 , numeric(1, 0)
    xSql = xSql & ",[請求システム出力区分] = ? "
    Call xParameterList.AddVarchar(apstrSeikyuSystemSyutsuryokuKubun, 1)    '請求システム出力区分 , varchar(1)
    xSql = xSql & ",[特定項目設定権限区分] = ? "
    Call xParameterList.AddNumeric(apintSetteiKengenKubun, 1, 0)            '特定項目設定権限区分 , numeric(1,0)
    xSql = xSql & ",[ﾕｰｻﾞID] = ?  "
    Call xParameterList.AddVarchar(apstrLogonUserId,8)                      'ﾕｰｻﾞID           , varchar(8)
    xSql = xSql & ",[更新日付] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate,19)                  '更新日時         , varchar(19)

    xSql = xSql & " WHERE   [企業CD] = ? "
    xSql = xSql & "   AND [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)   '企業CD  , numeric(8, 0)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0) '仕入先CD, numeric(8, 0)

    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateTable_KigyoShiiresaki(kensakuAjax_KigyoSettingUpdate.asp)", agstrLogName, agblnDebugMode)
    If xResultCode <> SQL_SUCCESS Then
        Call csInsLog_Param(1,xSql,xParameterList,0)
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

    Call csInsLog_Param(1,xSql,xParameterList,xRcdCount)

    Set xParameterList = Nothing

    afUpdateTable_KigyoShiiresaki = True
End Function

Function afUpdateToSeikyuDB_SeikyuHakkkoKobetsuSettei()
'************************************************************************
'*  関数名      : Function afUpdateToSeikyuDB_SeikyuHakkkoKobetsuSettei()
'*  機能概要    : 請求DBのM_請求書発行個別設定の更新
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 24.3.6 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'*              : Rev 24.12.13 V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by メーダーヴィ
'*              : Rev 25.2.19 V2A9-1126 請求書システムのFC対応(営業所出力パターン追加)（s-1376） by 戸田
'*              : Rev 25.6.23 V2A9-1118 請求書システムへのマスタ同期対応(支払情報)（s-1368） by 伊藤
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
        Call csOutputLogTxt(err.number, "afUpdateToSeikyuDB_SeikyuHakkkoKobetsuSettei(kensakuAjax_KigyoSettingUpdate.asp):DB接続失敗:" & xMessage, "Error","TMFD90")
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
    xSql = xSql & "  AND [階層1CD] = " & aplngLogonShiiresakiCd
    xSql = xSql & "  AND [請求書書式] = 0"
    xSql = xSql & "  AND [受取利用者区分] = 3"
    xSql = xSql & "  AND [受取階層1CD] = " & aplngSelectedKigyoCode

    'UPDATE実行
    xobjConn.execute xSql
    If err <> 0 Then
        'エラー
        xMessage = err.Description
        Call csOutputLogTxt(err.number, "afUpdateToSeikyuDB_SeikyuHakkkoKobetsuSettei(kensakuAjax_KigyoSettingUpdate.asp):" & xMessage & "【SQL】" & xSql, "Error","TMFD90")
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

Function afInsertTorihikiSrtting()
'************************************************************************
'*  関数名      : Function afInsertTorihikiSrtting
'*  機能概要    : M_取引設定の登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 19.3.15 No.18_015 軽減税率対応(s-57) 消費税率区分追加 by 田原
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertTorihikiSrtting = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " INSERT INTO M_取引設定 ("
    xSql = xSql & "      企業CD "
    xSql = xSql & "     ,仕入先CD "
    xSql = xSql & "     ,検品制御区分 "
    xSql = xSql & "     ,自動出荷区分 "
    xSql = xSql & "     ,卸在庫管理使用区分 "
    xSql = xSql & "     ,FTP出荷ﾃﾞｰﾀ更新区分 "
    xSql = xSql & "     ,発注時ｺﾒﾝﾄ使用区分 "
    xSql = xSql & "     ,発注ｺﾒﾝﾄﾒｰﾙ受信区分 "
    xSql = xSql & "     ,N価使用区分 "
    xSql = xSql & "     ,承認ﾒｰﾙ受信区分 "
    xSql = xSql & "     ,企業営業所設定区分 "
    xSql = xSql & "     ,取引終了日 "
    xSql = xSql & "     ,出荷ﾃﾞｰﾀ自動企業食材CD設定区分 "
    xSql = xSql & "     ,追加配送区分 "
    xSql = xSql & "     ,自社表示名称 "
    xSql = xSql & "     ,企業表示名称 "
    xSql = xSql & "     ,FCｵｰﾅｰ企業名称表示区分 "
    xSql = xSql & "     ,自社表示区分 "
    xSql = xSql & "     ,企業表示区分 "
    xSql = xSql & "     ,自社所在地表示区分 "
    xSql = xSql & "     ,企業所在地表示区分 "
    xSql = xSql & "     ,自社振込先表示区分 "
    xSql = xSql & "     ,請求先所在地郵便番号 "
    xSql = xSql & "     ,請求先所在地1 "
    xSql = xSql & "     ,請求先所在地2 "
    xSql = xSql & "     ,請求元所在地郵便番号 "
    xSql = xSql & "     ,請求元所在地1 "
    xSql = xSql & "     ,請求元所在地2 "
    xSql = xSql & "     ,請求元電話番号 "
    xSql = xSql & "     ,請求元FAX番号 "
    xSql = xSql & "     ,請求元取引銀行CD "
    xSql = xSql & "     ,請求元取引銀行支店CD "
    xSql = xSql & "     ,請求元預金種別 "
    xSql = xSql & "     ,請求元口座番号 "
    xSql = xSql & "     ,請求元口座名 "
    xSql = xSql & "     ,営業所指定出力時設定区分 "
    xSql = xSql & "     ,消費税率区分 "
    xSql = xSql & "     ,自社管理コード使用フラグ "
    xSql = xSql & "     ,ﾕｰｻﾞID "
    xSql = xSql & "     ,更新日付 "
    xSql = xSql & " ) VALUES ( "
    xSql = xSql & "      ? "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)                     '企業CD, numeric(8, 0)
    xSql = xSql & "     ,? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)                     '仕入先CD, numeric(8, 0)
    xSql = xSql & "     ,? "
    Call xParameterList.AddNumeric(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF, 1,0)     '検品制御区分, numeric(1, 0)
    xSql = xSql & "     ,? "
    Call xParameterList.AddNumeric(aplngKigyoJidoSyukkaKbn, 1,0)                    '自動出荷区分, numeric(1, 0)
    xSql = xSql & "     ,? "
    Call xParameterList.AddNumeric(aplngKigyoOroshizaikoKbn, 1,0)                   '卸在庫管理使用区分, numeric(1, 0)
    xSql = xSql & "     ,? "
    Call xParameterList.AddNumeric(aplngKigyoFtpDataKbn, 1,0)                       'FTP出荷ﾃﾞｰﾀ更新区分, numeric(1, 0)
    xSql = xSql & "     ,? "
    Call xParameterList.AddNumeric(aplngKigyoHacchuCommentKbn, 1,0)                 '発注時ｺﾒﾝﾄ使用区分, numeric(1, 0)
    xSql = xSql & "     ,? "
    Call xParameterList.AddNumeric(aplngKigyoHacchuMailKbn, 1,0)                    '発注ｺﾒﾝﾄﾒｰﾙ受信区分, numeric(1, 0)

    xSql = xSql & "     ,? "
    Call xParameterList.AddNumeric(aplngKigyoNKaUseKbn, 1,0)                        'N価使用区分, numeric(1, 0)
    xSql = xSql & "     ,? "
    Call xParameterList.AddNumeric(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF, 1,0)     '承認ﾒｰﾙ受信区分, numeric(1, 0)
    xSql = xSql & "     ,? "
    Call xParameterList.AddNumeric(aplngKigyoKigyoEigyoshoKbn, 1,0)                 '企業営業所設定区分, numeric(1, 0)
    xSql = xSql & "     ,'' "
    xSql = xSql & "     ,? "
    Call xParameterList.AddNumeric(aplngKigyoSyukkaDataAutoSyokuzaiCdKbn, 1,0)      '出荷ﾃﾞｰﾀ自動企業食材CD設定区分, numeric(1, 0)
    xSql = xSql & "     ,? "
    Call xParameterList.AddNumeric(aplngKigyoTsuikaHaisoKbn, 1,0)                   '追加配送区分, numeric(1, 0)
    xSql = xSql & "     ,? "
    Call xParameterList.AddVarchar(apstrKigyoMotoName, 50)                          '自社表示名称, varchar(50)
    xSql = xSql & "     ,? "
    Call xParameterList.AddVarchar(apstrKigyoSakiName, 50)                          '企業表示名称, varchar(50)
    xSql = xSql & "     ,? "
    Call xParameterList.AddNumeric(aplngKigyoSakiFcKbn, 1,0)                        'FCｵｰﾅｰ企業名称表示区分, numeric(1, 0)
    xSql = xSql & "     ,? "
    Call xParameterList.AddNumeric(aplngKigyoMotoNameDisplayKbn, 1,0)               '自社表示区分, numeric(1, 0)
    xSql = xSql & "     ,? "
    Call xParameterList.AddNumeric(aplngKigyoSakiNameDisplayKbn, 1,0)               '企業表示区分, numeric(1, 0)
    xSql = xSql & "     ,? "
    Call xParameterList.AddNumeric(aplngKigyoMotoAddressDisplayKbn, 1,0)            '自社所在地表示区分, numeric(1, 0)
    xSql = xSql & "     ,? "
    Call xParameterList.AddNumeric(aplngKigyoSakiAddressDisplayKbn, 1,0)            '企業所在地表示区分, numeric(1, 0)
    xSql = xSql & "     ,? "
    Call xParameterList.AddNumeric(aplngKigyoMotoFurikomiDisplayKbn, 1,0)           '自社振込先表示区分, numeric(1, 0)
    xSql = xSql & "     ,? "
    Call xParameterList.AddVarchar(apstrKigyoSakiZipCode, 8)                        '請求先所在地郵便番号, varchar(8)
    xSql = xSql & "     ,? "
    Call xParameterList.AddVarchar(apstrKigyoSakiAddress1, 50)                      '請求先所在地1, varchar(50)
    xSql = xSql & "     ,? "
    Call xParameterList.AddVarchar(apstrKigyoSakiAddress2, 50)                      '請求先所在地2, varchar(50)
    xSql = xSql & "     ,? "
    Call xParameterList.AddVarchar(apstrKigyoMotoZipCode, 8)                        '請求元所在地郵便番号, varchar(8)
    xSql = xSql & "     ,? "
    Call xParameterList.AddVarchar(apstrKigyoMotoAddress1, 50)                      '請求元所在地1, varchar(50)
    xSql = xSql & "     ,? "
    Call xParameterList.AddVarchar(apstrKigyoMotoAddress2, 50)                      '請求元所在地2, varchar(50)
    xSql = xSql & "     ,? "
    Call xParameterList.AddVarchar(apstrKigyoMotoTel, 13)                           '請求元電話番号, varchar(13)
    xSql = xSql & "     ,? "
    Call xParameterList.AddVarchar(apstrKigyoMotoFax, 13)                           '請求元FAX番号, varchar(13)
    xSql = xSql & "     ,? "
    Call xParameterList.AddNumeric(aplngKigyoMotoBankCd, 4,0)                       '請求元取引銀行CD, numeric(4, 0)
    xSql = xSql & "     ,? "
    Call xParameterList.AddNumeric(aplngKigyoMotoBankBranchCd, 4,0)                 '請求元取引銀行支店CD, numeric(4, 0)
    xSql = xSql & "     ,? "
    Call xParameterList.AddNumeric(aplngKigyoMotoYokinType, 1,0)                    '請求元預金種別, numeric(1, 0)
    xSql = xSql & "     ,? "
    Call xParameterList.AddVarchar(apstrKigyoMotoBankAccountNumber, 7)              '請求元口座番号, varchar(7)
    xSql = xSql & "     ,? "
    Call xParameterList.AddVarchar(apstrKigyoMotoBankAccountName, 50)               '請求元口座名, varchar(50)
    xSql = xSql & "     ,? "
    Call xParameterList.AddNumeric(aplngKigyoMotoEigyoshoOutputKbn, 1,0)            '営業所指定出力時設定区分, numeric(1, 0)
    If apintTaxRateKubun = P_CON_KIGYO_SETTING_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_BASE_CONFORM Then
        xSql = xSql & "     ,NULL "
    Else
        xSql = xSql & "     ,? "
        Call xParameterList.AddNumeric(apintTaxRateKubun, 1,0)                      '消費税率区分, numeric(1, 0)        
    End If
    xSql = xSql & "     ,? "
    Call xParameterList.AddNumeric(apintJishaKanriCodeUseKubun, 1,0)                '自社管理コード使用区分, numeric(1, 0)
    xSql = xSql & "     ,? "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)                           'ﾕｰｻﾞID, varchar(8)
    xSql = xSql & "     ,? "
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)                             '更新日付, varchar(19)
    xSql = xSql & " ) "

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTorihikiSrtting(kensakuAjax_kigyoSettingUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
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
    
    afInsertTorihikiSrtting = True
    
End Function

Function afValidate_Exist_UpdateOtherUser()
'************************************************************************
'*  関数名      : Function afValidate_Exist_UpdateOtherUser
'*  機能概要    : 他ユーザにより更新が行われていないかをチェック
'*  引数        : 無し
'*  戻り値      : True:更新なし(OK)、False:更新ありor何らかの異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afValidate_Exist_UpdateOtherUser = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "     *  "
    xSql = xSql & " FROM "
    xSql = xSql & "     M_取引設定 WITH(NOLOCK) "
    xSql = xSql & " WHERE  "
    xSql = xSql & "     企業CD = ?  "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)         '企業CD, numeric(8, 0)
    xSql = xSql & " AND 仕入先CD = ?  "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)         '仕入先CD, numeric(8, 0)
    xSql = xSql & " AND 更新日付 >= ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)             '更新日付, varchar(19)
    xSql = xSql & " AND ﾕｰｻﾞID <> ?"
    Call xParameterList.AddVarchar(Session("LogonID"), 8)                           'ﾕｰｻﾞID, varchar(8)

    Set xDBResult = cfIsExistData(xSql, xParameterList, "afValidate_Exist_UpdateOtherUser(kensakuAjax_kigyoSettingUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '他ユーザー更新済み
        aplngResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
    Case SQL_DATA_NONE
        'OK
        afValidate_Exist_UpdateOtherUser = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afGetTorihikiKigyoData()
'************************************************************************
'*  関数名      : Function afGetTorihikiKigyoData
'*  機能概要    : 既存のM_取引設定の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetTorihikiKigyoData = False
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & " 	 企業CD "
    xSql = xSql & " FROM "
    xSql = xSql & "     M_取引設定(NOLOCK) "
    xSql = xSql & " WHERE  "
    xSql = xSql & "     企業CD = ?  "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)         '企業CD, numeric(8, 0)
    xSql = xSql & " AND 仕入先CD = ?  "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)         '仕入先CD, numeric(8, 0)

    
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetTorihikiKigyoData(kensakuAjax_kigyoSettingUpdate.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
        aplngExistsSelectedKigyoRecord = P_CON_KIGYO_SETTING_DATA_EXIST
    Case SQL_DATA_NONE
        aplngExistsSelectedKigyoRecord = P_CON_KIGYO_SETTING_DATA_NOT_EXIST
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetTorihikiKigyoData = True
    
End Function

Function afValidate_ExecuteMode()
'************************************************************************
'*  関数名      : Function afValidate_ExecuteMode
'*  機能概要    : 処理モードのチェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 画面：設定なし＆トランザクション内：設定あり->他ユーザー更新（エラー）
'*              : 画面：設定なし＆トランザクション内：設定なし->新規登録
'*              : 画面：設定あり＆トランザクション内：設定あり->更新
'*              : 画面：設定あり＆トランザクション内：設定なし->他ユーザー削除（エラー）
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    afValidate_ExecuteMode = False

    IF aplngExistsSelectedKigyoRecord = P_CON_KIGYO_SETTING_DATA_NOT_EXIST THEN
        IF aplngExistsSelectedKigyoSetting = P_CON_KIGYO_SETTING_DATA_EXIST THEN
            aplngResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
            Exit Function
        ELSE
            aplngKigyoExecuteMode = P_CON_KIGYO_SETTING_INSERT
        END IF
        
    ELSEIF aplngExistsSelectedKigyoRecord = P_CON_KIGYO_SETTING_DATA_EXIST THEN
        IF aplngExistsSelectedKigyoSetting = P_CON_KIGYO_SETTING_DATA_EXIST THEN
            aplngKigyoExecuteMode = P_CON_KIGYO_SETTING_UPDATE
        ELSE
            aplngResultCode = P_CON_RESULT_CODE_OTHER_DEL
            Exit Function
        END IF

    END IF
   
    afValidate_ExecuteMode = True
    
End Function


Function afUpdateShiiresakiEigyosho()
'************************************************************************
'*  関数名      : Function afUpdateShiiresakiEigyosho
'*  機能概要    : M_仕入先営業所テーブルの更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateShiiresakiEigyosho = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE M_仕入先営業所 SET"
    xSql = xSql & " M_仕入先営業所.営業所名称 = WM_取引設定_営業所情報.営業所名称 "
    xSql = xSql & ",M_仕入先営業所.営業所略称 = WM_取引設定_営業所情報.営業所略称 "
    xSql = xSql & ",M_仕入先営業所.所在地郵便番号 = WM_取引設定_営業所情報.所在地郵便番号 "
    xSql = xSql & ",M_仕入先営業所.所在地1 = WM_取引設定_営業所情報.所在地1 "
    xSql = xSql & ",M_仕入先営業所.所在地2 = WM_取引設定_営業所情報.所在地2 "
    xSql = xSql & ",M_仕入先営業所.電話番号 = WM_取引設定_営業所情報.電話番号 "
    xSql = xSql & ",M_仕入先営業所.FAX番号 = WM_取引設定_営業所情報.FAX番号 "
    xSql = xSql & ",M_仕入先営業所.ﾕｰｻﾞID = ? "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID, varchar(8)
    xSql = xSql & ",M_仕入先営業所.更新日付 = ? "
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付, varchar(19)
    xSql = xSql & "FROM M_仕入先営業所 "
    xSql = xSql & "INNER JOIN WM_取引設定_営業所情報 "
    xSql = xSql & "ON "
    xSql = xSql & "M_仕入先営業所.営業所CD = WM_取引設定_営業所情報.営業所CD "
    xSql = xSql & "AND M_仕入先営業所.仕入先CD = WM_取引設定_営業所情報.仕入先CD "
    xSql = xSql & "AND WM_取引設定_営業所情報.企業CD = 0 "
    xSql = xSql & "AND WM_取引設定_営業所情報.SESSIONID = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    xSql = xSql & "AND WM_取引設定_営業所情報.作成日時 = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    xSql = xSql & "AND WM_取引設定_営業所情報.サーバー名 = ? "
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    xSql = xSql & "WHERE "
    xSql = xSql & "M_仕入先営業所.仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateShiiresakiEigyosho(kensakuAjax_baseSettingUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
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
    
    afUpdateShiiresakiEigyosho = True
    
End Function

Function afDeleteTorihikiSrttingEigyosho()
'************************************************************************
'*  関数名      : Function afDeleteTorihikiSrttingEigyosho
'*  機能概要    : M_取引設定_営業所情報の削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteTorihikiSrttingEigyosho = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM M_取引設定_営業所情報 "
    xSql = xSql & " WHERE 営業所CD IN ( "
    xSql = xSql & "     SELECT 営業所CD "
    xSql = xSql & "     FROM WM_取引設定_営業所情報_一時保存 "
    xSql = xSql & "     WHERE WM_取引設定_営業所情報_一時保存.企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    xSql = xSql & "     AND WM_取引設定_営業所情報_一時保存.仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)
    xSql = xSql & "     AND WM_取引設定_営業所情報_一時保存.SESSIONID = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    xSql = xSql & "     AND WM_取引設定_営業所情報_一時保存.作成日時 = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    xSql = xSql & "     AND WM_取引設定_営業所情報_一時保存.サーバー名 = ? "
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    xSql = xSql & " ) "
    xSql = xSql & " AND 企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    xSql = xSql & " AND 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTorihikiSrttingEigyosho(kensakuAjax_kigyoSettingUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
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
    
    afDeleteTorihikiSrttingEigyosho = True
    
End Function

Function afInsertTorihikiSrttingEigyosho()
'************************************************************************
'*  関数名      : Function afInsertTorihikiSrttingEigyosho
'*  機能概要    : M_取引設定_営業所情報の登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertTorihikiSrttingEigyosho = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO M_取引設定_営業所情報 ("
    xSql = xSql & "      企業CD "
    xSql = xSql & "     ,仕入先CD "
    xSql = xSql & "     ,営業所CD "
    xSql = xSql & "     ,営業所名称 "
    xSql = xSql & "     ,所在地郵便番号 "
    xSql = xSql & "     ,所在地1 "
    xSql = xSql & "     ,所在地2 "
    xSql = xSql & "     ,電話番号 "
    xSql = xSql & "     ,FAX番号 "
    xSql = xSql & "     ,取引銀行CD "
    xSql = xSql & "     ,取引銀行支店CD "
    xSql = xSql & "     ,預金種別 "
    xSql = xSql & "     ,口座番号 "
    xSql = xSql & "     ,口座名 "
    xSql = xSql & "     ,ﾕｰｻﾞID "
    xSql = xSql & "     ,更新日付 "
    xSql = xSql & " )  "
    xSql = xSql & " SELECT "
    xSql = xSql & "     ? AS 企業CD "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    xSql = xSql & "     ,? AS 仕入先CD "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)
    xSql = xSql & "     ,WM_取引設定_営業所情報_一時保存.営業所CD AS 営業所CD "
    xSql = xSql & "     ,WM_取引設定_営業所情報_一時保存.営業所名称 AS 営業所名称 "
    xSql = xSql & "     ,WM_取引設定_営業所情報_一時保存.所在地郵便番号 AS 所在地郵便番号 "
    xSql = xSql & "     ,WM_取引設定_営業所情報_一時保存.所在地1 AS 所在地1 "
    xSql = xSql & "     ,WM_取引設定_営業所情報_一時保存.所在地2 AS 所在地2 "
    xSql = xSql & "     ,WM_取引設定_営業所情報_一時保存.電話番号 AS 電話番号 "
    xSql = xSql & "     ,WM_取引設定_営業所情報_一時保存.FAX番号 AS FAX番号 "
    xSql = xSql & "     ,WM_取引設定_営業所情報_一時保存.取引銀行CD AS 取引銀行CD "
    xSql = xSql & "     ,WM_取引設定_営業所情報_一時保存.取引銀行支店CD AS 取引銀行支店CD "
    xSql = xSql & "     ,WM_取引設定_営業所情報_一時保存.預金種別 AS 預金種別 "
    xSql = xSql & "     ,WM_取引設定_営業所情報_一時保存.口座番号 AS 口座番号 "
    xSql = xSql & "     ,WM_取引設定_営業所情報_一時保存.口座名 AS 口座名 "
    xSql = xSql & "     ,? AS ﾕｰｻﾞID "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)           'ﾕｰｻﾞID, varchar(8)
    xSql = xSql & "     ,? AS 更新日付 "
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)             '更新日付, varchar(19)
    xSql = xSql & " FROM WM_取引設定_営業所情報_一時保存 "
    xSql = xSql & " WHERE WM_取引設定_営業所情報_一時保存.企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    xSql = xSql & " AND WM_取引設定_営業所情報_一時保存.仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)
    xSql = xSql & " AND WM_取引設定_営業所情報_一時保存.SESSIONID = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    xSql = xSql & " AND WM_取引設定_営業所情報_一時保存.作成日時 = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    xSql = xSql & " AND WM_取引設定_営業所情報_一時保存.サーバー名 = ? "
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    xSql = xSql & " AND WM_取引設定_営業所情報_一時保存.更新対象ﾌﾗｸﾞ = 1 "

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTorihikiSrttingEigyosho(kensakuAjax_kigyoSettingUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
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
    
    afInsertTorihikiSrttingEigyosho = True
    
End Function

Function afGetWork_FTPEigyoshoCheckAll()
'************************************************************************
'*  関数名      : Function afGetWork_FTPEigyoshoCheckAll
'*  機能概要    : 一時保存ワークテーブルの「全ての営業所」チェックの有無かを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xQueryResult
    
    afGetWork_FTPEigyoshoCheckAll = False

    Set xParameterList = New ParameterList
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "      1 "
    xSql = xSql & " FROM "
    xSql = xSql & "     WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存 WITH(NOLOCK) "
    xSql = xSql & " WHERE "
    xSql = xSql & "     SESSIONID = ? "
    xSql = xSql & " AND サーバー名 = ? "
    xSql = xSql & " AND 作成日時 = ? "
    xSql = xSql & " AND 仕入先CD = ? "
    xSql = xSql & " AND 企業CD = ? "
    xSql = xSql & " AND 営業所CD = 9999 "
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWork_FTPEigyoshoCheckAll(kensakuLoad_eigyoshoMeisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        xQueryResult = CLng(xDBResult.FirstData)
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    ' 一時保存データの有無でﾌﾗｸﾞ判断
    IF xQueryResult = 1 Then
        aplngEigyoshoCheckAll = 1
    ELSE 
        aplngEigyoshoCheckAll = 0
    End if

    afGetWork_FTPEigyoshoCheckAll = True
    
End Function

Function afDeleteFTPEigyosho()
'************************************************************************
'*  関数名      : Function afDeleteFTPEigyosho
'*  機能概要    : M_FTP出荷ﾃﾞｰﾀ営業所設定の削除（全ての営業所チェックなし）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteFTPEigyosho = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM M_FTP出荷ﾃﾞｰﾀ更新営業所設定 "
    xSql = xSql & " WHERE "
    xSql = xSql & "     (営業所CD IN ( "
    xSql = xSql & "     SELECT 営業所CD "
    xSql = xSql & "     FROM WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存 "
    xSql = xSql & "     WHERE WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    xSql = xSql & "     AND WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)
    xSql = xSql & "     AND WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.SESSIONID = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    xSql = xSql & "     AND WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.作成日時 = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    xSql = xSql & "     AND WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.サーバー名 = ? "
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    xSql = xSql & " ) "
    xSql = xSql & " OR 営業所CD = 9999 ) "
    xSql = xSql & " AND 企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    xSql = xSql & " AND 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteFTPEigyosho(kensakuAjax_kigyoSettingUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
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
    
    afDeleteFTPEigyosho = True
    
End Function

Function afDeleteFTPEigyoshoAll()
'************************************************************************
'*  関数名      : Function afDeleteFTPEigyoshoAll
'*  機能概要    : M_FTP出荷ﾃﾞｰﾀ営業所設定の削除（全ての営業所チェックあり）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteFTPEigyoshoAll = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM M_FTP出荷ﾃﾞｰﾀ更新営業所設定 "
    xSql = xSql & " WHERE "
    xSql = xSql & "     企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    xSql = xSql & " AND 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteFTPEigyoshoAll(kensakuAjax_kigyoSettingUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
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
    
    afDeleteFTPEigyoshoAll = True
    
End Function

Function afInsertFTPEigyosho()
'************************************************************************
'*  関数名      : Function afInsertFTPEigyosho
'*  機能概要    : M_FTP出荷ﾃﾞｰﾀ営業所設定の登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertFTPEigyosho = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO M_FTP出荷ﾃﾞｰﾀ更新営業所設定 ("
    xSql = xSql & "      企業CD "
    xSql = xSql & "     ,仕入先CD "
    xSql = xSql & "     ,営業所CD "
    xSql = xSql & "     ,ﾕｰｻﾞID "
    xSql = xSql & "     ,更新日付 "
    xSql = xSql & " )  "
    xSql = xSql & " SELECT "
    xSql = xSql & "     ? AS 企業CD "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    xSql = xSql & "     ,? AS 仕入先CD "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)
    xSql = xSql & "     ,WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.営業所CD AS 営業所CD "
    xSql = xSql & "     ,? AS ﾕｰｻﾞID "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)           'ﾕｰｻﾞID, varchar(8)
    xSql = xSql & "     ,? AS 更新日付 "
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)             '更新日付, varchar(19)
    xSql = xSql & " FROM WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存 "
    xSql = xSql & " WHERE WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.企業CD = ? "
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    xSql = xSql & " AND WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)
    xSql = xSql & " AND WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.SESSIONID = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    xSql = xSql & " AND WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.作成日時 = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    xSql = xSql & " AND WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.サーバー名 = ? "
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    xSql = xSql & " AND WM_取引設定_FTP出荷ﾃﾞｰﾀ営業所設定_一時保存.選択ﾌﾗｸﾞ = 1 "

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertFTPEigyosho(kensakuAjax_kigyoSettingUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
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
    
    afInsertFTPEigyosho = True
    
End Function

Function afUpdateJishaKanriCode()
'************************************************************************
'*  関数名    : function afUpdateJishaKanriCode
'*  機能概要  : [M_仕入先自社管理コード]登録・更新・削除処理
'*  引数      : 無し
'*  戻り値    : True:正常時、False:異常時 
'*  備考      : 
'*  更新履歴  : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xCnt
    Dim xResultCode

    afUpdateJishaKanriCode = False

    '-----------------------------------------------------------------------------
    ' 今回ワークテーブルから反映するレコードの事前削除
    '-----------------------------------------------------------------------------

    'SQL文生成
    Set xParameterList = New ParameterList    
    xSql = ""
    xSql = xSql & "DELETE FROM [M_仕入先自社管理コード] "
    xSql = xSql & "WHERE [M_仕入先自社管理コード].[仕入先CD] = ? "
    xSql = xSql & "  AND [M_仕入先自社管理コード].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    xSql = xSql & "  AND EXISTS ( "
    xSql = xSql & "      SELECT * "
    xSql = xSql & "      FROM [WM_仕入先自社管理コード] WITH (NOLOCK) "
    xSql = xSql & "      WHERE [WM_仕入先自社管理コード].[作成日時] = ? "
    xSql = xSql & "        AND [WM_仕入先自社管理コード].[SESSIONID] = ? "
    xSql = xSql & "        AND [WM_仕入先自社管理コード].[サーバー名] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    xSql = xSql & "        AND [WM_仕入先自社管理コード].[一時保存ﾌﾗｸﾞ] = 1 "
    xSql = xSql & "        AND [WM_仕入先自社管理コード].[仕入先CD] = [M_仕入先自社管理コード].[仕入先CD] "
    xSql = xSql & "        AND [WM_仕入先自社管理コード].[企業CD] = [M_仕入先自社管理コード].[企業CD] "
    xSql = xSql & "        AND [WM_仕入先自社管理コード].[店舗CD] = [M_仕入先自社管理コード].[店舗CD] "
    xSql = xSql & "        AND [WM_仕入先自社管理コード].[部門CD] = [M_仕入先自社管理コード].[部門CD] "
    xSql = xSql & "  ) "

    'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afUpdateJishaKanriCode(kensakuAjax_kigyoSettingUpdate.asp):登録・更新対象レコードの事前削除", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select

    Set xParameterList = Nothing

    '---------------------------------------------------------------
    ' M_仕入先自社管理コードに一時保存していたワークデータを反映する
    '---------------------------------------------------------------
    
    'SQL文生成
    Set xParameterList = New ParameterList    
    xSql = ""
    xSql = xSql & "MERGE "
    xSql = xSql & "INTO [M_仕入先自社管理コード] AS [MAIN] "
    xSql = xSql & "    USING ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            [仕入先CD] "
    xSql = xSql & "            , [企業CD] "
    xSql = xSql & "            , [店舗CD] "
    xSql = xSql & "            , [部門CD] "
    xSql = xSql & "            , CAST([自社管理CD] AS NUMERIC) AS [自社管理CD] "
    xSql = xSql & "        FROM "
    xSql = xSql & "            [WM_仕入先自社管理コード] WITH (NOLOCK) "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            [作成日時] = ? "
    xSql = xSql & "            AND [SESSIONID] = ? "
    xSql = xSql & "            AND [サーバー名] = ? "
    xSql = xSql & "            AND [仕入先CD] = ? "
    xSql = xSql & "            AND [企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)
    xSql = xSql & "            AND [一時保存ﾌﾗｸﾞ] = 1 "
    xSql = xSql & "            AND [自社管理CD] <> '' "
    xSql = xSql & "    ) AS [SUB] "
    xSql = xSql & "        ON ( "
    xSql = xSql & "            [SUB].[仕入先CD] = [MAIN].[仕入先CD] "
    xSql = xSql & "            AND [SUB].[企業CD] = [MAIN].[企業CD] "
    xSql = xSql & "            AND [SUB].[店舗CD] = [MAIN].[店舗CD] "
    xSql = xSql & "            AND [SUB].[部門CD] = [MAIN].[部門CD] "
    xSql = xSql & "        ) WHEN MATCHED THEN UPDATE "
    xSql = xSql & "SET "
    xSql = xSql & "    [自社管理CD] = [SUB].[自社管理CD] "
    xSql = xSql & "    , [ﾕｰｻﾞID] = ? "
    xSql = xSql & "    , [更新日付] = ? WHEN NOT MATCHED THEN "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)  'ﾕｰｻﾞID varchar(8)
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)    '更新日付, varchar(19)
    xSql = xSql & "INSERT ( "
    xSql = xSql & "    [仕入先CD] "
    xSql = xSql & "    , [企業CD] "
    xSql = xSql & "    , [店舗CD] "
    xSql = xSql & "    , [部門CD] "
    xSql = xSql & "    , [自社管理CD] "
    xSql = xSql & "    , [ﾕｰｻﾞID] "
    xSql = xSql & "    , [更新日付] "
    xSql = xSql & ") "
    xSql = xSql & "VALUES ( "
    xSql = xSql & "    [SUB].[仕入先CD] "
    xSql = xSql & "    , [SUB].[企業CD] "
    xSql = xSql & "    , [SUB].[店舗CD] "
    xSql = xSql & "    , [SUB].[部門CD] "
    xSql = xSql & "    , [SUB].[自社管理CD] "
    xSql = xSql & "    , ? "   
    xSql = xSql & "    , ? "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)  'ﾕｰｻﾞID varchar(8)
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)    '更新日付, varchar(19)
    xSql = xSql & "); "

    'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afUpdateJishaKanriCode(kensakuAjax_kigyoSettingUpdate.asp):ワークデータの反映", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select

    Set xParameterList = Nothing

    '--------------------------------
    ' ワークテーブルのレコードを削除
    '--------------------------------

    'SQL文生成
    Set xParameterList = New ParameterList    
    xSql = ""
    xSql = xSql & "DELETE FROM [WM_仕入先自社管理コード] "
    xSql = xSql & "WHERE [作成日時] = ? "
    xSql = xSql & "  AND [SESSIONID] = ? "
    xSql = xSql & "  AND [サーバー名] = ? "
    xSql = xSql & "  AND [仕入先CD] = ? "
    xSql = xSql & "  AND [企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)

    'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afUpdateJishaKanriCode(kensakuAjax_kigyoSettingUpdate.asp):ワークデータの削除", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    '正常終了
    afUpdateJishaKanriCode = True
    
End Function

Function afDeleteJishaKanriCode()
'************************************************************************
'*  関数名    : function afDeleteJishaKanriCode
'*  機能概要  : [M_仕入先自社管理コード]の削除処理
'*  引数      : 無し
'*  戻り値    : True:正常時、False:異常時 
'*  備考      : 自社管理コード使用区分が使用しないに更新される場合に実施する
'*  更新履歴  : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xCnt
    Dim xResultCode

    afDeleteJishaKanriCode = False

    'SQL文生成
    Set xParameterList = New ParameterList    
    xSql = ""
    xSql = xSql & "DELETE FROM [M_仕入先自社管理コード] "
    xSql = xSql & "WHERE [M_仕入先自社管理コード].[仕入先CD] = ? "
    xSql = xSql & "  AND [M_仕入先自社管理コード].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)

    'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afDeleteJishaKanriCode(kensakuAjax_kigyoSettingUpdate.asp):マスタデータの削除", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select

    Set xParameterList = Nothing

    '--------------------------------
    ' ワークテーブルのレコードを削除
    '--------------------------------

    'SQL文生成
    Set xParameterList = New ParameterList    
    xSql = ""
    xSql = xSql & "DELETE FROM [WM_仕入先自社管理コード] "
    xSql = xSql & "WHERE [作成日時] = ? "
    xSql = xSql & "  AND [SESSIONID] = ? "
    xSql = xSql & "  AND [サーバー名] = ? "
    xSql = xSql & "  AND [仕入先CD] = ? "
    xSql = xSql & "  AND [企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)     '仕入先CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngSelectedKigyoCode, 8,0)     '企業CD, numeric(8, 0)

    'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afDeleteJishaKanriCode(kensakuAjax_kigyoSettingUpdate.asp):ワークデータの削除", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select

    Set xParameterList = Nothing

    afDeleteJishaKanriCode = True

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
    xSql = xSql & " FROM [M_お客様更新情報送信先]"
    
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xResultData, "afGetKigyoShiiresakiInfoList(kensakuAjax_registLayer.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        If xResultData = "" Then 
            Exit Function
        End If
    Case SQL_DATA_NONE
        Exit Function
    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Function
    End Select
	
    'メッセージ内容
	xMessageTbl(0) = "【ASPIT】お客様情報更新のお知らせ"
	xMessageTbl(1) = "以下企業仕入先間で特定項目設定権限区分が変更されました。"
    If apintSetteiKengenKubun_BeforeChange < apintSetteiKengenKubun Then
        '企業 → 仕入先へ変更した場合
        xMessageTbl(2) = "設定権限：企業  " & apstrKigyoName_mail & "（" & aplngSelectedKigyoCode & "） → 仕入先  " & Session("wk_ComName") & "（" & aplngLogonShiiresakiCd & "）"
    Else
        '仕入先 → 企業へ変更した場合
        xMessageTbl(2) = "設定権限：仕入先  " & Session("wk_ComName") & "（" & aplngLogonShiiresakiCd & "） → 企業  " & apstrKigyoName_mail & "（" & aplngSelectedKigyoCode & "）"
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
		xSql = xSql & ",'tmfd90'"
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
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTable_Mail(kensakuAjax_kigyoSettingUpdate.asp)")
    If xDBResult.Code <> SQL_SUCCESS Then
        Call csInsLog_Param(1,xSql,xParameterList,0)
        aplngResultCode = cfIIf(xDBResult.IsSystemRetryPossible(), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Call csInsLog_Param(1,xSql,xParameterList,xDBResult.RecordCnt)

    Set xParameterList = Nothing
	
	afInsertTable_Mail = True
    
End Function

Sub asCreateJSON()
'************************************************************************
'*  関数名      : Sub asCreateJSON()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"更新が終了しました。"
        xMessage = MSG_INF003
    Case G_CON_RESULT_CODE_UPDATED_OTHER
        '"他ユーザからの更新があったため更新できませんでした。<br />検索処理から再度行ってください。"
        xMessage = MSG_ERR052
    Case P_CON_RESULT_CODE_OTHER_DEL
        '"他ユーザにより削除されました。<br />検索処理から再度行ってください。"
        xMessage = MSG_ERR052
    Case Else
        'エラーメッセージ
        xMessage = afGetMessage(aplngResultCode)
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"    : <% cwStr(aplngResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
}
<%
End Sub
%>

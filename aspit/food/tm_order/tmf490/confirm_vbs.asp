<!-- confirm_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■定数宣言
	Const X_CON_TABLE_KIGYOSHOKUZAI         = 1
	Const X_CON_TABLE_SHOKUZAI_TENPOTANKA   = 2
	Const X_CON_TABLE_SHOKUZAI_CHIKUTANKA   = 3
	
	
	
	'■変数宣言
	Dim apstrKigyoShokuzaiCd_Confirm
	Dim apstrConfirmMessage
	Dim apblnExistKigyoShiiresakiFlg        'M_企業仕入先の存在ﾌﾗｸﾞ
	Dim apintKigyoDataKoushinFlg            '企業データ更新ﾌﾗｸﾞ(gmf210のagintFlg)
	Dim apblnAutoApproveFlg                 '自動承認を行うかどうか
	Dim apblnExistShiiresakiHaisouPattern   '仕入先配送ﾊﾟﾀｰﾝの存在ﾌﾗｸﾞ
	Dim apblnExistKigyoShokuzai             'M_企業食材存在ﾌﾗｸﾞ（更新の自動承認時に使用）

	Dim apintConfirm_ErrCd
	Dim apblnShowCommandButton

	Dim aparrShiireTbl          '発注締前のデータ格納配列
	Dim apstrFailedKigyoShokuzaiCd
	Dim apintErrorCode_FromResultMessage    'データベース更新前のDBチェックからの引継ぎエラーコード
	
	Dim apstrCurrentDateTime            '現在日時
	
	apstrFailedKigyoShokuzaiCd = ""
	apintErrorCode_FromResultMessage = 0

Sub asInitialize_Confirm_FromResultMessage(vErrorCd)
    'vErrorCd : 引継エラーコード
	apstrFailedKigyoShokuzaiCd = apstrKigyoShokuzaiCd
	apintErrorCode_FromResultMessage = vErrorCd
	Call csOutputLogDebug(apintErrorCode_FromResultMessage, apstrFailedKigyoShokuzaiCd, apblnConst_DebugMode)
	Call asInitialize_Confirm()
End Sub

Sub asInitialize_Confirm()
'************************************************************************
'*  関数名      : Sub asInitialize_Confirm()
'*  機能概要    : 確認画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*  　　　　    : Rev 14.06.10  項目「温度帯」追加
'*  　　　　    :               企業食材マスタ存在時でも自動承認処理を行う by 江崎
'*              : Rev 15.11.30  共通セレクト項目の値が空の場合、エラーとなるように対応 by 森川
'*  			: Rev 16.5.23   No.16_007 ホンダ開発 by 佐藤
'************************************************************************
    Dim xstrText   '共通セレクトの空白チェックﾛｸﾞ用

	
	'▼登録画面から遷移した場合
	'*--データベース更新前のデータチェックから遷移した場合は値取得の必要はない
	If apintErrorCode_FromResultMessage = 0 Then
	    '--------------------------------------------------
	    '【TMF490】前画面からの引継値を取得
	    '--------------------------------------------------
	    aplngShokuzaiId			 = cfRequestToCLng("hidShokuzaiId", 0)
	    apintReadOnly			 = cfRequestToCLng("hidReadOnly", 0)
	    apintOpenKbn             = cfRequestToCLng("hidOpenKbn", P_CON_OPEN_KBN_SHINKI)
	    apstrCommandName         = cfNullToDefault(cfRequestToCStr("hidCommandName"), "")
	    apblnShowCommandButton   = False
    	
	    apintTorokuIrai_Flg			 = cfRequestToCLng("hidTorokuIrai_Flg", P_CON_OPEN_KBN_TOROKUIRAI_MITSUMORI)
	    apstrNewTankaBeginDate_Edit  = cfNullToDefault(cfRequestToCStr("hidNewTankaBeginDate_Edit"), "")


    	apstrCurrentDateTime = cfSetDatetime()
    	
	    '--------------------------------------------------
	    '【TMF490】食材データを取得(前画面の入力値)
	    '--------------------------------------------------
	    Call asInitializeParametersByHid()
        
        '共通セレクト項目の空白チェック
        '大分類セレクト
        If cfRequestToCStr("selDaiBunruiCd") = "" Then
            xstrText = "asInitialize_Confirm(confirm_vbs.asp):" _
                       & "食材ID：" & aplngShokuzaiId & " 大分類CDが空白です。" & err.Description _
                       & " selDaiBunruiCd=" & cfRequestToCStr("selDaiBunruiCd") _
                       & " selChuBunruiCd=" & cfRequestToCStr("selChuBunruiCd") _
                       & " selHaisouPatternCd=" & cfRequestToCStr("selHaisouPatternCd")
            Call csOutputLogTxt(err.number, xstrText, "Error", apstrLogName)
            apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		    Exit Sub
        End If
        '中分類セレクト
        If cfRequestToCStr("selChuBunruiCd") = "" Then
            xstrText = "asInitialize_Confirm(confirm_vbs.asp):" _
                       & "食材ID：" & aplngShokuzaiId & " 中分類CDが空白です。" & err.Description _
                       & " selDaiBunruiCd=" & cfRequestToCStr("selDaiBunruiCd") _
                       & " selChuBunruiCd=" & cfRequestToCStr("selChuBunruiCd") _
                       & " selHaisouPatternCd=" & cfRequestToCStr("selHaisouPatternCd")
            Call csOutputLogTxt(err.number, xstrText, "Error", apstrLogName)
            apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		    Exit Sub
        End If
        '配送パターンセレクト
        If cfRequestToCStr("selHaisouPatternCd") = "" Then
            xstrText = "asInitialize_Confirm(confirm_vbs.asp):" _
                       & "食材ID：" & aplngShokuzaiId & " 配送パターンCDが空白です。" & err.Description _
                       & " selDaiBunruiCd=" & cfRequestToCStr("selDaiBunruiCd") _
                       & " selChuBunruiCd=" & cfRequestToCStr("selChuBunruiCd") _
                       & " selHaisouPatternCd=" & cfRequestToCStr("selHaisouPatternCd")
            Call csOutputLogTxt(err.number, xstrText, "Error", apstrLogName)
            apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		    Exit Sub
        End If  
    	
	    apstrGyoshaShokuzaiCd                       = cfNullToDefault(cfRequestToCStr("txtGyoshaShokuzaiCd"), apstrGyoshaShokuzaiCd)
        aplngKigyoCd                                = cfRequestToCLng("selKigyoCd", aplngKigyoCd)
        If apintShoninKubun = P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI Then
            apstrKigyoShokuzaiCd				        = cfRequestToCStr("txtKigyoShokuzaiCd")
        Else
            apstrKigyoShokuzaiCd				        = cfNullToDefault(cfRequestToCStr("txtKigyoShokuzaiCd"), apstrKigyoShokuzaiCd)
        End If
        
        apstrGyoshaShokuzaiName                     = cfRequestToCStr("txtGSyokuzaiNm")
        apstrGyoshaShokuzaiKanaName                 = cfRequestToCStr("txtGSyokuzaiNmk")
        apstrKigyoShokuzaiName                      = cfRequestToCStr("txtKSyokuzaiNm")
        apstrKigyoShokuzaiKanaName                  = cfRequestToCStr("txtKSyokuzaiNmk")
        apstrKikakuName						        = cfNullToDefault(cfRequestToCStr("txtKikakuName"), apstrKikakuName)
        apstrKikakuKanaName                         = cfRequestToCStr("txtKikakuKanaName")
        apintDaiBunruiCd                            = cfRequestToCLng("selDaiBunruiCd", 0)
        apintChuBunruiCd                            = cfRequestToCLng("selChuBunruiCd", 0)
        apstrUsableDateFrom                         = cfNullToDefault(afRequestToDateCStr("UsableDateFrom"), Left(cfSetDatetime(),10))
        apstrUsableDateTo                           = cfNullToDefault(afRequestToDateCStr("UsableDateTo"), P_CON_DATE_ALL_9)
        apintHaisouPatternCd                        = cfRequestToCLng("selHaisouPatternCd", 0)
        apintTemperatureZone                        = cfRequestToCLng("selTemperatureZone", 0)

        apstrOptionalHaisouPattern                  = cfRequestToCStr("hidOptionalHaisouPattern")
        apintShohinInfoManageKubun                  = cfRequestToCLng("rdoShohinInfoMng", P_CON_SHOHIN_INFO_MANAGE_KUBUN_TRUE)
        apintRelatedShohinInfoKubun                 = cfRequestToCLng("rdoRelatedShohinInfo", P_CON_RELATED_SHOHIN_INFO_ALL)
        
        apintTankaTani                              = cfRequestToCLng("selTankaTani", 0)
        apintDecimalHacchu                          = cfRequestToCLng("rdoDecimalHacchu", P_CON_DECIMAL_HACCHU_FALSE)
        apintTaxKubun                               = cfRequestToCLng("selTaxKubun", P_CON_TAX_KUBUN_SOTOZEI) 
        apintHacchuKubun                            = cfRequestToCLng("selHacchuKubun", P_CON_HACCHU_KUBUN_NORMAL)
        apintButsuryuKubun                          = cfRequestToCLng("selButsuryuKubun", P_CON_BUTSURYU_CHOKUSOU)
        apintShokuchiKubun                          = cfRequestToCLng("selShokuchiKubun", P_CON_SHOKUCHI_KUBUN_IPPAN)
        apintSoubahinKubun                          = cfRequestToCLng("selSoubahinKubun", P_CON_SOUBAHIN_KUBUN_NORMAL)
        
        apcurOldHonbuBaika                          = cfRequestToCCur("txtOldHonbuBaika", 0)
        apcurOldTenpoBaika                          = cfRequestToCCur("txtOldTenpoBaika", 0)
        apintOldTenpoTankaTekiyouKubun              = cfRequestToCLng("selOldTenpoTankaTekiyouKubun", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
        apstrNewTankaBeginDate                      = cfNullToDefault(afRequestToDateCStr("NewTankaBeginDate"), P_CON_DATE_ALL_9)
        apcurNewHonbuBaika                          = cfRequestToCCur("txtNewHonbuBaika", 0)
        apcurNewTenpoBaika                          = cfRequestToCCur("txtNewTenpoBaika", 0)
        apintNewTenpoTankaTekiyouKubun              = cfRequestToCLng("selNewTenpoTankaTekiyouKubun", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
        apintHacchuTani                             = cfRequestToCLng("selHacchuTani", 0)
        apcurHacchuIrisu                            = cfRequestToCCur("txtHacchuIrisu", 1)
        apstrShokuzaiBikou					        = cfRequestToCStr("txtShokuzaiBikou")
        
        
        apblnEnableTanka_2				            = (cfRequestToCLng("hidEnableTanka_2", 0) = 1)
        apcurOldHonbuBaika_2		                = cfRequestToCCur("txtOldHonbuBaika_2", 0) 	
        apcurOldTenpoBaika_2                        = cfRequestToCCur("txtOldTenpoBaika_2", 0)			
        apintOldTenpoTankaTekiyouKubun_2            = cfRequestToCLng("selOldTenpoTankaTekiyouKubun_2", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
        apcurNewHonbuBaika_2			            = cfRequestToCCur("txtNewHonbuBaika_2", 0) 
        apcurNewTenpoBaika_2			            = cfRequestToCCur("txtNewTenpoBaika_2", 0)
        apintNewTenpoTankaTekiyouKubun_2            = cfRequestToCLng("selNewTenpoTankaTekiyouKubun_2", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
        apintHacchuTani_2				            = cfRequestToCLng("selHacchuTani_2", 0)
        apcurHacchuIrisu_2				            = cfRequestToCCur("txtHacchuIrisu_2", 1)
        apstrShokuzaiBikou_2				        = cfRequestToCStr("txtShokuzaiBikou_2")
        
        apblnEnableTanka_3	                        = (cfRequestToCLng("hidEnableTanka_3", 0) = 1)			
        apcurOldHonbuBaika_3			            = cfRequestToCCur("txtOldHonbuBaika_3", 0)
        apcurOldTenpoBaika_3                        = cfRequestToCCur("txtOldTenpoBaika_3", 0)			
        apintOldTenpoTankaTekiyouKubun_3            = cfRequestToCLng("selOldTenpoTankaTekiyouKubun_3", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
        apcurNewHonbuBaika_3			            = cfRequestToCCur("txtNewHonbuBaika_3", 0)
        apcurNewTenpoBaika_3			            = cfRequestToCCur("txtNewTenpoBaika_3", 0)
        apintNewTenpoTankaTekiyouKubun_3            = cfRequestToCLng("selNewTenpoTankaTekiyouKubun_3", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
        apintHacchuTani_3				            = cfRequestToCLng("selHacchuTani_3", 0)
        apcurHacchuIrisu_3				            = cfRequestToCCur("txtHacchuIrisu_3", 1)
        apstrShokuzaiBikou_3				        = cfRequestToCStr("txtShokuzaiBikou_3")
                
        '◆単価関連項目の取得
        '--１価目--
        '--店舗単価計算値
        apcurOldTenpoBaikaResult		 = afCalculateTankaTekiyou(apcurOldHonbuBaika, apcurOldTenpoBaika, apintOldTenpoTankaTekiyouKubun)
	    apcurNewTenpoBaikaResult		 = afCalculateTankaTekiyou(apcurNewHonbuBaika, apcurNewTenpoBaika, apintNewTenpoTankaTekiyouKubun)
	    apcurCurrent_OldTenpoBaikaResult = afCalculateTankaTekiyou(apcurCurrent_OldHonbuBaika, apcurCurrent_OldTenpoBaika, apintCurrent_OldTenpoTankaTekiyouKubun)
	    apcurCurrent_NewTenpoBaikaResult = afCalculateTankaTekiyou(apcurCurrent_NewHonbuBaika, apcurCurrent_NewTenpoBaika, apintCurrent_NewTenpoTankaTekiyouKubun)
	    
	    '--２価目--
	    If apblnEnableTanka_2 Then
	        '--店舗単価計算値
		    apcurOldTenpoBaikaResult_2			 = afCalculateTankaTekiyou(apcurOldHonbuBaika_2, apcurOldTenpoBaika_2, apintOldTenpoTankaTekiyouKubun_2)
		    apcurNewTenpoBaikaResult_2			 = afCalculateTankaTekiyou(apcurNewHonbuBaika_2, apcurNewTenpoBaika_2, apintNewTenpoTankaTekiyouKubun_2)
		    apcurCurrent_OldTenpoBaikaResult_2	 = afCalculateTankaTekiyou(apcurCurrent_OldHonbuBaika_2, apcurCurrent_OldTenpoBaika_2, apintCurrent_OldTenpoTankaTekiyouKubun_2)
		    apcurCurrent_NewTenpoBaikaResult_2	 = afCalculateTankaTekiyou(apcurCurrent_NewHonbuBaika_2, apcurCurrent_NewTenpoBaika_2, apintCurrent_NewTenpoTankaTekiyouKubun_2)
	    End If
	    '--３価目--
	    If apblnEnableTanka_3 Then
	        '--店舗単価計算値
		    apcurOldTenpoBaikaResult_3			 = afCalculateTankaTekiyou(apcurOldHonbuBaika_3, apcurOldTenpoBaika_3, apintOldTenpoTankaTekiyouKubun_3)
		    apcurNewTenpoBaikaResult_3			 = afCalculateTankaTekiyou(apcurNewHonbuBaika_3, apcurNewTenpoBaika_3, apintNewTenpoTankaTekiyouKubun_3)
		    apcurCurrent_OldTenpoBaikaResult_3	 = afCalculateTankaTekiyou(apcurCurrent_OldHonbuBaika_3, apcurCurrent_OldTenpoBaika_3, apintCurrent_OldTenpoTankaTekiyouKubun_3)
		    apcurCurrent_NewTenpoBaikaResult_3	 = afCalculateTankaTekiyou(apcurCurrent_NewHonbuBaika_3, apcurCurrent_NewTenpoBaika_3, apintCurrent_NewTenpoTankaTekiyouKubun_3)
	    End If
	    
	    
    
    End If

    '--------------------------------------------------
	'【TMF490】各コードから名称を取得
	'--------------------------------------------------
	
	'--企業略称
	If Not(afGetKigyoName(aplngKigyoCd, apstrKigyoName)) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Exit Sub
	End If
	
	'--大分類名称
	If Not(afGetDaiBunruiName(apintDaiBunruiCd, apstrDaiBunruiName)) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Exit Sub
	End If
	If apstrDaiBunruiName = "" Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_DAIBUNRUI_NONE
		Exit Sub
	End If
	'--中分類名称
	If Not(afGetChuBunruiName(apintDaiBunruiCd, apintChuBunruiCd, apstrChuBunruiName)) Then
	    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	    Exit Sub
	End If
	
	'--配送ﾊﾟﾀｰﾝ名称
	If Not (afGetHaisouPatternName(aplngKigyoCd, apintHaisouPatternCd, apstrHaisouPatternName)) Then
	   apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	   Exit Sub
	End If
	
	'--追加配送ﾊﾟﾀｰﾝ名称
	If Not(afGetOptionalHaisouPatternName(aplngKigyoCd, apstrOptionalHaisouPattern, apstrOptionalHaisouPatternName)) Then
	    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	    Exit Sub
	End If
	
	'--単位名称
	If Not(afGetTaniName(apintHacchuTani, apstrHacchuTaniName)) Then
	    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	    Exit Sub
	End If
	If Not(afGetTaniName(apintCurrent_HacchuTani, apstrCurrent_HacchuTaniName)) Then
	    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	    Exit Sub
	End If
	If Not(afGetTaniName(apintTankaTani, apstrTankaTaniName)) Then
	    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	    Exit Sub
	End If
	
	If apblnEnableTanka_2 Then
	'---２価目
	    If Not(afGetTaniName(apintHacchuTani_2, apstrHacchuTaniName_2)) Then
	        apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	        Exit Sub
	    End If
	    If Not(afGetTaniName(apintCurrent_HacchuTani_2, apstrCurrent_HacchuTaniName_2)) Then
	        apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	        Exit Sub
	    End If
	End If
	'---３価目
	If apblnEnableTanka_3 Then
	    If Not(afGetTaniName(apintHacchuTani_3, apstrHacchuTaniName_3)) Then
		    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		    Exit Sub
		End If
		If Not(afGetTaniName(apintCurrent_HacchuTani_3, apstrCurrent_HacchuTaniName_3)) Then
		    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		    Exit Sub
		End If
	End If
	
	'--温度帯名称
	Select Case apintTemperatureZone
	Case P_CON_TEMPERATURE_ZONE_NOMAL
	    apstrTemperatureZoneName = "常温"
	Case P_CON_TEMPERATURE_ZONE_REFRIGERATION
	    apstrTemperatureZoneName = "冷蔵"
	Case P_CON_TEMPERATURE_ZONE_FREEZING
	    apstrTemperatureZoneName = "冷凍"
    Case Else
	    apstrTemperatureZoneName = ""
    End Select	

	
	'--------------------------------------------------
	'【TMF490】設定データを取得
	'--------------------------------------------------
	'◆仕入先マスタのデータ(FDB使用区分)取得
	If Not(afGetShiiresakiMasterData(apblnUseFDBKubun)) Then
		Exit Sub
	End If
	
	'◆食材登録ルールマスタのデータ取得
	If Not(afGetRegistRule(apRegistRule)) Then
		Exit Sub
	End If
	
	'◆取引設定マスタのデータ(N価使用区分)取得
	If Not(afGetTorihikisetteiData(apblnUseNKaKubun)) Then
		Exit Sub
	End If
	
	
	'◆企業仕入先マスタのデータ（業者委任ﾌﾗｸﾞ,店舗単価強制自動反映区分）を取得
	If Not(afGetKigyoShiiresakiData(apintGyoshaIninFlg, apintForceReflectTenpoTankaKubun)) Then
		Exit Sub
	End If
	
	'◆自動承認区分の取得（企業仕入先マスタの存在チェックを兼ねる）
	If Not afGetAutoApproveKubun(apintAutoApproveKubun, "0", apblnExistKigyoShiiresakiFlg) Then
	    Exit Sub
	End If
	
	'◆企業データ更新ﾌﾗｸﾞの取得
	If Not afGet_KigyoDataKoushinFlg(apintKigyoDataKoushinFlg) Then
        apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Exit Sub
	End If
	
	'◆[M_発注ｺﾝﾄﾛｰﾙ]存在フラグを取得
	If Not(afIsExistHacchuControl(apblnExistHacchuControl)) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Exit Sub
	End If
	
	'◆[M_仕入先配送ﾊﾟﾀｰﾝ]存在フラグを取得
	If Not(afIsExistShiiresakiHaisouPattern(apblnExistShiiresakiHaisouPattern)) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Exit Sub
	End If
	
	'自動承認ﾌﾗｸﾞの設定
	apblnAutoApproveFlg = False
	Select Case apintAutoApproveKubun
	Case P_CON_AUTOAPPROVE_KUBUN_BOTH
	    apblnAutoApproveFlg = True
	Case P_CON_AUTOAPPROVE_KUBUN_SHINKI_ONLY
	    If apintShoninKubun = P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI Then
	        apblnAutoApproveFlg = True
	    End If
	Case P_CON_AUTOAPPROVE_KUBUN_KOUSHIN_ONLY
	    If apintShoninKubun > P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI Then
	        apblnAutoApproveFlg = True
	    End If
	End Select
	
	'企業食材コードの再設定
	'--食材登録ルールが「入力不可」の場合はhiddenの値を受け継ぐようにする
	If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN And apRegistRule.intKigyoShokuzaiCdInputControl = P_CON_SHOKUZAI_REGIST_RULE_INPUT_DISABLED Then
	    apstrKigyoShokuzaiCd = cfRequestToCStr("hidKigyoShokuzaiCd")
	End If
	
	'商品情報管理区分の再設定
	'--[M_食材登録ﾙｰﾙ].[商品情報管理更新権限区分]が「企業のみ(=1)」の場合はhiddenの値を受け継ぐようにする
	If apintShoninKubun > P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI And apRegistRule.IsShohinInfoKanriUpdateKigyoOnly Then
	    apintShohinInfoManageKubun           = cfRequestToCLng("hidShohinInfoManageKubun", P_CON_SHOHIN_INFO_MANAGE_KUBUN_TRUE)
        apintRelatedShohinInfoKubun          = cfRequestToCLng("hidRelatedShohinInfoKubun", P_CON_RELATED_SHOHIN_INFO_ALL)
    End If
	
	'備考の再設定
	'--[M_発注ｺﾝﾄﾛｰﾙ]が存在しない場合は登録できないようにする
	If Not apblnExistHacchuControl Then
	    apstrShokuzaiBikou   = ""
	    apstrShokuzaiBikou_2 = ""
	    apstrShokuzaiBikou_3 = ""
	End If
	
	
	'--------------------------------------------------
	'【TMF490】データチェック処理
	'--------------------------------------------------
	apstrConfirmMessage = ""
	apintConfirm_ErrCd = afValidateConfirm()
	Select Case apintConfirm_ErrCd
	Case 0,P_CON_ERROR_CODE_KIGYOSHOKUZAI_REGISTERED
		'正常
		apblnShowCommandButton = True
	Case P_CON_ERROR_CODE_SOUBAHIN_UNAVAIRABLE, _
	     P_CON_ERROR_CODE_GYOSHASHOKUZAI_REGISTERED, _
	     P_CON_ERROR_CODE_AUTONUMBERING_KETA, _
	     P_CON_ERROR_CODE_AUTONUMBERING_RANGE, _
	     P_CON_ERROR_CODE_REGISTRULE_KETA, _
	     P_CON_ERROR_CODE_REGISTRULE_RANGE, _
	     P_CON_ERROR_CODE_SHOKUZAI_DELETED_TOUROKU, _
	     P_CON_ERROR_CODE_UPDATED_BY_KIGYO, _
	     P_CON_ERROR_CODE_USED_BY_KIGYO, _
	     P_CON_ERROR_CODE_EXIST_SHIMEMAE_DATA, _
	     P_CON_ERROR_CODE_SYOHIN_INFO_UNAVAIRABLE, _
	     P_CON_ERROR_CODE_SYOHIN_INFO_UNAVAIRABLE_BY_ALLKIGYO
		
		'エラー・戻る許可
		apblnShowCommandButton = False
		
	Case Else
		'エラー中断
		apintDefault_ErrCd = apintConfirm_ErrCd
		'※入力画面再表示用に企業食材コードを再設定
		If apstrKigyoShokuzaiCdSuffix <> "" Then
			apstrKigyoShokuzaiCd = apstrKigyoShokuzaiCdSuffix
		End If
		Exit Sub
	End Select
	
	'--------------------------------------------------
	'【TMF490】確認メッセージ
	'--------------------------------------------------
	
	If apstrKigyoShokuzaiCd_Before <> "" Or apRegistRule.IsAutoNumber() = False Then
	    '※入力画面再表示用に企業食材コードを再設定
	    If apstrKigyoShokuzaiCdSuffix <> "" Then
	        apstrKigyoShokuzaiCd = apstrKigyoShokuzaiCdSuffix
	    End If
	End If
	
	Select Case apstrCommandName
	Case "imgCmdApply"
	    Select Case apintOpenKbn
	    Case P_CON_OPEN_KBN_SHINKI,P_CON_OPEN_KBN_SHOHININFO,P_CON_OPEN_KBN_TOROKUIRAI_SHOKUZAI
	        apstrConfirmMessage = apstrConfirmMessage & "以下の内容を申請しますか？"
	    Case P_CON_OPEN_KBN_ICHIRAN
		    apstrConfirmMessage = apstrConfirmMessage & "以下の内容で更新しますか？<br>"
		    apstrConfirmMessage = apstrConfirmMessage & "更新する場合は、「申請」ボタンを押してください。"
		End Select
	Case "imgCmdDelete"
		apstrConfirmMessage = apstrConfirmMessage & "以下の内容を削除しますか？"
	End Select
	If apstrFailedKigyoShokuzaiCd <> "" Then
		apstrConfirmMessage = "自動付番した企業食材コード「" & apstrFailedKigyoShokuzaiCd & "」が他のユーザにより先に登録されました。再度自動付番しています。<br><br>" & apstrConfirmMessage
	End if
	
		

End Sub

Function afValidateConfirm()
'************************************************************************
'*  関数名      : Function afValidateConfirm
'*  機能概要    : データ検証処理
'*  引数        : 無し
'*  戻り値      : エラーコード
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*              : Rev 14.7.16   頭文字 + 業者食材コードで自動付番で自動承認でない場合、自動付番しない by 福岡
'*              : Rev 14.10.15  関連商品情報チェック追加 by 西野
'*  			: Rev 16.5.23   No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
    Dim xTemp
    Dim xMaxCode    '自動承認時の自動付番用
    Dim xstrGyoshaShokuzaiCd    '比較用・業者食材CD
    
    apstrKigyoShokuzaiCd_Confirm = apstrKigyoShokuzaiCd
    
    Select Case apstrCommandName
    Case "imgCmdApply"
	'▼申請ボタン押下時
	    '企業食材コードの設定(新規・未承認の場合のみ)
	    '--食材コードチェック(食材登録ルール・自動付番)
	    If apintShoninKubun = P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI Then
	        apstrKigyoShokuzaiCdSuffix = ""
	        apstrKigyoShokuzaiCdPrefix = apRegistRule.KigyoShokuzaiCdPrefix
    	    '*---自動付番する場合のみ（登録ルールで自動付番設定有 かつ 企業食材コード未設定）
    	    If apRegistRule.IsAutoNumber() And apstrKigyoShokuzaiCd_Before = "" Then
    	        If (apRegistRule.IsAutoNumberRange()) Then
    	        '--使用コード範囲にしたがって自動付番の場合
    	            '*自動承認の場合*
    	            If apintAutoApproveKubun = P_CON_AUTOAPPROVE_KUBUN_BOTH Or apintAutoApproveKubun = P_CON_AUTOAPPROVE_KUBUN_SHINKI_ONLY Then
    	                If Not(afGetMaxCode(apRegistRule, xMaxCode)) Then
				            afValidateConfirm = P_CON_ERROR_CODE_ERROR_ELSE
				            Exit Function
			            End If
			            If xMaxCode >= apRegistRule.strCodeRangeTo Then
				            'If apstrFailedKigyoShokuzaiCd = "" Then
				            If apintDefault_ShoriMode = P_CON_SHORI_MODE_CONFIRM Then
					            afValidateConfirm = P_CON_ERROR_CODE_AUTONUMBERING_CODE_NONE
				            Else
				                apstrKigyoShokuzaiCd_Confirm = apRegistRule.KigyoShokuzaiCdPrefix & apstrKigyoShokuzaiCd
					            afValidateConfirm = P_CON_ERROR_CODE_AUTONUMBERING_REGISTERED
				            End If
				            Exit Function
			            End If
			            If xMaxCode < apRegistRule.strCodeRangeFrom Then
				            apstrKigyoShokuzaiCdSuffix = apRegistRule.strCodeRangeFrom
			            Else
				            apstrKigyoShokuzaiCdSuffix = Right("0000000000000" & (CStr(xMaxCode) + 1), apRegistRule.KigyoShokuzaiCdSuffixLength)
			            End If
			            If apintDefault_ShoriMode = P_CON_SHORI_MODE_CONFIRM Then
			                apstrKigyoShokuzaiCd = apstrKigyoShokuzaiCdPrefix & apstrKigyoShokuzaiCdSuffix
			                apstrKigyoShokuzaiCd_Confirm = apstrKigyoShokuzaiCd
			            Else
			                '確認画面に表示した企業食材コードと異なる場合は再度確認画面へ戻す
			                If apstrKigyoShokuzaiCd_Confirm <> apstrKigyoShokuzaiCdPrefix & apstrKigyoShokuzaiCdSuffix Then
			                    apstrFailedKigyoShokuzaiCd = apstrKigyoShokuzaiCd_Confirm
			                    afValidateConfirm = P_CON_ERROR_CODE_AUTONUMBERING_RECONFIRM
			                    Exit Function
			                Else
			                    apstrKigyoShokuzaiCd = apstrKigyoShokuzaiCdPrefix & apstrKigyoShokuzaiCdSuffix
			                End If
			            End If
			        
    	            Else
    	                apstrKigyoShokuzaiCd_Confirm = cfIIf(apstrKigyoShokuzaiCd ="","自動付番",apstrKigyoShokuzaiCd)
    	            End If
    	        End If
    	        If apRegistRule.IsAutoNumberGyoshaShokuzaiCd() Then
    	        '--頭文字 + 業者食材コードで自動付番の場合
    	            If apintErrorCode_FromResultMessage = 0 Then    '※確認画面表示後にエラーが出た場合は自動付番しない
    	                apstrKigyoShokuzaiCdSuffix = apstrGyoshaShokuzaiCd
    	                apstrKigyoShokuzaiCd_Confirm = apstrKigyoShokuzaiCdPrefix & apstrKigyoShokuzaiCdSuffix  '確認画面表示用
    	                '---桁数チェック
    	                'If (apRegistRule.IsExistKetaControl() ) Then
    	                '--桁数の指定が無い場合も13桁以下になっているかをチェックする
    	                    If Len(apstrKigyoShokuzaiCdSuffix) > apRegistRule.KigyoShokuzaiCdSuffixLength() Then
		                        afValidateConfirm = P_CON_ERROR_CODE_AUTONUMBERING_KETA
		                        Exit Function
		                    End If
		                'End If
		                '---範囲チェック
		                If (apRegistRule.IsExistRangeControl() ) Then
		                    apstrKigyoShokuzaiCdSuffix = Right("0000000000000" & apstrKigyoShokuzaiCdSuffix, Len(apRegistRule.strCodeRangeFrom))
		                    If apstrKigyoShokuzaiCdSuffix < apRegistRule.strCodeRangeFrom _
		                     Or apstrKigyoShokuzaiCdSuffix > apRegistRule.strCodeRangeTo Then
		                        afValidateConfirm = P_CON_ERROR_CODE_AUTONUMBERING_RANGE
		                        Exit Function
		                    End If
		                End If
' Add -S- Rev 14.7.16
                        '*自動承認の場合*
    	                If apintAutoApproveKubun = P_CON_AUTOAPPROVE_KUBUN_BOTH Or apintAutoApproveKubun = P_CON_AUTOAPPROVE_KUBUN_SHINKI_ONLY Then
' Add -E- Rev 14.7.16
		                    apstrKigyoShokuzaiCd = apstrKigyoShokuzaiCdPrefix & apstrKigyoShokuzaiCdSuffix
		                    apstrKigyoShokuzaiCd_Confirm = apstrKigyoShokuzaiCd
' Add -S- Rev 14.7.16
                        '*自動承認ではない場合*
                        Else
		                    apstrKigyoShokuzaiCd = ""
		                    apstrKigyoShokuzaiCd_Confirm = "自動付番"
                        End If
' Add -E- Rev 14.7.16
		            ElseIf apintErrorCode_FromResultMessage = P_CON_ERROR_CODE_AUTONUMBERING_KETA _
		             Or apintErrorCode_FromResultMessage = P_CON_ERROR_CODE_AUTONUMBERING_RANGE  Then
		                afValidateConfirm = apintErrorCode_FromResultMessage
		                apstrKigyoShokuzaiCd_Confirm = apstrKigyoShokuzaiCdPrefix & apstrFailedKigyoShokuzaiCd
		            End If
    	        End If
    	    Else
    	        If apRegistRule.intKigyoShokuzaiCdInputControl = P_CON_SHOKUZAI_REGIST_RULE_INPUT_DISABLED Then
    	            If apstrKigyoShokuzaiCd <> "" Then
    	                '---桁数チェック
    	                If (apRegistRule.IsExistKetaControl() ) Then
    	                    If Len(apstrKigyoShokuzaiCd) > apRegistRule.intKigyoShokuzaiCdKetasu Then
    	                        afValidateConfirm = P_CON_ERROR_CODE_REGISTRULE_KETA
    	                        apstrKigyoShokuzaiCd_Confirm = apstrKigyoShokuzaiCd
    	                        Exit Function
    	                    End If
    	                End If
    	                '---範囲チェック
    	                If (apRegistRule.IsExistRangeControl() ) Then
    	                    'ｺｰﾄﾞ部分の取得
    	                    If apRegistRule.intKigyoShokuzaiCdPrefixKubun = P_CON_SHOKUZAI_REGIST_RULE_SETTEI_EXIST Then
    	                        xTemp = MID(apstrKigyoShokuzaiCd, apRegistRule.KigyoShokuzaiCdPrefixLength + 1, apRegistRule.KigyoShokuzaiCdSuffixLength)
    	                    Else
    	                        xTemp = apstrKigyoShokuzaiCd
    	                    End If
    	                    xTemp = Right("0000000000000" & xTemp, Len(apRegistRule.strCodeRangeFrom))
    	                    If xTemp < apRegistRule.strCodeRangeFrom _
		                     Or xTemp > apRegistRule.strCodeRangeTo Then
		                        afValidateConfirm = P_CON_ERROR_CODE_REGISTRULE_RANGE
		                        '確認画面表示用に企業食材コードを修正
		                        apstrKigyoShokuzaiCd_Confirm = apstrKigyoShokuzaiCdPrefix & xTemp
		                        Exit Function
		                    Else
		                        apstrKigyoShokuzaiCd = apstrKigyoShokuzaiCdPrefix & xTemp
		                        apstrKigyoShokuzaiCd_Confirm = apstrKigyoShokuzaiCd
		                    End If
    	                End If
    	            End If
    	            
    	        Else
    	            If apintErrorCode_FromResultMessage = 0 Then    '※確認画面表示後にエラーが出た場合は調整しない
    	                '---桁数チェック
    	                If (apRegistRule.IsExistKetaControl() ) Then
    	                    apstrKigyoShokuzaiCdSuffix = apstrKigyoShokuzaiCd
    	                    If Len(apstrKigyoShokuzaiCdSuffix) > apRegistRule.KigyoShokuzaiCdSuffixLength() Then
		                        afValidateConfirm = P_CON_ERROR_CODE_REGISTRULE_KETA
		                        '確認画面表示用に企業食材コードを修正
		                        apstrKigyoShokuzaiCd_Confirm = apstrKigyoShokuzaiCdPrefix & apstrKigyoShokuzaiCdSuffix
		                        Exit Function
		                    End If
		                End If
    	                If apstrKigyoShokuzaiCd <> "" Then
    	                    '---範囲チェック(設定がある場合は0埋めする)
		                    If (apRegistRule.IsExistRangeControl() ) Then
		                        apstrKigyoShokuzaiCdSuffix = Right("0000000000000" & apstrKigyoShokuzaiCd, Len(apRegistRule.strCodeRangeFrom))
		                        If apstrKigyoShokuzaiCdSuffix < apRegistRule.strCodeRangeFrom _
		                         Or apstrKigyoShokuzaiCdSuffix > apRegistRule.strCodeRangeTo Then
		                            afValidateConfirm = P_CON_ERROR_CODE_REGISTRULE_RANGE
		                            '確認画面表示用に企業食材コードを修正
		                            apstrKigyoShokuzaiCd_Confirm = apstrKigyoShokuzaiCdPrefix & apstrKigyoShokuzaiCdSuffix
		                            Exit Function
		                        End If
		                    Else
   	                            apstrKigyoShokuzaiCdSuffix = apstrKigyoShokuzaiCd
  	                        End If
    	                    apstrKigyoShokuzaiCd = apstrKigyoShokuzaiCdPrefix & apstrKigyoShokuzaiCdSuffix
    	                End If
    	                apstrKigyoShokuzaiCd_Confirm = apstrKigyoShokuzaiCd
    	            ElseIf apintErrorCode_FromResultMessage = P_CON_ERROR_CODE_REGISTRULE_KETA _
		                 Or apintErrorCode_FromResultMessage = P_CON_ERROR_CODE_REGISTRULE_RANGE  Then
		                    afValidateConfirm = apintErrorCode_FromResultMessage
		                    apstrKigyoShokuzaiCd_Confirm = apstrKigyoShokuzaiCdPrefix & apstrFailedKigyoShokuzaiCd
    	            End If
    	        End If
    	    End If
    	End If
	    
	    Select Case apintOpenKbn
	    Case P_CON_OPEN_KBN_SHINKI,P_CON_OPEN_KBN_SHOHININFO,P_CON_OPEN_KBN_TOROKUIRAI_SHOKUZAI
	    '◆新規登録時
    	
    	    '--相場品使用チェック
    	    If apintSoubahinKubun = P_CON_SOUBAHIN_KUBUN_SOUBAHIN Then
    	        '*--登録食材の相場品区分が『相場品』の場合
    	        Select Case afValidate_SoubahinShiyouKubun(xTemp)
			    Case SQL_NG
				    afValidateConfirm = P_CON_ERROR_CODE_ERROR_ELSE
				    Exit Function
			    Case SQL_DATA_NONE
				    'データ無し
				    'afValidateConfirm = 16
				    'Exit Function
			    Case SQL_SUCCESS
				    If CLng(xTemp) = 0 Then
					    '相場品使用区分＝使用不可エラー
					    afValidateConfirm = P_CON_ERROR_CODE_SOUBAHIN_UNAVAIRABLE
					    Exit Function
				    End If
			    End Select
		    End If
        	
    	    '--食材コードチェック①(業者食材コード)
    	    Select Case afValidate_ExistGyoshaShokuzaiCd()
		    Case SQL_NG
			    afValidateConfirm = P_CON_ERROR_CODE_ERROR_ELSE
			    Exit Function
		    Case SQL_DATA_NONE
		    Case SQL_SUCCESS
			    '重複エラー
			    afValidateConfirm = P_CON_ERROR_CODE_GYOSHASHOKUZAI_REGISTERED
			    Exit Function
		    End Select
        	
 
        	If apintDefault_ShoriMode = P_CON_SHORI_MODE_CONFIRM Then
    	        '--食材コードチェック②(企業食材コード)
    	        '*---企業食材コードが未入力の場合はチェックしない
    	        '*---使用コード範囲で自動付番する場合はチェックしない
    	        If (apstrKigyoShokuzaiCd <> "" And apRegistRule.IsAutoNumberRange() = False )  Then
    	            Select Case afValidate_ExistKigyoShokuzaiCd_Gyosha()
		            Case SQL_NG
			            afValidateConfirm = P_CON_ERROR_CODE_ERROR_ELSE
			            Exit Function
		            Case SQL_DATA_NONE
		            Case SQL_SUCCESS
			            '重複エラー
			            afValidateConfirm = P_CON_ERROR_CODE_KIGYOSHOKUZAI_REGISTERED
			            'apstrFailedKigyoShokuzaiCd = apstrKigyoShokuzaiCd    'エラー表示用
			            'Exit Function
		            End Select
    	        End If
    	    End If
    	    
    	    '--関連商品情報チェック
    	    IF apintOpenKbn = P_CON_OPEN_KBN_SHOHININFO Then
    	        Select Case afValidate_ExistKigyoKoukaiSyohin()
		        Case SQL_NG
			        afValidateConfirm = P_CON_ERROR_CODE_ERROR_ELSE
			        Exit Function
		        Case SQL_DATA_NONE
		        Case SQL_SUCCESS
		            If afValidate_ExistKigyoKoukaiSyohinSettei <> SQL_SUCCESS Then
			            '企業単位だが商品情報設定が存在しない為、エラー
			             afValidateConfirm = P_CON_ERROR_CODE_SYOHIN_INFO_UNAVAIRABLE
			             Exit Function
			        End If
		            If apintRelatedShohinInfoKubun = P_CON_RELATED_SHOHIN_INFO_ALL Then
			            '全企業で関連付けはできない為、エラー
			             afValidateConfirm = P_CON_ERROR_CODE_SYOHIN_INFO_UNAVAIRABLE_BY_ALLKIGYO
			             Exit Function               
		            End If
		        End Select
		    End If
    	
    	Case P_CON_OPEN_KBN_ICHIRAN
	    '◆更新時
	    
	        '--データ削除チェック
	        Select Case afValidate_ExistGyoshaShokuzaiByShokuzaiId(xstrGyoshaShokuzaiCd)
	        Case SQL_NG
			    afValidateConfirm = P_CON_ERROR_CODE_ERROR_ELSE
			    Exit Function
		    Case SQL_DATA_NONE
			    'データ無し
			    afValidateConfirm = P_CON_ERROR_CODE_SHOKUZAI_DELETED_TOUROKU
			    Exit Function
		    Case SQL_SUCCESS
		    End Select
    	    
	        '--相場品使用チェック
    	    If apintSoubahinKubun = P_CON_SOUBAHIN_KUBUN_SOUBAHIN Then
    	        '*--登録食材の相場品区分が『相場品』の場合
    	        Select Case afValidate_SoubahinShiyouKubun(xTemp)
			    Case SQL_NG
				    afValidateConfirm = P_CON_ERROR_CODE_ERROR_ELSE
				    Exit Function
			    Case SQL_DATA_NONE
				    'データ無し
				    'afValidateConfirm = 16
				    'Exit Function
			    Case SQL_SUCCESS
				    If CLng(xTemp) = 0 Then
					    '相場品使用区分＝使用不可エラー
					    afValidateConfirm = P_CON_ERROR_CODE_SOUBAHIN_UNAVAIRABLE
					    Exit Function
				    End If
			    End Select
		    End If
		    
		    '--登録済みチェック
		    '*--食材IDから取得した業者食材コードが画面の業者食材コードと異なる場合のみ
		    If apstrGyoshaShokuzaiCd <> xstrGyoshaShokuzaiCd Then
		        '--食材コードチェック①(業者食材コード)
    	        Select Case afValidate_ExistGyoshaShokuzaiCd()
		        Case SQL_NG
			        afValidateConfirm = P_CON_ERROR_CODE_ERROR_ELSE
			        Exit Function
		        Case SQL_DATA_NONE
		        Case SQL_SUCCESS
			        '重複エラー
			        afValidateConfirm = P_CON_ERROR_CODE_GYOSHASHOKUZAI_REGISTERED
			        Exit Function
		        End Select
			End If
    	    
	        '*--対象食材が新規食材の場合のみ--
	        If apintShoninKubun = P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI Then
	            If apintDefault_ShoriMode = P_CON_SHORI_MODE_CONFIRM Then
	                '---食材コードチェック②(企業食材コード)
	                '*---企業食材コードが未入力の場合はチェックしない
    	            '*---使用コード範囲で自動付番する場合はチェックしない
    	            If (apstrKigyoShokuzaiCd <> "" And apRegistRule.IsAutoNumberRange() = False ) Then
    	                Select Case afValidate_ExistKigyoShokuzaiCd_Gyosha()
		                Case SQL_NG
			                afValidateConfirm = P_CON_ERROR_CODE_ERROR_ELSE
			                Exit Function
		                Case SQL_DATA_NONE
		                Case SQL_SUCCESS
			                '重複エラー
			                'apstrFailedKigyoShokuzaiCd = apstrKigyoShokuzaiCd    'エラー表示用
			                afValidateConfirm = P_CON_ERROR_CODE_KIGYOSHOKUZAI_REGISTERED
			                'Exit Function
		                End Select
    	            End If
    	        End If
    	        
	            '---企業更新チェック
	            Select Case afValidate_IsUpdatedByKigyo()
	            Case SQL_NG
			            afValidateConfirm = P_CON_ERROR_CODE_ERROR_ELSE
			            Exit Function
			    Case SQL_DATA_NONE
		        Case SQL_SUCCESS
			        '企業更新エラー
			        afValidateConfirm = P_CON_ERROR_CODE_UPDATED_BY_KIGYO
			        Exit Function
		        End Select
			            
    	        
	        End If
	        
	        '--配送ﾊﾟﾀｰﾝ実績チェック
	        '*--新規食材はチェックの必要なし
	        'If apintShoninKubun <> P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI Then
	        '*--新規食材時 or 発注ｺﾝﾄﾛｰﾙﾃﾞｰﾀ無し時は実績ﾃﾞｰﾀ存在ﾁｪｯｸ不要
		If apintShoninKubun <> P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI AND apblnExistHacchuControl Then
	        
	            '配送パターン設定に変更がある場合、発注締前の配送パターンのデータが存在しないこと
			    Select Case afValidate_RemovedHaisouPatternNoUsed(xTemp)
			    Case SQL_NG
				    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
				    If apstrKigyoShokuzaiCdSuffix <> "" Then
					    apstrKigyoShokuzaiCd = apstrKigyoShokuzaiCdSuffix
				    End If
				    Exit Function
			    Case SQL_DATA_NONE
			    Case SQL_SUCCESS
				    aparrShiireTbl = xTemp
				    afValidateConfirm = P_CON_ERROR_CODE_EXIST_SHIMEMAE_DATA
				    Exit Function
			    End Select
    	    
	        End If
	    End Select
	    
	    '*自動承認の場合*
	    If apintAutoApproveKubun <> P_CON_AUTOAPPROVE_KUBUN_NONE Then
	        '--M_企業食材のデータチェック
	        Select Case afValidate_ExistKigyoShokuzaiCd_Kigyo
	        Case SQL_NG
	            afValidateConfirm = P_CON_ERROR_CODE_ERROR_ELSE
				If apstrKigyoShokuzaiCdSuffix <> "" Then
				    apstrKigyoShokuzaiCd = apstrKigyoShokuzaiCdSuffix
				End If
				Exit Function
	        Case SQL_DATA_NONE
	            If apintShoninKubun <> P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI Then
	                apblnExistKigyoShokuzai = False
	            End If
	        Case SQL_SUCCESS
	            'If apintShoninKubun = P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI Then
'	                apblnAutoApproveFlg = False
'	                apintAutoApproveKubun = P_CON_AUTOAPPROVE_KUBUN_NONE
	            'Else
	                apblnExistKigyoShokuzai = True
	            'End If
	        End Select
	    End If
	
	Case "imgCmdDelete"
	'▼削除ボタン押下時
	    '--削除可能チェック①（M_企業食材）
	    Select Case afValidate_Delete(X_CON_TABLE_KIGYOSHOKUZAI)
	    Case SQL_NG
		    afValidateConfirm = P_CON_ERROR_CODE_ERROR_ELSE
		    Exit Function
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
		    '食材使用中エラー
		    afValidateConfirm = P_CON_ERROR_CODE_USED_BY_KIGYO
		    Exit Function
		End Select 
	    
	    '--削除可能チェック②(M_食材店舗単価)
	    Select Case afValidate_Delete(X_CON_TABLE_SHOKUZAI_TENPOTANKA)
	    Case SQL_NG
		    afValidateConfirm = P_CON_ERROR_CODE_ERROR_ELSE
		    Exit Function
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
		    '食材使用中エラー
		    afValidateConfirm = P_CON_ERROR_CODE_USED_BY_KIGYO
		    Exit Function
		End Select
	    
	    '--削除可能チェック③(M_食材地区単価)
	    Select Case afValidate_Delete(X_CON_TABLE_SHOKUZAI_CHIKUTANKA)
	    Case SQL_NG
		    afValidateConfirm = P_CON_ERROR_CODE_ERROR_ELSE
		    Exit Function
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
		    '食材使用中エラー
		    afValidateConfirm = P_CON_ERROR_CODE_USED_BY_KIGYO
		    Exit Function
		End Select
	
	End Select

End Function



%>

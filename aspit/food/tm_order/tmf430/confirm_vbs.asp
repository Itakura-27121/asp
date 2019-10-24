<!-- confirm_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apstrConfirmMessage
	Dim apstrGyotaiNameList
	Dim apstrTenpoNameList
	Dim apstrGyotaiList
	Dim apstrTenpoList
	Dim apintConfirm_ErrCd
	Dim apblnShowCommandButton
	Dim aparrRejectReasonTbl()				'却下理由テンプレートリスト配列
	Dim apintRejectReasonCnt				'却下理由テンプレートリスト配列件数
	Dim apstrFailedKigyoShokuzaiCd
	apstrFailedKigyoShokuzaiCd = ""
	Dim apstrHaisouPatternRemoveErrorInfo
	apstrHaisouPatternRemoveErrorInfo = ""

	Dim aparrExistMultiGyoshaTbl()			'複数業者CD、業者食材CD存在チェック用配列
	Dim apintExistMultiGyoshaCnt			'複数業者CD、業者食材CD存在チェック配列件数
	apintExistMultiGyoshaCnt = 0
	
	Dim apblnMsgShiiresaki  '"食材仕入先設定が必要"のメッセージ表示ﾌﾗｸﾞ
	apblnMsgShiiresaki = false
	
	Const P_CON_COL_GYOSHA_CD           = 0
	Const P_CON_COL_GYOSHA_RYAKU_NM     = 1
	Const P_CON_COL_GYOSHA_SHOKUZAI_CD  = 2
	Const P_CON_COL_GYOSHA_SHOKUZAI_NM  = 3
	Const P_CON_COL_KIGYO_SHOKUZAI_NM   = 4

Sub asInitialize_Confirm_FromResultMessage()
	apstrFailedKigyoShokuzaiCd = apstrKigyoShokuzaiCd
	Call asInitialize_Confirm()
End Sub

Sub asInitialize_Confirm()
'************************************************************************
'*  関数名      : Sub asInitialize_Confirm()
'*  機能概要    : 確認画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14. 4.15 商品ｽﾃｰﾀｽ「却下」を考慮、半製品取扱開始日・終了日の項目追加 by 安田
'*              : Rev 14.6.20  「M_食材登録ﾙｰﾙ.商品情報管理更新権限区分」追加対応 by 森川
'*              : Rev 14.1.28 フジファミリーズ「食材情報検索」対応 by 内田 
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 15.11.30  共通セレクト項目の値が空の場合、エラーとなるように対応 by 森川
'*              : Rev 16.3.25  仕入実績のある店舗、業態において使用不可食材として更新できないよう修正 by 末永
'*              : Rev 16.6.28  No.16_023 発注締不正防止対応分 by 末永
'*              : Rev 18.7.17  No.18_027 小分け対象区分 追加対応 by 松尾み
'************************************************************************
	Dim xstrCheckDataList
	Dim xMaxCode
	Dim xTemp
    Dim xResultCode
    Dim xstrText   '共通セレクトの空白チェックﾛｸﾞ用
	
	'--------------------------------------------------
	'【tmf430】前画面からの引継値を取得
	'--------------------------------------------------
	aplngKigyoCd			 = cfRequestToCLng("hidKigyoCd", 0)		'※既存実装継承で引き継ぐが使用予定なし
	aplngShokuzaiId			 = cfRequestToCLng("hidShokuzaiId", 0)
	apintShokuzaiStatus		 = cfRequestToCInt("hidShokuzaiStatus", 0)
	apintTankaFlg			 = cfRequestToCInt("hidTankaFlg", 0)
	apintReadOnly			 = cfRequestToCInt("hidReadOnly", 0)
	apintDataMode			 = cfRequestToCInt("hidDataMode", 0)
	apintDefaultDataMode	 = cfRequestToCInt("hidDefaultDataMode", 0) '初期表示時のデータモード
	apblnShowCommandButton = False
	
	Call csOutputLogDebug("asInitialize_Confirm(confirm_vbs.asp)", "CommandName=" & apstrCommandName & ", ShoriMode=" & apintBefore_ShoriMode & ", DataMode=" & apintDataMode, apblnConst_DebugMode)
	
	
	'--------------------------------------------------
	'【tmf430】食材データを取得(前画面の入力値)
	'--------------------------------------------------
	Call asInitializeParametersByHid()

    '共通セレクト項目の空白チェック(承認・更新ボタン押下時)
    If (apstrCommandName = "imgCmdApprove" Or apstrCommandName = "imgCmdUpdate") Then
        If apintBefore_ShoriMode <> P_CON_SHORI_MODE_GYOSHA_KIGYO_SHOKUZAI Then
            '大分類セレクト
            If cfRequestToCStr("selDaiBunruiCd") = "" Then
                xstrText = "asInitialize_Confirm(confirm_vbs.asp):" _
                           & "食材ID：" & aplngShokuzaiId & " 大分類CDが空白です。" & err.Description _
                           & " selDaiBunruiCd=" & cfRequestToCStr("selDaiBunruiCd") _
                           & " selChuBunruiCd=" & cfRequestToCStr("selChuBunruiCd") _
                           & " selHaisouPatternCd=" & cfRequestToCStr("selHaisouPatternCd") _
                           & " selHaisouBumon=" & cfRequestToCStr("selHaisouBumon")
                Call csOutputLogTxt(err.number, xstrText, "Error", apstrLogName)
                apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
		        Exit Sub
            End If
            
            '中分類セレクト
            If cfRequestToCStr("selChuBunruiCd") = "" Then
                xstrText = "asInitialize_Confirm(confirm_vbs.asp):" _
                       & "食材ID：" & aplngShokuzaiId & " 中分類CDが空白です。" & err.Description _
                       & " selDaiBunruiCd=" & cfRequestToCStr("selDaiBunruiCd") _
                       & " selChuBunruiCd=" & cfRequestToCStr("selChuBunruiCd") _
                       & " selHaisouPatternCd=" & cfRequestToCStr("selHaisouPatternCd") _
                       & " selHaisouBumon=" & cfRequestToCStr("selHaisouBumon")
                Call csOutputLogTxt(err.number, xstrText, "Error", apstrLogName)
                apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
		        Exit Sub
            End If
            
            '配送部門セレクト
            If cfRequestToCStr("selHaisouBumon") = "" Then
                xstrText = "asInitialize_Confirm(confirm_vbs.asp):" _
                           & "食材ID：" & aplngShokuzaiId & " 配送部門CDが空白です。" & err.Description _
                           & " selDaiBunruiCd=" & cfRequestToCStr("selDaiBunruiCd") _
                           & " selChuBunruiCd=" & cfRequestToCStr("selChuBunruiCd") _
                           & " selHaisouPatternCd=" & cfRequestToCStr("selHaisouPatternCd") _
                           & " selHaisouBumon=" & cfRequestToCStr("selHaisouBumon")
                Call csOutputLogTxt(err.number, xstrText, "Error", apstrLogName)
                apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
		        Exit Sub
            End If
        End If
        
        If cfRequestToCInt("selHanseihinKubun", apintHanseihinKubun) = P_CON_HANSEIHIN_KUBUN_SHOKUZAI Then
            '仕入先配送パターンセレクト(食材の場合のみ)
            If cfRequestToCStr("selHaisouPatternCd") = "" Then
                xstrText = "asInitialize_Confirm(confirm_vbs.asp):" _
                           & "食材ID：" & aplngShokuzaiId & " 仕入先配送パターンCDが空白です。" & err.Description _
                           & " selDaiBunruiCd=" & cfRequestToCStr("selDaiBunruiCd") _
                           & " selChuBunruiCd=" & cfRequestToCStr("selChuBunruiCd") _
                           & " selHaisouPatternCd=" & cfRequestToCStr("selHaisouPatternCd") _
                           & " selHaisouBumon=" & cfRequestToCStr("selHaisouBumon")
                Call csOutputLogTxt(err.number, xstrText, "Error", apstrLogName)
                apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
		        Exit Sub
            End If
        End If
    
    End If
            
            
	
	Select Case apintBefore_ShoriMode
	Case P_CON_SHORI_MODE_SHOKUZAI_SHONIN
		apstrShokuzaiOyaCd = ""
		apstrJishaKanriKoumoku = ""
	Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_SHOKUZAI
		apstrShokuzaiOyaCd = ""
		apstrJishaKanriKoumoku = ""
	Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_HANSEIHIN
	Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_NEW,P_CON_SHORI_MODE_KIGYO_SHOKUZAI_FDB
		apstrShokuzaiOyaCd = ""
		apstrJishaKanriKoumoku = ""
	Case P_CON_SHORI_MODE_GYOSHA_KIGYO_SHOKUZAI
	End Select
	If apintBefore_ShoriMode <> P_CON_SHORI_MODE_GYOSHA_KIGYO_SHOKUZAI Then
		apintHonbuHaisouPatternCd			 = 0
		apintHonbuHacchuTani				 = 0
		apcurHonbuHacchuIrisu				 = 1
		apintHonbuZaikoTani					 = 0
		apstrNewFurikaeTankaBeginDate		 = ""
		apcurOldFurikaeTanka				 = 0
		apintOldFurikaeTankaTekiyouKubun	 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
		apcurNewFurikaeTanka				 = 0
		apintNewFurikaeTankaTekiyouKubun	 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
	End If
	
	Select Case apstrCommandName
	Case "imgCmdApprove", "imgCmdUpdate"
		'企業食材データ
		apstrKigyoShokuzaiCdSuffix			 = cfNullToDefault(cfRequestToCStr("txtKigyoShokuzaiCdSuffix"), apstrKigyoShokuzaiCdSuffix)
		apstrShokuzaiOyaCd					 = cfNullToDefault(cfRequestToCStr("txtShokuzaiOyaCd"), apstrShokuzaiOyaCd)
		apstrKigyoShokuzaiName				 = cfNullToDefault(cfRequestToCStr("txtKigyoShokuzaiName"), apstrKigyoShokuzaiName)
		apstrKigyoShokuzaiKanaName			 = cfNullToDefault(cfRequestToCStr("txtKigyoShokuzaiKanaName"), apstrKigyoShokuzaiKanaName)
		apintHanseihinKubun					 = cfRequestToCInt("selHanseihinKubun", apintHanseihinKubun)
		apstrUsableDateFrom					 = cfNullToDefault(afRequestToDateCStr("UsableDateFrom"), Left(cfSetDatetime(), 10))
		apstrUsableDateTo					 = cfNullToDefault(afRequestToDateCStr("UsableDateTo"), "")
        apintDaiBunruiCd					 = cfRequestToCInt("selDaiBunruiCd", apintDaiBunruiCd)
        apintChuBunruiCd					 = cfRequestToCInt("selChuBunruiCd", apintChuBunruiCd)
		apintShiireKubun					 = cfRequestToCInt("selShiireKubun", apintShiireKubun)
		apintKeihiKubun						 = cfRequestToCInt("selKeihiKubun", apintKeihiKubun)
		apintShohinInfoKanriKubun			 = cfRequestToCInt("rdoShohinInfoKanri", apintShohinInfoKanriKubun)
		apintTanabanCd						 = cfRequestToCInt("selTanabanCd", apintTanabanCd)
		apintShohinKubun					 = cfRequestToCInt("selShohinKubun", apintShohinKubun)
		apstrJishaKanriKoumoku				 = cfNullToDefault(cfRequestToCStr("txtJishaKanriKoumoku"), apstrJishaKanriKoumoku)
		apintLossKanriTaishoKubun			 = cfRequestToCInt("rdoLossKanriTaishoKubun", apintLossKanriTaishoKubun)
        apintKowakeTaishoKubun			     = cfRequestToCInt("rdoKowakeTaishoKubun", apintKowakeTaishoKubun)
		
		aplngShiiresakiCd					 = cfRequestToCLng("selShiiresakiCd", aplngShiiresakiCd)
		apstrGyoshaShokuzaiCd				 = cfNullToDefault(cfRequestToCStr("txtGyoshaShokuzaiCd"), apstrGyoshaShokuzaiCd)
		apstrGyoshaShokuzaiName				 = cfNullToDefault(cfRequestToCStr("txtGyoshaShokuzaiName"), apstrGyoshaShokuzaiName)
		apstrGyoshaShokuzaiKanaName			 = cfNullToDefault(cfRequestToCStr("txtGyoshaShokuzaiKanaName"), apstrGyoshaShokuzaiKanaName)
		apstrKikakuName						 = cfNullToDefault(cfRequestToCStr("txtKikakuName"), apstrKikakuName)
		apstrKikakuKanaName					 = cfNullToDefault(cfRequestToCStr("txtKikakuKanaName"), apstrKikakuKanaName)
        apintHaisouPatternCd				 = cfRequestToCInt("selHaisouPatternCd", apintHaisouPatternCd)

		apintTankaTani						 = cfRequestToCInt("selTankaTani", apintTankaTani)
		apintDecimalHacchu					 = cfRequestToCInt("rdoDecimalHacchu", apintDecimalHacchu)
		apintTaxKubun						 = cfRequestToCInt("selTaxKubun", apintTaxKubun)
		apintHacchuKubun					 = cfRequestToCInt("selHacchuKubun", apintHacchuKubun)
		apintButsuryuKubun					 = cfRequestToCInt("selButsuryuKubun", apintButsuryuKubun)
		apintShokuchiKubun					 = cfRequestToCInt("selShokuchiKubun", apintShokuchiKubun)
		apintSoubahinKubun					 = cfRequestToCInt("selSoubahinKubun", apintSoubahinKubun)
		
		apstrNewHanseihinBeginDate			 = cfNullToDefault(afRequestToDateCStr("NewHanseihinBeginDate"), "")
		apcurOldHanseihinGenka				 = cfRequestToCCur("txtOldHanseihinGenka", 0)
		apcurNewHanseihinGenka				 = cfRequestToCCur("txtNewHanseihinGenka", 0)
		apstrHanseihinUsableBeginDateFrom	 = cfNullToDefault(afRequestToDateCStr("HanseihinUsableBeginDateFrom"), "")
		apstrHanseihinUsableBeginDateTo		 = cfNullToDefault(afRequestToDateCStr("HanseihinUsableBeginDateTo"), "")
		
		apintChouriTani						 = cfRequestToCInt("selChouriTani", apintChouriTani)
		apcurChouriRate						 = cfRequestToCCur("txtChouriRate", apcurChouriRate)
		apcurHaikiRate						 = cfRequestToCCur("txtHaikiRate", apcurHaikiRate)

        apintHaisouBumonIdx					 = cfRequestToCInt("selHaisouBumon", apintHaisouBumonIdx)
		apintHonbuHaisouPatternCd			 = cfRequestToCInt("selHonbuHaisouPatternCd", apintHonbuHaisouPatternCd)
		apintHonbuHacchuTani				 = cfRequestToCInt("selHonbuHacchuTani", apintHonbuHacchuTani)
		apcurHonbuHacchuIrisu				 = cfRequestToCCur("txtHonbuHacchuIrisu", apcurHonbuHacchuIrisu)
		apintHonbuZaikoTani					 = cfRequestToCInt("selHonbuZaikoTani", apintHonbuZaikoTani)
		apstrNewFurikaeTankaBeginDate		 = cfNullToDefault(afRequestToDateCStr("NewFurikaeTankaBeginDate"), apstrNewFurikaeTankaBeginDate)
		apcurOldFurikaeTanka				 = cfRequestToCCur("txtOldFurikaeTanka", apcurOldFurikaeTanka)
		apintOldFurikaeTankaTekiyouKubun	 = cfRequestToCInt("selOldFurikaeTankaTekiyouKubun", apintOldFurikaeTankaTekiyouKubun)
		apcurNewFurikaeTanka				 = cfRequestToCCur("txtNewFurikaeTanka", apcurNewFurikaeTanka)
		apintNewFurikaeTankaTekiyouKubun	 = cfRequestToCInt("selNewFurikaeTankaTekiyouKubun", apintNewFurikaeTankaTekiyouKubun)
		
		apcurOldHonbuBaika					 = cfRequestToCCur("txtOldHonbuBaika", apcurOldHonbuBaika)
		apcurOldTenpoBaika					 = cfRequestToCCur("txtOldTenpoBaika", apcurOldTenpoBaika)
		apintOldTenpoTankaTekiyouKubun		 = cfRequestToCInt("selOldTenpoTankaTekiyouKubun", apintOldTenpoTankaTekiyouKubun)
		apstrNewTankaBeginDate				 = cfNullToDefault(afRequestToDateCStr("NewTankaBeginDate"), cfIIf(apblnModifyData, "", apstrNewTankaBeginDate))
		apcurNewHonbuBaika					 = cfRequestToCCur("txtNewHonbuBaika", cfIIf(apblnModifyData, 0, apcurNewHonbuBaika))
		apcurNewTenpoBaika					 = cfRequestToCCur("txtNewTenpoBaika", cfIIf(apblnModifyData, 0, apcurNewTenpoBaika))
		apintNewTenpoTankaTekiyouKubun		 = cfRequestToCInt("selNewTenpoTankaTekiyouKubun", cfIIf(apblnModifyData, P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU, apintNewTenpoTankaTekiyouKubun))
		apintHacchuTani						 = cfRequestToCInt("selHacchuTani", apintHacchuTani)
		apcurHacchuIrisu					 = cfRequestToCCur("txtHacchuIrisu", apcurHacchuIrisu)
		apstrShokuzaiBikou					 = cfNullToDefault(cfRequestToCStr("txtShokuzaiBikou"), cfIIf(apblnModifyData, "", apstrShokuzaiBikou))
		
		apcurOldHonbuBaika_2				 = cfRequestToCCur("txtOldHonbuBaika_2", apcurOldHonbuBaika_2)
		apcurOldTenpoBaika_2				 = cfRequestToCCur("txtOldTenpoBaika_2", apcurOldTenpoBaika_2)
		apintOldTenpoTankaTekiyouKubun_2	 = cfRequestToCInt("selOldTenpoTankaTekiyouKubun_2", apintOldTenpoTankaTekiyouKubun_2)
		apcurNewHonbuBaika_2				 = cfRequestToCCur("txtNewHonbuBaika_2", cfIIf(apblnModifyData, 0, apcurNewHonbuBaika_2))
		apcurNewTenpoBaika_2				 = cfRequestToCCur("txtNewTenpoBaika_2", cfIIf(apblnModifyData, 0, apcurNewTenpoBaika_2))
		apintNewTenpoTankaTekiyouKubun_2	 = cfRequestToCInt("selNewTenpoTankaTekiyouKubun_2", cfIIf(apblnModifyData, P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU, apintNewTenpoTankaTekiyouKubun_2))
		apintHacchuTani_2					 = cfRequestToCInt("selHacchuTani_2", apintHacchuTani_2)
		apcurHacchuIrisu_2					 = cfRequestToCCur("txtHacchuIrisu_2", apcurHacchuIrisu_2)
		apstrShokuzaiBikou_2				 = cfNullToDefault(cfRequestToCStr("txtShokuzaiBikou_2"), cfIIf(apblnModifyData, "", apstrShokuzaiBikou_2))
		
		apcurOldHonbuBaika_3				 = cfRequestToCCur("txtOldHonbuBaika_3", apcurOldHonbuBaika_3)
		apcurOldTenpoBaika_3				 = cfRequestToCCur("txtOldTenpoBaika_3", apcurOldTenpoBaika_3)
		apintOldTenpoTankaTekiyouKubun_3	 = cfRequestToCInt("selOldTenpoTankaTekiyouKubun_3", apintOldTenpoTankaTekiyouKubun_3)
		apcurNewHonbuBaika_3				 = cfRequestToCCur("txtNewHonbuBaika_3", cfIIf(apblnModifyData, 0, apcurNewHonbuBaika_3))
		apcurNewTenpoBaika_3				 = cfRequestToCCur("txtNewTenpoBaika_3", cfIIf(apblnModifyData, 0, apcurNewTenpoBaika_3))
		apintNewTenpoTankaTekiyouKubun_3	 = cfRequestToCInt("selNewTenpoTankaTekiyouKubun_3", cfIIf(apblnModifyData, P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU, apintNewTenpoTankaTekiyouKubun_3))
		apintHacchuTani_3					 = cfRequestToCInt("selHacchuTani_3", apintHacchuTani_3)
		apcurHacchuIrisu_3					 = cfRequestToCCur("txtHacchuIrisu_3", apcurHacchuIrisu_3)
		apstrShokuzaiBikou_3				 = cfNullToDefault(cfRequestToCStr("txtShokuzaiBikou_3"), cfIIf(apblnModifyData, "", apstrShokuzaiBikou_3))
		
		'その他
		xstrCheckDataList = cfRequestToCStr("hidCheckDataList")
		If apintHanseihinKubun = P_CON_HANSEIHIN_KUBUN_HANSEIHIN Then
			aplngShiiresakiCd = 0
		End If
	Case Else
		'削除・却下は入力を無視する
		xstrCheckDataList = ""
	End Select
	
	'--------------------------------------------------
	'【tmf430】導出値を取得
	'--------------------------------------------------
	Call csOutputLogDebug("asInitialize_Confirm(confirm_vbs.asp)", "hidReflectTanka=" & cfRequestToCInt("hidReflectTanka", 0) & " / " & Request("hidReflectTanka"), apblnConst_DebugMode)
	Call csOutputLogDebug("asInitialize_Confirm(confirm_vbs.asp)", "hidReflectTanka_2=" & cfRequestToCInt("hidReflectTanka_2", 0) & " / " & Request("hidReflectTanka_2"), apblnConst_DebugMode)
	Call csOutputLogDebug("asInitialize_Confirm(confirm_vbs.asp)", "hidReflectTanka_3=" & cfRequestToCInt("hidReflectTanka_3", 0) & " / " & Request("hidReflectTanka_3"), apblnConst_DebugMode)
	apblnExistKigyoShokuzaiCd = (apintDataMode <> DATA_INS_INS)
	apblnShowShokuzaiBunrui = (apintDataMode <> DATA_INS_INS And apintGyoshaIninFlg = 1 And apintBefore_ShoriMode = P_CON_SHORI_MODE_SHOKUZAI_SHONIN)
	apcurOldTenpoBaikaResult		 = afCulculateTankaTekiyou(apcurOldHonbuBaika, apcurOldTenpoBaika, apintOldTenpoTankaTekiyouKubun)
	apcurNewTenpoBaikaResult		 = afCulculateTankaTekiyou(apcurNewHonbuBaika, apcurNewTenpoBaika, apintNewTenpoTankaTekiyouKubun)
	apcurCurrent_OldTenpoBaikaResult = afCulculateTankaTekiyou(apcurCurrent_OldHonbuBaika, apcurCurrent_OldTenpoBaika, apintCurrent_OldTenpoTankaTekiyouKubun)
	apcurCurrent_NewTenpoBaikaResult = afCulculateTankaTekiyou(apcurCurrent_NewHonbuBaika, apcurCurrent_NewTenpoBaika, apintCurrent_NewTenpoTankaTekiyouKubun)
	If apintHaisouBumonIdx = 9999 Then
		apintHaisouKubun = P_CON_HAISOU_KUBUN_TENPO_HAISOU
	End If
	If Not(afGetDaiBunruiName(apintDaiBunruiCd, apstrDaiBunruiName)) Then
		Exit Sub
	End If
	If Not(afGetChuBunruiName(apintDaiBunruiCd, apintChuBunruiCd, apstrChuBunruiName)) Then
		Exit Sub
	End If
	If apblnShowShokuzaiBunrui Then
		If Not(afGetDaiBunruiName(apintCurrent_DaiBunruiCd, apstrCurrent_DaiBunruiName)) Then
			Exit Sub
		End If
		If Not(afGetChuBunruiName(apintCurrent_DaiBunruiCd, apintCurrent_ChuBunruiCd, apstrCurrent_ChuBunruiName)) Then
			Exit Sub
		End If
	End If
	If Not(afGetTanabanName(apintTanabanCd, apstrTanabanName)) Then
		Exit Sub
	End If
	If Not(afGetShiiresakiName(aplngShiiresakiCd, apstrShiiresakiName)) Then
		Exit Sub
	End If
	If Not(afGetShiiresakiHaisouPatternName(aplngShiiresakiCd, apintHaisouPatternCd, apstrHaisouPatternName)) Then
		Exit Sub
	End If
	If Not(afGetOptionalShiiresakiHaisouPatternName(aplngShiiresakiCd, apstrOptionalHaisouPattern, apstrOptionalHaisouPatternName)) Then
		Exit Sub
	End If
	If Not(afGetTaniName(apintHacchuTani, apstrHacchuTaniName)) Then
		Exit Sub
	End If
	If Not(afGetTaniName(apintCurrent_HacchuTani, apstrCurrent_HacchuTaniName)) Then
		Exit Sub
	End If
	If Not(afGetTaniName(apintHonbuHacchuTani, apstrHonbuHacchuTaniName)) Then
		Exit Sub
	End If
	If Not(afGetTaniName(apintHonbuZaikoTani, apintHonbuZaikoTaniName)) Then
		Exit Sub
	End If
	If Not(afGetTaniName(apintTankaTani, apstrTankaTaniName)) Then
		Exit Sub
	End If
	If Not(afGetTaniName(apintCurrent_TankaTani, apstrCurrent_TankaTaniName)) Then
		Exit Sub
	End If
	If Not(afGetTaniName(apintChouriTani, apstrChouriTaniName)) Then
		Exit Sub
	End If
	If Not(afGetHaisouBumonName(apintHaisouBumonIdx, apstrHaisouBumonName)) Then
		Exit Sub
	End If
	If Not(afGetHaisouPatternName(apintHonbuHaisouPatternCd, apstrHonbuHaisouPatternName)) Then
		Exit Sub
	End If
	If Not(afGetOptionalHaisouPatternName(apstrHonbuOptionalHaisouPattern, apstrHonbuOptionalHaisouPatternName)) Then
		Exit Sub
	End If
	If apblnEnableTanka_2 Then
		apcurOldTenpoBaikaResult_2			 = afCulculateTankaTekiyou(apcurOldHonbuBaika_2, apcurOldTenpoBaika_2, apintOldTenpoTankaTekiyouKubun_2)
		apcurNewTenpoBaikaResult_2			 = afCulculateTankaTekiyou(apcurNewHonbuBaika_2, apcurNewTenpoBaika_2, apintNewTenpoTankaTekiyouKubun_2)
		apcurCurrent_OldTenpoBaikaResult_2	 = afCulculateTankaTekiyou(apcurCurrent_OldHonbuBaika_2, apcurCurrent_OldTenpoBaika_2, apintCurrent_OldTenpoTankaTekiyouKubun_2)
		apcurCurrent_NewTenpoBaikaResult_2	 = afCulculateTankaTekiyou(apcurCurrent_NewHonbuBaika_2, apcurCurrent_NewTenpoBaika_2, apintCurrent_NewTenpoTankaTekiyouKubun_2)
		If Not(afGetTaniName(apintHacchuTani_2, apstrHacchuTaniName_2)) Then
			Exit Sub
		End If
		If Not(afGetTaniName(apintCurrent_HacchuTani_2, apstrCurrent_HacchuTaniName_2)) Then
			Exit Sub
		End If
	End If
	If apblnEnableTanka_3 Then
		apcurOldTenpoBaikaResult_3			 = afCulculateTankaTekiyou(apcurOldHonbuBaika_3, apcurOldTenpoBaika_3, apintOldTenpoTankaTekiyouKubun_3)
		apcurNewTenpoBaikaResult_3			 = afCulculateTankaTekiyou(apcurNewHonbuBaika_3, apcurNewTenpoBaika_3, apintNewTenpoTankaTekiyouKubun_3)
		apcurCurrent_OldTenpoBaikaResult_3	 = afCulculateTankaTekiyou(apcurCurrent_OldHonbuBaika_3, apcurCurrent_OldTenpoBaika_3, apintCurrent_OldTenpoTankaTekiyouKubun_3)
		apcurCurrent_NewTenpoBaikaResult_3	 = afCulculateTankaTekiyou(apcurCurrent_NewHonbuBaika_3, apcurCurrent_NewTenpoBaika_3, apintCurrent_NewTenpoTankaTekiyouKubun_3)
		If Not(afGetTaniName(apintHacchuTani_3, apstrHacchuTaniName_3)) Then
			Exit Sub
		End If
		If Not(afGetTaniName(apintCurrent_HacchuTani_3, apstrCurrent_HacchuTaniName_3)) Then
			Exit Sub
		End If
	End If
	
	
	'--------------------------------------------------
	'【tmf430】マスタデータの取得
	'--------------------------------------------------
	'使用食材設定区分、食の安心情報サービス使用区分を取得
	If Not(afGetKigyoShuseiData(apintShiyouShokuzaiSetteiKubun, apintUseSafetyFoodKubun)) Then
		Exit Sub
	End If
	'食材特殊フォーマット使用フラグ、食材親CD使用フラグを取得
	If Not(afGetHacchuKihonData(apintSpecialFormatKubun, apblnEnableShokuzaiOyaCd)) Then
		Exit Sub
	End If
	'[M_発注ｺﾝﾄﾛｰﾙ]存在フラグ、小分け入力利用区分を取得
	If Not(afIsExistHacchuControl(apblnExistHacchuControl,apintKowakeNyuryokuRiyouKubun)) Then
		Exit Sub
	End If
	'食材登録ルールマスタデータを取得
	If Not(afGetRegistRule(apRegistRule)) Then
		Exit Sub
	End If
	'N価使用区分を取得
	If Not(afGetTorihikisetteiData(apblnUseNKaKubun)) Then
		Exit Sub
	End If
	If apintHanseihinKubun = P_CON_HANSEIHIN_KUBUN_HANSEIHIN Then
		'食材親CD使用フラグを上書き
		apblnEnableShokuzaiOyaCd = False
	Else
		If (apintBefore_ShoriMode = P_CON_SHORI_MODE_SHOKUZAI_SHONIN And apintDataMode = DATA_INS_INS And apstrCommandName = "imgCmdApprove") Or _
		   (apintBefore_ShoriMode = P_CON_SHORI_MODE_KIGYO_SHOKUZAI_NEW ) Or _
		   (apintBefore_ShoriMode = P_CON_SHORI_MODE_KIGYO_SHOKUZAI_FDB ) Then
			'食材親CD使用フラグ変更なし
		Else
			'食材親CD使用フラグを確認
			If Not(afValidate_EnableShokuzaiOyaCd(apblnEnableShokuzaiOyaCd)) Then
				Exit Sub
			End If
		End If
	End If
	If apstrCommandName = "imgCmdReject" Then
		'却下理由リストを取得
		If Not afGetRejectReasonList(aparrRejectReasonTbl, apintRejectReasonCnt) Then
			Exit Sub
		End If
	End If
	
	
	'--------------------------------------------------
	'【tmf430】選択フラグの更新と使用できない業態・店舗の名称取得
	'--------------------------------------------------
	If xstrCheckDataList <> "" Then
		If Not(afUpdateWork(apstrWorkCreateDate, xstrCheckDataList, xResultCode)) Then
            apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode),G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
			Exit Sub
		End If
	End If
	If Not(afGetMishiyouGyotaiNameList(apstrGyotaiNameList)) Then
		Exit Sub
	End If
	If Not(afGetMishiyouTenpoNameList(apstrTenpoNameList)) Then
		Exit Sub
	End If
	
	apstrKigyoShokuzaiCdPrefix = ""
	If Not(apRegistRule Is Nothing) Then
		apstrKigyoShokuzaiCdPrefix = apRegistRule.KigyoShokuzaiCdPrefix
	End If
	If (apintBefore_ShoriMode = P_CON_SHORI_MODE_SHOKUZAI_SHONIN And apintDataMode = DATA_INS_INS And apstrCommandName = "imgCmdApprove") Or _
	   (apintBefore_ShoriMode = P_CON_SHORI_MODE_KIGYO_SHOKUZAI_NEW ) Or _
	   (apintBefore_ShoriMode = P_CON_SHORI_MODE_KIGYO_SHOKUZAI_FDB ) Then
		'--------------------------------------------------
		'【tmf430】企業食材CDの自動付番
		'--------------------------------------------------
		If apRegistRule.IsAutoNumber() Then
			apstrKigyoShokuzaiCdSuffix = ""
			If apRegistRule.IsAutoNumberRange Then
				If Not(afGetMaxCode(apRegistRule, xMaxCode)) Then
					Exit Sub
				End If
				If xMaxCode >= apRegistRule.strCodeRangeTo Then
					If apstrFailedKigyoShokuzaiCd = "" Then
						apintDefault_ErrCd = 10
					Else
						apintDefault_ErrCd = 25
					End If
					Exit Sub
				End If
				If xMaxCode < apRegistRule.strCodeRangeFrom Then
					apstrKigyoShokuzaiCdSuffix = apRegistRule.strCodeRangeFrom
				Else
					apstrKigyoShokuzaiCdSuffix = Right("0000000000000" & (CCur(xMaxCode) + 1), apRegistRule.KigyoShokuzaiCdSuffixLength)
				End If
			End If
			If apRegistRule.IsAutoNumberGyoshaShokuzaiCd Then
				If apRegistRule.IsCodeRange Then
					apstrKigyoShokuzaiCdSuffix = Right("0000000000000" & apstrGyoshaShokuzaiCd, apRegistRule.KigyoShokuzaiCdSuffixLength)
				Else
					apstrKigyoShokuzaiCdSuffix = apstrGyoshaShokuzaiCd
				End If
				If Len(apstrKigyoShokuzaiCdSuffix) > apRegistRule.KigyoShokuzaiCdSuffixLength() Then
					'エラー・戻る許可
					apstrKigyoShokuzaiCd = apstrKigyoShokuzaiCdPrefix & apstrKigyoShokuzaiCdSuffix
					apintConfirm_ErrCd = 11
					apblnShowCommandButton = False
					Exit Sub
				End If
				If apRegistRule.IsCodeRange Then
					If apstrKigyoShokuzaiCdSuffix < apRegistRule.strCodeRangeFrom Or apstrKigyoShokuzaiCdSuffix > apRegistRule.strCodeRangeTo Then
						'エラー・戻る許可
						apstrKigyoShokuzaiCd = apstrKigyoShokuzaiCdPrefix & apstrKigyoShokuzaiCdSuffix
						apintConfirm_ErrCd = 28
						apblnShowCommandButton = False
						Exit Sub
					End If
				End If
			End If
		End If
		apstrKigyoShokuzaiCd = apstrKigyoShokuzaiCdPrefix & apstrKigyoShokuzaiCdSuffix
	End If
	
	
	'--------------------------------------------------
	'【tmf430】データチェック処理
	'--------------------------------------------------
	apstrConfirmMessage = ""
	apintConfirm_ErrCd = afValidateConfirm()
	Select Case apintConfirm_ErrCd
	Case 0
		'正常
		apblnShowCommandButton = True
	Case 20, 26
		'エラー・戻る許可
		apblnShowCommandButton = False
		Exit Sub
	Case 14, 17, 18, 19, 20, 21, 22, 27
		If apstrCommandName = "imgCmdApprove" Or apstrCommandName = "imgCmdUpdate" Then
			'エラー・戻る許可
			apblnShowCommandButton = False
		Else
			'削除・却下時はスルー
			apintConfirm_ErrCd = 0
			apblnShowCommandButton = True
		End If
	Case Else
		'エラー中断
		apintDefault_ErrCd = apintConfirm_ErrCd
		Exit Sub
	End Select
	
	'--------------------------------------------------
	'【tmf430】使用禁止設定の矛盾チェック
	'--------------------------------------------------
	apstrGyotaiList = ""
	apstrTenpoList = ""
	If apstrCommandName = "imgCmdApprove" Or apstrCommandName = "imgCmdUpdate" Then
		If apintShiyouShokuzaiSetteiKubun = P_CON_SHIYOU_SHOKUZAI_SETTEI_KUBUN_GYOTAI Or _
		   apintShiyouShokuzaiSetteiKubun = P_CON_SHIYOU_SHOKUZAI_SETTEI_KUBUN_MIX Then
			If Not(afGetMishiyouGyotaiList_ExistJisseki(apstrGyotaiList)) Then
				Exit Sub
			End If
		End If
		If apintShiyouShokuzaiSetteiKubun = P_CON_SHIYOU_SHOKUZAI_SETTEI_KUBUN_TENPO Or _
		   apintShiyouShokuzaiSetteiKubun = P_CON_SHIYOU_SHOKUZAI_SETTEI_KUBUN_MIX Then
			If Not(afGetMishiyouTenpoList_ExistJisseki(apstrTenpoList)) Then
				Exit Sub
			End If
		End If
	End If
	
	If apintConfirm_ErrCd <> 0 Then
		Exit Sub
	End If
	
	'--------------------------------------------------
	'【tmf430】確認メッセージ
	'--------------------------------------------------
	Select Case apintBefore_ShoriMode
	Case P_CON_SHORI_MODE_SHOKUZAI_SHONIN
		Select Case apstrCommandName
		Case "imgCmdApprove"
			apstrConfirmMessage = apstrConfirmMessage & "承認ボタンを押してください。"
		Case "imgCmdReject"
			apstrConfirmMessage = apstrConfirmMessage & "以下の承認データを却下する場合は、却下ボタンを押してください。<br>（※「却下理由」の記入は任意です）"
		End Select
	Case Else
		Select Case apstrCommandName
		Case "imgCmdUpdate"
            If apstrGyotaiList <> "" Or apstrTenpoList <> "" Then
			    apstrConfirmMessage = apstrConfirmMessage & "問題なければ"
            End If
			apstrConfirmMessage = apstrConfirmMessage & "更新ボタンを押してください。"
		Case "imgCmdDelete"
			apstrConfirmMessage = apstrConfirmMessage & "削除ボタンを押してください。"
		End Select
	End Select
	If apstrFailedKigyoShokuzaiCd <> "" Then
		apstrConfirmMessage = "自動付番した企業食材コード「" & apstrFailedKigyoShokuzaiCd & "」が他のユーザにより先に登録されました。再度自動付番しています。<br><br>" & apstrConfirmMessage
	Else
	    If apintExistMultiGyoshaCnt > 0 Then
	        If Not IsNull(aparrExistMultiGyoshaTbl(P_CON_COL_GYOSHA_CD, 0)) Then
	            '複数業者CD、業者食材CD存在チェックNG
	            apblnMsgShiiresaki = true
	            apstrConfirmMessage = "<span class=""Attention"">企業食材コードは既に登録済みです。</span>"
	            apstrConfirmMessage = apstrConfirmMessage & "<BR />登録済み企業食材：[" & apstrKigyoShokuzaiCd & "]" &  cfHtmlEncode(aparrExistMultiGyoshaTbl(P_CON_COL_KIGYO_SHOKUZAI_NM, 0))
	            apstrConfirmMessage = apstrConfirmMessage & "<BR />登録済み業者：[" & aparrExistMultiGyoshaTbl(P_CON_COL_GYOSHA_CD, 0) & "]" &  cfHtmlEncode(aparrExistMultiGyoshaTbl(P_CON_COL_GYOSHA_RYAKU_NM, 0))
	            apstrConfirmMessage = apstrConfirmMessage & "<BR />登録済み業者食材：[" & aparrExistMultiGyoshaTbl(P_CON_COL_GYOSHA_SHOKUZAI_CD, 0) & "]" &  cfHtmlEncode(aparrExistMultiGyoshaTbl(P_CON_COL_GYOSHA_SHOKUZAI_NM, 0))
	            apstrConfirmMessage = apstrConfirmMessage & "<BR />このまま承認処理を行う場合は<span class=""Attention"">「承認」</span>ボタンを、企業食材コードを変更する場合は<span class=""Attention"">「戻る」</span>ボタンを押下してください。"
	            apstrConfirmMessage = apstrConfirmMessage & "<BR />※このまま承認を行った場合、食材仕入先設定が必要となります。"
	        End If
	    End If
	End if
	
End Sub

Function afValidateConfirm()
'************************************************************************
'*  関数名      : Function afValidateConfirm
'*  機能概要    : データ検証処理
'*  引数        : 無し
'*  戻り値      : エラーコード
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14.8.19  新規登録で企業食材が存在する場合重複エラーとしない by 福岡
'*              : Rev 14.1.28 フジファミリーズ「食材情報検索」対応 by 内田
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xTemp
    Dim xResultCode
	
Call csOutputLogDebug("afValidateConfirm(confirm_vbs.asp)", "検証処理開始", apblnConst_DebugMode)
	
	Select Case apintBefore_ShoriMode
	Case P_CON_SHORI_MODE_SHOKUZAI_SHONIN
		'◎食材承認
		'１．企業食材CD存在チェック
        xResultCode = afValidate_ExistKigyoShokuzaiCd()
		Select Case xResultCode
		Case SQL_SUCCESS
			If apintDataMode = DATA_INS_INS Then
'				'重複エラー
'				afValidateConfirm = 14
'				Exit Function
				'新規登録で企業食材が存在する場合は、「新規(M_企業食材にある)」とする
                apintDataMode = DATA_INS_UPD
			End If
		Case SQL_DATA_NONE
			If apintDataMode <> DATA_INS_INS Then
				'削除済エラー
				afValidateConfirm = 12
				Exit Function
			End If
		Case Else
			afValidateConfirm = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
			Exit Function
		End Select
		
		'２．承認状態検証
		If Not(afGetShoninStatus(aplngShokuzaiId, xTemp)) Then
			afValidateConfirm = apintDefault_ErrCd
			Exit Function
		End If
		Select Case xTemp
		Case P_CON_SHONIN_STATUS_APPLY_NEW, P_CON_SHONIN_STATUS_APPLY_UPDATE
			'未承認
		Case P_CON_SHONIN_STATUS_REJECTED_NEW, P_CON_SHONIN_STATUS_REJECTED_UPDATE
			'却下済
			afValidateConfirm = 24
			Exit Function
		Case Else
			'承認済
			afValidateConfirm = 13
			Exit Function
		End Select
		xTemp = ""
		
        xResultCode = afValidate_ShoninStatus(xTemp)
		Select Case xResultCode
		Case SQL_SUCCESS
			If CInt(xTemp) = 1 Then
				'承認済エラー
				afValidateConfirm = 13
				Exit Function
			End If
		Case SQL_DATA_NONE
			'データ無し
			afValidateConfirm = 15
			Exit Function
		Case Else
            afValidateConfirm = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
			Exit Function

		End Select

		
		If apstrShokuzaiOyaCd <> "" Then
			'３．食材親CD存在チェック
            xResultCode = afValidate_ShokuzaiOyaCd(xTemp)
			Select Case xResultCode
			Case SQL_SUCCESS
				If CStr(xTemp) <> "" Then
					'重複エラー
					afValidateConfirm = 22
					Exit Function
				End If
			Case SQL_DATA_NONE
				'親食材なし
				afValidateConfirm = 21
				Exit Function
			Case Else
				afValidateConfirm = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
				Exit Function
			End Select
		End If
		
		If apintShokuchiKubun = P_CON_SHOKUCHI_KUBUN_IPPAN Then
			If apintSoubahinKubun = P_CON_SOUBAHIN_KUBUN_SOUBAHIN Then
				'諸口区分＝一般、相場品区分＝相場品
				'４．相場品使用区分チェック
                xResultCode = afValidate_SoubahinShiyouKubun(xTemp) 
				Select Case xResultCode 
				Case SQL_SUCCESS
					If CInt(xTemp) = 0 Then
						'相場品使用区分＝使用不可エラー
						afValidateConfirm = 17
						Exit Function
					End If
				Case SQL_DATA_NONE
					'データ無し
					afValidateConfirm = 16
					Exit Function
				Case Else
					afValidateConfirm = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
					Exit Function
				End Select
			End If
		End If
		
		If apintShiiresakiHacchuKubun > P_CON_SHIIRESAKI_HACCHU_KUBUN_WEB Then
			'仕入先発注区分 > 2
			'５．業者企業食材CD存在チェック
            xResultCode = afValidate_ExistGyoshaKigyoShokuzaiCd()
			Select Case xResultCode
			Case SQL_SUCCESS
				'重複エラー
				afValidateConfirm = 19
				Exit Function
			Case SQL_DATA_NONE
			Case Else
				afValidateConfirm = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
				Exit Function
			End Select
		End If
		'６．配送パターン設定チェック
        xResultCode = afValidate_RemovedHaisouPatternNoUsed() 
		Select Case xResultCode
		Case SQL_SUCCESS
			'設定から外した配送パターンに、発注締前の配送パターンのデータが存在
			afValidateConfirm = 27
			Exit Function
		Case SQL_DATA_NONE
        Case Else
			afValidateConfirm = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
			Exit Function
		End Select
		
        If apintDataMode = DATA_INS_UPD Then
            '複数業者CD、業者食材CD登録チェック　
            xResultCode = afValidate_ExistMultiGyoshaKigyoShokuzaiCd()
	        Select Case xResultCode
            Case SQL_SUCCESS
            Case SQL_DATA_NONE
	        Case Else
		        afValidateConfirm = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		        Exit Function
	        End Select
        End If
		
		'食材承認ここまで◎
	'----------------------------------------------------------------------------------------
	Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_SHOKUZAI
		'◎企業食材マスタ(食材)
		'１．企業食材CD存在チェック
        xResultCode = afValidate_ExistKigyoShokuzaiCd()
		Select Case xResultCode
		Case SQL_SUCCESS
			If apintDataMode = DATA_INS_INS_ICHIRAN Then
				'重複エラー
				afValidateConfirm = 14
				Exit Function
			End If
		Case SQL_DATA_NONE
			'削除済エラー
			If apintDataMode <> DATA_INS_INS_ICHIRAN Then
				'削除済エラー
				afValidateConfirm = 12
				Exit Function
			End If
		Case Else
			afValidateConfirm = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
			Exit Function
		End Select
		
		If apstrShokuzaiOyaCd <> "" Then
			'２．食材親CD存在チェック
            xResultCode = afValidate_ShokuzaiOyaCd(xTemp)
			Select Case xResultCode
			Case SQL_SUCCESS
				If CStr(xTemp) <> "" Then
					'重複エラー
					afValidateConfirm = 22
					Exit Function
				End If
			Case SQL_DATA_NONE
				'親食材なし
				afValidateConfirm = 21
				Exit Function
			Case Else
				afValidateConfirm = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
				Exit Function
			End Select
		End If
		
		If apintShokuchiKubun = P_CON_SHOKUCHI_KUBUN_IPPAN Then
			If apintSoubahinKubun = P_CON_SOUBAHIN_KUBUN_SOUBAHIN Then
				'諸口区分＝一般、相場品区分＝相場品
				'３．相場品使用区分チェック
                xResultCode = afValidate_SoubahinShiyouKubun(xTemp) 
				Select Case xResultCode 
				Case SQL_SUCCESS
					If CInt(xTemp) = 0 Then
						'相場品使用区分＝使用不可エラー
						afValidateConfirm = 17
						Exit Function
					End If
				Case SQL_DATA_NONE
					'データ無し
					afValidateConfirm = 16
					Exit Function
				Case Else
					afValidateConfirm = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
					Exit Function
				End Select
			End If
		End If
		
		If apintShiiresakiHacchuKubun > P_CON_SHIIRESAKI_HACCHU_KUBUN_WEB Then
			'仕入先発注区分 > 2
			'４．業者企業食材CD存在チェック
            xResultCode = afValidate_ExistGyoshaKigyoShokuzaiCd()
			Select Case xResultCode
			Case SQL_SUCCESS
				'重複エラー
				afValidateConfirm = 19
				Exit Function
			Case SQL_DATA_NONE
			Case Else
				afValidateConfirm = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
				Exit Function
			End Select
		End If
		
		If apstrCommandName = "imgCmdDelete" Then
			'５．食材地区単価・食材店舗単価設定チェック
            xResultCode = afValidate_ExistShokuzaiTanka()
			Select Case xResultCode 
			Case SQL_SUCCESS
				'設定有エラー
				afValidateConfirm = 20
				Exit Function
			Case SQL_DATA_NONE
			Case Else
				afValidateConfirm = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
				Exit Function
			End Select
			
			'６．企業食材の使用実績存在チェック
            xResultCode = afValidate_ExistJisseki()
			Select Case xResultCode 
			Case SQL_SUCCESS
				'実績有エラー
				afValidateConfirm = 26
				Exit Function
			Case SQL_DATA_NONE
			Case Else
				afValidateConfirm = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
				Exit Function
			End Select
		End If
		
		'７．配送パターン設定チェック
        xResultCode = afValidate_RemovedHaisouPatternNoUsed() 
		Select Case xResultCode
		Case SQL_SUCCESS
			'設定から外した配送パターンに、発注締前の配送パターンのデータが存在
			afValidateConfirm = 27
			Exit Function
		Case SQL_DATA_NONE
        Case Else
			afValidateConfirm = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
			Exit Function
		End Select
		
		'企業食材マスタ(食材)ここまで◎
	Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_HANSEIHIN
		'◎企業食材マスタ(半製品)
		'１．企業食材CD存在チェック
        xResultCode = afValidate_ExistKigyoShokuzaiCd()
		Select Case xResultCode
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			'削除済エラー
			afValidateConfirm = 12
			Exit Function
		Case Else
			afValidateConfirm = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
			Exit Function
		End Select
		
		If apstrCommandName = "imgCmdDelete" Then
			'２．企業食材の使用実績存在チェック
            xResultCode = afValidate_ExistJisseki()
			Select Case xResultCode 
			Case SQL_SUCCESS
				'実績有エラー
				afValidateConfirm = 26
				Exit Function
			Case SQL_DATA_NONE
			Case Else
				afValidateConfirm = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
				Exit Function
			End Select
		End If
		
		'３．配送パターン設定チェック
        xResultCode = afValidate_RemovedHaisouPatternNoUsed() 
		Select Case xResultCode
		Case SQL_SUCCESS
			'設定から外した配送パターンに、発注締前の配送パターンのデータが存在
			afValidateConfirm = 27
			Exit Function
		Case SQL_DATA_NONE
        Case Else
			afValidateConfirm = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
			Exit Function
		End Select
		'企業食材マスタ(半製品)ここまで◎
	'----------------------------------------------------------------------------------------
	Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_NEW, P_CON_SHORI_MODE_KIGYO_SHOKUZAI_FDB
		'◎企業食材マスタ(新規登録)
		'１．企業食材CD存在チェック
        xResultCode = afValidate_ExistKigyoShokuzaiCd()
		Select Case xResultCode
		Case SQL_SUCCESS
			'重複エラー
			afValidateConfirm = 14
			Exit Function
		Case SQL_DATA_NONE
		Case Else
			afValidateConfirm = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
			Exit Function
		End Select

		If apintHanseihinKubun = P_CON_HANSEIHIN_KUBUN_SHOKUZAI Then
			If apstrShokuzaiOyaCd <> "" Then
				'２．食材親CD存在チェック
                xResultCode = afValidate_ShokuzaiOyaCd(xTemp)
			    Select Case xResultCode
			    Case SQL_SUCCESS
				    If CStr(xTemp) <> "" Then
					    '重複エラー
					    afValidateConfirm = 22
					    Exit Function
				    End If
			    Case SQL_DATA_NONE
				    '親食材なし
				    afValidateConfirm = 21
				    Exit Function
			    Case Else
				    afValidateConfirm = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
				    Exit Function
			    End Select
			End If
			
			'３．業者企業食材CD存在チェック
            xResultCode = afValidate_ExistGyoshaKigyoShokuzaiCd()
			Select Case xResultCode
			Case SQL_SUCCESS
				'重複エラー
				afValidateConfirm = 19
				Exit Function
			Case SQL_DATA_NONE
			Case Else
				afValidateConfirm = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
				Exit Function
			End Select
			
			Select Case apintShokuchiKubun
			Case P_CON_SHOKUCHI_KUBUN_IPPAN
				If apintSoubahinKubun = P_CON_SOUBAHIN_KUBUN_SOUBAHIN Then
					'諸口区分＝一般、相場品区分＝相場品
					'４-1．相場品使用区分チェック
                    xResultCode = afValidate_SoubahinShiyouKubun(xTemp) 
				    Select Case xResultCode 
				    Case SQL_SUCCESS
					    If CInt(xTemp) = 0 Then
						    '相場品使用区分＝使用不可エラー
						    afValidateConfirm = 17
						    Exit Function
					    End If
				    Case SQL_DATA_NONE
					    'データ無し
					    afValidateConfirm = 16
					    Exit Function
				    Case Else
					    afValidateConfirm = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
					    Exit Function
				    End Select
				End If
			Case P_CON_SHOKUCHI_KUBUN_SHOKUCHI
				'諸口区分＝諸口、登録時
			End Select
		End If
		'企業食材マスタ(新規登録)ここまで◎
	'----------------------------------------------------------------------------------------
	Case P_CON_SHORI_MODE_GYOSHA_KIGYO_SHOKUZAI
		'◎業者企業食材マスタ
		'１．業者企業食材CD存在チェック
        xResultCode = afValidate_ExistGyoshaKigyoShokuzaiCd()
		Select Case xResultCode
		Case SQL_SUCCESS
			'重複エラー
			afValidateConfirm = 19
			Exit Function
		Case SQL_DATA_NONE
		Case Else
			afValidateConfirm = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
			Exit Function
		End Select
		
		Select Case apintShokuchiKubun
		Case P_CON_SHOKUCHI_KUBUN_IPPAN
			If apintSoubahinKubun = P_CON_SOUBAHIN_KUBUN_SOUBAHIN Then
				'諸口区分＝一般、相場品区分＝相場品
				'２-1．相場品使用区分チェック
                xResultCode = afValidate_SoubahinShiyouKubun(xTemp) 
				Select Case xResultCode 
				Case SQL_SUCCESS
					If CInt(xTemp) = 0 Then
						'相場品使用区分＝使用不可エラー
						afValidateConfirm = 17
						Exit Function
					End If
				Case SQL_DATA_NONE
					'データ無し
					afValidateConfirm = 16
					Exit Function
				Case Else
					afValidateConfirm = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
					Exit Function
				End Select
			End If
		Case P_CON_SHOKUCHI_KUBUN_SHOKUCHI
			'諸口区分＝諸口、登録時
		End Select
		
		'３．配送パターン設定チェック
        xResultCode = afValidate_RemovedHaisouPatternNoUsed() 
		Select Case xResultCode
		Case SQL_SUCCESS
			'設定から外した配送パターンに、発注締前の配送パターンのデータが存在
			afValidateConfirm = 27
			Exit Function
		Case SQL_DATA_NONE
        Case Else
			afValidateConfirm = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
			Exit Function
		End Select
		
		'業者企業食材マスタここまで◎
	End Select
	
	afValidateConfirm = 0
	
End Function

Function afGetMishiyouGyotaiNameList(ByRef rstrGyotaiNameList)
'************************************************************************
'*  関数名      : Function afGetMishiyouGyotaiNameList
'*  機能概要    : 使用できない業態名称のリストを取得する
'*  引数        : ByRef rstrGyotaiNameList：使用できない業態名称リスト（カンマ区切り）(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
    Dim xResultCode
	
	afGetMishiyouGyotaiNameList = False
	rstrGyotaiNameList = ""
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [名称]"
	xSql = xSql & " FROM [WTM_使用食材設定] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [店舗CD] = 0"
	xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 0"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時…Varchar(19)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetMishiyouGyotaiNameList(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		For xIdx = 0 To xTempCnt - 1
			If rstrGyotaiNameList <> "" Then
				rstrGyotaiNameList = rstrGyotaiNameList & ","
			End If
			rstrGyotaiNameList = rstrGyotaiNameList & CStr(xTempTbl(0, xIdx))
		Next
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select

	Set xParameterList = Nothing
	
	afGetMishiyouGyotaiNameList = True
	
End Function

Function afGetMishiyouTenpoNameList(ByRef rstrTenpoNameList)
'************************************************************************
'*  関数名      : Function afGetMishiyouTenpoNameList
'*  機能概要    : 使用できない店舗名称のリストを取得する
'*  引数        : ByRef rstrTenpoNameList：使用できない店舗名称リスト（カンマ区切り）(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
    Dim xResultCode
	
	afGetMishiyouTenpoNameList = False
	rstrTenpoNameList = ""
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [名称]"
	xSql = xSql & " FROM [WTM_使用食材設定] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [店舗CD] > 0"
	xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 0"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時…Varchar(19)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetMishiyouTenpoNameList(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		For xIdx = 0 To xTempCnt - 1
			If rstrTenpoNameList <> "" Then
				rstrTenpoNameList = rstrTenpoNameList & ","
			End If
			rstrTenpoNameList = rstrTenpoNameList & CStr(xTempTbl(0, xIdx))
		Next
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select
	
	Set xParameterList = Nothing
	
	afGetMishiyouTenpoNameList = True
	
End Function




'******
'*----- データ検証処理の関数群
'******


Function afValidate_ExistKigyoShokuzaiCd()
'************************************************************************
'*  関数名      : Function afValidate_ExistKigyoShokuzaiCd
'*  機能概要    : 企業食材CD存在チェック
'*  引数        : 無し
'*  戻り値      : SQL_SUCCESS     : 成功(データあり)
'*              : SQL_DATA_NONE   : データ無し
'*              : SQL_NG_TIMEOUT  : 異常終了(タイムアウト)
'*              : SQL_NG_DEADLOCK : 異常終了(デッドロック)
'*              : SQL_NG          : 異常終了(その他のエラー)
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_企業食材]"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
	
	afValidate_ExistKigyoShokuzaiCd = cfIsExistData_CPT(xSql, xParameterList, "afValidate_ExistKigyoShokuzaiCd(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function

Function afValidate_ShokuzaiOyaCd(ByRef rValue)
'************************************************************************
'*  関数名      : Function afValidate_ShokuzaiOyaCd
'*  機能概要    : 食材親CDチェック
'*  引数        : ByRef rValue : 食材親CDの食材の、[食材親CD]
'*  戻り値      : SQL_SUCCESS     : 成功(データあり)
'*              : SQL_DATA_NONE   : データ無し
'*              : SQL_NG_TIMEOUT  : 異常終了(タイムアウト)
'*              : SQL_NG_DEADLOCK : 異常終了(デッドロック)
'*              : SQL_NG          : 異常終了(その他のエラー)
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " ISNULL([食材親CD], '') AS 食材親親CD"
	xSql = xSql & " FROM [M_企業食材]"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrShokuzaiOyaCd, 13)		'企業食材CD:Varchar(13)
	
	afValidate_ShokuzaiOyaCd = cfSelectFirstData_CPT(xSql, xParameterList, rValue, "afValidate_ShokuzaiOyaCd(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function


Function afValidate_ExistGyoshaKigyoShokuzaiCd()
'************************************************************************
'*  関数名      : Function afValidate_ExistGyoshaKigyoShokuzaiCd
'*  機能概要    : 業者企業食材CD存在チェック
'*  引数        : 無し
'*  戻り値      : SQL_SUCCESS     : 成功(データあり)
'*              : SQL_DATA_NONE   : データ無し
'*              : SQL_NG_TIMEOUT  : 異常終了(タイムアウト)
'*              : SQL_NG_DEADLOCK : 異常終了(デッドロック)
'*              : SQL_NG          : 異常終了(その他のエラー)
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_業者企業食材]"
	xSql = xSql & " WHERE [業者CD] = ?"
	xSql = xSql & " AND [業者食材CD] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [食材ID] <> ?"
	Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)			'業者CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)		'業者食材CD:Varchar(13)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngShokuzaiId, 12, 0)			'食材ID:Numeric(12, 0)
	
	afValidate_ExistGyoshaKigyoShokuzaiCd = cfIsExistData_CPT(xSql, xParameterList, "afValidate_ExistGyoshaKigyoShokuzaiCd(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function

Function afValidate_ExistMultiGyoshaKigyoShokuzaiCd()
'************************************************************************
'*  関数名      : Function afValidate_ExistMultiGyoshaKigyoShokuzaiCd
'*  機能概要    : 複数業者CD、業者食材CD存在チェック
'*  引数        : 無し
'*  戻り値      : SQL_SUCCESS     : 成功(データあり)
'*              : SQL_DATA_NONE   : データ無し
'*              : SQL_NG_TIMEOUT  : 異常終了(タイムアウト)
'*              : SQL_NG_DEADLOCK : 異常終了(デッドロック)
'*              : SQL_NG          : 異常終了(その他のエラー)
'*  備考        :
'*  更新履歴    : Rev 14.1.28 フジファミリーズ「食材情報検索」対応 by 内田
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & "  MIN(業者CD)"
	xSql = xSql & " ,MIN(仕入先略称)"
	xSql = xSql & " ,MIN(業者食材CD)"
	xSql = xSql & " ,MIN(業者食材名称)"
	xSql = xSql & " ,MIN(企業食材名称)"
	xSql = xSql & " FROM [M_業者企業食材]"
	xSql = xSql & " LEFT JOIN [M_企業仕入先]"
	xSql = xSql & "     ON [M_業者企業食材].[企業CD] = [M_企業仕入先].[企業CD]"
	xSql = xSql & "    AND [M_業者企業食材].[業者CD] = [M_企業仕入先].[仕入先CD]"
	xSql = xSql & " WHERE [M_業者企業食材].[企業CD] = ?"
	xSql = xSql & " AND [M_業者企業食材].[企業食材CD] = ?"
	xSql = xSql & " AND [M_業者企業食材].[企業食材名称] <> ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)	    '企業食材CD:Varchar(13)
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiName, 50)	    '企業食材名称:Varchar(50, 0)

	afValidate_ExistMultiGyoshaKigyoShokuzaiCd = cfSelectArrayData_CPT(xSql, xParameterList, apintExistMultiGyoshaCnt, aparrExistMultiGyoshaTbl, "afValidate_ExistMultiGyoshaKigyoShokuzaiCd(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function

Function afValidate_RemovedHaisouPatternNoUsed()
'************************************************************************
'*  関数名      : Function afValidate_RemovedHaisouPatternNoUsed
'*  機能概要    : 発注締前の配送パターンのデータ有無
'*  引数        : 無し
'*  戻り値      : SQL_SUCCESS     : 成功(データあり)
'*              : SQL_DATA_NONE   : データ無し
'*              : SQL_NG_TIMEOUT  : 異常終了(タイムアウト)
'*              : SQL_NG_DEADLOCK : 異常終了(デッドロック)
'*              : SQL_NG          : 異常終了(その他のエラー)
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xNewList
	Dim xOldList
	Dim xLossList()
	Dim xLossCount
	Dim xHaisouPatternCd
	Dim xFlg
	Dim xSql
	Dim xParameterList
	Dim xTempShiireCnt
	Dim xTempShiireTbl()
	Dim xTempShiireResult
	Dim xTempHonbuCnt
	Dim xTempHonbuTbl()
	Dim xTempHonbuResult
	Dim xHtml
	Dim xIdx
	
	afValidate_RemovedHaisouPatternNoUsed = SQL_DATA_NONE
	
	apstrHaisouPatternRemoveErrorInfo = ""
	
	If apintHanseihinKubun = P_CON_HANSEIHIN_KUBUN_SHOKUZAI Then
		'仕入先配送パターンリスト比較
		xNewList = afGetPatternList(apintHaisouPatternCd, apstrOptionalHaisouPattern)
		xOldList = afGetPatternList(apintOldHaisouPatternCd, apstrOldOptionalHaisouPattern)
		Erase xLossList
		xLossCount = 0
		For Each xHaisouPatternCd In xOldList
			xFlg = True
			For xIdx = 0 To UBound(xNewList)
				If xHaisouPatternCd = xNewList(xIdx) Then
					xFlg = False
				End If
			Next
			If xFlg Then
				ReDim Preserve xLossList(xLossCount)
				xLossList(xLossCount) = xHaisouPatternCd
				xLossCount = xLossCount + 1
			End If
		Next
		If xLossCount > 0 Then
			For xIdx = 0 To UBound(xLossList)
				Call csOutputLogDebug("afValidate_RemovedHaisouPatternNoUsed(confirm_vbs.asp)", "仕入先配送パターン:LossList(" & xIdx & ")=" & xLossList(xIdx), apblnConst_DebugMode)
			Next
			
			Set xParameterList = New ParameterList
			'SQL文
			xSql = "SELECT"
			xSql = xSql & " 実績データ.[配送ﾊﾟﾀｰﾝCD]"
			xSql = xSql & ",CASE 実績データ.[配送ﾊﾟﾀｰﾝCD] WHEN 0 THEN '基本配送' ELSE ISNULL([M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝ名称],'') END AS 配送ﾊﾟﾀｰﾝ名称"
			xSql = xSql & " FROM "
			xSql = xSql & "(SELECT"
			xSql = xSql & " [企業CD],[仕入先CD],[企業食材CD],[配送ﾊﾟﾀｰﾝCD]"
			xSql = xSql & " FROM [H_発注F]"
			xSql = xSql & " WHERE [発注締ﾌﾗｸﾞ] = 0"
			xSql = xSql & " AND [発注数量] <> 0"
			xSql = xSql & ") AS 実績データ"
			xSql = xSql & " LEFT JOIN [M_仕入先配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
			xSql = xSql & " ON [M_仕入先配送ﾊﾟﾀｰﾝ].[企業CD] = 実績データ.[企業CD]"
			xSql = xSql & " AND [M_仕入先配送ﾊﾟﾀｰﾝ].[仕入先CD] = 実績データ.[仕入先CD]"
			xSql = xSql & " AND [M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD] = 実績データ.[配送ﾊﾟﾀｰﾝCD]"
			xSql = xSql & " WHERE 実績データ.[企業CD] = ?"
			Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
			xSql = xSql & " AND 実績データ.[企業食材CD] = ?"
			Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
			xSql = xSql & " AND 実績データ.[配送ﾊﾟﾀｰﾝCD] IN ("
			For xIdx = 0 To UBound(xLossList)
				If xIdx > 0 Then
					xSql = xSql & ", "
				End If
				xSql = xSql & "?"
				Call xParameterList.AddNumeric(Trim(xLossList(xIdx)), 4, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
			Next
			xSql = xSql & ")"
			
			xTempShiireResult = cfSelectArrayData_CPT(xSql, xParameterList, xTempShiireCnt, xTempShiireTbl, "afValidate_RemovedHaisouPatternNoUsed(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
			Set xParameterList = Nothing
			
			If afValidate_RemovedHaisouPatternNoUsed = SQL_DATA_NONE Then
				afValidate_RemovedHaisouPatternNoUsed = xTempShiireResult
			End If
            Select Case afValidate_RemovedHaisouPatternNoUsed
            Case SQL_SUCCESS
            Case SQL_DATA_NONE
            Case Else
				Exit Function
			End Select
		End If
		
	End If
	
	If apintHaisouBumonIdx > 0 Then
		'本部配送パターンリスト比較
		xNewList = afGetPatternList(apintHonbuHaisouPatternCd, apstrHonbuOptionalHaisouPattern)
		xOldList = afGetPatternList(apintOldHonbuHaisouPatternCd, apstrOldHonbuOptionalHaisouPattern)
		Erase xLossList
		xLossCount = 0
		For Each xHaisouPatternCd In xOldList
			xFlg = True
			For xIdx = 0 To UBound(xNewList)
				If xHaisouPatternCd = xNewList(xIdx) Then
					xFlg = False
				End If
			Next
			If xFlg Then
				ReDim Preserve xLossList(xLossCount)
				xLossList(xLossCount) = xHaisouPatternCd
				xLossCount = xLossCount + 1
			End If
		Next
		If xLossCount > 0 Then
			For xIdx = 0 To UBound(xLossList)
				Call csOutputLogDebug("afValidate_RemovedHaisouPatternNoUsed(confirm_vbs.asp)", "本部配送パターン:LossList(" & xIdx & ")=" & xLossList(xIdx), apblnConst_DebugMode)
			Next
			
			Set xParameterList = New ParameterList
			'SQL文
			xSql = "SELECT"
			xSql = xSql & " 実績データ.[配送ﾊﾟﾀｰﾝCD]"
			xSql = xSql & ",CASE 実績データ.[配送ﾊﾟﾀｰﾝCD] WHEN 0 THEN '基本配送' ELSE ISNULL([M_配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝ名称],'') END AS 配送ﾊﾟﾀｰﾝ名称"
			xSql = xSql & " FROM "
			xSql = xSql & "(SELECT"
			xSql = xSql & " [企業CD],[本部配送部門CD],[企業食材CD],[配送ﾊﾟﾀｰﾝCD]"
			xSql = xSql & " FROM [H_発注F]"
			xSql = xSql & " WHERE [発注締ﾌﾗｸﾞ] = 0"
			xSql = xSql & " AND [発注数量] <> 0"
			xSql = xSql & ") AS 実績データ"
			xSql = xSql & " LEFT JOIN [M_配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
			xSql = xSql & " ON [M_配送ﾊﾟﾀｰﾝ].[企業CD] = 実績データ.[企業CD]"
			xSql = xSql & " AND [M_配送ﾊﾟﾀｰﾝ].[配送部門CD] = 実績データ.[本部配送部門CD]"
			xSql = xSql & " AND [M_配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD] = 実績データ.[配送ﾊﾟﾀｰﾝCD]"
			xSql = xSql & " WHERE 実績データ.[企業CD] = ?"
			Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
			xSql = xSql & " AND 実績データ.[企業食材CD] = ?"
			Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
			xSql = xSql & " AND 実績データ.[配送ﾊﾟﾀｰﾝCD] IN ("
			For xIdx = 0 To UBound(xLossList)
				If xIdx > 0 Then
					xSql = xSql & ", "
				End If
				xSql = xSql & "?"
				Call xParameterList.AddNumeric(Trim(xLossList(xIdx)), 4, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
			Next
			xSql = xSql & ")"
			
			xTempHonbuResult = cfSelectArrayData_CPT(xSql, xParameterList, xTempHonbuCnt, xTempHonbuTbl, "afValidate_RemovedHaisouPatternNoUsed(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
			Set xParameterList = Nothing
			
            Select Case xTempHonbuResult
            Case SQL_SUCCESS
			    If afValidate_RemovedHaisouPatternNoUsed = SQL_DATA_NONE Then
				    afValidate_RemovedHaisouPatternNoUsed = xTempHonbuResult
			    End If
            Case SQL_DATA_NONE
            Case Else
                afValidate_RemovedHaisouPatternNoUsed = xTempHonbuResult
				Exit Function
			End Select
		End If
	End If
	xHtml = ""
	If afValidate_RemovedHaisouPatternNoUsed = SQL_SUCCESS Then
		xHtml = xHtml & "<table style='color:red;font-weight:bold'>"
		xHtml = xHtml & "<colgroup>"
		xHtml = xHtml & "<col width='46px'>"
		xHtml = xHtml & "<col width='*'>"
		xHtml = xHtml & "</colgroup>"
		If xTempShiireResult = SQL_SUCCESS Then
			For xIdx = 0 To xTempShiireCnt - 1
				xHtml = xHtml & "<tr>"
				xHtml = xHtml & "<td class='right'>" & CStr(xTempShiireTbl(0, xIdx)) & "）　</td>"
				xHtml = xHtml & "<td class='left'>" & CStr(xTempShiireTbl(1, xIdx)) & "</td>"
				xHtml = xHtml & "</tr>"
			Next
		End If
		If xTempHonbuResult = SQL_SUCCESS Then
			For xIdx = 0 To xTempHonbuCnt - 1
				xHtml = xHtml & "<tr>"
				xHtml = xHtml & "<td class='right'>" & CStr(xTempHonbuTbl(0, xIdx)) & "）　</td>"
				xHtml = xHtml & "<td class='left'>" & CStr(xTempHonbuTbl(1, xIdx)) & "</td>"
				xHtml = xHtml & "</tr>"
			Next
		End If
		xHtml = xHtml & "</table>"
	End If
	apstrHaisouPatternRemoveErrorInfo = xHtml
	
End Function

Function afGetPatternList(ByVal vintHaisouPatternCd, ByVal vstrOptionalHaisouPattern)
'************************************************************************
'*  関数名      : Function afGetPatternList
'*  機能概要    : 配送パターンリストの作成処理
'*  引数        : ByVal vintHaisouPatternCd
'*              : ByVal vstrOptionalHaisouPattern
'*  戻り値      : 配送パターンリスト
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	Dim xPatternList()
	Dim xHaisouPatternCd
	
	ReDim Preserve xPatternList(0)
	xPatternList(0) = CStr(vintHaisouPatternCd)
	If vstrOptionalHaisouPattern <> "" Then
		For Each xHaisouPatternCd In Split(vstrOptionalHaisouPattern, ",")
			ReDim Preserve xPatternList(UBound(xPatternList) + 1)
			xPatternList(UBound(xPatternList)) = xHaisouPatternCd
		Next
	End If
	
	afGetPatternList = xPatternList
	
End Function

Function afValidate_ExistJisseki()
'************************************************************************
'*  関数名      : Function afValidate_ExistJisseki
'*  機能概要    : 企業食材の使用実績存在チェック
'*  引数        : 無し
'*  戻り値      : SQL_SUCCESS     : 成功(データあり)
'*              : SQL_DATA_NONE   : データ無し
'*              : SQL_NG_TIMEOUT  : 異常終了(タイムアウト)
'*              : SQL_NG_DEADLOCK : 異常終了(デッドロック)
'*              : SQL_NG          : 異常終了(その他のエラー)
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afValidate_ExistJisseki = SQL_NG
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [企業食材CD]"
	xSql = xSql & " FROM [G_在庫F] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
	xSql = xSql & " "
	xSql = xSql & "UNION ALL"
	xSql = xSql & " "
	xSql = xSql & "SELECT"
	xSql = xSql & " [企業食材CD]"
	xSql = xSql & " FROM [H_発注F] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
	xSql = xSql & " "
	xSql = xSql & "UNION ALL"
	xSql = xSql & " "
	xSql = xSql & "SELECT"
	xSql = xSql & " [企業食材CD]"
	xSql = xSql & " FROM [H_発注予定F] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
	xSql = xSql & " "
	xSql = xSql & "UNION ALL"
	xSql = xSql & " "
	xSql = xSql & "SELECT"
	xSql = xSql & " [企業食材CD]"
	xSql = xSql & " FROM [S_仕入伝票HF] WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN [S_仕入伝票MF] WITH(NOLOCK)"
	xSql = xSql & " ON [S_仕入伝票MF].[企業CD] = [S_仕入伝票HF].[企業CD]"
	xSql = xSql & " AND [S_仕入伝票MF].[企業伝票番号] = [S_仕入伝票HF].[企業伝票番号]"
	xSql = xSql & " WHERE [S_仕入伝票MF].[企業CD] = ?"
	xSql = xSql & " AND [S_仕入伝票MF].[企業食材CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
	xSql = xSql & " "
	xSql = xSql & "UNION ALL"
	xSql = xSql & " "
	xSql = xSql & "SELECT"
	xSql = xSql & " [企業食材CD]"
	xSql = xSql & " FROM [G_入荷予定F] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
	xSql = xSql & " "
	xSql = xSql & "UNION ALL"
	xSql = xSql & " "
	xSql = xSql & "SELECT"
	xSql = xSql & " [企業食材CD]"
	xSql = xSql & " FROM [S_入出荷予定伝票HF] WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN [S_入出荷予定伝票MF] WITH(NOLOCK)"
	xSql = xSql & " ON [S_入出荷予定伝票MF].[企業CD] = [S_入出荷予定伝票HF].[企業CD]"
	xSql = xSql & " AND [S_入出荷予定伝票MF].[企業伝票番号] = [S_入出荷予定伝票HF].[企業伝票番号]"
	xSql = xSql & " WHERE [S_入出荷予定伝票MF].[企業CD] = ?"
	xSql = xSql & " AND [S_入出荷予定伝票MF].[企業食材CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
	
	afValidate_ExistJisseki = cfIsExistData_CPT(xSql, xParameterList, "afValidate_ExistJisseki(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function


Function afGetMishiyouGyotaiList_ExistJisseki(ByRef rstrGyotaiList)
'************************************************************************
'*  関数名      : Function afGetMishiyouGyotaiList_ExistJisseki
'*  機能概要    : 実績のある未使用業態のリストを取得する
'*  引数        : ByRef rstrGyotaiList：実績のある未使用業態の業態CDリスト（カンマ区切り）(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.6.28  No.16_023 発注締不正防止対応分 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
    Dim xResultCode
	
	afGetMishiyouGyotaiList_ExistJisseki = False
	rstrGyotaiList = ""
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [業態CD]"
	xSql = xSql & " FROM [WTM_使用食材設定] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [店舗CD] = 0"
	xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 0"
	xSql = xSql & " AND NOT EXISTS "
	xSql = xSql & "(SELECT *"
	xSql = xSql & " FROM [M_使用食材選択] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_使用食材選択].[企業CD] = ?"
	xSql = xSql & " AND [M_使用食材選択].[KeyCD] = [WTM_使用食材設定].[業態CD]"
	xSql = xSql & " AND [M_使用食材選択].[区分] = 0"
	xSql = xSql & " AND [M_使用食材選択].[企業食材CD] = ?"
	xSql = xSql & ")"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時…Varchar(19)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)		'業者食材CD:Varchar(13)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetMishiyouGyotaiList_ExistJisseki(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		afGetMishiyouGyotaiList_ExistJisseki = True
		Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select

    For xIdx = 0 To xTempCnt - 1
        xParameterList.Clear()
        xSql = ""
        xSql = xSql & " SELECT "
        xSql = xSql & " [企業食材CD] "
        xSql = xSql & " FROM [H_発注F] WITH(NOLOCK)"
        xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK)"
		xSql = xSql & " ON [M_店舗].[企業CD] = [H_発注F].[企業CD]"
		xSql = xSql & " AND [M_店舗].[店舗CD] = [H_発注F].[店舗CD]"
        xSql = xSql & " WHERE [H_発注F].[企業CD] = ?"
        xSql = xSql & " AND [M_店舗].[業態CD] = ?"
        xSql = xSql & " AND [企業食材CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		Call xParameterList.AddNumeric(xTempTbl(0, xIdx), 8, 0)			'業態CD:Numeric(8, 0)
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
        xSql = xSql & " AND [発注締ﾌﾗｸﾞ] = 0"
        xSql = xSql & " AND [発注数量] > 0"

        xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afGetMishiyouGyotaiList_ExistJisseki(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
			If rstrGyotaiList <> "" Then
				rstrGyotaiList = rstrGyotaiList & ","
			End If
			rstrGyotaiList = rstrGyotaiList & CStr(xTempTbl(0, xIdx))
            apintConfirm_ErrCd = 29
		    apblnShowCommandButton = False
        Case SQL_DATA_NONE
        Case Else
            'SQL_NG
            apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
			Set xParameterList = Nothing
			Exit Function
        End Select

    Next

    If apintConfirm_ErrCd = 29 Then
        Set xParameterList = Nothing

	    afGetMishiyouGyotaiList_ExistJisseki = True
        Exit Function
    End If
	
	For xIdx = 0 To xTempCnt - 1
		xParameterList.Clear()
		'SQL文
		xSql = ""
		xSql = xSql & "SELECT"
		xSql = xSql & " [企業食材CD]"
		xSql = xSql & " FROM [G_在庫F] WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN [M_店舗] WITH(NOLOCK)"
		xSql = xSql & " ON [M_店舗].[企業CD] = [G_在庫F].[企業CD]"
		xSql = xSql & " AND [M_店舗].[店舗CD] = [G_在庫F].[店舗CD]"
		xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
		xSql = xSql & " AND [M_店舗].[業態CD] = ?"
		xSql = xSql & " AND [G_在庫F].[企業食材CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		Call xParameterList.AddNumeric(xTempTbl(0, xIdx), 8, 0)			'業態CD:Numeric(4, 0)
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
		xSql = xSql & " "
		xSql = xSql & "UNION ALL"
		xSql = xSql & " "
		xSql = xSql & "SELECT"
		xSql = xSql & " [企業食材CD]"
		xSql = xSql & " FROM [H_発注F] WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN [M_店舗] WITH(NOLOCK)"
		xSql = xSql & " ON [M_店舗].[企業CD] = [H_発注F].[企業CD]"
		xSql = xSql & " AND [M_店舗].[店舗CD] = [H_発注F].[店舗CD]"
		xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
		xSql = xSql & " AND [M_店舗].[業態CD] = ?"
		xSql = xSql & " AND [H_発注F].[企業食材CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		Call xParameterList.AddNumeric(xTempTbl(0, xIdx), 8, 0)			'業態CD:Numeric(4, 0)
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
		xSql = xSql & " "
		xSql = xSql & "UNION ALL"
		xSql = xSql & " "
		xSql = xSql & "SELECT"
		xSql = xSql & " [企業食材CD]"
		xSql = xSql & " FROM [H_発注予定F] WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN [M_店舗] WITH(NOLOCK)"
		xSql = xSql & " ON [M_店舗].[企業CD] = [H_発注予定F].[企業CD]"
		xSql = xSql & " AND [M_店舗].[店舗CD] = [H_発注予定F].[店舗CD]"
		xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
		xSql = xSql & " AND [M_店舗].[業態CD] = ?"
		xSql = xSql & " AND [H_発注予定F].[企業食材CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		Call xParameterList.AddNumeric(xTempTbl(0, xIdx), 8, 0)			'業態CD:Numeric(4, 0)
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
		xSql = xSql & " "
		xSql = xSql & "UNION ALL"
		xSql = xSql & " "
		xSql = xSql & "SELECT"
		xSql = xSql & " [企業食材CD]"
		xSql = xSql & " FROM [S_仕入伝票HF] WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN [S_仕入伝票MF] WITH(NOLOCK)"
		xSql = xSql & " ON [S_仕入伝票MF].[企業CD] = [S_仕入伝票HF].[企業CD]"
		xSql = xSql & " AND [S_仕入伝票MF].[企業伝票番号] = [S_仕入伝票HF].[企業伝票番号]"
		xSql = xSql & " INNER JOIN [M_店舗] WITH(NOLOCK)"
		xSql = xSql & " ON [M_店舗].[企業CD] = [S_仕入伝票HF].[企業CD]"
		xSql = xSql & " AND [M_店舗].[店舗CD] = [S_仕入伝票HF].[店舗CD]"
		xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
		xSql = xSql & " AND [M_店舗].[業態CD] = ?"
		xSql = xSql & " AND [S_仕入伝票MF].[企業食材CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		Call xParameterList.AddNumeric(xTempTbl(0, xIdx), 8, 0)			'業態CD:Numeric(4, 0)
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
		xSql = xSql & " "
		xSql = xSql & "UNION ALL"
		xSql = xSql & " "
		xSql = xSql & "SELECT"
		xSql = xSql & " [企業食材CD]"
		xSql = xSql & " FROM [G_入荷予定F] WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN [M_店舗] WITH(NOLOCK)"
		xSql = xSql & " ON [M_店舗].[企業CD] = [G_入荷予定F].[企業CD]"
		xSql = xSql & " AND [M_店舗].[店舗CD] = [G_入荷予定F].[店舗CD]"
		xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
		xSql = xSql & " AND [M_店舗].[業態CD] = ?"
		xSql = xSql & " AND [企業食材CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		Call xParameterList.AddNumeric(xTempTbl(0, xIdx), 8, 0)			'業態CD:Numeric(4, 0)
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
		xSql = xSql & " "
		xSql = xSql & "UNION ALL"
		xSql = xSql & " "
		xSql = xSql & "SELECT"
		xSql = xSql & " [企業食材CD]"
		xSql = xSql & " FROM [S_入出荷予定伝票HF] WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN [S_入出荷予定伝票MF] WITH(NOLOCK)"
		xSql = xSql & " ON [S_入出荷予定伝票MF].[企業CD] = [S_入出荷予定伝票HF].[企業CD]"
		xSql = xSql & " AND [S_入出荷予定伝票MF].[企業伝票番号] = [S_入出荷予定伝票HF].[企業伝票番号]"
		xSql = xSql & " INNER JOIN [M_店舗] WITH(NOLOCK)"
		xSql = xSql & " ON [M_店舗].[企業CD] = [S_入出荷予定伝票HF].[企業CD]"
		xSql = xSql & " AND [M_店舗].[店舗CD] = [S_入出荷予定伝票HF].[店舗CD]"
		xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
		xSql = xSql & " AND [M_店舗].[業態CD] = ?"
		xSql = xSql & " AND [S_入出荷予定伝票MF].[企業食材CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		Call xParameterList.AddNumeric(xTempTbl(0, xIdx), 8, 0)			'業態CD:Numeric(4, 0)
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)

        xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afGetMishiyouGyotaiList_ExistJisseki(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
			If rstrGyotaiList <> "" Then
				rstrGyotaiList = rstrGyotaiList & ","
			End If
			rstrGyotaiList = rstrGyotaiList & CStr(xTempTbl(0, xIdx))
        Case SQL_DATA_NONE
        Case Else
            'SQL_NG
            apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
			Set xParameterList = Nothing
			Exit Function
        End Select
		
	Next
	Set xParameterList = Nothing
	
	afGetMishiyouGyotaiList_ExistJisseki = True
	
End Function


Function afGetMishiyouTenpoList_ExistJisseki(ByRef rstrTenpoList)
'************************************************************************
'*  関数名      : Function afGetMishiyouTenpoList_ExistJisseki
'*  機能概要    : 実績のある未使用業態のリストを取得する
'*  引数        : ByRef rstrTenpoList：実績のある未使用業態の業態CDリスト（カンマ区切り）(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.6.28  No.16_023 発注締不正防止対応分 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xTempResult
	Dim xIdx
    Dim xResultCode
	
	afGetMishiyouTenpoList_ExistJisseki = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [店舗CD]"
	xSql = xSql & " FROM [WTM_使用食材設定] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [店舗CD] > 0"
	xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 0"
	xSql = xSql & " AND NOT EXISTS "
	xSql = xSql & "(SELECT *"
	xSql = xSql & " FROM [M_使用食材選択] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_使用食材選択].[企業CD] = ?"
	xSql = xSql & " AND [M_使用食材選択].[KeyCD] = [WTM_使用食材設定].[店舗CD]"
	xSql = xSql & " AND [M_使用食材選択].[区分] = 1"
	xSql = xSql & " AND [M_使用食材選択].[企業食材CD] = ?"
	xSql = xSql & ")"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時…Varchar(19)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)		'業者食材CD:Varchar(13)
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetMishiyouTenpoList_ExistJisseki(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		afGetMishiyouTenpoList_ExistJisseki = True
		Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select

    For xIdx = 0 To xTempCnt - 1
		xParameterList.Clear()

        xSql = ""
        xSql = xSql & " SELECT "
        xSql = xSql & " [企業食材CD] "
        xSql = xSql & " FROM [H_発注F] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = ?"
        xSql = xSql & " AND [店舗CD] = ?"
        xSql = xSql & " AND [企業食材CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		Call xParameterList.AddNumeric(xTempTbl(0, xIdx), 8, 0)			'店舗CD:Numeric(8, 0)
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
        xSql = xSql & " AND [発注締ﾌﾗｸﾞ] = 0"
        xSql = xSql & " AND [発注数量] > 0"

        xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afGetMishiyouTenpoList_ExistJisseki(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
			If rstrTenpoList <> "" Then
				rstrTenpoList = rstrTenpoList & ","
			End If
			rstrTenpoList = rstrTenpoList & CStr(xTempTbl(0, xIdx))
            apintConfirm_ErrCd = 29
            apblnShowCommandButton = False
        Case SQL_DATA_NONE
        Case Else
            'SQL_NG
            apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
			Set xParameterList = Nothing
			Exit Function
        End Select        
    Next


    If apintConfirm_ErrCd = 29 Then
        Set xParameterList = Nothing

	    afGetMishiyouTenpoList_ExistJisseki = True
        Exit Function
    End If

	
	For xIdx = 0 To xTempCnt - 1
		xParameterList.Clear()
		'SQL文
		xSql = ""
		xSql = xSql & "SELECT"
		xSql = xSql & " [企業食材CD]"
		xSql = xSql & " FROM [G_在庫F] WITH(NOLOCK)"
		xSql = xSql & " WHERE [G_在庫F].[企業CD] = ?"
		xSql = xSql & " AND [G_在庫F].[店舗CD] = ?"
		xSql = xSql & " AND [G_在庫F].[企業食材CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		Call xParameterList.AddNumeric(xTempTbl(0, xIdx), 8, 0)			'店舗CD:Numeric(4, 0)
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
		xSql = xSql & " "
		xSql = xSql & "UNION ALL"
		xSql = xSql & " "
		xSql = xSql & "SELECT"
		xSql = xSql & " [企業食材CD]"
		xSql = xSql & " FROM [H_発注F] WITH(NOLOCK)"
		xSql = xSql & " WHERE [H_発注F].[企業CD] = ?"
		xSql = xSql & " AND [H_発注F].[店舗CD] = ?"
		xSql = xSql & " AND [H_発注F].[企業食材CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		Call xParameterList.AddNumeric(xTempTbl(0, xIdx), 8, 0)			'店舗CD:Numeric(4, 0)
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
		xSql = xSql & " "
		xSql = xSql & "UNION ALL"
		xSql = xSql & " "
		xSql = xSql & "SELECT"
		xSql = xSql & " [企業食材CD]"
		xSql = xSql & " FROM [H_発注予定F] WITH(NOLOCK)"
		xSql = xSql & " WHERE [H_発注予定F].[企業CD] = ?"
		xSql = xSql & " AND [H_発注予定F].[店舗CD] = ?"
		xSql = xSql & " AND [H_発注予定F].[企業食材CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		Call xParameterList.AddNumeric(xTempTbl(0, xIdx), 8, 0)			'店舗CD:Numeric(4, 0)
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
		xSql = xSql & " "
		xSql = xSql & "UNION ALL"
		xSql = xSql & " "
		xSql = xSql & "SELECT"
		xSql = xSql & " [企業食材CD]"
		xSql = xSql & " FROM [S_仕入伝票HF] WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN [S_仕入伝票MF] WITH(NOLOCK)"
		xSql = xSql & " ON [S_仕入伝票MF].[企業CD] = [S_仕入伝票HF].[企業CD]"
		xSql = xSql & " AND [S_仕入伝票MF].[企業伝票番号] = [S_仕入伝票HF].[企業伝票番号]"
		xSql = xSql & " WHERE [S_仕入伝票HF].[企業CD] = ?"
		xSql = xSql & " AND [S_仕入伝票HF].[店舗CD] = ?"
		xSql = xSql & " AND [S_仕入伝票MF].[企業食材CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		Call xParameterList.AddNumeric(xTempTbl(0, xIdx), 8, 0)			'店舗CD:Numeric(4, 0)
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
		xSql = xSql & " "
		xSql = xSql & "UNION ALL"
		xSql = xSql & " "
		xSql = xSql & "SELECT"
		xSql = xSql & " [企業食材CD]"
		xSql = xSql & " FROM [G_入荷予定F] WITH(NOLOCK)"
		xSql = xSql & " WHERE [企業CD] = ?"
		xSql = xSql & " AND [店舗CD] = ?"
		xSql = xSql & " AND [企業食材CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		Call xParameterList.AddNumeric(xTempTbl(0, xIdx), 8, 0)			'店舗CD:Numeric(4, 0)
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
		xSql = xSql & " "
		xSql = xSql & "UNION ALL"
		xSql = xSql & " "
		xSql = xSql & "SELECT"
		xSql = xSql & " [企業食材CD]"
		xSql = xSql & " FROM [S_入出荷予定伝票HF] WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN [S_入出荷予定伝票MF] WITH(NOLOCK)"
		xSql = xSql & " ON [S_入出荷予定伝票MF].[企業CD] = [S_入出荷予定伝票HF].[企業CD]"
		xSql = xSql & " AND [S_入出荷予定伝票MF].[企業伝票番号] = [S_入出荷予定伝票HF].[企業伝票番号]"
		xSql = xSql & " WHERE [S_入出荷予定伝票HF].[企業CD] = ?"
		xSql = xSql & " AND [S_入出荷予定伝票HF].[店舗CD] = ?"
		xSql = xSql & " AND [S_入出荷予定伝票MF].[企業食材CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		Call xParameterList.AddNumeric(xTempTbl(0, xIdx), 8, 0)			'店舗CD:Numeric(4, 0)
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)

        xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afGetMishiyouTenpoList_ExistJisseki(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
			If rstrTenpoList <> "" Then
				rstrTenpoList = rstrTenpoList & ","
			End If
			rstrTenpoList = rstrTenpoList & CStr(xTempTbl(0, xIdx))
        Case SQL_DATA_NONE
        Case Else
            'SQL_NG
            apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
			Set xParameterList = Nothing
			Exit Function
        End Select
		
	Next
	Set xParameterList = Nothing
	
	afGetMishiyouTenpoList_ExistJisseki = True
	
End Function

Function afValidate_ShoninStatus(ByRef rTemp)
'************************************************************************
'*  関数名      : Function afValidate_ShoninStatus
'*  機能概要    : 検証用の承認状態の取得
'*  引数        : ByRef rTemp : 承認状態
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " CASE WHEN ISNULL(修正日付,登録日付) <= ISNULL(企業反映日付,'') THEN 1 ELSE 0 END AS 承認状態"
	xSql = xSql & " FROM [M_業者企業食材]"
	xSql = xSql & " WHERE [食材ID] = ?"
	Call xParameterList.AddNumeric(aplngShokuzaiId, 12, 0)			'食材ID:Numeric(12, 0)
	
	afValidate_ShoninStatus = cfSelectFirstData_CPT(xSql, xParameterList, rTemp, "afValidate_ShoninStatus(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function

Function afValidate_SoubahinShiyouKubun(ByRef rintSoubahinShiyouKubun)
'************************************************************************
'*  関数名      : Function afValidate_SoubahinShiyouKubun
'*  機能概要    : 検証用の相場品使用区分の取得
'*  引数        : ByRef rintSoubahinShiyouKubun : 相場品使用区分
'*  戻り値      : SQL_SUCCESS     : 成功(データあり)
'*              : SQL_DATA_NONE   : データ無し
'*              : SQL_NG_TIMEOUT  : 異常終了(タイムアウト)
'*              : SQL_NG_DEADLOCK : 異常終了(デッドロック)
'*              : SQL_NG          : 異常終了(その他のエラー)
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [相場品使用区分]"
	xSql = xSql & " FROM [M_企業仕入先]"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)			'仕入先CD:Numeric(8, 0)
	
	afValidate_SoubahinShiyouKubun = cfSelectFirstData_CPT(xSql, xParameterList, rintSoubahinShiyouKubun, "afValidate_SoubahinShiyouKubun(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function

Function afValidate_ExistShokuzaiTanka()
'************************************************************************
'*  関数名      : Function afValidate_ExistShokuzaiTanka
'*  機能概要    : 食材地区単価・食材店舗単価設定チェック
'*  引数        : 無し
'*  戻り値      : SQL_SUCCESS     : 成功(データあり)
'*              : SQL_DATA_NONE   : データ無し
'*              : SQL_NG_TIMEOUT  : 異常終了(タイムアウト)
'*              : SQL_NG_DEADLOCK : 異常終了(デッドロック)
'*              : SQL_NG          : 異常終了(その他のエラー)
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [企業CD]"
	xSql = xSql & " FROM [M_食材地区単価]"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
	xSql = xSql & " "
	xSql = xSql & "UNION"
	xSql = xSql & " "
	xSql = xSql & "SELECT"
	xSql = xSql & " [企業CD]"
	xSql = xSql & " FROM [M_食材店舗単価]"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
	
	afValidate_ExistShokuzaiTanka = cfIsExistData_CPT(xSql, xParameterList, "afValidate_ExistShokuzaiTanka(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
End Function
%>

<!-- resultMessage_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apstrRejectReason				'却下理由
	Dim apstrMessage					'処理完了メッセージ
	Dim apblnShowBtnOrderBookMaster		'オーダーブックマスタへの画面遷移ボタン表示可否
	Dim apblnShowBtnSettingShiiresaki	'食材仕入先設定への画面遷移ボタン表示可否
	
Sub asInitialize_ResultMessage()
'************************************************************************
'*  関数名      : Function asInitialize_ResultMessage()
'*  機能概要    : 結果メッセージ画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14. 4.15 商品ｽﾃｰﾀｽ「却下」を考慮、半製品取扱開始日・終了日の項目追加 by 安田
'*              : Rev 14.5.20  承認遷移からの新規時は食材仕入先設定への画面遷移ボタンを表示するように修正 by 吉村
'*              : Rev 14.6.13  仕入先設定ボタンはPCのみ表示 by 江崎
'*              : Rev 14.6.27  却下時のメッセージ変更 by 江崎
'*              : Rev 14.6.30  [M_履歴_業者企業食材]が余分に登録される不具合対応 by 森川
'*              : Rev 14.8.20  半製品取扱開始日・終了日」の表示対応 by 末永
'*              : Rev 15.7.27  M_業者企業食材 対象食材ID存在チェック追加 by tamura
'*              : Rev 15.8.10  対象食材ID存在チェックのバグ修正 by tamura
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 18.7.17  No.18_027 小分け対象区分 追加対応 by 松尾み
'************************************************************************
	Dim xMaxCode
	
	'--------------------------------------------------
	'【tmf430】前画面からの引継値を取得
	'--------------------------------------------------
	aplngKigyoCd			 = cfRequestToCLng("hidKigyoCd", 0)		'※既存実装継承で引き継ぐが使用予定なし
	aplngShokuzaiId			 = cfRequestToCLng("hidShokuzaiId", 0)
	apintShokuzaiStatus		 = cfRequestToCInt("hidShokuzaiStatus", 0)
	apintTankaFlg			 = cfRequestToCInt("hidTankaFlg", 0)
	apintReadOnly			 = cfRequestToCInt("hidReadOnly", 0)
	apintDataMode			 = cfRequestToCInt("hidDataMode", 0)
	apblnShowBtnOrderBookMaster = False
	apblnShowBtnSettingShiiresaki = False
	apstrCurrentDateTime = cfSetDatetime()
	
	Call csOutputLogDebug("asInitialize_ResultMessage(result_message_vbs.asp)", "CommandName=" & apstrCommandName & ", ShoriMode=" & apintBefore_ShoriMode & ", DataMode=" & apintDataMode, apblnConst_DebugMode)
	
	
	'--------------------------------------------------
	'【tmf430】前画面の入力値を取得
	'--------------------------------------------------
	Call asInitializeParametersByHid()
	apstrRejectReason = cfRequestToCStr("txtRejectReason")
	
	'--------------------------------------------------
	'【tmf430】導出値を取得
	'--------------------------------------------------
	apcurOldTenpoBaikaResult		 = afCulculateTankaTekiyou(apcurOldHonbuBaika, apcurOldTenpoBaika, apintOldTenpoTankaTekiyouKubun)
	apcurNewTenpoBaikaResult		 = afCulculateTankaTekiyou(apcurNewHonbuBaika, apcurNewTenpoBaika, apintNewTenpoTankaTekiyouKubun)
	apcurCurrent_OldTenpoBaikaResult = afCulculateTankaTekiyou(apcurCurrent_OldHonbuBaika, apcurCurrent_OldTenpoBaika, apintCurrent_OldTenpoTankaTekiyouKubun)
	apcurCurrent_NewTenpoBaikaResult = afCulculateTankaTekiyou(apcurCurrent_NewHonbuBaika, apcurCurrent_NewTenpoBaika, apintCurrent_NewTenpoTankaTekiyouKubun)
	If cfRequestToCInt("hidReflectTanka", 0) = 1 Then
		apcurPrevOldHonbuBaika = apcurForPrevOldHonbuBaika
		apcurPrevOldTenpoBaika = apcurForPrevOldTenpoBaika
		apstrPrevNewTankaBeginDate = apstrForPrevNewTankaBeginDate
		apcurPrevNewHonbuBaika = apcurForPrevNewHonbuBaika
		apcurPrevNewTenpoBaika = apcurForPrevNewTenpoBaika
	End If
	If apblnEnableTanka_2 Then
		apcurOldTenpoBaikaResult_2			 = afCulculateTankaTekiyou(apcurOldHonbuBaika_2, apcurOldTenpoBaika_2, apintOldTenpoTankaTekiyouKubun_2)
		apcurNewTenpoBaikaResult_2			 = afCulculateTankaTekiyou(apcurNewHonbuBaika_2, apcurNewTenpoBaika_2, apintNewTenpoTankaTekiyouKubun_2)
		apcurCurrent_OldTenpoBaikaResult_2	 = afCulculateTankaTekiyou(apcurCurrent_OldHonbuBaika_2, apcurCurrent_OldTenpoBaika_2, apintCurrent_OldTenpoTankaTekiyouKubun_2)
		apcurCurrent_NewTenpoBaikaResult_2	 = afCulculateTankaTekiyou(apcurCurrent_NewHonbuBaika_2, apcurCurrent_NewTenpoBaika_2, apintCurrent_NewTenpoTankaTekiyouKubun_2)
		If cfRequestToCInt("hidReflectTanka_2", 0) = 1 Then
			apcurPrevOldHonbuBaika_2 = apcurForPrevOldHonbuBaika_2
			apcurPrevOldTenpoBaika_2 = apcurForPrevOldTenpoBaika_2
			apcurPrevNewHonbuBaika_2 = apcurForPrevNewHonbuBaika_2
			apcurPrevNewTenpoBaika_2 = apcurForPrevNewTenpoBaika_2
		End If
	End If
	If apblnEnableTanka_3 Then
		apcurOldTenpoBaikaResult_3			 = afCulculateTankaTekiyou(apcurOldHonbuBaika_3, apcurOldTenpoBaika_3, apintOldTenpoTankaTekiyouKubun_3)
		apcurNewTenpoBaikaResult_3			 = afCulculateTankaTekiyou(apcurNewHonbuBaika_3, apcurNewTenpoBaika_3, apintNewTenpoTankaTekiyouKubun_3)
		apcurCurrent_OldTenpoBaikaResult_3	 = afCulculateTankaTekiyou(apcurCurrent_OldHonbuBaika_3, apcurCurrent_OldTenpoBaika_3, apintCurrent_OldTenpoTankaTekiyouKubun_3)
		apcurCurrent_NewTenpoBaikaResult_3	 = afCulculateTankaTekiyou(apcurCurrent_NewHonbuBaika_3, apcurCurrent_NewTenpoBaika_3, apintCurrent_NewTenpoTankaTekiyouKubun_3)
		If cfRequestToCInt("hidReflectTanka_3", 0) = 1 Then
			apcurPrevOldHonbuBaika_3 = apcurForPrevOldHonbuBaika_3
			apcurPrevOldTenpoBaika_3 = apcurForPrevOldTenpoBaika_3
			apcurPrevNewHonbuBaika_3 = apcurForPrevNewHonbuBaika_3
			apcurPrevNewTenpoBaika_3 = apcurForPrevNewTenpoBaika_3
		End If
	End If
	If apintHaisouBumonIdx = 9999 Then
		apintHaisouKubun = P_CON_HAISOU_KUBUN_TENPO_HAISOU
		apintHaisouBumonCd = 0
	Else
		apintHaisouKubun = P_CON_HAISOU_KUBUN_TOKUTEI_HAISOU
		If Not afGetHaisouBumonCd(apintHaisouBumonIdx, apintHaisouBumonCd) Then
			Exit Sub
		End If
	End If
	If Not(afGetShiiresakiName(aplngShiiresakiCd, apstrShiiresakiName)) Then
		Exit Sub
	End If
	If apstrUsableDateFrom = "" Then
		apstrUsableDateFrom = P_CON_DATE_ALL_9
	End If
	If apstrUsableDateTo = "" Then
		apstrUsableDateTo = P_CON_DATE_ALL_9
	End If
	If apstrCurrent_UsableDateFrom = "" Then
		apstrCurrent_UsableDateFrom = P_CON_DATE_ALL_9
	End If
	If apstrCurrent_UsableDateTo = "" Then
		apstrCurrent_UsableDateTo = P_CON_DATE_ALL_9
	End If
	If apstrNewHanseihinBeginDate = "" Then
		apstrNewHanseihinBeginDate = P_CON_DATE_ALL_9
	End If
	If apstrHanseihinUsableBeginDateFrom = "" Then
		apstrHanseihinUsableBeginDateFrom = P_CON_DATE_ALL_0
	End If
	If apstrHanseihinUsableBeginDateTo = "" Then
		apstrHanseihinUsableBeginDateTo = P_CON_DATE_ALL_9
	End If
	If apstrNewFurikaeTankaBeginDate = "" Then
		apstrNewFurikaeTankaBeginDate = P_CON_DATE_ALL_9
	End If
	If apstrNewTankaBeginDate = "" Then
		apstrNewTankaBeginDate = P_CON_DATE_ALL_9
	End If
	If apstrPrevNewTankaBeginDate = "" Then
		apstrPrevNewTankaBeginDate = P_CON_DATE_ALL_9
	End If
	
	
	'--------------------------------------------------
	'【tmf430】マスタデータの取得
	'--------------------------------------------------
	'使用食材設定区分、食の安心情報サービス使用区分を取得
	If Not(afGetKigyoShuseiData(apintShiyouShokuzaiSetteiKubun, apintUseSafetyFoodKubun)) Then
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
	
	'FDB関連データを取得(取得値はモジュールグローバル変数に設定)※
	If Not(afGetFDBData()) Then
		Exit Sub
	End If
    '小分け入力利用区分を取得
	If Not(afIsExistHacchuControl(apblnExistHacchuControl,apintKowakeNyuryokuRiyouKubun)) Then
		Exit Sub
	End If
	
	'--------------------------------------------------
	'【tmf430】データ更新前の検証処理
	'--------------------------------------------------
	apintDefault_ErrCd = afValidateConfirm()
	Select Case apintDefault_ErrCd
	Case 0
		'正常
	Case 14
		If apstrCommandName = "imgCmdApprove" Or apstrCommandName = "imgCmdUpdate" Then
			If (apintBefore_ShoriMode = P_CON_SHORI_MODE_SHOKUZAI_SHONIN And apintDataMode = DATA_INS_INS And apstrCommandName = "imgCmdApprove") Or _
			   (apintBefore_ShoriMode = P_CON_SHORI_MODE_KIGYO_SHOKUZAI_NEW ) Or _
			   (apintBefore_ShoriMode = P_CON_SHORI_MODE_KIGYO_SHOKUZAI_FDB ) Then
				If apRegistRule.IsAutoNumberRange Then
					'自動付番が時間差で衝突したので確認画面の表示前処理を実行して再度付番する
					apintDefault_ErrCd = 0
					apintDefault_ShoriMode = P_CON_SHORI_MODE_CONFIRM
					Call asInitialize_Confirm_FromResultMessage()
				End If
			End If
			Exit Sub
		Else
			'削除・却下時はスルー
			apintDefault_ErrCd = 0
		End If
	Case 17, 18, 19, 20, 21, 22
		If apstrCommandName = "imgCmdApprove" Or apstrCommandName = "imgCmdUpdate" Or apintConfirm_ErrCd = 20 Then
			Exit Sub
		Else
			'削除・却下時はスルー
			apintDefault_ErrCd = 0
		End If
	Case Else
		Exit Sub
	End Select

	
	'--------------------------------------------------
	'【tmf430】トランザクション処理
	'--------------------------------------------------
	apstrMessage = ""
	objConn.BeginTrans
	If afTransaction_ResultMessage() Then
		objConn.CommitTrans
		If apstrMessage = "" Then
			'--------------------------------------------------
			'【tmf430】処理完了メッセージ
			'--------------------------------------------------
			Select Case apstrCommandName
			Case "imgCmdApprove"
			    apstrMessage = "承認が完了しました。"
				If apintDataMode = DATA_INS_UPD Or apintDataMode = DATA_INS_INS_ICHIRAN Or apintDataMode = DATA_INS_UPD_ICHIRAN Then
			        If cfEqDeviceType(G_CON_DEVICE_PC) Then
					    apstrMessage = apstrMessage & "食材仕入先設定を行ってください。"
					Else
					    apstrMessage = apstrMessage & "<br/>パソコンの画面にて企業食材一覧から食材を選択し、食材仕入先設定を行ってください。"
					End If
					apblnShowBtnSettingShiiresaki = True
				End If
				apblnShowBtnOrderBookMaster = True
			Case "imgCmdReject"
				apstrMessage = "申請を却下しました。"
				apblnShowBtnOrderBookMaster = True
			Case "imgCmdUpdate"
				Select Case apintBefore_ShoriMode
				Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_NEW, P_CON_SHORI_MODE_KIGYO_SHOKUZAI_FDB
					apstrMessage = "登録が終了しました。"
				Case P_CON_SHORI_MODE_GYOSHA_KIGYO_SHOKUZAI
					apstrMessage = "業者企業食材の登録が終了しました。食材仕入先設定を行ってください。"
					apblnShowBtnSettingShiiresaki = True
				Case Else
					apstrMessage = "更新が終了しました。"
				End Select
			Case "imgCmdDelete"
				apstrMessage = "削除が終了しました。"
			End Select
		End If
		Call csOutputLogDebug("asInitialize_ResultMessage(resultMessage_vbs.asp)", "正常終了：apstrMessage＝" & apstrMessage, apblnConst_DebugMode)
	Else
		objConn.RollbackTrans
		Call csOutputLogDebug("asInitialize_ResultMessage(resultMessage_vbs.asp)", "異常終了：apstrMessage＝" & apstrMessage, apblnConst_DebugMode)
	End If
	
End Sub


Function afTransaction_ResultMessage()
'************************************************************************
'*  関数名      : Function afTransaction_ResultMessage
'*  機能概要    : トランザクション処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14. 4.15 商品ｽﾃｰﾀｽ「却下」を考慮、半製品取扱開始日・終了日の項目追加 by 安田
'*              : Rev 14.6.20  「M_食材登録ﾙｰﾙ.商品情報管理更新権限区分」追加対応 by 森川
'*              : Rev 15.7.27  M_業者企業食材 対象食材ID存在チェック追加 by tamura
'*              : Rev 15.8.10  対象食材ID存在チェックのバグ修正 by tamura
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Dim xblnRecipeUpdateFlg
	
	afTransaction_ResultMessage = False
Call csOutputLogDebug("afTransaction_ResultMessage(resultMessage_vbs.asp)", "トランザクション処理開始", apblnConst_DebugMode)
	
	Select Case apintBefore_ShoriMode
	Case P_CON_SHORI_MODE_SHOKUZAI_SHONIN
		'◎食材承認
		Select Case apstrCommandName
		Case "imgCmdApprove"			
            Call csCollectOperationLog("承認[食材CD:" & apstrKigyoShokuzaiCd & "]")
			If apintUseSafetyFoodKubun = 1 And apintShohinInfoKanriKubun = P_CON_SHOHININFO_KANRI_KUBUN_NOTCOVERED Then
			    '商品情報関連付けの削除
			    If Not afDlete_FDBShohinKanrenMaster() Then
				    Exit Function
			    End If
			End If
			
			'M_業者企業食材及び、M_業者企業食材_単価の更新およびM_業者企業食材_承認履歴の登録
			If Not(afUpdate_GyoshaKigyoShokuzaiAndTanka()) Then
				Exit Function
			End If
			
			
			'レシピ更新要否判定処理
			If Not(afGetRecipeUpdateFlg(xblnRecipeUpdateFlg)) Then
				Exit Function
			End If
			
			Select Case apintDataMode
			Case DATA_INS_INS, DATA_INS_INS_ICHIRAN
				'M_企業食材の登録
				If Not(afInsert_KigyoShokuzai()) Then
					Exit Function
				End If
			Case Else
				'M_企業食材の更新
				If Not(afUpdate_KigyoShokuzai()) Then
					Exit Function
				End If
			End Select
			
			If xblnRecipeUpdateFlg Then
				'ストアド（PM_レシピ関連食材設定変更）の実行
				If Not(afExecute_PMRecipeKanrenShokuzaiSetteiHenkou()) Then
					apintDefault_ErrCd = 9999
					Exit Function
				End If
			End If
			
			'M_業者企業食材の更新（２回目・※１回目の登録・更新と統合せず、既存処理を踏襲する）
			If Not(afUpdate_GyoshaKigyoShokuzai_2nd()) Then
				Exit Function
			End If
			
		Case "imgCmdReject"
            Call csCollectOperationLog("却下[食材CD:" & apstrKigyoShokuzaiCd & "]")
			'○却下時
			'M_業者企業食材_承認履歴のステータスチェック
			If Not(afGetShoninStatus(aplngShokuzaiId, apintShokuzaiStatus)) Then
				Exit Function
			End If
			
			'M_業者企業食材の更新処理（却下時用）
			If Not(afReject_GyoshaKigyoShokuzai_Kyakka()) Then
				Exit Function
			End If
			
			'M_業者企業食材_承認履歴の更新処理（却下時用）
			If Not(afReject_GyoshaKigyoShokuzai_ShoninHistory()) Then
				Exit Function
			End If
			
			'却下時はここまでで終了◎
			afTransaction_ResultMessage = True
			Exit Function
		End Select
		'食材承認ここまで◎
	'----------------------------------------------------------------------------------------
	Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_SHOKUZAI
		'◎企業食材マスタ(食材)
		Select Case apstrCommandName
		Case "imgCmdUpdate"
            Call csCollectOperationLog("更新(企業食材マスタ)[食材CD:" & apstrKigyoShokuzaiCd & "]")
			If apintUseSafetyFoodKubun = 1 And apintShohinInfoKanriKubun = P_CON_SHOHININFO_KANRI_KUBUN_NOTCOVERED Then
			    '商品情報関連付けの削除
			    If Not afDlete_FDBShohinKanrenMaster() Then
				    Exit Function
			    End If
			End If
			
			'M_業者企業食材及び、M_業者企業食材_単価の更新およびM_業者企業食材_承認履歴の登録
			'（変更なければ更新しない）
			If Not(afUpdate_GyoshaKigyoShokuzaiAndTanka()) Then
				Exit Function
			End If
			
			
			'レシピ更新要否判定処理
			If Not(afGetRecipeUpdateFlg(xblnRecipeUpdateFlg)) Then
				Exit Function
			End If
			
			If apintDataMode <> DATA_INS_INS_ICHIRAN Then
				'M_企業食材の更新
				If Not(afUpdate_KigyoShokuzai()) Then
					Exit Function
				End If
				
				If xblnRecipeUpdateFlg Then
					'ストアド（PM_レシピ関連食材設定変更）の実行
					If Not(afExecute_PMRecipeKanrenShokuzaiSetteiHenkou()) Then
						apintDefault_ErrCd = 9999
						Exit Function
					End If
				End If
			Else
				'M_企業食材の登録
				If Not(afInsert_KigyoShokuzai()) Then
					Exit Function
				End If
			End If
			
			'M_業者企業食材の更新（２回目・※１回目の登録・更新と統合せず、既存処理を踏襲する）
			If Not(afUpdate_GyoshaKigyoShokuzai_2nd()) Then
				Exit Function
			End If
			
		Case "imgCmdDelete"
		    Call csCollectOperationLog("削除(企業食材マスタ)[食材CD:" & apstrKigyoShokuzaiCd & "]")
			If apblnShowShowShohinInfo Then
			    '商品情報関連付けの削除
			    If Not afDlete_FDBShohinKanrenMaster() Then
				    Exit Function
			    End If
			End If
			
			'M_企業食材の削除処理
			If Not(afDelete_KigyoShokuzai()) Then
				Exit Function
			End If
			
			'ストアド（PM_レシピ関連食材設定変更）の実行
			If Not(afExecute_PMRecipeKanrenShokuzaiSetteiHenkou()) Then
				apintDefault_ErrCd = 9999
				Exit Function
			End If
			
			'M_仕入先追加配送ﾊﾟﾀｰﾝの削除
			If Not(afDelete_OptionalShiiresakiHaisouPattern()) Then
				Exit Function
			End If
			
			'M_配送部門追加配送ﾊﾟﾀｰﾝの削除
			If Not(afDelete_OptionalHaisouPattern()) Then
				Exit Function
			End If
			
			'M_使用食材選択の削除
			If Not(afDelete_ShiyouShokuzaiSentaku()) Then
				Exit Function
			End If
			
			'削除時はここまでで終了◎
			afTransaction_ResultMessage = True
			Exit Function
		End Select
		'企業食材マスタ(食材)ここまで◎
	Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_HANSEIHIN
		'◎企業食材マスタ(半製品)
		Select Case apstrCommandName
		Case "imgCmdUpdate"
            Call csCollectOperationLog("更新(企業食材マスタ)[食材CD:" & apstrKigyoShokuzaiCd & "]")
			'レシピ更新要否判定処理
			If Not(afGetRecipeUpdateFlg(xblnRecipeUpdateFlg)) Then
				Exit Function
			End If
			
			'M_企業食材の更新
			If Not(afUpdate_KigyoShokuzai()) Then
				Exit Function
			End If
			
			If xblnRecipeUpdateFlg Then
				'ストアド（PM_レシピ関連食材設定変更）の実行
				If Not(afExecute_PMRecipeKanrenShokuzaiSetteiHenkou()) Then
					apintDefault_ErrCd = 9999
					Exit Function
				End If
			End If
		Case "imgCmdDelete"
            Call csCollectOperationLog("削除(企業食材マスタ)[食材CD:" & apstrKigyoShokuzaiCd & "]")
			'M_企業食材の削除処理
			If Not(afDelete_KigyoShokuzai()) Then
				Exit Function
			End If
			
			'ストアド（PM_レシピ関連食材設定変更）の実行
			If Not(afExecute_PMRecipeKanrenShokuzaiSetteiHenkou()) Then
				apintDefault_ErrCd = 9999
				Exit Function
			End If
			
			'M_配送部門追加配送ﾊﾟﾀｰﾝの削除
			If Not(afDelete_OptionalHaisouPattern()) Then
				Exit Function
			End If
			
			'M_使用食材選択の削除
			If Not(afDelete_ShiyouShokuzaiSentaku()) Then
				Exit Function
			End If
			
			'削除時はここまでで終了◎
			afTransaction_ResultMessage = True
			Exit Function
		End Select
		'企業食材マスタ(半製品)ここまで◎
	'----------------------------------------------------------------------------------------
	Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_NEW, P_CON_SHORI_MODE_KIGYO_SHOKUZAI_FDB
        Call csCollectOperationLog("更新(企業食材マスタ)[食材CD:" & apstrKigyoShokuzaiCd & "]")
		'◎企業食材マスタ(新規登録)
		If apintHanseihinKubun = P_CON_HANSEIHIN_KUBUN_SHOKUZAI Then '※食材の場合
			'M_業者企業食材及び、M_業者企業食材_単価、M_業者企業食材_承認履歴の登録
			If Not(afInsert_GyoshaKigyoShokuzaiAndTanka()) Then
				Exit Function
			End If
			'M_業者企業食材に対象食材IDの食材が存在するかチェック(通常ならありえない)
			If Not(afValidate_ExistShokuzaiId()) Then
				Exit Function
			End If
			If apintBefore_ShoriMode = P_CON_SHORI_MODE_KIGYO_SHOKUZAI_FDB Then	'※商品情報登録から遷移時
				'M_FDB商品関連_企業の登録・更新
				If Not(afUpdate_FdbShohinKanrenKigyo()) Then
					Exit Function
				End If
			End If
		End If
		
		'M_企業食材の登録
		If Not(afInsert_KigyoShokuzai()) Then
			Exit Function
		End If		
		
		'企業食材マスタ(新規登録)ここまで◎
	'----------------------------------------------------------------------------------------
	Case P_CON_SHORI_MODE_GYOSHA_KIGYO_SHOKUZAI
		'◎業者企業食材マスタ
		'M_業者企業食材及び、M_業者企業食材_単価の登録
		If Not(afInsert_GyoshaKigyoShokuzaiAndTanka()) Then
			Exit Function
		End If
		'業者企業食材マスタここまで◎
	End Select
	
	'これ以降、承認・更新時共通処理
	
	If apintHanseihinKubun = P_CON_HANSEIHIN_KUBUN_SHOKUZAI Then '※食材の場合
		'M_仕入先追加配送ﾊﾟﾀｰﾝの登録・更新
		If Not(afDelete_OptionalShiiresakiHaisouPattern()) Then
			Exit Function
		End If
		If apstrOptionalHaisouPattern <> "" Then
			If Not(afInsert_OptionalShiiresakiHaisouPattern()) Then
				Exit Function
			End If
		End If
	End If
	
	If apintBefore_ShoriMode <> P_CON_SHORI_MODE_GYOSHA_KIGYO_SHOKUZAI Then '※業者企業食材マスタ以外の場合
		'M_配送部門追加配送ﾊﾟﾀｰﾝの登録・更新
		If Not(afDelete_OptionalHaisouPattern()) Then
			Exit Function
		End If
		If apstrHonbuOptionalHaisouPattern <> "" Then
			If Not(afInsert_OptionalHaisouPattern()) Then
				Exit Function
			End If
		End If
		
		'M_使用食材選択の削除
		If Not(afDelete_ShiyouShokuzaiSentaku()) Then
			Exit Function
		End If
		
		If apintShiyouShokuzaiSetteiKubun = P_CON_SHIYOU_SHOKUZAI_SETTEI_KUBUN_GYOTAI Or _
		   apintShiyouShokuzaiSetteiKubun = P_CON_SHIYOU_SHOKUZAI_SETTEI_KUBUN_MIX Then
			'M_使用食材選択の登録（業態）
			If Not(afInsert_ShiyouShokuzaiSentaku_Gyotai()) Then
				Exit Function
			End If
		End If
		If apintShiyouShokuzaiSetteiKubun = P_CON_SHIYOU_SHOKUZAI_SETTEI_KUBUN_TENPO Or _
		   apintShiyouShokuzaiSetteiKubun = P_CON_SHIYOU_SHOKUZAI_SETTEI_KUBUN_MIX Then
			'M_使用食材選択の登録（店舗）
			If Not(afInsert_ShiyouShokuzaiSentaku_Tenpo()) Then
				Exit Function
			End If
		End If
	End If
	
	afTransaction_ResultMessage = True
	
End Function




'******
'*----- トランザクション処理の関数群
'******

Function afDlete_FDBShohinKanrenMaster()
'************************************************************************
'*  関数名      : Function afDlete_FDBShohinKanrenMaster
'*  機能概要    : M_FDB商品関連のデータの削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.6.20  「M_食材登録ﾙｰﾙ.商品情報管理更新権限区分」追加対応 by 森川
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xRcdCount
    Dim xResultCode
	
	
	afDlete_FDBShohinKanrenMaster = False
	
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "DELETE FROM [M_FDB商品関連]"
	xSql = xSql & " WHERE [業者CD] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [業者食材CD] = ?"
	Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)
	
	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afDlete_FDBShohinKanrenMaster[M_FDB商品関連](resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End If
	
	xParameterList.Clear()
	
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [M_FDB商品関連_企業]"
	xSql = xSql & " WHERE [業者CD] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [業者食材CD] = ?"
	Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)
	
	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afDlete_FDBShohinKanrenMaster[M_FDB商品関連_企業](resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End If

	Set xParameterList = Nothing
	
	afDlete_FDBShohinKanrenMaster = True
	
End Function

Function afInsert_GyoshaKigyoShokuzaiAndTanka()
'************************************************************************
'*  関数名      : Function afInsert_GyoshaKigyoShokuzaiAndTanka
'*  機能概要    : M_業者企業食材・M_業者企業食材_単価・M_業者企業食材_承認履歴の登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	
	afInsert_GyoshaKigyoShokuzaiAndTanka = False
	
	Select Case apintBefore_ShoriMode
	Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_NEW, P_CON_SHORI_MODE_KIGYO_SHOKUZAI_FDB, P_CON_SHORI_MODE_GYOSHA_KIGYO_SHOKUZAI
		'登録(企業食材(新規) or 業者企業食材)
		If Not(afInsert_GyoshaKigyoShokuzaiMaster()) Then
			Exit Function
		End If
		
		If apblnUseNKaKubun Then
			If apblnEnableTanka_2 Then
				If Not(afInsert_GyoshaKigyoShokuzai_Tanka_Seq(2)) Then
					Exit Function
				End If
			End If
			If apblnEnableTanka_3 Then
				If Not(afInsert_GyoshaKigyoShokuzai_Tanka_Seq(3)) Then
					Exit Function
				End If
			End If
		End If
		'ストアド（PM_業者企業食材_承認履歴_登録更新）の実行
		If Not(afExecute_PMGyoshaKigyoShokuzai_ShoninHistory_Update()) Then
			Exit Function
		End If
	End Select
	
	afInsert_GyoshaKigyoShokuzaiAndTanka = True
	
End Function

Function afUpdate_GyoshaKigyoShokuzaiAndTanka()
'************************************************************************
'*  関数名      : Function afUpdate_GyoshaKigyoShokuzaiAndTanka
'*  機能概要    : M_業者企業食材・M_業者企業食材_単価の更新（１回目）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
Dim xblnIsUpdate
	
	If apintBefore_ShoriMode <> P_CON_SHORI_MODE_SHOKUZAI_SHONIN And apintBefore_ShoriMode <> P_CON_SHORI_MODE_KIGYO_SHOKUZAI_SHOKUZAI Then
		afUpdate_GyoshaKigyoShokuzaiAndTanka = True
		Exit Function
	End If
	
	afUpdate_GyoshaKigyoShokuzaiAndTanka = False
	
	'M_業者企業食材の更新
	If Not(afUpdate_GyoshaKigyoShokuzaiMaster()) Then
		Exit Function
	End If
	
	If apintBefore_ShoriMode = P_CON_SHORI_MODE_SHOKUZAI_SHONIN Then
		xblnIsUpdate = True
	Else
		'更新判定
		If Not(afSelectIsUpdate_GyoshaKigyoShokuzaiMaster(xblnIsUpdate)) Then
			Exit Function
		End If
	End If
	
	If xblnIsUpdate Then
		'M_業者企業食材_単価の更新
		If apblnUseNKaKubun Then
			If apblnEnableTanka_2 Then
				If Not(afUpdate_GyoshaKigyoShokuzai_Tanka_Seq(2)) Then
					Exit Function
				End If
			Else
				If Not(afDelete_GyoshaKigyoShokuzai_Tanka_Seq(2)) Then
					Exit Function
				End If
			End If
			If apblnEnableTanka_3 Then
				If Not(afUpdate_GyoshaKigyoShokuzai_Tanka_Seq(3)) Then
					Exit Function
				End If
			Else
				If Not(afDelete_GyoshaKigyoShokuzai_Tanka_Seq(3)) Then
					Exit Function
				End If
			End If
		End If
		'ストアド（PM_業者企業食材_承認履歴_登録更新）の実行
		If Not(afExecute_PMGyoshaKigyoShokuzai_ShoninHistory_Update()) Then
			Exit Function
		End If
	End If
	
	afUpdate_GyoshaKigyoShokuzaiAndTanka = True
	
End Function

Function afSelectIsUpdate_GyoshaKigyoShokuzaiMaster(ByRef rblnIsUpdate)
'************************************************************************
'*  関数名      : Function afSelectIsUpdate_GyoshaKigyoShokuzaiMaster
'*  機能概要    : 業者企業食材CDの更新判定
'*  引数        : ByRef rblnIsUpdate : 更新ありと判定した場合True
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	
	afSelectIsUpdate_GyoshaKigyoShokuzaiMaster = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_業者企業食材]"
	xSql = xSql & " WHERE [食材ID] = ?"
	Call xParameterList.AddNumeric(aplngShokuzaiId, 12, 0)			'食材ID:Numeric(12, 0)
	xSql = xSql & " AND [企業反映ﾕｰｻﾞID] = ?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)				'企業反映ﾕｰｻﾞID:Varchar(8)
	xSql = xSql & " AND [企業反映日付] = ?"
	Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)		'企業反映日付:Varchar(19)
	
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afSelectIsUpdate_GyoshaKigyoShokuzaiMaster(result_message_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rblnIsUpdate = True
    Case SQL_DATA_NONE
		rblnIsUpdate = False
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select

	Set xParameterList = Nothing
	
	afSelectIsUpdate_GyoshaKigyoShokuzaiMaster = True
	
End Function

Function afInsert_GyoshaKigyoShokuzaiMaster()
'************************************************************************
'*  関数名      : Function afInsert_GyoshaKigyoShokuzaiMaster
'*  機能概要    : M_業者企業食材の登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14.6.20  「M_食材登録ﾙｰﾙ.商品情報管理更新権限区分」追加対応 by 森川
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
    Dim xResultCode
	
	afInsert_GyoshaKigyoShokuzaiMaster = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [M_業者企業食材] "
	xSql = xSql & "([業者CD]"
	xSql = xSql & ",[業者食材CD]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[業者食材名称]"
	xSql = xSql & ",[業者食材ｶﾅ名称]"
	xSql = xSql & ",[企業食材名称]"
	xSql = xSql & ",[企業食材ｶﾅ名称]"
	xSql = xSql & ",[規格]"
	xSql = xSql & ",[規格ｶﾅ名称]"
	xSql = xSql & ",[大分類CD]"
	xSql = xSql & ",[中分類CD]"
	xSql = xSql & ",[取扱開始日]"
	xSql = xSql & ",[取扱終了日]"
	xSql = xSql & ",[業者新単価開始日]"
	xSql = xSql & ",[業者本部旧売価]"
	xSql = xSql & ",[業者本部新売価]"
	xSql = xSql & ",[業者店舗旧売価]"
	xSql = xSql & ",[業者店舗新売価]"
	xSql = xSql & ",[業者前回新単価開始日]"
	'xSql = xSql & ",[業者前回本部旧売価]"
	'xSql = xSql & ",[業者前回本部新売価]"
	'xSql = xSql & ",[業者前回店舗旧売価]"
	'xSql = xSql & ",[業者前回店舗新売価]"
	xSql = xSql & ",[業者店舗旧単価適用区分]"
	xSql = xSql & ",[業者店舗新単価適用区分]"
	xSql = xSql & ",[新単価開始日]"
	xSql = xSql & ",[本部旧売価]"
	xSql = xSql & ",[本部新売価]"
	xSql = xSql & ",[店舗旧売価]"
	xSql = xSql & ",[店舗新売価]"
	xSql = xSql & ",[店舗旧単価適用区分]"
	xSql = xSql & ",[店舗新単価適用区分]"
	xSql = xSql & ",[前回新単価開始日]"
	'xSql = xSql & ",[前回本部旧売価]"
	'xSql = xSql & ",[前回本部新売価]"
	'xSql = xSql & ",[前回店舗旧売価]"
	'xSql = xSql & ",[前回店舗新売価]"
	xSql = xSql & ",[単価単位]"
	xSql = xSql & ",[発注入数]"
	xSql = xSql & ",[発注単位]"
	xSql = xSql & ",[消費税区分]"
	xSql = xSql & ",[発注区分]"
	xSql = xSql & ",[物流区分]"
	xSql = xSql & ",[新二次店開始日]"
	'xSql = xSql & ",[二次店仕入先CD]"
	'xSql = xSql & ",[新二次店仕入先CD]"
	xSql = xSql & ",[業者単価単位]"
	xSql = xSql & ",[業者発注入数]"
	xSql = xSql & ",[業者発注単位]"
	xSql = xSql & ",[業者消費税区分]"
	xSql = xSql & ",[業者発注区分]"
	xSql = xSql & ",[業者物流区分]"
	xSql = xSql & ",[業者新二次店開始日]"
	'xSql = xSql & ",[業者二次店仕入先CD]"
	'xSql = xSql & ",[業者新二次店仕入先CD]"
	xSql = xSql & ",[諸口区分]"
	xSql = xSql & ",[業者相場品区分]"
	xSql = xSql & ",[相場品区分]"
	xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
	'xSql = xSql & ",[登録ﾕｰｻﾞID]"
	'xSql = xSql & ",[登録日付]"
	xSql = xSql & ",[商品情報管理区分]"
	'xSql = xSql & ",[修正ﾕｰｻﾞID]"
	'xSql = xSql & ",[修正日付]"
	xSql = xSql & ",[企業反映ﾕｰｻﾞID]"
	xSql = xSql & ",[企業反映日付]"
	xSql = xSql & ",[企業更新ﾌﾗｸﾞ]"
	xSql = xSql & ",[業者取扱開始日]"
	xSql = xSql & ",[業者取扱終了日]"
	xSql = xSql & ",[SESSIONID]"
	xSql = xSql & ",[新規作成日時]"
	xSql = xSql & ",[小数発注]"
	xSql = xSql & ",[業者小数発注]"
	xSql = xSql & ",[備考]"
	xSql = xSql & ",[業者備考]"
	xSql = xSql & ")"
	xSql = xSql & " "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS 業者CD"
	Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)
	xSql = xSql & ",? AS 業者食材CD"
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)
	xSql = xSql & ",? AS 企業CD"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & ",? AS 企業食材CD"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)
	xSql = xSql & ",? AS 業者食材名称"
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiName, 50)
	xSql = xSql & ",? AS 業者食材ｶﾅ名称"
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiKanaName, 50)
	xSql = xSql & ",? AS 企業食材名称"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiName, 50)
	xSql = xSql & ",? AS 企業食材ｶﾅ名称"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiKanaName, 50)
	xSql = xSql & ",? AS 規格"
	Call xParameterList.AddVarchar(apstrKikakuName, 20)
	xSql = xSql & ",? AS 規格ｶﾅ名称"
	Call xParameterList.AddVarchar(apstrKikakuKanaName, 50)
	xSql = xSql & ",? AS 大分類CD"
	Call xParameterList.AddNumeric(apintDaiBunruiCd, 4, 0)
	xSql = xSql & ",? AS 中分類CD"
	Call xParameterList.AddNumeric(apintChuBunruiCd, 4, 0)
	xSql = xSql & ",? AS 取扱開始日"
	Call xParameterList.AddVarchar(apstrUsableDateFrom, 10)
	xSql = xSql & ",? AS 取扱終了日"
	Call xParameterList.AddVarchar(apstrUsableDateTo, 10)
	xSql = xSql & ",? AS 業者新単価開始日"
	Call xParameterList.AddVarchar(apstrNewTankaBeginDate, 10)
	xSql = xSql & ",? AS 業者本部旧売価"
	Call xParameterList.AddMoney(apcurOldHonbuBaika)
	xSql = xSql & ",? AS 業者本部新売価"
	Call xParameterList.AddMoney(apcurNewHonbuBaika)
	xSql = xSql & ",? AS 業者店舗旧売価"
	Call xParameterList.AddMoney(apcurOldTenpoBaika)
	xSql = xSql & ",? AS 業者店舗新売価"
	Call xParameterList.AddMoney(apcurNewTenpoBaika)
	xSql = xSql & ",? AS 業者前回新単価開始日"
	Call xParameterList.AddVarchar(P_CON_DATE_ALL_9, 10)
	xSql = xSql & ",? AS 業者店舗旧単価適用区分"
	Call xParameterList.AddNumeric(apintOldTenpoTankaTekiyouKubun, 1, 0)
	xSql = xSql & ",? AS 業者店舗新単価適用区分"
	Call xParameterList.AddNumeric(apintNewTenpoTankaTekiyouKubun, 1, 0)
	xSql = xSql & ",? AS 新単価開始日"
	Call xParameterList.AddVarchar(apstrNewTankaBeginDate, 10)
	xSql = xSql & ",? AS 本部旧売価"
	Call xParameterList.AddMoney(apcurOldHonbuBaika)
	xSql = xSql & ",? AS 本部新売価"
	Call xParameterList.AddMoney(apcurNewHonbuBaika)
	xSql = xSql & ",? AS 店舗旧売価"
	Call xParameterList.AddMoney(apcurOldTenpoBaika)
	xSql = xSql & ",? AS 店舗新売価"
	Call xParameterList.AddMoney(apcurNewTenpoBaika)
	xSql = xSql & ",? AS 店舗旧単価適用区分"
	Call xParameterList.AddNumeric(apintOldTenpoTankaTekiyouKubun, 1, 0)
	xSql = xSql & ",? AS 店舗新単価適用区分"
	Call xParameterList.AddNumeric(apintNewTenpoTankaTekiyouKubun, 1, 0)
	xSql = xSql & ",? AS 前回新単価開始日"
	Call xParameterList.AddVarchar(P_CON_DATE_ALL_9, 10)
	xSql = xSql & ",? AS 単価単位"
	Call xParameterList.AddNumeric(apintTankaTani, 4, 0)
	xSql = xSql & ",? AS 発注入数"
	Call xParameterList.AddMoney(apcurHacchuIrisu)
	xSql = xSql & ",? AS 発注単位"
	Call xParameterList.AddNumeric(apintHacchuTani, 4, 0)
	xSql = xSql & ",? AS 消費税区分"
	Call xParameterList.AddNumeric(apintTaxKubun, 1, 0)
	xSql = xSql & ",? AS 発注区分"
	Call xParameterList.AddNumeric(apintHacchuKubun, 1, 0)
	xSql = xSql & ",? AS 物流区分"
	Call xParameterList.AddNumeric(apintButsuryuKubun, 1, 0)
	xSql = xSql & ",? AS 新二次店開始日"
	Call xParameterList.AddVarchar(P_CON_DATE_ALL_9, 10)
	xSql = xSql & ",? AS 業者単価単位"
	Call xParameterList.AddNumeric(apintTankaTani, 4, 0)
	xSql = xSql & ",? AS 業者発注入数"
	Call xParameterList.AddMoney(apcurHacchuIrisu)
	xSql = xSql & ",? AS 業者発注単位"
	Call xParameterList.AddNumeric(apintHacchuTani, 4, 0)
	xSql = xSql & ",? AS 業者消費税区分"
	Call xParameterList.AddNumeric(apintTaxKubun, 1, 0)
	xSql = xSql & ",? AS 業者発注区分"
	Call xParameterList.AddNumeric(apintHacchuKubun, 1, 0)
	xSql = xSql & ",? AS 業者物流区分"
	Call xParameterList.AddNumeric(apintButsuryuKubun, 1, 0)
	xSql = xSql & ",? AS 業者新二次店開始日"
	Call xParameterList.AddVarchar(P_CON_DATE_ALL_9, 10)
	xSql = xSql & ",? AS 諸口区分"
	Call xParameterList.AddNumeric(apintShokuchiKubun, 1, 0)
	xSql = xSql & ",? AS 業者相場品区分"
	xSql = xSql & ",? AS 相場品区分"
	Select Case apintShokuchiKubun
	Case P_CON_SHOKUCHI_KUBUN_IPPAN
		Call xParameterList.AddNumeric(apintSoubahinKubun, 1, 0)
		Call xParameterList.AddNumeric(apintSoubahinKubun, 1, 0)
	Case P_CON_SHOKUCHI_KUBUN_SHOKUCHI
		Call xParameterList.AddNumeric(2, 1, 0)
		Call xParameterList.AddNumeric(2, 1, 0)
	End Select
	xSql = xSql & ",? AS 配送ﾊﾟﾀｰﾝCD"
	Call xParameterList.AddNumeric(apintHaisouPatternCd, 4, 0)
	If apintUseSafetyFoodKubun = 1 Then
	    xSql = xSql & ",? AS 商品情報管理区分"
	    Call xParameterList.AddNumeric(apintShohinInfoKanriKubun, 1, 0)
	Else
	    xSql = xSql & "," & P_CON_SHOHININFO_KANRI_KUBUN_COVERED & " AS 商品情報管理区分"
	End If
	xSql = xSql & ",? AS 企業反映ﾕｰｻﾞID"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
	xSql = xSql & ",? AS 企業反映日付"
	Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)
	xSql = xSql & ",CASE [発注区分] WHEN 3 THEN 0 WHEN 4 THEN 0 ELSE 1 END AS 企業更新ﾌﾗｸﾞ"
	xSql = xSql & ",? AS 業者取扱開始日"
	Call xParameterList.AddVarchar(apstrUsableDateFrom, 10)
	xSql = xSql & ",? AS 業者取扱終了日"
	Call xParameterList.AddVarchar(apstrUsableDateTo, 10)
	xSql = xSql & ",? AS SESSIONID"
	Call xParameterList.AddVarchar(Session.SessionID, 20)
	xSql = xSql & ",? AS 新規作成日時"
	Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)
	xSql = xSql & ",? AS 小数発注"
	Call xParameterList.AddNumeric(apintDecimalHacchu, 1, 0)
	xSql = xSql & ",? AS 業者小数発注"
	Call xParameterList.AddNumeric(apintDecimalHacchu, 1, 0)
	xSql = xSql & ",? AS 備考"
	Call xParameterList.AddVarchar(apstrShokuzaiBikou, 100)
	xSql = xSql & ",? AS 業者備考"
	Call xParameterList.AddVarchar(apstrShokuzaiBikou, 100)
	xSql = xSql & " FROM [M_仕入先]"
	xSql = xSql & " WHERE [仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)			'仕入先CD:Numeric(8, 0)
	
	'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsert_GyoshaKigyoShokuzaiMaster(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End If
	
	'食材IDの取得
	xParameterList.Clear()
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [食材ID]"
	xSql = xSql & " FROM [M_業者企業食材]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [新規作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)
	Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, aplngShokuzaiId, "afInsert_GyoshaKigyoShokuzaiMaster(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		aplngShokuzaiId = CLng(aplngShokuzaiId)
    Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afInsert_GyoshaKigyoShokuzaiMaster(resultMessage_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
		apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select
	
	Set xParameterList = Nothing
	
	afInsert_GyoshaKigyoShokuzaiMaster = True
	
End Function

Function afUpdate_GyoshaKigyoShokuzaiMaster()
'************************************************************************
'*  関数名      : Function afUpdate_GyoshaKigyoShokuzaiMaster
'*  機能概要    : M_業者企業食材の更新（１回目）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14.6.20  「M_食材登録ﾙｰﾙ.商品情報管理更新権限区分」追加対応 by 森川
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
    Dim xResultCode
	
	afUpdate_GyoshaKigyoShokuzaiMaster = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [M_業者企業食材] SET"
	xSql = xSql & " [業者食材CD] = ?"
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)
	xSql = xSql & ",[業者食材名称] = ?"
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiName, 50)
	xSql = xSql & ",[業者食材ｶﾅ名称] = ?"
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiKanaName, 50)
	xSql = xSql & ",[規格] = ?"
	Call xParameterList.AddVarchar(apstrKikakuName, 20)
	xSql = xSql & ",[規格ｶﾅ名称] = ?"
	Call xParameterList.AddVarchar(apstrKikakuKanaName, 50)
	xSql = xSql & ",[取扱開始日] = ?"
	Call xParameterList.AddVarchar(apstrUsableDateFrom, 10)
	xSql = xSql & ",[取扱終了日] = ?"
	Call xParameterList.AddVarchar(apstrUsableDateTo, 10)
	xSql = xSql & ",[単価単位] = ?"
	Call xParameterList.AddNumeric(apintTankaTani, 4, 0)
	xSql = xSql & ",[消費税区分] = ?"
	Call xParameterList.AddNumeric(apintTaxKubun, 1, 0)
	xSql = xSql & ",[発注区分] = ?"
	Call xParameterList.AddNumeric(apintHacchuKubun, 1, 0)
	xSql = xSql & ",[物流区分] = ?"
	Call xParameterList.AddNumeric(apintButsuryuKubun, 1, 0)
	xSql = xSql & ",[小数発注] = ?"
	Call xParameterList.AddNumeric(apintDecimalHacchu, 1, 0)
	xSql = xSql & ",[備考] = ?"
	Call xParameterList.AddVarchar(apstrShokuzaiBikou, 100)
	xSql = xSql & ",[相場品区分] = ?"
	Call xParameterList.AddNumeric(apintSoubahinKubun, 1, 0)
	xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD] = ?"
	Call xParameterList.AddNumeric(apintHaisouPatternCd, 4, 0)
	If apintUseSafetyFoodKubun = 1 Then
	'*食の安心情報サービスを使用する場合のみ更新対象とする
	    xSql = xSql & ",[商品情報管理区分] = ?"
	    Call xParameterList.AddNumeric(apintShohinInfoKanriKubun, 1, 0)
	End If
	
	xSql = xSql & ",[本部旧売価] = ?"
	xSql = xSql & ",[店舗旧売価] = ?"
	xSql = xSql & ",[店舗旧単価適用区分] = ?"
	xSql = xSql & ",[新単価開始日] = ?"
	xSql = xSql & ",[本部新売価] = ?"
	xSql = xSql & ",[店舗新売価] = ?"
	xSql = xSql & ",[店舗新単価適用区分] = ?"
	xSql = xSql & ",[発注単位] = ?"
	xSql = xSql & ",[発注入数] = ?"
	xSql = xSql & ",[前回本部旧売価] = ?"
	xSql = xSql & ",[前回店舗旧売価] = ?"
	xSql = xSql & ",[前回新単価開始日] = ?"
	xSql = xSql & ",[前回本部新売価] = ?"
	xSql = xSql & ",[前回店舗新売価] = ?"
	Call xParameterList.AddMoney(apcurOldHonbuBaika)						'本部旧売価, money
	Call xParameterList.AddMoney(apcurOldTenpoBaika)						'店舗旧売価, money
	Call xParameterList.AddNumeric(apintOldTenpoTankaTekiyouKubun, 1, 0)	'店舗旧単価適用区分, numeric(1,0)
	Call xParameterList.AddVarchar(apstrNewTankaBeginDate, 10)				'新単価開始日, varchar(10)
	Call xParameterList.AddMoney(apcurNewHonbuBaika)						'本部新売価, money
	Call xParameterList.AddMoney(apcurNewTenpoBaika)						'店舗新売価, money
	Call xParameterList.AddNumeric(apintNewTenpoTankaTekiyouKubun, 1, 0)	'店舗新単価適用区分, numeric(1,0)
	Call xParameterList.AddNumeric(apintHacchuTani, 4, 0)					'発注単位, numeric(4,0)
	Call xParameterList.AddMoney(apcurHacchuIrisu)							'発注入数, money
	Call xParameterList.AddMoney(apcurPrevOldHonbuBaika)					'前回本部旧売価, money
	Call xParameterList.AddMoney(apcurPrevOldTenpoBaika)					'前回店舗旧売価, money
	Call xParameterList.AddVarchar(apstrPrevNewTankaBeginDate, 10)			'前回新単価開始日, varchar(10)
	Call xParameterList.AddMoney(apcurPrevNewHonbuBaika)					'前回本部新売価, money
	Call xParameterList.AddMoney(apcurPrevNewTenpoBaika)					'前回店舗新売価, money
	
	xSql = xSql & ",[新二次店開始日] = [業者新二次店開始日]"
	xSql = xSql & ",[二次店仕入先CD] = [業者二次店仕入先CD]"
	xSql = xSql & ",[新二次店仕入先CD] = [業者新二次店仕入先CD]"

	xSql = xSql & ",[企業反映ﾕｰｻﾞID] = ?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
	xSql = xSql & ",[企業反映日付] = ?"
	Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)
	If Not(apblnExistKigyoShokuzaiCd) Then
		xSql = xSql & ",[企業食材CD] = ?"
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)
	End If
	'FAX業者、未使用業者,登録日付無しは、企業情報を業者情報に上書き
	xSql = xSql & ",[企業食材名称] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [企業食材名称] END"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiName, 50)
	xSql = xSql & ",[企業食材ｶﾅ名称] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [企業食材ｶﾅ名称] END"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiKanaName, 50)
	xSql = xSql & ",[大分類CD] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [大分類CD] END"
	Call xParameterList.AddNumeric(apintDaiBunruiCd, 4, 0)
	xSql = xSql & ",[中分類CD] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [中分類CD] END"
	Call xParameterList.AddNumeric(apintChuBunruiCd, 4, 0)
	xSql = xSql & ",[業者単価単位] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [業者単価単位] END"
	Call xParameterList.AddNumeric(apintTankaTani, 4, 0)
	xSql = xSql & ",[業者消費税区分] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [業者消費税区分] END"
	Call xParameterList.AddNumeric(apintTaxKubun, 1, 0)
	xSql = xSql & ",[業者発注区分] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [業者発注区分] END"
	Call xParameterList.AddNumeric(apintHacchuKubun, 1, 0)
	xSql = xSql & ",[業者物流区分] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [業者物流区分] END"
	Call xParameterList.AddNumeric(apintButsuryuKubun, 1, 0)
	xSql = xSql & ",[業者小数発注] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [業者小数発注] END"
	Call xParameterList.AddNumeric(apintDecimalHacchu, 1, 0)
	xSql = xSql & ",[業者備考] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [業者備考] END"
	Call xParameterList.AddVarchar(apstrShokuzaiBikou, 100)
	xSql = xSql & ",[業者相場品区分] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [業者相場品区分] END"
	Call xParameterList.AddNumeric(apintSoubahinKubun, 1, 0)
	
	xSql = xSql & ",[業者本部旧売価] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [業者本部旧売価] END"
	xSql = xSql & ",[業者店舗旧売価] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [業者店舗旧売価] END"
	xSql = xSql & ",[業者店舗旧単価適用区分] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [業者店舗旧単価適用区分] END"
	xSql = xSql & ",[業者新単価開始日] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [業者新単価開始日] END"
	xSql = xSql & ",[業者本部新売価] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [業者本部新売価] END"
	xSql = xSql & ",[業者店舗新売価] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [業者店舗新売価] END"
	xSql = xSql & ",[業者店舗新単価適用区分] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [業者店舗新単価適用区分] END"
	xSql = xSql & ",[業者発注単位] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [業者発注単位] END"
	xSql = xSql & ",[業者発注入数] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [業者発注入数] END"
	xSql = xSql & ",[業者前回本部旧売価] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [業者前回本部旧売価] END"
	xSql = xSql & ",[業者前回店舗旧売価] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [業者前回店舗旧売価] END"
	xSql = xSql & ",[業者前回新単価開始日] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [業者前回新単価開始日] END"
	xSql = xSql & ",[業者前回本部新売価] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [業者前回本部新売価] END"
	xSql = xSql & ",[業者前回店舗新売価] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [業者前回店舗新売価] END"
	Call xParameterList.AddMoney(apcurOldHonbuBaika)						'本部旧売価, money
	Call xParameterList.AddMoney(apcurOldTenpoBaika)						'店舗旧売価, money
	Call xParameterList.AddNumeric(apintOldTenpoTankaTekiyouKubun, 1, 0)	'店舗旧単価適用区分, numeric(1,0)
	Call xParameterList.AddVarchar(apstrNewTankaBeginDate, 10)				'新単価開始日, varchar(10)
	Call xParameterList.AddMoney(apcurNewHonbuBaika)						'本部新売価, money
	Call xParameterList.AddMoney(apcurNewTenpoBaika)						'店舗新売価, money
	Call xParameterList.AddNumeric(apintNewTenpoTankaTekiyouKubun, 1, 0)	'店舗新単価適用区分, numeric(1,0)
	Call xParameterList.AddNumeric(apintHacchuTani, 4, 0)					'発注単位, numeric(4,0)
	Call xParameterList.AddMoney(apcurHacchuIrisu)							'発注入数, money
	Call xParameterList.AddMoney(apcurPrevOldHonbuBaika)					'前回本部旧売価, money
	Call xParameterList.AddMoney(apcurPrevOldTenpoBaika)					'前回店舗旧売価, money
	Call xParameterList.AddVarchar(apstrPrevNewTankaBeginDate, 10)			'前回新単価開始日, varchar(10)
	Call xParameterList.AddMoney(apcurPrevNewHonbuBaika)					'前回本部新売価, money
	Call xParameterList.AddMoney(apcurPrevNewTenpoBaika)					'前回店舗新売価, money
	
	If apintShiiresakiHacchuKubun > P_CON_SHIIRESAKI_HACCHU_KUBUN_WEB Then
		'FAX or 未参加
		If apintBefore_ShoriMode = P_CON_SHORI_MODE_SHOKUZAI_SHONIN Then
			'承認画面
			xSql = xSql & ",[業者取扱開始日] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [業者取扱開始日] END"
			xSql = xSql & ",[業者取扱終了日] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [業者取扱終了日] END"
		Else
			'企業食材画面
			xSql = xSql & ",[業者取扱開始日] = CASE WHEN [登録日付] IS NULL THEN ? ELSE [業者取扱開始日] END"
			xSql = xSql & ",[業者取扱終了日] = CASE WHEN [登録日付] IS NULL THEN ? ELSE [業者取扱終了日] END"
		End If
		Call xParameterList.AddVarchar(apstrUsableDateFrom, 10)
		Call xParameterList.AddVarchar(apstrUsableDateTo, 10)
	Else
		xSql = xSql & ",[業者取扱開始日] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [業者取扱開始日] END"
		xSql = xSql & ",[業者取扱終了日] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [業者取扱終了日] END"
		Call xParameterList.AddVarchar(apstrCurrent_UsableDateFrom, 10)
		Call xParameterList.AddVarchar(apstrCurrent_UsableDateTo, 10)
	End If
	If apintBefore_ShoriMode = P_CON_SHORI_MODE_SHOKUZAI_SHONIN Then
		xSql = xSql & ",[企業更新ﾌﾗｸﾞ] ="
		xSql = xSql & " CASE WHEN "
		xSql = xSql & "([企業食材名称] = CASE WHEN [M_企業仕入先].[業者委任ﾌﾗｸﾞ] = 1 THEN ? ELSE [企業食材名称] END"
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiName, 50)
		xSql = xSql & " AND [企業食材ｶﾅ名称] = CASE WHEN [M_企業仕入先].[業者委任ﾌﾗｸﾞ] = 1 THEN ? ELSE [企業食材ｶﾅ名称] END"
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiKanaName, 50)
		xSql = xSql & " AND [大分類CD] = CASE WHEN [M_企業仕入先].[業者委任ﾌﾗｸﾞ] = 1 THEN ? ELSE [大分類CD] END"
		Call xParameterList.AddNumeric(apintDaiBunruiCd, 4, 0)
		xSql = xSql & " AND [中分類CD] = CASE WHEN [M_企業仕入先].[業者委任ﾌﾗｸﾞ] = 1 THEN ? ELSE [中分類CD] END"
		Call xParameterList.AddNumeric(apintChuBunruiCd, 4, 0)
		xSql = xSql & " AND [業者単価単位] = ?"
		Call xParameterList.AddNumeric(apintTankaTani, 4, 0)
		xSql = xSql & " AND [業者消費税区分] = ?"
		Call xParameterList.AddNumeric(apintTaxKubun, 1, 0)
		xSql = xSql & " AND [業者発注区分] = ?"
		Call xParameterList.AddNumeric(apintHacchuKubun, 1, 0)
		xSql = xSql & " AND [業者物流区分] = ?"
		Call xParameterList.AddNumeric(apintButsuryuKubun, 1, 0)
		xSql = xSql & " AND [業者小数発注] = ?"
		Call xParameterList.AddNumeric(apintDecimalHacchu, 1, 0)
		xSql = xSql & " AND [業者備考] = ?"
		Call xParameterList.AddVarchar(apstrShokuzaiBikou, 100)
		xSql = xSql & " AND [業者相場品区分] = ?"
		Call xParameterList.AddNumeric(apintSoubahinKubun, 1, 0)
		xSql = xSql & " AND [業者本部旧売価] = ?"
		Call xParameterList.AddMoney(apcurOldHonbuBaika)
		xSql = xSql & " AND [業者店舗旧売価] = ?"
		Call xParameterList.AddMoney(apcurOldTenpoBaika)
		xSql = xSql & " AND [業者店舗旧単価適用区分] = ?"
		Call xParameterList.AddNumeric(apintOldTenpoTankaTekiyouKubun, 1, 0)
		xSql = xSql & " AND [業者新単価開始日] = ?"
		Call xParameterList.AddVarchar(apstrNewTankaBeginDate, 10)
		xSql = xSql & " AND [業者本部新売価] = ?"
		Call xParameterList.AddMoney(apcurNewHonbuBaika)
		xSql = xSql & " AND [業者店舗新売価] = ?"
		Call xParameterList.AddMoney(apcurNewTenpoBaika)
		xSql = xSql & " AND [業者店舗新単価適用区分] = ?"
		Call xParameterList.AddNumeric(apintNewTenpoTankaTekiyouKubun, 1, 0)
		xSql = xSql & " AND [業者発注単位] = ?"
		Call xParameterList.AddNumeric(apintHacchuTani, 4, 0)
		xSql = xSql & " AND [業者発注入数] = ?"
		Call xParameterList.AddMoney(apcurHacchuIrisu)
		xSql = xSql & ")"
		xSql = xSql & " THEN 0"
		xSql = xSql & " ELSE 1"
		xSql = xSql & " END"
	Else
		xSql = xSql & ",[企業更新ﾌﾗｸﾞ] = CASE WHEN [M_仕入先].[発注区分] > 2 THEN 0 ELSE 1 END"
	End If
	xSql = xSql & " FROM [M_業者企業食材]"
	xSql = xSql & " INNER JOIN [M_仕入先]"
	xSql = xSql & " ON [M_仕入先].[仕入先CD] = [M_業者企業食材].[業者CD]"
	xSql = xSql & " INNER JOIN [M_企業仕入先]"
	xSql = xSql & " ON [M_企業仕入先].[企業CD] = [M_業者企業食材].[企業CD]"
	xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = [M_業者企業食材].[業者CD]"
	xSql = xSql & " WHERE [食材ID] = ?"
	Call xParameterList.AddNumeric(aplngShokuzaiId, 12, 0)			'食材ID:Numeric(12, 0)
	If apintBefore_ShoriMode = P_CON_SHORI_MODE_KIGYO_SHOKUZAI_SHOKUZAI Then
		'企業食材マスタからの更新の場合、変更が無ければ更新しない
		xSql = xSql & " AND ([M_業者企業食材].[業者食材CD] <> ?"
		Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)
		xSql = xSql & " OR [M_業者企業食材].[業者食材名称] <> ?"
		Call xParameterList.AddVarchar(apstrGyoshaShokuzaiName, 50)
		xSql = xSql & " OR [M_業者企業食材].[業者食材ｶﾅ名称] <> ?"
		Call xParameterList.AddVarchar(apstrGyoshaShokuzaiKanaName, 50)
		xSql = xSql & " OR [M_業者企業食材].[規格] <> ?"
		Call xParameterList.AddVarchar(apstrKikakuName, 20)
		xSql = xSql & " OR [M_業者企業食材].[規格ｶﾅ名称] <> ?"
		Call xParameterList.AddVarchar(apstrKikakuKanaName, 50)
		xSql = xSql & " OR [M_業者企業食材].[取扱開始日] <> ?"
		Call xParameterList.AddVarchar(apstrUsableDateFrom, 10)
		xSql = xSql & " OR [M_業者企業食材].[取扱終了日] <> ?"
		Call xParameterList.AddVarchar(apstrUsableDateTo, 10)
		xSql = xSql & " OR [M_業者企業食材].[本部旧売価] <> ?"
		Call xParameterList.AddMoney(apcurOldHonbuBaika)
		xSql = xSql & " OR [M_業者企業食材].[店舗旧売価] <> ?"
		Call xParameterList.AddMoney(apcurOldTenpoBaika)
		xSql = xSql & " OR [M_業者企業食材].[店舗旧単価適用区分] <> ?"
		Call xParameterList.AddNumeric(apintOldTenpoTankaTekiyouKubun, 1, 0)
		xSql = xSql & " OR [M_業者企業食材].[新単価開始日] <> ?"
		Call xParameterList.AddVarchar(apstrNewTankaBeginDate, 10)
		xSql = xSql & " OR [M_業者企業食材].[本部新売価] <> ?"
		Call xParameterList.AddMoney(apcurNewHonbuBaika)
		xSql = xSql & " OR [M_業者企業食材].[店舗新売価] <> ?"
		Call xParameterList.AddMoney(apcurNewTenpoBaika)
		xSql = xSql & " OR [M_業者企業食材].[店舗新単価適用区分] <> ?"
		Call xParameterList.AddNumeric(apintNewTenpoTankaTekiyouKubun, 1, 0)
		xSql = xSql & " OR [M_業者企業食材].[発注単位] <> ?"
		Call xParameterList.AddNumeric(apintHacchuTani, 4, 0)
		xSql = xSql & " OR [M_業者企業食材].[発注入数] <> ?"
		Call xParameterList.AddMoney(apcurHacchuIrisu)
		xSql = xSql & " OR [M_業者企業食材].[単価単位] <> ?"
		Call xParameterList.AddNumeric(apintTankaTani, 4, 0)
		xSql = xSql & " OR [M_業者企業食材].[消費税区分] <> ?"
		Call xParameterList.AddNumeric(apintTaxKubun, 1, 0)
		xSql = xSql & " OR [M_業者企業食材].[発注区分] <> ?"
		Call xParameterList.AddNumeric(apintHacchuKubun, 1, 0)
		xSql = xSql & " OR [M_業者企業食材].[物流区分] <> ?"
		Call xParameterList.AddNumeric(apintButsuryuKubun, 1, 0)
		xSql = xSql & " OR [M_業者企業食材].[小数発注] <> ?"
		Call xParameterList.AddNumeric(apintDecimalHacchu, 1, 0)
		xSql = xSql & " OR [M_業者企業食材].[備考] <> ?"
		Call xParameterList.AddVarchar(apstrShokuzaiBikou, 100)
		xSql = xSql & " OR [M_業者企業食材].[相場品区分] <> ?"
		Call xParameterList.AddNumeric(apintSoubahinKubun, 1, 0)
		xSql = xSql & " OR [M_業者企業食材].[配送ﾊﾟﾀｰﾝCD] <> ?"
		Call xParameterList.AddNumeric(apintHaisouPatternCd, 4, 0)
		If apintUseSafetyFoodKubun = 1 Then
		    xSql = xSql & " OR [M_業者企業食材].[商品情報管理区分] <> ?"
		    Call xParameterList.AddNumeric(apintShohinInfoKanriKubun, 1, 0)
		End If
		xSql = xSql & " OR [M_業者企業食材].[業者取扱開始日] <> ?"
		Call xParameterList.AddVarchar(apstrCurrent_UsableDateFrom, 10)
		xSql = xSql & " OR [M_業者企業食材].[業者取扱終了日] <> ?"
		Call xParameterList.AddVarchar(apstrCurrent_UsableDateTo, 10)
		xSql = xSql & " OR [M_業者企業食材].[企業食材名称] <> CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [企業食材名称] END"
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiName, 50)
		xSql = xSql & " OR [M_業者企業食材].[企業食材ｶﾅ名称] <> CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [企業食材ｶﾅ名称] END"
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiKanaName, 50)
		xSql = xSql & " OR [M_業者企業食材].[大分類CD] <> CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [大分類CD] END"
		Call xParameterList.AddNumeric(apintDaiBunruiCd, 4, 0)
		xSql = xSql & " OR [M_業者企業食材].[中分類CD] <> CASE WHEN [M_仕入先].[発注区分] > 2 OR [登録日付] IS NULL THEN ? ELSE [中分類CD] END"
		Call xParameterList.AddNumeric(apintChuBunruiCd, 4, 0)
		If apblnEnableTanka_2 Then
			xSql = xSql & " OR NOT EXISTS "
			xSql = xSql & "(SELECT *"
			xSql = xSql & " FROM [M_業者企業食材_単価] WITH(NOLOCK)"
			xSql = xSql & " WHERE [M_業者企業食材_単価].[食材ID] = [M_業者企業食材].[食材ID]"
			xSql = xSql & " AND [M_業者企業食材_単価].[食材ID枝番] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[本部旧売価] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[店舗旧売価] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[店舗旧単価適用区分] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[新単価開始日] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[本部新売価] = ?"
            xSql = xSql & " AND [M_業者企業食材_単価].[店舗新売価] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[店舗新単価適用区分] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[発注単位] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[発注入数] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[前回本部旧売価] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[前回店舗旧売価] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[前回新単価開始日] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[前回本部新売価] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[前回店舗新売価] = ?"
			xSql = xSql & ")"
			Call xParameterList.AddNumeric(2, 1, 0)									'食材ID枝番, numeric(1,0)
			Call xParameterList.AddMoney(apcurOldHonbuBaika_2)						'本部旧売価, money
			Call xParameterList.AddMoney(apcurOldTenpoBaika_2)						'店舗旧売価, money
			Call xParameterList.AddNumeric(apintOldTenpoTankaTekiyouKubun_2, 1, 0)	'店舗旧単価適用区分, numeric(1,0)
			Call xParameterList.AddVarchar(apstrNewTankaBeginDate, 10)				'新単価開始日, varchar(10)
			Call xParameterList.AddMoney(apcurNewHonbuBaika_2)						'本部新売価, money
			Call xParameterList.AddMoney(apcurNewTenpoBaika_2)						'店舗新売価, money
			Call xParameterList.AddNumeric(apintNewTenpoTankaTekiyouKubun_2, 1, 0)	'店舗新単価適用区分, numeric(1,0)
			Call xParameterList.AddNumeric(apintHacchuTani_2, 4, 0)					'発注単位, numeric(4,0)
			Call xParameterList.AddMoney(apcurHacchuIrisu_2)						'発注入数, money
			Call xParameterList.AddMoney(apcurPrevOldHonbuBaika_2)					'前回本部旧売価, money
			Call xParameterList.AddMoney(apcurPrevOldTenpoBaika_2)					'前回店舗旧売価, money
			Call xParameterList.AddVarchar(apstrPrevNewTankaBeginDate, 10)			'前回新単価開始日, varchar(10)
			Call xParameterList.AddMoney(apcurPrevNewHonbuBaika_2)					'前回本部新売価, money
			Call xParameterList.AddMoney(apcurPrevNewTenpoBaika_2)					'前回店舗新売価, money
		Else
			xSql = xSql & " OR EXISTS "
			xSql = xSql & "(SELECT *"
			xSql = xSql & " FROM [M_業者企業食材_単価] WITH(NOLOCK)"
			xSql = xSql & " WHERE [M_業者企業食材_単価].[食材ID] = [M_業者企業食材].[食材ID]"
			xSql = xSql & " AND [M_業者企業食材_単価].[食材ID枝番] = 2"
			xSql = xSql & ")"
		End If
		If apblnEnableTanka_3 Then
			xSql = xSql & " OR NOT EXISTS "
			xSql = xSql & "(SELECT *"
			xSql = xSql & " FROM [M_業者企業食材_単価] WITH(NOLOCK)"
			xSql = xSql & " WHERE [M_業者企業食材_単価].[食材ID] = [M_業者企業食材].[食材ID]"
			xSql = xSql & " AND [M_業者企業食材_単価].[食材ID枝番] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[本部旧売価] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[店舗旧売価] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[店舗旧単価適用区分] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[新単価開始日] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[本部新売価] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[店舗新売価] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[店舗新単価適用区分] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[発注単位] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[発注入数] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[前回本部旧売価] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[前回店舗旧売価] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[前回新単価開始日] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[前回本部新売価] = ?"
			xSql = xSql & " AND [M_業者企業食材_単価].[前回店舗新売価] = ?"
			xSql = xSql & ")"
			Call xParameterList.AddNumeric(3, 1, 0)									'食材ID枝番, numeric(1,0)
			Call xParameterList.AddMoney(apcurOldHonbuBaika_3)						'本部旧売価, money
			Call xParameterList.AddMoney(apcurOldTenpoBaika_3)						'店舗旧売価, money
			Call xParameterList.AddNumeric(apintOldTenpoTankaTekiyouKubun_3, 1, 0)	'店舗旧単価適用区分, numeric(1,0)
			Call xParameterList.AddVarchar(apstrNewTankaBeginDate, 10)				'新単価開始日, varchar(10)
			Call xParameterList.AddMoney(apcurNewHonbuBaika_3)						'本部新売価, money
			Call xParameterList.AddMoney(apcurNewTenpoBaika_3)						'店舗新売価, money
			Call xParameterList.AddNumeric(apintNewTenpoTankaTekiyouKubun_3, 1, 0)	'店舗新単価適用区分, numeric(1,0)
			Call xParameterList.AddNumeric(apintHacchuTani_3, 4, 0)					'発注単位, numeric(4,0)
			Call xParameterList.AddMoney(apcurHacchuIrisu_3)						'発注入数, money
			Call xParameterList.AddMoney(apcurPrevOldHonbuBaika_3)					'前回本部旧売価, money
			Call xParameterList.AddMoney(apcurPrevOldTenpoBaika_3)					'前回店舗旧売価, money
			Call xParameterList.AddVarchar(apstrPrevNewTankaBeginDate, 10)			'前回新単価開始日, varchar(10)
			Call xParameterList.AddMoney(apcurPrevNewHonbuBaika_3)					'前回本部新売価, money
			Call xParameterList.AddMoney(apcurPrevNewTenpoBaika_3)					'前回店舗新売価, money
		Else
			xSql = xSql & " OR EXISTS "
			xSql = xSql & "(SELECT *"
			xSql = xSql & " FROM [M_業者企業食材_単価] WITH(NOLOCK)"
			xSql = xSql & " WHERE [M_業者企業食材_単価].[食材ID] = [M_業者企業食材].[食材ID]"
			xSql = xSql & " AND [M_業者企業食材_単価].[食材ID枝番] = 3"
			xSql = xSql & ")"
		End If
		If apstrOptionalHaisouPattern <> "" Then
			xSql = xSql & " OR NOT EXISTS "
			xSql = xSql & "(SELECT *"
			xSql = xSql & " FROM [M_仕入先追加配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
			xSql = xSql & " WHERE [M_仕入先追加配送ﾊﾟﾀｰﾝ].[食材ID] = [M_業者企業食材].[食材ID]"
			xSql = xSql & " AND [M_仕入先追加配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD] IN "
			xSql = xSql & "("
			xArray = Split(apstrOptionalHaisouPattern, ",")
			For xIdx = 0 To UBound(xArray)
				If xIdx = 0 Then
					xSql = xSql & "?"
				Else
					xSql = xSql & ",?"
				End If
				Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
			Next
			xSql = xSql & ")"
			xSql = xSql & ")"
		End If
		xSql = xSql & " OR EXISTS "
		xSql = xSql & "(SELECT *"
		xSql = xSql & " FROM [M_仕入先追加配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
		xSql = xSql & " WHERE [M_仕入先追加配送ﾊﾟﾀｰﾝ].[食材ID] = [M_業者企業食材].[食材ID]"
		If apstrOptionalHaisouPattern <> "" Then
			xSql = xSql & " AND [M_仕入先追加配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD] NOT IN "
			xSql = xSql & "("
			xArray = Split(apstrOptionalHaisouPattern, ",")
			For xIdx = 0 To UBound(xArray)
				If xIdx = 0 Then
					xSql = xSql & "?"
				Else
					xSql = xSql & ",?"
				End If
				Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
			Next
			xSql = xSql & ")"
		End If
		xSql = xSql & ")"
		xSql = xSql & ")"
	End If
	
	'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdate_GyoshaKigyoShokuzaiMaster(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End If

	Set xParameterList = Nothing
	
	afUpdate_GyoshaKigyoShokuzaiMaster = True
	
End Function


Function afInsert_GyoshaKigyoShokuzai_Tanka_Seq(ByVal vSeqNo)
'************************************************************************
'*  関数名      : Function afInsert_GyoshaKigyoShokuzai_Tanka_Seq
'*  機能概要    : M_業者企業食材_単価の登録
'*  引数        : ByVal vSeqNo : 枝番（2 or 3）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xIdx
    Dim xResultCode
	
	afInsert_GyoshaKigyoShokuzai_Tanka_Seq = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [M_業者企業食材_単価] "
	xSql = xSql & "([食材ID]"
	xSql = xSql & ",[食材ID枝番]"
	xSql = xSql & ",[規格]"
	xSql = xSql & ",[規格ｶﾅ名称]"
	xSql = xSql & ",[取扱開始日]"
	xSql = xSql & ",[取扱終了日]"
	xSql = xSql & ",[業者取扱開始日]"
	xSql = xSql & ",[業者取扱終了日]"
	xSql = xSql & ",[本部旧売価]"
	xSql = xSql & ",[店舗旧売価]"
	xSql = xSql & ",[店舗旧単価適用区分]"
	xSql = xSql & ",[新単価開始日]"
	xSql = xSql & ",[本部新売価]"
	xSql = xSql & ",[店舗新売価]"
	xSql = xSql & ",[店舗新単価適用区分]"
	xSql = xSql & ",[発注単位]"
	xSql = xSql & ",[発注入数]"
	xSql = xSql & ",[備考]"
	xSql = xSql & ",[前回本部旧売価]"
	xSql = xSql & ",[前回店舗旧売価]"
	xSql = xSql & ",[前回新単価開始日]"
	xSql = xSql & ",[前回本部新売価]"
	xSql = xSql & ",[前回店舗新売価]"
	xSql = xSql & ",[業者本部旧売価]"
	xSql = xSql & ",[業者店舗旧売価]"
	xSql = xSql & ",[業者店舗旧単価適用区分]"
	xSql = xSql & ",[業者新単価開始日]"
	xSql = xSql & ",[業者本部新売価]"
	xSql = xSql & ",[業者店舗新売価]"
	xSql = xSql & ",[業者店舗新単価適用区分]"
	xSql = xSql & ",[業者発注単位]"
	xSql = xSql & ",[業者発注入数]"
	xSql = xSql & ",[業者備考]"
	xSql = xSql & ",[業者前回本部旧売価]"
	xSql = xSql & ",[業者前回店舗旧売価]"
	xSql = xSql & ",[業者前回新単価開始日]"
	xSql = xSql & ",[業者前回本部新売価]"
	xSql = xSql & ",[業者前回店舗新売価]"
	xSql = xSql & ")"
	xSql = xSql & " "
	xSql = xSql & "SELECT"
	xSql = xSql & " [食材ID]"
	xSql = xSql & ",? AS 食材ID枝番"
	Call xParameterList.AddNumeric(vSeqNo, 1, 0)	'食材ID枝番, numeric(1,0)
	xSql = xSql & ",[規格]"
	xSql = xSql & ",[規格ｶﾅ名称]"
	xSql = xSql & ",[取扱開始日]"
	xSql = xSql & ",[取扱終了日]"
	xSql = xSql & ",[業者取扱開始日]"
	xSql = xSql & ",[業者取扱終了日]"
	xSql = xSql & ",? AS 本部旧売価"
	xSql = xSql & ",? AS 店舗旧売価"
	xSql = xSql & ",? AS 店舗旧単価適用区分"
	xSql = xSql & ",? AS 新単価開始日"
	xSql = xSql & ",? AS 本部新売価"
	xSql = xSql & ",? AS 店舗新売価"
	xSql = xSql & ",? AS 店舗新単価適用区分"
	xSql = xSql & ",? AS 発注単位"
	xSql = xSql & ",? AS 発注入数"
	xSql = xSql & ",? AS 備考"
	xSql = xSql & ",? AS 前回本部旧売価"
	xSql = xSql & ",? AS 前回店舗旧売価"
	xSql = xSql & ",? AS 前回新単価開始日"
	xSql = xSql & ",? AS 前回本部新売価"
	xSql = xSql & ",? AS 前回店舗新売価"
	xSql = xSql & ",? AS 業者本部旧売価"
	xSql = xSql & ",? AS 業者店舗旧売価"
	xSql = xSql & ",? AS 業者店舗旧単価適用区分"
	xSql = xSql & ",? AS 業者新単価開始日"
	xSql = xSql & ",? AS 業者本部新売価"
	xSql = xSql & ",? AS 業者店舗新売価"
	xSql = xSql & ",? AS 業者店舗新単価適用区分"
	xSql = xSql & ",? AS 業者発注単位"
	xSql = xSql & ",? AS 業者発注入数"
	xSql = xSql & ",? AS 業者備考"
	xSql = xSql & ",? AS 業者前回本部旧売価"
	xSql = xSql & ",? AS 業者前回店舗旧売価"
	xSql = xSql & ",? AS 業者前回新単価開始日"
	xSql = xSql & ",? AS 業者前回本部新売価"
	xSql = xSql & ",? AS 業者前回店舗新売価"
	
	For xIdx = 0 To 1
		Select Case vSeqNo
		Case 2
			Call xParameterList.AddMoney(apcurOldHonbuBaika_2)						'本部旧売価, money
			Call xParameterList.AddMoney(apcurOldTenpoBaika_2)						'店舗旧売価, money
			Call xParameterList.AddNumeric(apintOldTenpoTankaTekiyouKubun_2, 1, 0)	'店舗旧単価適用区分, numeric(1,0)
			Call xParameterList.AddVarchar(apstrNewTankaBeginDate, 10)				'新単価開始日, varchar(10)
			Call xParameterList.AddMoney(apcurNewHonbuBaika_2)						'本部新売価, money
			Call xParameterList.AddMoney(apcurNewTenpoBaika_2)						'店舗新売価, money
			Call xParameterList.AddNumeric(apintNewTenpoTankaTekiyouKubun_2, 1, 0)	'店舗新単価適用区分, numeric(1,0)
			Call xParameterList.AddNumeric(apintHacchuTani_2, 4, 0)					'発注単位, numeric(4,0)
			Call xParameterList.AddMoney(apcurHacchuIrisu_2)						'発注入数, money
			Call xParameterList.AddVarchar(apstrShokuzaiBikou_2, 100)				'備考, varchar(100)
			Call xParameterList.AddMoney(apcurPrevOldHonbuBaika_2)					'前回本部旧売価, money
			Call xParameterList.AddMoney(apcurPrevOldTenpoBaika_2)					'前回店舗旧売価, money
			Call xParameterList.AddVarchar(apstrPrevNewTankaBeginDate, 10)			'前回新単価開始日, varchar(10)
			Call xParameterList.AddMoney(apcurPrevNewHonbuBaika_2)					'前回本部新売価, money
			Call xParameterList.AddMoney(apcurPrevNewTenpoBaika_2)					'前回店舗新売価, money
		Case 3
			Call xParameterList.AddMoney(apcurOldHonbuBaika_3)						'本部旧売価, money
			Call xParameterList.AddMoney(apcurOldTenpoBaika_3)						'店舗旧売価, money
			Call xParameterList.AddNumeric(apintOldTenpoTankaTekiyouKubun_3, 1, 0)	'店舗旧単価適用区分, numeric(1,0)
			Call xParameterList.AddVarchar(apstrNewTankaBeginDate, 10)				'新単価開始日, varchar(10)
			Call xParameterList.AddMoney(apcurNewHonbuBaika_3)						'本部新売価, money
			Call xParameterList.AddMoney(apcurNewTenpoBaika_3)						'店舗新売価, money
			Call xParameterList.AddNumeric(apintNewTenpoTankaTekiyouKubun_3, 1, 0)	'店舗新単価適用区分, numeric(1,0)
			Call xParameterList.AddNumeric(apintHacchuTani_3, 4, 0)					'発注単位, numeric(4,0)
			Call xParameterList.AddMoney(apcurHacchuIrisu_3)						'発注入数, money
			Call xParameterList.AddVarchar(apstrShokuzaiBikou_3, 100)				'備考, varchar(100)
			Call xParameterList.AddMoney(apcurPrevOldHonbuBaika_3)					'前回本部旧売価, money
			Call xParameterList.AddMoney(apcurPrevOldTenpoBaika_3)					'前回店舗旧売価, money
			Call xParameterList.AddVarchar(apstrPrevNewTankaBeginDate, 10)			'前回新単価開始日, varchar(10)
			Call xParameterList.AddMoney(apcurPrevNewHonbuBaika_3)					'前回本部新売価, money
			Call xParameterList.AddMoney(apcurPrevNewTenpoBaika_3)					'前回店舗新売価, money
		End Select
	Next
	xSql = xSql & " FROM [M_業者企業食材]"
	xSql = xSql & " WHERE [食材ID] = ?"
	Call xParameterList.AddNumeric(aplngShokuzaiId, 8, 0)			'食材ID, numeric(8,0)
	
	'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsert_GyoshaKigyoShokuzai_Tanka_Seq(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End If

	Set xParameterList = Nothing
	
	afInsert_GyoshaKigyoShokuzai_Tanka_Seq = True
	
End Function

Function afUpdate_GyoshaKigyoShokuzai_Tanka_Seq(ByVal vSeqNo)
'************************************************************************
'*  関数名      : Function afUpdate_GyoshaKigyoShokuzai_Tanka_Seq
'*  機能概要    : M_業者企業食材_単価の更新
'*  引数        : ByVal vSeqNo : 枝番（2 or 3）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xIdx
    Dim xResultCode
	
	afUpdate_GyoshaKigyoShokuzai_Tanka_Seq = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_業者企業食材_単価]"
	xSql = xSql & " WHERE [食材ID] = ?"
	xSql = xSql & " AND [食材ID枝番] = ?"
	Call xParameterList.AddNumeric(aplngShokuzaiId, 8, 0)	'食材ID, numeric(8,0)
	Call xParameterList.AddNumeric(vSeqNo, 1, 0)			'食材ID枝番, numeric(1,0)
	
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afUpdate_GyoshaKigyoShokuzai_Tanka_Seq(result_message_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		xParameterList.Clear()
		'SQL文
		xSql = ""
		xSql = xSql & "UPDATE [M_業者企業食材_単価] SET"
		xSql = xSql & " [規格] = [M_業者企業食材].[規格]"
		xSql = xSql & ",[規格ｶﾅ名称] = [M_業者企業食材].[規格ｶﾅ名称]"
		xSql = xSql & ",[取扱開始日] = [M_業者企業食材].[取扱開始日]"
		xSql = xSql & ",[取扱終了日] = [M_業者企業食材].[取扱終了日]"
		xSql = xSql & ",[業者取扱開始日] = [M_業者企業食材].[業者取扱開始日]"
		xSql = xSql & ",[業者取扱終了日] = [M_業者企業食材].[業者取扱終了日]"
		xSql = xSql & ",[本部旧売価] = ?"
		xSql = xSql & ",[店舗旧売価] = ?"
		xSql = xSql & ",[店舗旧単価適用区分] = ?"
		xSql = xSql & ",[新単価開始日] = ?"
		xSql = xSql & ",[本部新売価] = ?"
		xSql = xSql & ",[店舗新売価] = ?"
		xSql = xSql & ",[店舗新単価適用区分] = ?"
		xSql = xSql & ",[発注単位] = ?"
		xSql = xSql & ",[発注入数] = ?"
		xSql = xSql & ",[備考] = ?"
		xSql = xSql & ",[前回本部旧売価] = ?"
		xSql = xSql & ",[前回店舗旧売価] = ?"
		xSql = xSql & ",[前回新単価開始日] = ?"
		xSql = xSql & ",[前回本部新売価] = ?"
		xSql = xSql & ",[前回店舗新売価] = ?"
		xSql = xSql & ",[業者本部旧売価] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [M_業者企業食材].[登録日付] IS NULL THEN ? ELSE [M_業者企業食材_単価].[業者本部旧売価] END"
		xSql = xSql & ",[業者店舗旧売価] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [M_業者企業食材].[登録日付] IS NULL THEN ? ELSE [M_業者企業食材_単価].[業者店舗旧売価] END"
		xSql = xSql & ",[業者店舗旧単価適用区分] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [M_業者企業食材].[登録日付] IS NULL THEN ? ELSE [M_業者企業食材_単価].[業者店舗旧単価適用区分] END"
		xSql = xSql & ",[業者新単価開始日] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [M_業者企業食材].[登録日付] IS NULL THEN ? ELSE [M_業者企業食材_単価].[業者新単価開始日] END"
		xSql = xSql & ",[業者本部新売価] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [M_業者企業食材].[登録日付] IS NULL THEN ? ELSE [M_業者企業食材_単価].[業者本部新売価] END"
		xSql = xSql & ",[業者店舗新売価] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [M_業者企業食材].[登録日付] IS NULL THEN ? ELSE [M_業者企業食材_単価].[業者店舗新売価] END"
		xSql = xSql & ",[業者店舗新単価適用区分] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [M_業者企業食材].[登録日付] IS NULL THEN ? ELSE [M_業者企業食材_単価].[業者店舗新単価適用区分] END"
		xSql = xSql & ",[業者発注単位] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [M_業者企業食材].[登録日付] IS NULL THEN ? ELSE [M_業者企業食材_単価].[業者発注単位] END"
		xSql = xSql & ",[業者発注入数] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [M_業者企業食材].[登録日付] IS NULL THEN ? ELSE [M_業者企業食材_単価].[業者発注入数] END"
		xSql = xSql & ",[業者備考] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [M_業者企業食材].[登録日付] IS NULL THEN ? ELSE [M_業者企業食材_単価].[業者備考] END"
		xSql = xSql & ",[業者前回本部旧売価] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [M_業者企業食材].[登録日付] IS NULL THEN ? ELSE [M_業者企業食材_単価].[業者前回本部旧売価] END"
		xSql = xSql & ",[業者前回店舗旧売価] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [M_業者企業食材].[登録日付] IS NULL THEN ? ELSE [M_業者企業食材_単価].[業者前回店舗旧売価] END"
		xSql = xSql & ",[業者前回新単価開始日] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [M_業者企業食材].[登録日付] IS NULL THEN ? ELSE [M_業者企業食材_単価].[業者前回新単価開始日] END"
		xSql = xSql & ",[業者前回本部新売価] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [M_業者企業食材].[登録日付] IS NULL THEN ? ELSE [M_業者企業食材_単価].[業者前回本部新売価] END"
		xSql = xSql & ",[業者前回店舗新売価] = CASE WHEN [M_仕入先].[発注区分] > 2 OR [M_業者企業食材].[登録日付] IS NULL THEN ? ELSE [M_業者企業食材_単価].[業者前回店舗新売価] END"
		For xIdx = 0 To 1
			Select Case vSeqNo
			Case 2
				Call xParameterList.AddMoney(apcurOldHonbuBaika_2)						'本部旧売価, money
				Call xParameterList.AddMoney(apcurOldTenpoBaika_2)						'店舗旧売価, money
				Call xParameterList.AddNumeric(apintOldTenpoTankaTekiyouKubun_2, 1, 0)	'店舗旧単価適用区分, numeric(1,0)
				Call xParameterList.AddVarchar(apstrNewTankaBeginDate, 10)				'新単価開始日, varchar(10)
				Call xParameterList.AddMoney(apcurNewHonbuBaika_2)						'本部新売価, money
				Call xParameterList.AddMoney(apcurNewTenpoBaika_2)						'店舗新売価, money
				Call xParameterList.AddNumeric(apintNewTenpoTankaTekiyouKubun_2, 1, 0)	'店舗新単価適用区分, numeric(1,0)
				Call xParameterList.AddNumeric(apintHacchuTani_2, 4, 0)					'発注単位, numeric(4,0)
				Call xParameterList.AddMoney(apcurHacchuIrisu_2)						'発注入数, money
				Call xParameterList.AddVarchar(apstrShokuzaiBikou_2, 100)				'備考, varchar(100)
				Call xParameterList.AddMoney(apcurPrevOldHonbuBaika_2)					'前回本部旧売価, money
				Call xParameterList.AddMoney(apcurPrevOldTenpoBaika_2)					'前回店舗旧売価, money
				Call xParameterList.AddVarchar(apstrPrevNewTankaBeginDate, 10)			'前回新単価開始日, varchar(10)
				Call xParameterList.AddMoney(apcurPrevNewHonbuBaika_2)					'前回本部新売価, money
				Call xParameterList.AddMoney(apcurPrevNewTenpoBaika_2)					'前回店舗新売価, money
			Case 3
				Call xParameterList.AddMoney(apcurOldHonbuBaika_3)						'本部旧売価, money
				Call xParameterList.AddMoney(apcurOldTenpoBaika_3)						'店舗旧売価, money
				Call xParameterList.AddNumeric(apintOldTenpoTankaTekiyouKubun_3, 1, 0)	'店舗旧単価適用区分, numeric(1,0)
				Call xParameterList.AddVarchar(apstrNewTankaBeginDate, 10)				'新単価開始日, varchar(10)
				Call xParameterList.AddMoney(apcurNewHonbuBaika_3)						'本部新売価, money
				Call xParameterList.AddMoney(apcurNewTenpoBaika_3)						'店舗新売価, money
				Call xParameterList.AddNumeric(apintNewTenpoTankaTekiyouKubun_3, 1, 0)	'店舗新単価適用区分, numeric(1,0)
				Call xParameterList.AddNumeric(apintHacchuTani_3, 4, 0)					'発注単位, numeric(4,0)
				Call xParameterList.AddMoney(apcurHacchuIrisu_3)						'発注入数, money
				Call xParameterList.AddVarchar(apstrShokuzaiBikou_3, 100)				'備考, varchar(100)
				Call xParameterList.AddMoney(apcurPrevOldHonbuBaika_3)					'前回本部旧売価, money
				Call xParameterList.AddMoney(apcurPrevOldTenpoBaika_3)					'前回店舗旧売価, money
				Call xParameterList.AddVarchar(apstrPrevNewTankaBeginDate, 10)			'前回新単価開始日, varchar(10)
				Call xParameterList.AddMoney(apcurPrevNewHonbuBaika_3)					'前回本部新売価, money
				Call xParameterList.AddMoney(apcurPrevNewTenpoBaika_3)					'前回店舗新売価, money
			End Select
		Next
		xSql = xSql & " FROM [M_業者企業食材]"
		xSql = xSql & " INNER JOIN [M_仕入先]"
		xSql = xSql & " ON [M_仕入先].[仕入先CD] = [M_業者企業食材].[業者CD]"
		xSql = xSql & " WHERE [M_業者企業食材_単価].[食材ID] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[食材ID枝番] = ?"
		xSql = xSql & " AND [M_業者企業食材].[食材ID] = [M_業者企業食材_単価].[食材ID]"
		xSql = xSql & " AND [M_業者企業食材].[企業反映ﾕｰｻﾞID] = ?"
		xSql = xSql & " AND [M_業者企業食材].[企業反映日付] = ?"
		Call xParameterList.AddNumeric(aplngShokuzaiId, 8, 0)		'食材ID, numeric(8,0)
		Call xParameterList.AddNumeric(vSeqNo, 1, 0)				'食材ID枝番, numeric(1,0)
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)			'企業反映ﾕｰｻﾞID, varchar(8)
		Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)	'企業反映日付, varchar(19)
		
		'UPDATE実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdate_GyoshaKigyoShokuzai_Tanka_Seq(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		    Set xParameterList = Nothing
		    Exit Function
        End If
    Case SQL_DATA_NONE
		If Not(afInsert_GyoshaKigyoShokuzai_Tanka_Seq(vSeqNo)) Then
			Exit Function
		End If
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select

	Set xParameterList = Nothing
	
	afUpdate_GyoshaKigyoShokuzai_Tanka_Seq = True
	
End Function

Function afDelete_GyoshaKigyoShokuzai_Tanka_Seq(ByVal vSeqNo)
'************************************************************************
'*  関数名      : Function afDelete_GyoshaKigyoShokuzai_Tanka_Seq
'*  機能概要    : M_業者企業食材_単価の削除
'*  引数        : ByVal vSeqNo : 枝番（2 or 3）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xIdx
    Dim xResultCode
	
	afDelete_GyoshaKigyoShokuzai_Tanka_Seq = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [M_業者企業食材_単価]"
	xSql = xSql & " WHERE [M_業者企業食材_単価].[食材ID] = ?"
	xSql = xSql & " AND [M_業者企業食材_単価].[食材ID枝番] = ?"
	Call xParameterList.AddNumeric(aplngShokuzaiId, 8, 0)	'食材ID, numeric(8,0)
	Call xParameterList.AddNumeric(vSeqNo, 1, 0)			'食材ID枝番, numeric(1,0)
	
	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afDelete_GyoshaKigyoShokuzai_Tanka_Seq(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End If

	Set xParameterList = Nothing
	
	afDelete_GyoshaKigyoShokuzai_Tanka_Seq = True
	
End Function

Function afExecute_PMGyoshaKigyoShokuzai_ShoninHistory_Update()
'************************************************************************
'*  関数名      : Function afExecute_PMGyoshaKigyoShokuzai_ShoninHistory_Update
'*  機能概要    : ストアドプロシージャ「PM_業者企業食材_承認履歴_登録更新」の実行
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
Dim xintActionType
Dim xCommand
Dim xErrorCd
Dim xParameterMessage
	
	If apintHanseihinKubun = P_CON_HANSEIHIN_KUBUN_HANSEIHIN Then
		afExecute_PMGyoshaKigyoShokuzai_ShoninHistory_Update = True
		Exit Function
	End If
	
	afExecute_PMGyoshaKigyoShokuzai_ShoninHistory_Update = False
	
	Select Case apstrCommandName
	Case "imgCmdUpdate"
		xintActionType = 11
	Case "imgCmdApprove"
		xintActionType = 12
	Case Else
		Exit Function
	End Select
	
	Set xCommand = Server.CreateObject ("ADODB.Command")
	
	With xCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定
		.CommandText = "PM_業者企業食材_承認履歴_登録更新"
		
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("R_value", 3, 4)									'実行結果
		.Parameters.Append .CreateParameter("intActionType", 3, 1, 4, xintActionType)			'処理タイプ
		.Parameters.Append .CreateParameter("numShokuzaiId", 3, 1, 12, aplngShokuzaiId)			'食材ID
		.Parameters.Append .CreateParameter("varProgramId", 200, 1, 8, SESSION("PROCID"))		'プログラムID
		.Parameters.Append .CreateParameter("varUserId", 200, 1, 8, apstrLogonUserId)			'ユーザID
		.Parameters.Append .CreateParameter("varUpdateDate", 200, 1, 19, apstrCurrentDateTime)	'更新日時
		xParameterMessage = "【PM_業者企業食材_承認履歴_登録更新】 intActionType=" & xintActionType & ",numShokuzaiId=" & aplngShokuzaiId
		If apblnConst_DebugMode Then
			Call csOutputLogTxt(0, "afExecute_PMGyoshaKigyoShokuzai_ShoninHistory_Update(result_message_vbs.asp):" & xParameterMessage, "Debug", apstrLogName)
		End If
		
		'実行
		.Execute
		
		'ｴﾗｰｺｰﾄﾞｾｯﾄ
		If .Parameters("R_Value").Value = "" Then
			xErrorCd = 99
		Else
			xErrorCd = .Parameters("R_Value").Value
		End If
		If xErrorCd <> 0 Then
			apstrMessage = MSG_ERR001
			Call csOutputLogTxt(Err.Number, "afExecute_PMGyoshaKigyoShokuzai_ShoninHistory_Update(result_message_vbs.asp):" & xParameterMessage & " : " & xErrorCd & ":" & Err.Description, "Error", apstrLogName)
			Set xCommand = Nothing
			Exit Function
		End If
		
	End With
	
	Set xCommand = Nothing
	
	afExecute_PMGyoshaKigyoShokuzai_ShoninHistory_Update = True
	
End Function

Function afReject_GyoshaKigyoShokuzai_Kyakka()
'************************************************************************
'*  関数名      : Function afReject_GyoshaKigyoShokuzai_Kyakka
'*  機能概要    : M_業者企業食材の更新（却下用）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14. 4.15 商品ｽﾃｰﾀｽ「却下」を考慮、半製品取扱開始日・終了日の項目追加 by 安田
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
    Dim xResultCode
	
	afReject_GyoshaKigyoShokuzai_Kyakka = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [M_業者企業食材] SET"
	xSql = xSql & "       [企業更新ﾌﾗｸﾞ] = ? "
	Call xParameterList.AddNumeric(apintShokuzaiStatus, 1, 0)	'企業更新ﾌﾗｸﾞ:Numeric(1, 0)
	xSql = xSql & "WHERE [食材ID] = ? "
	Call xParameterList.AddNumeric(aplngShokuzaiId, 12, 0)		'食材ID:Numeric(12, 0)
	
	'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afReject_GyoshaKigyoShokuzai_Kyakka(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End If

	Set xParameterList = Nothing
	
	afReject_GyoshaKigyoShokuzai_Kyakka = True
	
End Function

Function afReject_GyoshaKigyoShokuzai_ShoninHistory()
'************************************************************************
'*  関数名      : Function afReject_GyoshaKigyoShokuzai_ShoninHistory
'*  機能概要    : M_業者企業食材_承認履歴の更新処理（却下時用）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14. 4.15 商品ｽﾃｰﾀｽ「却下」を考慮、半製品取扱開始日・終了日の項目追加 by 安田
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
    Dim xResultCode
	
	If apintHanseihinKubun = P_CON_HANSEIHIN_KUBUN_HANSEIHIN Then
		afReject_GyoshaKigyoShokuzai_ShoninHistory = True
		Exit Function
	End If
	
	afReject_GyoshaKigyoShokuzai_ShoninHistory = False
	
	If apstrCommandName <> "imgCmdReject" Then
		Exit Function
	End If
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [M_業者企業食材_承認履歴] SET"
	xSql = xSql & " [ステータス] = ?"
	If apintShokuzaiStatus = P_CON_SHONIN_STATUS_APPLY_UPDATE Then
	  Call xParameterList.AddNumeric(P_CON_SHONIN_STATUS_REJECTED_UPDATE, 1, 0)	'ステータス:Numeric(1, 0)	
	Else
	  Call xParameterList.AddNumeric(P_CON_SHONIN_STATUS_REJECTED_NEW, 1, 0)	'ステータス:Numeric(1, 0)
	End If
	xSql = xSql & ",[却下ID] = ?"
	xSql = xSql & ",[却下日時] = ?"
	xSql = xSql & ",[却下理由] = ?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)					'却下ID:Varchar(8)
	Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)			'却下日時:Varchar(19)
	Call xParameterList.AddVarchar(apstrRejectReason, 300)				'却下理由:Varchar(300)
	xSql = xSql & ",[プログラムID] = ?"
	xSql = xSql & ",[更新日時] = ?"
	Call xParameterList.AddVarchar(SESSION("PROCID"), 8)		'プログラムID:Varchar(8)
	Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)	'更新日付:Varchar(19)
	xSql = xSql & " WHERE [食材ID] = ?"
	xSql = xSql & " AND NOT EXISTS "
	xSql = xSql & "(SELECT * FROM [M_業者企業食材_承認履歴] AS TMP"
	xSql = xSql & " WHERE TMP.[食材ID] = [M_業者企業食材_承認履歴].[食材ID]"
	xSql = xSql & "   AND TMP.[更新日時] > [M_業者企業食材_承認履歴].[更新日時]"
	xSql = xSql & ")"
	Call xParameterList.AddNumeric(aplngShokuzaiId, 12, 0)		'食材ID:Numeric(12, 0)
	
	'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afReject_GyoshaKigyoShokuzai_ShoninHistory(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End If

	Set xParameterList = Nothing
	
	afReject_GyoshaKigyoShokuzai_ShoninHistory = True
	
End Function

Function afUpdate_FdbShohinKanrenKigyo()
'************************************************************************
'*  関数名      : Function afUpdate_FdbShohinKanrenKigyo
'*  機能概要    : M_FDB商品関連_企業の登録・更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
    Dim xResultCode
	
	afUpdate_FdbShohinKanrenKigyo = False
	
	Set xParameterList = New ParameterList
	'SQL文(DELETE)
	xSql = ""
	xSql = xSql & "DELETE FROM [M_FDB商品関連_企業] "
	xSql = xSql & " WHERE [業者CD] = ?"
	Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & " AND [業者食材CD] = ?"
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)
	
	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdate_FdbShohinKanrenKigyo(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End If
	
	xParameterList.Clear()
	'SQL文(INSERT)
	xSql = ""
	xSql = xSql & "INSERT INTO [M_FDB商品関連_企業] "
	xSql = xSql & "([業者CD]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[業者食材CD]"
	xSql = xSql & ",[メーカーコード]"
	xSql = xSql & ",[メーカープライベートコード]"
	xSql = xSql & ",[共通商品コード]"
	xSql = xSql & ",[ITFコード]"
	xSql = xSql & ",[FDBFLG]"
	xSql = xSql & ",[TBLFLG]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ") VALUES "
	xSql = xSql & "(?"
	Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)							'業者CD:Numeric(8, 0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)							'企業CD:Numeric(8, 0)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)						'業者食材CD:Varchar(13)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(cfRequestToCStr("hidFdbMakerCd"), 9)				'メーカーコード:Varchar(9)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(cfRequestToCStr("hidFdbMakerPrivateCd"), 13)		'メーカープライベートコード:Varchar(13)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(cfRequestToCStr("hidFdbCommonShohinCd"), 13)		'共通商品コード:Varchar(13)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar("", 16)											'ITFコード:Varchar(16)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(cfRequestToCStr("hidFDBFLG"), 1, 0)				'FDBFLG:Numeric(1, 0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(cfRequestToCStr("hidTBLFLG"), 1, 0)				'TBLFLG:Numeric(1, 0)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)								'ﾕｰｻﾞID:Varchar(8)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)						'更新日付:Varchar(19)
	xSql = xSql & ")"
	
	'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdate_FdbShohinKanrenKigyo(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End If
	
	afUpdate_FdbShohinKanrenKigyo = True
	
End Function

Function afInsert_KigyoShokuzai()
'************************************************************************
'*  関数名      : Function afInsert_KigyoShokuzai
'*  機能概要    : M_企業食材の登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14. 4.15 商品ｽﾃｰﾀｽ「却下」を考慮、半製品取扱開始日・終了日の項目追加 by 安田
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 18.7.17  No.18_027 小分け対象区分 追加対応 by 松尾み
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
    Dim xResultCode
	
	afInsert_KigyoShokuzai = False
	
	Set xParameterList = New ParameterList
	'SQL文(INSERT)
	xSql = ""
	xSql = xSql & "INSERT INTO [M_企業食材] "
	xSql = xSql & "([企業CD]"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[企業食材名称]"
	xSql = xSql & ",[企業食材ｶﾅ名称]"
	xSql = xSql & ",[半製品区分]"
	xSql = xSql & ",[新仕入先開始日]"
	xSql = xSql & ",[旧食材ID]"
	xSql = xSql & ",[新食材ID]"
	xSql = xSql & ",[大分類CD]"
	xSql = xSql & ",[中分類CD]"
	xSql = xSql & ",[配送区分]"
	xSql = xSql & ",[配送部門CD]"
	xSql = xSql & ",[調理単位CD]"
	xSql = xSql & ",[調理倍率]"
	xSql = xSql & ",[廃棄率]"
	xSql = xSql & ",[仕入区分]"
	xSql = xSql & ",[経費区分]"
	xSql = xSql & ",[棚番CD]"
	xSql = xSql & ",[本部在庫単位]"
	xSql = xSql & ",[本部発注単位]"
	xSql = xSql & ",[本部入数]"
	xSql = xSql & ",[新振替単価開始日]"
	xSql = xSql & ",[振替単価]"
	xSql = xSql & ",[振替単価適用区分]"
	xSql = xSql & ",[新振替単価]"
	xSql = xSql & ",[新振替単価適用区分]"
	xSql = xSql & ",[半製品原価]"
	xSql = xSql & ",[本部配送ﾊﾟﾀｰﾝCD]"
	xSql = xSql & ",[商品区分]"
	xSql = xSql & ",[自社管理項目]"
	xSql = xSql & ",[ロス管理対象区分]"
	xSql = xSql & ",[新半製品開始日]"
	xSql = xSql & ",[新半製品原価]"
	xSql = xSql & ",[食材親CD]"
	xSql = xSql & ",[半製品取扱開始日]"
	xSql = xSql & ",[半製品取扱終了日]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
    If apintKowakeNyuryokuRiyouKubun = P_CON_KOWAKE_NYURYOKU_RIYOU_KUBUN_EACH Then
        xSql = xSql & ",[小分け対象フラグ]"
    End if
	xSql = xSql & ")"
	xSql = xSql & " VALUES "
	xSql = xSql & "(?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)					'企業CD:Numeric(8, 0)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)				'企業食材CD:Varchar(13)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiName, 50)				'企業食材名称:Varchar(50)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiKanaName, 50)			'企業食材ｶﾅ名称:Varchar(50)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(apintHanseihinKubun, 1, 0)				'半製品区分:Numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(P_CON_DATE_ALL_9, 10)					'新仕入先開始日:Varchar(10)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(aplngShokuzaiId, 13, 0)					'旧食材ID:Numeric(13,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(0, 13, 0)								'新食材ID:Numeric(13,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(apintDaiBunruiCd, 4, 0)					'大分類CD:Numeric(4,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(apintChuBunruiCd, 4, 0)					'中分類CD:Numeric(4,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(apintHaisouKubun, 1, 0)					'配送区分:Numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(apintHaisouBumonCd, 4, 0)				'配送部門CD:Numeric(4,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(apintChouriTani, 4, 0)					'調理単位CD:Numeric(4,0)
	xSql = xSql & ",?"
	Call xParameterList.AddMoney(apcurChouriRate)							'調理倍率:Money
	xSql = xSql & ",?"
	Call xParameterList.AddMoney(apcurHaikiRate)							'廃棄率:Money
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(apintShiireKubun, 1, 0)					'仕入区分:Numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(apintKeihiKubun, 1, 0)					'経費区分:Numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(apintTanabanCd, 4, 0)					'棚番CD:Numeric(4,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(apintHonbuZaikoTani, 4, 0)				'本部在庫単位:Numeric(4,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(apintHonbuHacchuTani, 4, 0)				'本部発注単位:Numeric(4,0)
	xSql = xSql & ",?"
	Call xParameterList.AddMoney(apcurHonbuHacchuIrisu)						'本部入数:Money
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrNewFurikaeTankaBeginDate, 10)		'新振替単価開始日:Varchar(10)
	xSql = xSql & ",?"
	Call xParameterList.AddMoney(apcurOldFurikaeTanka)						'振替単価:Money
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(apintOldFurikaeTankaTekiyouKubun, 1, 0)	'振替単価適用区分:Numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddMoney(apcurNewFurikaeTanka)						'新振替単価:Money
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(apintNewFurikaeTankaTekiyouKubun, 1, 0)	'新振替単価適用区分:Numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddMoney(apcurOldHanseihinGenka)					'半製品原価:Money
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(apintHonbuHaisouPatternCd, 4, 0)			'本部配送ﾊﾟﾀｰﾝCD:Numeric(4,0)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apintShohinKubun, 1)						'商品区分:Varchar(1)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrJishaKanriKoumoku, 50)				'自社管理項目:Varchar(50)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(apintLossKanriTaishoKubun, 1, 0)			'ロス管理対象区分:Numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrNewHanseihinBeginDate, 10)			'新半製品開始日:Varchar(10)
	xSql = xSql & ",?"
	Call xParameterList.AddMoney(apcurNewHanseihinGenka)					'新半製品原価:Money
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrShokuzaiOyaCd, 13)					'食材親CD:Varchar(13)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrHanseihinUsableBeginDateFrom, 10)	'半製品取扱開始日:Varchar(10)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrHanseihinUsableBeginDateTo, 10)		'半製品取扱終了日:Varchar(10)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)						'ﾕｰｻﾞID:Varchar(8)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)				'更新日付:Varchar(19)
    If apintKowakeNyuryokuRiyouKubun =P_CON_KOWAKE_NYURYOKU_RIYOU_KUBUN_EACH Then
        xSql = xSql & ",?"
	    Call xParameterList.AddNumeric(apintKowakeTaishoKubun, 1, 0)		'小分け対象フラグ:Numeric(1､0)
    End If
	xSql = xSql & ")"
	
	'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsert_KigyoShokuzai(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End If
	
	afInsert_KigyoShokuzai = True
	
End Function

Function afUpdate_KigyoShokuzai()
'************************************************************************
'*  関数名      : Function afUpdate_KigyoShokuzai
'*  機能概要    : M_企業食材の更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14. 4.15 商品ｽﾃｰﾀｽ「却下」を考慮、半製品取扱開始日・終了日の項目追加 by 安田
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 18.7.17  No.18_027 小分け対象区分 追加対応 by 松尾み
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
    Dim xResultCode
	
	afUpdate_KigyoShokuzai = False
	
	Set xParameterList = New ParameterList
	'SQL文(UPDATE)
	xSql = ""
	xSql = xSql & "UPDATE [M_企業食材] SET"
	xSql = xSql & " [企業食材名称] = ?"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiName, 50)				'企業食材名称:Varchar(50)
	xSql = xSql & ",[企業食材ｶﾅ名称] = ?"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiKanaName, 50)			'企業食材ｶﾅ名称:Varchar(50)
	xSql = xSql & ",[大分類CD] = ?"
	Call xParameterList.AddNumeric(apintDaiBunruiCd, 4, 0)					'大分類CD:Numeric(4,0)
	xSql = xSql & ",[中分類CD] = ?"
	Call xParameterList.AddNumeric(apintChuBunruiCd, 4, 0)					'中分類CD:Numeric(4,0)
	xSql = xSql & ",[配送区分] = ?"
	Call xParameterList.AddNumeric(apintHaisouKubun, 1, 0)					'配送区分:Numeric(1,0)
	xSql = xSql & ",[配送部門CD] = ?"
	Call xParameterList.AddNumeric(apintHaisouBumonCd, 4, 0)				'配送部門CD:Numeric(4,0)
	xSql = xSql & ",[調理単位CD] = ?"
	Call xParameterList.AddNumeric(apintChouriTani, 4, 0)					'調理単位CD:Numeric(4,0)
	xSql = xSql & ",[調理倍率] = ?"
	Call xParameterList.AddMoney(apcurChouriRate)							'調理倍率:Money
	xSql = xSql & ",[廃棄率] = ?"
	Call xParameterList.AddMoney(apcurHaikiRate)							'廃棄率:Money
	xSql = xSql & ",[仕入区分] = ?"
	Call xParameterList.AddNumeric(apintShiireKubun, 1, 0)					'仕入区分:Numeric(1,0)
	xSql = xSql & ",[経費区分] = ?"
	Call xParameterList.AddNumeric(apintKeihiKubun, 1, 0)					'経費区分:Numeric(1,0)
	xSql = xSql & ",[棚番CD] = ?"
	Call xParameterList.AddNumeric(apintTanabanCd, 4, 0)					'棚番CD:Numeric(4,0)
	xSql = xSql & ",[本部在庫単位] = ?"
	Call xParameterList.AddNumeric(apintHonbuZaikoTani, 4, 0)				'本部在庫単位:Numeric(4,0)
	xSql = xSql & ",[本部発注単位] = ?"
	Call xParameterList.AddNumeric(apintHonbuHacchuTani, 4, 0)				'本部発注単位:Numeric(4,0)
	xSql = xSql & ",[本部入数] = ?"
	Call xParameterList.AddMoney(apcurHonbuHacchuIrisu)						'本部入数:Money
	xSql = xSql & ",[新振替単価開始日] = ?"
	Call xParameterList.AddVarchar(apstrNewFurikaeTankaBeginDate, 10)		'新振替単価開始日:Varchar(10)
	xSql = xSql & ",[振替単価] = ?"
	Call xParameterList.AddMoney(apcurOldFurikaeTanka)						'振替単価:Money
	xSql = xSql & ",[振替単価適用区分] = ?"
	Call xParameterList.AddNumeric(apintOldFurikaeTankaTekiyouKubun, 1, 0)	'振替単価適用区分:Numeric(1,0)
	xSql = xSql & ",[新振替単価] = ?"
	Call xParameterList.AddMoney(apcurNewFurikaeTanka)						'新振替単価:Money
	xSql = xSql & ",[新振替単価適用区分] = ?"
	Call xParameterList.AddNumeric(apintNewFurikaeTankaTekiyouKubun, 1, 0)	'新振替単価適用区分:Numeric(1,0)
	xSql = xSql & ",[本部配送ﾊﾟﾀｰﾝCD] = ?"
	Call xParameterList.AddNumeric(apintHonbuHaisouPatternCd, 4, 0)			'本部配送ﾊﾟﾀｰﾝCD:Numeric(4,0)
	xSql = xSql & ",[商品区分] = ?"
	Call xParameterList.AddVarchar(apintShohinKubun, 1)						'商品区分:Varchar(1)
	xSql = xSql & ",[自社管理項目] = ?"
	Call xParameterList.AddVarchar(apstrJishaKanriKoumoku, 50)				'自社管理項目:Varchar(50)
	xSql = xSql & ",[ロス管理対象区分] = ?"
	Call xParameterList.AddNumeric(apintLossKanriTaishoKubun, 1, 0)			'ロス管理対象区分:Numeric(1,0)
	xSql = xSql & ",[食材親CD] = ?"
	Call xParameterList.AddVarchar(apstrShokuzaiOyaCd, 13)					'食材親CD:Varchar(13)
	If apintHanseihinKubun = P_CON_HANSEIHIN_KUBUN_HANSEIHIN Then
		xSql = xSql & ",[新半製品開始日] = ?"
		Call xParameterList.AddVarchar(apstrNewHanseihinBeginDate, 10)		'新半製品開始日:Varchar(10)
		xSql = xSql & ",[半製品原価] = ?"
		Call xParameterList.AddMoney(apcurOldHanseihinGenka)				'半製品原価:Money
		xSql = xSql & ",[新半製品原価] = ?"
		Call xParameterList.AddMoney(apcurNewHanseihinGenka)				'新半製品原価:Money
		xSql = xSql & ",[半製品取扱開始日] = ?"
		Call xParameterList.AddVarchar(apstrHanseihinUsableBeginDateFrom, 10)'半製品取扱開始日:Varchar(10)
		xSql = xSql & ",[半製品取扱終了日] = ?"
		Call xParameterList.AddVarchar(apstrHanseihinUsableBeginDateTo, 10)	'半製品取扱終了日:Varchar(10)
	End If
	xSql = xSql & ",[ﾕｰｻﾞID] = ?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)						'ﾕｰｻﾞID:Varchar(8)
	xSql = xSql & ",[更新日付] = ?"
	Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)				'更新日付:Varchar(19)
    If apintKowakeNyuryokuRiyouKubun = P_CON_KOWAKE_NYURYOKU_RIYOU_KUBUN_EACH Then
        xSql = xSql & ",[小分け対象フラグ] = ?"
	    Call xParameterList.AddNumeric(apintKowakeTaishoKubun, 1, 0)		'小分け対象フラグ:Numeric(1､0)
    End If
	xSql = xSql & " WHERE [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)					'企業CD:Numeric(8, 0)
	xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)				'企業食材CD:Varchar(13)
	
	'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdate_KigyoShokuzai(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End If
	
	afUpdate_KigyoShokuzai = True
	
End Function

Function afValidate_ExistShokuzaiId()
'************************************************************************
'*  関数名      : Function afValidate_ExistShokuzaiId
'*  機能概要    : M_業者企業食材の存在チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 通常はありえないケース。
'*              : M_企業食材が登録対象だが、M_業者企業食材に対象の食材IDが存在しない場合をエラーとする。
'*  更新履歴    : Rev 15.7.27  新規作成 by tamura
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	
	afValidate_ExistShokuzaiId = False
	

	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [食材ID] "
	xSql = xSql & " FROM [M_業者企業食材]"
	xSql = xSql & " WHERE [食材ID] = ?"
	Call xParameterList.AddNumeric(aplngShokuzaiId, 13, 0)			'食材ID:Numeric(13, 0)
	
    xResultCode = cfIsExistData_CPT(xSql,xParameterList,"afValidate_ExistShokuzaiId(result_message_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    	Call csOutputSqlLogError_Param("afValidate_ExistShokuzaiId(result_message_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
    	apintDefault_ErrCd = G_CON_RESULT_CODE_NG
    	Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
    	apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    	Set xParameterList = Nothing
        Exit Function
    End Select

	Set xParameterList = Nothing
	
	afValidate_ExistShokuzaiId = True
	
End Function

Function afGetRecipeUpdateFlg(ByRef rblnRecipeUpdateFlg)
'************************************************************************
'*  関数名      : Function afGetRecipeUpdateFlg
'*  機能概要    : レシピ更新要否判定処理
'*  引数        : ByRef rblnRecipeUpdateFlg : レシピ更新要否フラグ
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp
    Dim xResultCode
	
	afGetRecipeUpdateFlg = False
	
	rblnRecipeUpdateFlg = False
	
	If apintBefore_ShoriMode = P_CON_SHORI_MODE_GYOSHA_KIGYO_SHOKUZAI Then '※業者企業食材の場合
		afGetRecipeUpdateFlg = True
		Exit Function
	End If
	
	Select Case apintDataMode
	Case DATA_INS_INS, _
		 DATA_INS_INS_ICHIRAN
		afGetRecipeUpdateFlg = True
		Exit Function
	End Select
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " CASE WHEN"
	If apintHanseihinKubun = P_CON_HANSEIHIN_KUBUN_HANSEIHIN Then
		xSql = xSql & " [新半製品開始日] = ? AND"
		Call xParameterList.AddVarchar(apstrNewHanseihinBeginDate, 10)	'新半製品開始日:Varchar(10)
	End If
	xSql = xSql & " CASE WHEN [配送区分] = 1 THEN 99999 ELSE [配送部門CD] END = ? AND"
	Call xParameterList.AddNumeric(apintHaisouBumonCd, 4, 0)		'配送部門CD:Numeric(4, 0)
	xSql = xSql & " [配送区分] = ? AND"
	Call xParameterList.AddNumeric(apintHaisouKubun, 1, 0)			'配送区分:Numeric(1, 0)
	xSql = xSql & " [ロス管理対象区分] = ? AND"
	Call xParameterList.AddNumeric(apintLossKanriTaishoKubun, 1, 0)	'ロス管理対象区分:Numeric(1, 0)
	xSql = xSql & " [調理倍率] = ? AND"
	Call xParameterList.AddMoney(apcurChouriRate)					'調理倍率:Money
	xSql = xSql & " [廃棄率] = ?"
	Call xParameterList.AddMoney(apcurHaikiRate)					'廃棄率:Money
	xSql = xSql & " THEN 0 ELSE 1 END AS レシピ更新要否"
	xSql = xSql & " FROM [M_企業食材]"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
	
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afGetRecipeUpdateFlg(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rblnRecipeUpdateFlg = (xTemp = 1)
    Case SQL_DATA_NONE
        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
		Exit Function
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select

	Set xParameterList = Nothing
	
	afGetRecipeUpdateFlg = True
	
End Function

Function afExecute_PMRecipeKanrenShokuzaiSetteiHenkou()
'************************************************************************
'*  関数名      : Function afExecute_PMRecipeKanrenShokuzaiSetteiHenkou
'*  機能概要    : ストアドプロシージャ「PM_レシピ関連食材設定変更」の実行
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
Dim xCommand
Dim xErrorCd
	
	afExecute_PMRecipeKanrenShokuzaiSetteiHenkou = False
	
	If apintBefore_ShoriMode = P_CON_SHORI_MODE_GYOSHA_KIGYO_SHOKUZAI Then '※業者企業食材の場合
		afExecute_PMRecipeKanrenShokuzaiSetteiHenkou = True
		Exit Function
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
		.CommandText = "PM_レシピ関連食材設定変更"
		
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("R_value", 3, 4)										'実行結果
		.Parameters.Append .CreateParameter("strSessionID", 200, 1, 20, session.SessionID)			'セッションID
		.Parameters.Append .CreateParameter("numKigyoCd", 3, 1, , aplngLogonKigyoCd)				'企業CD
		.Parameters.Append .CreateParameter("numTenpoCd", 3, 1, , 0)								'店舗CD(固定0)
		.Parameters.Append .CreateParameter("strKigyoFoodCd", 200, 1, 13, apstrKigyoShokuzaiCd)		'半製品企業食材CD
		.Parameters.Append .CreateParameter("numHanseihinKubun", 3, 1, , apintHanseihinKubun)		'半製品区分(0:食材 1:半製品)
		.Parameters.Append .CreateParameter("strMstChgDateTime", 200, 1, 19, apstrCurrentDateTime)	'マスタ変更日時(yyyy/mm/dd hh:nn:ss)
		.Parameters.Append .CreateParameter("numChgKubun", 3, 1, , 0)								'変更区分(固定0)
		
		'実行
		.Execute
		
		'ｴﾗｰｺｰﾄﾞｾｯﾄ
		If .Parameters("R_Value").Value = "" Then
			xErrorCd = 99
		Else
			xErrorCd = .Parameters("R_Value").Value
		End If
		If xErrorCd <> 0 Then
			apstrMessage = MSG_ERR001
			Call csOutputLogTxt(Err.Number, "afExecute_PMRecipeKanrenShokuzaiSetteiHenkou(result_message_vbs.asp)" & Err.Description, "Error", apstrLogName)
			Set xCommand = Nothing
			Exit Function
		End If
		
	End With
	
	Set xCommand = Nothing
	
	afExecute_PMRecipeKanrenShokuzaiSetteiHenkou = True
	
End Function

Function afUpdate_GyoshaKigyoShokuzai_2nd()
'************************************************************************
'*  関数名      : Function afUpdate_GyoshaKigyoShokuzai_2nd
'*  機能概要    : M_業者企業食材の更新（２回目）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ※１回目の更新と統合せず、既存処理を踏襲する
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
    Dim xResultCode
	
	afUpdate_GyoshaKigyoShokuzai_2nd = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [M_業者企業食材] SET"
	xSql = xSql & " [企業反映ﾕｰｻﾞID] = ?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
	xSql = xSql & ",[企業反映日付] = ?"
	Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)
	xSql = xSql & ",[企業更新ﾌﾗｸﾞ] = 1"
	xSql = xSql & " FROM [M_業者企業食材]"
	xSql = xSql & " INNER JOIN [M_企業食材]"
	xSql = xSql & " ON ([M_企業食材].[新食材ID] = [M_業者企業食材].[食材ID] OR [M_企業食材].[旧食材ID] = [M_業者企業食材].[食材ID])"
	xSql = xSql & " INNER JOIN [VM_企業仕入先]"
	xSql = xSql & " ON [VM_企業仕入先].[企業CD] = [M_業者企業食材].[企業CD]"
	xSql = xSql & " AND [VM_企業仕入先].[仕入先CD] = [M_業者企業食材].[業者CD]"
	xSql = xSql & " WHERE [M_企業食材].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	xSql = xSql & " AND [M_企業食材].[企業食材CD] = ?"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
	xSql = xSql & " AND [VM_企業仕入先].[業者委任ﾌﾗｸﾞ] = 1"
	xSql = xSql & " AND (M_企業食材.大分類CD <> M_業者企業食材.大分類CD"
	xSql = xSql & " OR M_企業食材.中分類CD <> M_業者企業食材.中分類CD"
	xSql = xSql & " OR M_企業食材.企業食材名称 <> M_業者企業食材.企業食材名称"
	xSql = xSql & " OR M_企業食材.企業食材ｶﾅ名称 <> M_業者企業食材.企業食材ｶﾅ名称"
	xSql = xSql & ")"
	
	'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdate_GyoshaKigyoShokuzai_2nd(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End If

	Set xParameterList = Nothing
	
	afUpdate_GyoshaKigyoShokuzai_2nd = True
	
End Function

Function afDelete_OptionalShiiresakiHaisouPattern()
'************************************************************************
'*  関数名      : Function afDelete_OptionalShiiresakiHaisouPattern
'*  機能概要    : M_仕入先追加配送ﾊﾟﾀｰﾝの削除処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
    Dim xResultCode
	
	afDelete_OptionalShiiresakiHaisouPattern = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE [M_仕入先追加配送ﾊﾟﾀｰﾝ]"
	xSql = xSql & " WHERE [食材ID] = ?"
	Call xParameterList.AddNumeric(aplngShokuzaiId, 12, 0)			'食材ID:Numeric(12, 0)
	
	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afDelete_OptionalShiiresakiHaisouPattern(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End If

	Set xParameterList = Nothing
	
	afDelete_OptionalShiiresakiHaisouPattern = True
	
End Function

Function afInsert_OptionalShiiresakiHaisouPattern()
'************************************************************************
'*  関数名      : Function afInsert_OptionalShiiresakiHaisouPattern
'*  機能概要    : M_仕入先追加配送ﾊﾟﾀｰﾝの登録処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
    Dim xResultCode
	
	afInsert_OptionalShiiresakiHaisouPattern = False
	
	Set xParameterList = New ParameterList
	xArray = Split(apstrOptionalHaisouPattern, ",")
	For xIdx = 0 To UBound(xArray)
		xParameterList.Clear()
		'SQL文
		xSql = ""
		xSql = xSql & "INSERT INTO [M_仕入先追加配送ﾊﾟﾀｰﾝ] "
		xSql = xSql & "([食材ID]"
		xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
		xSql = xSql & ",[仕入先CD]"
		xSql = xSql & ",[業者食材CD]"
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[企業食材CD]"
		xSql = xSql & ",[ﾕｰｻﾞID]"
		xSql = xSql & ",[更新日付]"
		xSql = xSql & ") VALUES "
		xSql = xSql & "(?"
		Call xParameterList.AddNumeric(aplngShokuzaiId, 12, 0)		'食材ID:Numeric(12, 0)
		xSql = xSql & ",?"
		Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
		xSql = xSql & ",?"
		Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)		'仕入先CD:Numeric(8, 0)
		xSql = xSql & ",?"
		Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)	'業者食材CD:Varchar(13)
		xSql = xSql & ",?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
		xSql = xSql & ",?"
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)	'企業食材CD:Varchar(13)
		xSql = xSql & ",?"
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)			'ﾕｰｻﾞID:Varchar(8)
		xSql = xSql & ",?"
		Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)	'更新日付:Varchar(19)
		xSql = xSql & ")"
		
		'INSERT実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsert_OptionalShiiresakiHaisouPattern(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		    Set xParameterList = Nothing
		    Exit Function
        End If
	Next
	Set xParameterList = Nothing
	
	afInsert_OptionalShiiresakiHaisouPattern = True
	
End Function

Function afDelete_OptionalHaisouPattern()
'************************************************************************
'*  関数名      : Function afDelete_OptionalHaisouPattern
'*  機能概要    : M_配送部門追加配送ﾊﾟﾀｰﾝの削除処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
    Dim xResultCode
	
	afDelete_OptionalHaisouPattern = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = ""
	xSql = xSql & "DELETE [M_配送部門追加配送ﾊﾟﾀｰﾝ]"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
	
	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afDelete_OptionalHaisouPattern(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End If

	Set xParameterList = Nothing
	
	afDelete_OptionalHaisouPattern = True
	
End Function

Function afInsert_OptionalHaisouPattern()
'************************************************************************
'*  関数名      : Function afInsert_OptionalHaisouPattern
'*  機能概要    : M_配送部門追加配送ﾊﾟﾀｰﾝの登録処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
    Dim xResultCode
	
	afInsert_OptionalHaisouPattern = False
	
	Set xParameterList = New ParameterList
	xArray = Split(apstrHonbuOptionalHaisouPattern, ",")
	For xIdx = 0 To UBound(xArray)
		xParameterList.Clear()
		'SQL文
		xSql = ""
		xSql = xSql & "INSERT INTO [M_配送部門追加配送ﾊﾟﾀｰﾝ] "
		xSql = xSql & "([食材ID]"
		xSql = xSql & ",[企業CD]"
		xSql = xSql & ",[企業食材CD]"
		xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
		xSql = xSql & ",[配送部門CD]"
		xSql = xSql & ",[業者食材CD]"
		xSql = xSql & ",[ﾕｰｻﾞID]"
		xSql = xSql & ",[更新日付]"
		xSql = xSql & ") VALUES "
		xSql = xSql & "(?"
		Call xParameterList.AddNumeric(0, 12, 0)					'食材ID:Numeric(12, 0)
		xSql = xSql & ",?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
		xSql = xSql & ",?"
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)	'企業食材CD:Varchar(13)
		xSql = xSql & ",?"
		Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
		xSql = xSql & ",?"
		Call xParameterList.AddNumeric(0, 4, 0)						'配送部門CD:Numeric(4, 0)
		xSql = xSql & ",?"
		Call xParameterList.AddVarchar("", 13)						'業者食材CD:Varchar(13)
		xSql = xSql & ",?"
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)			'ﾕｰｻﾞID:Varchar(8)
		xSql = xSql & ",?"
		Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)	'更新日付:Varchar(19)
		xSql = xSql & ")"
		
		'INSERT実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsert_OptionalHaisouPattern(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		    Set xParameterList = Nothing
		    Exit Function
        End If
	Next
	Set xParameterList = Nothing
	
	afInsert_OptionalHaisouPattern = True
	
End Function

Function afDelete_KigyoShokuzai()
'************************************************************************
'*  関数名      : Function afDelete_KigyoShokuzai
'*  機能概要    : M_企業食材の削除処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
    Dim xResultCode
	
	afDelete_KigyoShokuzai = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE [M_企業食材]"
	xSql = xSql & " WHERE [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
	
	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afDelete_KigyoShokuzai(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End If

	Set xParameterList = Nothing
	
	afDelete_KigyoShokuzai = True
	
End Function


Function afDelete_ShiyouShokuzaiSentaku()
'************************************************************************
'*  関数名      : Function afDelete_ShiyouShokuzaiSentaku
'*  機能概要    : M_使用食材選択の削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
    Dim xResultCode
	
	afDelete_ShiyouShokuzaiSentaku = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE [M_使用食材選択]"
	xSql = xSql & " WHERE [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
	
	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afDelete_ShiyouShokuzaiSentaku(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End If

	Set xParameterList = Nothing
	
	afDelete_ShiyouShokuzaiSentaku = True
	
End Function

Function afInsert_ShiyouShokuzaiSentaku_Gyotai()
'************************************************************************
'*  関数名      : Function afInsert_ShiyouShokuzaiSentaku_Gyotai
'*  機能概要    : M_使用食材選択の登録（業態）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
    Dim xResultCode
	
	afInsert_ShiyouShokuzaiSentaku_Gyotai = False
	
	Set xParameterList = New ParameterList
	'SQL文(INSERT)
	xSql = ""
	xSql = xSql & "INSERT INTO [M_使用食材選択] "
	xSql = xSql & "([企業CD]"
	xSql = xSql & ",[KeyCD]"
	xSql = xSql & ",[区分]"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ")"
	xSql = xSql & " SELECT "
	xSql = xSql & " [企業CD]"
	xSql = xSql & ",[業態CD]"
	xSql = xSql & ",0"
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)	'企業食材CD:Varchar(13)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)			'ﾕｰｻﾞID:Varchar(8)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)	'更新日付:Varchar(19)
	xSql = xSql & " FROM [WTM_使用食材設定]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [店舗CD] = 0"
	xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 0"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID:Varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時:Varchar(19)
	
	'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsert_ShiyouShokuzaiSentaku_Gyotai(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End If
	
	afInsert_ShiyouShokuzaiSentaku_Gyotai = True
	
End Function

Function afInsert_ShiyouShokuzaiSentaku_Tenpo()
'************************************************************************
'*  関数名      : Function afInsert_ShiyouShokuzaiSentaku_Tenpo
'*  機能概要    : M_使用食材選択の登録（店舗）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
    Dim xResultCode
	
	afInsert_ShiyouShokuzaiSentaku_Tenpo = False
	
	Set xParameterList = New ParameterList
	'SQL文(INSERT)
	xSql = ""
	xSql = xSql & "INSERT INTO [M_使用食材選択] "
	xSql = xSql & "([企業CD]"
	xSql = xSql & ",[KeyCD]"
	xSql = xSql & ",[区分]"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ")"
	xSql = xSql & " SELECT "
	xSql = xSql & " [企業CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",1"
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)	'企業食材CD:Varchar(13)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)			'ﾕｰｻﾞID:Varchar(8)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)	'更新日付:Varchar(19)
	xSql = xSql & " FROM [WTM_使用食材設定]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [店舗CD] > 0"
	xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 0"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID:Varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時:Varchar(19)
	
	'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsert_ShiyouShokuzaiSentaku_Tenpo(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End If
	
	afInsert_ShiyouShokuzaiSentaku_Tenpo = True
	
End Function
%>

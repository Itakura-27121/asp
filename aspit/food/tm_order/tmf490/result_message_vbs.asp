<!-- resultMessage_vbs.asp -->
<%
Response.Charset = "Shift_JIS"

    '■定数宣言（M_FDB商品関連・削除処理用）
    Const X_CON_KANREN_SHOKUZAI_KIGYOCODE_ALL      = 0   '全企業
    Const X_CON_KANREN_SHOKUZAI_KIGYOCODE_SELECTED = 1   '画面にて選択されている企業コード
    Const X_CON_KANREN_SHOKUZAI_KIGYOCODE_RELATED  = 2   '関連付け企業コード
    
    '■定数宣言（企業データ更新ﾌﾗｸﾞ用承認区分）
    Const X_CON_KIGYO_UPDATEFLG_SHINKI                  = 0     '新規
    Const X_CON_KIGYO_UPDATEFLG_SOUBAHIN_UNAPPROVED     = 1     '相場品だが企業側承認が必要な項目が変更された食材
    Const X_CON_KIGYO_UPDATEFLG_NOT_SOUBAHIN            = 2     '相場品でない更新食材
    Const X_CON_KIGYO_UPDATEFLG_SOUBAHIN_APPROVED       = 3     '相場品かつ企業側承認が不要な項目が変更された食材(承認が必要な項目が変更されていない食材)
    
	
	'■変数宣言
        
	Dim apstrMessage					'処理完了メッセージ
	Dim apstrMessage_Hosoku				'処理完了メッセージ(補足)
	Dim apblnEnableBtnOrderBookMaster   'オーダーブックマスタへの遷移ボタン活性ﾌﾗｸﾞ
	
	'■自動承認時使用
	Dim aplngShinShokuzaiId             '新食材ID
	
Sub asInitialize_ResultMessage()
'************************************************************************
'*  関数名      : Function asInitialize_ResultMessage()
'*  機能概要    : 結果メッセージ画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*  			: Rev 16.5.23   No.16_007 ホンダ開発 by 佐藤
'*              : Rev 17.5.24   No.17_028 却下後再申請時に「自動承認区分：更新のみ」でも自動承認される不具合を修正（s-701） by 末永
'************************************************************************
	Dim xMaxCode
	Dim xTempErrCd  '確認画面に引き渡すエラーコード
	
	
	'--------------------------------------------------
	'【TMF490】前画面からの引継値を取得
	'--------------------------------------------------
	aplngShokuzaiId			 = cfRequestToCLng("hidShokuzaiId", 0)
	apintReadOnly			 = cfRequestToCLng("hidReadOnly", 0)
	apintOpenKbn             = cfRequestToCLng("hidOpenKbn", P_CON_OPEN_KBN_SHINKI)
	apstrCommandName         = cfNullToDefault(cfRequestToCStr("hidCommandName"), "")
	
	apstrCurrentDateTime = cfSetDatetime()
	
	'--------------------------------------------------
	'【TMF490】前画面の入力値を取得
	'--------------------------------------------------
	Call asInitializeParametersByHid()
	
	
	'--------------------------------------------------
	'【TMF490】導出値を取得
	'--------------------------------------------------
	
	'--前回単価設定（単価変更支援機能を使用した場合のみ）
    If apblnReflectTanka Then
	    apcurPrevOldHonbuBaika = apcurOldHonbuBaika_Before
	    apcurPrevOldTenpoBaika = apcurOldTenpoBaikaResult_Before
	    apstrPrevNewTankaBeginDate = apstrNewTankaBeginDate_Before
	    apcurPrevNewHonbuBaika = apcurNewHonbuBaika_Beofre
	    apcurPrevNewTenpoBaika = apcurNewTenpoBaikaResult_Before
	End If
	
	If apblnEnableTanka_2 Then
		If apblnReflectTanka_2 Then
		    apcurPrevOldHonbuBaika_2 = apcurOldHonbuBaika_2_Before
		    apcurPrevOldTenpoBaika_2 = apcurOldTenpoBaikaResult_2_Before
		    apcurPrevNewHonbuBaika_2 = apcurNewHonbuBaika_2_Beofre
		    apcurPrevNewTenpoBaika_2 = apcurNewTenpoBaikaResult_2_Before
		End If
	End If
	
	If apblnEnableTanka_3 Then
		If apblnReflectTanka_3 Then
		    apcurPrevOldHonbuBaika_3 = apcurOldHonbuBaika_3_Before
		    apcurPrevOldTenpoBaika_3 = apcurOldTenpoBaikaResult_3_Before
		    apcurPrevNewHonbuBaika_3 = apcurNewHonbuBaika_3_Beofre
		    apcurPrevNewTenpoBaika_3 = apcurNewTenpoBaikaResult_3_Before
		End If
	End If	
	
	
	'--------------------------------------------------
	'【TMF490】マスタデータの取得
	'--------------------------------------------------
	'◆仕入先マスタのデータ(FDB使用区分)取得
	If Not(afGetShiiresakiMasterData(apblnUseFDBKubun)) Then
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
	
	'自動承認区分の取得（企業仕入先マスタの存在チェックを兼ねる）
	If Not afGetAutoApproveKubun(apintAutoApproveKubun, apintAutoSwitchKubun, apblnExistKigyoShiiresakiFlg) Then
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
	    If apintShoninKubun <> P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI And apintShoninKubun <> P_CON_SHONIN_KUBUN_PENDING_REJECT Then
            '承認区分が新規、または却下保留の場合は自動承認しない
	        apblnAutoApproveFlg = True
	    End If
	End Select
	    
	
	
	'--------------------------------------------------
	'【TMF490】データ更新前の検証処理
	'--------------------------------------------------
    apintDefault_ErrCd = afValidateConfirm()
	Select Case apintDefault_ErrCd
	Case 0
	    '正常
	Case P_CON_ERROR_CODE_SOUBAHIN_UNAVAIRABLE, _
	     P_CON_ERROR_CODE_GYOSHASHOKUZAI_REGISTERED, _
	     P_CON_ERROR_CODE_AUTONUMBERING_KETA, _
	     P_CON_ERROR_CODE_AUTONUMBERING_RANGE, _
	     P_CON_ERROR_CODE_REGISTRULE_KETA, _
	     P_CON_ERROR_CODE_REGISTRULE_RANGE, _
	     P_CON_ERROR_CODE_SHOKUZAI_DELETED_TOUROKU, _
	     P_CON_ERROR_CODE_UPDATED_BY_KIGYO, _
	     P_CON_ERROR_CODE_USED_BY_KIGYO, _
	     P_CON_ERROR_CODE_AUTONUMBERING_RECONFIRM
	     
	        xTempErrCd = apintDefault_ErrCd
	        apintDefault_ErrCd = 0
			apintDefault_ShoriMode = P_CON_SHORI_MODE_CONFIRM
			Call asInitialize_Confirm_FromResultMessage(xTempErrCd)
			Exit Sub
	Case Else
		Exit Sub
	End Select

	
	'--------------------------------------------------
	'【TMF490】トランザクション処理
	'--------------------------------------------------
	apstrMessage = ""
	apstrMessage_Hosoku = ""
	apblnEnableBtnOrderBookMaster = True
	objConn.BeginTrans
	If afTransaction_ResultMessage() Then
		objConn.CommitTrans
		If apstrMessage = "" Then
			'--------------------------------------------------
			'【TMF490】処理完了メッセージ
			'--------------------------------------------------
			Select Case apstrCommandName
			Case "imgCmdApply"
			    Select Case apintOpenKbn
                Case P_CON_OPEN_KBN_SHINKI, P_CON_OPEN_KBN_SHOHININFO,P_CON_OPEN_KBN_TOROKUIRAI_SHOKUZAI
                    apstrMessage = "申請が終了しました。<br>企業にて承認された場合に、利用可能となります。"
                Case P_CON_OPEN_KBN_ICHIRAN
                    apstrMessage = "更新が終了しました。"
                End Select
                
                If apstrKigyoShokuzaiCd = "" Then
                '*--企業食材CDが入力されていない場合
                    apstrMessage_Hosoku = "※企業食材コード未登録時はオーダーブック登録できません。"
                    apblnEnableBtnOrderBookMaster = False 
                End If
                If apblnExistKigyoShiiresakiFlg = False Then
                '*--企業仕入先マスタにデータがない場合
                    apstrMessage_Hosoku = "※企業CD：" & aplngKigyoCd & "は企業仕入先マスタに登録されていない為、" _
                                   & "オーダーブック登録できません。"
                    apblnEnableBtnOrderBookMaster = False
                End If
			Case "imgCmdDelete"
			    apstrMessage = "削除が終了しました。"
	        End Select
	    End If
	Else
	    objConn.RollbackTrans
	End If
	
End Sub

Function afTransaction_ResultMessage()
'************************************************************************
'*  関数名      : Function afTransaction_ResultMessage
'*  機能概要    : トランザクション処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*  　　　　    : Rev 14.06.10  自動承認条件の変更 by 江崎
'*              : Rev 14.7.9   「商品情報管理更新権限区分」追加対応 by 森川
'*              : Rev 15.7.16  承認通知項目がない場合に企業反映日付が更新されないバグ修正 by 福岡
'*              : Rev 15.8.19  自動承認時、大分類CD:0チェック追加 by tamura
'*  			: Rev 16.5.23   No.16_007 ホンダ開発 by 佐藤
'************************************************************************
    Dim xblnIsUpdate            'データ更新ﾌﾗｸﾞ
    Dim xblnShoninTsuchiFlg     '承認通知ﾌﾗｸﾞ
    Dim xblnJidoShonin          '自動承認ﾌﾗｸﾞ
    
    afTransaction_ResultMessage = False
    
    xblnIsUpdate = False
    
    Select Case apstrCommandName
    Case "imgCmdApply"
    '▼申請ボタン押下時（登録・更新処理時）
    
        '◆FDB関連食材の処理
        '*---FDB関連付けが無くなった場合
        If apstrShohinInfo_DefaultShohinNmLong <> "" And apstrShohinInfo_ShohinNmLong = "" Then
            '関連削除処理
            If apstrShohinInfo_KigyoCd <> "" Then
            '*--FDB用企業コードが設定されていた場合のみ
            '(商品情報登録から遷移して関連削除ボタンを押下した場合は削除処理を行わない)
            
                If apintShohinInfoManageKubun = P_CON_SHOHIN_INFO_MANAGE_KUBUN_TRUE Then
                '商品情報管理区分が"対象"の場合（関連削除ボタンによって関連付けを無くした場合）
                '→現在の関連付けを削除
                    If Not afDlete_FDBShohinKanrenMaster(X_CON_KANREN_SHOKUZAI_KIGYOCODE_RELATED) Then
                        apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
                        Exit Function
                    End If
                Else
                '商品情報管理区分が"対象外"の場合（商品情報管理区分の変更によって関連付けを無くした場合）
                '→他の企業が関連付けを参照するかもしれないので企業毎の関連付け設定のみ削除
                    If Not afDlete_FDBShohinKanrenMaster(X_CON_KANREN_SHOKUZAI_KIGYOCODE_SELECTED) Then
                        apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
                        Exit Function
                    End If
                End If
            End If
            
        End If
        
        '*---FDB関連食材が選択されている場合
        If apstrShohinInfo_ShohinNmLong <> "" Then
            '関連紐付処理
            If Not afUpdate_RelatedShohinKanrenData() Then
                apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
                Exit Function
            End If
        End If

        
        '◆自動承認時の食材自動切替判定*
	    xblnJidoShonin = False
        If apintAutoApproveKubun <> P_CON_AUTOAPPROVE_KUBUN_NONE Then
            '--M_企業食材が存在
            If apblnExistKigyoShokuzai = True Then
                '--M_業者企業食材が存在しない
                If apintOpenKbn = P_CON_OPEN_KBN_SHINKI Or _
                   apintOpenKbn = P_CON_OPEN_KBN_SHOHININFO Or _
                   apintOpenKbn = P_CON_OPEN_KBN_TOROKUIRAI_SHOKUZAI Then
                    '--自動切替区分が「切替あり」
                    If apintAutoSwitchKubun = P_CON_AUTOSWITCH_KUBUN_ON Then
                        '--自動承認時、食材自動切替するデータの判定を行う
                        If Not(afJudge_ShoninData) Then
                            apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
				            Exit Function
                        Else
                            If apblnAutoApproveFlg = True Then
                                xblnJidoShonin = True
                            End If
                        End If
                    Else
                        '--承認処理を行わない
                        apblnAutoApproveFlg = False
                    End If
                Else
                    '承認済みかどうかチェック
                    If Not afExistGyoshaShokuzaiCheck_Shonin() Then
                        apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
				        Exit Function
                    End If
                End If
            End If
        End If


        
        '◆M_業者企業食材,M_業者企業食材_単価の更新
        Select Case apintOpenKbn
        Case P_CON_OPEN_KBN_SHINKI, P_CON_OPEN_KBN_SHOHININFO,P_CON_OPEN_KBN_TOROKUIRAI_SHOKUZAI
        '*---登録時
            '---M_業者企業食材の登録
            If Not afInsert_GyoshaKigyoShokuzaiMaster() Then
                apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
				Exit Function
			End If
            
            '---M_業者企業食材の食材IDの取得
            If Not afGet_ShokuzaiID() Then
                apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
				Exit Function
			End If
        
            '---M_業者企業食材_単価の登録
            If apblnUseNKaKubun Then
                If apblnEnableTanka_2 Then
				    If Not(afInsert_GyoshaKigyoShokuzai_Tanka_Seq(2)) Then
					    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
					    Exit Function
				    End If
			    End If
			    If apblnEnableTanka_3 Then
				    If Not(afInsert_GyoshaKigyoShokuzai_Tanka_Seq(3)) Then
					    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
					    Exit Function
				    End If
			    End If
			End If
			            
            xblnIsUpdate = True
            xblnShoninTsuchiFlg = True
            
        Case P_CON_OPEN_KBN_ICHIRAN
        '*---更新時
            '--企業データ更新ﾌﾗｸﾞの取得
            If Not afGet_KigyoDataKoushinFlg(apintKigyoDataKoushinFlg) Then
                apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
				Exit Function
			End If
			
			'--承認通知対象項目の変更の有無の取得
			If Not afGet_ShoninTsuchiFlg(xblnShoninTsuchiFlg) Then
			    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
				Exit Function
			End If
            
            '---M_業者企業食材の更新
            If Not afUpdate_GyoshaKigyoShokuzaiMaster(xblnShoninTsuchiFlg, xblnIsUpdate) Then
                apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
				Exit Function
			End If
            If xblnIsUpdate = True Then
            '*--更新データがある場合のみ
                '---M_業者企業食材_単価の更新
                If apblnUseNKaKubun Then
                    If apblnEnableTanka_2 Then
                        If Not(afUpdate_GyoshaKigyoShokuzai_Tanka_Seq(2)) Then
					        apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
					        Exit Function
				        End If
                    Else
                    'delete
                        If Not (afDelete_GyoshaKigyoShokuzai_Tanka_Seq(2)) Then
                            apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
                            Exit Function
                        End If
                    End If
                    
                    If apblnEnableTanka_3 Then
                        If Not(afUpdate_GyoshaKigyoShokuzai_Tanka_Seq(3)) Then
					        apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
					        Exit Function
				        End If
                    Else
                    'delete
                        If Not (afDelete_GyoshaKigyoShokuzai_Tanka_Seq(3)) Then
                            apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
                            Exit Function
                        End If
                    End If
                End If
                
            End If
        
        End Select
        
        If xblnIsUpdate = True Then
        '*--更新データがある場合のみ
            '◆M_仕入先追加配送ﾊﾟﾀｰﾝの更新
            
            '--delete
            If Not(afDelete_OptionalShiiresakiHaisouPattern()) Then
		        apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		        Exit Function
		    End If
                
            If apstrOptionalHaisouPattern <> "" Then
                '--insert
                If Not(afInsert_OptionalShiiresakiHaisouPattern()) Then
				    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
				    Exit Function
			    End If
		    End If
		    
            '◆自動承認時
            If apblnAutoApproveFlg = True Then
                '*自動承認時の食材自動切替の場合*
                If xblnJidoShonin = True Then
                    '--旧食材IDの取得
                    If Not afGetKigyoShokuzai_Shonin() Then
                        apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
                        Exit Function
                    End If
                    '--M_企業食材の更新
                    If Not afUpdate_KigyoShokuzai_Shonin() Then
                        Exit Function
                    End If
                Else
                    '*自動承認の場合* 
                    If apintShoninKubun = P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI Then
                        If apblnExistKigyoShokuzai = True Then
                            '--M_企業食材の更新
                            If Not afUpdate_KigyoShokuzai() Then
                                apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
                                Exit Function
                            End If
                        Else
                            '--大分類CD:0 チェック(通常は、存在しない)
                            If apintDaiBunruiCd = 0 then
                                Call csOutputLogTxt(Err.Number, "afTransaction_ResultMessage(result_message_vbs.asp):" & Err.Description & "  【大分類CD 0チェック】 [request(selDaiBunruiCd)=" & request("selDaiBunruiCd") & "] [企業_仕入先_企業食材CD_業者食材CD:" & aplngKigyoCd & "_" & aplngLogonShiiresakiCd & "_" & apstrKigyoShokuzaiCd & "_" & apstrGyoshaShokuzaiCd & "]", "Error", apstrLogName)
                                apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
                                Exit Function
                            End if
                            '--M_企業食材の登録
                            If Not afInsert_KigyoShokuzai() Then
                                apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
                                Exit Function
                            End If
                        End If
                    Else
                        If apintAutoApproveKubun = P_CON_AUTOAPPROVE_KUBUN_BOTH Or apintAutoApproveKubun = P_CON_AUTOAPPROVE_KUBUN_KOUSHIN_ONLY Then
                            If apblnExistKigyoShokuzai = True Then
                                '--M_企業食材の更新
                                If Not afUpdate_KigyoShokuzai() Then
                                    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
                                    Exit Function
                                End If
                            Else
                                '--M_企業食材の登録
                                If Not afInsert_KigyoShokuzai() Then
                                    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
                                    Exit Function
                                End If
                            End If
                        End If
                    End If
                End If
            End If
            
            
            '◆M_業者企業食材_承認履歴の登録、更新（ストアド）
            If Not(afExecute_PMGyoshaKigyoShokuzai_ShoninHistory_Update(xblnShoninTsuchiFlg)) Then
			    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
			    Exit Function
		    End If
		   
        End If
    
    Case "imgCmdDelete"
    '▼削除ボタン押下時
        
        '◆M_業者企業食材の削除
        If Not afDelete_GyoshaKigyoShokuzaiMaster() Then
            apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
            Exit Function
        End If
        
        
        '◆M_業者企業食材_単価の削除
        If Not (afDelete_GyoshaKigyoShokuzai_Tanka_Seq(2)) Then
            apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
            Exit Function
        End If
        
        If Not (afDelete_GyoshaKigyoShokuzai_Tanka_Seq(3)) Then
            apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
            Exit Function
        End If
        
        '◆M_仕入先追加配送パターンの削除
        If Not(afDelete_OptionalShiiresakiHaisouPattern()) Then
		    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		    Exit Function
		End If
        
        '◆M_FDB商品関連の削除
        '--画面にて選択されている企業のデータを削除
        If Not afDlete_FDBShohinKanrenMaster(X_CON_KANREN_SHOKUZAI_KIGYOCODE_SELECTED) Then
            apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
            Exit Function
        End If
        '--全企業のデータを削除
        If Not afDlete_FDBShohinKanrenMaster(X_CON_KANREN_SHOKUZAI_KIGYOCODE_ALL) Then
            apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
            Exit Function
        End If
        
        
    End Select
        
    afTransaction_ResultMessage = True    

End Function

Function afJudge_ShoninData()
'************************************************************************
'*  関数名      : Function afJudge_ShoninData
'*  機能概要    : 自動承認時、食材自動切替するデータの判定を行う
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 江崎
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xKigyoMList()
	Dim xKigyoMListCnt

    afJudge_ShoninData = false

	Set xParameterList = New ParameterList
	
    '◆M_企業食材から旧食材ID、新食材IDを取得
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "       [旧食材ID]"
	xSql = xSql & "      ,ISNULL([新食材ID], 0)"
	xSql = xSql & "      ,REPLACE(ISNULL([新仕入先開始日],'0000/00/00'),'/','')"
	xSql = xSql & " FROM  [M_企業食材]"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xKigyoMListCnt, xKigyoMList, "afJudge_ShoninData(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_DATA_NONE, SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
	    'SQL_SUCCESS
	End Select
    xParameterList.Clear
    
    '新食材IDがNULLまたは0
    If CLng(xKigyoMList(1, 0)) = 0 Then
        '--M_業者食材の業者CDが旧食材IDの業者CDと同じ？
	    xSql = ""
	    xSql = xSql & "SELECT *"
	    xSql = xSql & " FROM  [M_業者企業食材]"
	    xSql = xSql & " WHERE [業者CD] = ?"
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
	    xSql = xSql & " AND [食材ID] IN "
	    xSql = xSql & "                (SELECT "
	    xSql = xSql & "                        [旧食材ID]"
	    xSql = xSql & "                   FROM [M_企業食材]"
	    xSql = xSql & "                  WHERE [旧食材ID] = ?"
	    xSql = xSql & "                ) "
	    Call xParameterList.AddNumeric(Clng(xKigyoMList(0, 0)), 12, 0)

	    Select Case cfIsExistData_Param(xSql, xParameterList, "afJudge_ShoninData(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
		    Set xParameterList = Nothing
		    Exit Function
	    Case SQL_DATA_NONE
            '--承認処理を行わない
		    Set xParameterList = Nothing
            apblnAutoApproveFlg = False
		    afJudge_ShoninData = True
		    Exit Function
	    Case Else
	        'SQL_SUCCESS
	    End Select
        Set xParameterList = Nothing
    Else
        '--M_業者食材の業者CDが旧食材ID、新食材CDの業者CDと同じ？
	    xSql = ""
	    xSql = xSql & "SELECT"
	    xSql = xSql & "       *"
	    xSql = xSql & " FROM  [M_業者企業食材]"
	    xSql = xSql & " WHERE [業者CD] = ?"
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
	    xSql = xSql & " AND (   [食材ID] IN "
	    xSql = xSql & "                (SELECT "
	    xSql = xSql & "                        [旧食材ID]"
	    xSql = xSql & "                   FROM [M_企業食材]"
	    xSql = xSql & "                  WHERE [旧食材ID] = ?"
	    Call xParameterList.AddNumeric(Clng(xKigyoMList(1, 0)), 12, 0)
	    xSql = xSql & "                ) "
	    xSql = xSql & "      OR [食材ID] IN "
	    xSql = xSql & "                (SELECT "
	    xSql = xSql & "                        [新食材ID]"
	    xSql = xSql & "                   FROM [M_企業食材]"
	    xSql = xSql & "                  WHERE [新食材ID] = ?"
	    xSql = xSql & "                ) "
	    xSql = xSql & "     ) "
	    Call xParameterList.AddNumeric(Clng(xKigyoMList(1, 0)), 12, 0)

	    Select Case cfIsExistData_Param(xSql, xParameterList, "afJudge_ShoninData(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
		    Set xParameterList = Nothing
		    Exit Function
	    Case SQL_DATA_NONE
            '--承認処理を行わない
		    Set xParameterList = Nothing
            apblnAutoApproveFlg = False
		    afJudge_ShoninData = True
		    Exit Function
	    Case Else
	        'SQL_SUCCESS
	    End Select
        Set xParameterList = Nothing
        
        '--M_企業食材.新仕入先開始日 >= M_業者企業食材.業者取扱開始日の場合、処理を行わない
        If Clng(xKigyoMList(2, 0)) >= Clng(Replace(apstrUsableDateFrom,"/","")) Then
            '--承認処理を行わない
            apblnAutoApproveFlg = False
		    afJudge_ShoninData = True
		    Exit Function
        End If

    End If

    afJudge_ShoninData = True

End Function

Function afDlete_FDBShohinKanrenMaster(ByVal vKigyoCdType)
'************************************************************************
'*  関数名      : Function afDlete_FDBShohinKanrenMaster
'*  機能概要    : M_FDB商品関連のデータの削除
'*  引数        : ByVal vKigyoCdType : 企業コードタイプ(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xKigyoCd
	
	Select Case vKigyoCdType
	Case X_CON_KANREN_SHOKUZAI_KIGYOCODE_ALL
	    xKigyoCd = 0
	Case X_CON_KANREN_SHOKUZAI_KIGYOCODE_SELECTED
	    xKigyoCd = aplngKigyoCd
	Case X_CON_KANREN_SHOKUZAI_KIGYOCODE_RELATED
	    xKigyoCd = apstrShohinInfo_KigyoCd
	End Select
	
	afDlete_FDBShohinKanrenMaster = False
	
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & " FROM [M_FDB商品関連]"
	xSql = xSql & " WHERE [業者CD] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [業者食材CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
	Call xParameterList.AddNumeric(xKigyoCd, 8, 0)
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "afDlete_FDBShohinKanrenMaster(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
		afDlete_FDBShohinKanrenMaster = True
		Exit Function
	Case Else
	    'SQL_SUCCESS
	End Select
    Set xParameterList = Nothing 
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [M_FDB商品関連]"
	xSql = xSql & " WHERE [業者CD] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [業者食材CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
	Call xParameterList.AddNumeric(xKigyoCd, 8, 0)
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDlete_FDBShohinKanrenMaster(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDlete_FDBShohinKanrenMaster = True
	
End Function

Function afUpdate_RelatedShohinKanrenData()
'************************************************************************
'*  関数名      : Function afUpdate_RelatedShohinKanrenData
'*  機能概要    : M_FDB商品関連の関連付けデータの更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*              : Rev 14.7.9   「商品情報管理更新権限区分」追加対応 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xGyoshaCd
    
    If apstrShohinInfo_FDBFlg = "1" Then
	    xGyoshaCd = 0
	Else
	    xGyoshaCd = aplngLogonShiiresakiCd
	End If
    
    afUpdate_RelatedShohinKanrenData = False

    '◆画面の企業情報の設定を削除
    If Not afDlete_FDBShohinKanrenMaster(X_CON_KANREN_SHOKUZAI_KIGYOCODE_SELECTED) Then
        Exit Function
    End If
    
    If apintRelatedShohinInfoKubun = P_CON_RELATED_SHOHIN_INFO_ALL Then
        '全企業の設定を削除
        If Not afDlete_FDBShohinKanrenMaster(X_CON_KANREN_SHOKUZAI_KIGYOCODE_ALL) Then
            Exit Function
        End If
    End If
    
    
    
    '◆FDB関連付け企業の情報を取得
    Select Case afValidate_ExistShohinKanrenData()
    Case SQL_NG
		apstrMessage = MSG_ERR001
		Exit Function
	Case SQL_DATA_NONE
		'▼取得データが無い場合
        '商品がマスタに登録されているかチェック
        '*--商品情報キー項目のデータがある場合のみ
        If (apstrShohinInfo_MakerCd <> "" And apstrShohinInfo_MakerPrvCd <> "" And apstrShohinInfo_CmGoodsCd <> "") Then
            
            Set xParameterList = New ParameterList
	        'SQL文
	        xSql = ""
	        xSql = "SELECT"
	        xSql = xSql & " *"
	        xSql = xSql & " FROM [M_FDB商品情報_商品基本他]"
	        xSql = xSql & " WHERE [業者CD] = ?"
	        xSql = xSql & " AND [メーカーコード] = ?"
	        xSql = xSql & " AND [メーカープライベートコード] = ?"
	        xSql = xSql & " AND [共通商品コード] = ?"
	        Call xParameterList.AddNumeric(xGyoshaCd, 8, 0)	                    '業者CD:Numeric(8, 0)
	        Call xParameterList.AddVarchar(apstrShohinInfo_MakerCd, 9)		    'メーカーコード:Varchar(9)
	        Call xParameterList.AddVarchar(apstrShohinInfo_MakerPrvCd, 13)		'メーカープライベートコード:Varchar(13)
	        Call xParameterList.AddVarchar(apstrShohinInfo_CmGoodsCd, 13)		'共通商品コード:Varchar(13)
            
            Select Case cfIsExistData_Param(xSql, xParameterList, "afUpdate_RelatedShohinKanrenData(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
            Case SQL_NG
                Set xParameterList = Nothing
		        apstrMessage = MSG_ERR001
		        Exit Function
	        Case SQL_DATA_NONE
	        '*---取得データがない場合
                'ログを出力
                Call csInsLogDetail_Param(1, xSql, xParameterList, 0, ERR.NUMBER,"商品情報が存在しないのでM_FDB商品関連には登録しません。ｷｰ項目:[業者CD]="& xGyoshaCd & "[ﾒｰｶｰｺｰﾄﾞ]="& apstrShohinInfo_MakerCd & "[ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ]="& apstrShohinInfo_MakerPrvCd & "[共通商品ｺｰﾄﾞ]="& apstrShohinInfo_CmGoodsCd)
                Call csOutputSqlLogError_Param("afGetTransmitResult(meisai_ajax_transmit.asp):商品情報が存在しないのでM_FDB商品関連には登録しません。", xSql, xParameterList)
                Set xParameterList = Nothing
            Case Else
            '*---取得データがある場合
                Set xParameterList = Nothing
                'データ登録
                If Not afInsert_FDBShohinKanrenMaster() Then
                    apstrMessage = MSG_ERR001
                    Exit Function
                End If                 
                
            End Select
            
        End If
	Case Else
	    'SQL_SUCCESS
	    Set xParameterList = Nothing
	End Select
    

        

    afUpdate_RelatedShohinKanrenData = True

End Function

Function afValidate_ExistShohinKanrenData()
'************************************************************************
'*  関数名      : Function afValidate_ExistShohinKanrenData
'*  機能概要    : M_FDB商品関連・登録データ存在チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
    Dim xKigyoCd        'FDB用企業CD
    
    Dim xSql
	Dim xParameterList
	
	'FDB用企業CDの設定
	If apintRelatedShohinInfoKubun = P_CON_RELATED_SHOHIN_INFO_ALL Then
	    xKigyoCd = 0
	Else
	    xKigyoCd = aplngKigyoCd
	End If
	
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_FDB商品関連]"
	xSql = xSql & " WHERE [業者CD] = ?"
	xSql = xSql & " AND [業者食材CD] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'業者CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)		'業者食材CD:Varchar(13)
	Call xParameterList.AddNumeric(xKigyoCd, 8, 0)	                '企業CD(FDB用企業CD):Numeric(8, 0)
	
	
	afValidate_ExistShohinKanrenData = cfIsExistData_Param(xSql, xParameterList, "afValidate_ExistShohinKanrenData(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing

End Function



Function afInsert_FDBShohinKanrenMaster()
'************************************************************************
'*  関数名      : Function afInsert_FDBShohinKanrenMaster
'*  機能概要    : M_FDB商品関連の登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xKigyoCd
	
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	'FDB用企業CDの設定
	If apintRelatedShohinInfoKubun = P_CON_RELATED_SHOHIN_INFO_ALL Then
	    xKigyoCd = 0
	Else
	    xKigyoCd = aplngKigyoCd
	End If 
	
	afInsert_FDBShohinKanrenMaster = False
	
	Set xParameterList = New ParameterList
	
	xSql = "INSERT INTO  [M_FDB商品関連] "
	xSql = xSql & " ([業者CD]"
	xSql = xSql & " ,[企業CD]"
	xSql = xSql & " ,[業者食材CD]"
	xSql = xSql & " ,[メーカーコード]"
	xSql = xSql & " ,[メーカープライベートコード]"
	xSql = xSql & " ,[共通商品コード]"
	xSql = xSql & " ,[ITFコード]"
	xSql = xSql & " ,[FDBFLG]"
	xSql = xSql & " ,[ﾕｰｻﾞID]"
	xSql = xSql & " ,[更新日付]"
	xSql = xSql & " )"
	xSql = xSql & " VALUES"
	xSql = xSql & "(?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'業者CD:Numeric(8, 0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xKigyoCd, 8, 0)							'企業CD:Numeric(8, 0)
	xSql = xSql & ",?" 
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)				'業者食材CD:Varchar(13)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrShohinInfo_MakerCd, 9)				'メーカーコード:Varchar(9) 
	xSql = xSql & ",?" 
	Call xParameterList.AddVarchar(apstrShohinInfo_MakerPrvCd, 13)		    'メーカープライベートコード:Varchar(13)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrShohinInfo_CmGoodsCd, 13)		    '共通商品コード:Varchar(13) 
	xSql = xSql & ",?" 
	Call xParameterList.AddVarchar(apstrITFCd, 16)							'ITFコード:Varchar(16)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(apstrShohinInfo_FDBFlg, 1, 0)			'FDBFLG:Numeric(1, 0) 
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)						'ﾕｰｻﾞID:Varchar(8) 
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)				'更新日付:Varchar(19) 
	xSql = xSql & " )"
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsert_FDBShohinKanrenMaster(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsert_FDBShohinKanrenMaster = True
	
End Function

Function afInsert_GyoshaKigyoShokuzaiMaster()
'************************************************************************
'*  関数名      : Function afInsert_GyoshaKigyoShokuzaiMaster
'*  機能概要    : M_業者企業食材の登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*              : Rev 14.04.15  '企業反映ﾕｰｻﾞID'編集内容変更 by 樋野
'*              : Rev 14.6.9    項目「温度帯」追加 by 江崎
'*              : Rev 14.7.9   「商品情報管理更新権限区分」追加対応 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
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
	'xSql = xSql & ",[業者前回本部旧売価]"      'デフォルト値が入るのでコメント化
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
	'xSql = xSql & ",[前回本部旧売価]"      'デフォルト値が入るのでコメント化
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
	'xSql = xSql & ",[二次店仕入先CD]"      'デフォルト値が入るのでコメント化
	'xSql = xSql & ",[新二次店仕入先CD]"
	xSql = xSql & ",[業者単価単位]"
	xSql = xSql & ",[業者発注入数]"
	xSql = xSql & ",[業者発注単位]"
	xSql = xSql & ",[業者消費税区分]"
	xSql = xSql & ",[業者発注区分]"
	xSql = xSql & ",[業者物流区分]"
	xSql = xSql & ",[業者新二次店開始日]"
	'xSql = xSql & ",[業者二次店仕入先CD]"      'デフォルト値が入るのでコメント化
	'xSql = xSql & ",[業者新二次店仕入先CD]"
	xSql = xSql & ",[諸口区分]"
	xSql = xSql & ",[業者相場品区分]"
	xSql = xSql & ",[相場品区分]"
	xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
	xSql = xSql & ",[登録ﾕｰｻﾞID]"
	xSql = xSql & ",[登録日付]"
	xSql = xSql & ",[商品情報管理区分]"
	'xSql = xSql & ",[修正ﾕｰｻﾞID]"      '新規登録なのでコメント化
	'xSql = xSql & ",[修正日付]"
	If apblnAutoApproveFlg = True Then
	    xSql = xSql & ",[企業反映ﾕｰｻﾞID]"
	    xSql = xSql & ",[企業反映日付]"
	End If
	'xSql = xSql & ",[企業更新ﾌﾗｸﾞ]"
	xSql = xSql & ",[業者取扱開始日]"
	xSql = xSql & ",[業者取扱終了日]"
	xSql = xSql & ",[SESSIONID]"
	xSql = xSql & ",[新規作成日時]"
	xSql = xSql & ",[小数発注]"
	xSql = xSql & ",[業者小数発注]"
	xSql = xSql & ",[備考]"
	xSql = xSql & ",[業者備考]"
	xSql = xSql & ",[温度帯]"
	xSql = xSql & ")"
	xSql = xSql & " "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS 業者CD"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
	xSql = xSql & ",? AS 業者食材CD"
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)
	xSql = xSql & ",? AS 企業CD"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)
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
	If apintShokuchiKubun = P_CON_SHOKUCHI_KUBUN_SHOKUCHI Then
	    Call xParameterList.AddNumeric(P_CON_SOUBAHIN_KUBUN_SOUBAHIN, 1, 0)
	    Call xParameterList.AddNumeric(P_CON_SOUBAHIN_KUBUN_SOUBAHIN, 1, 0)
	Else
	    Call xParameterList.AddNumeric(apintSoubahinKubun, 1, 0)
	    Call xParameterList.AddNumeric(apintSoubahinKubun, 1, 0)
	End If
	xSql = xSql & ",? AS 配送ﾊﾟﾀｰﾝCD"
	Call xParameterList.AddNumeric(apintHaisouPatternCd, 4, 0)
    xSql = xSql & ",? AS 登録ﾕｰｻﾞID"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)
    xSql = xSql & ",? AS 登録日付"
    Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)
	
	xSql = xSql & ",? AS 商品情報管理区分"
	If apblnUseFDBKubun = True then
	    Call xParameterList.AddNumeric(apintShohinInfoManageKubun, 1, 0)
	Else
	    Call xParameterList.AddNumeric(P_CON_SHOHIN_INFO_MANAGE_KUBUN_TRUE, 1, 0)
	End If
    If apblnAutoApproveFlg = True Then
        xSql = xSql & ",? AS 企業反映ﾕｰｻﾞID"
        Call xParameterList.AddVarchar("aspit   ", 8)
        xSql = xSql & ",? AS 企業反映日付"
        Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)
    End If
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
	xSql = xSql & ",? AS 温度帯"
	Call xParameterList.AddNumeric(apintTemperatureZone, 1, 0)
	xSql = xSql & " FROM [M_仕入先]"
	xSql = xSql & " WHERE [仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'仕入先CD:Numeric(8, 0)
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsert_GyoshaKigyoShokuzaiMaster(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsert_GyoshaKigyoShokuzaiMaster = True

End Function

Function afGet_ShokuzaiID()
'************************************************************************
'*  関数名      : Function afGet_ShokuzaiID
'*  機能概要    : 登録した新規食材の食材IDを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList

	afGet_ShokuzaiID = False
	
	'食材IDの取得
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [食材ID]"
	xSql = xSql & " FROM [M_業者企業食材]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [新規作成日時] = ?"
	xSql = xSql & " AND [業者CD] = ?"
	xSql = xSql & " AND [業者食材CD] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)
	Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)
	
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, aplngShokuzaiId, "afGet_ShokuzaiID(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afGet_ShokuzaiID(resultMessage_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	Case SQL_SUCCESS
		aplngShokuzaiId = CLng(aplngShokuzaiId)
	End Select
	Set xParameterList = Nothing
	
	afGet_ShokuzaiID = True
	
End Function

Function afGet_ShoninTsuchiFlg(ByRef rblnShoninTsuchiFlg)
'************************************************************************
'*  関数名      : Function afGet_ShoninTsuchiFlg
'*  機能概要    : 承認通知対象項目に変更があるかを取得
'*  引数        : ByRef rblnShoninTsuchiFlg : 承認通知ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*  更新履歴    : Rev 14.6.20   承認脚下対応 by 樋野
'*              : Rev 14.7.9   「商品情報管理更新権限区分」追加対応 by 森川
'*              : Rev 14.7.28   取扱開始日・取扱終了日追加 by 福岡
'*              : Rev 14.12.3   企業更新ﾌﾗｸﾞ=0の前提条件を追加 by 福岡
'*              : Rev 16.12.9  業者委任が『不可』の設定時、業者が変更不可の項目が企業から変更されても、申請の際未承認になる不具合修正 by 末永
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xArray
	Dim xIdx

	afGet_ShoninTsuchiFlg = False
	
	'自動承認の場合は通知しない（承認済みで履歴を登録）
	If apblnAutoApproveFlg = True Then
	    rblnShoninTsuchiFlg = False
	    afGet_ShoninTsuchiFlg = True
	    Exit Function
	End If
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = "SELECT * "
	xSql = xSql & " FROM [M_業者企業食材]"
	xSql = xSql & " WHERE [食材ID] = ?"
	Call xParameterList.AddNumeric(aplngShokuzaiId, 12, 0)			'食材ID:Numeric(12, 0)
	'*--通知対象の項目に変更が無ければ通知しない-------------------------------------------------------------------------------------
	xSql = xSql & " AND ("
	xSql = xSql & " [M_業者企業食材].[企業食材CD] <> ?"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)
	If apRegistRule.intGyoshaShokuzaiCdShoninTsuchi = P_CON_SHOKUZAI_REGIST_RULE_SETTEI_EXIST Then
	    xSql = xSql & " OR [M_業者企業食材].[業者食材CD] <> ?"
	    Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)
	End If
	If apRegistRule.intGyoshaShokuzaiNameShoninTsuchi = P_CON_SHOKUZAI_REGIST_RULE_SETTEI_EXIST Then
	    xSql = xSql & " OR [M_業者企業食材].[業者食材名称] <> ?"
	    Call xParameterList.AddVarchar(apstrGyoshaShokuzaiName, 50)
	End If
	If apRegistRule.intGyoshaShokuzaiKanaNameShoninTsuchi = P_CON_SHOKUZAI_REGIST_RULE_SETTEI_EXIST Then
	    xSql = xSql & " OR [M_業者企業食材].[業者食材ｶﾅ名称] <> ?"
	    Call xParameterList.AddVarchar(apstrGyoshaShokuzaiKanaName, 50)
	End If
    If apintGyoshaIninFlg = 1 Then
    	xSql = xSql & " OR [M_業者企業食材].[企業食材名称] <> ?"
	    Call xParameterList.AddVarchar(apstrKigyoShokuzaiName, 50)
	    xSql = xSql & " OR [M_業者企業食材].[企業食材ｶﾅ名称] <> ?"
	    Call xParameterList.AddVarchar(apstrKigyoShokuzaiKanaName, 50)
    End If
	If apRegistRule.intKikakuShoninTsuchi <> P_CON_SHOKUZAI_REGIST_RULE_SETTEI_NONE Then    '※規格は「通知する」がdefault
	    xSql = xSql & " OR [M_業者企業食材].[規格] <> ?"
	    Call xParameterList.AddVarchar(apstrKikakuName, 20)
	End If
	If apRegistRule.intKikakuKanaShoninTsuchi = P_CON_SHOKUZAI_REGIST_RULE_SETTEI_EXIST Then
	    xSql = xSql & " OR [M_業者企業食材].[規格ｶﾅ名称] <> ?"
	    Call xParameterList.AddVarchar(apstrKikakuKanaName, 50)
	End If
    If apintGyoshaIninFlg = 1 Then
	    xSql = xSql & " OR [M_業者企業食材].[大分類CD] <> ?"
	    Call xParameterList.AddNumeric(apintDaiBunruiCd, 4, 0)
	    xSql = xSql & " OR [M_業者企業食材].[中分類CD] <> ?"
	    Call xParameterList.AddNumeric(apintChuBunruiCd, 4, 0)
    End If
	xSql = xSql & " OR [M_業者企業食材].[業者取扱開始日] <> ?"
	Call xParameterList.AddVarchar(apstrUsableDateFrom, 10)
	xSql = xSql & " OR [M_業者企業食材].[業者取扱終了日] <> ?"
	Call xParameterList.AddVarchar(apstrUsableDateTo, 10)
	
	xSql = xSql & " OR [M_業者企業食材].[業者新単価開始日] <> ?"
	Call xParameterList.AddVarchar(apstrNewTankaBeginDate, 10)
	xSql = xSql & " OR [M_業者企業食材].[業者本部旧売価] <> ?"
	Call xParameterList.AddMoney(apcurOldHonbuBaika)
	xSql = xSql & " OR [M_業者企業食材].[業者本部新売価] <> ?"
	Call xParameterList.AddMoney(apcurNewHonbuBaika)
	xSql = xSql & " OR [M_業者企業食材].[業者店舗旧売価] <> ?"
	Call xParameterList.AddMoney(apcurOldTenpoBaika)
	xSql = xSql & " OR [M_業者企業食材].[業者店舗新売価] <> ?"
	Call xParameterList.AddMoney(apcurNewTenpoBaika)
	
	xSql = xSql & " OR [M_業者企業食材].[業者店舗旧単価適用区分] <> ?"
	Call xParameterList.AddNumeric(apintOldTenpoTankaTekiyouKubun, 1, 0)
	xSql = xSql & " OR [M_業者企業食材].[業者店舗新単価適用区分] <> ?"
	Call xParameterList.AddNumeric(apintNewTenpoTankaTekiyouKubun, 1, 0)
	
	xSql = xSql & " OR [M_業者企業食材].[業者単価単位] <> ?"
	Call xParameterList.AddNumeric(apintTankaTani, 4, 0)
	xSql = xSql & " OR [M_業者企業食材].[業者発注入数] <> ?"
	Call xParameterList.AddMoney(apcurHacchuIrisu)
	xSql = xSql & " OR [M_業者企業食材].[業者発注単位] <> ?"
	Call xParameterList.AddNumeric(apintHacchuTani, 4, 0)
	xSql = xSql & " OR [M_業者企業食材].[業者消費税区分] <> ?"
	Call xParameterList.AddNumeric(apintTaxKubun, 1, 0)
	xSql = xSql & " OR [M_業者企業食材].[業者発注区分] <> ?"
	Call xParameterList.AddNumeric(apintHacchuKubun, 1, 0)
	xSql = xSql & " OR [M_業者企業食材].[業者物流区分] <> ?"
	Call xParameterList.AddNumeric(apintButsuryuKubun, 1, 0)
	xSql = xSql & " OR [M_業者企業食材].[業者小数発注] <> ?"
	Call xParameterList.AddNumeric(apintDecimalHacchu, 1, 0)
	xSql = xSql & " OR [M_業者企業食材].[業者備考] <> ?"
	Call xParameterList.AddVarchar(apstrShokuzaiBikou, 100)
	
	xSql = xSql & " OR [M_業者企業食材].[諸口区分] <> ?"
	Call xParameterList.AddNumeric(apintShokuchiKubun, 1, 0)
	
	xSql = xSql & " OR [M_業者企業食材].[業者相場品区分] <> ?"
	If apintShokuchiKubun = P_CON_SHOKUCHI_KUBUN_SHOKUCHI Then
	    Call xParameterList.AddNumeric(P_CON_SOUBAHIN_KUBUN_SOUBAHIN, 1, 0)
	Else
	    Call xParameterList.AddNumeric(apintSoubahinKubun, 1, 0)
	    If apintKigyoDataKoushinFlg = 0 Then
	        xSql = xSql & " OR [M_業者企業食材].[相場品区分] <> ?" 
	        Call xParameterList.AddNumeric(apintSoubahinKubun, 1, 0)
	    End If
	End If
	
	If apRegistRule.intHaisouPatternShoninTsuchi = P_CON_SHOKUZAI_REGIST_RULE_SETTEI_EXIST Then
	    xSql = xSql & " OR [M_業者企業食材].[配送ﾊﾟﾀｰﾝCD] <> ?"
	    Call xParameterList.AddNumeric(apintHaisouPatternCd, 4, 0)
	End If
	
	If apblnUseFDBKubun = True then
	    xSql = xSql & " OR [M_業者企業食材].[商品情報管理区分] <> ?"
	    Call xParameterList.AddNumeric(apintShohinInfoManageKubun, 1, 0)
	End If

    ' 企業更新ﾌﾗｸﾞ = 1(更新済み)は必ず通知
	xSql = xSql & " OR [M_業者企業食材].[企業更新ﾌﾗｸﾞ] = ?"
	Call xParameterList.AddNumeric(P_CON_KIGYO_UPD_FLG_TRUE, 1, 0)
	
	'--M_業者企業食材_単価の変更チェック
	If apblnEnableTanka_2 Then
		xSql = xSql & " OR NOT EXISTS "
		xSql = xSql & "(SELECT *"
		xSql = xSql & " FROM [M_業者企業食材_単価] WITH(NOLOCK)"
		xSql = xSql & " WHERE [M_業者企業食材_単価].[食材ID] = [M_業者企業食材].[食材ID]"
		xSql = xSql & " AND [M_業者企業食材_単価].[食材ID枝番] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者本部旧売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者店舗旧売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者店舗旧単価適用区分] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者新単価開始日] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者本部新売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者店舗新売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者店舗新単価適用区分] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者発注単位] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者発注入数] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者前回本部旧売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者前回店舗旧売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者前回新単価開始日] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者前回本部新売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者前回店舗新売価] = ?"
		xSql = xSql & ")"
		Call xParameterList.AddNumeric(2, 1, 0)									'食材ID枝番, numeric(1,0)
		Call xParameterList.AddMoney(apcurOldHonbuBaika_2)						'本部旧売価, money
		Call xParameterList.AddMoney(apcurOldTenpoBaika_2)						'店舗旧売価, money
		Call xParameterList.AddNumeric(apintOldTenpoTankaTekiyouKubun_2, 1, 0)	'店舗旧単価適用区分, numeric(1,0)
		Call xParameterList.AddVarchar(apstrNewTankaBeginDate, 10)			    '新単価開始日, varchar(10)
		Call xParameterList.AddMoney(apcurNewHonbuBaika_2)						'本部新売価, money
		Call xParameterList.AddMoney(apcurNewTenpoBaika_2)						'店舗新売価, money
		Call xParameterList.AddNumeric(apintNewTenpoTankaTekiyouKubun_2, 1, 0)	'店舗新単価適用区分, numeric(1,0)
		Call xParameterList.AddNumeric(apintHacchuTani_2, 4, 0)					'発注単位, numeric(4,0)
		Call xParameterList.AddMoney(apcurHacchuIrisu_2)						'発注入数, money
		Call xParameterList.AddMoney(apcurPrevOldHonbuBaika_2)					'前回本部旧売価, money
		Call xParameterList.AddMoney(apcurPrevOldTenpoBaika_2)					'前回店舗旧売価, money
		Call xParameterList.AddVarchar(apstrPrevNewTankaBeginDate, 10)		    '前回新単価開始日, varchar(10)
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
		xSql = xSql & " AND [M_業者企業食材_単価].[業者本部旧売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者店舗旧売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者店舗旧単価適用区分] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者新単価開始日] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者本部新売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者店舗新売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者店舗新単価適用区分] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者発注単位] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者発注入数] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者前回本部旧売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者前回店舗旧売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者前回新単価開始日] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者前回本部新売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者前回店舗新売価] = ?"
		xSql = xSql & ")"
		Call xParameterList.AddNumeric(3, 1, 0)									'食材ID枝番, numeric(1,0)
		Call xParameterList.AddMoney(apcurOldHonbuBaika_3)						'本部旧売価, money
		Call xParameterList.AddMoney(apcurOldTenpoBaika_3)						'店舗旧売価, money
		Call xParameterList.AddNumeric(apintOldTenpoTankaTekiyouKubun_3, 1, 0)	'店舗旧単価適用区分, numeric(1,0)
		Call xParameterList.AddVarchar(apstrNewTankaBeginDate, 10)			    '新単価開始日, varchar(10)
		Call xParameterList.AddMoney(apcurNewHonbuBaika_3)						'本部新売価, money
		Call xParameterList.AddMoney(apcurNewTenpoBaika_3)						'店舗新売価, money
		Call xParameterList.AddNumeric(apintNewTenpoTankaTekiyouKubun_3, 1, 0)	'店舗新単価適用区分, numeric(1,0)
		Call xParameterList.AddNumeric(apintHacchuTani_3, 4, 0)					'発注単位, numeric(4,0)
		Call xParameterList.AddMoney(apcurHacchuIrisu_3)						'発注入数, money
		Call xParameterList.AddMoney(apcurPrevOldHonbuBaika_3)					'前回本部旧売価, money
		Call xParameterList.AddMoney(apcurPrevOldTenpoBaika_3)					'前回店舗旧売価, money
		Call xParameterList.AddVarchar(apstrPrevNewTankaBeginDate, 10)		    '前回新単価開始日, varchar(10)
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
	If apRegistRule.intHaisouPatternShoninTsuchi = P_CON_SHOKUZAI_REGIST_RULE_SETTEI_EXIST Then
	    '--M_仕入先追加配送パターンの変更チェック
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
	    
	End If
	xSql = xSql & ")"
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "afValidate_ExistGyoshaShokuzaiCd(confirm_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    Set xParameterList = Nothing
	    Exit Function
	Case SQL_DATA_NONE
	    If apintShoninKubun = P_CON_SHONIN_KUBUN_APPROVED Then  '現在のｽﾃｰﾀｽが未承認か却下なら承認通知を行う
	        rblnShoninTsuchiFlg = False
	    Else
	        rblnShoninTsuchiFlg = True
	    End If
	Case Else
	    'SQL_SUCCESS
	    rblnShoninTsuchiFlg = True
	End Select
    Set xParameterList = Nothing
	
	
	afGet_ShoninTsuchiFlg = True

End Function

Function afUpdate_GyoshaKigyoShokuzaiMaster(ByVal vblnShoninTsuchiFlg, ByRef rblnIsUpdateFlg)
'************************************************************************
'*  関数名      : Function afUpdate_GyoshaKigyoShokuzaiMaster
'*  機能概要    : M_業者企業食材の更新
'*  引数        : ByVal vblnShoninTsuchiFlg : 承認通知ﾌﾗｸﾞ
'*              : ByRef rblnIsUpdateFlg : データ更新ﾌﾗｸﾞ
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*              : Rev 14.04.15  '企業反映ﾕｰｻﾞID'編集内容変更 by 樋野
'*              : Rev 14.05.07  '相場品区分更新条件改修 by 樋野
'*              : Rev 14.7.9   「商品情報管理更新権限区分」追加対応 by 森川
'*              : Rev 15.6.1   [登録日付]=NULLで[修正日付]<>NULLの食材（企業で新規登録→業者でFTPデータ更新した食材）
'*                             を更新する場合、[修正日付]も更新するよう修正 by 森川
'*              : Rev 15.7.16  承認通知項目がない場合に企業反映日付が更新されないバグ修正 by 福岡
'*              : Rev 16.12.9  業者委任が『不可』の設定時、業者が変更不可の項目が企業から変更されても、申請の際未承認になる不具合修正 by 力久
'*              : Rev 17.1.26  相場品区分変更後の確認チェックが動作するよう修正、新規登録未承認食材の業者委任不可対象項目変更時、変更されるよう修正 by 末永 
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	
	afUpdate_GyoshaKigyoShokuzaiMaster = False
	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "UPDATE [M_業者企業食材] SET"
	xSql = xSql & " [業者食材CD] = ?"
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)
	xSql = xSql & ",[企業食材CD] = ?"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)
	xSql = xSql & ",[業者食材名称] = ?"
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiName, 50)
	xSql = xSql & ",[業者食材ｶﾅ名称] = ?"
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiKanaName, 50)
	xSql = xSql & ",[企業食材名称] = ?"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiName, 50)
	xSql = xSql & ",[企業食材ｶﾅ名称] = ?"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiKanaName, 50)
	xSql = xSql & ",[規格] = ?"
	Call xParameterList.AddVarchar(apstrKikakuName, 20)
	xSql = xSql & ",[規格ｶﾅ名称] = ?"
	Call xParameterList.AddVarchar(apstrKikakuKanaName, 50)
	xSql = xSql & ",[大分類CD] = ?"
	Call xParameterList.AddNumeric(apintDaiBunruiCd, 4, 0)
	xSql = xSql & ",[中分類CD] = ?"
	Call xParameterList.AddNumeric(apintChuBunruiCd, 4, 0)
	
	xSql = xSql & ",[業者新単価開始日] = ?"
	Call xParameterList.AddVarchar(apstrNewTankaBeginDate, 10)
	xSql = xSql & ",[業者本部旧売価] = ?"
	Call xParameterList.AddMoney(apcurOldHonbuBaika)
	xSql = xSql & ",[業者本部新売価] = ?"
	Call xParameterList.AddMoney(apcurNewHonbuBaika)
	xSql = xSql & ",[業者店舗旧売価] = ?"
	Call xParameterList.AddMoney(apcurOldTenpoBaika)
	xSql = xSql & ",[業者店舗新売価] = ?"
	Call xParameterList.AddMoney(apcurNewTenpoBaika)
	   
	xSql = xSql & ",[業者前回新単価開始日] = ?"
	Call xParameterList.AddVarchar(apstrPrevNewTankaBeginDate, 10)
	xSql = xSql & ",[業者前回本部旧売価] = ?"
	Call xParameterList.AddMoney(apcurPrevOldHonbuBaika)
	xSql = xSql & ",[業者前回本部新売価] = ?"
	Call xParameterList.AddMoney(apcurPrevNewHonbuBaika)
	xSql = xSql & ",[業者前回店舗旧売価] = ?"
	Call xParameterList.AddMoney(apcurPrevOldTenpoBaika)
	xSql = xSql & ",[業者前回店舗新売価] = ?"
	Call xParameterList.AddMoney(apcurPrevNewTenpoBaika)
	
	xSql = xSql & ",[業者店舗旧単価適用区分] = ?"
	Call xParameterList.AddNumeric(apintOldTenpoTankaTekiyouKubun, 1, 0)
	xSql = xSql & ",[業者店舗新単価適用区分] = ?"
	Call xParameterList.AddNumeric(apintNewTenpoTankaTekiyouKubun, 1, 0)
	
	xSql = xSql & ",[業者単価単位] = ?"
	Call xParameterList.AddNumeric(apintTankaTani, 4, 0)
	xSql = xSql & ",[業者発注入数] = ?"
	Call xParameterList.AddMoney(apcurHacchuIrisu)
	xSql = xSql & ",[業者発注単位] = ?"
	Call xParameterList.AddNumeric(apintHacchuTani, 4, 0)											
	xSql = xSql & ",[業者消費税区分] = ?"
	Call xParameterList.AddNumeric(apintTaxKubun, 1, 0)
	xSql = xSql & ",[業者発注区分] = ?"
	Call xParameterList.AddNumeric(apintHacchuKubun, 1, 0)
	xSql = xSql & ",[業者物流区分] = ?"
	Call xParameterList.AddNumeric(apintButsuryuKubun, 1, 0)
	xSql = xSql & ",[業者小数発注] = ?"
	Call xParameterList.AddNumeric(apintDecimalHacchu, 1, 0)
	xSql = xSql & ",[業者備考] = ?"
	Call xParameterList.AddVarchar(apstrShokuzaiBikou, 100)
	xSql = xSql & ",[温度帯] = ?"
	Call xParameterList.AddNumeric(apintTemperatureZone, 1, 0)
	
	xSql = xSql & ",[諸口区分] = ?"
	Call xParameterList.AddNumeric(apintShokuchiKubun, 1, 0)
	
	'▼新規食材 Or 承認が不要な相場品の更新 Or 自動承認 の場合
	If apintKigyoDataKoushinFlg = X_CON_KIGYO_UPDATEFLG_SHINKI _
	   Or apintKigyoDataKoushinFlg = X_CON_KIGYO_UPDATEFLG_SOUBAHIN_APPROVED _
	   Or apblnAutoApproveFlg = True Then 
	    '--企業情報の更新
	    xSql = xSql & ",[新単価開始日] = ?"
	    Call xParameterList.AddVarchar(apstrNewTankaBeginDate, 10)
	    xSql = xSql & ",[本部旧売価] = ?"
	    Call xParameterList.AddMoney(apcurOldHonbuBaika)
	    xSql = xSql & ",[本部新売価] = ?"
	    Call xParameterList.AddMoney(apcurNewHonbuBaika)
	    xSql = xSql & ",[店舗旧売価] = ?"
	    Call xParameterList.AddMoney(apcurOldTenpoBaika)
	    xSql = xSql & ",[店舗新売価] = ?"
	    Call xParameterList.AddMoney(apcurNewTenpoBaika)
	    
	    xSql = xSql & ",[店舗旧単価適用区分] = ?"
	    Call xParameterList.AddNumeric(apintOldTenpoTankaTekiyouKubun, 1, 0)
	    xSql = xSql & ",[店舗新単価適用区分] = ?"
	    Call xParameterList.AddNumeric(apintNewTenpoTankaTekiyouKubun, 1, 0)
	    
	    xSql = xSql & ",[前回新単価開始日] = ?"
	    Call xParameterList.AddVarchar(apstrPrevNewTankaBeginDate, 10)
	    xSql = xSql & ",[前回本部旧売価] = ?"
	    Call xParameterList.AddMoney(apcurPrevOldHonbuBaika)
	    xSql = xSql & ",[前回本部新売価] = ?"
	    Call xParameterList.AddMoney(apcurPrevNewHonbuBaika)
	    xSql = xSql & ",[前回店舗旧売価] = ?"
	    Call xParameterList.AddMoney(apcurPrevOldTenpoBaika)
	    xSql = xSql & ",[前回店舗新売価] = ?"
	    Call xParameterList.AddMoney(apcurPrevNewTenpoBaika)
	    
	    xSql = xSql & ",[単価単位] = ?"
	    Call xParameterList.AddNumeric(apintTankaTani, 4, 0)
	    xSql = xSql & ",[発注入数] = ?"
	    Call xParameterList.AddMoney(apcurHacchuIrisu)
	    xSql = xSql & ",[発注単位] = ?"
	    Call xParameterList.AddNumeric(apintHacchuTani, 4, 0)											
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
	    
	    If apblnAutoApproveFlg = True Then
	        xSql = xSql & ",[取扱開始日] = ?"
	        Call xParameterList.AddVarchar(apstrUsableDateFrom, 10)
	        xSql = xSql & ",[取扱終了日] = ?"
	        Call xParameterList.AddVarchar(apstrUsableDateTo, 10)
	    End If   
	    
	End If
	
	xSql = xSql & ",[業者相場品区分] = ?"
	If apintShokuchiKubun = P_CON_SHOKUCHI_KUBUN_SHOKUCHI Then
	    xSql = xSql & ",[相場品区分] = ?"
	    Call xParameterList.AddNumeric(P_CON_SOUBAHIN_KUBUN_SOUBAHIN, 1, 0)
	    Call xParameterList.AddNumeric(P_CON_SOUBAHIN_KUBUN_SOUBAHIN, 1, 0)
	Else
	    Call xParameterList.AddNumeric(apintSoubahinKubun, 1, 0)
	    If apintKigyoDataKoushinFlg = X_CON_KIGYO_UPDATEFLG_SHINKI _
	    Or apintKigyoDataKoushinFlg = X_CON_KIGYO_UPDATEFLG_SOUBAHIN_APPROVED _	
	    Or apblnAutoApproveFlg      = True Then 	
	        xSql = xSql & ",[相場品区分] = ?"
	        Call xParameterList.AddNumeric(apintSoubahinKubun, 1, 0)
	    End If
	End If
	
	
	xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD] = ?"
	Call xParameterList.AddNumeric(apintHaisouPatternCd, 4, 0)
		
	If apblnUseFDBKubun = True then
	    xSql = xSql & ",[商品情報管理区分] = ?"
	    Call xParameterList.AddNumeric(apintShohinInfoManageKubun, 1, 0)
	End If
	
	xSql = xSql & ",[登録ﾕｰｻﾞID] = CASE WHEN 登録ﾕｰｻﾞID IS NULL THEN ? ELSE 登録ﾕｰｻﾞID END "
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
	xSql = xSql & ",[登録日付] = CASE WHEN 登録ﾕｰｻﾞID IS NULL THEN ? ELSE 登録日付 END "
	Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)
	'※①企業で新規登録→②業者でFTPデータ更新をすると、[登録日付(登録ﾕｰｻﾞID)]=NULL,[修正日付(修正ﾕｰｻﾞID)]<>NULLのデータができる
	'　その場合は、[修正ﾕｰｻﾞID]と[修正日付]も更新する。(修正日付が更新されないと、企業側で承認済みと判断されることがあるため)
	xSql = xSql & ",[修正ﾕｰｻﾞID] = CASE WHEN (登録ﾕｰｻﾞID IS NOT NULL OR 修正日付 IS NOT NULL) THEN ? ELSE 修正ﾕｰｻﾞID END "
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
	xSql = xSql & ",[修正日付] = CASE WHEN (登録ﾕｰｻﾞID IS NOT NULL OR 修正日付 IS NOT NULL) THEN ? ELSE 修正日付 END "
	Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)
	
	'▼承認が不要な相場品の更新 Or 自動承認 Or 通知不要の場合
	If apintKigyoDataKoushinFlg = X_CON_KIGYO_UPDATEFLG_SOUBAHIN_APPROVED Or apblnAutoApproveFlg = True Or vblnShoninTsuchiFlg = False Then
	    xSql = xSql & ",[企業反映ﾕｰｻﾞID] = ?"
	    Call xParameterList.AddVarchar("aspit   ", 8)
	    xSql = xSql & ",[企業反映日付] = ?"
	    Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)
	End If
    xSql = xSql & ",[企業更新ﾌﾗｸﾞ] = 0"
	
	xSql = xSql & ",[業者取扱開始日] = ?"
	Call xParameterList.AddVarchar(apstrUsableDateFrom, 10)
	xSql = xSql & ",[業者取扱終了日] = ?"
	Call xParameterList.AddVarchar(apstrUsableDateTo, 10)
	
	
	xSql = xSql & " FROM [M_業者企業食材]"
	xSql = xSql & " WHERE [食材ID] = ?"
	Call xParameterList.AddNumeric(aplngShokuzaiId, 12, 0)			'食材ID:Numeric(12, 0)
	
	'*--変更が無ければ更新しない-------------------------------------------------------------------------------------
	xSql = xSql & " AND ([M_業者企業食材].[業者食材CD] <> ?"
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)
	xSql = xSql & " OR [M_業者企業食材].[企業食材CD] <> ?"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)
	xSql = xSql & " OR [M_業者企業食材].[業者食材名称] <> ?"
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiName, 50)
	xSql = xSql & " OR [M_業者企業食材].[業者食材ｶﾅ名称] <> ?"
	Call xParameterList.AddVarchar(apstrGyoshaShokuzaiKanaName, 50)

    If apintGyoshaIninFlg = 1 Or apintKigyoDataKoushinFlg = X_CON_KIGYO_UPDATEFLG_SHINKI Then  '業者委任が『不可』かつ新規食材でない場合、『企業食材名称』『企業食材ｶﾅ名称』は変更できないので、チェック対象外
	    xSql = xSql & " OR [M_業者企業食材].[企業食材名称] <> ?"
	    Call xParameterList.AddVarchar(apstrKigyoShokuzaiName, 50)
	    xSql = xSql & " OR [M_業者企業食材].[企業食材ｶﾅ名称] <> ?"
	    Call xParameterList.AddVarchar(apstrKigyoShokuzaiKanaName, 50)
    End If

	xSql = xSql & " OR [M_業者企業食材].[規格] <> ?"
	Call xParameterList.AddVarchar(apstrKikakuName, 20)
	xSql = xSql & " OR [M_業者企業食材].[規格ｶﾅ名称] <> ?"
	Call xParameterList.AddVarchar(apstrKikakuKanaName, 50)

    If apintGyoshaIninFlg = 1 Or apintKigyoDataKoushinFlg = X_CON_KIGYO_UPDATEFLG_SHINKI Then  '業者委任が『不可』かつ新規食材でない場合、『大分類CD』『中分類CD』は変更できないので、チェック対象外
	    xSql = xSql & " OR [M_業者企業食材].[大分類CD] <> ?"
	    Call xParameterList.AddNumeric(apintDaiBunruiCd, 4, 0)
	    xSql = xSql & " OR [M_業者企業食材].[中分類CD] <> ?"
	    Call xParameterList.AddNumeric(apintChuBunruiCd, 4, 0)
    End If

	
	xSql = xSql & " OR [M_業者企業食材].[業者新単価開始日] <> ?"
	Call xParameterList.AddVarchar(apstrNewTankaBeginDate, 10)
	xSql = xSql & " OR [M_業者企業食材].[業者本部旧売価] <> ?"
	Call xParameterList.AddMoney(apcurOldHonbuBaika)
	xSql = xSql & " OR [M_業者企業食材].[業者本部新売価] <> ?"
	Call xParameterList.AddMoney(apcurNewHonbuBaika)
	xSql = xSql & " OR [M_業者企業食材].[業者店舗旧売価] <> ?"
	Call xParameterList.AddMoney(apcurOldTenpoBaika)
	xSql = xSql & " OR [M_業者企業食材].[業者店舗新売価] <> ?"
	Call xParameterList.AddMoney(apcurNewTenpoBaika)
	
	xSql = xSql & " OR [M_業者企業食材].[業者店舗旧単価適用区分] <> ?"
	Call xParameterList.AddNumeric(apintOldTenpoTankaTekiyouKubun, 1, 0)
	xSql = xSql & " OR [M_業者企業食材].[業者店舗新単価適用区分] <> ?"
	Call xParameterList.AddNumeric(apintNewTenpoTankaTekiyouKubun, 1, 0)
	
	xSql = xSql & " OR [M_業者企業食材].[業者単価単位] <> ?"
	Call xParameterList.AddNumeric(apintTankaTani, 4, 0)
	xSql = xSql & " OR [M_業者企業食材].[業者発注入数] <> ?"
	Call xParameterList.AddMoney(apcurHacchuIrisu)
	xSql = xSql & " OR [M_業者企業食材].[業者発注単位] <> ?"
	Call xParameterList.AddNumeric(apintHacchuTani, 4, 0)
	xSql = xSql & " OR [M_業者企業食材].[業者消費税区分] <> ?"
	Call xParameterList.AddNumeric(apintTaxKubun, 1, 0)
	xSql = xSql & " OR [M_業者企業食材].[業者発注区分] <> ?"
	Call xParameterList.AddNumeric(apintHacchuKubun, 1, 0)
	xSql = xSql & " OR [M_業者企業食材].[業者物流区分] <> ?"
	Call xParameterList.AddNumeric(apintButsuryuKubun, 1, 0)
	xSql = xSql & " OR [M_業者企業食材].[業者小数発注] <> ?"
	Call xParameterList.AddNumeric(apintDecimalHacchu, 1, 0)
	xSql = xSql & " OR [M_業者企業食材].[業者備考] <> ?"
	Call xParameterList.AddVarchar(apstrShokuzaiBikou, 100)
	xSql = xSql & " OR [M_業者企業食材].[温度帯] <> ?"
	Call xParameterList.AddNumeric(apintTemperatureZone, 1, 0)
	
	xSql = xSql & " OR [M_業者企業食材].[諸口区分] <> ?"
	Call xParameterList.AddNumeric(apintShokuchiKubun, 1, 0)
	
	
	If apintKigyoDataKoushinFlg = X_CON_KIGYO_UPDATEFLG_SHINKI _
	  Or apintKigyoDataKoushinFlg = X_CON_KIGYO_UPDATEFLG_SOUBAHIN_APPROVED _
	  Or apblnAutoApproveFlg = True Then
	    '企業情報を更新した場合は企業情報の方も変更されたか確認
	    xSql = xSql & " OR [M_業者企業食材].[新単価開始日] <> ?"
	    Call xParameterList.AddVarchar(apstrNewTankaBeginDate, 10)
	    xSql = xSql & " OR [M_業者企業食材].[本部旧売価] <> ?"
	    Call xParameterList.AddMoney(apcurOldHonbuBaika)
	    xSql = xSql & " OR [M_業者企業食材].[本部新売価] <> ?"
	    Call xParameterList.AddMoney(apcurNewHonbuBaika)
	    xSql = xSql & " OR [M_業者企業食材].[店舗旧売価] <> ?"
	    Call xParameterList.AddMoney(apcurOldTenpoBaika)
	    xSql = xSql & " OR [M_業者企業食材].[店舗新売価] <> ?"
	    Call xParameterList.AddMoney(apcurNewTenpoBaika)
	    
	    xSql = xSql & " OR [店舗旧単価適用区分] <> ?"
	    Call xParameterList.AddNumeric(apintOldTenpoTankaTekiyouKubun, 1, 0)
	    xSql = xSql & " OR [店舗新単価適用区分] <> ?"
	    Call xParameterList.AddNumeric(apintNewTenpoTankaTekiyouKubun, 1, 0)
	
	    xSql = xSql & " OR [M_業者企業食材].[単価単位] <> ?"
	    Call xParameterList.AddNumeric(apintTankaTani, 4, 0)
	    xSql = xSql & " OR [M_業者企業食材].[発注入数] <> ?"
	    Call xParameterList.AddMoney(apcurHacchuIrisu)
	    xSql = xSql & " OR [M_業者企業食材].[発注単位] <> ?"
	    Call xParameterList.AddNumeric(apintHacchuTani, 4, 0)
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
	    
	    If apintAutoApproveKubun <> P_CON_AUTOAPPROVE_KUBUN_NONE Then
	        xSql = xSql & " OR [取扱開始日] <> ?"
	        Call xParameterList.AddVarchar(apstrUsableDateFrom, 10)
	        xSql = xSql & " OR [取扱終了日] <> ?"
	        Call xParameterList.AddVarchar(apstrUsableDateTo, 10)
	    End If
	   
	End If
	
	xSql = xSql & " OR [M_業者企業食材].[業者相場品区分] <> ?"
	If apintShokuchiKubun = P_CON_SHOKUCHI_KUBUN_SHOKUCHI Then
	    Call xParameterList.AddNumeric(P_CON_SOUBAHIN_KUBUN_SOUBAHIN, 1, 0)
	Else
	    Call xParameterList.AddNumeric(apintSoubahinKubun, 1, 0)
	    If apintKigyoDataKoushinFlg = 0 Then
	        xSql = xSql & " OR [M_業者企業食材].[相場品区分] <> ?" 
	        Call xParameterList.AddNumeric(apintSoubahinKubun, 1, 0)
	    End If
	End If
	
	xSql = xSql & " OR [M_業者企業食材].[配送ﾊﾟﾀｰﾝCD] <> ?"
	Call xParameterList.AddNumeric(apintHaisouPatternCd, 4, 0)
	
	If apblnUseFDBKubun = True then
	    xSql = xSql & " OR [M_業者企業食材].[商品情報管理区分] <> ?"
	    Call xParameterList.AddNumeric(apintShohinInfoManageKubun, 1, 0)
	End If
	
	xSql = xSql & " OR [M_業者企業食材].[業者取扱開始日] <> ?"
	Call xParameterList.AddVarchar(apstrUsableDateFrom, 10)
	xSql = xSql & " OR [M_業者企業食材].[業者取扱終了日] <> ?"
	Call xParameterList.AddVarchar(apstrUsableDateTo, 10)
	xSql = xSql & " OR [M_業者企業食材].[企業更新ﾌﾗｸﾞ] = 1"
	
	'--M_業者企業食材_単価の変更チェック
	If apblnEnableTanka_2 Then
		xSql = xSql & " OR NOT EXISTS "
		xSql = xSql & "(SELECT *"
		xSql = xSql & " FROM [M_業者企業食材_単価] WITH(NOLOCK)"
		xSql = xSql & " WHERE [M_業者企業食材_単価].[食材ID] = [M_業者企業食材].[食材ID]"
		xSql = xSql & " AND [M_業者企業食材_単価].[食材ID枝番] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者本部旧売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者店舗旧売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者店舗旧単価適用区分] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者新単価開始日] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者本部新売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者店舗新売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者店舗新単価適用区分] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者発注単位] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者発注入数] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者前回本部旧売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者前回店舗旧売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者前回新単価開始日] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者前回本部新売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者前回店舗新売価] = ?"
		xSql = xSql & ")"
		Call xParameterList.AddNumeric(2, 1, 0)									'食材ID枝番, numeric(1,0)
		Call xParameterList.AddMoney(apcurOldHonbuBaika_2)						'本部旧売価, money
		Call xParameterList.AddMoney(apcurOldTenpoBaika_2)						'店舗旧売価, money
		Call xParameterList.AddNumeric(apintOldTenpoTankaTekiyouKubun_2, 1, 0)	'店舗旧単価適用区分, numeric(1,0)
		Call xParameterList.AddVarchar(apstrNewTankaBeginDate, 10)			    '新単価開始日, varchar(10)
		Call xParameterList.AddMoney(apcurNewHonbuBaika_2)						'本部新売価, money
		Call xParameterList.AddMoney(apcurNewTenpoBaika_2)						'店舗新売価, money
		Call xParameterList.AddNumeric(apintNewTenpoTankaTekiyouKubun_2, 1, 0)	'店舗新単価適用区分, numeric(1,0)
		Call xParameterList.AddNumeric(apintHacchuTani_2, 4, 0)					'発注単位, numeric(4,0)
		Call xParameterList.AddMoney(apcurHacchuIrisu_2)						'発注入数, money
		Call xParameterList.AddMoney(apcurPrevOldHonbuBaika_2)					'前回本部旧売価, money
		Call xParameterList.AddMoney(apcurPrevOldTenpoBaika_2)					'前回店舗旧売価, money
		Call xParameterList.AddVarchar(apstrPrevNewTankaBeginDate, 10)		    '前回新単価開始日, varchar(10)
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
		xSql = xSql & " AND [M_業者企業食材_単価].[業者本部旧売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者店舗旧売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者店舗旧単価適用区分] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者新単価開始日] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者本部新売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者店舗新売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者店舗新単価適用区分] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者発注単位] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者発注入数] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者前回本部旧売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者前回店舗旧売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者前回新単価開始日] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者前回本部新売価] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[業者前回店舗新売価] = ?"
		xSql = xSql & ")"
		Call xParameterList.AddNumeric(3, 1, 0)									'食材ID枝番, numeric(1,0)
		Call xParameterList.AddMoney(apcurOldHonbuBaika_3)						'本部旧売価, money
		Call xParameterList.AddMoney(apcurOldTenpoBaika_3)						'店舗旧売価, money
		Call xParameterList.AddNumeric(apintOldTenpoTankaTekiyouKubun_3, 1, 0)	'店舗旧単価適用区分, numeric(1,0)
		Call xParameterList.AddVarchar(apstrNewTankaBeginDate, 10)			    '新単価開始日, varchar(10)
		Call xParameterList.AddMoney(apcurNewHonbuBaika_3)						'本部新売価, money
		Call xParameterList.AddMoney(apcurNewTenpoBaika_3)						'店舗新売価, money
		Call xParameterList.AddNumeric(apintNewTenpoTankaTekiyouKubun_3, 1, 0)	'店舗新単価適用区分, numeric(1,0)
		Call xParameterList.AddNumeric(apintHacchuTani_3, 4, 0)					'発注単位, numeric(4,0)
		Call xParameterList.AddMoney(apcurHacchuIrisu_3)						'発注入数, money
		Call xParameterList.AddMoney(apcurPrevOldHonbuBaika_3)					'前回本部旧売価, money
		Call xParameterList.AddMoney(apcurPrevOldTenpoBaika_3)					'前回店舗旧売価, money
		Call xParameterList.AddVarchar(apstrPrevNewTankaBeginDate, 10)		    '前回新単価開始日, varchar(10)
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
	'--M_仕入先追加配送パターンの変更チェック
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
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdate_GyoshaKigyoShokuzaiMaster(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	'データ更新ﾌﾗｸﾞの設定
	If xRcdCount = 0 Then
	    rblnIsUpdateFlg = False
	Else
	    rblnIsUpdateFlg = True
	End If
	
	afUpdate_GyoshaKigyoShokuzaiMaster = True
	
End Function

Function afDelete_GyoshaKigyoShokuzaiMaster()
'************************************************************************
'*  関数名      : Function afDelete_GyoshaKigyoShokuzaiMaster
'*  機能概要    : M_業者企業食材の削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDelete_GyoshaKigyoShokuzaiMaster = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE [M_業者企業食材]"
	xSql = xSql & " WHERE [食材ID] = ?"
	Call xParameterList.AddNumeric(aplngShokuzaiId, 12, 0)			'食材ID:Numeric(12, 0)
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDelete_GyoshaKigyoShokuzaiMaster(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDelete_GyoshaKigyoShokuzaiMaster = True
	
End Function

Function afInsert_GyoshaKigyoShokuzai_Tanka_Seq(ByVal vSeqNo)
'************************************************************************
'*  関数名      : Function afInsert_GyoshaKigyoShokuzai_Tanka_Seq
'*  機能概要    : M_業者企業食材_単価の登録
'*  引数        : ByVal vSeqNo : 枝番（2 or 3）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xIdx
	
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
	'--業者単価関連項目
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
	'--企業単価関連項目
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
	'--業者単価関連項目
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
	'--企業単価関連項目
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
	
	
	For xIdx = 0 To 1
		Select Case vSeqNo
		Case 2
			Call xParameterList.AddMoney(apcurOldHonbuBaika_2)						'本部旧売価, money
			Call xParameterList.AddMoney(apcurOldTenpoBaika_2)						'店舗旧売価, money
			Call xParameterList.AddNumeric(apintOldTenpoTankaTekiyouKubun_2, 1, 0)	'店舗旧単価適用区分, numeric(1,0)
			Call xParameterList.AddVarchar(apstrNewTankaBeginDate, 10)		    	'新単価開始日, varchar(10)
			Call xParameterList.AddMoney(apcurNewHonbuBaika_2)						'本部新売価, money
			Call xParameterList.AddMoney(apcurNewTenpoBaika_2)						'店舗新売価, money
			Call xParameterList.AddNumeric(apintNewTenpoTankaTekiyouKubun_2, 1, 0)	'店舗新単価適用区分, numeric(1,0)
			Call xParameterList.AddNumeric(apintHacchuTani_2, 4, 0)					'発注単位, numeric(4,0)
			Call xParameterList.AddMoney(apcurHacchuIrisu_2)						'発注入数, money
			Call xParameterList.AddVarchar(apstrShokuzaiBikou_2, 100)				'備考, varchar(100)
			Call xParameterList.AddMoney(apcurPrevOldHonbuBaika_2)					'前回本部旧売価, money
			Call xParameterList.AddMoney(apcurPrevOldTenpoBaika_2)					'前回店舗旧売価, money
			Call xParameterList.AddVarchar(apstrPrevNewTankaBeginDate, 10)		    '前回新単価開始日, varchar(10)
			Call xParameterList.AddMoney(apcurPrevNewHonbuBaika_2)					'前回本部新売価, money
			Call xParameterList.AddMoney(apcurPrevNewTenpoBaika_2)					'前回店舗新売価, money
		Case 3
			Call xParameterList.AddMoney(apcurOldHonbuBaika_3)						'本部旧売価, money
			Call xParameterList.AddMoney(apcurOldTenpoBaika_3)						'店舗旧売価, money
			Call xParameterList.AddNumeric(apintOldTenpoTankaTekiyouKubun_3, 1, 0)	'店舗旧単価適用区分, numeric(1,0)
			Call xParameterList.AddVarchar(apstrNewTankaBeginDate, 10)			    '新単価開始日, varchar(10)
			Call xParameterList.AddMoney(apcurNewHonbuBaika_3)						'本部新売価, money
			Call xParameterList.AddMoney(apcurNewTenpoBaika_3)						'店舗新売価, money
			Call xParameterList.AddNumeric(apintNewTenpoTankaTekiyouKubun_3, 1, 0)	'店舗新単価適用区分, numeric(1,0)
			Call xParameterList.AddNumeric(apintHacchuTani_3, 4, 0)					'発注単位, numeric(4,0)
			Call xParameterList.AddMoney(apcurHacchuIrisu_3)						'発注入数, money
			Call xParameterList.AddVarchar(apstrShokuzaiBikou_3, 100)				'備考, varchar(100)
			Call xParameterList.AddMoney(apcurPrevOldHonbuBaika_3)					'前回本部旧売価, money
			Call xParameterList.AddMoney(apcurPrevOldTenpoBaika_3)					'前回店舗旧売価, money
			Call xParameterList.AddVarchar(apstrPrevNewTankaBeginDate, 10)		    '前回新単価開始日, varchar(10)
			Call xParameterList.AddMoney(apcurPrevNewHonbuBaika_3)					'前回本部新売価, money
			Call xParameterList.AddMoney(apcurPrevNewTenpoBaika_3)					'前回店舗新売価, money
		End Select
	Next
	xSql = xSql & " FROM [M_業者企業食材]"
	xSql = xSql & " WHERE [食材ID] = ?"
	Call xParameterList.AddNumeric(aplngShokuzaiId, 8, 0)			'食材ID, numeric(8,0)
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsert_GyoshaKigyoShokuzai_Tanka_Seq(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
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
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xIdx
	Dim xintKigyoUpdFlg    '企業データの上書きをするか否か
	
	xintKigyoUpdFlg = 0
	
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
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "afUpdate_GyoshaKigyoShokuzai_Tanka_Seq(result_message_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
	    Set xParameterList = Nothing
		If Not(afInsert_GyoshaKigyoShokuzai_Tanka_Seq(vSeqNo)) Then
			Exit Function
		End If
	Case SQL_SUCCESS
		xParameterList.Clear()
		xSql = ""
		xSql = xSql & "UPDATE [M_業者企業食材_単価] SET"
		xSql = xSql & " [規格] = [M_業者企業食材].[規格]"
		xSql = xSql & ",[規格ｶﾅ名称] = [M_業者企業食材].[規格ｶﾅ名称]"
		xSql = xSql & ",[取扱開始日] = [M_業者企業食材].[取扱開始日]"
		xSql = xSql & ",[取扱終了日] = [M_業者企業食材].[取扱終了日]"
		
		xSql = xSql & ",[業者取扱開始日] = [M_業者企業食材].[業者取扱開始日]"
		xSql = xSql & ",[業者取扱終了日] = [M_業者企業食材].[業者取扱終了日]"
		
		xSql = xSql & ",[業者本部旧売価] = ?"
		xSql = xSql & ",[業者店舗旧売価] = ?"
		xSql = xSql & ",[業者店舗旧単価適用区分] = ?"
		xSql = xSql & ",[業者新単価開始日] = ?"
		xSql = xSql & ",[業者本部新売価] = ?"
		xSql = xSql & ",[業者店舗新売価] = ?"
		xSql = xSql & ",[業者店舗新単価適用区分] = ?"
		
		xSql = xSql & ",[業者前回本部旧売価] = ?"
		xSql = xSql & ",[業者前回店舗旧売価] = ?"
		xSql = xSql & ",[業者前回新単価開始日] = ?"
		xSql = xSql & ",[業者前回本部新売価] = ?"
		xSql = xSql & ",[業者前回店舗新売価] = ?"
		
		xSql = xSql & ",[業者発注入数] = ?"
		xSql = xSql & ",[業者発注単位] = ?"
		xSql = xSql & ",[業者備考] = ?"
		
		'▼新規食材 Or 承認が不要な相場品の更新 Or 自動承認 の場合
	    If apintKigyoDataKoushinFlg = X_CON_KIGYO_UPDATEFLG_SHINKI _
	       Or apintKigyoDataKoushinFlg = X_CON_KIGYO_UPDATEFLG_SOUBAHIN_APPROVED _
	       Or apblnAutoApproveFlg = True Then
	        '--企業情報の更新
	        xintKigyoUpdFlg = 1
		
		    xSql = xSql & ",[本部旧売価] = ?"
		    xSql = xSql & ",[店舗旧売価] = ?"
		    xSql = xSql & ",[店舗旧単価適用区分] = ?"
		    xSql = xSql & ",[新単価開始日] = ?"
		    xSql = xSql & ",[本部新売価] = ?"
		    xSql = xSql & ",[店舗新売価] = ?"
		    xSql = xSql & ",[店舗新単価適用区分] = ?"
		    
		    xSql = xSql & ",[前回本部旧売価] = ?"
		    xSql = xSql & ",[前回店舗旧売価] = ?"
		    xSql = xSql & ",[前回新単価開始日] = ?"
		    xSql = xSql & ",[前回本部新売価] = ?"
		    xSql = xSql & ",[前回店舗新売価] = ?"
		    
		    xSql = xSql & ",[発注入数] = ?"
		    xSql = xSql & ",[発注単位] = ?"
		    xSql = xSql & ",[備考] = ?"
		
		End If
		
		For xIdx = 0 To xintKigyoUpdFlg
			Select Case vSeqNo
			Case 2
				Call xParameterList.AddMoney(apcurOldHonbuBaika_2)						'本部旧売価, money
				Call xParameterList.AddMoney(apcurOldTenpoBaika_2)						'店舗旧売価, money
				Call xParameterList.AddNumeric(apintOldTenpoTankaTekiyouKubun_2, 1, 0)	'店舗旧単価適用区分, numeric(1,0)
				Call xParameterList.AddVarchar(apstrNewTankaBeginDate, 10)			    '新単価開始日, varchar(10)
				Call xParameterList.AddMoney(apcurNewHonbuBaika_2)						'本部新売価, money
				Call xParameterList.AddMoney(apcurNewTenpoBaika_2)						'店舗新売価, money
				Call xParameterList.AddNumeric(apintNewTenpoTankaTekiyouKubun_2, 1, 0)	'店舗新単価適用区分, numeric(1,0)
				   
				Call xParameterList.AddMoney(apcurPrevOldHonbuBaika_2)					'前回本部旧売価, money
				Call xParameterList.AddMoney(apcurPrevOldTenpoBaika_2)					'前回店舗旧売価, money
				Call xParameterList.AddVarchar(apstrPrevNewTankaBeginDate, 10)		    '前回新単価開始日, varchar(10)
				Call xParameterList.AddMoney(apcurPrevNewHonbuBaika_2)					'前回本部新売価, money
				Call xParameterList.AddMoney(apcurPrevNewTenpoBaika_2)					'前回店舗新売価, money
				
				Call xParameterList.AddMoney(apcurHacchuIrisu_2)						'発注入数, money
				Call xParameterList.AddNumeric(apintHacchuTani_2, 4, 0)					'発注単位, numeric(4,0)
				Call xParameterList.AddVarchar(apstrShokuzaiBikou_2, 100)				'備考, varchar(100)
			Case 3
				Call xParameterList.AddMoney(apcurOldHonbuBaika_3)						'本部旧売価, money
				Call xParameterList.AddMoney(apcurOldTenpoBaika_3)						'店舗旧売価, money
				Call xParameterList.AddNumeric(apintOldTenpoTankaTekiyouKubun_3, 1, 0)	'店舗旧単価適用区分, numeric(1,0)
				Call xParameterList.AddVarchar(apstrNewTankaBeginDate, 10)			    '新単価開始日, varchar(10)
				Call xParameterList.AddMoney(apcurNewHonbuBaika_3)						'本部新売価, money
				Call xParameterList.AddMoney(apcurNewTenpoBaika_3)						'店舗新売価, money
				Call xParameterList.AddNumeric(apintNewTenpoTankaTekiyouKubun_3, 1, 0)	'店舗新単価適用区分, numeric(1,0)
				
				Call xParameterList.AddMoney(apcurPrevOldHonbuBaika_3)					'前回本部旧売価, money
				Call xParameterList.AddMoney(apcurPrevOldTenpoBaika_3)					'前回店舗旧売価, money
				Call xParameterList.AddVarchar(apstrPrevNewTankaBeginDate, 10)		    '前回新単価開始日, varchar(10)
				Call xParameterList.AddMoney(apcurPrevNewHonbuBaika_3)					'前回本部新売価, money
				Call xParameterList.AddMoney(apcurPrevNewTenpoBaika_3)					'前回店舗新売価, money
				
				Call xParameterList.AddMoney(apcurHacchuIrisu_3)						'発注入数, money
				Call xParameterList.AddNumeric(apintHacchuTani_3, 4, 0)					'発注単位, numeric(4,0)
				Call xParameterList.AddVarchar(apstrShokuzaiBikou_3, 100)				'備考, varchar(100)
			End Select
		Next
		
		xSql = xSql & " FROM [M_業者企業食材]"
		xSql = xSql & " WHERE [M_業者企業食材_単価].[食材ID] = ?"
		xSql = xSql & " AND [M_業者企業食材_単価].[食材ID枝番] = ?"
		xSql = xSql & " AND [M_業者企業食材].[食材ID] = [M_業者企業食材_単価].[食材ID]"
		
		Call xParameterList.AddNumeric(aplngShokuzaiId, 8, 0)		'食材ID, numeric(8,0)
		Call xParameterList.AddNumeric(vSeqNo, 1, 0)				'食材ID枝番, numeric(1,0)
		
		'UPDATE実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdate_GyoshaKigyoShokuzai_Tanka_Seq(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
		
	End Select
	
	Set xParameterList = Nothing
	
	afUpdate_GyoshaKigyoShokuzai_Tanka_Seq = True
	
End Function

Function afDelete_OptionalShiiresakiHaisouPattern()
'************************************************************************
'*  関数名      : Function afDelete_OptionalShiiresakiHaisouPattern
'*  機能概要    : M_仕入先追加配送ﾊﾟﾀｰﾝの削除処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDelete_OptionalShiiresakiHaisouPattern = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE [M_仕入先追加配送ﾊﾟﾀｰﾝ]"
	xSql = xSql & " WHERE [食材ID] = ?"
	Call xParameterList.AddNumeric(aplngShokuzaiId, 12, 0)			'食材ID:Numeric(12, 0)
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDelete_OptionalShiiresakiHaisouPattern(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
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
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	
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
		Call xParameterList.AddNumeric(aplngShokuzaiId, 12, 0)		    '食材ID:Numeric(12, 0)
		xSql = xSql & ",?"
		Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)	    '配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
		xSql = xSql & ",?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
		xSql = xSql & ",?"
		Call xParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)	    '業者食材CD:Varchar(13)
		xSql = xSql & ",?"
		Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)		        '企業CD:Numeric(8, 0)
		xSql = xSql & ",?"
		Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)	    '企業食材CD:Varchar(13)
		xSql = xSql & ",?"
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)			    'ﾕｰｻﾞID:Varchar(8)
		xSql = xSql & ",?"
		Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)	    '更新日付:Varchar(19)
		xSql = xSql & ")"
		
		'INSERT実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsert_OptionalShiiresakiHaisouPattern(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
	Next
	Set xParameterList = Nothing
	
	afInsert_OptionalShiiresakiHaisouPattern = True
	
End Function

Function afExecute_PMGyoshaKigyoShokuzai_ShoninHistory_Update(ByVal vblnShoninTsuchiFlg)
'************************************************************************
'*  関数名      : Function afExecute_PMGyoshaKigyoShokuzai_ShoninHistory_Update
'*  機能概要    : ストアドプロシージャ「PM_業者企業食材_承認履歴_登録更新」の実行
'*  引数        : ByVal vblnShoninTsuchiFlg : 承認通知ﾌﾗｸﾞ(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
Dim xintActionType  '(1:業者の登録・更新(自動承認なし) 2:業者の登録・更新(自動承認) 3:業者の確認処理)
Dim xCommand
Dim xErrorCd
	
	
	afExecute_PMGyoshaKigyoShokuzai_ShoninHistory_Update = False
	
	If apblnAutoApproveFlg = True Or apintKigyoDataKoushinFlg = X_CON_KIGYO_UPDATEFLG_SOUBAHIN_APPROVED Then
	    xintActionType = 2
	Else
	    xintActionType = cfIIF(vblnShoninTsuchiFlg,1,2)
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
		.CommandText = "PM_業者企業食材_承認履歴_登録更新"
		
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("R_value", 3, 4)									'実行結果
		.Parameters.Append .CreateParameter("intActionType", 3, 1, 4, xintActionType)			'処理タイプ
		.Parameters.Append .CreateParameter("numShokuzaiId", 3, 1, 12, aplngShokuzaiId)			'食材ID
		.Parameters.Append .CreateParameter("varProgramId", 200, 1, 8, SESSION("PROCID"))		'プログラムID
		.Parameters.Append .CreateParameter("varUserId", 200, 1, 8, apstrLogonUserId)			'ユーザID
		.Parameters.Append .CreateParameter("varUpdateDate", 200, 1, 19, apstrCurrentDateTime)	'更新日時
		If apblnConst_DebugMode Then		
            Call csOutputLogTxt(0, "afExecute_PMGyoshaKigyoShokuzai_ShoninHistory_Update(result_message_vbs.asp):【PM_業者企業食材_承認履歴_登録更新】intActionType=" & xintActionType & ",numShokuzaiId=" & aplngShokuzaiId, "Debug", apstrLogName)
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
			Call csOutputLogTxt(Err.Number, "afExecute_PMGyoshaKigyoShokuzai_ShoninHistory_Update(result_message_vbs.asp):" & xErrorCd & ":" & Err.Description, "Error", apstrLogName)
			Set xCommand = Nothing
			Exit Function
		End If
		
	End With
	
	Set xCommand = Nothing
	
	afExecute_PMGyoshaKigyoShokuzai_ShoninHistory_Update = True
	
End Function

Function afDelete_GyoshaKigyoShokuzai_Tanka_Seq(ByVal vSeqNo)
'************************************************************************
'*  関数名      : Function afDelete_GyoshaKigyoShokuzai_Tanka_Seq
'*  機能概要    : M_業者企業食材_単価の削除
'*  引数        : ByVal vSeqNo : 枝番（2 or 3）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xIdx
	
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
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDelete_GyoshaKigyoShokuzai_Tanka_Seq(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDelete_GyoshaKigyoShokuzai_Tanka_Seq = True
	
End Function

Function afGet_KigyoDataKoushinFlg(ByRef rintFlg)
'************************************************************************
'*  関数名　　: function afGet_KigyoDataKoushinFlg() 
'*  機能概要　: 企業データ更新ﾌﾗｸﾞの取得(承認済みで相場品=2かどうか)
'*  引数　　　: ByRef rintFlg : 企業データ更新ﾌﾗｸﾞ(OUT)
'*  戻り値　　: 無し
'*  備考　　　: gmf210のafChkSyonin()を基に作成
'*  更新履歴  : Rev 13.12.24  新規作成 by 森川
'*            : Rev 14.12.3   企業更新ﾌﾗｸﾞの判定を追加 by 福岡
'*  		  : Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
    '■定数宣言（取得データのインデックス）
    Const X_CON_COL_SOUBAHINKUBUN                   = 0     '相場品区分
    Const X_CON_COL_GYOSHA_SOUBAHINKUBUN            = 1     '業者相場品区分
    Const X_CON_COL_KIGYOHANEIDATE                  = 2     '企業反映日付
    Const X_CON_COL_CURRENT_HANSEIHINKUBUN          = 3     '半製品区分（現食材）
    Const X_CON_COL_CURRENT_KIGYOSHOKUZAINAME       = 4     '企業食材名称（現食材）
    Const X_CON_COL_CURRENT_DAIBUNRUICD             = 5     '大分類CD（現食材）
    Const X_CON_COL_CURRENT_KIGYOSHOKUZAIKANANAME   = 6     '企業食材ｶﾅ名称（現食材）
    Const X_CON_COL_CURRENT_CHUBUNRUICD             = 7     '中分類CD（現食材）
    Const X_CON_COL_KIGYO_KIGYOCD                   = 8     '企業食材企業CD
    Const X_CON_COL_CHIKU_KIGYOCD                   = 9     '地区企業CD
    Const X_CON_COL_TENPO_KIGYOCD                   = 10    '店舗企業CD
    Const X_CON_COL_GYOSHA_KIGYOSHOKUZAINAME        = 11    'G_企業食材名称
    Const X_CON_COL_GYOSHA_KIGYOSHOKUZAIKANANAME    = 12    'G_企業食材ｶﾅ名称
    Const X_CON_COL_GYOSHA_USABLEDATE_FROM          = 13    '業者取扱開始日
    Const X_CON_COL_GYOSHA_USABLEDATE_TO            = 14    '業者取扱終了日
    Const X_CON_COL_GYOSHA_DAIBUNRUICD              = 15    'G_大分類CD
    Const X_CON_COL_GYOSHA_CHUBUNRUICD              = 16    'G_中分類CD
    Const X_CON_COL_COMPAREDATE                     = 17    '比較対象日付
    Const X_CON_COL_KIGYO_UPD_FLG                   = 18    '企業更新ﾌﾗｸﾞ
     
    '■変数宣言
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()


	afGet_KigyoDataKoushinFlg = false
	
	Set xParameterList = New ParameterList


    xSql = "SELECT"
    xSql = xSql & " [相場品区分]"
    xSql = xSql & ",[業者相場品区分]"
    xSql = xSql & ",[企業反映日付]"
    xSql = xSql & ",現食材.半製品区分"
    xSql = xSql & ",現食材.企業食材名称"
    xSql = xSql & ",現食材.大分類CD"
    xSql = xSql & ",現食材.企業食材ｶﾅ名称"
    xSql = xSql & ",現食材.中分類CD"
    xSql = xSql & ",企業食材.企業CD as 企業食材企業CD"
    xSql = xSql & ",現地区食材.企業CD as 地区企業CD"
    xSql = xSql & ",現店舗食材.企業CD as 店舗企業CD"
    xSql = xSql & ",CASE WHEN [業者委任ﾌﾗｸﾞ]=0 THEN 現食材.企業食材名称 ELSE ? END AS G_企業食材名称"
    Call xParameterList.AddVarchar(apstrKigyoShokuzaiName, 50)
    xSql = xSql & ",CASE WHEN [業者委任ﾌﾗｸﾞ]=0 THEN 現食材.企業食材ｶﾅ名称 ELSE ? END AS G_企業食材ｶﾅ名称"
    Call xParameterList.AddVarchar(apstrKigyoShokuzaiKanaName, 50)
    xSql = xSql & ",[業者取扱開始日]"
    xSql = xSql & ",[業者取扱終了日]"
    xSql = xSql & ",CASE WHEN [業者委任ﾌﾗｸﾞ]=0 THEN 現食材.大分類CD ELSE ? END AS G_大分類CD"
    Call xParameterList.AddNumeric(apintDaiBunruiCd, 4, 0)
    xSql = xSql & ",CASE WHEN [業者委任ﾌﾗｸﾞ]=0 THEN 現食材.中分類CD ELSE ? END AS G_中分類CD"
    Call xParameterList.AddNumeric(apintChuBunruiCd, 4, 0)
    xSql = xSql & ", CASE WHEN [修正日付] is not null THEN [修正日付] ELSE (CASE WHEN [登録日付] is not null THEN [登録日付] ELSE ? END) END AS 比較対象日付 "
    Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)
    xSql = xSql & ",[企業更新ﾌﾗｸﾞ]"
    
    xSql = xSql & " FROM [M_業者企業食材]"
    
    xSql = xSql & " LEFT JOIN [M_企業食材] AS 現食材"
    xSql = xSql & " ON 現食材.企業CD = M_業者企業食材.企業CD"
    xSql = xSql & " AND 現食材.企業食材CD = M_業者企業食材.企業食材CD"
    
    xSql = xSql & " LEFT JOIN [M_企業食材] AS 企業食材"
    xSql = xSql & " ON 企業食材.新食材ID = M_業者企業食材.食材ID"
    xSql = xSql & " OR 企業食材.旧食材ID = M_業者企業食材.食材ID"
    
    xSql = xSql & " LEFT JOIN [M_食材地区単価] AS 現地区食材"
    xSql = xSql & " ON 現地区食材.新食材ID = M_業者企業食材.食材ID"
    xSql = xSql & " OR 現地区食材.旧食材ID = M_業者企業食材.食材ID"
    
    xSql = xSql & " LEFT JOIN [M_食材店舗単価] AS 現店舗食材"
    xSql = xSql & " ON 現店舗食材.新食材ID = M_業者企業食材.食材ID"
    xSql = xSql & " OR 現店舗食材.旧食材ID = M_業者企業食材.食材ID"
    
    xSql = xSql & " LEFT JOIN M_企業仕入先"        '▼※[VM_企業仕入先]から[M_企業仕入先]に変更
    xSql = xSql & " ON M_企業仕入先.企業CD = M_業者企業食材.企業CD"
    xSql = xSql & " AND M_企業仕入先.仕入先CD = M_業者企業食材.業者CD"
	
	xSql = xSql & " WHERE [食材ID] = ? "
	Call xParameterList.AddNumeric(aplngShokuzaiId, 12, 0)			'食材ID:Numeric(12, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGet_KigyoDataKoushinFlg(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    Set xParameterList = Nothing
	    Exit Function
	Case SQL_DATA_NONE
		rintFlg = X_CON_KIGYO_UPDATEFLG_SHINKI
		Set xParameterList = Nothing
		afGet_KigyoDataKoushinFlg = True
	    Exit Function
	Case Else
		If (cfTryCStr(xTempTbl(X_CON_COL_KIGYOHANEIDATE,0)) = "" _
			or (isnull(xTempTbl(X_CON_COL_KIGYO_KIGYOCD,0)) and isnull(xTempTbl(X_CON_COL_CHIKU_KIGYOCD,0)) and isnull(xTempTbl(X_CON_COL_TENPO_KIGYOCD,0)))) then
			rintFlg = X_CON_KIGYO_UPDATEFLG_SHINKI
		Else
		    If apRegistRule.intSoubahinBaikaChangeShoninTsuchi = P_CON_SHOKUZAI_REGIST_RULE_SETTEI_EXIST Then
		    '食材登録ルールで相場品の売価変更通知ありの場合
		        rintFlg = X_CON_KIGYO_UPDATEFLG_SOUBAHIN_UNAPPROVED
			ElseIf cfTryCLng(xTempTbl(X_CON_COL_SOUBAHINKUBUN,0), P_CON_SOUBAHIN_KUBUN_NORMAL) = P_CON_SOUBAHIN_KUBUN_SOUBAHIN and apintSoubahinKubun = P_CON_SOUBAHIN_KUBUN_SOUBAHIN then
				If isnull(xTempTbl(X_CON_COL_KIGYO_KIGYOCD,0)) then
					rintFlg = X_CON_KIGYO_UPDATEFLG_SOUBAHIN_APPROVED
				Else
            	    '相場品 かつ 承認が必要な項目の変更なし かつ (登録日付 or 修正日付) <= 企業反映日付 かつ企業更新ﾌﾗｸﾞ=0
					if cfTryCLng(xTempTbl(X_CON_COL_CURRENT_DAIBUNRUICD,0),0) = cfTryCLng(xTempTbl(X_CON_COL_GYOSHA_DAIBUNRUICD,0),0) _
					   and cfTryCLng(xTempTbl(X_CON_COL_CURRENT_CHUBUNRUICD,0),0) = cfTryCLng(xTempTbl(X_CON_COL_GYOSHA_CHUBUNRUICD,0),0) _
					   and cfTryCStr(xTempTbl(X_CON_COL_CURRENT_KIGYOSHOKUZAIKANANAME,0)) = cfTryCStr(xTempTbl(X_CON_COL_GYOSHA_KIGYOSHOKUZAIKANANAME,0)) _
					   and cfTryCStr(xTempTbl(X_CON_COL_CURRENT_KIGYOSHOKUZAINAME,0)) = cfTryCStr(xTempTbl(X_CON_COL_GYOSHA_KIGYOSHOKUZAINAME,0)) _
					   and cfTryCStr(xTempTbl(X_CON_COL_GYOSHA_USABLEDATE_FROM,0)) = apstrUsableDateFrom _
					   and cfTryCStr(xTempTbl(X_CON_COL_GYOSHA_USABLEDATE_TO,0)) = apstrUsableDateTo _
					   and (cfTryCStr(xTempTbl(X_CON_COL_COMPAREDATE,0)) <= cfTryCStr(xTempTbl(X_CON_COL_KIGYOHANEIDATE,0))) _
					   and cfTryCLng(xTempTbl(X_CON_COL_KIGYO_UPD_FLG,0),0) = P_CON_KIGYO_UPD_FLG_FALSE then					
						rintFlg = X_CON_KIGYO_UPDATEFLG_SOUBAHIN_APPROVED
					else
						rintFlg = X_CON_KIGYO_UPDATEFLG_SOUBAHIN_UNAPPROVED
					end if
				End if
			Else
				rintFlg = X_CON_KIGYO_UPDATEFLG_NOT_SOUBAHIN
			End if
		End if
	End Select


    Set xParameterList = Nothing
		
	afGet_KigyoDataKoushinFlg = True
		
End Function

'自動承認時使用関数

Function afInsert_KigyoShokuzai()
'************************************************************************
'*  関数名      : Function afInsert_KigyoShokuzai
'*  機能概要    : M_企業食材の登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴  : Rev 13.12.24  新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afInsert_KigyoShokuzai = False
	
	Set xParameterList = New ParameterList
	
	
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
	xSql = xSql & ",[振替単価適用区分]"
	xSql = xSql & ",[振替単価]"
	xSql = xSql & ",[新振替単価適用区分]"
	xSql = xSql & ",[新振替単価]"
	xSql = xSql & ",[半製品原価]"
	xSql = xSql & ",[本部配送ﾊﾟﾀｰﾝCD]"
	xSql = xSql & ",[商品区分]"
	xSql = xSql & ",[自社管理項目]"
	xSql = xSql & ",[ロス管理対象区分]"
	xSql = xSql & ",[新半製品開始日]"
	xSql = xSql & ",[新半製品原価]"
	xSql = xSql & ",[食材親CD]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ")"
	xSql = xSql & " VALUES "
	xSql = xSql & "(?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)					    '企業CD:Numeric(8, 0)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)				'企業食材CD:Varchar(13)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiName, 50)				'企業食材名称:Varchar(50)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiKanaName, 50)			'企業食材ｶﾅ名称:Varchar(50)
	xSql = xSql & ",0"                                                      '半製品区分
	xSql = xSql & ",'9999/99/99'"                                           '新仕入先開始日:Varchar(10)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(aplngShokuzaiId, 13, 0)					'旧食材ID:Numeric(13,0)
	xSql = xSql & ",0"                                                      '新食材ID
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(apintDaiBunruiCd, 4, 0)					'大分類CD:Numeric(4,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(apintChuBunruiCd, 4, 0)					'中分類CD:Numeric(4,0)
	xSql = xSql & ",0"                                                      '配送区分
	xSql = xSql & ",0"                                                      '配送部門CD
	xSql = xSql & ",12"                                                     '調理単位CD
	xSql = xSql & ",1"                                                      '調理倍率
	xSql = xSql & ",0"                                                      '廃棄率
	xSql = xSql & ",0"                                                      '仕入区分
	xSql = xSql & ",0"                                                      '経費区分
	xSql = xSql & ",0"                                                      '棚番CD
	xSql = xSql & ",0"                                                      '本部在庫単位
	xSql = xSql & ",0"                                                      '本部発注単位
	xSql = xSql & ",1"                                                      '本部入数
	xSql = xSql & ",'9999/99/99'"                                           '新振替単価開始日:Varchar(10)
	xSql = xSql & ",2"                                                      '振替単価適用区分
	xSql = xSql & ",0"                                                      '振替単価
	xSql = xSql & ",2"                                                      '新振替単価適用区分
	xSql = xSql & ",0"                                                      '新振替単価
	xSql = xSql & ",0"                                                      '半製品原価
	xSql = xSql & ",0"                                                      '本部配送ﾊﾟﾀｰﾝCD
	xSql = xSql & ",'1'"                                                    '商品区分
	xSql = xSql & ",''"                                                     '自社管理項目
	xSql = xSql & ",'1'"                                                    'ロス管理対象区分
	xSql = xSql & ",'9999/99/99'"                                           '新半製品開始日:Varchar(10)
	xSql = xSql & ",0"                                                      '新半製品原価
	xSql = xSql & ",''"                                                     '食材親CD
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)						'ﾕｰｻﾞID:Varchar(8)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)				'更新日付:Varchar(19)
	xSql = xSql & ")"
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsert_KigyoShokuzai(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsert_KigyoShokuzai = True
	
End Function

Function afUpdate_KigyoShokuzai()
'************************************************************************
'*  関数名      : Function afUpdate_KigyoShokuzai
'*  機能概要    : M_企業食材の更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴  : Rev 13.12.24  新規作成 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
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
	xSql = xSql & ",[ﾕｰｻﾞID] = ?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)						'ﾕｰｻﾞID:Varchar(8)
	xSql = xSql & ",[更新日付] = ?"
	Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)				'更新日付:Varchar(19)
	xSql = xSql & " WHERE [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)					    '企業CD:Numeric(8, 0)
	xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)				'企業食材CD:Varchar(13)
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdate_KigyoShokuzai(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdate_KigyoShokuzai = True

End Function

'-------------------------------------
' 自動承認時に使用する関数群
'-------------------------------------

Function afUpdate_KigyoShokuzai_Shonin()
'************************************************************************
'*  関数名      : Function afUpdate_KigyoShokuzai_Shonin
'*  機能概要    : M_企業食材の更新(自動承認時)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴  　: Rev 14.06.11  新規作成 by 江崎
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdate_KigyoShokuzai_Shonin = False
	
	Set xParameterList = New ParameterList
	'SQL文(UPDATE)
	xSql = ""
	xSql = xSql & "UPDATE [M_企業食材] SET"
	xSql = xSql & " [新仕入先開始日] = ?"
	Call xParameterList.AddVarchar(apstrUsableDateFrom, 10)				    '新仕入先開始日:Varchar(10)
	xSql = xSql & ",[旧食材ID] = ?"
	Call xParameterList.AddNumeric(aplngShokuzaiId, 13, 0)	    	        '旧食材ID:Numeric(13,0)
	xSql = xSql & ",[新食材ID] = ?"
	Call xParameterList.AddNumeric(aplngShinShokuzaiId, 13, 0)				'新食材ID:Numeric(13,0)
	xSql = xSql & ",[ﾕｰｻﾞID] = ?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)						'ﾕｰｻﾞID:Varchar(8)
	xSql = xSql & ",[更新日付] = ?"
	Call xParameterList.AddVarchar(apstrCurrentDateTime, 19)				'更新日付:Varchar(19)
	xSql = xSql & " WHERE [M_企業食材].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)					    '企業CD:Numeric(8, 0)
	xSql = xSql & " AND [M_企業食材].[企業食材CD] = ?"
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)				'企業食材CD:Varchar(13)
	
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdate_KigyoShokuzai_Shonin(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdate_KigyoShokuzai_Shonin = True

End Function

Function afGetKigyoShokuzai_Shonin()
'************************************************************************
'*  関数名    : Function afGetKigyoShokuzai_Shonin
'*  機能概要  : 企業食材マスタから旧食材IDを取得(自動承認時)
'*  引数      : 無し
'*  戻り値    : True:正常時、False:異常時
'*  備考      : 自動承認時のみ使用
'*  更新履歴  : Rev 14.06.11  新規作成 by 江崎
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xDataListCnt
	Dim xDataList()
	
	afGetKigyoShokuzai_Shonin = False

    aplngShinShokuzaiId = aplngShokuzaiId
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & "  [旧食材ID]"
	xSql = xSql & " ,[新食材ID]"
	xSql = xSql & " FROM [M_企業食材]"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			    '企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD:Varchar(13)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataList, "afGetKigyoShokuzai_Shonin(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
	    Set xParameterList = Nothing
	    Exit Function
    Case SQL_DATA_NONE
    Case Else
        'SQL_SUCCESS
        If CLng(xDataList(1, 0)) = 0 Then
            aplngShokuzaiId = xDataList(0, 0)
        Else
            aplngShokuzaiId = xDataList(1, 0)
        End If
    End Select
	Set xParameterList = Nothing
	
	afGetKigyoShokuzai_Shonin = True
	
End Function

Function afExistGyoshaShokuzaiCheck_Shonin()
'************************************************************************
'*  関数名    : Function afExistGyoshaShokuzaiCheck_Shonin
'*  機能概要  : 業者食材マスタの存在チェック(承認されていないもの)
'*  引数      : 無し
'*  戻り値    : True:正常時、False:異常時
'*  備考      : 自動承認時のみ使用
'*  更新履歴  : Rev 14.06.11  新規作成 by 江崎
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xDataListCnt
	Dim xDataList()
	
	afExistGyoshaShokuzaiCheck_Shonin = False

	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & "  *"
	xSql = xSql & " FROM  [M_業者企業食材]"
	xSql = xSql & " WHERE [食材ID] = ?"
	Call xParameterList.AddNumeric(aplngShokuzaiId, 12, 0)			    '食材ID:Numeric(12, 0)
	xSql = xSql & "   AND ISNULL([企業反映日付],'') = ''"
	xSql = xSql & "   AND ISNULL([企業反映ﾕｰｻﾞID],'') = ''"
	
    Select Case cfIsExistData_Param(xSql, xParameterList, "afExistGyoshaShokuzaiCheck_Shonin(resultMessage_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
	    Set xParameterList = Nothing
	    Exit Function
    Case SQL_DATA_NONE
    Case Else
        'SQL_SUCCESS
        '--承認処理を行わない
        apblnAutoApproveFlg = False
    End Select
	Set xParameterList = Nothing
	
	afExistGyoshaShokuzaiCheck_Shonin = True
	
End Function
%>

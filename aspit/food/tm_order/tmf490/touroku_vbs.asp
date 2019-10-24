<!-- touroku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
    '■マスタ機能用企業検索レイヤーのInclude
    %>
    <!--#INCLUDE FILE="../tmf490/kigyo/KigyoSearch.asp"-->
    <!--#INCLUDE FILE="../tmf490/kigyo/KigyoSearch_js.asp"-->
<%	
    '■変数宣言(セレクトボックス要素用の配列)
	Dim aparrKigyoTbl()				        '仕入先リスト配列
	Dim apintKigyoCnt					    '仕入先リスト配列件数
	Dim aparrTaniTbl()						'単位リスト配列
	Dim apintTaniCnt						'単位リスト配列件数
	Dim aparrHaisouPatternTbl()				'配送パターン配列
	Dim apintHaisouPatternCnt				'配送パターン配列件数

	
	

Sub asInitialize_Touroku()
'************************************************************************
'*  関数名      : Function asInitialize_Touroku()
'*  機能概要    : 新規登録画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*  			: Rev 14.9.18  企業食材マスタ削除判断処理変更 by 土井
'*  			: Rev 16.5.23  No.16_007 ホンダ開発 by 佐藤
'************************************************************************
	Dim xTmpFlg     '企業仕入先マスタ存在ﾌﾗｸﾞ受取り用
	
	'--------------------------------------------------
	'【TMF490】前画面からの引継値を取得
	'--------------------------------------------------
	'--呼び出し元画面区分（処理ID）の取得
	apintOpenKbn              = cfRequestToCLng("hidOpenKbn", P_CON_OPEN_KBN_SHINKI)
	'--食材IDの取得
	aplngShokuzaiId           = cfRequestToCLng("hidShokuzaiId", 0)
	'--業者食材CDの取得
	apstrGyoshaShokuzaiCd     = cfRequestToCStr("hidGyoshaShokuzaiCd")     
	'--遷移前押下コマンドボタンの取得
	apstrCommandName       = cfNullToDefault(cfRequestToCStr("hidCommandName"), "")
	'--親画面が取扱終了設定(TMFK00)か設定状況確認画面(TMFK20)かどうか
    apblnShowCmdConfirmFlg   = (cfRequestToCStr("hidPopupMotoId") <> "TMFK00" AND cfRequestToCStr("hidPopupMotoId") <> "TMFK20")

	'----複写登録ボタンから遷移時は"新規"として扱う
	If apstrCommandName = "imgCmdCopy" Then
	    apintOpenKbn = P_CON_OPEN_KBN_SHINKI
	End If
	
	
	'--------------------------------------------------
	'【TMF490】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'▼データ存在チェック▼
	'◆起点日を取得
	If Not(cfGetKitenDay_Shiiresaki(aplngLogonShiiresakiCd, cfSetDatetime, apstrKitenDay, apblnConst_DebugMode)) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_KIGYO_NONE
		Exit Sub
	End If
	
	'◆企業リストの存在チェック
	If Not cfIsExistKigyoList_Shiiresaki(G_CON_MASTER_REFER_TYPE_MASTER, False, aplngLogonShiiresakiCd, G_CON_TENPO_KBN_ALL, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_KIGYO_NONE
		Exit sub
	End If
	
	'◆食材大分類リストの存在チェック
	If Not cfIsExistShokuzaiDaiBunruiList_Shiiresaki(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_DAIBUNRUI_NONE
		Exit Sub
	End If
	
	'▼リストの取得▼
	'◆単位データ取得
	If Not afGetTaniDataList(aparrTaniTbl,apintTaniCnt) Then
	    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	    Exit Sub
	End If
	
	'◆企業データ取得
	If Not afGetKigyoDataList(apstrKitenDay, aparrKigyoTbl, apintKigyoCnt) Then
		Exit Sub
	End If
	
	
	'--------------------------------------------------
	'【TMF490】各種設定データを取得_1
	'--------------------------------------------------
    '◆仕入先マスタのデータ(FDB使用区分)取得
	If Not(afGetShiiresakiMasterData(apblnUseFDBKubun)) Then
		Exit Sub
	End If
	
	
	'--------------------------------------------------
	'【TMF490】食材データの取得
	'--------------------------------------------------
	
	Call asInitializeParametersByHid()
	
	If cfRequestToCLng("hidIsReturn", 0) = 1 Then
		'確認画面で戻る押下時
	    
	    '◆引継コードから各種名称を取得
	    '--企業名称
	    If Not(afGetKigyoName(aplngKigyoCd, apstrKigyoName)) Then
		    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		    Exit Sub
	    End If
	    
	    '--追加配送ﾊﾟﾀｰﾝ名称
	    If Not(afGetOptionalHaisouPatternName(aplngKigyoCd, apstrOptionalHaisouPattern, apstrOptionalHaisouPatternName)) Then
		    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		    Exit Sub
	    End If

	    apintTorokuIrai_Flg          = cfRequestToCLng("hidTorokuIrai_Flg", P_CON_OPEN_KBN_TOROKUIRAI_MITSUMORI)
	    apstrNewTankaBeginDate_Edit  = cfNullToDefault(cfRequestToCStr("hidNewTankaBeginDate_Edit"), "")
	    
        
	Else
	    '初期値のセット
        apstrRejectReason                           = ""
        apintShoninKubun                            = P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI
        apblnDeletedShokuzai                        = False
        
        apstrGyoshaShokuzaiCd                       = cfNullToDefault(cfRequestToCStr("txtGyoshaShokuzaiCd"),apstrGyoshaShokuzaiCd)
        aplngKigyoCd                                = cfRequestToCLng("selKigyoCd", aplngKigyoCd)
        apstrKigyoShokuzaiCd                        = cfIIf(cfRequestToCStr("txtKigyoShokuzaiCd")="",apstrKigyoShokuzaiCd,cfRequestToCStr("txtKigyoShokuzaiCd"))
        apstrKigyoShokuzaiCd_Before                 = ""
        apstrGyoshaShokuzaiName                     = cfRequestToCStr("txtGSyokuzaiNm")
        apstrGyoshaShokuzaiKanaName                 = cfRequestToCStr("txtGSyokuzaiNmk")
        apstrKigyoShokuzaiName                      = cfRequestToCStr("txtKSyokuzaiNm")
        apstrKigyoShokuzaiKanaName                  = cfRequestToCStr("txtKSyokuzaiNmk")
        apstrKikakuName                             = cfRequestToCStr("txtKikakuName")
        apstrKikakuKanaName                         = cfRequestToCStr("txtKikakuKanaName")
        apintDaiBunruiCd                            = cfRequestToCLng("selDaiBunruiCd", 0)
        apintChuBunruiCd                            = cfRequestToCLng("selChuBunruiCd", 0)
        apstrUsableDateFrom                         = cfNullToDefault(afRequestToDateCStr("UsableDateFrom"), Left(cfSetDatetime(),10))
        apstrUsableDateTo                           = cfNullToDefault(afRequestToDateCStr("UsableDateTo"), P_CON_DATE_ALL_9)
        apintHaisouPatternCd                        = cfRequestToCLng("selHaisouPatternCd", 0)
        apstrOptionalHaisouPattern                  = cfRequestToCStr("hidOptionalHaisouPattern")
        apintShohinInfoManageKubun                  = cfRequestToCLng("rdoShohinInfoMng", P_CON_SHOHIN_INFO_MANAGE_KUBUN_TRUE)
        apintRelatedShohinInfoKubun                 = cfRequestToCLng("rdoRelatedShohinInfo", P_CON_RELATED_SHOHIN_INFO_ALL)
        
        apblnModifyData						        = False
        apintTankaTani                              = cfRequestToCLng("selTankaTani", 0)
        apintDecimalHacchu                          = cfRequestToCLng("rdoDecimalHacchu", P_CON_DECIMAL_HACCHU_TRUE)
        apintTaxKubun                               = cfRequestToCLng("selTaxKubun", P_CON_TAX_KUBUN_SOTOZEI) 
        apintHacchuKubun                            = cfRequestToCLng("selHacchuKubun", P_CON_HACCHU_KUBUN_NORMAL)
        apintButsuryuKubun                          = cfRequestToCLng("selButsuryuKubun", P_CON_BUTSURYU_CHOKUSOU)
        apintShokuchiKubun                          = cfRequestToCLng("selShokuchiKubun", P_CON_SHOKUCHI_KUBUN_IPPAN)
        apintSoubahinKubun                          = cfRequestToCLng("selSoubahinKubun", P_CON_SOUBAHIN_KUBUN_NORMAL)
        
        apcurOldHonbuBaika                          = cfRequestToCCur("txtOldHonbuBaika", 0)
        apcurOldTenpoBaika                          = cfRequestToCCur("txtOldTenpoBaika", 0)
        apintOldTenpoTankaTekiyouKubun              = cfRequestToCLng("selOldTenpoTankaTekiyouKubun", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
        apstrNewTankaBeginDate                      = cfNullToDefault(afRequestToDateCStr("NewTankaBeginDate"), P_CON_DATE_ALL_9)
        apstrNewTankaBeginDate_Before		        = P_CON_DATE_ALL_9 
        apcurNewHonbuBaika                          = cfRequestToCCur("txtNewHonbuBaika", 0)
        apcurNewTenpoBaika                          = cfRequestToCCur("txtNewTenpoBaika", 0)
        apintNewTenpoTankaTekiyouKubun              = cfRequestToCLng("selNewTenpoTankaTekiyouKubun", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
        apintHacchuTani                             = cfRequestToCLng("selHacchuTani", 0)
        apcurHacchuIrisu                            = cfRequestToCCur("txtHacchuIrisu", 1)
        
        apblnEnableTanka_2				            = (cfRequestToCLng("hidEnableTanka_2", 0) = 1)
        apcurOldHonbuBaika_2		                = cfRequestToCCur("txtOldHonbuBaika_2", 0) 	
        apcurOldTenpoBaika_2                        = cfRequestToCCur("txtOldTenpoBaika_2", 0)			
        apintOldTenpoTankaTekiyouKubun_2            = cfRequestToCLng("selOldTenpoTankaTekiyouKubun_2", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
        apcurNewHonbuBaika_2			            = cfRequestToCCur("txtNewHonbuBaika_2", 0) 
        apcurNewTenpoBaika_2			            = cfRequestToCCur("txtNewTenpoBaika_2", 0)
        apintNewTenpoTankaTekiyouKubun_2            = cfRequestToCLng("selNewTenpoTankaTekiyouKubun_2", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
        apintHacchuTani_2				            = cfRequestToCLng("selHacchuTani_2", 0)
        apcurHacchuIrisu_2				            = cfRequestToCCur("txtHacchuIrisu_2", 1)
        
        apblnEnableTanka_3	                        = (cfRequestToCLng("hidEnableTanka_3", 0) = 1)			
        apcurOldHonbuBaika_3			            = cfRequestToCCur("txtOldHonbuBaika_3", 0)
        apcurOldTenpoBaika_3                        = cfRequestToCCur("txtOldTenpoBaika_3", 0)			
        apintOldTenpoTankaTekiyouKubun_3            = cfRequestToCLng("selOldTenpoTankaTekiyouKubun_3", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
        apcurNewHonbuBaika_3			            = cfRequestToCCur("txtNewHonbuBaika_3", apcurNewHonbuBaika_3)
        apcurNewTenpoBaika_3			            = cfRequestToCCur("txtNewTenpoBaika_3", apcurNewTenpoBaika_3)
        apintNewTenpoTankaTekiyouKubun_3            = cfRequestToCLng("selNewTenpoTankaTekiyouKubun_3", P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
        apintHacchuTani_3				            = cfRequestToCLng("selHacchuTani_3", 0)
        apcurHacchuIrisu_3				            = cfRequestToCCur("txtHacchuIrisu_3", 1)
        
        If apintOpenKbn = P_CON_OPEN_KBN_SHOHININFO Then
	        '商品情報登録から起動時
            apstrShohinInfo_MakerCd             = cfRequestToCStr("hidMakerCd")
            apstrShohinInfo_MakerPrvCd		    = cfRequestToCStr("hidMakerPCd")
            apstrShohinInfo_CmGoodsCd		    = cfRequestToCStr("hidKyotuShohinCD")
            apstrShohinInfo_MakerNm 		    = cfRequestToCStr("hidMakerNm")
            apstrShohinInfo_ShohinNmLong 	    = cfRequestToCStr("hidShohinNmCho")
            apstrShohinInfo_MakerShohinNmKana   = cfRequestToCStr("hidShohinNmKana")
            apstrShohinInfo_FDBFlg              = cfRequestToCStr("hidFDBFLG")
	    End If
	
        apcurPrevOldHonbuBaika				 = 0                                        '前回本部旧売価
	    apcurPrevOldTenpoBaika				 = 0                                        '前回店舗旧売価
	    apstrPrevNewTankaBeginDate			 = P_CON_DATE_ALL_9                         '前回新単価開始日
	    apcurPrevNewHonbuBaika				 = 0                                        '前回本部新売価
	    apcurPrevNewTenpoBaika				 = 0                                        '前回店舗新売価
    	
	    apcurPrevOldHonbuBaika_2			 = 0                                        '前回本部旧売価(単価2)
	    apcurPrevOldTenpoBaika_2			 = 0                                        '前回店舗旧売価(単価2)
	    apcurPrevNewHonbuBaika_2			 = 0                                        '前回本部新売価(単価2)
	    apcurPrevNewTenpoBaika_2			 = 0                                        '前回店舗新売価(単価2)
    	
	    apcurPrevOldHonbuBaika_3			 = 0                                        '前回本部旧売価(単価3)
	    apcurPrevOldTenpoBaika_3			 = 0                                        '前回店舗旧売価(単価3)
	    apcurPrevNewHonbuBaika_3			 = 0                                        '前回本部新売価(単価3)
	    apcurPrevNewTenpoBaika_3			 = 0                                        '前回店舗新売価(単価3)
        
	    apcurCurrent_OldHonbuBaika					 = 0
	    apcurCurrent_OldTenpoBaika					 = 0
	    apintCurrent_OldTenpoTankaTekiyouKubun		 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
	    apstrCurrent_NewTankaBeginDate				 = P_CON_DATE_ALL_9
	    apcurCurrent_NewHonbuBaika					 = 0
	    apcurCurrent_NewTenpoBaika					 = 0
	    apintCurrent_NewTenpoTankaTekiyouKubun		 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
	    apintCurrent_HacchuTani						 = 0
	    apcurCurrent_HacchuIrisu					 = 1
	    apcurCurrent_PrevOldHonbuBaika				 = 0
	    apcurCurrent_PrevOldTenpoBaika				 = 0
	    apstrCurrent_PrevNewTankaBeginDate			 = P_CON_DATE_ALL_9
	    apcurCurrent_PrevNewHonbuBaika				 = 0
	    apcurCurrent_PrevNewTenpoBaika				 = 0
        
	    apcurCurrent_OldHonbuBaika_2				 = 0
	    apcurCurrent_OldTenpoBaika_2				 = 0
	    apintCurrent_OldTenpoTankaTekiyouKubun_2	 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
	    apcurCurrent_NewHonbuBaika_2				 = 0
	    apcurCurrent_NewTenpoBaika_2				 = 0
	    apintCurrent_NewTenpoTankaTekiyouKubun_2	 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
	    apintCurrent_HacchuTani_2					 = 0
	    apcurCurrent_HacchuIrisu_2					 = 1
	    apcurCurrent_PrevOldHonbuBaika_2			 = 0
	    apcurCurrent_PrevOldTenpoBaika_2			 = 0
	    apcurCurrent_PrevNewHonbuBaika_2			 = 0
	    apcurCurrent_PrevNewTenpoBaika_2			 = 0
        
	    apcurCurrent_OldHonbuBaika_3				 = 0
	    apcurCurrent_OldTenpoBaika_3				 = 0
	    apintCurrent_OldTenpoTankaTekiyouKubun_3	 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
	    apcurCurrent_NewHonbuBaika_3				 = 0
	    apcurCurrent_NewTenpoBaika_3				 = 0
	    apintCurrent_NewTenpoTankaTekiyouKubun_3	 = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU
	    apintCurrent_HacchuTani_3					 = 0
	    apcurCurrent_HacchuIrisu_3					 = 1
	    apcurCurrent_PrevOldHonbuBaika_3			 = 0
	    apcurCurrent_PrevOldTenpoBaika_3			 = 0
	    apcurCurrent_PrevNewHonbuBaika_3			 = 0
	    apcurCurrent_PrevNewTenpoBaika_3			 = 0
	
        apintTorokuIrai_Flg = 0

	    Select Case apintOpenKbn 
	    Case P_CON_OPEN_KBN_ICHIRAN,P_CON_OPEN_KBN_TOROKUIRAI_MITSUMORI
	        '▼一覧から起動時

            '◆食材登録依頼一覧から遷移時
            If (apintOpenKbn = P_CON_OPEN_KBN_TOROKUIRAI_MITSUMORI) Then
                apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN
                apintTorokuIrai_Flg = P_CON_OPEN_KBN_TOROKUIRAI_MITSUMORI
            End If

	        '◆食材情報の取得
	        If Not afGetGyoshaShokuzaiData(aplngShokuzaiId) Then
	            Exit Sub
	        End If
	        
	        '**企業側で削除されていないかチェック
	        If apintShoninKubun > P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI Then
	            'Rev 14.9.18 edit
	            'Select Case afValidate_Delete(X_CON_TABLE_KIGYOSHOKUZAI)
	            Select Case afValidate_ExistKigyoShokuzaiCd_Kigyo()
	            Case SQL_NG
				    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
				    Exit Sub
			    Case SQL_DATA_NONE
			        apblnDeletedShokuzai = True
			    End Select
	        End If
	        
	        '◆追加配送ﾊﾟﾀｰﾝ設定の取得
	        If Not afGetShiiresakiOptionalHaisouPatternDataList(aplngShokuzaiId)Then
	            Exit Sub
	        End If
	        
	        '--配送ﾊﾟﾀｰﾝの設定情報を保持
	        apintOldHaisouPatternCd = apintHaisouPatternCd
		    apstrOldOptionalHaisouPattern = apstrOptionalHaisouPattern

            '▼登録依頼一覧(見積)から起動時…修正画面起動
            If (apintTorokuIrai_Flg = P_CON_OPEN_KBN_TOROKUIRAI_MITSUMORI) Then
	            '■食材登録依頼一覧データの取得
	            If Not afGetMitsumoriIraiData(cfRequestToCStr("hidSessionId"),cfRequestToCStr("hidSysDate"),cfRequestToCStr("hidServerNm"),cfRequestToCLng("hidKeyId",0)) Then
	                Exit Sub
	            End If
            End If
    	    
	    Case P_CON_OPEN_KBN_SHOHININFO
	        '--商品情報登録から起動時
	        'それぞれの最大文字数を超える場合は最大文字数分で切る(フォーカス移動時にalertが無限に出てしまうため)
	        apstrGyoshaShokuzaiName = Left(apstrShohinInfo_MakerNm & apstrShohinInfo_ShohinNmLong, 25)    '業者食材名称
	        apstrGyoshaShokuzaiKanaName = Left(apstrShohinInfo_MakerShohinNmKana, 30)                     '業者食材ｶﾅ名称
            apstrKigyoShokuzaiName = apstrGyoshaShokuzaiName                                              '企業食材名称    
            apstrKigyoShokuzaiKanaName = apstrGyoshaShokuzaiKanaName                                      '企業食材ｶﾅ名称	    
	        apintShohinInfoManageKubun = P_CON_SHOHIN_INFO_MANAGE_KUBUN_TRUE                              '商品情報管理区分
	        
	        
    	    '商品情報の初期設定を保持
    	    apstrShohinInfo_DefaultShohinNmLong = apstrShohinInfo_ShohinNmLong

	    Case P_CON_OPEN_KBN_TOROKUIRAI_SHOKUZAI
        '▼登録依頼一覧(食材)から起動時…新規画面起動

	        '■食材登録依頼一覧データの取得
	        If Not afGetShokuzaiIraiData(cfRequestToCStr("hidSessionId"),cfRequestToCStr("hidSysDate"),cfRequestToCStr("hidServerNm"),cfRequestToCLng("hidKeyId",0)) Then
	            Exit Sub
	        End If

            apintTorokuIrai_Flg = P_CON_OPEN_KBN_TOROKUIRAI_SHOKUZAI

	    Case Else
	        '複写登録で追加配送ﾊﾟﾀｰﾝの設定があった場合
	        If apstrCommandName = "imgCmdCopy" And apstrOptionalHaisouPattern <> "" Then
	            '--追加配送ﾊﾟﾀｰﾝ名称
	            If Not(afGetOptionalHaisouPatternName(aplngKigyoCd, apstrOptionalHaisouPattern, apstrOptionalHaisouPatternName)) Then
		            apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		            Exit Sub
	            End If
	        End If
	        '食材IDの初期化
	        aplngShokuzaiId = 0
	    
	    End Select
	    
	    
	End If
	
	
	
	
	'--------------------------------------------------
	'【TMF490】各種設定データを取得_2
	'--------------------------------------------------
	'◆[M_発注ｺﾝﾄﾛｰﾙ]存在フラグを取得
	If Not(afIsExistHacchuControl(apblnExistHacchuControl)) Then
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
	
	'◆自動承認区分の取得
	If Not afGetAutoApproveKubun(apintAutoApproveKubun, "0", xTmpFlg) Then
	    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	    Exit Sub
	End If
	
	'▼一覧から起動時
	If apintOpenKbn = P_CON_OPEN_KBN_ICHIRAN Then
	    If cfRequestToCLng("hidIsReturn", 0) = 0 Then
	    '戻るボタン押下時でない場合
	        '◆N価のデータ取得
	        If apblnUseNKaKubun = True Then
	            '--2価のデータ
	            If Not afGetGyoshaShokuzaiData_TankaN(aplngShokuzaiId,2) Then
	                Exit Sub
	            End If
	            '--3価のデータ
	            If Not afGetGyoshaShokuzaiData_TankaN(aplngShokuzaiId,3) Then
	                Exit Sub
	            End If
	        End If
	    
	        '▼表示食材が 承認済 Or (未承認(更新) かつ 業者委任ﾌﾗｸﾞ = 0) の場合
	        If apintShoninKubun > P_CON_SHONIN_KUBUN_UNAPPROVED_KOUSHIN _
	            Or ( apintShoninKubun = P_CON_SHONIN_KUBUN_UNAPPROVED_KOUSHIN And apintGyoshaIninFlg = 0 ) Then
	            '企業食材マスタのデータを取得
	            If Not afGetKigyoShokuzaiData(aplngShokuzaiId) Then
	                Exit Sub
	            End If
	        End If
	    End If
	    
	    '◆却下理由を取得
	    If Not afGetRejectReason(aplngShokuzaiId) Then
	        Exit Sub
	    End If
	    
	    '◆名称取得
	    '--単位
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
	    
	    If apblnEnableTanka_3 Then
	    '---３価目
	        If Not(afGetTaniName(apintHacchuTani_3, apstrHacchuTaniName_3)) Then
			    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
			    Exit Sub
		    End If
		    If Not(afGetTaniName(apintHacchuTani_3, apstrCurrent_HacchuTaniName_3)) Then
			    apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
			    Exit Sub
		    End If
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
	    
	End If

    
	
	
End Sub
%>

<!-- default_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'エラーコード
	Dim apintDefault_ErrCd
	apintDefault_ErrCd = 0
	'　⇒マスタ不備やDB接続不可等、処理を継続できないようなエラーの場合に利用
	'　　（登録処理エラー等の場合は各画面にて）
	
	'処理モード
	Dim apintDefault_ShoriMode
	'　⇒実行処理、画面表示の制御に利用
	
	Dim apstrWkDate 'ワーク作成日時
	
	'■変数宣言(セレクト・レイヤ向け)
	' ⇒共通セレクトボックスで使用する変数
	' ⇒不要な場合は削除してください
	Dim apstrKitenDay				'基点日
	Dim apintKessanDay				'決算日
	Dim apintGatsudoFlg				'月度ﾌﾗｸﾞ
	Dim apstrGatsudo				'月度
	Dim apstrEndDay					'月度終了日
	
	'【クッキー保存値】
	Dim apintMaxCount				'表示件数
	Dim apintDefaultSearchKbn		'業者食材コード・指定区分
	Dim apintDefaultUseKbn		    '取扱食材・指定区分
	
	'■変数宣言
	'--項目設定画面
	Dim apTokusyuFlg                '特殊項目表示フラグ
	Dim apTokusyuFlg2               '特殊項目表示フラグ（N価使用フラグ）
	Dim apintUseSafetyFoodKubun     'FDB(食の安心情報ｻｰﾋﾞｽ)使用区分
	Dim apHeaderDefaultFlg          'ﾃﾞﾌｫﾙﾄヘッダ出力フラグ
	Dim apHeaderSetteingFlg         '設定ヘッダ出力フラグ
	Dim apDefaultFlg                'ﾃﾞﾌｫﾙﾄ項目表示ﾌﾗｸﾞ	
	Dim apLeft_Default_Cnt          'ﾃﾞﾌｫﾙﾄ表示項目数
	Dim apLeft_Default_Tbl()        'ﾃﾞﾌｫﾙﾄ表示項目
	Dim apLeft_Setting_Cnt          '表示項目数
	Dim apLeft_Setting_Tbl()        '表示項目
	Dim apRight_Default_Cnt         'ﾃﾞﾌｫﾙﾄ設定項目数
	Dim apRight_Default_Tbl()       'ﾃﾞﾌｫﾙﾄ設定項目
	Dim apRight_Setting_Cnt         '設定項目数
	Dim apRight_Setting_Tbl()       '設定項目
	Dim apMeisaiChk

	'▼▼マスタ機能使用変数▼▼-------------------------------------------------------------------------------------------------------
	'■変数宣言(遷移元からの固有パラメータ)
	'--一覧から遷移時
	Dim aplngShokuzaiId				        '食材ID
	'--商品情報から遷移時
	Dim apstrShohinInfo_MakerCd			    'メーカーコード
	Dim apstrShohinInfo_MakerPrvCd		    'メーカープライベートコード
	Dim apstrShohinInfo_CmGoodsCd		    '共通商品コード
	Dim apstrShohinInfo_MakerNm 		    'メーカー名
	Dim apstrShohinInfo_ShohinNmLong 	    '商品名・長
	Dim apstrShohinInfo_MakerShohinNmKana 	'ﾒｰｶｰ正式商品名（ｶﾅ）
	Dim apstrShohinInfo_FDBFlg           	'FDBFLG
	
	Dim apstrShohinInfo_DefaultShohinNmLong '商品名・長（画面起動時の設定保持用）
	
	'■変数宣言
	'Dim apintHtmlType                      'Htmlタイプ
	Dim apintReadOnly                       '読み取り専用ﾌﾗｸﾞ
	Dim apRegistRule						'食材登録ルールマスタデータ
	Dim apintOpenKbn                        '呼び出し元画面区分（1:一覧から 2:新規 3:商品情報登録から）
	Dim apstrCommandName                    'コマンド名
    Dim apblnShowCmdConfirmFlg              '親画面が設定状況確認画面(TMFK20)かどうか
	
	Dim apblnUseNKaKubun					'N価使用区分
	Dim apintGyoshaIninFlg					'業者委任フラグ
	Dim apintForceReflectTenpoTankaKubun    '店舗単価強制自動反映区分
	Dim apblnUseFDBKubun                    'FDB使用区分
	Dim apblnExistHacchuControl				'[M_発注ｺﾝﾄﾛｰﾙ]存在フラグ
	Dim apintAutoApproveKubun               '自動承認区分
	Dim apintAutoSwitchKubun                '自動切替区分

    Dim apintTorokuIrai_Flg					'登録依頼一覧フラグ(4:食材 / 5:見積もり)

	
	'■変数宣言（FDB商品関連）
	Dim apstrShohinInfo_KigyoCd		        'FDB(商品情報登録)に渡すKigyoCd
	Dim apstrITFCd                          'ITFコード（商品情報登録からの引継値）
	
	'■変数宣言(業者食材情報・表示項目)
	Dim apstrGyoshaShokuzaiCd				'業者食材CD
	Dim apstrGyoshaShokuzaiName				'業者食材名称
	Dim apstrGyoshaShokuzaiKanaName			'業者食材ｶﾅ名称
	
	Dim aplngKigyoCd				        '企業CD
	Dim apstrKigyoName					    '企業名称
	
	Dim apstrKigyoShokuzaiCd				'企業食材CD
	Dim apstrKigyoShokuzaiCdPrefix			'企業食材CDサフィックス
	Dim apstrKigyoShokuzaiCdSuffix			'企業食材CDサフィックス
	Dim apstrKigyoShokuzaiCd_Before			'企業食材CD(変更前)

	Dim apstrKigyoShokuzaiName				'企業食材名称
	Dim apstrKigyoShokuzaiKanaName			'企業食材カナ名称
	Dim apstrOldKigyoShokuzaiName			'旧企業食材名称
	Dim apstrOldKigyoShokuzaiKanaName		'旧企業食材カナ名称
	
	Dim apstrKikakuName						'規格
	Dim apstrKikakuKanaName					'規格ｶﾅ名称

	Dim apintDaiBunruiCd					'大分類コード
	Dim apintChuBunruiCd					'中分類コード
	Dim apstrDaiBunruiName					'大分類名称
	Dim apstrChuBunruiName					'中分類名称

	Dim apstrUsableDateFrom					'取扱開始日
	Dim apstrUsableDateTo					'取扱終了日
	
	Dim apintOldHaisouPatternCd				'配送パターンCD(変更前)
	Dim apstrOldOptionalHaisouPattern		'追加配送パターン(変更前)
	Dim apintHaisouPatternCd				'配送パターンCD
	Dim apstrHaisouPatternName				'配送パターン名称
	Dim apstrOptionalHaisouPattern			'追加配送パターン
	Dim apstrOptionalHaisouPatternName		'追加配送パターン名称
	Dim apintShohinInfoManageKubun          '商品情報管理区分
	Dim apintRelatedShohinInfoKubun         '関連商品情報（企業毎／全企業）
	
	Dim apintTemperatureZone				'温度帯
	Dim apstrTemperatureZoneName			'温度帯名称

    Dim apblnModifyData						'データ修正中フラグ
	Dim apintTankaTani						'単価単位（在庫単位）
	Dim apstrTankaTaniName					'単価単位名称
	Dim apintDecimalHacchu					'小数発注
	Dim apintTaxKubun						'消費税区分
	Dim apintHacchuKubun					'発注区分
	Dim apintButsuryuKubun					'物流区分
	Dim apintShokuchiKubun					'諸口区分
	Dim apintSoubahinKubun					'相場品区分
	
	Dim apintShoninKubun                    '承認区分
	Dim apblnDeletedShokuzai                '企業にて削除済みフラグ

    Dim apstrTourokuDate                    '登録日付
    Dim apstrShuuseiDate                    '修正日付
    Dim apstrHaneiDate                      '企業反映日付
    
    Dim apstrRejectReason                   '却下理由
    
	Dim apstrKigyoName_rule					'企業名称(食材ルール表示用)

    '■変数宣言(単価関連)
	'(基本情報3・単価1)
	Dim apblnReflectTanka					'単価反映フラグ
	Dim apcurOldHonbuBaika					'本部旧売価
	Dim apcurOldTenpoBaika					'店舗旧売価
	Dim apcurOldTenpoBaikaResult			'店舗旧売価（計算値）
	Dim apintOldTenpoTankaTekiyouKubun		'店舗旧単価適用区分
	Dim apstrNewTankaBeginDate				'新単価開始日
	Dim apcurNewHonbuBaika					'本部新売価
	Dim apcurNewTenpoBaika					'店舗新売価
	Dim apcurNewTenpoBaikaResult			'店舗新売価（計算値）
	Dim apintNewTenpoTankaTekiyouKubun		'店舗新単価適用区分
	'--単価変更支援用保存情報
	Dim apcurOldHonbuBaika_Before			'本部旧売価(変更前)
	Dim apcurOldTenpoBaikaResult_Before		'店舗旧売価(計算値・変更前)
	Dim apstrNewTankaBeginDate_Before		'新単価開始日(変更前)
	Dim apcurNewHonbuBaika_Beofre			'本部新売価（変更前）
	Dim apcurNewTenpoBaikaResult_Before		'店舗新売価（計算値・変更前）
	
	
	Dim apstrNewTankaBeginDate_Edit			'新単価開始日(編集用)

	Dim apintHacchuTani						'発注単位
	Dim apstrHacchuTaniName					'発注単位名称
	Dim apcurHacchuIrisu					'発注入数
	Dim apstrShokuzaiBikou					'食材備考
	Dim apcurPrevOldHonbuBaika				'前回本部旧売価
	Dim apcurPrevOldTenpoBaika				'前回店舗旧売価
	Dim apstrPrevNewTankaBeginDate			'前回新単価開始日
	Dim apcurPrevNewHonbuBaika				'前回本部新売価
	Dim apcurPrevNewTenpoBaika				'前回店舗新売価
	'(基本情報3・単価2)
	Dim apblnEnableTanka_2					'単価2有効フラグ
	Dim apblnReflectTanka_2					'単価2反映フラグ
	Dim apcurOldHonbuBaika_2				'本部旧売価(単価2)
	Dim apcurOldTenpoBaika_2				'店舗旧売価(単価2)
	Dim apcurOldTenpoBaikaResult_2			'店舗旧売価（計算値）(単価2)
	Dim apintOldTenpoTankaTekiyouKubun_2	'店舗旧単価適用区分(単価2)
	Dim apcurNewHonbuBaika_2				'本部新売価(単価2)
	Dim apcurNewTenpoBaika_2				'店舗新売価(単価2)
	Dim apcurNewTenpoBaikaResult_2			'店舗新売価（計算値）(単価2)
	Dim apintNewTenpoTankaTekiyouKubun_2	'店舗新単価適用区分(単価2)
	Dim apintHacchuTani_2					'発注単位(単価2)
	Dim apstrHacchuTaniName_2				'発注単位名称(単価2)
	Dim apcurHacchuIrisu_2					'発注入数(単価2)
	Dim apstrShokuzaiBikou_2				'食材備考(単価2)
	Dim apcurPrevOldHonbuBaika_2			'前回本部旧売価(単価2)
	Dim apcurPrevOldTenpoBaika_2			'前回店舗旧売価(単価2)
	Dim apstrPrevNewTankaBeginDate_2		'前回新単価開始日(単価2)
	Dim apcurPrevNewHonbuBaika_2			'前回本部新売価(単価2)
	Dim apcurPrevNewTenpoBaika_2			'前回店舗新売価(単価2)
	'--単価変更支援用保存情報
	Dim apcurOldHonbuBaika_2_Before			'本部旧売価(変更前)
	Dim apcurOldTenpoBaikaResult_2_Before	'店舗旧売価(計算値・変更前)
	Dim apcurNewHonbuBaika_2_Beofre			'本部新売価（変更前）
	Dim apcurNewTenpoBaikaResult_2_Before	'店舗新売価（計算値・変更前）
	'(基本情報3・単価3)
	Dim apblnEnableTanka_3					'単価3有効フラグ
	Dim apblnReflectTanka_3					'単価3反映フラグ
	Dim apcurOldHonbuBaika_3				'本部旧売価(単価3)
	Dim apcurOldTenpoBaika_3				'店舗旧売価(単価3)
	Dim apcurOldTenpoBaikaResult_3			'店舗旧売価（計算値）(単価3)
	Dim apintOldTenpoTankaTekiyouKubun_3	'店舗旧単価適用区分(単価3)
	Dim apcurNewHonbuBaika_3				'本部新売価(単価3)
	Dim apcurNewTenpoBaika_3				'店舗新売価(単価3)
	Dim apcurNewTenpoBaikaResult_3			'店舗新売価（計算値）(単価3)
	Dim apintNewTenpoTankaTekiyouKubun_3	'店舗新単価適用区分(単価3)
	Dim apintHacchuTani_3					'発注単位(単価3)
	Dim apstrHacchuTaniName_3				'発注単位名称(単価3)
	Dim apcurHacchuIrisu_3					'発注入数(単価3)
	Dim apstrShokuzaiBikou_3				'食材備考(単価3)
	Dim apcurPrevOldHonbuBaika_3			'前回本部旧売価(単価3)
	Dim apcurPrevOldTenpoBaika_3			'前回店舗旧売価(単価3)
	Dim apstrPrevNewTankaBeginDate_3		'前回新単価開始日(単価3)
	Dim apcurPrevNewHonbuBaika_3			'前回本部新売価(単価3)
	Dim apcurPrevNewTenpoBaika_3			'前回店舗新売価(単価3)
	'--単価変更支援用保存情報
	Dim apcurOldHonbuBaika_3_Before			'本部旧売価(変更前)
	Dim apcurOldTenpoBaikaResult_3_Before	'店舗旧売価(計算値・変更前)
	Dim apcurNewHonbuBaika_3_Beofre			'本部新売価（変更前）
	Dim apcurNewTenpoBaikaResult_3_Before	'店舗新売価（計算値・変更前）
	
	'■変数宣言(現在設定)
	Dim apstrCurrent_UsableDateFrom			'(現在設定)取扱開始日
	Dim apstrCurrent_UsableDateTo			'(現在設定)取扱終了日
	Dim apstrCurrent_DaiBunruiName			'(現在設定)大分類名称
	Dim apstrCurrent_ChuBunruiName			'(現在設定)中分類名称
	Dim apintCurrent_TankaTani				'(現在設定)単価単位（在庫単位）
	Dim apstrCurrent_TankaTaniName			'(現在設定)単価単位名称
	Dim apintCurrent_DecimalHacchu			'(現在設定)小数発注
	Dim apintCurrent_TaxKubun				'(現在設定)消費税区分
	Dim apintCurrent_HacchuKubun			'(現在設定)発注区分
	Dim apintCurrent_ButsuryuKubun			'(現在設定)物流区分
	Dim apintCurrent_ShokuchiKubun			'(現在設定)諸口区分
'	Dim apintCurrent_SoubahinKubun			'(現在設定)相場品区分
	
	'(現在設定・単価1)
	Dim apcurCurrent_OldHonbuBaika					'(現在設定)本部旧売価
	Dim apcurCurrent_OldTenpoBaika					'(現在設定)店舗旧売価
	Dim apcurCurrent_OldTenpoBaikaResult			'(現在設定)店舗旧売価（計算値）
	Dim apintCurrent_OldTenpoTankaTekiyouKubun		'(現在設定)店舗旧単価適用区分
	Dim apstrCurrent_NewTankaBeginDate				'(現在設定)新単価開始日
	Dim apcurCurrent_NewHonbuBaika					'(現在設定)本部新売価
	Dim apcurCurrent_NewTenpoBaika					'(現在設定)店舗新売価
	Dim apcurCurrent_NewTenpoBaikaResult			'(現在設定)店舗新売価（計算値）
	Dim apintCurrent_NewTenpoTankaTekiyouKubun		'(現在設定)店舗新単価適用区分
	Dim apintCurrent_HacchuTani						'(現在設定)発注単位
	Dim apstrCurrent_HacchuTaniName					'(現在設定)発注単位名称
	Dim apcurCurrent_HacchuIrisu					'(現在設定)発注入数
	Dim apstrCurrent_ShokuzaiBikou					'(現在設定)食材備考
	Dim apcurCurrent_PrevOldHonbuBaika				'(現在設定)前回本部旧売価
	Dim apcurCurrent_PrevOldTenpoBaika				'(現在設定)前回店舗旧売価
	Dim apstrCurrent_PrevNewTankaBeginDate			'(現在設定)前回新単価開始日
	Dim apcurCurrent_PrevNewHonbuBaika				'(現在設定)前回本部新売価
	Dim apcurCurrent_PrevNewTenpoBaika				'(現在設定)前回店舗新売価
	'(現在設定・単価2)
	Dim apcurCurrent_OldHonbuBaika_2				'(現在設定)本部旧売価(単価2)
	Dim apcurCurrent_OldTenpoBaika_2				'(現在設定)店舗旧売価(単価2)
	Dim apcurCurrent_OldTenpoBaikaResult_2			'(現在設定)店舗旧売価（計算値）(単価2)
	Dim apintCurrent_OldTenpoTankaTekiyouKubun_2	'(現在設定)店舗旧単価適用区分(単価2)
	Dim apcurCurrent_NewHonbuBaika_2				'(現在設定)本部新売価(単価2)
	Dim apcurCurrent_NewTenpoBaika_2				'(現在設定)店舗新売価(単価2)
	Dim apcurCurrent_NewTenpoBaikaResult_2			'(現在設定)店舗新売価（計算値）(単価2)
	Dim apintCurrent_NewTenpoTankaTekiyouKubun_2	'(現在設定)店舗新単価適用区分(単価2)
	Dim apintCurrent_HacchuTani_2					'(現在設定)発注単位(単価2)
	Dim apstrCurrent_HacchuTaniName_2				'(現在設定)発注単位名称(単価2)
	Dim apcurCurrent_HacchuIrisu_2					'(現在設定)発注入数(単価2)
	Dim apstrCurrent_ShokuzaiBikou_2				'(現在設定)食材備考(単価2)
	Dim apcurCurrent_PrevOldHonbuBaika_2			'(現在設定)前回本部旧売価(単価2)
	Dim apcurCurrent_PrevOldTenpoBaika_2			'(現在設定)前回店舗旧売価(単価2)
	Dim apstrCurrent_PrevNewTankaBeginDate_2		'(現在設定)前回新単価開始日(単価2)
	Dim apcurCurrent_PrevNewHonbuBaika_2			'(現在設定)前回本部新売価(単価2)
	Dim apcurCurrent_PrevNewTenpoBaika_2			'(現在設定)前回店舗新売価(単価2)
	'(現在設定・単価3)
	Dim apcurCurrent_OldHonbuBaika_3				'(現在設定)本部旧売価(単価3)
	Dim apcurCurrent_OldTenpoBaika_3				'(現在設定)店舗旧売価(単価3)
	Dim apcurCurrent_OldTenpoBaikaResult_3			'(現在設定)店舗旧売価（計算値）(単価3)
	Dim apintCurrent_OldTenpoTankaTekiyouKubun_3	'(現在設定)店舗旧単価適用区分(単価3)
	Dim apcurCurrent_NewHonbuBaika_3				'(現在設定)本部新売価(単価3)
	Dim apcurCurrent_NewTenpoBaika_3				'(現在設定)店舗新売価(単価3)
	Dim apcurCurrent_NewTenpoBaikaResult_3			'(現在設定)店舗新売価（計算値）(単価3)
	Dim apintCurrent_NewTenpoTankaTekiyouKubun_3	'(現在設定)店舗新単価適用区分(単価3)
	Dim apintCurrent_HacchuTani_3					'(現在設定)発注単位(単価3)
	Dim apstrCurrent_HacchuTaniName_3				'(現在設定)発注単位名称(単価3)
	Dim apcurCurrent_HacchuIrisu_3					'(現在設定)発注入数(単価3)
	Dim apstrCurrent_ShokuzaiBikou_3				'(現在設定)食材備考(単価3)
	Dim apcurCurrent_PrevOldHonbuBaika_3			'(現在設定)前回本部旧売価(単価3)
	Dim apcurCurrent_PrevOldTenpoBaika_3			'(現在設定)前回店舗旧売価(単価3)
	Dim apstrCurrent_PrevNewTankaBeginDate_3		'(現在設定)前回新単価開始日(単価3)
	Dim apcurCurrent_PrevNewHonbuBaika_3			'(現在設定)前回本部新売価(単価3)
	Dim apcurCurrent_PrevNewTenpoBaika_3			'(現在設定)前回店舗新売価(単価3)
	
	
Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.24  新規作成 by 森川
'*  			: Rev 16.5.23   No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
	
	
	'--------------------------------------------------
	' セッション処理
	'--------------------------------------------------
	'セッションの値設定
	Call cfSessionSet
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If
	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'--------------------------------------------------
	' デバッグモード向け共通処理呼出
	'--------------------------------------------------
	Call csCollectDebugInformation(apblnConst_DebugMode, apDebugInformation)
	
	
	'--------------------------------------------------
	' 処理モード設定
	'--------------------------------------------------
	apintDefault_ShoriMode    = P_CON_SHORI_MODE_MEISAI
	'前画面からの引継値が存在する場合は取得
	If Trim(CStr(Request("hidShoriMode"))) <> "" Then
		apintDefault_ShoriMode = CLng(Trim(CStr(Request("hidShoriMode"))))
	End If
	
	If Trim(CStr(Request("hidWkDate"))) <> "" Then
		apstrWkDate = CStr(Request("hidWkDate"))
	End If
		
	
	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then
	    'ブラウザタイトル設定
		P_CON_TITLE_BROWSER = "業者食材一覧"
		'表示タイトル設定
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_MEISAI
				apstrTitle = "業者食材一覧"
				P_CON_SUB_TITLE_NO = 0
			Case P_CON_SHORI_MODE_TOUROKU,P_CON_SHORI_MODE_CONFIRM,P_CON_SHORI_MODE_RESULT
				apstrTitle = "業者食材マスタ"
				P_CON_TITLE_BROWSER = "業者食材マスタ"
				P_CON_SUB_TITLE_NO = 1
		    Case P_CON_SHORI_MODE_KOUMOKU
				apstrTitle = "業者食材一覧（表示項目設定）"
				P_CON_SUB_TITLE_NO = 0
		    Case P_CON_SHORI_MODE_KOUMOKU_DL
				apstrTitle = "業者食材一覧（ダウンロード出力項目設定）"
				P_CON_SUB_TITLE_NO = 0
		End Select
		apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, apstrLogName, apblnConst_DebugMode)
		
		'処理モードによって行う処理を制御
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_MEISAI
				'明細検索・表示画面の表示前処理を実行
				asInitialize_Meisai()
			Case P_CON_SHORI_MODE_TOUROKU
				'新規登録画面の表示前処理を実行
				asInitialize_Touroku()
			Case P_CON_SHORI_MODE_KOUMOKU
				'表示項目設定画面の表示前処理を実行
				asInitialize_Koumoku()
			Case P_CON_SHORI_MODE_CONFIRM
			    '確認画面の表示前処理を実行
			    asInitialize_Confirm()
			Case P_CON_SHORI_MODE_RESULT
				asInitialize_ResultMessage()
			Case P_CON_SHORI_MODE_KOUMOKU_DL
				'ダウンロード表示項目設定画面の表示前処理を実行
				asInitialize_Koumoku_DL()	
			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
		End Select
		
		'DB接続解除
		Call cfCloseDatabase
		
	Else
		'DB接続エラー
		apintDefault_ErrCd = 99
	End If
	
	
	'--------------------------------------------------
	' HTML生成処理実行
	'--------------------------------------------------
	Call asCreateHtml_Default()
	
End Sub

'FDB(食の安心情報ｻｰﾋﾞｽ)使用区分の取得

Function afGetSafetyFoodKubun(ByRef rintUseSafetyFoodKubun)
'************************************************************************
'*  関数名      : Function afGetSafetyFoodKubun
'*  機能概要    : FDB(食の安心情報ｻｰﾋﾞｽ)使用区分の取得
'*  引数        : ByRef rintUseSafetyFoodKubun FDB(食の安心情報ｻｰﾋﾞｽ)使用区分(OUT)
'*  備考        :
'*  更新履歴    : Rev 14.7.9 「商品情報管理区分」の表示対応 by 森川
'*  			: Rev 16.5.23 No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempResult

    afGetSafetyFoodKubun = false
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " [M_仕入先].[FDB使用区分]"
    xSql = xSql & " FROM [M_仕入先] " 
    xSql = xSql & " WHERE [M_仕入先].[仕入先CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'仕入先CD…Numeric(8,0)
    
    Select Case cfGetSearchData_Param(xSql, xParameterList, xTempResult, "afGetSafetyFoodKubun(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintDefault_ErrCd = 99
	Case SQL_DATA_NONE
	    apintDefault_ErrCd = 99
	    Call csOutputSqlLogError_Param("afGetSafetyFoodKubun(default_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
	Case Else
	    rintUseSafetyFoodKubun = cfTryCLng(xTempResult,0)
		afGetSafetyFoodKubun = True
	End Select
    
    Set xParameterList = Nothing
	
End Function
%>

<!-- default_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'エラーコード
	Dim apintDefault_ErrCd
	apintDefault_ErrCd = 0
	'　⇒マスタ不備やDB接続不可等、処理を継続できないようなエラーの場合に利用
	'　　（登録処理エラー等の場合は各画面にて）
	Dim apstrErrMsgTemp
	
	'処理モード
	Dim apintDefault_ShoriMode
	Dim apintBefore_ShoriMode
	'　⇒実行処理、画面表示の制御に利用
	'コマンド名
	Dim apstrCommandName
	
	'■変数宣言(遷移元からの固有パラメータ)
	Dim aplngKigyoCd				'企業CD（※既存実装継承で引き継ぐが使用予定なし）
	Dim aplngShokuzaiId				'食材ID
	Dim apintTankaFlg				'単価フラグ
	Dim apintShokuzaiStatus			'ステータス
	Dim apintReadOnly				'読み取り専用フラグ
	
	'■変数宣言(セレクト・レイヤ向け)
	' ⇒企業ログイン時の共通セレクトボックスで使用する変数
	' ⇒不要な場合は削除してください
	Dim apstrKitenDay				'基点日
	Dim apintKessanDay				'決算日
	Dim apintGatsudoFlg				'月度ﾌﾗｸﾞ
	Dim apstrGatsudo				'月度
	Dim apstrEndDay					'月度終了日
	
	'■変数宣言(基本情報1・表示項目)
	Dim apstrKigyoShokuzaiCd				'企業食材CD
	Dim apstrKigyoShokuzaiCdPrefix			'企業食材CDサフィックス
	Dim apstrKigyoShokuzaiCdSuffix			'企業食材CDサフィックス
	Dim apblnExistKigyoShokuzaiCd			'企業食材CD存在フラグ
	Dim apstrShokuzaiOyaCd					'食材親CD
	Dim apblnEnableShokuzaiOyaCd			'食材親CD使用フラグ
	Dim apstrOldKigyoShokuzaiName			'企業食材名称(変更前)
	Dim apstrKigyoShokuzaiName				'企業食材名称
	Dim apstrOldKigyoShokuzaiKanaName		'企業食材カナ名称(変更前)
	Dim apstrKigyoShokuzaiKanaName			'企業食材カナ名称
	Dim apintHanseihinKubun					'半製品区分
	Dim apstrUsableDateFrom					'取扱開始日
	Dim apstrUsableDateTo					'取扱終了日
	Dim apintDaiBunruiCd					'大分類コード
	Dim apintChuBunruiCd					'中分類コード
	Dim apstrDaiBunruiName					'大分類名称
	Dim apstrChuBunruiName					'中分類名称
	Dim apintShiireKubun					'仕入区分
	Dim apintKeihiKubun						'経費区分
	Dim apintShohinInfoKanriKubun			'商品情報管理区分
	Dim apintTanabanCd						'棚番
	Dim apstrTanabanName					'棚番名称
	Dim apintShohinKubun					'商品区分（PB/NB区分）
	Dim apstrJishaKanriKoumoku				'自社管理項目
	Dim apintLossKanriTaishoKubun			'ロス管理対象区分
    Dim apintKowakeTaishoKubun              '小分け対象区分
	'(基本情報2)
	Dim aplngShiiresakiCd					'仕入先CD
	Dim apstrShiiresakiName					'仕入先名称
	Dim apstrGyoshaShokuzaiCd				'業者食材CD
	Dim apstrGyoshaShokuzaiName				'業者食材名称
	Dim apstrGyoshaShokuzaiKanaName			'業者食材ｶﾅ名称
	Dim apstrKikakuName						'規格
	Dim apstrKikakuKanaName					'規格ｶﾅ名称
	Dim apblnEnableKikaku					'規格編集可否フラグ
	Dim apintHaisouPatternCd				'配送パターンCD
	Dim apstrHaisouPatternName				'配送パターン名称
	Dim apstrOptionalHaisouPattern			'追加配送パターン（仕入先追加配送パターン）
	Dim apstrOptionalHaisouPatternName		'追加配送パターン名称
	Dim apintOldHaisouPatternCd				'配送パターンCD(変更前)
	Dim apstrOldOptionalHaisouPattern		'追加配送パターン(変更前)
	'(基本情報3(単価関連は後述))
	Dim apblnModifyData						'データ修正中フラグ
	Dim apintTankaTani						'単価単位（在庫単位）
	Dim apstrTankaTaniName					'単価単位名称
	Dim apintDecimalHacchu					'小数発注
	Dim apintTaxKubun						'消費税区分
	Dim apintHacchuKubun					'発注区分
	Dim apintButsuryuKubun					'物流区分
	Dim apintShokuchiKubun					'諸口区分
	Dim apintSoubahinKubun					'相場品区分
	Dim apintShiiresakiHacchuKubun			'仕入先発注区分
	Dim apintGyoshaIninFlg					'業者委任フラグ
	'(基本情報半製品)
	Dim apstrNewHanseihinBeginDate			'新半製品開始日
	Dim apstrHanseihinUsableBeginDateFrom	'半製品取扱開始日
	Dim apstrHanseihinUsableBeginDateTo		'半製品取扱終了日
	Dim apcurOldHanseihinGenka				'半製品原価
	Dim apcurNewHanseihinGenka				'新半製品原価
	'(食材使用設定情報)
	Dim aparrShokuzaiUseTbl()				'食材使用設定リスト配列
	Dim apintShokuzaiUseCnt					'食材使用設定リスト件数
	Dim apstrWorkCreateDate					'ワーク作成日時
	Dim apintMaxCount						'データ表示件数
	Dim aplngRcdNumber						'検索開始レコード位置
	Dim apintSearchResult					'検索結果
	Dim apintShiyouShokuzaiSetteiKubun		'使用食材設定区分
	Dim apintUseTab_ShokuzaiUseSelect		'食材使用選択
	Dim apintUseTab_CodeFrom				'コードFrom
	Dim apintUseTab_CodeTo					'コードTo
	Dim apstrUseTab_Name					'名称
	Dim apintUseTab_Method					'名称指定方法
	'(レシピ情報)
	Dim apintChouriTani						'調理単位CD
	Dim apstrChouriTaniName					'調理単位名称
	Dim apcurChouriRate						'調理倍率
	Dim apcurHaikiRate						'廃棄率
	'(配送部門情報)
	Dim apintHaisouKubun					'配送区分
	Dim apintHaisouBumonCd					'配送部門CD
	Dim apintHaisouBumonIdx					'配送部門
	Dim apstrHaisouBumonName				'配送部門名称
	Dim apintHonbuHaisouPatternCd			'本部配送パターンCD
	Dim apstrHonbuHaisouPatternName			'本部配送パターン名称
	Dim apstrHonbuOptionalHaisouPattern		'本部追加配送パターンCD（配送部門追加配送パターン）
	Dim apstrHonbuOptionalHaisouPatternName	'本部追加配送パターン名称
	Dim apintOldHonbuHaisouPatternCd		'本部配送パターンCD(変更前)
	Dim apstrOldHonbuOptionalHaisouPattern	'本部追加配送パターン(変更前)
	Dim apintHonbuHacchuTani				'本部発注単位
	Dim apstrHonbuHacchuTaniName			'本部発注単位名称
	Dim apcurHonbuHacchuIrisu				'本部発注入数
	Dim apintHonbuZaikoTani					'本部在庫単位（単価単位）
	Dim apintHonbuZaikoTaniName				'本部在庫単位名称
	Dim apstrNewFurikaeTankaBeginDate		'新振替単価開始日
	Dim apcurOldFurikaeTanka				'旧振替単価
	Dim apcurOldFurikaeTankaResult			'旧振替単価（計算値）
	Dim apintOldFurikaeTankaTekiyouKubun	'旧振替単価適用区分
	Dim apcurNewFurikaeTanka				'新振替単価
	Dim apcurNewFurikaeTankaResult			'新振替単価（計算値）
	Dim apintNewFurikaeTankaTekiyouKubun	'新振替単価適用区分
	
	'■変数宣言(FDB関連)
	Dim apintUseSafetyFoodKubun				'食の安心情報サービス使用区分
	Dim apblnShowShowShohinInfo				'商品情報表示ボタン表示フラグ
    Dim apblnShowCmdConfirmFlg              '設定状況確認ボタン表示フラグ
	Dim apstrRegistShohinInfo_GyosyaCd		'FDB(商品情報登録)に渡すGyosyaCd
	Dim apstrRegistShohinInfo_HyojiFlg		'FDB(商品情報登録)に渡すHyojiFlg
	Dim apstrRegistShohinInfo_MakerCd		'FDB(商品情報登録)に渡すMakerCd
	Dim apstrRegistShohinInfo_MakerPrvCd	'FDB(商品情報登録)に渡すMakerPrvCd
	Dim apstrRegistShohinInfo_CmGoodsCd		'FDB(商品情報登録)に渡すCmGoodsCd
	Dim apstrRegistShohinInfo_hidITFCode	'FDB(商品情報登録)に渡すhidITFCode
	Dim apstrShowShohinInfo_GyosyaCd		'FDB(商品情報表示)に渡すGyosyaCd
	Dim apstrShowShohinInfo_MakerCd			'FDB(商品情報表示)に渡すMakerCd
	Dim apstrShowShohinInfo_MakerPrvCd		'FDB(商品情報表示)に渡すMakerPrvCd
	Dim apstrShowShohinInfo_CmGoodsCd		'FDB(商品情報表示)に渡すCmGoodsCd
	Dim apstrShowShohinInfo_hidITFCode		'FDB(商品情報表示)に渡すhidITFCode
	Dim apintShowShohinInfo_FlgSecretHin	'FDB(商品情報表示)に渡すhidflgSecretHin
	Dim apintShowShohinInfo_FlgSecretKak	'FDB(商品情報表示)に渡すhidflgSecretKak
	
	'■変数宣言(現在設定)
	Dim apstrCurrent_KigyoShokuzaiName		'(現在設定)企業食材名称
	Dim apstrCurrent_KigyoShokuzaiKanaName	'(現在設定)企業食材カナ名称
	Dim apstrCurrent_UsableDateFrom			'(現在設定)取扱開始日
	Dim apstrCurrent_UsableDateTo			'(現在設定)取扱終了日
	Dim apintCurrent_DaiBunruiCd			'(現在設定)大分類コード
	Dim apintCurrent_ChuBunruiCd			'(現在設定)中分類コード
	Dim apstrCurrent_DaiBunruiName			'(現在設定)大分類名称
	Dim apstrCurrent_ChuBunruiName			'(現在設定)中分類名称
	Dim apintCurrent_TankaTani				'(現在設定)単価単位（在庫単位）
	Dim apstrCurrent_TankaTaniName			'(現在設定)単価単位名称
	Dim apintCurrent_DecimalHacchu			'(現在設定)小数発注
	Dim apintCurrent_TaxKubun				'(現在設定)消費税区分
	Dim apintCurrent_HacchuKubun			'(現在設定)発注区分
	Dim apintCurrent_ButsuryuKubun			'(現在設定)物流区分
	Dim apintCurrent_ShokuchiKubun			'(現在設定)諸口区分
	Dim apintCurrent_SoubahinKubun			'(現在設定)相場品区分
	
	'■変数宣言(単価関連)
	'(基本情報3・単価1)
	Dim apblnReflectTanka					'単価反映フラグ
	Dim apcurOldHonbuBaika					'本部旧売価
	Dim apcurOldTenpoBaika					'店舗旧売価
	Dim apcurOldTenpoBaikaResult			'店舗旧売価（計算値）
	Dim apintOldTenpoTankaTekiyouKubun		'店舗旧単価適用区分
	Dim apstrNewTankaBeginDate				'新単価開始日
	Dim apstrOld_NewTankaBeginDate			'新単価開始日(変更前)
	Dim apcurNewHonbuBaika					'本部新売価
	Dim apcurNewTenpoBaika					'店舗新売価
	Dim apcurNewTenpoBaikaResult			'店舗新売価（計算値）
	Dim apintNewTenpoTankaTekiyouKubun		'店舗新単価適用区分
	Dim apintHacchuTani						'発注単位
	Dim apstrHacchuTaniName					'発注単位名称
	Dim apcurHacchuIrisu					'発注入数
	Dim apstrShokuzaiBikou					'食材備考
	Dim apcurPrevOldHonbuBaika				'前回本部旧売価
	Dim apcurPrevOldTenpoBaika				'前回店舗旧売価
	Dim apstrPrevNewTankaBeginDate			'前回新単価開始日
	Dim apcurPrevNewHonbuBaika				'前回本部新売価
	Dim apcurPrevNewTenpoBaika				'前回店舗新売価
	Dim apcurForPrevOldHonbuBaika			'待機項目（前回本部旧売価）
	Dim apcurForPrevOldTenpoBaika			'待機項目（前回店舗旧売価）
	Dim apstrForPrevNewTankaBeginDate		'待機項目（前回新単価開始日）
	Dim apcurForPrevNewHonbuBaika			'待機項目（前回本部新売価）
	Dim apcurForPrevNewTenpoBaika			'待機項目（前回店舗新売価）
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
	Dim apcurPrevNewHonbuBaika_2			'前回本部新売価(単価2)
	Dim apcurPrevNewTenpoBaika_2			'前回店舗新売価(単価2)
	Dim apcurForPrevOldHonbuBaika_2			'待機項目（前回本部旧売価(単価2)）
	Dim apcurForPrevOldTenpoBaika_2			'待機項目（前回店舗旧売価(単価2)）
	Dim apcurForPrevNewHonbuBaika_2			'待機項目（前回本部新売価(単価2)）
	Dim apcurForPrevNewTenpoBaika_2			'待機項目（前回店舗新売価(単価2)）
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
	Dim apcurPrevNewHonbuBaika_3			'前回本部新売価(単価3)
	Dim apcurPrevNewTenpoBaika_3			'前回店舗新売価(単価3)
	Dim apcurForPrevOldHonbuBaika_3			'待機項目（前回本部旧売価(単価3)）
	Dim apcurForPrevOldTenpoBaika_3			'待機項目（前回店舗旧売価(単価3)）
	Dim apcurForPrevNewHonbuBaika_3			'待機項目（前回本部新売価(単価3)）
	Dim apcurForPrevNewTenpoBaika_3			'待機項目（前回店舗新売価(単価3)）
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
	Dim apcurCurrent_PrevNewHonbuBaika_3			'(現在設定)前回本部新売価(単価3)
	Dim apcurCurrent_PrevNewTenpoBaika_3			'(現在設定)前回店舗新売価(単価3)
	
	'■変数宣言(セレクトボックス要素用の配列)
	Dim aparrShiiresakiTbl()				'仕入先リスト配列
	Dim apintShiiresakiCnt					'仕入先リスト配列件数
	Dim aparrTaniTbl()						'単位リスト配列
	Dim apintTaniCnt						'単位リスト配列件数
	Dim aparrTanabanTbl()					'棚番リスト配列
	Dim apintTanabanCnt						'棚番リスト配列件数
	Dim aparrHaisouPatternTbl()				'配送パターン配列
	Dim apintHaisouPatternCnt				'配送パターン配列件数
	
	Dim aparrDisplayCount(5)	'表示件数
	aparrDisplayCount(0) = 5
	aparrDisplayCount(1) = 10
	aparrDisplayCount(2) = 15
	aparrDisplayCount(3) = 20
	aparrDisplayCount(4) = 25
	aparrDisplayCount(5) = 50
	
	'■変数宣言(その他)
	Dim apintDataMode						'データモード
	Dim apintSpecialFormatKubun				'食材特殊フォーマット使用フラグ
	Dim apintUseKubun						'使用区分
	Dim apintCurrentUseKubun				'現使用区分
	Dim apstrUpdateDate						'修正日付
	Dim apstrKigyoHaneiDate					'企業反映日付
	Dim apblnKigyoKikakuInin				'企業規格委任フラグ
	Dim apblnShowShokuzaiBunrui				'食材分類現在名称表示フラグ
	Dim apblnExistHacchuControl				'[M_発注ｺﾝﾄﾛｰﾙ]存在フラグ
	Dim apRegistRule						'食材登録ルールマスタデータ
	Dim apblnUseNKaKubun					'N価使用区分
	Dim apintForceReflectTenpoTankaKubun	'店舗単価強制自動反映区分
	Dim apstrCurrentDateTime				'現在日時
	Dim apblnEnableReflectTanka
	Dim apblnExistNewForReflect
	
	Dim apintDefaultDataMode                '初期表示時のデータモード
	apintDefaultDataMode = 0

    Dim apintKowakeNyuryokuRiyouKubun		'小分け入力利用区分
	
	
Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14. 4.15 商品ｽﾃｰﾀｽ「却下」を考慮、半製品取扱開始日・終了日の項目追加 by 安田
'************************************************************************
	
	
	'--------------------------------------------------
	' セッション処理
	'--------------------------------------------------
	'セッションの値設定
	Call cfSessionSet
	'セッションチェック
	If Not cfValidateSessionConnection() Then
		Response.End()
	End If
	'メニュー定義しないそうなので、csCheckUseFunctionはコメントアウト
	'Call csCheckUseFunction(SESSION("PROCID"))
	
	'--------------------------------------------------
	' デバッグモード向け共通処理呼出
	'--------------------------------------------------
	Call csCollectDebugInformation(apblnConst_DebugMode, apDebugInformation)
	
	
	'--------------------------------------------------
	' 処理モード設定
	'--------------------------------------------------
	'前画面からの引継値が存在する場合は取得
	apintDefault_ShoriMode = cfRequestToCInt("hidShoriMode", P_CON_SHORI_MODE_SHOKUZAI_SHONIN)
    apblnShowCmdConfirmFlg = (cfRequestToCStr("hidPopupMotoId") <> "TMFK20" And cfRequestToCStr("hidPopupMotoId") <> "TMFK00")
	apintBefore_ShoriMode  = cfRequestToCInt("hidBeforeShoriMode", apintDefault_ShoriMode)
	apstrCommandName       = cfNullToDefault(cfRequestToCStr("hidCommandName"), "")
	
	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then
		'表示タイトル設定
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_SHOKUZAI_SHONIN
				apstrTitle = "食材承認"
				P_CON_SUB_TITLE_NO = 0
			Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_SHOKUZAI,P_CON_SHORI_MODE_KIGYO_SHOKUZAI_HANSEIHIN,P_CON_SHORI_MODE_KIGYO_SHOKUZAI_NEW, P_CON_SHORI_MODE_KIGYO_SHOKUZAI_FDB
				apstrTitle = "企業食材マスタ"
				P_CON_SUB_TITLE_NO = 1
			Case P_CON_SHORI_MODE_GYOSHA_KIGYO_SHOKUZAI
				apstrTitle = "業者企業食材マスタ"
				P_CON_SUB_TITLE_NO = 2
			Case P_CON_SHORI_MODE_CONFIRM,P_CON_SHORI_MODE_RESULT_MESSAGE
				Select Case apintBefore_ShoriMode
				Case P_CON_SHORI_MODE_SHOKUZAI_SHONIN
					Select Case apstrCommandName
					Case "imgCmdApprove"
						apstrTitle = "食材承認（承認）"
					Case "imgCmdReject"
						apstrTitle = "食材承認（却下）"
					End Select
					P_CON_SUB_TITLE_NO = 0
					P_CON_TITLE_BROWSER = "食材承認"
				Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_SHOKUZAI,P_CON_SHORI_MODE_KIGYO_SHOKUZAI_HANSEIHIN,P_CON_SHORI_MODE_KIGYO_SHOKUZAI_NEW,P_CON_SHORI_MODE_KIGYO_SHOKUZAI_FDB
					apstrTitle = "企業食材マスタ"
					P_CON_SUB_TITLE_NO = 1
					P_CON_TITLE_BROWSER = "企業食材マスタ"
				Case P_CON_SHORI_MODE_GYOSHA_KIGYO_SHOKUZAI
					apstrTitle = "業者企業食材マスタ"
					P_CON_SUB_TITLE_NO = 2
					P_CON_TITLE_BROWSER = "業者企業食材マスタ"
				End Select
		End Select
		P_CON_TITLE_BROWSER = apstrTitle
		apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, apstrLogName, apblnConst_DebugMode)
		
		'処理モードによって行う処理を制御
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_SHOKUZAI_SHONIN
				'食材承認画面の表示前処理を実行
				asInitialize_ShokuzaiShonin()
			Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_SHOKUZAI
				'企業食材マスタ(食材)画面の表示前処理を実行
				asInitialize_KigyoShokuzaiShokuzai()
			Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_HANSEIHIN
				'企業食材マスタ(半製品)画面の表示前処理を実行
				asInitialize_KigyoShokuzaiHanseihin()
			Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_NEW, P_CON_SHORI_MODE_KIGYO_SHOKUZAI_FDB
				'企業食材マスタ(新規登録)画面の表示前処理を実行
				asInitialize_KigyoShokuzaiNew()
			Case P_CON_SHORI_MODE_GYOSHA_KIGYO_SHOKUZAI
				'業者企業食材マスタ画面の表示前処理を実行
				asInitialize_GyoshaKigyoShokuzai()
			Case P_CON_SHORI_MODE_CONFIRM
				'確認画面の表示前処理を実行
				asInitialize_Confirm()
			Case P_CON_SHORI_MODE_RESULT_MESSAGE
				'結果メッセージ画面の表示前処理を実行
				asInitialize_ResultMessage()
			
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
%>

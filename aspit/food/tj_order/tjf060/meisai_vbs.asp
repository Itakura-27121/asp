<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'セレクトボックス要素用配列
	Dim apintDefault_DisplayFlag
	' ⇒【初期表示ﾌﾗｸﾞとして使用】0:伝票登録時、1:伝票訂正、3:返品伝票、差分伝票登録時
	
	'--引継情報--------------------
	Dim aplngSentakuKigyoCD			'企業CD
	Dim aplngSentakuShiireCD		'仕入先CD
	Dim apintTenpoCD				'店舗CD
	Dim aplngDenpyouBangou        	'伝票番号(N,8)
	Dim apintDenKbn					'伝票区分
	Dim	apintShiharaiKbn			'支払区分
	Dim	apintBumonCd				'部門CD
	Dim	aplngKamokuCD				'科目CD
	Dim apstrNouhinDay				'納品日=基点日
	Dim apintNouhinY           		'納品日(年)(N,4)
    Dim apintNouhinM             	'納品日(月)(N,2)
    Dim apintNouhinD             	'納品日(日)(N,2)
	Dim apstrUriageDay				'売上日
    Dim apintUriageY             	'売上日(年)(N,4)
    Dim apintUriageM             	'売上日(月)(N,2)
    Dim apintUriageD             	'売上日(日)(N,2)
	Dim apstrPikkingDay				'ﾋﾟｯｷﾝｸﾞ日
    Dim apintPikkingY            	'ﾋﾟｯｷﾝｸﾞ日(年)(N,4)
    Dim apintPikkingM            	'ﾋﾟｯｷﾝｸﾞ日(月)(N,2)
    Dim apintPikkingD            	'ﾋﾟｯｷﾝｸﾞ日(日)(N,2)
    Dim apintDateTimeY            	'ﾋﾟｯｷﾝｸﾞ日の初期値(年)(N,4)
    Dim aplngHaisouPatternCD		'配送ﾊﾟﾀｰﾝCD
	Dim apstrUsingDay				'使用日
    Dim apintUsingY            	    '使用日(年)(N,4)
    Dim apintUsingM            	    '使用日(月)(N,2)
    Dim apintUsingD            	    '使用日(日)(N,2)
    Dim apintUsingDateTimeY         '使用日の初期値(年)(N,4)
	
	'--ﾍｯﾀﾞｰ部取得情報--------------------
	Dim apNouhinDayLbl				'納品日ラベル
	Dim apUriageDayLbl				'売上日ラベル
	Dim apintTenpoKingakuDispFlg	'店舗金額表示ﾌﾗｸﾞ
	Dim apintTenpoShiireTankaKbn	'店舗仕入単価設定区分
	Dim apintFCKbn					'FC区分
	Dim apintTekiyoUseFlg			'摘要使用ﾌﾗｸﾞ
	Dim apintBikoUseFlg				'備考使用ﾌﾗｸﾞ
	Dim apBikouSelectFlg			'備考セレクトボックス中身ﾌﾗｸﾞ(False:なし、True:あり)
	Dim apBikouList()				'備考リスト(備考セレクトボックスの中身)
    Dim apintSoftoMerit_UseFlg      'ソフメリ対象企業が存在するかどうかの判断フラグ
    Dim apintUsingDateFlg           '使用日利用区分フラグ(0:利用しない、1:利用する（指定無しを許可）、2:利用する（指定無しを許可しない）)
    Dim apintUsingDateDefaultNum    '使用日初期値
	Dim aparrHedderData()			'ヘッダー情報
	Dim aparrMeisaiData()			'明細情報
	Dim	aplngMotoKigyoDenNum		'元企業伝票番号
	Dim	aplngShiireDenNum			'仕入先企業伝票番号(表示用)
'	Dim aplngShiireEigyouCD			'仕入先営業所CD
	Dim aplngDenSumMoneyIn			'伝票合計金額(税込)
	Dim aplngDenSumMoneyOut			'伝票合計金額(税抜)
	Dim aplngSotoSyouhizei			'外税消費税金額
	Dim aplngTenDenSumMoneyIn		'店舗伝票合計金額(税込)
	Dim aplngTenDenSumMoneyOut		'店舗伝票合計金額(税抜)
	Dim aplngTenSotoSyouhizei		'店舗外税消費税金額
	Dim aplngUtiSYouhizei			'内税消費税金額
	Dim aplngTenUtiSyouhizei		'店舗内税消費税金額
	Dim aplngZeiTaisyoMoney			'外税対象金額
	Dim aplngTenZeiTaisyoMoney		'店舗外税対象金額
	Dim apintGoukeiHasuKeta			'合計端数桁
	Dim apintGoukeiHasuKbn			'合計端数処理区分
	Dim apintSyouhiHasuKeta			'消費税端数桁
	Dim apintSyouhiHasuKbn			'消費税端数処理区分
	Dim aplngIsanDenSumMoneyIn		'企業情報：伝票合計金額(税込)
	Dim aplngIsanDenSumMoneyOut		'企業情報：伝票合計金額(税抜)
	Dim aplngIsanSotoSyouhizei		'企業情報：外税消費税
	Dim aplngIsanTenSumMoneyIn		'企業情報：店舗伝票合計金額(税込)
	Dim aplngIsanTenSumMoneyOut		'企業情報：店舗伝票合計金額(税抜)
	Dim aplngIsanTenSotoSyouhizei	'企業情報：店舗外税消費税
	Dim aplngIsanUtiSyouhizei		'企業情報：内税消費税
	Dim aplngIsanTenUtiSyouhizei	'企業情報：店舗内税消費税
	Dim apstrBikoText				'備考
	Dim apstrKoushinDate			'伝票の更新日付
	Dim apstrMstTankaHaneiKbn		'マスタ単価反映区分
	
	'--ボタン・伝票 表示/非表示 制御判断--------------------
	Dim apIsanKeshikomiFlg			'[違算消込]ボタン表示制御
	Dim apDenTorikeshiFlg			'[伝票取消]ボタン表示制御
	Dim apKakuteiFlg				'[確定]ボタン表示制御
	Dim apAllTeiseiFlg				'訂正可否判断(全項目)
	Dim apTankaSyuseiFlg			'単価修正する/しない
	Dim apSubHenFlg					'[差分伝票登録][返品伝票登録]ボタン表示制御
	
	'--消費税関係-------------------------------------------
	 Dim apSyouhizeiTbl()			'消費税関連配列(新消費税開始日,旧消費税率,新消費税率)
	 Dim apSyouhizeiFlg				'消費税表示制御
	 Dim apGenSyouhizeiRate			'現消費税率
	 Dim apSetSyouhizeiRate			'設定された消費税率
	 
	 '--違算関係-----------------------------------------------
	 Dim aplngShiireKamokuCD		'(仕入伝票)科目CD
	 Dim apintShiireSeisanData      '(仕入伝票)精算仕入日
	 Dim apintShiireSyouhizei		'(仕入伝票ｻﾌﾞ)設定された消費税率
	 
	 
	'--その他-----------------------------------------------
	 Dim apintMeisaiCount			'明細情報表示件数
 	 Dim apstrComment               'コメント(S,8)
 	 Dim apintStartMode				'コマンド部の制御
 	 Dim apstrKakuteiEndFlg			'確定押下ﾌﾗｸﾞ
 	 Dim aplngHacchuKigyoCD			'(発注ｺﾝﾄﾛｰﾙ)企業CD


Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'*              : Rev 16.5.27  No.16_007 ホンダ開発(#208)(CLng対応) by 藤本
'*              : Rev 16.9.16  No.16_043 科目チェック機能強化(#623) by 酒匂
'*              : Rev 17.9.25  No.17_040 伝票番号が不正のとき調査用ログを出力 by 松尾
'*              : Rev 18.6.13  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	'--------------------------------------------------
	'【tfj060】初期値設定
	'--------------------------------------------------
	apintTenpoKingakuDispFlg = False			'店舗金額除法:非表示
	apintTekiyoUseFlg		 = 0				'摘要項目:非表示
	apintBikoUseFlg     	 = 0				'備考項目:非表示
	apBikouSelectFlg		 = False			'備考セレクトボックス中身ﾌﾗｸﾞ:中身なし
	
	'ﾍｯﾀﾞｰ情報初期値-------------------------------

	aplngSentakuKigyoCD   = 0							'企業CD
	aplngSentakuShiireCD  = aplngLogonShiiresakiKigyoCd	'仕入先CD
	aplngDenpyouBangou    = 0                           '伝票番号
	aplngMotoKigyoDenNum  = ""	                        '元企業伝票番号
	Select Case agDispPhase
	Case CON_PHASE_NEWHEN, CON_PHASE_HENPIN, CON_PHASE_NEWHENLIST, CON_PHASE_MINEWHENLIST
		apintDenKbn = 1		'伝票区分
	Case Else
		apintDenKbn = 0		'伝票区分
	End Select
	apintShiharaiKbn        = 0	                            '支払区分
	apintBumonCd            = 0	                            '部門CD
	aplngShiireDenNum       = ""                            '仕入先企業伝票番号
	aplngKamokuCD           = 0	                            '科目CD
'	aplngShiireEigyouCD     = 0	                            '仕入先営業所CD
	apintTenpoCD 		    = 0	                            '店舗CD
	aplngHaisouPatternCD    = 0	                            '配送ﾊﾟﾀｰﾝCD
	apstrKitenDay		    = Left(apstrDateTime,10)	    '基点日
	apstrNouhinDay		    = Left(apstrDateTime,10)	    '納品日
	apintNouhinY  		    = CLng(left(apstrDateTime,4))	'セレクトボックスで利用
	apintNouhinM 		    = CLng(mid(apstrDateTime,6,2))
	apintNouhinD 	 	    = CLng(mid(apstrDateTime,9,2))
	apstrUriageDay		    = Left(apstrDateTime,10)	    '売上日
	apintUriageY  		    = CLng(left(apstrDateTime,4))
	apintUriageM 		    = CLng(mid(apstrDateTime,6,2))
	apintUriageD 	 	    = CLng(mid(apstrDateTime,9,2))
	apstrPikkingDay		    = ""	                        'ﾋﾟｯｷﾝｸﾞ日
	apintPikkingY  		    = ""
	apintPikkingM		    = ""
	apintPikkingD		    = ""
	apintDateTimeY  	    = CLng(left(apstrDateTime,4))   
    apintUsingY  		    = ""                            '使用日
    apintUsingM  		    = ""
    apintUsingD  		    = ""
    apintUsingDateTimeY  	= CLng(left(apstrDateTime,4))
    apstrUsingDay           = ""			
	aplngDenSumMoneyIn		= 0
	aplngDenSumMoneyOut		= 0
	aplngSotoSyouhizei	  	= 0
	aplngTenDenSumMoneyIn	= 0
	aplngTenDenSumMoneyOut	= 0
	aplngTenSotoSyouhizei 	= 0
	aplngUtiSYouhizei		= 0
	aplngTenUtiSyouhizei	= 0
	aplngZeiTaisyoMoney		= 0
	aplngTenZeiTaisyoMoney	= 0
	apintGoukeiHasuKeta		= 0	'合計端数桁
	apintGoukeiHasuKbn		= 0	'合計端数処理区分
	apintSyouhiHasuKeta		= 0	'消費税端数桁
	apintSyouhiHasuKbn		= 0	'消費税端数処理区分
	
	aplngIsanDenSumMoneyIn		= 0
	aplngIsanDenSumMoneyOut		= 0
	aplngIsanSotoSyouhizei		= 0
	aplngIsanTenSumMoneyIn		= 0
	aplngIsanTenSumMoneyOut		= 0
	aplngIsanTenSotoSyouhizei	= 0
	aplngIsanUtiSyouhizei		= 0
	aplngIsanTenUtiSyouhizei	= 0
	apstrBikoText				= ""
	apstrKoushinDate			= "" '伝票の更新日付
	apstrMstTankaHaneiKbn	    = 0  'マスタ単価反映区分
    apintSoftoMerit_UseFlg      = P_CON_FLG_SOFTOMERIT_USE_KIGYO_NOTEXIST  'ソフメリ対象企業が存在するかどうかの判断フラグ
    apintUsingDateFlg           = P_CON_FLG_USINGDATE_NO_USE               '使用日を利用するかのフラグ
	
	'ﾎﾞﾀﾝ・伝票 表示/非表示 制御判断-------------------------------
	apIsanKeshikomiFlg	= False		'[違算消込]ﾎﾞﾀﾝ:非表示
	apDenTorikeshiFlg	= False		'[伝票取消]ボタン:非表示
	apKakuteiFlg		= True		'[確定]ボタン;表示
	apAllTeiseiFlg		= True		'訂正可(訂正用全項目)
	apSubHenFlg			= True		'[差分伝票登録][返品伝票登録]ボタン：表示(訂正時のみ)
	
	'--消費税関係-----------------------------------------------
	apSyouhizeiFlg 		= "none"	'消費税率:非表示
	apintMeisaiCount 	= 0			'明細情報表示件数に0をセット
	
	'--違算関係-----------------------------------------------
	 aplngShiireKamokuCD	= 0	 	'(仕入伝票)科目CD
	 apintShiireSeisanData  = 0  	'(仕入伝票)精算仕入日
	 apintShiireSyouhizei	= 0		'(仕入伝票ｻﾌﾞ)設定された消費税率
	
	'--その他-----------------------------------------------
	apTankaSyuseiFlg 	= "0"
	apstrComment     	= ""
	aplngHacchuKigyoCD 	= 0
	apintFCKbn         	= "0"
	
	'--------------------------------------------------
	'【tjf060】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'企業リストの存在チェック
	If Not cfIsExistKigyoList_Shiiresaki(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiKigyoCd, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 1
		Exit sub
	End If
	
	
	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Shiiresaki(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiKigyoCd, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If

	'--------------------------------------------------
	'【tjf060】前画面からの引継値を取得
	'--------------------------------------------------
	apintStartMode = Cstr(Request("hidStartMode"))
	apstrKakuteiEndFlg = Cstr(Request("hidKakuteiEndFlg"))
	
	Select Case agDispPhase
			
			'【売上伝票登録】-------------------------------------------------------
			Case CON_PHASE_NEW
				apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU
				agDataPhase = CON_DATA_NONE

			Case CON_PHASE_NEWLIST, CON_PHASE_MINEWLIST
				apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU
				agDataPhase = CON_DATA_NONE
				If apstrKakuteiEndFlg = "1" Then
					asGetPhaseUpdateNew()
				Else 
			    	asGetPhaseNewList()
           		End If

                '科目違い伝票登録否認区分(M_企業仕入先)により引継科目CDを使用するか判断
                afCheckKamokuHikitsugi()
 	            If apintDefault_ErrCd <> 0 Then
		            Exit Sub
	            End If      
        
			'【返品伝票登録】-------------------------------------------------------
			Case CON_PHASE_NEWHEN
				apintDefault_DisplayFlag =CON_MODE_DENPYO_TOUROKU
				agDataPhase = CON_DATA_NONE
               
           Case CON_PHASE_NEWHENLIST, CON_PHASE_MINEWHENLIST
				apintDefault_DisplayFlag =CON_MODE_DENPYO_TOUROKU
				agDataPhase = CON_DATA_NONE
				If apstrKakuteiEndFlg = "1" Then
					asGetPhaseUpdateNew()
				Else 
              	 	asGetPhaseNewList()
              	End If

                '科目違い伝票登録否認区分(M_企業仕入先)により引継科目CDを使用するか判断
                afCheckKamokuHikitsugi()
 	            If apintDefault_ErrCd <> 0 Then
		            Exit Sub
	            End If     

		'【伝票訂正】-------------------------------------------------------
			Case CON_PHASE_MISYUKKA
				apintDefault_DisplayFlag = CON_MODE_TEISEI
				agDataPhase = CON_DATA_YOTEI
				asGetPhaseTeisei()
			
			Case CON_PHASE_NOMAL
				apintDefault_DisplayFlag = CON_MODE_TEISEI
				agDataPhase = CON_DATA_URIAGE
				asGetPhaseTeisei()
			
			Case CON_PHASE_URIKAGE
				apintDefault_DisplayFlag = CON_MODE_TEISEI
				agDataPhase = CON_DATA_URIAGE
				asGetPhaseUrikake()
				
			Case CON_PHASE_ISAN
				apintDefault_DisplayFlag = CON_MODE_TEISEI
				agDataPhase = CON_DATA_SHIIRE
				asGetPhaseTeisei()
			
			Case CON_PHASE_ISAN_MI
				apintDefault_DisplayFlag = CON_MODE_TEISEI
				agDataPhase = CON_DATA_SHIIRE2
				asGetPhaseTeisei()
				
			'【返品・差分登録】-------------------------------------------------------
			Case CON_PHASE_HENPIN
				apintDefault_DisplayFlag = CON_MODE_HENPIN_SABUN
				agDataPhase = CLng(Request("hidDataPhase"))
			    asGetPhaseTeisei()
		
			Case CON_PHASE_SABUN
				apintDefault_DisplayFlag = CON_MODE_HENPIN_SABUN
				agDataPhase = CLng(Request("hidDataPhase"))
				asGetPhaseTeisei()
				
			'【伝票登録・更新後新規登録】-------------------------------------------------------
			Case CON_PHASE_UPDNEW
				apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU
				agDataPhase = CON_DATA_NONE
				asGetPhaseUpdateNew()

                '科目違い伝票登録否認区分(M_企業仕入先)により引継科目CDを使用するか判断
                afCheckKamokuHikitsugi()
 	            If apintDefault_ErrCd <> 0 Then
		            Exit Sub
	            End If     
		End Select

    If apintDefault_DisplayFlag = CON_MODE_TEISEI Then
        'パラメータチェック
        If Not IsNumeric(aplngDenpyouBangou) Then
            Call asWriteSurveyLog
        ElseIf aplngDenpyouBangou = 0 Then
            Call asWriteSurveyLog
        End If
    End If

	'**************************************************
	'【tjf060】処理
	'**************************************************
	'納品日ラベルのデータ取得
	afGetNouhinDayLabel()
	If apintDefault_ErrCd <> 0 Then
		Exit Sub
	End If
	
	'売上日ラベルのデータ取得
	afGetUriageDayLabel()
	If apintDefault_ErrCd <> 0 Then
		Exit Sub
	End If
	
  '【▼伝票訂正】-------------------------------------------------------------
	If apintDefault_DisplayFlag <> CON_MODE_DENPYO_TOUROKU Then

        ' 【▼発注書兼納品書No.使用判断】
        afHacchushoKenNohinshoNoCheck()

		'ヘッダー情報の取得(仕様書1-0(1))
		afGetHedderData()
		If apintDefault_ErrCd <> 0 Then
			Exit Sub
		End If
		
		If agDispPhase = CON_PHASE_MISYUKKA Then
			If aparrHedderData(CON_HEDDER_SYUKKAKAKUTEI, 0) = "1" Then
				'対象の伝票はっ出荷確定されています。
				apintDefault_ErrCd = 4
				Exit Sub
			End If
		End If
		
		'--------------------------------------------------
		'【tfj060】取得した値をセット(ﾍｯﾀﾞｰ)
		'--------------------------------------------------
		aplngSentakuKigyoCD  = 	aparrHedderData(CON_HEDDER_KIGYO_SHIIRESAKI_CD, 0)	'取得企業CD
		aplngSentakuShiireCD = 	aplngLogonShiiresakiKigyoCd	'ログイン仕入先CD

		'元企業伝票番号
		If apintDefault_DisplayFlag = CON_MODE_HENPIN_SABUN Then
			aplngMotoKigyoDenNum = aplngDenpyouBangou
		Else
			aplngMotoKigyoDenNum = aparrHedderData(CON_HEDDER_S_MOTO_DEN_NUM, 0)
		End If
		
		If apintDefault_DisplayFlag = CON_MODE_TEISEI Then
			'伝票区分
			apintDenKbn          = aparrHedderData(CON_HEDDER_S_DEN_KUBUN, 0)
		End If
		'支払区分
		apintShiharaiKbn     = aparrHedderData(CON_HEDDER_S_SHIHARAI_KUBUN, 0)
		'店舗CD
		apintTenpoCD         = aparrHedderData(CON_HEDDER_TENPO_CD, 0)
		'部門CD
		apintBumonCd         = aparrHedderData(CON_HEDDER_BUMON_CD, 0)
		'仕入先企業伝票番号
		If aparrHedderData(CON_HEDDER_S_HACCHU_DAY, 0) = "" And aparrHedderData(CON_HEDDER_S_SHIIRESAKI_DEN_NUM, 0) <> "0" And  apintDefault_DisplayFlag = CON_MODE_TEISEI Then
			aplngShiireDenNum = aparrHedderData(CON_HEDDER_S_SHIIRESAKI_DEN_NUM, 0)
	'	ElseIf aparrHedderData(CON_HEDDER_S_KOUSHIN_FLG, 0) = "9" Then
	'		aplngShiireDenNum = "返品新規"
		End If
		'科目CD
		aplngKamokuCD        = aparrHedderData(CON_HEDDER_S_KAMOKU_CD, 0)
		'仕入先営業所CD
	'	aplngShiireEigyouCD   = aparrHedderData(CON_HEDDER_SHIIRE_EIGYO_CD, 0)
		'配送ﾊﾟﾀｰﾝCD
		aplngHaisouPatternCD = aparrHedderData(CON_HEDDER_SUB_HAISOU_PATTERN_CD, 0)
		'納品日
		apstrKitenDay		 = aparrHedderData(CON_HEDDER_S_SYUKKA_DAY, 0)
		apstrNouhinDay		 = aparrHedderData(CON_HEDDER_S_SYUKKA_DAY, 0)
		apintNouhinY  		 = CLng(left(aparrHedderData(CON_HEDDER_S_SYUKKA_DAY, 0),4))		'セレクトボックスで利用
		apintNouhinM 		 = CLng(mid(aparrHedderData(CON_HEDDER_S_SYUKKA_DAY, 0),6,2))
		apintNouhinD 	 	 = CLng(mid(aparrHedderData(CON_HEDDER_S_SYUKKA_DAY, 0),9,2))
		'売上日
		apstrUriageDay		 = aparrHedderData(CON_HEDDER_S_URIAGE_DAY, 0)
		apintUriageY  		 = CLng(left(aparrHedderData(CON_HEDDER_S_URIAGE_DAY, 0),4))
		apintUriageM 		 = CLng(mid(aparrHedderData(CON_HEDDER_S_URIAGE_DAY, 0),6,2))
		apintUriageD 	 	 = CLng(mid(aparrHedderData(CON_HEDDER_S_URIAGE_DAY, 0),9,2))
		'ﾋﾟｯｷﾝｸﾞ日
		If aparrHedderData(CON_HEDDER_SUB_PIKKING_DAY, 0) <> "" Then
			apstrPikkingDay		 = aparrHedderData(CON_HEDDER_SUB_PIKKING_DAY, 0)
			apintPikkingY  		 = CLng(left(aparrHedderData(CON_HEDDER_SUB_PIKKING_DAY, 0),4))
			apintPikkingM		 = cfZeroFmt(CLng(mid(aparrHedderData(CON_HEDDER_SUB_PIKKING_DAY, 0),6,2)), 2)
			apintPikkingD		 = cfZeroFmt(CLng(mid(aparrHedderData(CON_HEDDER_SUB_PIKKING_DAY, 0),9,2)), 2)
			apintDateTimeY		 = CLng(left(aparrHedderData(CON_HEDDER_SUB_PIKKING_DAY, 0),4))
		Else
			apintDateTimeY		 = CLng(left(aparrHedderData(CON_HEDDER_S_URIAGE_DAY, 0),4))
		End If
        '使用日
        apstrUsingDay=aparrHedderData(CON_HEDDER_USING_DATE, 0)
        If aparrHedderData(CON_HEDDER_USING_DATE, 0) <> "0000/00/00" Then
            If Trim(aparrHedderData(CON_HEDDER_USING_DATE, 0)) <> "" Then
                apintUsingY     = CLng(left(aparrHedderData(CON_HEDDER_USING_DATE, 0),4))
                apintUsingM     = cfZeroFmt(CLng(mid(aparrHedderData(CON_HEDDER_USING_DATE, 0),6,2)), 2)       	    
                apintUsingD     = cfZeroFmt(CLng(mid(aparrHedderData(CON_HEDDER_USING_DATE, 0),9,2)), 2)   
        	    apintUsingDateTimeY = CLng(left(aparrHedderData(CON_HEDDER_USING_DATE, 0),4))
            End If
        End If

		'合計端数処理区分
		apintGoukeiHasuKbn 		= Mid(aparrHedderData(CON_HEDDER_SYORI_KUBUN, 0), 1, 1)
		'合計端数桁
		apintGoukeiHasuKeta		= Mid(aparrHedderData(CON_HEDDER_SYORI_KUBUN, 0), 2, 1)
		'消費税端数処理区分
		apintSyouhiHasuKbn		= Mid(aparrHedderData(CON_HEDDER_SYORI_KUBUN, 0), 3, 1)
		'消費税端数桁
		apintSyouhiHasuKeta		= Mid(aparrHedderData(CON_HEDDER_SYORI_KUBUN, 0), 4, 1)
		'備考
		apstrBikoText			= aparrHedderData(CON_HEDDER_URIAGE_BIKOU,0)
		'更新日付
		apstrKoushinDate 		= aparrHedderData(CON_HEDDER_S_KOUSHIN_DATE, 0)
		'発注ｺﾝﾄﾛｰﾙ企業CD
		aplngHacchuKigyoCD		= aparrHedderData(CON_HEDDER_HACCHU_KIGYOCD,0) 
		
		If apintDefault_DisplayFlag = CON_MODE_TEISEI Then
			'外税消費税
			aplngSotoSyouhizei		= FormatNumber(aparrHedderData(CON_HEDDER_S_DEN_ZEI_SYOUHIZEI, 0),0,-1,0,-1)
			'店舗外税消費税
			aplngTenSotoSyouhizei   = FormatNumber(aparrHedderData(CON_HEDDER_S_TENPO_ZEI_SYOUHIZEI, 0),0,-1,0,-1)
			'外税対象金額
			aplngZeiTaisyoMoney		= aparrHedderData(CON_HEDDER_S_DEN_ZEI_TAISYO, 0)
			'店舗外税対象金額
			aplngTenZeiTaisyoMoney	= aparrHedderData(CON_HEDDER_S_TENPO_ZEI_TAISYO, 0)
			'内税消費税金額
			aplngUtiSYouhizei		= aparrHedderData(CON_HEDDER_SUB_UTIZEI_SYOUHIZEI, 0)
			'店舗内税消費税金額
			aplngTenUtiSyouhizei	= aparrHedderData(CON_HEDDER_SUB_TENPO_UTIZEI_SYOUHIZEI, 0)

			aplngDenSumMoneyIn		= ""
			aplngDenSumMoneyOut		= ""
			aplngTenDenSumMoneyIn	= ""
			aplngTenDenSumMoneyOut	= ""

			aplngIsanDenSumMoneyIn		= ""
			aplngIsanDenSumMoneyOut		= ""
			aplngIsanTenSumMoneyIn	= ""
			aplngIsanTenSumMoneyOut	= ""

			'外税消費税(仕入伝票)
			aplngIsanSotoSyouhizei		= FormatNumber(aparrHedderData(CON_HEDDER_SHIIRE_DEN_ZEI_SYOUHIZEI, 0),0,-1,0,-1)
			'店舗外税消費税(仕入伝票)
			aplngIsanTenSotoSyouhizei   = FormatNumber(aparrHedderData(CON_HEDDER_SHIIRE_TENPO_ZEI_SYOUHIZEI, 0),0,-1,0,-1)
			'内税消費税金額(仕入伝票)
			aplngIsanUtiSyouhizei		= aparrHedderData(CON_HEDDER_SHIIRE_UTI_SYOUHIZEI, 0)
			'店舗内税消費税金額(仕入伝票)
			aplngIsanTenUtiSyouhizei	= aparrHedderData(CON_HEDDER_SHIIRE_TEN_UTI_SYOUHIZEI, 0)
		End If
		'マスタ単価反映区分
		apstrMstTankaHaneiKbn  = aparrHedderData(CON_HEDDER_M_TANKA_JIDO_HANEI_KBN, 0)
		
		'--違算関係-----------------------------------------------
		 aplngShiireKamokuCD	= aparrHedderData(CON_HEDDER_SHIIRE_KAMOKUCD,0)	 		'(仕入伝票)科目CD
		 apintShiireSeisanData  = aparrHedderData(CON_HEDDER_SEISAN_SHIIRE_DAY,0)	 	'(仕入伝票)精算仕入日
		 apintShiireSyouhizei	= aparrHedderData(CON_HEDDER_SHIIRE_SYOUHIZEI,0) 		'(仕入伝票ｻﾌﾞ)設定された消費税率
		
		
		'----------------------------------------------------------------------------------------------------
		
		'明細情報の取得(仕様書1-0(3))
		afGetMeisaiData()
		If apintDefault_ErrCd <> 0 Then
			Exit Sub
		End If
		
		'消費税率の取得(仕様書0-8)
		
		'伝票制御情報の取得(仕様書1-0(4))
		
	  '【▼店舗金額情報表示判断】
		'店舗仕入単価設定区分取得
		afGetTenpoShiireTankaSetteiKbn()
		If apintDefault_ErrCd <> 0 Then
			Exit Sub
		End If
		
		'FC区分取得
		apintFCKbn = aparrHedderData(CON_HEDDER_FC_KUBUN, 0)

		'店舗金額情報の表示制御
		If apintTenpoShiireTankaKbn <> "1" And apintFCKbn = "1" Then
			apintTenpoKingakuDispFlg = True
		End If

		
		If apintDefault_DisplayFlag = CON_MODE_HENPIN_SABUN Then
			aplngDenpyouBangou = "0"
		
		Else
			If (agDispPhase <> CON_PHASE_ISAN And agDispPhase <> CON_PHASE_ISAN_MI) Then
			  '【▼違算消込ボタン判断】
				afIsanKeshikomiBtnJudge()
				
			  '【▼伝票取消ボタン判断】
				afDenTorikeshiBtnJudge()
				
			  '【▼確定ボタン判断】
				afKakuteiBtnJudge()
			 
			  '【▼訂正可否判断】
				afTeiseiJudge()
				If apintDefault_ErrCd <> 0 Then
					Exit Sub
				End If
				
				'▼コメント制御
				asGetMessage()
			Else
				apAllTeiseiFlg = False
				apIsanKeshikomiFlg	= False		'[違算消込]ﾎﾞﾀﾝ:非表示
				apDenTorikeshiFlg	= False		'[伝票取消]ボタン:
				apTankaSyuseiFlg    = "1"		'明細部:ﾗﾍﾞﾙ表示
				
				'【▼確定ボタン判断】
				afKakuteiBtnJudge()
				
				'▼コメント制御
				asGetMessage()
			End If

		End If
	End If
  '【▲伝票訂正】-------------------------------------------------------------
	
	'▼消費税率取得
	asGetSyouhizeiRate()
	If apintDefault_ErrCd <> 0 Then
		Exit Sub
	End If
	
			
	 '【▼備考・摘要使用判断】
	afTekiyoCheck()
	If apintDefault_ErrCd <> 0 Then
		Exit Sub
	End If
	
	If agDispPhase = CON_PHASE_UPDNEW Then
		agDispPhase = CON_PHASE_NEW
	End If
		
End Sub
%>



<%
Sub asGetPhaseNewList()
'************************************************************************
'*  関数名      : Sub asGetPhaseNewList
'*  機能概要    : 検品・未検品一覧kから新規伝票への値引継
'*  引数        : 
'*  戻り値      : 
'*  備考        :
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************

  	If  Request("hidYear") <> "" Then
  		'【基点日】----------------------
  		apstrKitenDay = Request("hidYear") + "/" + cfZeroFmt(Request("hidMonth"), 2) + "/" + cfZeroFmt(Request("hidDay"), 2)
  		
  		'【納品日】----------------------
		apstrNouhinDay = Request("hidYear") + "/" + cfZeroFmt(Request("hidMonth"), 2) + "/" + cfZeroFmt(Request("hidDay"), 2)
		apintNouhinY   = Request("hidYear")
		apintNouhinM   = cfZeroFmt(Request("hidMonth"), 2)
		apintNouhinD   = cfZeroFmt(Request("hidDay"), 2)
		
		'【売上日】----------------------
		apstrUriageDay = Request("hidYear") + "/" + cfZeroFmt(Request("hidMonth"), 2) + "/" + cfZeroFmt(Request("hidDay"), 2)
		apintUriageY   = Request("hidYear")
		apintUriageM   = cfZeroFmt(Request("hidMonth"), 2)
		apintUriageD   = cfZeroFmt(Request("hidDay"), 2)
		
		'【ﾋﾟｯｷﾝｸﾞ日の年範囲】----------------------
		apintDateTimeY		 = Request("hidYear")
	ElseIf	Request("hidUriageDay") <> "" Then
		'【売上日】----------------------
		apstrUriageDay = Request("hidUriageDay")
		apintUriageY   = Left(Request("hidUriageDay"),4)
		apintUriageM   = Mid(Request("hidUriageDay"),6,2)
		apintUriageD   = Right(Request("hidUriageDay"),2)

		'【基点日】----------------------
		apstrKitenDay = Request("hidNouhinDay")
		
	  '【納品日】----------------------
		apstrNouhinDay = Request("hidNouhinDay")
		apintNouhinY   = Left(Request("hidNouhinDay"),4)
		apintNouhinM   = Mid(Request("hidNouhinDay"),6,2)
		apintNouhinD   = Right(Request("hidNouhinDay"),2)

		'【ﾋﾟｯｷﾝｸﾞ日】----------------------
		apstrPikkingDay = Request("hidPikkingDay")
		apintPikkingY   = Left(Request("hidPikkingDay"),4)
		apintPikkingM   = Mid(Request("hidPikkingDay"),6,2)
		apintPikkingD   = Right(Request("hidPikkingDay"),2)
	End If
	
  '【企業CD】----------------------
	aplngSentakuKigyoCD = Request("hidKigyoCD")
  '【店舗CD】----------------------
	apintTenpoCD        = Request("hidTenpoCD")
  '【科目CD】----------------------
	aplngKamokuCD       = Request("hidKamokuCD")
  '【配送ﾊﾟﾀｰﾝCD】----------------------
	aplngHaisouPatternCD       = Request("hidHaisouPatternCD")
	
End Sub
%>

<%
Sub asGetPhaseUpdateNew()
'************************************************************************
'*  関数名      : Sub asGetPhaseUpdateNew
'*  機能概要    : 登録・更新から新規登録への値引継
'*  引数        : 
'*  戻り値      : 
'*  備考        :
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
	'【入金区分】----------------------
	apintShiharaiKbn = Request("hidShiharaiKbn")
	
	'【売上日】----------------------
	apstrUriageDay = Request("hidUriageDay")
	apintUriageY   = Left(Request("hidUriageDay"),4)
	apintUriageM   = Mid(Request("hidUriageDay"),6,2)
	apintUriageD   = Right(Request("hidUriageDay"),2)
	
	
	'【基点日】----------------------
	apstrKitenDay = Request("hidNouhinDay")
	
  '【納品日】----------------------
	apstrNouhinDay = Request("hidNouhinDay")
	apintNouhinY   = Left(Request("hidNouhinDay"),4)
	apintNouhinM   = Mid(Request("hidNouhinDay"),6,2)
	apintNouhinD   = Right(Request("hidNouhinDay"),2)

	'【ﾋﾟｯｷﾝｸﾞ日】----------------------
	apstrPikkingDay = Request("hidPikkingDay")
	apintPikkingY   = Left(Request("hidPikkingDay"),4)
	apintPikkingM   = Mid(Request("hidPikkingDay"),6,2)
	apintPikkingD   = Right(Request("hidPikkingDay"),2)
	
  '【企業CD】----------------------
	aplngSentakuKigyoCD = Request("hidKigyoCD")
  '【店舗CD】----------------------
	apintTenpoCD        = Request("hidTenpoCD")
  '【科目CD】----------------------
	aplngKamokuCD       = Request("hidKamokuCD")
  '【部門CD】----------------------
	apintBumonCd       = Request("hidBumonCD")
  '【配送ﾊﾟﾀｰﾝCD】----------------------
	aplngHaisouPatternCD   = Request("hidHaisouPatternCD")
  '【伝票区分】----------------------
	apintDenKbn          = Request("hidDenKbn")
	
End Sub
%>
<%
Sub asGetPhaseTeisei()
'************************************************************************
'*  関数名      : Sub asGetPhaseTeisei
'*  機能概要    : 未出荷一覧・出荷確定一覧
'*  引数        : 
'*  戻り値      : 
'*  備考        :
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
  '【企業CD】----------------------
	aplngSentakuKigyoCD = Request("hidKigyoCD")
  '【企業伝票CD】------------------
	aplngDenpyouBangou  = Request("hidDenpyoNo")
End Sub
%>
<%
Sub asGetPhaseUrikake()
'************************************************************************
'*  関数名      : Sub asGetPhaseUrikake
'*  機能概要    : 売掛明細照会
'*  引数        : 
'*  戻り値      : 
'*  備考        :
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
  '【企業CD】----------------------
	aplngSentakuKigyoCD = Request("hidSelectKigyoCd")
  '【企業伝票CD】------------------
	aplngDenpyouBangou  = Request("hidDenpyoNo")
End Sub
%>
<%
Sub asGetSyouhizeiRate()
'************************************************************************
'*	関数名			: asGetSyouhizeiRate
'*	機能概要		: 消費税率取得
'*	引数			: 
'*	備考			:
'*  更新履歴        : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xListCnt
	Dim xintResult

	Set xParameterList = New ParameterList

	'消費税率ｾｯﾄ
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " 	  新消費税開始日"
	xSql = xSql & "		 ,新消費税率"
	xSql = xSql & "	 	 ,旧消費税率"
	xSql = xSql & " FROM  M_ｺﾝﾄﾛｰﾙ"
	xSql = xSql & " WHERE ID=1"

	'SQL実行
	xintResult = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, apSyouhizeiTbl, "asGetSyouhizeiRate(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	
	Select Case xintResult
	Case SQL_NG
		Set xParameterList = Nothing
		apintDefault_ErrCd = 99
		Exit Sub
	Case  SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
		Set xParameterList = Nothing
		apintDefault_ErrCd = 99
		Exit Sub
	End Select
	
	'正常
	'消費税率の画面表示
	If apstrNouhinDay < apSyouhizeiTbl(0, 0) And apSyouhizeiTbl(0, 0) <= apstrUriageDay Then
		'表示
		apSyouhizeiFlg = "block"
	Else
		'非表示
		apSyouhizeiFlg = "none"
	End If
	
	'現消費税率の取得
	If apSyouhizeiTbl(0,0) > apstrUriageDay  Then
		apSetSyouhizeiRate = apSyouhizeiTbl(2,0)	'旧消費税率
		apGenSyouhizeiRate = apSyouhizeiTbl(2,0)
	Else
		apSetSyouhizeiRate = apSyouhizeiTbl(1,0)	'新消費税率
		apGenSyouhizeiRate = apSyouhizeiTbl(1,0)
	End If
	
	'登録されている消費税の取得
	If apintDefault_DisplayFlag <> CON_MODE_DENPYO_TOUROKU Then
		If aparrHedderData(CON_HEDDER_SUB_SYOUHIZEI ,0) <> "0" Then
			apSetSyouhizeiRate = aparrHedderData(CON_HEDDER_SUB_SYOUHIZEI ,0)
		End If
	End If
	
	If agDispPhase = CON_PHASE_UPDNEW Then
		apSetSyouhizeiRate = Request("hidSetSyouhizei")
	End If

End Sub
%>


<%
Sub afGetNouhinDayLabel()
'************************************************************************
'*  関数名      : Sub afGetNouhinDayLabel
'*  機能概要    : 納品日ラベルのデータ取得
'*  引数        : 
'*  戻り値      : 
'*  備考        :
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xNouhinDayCnt
	Dim xNouhinDayTbl()

	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " 置換ﾗﾍﾞﾙ"
	xSql = xSql & " FROM MNT_特別ﾗﾍﾞﾙ置換"
	xSql = xSql & " WHERE 企業区分 = ?"
	xSql = xSql & " AND   企業CD   = ?"
	Call xParameterList.AddNumeric(apstrComType, 1, 0)					'利用者区分:Numeric(1, 0)
	Call xParameterList.AddNumeric(aplngLogonShiiresakiKigyoCd, 8, 0)	'仕入先/企業CD:Numeric(8, 0)
	xSql = xSql & " AND   元ﾗﾍﾞﾙ = '納品日'"

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xNouhinDayCnt, xNouhinDayTbl, "afGetNouhinDayLabel(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
	Case SQL_DATA_NONE
		apNouhinDayLbl = "納品日"
	Case Else
		apNouhinDayLbl = xNouhinDayTbl(0, 0)
	End Select
	Set xParameterList = Nothing
End Sub
%>

<%
Sub afGetUriageDayLabel()
'************************************************************************
'*  関数名      : Sub afGetUriageDayLabel
'*  機能概要    : 売上日ラベルデータ取得
'*  引数        : 
'*  戻り値      : 
'*  備考        :
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xUriageDayCnt
	Dim xUriageDayTbl()
		
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " 置換ﾗﾍﾞﾙ"
	xSql = xSql & " FROM MNT_特別ﾗﾍﾞﾙ置換"
	xSql = xSql & " WHERE 企業区分 = ?"
	xSql = xSql & " AND   企業CD   = ?"
	Call xParameterList.AddNumeric(apstrComType, 1, 0)					'利用者区分:Numeric(1, 0)
	Call xParameterList.AddNumeric(aplngLogonShiiresakiKigyoCd, 8, 0)	'仕入先/企業CD:Numeric(8, 0)
	xSql = xSql & " AND   元ﾗﾍﾞﾙ = '売上日'"
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xUriageDayCnt, xUriageDayTbl, "afGetUriageDayLabel(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
	Case SQL_DATA_NONE
		apUriageDayLbl = "売上日"
	Case Else
		apUriageDayLbl = xUriageDayTbl(0,0)

	End Select
	Set xParameterList = Nothing
	
End Sub
%>

<%
Sub afGetTenpoShiireTankaSetteiKbn()
'************************************************************************
'*  関数名      : Function afGetTenpoShiireTankaSetteiKbn
'*  機能概要    : 店舗仕入先単価設定区分取得(M_企業仕入先)
'*  引数        : 
'*  戻り値      : 
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTenpoShiireTankaKbnCnt
	Dim xTenpoShiireTankaKbnTbl()

	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " 店舗仕入単価設定区分"
	xSql = xSql & " FROM M_企業仕入先"
	xSql = xSql & " WHERE 企業CD   = ?"
	xSql = xSql & " AND   仕入先CD = ?"
	Call xParameterList.AddNumeric(aplngSentakuKigyoCD, 8, 0)	'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngSentakuShiireCD, 8, 0)	'仕入先CD:Numeric(8, 0)

	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTenpoShiireTankaKbnCnt, xTenpoShiireTankaKbnTbl, "afGetTenpoShiireTankaSetteiKbn(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
	Case SQL_DATA_NONE
		apintDefault_ErrCd = 99
	Case Else
		apintTenpoShiireTankaKbn = xTenpoShiireTankaKbnTbl(0,0)
	End Select
	
	Set xParameterList = Nothing
	
End Sub
%>

<%
Sub afTekiyoCheck()
'************************************************************************
'*	関数名			: afTekiyoCheck() 
'*	機能概要		: 備考情報の表示制御
'*	引数			: 
'*	戻り値			: 
'*	備考			: 
'*  更新履歴        : Rev 14. 3. 6 新規作成 by安田
'*                  : Rev 16.5.27  No.16_007 ホンダ開発(#208)(CLng対応) by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xintResult
	Dim xListCnt
	Dim xBikouTekiyouTbl()
	Dim	xintBikouKbn		'備考区分


	If apintDefault_DisplayFlag <> CON_MODE_DENPYO_TOUROKU Then
	'-【伝票訂正】------------------------
		Set xParameterList = New ParameterList
		
		xSql = ""
		xSql = xSql & " SELECT 摘要区分"
		xSql = xSql & "		  ,備考区分"
		xSql = xSql & " FROM   M_摘要管理 "
		xSql = xSql & " WHERE  企業CD   = ? "
		xSql = xSql & " AND    仕入先CD = ? "
		Call xParameterList.AddNumeric(aplngSentakuKigyoCD, 8, 0)		'企業CD:Numeric(8, 0)
		Call xParameterList.AddNumeric(aplngSentakuShiireCD, 8, 0)		'仕入先CD:Numeric(8, 0)

		'SQL実行
		xintResult = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xBikouTekiyouTbl, "afTekiyoCheck(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
		
		Select Case xintResult
		Case SQL_NG
			Set xParameterList = Nothing
			apintDefault_ErrCd = 99
			Exit Sub
		Case  SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
		  '【備考区分】---------------------------
			xintBikouKbn		= 0
		  '【摘要使用ﾌﾗｸﾞ】------------------------
  			apintTekiyoUseFlg 	= 0
			Exit Sub
		Case else
		'正常
		  '【備考区分】--------------------------
			xintBikouKbn	= xBikouTekiyouTbl(1,0)
		  '【摘要使用ﾌﾗｸﾞ】----------------------
  			apintTekiyoUseFlg = CLng(xBikouTekiyouTbl(0,0))
		End Select
	
		'▼備考使用判断
		If CLng(xintBikouKbn) = 1 Then
		  '【備考使用ﾌﾗｸﾞ】----------------------
			apintBikoUseFlg = 1
		Else
		  '【備考使用ﾌﾗｸﾞ】----------------------
			apintBikoUseFlg	= 0
		End If
	
	End If
	
	'▼備考リストの取得
	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " SELECT  企業CD "
	xSql = xSql & "       , 仕入先CD "
	xSql = xSql & "       , 備考CD "
	xSql = xSql & "       , 備考名称 "
	xSql = xSql & "       , 備考文言 "
	xSql = xSql & " FROM   M_備考名称 "
	xSql = xSql & " WHERE  仕入先CD = ? "
	Call xParameterList.AddNumeric(aplngLogonShiiresakiKigyoCd, 8, 0)	'仕入先CD:Numeric(8, 0)

	'SQL実行
	xintResult = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, apBikouList, "afTekiyoCheck(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)

	Select Case xintResult
	Case SQL_NG
		Set xParameterList = Nothing
		apintDefault_ErrCd = 99
		Exit Sub
	Case SQL_DATA_NONE	'セレクトボックス中身なし
		apBikouSelectFlg = False
	Case Else			'セレクトボックス中身あり
		apBikouSelectFlg = True
	End Select

End Sub
%>


<%
Sub afHacchushoKenNohinshoNoCheck()
'************************************************************************
'*	関数名			: afHacchushoKenNohinshoNoCheck() 
'*	機能概要		: 発注書兼納品書No.の表示制御ﾌﾗｸﾞ取得
'*	引数			: 無し
'*	戻り値			: 無し
'*	備考			: 
'*  更新履歴        : Rev 16.5.27  No.16_007 ホンダ開発(#208) by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xintResult

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " SELECT 'X' "
	xSql = xSql & "   FROM M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
	xSql = xSql & " WHERE  M_発注ｺﾝﾄﾛｰﾙ.企業CD = ? "
	Call xParameterList.AddNumeric(aplngSentakuKigyoCD, 8, 0)	'企業CD:Numeric(8, 0)
	xSql = xSql & "   AND M_発注ｺﾝﾄﾛｰﾙ.ｿﾌﾒﾘ使用ﾌﾗｸﾞ = 1 "

	'SQL実行
	xintResult = cfIsExistData_Param(xSql, xParameterList , "afTekiyoCheck(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)

	Select Case xintResult
	Case SQL_NG
		Set xParameterList = Nothing
		apintDefault_ErrCd = 99
		Exit Sub
	Case SQL_DATA_NONE	'発注書兼納品書No.非表示
		apintSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_NOTEXIST
	Case Else			'発注書兼納品書No.表示
		apintSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST
	End Select
End Sub
%>



<%
Sub afGetHedderData()
'************************************************************************
'*  関数名      : Sub afGetHedderData
'*  機能概要    : ヘッダー情報の取得
'*  引数        : 
'*  戻り値      : 
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'*              : Rev 14. 8. 1 買掛締チェックで利用するビューを変更 by 鈴木
'*              : Rev 18. 6.13 No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'*  		    : Rev 18.9.26  No.18_049 タイムアウト・内部エラー改善(s-894) by 松尾み
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xListCnt
	Dim xTblNm
	Dim xSeniFlg


	If agDataPhase = CON_DATA_URIAGE Then
	'出荷伝票一覧、買掛明細照合から遷移
		xTblNm = "S_売上伝票"
		xSeniFlg = 1
	ElseIf agDataPhase = CON_DATA_YOTEI Then
	'未出荷伝票一覧から遷移時
		xTblNm = "S_入出荷予定伝票"
		xSeniFlg = 2
	Else
	'違算消込処理時
		xTblNm = "S_仕入伝票"
		xSeniFlg = 3
	End If
	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "		  " & xTblNm & "HF.企業伝票番号 "
	xSql = xSql & "		  ," & xTblNm & "HF.元企業伝票番号 "
	xSql = xSql & "		  ," & xTblNm & "HF.伝票区分 "
	xSql = xSql & "		  ," & xTblNm & "HF.支払区分 "
	If xSeniFlg = 2 Or xSeniFlg = 3 Then
		xSql = xSql & "	  ," & xTblNm & "HF.仕入日 "
		xSql = xSql & "	  ," & xTblNm & "HF.精算仕入日 "
	Else
		xSql = xSql & "	  ," & xTblNm & "HF.出荷日 "
		xSql = xSql & "	  ," & xTblNm & "HF.売上日 "
	End If
	xSql = xSql & "	 	  ,M_企業.企業略称 "
	xSql = xSql & "		  ,M_店舗.店舗名称 "
	xSql = xSql & "		  ,M_部門.部門名称 "
	xSql = xSql & "		  ,M_科目.科目名称 "
	xSql = xSql & "		  ," & xTblNm & "HF.店舗伝票合計金額 "
	xSql = xSql & "		  ," & xTblNm & "HF.店舗伝票外税対象金額 "
	xSql = xSql & "		  ," & xTblNm & "HF.店舗伝票外税消費税金額 "
	xSql = xSql & "		  ," & xTblNm & "HF.伝票合計金額 "
	xSql = xSql & "		  ," & xTblNm & "HF.伝票外税対象金額 "
	xSql = xSql & "		  ," & xTblNm & "HF.伝票外税消費税金額 "
	xSql = xSql & "		  ,M_企業.企業CD "
	xSql = xSql & "		  ,STR(M_店舗.FC区分,1)+REPLACE(STR(M_店舗.店舗CD,4),' ',0)+STR(IsNull(M_企業仕入先.店舗仕入単価設定区分,0),1) "
	xSql = xSql & "		  ,M_店舗.店舗CD "
	xSql = xSql & "		  ,M_部門.部門CD "
	xSql = xSql & "		  ," & xTblNm & "HF.仕入先営業所CD "
	If xSeniFlg = 2 Or xSeniFlg = 3 Then
		xSql = xSql & "	  , IsNull(" & xTblNm & "HF.仕入先伝票番号, 0) "
	Else
		xSql = xSql & "	  , IsNull(" & xTblNm & "HF.仕入先企業伝票番号, 0) "
	End If
	xSql = xSql & "		  ," & xTblNm & "HF.科目CD "
	xSql = xSql & "		  , IsNull(" & xTblNm & "HF.発注日, '') "
	If xSeniFlg = 1 Or xSeniFlg = 2 Then
	xSql = xSql & "		  ," & xTblNm & "HF.更新日付 "
	ElseIf agDataPhase = CON_DATA_SHIIRE2 Then
		xSql = xSql & "		  , S_入出荷予定伝票HF.更新日付 "
	Else
		xSql = xSql & "		  , S_売上伝票HF.更新日付 "
	End If
	xSql = xSql & "		  ,M_店舗.FC区分 "
	xSql = xSql & "		  ," & xTblNm & "HF.更新ﾌﾗｸﾞ "	
	If xSeniFlg = 1  And apintDefault_DisplayFlag = CON_MODE_HENPIN_SABUN Then
		xSql = xSql & "	  ,'' "
	Else
		xSql = xSql & "	  ,S_仕入伝票HF.精算仕入日 "
	End If
	If xSeniFlg = 3 Then
		xSql = xSql & "	  ,S_入出荷予定伝票HF.更新日付 "
	Else
		xSql = xSql & "	  ," & xTblNm & "HF.更新日付 "
	End If
	'検品ﾌﾗｸﾞ
	If xSeniFlg = 2 Then	
		xSql = xSql & "	  ," & xTblNm & "HF.検品ﾌﾗｸﾞ "
	ElseIf xSeniFlg = 3 Then
		xSql = xSql & "	  ,1 "	'検品済
	Else
		xSql = xSql & "	  ,ISNULL(S_仕入伝票HF.企業伝票番号, '0') "
	End If
	
	If xSeniFlg = 1 Then
		xSql = xSql & "	  ,	CASE WHEN IsNull(S_仕入伝票HF.店舗伝票合計金額+S_仕入伝票HF.店舗伝票外税消費税金額,0) "
		xSql = xSql & "	  						=	S_売上伝票HF.店舗伝票合計金額+S_売上伝票HF.店舗伝票外税消費税金額 "
		xSql = xSql & "		         AND IsNull(S_仕入伝票HF.伝票合計金額+S_仕入伝票HF.伝票外税消費税金額,0) "
		xSql = xSql & "	  						=	S_売上伝票HF.伝票合計金額+S_売上伝票HF.伝票外税消費税金額 "
		xSql = xSql & "	    	     AND (CASE WHEN M_企業仕入先.締日 >= RIGHT(S_仕入伝票HF.精算仕入日,2)  "
		xSql = xSql & "			 			   THEN LEFT(S_仕入伝票HF.精算仕入日,7)  "
		xSql = xSql & "					  ELSE LEFT(CONVERT(varchar,DATEADD(mm,1,S_仕入伝票HF.精算仕入日),111),7) END) "
		xSql = xSql & "							=	CASE WHEN M_企業仕入先.締日 >= RIGHT(S_売上伝票HF.売上日,2)  "
		xSql = xSql & "			THEN LEFT(S_売上伝票HF.売上日,7)  "
		xSql = xSql & "		ELSE LEFT(CONVERT(varchar,DATEADD(mm,1,S_売上伝票HF.売上日),111),7) END "
		xSql = xSql & "		THEN 1 ELSE 0 END "
	ElseIf xSeniFlg = 2 Then
		xSql = xSql & "	  ,	CASE WHEN IsNull(S_仕入伝票HF.店舗伝票合計金額+S_仕入伝票HF.店舗伝票外税消費税金額,0) "
		xSql = xSql & "		  						=	S_入出荷予定伝票HF.店舗伝票合計金額+S_入出荷予定伝票HF.店舗伝票外税消費税金額 "
		xSql = xSql & "		         AND IsNull(S_仕入伝票HF.伝票合計金額+S_仕入伝票HF.伝票外税消費税金額,0) "
		xSql = xSql & "		  						=	S_入出荷予定伝票HF.伝票合計金額+S_入出荷予定伝票HF.伝票外税消費税金額 "
		xSql = xSql & "		         AND (CASE WHEN M_企業仕入先.締日 >= RIGHT(S_仕入伝票HF.精算仕入日,2)  "
		xSql = xSql & "		  					THEN LEFT(S_仕入伝票HF.精算仕入日,7)  "
		xSql = xSql & "		  			  ELSE LEFT(CONVERT(varchar,DATEADD(mm,1,S_仕入伝票HF.精算仕入日),111),7) END) "
		xSql = xSql & "		  			        = CASE WHEN M_企業仕入先.締日 >= RIGHT(S_入出荷予定伝票HF.精算仕入日,2) "
		xSql = xSql & "		  	 THEN LEFT(S_入出荷予定伝票HF.精算仕入日,7) "
		xSql = xSql & "	   ELSE LEFT(CONVERT(varchar,DATEADD(mm,1,S_入出荷予定伝票HF.精算仕入日),111),7) END "
		xSql = xSql & "	   THEN 1 ELSE 0 END "
	Else
		xSql = xSql & "	  ,   0 "
	End If
				
	xSql = xSql & "		  ,IsNull(VJ_買掛締.買掛締年月日,'') "
	If xSeniFlg = 2  And apintDefault_DisplayFlag = CON_MODE_HENPIN_SABUN  Then
		xSql = xSql & "		  ,'' "
	Else
		xSql = xSql & "		  ,IsNull(S_仕入伝票HF.精算仕入日,'') "
	End If
	
	xSql = xSql & "		  ,M_企業仕入先.伝票制御区分 "
	xSql = xSql & "		  ,STR(M_企業仕入先.合計端数処理区分,1) + STR(M_企業仕入先.合計端数桁数,1)	"
	xSql = xSql & "		  +	STR(M_企業仕入先.消費税端数処理区分,1) + STR(M_企業仕入先.消費税端数桁数,1)	"
	xSql = xSql & "	  +	REPLACE(STR(M_企業仕入先.企業CD,8),' ',0) "
	
	If xSeniFlg = 2 Then
		xSql = xSql & "	  ,''"
	Else
		xSql = xSql & "	  ,S_売上伝票HF.備考"
	End If	
	
	xSql = xSql & "		  ,S_仕入伝票HF.備考 AS 企業備考 "
	xSql = xSql & "		  ," & xTblNm & "HF.摘要設定 "
	xSql = xSql & "		  ,M_企業仕入先.ﾏｽﾀ単価自動反映区分 "
	xSql = xSql & "		  ,IsNull(S_仕入伝票HF.店舗伝票合計金額 ,0) "
	xSql = xSql & "		  ,IsNull(S_仕入伝票HF.店舗伝票外税対象金額 ,0) "
	xSql = xSql & "		  ,IsNull(S_仕入伝票HF.店舗伝票外税消費税金額 ,0) "
	xSql = xSql & "		  ,IsNull(S_仕入伝票HF.伝票合計金額 ,0) "
	xSql = xSql & "		  ,IsNull(S_仕入伝票HF.伝票外税対象金額 ,0) "
	xSql = xSql & "		  ,IsNull(S_仕入伝票HF.伝票外税消費税金額 ,0) "
	If xSeniFlg = 3 Then
	xSql = xSql & "		  ,IsNull(S_売上伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日, '') "
	Else
	xSql = xSql & "		  ,IsNull(" & xTblNm & "ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日, '') "
	End If
	xSql = xSql & "		  ,IsNull(" & xTblNm & "ｻﾌﾞHF.消費税率 ,0) "
	xSql = xSql & "		  ," & xTblNm & "ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & "		  ,IsNull(" & xTblNm & "ｻﾌﾞHF.伝票内税消費税金額 ,0)"
	xSql = xSql & "		  ,IsNull(" & xTblNm & "ｻﾌﾞHF.店舗伝票内税消費税金額 ,0)"
	xSql = xSql & "		  ,IsNull(S_仕入伝票ｻﾌﾞHF.消費税率, 0)"
	xSql = xSql & "		  ,IsNull(S_仕入伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD, 0)"
	xSql = xSql & "		  ,IsNull(S_仕入伝票ｻﾌﾞHF.伝票内税消費税金額, 0)"
	xSql = xSql & "		  ,IsNull(S_仕入伝票ｻﾌﾞHF.店舗伝票内税消費税金額, 0)"
	xSql = xSql & "		  ,IsNull(S_仕入伝票HF.科目CD, 0)"
	xSql = xSql & "		  ,IsNull(M_仕入先配送ﾊﾟﾀｰﾝ .配送ﾊﾟﾀｰﾝ名称, '')"
	xSql = xSql & "		  ,IsNull(M_発注ｺﾝﾄﾛｰﾙ.使用開始日,'0000/00/00')"
	xSql = xSql & "		  ,IsNull(M_発注ｺﾝﾄﾛｰﾙ.企業CD,0)"
	xSql = xSql & "		  ,IsNull(S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ,0)"
	If xSeniFlg = 1 Or xSeniFlg = 2 Then
	    xSql = xSql & "		  ,IsNull(" & xTblNm & "ｻﾌﾞMF.発注書兼納品書番号,0) "
	    xSql = xSql & "		  ,IsNull(" & xTblNm & "ｻﾌﾞMF.実施日,'0000/00/00') "
    End If
	
	xSql = xSql & "	FROM "
	If xSeniFlg = 1 Then
		xSql = xSql & "		 (SELECT * "
		xSql = xSql & "         FROM S_売上伝票HF WITH(NOLOCK)"
		xSql = xSql & "		   WHERE 企業CD = ? " 
		Call xParameterList.AddNumeric(aplngSentakuKigyoCD, 8, 0)	'企業CD:Numeric(8, 0)
		xSql = xSql & "		   	 AND 企業伝票番号= ? ) AS S_売上伝票HF "
		Call xParameterList.AddNumeric(aplngDenpyouBangou, 8, 0)	'伝票番号:Numeric(8, 0)
		xSql = xSql & "		   LEFT JOIN S_入出荷予定伝票HF WITH(NOLOCK)"
		xSql = xSql & "		          ON S_売上伝票HF.企業CD       = S_入出荷予定伝票HF.企業CD "
		xSql = xSql & "		         AND S_売上伝票HF.企業伝票番号 = S_入出荷予定伝票HF.企業伝票番号 "
		xSql = xSql & "		   LEFT JOIN S_仕入伝票HF WITH(NOLOCK)"
		xSql = xSql & "		  		  ON S_売上伝票HF.企業CD       = S_仕入伝票HF.企業CD	 "
		xSql = xSql & "		  		 AND S_売上伝票HF.企業伝票番号 = S_仕入伝票HF.企業伝票番号	 "
		xSql = xSql & "		   LEFT JOIN S_売上伝票ｻﾌﾞHF	 WITH(NOLOCK)"
		xSql = xSql & "		  	      ON S_売上伝票HF.企業CD       = S_売上伝票ｻﾌﾞHF.企業CD "
		xSql = xSql & "		  	     AND S_売上伝票HF.企業伝票番号 = S_売上伝票ｻﾌﾞHF.企業伝票番号 "
		xSql = xSql & "		  LEFT JOIN S_仕入伝票ｻﾌﾞHF	 WITH(NOLOCK)"
		xSql = xSql & "		  	     ON S_売上伝票HF.企業CD       = S_仕入伝票ｻﾌﾞHF.企業CD "
		xSql = xSql & "		  	    AND S_売上伝票HF.企業伝票番号 = S_仕入伝票ｻﾌﾞHF.企業伝票番号 "
        xSql = xSql & "       LEFT JOIN ( "
        xSql = xSql & "         SELECT "
        xSql = xSql & "           企業CD "
        xSql = xSql & "           , 企業伝票番号 "
        xSql = xSql & "           , 発注書兼納品書番号 "
        xSql = xSql & "           , 実施日 "
        xSql = xSql & "         FROM S_売上伝票ｻﾌﾞMF WITH(NOLOCK)"
        xSql = xSql & "        WHERE 行番号 = 1 "
        xSql = xSql & "       ) S_売上伝票ｻﾌﾞMF "
        xSql = xSql & "        ON S_売上伝票HF.企業CD = S_売上伝票ｻﾌﾞMF.企業CD "
        xSql = xSql & "       AND S_売上伝票HF.企業伝票番号 = S_売上伝票ｻﾌﾞMF.企業伝票番号 "
	ElseIf xSeniFlg = 2 Then
		xSql = xSql & "		  (SELECT * "
		xSql = xSql & "		     FROM S_入出荷予定伝票HF WITH(NOLOCK)"
		xSql = xSql & "		   WHERE 企業CD = ? "
		Call xParameterList.AddNumeric(aplngSentakuKigyoCD, 8, 0)	'企業CD:Numeric(8, 0)
		xSql = xSql & "		  	  AND 企業伝票番号= ?) AS S_入出荷予定伝票HF "
		Call xParameterList.AddNumeric(aplngDenpyouBangou, 8, 0)	'伝票番号:Numeric(8, 0)
		xSql = xSql & "		  	LEFT JOIN S_仕入伝票HF	 WITH(NOLOCK)"
		xSql = xSql & "		  		   ON S_入出荷予定伝票HF.企業CD       = S_仕入伝票HF.企業CD "
		xSql = xSql & "		  		  AND S_入出荷予定伝票HF.企業伝票番号 = S_仕入伝票HF.企業伝票番号 "
		xSql = xSql & "		  	LEFT JOIN S_入出荷予定伝票ｻﾌﾞHF	 WITH(NOLOCK)"
		xSql = xSql & "		  		   ON S_入出荷予定伝票HF.企業CD       = S_入出荷予定伝票ｻﾌﾞHF.企業CD	 "
		xSql = xSql & "		  		  AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号 "
		xSql = xSql & "		    LEFT JOIN S_仕入伝票ｻﾌﾞHF	 WITH(NOLOCK)"
		xSql = xSql & "		  	       ON S_入出荷予定伝票HF.企業CD       = S_仕入伝票ｻﾌﾞHF.企業CD "
		xSql = xSql & "		  	      AND S_入出荷予定伝票HF.企業伝票番号 = S_仕入伝票ｻﾌﾞHF.企業伝票番号 "
		xSql = xSql & "		   LEFT JOIN S_売上伝票HF	 WITH(NOLOCK)"
		xSql = xSql & "		  	      ON S_入出荷予定伝票HF.企業CD       = S_売上伝票HF.企業CD "
		xSql = xSql & "		  	     AND S_入出荷予定伝票HF.企業伝票番号 = S_売上伝票HF.企業伝票番号 "
        xSql = xSql & "        LEFT JOIN ( "
        xSql = xSql & "          SELECT "
        xSql = xSql & "            企業CD "
        xSql = xSql & "            , 企業伝票番号 "
        xSql = xSql & "            , 発注書兼納品書番号 "
        xSql = xSql & "            , 実施日 "
        xSql = xSql & "          FROM S_入出荷予定伝票ｻﾌﾞMF WITH(NOLOCK)"
        xSql = xSql & "          WHERE 行番号 = 1 "
        xSql = xSql & "        ) S_入出荷予定伝票ｻﾌﾞMF "
        xSql = xSql & "          ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票ｻﾌﾞMF.企業CD "
        xSql = xSql & "         AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票ｻﾌﾞMF.企業伝票番号 "
	Else	
		xSql = xSql & "		  	(SELECT * "
		xSql = xSql & "			 FROM   S_仕入伝票HF	 WITH(NOLOCK)"
		xSql = xSql & "		   WHERE 企業CD = ? "
		Call xParameterList.AddNumeric(aplngSentakuKigyoCD, 8, 0)	'企業CD:Numeric(8, 0)
		xSql = xSql & "		  	 AND    企業伝票番号= ? ) AS S_仕入伝票HF " '
		Call xParameterList.AddNumeric(aplngDenpyouBangou, 8, 0)	'伝票番号:Numeric(8, 0)
		xSql = xSql & "		  	 LEFT JOIN	S_入出荷予定伝票HF	WITH(NOLOCK)"
		xSql = xSql & "		  		  ON	S_仕入伝票HF.企業CD       = S_入出荷予定伝票HF.企業CD "
		xSql = xSql & "		  		  AND	S_仕入伝票HF.企業伝票番号 = S_入出荷予定伝票HF.企業伝票番号 "
		xSql = xSql & "		  	 LEFT JOIN	S_売上伝票HF WITH(NOLOCK)"
		xSql = xSql & "		  	 	  ON	S_仕入伝票HF.企業CD       = S_売上伝票HF.企業CD	 "
		xSql = xSql & "		  		  AND	S_仕入伝票HF.企業伝票番号 = S_売上伝票HF.企業伝票番号	 "
		xSql = xSql & "		    LEFT JOIN S_仕入伝票ｻﾌﾞHF	 WITH(NOLOCK)"
		xSql = xSql & "		  	       ON S_仕入伝票HF.企業CD       = S_仕入伝票ｻﾌﾞHF.企業CD "
		xSql = xSql & "		  	      AND S_仕入伝票HF.企業伝票番号 = S_仕入伝票ｻﾌﾞHF.企業伝票番号 "
		xSql = xSql & "		   LEFT JOIN S_売上伝票ｻﾌﾞHF	WITH(NOLOCK) "
		xSql = xSql & "		  	      ON S_仕入伝票HF.企業CD       = S_売上伝票ｻﾌﾞHF.企業CD "
		xSql = xSql & "		  	     AND S_仕入伝票HF.企業伝票番号 = S_売上伝票ｻﾌﾞHF.企業伝票番号 "
	End If
	
	xSql = xSql & "		  LEFT JOIN	M_企業 WITH(NOLOCK)"
	xSql = xSql & "		  	   ON " & xTblNm & "HF.企業CD = M_企業.企業CD "
	xSql = xSql & "		  LEFT JOIN M_店舗	 WITH(NOLOCK)"
	xSql = xSql & "		  	   ON "  & xTblNm & "HF.企業CD = M_店舗.企業CD "
	xSql = xSql & "		  	   AND " & xTblNm & "HF.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "		  LEFT JOIN M_部門 WITH(NOLOCK) "
	xSql = xSql & "		  	   ON "  & xTblNm & "HF.企業CD = M_部門.企業CD "
	xSql = xSql & "		  	   AND " & xTblNm & "HF.店舗CD = M_部門.店舗CD "
	xSql = xSql & "		  	   AND " & xTblNm & "HF.部門CD = M_部門.部門CD "
	xSql = xSql & "		  LEFT JOIN M_科目 WITH(NOLOCK)"
	xSql = xSql & "		  	   ON "  & xTblNm & "HF.企業CD = M_科目.企業CD "
	xSql = xSql & "		  	   AND " & xTblNm & "HF.科目CD = M_科目.科目CD "
	xSql = xSql & "		  LEFT JOIN M_企業仕入先 WITH(NOLOCK)"
	xSql = xSql & "		  	   ON "  & xTblNm & "HF.仕入先CD = M_企業仕入先.仕入先CD "
	xSql = xSql & "		  	   AND " & xTblNm & "HF.企業CD   = M_企業仕入先.企業CD "
	xSql = xSql & "		  LEFT JOIN"
	xSql = xSql & "		       (SELECT 企業CD, 仕入先CD, MAX(買掛締年月日) AS 買掛締年月日"
	xSql = xSql & "		          FROM VJ_買掛締 WITH(NOLOCK)"
	xSql = xSql & "		         GROUP BY 企業CD, 仕入先CD"
	xSql = xSql & "		       ) VJ_買掛締"
	xSql = xSql & "		  	   ON "  & xTblNm & "HF.仕入先CD = VJ_買掛締.仕入先CD "
	xSql = xSql & "		  	   AND " & xTblNm & "HF.企業CD   = VJ_買掛締.企業CD "
	xSql = xSql & "		  LEFT JOIN M_仕入先配送ﾊﾟﾀｰﾝ WITH(NOLOCK)"
	xSql = xSql & "		  	   ON "  & xTblNm & "ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD =  M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & "		  	   AND " & xTblNm & "ｻﾌﾞHF.企業CD      =  M_仕入先配送ﾊﾟﾀｰﾝ.企業CD "
	xSql = xSql & "		  	   AND " & xTblNm & "HF.仕入先CD      =  M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD "
	xSql = xSql & "		  LEFT JOIN M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
	xSql = xSql & " 	 	   ON  " & xTblNm & "HF.企業CD = M_発注ｺﾝﾄﾛｰﾙ.企業CD"

	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, aparrHedderData, "afGetHedderData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
	Case SQL_DATA_NONE
		'マスタに必要なデータが存在しませんでした。
		apintDefault_ErrCd = 3
	Case Else
		'買掛締年月日>=売上日
		'※asGetMessage()に表記
		'既に該当年月の買掛締め処理が行われているため、伝票は訂正できません。			
		
	End Select
	
	Set xParameterList = Nothing
	
End Sub
%>

<%
Sub afGetMeisaiData()
'************************************************************************
'*  関数名      : Sub afGetMeisaiData
'*  機能概要    : 明細情報の取得
'*  引数        : 
'*  戻り値      : 
'*  備考        : 
'*  更新履歴    : Rev 14.3.6 新規作成 by安田
'*              : Rev 14.8.8 タイムアウトエラー対応 by tamura
'*              : Rev.17.12.4  No.17_078 食材検索クエリの参照先テーブル変更 by 矢俣
'*              : Rev 18.4.23  No.17_081 新サーバー移行作業 レスポンス改善 by 鈴木
'*              : Rev 18.5.17  レスポンス改善 by 末永
'*              : Rev 18.7.9   レスポンス改善（tempテーブル追加） by 末永
'*              : Rev 18.6.13  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'*  		    : Rev 18.9.26  No.18_049 タイムアウト・内部エラー改善(s-894) by 松尾み
'*  		    : Rev 18.12.7  【保守対応】タイムアウト対応 (LOOP JOIN 削除) by tamura
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xListCnt
	Dim xTblNm
	Dim xSeniFlg
	Dim xObjSelectItem
    Dim xTempSql


	'サブクエリの準備
	Set xObjSelectItem = New Argument_TenpoShiyoShokuzai
	xObjSelectItem.Select_KigyoItem = True	
	xObjSelectItem.Select_ShiiresakiItem = True	
	xObjSelectItem.Select_BaikaItem = True	


	If agDataPhase = CON_DATA_URIAGE Then
	'出荷伝票一覧、買掛明細照合から遷移
		xTblNm = "S_売上伝票"
		xSeniFlg = 1
	ElseIf agDataPhase = CON_DATA_YOTEI Then
	'未出荷伝票一覧から遷移時
		xTblNm = "S_入出荷予定伝票"
		xSeniFlg = 2
	Else
	'違算消込処理時
		xTblNm = "S_仕入伝票"
		xSeniFlg = 3
	End If
	
	Set xParameterList = New ParameterList
	
    'tempテーブル作成（伝票にある食材分の情報だけ追加する）
    xTempSql = ""
    xTempSql = xTempSql & " SELECT *"
    xTempSql = xTempSql & " INTO #temp_tjf060_Shokuzai FROM ("
    xTempSql = xTempSql & " SELECT TMP_店舗使用食材.* FROM("
	xTempSql = xTempSql & cfGetSubQuery_TenpoShiyoShokuzai(aplngSentakuKigyoCD,apintTenpoCD,xObjSelectItem)
	xTempSql = xTempSql & "  )  AS TMP_店舗使用食材 "
    xTempSql = xTempSql & " LEFT JOIN " & xTblNm & "MF WITH(NOLOCK)"
    xTempSql = xTempSql & "   ON " & xTblNm & "MF.企業CD = TMP_店舗使用食材.企業CD"
    xTempSql = xTempSql & "  AND " & xTblNm & "MF.企業伝票番号 = ?"
    Call xParameterList.AddNumeric(aplngDenpyouBangou, 8, 0)	'企業伝票番号:Numeric(8, 0)
    xTempSql = xTempSql & "  AND " & xTblNm & "MF.企業食材CD = TMP_店舗使用食材.企業食材CD"

	xTempSql = xTempSql & "         WHERE TMP_店舗使用食材.企業CD = ? "
    xTempSql = xTempSql & "           AND TMP_店舗使用食材.店舗CD = ? "
    xTempSql = xTempSql & "           AND " & xTblNm & "MF.企業CD IS NOT NULL "
    Call xParameterList.AddNumeric(aplngSentakuKigyoCD, 8, 0)	'企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCD, 4, 0)	'店舗CD:Numeric(4, 0)
    xTempSql = xTempSql & " ) AS 店舗使用食材一覧"

	xTempSql = xTempSql & ";"


    'SELECT文
    xSql = ""
	xSql = xSql & "SELECT DISTINCT "
	xSql = xSql & "      " & xTblNm & "MF.企業食材CD"
	xSql = xSql & " , cf_店舗使用食材一覧.業者食材名称"
	xSql = xSql & "     , cf_店舗使用食材一覧.規格"
	xSql = xSql & "     , cf_店舗使用食材一覧.発注入数"
	xSql = xSql & "     ," & xTblNm & "MF.発注数量"
	xSql = xSql & "     , M_発注単位.単位名称"
	If xSeniFlg = 2 Or xSeniFlg = 3 Then
		xSql = xSql & "     ," & xTblNm & "MF.仕入数量"
	Else
		xSql = xSql & "     ," & xTblNm & "MF.売上数量"
	End If
	xSql = xSql & "     , M_在庫単位.単位名称"
	If xSeniFlg = 2 Or xSeniFlg = 3 Then
		xSql = xSql & "     ," & xTblNm & "MF.仕入単価"
		xSql = xSql & "     ," & xTblNm & "MF.仕入金額"
	Else
		xSql = xSql & "     ," & xTblNm & "MF.売上単価"
		xSql = xSql & "     ," & xTblNm & "MF.売上金額"
	End If
	xSql = xSql & "     ," & xTblNm & "MF.行番号"
	xSql = xSql & "     , cf_店舗使用食材一覧.消費税区分"
	xSql = xSql & "     ," & xTblNm & "MF.業者食材CD"
	xSql = xSql & "     ," & xTblNm & "MF.出荷数量"
	If xSeniFlg = 2 Or xSeniFlg = 3 Then
		xSql = xSql & "     ," & xTblNm & "MF.店舗仕入単価"
		xSql = xSql & "     ," & xTblNm & "MF.店舗仕入金額"
		xSql = xSql & "     , CASE WHEN IsNull(cf_店舗使用食材一覧.新単価開始日, '9999/99/99') > " & xTblNm & "HF.仕入日"
	Else
		xSql = xSql & "     ," & xTblNm & "MF.店舗売上単価"
		xSql = xSql & "     ," & xTblNm & "MF.店舗売上金額"
		xSql = xSql & "     , CASE WHEN IsNull(cf_店舗使用食材一覧.新単価開始日, '9999/99/99') > " & xTblNm & "HF.出荷日"
	End If
	
    xSql = xSql & "           THEN dbo.fn_GetTenpoShiireTanka(cf_店舗使用食材一覧.本部旧売価, cf_店舗使用食材一覧.店舗旧売価, cf_店舗使用食材一覧.店舗単価適用ﾌﾗｸﾞ, VM_店舗仕入単価設定.UP率, VM_店舗仕入単価設定.UP額, VM_店舗仕入単価端数設定.端数処理区分, VM_店舗仕入単価端数設定.端数桁数)"
    
    If xSeniFlg = 2 Or xSeniFlg = 3 Then
    	xSql = xSql & "            WHEN IsNull(cf_店舗使用食材一覧.新単価開始日, '9999/99/99') <= " & xTblNm & "HF.仕入日"
    Else
    	xSql = xSql & "            WHEN IsNull(cf_店舗使用食材一覧.新単価開始日, '9999/99/99') <= " & xTblNm & "HF.出荷日"
    End If
    xSql = xSql & "            THEN dbo.fn_GetTenpoShiireTanka(cf_店舗使用食材一覧.本部新売価, cf_店舗使用食材一覧.店舗新売価, cf_店舗使用食材一覧.店舗単価適用ﾌﾗｸﾞ, VM_店舗仕入単価設定.UP率, VM_店舗仕入単価設定.UP額, VM_店舗仕入単価端数設定.端数処理区分, VM_店舗仕入単価端数設定.端数桁数)"
    xSql = xSql & "            ELSE 0"
    xSql = xSql & "        END AS 店舗売価"
    If xSeniFlg = 2 Or xSeniFlg = 3 Then
    	xSql = xSql & "     , CASE WHEN IsNull(cf_店舗使用食材一覧.新単価開始日, '9999/99/99') > " & xTblNm & "HF.仕入日"
    Else
    	xSql = xSql & "     , CASE WHEN IsNull(cf_店舗使用食材一覧.新単価開始日, '9999/99/99') > " & xTblNm & "HF.出荷日"
    End If
    
    xSql = xSql & "            THEN cf_店舗使用食材一覧.本部旧売価"
    
    If xSeniFlg = 2 Or xSeniFlg = 3 Then
    	xSql = xSql & "            WHEN IsNull(cf_店舗使用食材一覧.新単価開始日, '9999/99/99') <= " & xTblNm & "HF.仕入日"
    Else
    	xSql = xSql & "            WHEN IsNull(cf_店舗使用食材一覧.新単価開始日, '9999/99/99') <= " & xTblNm & "HF.出荷日"
    End If
    xSql = xSql & "            THEN cf_店舗使用食材一覧.本部新売価"
    xSql = xSql & "            ELSE 0"
    xSql = xSql & "        END AS 本部売価"
	xSql = xSql & "     , cf_店舗使用食材一覧.相場品区分"
	xSql = xSql & "     , cf_店舗使用食材一覧.諸口区分"
	
	If xSeniFlg = 2 Then
		xSql = xSql & "     , IsNull(S_仕入伝票MF.仕入単価,S_入出荷予定伝票MF.仕入単価)"
		xSql = xSql & "     , IsNull(S_仕入伝票MF.仕入金額,S_入出荷予定伝票MF.仕入金額)"
	ElseIf xSeniFlg = 3 Then
		xSql = xSql & "     , " & xTblNm & "MF.仕入単価"
		xSql = xSql & "     , " & xTblNm & "MF.仕入金額"
	Else
		xSql = xSql & "     , S_入出荷予定伝票MF.仕入単価"
		xSql = xSql & "     , S_入出荷予定伝票MF.仕入金額"
	End If
	
	If xSeniFlg = 3 Then
		xSql = xSql & "     , 0,0,0,0,0,0,0,0"
	Else
		xSql = xSql & "     , cf_店舗使用食材一覧.本部旧売価"
		xSql = xSql & "     , cf_店舗使用食材一覧.本部新売価"
		xSql = xSql & "     , cf_店舗使用食材一覧.業者本部旧売価"
		xSql = xSql & "     , cf_店舗使用食材一覧.業者本部新売価"
		xSql = xSql & "     , cf_店舗使用食材一覧.前回本部旧売価"
		xSql = xSql & "     , cf_店舗使用食材一覧.前回本部新売価"
		xSql = xSql & "     , cf_店舗使用食材一覧.業者前回本部旧売価"
		xSql = xSql & "     , cf_店舗使用食材一覧.業者前回本部新売価"
	End If
	
	If xSeniFlg = 2 Then
		xSql = xSql & "     , IsNull(S_仕入伝票MF.店舗仕入単価,S_入出荷予定伝票MF.店舗仕入単価)"
		xSql = xSql & "     , IsNull(S_仕入伝票MF.店舗仕入金額,S_入出荷予定伝票MF.店舗仕入金額)"
	ElseIf xSeniFlg = 3 Then
		xSql = xSql & "     , " & xTblNm & "MF.店舗仕入単価"
		xSql = xSql & "     , " & xTblNm & "MF.店舗仕入金額"
	Else
		xSql = xSql & "     , S_入出荷予定伝票MF.店舗仕入単価"
		xSql = xSql & "     , S_入出荷予定伝票MF.店舗仕入金額"
	End If
	
	If xSeniFlg = 3 Then
		xSql = xSql & "     , 0"
		xSql = xSql & "     , 0"
	Else
		If xSeniFlg = 2 Then
			xSql = xSql & "     , CASE WHEN IsNull(cf_店舗使用食材一覧.新単価開始日, '9999/99/99') > " & xTblNm & "HF.仕入日"
		Else
			xSql = xSql & "     , CASE WHEN IsNull(cf_店舗使用食材一覧.新単価開始日, '9999/99/99') > " & xTblNm & "HF.出荷日"
		End If	
	    xSql = xSql & "            THEN cf_店舗使用食材一覧.店舗旧単価適用区分"
		xSql = xSql & "            ELSE cf_店舗使用食材一覧.店舗新単価適用区分"
	    xSql = xSql & "      	   END AS 店舗単価適用区分"
	    If xSeniFlg = 2 Then
			xSql = xSql & "     , CASE WHEN cf_店舗使用食材一覧.新単価開始日 > " & xTblNm & "HF.仕入日"
		Else
			xSql = xSql & "     , CASE WHEN cf_店舗使用食材一覧.新単価開始日 > " & xTblNm & "HF.出荷日"
		End If
		xSql = xSql & "            THEN cf_店舗使用食材一覧.元店舗旧売価"
		xSql = xSql & "            ELSE cf_店舗使用食材一覧.元店舗新売価"
		xSql = xSql & "       	   END "
	End If
	
	 If xSeniFlg = 1 Or xSeniFlg = 2 Then
		xSql = xSql & "     , cf_店舗使用食材一覧.元店舗旧売価"
	Else
		xSql = xSql & "     , CASE WHEN cf_店舗使用食材一覧.新単価開始日 > " & xTblNm & "HF.仕入日"
		xSql = xSql & "            THEN cf_店舗使用食材一覧.元店舗旧売価"
		xSql = xSql & "            ELSE cf_店舗使用食材一覧.元店舗新売価"
		xSql = xSql & "        END AS 元店舗売価"
	End If
		
	If xSeniFlg = 3 Then
		xSql = xSql & "     , 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0"
	Else	
		xSql = xSql & "     ,cf_店舗使用食材一覧.店舗旧単価適用区分"
		xSql = xSql & "     ,cf_店舗使用食材一覧.元店舗新売価"
		xSql = xSql & "     ,cf_店舗使用食材一覧.店舗新単価適用区分"
		xSql = xSql & "     ,cf_店舗使用食材一覧.業者店舗旧売価"
		xSql = xSql & "     ,cf_店舗使用食材一覧.業者店舗旧単価適用区分"
		xSql = xSql & "     ,cf_店舗使用食材一覧.業者店舗新売価"
		xSql = xSql & "     ,cf_店舗使用食材一覧.業者店舗新単価適用区分"
		xSql = xSql & "     ,cf_店舗使用食材一覧.前回店舗旧売価"
		xSql = xSql & "     ,cf_店舗使用食材一覧.前回店舗新売価"
		xSql = xSql & "     ,cf_店舗使用食材一覧.業者前回店舗旧売価"
		xSql = xSql & "     ,cf_店舗使用食材一覧.業者前回店舗新売価"
	End If

	xSql = xSql & "     , IsNull(M_摘要名称.摘要CD,0)"
	xSql = xSql & "     , M_摘要名称.摘要名称"
	xSql = xSql & "     , " & xTblNm & "MF.摘要文言"
	xSql = xSql & "     , CASE WHEN  cf_店舗使用食材一覧.業者食材名称 IS NOT NULL THEN 0 ELSE 1 END"
	xSql = xSql & "     , CASE WHEN VM_店舗仕入単価設定.UP率 Is Not Null THEN 1 ELSE 0 END AS 店舗仕入単価適用ﾌﾗｸﾞ"
	xSql = xSql & "		, CASE WHEN ISNULL(VM_店舗仕入単価設定.企業CD, 0) = 0 THEN 0	ELSE 1 END AS VM単価の使用判断ﾌﾗｸﾞ"
	xSql = xSql & "     , ISNULL(VM_店舗仕入単価設定.UP率,0) AS UP率"
	xSql = xSql & "     , ISNULL(VM_店舗仕入単価設定.UP額,0) AS UP額"
	xSql = xSql & "     , ISNULL(VM_店舗仕入単価端数設定.端数処理区分,2) AS 端数処理区分"
	xSql = xSql & "     , ISNULL(VM_店舗仕入単価端数設定.端数桁数,3) AS 端数桁数"
	xSql = xSql & "     , cf_店舗使用食材一覧.食材ID"
	
	xSql = xSql & "     , IsNull(S_仕入伝票MF.仕入数量, 0)"
	xSql = xSql & "     , IsNull(S_仕入伝票MF.仕入単価, 0)"
	xSql = xSql & "     , IsNull(S_仕入伝票MF.仕入金額, 0)"
	xSql = xSql & "     , IsNull(S_仕入伝票MF.店舗仕入単価, 0)"
	xSql = xSql & "     , IsNull(S_仕入伝票MF.店舗仕入金額, 0)"
	
	If xSeniFlg = 2 Then
		xSql = xSql & "     , IsNull(S_仕入伝票ｻﾌﾞMF.実施日,S_入出荷予定伝票ｻﾌﾞMF.実施日)"
		xSql = xSql & "     , ISNULL(IsNull(S_仕入伝票ｻﾌﾞMF.提供時間CD,S_入出荷予定伝票ｻﾌﾞMF.提供時間CD),0) AS 提供時間CD "
		xSql = xSql & "     , ISNULL(MNT_提供時間.提供時間名称,'') AS 提供時間名称 "
		xSql = xSql & "     , IsNull(S_仕入伝票ｻﾌﾞMF.食種名,S_入出荷予定伝票ｻﾌﾞMF.食種名)"
		xSql = xSql & "     , IsNull(S_仕入伝票ｻﾌﾞMF.料理名,S_入出荷予定伝票ｻﾌﾞMF.料理名)"
    	xSql = xSql & "     , IsNull(S_仕入伝票ｻﾌﾞMF.発注者,S_入出荷予定伝票ｻﾌﾞMF.発注者)"
        xSql = xSql & "     , IsNull(S_仕入伝票ｻﾌﾞMF.責任者,S_入出荷予定伝票ｻﾌﾞMF.責任者)"
        xSql = xSql & "     , ISNULL(IsNull(S_仕入伝票ｻﾌﾞMF.小分け行番号,S_入出荷予定伝票ｻﾌﾞMF.小分け行番号),1) "
	ElseIf xSeniFlg = 3 Then
		xSql = xSql & "     , " & xTblNm & "ｻﾌﾞMF.実施日"
		xSql = xSql & "     , ISNULL(" & xTblNm & "ｻﾌﾞMF.提供時間CD,0) AS 提供時間CD "
		xSql = xSql & "     , ISNULL(MNT_提供時間.提供時間名称,'') AS 提供時間名称 "
		xSql = xSql & "     , " & xTblNm & "ｻﾌﾞMF.食種名"
		xSql = xSql & "     , " & xTblNm & "ｻﾌﾞMF.料理名"
    	xSql = xSql & "     , " & xTblNm & "ｻﾌﾞMF.発注者"
    	xSql = xSql & "     , " & xTblNm & "ｻﾌﾞMF.責任者"
    	xSql = xSql & "     , " & xTblNm & "ｻﾌﾞMF.小分け行番号"
	Else
		xSql = xSql & "     , S_入出荷予定伝票ｻﾌﾞMF.実施日"
		xSql = xSql & "     , ISNULL(S_入出荷予定伝票ｻﾌﾞMF.提供時間CD,0) AS 提供時間CD"
		xSql = xSql & "     , ISNULL(MNT_提供時間.提供時間名称,'') AS 提供時間名称 "
		xSql = xSql & "     , S_入出荷予定伝票ｻﾌﾞMF.食種名"
		xSql = xSql & "     , S_入出荷予定伝票ｻﾌﾞMF.料理名"
		xSql = xSql & "     , S_入出荷予定伝票ｻﾌﾞMF.発注者"
		xSql = xSql & "     , S_入出荷予定伝票ｻﾌﾞMF.責任者"
		xSql = xSql & "     , S_入出荷予定伝票ｻﾌﾞMF.小分け行番号"
	End If
    
	xSql = xSql & "     , IsNull(S_仕入伝票ｻﾌﾞMF.実施日, '')"
	xSql = xSql & "     , IsNull(S_仕入伝票ｻﾌﾞMF.提供時間CD, 0)"
	xSql = xSql & "     , IsNull(MNT_提供時間_仕入伝票.提供時間名称,'')"
	xSql = xSql & "     , IsNull(S_仕入伝票ｻﾌﾞMF.食種名, '')"
	xSql = xSql & "     , IsNull(S_仕入伝票ｻﾌﾞMF.料理名, '')"

	xSql = xSql & "  FROM (SELECT *"
	xSql = xSql & "          FROM " & xTblNm & "HF WITH(NOLOCK)"
	xSql = xSql & "         WHERE 企業CD = ? "
	Call xParameterList.AddNumeric(aplngSentakuKigyoCD, 8, 0)	'企業CD:Numeric(8, 0)
	If xSeniFlg = 1 Or xSeniFlg = 2 Then
		xSql = xSql & "           AND 仕入先CD = ? "
		Call xParameterList.AddNumeric(aplngSentakuShiireCD, 8, 0)	'仕入先CD:Numeric(8, 0)
	'	xSql = xSql & "           AND 仕入先営業所CD = ? "
	'	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 8, 0)	'仕入先営業所CD:Numeric(8, 0)
		xSql = xSql & "           AND 企業伝票番号 = ? "
		Call xParameterList.AddNumeric(aplngDenpyouBangou, 8, 0)	'企業伝票番号:Numeric(8, 0)
	Else
		xSql = xSql & "           AND 企業伝票番号 = ? "
		Call xParameterList.AddNumeric(aplngDenpyouBangou, 8, 0)	'企業伝票番号:Numeric(8, 0)
	End If
	xSql = xSql & "       ) AS " & xTblNm & "HF"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       " & xTblNm & "MF WITH(NOLOCK)"
	xSql = xSql & "    ON " & xTblNm & "HF.企業CD = " & xTblNm & "MF.企業CD"
	xSql = xSql & "   AND " & xTblNm & "HF.企業伝票番号 = " & xTblNm & "MF.企業伝票番号"

	xSql = xSql & " LEFT JOIN"
	xSql = xSql & "       " & xTblNm & "ｻﾌﾞMF WITH(NOLOCK)"
	xSql = xSql & "    ON " & xTblNm & "MF.企業CD = " & xTblNm & "ｻﾌﾞMF.企業CD"
	xSql = xSql & "   AND " & xTblNm & "MF.企業伝票番号 = " & xTblNm & "ｻﾌﾞMF.企業伝票番号"
	xSql = xSql & "   AND " & xTblNm & "MF.行番号 = " & xTblNm & "ｻﾌﾞMF.行番号"
	
	If xSeniFlg = 1 Then
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "        S_入出荷予定伝票MF WITH(NOLOCK)"
		xSql = xSql & "    ON  S_入出荷予定伝票MF.企業CD = " & xTblNm & "HF.企業CD"
		xSql = xSql & "   AND  S_入出荷予定伝票MF.企業伝票番号 = " & xTblNm & "HF.企業伝票番号"
		xSql = xSql & "   AND  S_入出荷予定伝票MF.行番号 = " & xTblNm & "MF.行番号"
	End If
	
	If xSeniFlg = 1 Or xSeniFlg = 2 Then
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "        S_仕入伝票HF WITH(NOLOCK)"
		xSql = xSql & "    ON  S_仕入伝票HF.企業CD = " & xTblNm & "HF.企業CD"
		xSql = xSql & "   AND  S_仕入伝票HF.企業伝票番号 = " & xTblNm & "HF.企業伝票番号"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "        S_仕入伝票MF WITH(NOLOCK)"
		xSql = xSql & "    ON  S_仕入伝票MF.企業CD = S_仕入伝票HF.企業CD"
		xSql = xSql & "   AND  S_仕入伝票MF.企業伝票番号 = S_仕入伝票HF.企業伝票番号"
		xSql = xSql & "   AND  S_仕入伝票MF.行番号 = " & xTblNm & "MF.行番号"
	End If
	
	xSql = xSql & "  LEFT JOIN #temp_tjf060_Shokuzai AS cf_店舗使用食材一覧"
	xSql = xSql & "    ON  cf_店舗使用食材一覧.企業CD = " & xTblNm & "HF.企業CD"
	xSql = xSql & "   AND  cf_店舗使用食材一覧.店舗CD = " & xTblNm & "HF.店舗CD"
	xSql = xSql & "   AND  cf_店舗使用食材一覧.企業食材CD = " & xTblNm & "MF.企業食材CD"

	If xSeniFlg = 2 Then
    	xSql = xSql & "   AND  cf_店舗使用食材一覧.開始日 <= " & xTblNm & "HF.仕入日"
    	xSql = xSql & "   AND  cf_店舗使用食材一覧.終了日 > " & xTblNm & "HF.仕入日"
 	ElseIf xSeniFlg = 3 Then
 		xSql = xSql & "   AND  cf_店舗使用食材一覧.開始日 <= " & xTblNm & "HF.精算仕入日"
    	xSql = xSql & "   AND  cf_店舗使用食材一覧.終了日 > " & xTblNm & "HF.精算仕入日"
    	xSql = xSql & "   AND  cf_店舗使用食材一覧.仕入先CD = " & xTblNm & "HF.仕入先CD"
 	Else
 		xSql = xSql & "   AND  cf_店舗使用食材一覧.開始日 <= " & xTblNm & "HF.出荷日"
    	xSql = xSql & "   AND  cf_店舗使用食材一覧.終了日 > " & xTblNm & "HF.出荷日"
    	xSql = xSql & "   AND  cf_店舗使用食材一覧.仕入先CD = " & xTblNm & "HF.仕入先CD"
 	End If	

 	xSql = xSql & "  LEFT JOIN "
    xSql = xSql & "       VM_店舗仕入単価設定 WITH(NOLOCK)"
    xSql = xSql & "    ON " & xTblNm & "HF.企業CD = VM_店舗仕入単価設定.企業CD"
   	xSql = xSql & "   AND " & xTblNm & "HF.店舗CD = VM_店舗仕入単価設定.店舗CD"
   	xSql = xSql & "   AND " & xTblNm & "MF.企業食材CD = VM_店舗仕入単価設定.企業食材CD"
   	If xSeniFlg = 2 Then
   		xSql = xSql & "   AND " & xTblNm & "HF.仕入日 >= VM_店舗仕入単価設定.開始日"
   		xSql = xSql & "   AND " & xTblNm & "HF.仕入日 < VM_店舗仕入単価設定.終了日"
   	ElseIf xSeniFlg = 3 Then
   		xSql = xSql & "   AND " & xTblNm & "HF.精算仕入日 >= VM_店舗仕入単価設定.開始日"
   		xSql = xSql & "   AND " & xTblNm & "HF.精算仕入日 < VM_店舗仕入単価設定.終了日"
   	Else
   		xSql = xSql & "   AND " & xTblNm & "HF.出荷日 >= VM_店舗仕入単価設定.開始日"
   		xSql = xSql & "   AND " & xTblNm & "HF.出荷日 < VM_店舗仕入単価設定.終了日"
   	End If
   	xSql = xSql & "   AND " & xTblNm & "HF.仕入先CD = VM_店舗仕入単価設定.仕入先CD"
  	
  	xSql = xSql & "  LEFT JOIN "
    xSql = xSql & "       VM_店舗仕入単価端数設定 WITH(NOLOCK)"
    xSql = xSql & "    ON " & xTblNm & "HF.企業CD = VM_店舗仕入単価端数設定.企業CD"
   	xSql = xSql & "   AND " & xTblNm & "HF.店舗CD = VM_店舗仕入単価端数設定.店舗CD"  
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_単位 AS M_在庫単位 WITH(NOLOCK)"
	xSql = xSql & "    ON cf_店舗使用食材一覧.単価単位 = M_在庫単位.単位CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_単位 AS M_発注単位 WITH(NOLOCK)"
	xSql = xSql & "    ON cf_店舗使用食材一覧.発注単位 = M_発注単位.単位CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_摘要名称 WITH(NOLOCK)"
	xSql = xSql & "    ON " & xTblNm & "HF.企業CD = M_摘要名称.企業CD"
	xSql = xSql & "   AND " & xTblNm & "HF.仕入先CD = M_摘要名称.仕入先CD"
	xSql = xSql & "   AND " & xTblNm & "MF.摘要CD = M_摘要名称.摘要CD"
    
	If xSeniFlg = 1 Then
        xSql = xSql & "  LEFT JOIN S_入出荷予定伝票ｻﾌﾞMF WITH(NOLOCK)"
		xSql = xSql & "    ON  S_入出荷予定伝票ｻﾌﾞMF.企業CD = " & xTblNm & "HF.企業CD"
		xSql = xSql & "   AND  S_入出荷予定伝票ｻﾌﾞMF.企業伝票番号 = " & xTblNm & "HF.企業伝票番号"
		xSql = xSql & "   AND  S_入出荷予定伝票ｻﾌﾞMF.行番号 = " & xTblNm & "MF.行番号"
	End If
	
	If xSeniFlg = 1 Or xSeniFlg = 2 Then
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "        S_仕入伝票ｻﾌﾞMF WITH(NOLOCK)"
		xSql = xSql & "    ON  S_仕入伝票ｻﾌﾞMF.企業CD = " & xTblNm & "HF.企業CD"
		xSql = xSql & "   AND  S_仕入伝票ｻﾌﾞMF.企業伝票番号 = " & xTblNm & "HF.企業伝票番号"
		xSql = xSql & "   AND  S_仕入伝票ｻﾌﾞMF.行番号 = " & xTblNm & "MF.行番号"
	End If

    xSql = xSql & " LEFT JOIN MNT_提供時間 WITH(NOLOCK)"
	If xSeniFlg = 2 Then
		xSql = xSql & "     ON MNT_提供時間.企業CD     = IsNull(S_仕入伝票ｻﾌﾞMF.企業CD,S_入出荷予定伝票ｻﾌﾞMF.企業CD)"
		xSql = xSql & "    AND MNT_提供時間.提供時間CD = IsNull(S_仕入伝票ｻﾌﾞMF.提供時間CD,S_入出荷予定伝票ｻﾌﾞMF.提供時間CD)"
	ElseIf xSeniFlg = 3 Then
		xSql = xSql & "     ON MNT_提供時間.企業CD     = " & xTblNm & "ｻﾌﾞMF.企業CD "
		xSql = xSql & "    AND MNT_提供時間.提供時間CD = " & xTblNm & "ｻﾌﾞMF.提供時間CD "
	Else
		xSql = xSql & "     ON MNT_提供時間.企業CD     = S_入出荷予定伝票ｻﾌﾞMF.企業CD "
		xSql = xSql & "    AND MNT_提供時間.提供時間CD = S_入出荷予定伝票ｻﾌﾞMF.提供時間CD "
	End If

    '違算情報用
    xSql = xSql & " LEFT JOIN MNT_提供時間 MNT_提供時間_仕入伝票 WITH(NOLOCK)"
	xSql = xSql & "     ON MNT_提供時間_仕入伝票.企業CD     = S_仕入伝票ｻﾌﾞMF.企業CD"
	xSql = xSql & "    AND MNT_提供時間_仕入伝票.提供時間CD = S_仕入伝票ｻﾌﾞMF.提供時間CD"

	xSql = xSql & " ORDER BY " & xTblNm & "MF.行番号"

	xSql = xSql & " OPTION(RECOMPILE) "

    '一時テーブル作成のSQLと作成した一時テーブルを使用するSQLを関数で実行できる形に生成
    xSql = cfTwoSqlToOneSql(xTempSql,xSql,xParameterList)

	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintMeisaiCount, aparrMeisaiData, "afGetMeisaiData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
	Case SQL_DATA_NONE
		'マスタに必要なデータが存在しませんでした。
		apintDefault_ErrCd = 3
	Case Else
		'買掛締年月日>=売上日
		'※asGetMessage()に表記
	End Select
	
	Set xParameterList = Nothing
	
End Sub
%>

<%
Sub afIsanKeshikomiBtnJudge()
'************************************************************************
'*  関数名      : Sub afIsanKeshikomiBtnJudge
'*  機能概要    : 違算消込ボタン判断
'*  引数        : 
'*  戻り値      : 
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
	
	'非表示条件
	'違算なし、または、未検品、または、伝票制御（双方確定）・検品済・確定済
	'（ ＠.違算判定 = 1 or ＠.検品ﾌﾗｸﾞ = 0 or ( ＠.伝票制御区分 >= 2 and ＠.検品ﾌﾗｸﾞ <> 0 and 出荷伝票一覧、売掛明細照合から遷移時)or (＠.伝票制御区分 = 1 or 2 ) and ＠.発注日 <> "" )
	
	If    aparrHedderData(CON_HEDDER_ISAN_FLAG, 0) = "1" _
	   Or aparrHedderData(CON_HEDDER_KENPIN_FLG, 0) = "0" _ 
	   Or (aparrHedderData(CON_HEDDER_DEN_SEIGYO_KUBUN, 0) >= "2" And aparrHedderData(CON_HEDDER_KENPIN_FLG, 0) <> "0" And agDataPhase = CON_DATA_URIAGE) _ 
	   Or ((aparrHedderData(CON_HEDDER_DEN_SEIGYO_KUBUN, 0) = "1" Or aparrHedderData(CON_HEDDER_DEN_SEIGYO_KUBUN, 0) = "2") And aparrHedderData(CON_HEDDER_S_HACCHU_DAY, 0) <> "") Then
	   
	   apIsanKeshikomiFlg = False
	
	Else
		apIsanKeshikomiFlg = True
	End If
	
End Sub
%>

<%
Sub afDenTorikeshiBtnJudge()
'************************************************************************
'*  関数名      : Sub afDenTorikeshiBtnJudge
'*  機能概要    : 伝票取消ボタン判断
'*  引数        : 
'*  戻り値      : 
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
	
	If  ( aparrHedderData(CON_HEDDER_DEN_SEIGYO_KUBUN, 0) = "2" Or aparrHedderData(CON_HEDDER_DEN_SEIGYO_KUBUN, 0) = "1") _
	  And aparrHedderData(CON_HEDDER_S_HACCHU_DAY, 0) <> "" _ 
	  Or (aparrHedderData(CON_HEDDER_KAIKAKESHIME_DATE, 0) >=  aparrHedderData(CON_HEDDER_KAIKAKE_DAY, 0) And aparrHedderData(CON_HEDDER_KENPIN_FLG, 0) <> "0") Then
	   
	   apDenTorikeshiFlg = False
	
	Else
		apDenTorikeshiFlg = True
	End If
	
End Sub
%>

<%
Sub afKakuteiBtnJudge()
'************************************************************************
'*  関数名      : Sub afKakuteiBtnJudge
'*  機能概要    : 確定ボタン判断
'*  引数        : 
'*  戻り値      : 
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
	
	If  (aparrHedderData(CON_HEDDER_KAIKAKESHIME_DATE, 0) >= aparrHedderData(CON_HEDDER_KAIKAKE_DAY, 0) And aparrHedderData(CON_HEDDER_ISAN_FLAG, 0) ="1" And aparrHedderData(CON_HEDDER_KENPIN_FLG, 0) <> "0" _ 
			And agDataPhase = CON_DATA_URIAGE) _
	 Or (aparrHedderData(CON_HEDDER_DEN_SEIGYO_KUBUN, 0) >= "2" And aparrHedderData(CON_HEDDER_KENPIN_FLG, 0) <> "0" _ 
	 		And agDataPhase = CON_DATA_URIAGE And (Not(apIsanKeshikomiFlg) Or Not(apDenTorikeshiFlg))) Then
	   
	   apKakuteiFlg = False
	   apIsanKeshikomiFlg = False
	   apDenTorikeshiFlg = False
	
	ElseIf aparrHedderData(CON_HEDDER_KAIKAKESHIME_DATE, 0) >= aparrHedderData(CON_HEDDER_KAIKAKE_DAY, 0) And aparrHedderData(CON_HEDDER_KENPIN_FLG, 0) <> "0" Then 
		apKakuteiFlg = False
		
	Else
		apKakuteiFlg = True
	End If
	
End Sub
%>


<%
Sub afTeiseiJudge()
'************************************************************************
'*  関数名      : Sub afTeiseiJudge
'*  機能概要    : 項目ラベル表示判断
'*  引数        : 
'*  戻り値      : 
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xListCnt
	Dim xList()
	DIm xintResult
	Dim xKaikakeShimeDay

	Set xParameterList = New ParameterList
	
	xSql = xSql & " SELECT "
	xSql = xSql & " 	  TOP 1 買掛締年月日 "
	xSql = xSql & " FROM  VJ_買掛締"
	xSql = xSql & " WHERE 企業CD = ?"
	xSql = xSql & " AND 仕入先CD = ? "
	xSql = xSql & " AND 買掛締年月日 >= ? "
	Call xParameterList.AddNumeric(aplngSentakuKigyoCD, 8, 0)		'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngSentakuShiireCD, 8, 0)		'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrUriageDay,10)				'売上日:Varchar(10, 0)
	xSql = xSql & " ORDER BY 買掛締年月日 DESC "
	
	'SQL実行
	xintResult = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xList, "afTeiseiJudge(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	
	Select Case xintResult
		Case SQL_NG
	   'SQLエラー

			apintDefault_ErrCd = 99
			Exit Sub

		Case  SQL_DATA_NONE,SQL_DATA_DEL
	   'データなし
	   
	   Case  Else
			'▼検品済
			If aparrHedderData(CON_HEDDER_KENPIN_FLG, 0) <> "0" Then
			
				xKaikakeShimeDay = xList(0,0)
				If Right(xKaikakeShimeDay ,2) = "99" Then
					xKaikakeShimeDay = Left(xKaikakeShimeDay,8) + "末日"
				End If
				
				apstrComment = "買掛締済みです。『" + xKaikakeShimeDay + "』以前の" + apUriageDayLbl + "の入力および修正はできません。"
				'項目ラベル表示------------------
				apAllTeiseiFlg = False
				
				apIsanKeshikomiFlg	= False		'[違算消込]ﾎﾞﾀﾝ:非表示
				apDenTorikeshiFlg	= False		'[伝票取消]ボタン:
				apKakuteiFlg		= False		'[確定]ボタン;
				apTankaSyuseiFlg    = "1"		'明細部:ﾗﾍﾞﾙ表示
			End If
	End Select
	If apintDefault_DisplayFlag = CON_MODE_TEISEI Then
		If  ( aparrHedderData(CON_HEDDER_DEN_SEIGYO_KUBUN, 0) = "2" Or aparrHedderData(CON_HEDDER_DEN_SEIGYO_KUBUN, 0) = "1") _
		  And aparrHedderData(CON_HEDDER_S_HACCHU_DAY, 0) <> ""  Then
			'項目ラベル表示------------------
			apTankaSyuseiFlg    = "1"		'明細部:ﾗﾍﾞﾙ表示
		End If
	End If
	
	If aparrHedderData(CON_HEDDER_DEN_SEIGYO_KUBUN, 0) = "3" And (aparrHedderData(CON_HEDDER_KENPIN_FLG, 0) <> "0" And agDataPhase = CON_DATA_URIAGE) Then
		'項目ラベル表示------------------
		apAllTeiseiFlg = False
		
		apIsanKeshikomiFlg	= False		'[違算消込]ﾎﾞﾀﾝ:非表示
		apDenTorikeshiFlg	= False		'[伝票取消]ボタン:
		apKakuteiFlg		= False		'[確定]ボタン;
		apTankaSyuseiFlg    = "1"		'明細部:ﾗﾍﾞﾙ表示
	End IF
	

End Sub
%>

<%
Sub asGetMessage()
'************************************************************************
'*  関数名      : Sub asGetMessage
'*  機能概要    : メッセージ判断
'*  引数        : 
'*  戻り値      : 
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
	Dim xIdx
	Dim xCountMsg
	xCountMsg = ""
	
	If (aparrHedderData(CON_HEDDER_KAIKAKESHIME_DATE,0) > aparrHedderData(CON_HEDDER_S_URIAGE_DAY,0)) AND  agDispPhase = CON_PHASE_MISYUKKA Then
		apstrComment = "既に該当年月の買掛締め処理が行われているため、伝票は訂正できません。"
		'項目ラベル表示------------------
		apAllTeiseiFlg = False
		
		apIsanKeshikomiFlg	= False		'[違算消込]ﾎﾞﾀﾝ:非表示
		apDenTorikeshiFlg	= False		'[伝票取消]ボタン:
		apKakuteiFlg		= False		'[確定]ボタン;
		apTankaSyuseiFlg    = "1"		'明細部:ﾗﾍﾞﾙ表示
	End If
	
	If (agDispPhase = CON_PHASE_NOMAL Or  agDataPhase = CON_DATA_URIAGE ) And aparrHedderData(CON_HEDDER_DEN_SEIGYO_KUBUN, 0) > "1" And aparrHedderData(CON_HEDDER_KENPIN_FLG, 0) <> "0" Then
		apstrComment = "「伝票制御区分：双方確定後」と設定されているため、既に出荷確定済みの当伝票は訂正できません。"
		'項目ラベル表示------------------
		apAllTeiseiFlg = False
		
		apIsanKeshikomiFlg	= False		'[違算消込]ﾎﾞﾀﾝ:非表示
		apDenTorikeshiFlg	= False		'[伝票取消]ボタン:
		apKakuteiFlg		= False		'[確定]ボタン;
		apTankaSyuseiFlg    = "1"		'明細部:ﾗﾍﾞﾙ表示
	End If
	
	'■食材使用可能ﾁｪｯｸ
	For xIdx = 0 To Ubound(aparrMeisaiData,2)
		If aparrMeisaiData(COL_MEISAI_SHOKUZAIDEL,xIdx) = "1" Then
			'項目ラベル表示------------------
			apAllTeiseiFlg = False
			
			apIsanKeshikomiFlg	= False		'[違算消込]ﾎﾞﾀﾝ:非表示
			apDenTorikeshiFlg	= False		'[伝票取消]ボタン:
			apKakuteiFlg		= False		'[確定]ボタン;
			apTankaSyuseiFlg    = "1"		'明細部:ﾗﾍﾞﾙ表示
			apSubHenFlg			= False     '[差分伝票登録][返品伝票登録]ボタン：非表示
			If xCountMsg <> "" Then
				xCountMsg = xCountMsg + ", "
			End If
			xCountMsg = xCountMsg + Cstr(CLng(xIdx) + 1) + "行目"
		End If
	Next
	If xCountMsg <> "" Then
		apstrComment = "使用できない食材が含まれるため伝票の訂正はできません。(" + xCountMsg + ")"
	End If
End Sub
%>
<%
Sub afCheckKamokuHikitsugi()
'************************************************************************
'*  関数名      : Function afCheckKamokuHikitsugi
'*  機能概要    : 科目違い伝票登録否認区分(M_企業仕入先)により引継科目CDを使用するかどうか判断する
'*  引数        : 
'*  戻り値      : 
'*  備考        : 科目違い伝票登録否認区分 = 1 (認めない）のとき、引継科目CDを使用しない
'*  更新履歴    : Rev 16.9.16  No.16_043 科目チェック機能強化(#623) by 酒匂
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xCnt
	Dim xTbl()

	Set xParameterList = New ParameterList
    
    '企業CDを引き継いでいない場合は、処理なし
    If cfTryCLng(aplngSentakuKigyoCD, 0) = 0 Then
        Exit Sub
    End If

	'SQL文
	xSql = "SELECT"
	xSql = xSql & " 科目違い伝票登録否認区分"
	xSql = xSql & " FROM M_企業仕入先"
	xSql = xSql & " WHERE 企業CD   = ?"
	xSql = xSql & " AND   仕入先CD = ?"
	Call xParameterList.AddNumeric(aplngSentakuKigyoCD, 8, 0)	'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngSentakuShiireCD, 8, 0)	'仕入先CD:Numeric(8, 0)

	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xCnt, xTbl, "afCheckKamokuHikitsugi(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
	Case SQL_DATA_NONE
		apintDefault_ErrCd = 99
	Case Else
        '科目違い伝票登録否認区分 = 1 (認めない）のとき、引継科目CDを使用しない
		If cfTryCLng(xTbl(0,0),0) = 1 Then
            aplngKamokuCD = 0
        End If
	End Select
	
	Set xParameterList = Nothing
	
End Sub
%>
<%
Sub asWriteSurveyLog()
'************************************************************************
'*  関数名      : Sub asWriteSurveyLog
'*  機能概要    : 調査用ログを出力する
'*  引数        : なし
'*  戻り値      : なし
'*  備考        : 
'*  更新履歴    : Rev 16.9.25  No.17_040 新規作成 by 松尾
'************************************************************************

    Call csOutputLogTxt(err.number, "meisai_vbs.asp" & ":伝票一覧・売掛明細照合からの遷移時に伝票番号が不正のため調査ログ出力", "Error", SESSION("PROCID"))
    Call csOutputLogTxt(err.number, "meisai_vbs.asp", "Error", SESSION("PROCID"))
    'リクエスト情報
    Call csOutputLogTxt(err.number, "meisai_vbs.asp" & ":REQUEST_METHOD        ＝ " & Request.ServerVariables("REQUEST_METHOD"), "Error", SESSION("PROCID"))
    Call csOutputLogTxt(err.number, "meisai_vbs.asp" & ":Request.Form          ＝ " & Request.Form, "Error", SESSION("PROCID"))
    'セッション情報
    Call csOutputLogTxt(err.number, "meisai_vbs.asp" & ":Session.SessionID     ＝ " & Session.SessionID, "Error", SESSION("PROCID"))
    Call csOutputLogTxt(err.number, "meisai_vbs.asp" & ":Session(""ComType"")    ＝ " & Session("ComType"), "Error", SESSION("PROCID"))
    Call csOutputLogTxt(err.number, "meisai_vbs.asp" & ":Session(""ComCD"")      ＝ " & Session("ComCD"), "Error", SESSION("PROCID"))
    Call csOutputLogTxt(err.number, "meisai_vbs.asp" & ":Session(""BrcCD"")      ＝ " & Session("BrcCD"), "Error", SESSION("PROCID"))
    Call csOutputLogTxt(err.number, "meisai_vbs.asp" & ":Session(""LogonID"")    ＝ " & Session("LogonID"), "Error", SESSION("PROCID"))
    Call csOutputLogTxt(err.number, "meisai_vbs.asp" & ":Session(""WK_ComType"") ＝ " & Session("WK_ComType"), "Error", SESSION("PROCID"))
    Call csOutputLogTxt(err.number, "meisai_vbs.asp" & ":Session(""Wk_ComCd"")   ＝ " & Session("Wk_ComCd"), "Error", SESSION("PROCID"))
    Call csOutputLogTxt(err.number, "meisai_vbs.asp" & ":Session(""WK_BrcCD"")   ＝ " & Session("WK_BrcCD"), "Error", SESSION("PROCID"))
    'クライアント情報
    Call csOutputLogTxt(err.number, "meisai_vbs.asp" & ":REMOTE_ADDR           ＝ " & Request.ServerVariables("REMOTE_ADDR"), "Error", SESSION("PROCID"))
    Call csOutputLogTxt(err.number, "meisai_vbs.asp" & ":HTTP_USER_AGENT       ＝ " & Request.ServerVariables("HTTP_USER_AGENT"), "Error", SESSION("PROCID"))
	
End Sub
%>
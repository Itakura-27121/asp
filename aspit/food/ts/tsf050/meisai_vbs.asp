<!-- meisai_vbs.asp -->

<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_tenposhokuzai.asp"-->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'セレクトボックス要素用配
	
	'==引継情報==
	Dim aplngDenpyouBangou             '伝票番号(N,8)
    Dim aplngMotoDenpyouBangou         '元伝票番号(N,8)
    Dim aplngShiiresakiDenpyoNum	   '仕入先伝票番号(表示用)
    Dim aplngShiireDenNo_Data		   '仕入先伝票番号(登録用)
    Dim aplngKigyoCd                   '企業CD(N,8)
    Dim apintTenpoCd                   '店舗CD(N,4)
    Dim apintTenpoFlg                  '店舗フラグ(N,1)
    Dim apintShiireY                   '仕入日(年)(N,4)
    Dim apintShiireM                   '仕入日(月)(N,2)
    Dim apintShiireD                   '仕入日(日)(N,2)
    Dim apSeisanShiireDay			   '精算仕入日
    Dim apintSeisanShiireY             '精算仕入日(年)(N,4)
    Dim apintSeisanShiireM             '精算仕入日(月)(N,2)
    Dim apintSeisanShiireD             '精算仕入日(日)(N,2)
    Dim apintSelectTenpoIdx            '選択店舗のselectｲﾝﾃﾞｯｸｽ(N,2)
    Dim aplngShiiresakiCd              '仕入先CD(N,8)
    Dim apintBumonCd                   '部門CD(N,4)
    Dim apintDenpyouKbn                '伝票区分(N,1)
    Dim apintShiharaiKbn               '支払区分(N,1)
    Dim apintKamokuCd				   '科目CD
	Dim apstrUsingDay				   '使用日
    Dim apintUsingY            	       '使用日(年)(N,4)
    Dim apintUsingM            	       '使用日(月)(N,2)
    Dim apintUsingD            	       '使用日(日)(N,2)
    Dim apintUsingDateTimeY            '使用日の初期値(年)(N,4)
        
    '==その他使用変数==
    Dim apintBikouShiyouFlg            '備考使用ﾌﾗｸﾞ(N,1)
    Dim apintTekiyouShiyouKbn          '摘要使用区分(N,1)
    Dim apintKakuteiShiyouFlg          '確定使用可否(N,1) false:不可、true：可
    Dim apstrComment                   'コメント(S,8)
    Dim apSyouhizeiTbl()			   '消費税関連配列(新消費税開始日,旧消費税率,新消費税率)
    Dim apintTekiyouKubun			   '摘要区分
    Dim apintBikouKubun				   '備考区分
    Dim apintFCKbn					   '店舗適用単価区分(FC区分)
    Dim apstrHacchuDate				   '発注日
    Dim apstrSysDate                   'ｼｽﾃﾑ日付
    
    '==ヘッダー部取得変数==
    Dim apCheckTbl()					'伝票情報配列
	Dim apMeisaiDataTbl()				'明細情報配列
	Dim apintMeisaiCount				'明細情報表示件数
    Dim apSyouhizeiRate					'設定消費税率
    Dim apSyouhizeiRateNow				'設定消費税率
    Dim apKaikakeShimetList()			'買掛締年月
    Dim apBikouSelectFlg				'備考セレクトボックスの中身判断(False:なし, True:あり)
    Dim apBikouList()					'備考セレクトボックスOption
    Dim aplngSoftoMerit_UseFlg          'ソフメリ対象企業かどうかの判断フラグ
    Dim apintUsingDateFlg               '使用日利用区分フラグ(0:利用しない、1:利用する（指定無しを許可）、2:利用する（指定無しを許可しない）)
    Dim apintUsingDateDefaultNum        '使用日初期値
    Dim apintKowakeNyuryokuRiyouFlg     '小分け入力利用区分(0:利用しない、1:食材毎に利用設定、2:利用する)
	Dim apintDefault_DisplayFlag
	' ⇒【初期表示ﾌﾗｸﾞとして使用】0:伝票登録時、1:伝票訂正、3:返品伝票、差分伝票登録時
	Dim aplngDenpyoSumMoneyIn			'伝票合計金額(税込)
	Dim aplngDenpyoSumMoneyOut			'伝票合計金額(税抜)
	Dim aplnghidDenSumMoney				'伝票合計金額
	Dim aplngSotozeiSyouhizei			'外税消費税
	Dim aplngTenpoDenpyoSumMoneyIn		'店舗伝票合計金額(税込)
	Dim aplngTenpoDenpyoSumMoneyOut		'店舗伝票合計金額(税抜)
	Dim aplnghidTenDenSumMoney			'店舗伝票合計金額
	Dim aplngTenpoSotozeiSyouhizei		'店舗外税消費税
	Dim aplngIsanDenpyoSumMoneyIn		'出荷情報：伝票合計金額(税込)
	Dim aplngIsanDenpyoSumMoneyOut		'出荷情報：伝票合計金額(税抜)
	Dim aplngIsanSotozeiSyouhizei		'出荷情報：外税消費税
	Dim aplngIsanTenpoDenpyoSumMoneyIn	'出荷情報：店舗伝票合計金額(税込)
	Dim aplngIsanTenpoDenpyoSumMoneyOut	'出荷情報：店舗伝票合計金額(税抜)
	Dim aplngIsanTenpoSotozeiSyouhizei	'出荷情報：店舗外税消費税

    '==ソフメリ項目用取得変数==
    Dim aparrTeikyoTimeTbl()			'M_提供時間の取得変数
    Dim aplngTeikyoTimeCnt			    'M_提供時間の取得カウント
	
	'==画面制御変数==
	Dim apIsanHandanFlg					'0:違算消込押下なし1:違算消込押下
	Dim apintIsanDataFlg				'違算消込ボタン、違算情報表示ボタン、出荷情報(True:表示、False:非表示)
	Dim apAllHensyuFlg					'全項目編集可否判断(True:可、False:不可)
	Dim apSabunHenBtnFlg				'差分/返品ボタン表示判断(True:表示、False:非表示)
	Dim apDenpyoTorikeshiFlg			'伝票取消ボタン表示判断(True:表示、False:非表示)
	Dim apShiireSuHensyuFlg				'仕入数量編集(True:可、False:不可)
	Dim apTankaHensyuFlg				'仕入単価/店舗単価編集(0:編集可、1:編集不可)
	
	Dim xKoushinSyokiFlg				'1:更新後「続けて新規伝票登録を行う」押下
	Dim apCommentFontsize				'コメントの文字の大きさ
	Dim apKoteiComment					'固定コメント

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 14. 2. 1 新規作成 by 安田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev.17.4.4   No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554)  by 力久
'*              : Rev.18.4.26  サーバー移行によるタイムアウトエラー改善 by 末永
'*              : Rev 18.6.15  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'************************************************************************
	apShiireSuHensyuFlg 		= True	'仕入数量編集(True:編集可[初期値セット]、False:編集不可)
	apTankaHensyuFlg 			= True	'仕入/店舗天下編集(True:編集可[初期値セット]、False:編集不可)
	apintMeisaiCount 			= 0		'明細情報表示件数に0をセット
	aplngDenpyoSumMoneyIn		= 0		'伝票合計金額(税込)
	aplngDenpyoSumMoneyOut		= 0		'伝票合計金額(税抜)
	aplnghidDenSumMoney			= 0		'伝票合計金額
	aplngSotozeiSyouhizei		= 0		'外税消費税
	aplngTenpoDenpyoSumMoneyIn	= 0		'店舗伝票合計金額(税込)
	aplngTenpoDenpyoSumMoneyOut	= 0		'店舗伝票合計金額(税抜)
	aplnghidTenDenSumMoney		= 0		'店舗伝票合計金額
	aplngTenpoSotozeiSyouhizei	= 0		'店舗外税消費税
	apstrComment				= ""	'コメント表示内容
	apKoteiComment				= ""	'固定コメント表示内容
	aplngMotoDenpyouBangou		= ""	'元伝票番号
	aplngShiiresakiDenpyoNum	= ""	'仕入先伝票番号(表示用)
	aplngShiireDenNo_Data		= 0		'仕入先伝票番号(登録用)
	apintSelectTenpoIdx			= 0		'選択店舗のselectインデックス
	aplngShiiresakiCd			= 0		'仕入先CD
	apintBumonCd				= 0     '部門CD
	apintKamokuCd				= 0		'科目CD
    apintShiharaiKbn 			= 0		'支払区分
    apintFCKbn					= 0		'店舗適用単価区分(FC区分)
    apstrHacchuDate				= ""	'発注日
    apintIsanDataFlg 			= False	'違算情報非表示
	apAllHensyuFlg 				= True	'全項目編集可能
	apDenpyoTorikeshiFlg 		= False	'伝票取消非表示
	apintKakuteiShiyouFlg		= true	'確定
    apintUsingY  		        = ""                            '使用日
    apintUsingM  		        = ""
    apintUsingD  		        = ""
    apintUsingDateTimeY  	    = CLng(left(cfSetDatetime,4))
    apstrUsingDay               = ""			
    apintUsingDateFlg           = P_CON_FLG_USINGDATE_NO_USE               '使用日を利用するかのフラグ    	
    apintUsingDateDefaultNum    = 0
    apintKowakeNyuryokuRiyouFlg = P_CON_KOWAKE_NYURYOKU_RIYOU_KUBUN_NOTUSE
    apstrSysDate                = cfSetDatetime()

	'メッセージフォントサイズ
	If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
		apCommentFontsize = "style='font-size:12;'"
	ElseIf cfEqDeviceType(G_CON_DEVICE_IPAD) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET)Then
		apCommentFontsize = "style='font-size:15;'"
	Else
		apCommentFontsize = ""
	End If
    
	'--------------------------------------------------
	'【tsf050】前画面からの引継値を取得
	'--------------------------------------------------
	Select Case apintDefault_DispMode
	        '**** 【メニューより】********************************
	        Case CON_PHASE_NEW_MENU '-- 新規登録（ﾒﾆｭｰ）
                Call csCollectOperationLog("初期表示(伝票登録(メニューより表示))")
	        	apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU
   				 xKoushinSyokiFlg = Request("hidKoushinSyokiFlg")
	            asGetParamNewMenu()

            '**** 【仕入伝票一覧（伝票訂正）】********************
			Case CON_PHASE_NEW_LIST '-- 新規登録(仕入伝票一覧)
                Call csCollectOperationLog("初期表示(伝票登録(仕入伝票一覧より表示))")
				apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU
			    asGetParamNewList()
			
			Case CON_PHASE_TEISEI   '-- 伝票番号クリック
                If Instr(Request.ServerVariables("HTTP_REFERER"),"gkf130") > 0 Then
                    Call csCollectOperationLog("初期表示(伝票訂正(買掛明細照合より表示))")
                Else
                    Call csCollectOperationLog("初期表示(伝票訂正(仕入伝票一覧より表示))")
                End If
				apintDefault_DisplayFlag =CON_MODE_TEISEI
                asGetParamTeisei()
                apIsanHandanFlg = Trim(CStr(Request("hidIsanHandanFlg")))
            
			'**** 【未検品一覧】**********************************
			Case CON_PHASE_MIKENPIN '-- 伝票番号クリック
                Call csCollectOperationLog("初期表示(伝票訂正(未検品一覧より表示))")
				apintDefault_DisplayFlag = CON_MODE_TEISEI
			    asGetParamMikenpin()
			
			'**** 【返品伝票】************************************
			Case CON_PHASE_HENPIN   '-- 伝票訂正の返品伝票作成より遷移
                Call csCollectOperationLog("初期表示(伝票登録(返品伝票)(伝票訂正より表示))")
				apintDefault_DisplayFlag = CON_MODE_HENPIN_SABUN
			    asGetParamHenpin()
				
			Case CON_PHASE_NEWHEN   '-- 伝票登録の返品伝票登録より遷移
                Call csCollectOperationLog("初期表示(伝票登録(返品伝票)(伝票登録より表示))")
				apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU
				xKoushinSyokiFlg = Request("hidKoushinSyokiFlg")
				If xKoushinSyokiFlg = "1" Then
   					'▼更新後新規追加
   					asGetParamNewMenu()
   				Else
   					'▼新規登録
   					asGetParamNewhen()
   				End If
			    
            
			'**** 【差分伝票】************************************
			Case CON_PHASE_SABUN    '-- 伝票訂正の差分伝票作成より遷移
                Call csCollectOperationLog("初期表示(伝票登録(差分伝票)(伝票訂正より表示))")
				apintDefault_DisplayFlag = CON_MODE_HENPIN_SABUN
			    asGetParamSabun()
			
			'**** 【買掛明細照合(gkf130)】********************************
			Case CON_PHASE_KAIKAKE  '-- 仕入訂正押下
                'gkf130で値が0 (CON_PHASE_TEISEI)を渡しているためここを通りません
                Call csCollectOperationLog("初期表示(伝票訂正(買掛明細照合より表示))")
				apintDefault_DisplayFlag = CON_MODE_TEISEI
                asGetParamKaikake()
			    
		End Select

	'--------------------------------------------------
	'【tsf050】追加ﾌﾗｸﾞ(更新フェーズ)を取得	（確定処理ｽﾄｱﾄﾞで利用）
	'--------------------------------------------------
	If apintDefault_DataMode <> CON_DATA_NONE Then
	'	select case apintDefault_DataMode
	'		case CON_DATA_SHIIRE_SABUNHENPI 
	'			agintUpdPhase = CON_DATA_SHIIRE
	'		case CON_DATA_YOTEI_SABUNHENPI
	'			agintUpdPhase = CON_DATA_YOTEI
	'	end select
		
		select case apintDefault_DispMode
			case CON_PHASE_NEWHEN,CON_PHASE_NEW_LIST,CON_PHASE_NEW_MENU
				agintUpdPhase = 2
			case CON_PHASE_HENPIN,CON_PHASE_SABUN
				agintUpdPhase = 3
			case else
				agintUpdPhase = apintDefault_DispMode
		end select
	Else	'apintDefault_DataMode = CON_DATA_NONE
		agintUpdPhase = 3
	End If
	
	'--------------------------------------------------
	'【tsf050】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'仕入先リストの存在チェック(新規登録時はチェックを行う)
   	Select Case apintDefault_DispMode
    Case CON_PHASE_NEW_MENU, CON_PHASE_NEW_LIST, CON_PHASE_HENPIN, CON_PHASE_NEWHEN, CON_PHASE_SABUN
        If Not afIsExistShiiresakiList_Param(apintFcMode, aplngKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
	    	Exit Sub
        End If
    Case Else
    End Select 	

	'科目リストの存在チェック
	If Not cfIsExistKamokuList_Param(apintFcMode, aplngKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, _
									 G_CON_KAMOKU_SELECT_SUMMARY_KUBUN_ALL, G_CON_KAMOKU_SELECT_COST_KUBUN_ALL, G_CON_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_ALL_GYOMU, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 4
		Exit Sub
	End If

    'M_発注ｺﾝﾄﾛｰﾙから各定義値取得
    If Not afGetHacchuCtrl() Then
		Exit Sub
    End If
 
    'ソフメリ対象企業だった場合
	If aplngSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Then
        If Not afGetTeikyoTime() Then
            Exit Sub
        End If
    End If

	'--------------------------------------------------
	'【tsf050】ヘッダー部情報の取得
	'--------------------------------------------------				
	Select Case apintDefault_DispMode
	    '--【新規伝票】
	    Case CON_PHASE_NEWHEN, CON_PHASE_NEW_MENU, CON_PHASE_NEW_LIST
		         '新規登録に必要なマスタ情報はmeisai_js.aspで取得
		         
		    	If apintWkComType =  CON_TENPO Or (xKoushinSyokiFlg = "1" And apintSelectTenpoIdx = "") Then
		    		'店舗CDから店舗Indexを求める
		    		afHyouji_Tenpo()
		    		If apintDefault_ErrCd <> 0 Then
						Exit Sub
					End If
		    	End If
	    	
	    '--【伝票訂正】
	    Case CON_PHASE_TEISEI, CON_PHASE_HENPIN, CON_PHASE_SABUN, CON_PHASE_KAIKAKE, CON_PHASE_MIKENPIN
	            '▼伝票情報の取得
				asGetData()
				If apintDefault_ErrCd <> 0 Then
					Exit Sub
				End If
				
				'▼明細部情報の取得
				asGetMeisaiData()
				If apintDefault_ErrCd <> 0 Then
					Exit Sub
				End If
				
		End Select
	
	'▼消費税率取得
	asGetSyouhizeiRate()
	If apintDefault_ErrCd <> 0 Then
		Exit Sub
	End If
	
	'▼備考・摘要使用判断
	afTekiyoCheck()
	If apintDefault_ErrCd <> 0 Then
		Exit Sub
	End If
	
	'▼差分・返品ボタン表示/非表示判断
	asGeSabunHenpinButton()
		
	'在庫締(締年月入力チェック、コメント取得)
    asJudgZaiko()
    If apintDefault_ErrCd <> 0 Then
        Exit Sub
    End If
    
     '買掛締
     asGetKaikakeComment()
     If apintDefault_ErrCd <> 0 Then
         Exit Sub
     End If
	
	'▼違算表示/非表示判断
	asGetIsanInfomation()
	
	'▼伝票取消ボタン表示/非表示判断
	asGetDenpyoTorikeshiButton()
	
	If apstrComment <> "" Then apstrComment = apstrComment + "</TABLE>" End If
	
End Sub

Function afGetHacchuCtrl()
'************************************************************************
'*	関数名			: afGetHacchuCtrl() 
'*	機能概要		: M_発注ｺﾝﾄﾛｰﾙから各定義値取得
'*	引数			: 無し
'*	戻り値			: True : 成功   False : 失敗
'*	備考			: 
'*  更新履歴        : Rev 16.6.2   No.16_007 ホンダ開発(#208) by 藤本
'*  　　　　　　　　: Rev 18.6.15  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xintResult
    Dim xListCnt
	Dim xHCtrlList()

    afGetHacchuCtrl = False

	Set xParameterList = New ParameterList

    xSql = xSql & " SELECT ｿﾌﾒﾘ使用ﾌﾗｸﾞ, 使用日利用区分, 使用日初期値, 小分け入力利用区分 "
	xSql = xSql & "   FROM M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
	xSql = xSql & " WHERE  M_発注ｺﾝﾄﾛｰﾙ.企業CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD:Numeric(8, 0)
	'SQL実行
    xintResult = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xHCtrlList, "afGetHacchuCtrl(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xintResult
    Case SQL_SUCCESS	
        If xHCtrlList(0,0) = "1" then  'ｿﾌﾒﾘ使用ﾌﾗｸﾞ
            '発注書兼納品書No.表示
	    	aplngSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST
            '使用日 非表示
            apintUsingDateFlg = P_CON_FLG_USINGDATE_NO_USE
        Else
            '発注書兼納品書No.非表示
    		aplngSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_NOTEXIST
            '使用日 表示
            apintUsingDateFlg = xHCtrlList(1,0)
            '使用日　初期値
            apintUsingDateDefaultNum = xHCtrlList(2,0)
        End If   
        '小分け入力利用区分
        apintKowakeNyuryokuRiyouFlg = xHCtrlList(3,0)     
    Case SQL_DATA_NONE	
        '発注書兼納品書No.非表示
		aplngSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_NOTEXIST
        '使用日非表示
        apintUsingDateFlg = P_CON_FLG_USINGDATE_NO_USE
        '小分け入力利用区分
        apintKowakeNyuryokuRiyouFlg = P_CON_KOWAKE_NYURYOKU_RIYOU_KUBUN_NOTUSE
    Case Else
        'SQL_NG
		Set xParameterList = Nothing
		apintDefault_ErrCd = 99
		afGetHacchuCtrl = False
    End Select


    afGetHacchuCtrl = True
End Function



Function afGetTeikyoTime()
'************************************************************************
'*	関数名			: afGetTeikyoTime() 
'*	機能概要		: 提供時間を取得
'*	引数			: 無し
'*	戻り値			: True : 成功   False : 失敗
'*	備考			: 
'*  更新履歴        : Rev 16.6.2   No.16_007 ホンダ開発(#208) by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xintResult

    afGetTeikyoTime = False
	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " SELECT 提供時間CD "
    xSql = xSql & "       ,提供時間名称 "
	xSql = xSql & "   FROM MNT_提供時間 "
	xSql = xSql & " WHERE  企業CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	'企業CD:Numeric(8, 0)

	'SQL実行
	xintResult = cfMkArraySearchData_Param(xSql, xParameterList , aplngTeikyoTimeCnt , aparrTeikyoTimeTbl , "afGetTeikyoTime(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)

	Select Case xintResult
	Case SQL_NG
		Set xParameterList = Nothing
		apintDefault_ErrCd = 99
		Exit Function
	Case SQL_DATA_NONE
	Case Else
	End Select

    afGetTeikyoTime = True
End Function

'【▼ヘッダー部情報取得】-------------------------------------------------------------------------------

Sub asGetData()
'************************************************************************
'*	関数名			: asGetData
'*	機能概要		: 伝票情報の取得
'*	引数			: 
'*	備考			:
'*	更新履歴		: Rev 14. 2. 1 新規作成 by 安田
'*                  : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'*                  : Rev 16. 3.28 未検品一覧からの遷移時、違算消込を実施できるよう修正
'*                  : Rev.17.4.4   No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554)  by 力久
'*                  : Rev.18.6.15   No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応  by 石川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xCheckCnt
	Dim xTblNm			'ﾃｰﾌﾞﾙ名称
    DIm xResultCode

	Select Case apintDefault_DataMode
	Case CON_DATA_SHIIRE, CON_DATA_SHIIRE_SABUNHENPI
		xTblNm = "S_仕入伝票"
		
	Case CON_DATA_YOTEI, CON_DATA_YOTEI_SABUNHENPI
		xTblNm = "S_入出荷予定伝票"
	End Select
	
	Set xParameterList = New ParameterList

	xSql = xSql & "SELECT "
	xSql = xSql & 		 xTblNm & "HF.企業伝票番号"
	xSql = xSql & "	," & xTblNm & "HF.元企業伝票番号"
	xSql = xSql & " ," & xTblNm & "HF.伝票区分"
	xSql = xSql & " ," & xTblNm & "HF.支払区分"
	xSql = xSql & " 	,IsNull( " & xTblNm & "HF.仕入日,'')"
	xSql = xSql & " ," & xTblNm & "HF.精算仕入日"
	xSql = xSql & "		,M_店舗.店舗CD"
	xSql = xSql & "		,M_店舗.店舗名称"
	xSql = xSql & "		,M_部門.部門名称"
	xSql = xSql & "		,M_企業仕入先.仕入先CD"
	xSql = xSql & "		,M_企業仕入先.仕入先略称"
	xSql = xSql & "		,M_科目.科目名称"
	xSql = xSql & " ," & xTblNm & "HF.伝票合計金額"
	xSql = xSql & " ," & xTblNm & "HF.伝票外税対象金額"
	xSql = xSql & " ," & xTblNm & "HF.伝票外税消費税金額"
	xSql = xSql & "		,M_企業仕入先.合計端数桁数"
	xSql = xSql & "		,M_企業仕入先.合計端数処理区分"
	xSql = xSql & "		,M_企業仕入先.消費税端数桁数"
	xSql = xSql & "		,M_企業仕入先.消費税端数処理区分"
	xSql = xSql & " ," & xTblNm & "HF.仕入先CD"
	xSql = xSql & " ," & xTblNm & "HF.部門CD"
	xSql = xSql & " ," & xTblNm & "HF.科目CD"
	xSql = xSql & "		,M_店舗.店舗区分"
	xSql = xSql & "		,M_店舗.業態CD"
	xSql = xSql & " ," & xTblNm & "HF.店舗伝票合計金額"
	xSql = xSql & " ," & xTblNm & "HF.店舗伝票外税対象金額"
	xSql = xSql & " ," & xTblNm & "HF.店舗伝票外税消費税金額"
	xSql = xSql & " ," & xTblNm & "HF.検品区分"
	xSql = xSql & " ," & xTblNm & "HF.仕入先営業所CD"
	xSql = xSql & " ," & xTblNm & "HF.更新日付"
	xSql = xSql & " ,IsNull( " & xTblNm & "HF.発注日,'')"
	xSql = xSql & " ," & xTblNm & "HF.仕入先伝票番号"
	xSql = xSql & "		,FC区分 店舗適用単価区分"
	xSql = xSql & "		,M_企業仕入先.伝票制御区分"
	xSql = xSql & "		,M_企業仕入先.検品制御区分 "
	xSql = xSql & "		,IsNull(M_店舗仕入先選択.自動検品区分,0)"
	xSql = xSql & "	,IsNull(S_売上伝票HF.企業CD,0) AS 出荷確定ﾌﾗｸﾞ"
	xSql = xSql & "	,CASE WHEN IsNull(S_売上伝票HF.店舗伝票合計金額+S_売上伝票HF.店舗伝票外税消費税金額,0) "
	xSql = xSql & "						=" & xTblNm & "HF.店舗伝票合計金額 + " & xTblNm & "HF.店舗伝票外税消費税金額"
	xSql = xSql &" 		  	   AND IsNull(S_売上伝票HF.伝票合計金額+S_売上伝票HF.伝票外税消費税金額,0) "
	xSql = xSql & "						= " & xTblNm & "HF.伝票合計金額+ " & xTblNm & "HF.伝票外税消費税金額"
	xSql = xSql &" 		  	   AND CASE WHEN M_企業仕入先.締日 >= RIGHT( " & xTblNm & "HF.精算仕入日,2) "
	xSql = xSql & " 	           		THEN LEFT( " & xTblNm & "HF.精算仕入日,7) "
	xSql = xSql & "				   		ELSE LEFT(CONVERT(varchar,DATEADD(mm,1, " & xTblNm & "HF.精算仕入日),111),7) END"
	xSql = xSql & " 					= CASE WHEN M_企業仕入先.締日 >= RIGHT(S_売上伝票HF.売上日,2) "
	xSql = xSql & "							   THEN LEFT(S_売上伝票HF.売上日,7) "
	xSql = xSql & "							   ELSE LEFT(CONVERT(varchar,DATEADD(mm,1,S_売上伝票HF.売上日),111),7) END"
	xSql = xSql & "  THEN 1 "
	xSql = xSql & "	 ELSE 0 END AS 違算ﾌﾗｸﾞ"
	Select Case apintDefault_DataMode
	Case CON_DATA_SHIIRE, CON_DATA_SHIIRE_SABUNHENPI
		xSql = xSql & "	,IsNull( " & xTblNm & "HF.備考,'')"
	Case CON_DATA_YOTEI, CON_DATA_YOTEI_SABUNHENPI
		xSql = xSql & "	,'' "	'S_入出荷予定伝票に「備考」項目なし
	End Select
		
	xSql = xSql & "		,IsNull(S_売上伝票HF.備考,'')"
	xSql = xSql & ", " & xTblNm & "HF.摘要設定"
	xSql = xSql & ", " & xTblNm & "ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & ",     M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称"
	xSql = xSql & ",     IsNull(" & xTblNm & "ｻﾌﾞHF.消費税率,0)"
	xSql = xSql & ", " & xTblNm & "ｻﾌﾞHF.伝票内税消費税金額"
	xSql = xSql & ", " & xTblNm & "ｻﾌﾞHF.店舗伝票内税消費税金額"
	xSql = xSql & ", " & xTblNm & "HF.更新日付"
	xSql = xSql & ",  IsNull(M_発注ｺﾝﾄﾛｰﾙ.使用開始日,'0000/00/00')"
	xSql = xSql & "		,IsNull(S_売上伝票HF.売上日,0)"
	xSql = xSql & "		,IsNull(S_売上伝票HF.出荷日,0)"
	xSql = xSql & "		,IsNull(S_売上伝票HF.伝票合計金額,0)"
	xSql = xSql & "		,IsNull(S_売上伝票HF.伝票外税消費税金額,0)"
	xSql = xSql & "		,IsNull(S_売上伝票HF.店舗伝票合計金額,0)"
	xSql = xSql & "		,IsNull(S_売上伝票HF.店舗伝票外税消費税金額,0)"
	xSql = xSql & "		,IsNull(S_売上伝票ｻﾌﾞHF.消費税率,0)"
	xSql = xSql & "		,IsNull(S_売上伝票ｻﾌﾞHF.伝票内税消費税金額,0)"
	xSql = xSql & "		,IsNull(S_売上伝票ｻﾌﾞHF.店舗伝票内税消費税金額,0)"
    xSql = xSql & "     ,IsNull(M_企業仕入先.新規伝票登録制御区分, 0)"
	xSql = xSql & "		,IsNull(" & xTblNm & "ｻﾌﾞMF.発注書兼納品書番号,0) "
    xSql = xSql & "		,IsNull(" & xTblNm & "ｻﾌﾞMF.実施日,'0000/00/00') "    
	
	xSql = xSql & " FROM  (SELECT * FROM " & xTblNm & "HF"
	xSql = xSql & " WHERE 企業CD= ? "
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	xSql = xSql & " AND   企業伝票番号= ? "
	Call xParameterList.AddNumeric(aplngDenpyouBangou, 8, 0)	'伝票番号:Numeric(8, 0)
	'▼店舗ログイン-------------------------------------------
	If CStr(Session("WK_ComType")) = "4" Then
		xSql = xSql & " AND 店舗CD=" & CStr(Session("WK_BrcCD"))
	End if
	'---------------------------------------------------------
	xSql = xSql &") " & xTblNm & "HF"
	
	xSql = xSql & " INNER JOIN M_企業仕入先" 
	xSql = xSql & "  		ON M_企業仕入先.仕入先CD = " & xTblNm & "HF.仕入先CD"
	xSql = xSql & " 	   AND M_企業仕入先.企業CD = " & xTblNm & "HF.企業CD"
	If aplngKigyoCd = aplngLogonKigyoCd Then	'▼引継企業CD = セッション企業CD
		xSql = xSql & " INNER JOIN M_店舗"
	Else										'▼引継企業CD <> セッション企業CD → FCｻﾞｰなので店舗を絞り込み
		xSql = xSql & " INNER JOIN (SELECT * FROM M_店舗 WHERE FCｻﾞｰ企業CD = ?) M_店舗"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	End If
	xSql = xSql & " 	 ON  " & xTblNm & "HF.店舗CD = M_店舗.店舗CD"
	xSql = xSql & " 	 AND " & xTblNm & "HF.企業CD = M_店舗.企業CD"
	xSql = xSql & " LEFT JOIN M_部門"
	xSql = xSql & " 	 ON  " & xTblNm & "HF.企業CD = M_部門.企業CD"
	xSql = xSql & " 	 AND " & xTblNm & "HF.店舗CD = M_部門.店舗CD"
	xSql = xSql & " 	 AND " & xTblNm & "HF.部門CD = M_部門.部門CD"
	xSql = xSql & " LEFT JOIN M_店舗仕入先選択"	
	xSql = xSql & " 	 ON  " & xTblNm & "HF.企業CD = M_店舗仕入先選択.企業CD"
	xSql = xSql & " 	 AND " & xTblNm & "HF.店舗CD = M_店舗仕入先選択.店舗CD"
	xSql = xSql & " 	 AND " & xTblNm & "HF.仕入先CD = M_店舗仕入先選択.仕入先CD"
	xSql = xSql & " LEFT JOIN M_科目"
	xSql = xSql & " 	 ON  " & xTblNm & "HF.企業CD = M_科目.企業CD"
	xSql = xSql & " 	 AND " & xTblNm & "HF.科目CD = M_科目.科目CD"
	xSql = xSql & " LEFT JOIN S_売上伝票HF"	
	xSql = xSql & " 	 ON  " & xTblNm & "HF.企業CD 		 = S_売上伝票HF.企業CD"
	xSql = xSql & " 	 AND " & xTblNm & "HF.企業伝票番号 = S_売上伝票HF.企業伝票番号"
	xSql = xSql & " LEFT JOIN " & xTblNm & "ｻﾌﾞHF"	'JOIN(S_参照テーブルサブHF)
	xSql = xSql & " 	 ON  " & xTblNm & "HF.企業CD = " & xTblNm & "ｻﾌﾞHF.企業CD"
	xSql = xSql & " 	 AND " & xTblNm & "HF.企業伝票番号 = " & xTblNm & "ｻﾌﾞHF.企業伝票番号"
	xSql = xSql & " LEFT JOIN M_仕入先配送ﾊﾟﾀｰﾝ"
	xSql = xSql & " 	 ON  " & xTblNm & "HF.企業CD = M_仕入先配送ﾊﾟﾀｰﾝ.企業CD"
	xSql = xSql & " 	 AND " & xTblNm & "HF.仕入先CD = M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD"
	xSql = xSql & " 	 AND " & xTblNm & "ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD = M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD"
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & "         SELECT "
    xSql = xSql & "           企業CD "
    xSql = xSql & "           , 企業伝票番号 "
    xSql = xSql & "           , 発注書兼納品書番号 "
    xSql = xSql & "           , 実施日 "
    xSql = xSql & "         FROM " & xTblNm & "ｻﾌﾞMF "
    xSql = xSql & "        WHERE 行番号 = 1 "
    xSql = xSql & "       ) " & xTblNm & "ｻﾌﾞMF "
    xSql = xSql & "        ON " & xTblNm & "HF.企業CD = " & xTblNm & "ｻﾌﾞMF.企業CD "
    xSql = xSql & "       AND " & xTblNm & "HF.企業伝票番号 = " & xTblNm & "ｻﾌﾞMF.企業伝票番号 "
	xSql = xSql & " LEFT JOIN M_発注ｺﾝﾄﾛｰﾙ"
	xSql = xSql & " 	 ON  " & xTblNm & "HF.企業CD = M_発注ｺﾝﾄﾛｰﾙ.企業CD"
	xSql = xSql & " LEFT JOIN S_売上伝票ｻﾌﾞHF"
	xSql = xSql & " 	 ON  " & xTblNm & "HF.企業CD 		 = S_売上伝票ｻﾌﾞHF.企業CD"
	xSql = xSql & " 	 AND " & xTblNm & "HF.企業伝票番号 	 = S_売上伝票ｻﾌﾞHF.企業伝票番号"

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xCheckCnt, apCheckTbl, "asGetData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	'正常
		'仕入日空チェック
		If apCheckTbl(CON_HEDDER_S_SHIIRE_DAY,0) = "" Then
			apintDefault_ErrCd = 5
			Set xParameterList = Nothing
			Exit Sub
		End If
		
		'【伝票区分】---------------------
		If apintDefault_DispMode = CON_PHASE_HENPIN Then
			apintDenpyouKbn = 1
		ElseIf apintDefault_DispMode = CON_PHASE_SABUN Then
		 	apintDenpyouKbn = 0
		Else
			apintDenpyouKbn = apCheckTbl(CON_HEDDER_S_DENPYO_KUBUN,0)
		End If
		'【仕入先伝票番号番号(表示用)】---------------------
		If apCheckTbl(CON_HEDDER_S_HACCHU_DAY,0) = "" And apCheckTbl(CON_HEDDER_S_SHIIRESAKI_DENPYO_NUM,0) <> "0" And apintDefault_DisplayFlag = CON_MODE_TEISEI Then
			aplngShiiresakiDenpyoNum =  apCheckTbl(CON_HEDDER_S_SHIIRESAKI_DENPYO_NUM,0)
		Else
			aplngShiiresakiDenpyoNum = ""
		End If
		
		'【仕入先CD】---------------------
		aplngShiiresakiCd =  apCheckTbl(CON_HEDDER_SHIIRESAKI_CD,0)
		'【部門CD】---------------------
		apintBumonCd =  apCheckTbl(CON_HEDDER_S_BUMON_CD,0)
		'【科目CD】---------------------
		apintKamokuCd =  apCheckTbl(CON_HEDDER_S_KAMOKU_CD,0)
    	'【支払区分】---------------------
    	apintShiharaiKbn = apCheckTbl(CON_HEDDER_S_SHIHARAI_KUBUN,0)
		
		If apintDefault_DisplayFlag = CON_MODE_TEISEI Then '伝票訂正
			'【元伝票番号】---------------------
			aplngMotoDenpyouBangou =  apCheckTbl(CON_HEDDER_S_MOTO_DENPYO_NUM,0)
			'【発注日】---------------------
			apstrHacchuDate =  apCheckTbl(CON_HEDDER_S_HACCHU_DAY,0)
			'【仕入先伝票番号番号(登録用)】---------------------
			aplngShiireDenNo_Data = apCheckTbl(CON_HEDDER_S_SHIIRESAKI_DENPYO_NUM,0)
		Else												'差分・返品伝票登録時
			'【元伝票番号】---------------------
			aplngMotoDenpyouBangou =  apCheckTbl(CON_HEDDER_S_DENPYO_NUM,0)
			'【発注日】---------------------
			apstrHacchuDate =  ""
			'【仕入先伝票番号番号(登録用)】---------------------
			aplngShiireDenNo_Data = 0
		End If
		'【店舗適用単価区分(FC区分)】---------------------
    	apintFCKbn = apCheckTbl(CON_HEDDER_TENPO_TANKA_KUBUN,0)
	
    Case SQL_DATA_NONE
		'データ無し処理
		Set xParameterList = Nothing
		apintDefault_ErrCd = 5
		Exit Sub
    Case Else
        'SQL_NG
		Set xParameterList = Nothing
		apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Exit Sub
    End Select


	'発注ｺﾝﾄﾛｰﾙ.使用開始日>精算仕入日→空白表示
	'If apCheckTbl(CON_HEDDER_HATYU_USESTARTDAY,0) > apCheckTbl(CON_HEDDER_S_SEISAN_SHIIRE_DAY,0) Then
	'	aplngDenpyoSumMoneyIn		= ""
	'	aplngDenpyoSumMoneyOut		= ""
	'	aplngTenpoDenpyoSumMoneyIn	= ""
	'	aplngTenpoDenpyoSumMoneyOut	= ""
		If apIsanHandanFlg = "1" And Not cfEqDeviceType(G_CON_DEVICE_PC) Then
			aplngSotozeiSyouhizei		= Clng(apCheckTbl(CON_HEDDER_DENPYO_SOTOZEI_SYOUHIZEI, 0))		'外税消費税
			aplngTenpoSotozeiSyouhizei	= Clng(apCheckTbl(CON_HEDDER_TENPO_DENPYO_SOTOZEI_SYOUHIZEI , 0))	'店舗外税消費税
			aplnghidDenSumMoney			= Clng(apCheckTbl(CON_HEDDER_DENPYO_GOUKEI, 0))
			aplnghidTenDenSumMoney		= Clng(apCheckTbl(CON_HEDDER_TENPO_DENPYO_GOUKEI, 0))
		Else
			aplngSotozeiSyouhizei		= Clng(apCheckTbl(CON_HEDDER_S_DENPYO_SOTOZEI_SYOUHIZEI, 0))	'外税消費税
			aplngTenpoSotozeiSyouhizei	= Clng(apCheckTbl(CON_HEDDER_S_TENPO_SOTOZEI_SYOUHIZEI , 0))	'店舗外税消費税
			aplnghidDenSumMoney			= Clng(apCheckTbl(CON_HEDDER_S_DENPYO_GOUKEI, 0))
			aplnghidTenDenSumMoney		= Clng(apCheckTbl(CON_HEDDER_S_TENPO_GOUKEI, 0))
		End If
	'End If
	
	'【仕入日】年・月・日
	apintShiireY  = CLng(left(apCheckTbl(CON_HEDDER_S_SHIIRE_DAY,0),4))
	apintShiireM = CLng(mid(apCheckTbl(CON_HEDDER_S_SHIIRE_DAY,0),6,2))
	apintShiireD 	 = CLng(mid(apCheckTbl(CON_HEDDER_S_SHIIRE_DAY,0),9,2))
	
	'【精算仕入日】年・月・日
	apintSeisanShiireY  = CLng(left(apCheckTbl(CON_HEDDER_S_SEISAN_SHIIRE_DAY,0),4))
	apintSeisanShiireM  = CLng(mid(apCheckTbl(CON_HEDDER_S_SEISAN_SHIIRE_DAY,0),6,2))
	apintSeisanShiireD  = CLng(mid(apCheckTbl(CON_HEDDER_S_SEISAN_SHIIRE_DAY,0),9,2))
	apSeisanShiireDay   = apCheckTbl(CON_HEDDER_S_SEISAN_SHIIRE_DAY,0)

    '【使用日】年・月・日
    apstrUsingDay   = apCheckTbl(CON_HEDDER_USING_DATE,0)
    If apCheckTbl(CON_HEDDER_USING_DATE, 0) <> "0000/00/00" Then        
        If Trim(apCheckTbl(CON_HEDDER_USING_DATE, 0)) <> "" Then 
	        apintUsingY     = CLng(left(apCheckTbl(CON_HEDDER_USING_DATE,0),4))
            apintUsingM     = cfZeroFmt(CLng(mid(apCheckTbl(CON_HEDDER_USING_DATE, 0),6,2)), 2)       	    
            apintUsingD     = cfZeroFmt(CLng(mid(apCheckTbl(CON_HEDDER_USING_DATE, 0),9,2)), 2)   	        
        End If
    End If

End Sub


Sub asGetSyouhizeiRate()
'************************************************************************
'*	関数名			: asGetSyouhizeiRate
'*	機能概要		: 消費税率取得
'*	引数			: 
'*	備考			:
'*	更新履歴		: Rev 14. 2. 1 新規作成 by 安田
'*                  : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xListCnt
	Dim xResultCode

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
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xListCnt, apSyouhizeiTbl, "asGetSyouhizeiRate(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	'正常
		Select Case apintDefault_DispMode
	    Case CON_PHASE_TEISEI, CON_PHASE_HENPIN, CON_PHASE_SABUN, CON_PHASE_KAIKAKE, CON_PHASE_MIKENPIN
	    '--伝票訂正時   
			If apSyouhizeiTbl(0,0) > apSeisanShiireDay  Then
				'旧消費税率
				apSyouhizeiRate = apSyouhizeiTbl(2,0)		'設定消費税率
				apSyouhizeiRateNow = apSyouhizeiTbl(2,0)	'現消費税率
			Else
				'新消費税率
				apSyouhizeiRate = apSyouhizeiTbl(1,0)	
				apSyouhizeiRateNow = apSyouhizeiTbl(1,0)
			End If
	    	
	    	If apCheckTbl(CON_HEDDER_SYOUHIZEI_RATE,0) <> 0 Then '参照テーブルｻﾌﾞが存在する

				If apIsanHandanFlg <> "1" Then	'ﾀﾌﾞﾚｯﾄ/ｽﾏｰﾄﾌｫﾝ用違算判断
					'参照テーブルサブの消費税率
					apSyouhizeiRate = apCheckTbl(CON_HEDDER_SYOUHIZEI_RATE,0)
				Else
					If apCheckTbl(CON_HEDDER_URIAGE_SYOUHIZEI_RATE,0) <> 0 Then 
						'売上伝票ｻﾌﾞの消費税率
						apSyouhizeiRate = apCheckTbl(CON_HEDDER_URIAGE_SYOUHIZEI_RATE,0)
					End If
				End If
			End If
			
		Case Else
		'--伝票新規登録時
			If apSyouhizeiTbl(0,0) > apSeisanShiireDay Then
				'旧消費税率
				apSyouhizeiRate = apSyouhizeiTbl(2,0)	
				apSyouhizeiRateNow = apSyouhizeiTbl(2,0)
			Else
				'新消費税率
				apSyouhizeiRate = apSyouhizeiTbl(1,0)	
				apSyouhizeiRateNow = apSyouhizeiTbl(1,0)
			End If
		 End Select
    Case SQL_DATA_NONE
		Set xParameterList = Nothing
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG
		Exit Sub
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Sub
    End Select

End Sub


Sub afTekiyoCheck()
'************************************************************************
'*	関数名			: afTekiyoCheck() 
'*	機能概要		: 備考・摘要使用判断
'*	引数			: 
'*	戻り値			: 摘要欄の表示区分（0;使用不可 1;CDのみ 2;文言のみ 3;CD+文言）
'*	備考			:
'*	更新履歴		:  Rev 14. 2. 1 新規作成 by 安田
'*                  : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xListCnt
	Dim xBikouTekiyouTbl()
	Dim xBikouTbl()
    DIm xResultCode

	Select Case apintDefault_DispMode
	 Case CON_PHASE_TEISEI, CON_PHASE_HENPIN, CON_PHASE_SABUN, CON_PHASE_KAIKAKE, CON_PHASE_MIKENPIN
	    '--伝票訂正時 = 仕入先CDあり
        If aplngSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Then
            'ソフメリ使用の場合は備考・摘要を必ず使用する
		      '【摘要区分】---------------------------
			    apintTekiyouKubun	= 1
		      '【備考区分】---------------------------
			    apintBikouKubun		= 1
		      '【備考使用ﾌﾗｸﾞ】-----------------------
			    apintBikouShiyouFlg	= 1
        Else
		    Set xParameterList = New ParameterList
		
		    xSql = ""
		    xSql = xSql & " SELECT 摘要区分"
		    xSql = xSql & "		  ,備考区分"
		    xSql = xSql & " FROM   M_摘要管理 "
		    xSql = xSql & " WHERE  企業CD = ? "
		    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)									'企業CD:Numeric(8, 0)
		    xSql = xSql & " AND 仕入先CD = ? "
		    Call xParameterList.AddNumeric(apCheckTbl(CON_HEDDER_SHIIRESAKI_CD,0), 8, 0)		'仕入先CD:Numeric(8, 0)

		    'SQL実行
            xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xListCnt, xBikouTekiyouTbl, "afTekiyoCheck(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
		    '正常
		      '【摘要区分】--------------------------
			    apintTekiyouKubun	= xBikouTekiyouTbl(0,0)
		      '【備考区分】--------------------------
			    apintBikouKubun		= xBikouTekiyouTbl(1,0)
            Case SQL_DATA_NONE
			    'データ無し処理
		      '【摘要区分】---------------------------
			    apintTekiyouKubun	= 0
		      '【備考区分】---------------------------
			    apintBikouKubun		= 0
		      '【備考使用ﾌﾗｸﾞ】-----------------------
			    apintBikouShiyouFlg	= 0
			    Exit Sub   
            Case Else
                'SQL_NG
			    Set xParameterList = Nothing
			    apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
			    Exit Sub
            End Select
        End If	
	Case Else
	'▼仕入先CDなし
		'データ無し処理
	  '【摘要区分】---------------------------
		apintTekiyouKubun	= 0
	  '【備考区分】---------------------------
		apintBikouKubun		= 0
	  '【備考使用ﾌﾗｸﾞ】-----------------------
		apintBikouShiyouFlg	= 0
	End Select
	
	'▼備考使用判断
	If CLng(apintBikouKubun) = 1 Then
	  '【備考使用ﾌﾗｸﾞ】----------------------
		apintBikouShiyouFlg = 1
	Else
	  '【備考使用ﾌﾗｸﾞ】----------------------
		apintBikouShiyouFlg	= 0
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
	xSql = xSql & " WHERE  企業CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xListCnt, apBikouList, "afTekiyoCheck(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		apBikouSelectFlg = True
    Case SQL_DATA_NONE
		apBikouSelectFlg = False
    Case Else
        'SQL_NG
		Set xParameterList = Nothing
		apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Exit Sub
    End Select

	'伝票訂正の場合のみ、摘要使用判断
	If apintDefault_DisplayFlag <> CON_MODE_DENPYO_TOUROKU Then
		'【摘要使用区分】---------------------------
  		apintTekiyouShiyouKbn = CLng(apintTekiyouKubun)
  	End If

End Sub

'【▼明細部情報取得】-------------------------------------------------------------------------------

Sub asGetMeisaiData()
'************************************************************************
'*	関数名			: asGetMeisaiData 
'*	機能概要		: 明細部情報の取得				
'*	引数			: 
'*	備考			:
'*	更新履歴		: Rev 14. 2. 1 新規作成 by 安田
'*                  : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'*                  : Rev.17.12.4  No.17_078 食材検索クエリの参照先テーブル変更 by 矢俣
'*                  : Rev.18.4.26  サーバー移行によるタイムアウトエラー改善 by 末永
'*                  : Rev.18.6.15   No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応  by 石川
'*  		        : Rev 18.9.26  No.18_049 タイムアウト・内部エラー改善(s-894) by 松尾み
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTblNm	'ﾃｰﾌﾞﾙ名称
    Dim xResultCode
	
	Dim xObjSelectItem

	'サブクエリの準備
	Set xObjSelectItem = New Argument_TenpoShiyoShokuzai
	xObjSelectItem.Select_KigyoItem = True	
	xObjSelectItem.Select_ShiiresakiItem = True	
	xObjSelectItem.Select_BaikaItem = True

	Select Case apintDefault_DataMode
	Case CON_DATA_SHIIRE, CON_DATA_SHIIRE_SABUNHENPI	
		xTblNm = "S_仕入伝票"
	
	Case CON_DATA_YOTEI, CON_DATA_YOTEI_SABUNHENPI
		xTblNm = "S_入出荷予定伝票"
	End Select
	
	Set xParameterList = New ParameterList
	
    xSql = ""
    xSql = xSql & " DELETE FROM [W_一時保存_伝票データ]"
    xSql = xSql & " WHERE 作成日時 = ? "
    xSql = xSql & "   AND SESSIONID = ? "
    xSql = xSql & "   AND サーバー名 = ? "
    Call xParameterList.AddVarchar(apstrSysDate,19)	        '作成日時…Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID,20)	'SESSIONID…Varchar(20)
    Call xParameterList.AddVarchar(cfGetServerName(),20)	'サーバー名…Varchar(20)	

    'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, apintMeisaiCount, "asGetMeisaiData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		'DBアクセスエラー
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing   
		Exit Sub
    End If

    xParameterList.Clear()

    xSql = ""
    xSql = " INSERT INTO W_一時保存_伝票データ("
    '--共通項目
    xSql = xSql & "		  [作成日時]"
    xSql = xSql & "		  ,[SESSIONID]"
    xSql = xSql & "		  ,[サーバー名]"
    xSql = xSql & "		  ,[企業CD]"
    xSql = xSql & "		  ,[企業伝票番号]"
    xSql = xSql & "		  ,[店舗CD]"
    xSql = xSql & "		  ,[企業食材CD]"
    xSql = xSql & "		  ,[仕入先CD]"
    xSql = xSql & "		  ,[仕入日]"
    xSql = xSql & "		  ,[発注数量]"
    xSql = xSql & "		  ,[仕入数量]"
    xSql = xSql & "		  ,[仕入単価]"
    xSql = xSql & "		  ,[仕入金額]"
    xSql = xSql & "		  ,[行番号]"
    xSql = xSql & "		  ,[業者食材CD]"
    xSql = xSql & "		  ,[出荷数量]"
    xSql = xSql & "		  ,[店舗仕入単価]"
    xSql = xSql & "		  ,[店舗仕入金額]"
    xSql = xSql & "		  ,[摘要CD]"
    xSql = xSql & "		  ,[摘要文言]"
    xSql = xSql & "		  ,[売上数量]"
    xSql = xSql & "		  ,[売上単価]"
    xSql = xSql & "		  ,[売上金額]"
    xSql = xSql & "		  ,[店舗売上単価]"
    xSql = xSql & "		  ,[店舗売上金額]"
    xSql = xSql & "		  ,[実施日]"
    xSql = xSql & "		  ,[提供時間CD]"
    xSql = xSql & "		  ,[食種名]"
    xSql = xSql & "		  ,[料理名]"
    xSql = xSql & "		  ,[実施日_売上伝票]"
    xSql = xSql & "		  ,[提供時間CD_売上伝票]"
    xSql = xSql & "		  ,[食種名_売上伝票]"
    xSql = xSql & "		  ,[料理名_売上伝票]"
    xSql = xSql & "		  ,[小分け行番号]"
    xSql = xSql & "		  ) "

    xSql = xSql & " SELECT"
    xSql = xSql & "		  ? AS 作成日時"
    xSql = xSql & "		  ,? AS SESSIONID"
    xSql = xSql & "		  ,? AS サーバー名"
    Call xParameterList.AddVarchar(apstrSysDate,19)	        '作成日時…Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID,20)	'SESSIONID…Varchar(20)
    Call xParameterList.AddVarchar(cfGetServerName(),20)	'サーバー名…Varchar(20)	
    xSql = xSql & "		  ," & xTblNm & "MF.企業CD"
    xSql = xSql & "		  ," & xTblNm & "MF.企業伝票番号"
    xSql = xSql & "		  ," & xTblNm & "HF.店舗CD"
    xSql = xSql & "		  ," & xTblNm & "MF.企業食材CD"
    xSql = xSql & "		  ," & xTblNm & "HF.仕入先CD"
    xSql = xSql & "		  ," & xTblNm & "HF.仕入日"
	xSql = xSql & "		  ," & xTblNm & "MF.発注数量"
	xSql = xSql & "		  ," & xTblNm & "MF.仕入数量"
	xSql = xSql & "		  ," & xTblNm & "MF.仕入単価"
	xSql = xSql & "		  ," & xTblNm & "MF.仕入金額"
	xSql = xSql & "		  ," & xTblNm & "MF.行番号" 
	xSql = xSql & "		  ," & xTblNm & "MF.業者食材CD"
	xSql = xSql & "		  ," & xTblNm & "MF.出荷数量"
	xSql = xSql & "		  ," & xTblNm & "MF.店舗仕入単価"
	xSql = xSql & "		  ," & xTblNm & "MF.店舗仕入金額"
	xSql = xSql & "		  ,IsNull( " & xTblNm & "MF.摘要CD,0) AS 摘要CD "
	xSql = xSql & "		  ,IsNull( " & xTblNm & "MF.摘要文言,'') AS 摘要文言"
	xSql = xSql & "		  ,IsNull(S_売上伝票MF.売上数量,0)"
	xSql = xSql & "		  ,IsNull(S_売上伝票MF.売上単価,0)"
	xSql = xSql & "		  ,IsNull(S_売上伝票MF.売上金額,0)"
	xSql = xSql & "		  ,IsNull(S_売上伝票MF.店舗売上単価,0)"
	xSql = xSql & "		  ,IsNull(S_売上伝票MF.店舗売上金額,0)"
    If aplngSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Then
	    xSql = xSql & "		  , ISNULL(" & xTblNm & "ｻﾌﾞMF.実施日,'') AS 実施日"
	    xSql = xSql & "		  , ISNULL(" & xTblNm & "ｻﾌﾞMF.提供時間CD,0) AS 提供時間CD "
	    xSql = xSql & "		  , ISNULL(" & xTblNm & "ｻﾌﾞMF.食種名,'') AS 食種名"
	    xSql = xSql & "		  , ISNULL(" & xTblNm & "ｻﾌﾞMF.料理名,'') AS 料理名"
	    xSql = xSql & "		  , ISNULL(S_売上伝票ｻﾌﾞMF.実施日,'') AS 実施日_売上伝票"
	    xSql = xSql & "		  , ISNULL(S_売上伝票ｻﾌﾞMF.提供時間CD,0) AS 提供時間CD_売上伝票"
	    xSql = xSql & "		  , ISNULL(S_売上伝票ｻﾌﾞMF.食種名,'') AS 食種名_売上伝票"
	    xSql = xSql & "		  , ISNULL(S_売上伝票ｻﾌﾞMF.料理名,'') AS 料理名_売上伝票"
    Else
	    xSql = xSql & "		  , '' AS 実施日"
	    xSql = xSql & "		  , 0  AS 提供時間CD"
	    xSql = xSql & "		  , '' AS 食種名"
	    xSql = xSql & "		  , '' AS 料理名"
	    xSql = xSql & "		  , '' AS 実施日_売上伝票"
	    xSql = xSql & "		  , 0  AS 提供時間CD_売上伝票"
	    xSql = xSql & "		  , '' AS 食種名_売上伝票"
	    xSql = xSql & "		  , '' AS 料理名_売上伝票"
    End If
	xSql = xSql & "		  , IsNull(" & xTblNm & "ｻﾌﾞMF.小分け行番号, 1) AS 小分け行番号"

    'FROM
	xSql = xSql & " FROM (SELECT * FROM  " & xTblNm & "HF WITH(NOLOCK)"
	xSql = xSql & " WHERE 企業CD = ? "
	xSql = xSql & " AND 企業伝票番号 = ? ) AS " & xTblNm & "HF"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngDenpyouBangou, 8, 0)	'伝票番号:Numeric(8, 0)
	
	xSql = xSql & " INNER JOIN " & xTblNm & "MF WITH(NOLOCK)"
	xSql = xSql & "		  ON   " & xTblNm & "HF.企業CD = " & xTblNm & "MF.企業CD"
	xSql = xSql & "		  AND  " & xTblNm & "HF.企業伝票番号 = " & xTblNm & "MF.企業伝票番号 "	
	xSql = xSql & " LEFT JOIN M_店舗 WITH(NOLOCK)"
	xSql = xSql & "		  ON   M_店舗.企業CD =  " & xTblNm & "HF.企業CD"
	xSql = xSql & "		  AND  M_店舗.店舗CD =  " & xTblNm & "HF.店舗CD"
	xSql = xSql & " LEFT JOIN  	S_売上伝票MF WITH(NOLOCK)"
	xSql = xSql & "		  ON   " & xTblNm & "MF.企業CD = S_売上伝票MF.企業CD"
	xSql = xSql & "		  AND  " & xTblNm & "MF.企業伝票番号 = S_売上伝票MF.企業伝票番号 "
	xSql = xSql & "		  AND  " & xTblNm & "MF.行番号 = S_売上伝票MF.行番号 "
	xSql = xSql & " LEFT JOIN " & xTblNm & "ｻﾌﾞMF WITH(NOLOCK)"
	xSql = xSql & "		  ON " & xTblNm & "MF.企業CD = " & xTblNm & "ｻﾌﾞMF.企業CD"
	xSql = xSql & "		  AND " & xTblNm & "MF.企業伝票番号 = " & xTblNm & "ｻﾌﾞMF.企業伝票番号"
	xSql = xSql & "		  AND " & xTblNm & "MF.行番号 = " & xTblNm & "ｻﾌﾞMF.行番号"
    If aplngSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Then
	    xSql = xSql & " LEFT JOIN  	S_売上伝票ｻﾌﾞMF WITH(NOLOCK)"
	    xSql = xSql & "		  ON   " & xTblNm & "MF.企業CD = S_売上伝票ｻﾌﾞMF.企業CD"
	    xSql = xSql & "		  AND  " & xTblNm & "MF.企業伝票番号 = S_売上伝票ｻﾌﾞMF.企業伝票番号 "
	    xSql = xSql & "		  AND  " & xTblNm & "MF.行番号 = S_売上伝票ｻﾌﾞMF.行番号 "
    End If
    
     'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, apintMeisaiCount, "asGetMeisaiData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		'DBアクセスエラー
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing   
		Exit Sub
    End If

    xParameterList.Clear()

    xSql = ""
	xSql = xSql & " SELECT W_一時保存_伝票データ.企業食材CD"
	xSql = xSql & "		  ,FNC_企業店舗食材.企業食材名称"
	xSql = xSql & "		  ,FNC_企業店舗食材.規格"
	xSql = xSql & "		  ,FNC_企業店舗食材.発注入数"
	xSql = xSql & "		  ,W_一時保存_伝票データ.発注数量"
	xSql = xSql & "		  ,M_発注単位.単位名称" 
	xSql = xSql & "		  ,W_一時保存_伝票データ.仕入数量"
	xSql = xSql & "		  ,M_在庫単位.単位名称"
	xSql = xSql & "		  ,W_一時保存_伝票データ.仕入単価"
	xSql = xSql & "		  ,W_一時保存_伝票データ.仕入金額"
	xSql = xSql & "		  ,W_一時保存_伝票データ.行番号" 
	xSql = xSql & "		  ,FNC_企業店舗食材.消費税区分"
	xSql = xSql & "		  ,W_一時保存_伝票データ.業者食材CD"
	xSql = xSql & "		  ,W_一時保存_伝票データ.出荷数量"
	xSql = xSql & "		  ,W_一時保存_伝票データ.店舗仕入単価"
	xSql = xSql & "		  ,W_一時保存_伝票データ.店舗仕入金額"
	xSql = xSql & "		  ,CASE WHEN IsNull(FNC_企業店舗食材.新単価開始日,'9999/99/99') > W_一時保存_伝票データ.仕入日 "
	xSql = xSql & "		        THEN FNC_企業店舗食材.元店舗旧売価"
	xSql = xSql & "		        WHEN IsNull(FNC_企業店舗食材.新単価開始日,'9999/99/99') <= W_一時保存_伝票データ.仕入日 "
	xSql = xSql & "		        THEN FNC_企業店舗食材.元店舗新売価"
	xSql = xSql & "		        Else 0"
	xSql = xSql & "		        END AS 店舗売価"
	xSql = xSql & "		  ,CASE WHEN IsNull(FNC_企業店舗食材.新単価開始日, '9999/99/99') >  W_一時保存_伝票データ.仕入日"
	xSql = xSql & "		  	    THEN FNC_企業店舗食材.本部旧売価"
	xSql = xSql & "		  	    WHEN IsNull(FNC_企業店舗食材.新単価開始日, '9999/99/99') <=  W_一時保存_伝票データ.仕入日"
	xSql = xSql & "		  	    THEN FNC_企業店舗食材.本部新売価"
	xSql = xSql & " 		    ELSE 0"
	xSql = xSql & " 	   	    END AS 本部売価"
	xSql = xSql & "		  ,FNC_企業店舗食材.相場品区分"
	xSql = xSql & "		  ,FNC_企業店舗食材.諸口区分"
	xSql = xSql & "		  ,FNC_企業店舗食材.FC区分"
	xSql = xSql & "		  ,(CASE WHEN FNC_企業店舗食材.新単価開始日 >  W_一時保存_伝票データ.仕入日"
	xSql = xSql & "		         THEN FNC_企業店舗食材.店舗旧単価適用区分"
	xSql = xSql & "		         ELSE FNC_企業店舗食材.店舗新単価適用区分"
	xSql = xSql & " 	         END) AS 店舗単価摘要区分"
	xSql = xSql & "		  ,IsNull( W_一時保存_伝票データ.摘要CD,0) AS 摘要CD "
	xSql = xSql & "		  ,IsNull( M_摘要名称.摘要名称,'') AS 摘要名称"
	xSql = xSql & "		  ,IsNull( W_一時保存_伝票データ.摘要文言,'') AS 摘要文言"
	xSql = xSql & "		  ,CASE WHEN FNC_企業店舗食材.企業食材名称 IS NOT NULL THEN 0 ELSE 1 END AS 食材削除判断ﾌﾗｸﾞ"
	xSql = xSql & "		  ,CASE WHEN ISNULL(VM_店舗仕入単価設定.企業CD, 0) = 0 "
	xSql = xSql & "             THEN 0"
	xSql = xSql & " 	        ELSE 1"
	xSql = xSql & " 		    END AS VM単価の使用判断ﾌﾗｸﾞ"
	xSql = xSql & "		  ,CASE WHEN IsNull(FNC_企業店舗食材.新単価開始日, '9999/99/99') >  W_一時保存_伝票データ.仕入日 "
	xSql = xSql & " 		    THEN dbo.fn_GetTenpoShiireTanka(FNC_企業店舗食材.本部旧売価 "
	xSql = xSql & "			  								   ,FNC_企業店舗食材.店舗旧売価 "
	xSql = xSql & "			  								   ,FNC_企業店舗食材.店舗単価適用ﾌﾗｸﾞ "
	xSql = xSql & "		      								   ,VM_店舗仕入単価設定.UP率 "
	xSql = xSql & "			  								   ,VM_店舗仕入単価設定.UP額 "
	xSql = xSql & "			  								   ,VM_店舗仕入単価端数設定.端数処理区分 "
	xSql = xSql & "			  								   ,VM_店舗仕入単価端数設定.端数桁数) "
	xSql = xSql & " 		   	WHEN IsNull(FNC_企業店舗食材.新単価開始日, '9999/99/99') <=  W_一時保存_伝票データ.仕入日 "
	xSql = xSql & " 			THEN dbo.fn_GetTenpoShiireTanka(FNC_企業店舗食材.本部新売価 "
	xSql = xSql & "											   ,FNC_企業店舗食材.店舗新売価 "
	xSql = xSql & "											   ,FNC_企業店舗食材.店舗単価適用ﾌﾗｸﾞ "
	xSql = xSql & "											   ,VM_店舗仕入単価設定.UP率 "
	xSql = xSql & "											   ,VM_店舗仕入単価設定.UP額 "
	xSql = xSql & "											   ,VM_店舗仕入単価端数設定.端数処理区分 "
	xSql = xSql & "											   ,VM_店舗仕入単価端数設定.端数桁数) "
	xSql = xSql & " 			ELSE 0"
	xSql = xSql & " 			END AS VM店舗売価"
	xSql = xSql & "		  ,FNC_企業店舗食材.店舗単価適用ﾌﾗｸﾞ"
	xSql = xSql & "		  ,ISNULL(VM_店舗仕入単価設定.UP率,0) AS UP率"
	xSql = xSql & "		  ,ISNULL(VM_店舗仕入単価設定.UP額,0) AS UP額"
	xSql = xSql & "		  ,ISNULL(VM_店舗仕入単価端数設定.端数処理区分,2) AS 端数処理区分"
	xSql = xSql & "		  ,ISNULL(VM_店舗仕入単価端数設定.端数桁数,3) AS 端数桁数"
	xSql = xSql & "		  ,FNC_企業店舗食材.単価単位"
	xSql = xSql & "		  ,FNC_企業店舗食材.食材ID"
	xSql = xSql & "		  ,IsNull(W_一時保存_伝票データ.売上数量,0)"
	xSql = xSql & "		  ,IsNull(W_一時保存_伝票データ.売上単価,0)"
	xSql = xSql & "		  ,IsNull(W_一時保存_伝票データ.売上金額,0)"
	xSql = xSql & "		  ,IsNull(W_一時保存_伝票データ.店舗売上単価,0)"
	xSql = xSql & "		  ,IsNull(W_一時保存_伝票データ.店舗売上金額,0)"
    If aplngSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Then
	    xSql = xSql & "		  , ISNULL(W_一時保存_伝票データ.実施日,'') AS 実施日"
	    xSql = xSql & "		  , ISNULL(W_一時保存_伝票データ.提供時間CD,0) AS 提供時間CD "
	    xSql = xSql & "		  , ISNULL(MNT_提供時間.提供時間名称,'') AS 提供時間名称 "
	    xSql = xSql & "		  , ISNULL(W_一時保存_伝票データ.食種名,'') AS 食種名"
	    xSql = xSql & "		  , ISNULL(W_一時保存_伝票データ.料理名,'') AS 料理名"
	    xSql = xSql & "		  , ISNULL(W_一時保存_伝票データ.実施日,'') AS 実施日_売上伝票"
	    xSql = xSql & "		  , ISNULL(W_一時保存_伝票データ.提供時間CD,0) AS 提供時間CD_売上伝票"
	    xSql = xSql & "		  , ISNULL(MNT_提供時間_売上.提供時間名称,'') AS 提供時間名称_売上伝票 "
	    xSql = xSql & "		  , ISNULL(W_一時保存_伝票データ.食種名,'') AS 食種名_売上伝票"
	    xSql = xSql & "		  , ISNULL(W_一時保存_伝票データ.料理名,'') AS 料理名_売上伝票"
    Else
	    xSql = xSql & "		  , '' AS 実施日"
	    xSql = xSql & "		  , 0  AS 提供時間CD"
	    xSql = xSql & "		  , '' AS 提供時間名称 "
	    xSql = xSql & "		  , '' AS 食種名"
	    xSql = xSql & "		  , '' AS 料理名"
	    xSql = xSql & "		  , '' AS 実施日_売上伝票"
	    xSql = xSql & "		  , 0  AS 提供時間CD_売上伝票"
	    xSql = xSql & "		  , '' AS 提供時間名称_売上伝票 "
	    xSql = xSql & "		  , '' AS 食種名_売上伝票"
	    xSql = xSql & "		  , '' AS 料理名_売上伝票"
    End If
	xSql = xSql & "		  , IsNull(W_一時保存_伝票データ.小分け行番号, 1) AS 小分け行番号"
                   		  
	xSql = xSql & "	FROM W_一時保存_伝票データ WITH(NOLOCK)"
                   		  
	xSql = xSql & "	LEFT JOIN( "
	xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(aplngKigyoCd,apCheckTbl(CON_HEDDER_TENPO_CD,0),xObjSelectItem)
	xSql = xSql & " ) AS FNC_企業店舗食材"
	xSql = xSql & "		 ON FNC_企業店舗食材.企業CD      =  W_一時保存_伝票データ.企業CD"
	xSql = xSql & "		 AND FNC_企業店舗食材.店舗CD     =  W_一時保存_伝票データ.店舗CD"
	xSql = xSql & "		 AND FNC_企業店舗食材.企業食材CD =  W_一時保存_伝票データ.企業食材CD"
	xSql = xSql & "		 AND FNC_企業店舗食材.開始日    <=  W_一時保存_伝票データ.仕入日"
	xSql = xSql & "		 AND FNC_企業店舗食材.終了日     >  W_一時保存_伝票データ.仕入日"
	xSql = xSql & "		 AND FNC_企業店舗食材.仕入先CD   =  W_一時保存_伝票データ.仕入先CD"
	xSql = xSql & " LEFT LOOP JOIN VM_店舗仕入単価設定 WITH(NOLOCK)"
	xSql = xSql & "		 ON   VM_店舗仕入単価設定.企業CD     = W_一時保存_伝票データ.企業CD"
	xSql = xSql & "		 AND  VM_店舗仕入単価設定.店舗CD     = W_一時保存_伝票データ.店舗CD"
	xSql = xSql & "		 AND  VM_店舗仕入単価設定.企業食材CD = W_一時保存_伝票データ.企業食材CD"
	xSql = xSql & "		 AND  VM_店舗仕入単価設定.開始日    <= W_一時保存_伝票データ.仕入日"
	xSql = xSql & "		 AND  VM_店舗仕入単価設定.終了日    >  W_一時保存_伝票データ.仕入日"
	xSql = xSql & "		 AND  VM_店舗仕入単価設定.仕入先CD  =  W_一時保存_伝票データ.仕入先CD"
	xSql = xSql & " LEFT LOOP JOIN VM_店舗仕入単価端数設定 WITH(NOLOCK)"
	xSql = xSql & "		 ON VM_店舗仕入単価端数設定.企業CD = W_一時保存_伝票データ.企業CD"
	xSql = xSql & "		 AND VM_店舗仕入単価端数設定.店舗CD = W_一時保存_伝票データ.店舗CD"
	xSql = xSql & " LEFT JOIN M_単位 AS M_在庫単位 WITH(NOLOCK)"
	xSql = xSql & "		 ON   FNC_企業店舗食材.単価単位 = M_在庫単位.単位CD"
	xSql = xSql & " LEFT JOIN M_単位 AS M_発注単位 WITH(NOLOCK)"
	xSql = xSql & "		 ON   FNC_企業店舗食材.発注単位 = M_発注単位.単位CD" 
    xSql = xSql & " LEFT JOIN M_摘要名称 WITH(NOLOCK)"
	xSql = xSql & "		 ON   M_摘要名称.企業CD   = W_一時保存_伝票データ.企業CD"
	xSql = xSql & "		 AND  M_摘要名称.仕入先CD = W_一時保存_伝票データ.仕入先CD"
	xSql = xSql & "		 AND  M_摘要名称.摘要CD   = W_一時保存_伝票データ.摘要CD"
    If aplngSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Then
        xSql = xSql & " LEFT JOIN MNT_提供時間 WITH(NOLOCK)"
	    xSql = xSql & "     ON MNT_提供時間.企業CD     = W_一時保存_伝票データ.企業CD "
	    xSql = xSql & "    AND MNT_提供時間.提供時間CD = W_一時保存_伝票データ.提供時間CD "
        xSql = xSql & " LEFT JOIN MNT_提供時間 MNT_提供時間_売上 WITH(NOLOCK)"
	    xSql = xSql & "     ON MNT_提供時間_売上.企業CD     = W_一時保存_伝票データ.企業CD "
	    xSql = xSql & "    AND MNT_提供時間_売上.提供時間CD = W_一時保存_伝票データ.提供時間CD "
    End If
    xSql = xSql & " WHERE W_一時保存_伝票データ.作成日時 = ?"
    xSql = xSql & "   AND W_一時保存_伝票データ.SESSIONID = ?" 
    xSql = xSql & "   AND W_一時保存_伝票データ.サーバー名 = ?" 
    Call xParameterList.AddVarchar(apstrSysDate,19)	        '作成日時…Varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID,20)	'SESSIONID…Varchar(20)
    Call xParameterList.AddVarchar(cfGetServerName(),20)	'サーバー名…Varchar(20)
    
    xSql = xSql & "	ORDER BY  W_一時保存_伝票データ.行番号"

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apintMeisaiCount, apMeisaiDataTbl, "asGetMeisaiData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		'データ無し処理
		apintDefault_ErrCd = 5
		Set xParameterList = Nothing
		Exit Sub
    Case Else
        'SQL_NG
		apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Sub
    End Select

End Sub


Sub asGeSabunHenpinButton()
'************************************************************************
'*	関数名			: asGeSabunHenpinButton
'*	機能概要		: 差分・返品ボタン可否判断
'*	引数			: 
'*	備考			: 
'*	更新履歴		: Rev 14. 2. 1 新規作成 by 安田
'*                  : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'*                  : Rev.17.4.4   No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554)  by 力久
'************************************************************************
	
	apSabunHenBtnFlg = True
	
	'未検品一覧、仕入伝票一覧、買掛明細照合の伝票番号クリックより遷移
	If apintDefault_DisplayFlag = CON_MODE_TEISEI Then 
	
		'検品制御区分が未出荷時は、検品不可(M_企業仕入先.検品制御区分=1)の場合
		If CLng(apCheckTbl(CON_HEDDER_KENPIN_SEIGYO_KUBUN,0)) = 1 Then
			'【差分ボタン】【返品ボタン】---------------------
			'使用不可
			apSabunHenBtnFlg = False
			
		  	If apKoteiComment = "" Then apKoteiComment = "<TABLE>" End If
		  	apKoteiComment = apKoteiComment + "<TR><TD class='forMessage'" + apCommentFontsize + ">企業仕入先マスタにて「検品制御区分：未出荷時は検品不可」と設定されているため、<br>返品/差分伝票は登録できません。</TD></TR>"
			apKoteiComment = apKoteiComment + "</TD></TR></TABLE>"
		End If
		
		'自動検品 が委任 (M_店舗仕入先選択.自動検品区分=1) の場合
		If CLng(apCheckTbl(CON_HEDDER_JIDO_KENPIN_KUBUN,0)) = 1 Then
				
			'【差分ボタン】【返品ボタン】---------------------
			'使用不可
			apSabunHenBtnFlg = False
			
			If apKoteiComment = "" Then apKoteiComment = "<TABLE>" End If
		  	apKoteiComment = apKoteiComment + "<TR><TD class='forMessage'" + apCommentFontsize + ">企業仕入先選択マスタにて「自動検品区分：委任」と設定されているため、<br>返品/差分伝票は登録できません。</TD></TR>"
			apKoteiComment = apKoteiComment + "</TD></TR></TABLE>"
		End If

        
        
        If apintWkComType =  CON_TENPO Then
            '店舗ﾛｸﾞｲﾝ時:M_企業仕入先.新規伝票登録制御区分=1Or2 の場合
            If CLng(apCheckTbl(CON_HEDDER_SINKI_DENPYO_SEIGYO_KUBUN,0)) = 1 Or CLng(apCheckTbl(CON_HEDDER_SINKI_DENPYO_SEIGYO_KUBUN,0)) = 2 Then
			    apSabunHenBtnFlg = False
			
			    If apKoteiComment = "" Then apKoteiComment = "<TABLE>" End If
		  	    apKoteiComment = apKoteiComment + "<TR><TD class='forMessage'" + apCommentFontsize + ">企業仕入先マスタにて 新規伝票登録不可と設定されているため、<br>返品/差分伝票は登録できません。</TD></TR>"
			    apKoteiComment = apKoteiComment + "</TD></TR></TABLE>"
            End If
        Else
            '本部ﾛｸﾞｲﾝ時:M_企業仕入先.新規伝票登録制御区分=2の場合
            If CLng(apCheckTbl(CON_HEDDER_SINKI_DENPYO_SEIGYO_KUBUN,0)) = 2 Then
			    apSabunHenBtnFlg = False
			
			    If apKoteiComment = "" Then apKoteiComment = "<TABLE>" End If
		  	    apKoteiComment = apKoteiComment + "<TR><TD class='forMessage'" + apCommentFontsize + ">企業仕入先マスタにて 新規伝票登録不可と設定されているため、<br>返品/差分伝票は登録できません。</TD></TR>"
			    apKoteiComment = apKoteiComment + "</TD></TR></TABLE>"
            End If
        End If
        
	Else
		'【差分ボタン】【返品ボタン】---------------------
		'使用不可
		apSabunHenBtnFlg = False
	End If
End Sub

Sub asJudgZaiko()
'************************************************************************
'*	関数名			: asJudgZaiko
'*	機能概要		: 在庫データ判断(確定ボタン制御)
'*	引数			: 
'*	備考			: ※編集時、meisai_ajax_search.aspのasJudgZaikoも修正
'*	更新履歴		: Rev 14. 2. 1 新規作成 by 安田
'*                  : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xListCnt
	Dim xJudgZaikoList()
	Dim xstrGatsudo
	Dim xstrKitenDay
	Dim xstrStartDay
	Dim xstrEndDay
	Dim xstrZaikoShimeYM
	Dim xstrShiireGatsudo
    Dim xResultCode

	Set xParameterList = New ParameterList

	'消費税率ｾｯﾄ
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " 	  IsNull(締年月, '')"
	xSql = xSql & " FROM  M_在庫ｺﾝﾄﾛｰﾙ "
	xSql = xSql & " WHERE 企業CD = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xListCnt, xJudgZaikoList, "asJudgZaiko(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		Set xParameterList = Nothing
		Exit Sub
    Case Else
        'SQL_NG
		Set xParameterList = Nothing
		apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Exit Sub
    End Select

	
	If xJudgZaikoList(0,0) = "" Then
		Set xParameterList = Nothing
		apintDefault_ErrCd = 6
		Exit Sub
	End If
	
	'▼コメント表示部情報の取得
	If apstrComment = "" Then
		'M_在庫ｺﾝﾄﾛｰﾙにデータが存在
		'▼M_在庫ｺﾝﾄﾛｰﾙの締年月度+1ヶ月開始日を取得
		xstrZaikoShimeYM = Datepart("yyyy",Dateadd("m",1,xJudgZaikoList(0,0))) & "/" & right("0" & Datepart("m",Dateadd("m",1,xJudgZaikoList(0,0))),2)
		Call csGetGetudoDate(xstrZaikoShimeYM, apintKessanDay, apintGatsudoFlg, xstrStartDay, xstrKitenDay)
		
		'▼M_在庫ｺﾝﾄﾛｰﾙの締年月度+2ヶ月終了日を取得
		xstrZaikoShimeYM = Datepart("yyyy",Dateadd("m",2,xJudgZaikoList(0,0))) & "/" & right("0" & Datepart("m",Dateadd("m",2,xJudgZaikoList(0,0))),2)
		Call csGetGetudoDate(xstrZaikoShimeYM, apintKessanDay, apintGatsudoFlg, xstrKitenDay, xstrEndDay)

		'精算仕入日月度
		Call csGetGetudo(apSeisanShiireDay, apintKessanDay, apintGatsudoFlg, xstrShiireGatsudo)
		
		If xJudgZaikoList(0,0) >= xstrShiireGatsudo Then
		
			'【確定使用可否】---------------------------
			  apintKakuteiShiyouFlg = false
			  If apstrComment = "" Then apstrComment = "<TABLE>" End If
			  apstrComment = apstrComment + "<TR><TD class='forMessage'" + apCommentFontsize + ">在庫締が行われているため伝票の登録および訂正は行えません。</TD></TR>"
		End If
		
		If  xstrStartDay > apSeisanShiireDay Or xstrEndDay < apSeisanShiireDay Then
		
			'【確定使用可否】---------------------------
			  apintKakuteiShiyouFlg = false
			  If apstrComment = "" Then apstrComment = "<TABLE>" End If
			  apstrComment = apstrComment + "<TR><TD class='forMessage'" + apCommentFontsize + ">" +xstrStartDay  + "～" + xstrEndDay + "のデータのみ登録および訂正可能です。</TD></TR>"

		End If
	End If
End Sub


Sub asGetKaikakeComment()
'************************************************************************
'*	関数名			: asGetKaikakeComment
'*	機能概要		: コメント表示部情報の取得(確定ボタン制御)
'*	引数			: 
'*	備考			: ※編集時、meisai_ajax_search.aspのasGetCommentも修正
'*	更新履歴		: Rev 14. 2. 1 新規作成 by 安田
'*                  : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'*                  : Rev.17.4.4   No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554)  by 力久
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xListCnt
	Dim xintResult
	Dim xKaikakeShimeDay
	Dim xstrStartDay
	Dim xstrKaikakeGatsudo
	Dim xList()
	Dim xIdx
    Dim xResultCode
	
	If apintDefault_DisplayFlag <> CON_MODE_TEISEI Then Exit Sub End If
	
	Set xParameterList = New ParameterList

	'消費税率ｾｯﾄ
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " 	  買掛締年月日"
	xSql = xSql & " FROM  VK_買掛制御日"
	xSql = xSql & " WHERE 企業CD = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	xSql = xSql & " AND 仕入先CD = ? "
	Call xParameterList.AddNumeric(apCheckTbl(CON_HEDDER_SHIIRESAKI_CD,0), 8, 0)		'仕入先CD:Numeric(8, 0)

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xListCnt, apKaikakeShimetList, "asGetKaikakeComment(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	'正常
		'買掛締年月日>= 精算仕入日
		If apKaikakeShimetList(0,0) >= (apSeisanShiireDay) Then
		
			xKaikakeShimeDay = apKaikakeShimetList(0,0)
			If Right(xKaikakeShimeDay ,2) = "99" Then
				if CLng(apintGatsudoFlg)=1 then
					if CLng(Right(apKaikakeShimetList(0,0),2)) <= CLng(apintKessanDay) then
						xstrKaikakeGatsudo =  CLng(Left(apKaikakeShimetList(0,0),4)) & "/" & right("0" & Mid(apKaikakeShimetList(0,0),6,2),2)
					else
						xstrKaikakeGatsudo = Datepart("yyyy",Dateadd("m",1,apKaikakeShimetList(0,0))) & "/" & right("0" & Datepart("m",Dateadd("m",1,apKaikakeShimetList(0,0))),2)
					end if
				else
					if CLng(Right(apKaikakeShimetList(0,0),2)) > CLng(apintKessanDay) or CLng(apintKessanDay)=99 then
						xstrKaikakeGatsudo =  CLng(Left(apKaikakeShimetList(0,0),4)) & "/" & right("0" & Mid(apKaikakeShimetList(0,0),6,2),2)
					else
						xstrKaikakeGatsudo = Datepart("yyyy",Dateadd("m",-1,apKaikakeShimetList(0,0))) & "/" & right("0" & Datepart("m",Dateadd("m",-1,apKaikakeShimetList(0,0))),2)
					end if
				end if
				Call csGetGetudoDate(xstrKaikakeGatsudo, apintKessanDay, apintGatsudoFlg, xstrStartDay, xKaikakeShimeDay)
			End If
			
		  '【確定使用可否】---------------------------
			apintKakuteiShiyouFlg = false
			If apstrComment = "" Then 
				apstrComment = "<TABLE>" 
				apstrComment = apstrComment + "<TR><TD class='forMessage' " + apCommentFontsize + ">買掛締済みです。『" + xKaikakeShimeDay + "』以前の精算仕入日の登録および訂正はできません。</TD></TR>"
			End If
			
			If apintDefault_DispMode = CON_PHASE_TEISEI Then
				'【全項目編集不可】---------------------------
				apAllHensyuFlg = False 
				apShiireSuHensyuFlg = False
				apTankaHensyuFlg = False
			End If
		End If
    Case SQL_DATA_NONE
		'データ無し処理
		Set xParameterList = Nothing
		apintDefault_ErrCd = 5
		Exit Sub
    Case Else
        'SQL_NG
		Set xParameterList = Nothing
		apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Exit Sub
    End Select

	'ﾀﾌﾞﾚｯﾄ、ｽﾏｰﾄﾌｫﾝ違算消込押下時
	If Not(cfEqDeviceType(G_CON_DEVICE_PC)) And apIsanHandanFlg = "1" Then
		'【全項目編集不可】---------------------------
		 apAllHensyuFlg = False 
		'【仕入数量】修正不可------------------
		apShiireSuHensyuFlg = False
		'【仕入単価/店舗単価】修正不可------------------
		apTankaHensyuFlg = False
	End If
	
   '■『未出荷（出荷確定ﾌﾗｸﾞ=0） かつ 検品制御区分が未出荷時は、検品不可(M_企業仕入先.検品制御区分=1)』
	If apCheckTbl(CON_HEDDER_SYUKKA_KAKUTEI_FLAG,0) = "0" And CLng(apCheckTbl(CON_HEDDER_KENPIN_SEIGYO_KUBUN,0)) = 1 Then
	'【確定使用可否】---------------------------
	  apintKakuteiShiyouFlg = false
	  
	'【全項目編集不可】---------------------------
	  apAllHensyuFlg = False
	  
	  apShiireSuHensyuFlg = False
	  apTankaHensyuFlg = False
	
	  apstrComment = "<TABLE>"
	  apstrComment = apstrComment + "<TR><TD class='forMessage' " + apCommentFontsize + ">企業仕入先マスタにて「検品制御区分：未出荷時は検品不可」と設定されているため、<br>未出荷の当伝票は訂正できません。</TD></TR>"
	  apKoteiComment = ""
	End If
	

   
   '■伝票制御区分による表示判断
	'▼伝票制御区分[仕入数量判断]
	If(CLng(apCheckTbl(CON_HEDDER_DENPYO_SEIGYO_KUBUN,0)) = 1 Or CLng(apCheckTbl(CON_HEDDER_DENPYO_SEIGYO_KUBUN,0)) = 2 ) And (apCheckTbl(CON_HEDDER_S_HACCHU_DAY,0) <> "") Then
		'【仕入数量】修正不可------------------
		apShiireSuHensyuFlg = False
		'【仕入単価/店舗単価】修正不可------------------
		apTankaHensyuFlg = False

	ElseIf ( CLng(apCheckTbl(CON_HEDDER_DENPYO_SEIGYO_KUBUN,0)) = 3 Or CLng(apCheckTbl(CON_HEDDER_DENPYO_SEIGYO_KUBUN,0)) = 2) And _ 
	  	apCheckTbl(CON_HEDDER_SYUKKA_KAKUTEI_FLAG,0) <> "0" And apintDefault_DispMode <> CON_PHASE_MIKENPIN Then
		'【確定使用可否】---------------------------
		  apintKakuteiShiyouFlg = false
		  
		'【全項目編集不可】---------------------------
		  apAllHensyuFlg = False
		  
		  apShiireSuHensyuFlg = False
		  apTankaHensyuFlg = False
		
		  apstrComment = "<TABLE>"
		  apstrComment = apstrComment + "<TR><TD class='forMessage' " +  apCommentFontsize + ">マスタ設定にて「伝票制御区分：双方確定後」と設定されているため、<br>既に検品済・出荷済の伝票は訂正できません。</TD></TR>"
	End If
	
   '■未出荷一覧から遷移
	If (apintDefault_DispMode = CON_PHASE_MIKENPIN) Then
		Set xParameterList = New ParameterList
		
		xSql = ""
		xSql = xSql & " SELECT "
		xSql = xSql & " 	  企業CD"
		xSql = xSql & " FROM  S_仕入伝票HF "
		xSql = xSql & " WHERE 企業CD = ?"
		Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		xSql = xSql & " AND 企業伝票番号 = ? "
		Call xParameterList.AddNumeric(aplngDenpyouBangou, 8, 0)	'伝票番号:Numeric(8, 0)
		'SQL実行
        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xListCnt, xList, "asGetKaikakeComment(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
		  Set xParameterList = Nothing
		'【確定使用可否】---------------------------
		  apintKakuteiShiyouFlg = false
		  
		'【全項目編集不可】---------------------------
		  apAllHensyuFlg = False
		  
		  apShiireSuHensyuFlg = False
		  apTankaHensyuFlg = False
		
		  apstrComment = "<TABLE>"
		  apstrComment = apstrComment + "<TR><TD class='forMessage' " +  apCommentFontsize + ">対象の伝票は既に検品済みです。</TD></TR>"
        Case SQL_DATA_NONE
			Set xParameterList = Nothing
        Case Else
            'SQL_NG
			Set xParameterList = Nothing
			apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
			Exit Sub
        End Select

	End If

	'■食材使用可能ﾁｪｯｸ
	For xIdx = 0 To Ubound(apMeisaiDataTbl,2)
		If apMeisaiDataTbl(CON_MEISAI_SYOKUZAI_DELETE_FLAG,xIdx) = "1" Then
			 Set xParameterList = Nothing
			'【確定使用可否】---------------------------
			  apintKakuteiShiyouFlg = false
			  
			'【全項目編集不可】---------------------------
			  apAllHensyuFlg = False
			  
			  apShiireSuHensyuFlg = False
			  apTankaHensyuFlg = False
			
			  apstrComment = "<TABLE>"
			  apstrComment = apstrComment + "<TR><TD class='forMessage' " +  apCommentFontsize + ">使用できない食材が含まれるため伝票の訂正はできません。</TD></TR>"
		End If
	Next
End Sub

Sub asGetIsanInfomation()
'************************************************************************
'*	関数名			: asGetIsanInfomation
'*	機能概要		: 出荷情報表示/非表示判断
'*	引数			: 
'*	備考			: ※編集時、meisai_ajax_search.aspのasJudgZaikoも修正
'*	更新履歴		: Rev 14. 2. 1 新規作成 by 安田
'************************************************************************
	
	If Not(apAllHensyuFlg) Then
		apintIsanDataFlg = False
		Exit Sub
	End If
	
	'▼未検品一覧、仕入伝票一覧、買掛明細照合の伝票番号クリックより遷移
	If apintDefault_DisplayFlag = CON_MODE_TEISEI  And apintWkComType <> CON_TENPO Then
	
		'▼【違算消込】ボタン制御
		If  CLng(apCheckTbl(CON_HEDDER_ISAN_FLAG,0)) = 1 Or apCheckTbl(CON_HEDDER_SYUKKA_KAKUTEI_FLAG,0) = "0"  Or _ 
		     (apCheckTbl(CON_HEDDER_SYUKKA_KAKUTEI_FLAG,0) ="0" And CLng(apCheckTbl(CON_HEDDER_KENPIN_SEIGYO_KUBUN ,0)) = 1 )Then
		     	'使用不可
		     	apintIsanDataFlg = False

		 ElseIf  apintDefault_DataMode = CON_DATA_SHIIRE Then
			If( apKaikakeShimetList(0, 0) > apCheckTbl(CON_HEDDER_URIAGE_DAY,0)) Then
				'使用不可
		     	apintIsanDataFlg = False
		 	Else
		 		'使用可
		 		apintIsanDataFlg = True
		 	End If
		 
		 Else
		 	'使用可
		 	apintIsanDataFlg = True
		End If
	End If
	
	If apintIsanDataFlg = True Then
	
	aplngIsanSotozeiSyouhizei		= Clng(apCheckTbl(CON_HEDDER_DENPYO_SOTOZEI_SYOUHIZEI, 0))	'外税消費税
	aplngIsanTenpoSotozeiSyouhizei	= Clng(apCheckTbl(CON_HEDDER_TENPO_DENPYO_SOTOZEI_SYOUHIZEI , 0))	'店舗外税消費税

	End If
End Sub

Sub asGetDenpyoTorikeshiButton()
'************************************************************************
'*	関数名			: asGetDenpyoTorikeshiButton
'*	機能概要		: 伝票取消ボタン可否判断
'*	引数			: 
'*	備考			: 
'*	更新履歴		: Rev 14. 2. 1 新規作成 by 安田
'************************************************************************
	
	If Not(apAllHensyuFlg) Then
		apDenpyoTorikeshiFlg = False
		Exit Sub
	End If

	'▼未検品一覧、仕入伝票一覧、買掛明細照合の伝票番号クリックより遷移
	If apintDefault_DisplayFlag = CON_MODE_TEISEI Then
	
		If CLng(apCheckTbl(CON_HEDDER_S_KENPIN_KUBUN,0)) = 1 Or _ 
		 ( apCheckTbl(CON_HEDDER_SYUKKA_KAKUTEI_FLAG,0) ="0" And CLng(apCheckTbl(CON_HEDDER_KENPIN_SEIGYO_KUBUN ,0)) = 1 ) Or _ 
		 ( apCheckTbl(CON_HEDDER_S_HACCHU_DAY,0) <> "" And  (CLng(apCheckTbl(CON_HEDDER_DENPYO_SEIGYO_KUBUN ,0)) = 1 Or CLng(apCheckTbl(CON_HEDDER_DENPYO_SEIGYO_KUBUN ,0)) = 2)) Or _ 
		 ( apCheckTbl(CON_HEDDER_SYUKKA_KAKUTEI_FLAG,0) <> "0" And CLng(apCheckTbl(CON_HEDDER_DENPYO_SEIGYO_KUBUN ,0)) = 2 And apintDefault_DataMode = CON_DATA_SHIIRE ) Then 
		    '【伝票消込】使用不可---------------------------
			apDenpyoTorikeshiFlg = False
			
		 Else
		   '【伝票消込】使用可---------------------------
		     apDenpyoTorikeshiFlg = True
		End If
	End If
End Sub

'【▼各画面からの引継情報】-------------------------------------------------------------------------------

Sub asGetParamNewMenu()
'************************************************************************
'*  関数名      : Function asGetParamNewMenu()
'*  機能概要    : ﾒﾆｭｰから遷移してきた場合の【新規登録】画面引継情報取得処理
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 14. 2. 1 新規作成 by 安田
'************************************************************************

    If xKoushinSyokiFlg = "1" Then
   '▼更新後新規追加
	    '【企業CD】---------------------------
	    aplngKigyoCd = Clng(Trim(CLng(Request("hidKigyoCd"))))
	    '【店舗CD】---------------------------
	    apintTenpoCd = (Trim(CLng(Request("hidTenpoCd"))))
	    '【店舗フラグ】-----------------------
	    If apintWkComType = "3" Then
	        apintTenpoFlg = 1
	    Else
	        apintTenpoFlg = 0
	    End If
		'【データフェーズ】-------------------
	    apintDefault_DataMode = CON_DATA_NONE
	    '【仕入日（年）】---------------------
	    apintShiireY = CLng(Trim(CStr(Request("hidYear"))))
	    '【仕入日（月）】---------------------
	    apintShiireM = Right("00" & CLng(Trim(CStr(Request("hidMonth")))), 2)
	    '【仕入日（日）】---------------------
	    apintShiireD = Right("00" & CLng(Trim(CStr(Request("hidDay")))), 2)
	    '【精算仕入日（年）】---------------------
	    apintSeisanShiireY = CLng(Trim(CStr(Request("hidSYear"))))
	    '【精算仕入日（月）】---------------------
	    apintSeisanShiireM = Right("00" & CLng(Trim(CStr(Request("hidSMonth")))), 2)
	    '【精算仕入日（日）】---------------------
	    apintSeisanShiireD = Right("00" & CLng(Trim(CStr(Request("hidSDay")))), 2)
	    '【精算仕入日】---------------------
	    apSeisanShiireDay = apintSeisanShiireY & "/" & apintSeisanShiireM & "/" & apintSeisanShiireD
	    '【伝票区分】---------------------
	    apintDenpyouKbn = Request("hidDenpyoKbn")
	    '【支払区分】---------------------
	    apintShiharaiKbn = Request("hidShiharaiKbn")
	    '【仕入先CD】---------------------------
	    aplngShiiresakiCd = CLng(Trim(CStr(Request("selShiiresaki"))))
	    '【部門CD】---------------------------
	    apintBumonCd = CLng(Trim(CStr(Request("hidBumonCd"))))
	    '【科目CD】---------------------
	    apintKamokuCd = CLng(Trim(CStr(Request("hidKamokuCd"))))
 		'【選択店舗のSlectインデックス】------
	    apintSelectTenpoIdx = Trim(CStr(Request("hidTenpoIdx")))
    
    Else
   '▼新規追加
	    '【企業CD】---------------------------
	    If apintFcMode = G_CON_FC_MODE_SER Then
	    	aplngKigyoCd = Clng(Trim(CLng(Request("hidKigyoCd"))))
	    Else
	    	aplngKigyoCd = aplngLogonKigyoCd
	    End If
	    '【店舗CD】---------------------------
	    If apintWkComType = CON_TENPO Then
	    	apintTenpoCd = aplngLogonTempoCd
	    Else
	    	apintTenpoCd = 0
	    End If
	    '【店舗フラグ】-----------------------
	    If apintWkComType = "3" Then
	        apintTenpoFlg = 1
	    Else
	        apintTenpoFlg = 0
	    End If

	    '【データフェーズ】-------------------
	    apintDefault_DataMode = CON_DATA_NONE
	    
	    '引継値では無いが登録画面で使用する日付なのでここでセット
	    '【仕入日（年）】---------------------
	    apintShiireY = Year(apstrStartUpDateTime)
	    '【仕入日（月）】---------------------
	    apintShiireM = Right("00" & Month(apstrStartUpDateTime), 2)
	    '【仕入日（日）】---------------------
	    apintShiireD = Right("00" & Day(apstrStartUpDateTime), 2)
	    '【精算仕入日（年）】---------------------
	    apintSeisanShiireY = Year(apstrStartUpDateTime)
	    '【精算仕入日（月）】---------------------
	    apintSeisanShiireM =  Right("00" & Month(apstrStartUpDateTime), 2)
	    '【精算仕入日（日）】---------------------
	    apintSeisanShiireD = Right("00" & Day(apstrStartUpDateTime), 2)
	    '【精算仕入日】---------------------
	    apSeisanShiireDay = Left(apstrStartUpDateTime, 10)
	    '【伝票区分】---------------------
	    apintDenpyouKbn = 0
    	'【支払区分】---------------------
    	apintShiharaiKbn = 0
    	'【仕入先CD】---------------------------
    	aplngShiiresakiCd = 0
    	'【部門CD】---------------------------
    	apintBumonCd = 0
    	'【科目CD】---------------------
    	apintKamokuCd = 0
    	'【選択店舗のSlectインデックス】------
    	apintSelectTenpoIdx = 0

	End If
End Sub

Sub asGetParamNewList()
'************************************************************************
'*  関数名      : Function asGetParamNewList()
'*  機能概要    : 【仕入伝票一覧（伝票訂正）-新規登録】画面引継情報取得処理
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 14. 2. 1 新規作成 by 安田
'************************************************************************

    '【企業CD】---------------------------
    aplngKigyoCd = Clng(Trim(CLng(Request("hidKigyoCd"))))
    '【店舗CD】---------------------------
    apintTenpoCd = (Trim(CLng(Request("hidTenpoCd"))))
    '【店舗フラグ】-----------------------
    If apintWkComType = "3" Then
        apintTenpoFlg = 1
    Else
        apintTenpoFlg = 0
    End If
	
	'引継値では無いが登録画面で使用する日付なのでここでセット
    '【データフェーズ】-------------------
    apintDefault_DataMode = CON_DATA_NONE
    '【仕入日（年）】---------------------
    apintShiireY = CLng(Trim(CStr(Request("hidYear"))))
    '【仕入日（月）】---------------------
    apintShiireM = Right("00" & CLng(Trim(CStr(Request("hidMonth")))), 2)
    '【仕入日（日）】---------------------
    apintShiireD = Right("00" & CLng(Trim(CStr(Request("hidDay")))), 2)
    '【精算仕入日（年）】---------------------
    apintSeisanShiireY = CLng(Trim(CStr(Request("hidYear"))))
    '【精算仕入日（月）】---------------------
    apintSeisanShiireM =  Right("00" & CLng(Trim(CStr(Request("hidMonth")))), 2)
    '【精算仕入日（日）】---------------------
    apintSeisanShiireD = Right("00" & CLng(Trim(CStr(Request("hidDay")))), 2)
    '【精算仕入日】---------------------
    apSeisanShiireDay = apintSeisanShiireY & "/" & apintSeisanShiireM & "/" & apintSeisanShiireD
    '【選択店舗のSlectインデックス】------
    apintSelectTenpoIdx = CLng(Trim(CStr(Request("hidTenpoIdx"))))
    '【仕入先CD】---------------------------
    aplngShiiresakiCd = CLng(Trim(CStr(Request("selShiiresaki"))))
    '【部門CD】---------------------------
    apintBumonCd = CLng(Trim(CStr(Request("hidBumonCd"))))
    '【伝票区分】---------------------
    apintDenpyouKbn = 0
    '【支払区分】---------------------
    apintShiharaiKbn = 0
    '【科目CD】---------------------
    apintKamokuCd = 0

End Sub

Sub asGetParamTeisei()
'************************************************************************
'*  関数名      : Function asGetParamTeisei()
'*  機能概要    : 【仕入伝票一覧（伝票訂正）-伝票番号クリック】画面引継情報取得処理
'*				  【更新後の"修正を行う"より遷移】
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 14. 2. 1 新規作成 by 安田
'************************************************************************

    '【伝票番号】---------------------------
    aplngDenpyouBangou = Trim(CStr(Request("hidDenpyoNo")))
    '【企業CD】---------------------------
    aplngKigyoCd = Clng(Trim(CStr(Request("hidKigyoCd"))))
    '【店舗フラグ】-----------------------
    If apintWkComType = "3" Then
        apintTenpoFlg = 1
    Else
        apintTenpoFlg = 0
    End If
    '【データフェーズ】-------------------
    apintDefault_DataMode = CON_DATA_SHIIRE
End Sub

Sub asGetParamMikenpin()
'************************************************************************
'*  関数名      : Function asGetParamMikenpin()
'*  機能概要    : 【未検品一覧 -伝票番号クリック】画面引継情報取得処理
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 14. 2. 1 新規作成 by 安田
'************************************************************************

    '【伝票番号】---------------------------
    aplngDenpyouBangou = CLng(Trim(CStr(Request("hidDenpyoNo"))))
    '【企業CD】---------------------------
    aplngKigyoCd = CLng(Trim(CStr(Request("hidKigyoCd"))))
    '【店舗フラグ】-----------------------
    If apintWkComType = "3" Then
        apintTenpoFlg = 1
    Else
        apintTenpoFlg = 0
    End If
    '【データフェーズ】-------------------
    apintDefault_DataMode = CON_DATA_YOTEI
    '【仕入日（年）】---------------------
    apintShiireY = Year(apstrStartUpDateTime)
    '【仕入日（月）】---------------------
    apintShiireM = Right("00" & Month(apstrStartUpDateTime), 2)
    '【仕入日（日）】---------------------
    apintShiireD = Right("00" & Day(apstrStartUpDateTime), 2)
    '【精算仕入日（年）】---------------------
    apintSeisanShiireY = Year(apstrStartUpDateTime)
    '【精算仕入日（月）】---------------------
    apintSeisanShiireM =  Right("00" & Month(apstrStartUpDateTime), 2)
    '【精算仕入日（日）】---------------------
    apintSeisanShiireD = Right("00" & Day(apstrStartUpDateTime), 2)
    '【精算仕入日】---------------------
    apSeisanShiireDay = Left(apstrStartUpDateTime, 10)

End Sub

Sub asGetParamNewhen()
'************************************************************************
'*  関数名      : Function asGetParamNewhen()
'*  機能概要    : 【返品伝票 -ﾒﾆｭｰより遷移(返品伝票のみ)or伝票登録の返品登録より遷移】画面引継情報取得処理
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 14. 2. 1 新規作成 by 安田
'************************************************************************

    '【企業CD】---------------------------
    If apintFcMode = G_CON_FC_MODE_SER Then
    	aplngKigyoCd = Clng(Trim(CLng(Request("hidKigyoCd"))))
    Else
    	aplngKigyoCd = aplngLogonKigyoCd
    End If
    '【店舗CD】---------------------------
    If apintWkComType = CON_TENPO Then
    	apintTenpoCd = aplngLogonTempoCd
    Else
    	apintTenpoCd = 0
    End If
    '【店舗フラグ】-----------------------
    If apintWkComType = "3" Then
        apintTenpoFlg = 1
    Else
        apintTenpoFlg = 0
    End If
    '【データフェーズ】-------------------
    apintDefault_DataMode = CON_DATA_NONE
    
    '引継値では無いが登録画面で使用する日付なのでここでセット
    '【仕入日（年）】---------------------
    apintShiireY = Year(apstrStartUpDateTime)
    '【仕入日（月）】---------------------
    apintShiireM = Right("00" & Month(apstrStartUpDateTime), 2)
    '【仕入日（日）】---------------------
    apintShiireD = Right("00" & Day(apstrStartUpDateTime), 2)
    '【精算仕入日（年）】---------------------
    apintSeisanShiireY = Year(apstrStartUpDateTime)
    '【精算仕入日（月）】---------------------
    apintSeisanShiireM =  Right("00" & Month(apstrStartUpDateTime), 2)
    '【精算仕入日（日）】---------------------
    apintSeisanShiireD = Right("00" & Day(apstrStartUpDateTime), 2)
    '【精算仕入日】---------------------
    apSeisanShiireDay = Left(apstrStartUpDateTime, 10)
    '【伝票区分】---------------------
    apintDenpyouKbn = 1
    '【支払区分】---------------------
    apintShiharaiKbn = 0
    '【仕入先CD】---------------------------
    aplngShiiresakiCd = 0
    '【部門CD】---------------------------
    apintBumonCd = 0
    '【科目CD】---------------------
    apintKamokuCd = 0
    '【選択店舗のSlectインデックス】------
    apintSelectTenpoIdx = 0

End Sub

Sub asGetParamHenpin()
'************************************************************************
'*  関数名      : Function asGetParamHenpin()
'*  機能概要    : 【返品伝票 -伝票訂正の返品伝票作成より遷移】画面引継情報取得処理
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 14. 2. 1 新規作成 by 安田
'************************************************************************

    '【伝票番号】---------------------------
    aplngDenpyouBangou = CLng(Trim(CStr(Request("hidDenpyoNo"))))
    '【元伝票番号】---------------------------
    'aplngMotoDenpyouBangou = CLng(Trim(CStr(Request("hidMotoDenpyoNo"))))
    '【企業CD】---------------------------
    aplngKigyoCd = CLng(Trim(CStr(Request("hidKigyoCd"))))
    '【店舗フラグ】-----------------------
    If apintWkComType = "3" Then
        apintTenpoFlg = 1
    Else
        apintTenpoFlg = 0
    End If
    '【データフェーズ】-------------------
    apintDefault_DataMode = CLng(Trim(CStr(Request("hidDataPhase"))))
    Select Case apintDefault_DataMode
        Case CON_DATA_SHIIRE
            apintDefault_DataMode = CON_DATA_SHIIRE_SABUNHENPI
        Case CON_DATA_YOTEI
            apintDefault_DataMode = CON_DATA_YOTEI_SABUNHENPI
    End Select

End Sub

Sub asGetParamSabun()
'************************************************************************
'*  関数名      : Function asGetParamSabun()
'*  機能概要    : 【差分伝票 -伝票訂正の返品伝票作成より遷移】画面引継情報取得処理
'*  引数        : 
'*  備考        :
'*  更新履歴    :  Rev 14. 2. 1 新規作成 by 安田
'************************************************************************

    '【伝票番号】---------------------------
    aplngDenpyouBangou = Trim(CStr(Request("hidDenpyoNo")))
    '【企業CD】---------------------------
    aplngKigyoCd = CLng(Trim(CStr(Request("hidKigyoCd"))))
    '【店舗フラグ】-----------------------
    If apintWkComType = "3" Then
        apintTenpoFlg = 1
    Else
        apintTenpoFlg = 0
    End If
    '【データフェーズ】-------------------
    apintDefault_DataMode = CLng(Trim(CStr(Request("hidDataPhase"))))
    Select Case apintDefault_DataMode
        Case CON_DATA_SHIIRE
          apintDefault_DataMode = CON_DATA_SHIIRE_SABUNHENPI
        Case CON_DATA_YOTEI
            apintDefault_DataMode = CON_DATA_YOTEI_SABUNHENPI
    End Select
End Sub

Sub asGetParamKaikake()
'************************************************************************
'*  関数名      : Function asGetParamKaikake()	
'*  機能概要    : 【買掛明細照会 -仕入訂正押下】画面引継情報取得処理
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 14. 2. 1 新規作成 by 安田
'************************************************************************

    '【伝票番号】---------------------------
    aplngDenpyouBangou = Trim(CStr(Request("hidDenpyoNo")))
    '【企業CD】---------------------------
    aplngKigyoCd = CLng(Trim(CStr(Request("hidKigyoCd"))))
    '【店舗フラグ】-----------------------
    If apintWkComType = "3" Then
        apintTenpoFlg = 1
    Else
        apintTenpoFlg = 0
    End If
	'【データフェーズ】-------------------
    apintDefault_DataMode = CON_DATA_SHIIRE
End Sub

'-------------------------------------------------------------------------------

Sub afHyouji_Tenpo()
'************************************************************************
'*  関数名      : function afHyouji_Tenpo()
'*  機能概要    : 店舗CD取得
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 14. 2. 1 新規作成 by 安田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************	

	Dim xParameterList
	Dim xListCnt
	Dim xSql
	Dim xTenpoListTbl()
    Dim xResultCode

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = "SELECT"
	xSql = xSql & " WK_店舗.表示順"
	xSql = xSql & " FROM [M_店舗]"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & "("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngKigyoCd, "0", xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & "  ON WK_店舗.企業CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD…Numeric(8, 0)
	If apintWkComType =  CON_TENPO Then
		xSql = xSql & " AND WK_店舗.店舗CD = ? "
		Call xParameterList.AddNumeric(aplngLogonTempoCd, 4, 0)	'店舗CD…Numeric(8, 0)
	Else
		xSql = xSql & " AND WK_店舗.店舗CD = ? "
		Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)		'店舗CD…Numeric(8, 0)
	End If

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xListCnt, xTenpoListTbl, "afHyouji_Tenpo(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		'データ無し処理
		Set xParameterList = Nothing
		apintDefault_ErrCd = 2
		Exit Sub
    Case Else
        'SQL_NG
		Set xParameterList = Nothing
		apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Exit Sub
    End Select

	apintSelectTenpoIdx = xTenpoListTbl(0, 0)

	Set xParameterList = Nothing
End Sub
%>
<%
Sub csCreateShiiresakiSearchLayerHtml_NoFrame_Param_tsf050(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub csCreateShiiresakiSearchLayerHtml_NoFrame_Param_tsf050
'*  機能概要    : 仕入先検索画面のHTMLを作成（フレームなし画面向けに見た目を調整）
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*  備考        :
'*  更新履歴　  : Rev 14. 2. 1 新規作成 by 安田
'************************************************************************
Dim xSecond
	xSecond = cfIIf(vblnIsSecond, "Second", "")
%>
<div id="idShiiresakiSearchArea<% = xSecond %>" class="PopupWrapper<% = xSecond %> common_search_background" style="width:94%; height:auto; margin-left:3%; margin-right:3%;"">
	
	<%'タイトル部%>
	<div class="common_search_div_title clearfix">
		<div class="common_search_divArrow left">&gt;&gt;</div>
		<div class="left">仕入先選択</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button img_right PopupCloser<% = xSecond %>" alt="閉じる">
	</div>
	
	<%'検索条件入力部%>
	<div style="width:94%; margin-left:3%; margin-right:3%; text-align:left;">
		<form id="frmShiiresakiSearch<% = xSecond %>" class="clearfix">
			<table style="width:100%; float:left;">
			<colgroup>
				<col width="80px">
				<col width="*">
			</colgroup>
			<tr>
				<td colspan="2" class="common_search_cell_header">仕入先検索</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					表示件数
				</td>
				<td class="common_search_cell_field">
					<select id="idShiiresakiSearch<% = xSecond %>_selDispMaxCnt" class="selNum2">
						<option value="5">5</option>
						<option value="10" selected>10</option>
						<option value="15">15</option>
						<option value="20">20</option>
						<option value="25">25</option>
					</select>件
				</td>
			</tr>
			<tr id="idShiiresakiSearchArea<% = xSecond %>_trDataType" class="nodisp">
				<td class="common_search_cell_header">
					表示対象
				</td>
				<td class="common_search_cell_field">
					<label for="rdoShiiresakiSearch<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_SHIIRESAKI%>">
						<input type="radio" name="rdoShiiresakiSearch<% = xSecond %>_DataType"
						 id="rdoShiiresakiSearch<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_SHIIRESAKI%>"
						 value="<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_SHIIRESAKI%>"
						 checked />仕入先
					</label>
					<label for="rdoShiiresakiSearch<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_HAISOU%>">
						<input type="radio" name="rdoShiiresakiSearch<% = xSecond %>_DataType"
						 id="rdoShiiresakiSearch<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_HAISOU%>"
						 value="<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_HAISOU%>"
						 />配送店舗
					</label>
					<label for="rdoShiiresakiSearch<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_ALL%>">
						<input type="radio" name="rdoShiiresakiSearch<% = xSecond %>_DataType"
						 id="rdoShiiresakiSearch<% = xSecond %>_DataType_<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_ALL%>"
						 value="<%=G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_ALL%>"
						 />全て
					</label>
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					コード
				</td>
				<td class="common_search_cell_field">
					<input type="text" id="idShiiresakiSearch<% = xSecond %>_txtCodeFrom" maxlength="8" class="txtNum8">
					～
					<input type="text" id="idShiiresakiSearch<% = xSecond %>_txtCodeTo" maxlength="8" class="txtNum8">
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					名称
				</td>
				<td class="common_search_cell_field">
					<table style="width:100%">
					<tr>
						<td>＊</td>
    					<td><input type="text" id="idShiiresakiSearch<% = xSecond %>_txtName" maxlength="30" style="width:100%;"></td>
						<td>＊</td>
					</tr>
					</table>
				</td>
			</tr>
			</table>
		</form>
	</div>
	
	<%'明細部%>
	<div id="idShiiresakiSearchArea<% = xSecond %>_MeisaiWrapper" style="width:94%; margin-left:3%; margin-right:3%; margin-top:10px;"></div>
	
	<%'コマンドボタン部%>
	<div id="idShiiresakiSearchArea<% = xSecond %>_CommandWrapper" style="width:94%; margin-left:3%; margin-right:3%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" id="idShiiresakiSearchArea<% = xSecond %>_btnClear" alt="クリア" onclick="document.frmShiiresakiSearch<% = xSecond %>.reset();"/>
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" id="idShiiresakiSearchArea<% = xSecond %>_btnSearch" alt="検索" onclick="if (afValidateShiiresakiSearch<% = xSecond %>()) {afExecuteShiiresakiSearch<% = xSecond %>(0, 0);}"/>
			</td>
		</tr>
		</table>
	</div>
</div>
<%
End Sub

%>


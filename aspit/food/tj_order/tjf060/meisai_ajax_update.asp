<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_tenposhokuzai.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tjf060/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'*              : Rev 14.10. 1 マスタ単価自動反映区分不具合対応 by安田
'*              : Rev 14.10.20 部門が存在する店舗で部門:0登録される不具合対応 by 安田
'*              : Rev 16.5.27  No.16_007 ホンダ開発(#208) by 藤本
'*              : Rev 17.9.25  No.17_040 消費税を数値型で取得するように修正・入出荷予定伝票の存在チェック追加 by 松尾
'*              : Rev 17.12.4  No.17_078 食材検索クエリの参照先テーブル変更(s-809) by 矢俣
'*              : Rev 18.6.13  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'*  		    : Rev 18.9.26  No.18_049 タイムアウト・内部エラー改善(s-894) by 松尾み
'************************************************************************
	'■変数宣言
	Dim apintKensaku				'検索処理結果
	Dim objBASP
	'*ヘッダー情報--------------------------------------------------------
	Dim aplngKigyoCD				'企業CD
	Dim aplngShiiresakiCD			'仕入先CD
	Dim apintTenpoCD				'店舗CD
	Dim apintKamokuCD				'科目CD
	Dim aplngDenpyoNum				'伝票番号
	Dim aplngSumDenpyoMoneyIn       '伝票合計金額(税込)
	Dim apStrSotozeiSyouhizei       '外税消費税
	Dim aplngDenGoukeiMoney			'伝票合計金額(税込-外税消費税)
	Dim aplngTenpoSumDenpyoMoneyIn  '店舗伝票合計金額(税込)
	Dim apStrTenpoSotozeiSyouhizei  '店舗外税消費税
	Dim aplngTenDenGoukeiMoney		'伝票合計金額(税込-外税消費税)
	Dim apStrKoushinDate			'(伝票)更新日付
	Dim apstrUriageDay				'売上日
	Dim apstrNouhinDate				'納品日
	Dim apintBumonCD				'部門CD
	Dim aplngMotoDenNum				'企業伝票番号
	Dim aplngShiireEigyouCD			'仕入先営業所CD
	Dim apintDenKbn					'伝票区分
	Dim apintShiharaiKbn			'支払区分
	Dim apstrBiko					'備考
	Dim aplngZeiTaisyoMoney			'外税対象金額
	Dim aplngTenZeiTaisyoMoney		'店舗外税対象金額
	Dim apintTenpoShiireTankaKbn	'店舗仕入単価設定区分
	Dim apintFCKbn					'FC区分
	Dim apintModeFlag				'モードﾌﾗｸﾞ(1:店舗セレクト変更時)
    Dim apintSoftoMerit_UseFlg      'ソフメリ使用ﾌﾗｸﾞ
    Dim aplngHacchushoKenNohinshoNum '発注書兼納品書No
	Dim xBikoFlg
	Dim xList()
    Dim apintUsingDateFlg           '使用日利用区分フラグ
	Dim apintUsingDateDefaultNum    '使用日初期値
    Dim apintKowakeNyuryokuRiyouFlg '小分け入力利用区分フラグ
	Dim aplngSumDenpyoMoneyIn_Nyusyuka       '伝票合計金額(税込) (入出荷予定伝票用)
	Dim apStrSotozeiSyouhizei_Nyusyuka       '外税消費税 (入出荷予定伝票用)
	Dim aplngTenpoSumDenpyoMoneyIn_Nyusyuka  '店舗伝票合計金額(税込) (入出荷予定伝票用)
	Dim apStrTenpoSotozeiSyouhizei_Nyusyuka  '店舗外税消費税 (入出荷予定伝票用)
	Dim aplngZeiTaisyoMoney_Nyusyuka		 '外税対象金額                  (入出荷予定伝票用)
	Dim aplngTenZeiTaisyoMoney_Nyusyuka		 '店舗外税対象金額              (入出荷予定伝票用)
	Dim aplngDenGoukeiMoney_Nyusyuka		 '伝票合計金額(税込-外税消費税) (入出荷予定伝票用)
	Dim aplngTenDenGoukeiMoney_Nyusyuka		 '伝票合計金額(税込-外税消費税) (入出荷予定伝票用)

	'*明細情報--------------------------------------------------------
	Dim aparrGyosyaSyokuzaiCD		'(明細)業者食材ｺｰﾄﾞ
	Dim aparrKigyoSyokuzaiCD		'(明細)企業食材CDリスト
	Dim aparrMeisaiSyokuzaiNameList '(明細)企業食材名リスト
	Dim aparrJuchuNum				'(明細)受注(発注)数リスト
	Dim aparrSyukkaNum				'(明細)出荷数量リスト
	Dim aparrTanka					'(明細)単価リスト
	Dim aparrKingaku				'(明細)金額リスト
	Dim aparrTenpoTanka				'(明細)店舗単価リスト
	Dim aparrTenpoKingaku			'(明細)店舗金額リスト
	Dim aparrMasterTanka			'(明細)マスタ単価リスト
	Dim aparrMasterKingaku			'(明細)マスタ金額リスト
	Dim aparrMasterTenpoTanka		'(明細)マスタ店舗単価リスト
	Dim aparrMasterTenpoKingaku		'(明細)マスタ店舗金額リスト
	Dim aparrSoubaKbn				'(明細)相場品区分
	Dim aparrTuikaFlg				'(明細)追加ﾌﾗｸﾞリスト
	Dim aparrTekiyoCD				'(明細)摘要CDリスト
	Dim aparrTekiyoMongon			'(明細)摘要文言リスト
	Dim aparrGyoNum					'(明細)行番号リスト
    Dim aparrJisshiDate				'(明細)実施日リスト
    Dim aparrTeikyoTimeCode			'(明細)提供時間CDリスト
    Dim aparrShokusyuName			'(明細)食種名リスト
    Dim aparrRyoriName			    '(明細)料理名リスト

	'*その他--------------------------------------------------------
	Dim apintDispPhase              '画面フェーズ
	Dim apintDataPhase              'データフェーズ
	Dim apintDefault_DisplayFlag	'初期表示ﾌﾗｸﾞ(0:伝票登録時, 1:伝票訂正, 2;返品伝票登録時・差分伝票登録時)
	Dim apCommentFontsize			'フォントサイズ
	Dim apCommentColspan			'メッセージ表示関係
	Dim apCommentWidth				'メッセージ表示関係
	Dim apstrComment				'メッセージ
	Dim apTankaMessage				'単価チェックに関するメッセージ
	Dim apTankaLastMessage			'単価チェックに関するメッセージ
	Dim apstrUriageDayLbl			'売上日ラベル
	Dim apstrSystemDate				'システム日付(登録・更新用)
	Dim apKenpinKbn					'検品区分
	Dim aparrSyokuzaiIDList			'食材ID
	Dim apintIsanKeshiFlg			'違算消込押下ﾌﾗｸﾞ
	Dim apintKamokuCheckFlg			'科目チェックﾌﾗｸﾞ
	Dim apstrKitenDay				'基点日
	Dim aparrKowakeRecNumList		'小分け行番号
    Dim aparrHattyuSha      		'発注者
    Dim aparrSekininSha     		'責任者

	'*ｻﾌﾞテーブル関係--------------------------------------------------------
	Dim apintHaisouPatternCD	'配送ﾊﾟﾀｰﾝCD
	Dim apintGenSyouhizei		'現消費税率
	Dim apintSetSyouhizei		'設定消費税率
	Dim apstrPikkingDay			'ﾋﾟｯｷﾝｸﾞ日
    Dim apstrUsingDay			'使用日
	Dim aplngUtiSyouhizei		'伝票内税消費税金額
	Dim aplngTenUtiSyouhizei	'店舗伝票内税消費税金額
	
	Dim aplngUtiSyouhizei_Nyusyuka		'伝票内税消費税金額(入出荷予定伝票用)
	Dim aplngTenUtiSyouhizei_Nyusyuka	'店舗伝票内税消費税金額(入出荷予定伝票用)
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります

	Set objBASP			= Server.CreateObject("BASP21")
	'*ヘッダー情報--------------------------------------------------------
	apstrLogName   					= cfRequestToCStr("strLogName")
	aplngKigyoCD					= cfRequestToCLng("lngKigyoCD",0)	                '企業CD
	aplngShiiresakiCD 				= cfRequestToCLng("lngShiiresakiCD",0)	            '仕入先CD
	apintTenpoCD    				= cfRequestToCLng("intTenpoCD",0)   	            '店舗CD
	apintKamokuCD    				= cfRequestToCLng("intKamokuCD",0)   	            '科目CD
	apstrNouhinDate					= cfRequestToCStr("strNouhinDate")		            '納品日
	aplngDenpyoNum					= cfRequestToCLng("lngDenNum",0)					'伝票番号
	aplngSumDenpyoMoneyIn			= cfRequestToCLng("lngSumDenpyoMoneyIn",0)			'伝票合計金額(税込)
	apStrSotozeiSyouhizei			= cfRequestToCStr("StrSotozeiSyouhizei")			'外税消費税
	aplngTenpoSumDenpyoMoneyIn		= cfRequestToCLng("lngTenpoSumDenpyoMoneyIn",0)		'店舗伝票合計金額(税込)
	apStrTenpoSotozeiSyouhizei		= cfRequestToCStr("StrTenpoSotozeiSyouhizei")		'店舗外税消費税
	apStrKoushinDate				= cfRequestToCStr("StrKoushinDate")					'(伝票)更新日付
	apintBumonCD					= cfRequestToCLng("intBumonCD",0)					'部門CD
	aplngMotoDenNum					= cfRequestToCLng("lngMotoDenNum",0)				'企業伝票番号
	aplngShiireEigyouCD				= cfRequestToCLng("lngShiireEigyouCD",0)			'仕入先営業所CD
	apintDenKbn						= cfRequestToCLng("intDenKbn",0)					'伝票区分
	apintShiharaiKbn				= cfRequestToCLng("intShiharaiKbn",0)				'支払区分
	apstrBiko						= cfRequestToCStrWithBASP("strBiko",objBASP)		'備考
	aplngZeiTaisyoMoney				= cfRequestToCLng("lngZeiTaisyoMoney",0)			'外税対象金額
	aplngTenZeiTaisyoMoney			= cfRequestToCLng("lngTenZeiTaisyoMoney",0)			'店舗外税対象金額
	aplngHacchushoKenNohinshoNum	= cfRequestToCLng("lngHacchushoKenNohinshoNum",0)	'発注書兼納品書No
	
	aplngSumDenpyoMoneyIn_Nyusyuka		= cfRequestToCLng("lngSumDenpyoMoneyIn_Nyusyuka",0)		'伝票合計金額(税込)(入出荷予定伝票用)
	apStrSotozeiSyouhizei_Nyusyuka		= cfRequestToCLng("StrSotozeiSyouhizei_Nyusyuka",0)		'外税消費税(入出荷予定伝票用)
	aplngTenpoSumDenpyoMoneyIn_Nyusyuka	= cfRequestToCLng("lngTenpoSumDenpyoMoneyIn_Nyusyuka",0)'店舗伝票合計金額(税込)(入出荷予定伝票用)
	apStrTenpoSotozeiSyouhizei_Nyusyuka	= cfRequestToCLng("StrTenpoSotozeiSyouhizei_Nyusyuka",0)	'店舗外税消費税(入出荷予定伝票用)
	aplngZeiTaisyoMoney_Nyusyuka		= cfRequestToCLng("lngZeiTaisyoMoney_Nyusyuka",0)		'外税対象金額(入出荷予定伝票用)
	aplngTenZeiTaisyoMoney_Nyusyuka		= cfRequestToCLng("lngTenZeiTaisyoMoney_Nyusyuka",0)	'店舗外税対象金額(入出荷予定伝票用)
	
	'*明細情報--------------------------------------------------------
	aparrGyosyaSyokuzaiCD			= cfRequestToCStr("strMeisaiSyokuzaiList")						'(明細)業者食材ｺｰﾄﾞ
	aparrMeisaiSyokuzaiNameList		= cfRequestToCStrWithBASP("strMeisaiSyokuzaiNameList",objBASP)	'(明細)企業食材名称(エラーメッセージ用)
	aparrGyosyaSyokuzaiCD			= cfRequestToCStr("arrGyosyaSyokuzaiCD")						'(明細)業者食材ｺｰﾄﾞ
	aparrKigyoSyokuzaiCD			= cfRequestToCStr("strKigyoSyokuzaiList")						'(明細)企業食材CDリスト
	aparrJuchuNum					= cfRequestToCStr("arrJuchuNum")	                            '(明細)受注数リスト
	aparrSyukkaNum					= cfRequestToCStr("arrSyukkaNum")	                            '(明細)出荷数量リスト
	aparrTanka						= cfRequestToCStr("arrTanka")	                                '(明細)単価リスト
	aparrKingaku					= cfRequestToCStr("arrKingaku")		                            '(明細)金額リスト
	aparrTenpoTanka					= cfRequestToCStr("arrTenpoTanka")	                            '(明細)店舗単価リスト
	aparrTenpoKingaku				= cfRequestToCStr("arrTenpoKingaku")                            '(明細)店舗金額リスト
	aparrMasterTanka				= cfRequestToCStr("arrMasterTanka")	                            '(明細)マスタ単価リスト
	aparrMasterKingaku				= cfRequestToCStr("arrMasterKingaku")		                    '(明細)マスタ金額リスト
	aparrMasterTenpoTanka			= cfRequestToCStr("arrMasterTenpoTanka")	                    '(明細)マスタ店舗単価リスト
	aparrMasterTenpoKingaku			= cfRequestToCStr("arrMasterTenpoKingaku")                      '(明細)マスタ店舗金額リスト
	aparrSoubaKbn					= cfRequestToCStr("arrSoubaKbn")                        	    '(明細)相場品区分リスト
	aparrTuikaFlg					= cfRequestToCStr("arrTuikaFlg")								'(明細)追加ﾌﾗｸﾞ
	aparrTekiyoCD					= cfRequestToCStr("arrTekiyoCD")								'(明細)摘要CD
	aparrTekiyoMongon				= cfRequestToCStrWithBASP("arrTekiyoMongon",objBASP)			'(明細)摘要文言ﾞ
	aparrGyoNum						= cfRequestToCStr("arrGyoNum")									'(明細)行番号ﾞ
    aparrJisshiDate					= cfRequestToCStrWithBASP("arrJisshiDate",objBASP)				'(明細)実施日
    aparrTeikyoTimeCode				= cfRequestToCStrWithBASP("arrTeikyoTimeCode",objBASP)			'(明細)提供時間CD
    aparrShokusyuName				= cfRequestToCStrWithBASP("arrShokusyuName",objBASP)			'(明細)食種名
    aparrRyoriName					= cfRequestToCStrWithBASP("arrRyoriName",objBASP)				'(明細)料理名
	
	'*その他--------------------------------------------------------
	apstrUriageDayLbl   			= cfRequestToCStrWithBASP("strUriageDayLbl",objBASP)	'売上日ラベル
	apintDispPhase    				= cfRequestToCLng("intDispPhase",0)   	                '画面フェーズ
	apintDataPhase    				= cfRequestToCLng("intDataPhase",0)   	                'データフェーズ
	apintDefault_DisplayFlag		= cfRequestToCLng("intDefault_DisplayFlag", CON_MODE_DENPYO_TOUROKU)
	apintModeFlag					= cfRequestToCLng("intModeFlag",0)		                'FC区分
	apstrUriageDay					= cfRequestToCStr("strUriageDay")		                '売上日
	aparrSyokuzaiIDList 		 	= cfRequestToCStr("strSyokuzaiIDList")		            '食材ID
	apintIsanKeshiFlg	 		 	= cfRequestToCLng("intIsanKeshiFlg", 0)		            '違算消込押下ﾌﾗｸﾞ
	apintKamokuCheckFlg 		 	= cfRequestToCLng("intKamokuCheckFlg", 0)		        '科目チェックﾌﾗｸﾞ
	apstrKitenDay					= cfRequestToCStr("strKitenDay")		  	            '基点日
    apintSoftoMerit_UseFlg          = cfRequestToCLng("intSoftoMerit_UseFlg", P_CON_FLG_SOFTOMERIT_USE_KIGYO_NOTEXIST)	'ソフトメリット使用ﾌﾗｸﾞ
	apintUsingDateFlg               = cfRequestToCLng("intUsingDateFlg", P_CON_FLG_USINGDATE_NO_USE)	'使用日利用区分
    apintKowakeNyuryokuRiyouFlg     = cfRequestToCLng("intKowakeNyuryokuRiyouFlg", P_CON_KOWAKE_NYURYOKU_RIYOU_KUBUN_NOTUSE)	'小分け入力利用区分
    aparrKowakeRecNumList           = cfRequestToCStr("intKowakeRecNumList")		        '小分け行番号
    aparrHattyuSha                  = cfRequestToCStrWithBASP("strHattyuSha",objBASP)		'発注者
    aparrSekininSha                 = cfRequestToCStrWithBASP("strSekininSha",objBASP)		'責任者

	'*ｻﾌﾞテーブル関係--------------------------------------------------------
	apintHaisouPatternCD			= cfRequestToCLng("intHaisouPatternCD",0)             	'配送ﾊﾟﾀｰﾝCD
	apintGenSyouhizei				= cfRequestToCLng("intGenSyouhizei",0)		            '現消費税率
	apintSetSyouhizei				= cfRequestToCLng("intSetSyouhizei",0)		            '設定消費税率
	apstrPikkingDay					= cfRequestToCStr("strPikkingDay")			            'ﾋﾟｯｷﾝｸﾞ日
    apstrUsingDay					= cfRequestToCStr("strUsingDay")			            '使用日
	aplngUtiSyouhizei				= cfRequestToCLng("lngUtiSyouhizei",0)		            '伝票内税消費税金額
	aplngTenUtiSyouhizei			= cfRequestToCLng("lngTenUtiSyouhizei",0)	            '店舗伝票内税消費税金額
	aplngUtiSyouhizei_Nyusyuka		= cfRequestToCLng("lngUtiSyouhizei_Nyusyuka",0)		    '伝票内税消費税金額(入出荷予定伝票用)
	aplngTenUtiSyouhizei_Nyusyuka	= cfRequestToCLng("lngTenUtiSyouhizei_Nyusyuka",0)	    '店舗伝票内税消費税金額(入出荷予定伝票用)
	Set objBASP = Nothing
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	'*初期処理***************************************
		
	  'システム日付
	  apstrSystemDate = cfSetDatetime()
	  	  	  
	  'メッセージフォントサイズ
      If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
          apCommentFontsize = "font-size:12;"
          apCommentColspan	= "colspan='2'"
          apCommentWidth	= ""
      ElseIf cfEqDeviceType(G_CON_DEVICE_IPAD) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET)Then
          apCommentFontsize = ""
          apCommentColspan	= "colspan='2'"
          apCommentWidth	= ""
      Else
          apCommentFontsize = ""
          apCommentColspan	= "colspan='3'"
          apCommentWidth	= ""
      End If
      
      '▼コメント表示
      apstrComment = ""
      apTankaMessage = ""
      apTankaLastMessage = ""
      
      '伝票合計金額
      aplngDenGoukeiMoney    = Clng(aplngSumDenpyoMoneyIn) - Clng(apStrSotozeiSyouhizei)
      aplngTenDenGoukeiMoney = Clng(aplngTenpoSumDenpyoMoneyIn) - Clng(apStrTenpoSotozeiSyouhizei)
      aplngDenGoukeiMoney_Nyusyuka    = Clng(aplngSumDenpyoMoneyIn_Nyusyuka) - Clng(apStrSotozeiSyouhizei_Nyusyuka)
      aplngTenDenGoukeiMoney_Nyusyuka = Clng(aplngTenpoSumDenpyoMoneyIn_Nyusyuka) - Clng(apStrTenpoSotozeiSyouhizei_Nyusyuka)
  
	 '▼明細項目を配列に変換
      aparrGyosyaSyokuzaiCD 	   = split(aparrGyosyaSyokuzaiCD,",")		'業者食材ｺｰﾄﾞ
      aparrMeisaiSyokuzaiNameList  = split(aparrMeisaiSyokuzaiNameList,",")	'業者食材名称(エラーメッセージ用)
      aparrKigyoSyokuzaiCD 	       = split(aparrKigyoSyokuzaiCD,",")		'企業食材ｺｰﾄﾞ
      aparrJuchuNum 	           = split(aparrJuchuNum,",")				'受注(発注)数
      aparrSyukkaNum 	           = split(aparrSyukkaNum,",")				'出荷数量
      aparrTanka 	               = split(aparrTanka,",")					'単価
      aparrKingaku 	               = split(aparrKingaku,",")				'金額
      aparrTenpoTanka 	           = split(aparrTenpoTanka,",")				'店舗単価
      aparrTenpoKingaku 	       = split(aparrTenpoKingaku,",")			'店舗金額
      aparrMasterTanka             = split(aparrMasterTanka,",")			'マスタ単価
      aparrMasterKingaku 	       = split(aparrMasterKingaku,",")			'マスタ金額
      aparrMasterTenpoTanka 	   = split(aparrMasterTenpoTanka,",")		'マスタ店舗単価
      aparrMasterTenpoKingaku 	   = split(aparrMasterTenpoKingaku,",")		'マスタ店舗金額
      aparrSoubaKbn                = split(aparrSoubaKbn,",")				'相場品区分
      aparrTuikaFlg 	           = split(aparrTuikaFlg,",")				'追加ﾌﾗｸﾞ
      aparrTekiyoCD 	           = split(aparrTekiyoCD,",")				'摘要CD
      aparrTekiyoMongon 	       = split(aparrTekiyoMongon,",")			'摘要文言
      aparrGyoNum 	               = split(aparrGyoNum,",")					'行番号
      aparrSyokuzaiIDList 		   = split(aparrSyokuzaiIDList,",")	        '食材ID
      aparrJisshiDate              = split(aparrJisshiDate,",")	            '実施日
      aparrTeikyoTimeCode          = split(aparrTeikyoTimeCode,",")	        '提供時間CD
      aparrShokusyuName            = split(aparrShokusyuName,",")	        '食種名
      aparrRyoriName               = split(aparrRyoriName,",")	            '料理名
      aparrKowakeRecNumList 	   = split(aparrKowakeRecNumList,",")	    '小分け行番号
      aparrHattyuSha 	           = split(aparrHattyuSha,",")	            '発注者
      aparrSekininSha 	           = split(aparrSekininSha,",")	            '責任者

	'*メイン処理***************************************
	
	'食材使用可能チェック、科目チェック、単価チェック
	If Not(afUseSyokuzaiCheck()) Then
		Call asSetErrResult()
	End If

	If Not(aplngDenpyoNum = 0 Or aplngDenpyoNum = "") Then
		'伝票制御区分、違算などによるチェック
		If Not(afSeigyoIsanCheck()) Then
			Call asSetErrResult()
		End If
	End If
	
	'買掛締チェック
	If Not(afKaikakeCheck()) Then
		Call asSetErrResult()
	End If
	
	'部門チェック
	If Trim(apintBumonCD) = 0 And apintDefault_DisplayFlag = CON_MODE_DENPYO_TOUROKU Then
		If Not(afBumonCheck()) Then
			Call asSetErrResult()
		End If
	End If
			
	'▼▼▼トランザクション開始▼▼▼
	objConn.BeginTrans
	
	If aplngDenpyoNum = 0 Or aplngDenpyoNum = "" Then
		'伝票番号の取得
		If Not(afGetUpdDenpyoNo()) Then
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
			Call asSetErrResult()
		End If
	End If
	
	'伝票更新チェック
	If Not(afDenUpdateCheck()) Then
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		Call asSetErrResult()
	End If
	
	Select Case apintDispPhase
		Case CON_PHASE_NOMAL, CON_PHASE_URIKAGE, CON_PHASE_MISYUKKA, CON_PHASE_ISAN, CON_PHASE_ISAN_MI
		Case Else
			'伝票番号登録
			If Not(afDenNoTouroku()) Then
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				Call asSetErrResult()
			End If
			
			'検品区分取得
			If Not(afGetKenpinKbn()) Then
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				Call asSetErrResult()
			End If
	End Select
	
   '*【売上伝票】************************************
	    Select Case apintDispPhase
		'▼出荷伝票一覧、買掛明細照合から遷移時：更新
		Case CON_PHASE_NOMAL, CON_PHASE_URIKAGE, CON_PHASE_ISAN
		
		   '*伝票更新処理(売上伝票)-----------------------------
			If Not(afDenpyoUpdate_Uriage()) Then
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				Call asSetErrResult()
			End If
			
		'▼未出荷伝票一覧から遷移時:登録＝出荷確定
		Case Else

		   '*伝票登録処理(売上伝票)-----------------------------
			If Not(afDenpyoInsert_Uriage()) Then
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				Call asSetErrResult()
			End If
			
	End Select
	
	'*【入出荷予定伝票】************************************
	Select Case apintDispPhase
    Case CON_PHASE_NOMAL, CON_PHASE_URIKAGE, CON_PHASE_MISYUKKA, CON_PHASE_ISAN, CON_PHASE_ISAN_MI

        '*伝票更新処理(入出荷予定伝票)-----------------------------
		If Not(afDenpyoUpdate_Nyusyukka()) Then
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
			Call asSetErrResult()
		End If
	Case Else
	   '*伝票登録処理(入出荷予定伝票)-----------------------------
		If Not(afDenpyoInsert_Nyusyukka()) Then
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
			Call asSetErrResult()
		End If
	End Select

   '*在庫管理テーブル登録-----------------------------
	If Not(afZaikoKanriInsert()) Then
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		Call asSetErrResult()
	End If
	
	'*PG_在庫引当プロシージャ起動----------------------------
	If Not(afZaikoHikiateInsert()) Then
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		Call asSetErrResult()
	End If
	
	'***** ｺﾐｯﾄ *****
	objConn.CommitTrans
	'▲▲▲トランザクション終了▲▲▲
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	Call asKoushinMessage()
%>

<%
Sub asSetErrResult()
'************************************************************************
'*  関数名    : Sub asSetErrResult()
'*  機能概要  : エラー時の画面表示セット
'*  引数      : 
'*  備考      :
'*  更新履歴  : Rev 14. 3. 6 新規作成 by安田
'*            : Rev 14.10.20 部門が存在する店舗で部門:0登録される不具合対応 by 安田
'************************************************************************

	Response.Clear()
	Select Case apintKensaku
	Case SQL_NG			                 'エラー発生
		Response.Write("err")
		Response.End
	Case SQL_DATA_NONE	                 '検索結果無し
		Response.Write("data_none")
		Response.End
	Case COL_BUMONERR	                 '部門エラー
		Response.Write("bumon_exist_data")
		Response.End
	End Select

End Sub
%>
<%
Sub asSetErrComment_Disp()
'************************************************************************
'*  関数名    : Sub asSetErrComment_Disp()
'*  機能概要  : エラー時の画面表示セット(伝票表示)
'*  引数      : 
'*  備考      :
'*  更新履歴  : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
	<input type="hidden" name="hidMessage_UpAjax" value="<% = apstrComment %>"/>
	<input type="hidden" name="hidDenpyoFlg"      value="1"/>
<%
	Response.End
End Sub
%>
<%
Sub asSetErrComment()
'************************************************************************
'*  関数名    : Sub asSetErrComment()
'*  機能概要  : エラー時の画面表示セット(伝票非表示)
'*  引数      : 
'*  備考      :
'*  更新履歴  : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
	<input type="hidden" name="hidMessage_UpAjax" value="<% = apstrComment %>"/>
	<input type="hidden" name="hidDenpyoFlg"      value="2"/>
<%
	Response.End
End Sub
%>
<%
Function afUseSyokuzaiCheck()
'************************************************************************
'*  関数名      : Function afUseSyokuzaiCheck
'*  機能概要    : 食材使用可能チェック,科目チェック,単価チェック
'*  引数        : 
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'*              : Rev 16.5.27  No.16_007 ホンダ開発(#208)(CLng対応) by 藤本
'*              : Rev.17.12.4  No.17_078 食材検索クエリの参照先テーブル変更 by 矢俣
'*  		    : Rev 18.9.26  No.18_049 タイムアウト・内部エラー改善(s-894) by 松尾み
'************************************************************************

	Dim xSql
	Dim xParameterList
	Dim xListCnt
	Dim xList()
	Dim xIdx
	Dim xIdx2
	Dim xPara
	Dim xObjSelectItem
	Dim xErrFlg
	Dim xGyoNum
	Dim xKamokuSento
	Dim xsreMsg
	Dim xDenpyoName
	
	afUseSyokuzaiCheck = False
	xErrFlg = False
	
	'サブクエリの準備
	Set xObjSelectItem = New Argument_TenpoShiyoShokuzai
	xObjSelectItem.Select_KigyoItem = True	
	xObjSelectItem.Select_ShiiresakiItem = True	
	xObjSelectItem.Select_BaikaItem = True	
	
	
	Set xParameterList = New ParameterList

	xSql = xSql & " SELECT "
	xSql = xSql & "  	 cf_店舗使用食材一覧.業者食材CD "	'Index:0
	xSql = xSql & "     ,cf_店舗使用食材一覧.業者食材名称 " 'Index:1
	xSql = xSql & " 	,cf_店舗使用食材一覧.食材ID枝番 "	'Index:2
	xSql = xSql & " 	,M_大分類.科目CD "					'Index:3
	
	xSql = xSql & " 	, CASE WHEN IsNull(cf_店舗使用食材一覧.新単価開始日, '9999/99/99') > ? "
		Call xParameterList.AddVarchar(apstrNouhinDate, 10)	'納品（出荷）日…Varchar(10, 0)
	xSql = xSql & " 		   THEN dbo.fn_GetTenpoShiireTanka(cf_店舗使用食材一覧.本部旧売価 "
	xSql = xSql & " 						 				 , cf_店舗使用食材一覧.店舗旧売価 "
	xSql = xSql & " 		   								 , cf_店舗使用食材一覧.店舗単価適用ﾌﾗｸﾞ "
	xSql = xSql & " 		   								 , VM_店舗仕入単価設定.UP率 "
	xSql = xSql & " 		   								 , VM_店舗仕入単価設定.UP額 "
	xSql = xSql & " 		   								 , VM_店舗仕入単価端数設定.端数処理区分 "
	xSql = xSql & " 		   								 , VM_店舗仕入単価端数設定.端数桁数) "
	xSql = xSql & " 			WHEN IsNull(cf_店舗使用食材一覧.新単価開始日, '9999/99/99') <= ? "
		Call xParameterList.AddVarchar(apstrNouhinDate, 10)	'納品（出荷）日…Varchar(10, 0)
	xSql = xSql & " 			THEN dbo.fn_GetTenpoShiireTanka(cf_店舗使用食材一覧.本部新売価 "
	xSql = xSql & " 										  , cf_店舗使用食材一覧.店舗新売価 "
	xSql = xSql & " 										  , cf_店舗使用食材一覧.店舗単価適用ﾌﾗｸﾞ "
	xSql = xSql & " 										  , VM_店舗仕入単価設定.UP率 "
	xSql = xSql & " 										  , VM_店舗仕入単価設定.UP額 "
	xSql = xSql & " 										  , VM_店舗仕入単価端数設定.端数処理区分 "
	xSql = xSql & " 										  , VM_店舗仕入単価端数設定.端数桁数) "
	xSql = xSql & " 			ELSE 0 "
	xSql = xSql & " 		END AS 店舗売価 "	'Index:4
	
	xSql = xSql & " 	, CASE WHEN IsNull(cf_店舗使用食材一覧.新単価開始日, '9999/99/99') > ? "
	xSql = xSql & " 		   THEN cf_店舗使用食材一覧.本部旧売価 "
	xSql = xSql & " 		   WHEN IsNull(cf_店舗使用食材一覧.新単価開始日, '9999/99/99') <= ? "
	Call xParameterList.AddVarchar(apstrNouhinDate, 10)	'納品（出荷）日…Varchar(10, 0)"
	Call xParameterList.AddVarchar(apstrNouhinDate, 10)	'納品（出荷）日…Varchar(10, 0)
	xSql = xSql & " 		   THEN cf_店舗使用食材一覧.本部新売価 "
	xSql = xSql & " 	   ELSE 0 "
	xSql = xSql & "  	   END AS 本部売価 "	'Index:5
	
	If apintDataPhase = CON_DATA_URIAGE Or apintDataPhase = CON_DATA_SHIIRE Then
	'出荷伝票一覧、買掛明細照合から遷移
		xSql = xSql & "     ,S_売上伝票MF.店舗売上単価 "		'Index:6
		xSql = xSql & "  	,S_売上伝票MF.売上単価 "	 		'Index:7
		xDenpyoName = "S_売上伝票MF"
	ElseIf apintDataPhase = CON_DATA_YOTEI Or apintDataPhase = CON_DATA_SHIIRE2 Then
	'未出荷伝票一覧から遷移時
		xSql = xSql & "     ,S_入出荷予定伝票MF.店舗仕入単価 "	'Index:6
		xSql = xSql & "  	,S_入出荷予定伝票MF.仕入単価 "		'Index:7
		xDenpyoName = "S_入出荷予定伝票MF"
	Else
		xSql = xSql & " 	,0 "								'Index:6
		xSql = xSql & "     ,0 "								'Index:7
	End If
	
	'違算消込押下判断
	If apintIsanKeshiFlg = "1" Then
		xSql = xSql & "     ,IsNull(S_仕入伝票MF.店舗仕入単価, '') "	'Index:8
		xSql = xSql & "  	,IsNull(S_仕入伝票MF.仕入単価, '') "		'Index:9
	Else
		xSql = xSql & " 	, CASE WHEN IsNull(cf_店舗使用食材一覧.新単価開始日, '9999/99/99') > ? "
		Call xParameterList.AddVarchar(apstrNouhinDate, 10)	'納品（出荷）日…Varchar(10, 0)
		xSql = xSql & " 		   THEN dbo.fn_GetTenpoShiireTanka(cf_店舗使用食材一覧.本部旧売価 "
		xSql = xSql & " 						 				 , cf_店舗使用食材一覧.店舗旧売価 "
		xSql = xSql & " 		   								 , cf_店舗使用食材一覧.店舗単価適用ﾌﾗｸﾞ "
		xSql = xSql & " 		   								 , VM_店舗仕入単価設定.UP率 "
		xSql = xSql & " 		   								 , VM_店舗仕入単価設定.UP額 "
		xSql = xSql & " 		   								 , VM_店舗仕入単価端数設定.端数処理区分 "
		xSql = xSql & " 		   								 , VM_店舗仕入単価端数設定.端数桁数) "
		xSql = xSql & " 			WHEN IsNull(cf_店舗使用食材一覧.新単価開始日, '9999/99/99') <= ? "
			Call xParameterList.AddVarchar(apstrNouhinDate, 10)	'納品（出荷）日…Varchar(10, 0)
		xSql = xSql & " 			THEN dbo.fn_GetTenpoShiireTanka(cf_店舗使用食材一覧.本部新売価 "
		xSql = xSql & " 										  , cf_店舗使用食材一覧.店舗新売価 "
		xSql = xSql & " 										  , cf_店舗使用食材一覧.店舗単価適用ﾌﾗｸﾞ "
		xSql = xSql & " 										  , VM_店舗仕入単価設定.UP率 "
		xSql = xSql & " 										  , VM_店舗仕入単価設定.UP額 "
		xSql = xSql & " 										  , VM_店舗仕入単価端数設定.端数処理区分 "
		xSql = xSql & " 										  , VM_店舗仕入単価端数設定.端数桁数) "
		xSql = xSql & " 			ELSE 0 "
		xSql = xSql & " 		END AS 店舗売価 "	'Index:8
		xSql = xSql & " 	, CASE WHEN IsNull(cf_店舗使用食材一覧.新単価開始日, '9999/99/99') > ? "
		xSql = xSql & " 		   THEN cf_店舗使用食材一覧.本部旧売価 "
		xSql = xSql & " 		   WHEN IsNull(cf_店舗使用食材一覧.新単価開始日, '9999/99/99') <= ? "
		Call xParameterList.AddVarchar(apstrNouhinDate, 10)	'納品（出荷）日…Varchar(10, 0)"
		Call xParameterList.AddVarchar(apstrNouhinDate, 10)	'納品（出荷）日…Varchar(10, 0)
		xSql = xSql & " 		   THEN cf_店舗使用食材一覧.本部新売価 "
		xSql = xSql & " 	   ELSE 0 "
		xSql = xSql & "  	   END AS 本部売価 "	'Index:9
	End If
	xSql = xSql & " 	,cf_店舗使用食材一覧.大分類CD "	'Index:10
	xSql = xSql & " 	,cf_店舗使用食材一覧.中分類CD "	'Index:11

	xSql = xSql & " FROM ( "
	xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(aplngKigyoCD,apintTenpoCD,xObjSelectItem) 
	xSql = xSql & " ) cf_店舗使用食材一覧 "
	
	xSql = xSql & " LEFT JOIN	M_大分類 WITH(NOLOCK)"
	xSql = xSql & " 	   ON	M_大分類.企業CD = cf_店舗使用食材一覧.企業CD "
	xSql = xSql & " 	  AND	M_大分類.大分類CD = cf_店舗使用食材一覧.大分類CD "
	xSql = xSql & " LEFT LOOP JOIN	VM_店舗仕入単価設定 WITH(NOLOCK)"
	xSql = xSql & " 	   ON	cf_店舗使用食材一覧.企業CD = VM_店舗仕入単価設定.企業CD "
	xSql = xSql & " 	  AND	cf_店舗使用食材一覧.店舗CD = VM_店舗仕入単価設定.店舗CD "
	xSql = xSql & " 	  AND	cf_店舗使用食材一覧.企業食材CD = VM_店舗仕入単価設定.企業食材CD "
	xSql = xSql & " 	  AND	? >= VM_店舗仕入単価設定.開始日 "
	xSql = xSql & " 	  AND	? < VM_店舗仕入単価設定.終了日 "
	Call xParameterList.AddVarchar(apstrNouhinDate, 10)	'納品（出荷）日…Varchar(10, 0)
	Call xParameterList.AddVarchar(apstrNouhinDate, 10)	'納品（出荷）日…Varchar(10, 0)
	xSql = xSql & " 	  AND	cf_店舗使用食材一覧.仕入先CD = VM_店舗仕入単価設定.仕入先CD	"
	xSql = xSql & " LEFT LOOP JOIN	VM_店舗仕入単価端数設定	WITH(NOLOCK)"
	xSql = xSql & " 	   ON	cf_店舗使用食材一覧.企業CD = VM_店舗仕入単価端数設定.企業CD	"
	xSql = xSql & " 	  AND	cf_店舗使用食材一覧.店舗CD = VM_店舗仕入単価端数設定.店舗CD	"
	
	If apintDataPhase <> CON_DATA_NONE Then
		xSql = xSql & " LEFT JOIN " & xDenpyoName & " WITH(NOLOCK) "
		xSql = xSql & " 	   ON 	cf_店舗使用食材一覧.企業CD       = " & xDenpyoName & ".企業CD	"
		xSql = xSql & " 	  AND	cf_店舗使用食材一覧.業者食材CD   = " & xDenpyoName & ".業者食材CD"
	End If
	
	If apintIsanKeshiFlg = "1" Then
		  xSql = xSql & " LEFT JOIN  S_仕入伝票MF WITH(NOLOCK)"
		  xSql = xSql & " 	   ON  " & xDenpyoName & ".企業CD       = S_仕入伝票MF.企業CD	"
		  xSql = xSql & " 	  AND  " & xDenpyoName & ".企業伝票番号 = S_仕入伝票MF.企業伝票番号"
		  xSql = xSql & " 	  AND  " & xDenpyoName & ".行番号       = S_仕入伝票MF.行番号"
	End If
	
	xSql = xSql & " WHERE	cf_店舗使用食材一覧.企業CD    = ? "
	xSql = xSql & "	  AND   cf_店舗使用食材一覧.店舗CD    = ? "
	xSql = xSql & "   AND	cf_店舗使用食材一覧.仕入先CD  = ? "
	xSql = xSql & "   AND	cf_店舗使用食材一覧.開始日   <= ? "
	xSql = xSql & "   AND   cf_店舗使用食材一覧.終了日    > ? "
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)		'企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpoCD, 4, 0)		'店舗CD:Numeric(4, 0)
	Call xParameterList.AddNumeric(aplngShiiresakiCD, 8, 0)	'仕入先CD…Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrNouhinDate, 10)		'納品（出荷）日…Varchar(10, 0)
	Call xParameterList.AddVarchar(apstrNouhinDate, 10)		'納品（出荷）日…Varchar(10, 0)
	
	If apintDataPhase <> CON_DATA_NONE Then
		xSql = xSql & "   AND " & xDenpyoName & ".企業伝票番号 = ? "
		If apintDispPhase = CON_PHASE_SABUN Or apintDispPhase = CON_PHASE_HENPIN Then
			Call xParameterList.AddNumeric(aplngMotoDenNum, 8, 0)	'伝票番号…Numeric(8, 0
		Else
			Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)	'伝票番号…Numeric(8, 0)
		End If
	End If
	
	For xIdx = 0 To ubound(aparrGyosyaSyokuzaiCD)
	    If (xIdx = 0) Then
	        xPara = "?"
	    Else
	       xPara = xPara & ",?"
	    End If
	    Call xParameterList.AddVarchar(aparrGyosyaSyokuzaiCD(xIdx), 13)
	Next
	xSql = xSql & "   AND   cf_店舗使用食材一覧.業者食材CD IN(" & xPara & ")"
	
	If apintDataPhase <> CON_DATA_NONE Then
	xSql = xSql & "   ORDER BY " & xDenpyoName & ".行番号"
	End If
	
	'SQL実行
	apintKensaku = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xList, "afUseSyokuzaiCheck(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	
	Select Case apintKensaku
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		For xIdx = 0 To ubound(aparrGyosyaSyokuzaiCD)
			If CLng(aparrTuikaFlg(xIdx))=9 Then Exit For
			
			xErrFlg = True
			xGyoNum = Cstr(CLng(xIdx)+1)
			if apstrComment = "" Then
				apstrComment = "<CENTER><TABLE>"
				apstrComment = apstrComment  + "<TR><TD class='forMessage' style='" + apCommentFontsize + "'" + apCommentColspan + ">使用できない食材が含まれています。(取扱期間外、マスタ情報なし など)</TD></TR>"
			End If
			apstrComment = apstrComment  + "<TR><TD class='forMessage' style='" + apCommentFontsize + "width:60px;'>" + xGyoNum + "行目</TD><TD class='forMessage' style='" + apCommentFontsize + "'>食材CD：" + aparrGyosyaSyokuzaiCD(xIdx)
			If Not(cfEqDeviceType(G_CON_DEVICE_PC)) Then apstrComment = apstrComment  + "</TD></TR><TR><TD>" End If
			apstrComment = apstrComment  + "</TD><TD class='forMessage' style='" + apCommentFontsize + "'>  食材名称：" + aparrMeisaiSyokuzaiNameList(xIdx) + "</TD></TR>"
		Next
	Case Else
		'明細部の食材と取得した食材を比較
		For xIdx = 0 To ubound(aparrGyosyaSyokuzaiCD)
			If CLng(aparrTuikaFlg(xIdx))=9 Then Exit For
			For xIdx2 = 0 To ubound(xList,2)
				if aparrGyosyaSyokuzaiCD(xIdx) = xList(0,xIdx2) Then
		    		Exit For
				Else
					if xIdx2 = ubound(xList,2) Then
						xErrFlg = True
						xGyoNum = Cstr(CLng(xIdx)+1)
						if apstrComment = "" Then
							apstrComment = "<CENTER><TABLE>"
							apstrComment = apstrComment  + "<TR><TD class='forMessage' style='" + apCommentFontsize + "'" + apCommentColspan + ">使用できない食材が含まれています。(取扱期間外、マスタ情報なし など)</TD></TR>"
						End If
						apstrComment = apstrComment  + "<TR><TD class='forMessage' style='" + apCommentFontsize + "width:60px;'>" + xGyoNum + "行目</TD><TD class='forMessage' style='" + apCommentFontsize + "'>食材CD：" + aparrGyosyaSyokuzaiCD(xIdx)
						If Not(cfEqDeviceType(G_CON_DEVICE_PC)) Then apstrComment = apstrComment  + "</TD></TR><TR><TD>" End If
						apstrComment = apstrComment  + "</TD><TD class='forMessage' style='" + apCommentFontsize + "'>  食材名称：" + aparrMeisaiSyokuzaiNameList(xIdx) + "</TD></TR>"
					End If
				End If
			Next
		Next
	End Select
	
				
	If xErrFlg Then
		afUseSyokuzaiCheck = true
		apstrComment = apstrComment + "</TABLE></CENTER>"
		Call asSetErrComment_Disp()
		Exit Function
	End If
	
  '【▼科目チェック】=========================================================
	
	'▼科目変換処理
	If(afKamokuHenkanCheck()) Then  '科目変換マスタチェック
		For xIdx = 0 To ubound(xList,2)
			If Not(afGetSyokuzaiKamoku(xList(10,xIdx),xList(11,xIdx),xList(3,xIdx)))Then 
				apintKensaku = SQL_NG
				Exit Function
			End If
		Next
	End If
	
	'▼科目CD比較処理
	If apintKamokuCheckFlg = "0" Then
		For xIdx2 = 0 To ubound(xList,2)
			
		   'ヘッダー科目「選択なし」選択時
			If apintKamokuCD = "0" Then 
			  '明細同士の科目CD比較
				For xIdx = 0 to ubound(xList,2)
					xKamokuSento = xList(3, xIdx)
					If CLng(xKamokuSento) <> CLng(xList(3, xIdx2)) Then
						Response.Clear()
						Response.Write("kamoku_check_NoSelect")
						Response.End
					End If
				Next

   	       'ヘッダー科目「選択なし」以外
			Else
				'ヘッダーと明細の科目CD比較
				If CLng(apintKamokuCD) <> CLng(xList(3, xIdx2)) Then
					Response.Clear()
					Response.Write("kamoku_check_Select")
					Response.End
				End If
			End If
		Next
	End If

	'▼明細先頭行の科目CD取得(伝票に登録するため)
	'※ヘッダー科目CD：選択なし
	If apintKamokuCD = "0" Then 
		For xIdx = 0 To ubound(xList,2)
			if aparrGyosyaSyokuzaiCD(0) = xList(0,xIdx) Then	'業者食材CDを比較
				apintKamokuCD = xList(3, xIdx)
			End If
		Next
	End If

	'【▼単価チェック】=========================================================
	
	'【伝票訂正時&差分・返品伝票登録時】---------------------------------------------------
	If apintDataPhase = CON_DATA_URIAGE Or apintDataPhase = CON_DATA_YOTEI  Or apintIsanKeshiFlg = "1" Then
		For xIdx = 0 To ubound(aparrGyosyaSyokuzaiCD)
			If CLng(aparrTuikaFlg(xIdx))=9 Then Exit For
			
			If aparrSoubaKbn(xIdx) <> "2" Then
				'企業仕入先：伝票単価制御区分:承認済み単価のみ許可
				if Clng(aparrTanka(xIdx)) <> Clng(xList(5,xIdx)) And Clng(aparrTanka(xIdx)) <> Clng(xList(7,xIdx)) And Clng(aparrTanka(xIdx)) <> Clng(xList(9,xIdx)) Then
					xGyoNum = Cstr(CLng(xIdx)+1)
					apTankaMessage = apTankaMessage  + "<TR><TD class='forMessage' style='" + apCommentFontsize + "width:60px;'>" + xGyoNum + "行目</TD><TD class='forMessage' style='" + apCommentFontsize + "'>食材CD：" + aparrGyosyaSyokuzaiCD(xIdx) + "</TD>"
					If Not(cfEqDeviceType(G_CON_DEVICE_PC)) Then apstrComment = apstrComment  + "</tr><tr><td></td>" End If
					apTankaMessage = apTankaMessage  + "<TD class='forMessage' style='" + apCommentFontsize + "'>  食材名称：" + aparrMeisaiSyokuzaiNameList(xIdx) + "</TD></TR>"
				elseif Clng(aparrTenpoTanka(xIdx)) <> Clng(xList(4,xIdx)) And Clng(aparrTenpoTanka(xIdx)) <> Clng(xList(6,xIdx)) And Clng(aparrTenpoTanka(xIdx)) <> Clng(xList(8,xIdx)) Then
					xGyoNum = Cstr(CLng(xIdx)+1)
					apTankaMessage = apTankaMessage  + "<TR><TD class='forMessage' style='" + apCommentFontsize + "width:60px;'>" + xGyoNum + "行目</TD><TD class='forMessage' style='" + apCommentFontsize + "'>食材CD：" + aparrGyosyaSyokuzaiCD(xIdx) + "</TD>"
					If Not(cfEqDeviceType(G_CON_DEVICE_PC)) Then apstrComment = apstrComment  + "</tr><tr><td></td>" End If
					apTankaMessage = apTankaMessage  + "<TD class='forMessage' style='" + apCommentFontsize + "'>  食材名称：" + aparrMeisaiSyokuzaiNameList(xIdx) + "</TD></TR>"
				end if
				
				'ラストメッセージ
				if Clng(aparrTanka(xIdx)) <> Clng(xList(5,xIdx)) Then
					xGyoNum = Cstr(CLng(xIdx)+1)
					apTankaLastMessage = apTankaLastMessage  + "<TR><TD class='forMessage' style='" + apCommentFontsize + "width:60px;'>" + xGyoNum + "行目</TD><TD class='forMessage' style='" + apCommentFontsize + "'>食材CD：" + aparrGyosyaSyokuzaiCD(xIdx) + "</TD>"
					If Not(cfEqDeviceType(G_CON_DEVICE_PC)) Then apTankaLastMessage = apTankaLastMessage  + "</tr><tr><td></td>" End If
					apTankaLastMessage = apTankaLastMessage  + "<TD class='forMessage' style='" + apCommentFontsize + "'>  食材名称：" + aparrMeisaiSyokuzaiNameList(xIdx) + "</TD></TR>"
				elseif Clng(aparrTenpoTanka(xIdx)) <> Clng(xList(4,xIdx)) Then
					xGyoNum = Cstr(CLng(xIdx)+1)
					apTankaLastMessage = apTankaLastMessage  + "<TR><TD class='forMessage' style='" + apCommentFontsize + "width:60px;'>" + xGyoNum + "行目</TD><TD class='forMessage' style='" + apCommentFontsize + "'>食材CD：" + aparrGyosyaSyokuzaiCD(xIdx) + "</TD>"
					If Not(cfEqDeviceType(G_CON_DEVICE_PC)) Then apTankaLastMessage = apTankaLastMessage  + "</tr><tr><td></td>" End If
					apTankaLastMessage = apTankaLastMessage  + "<TD class='forMessage' style='" + apCommentFontsize + "'>  食材名称：" + aparrMeisaiSyokuzaiNameList(xIdx) + "</TD></TR>"
				End If
			End If
		Next
		
	'【新規伝票登録時】---------------------------------------------------
	Else
		For xIdx = 0 To ubound(aparrGyosyaSyokuzaiCD)
			If CLng(aparrTuikaFlg(xIdx))=9 Then Exit For
			
			If aparrSoubaKbn(xIdx) <> "2" Then
				For xIdx2 = 0 To ubound(xList,2)
					if aparrGyosyaSyokuzaiCD(xIdx) = xList(0,xIdx2) Then
						if Clng(aparrTanka(xIdx)) <> Clng(xList(5,xIdx2)) Or Clng(aparrTenpoTanka(xIdx)) <> Clng(xList(4,xIdx2)) Then
							xGyoNum = Cstr(CLng(xIdx)+1)
							apTankaMessage = apTankaMessage  + "<TR><TD class='forMessage' style='" + apCommentFontsize + "width:60px;'>" + xGyoNum + "行目</TD><TD class='forMessage' style='" + apCommentFontsize + "'>食材CD：" + aparrGyosyaSyokuzaiCD(xIdx) + "</TD>"
							If Not(cfEqDeviceType(G_CON_DEVICE_PC)) Then apstrComment = apstrComment  + "</tr><tr><td></td>" End If
							apTankaMessage = apTankaMessage  + "<TD class='forMessage' style='" + apCommentFontsize + "'>  食材名称：" + aparrMeisaiSyokuzaiNameList(xIdx) + "</TD></TR>"
							
							apTankaLastMessage = apTankaMessage
						Else
							Exit For
						End If
					End If
				Next
			End If
		Next
	End If
	
	
	Select Case CLng(afSyokuzaiSyoninCheck())
	Case 1
		if apTankaLastMessage <> "" Then
			xsreMsg = "<CENTER><TABLE>"
			xsreMsg = xsreMsg  + "<TR><TD class='forMessage' style='" + apCommentFontsize + "'" + apCommentColspan + ">※入力された食材単価はマスタ単価と異なっています。</TD></TR>"
			xsreMsg = xsreMsg  + "<TR><TD class='forMessage' style='" + apCommentFontsize + "'" + apCommentColspan + ">　必要に応じて修正を行ってください。</TD></TR>"
			apTankaLastMessage = xsreMsg + apTankaLastMessage
			apTankaLastMessage = apTankaLastMessage + "</TABLE></CENTER>"
		end if
	Case 0
		if apTankaLastMessage <> "" Then
			xsreMsg = "<CENTER><TABLE>"
			xsreMsg = xsreMsg  + "<TR><TD class='forMessage' style='" + apCommentFontsize + "'" + apCommentColspan + ">※入力された食材単価はマスタ単価と異なっています。</TD></TR>"
			xsreMsg = xsreMsg  + "<TR><TD class='forMessage' style='" + apCommentFontsize + "'" + apCommentColspan + ">　必要に応じて修正を行ってください。</TD></TR>"
			apTankaLastMessage = xsreMsg + apTankaLastMessage
			apTankaLastMessage = apTankaLastMessage + "</TABLE></CENTER>"
		end if
		
		if apTankaMessage <> "" Then
			apstrComment = "<CENTER><TABLE><TR><TD class='forMessage' style='" + apCommentFontsize + "'" + apCommentColspan + ">承認済み単価のみ登録および修正可能です。</TD></TR>"
			apstrComment = apstrComment + "<TR><TD class='forMessage' style='" + apCommentFontsize + "'" + apCommentColspan + ">※以下、承認済み単価でない食材</TD></TR>"
			apstrComment = apstrComment + apTankaMessage
			apstrComment = apstrComment + "</TABLE></CENTER>"
			Call asSetErrComment_Disp()
		end if
	Case Else
		apintKensaku = SQL_NG
		Set xParameterList = Nothing
		Exit Function
	End Select

	
	afUseSyokuzaiCheck = true

End function

Function afGetSyokuzaiKamoku(ByVal vDaibunrui, ByVal vChubunrui, ByRef vKamokuCD)
'************************************************************************
'*  関数名      : Function afGetSyokuzaiKamoku
'*  機能概要    : 食材科目チェック
'*  引数        : 
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'************************************************************************

	Dim xSql
	Dim xParameterList
	Dim xListCnt
	Dim xList()

	afGetSyokuzaiKamoku = False
	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql &"SELECT IsNull(TMP_科目変換_個別店舗個別中分類.変換後科目CD,"
	xSql = xSql & "      IsNull(TMP_科目変換_個別店舗全中分類.変換後科目CD,"
	xSql = xSql & "      IsNull(TMP_科目変換_全店舗個別中分類.変換後科目CD,"
	xSql = xSql & "      IsNull(TMP_科目変換_全店舗全中分類.変換後科目CD,"
	xSql = xSql & "      TMP_大分類.科目CD))))"
	xSql = xSql & "FROM ("
	xSql = xSql & "     SELECT * FROM M_大分類"
	xSql = xSql & "      WHERE 企業CD= ? "
	xSql = xSql & "        AND 大分類CD= ? "
	xSql = xSql & "     ) TMP_大分類 "
		Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)		'企業CD…Numeric(8, 0)
		Call xParameterList.AddNumeric(vDaibunrui, 4, 0)		'大分類CD…Numeric(4, 0)
	xSql = xSql & "LEFT JOIN ("
	xSql = xSql & "     SELECT * FROM M_科目変換設定"
	xSql = xSql & "      WHERE 企業CD= ? "
	xSql = xSql & "        AND 部門CD= ? "
	xSql = xSql & "        AND 大分類CD= ? "
	xSql = xSql & "        AND 店舗CD=0 AND 中分類CD=0"
	xSql = xSql & "     ) TMP_科目変換_全店舗全中分類"
		Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)		'企業CD…Numeric(8, 0)
		Call xParameterList.AddNumeric(apintBumonCD, 4, 0)	    '部門CD:Numeric(4, 0)
		Call xParameterList.AddNumeric(vDaibunrui, 4, 0)		'大分類CD…Numeric(4, 0)
	xSql = xSql & "  ON TMP_大分類.企業CD = TMP_科目変換_全店舗全中分類.企業CD"
	xSql = xSql & " AND TMP_大分類.大分類CD = TMP_科目変換_全店舗全中分類.大分類CD "
	xSql = xSql & "LEFT JOIN ("
	xSql = xSql & "     SELECT * FROM M_科目変換設定"
	xSql = xSql & "      WHERE 企業CD= ? "
	xSql = xSql & "        AND 部門CD= ? "
	xSql = xSql & "        AND 大分類CD= ? "
	xSql = xSql & "        AND 店舗CD=0 "
	xSql = xSql & "        AND 中分類CD= ? "
	xSql = xSql & "     ) TMP_科目変換_全店舗個別中分類"
		Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)		'企業CD…Numeric(8, 0)
		Call xParameterList.AddNumeric(apintBumonCD, 4, 0)	    '部門CD:Numeric(4, 0)
		Call xParameterList.AddNumeric(vDaibunrui, 4, 0)		'大分類CD…Numeric(4, 0)
		Call xParameterList.AddNumeric(vChubunrui, 4, 0)	    '中分類CD:Numeric(4, 0)
	xSql = xSql & "  ON TMP_大分類.企業CD = TMP_科目変換_全店舗個別中分類.企業CD"
	xSql = xSql & " AND TMP_大分類.大分類CD = TMP_科目変換_全店舗個別中分類.大分類CD "
	xSql = xSql & "LEFT JOIN ("
	xSql = xSql & "     SELECT * FROM M_科目変換設定"
	xSql = xSql & "      WHERE 企業CD= ? "
	xSql = xSql & "        AND 部門CD= ? "
	xSql = xSql & "        AND 大分類CD= ? "
	xSql = xSql & "        AND 店舗CD= ? "
	xSql = xSql & "        AND 中分類CD=0"
	xSql = xSql & "     ) TMP_科目変換_個別店舗全中分類"
		Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)		'企業CD…Numeric(8, 0)
		Call xParameterList.AddNumeric(apintBumonCD, 4, 0)	    '部門CD:Numeric(4, 0)
		Call xParameterList.AddNumeric(vDaibunrui, 4, 0)		'大分類CD…Numeric(4, 0)
		Call xParameterList.AddNumeric(apintTenpoCD, 4, 0)   	'店舗CD:Numeric(4, 0)
	xSql = xSql & "  ON TMP_大分類.企業CD = TMP_科目変換_個別店舗全中分類.企業CD"
	xSql = xSql & " AND TMP_大分類.大分類CD = TMP_科目変換_個別店舗全中分類.大分類CD "
	xSql = xSql & "LEFT JOIN ("
	xSql = xSql & "     SELECT * FROM M_科目変換設定"
	xSql = xSql & "      WHERE 企業CD= ? "
	xSql = xSql & "        AND 部門CD= ? "
	xSql = xSql & "        AND 大分類CD= ? "
	xSql = xSql & "        AND 店舗CD= ? "
	xSql = xSql & "        AND 中分類CD= ? "
	xSql = xSql & "     ) TMP_科目変換_個別店舗個別中分類"
		Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)		'企業CD…Numeric(8, 0)
		Call xParameterList.AddNumeric(apintBumonCD, 4, 0)	    '部門CD:Numeric(4, 0)
		Call xParameterList.AddNumeric(vDaibunrui, 4, 0)		'大分類CD…Numeric(4, 0)
		Call xParameterList.AddNumeric(apintTenpoCD, 4, 0)   	'店舗CD:Numeric(4, 0)
		Call xParameterList.AddNumeric(vChubunrui, 4, 0)	    '中分類CD:Numeric(4, 0)
	xSql = xSql & "  ON TMP_大分類.企業CD = TMP_科目変換_個別店舗個別中分類.企業CD"
	xSql = xSql & " AND TMP_大分類.大分類CD = TMP_科目変換_個別店舗個別中分類.大分類CD "

	
	'SQL実行
	apintKensaku = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xList, "afGetSyokuzaiKamoku(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	Select Case apintKensaku
	Case SQL_NG
		Exit Function
	Case SQL_DATA_NONE
		Exit Function
	Case Else
		vKamokuCD = xList(0,0)
		afGetSyokuzaiKamoku = True
	End Select
End function


Function afKamokuHenkanCheck()
'************************************************************************
'*  関数名      : Function afKamokuHenkanCheck
'*  機能概要    : 科目変換マスタチェック
'*  引数        : 
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'************************************************************************

	Dim xSql
	Dim xParameterList
	Dim xListCnt
	Dim xList()

	afKamokuHenkanCheck = False
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql &" SELECT 企業CD "
	xSql = xSql & " FROM M_科目変換設定 "
	xSql = xSql & " WHERE 企業CD = ? "
	xSql = xSql & " AND   店舗CD in(0, ? )"
	xSql = xSql & " AND   部門CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)		'企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpoCD, 4, 0)   	'店舗CD:Numeric(4, 0)
	Call xParameterList.AddNumeric(apintBumonCD, 4, 0)	    '部門CD:Numeric(4, 0)
	
	'SQL実行
	apintKensaku = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xList, "afKamokuHenkanCheck(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Set xParameterList = Nothing
	Select Case apintKensaku
	Case SQL_NG
		Exit Function
	Case SQL_DATA_NONE
		Exit Function
	Case Else
		afKamokuHenkanCheck = True
	End Select
End function


Function afSyokuzaiSyoninCheck()
'************************************************************************
'*  関数名      : Function afSyokuzaiSyoninCheck
'*  機能概要    : 食材承認済みチェック
'*  引数        : 
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'************************************************************************

	Dim xSql
	Dim xParameterList
	Dim xListCnt
	Dim xList()
	Dim xSyokuDateList()
	Dim xIdx
	Dim xStatusDataNone
	
	afSyokuzaiSyoninCheck = 0
	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & "  伝票単価制御区分 "
	xSql = xSql & " FROM M_企業仕入先 "
	xSql = xSql & " WHERE 企業CD = ? "
	xSql = xSql & "   AND 仕入先CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	'企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngShiiresakiCD, 8, 0)	'仕入先CD…Numeric(8, 0)
	
	'SQL実行
	apintKensaku = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xList, "afSyokuzaiSyoninCheck(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case apintKensaku
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
		Exit Function
	
	Case Else
		afSyokuzaiSyoninCheck = xList(0,0)
	End Select
	Set xParameterList = Nothing

End function


Function afSeigyoIsanCheck()
'************************************************************************
'*  関数名      : Function afSeigyoIsanCheck
'*  機能概要    : 食材使用可能チェック,科目チェック,単価チェック
'*  引数        : 
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************

	Dim xSql
	Dim xParameterList
	Dim xListCnt
	Dim xMInfoList()
	Dim xDenInfoList()
	Dim xErrFlg
	Dim xintKessanDay
	Dim xintGatsudoFlg
	Dim xstrSeisanGatsudo
	Dim xstrUriageGatsudo
	
	afSeigyoIsanCheck = False
	xErrFlg = False
	
	'マスタ情報取得
	Set xParameterList = New ParameterList

	xSql =  "SELECT "
	xSql = xSql & "		  M_企業仕入先.伝票制御区分 "
	xSql = xSql & "		, M_企業仕入先.締日 "
	xSql = xSql & "FROM	  M_企業仕入先 "
	xSql = xSql & "LEFT JOIN	M_取引設定 "
	xSql = xSql & "	   ON	M_企業仕入先.企業CD = M_取引設定.企業CD "
	xSql = xSql & "	  AND	M_企業仕入先.仕入先CD = M_取引設定.仕入先CD "
	xSql = xSql & "WHERE	M_企業仕入先.企業CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	'企業CD…Numeric(8, 0)
	xSql = xSql & "	 AND	M_企業仕入先.仕入先CD = ? "
	Call xParameterList.AddNumeric(aplngShiiresakiCD, 8, 0)	'仕入先CD…Numeric(8, 0)

	'SQL実行
	apintKensaku = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xMInfoList, "afSeigyoIsanCheck(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	
	Select Case apintKensaku
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
		afSeigyoIsanCheck = true
		Exit Function
	End Select
	
	
	'伝票情報取得
	xParameterList.clear()
	xSql = "SELECT "
	xSql = xSql & "	 	 伝票合計金額 + 伝票外税消費税金額 合計金額 "
	xSql = xSql & "		,店舗伝票合計金額 + 店舗伝票外税消費税金額 店舗合計金額 "
	xSql = xSql & "		,精算仕入日 "
	xSql = xSql & "FROM	S_仕入伝票HF "
	xSql = xSql & "WHERE	企業CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	'企業CD…Numeric(8, 0)
	xSql = xSql & "  AND	企業伝票番号 = ? "
	Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)	'伝票番号…Numeric(8, 0)

	'SQL実行
	apintKensaku = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xDenInfoList, "afSeigyoIsanCheck(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	
	Select Case apintKensaku
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
		afSeigyoIsanCheck = true
		Exit Function
	End Select
	
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(xintKessanDay, xintGatsudoFlg)) Then
		apintKensaku = SQL_NG
		Exit Function
	End If
	
	'月度開始日を取得
	Call csGetGetudo(apstrUriageDay, xintKessanDay, xintGatsudoFlg, xstrSeisanGatsudo)
	'月度開始日を取得
	Call csGetGetudo(xDenInfoList(2,0), xintKessanDay, xintGatsudoFlg, xstrUriageGatsudo)
	
	If xMInfoList(0,0) > "1" Then
		If (Clng(xDenInfoList(0,0)) <> Clng(aplngSumDenpyoMoneyIn)) Or (Clng(xDenInfoList(1,0)) <> Clng(aplngTenpoSumDenpyoMoneyIn)) _ 
		 Or (xstrSeisanGatsudo <> xstrUriageGatsudo ) Then
			apstrComment = "<CENTER><TABLE>"
			apstrComment = apstrComment  + "<TR><TD class='forMessage' style='" + apCommentFontsize + "'>この伝票は違算が発生する為確定できません。</TD></TR>"
			apstrComment = apstrComment  + "<TD class='forMessage cell_left' style='" + apCommentFontsize + "'>金額、" + apstrUriageDayLbl + "を確認してください。</TD>"
			apstrComment = apstrComment + "</TABLE></CENTER>"
			Call asSetErrComment()
		End If
	End If
	
	afSeigyoIsanCheck = true

End function
%>

<%
Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'*              : Rev 16.5.27  No.16_007 ホンダ開発(#208)(CLng対応) by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetKessanDayGatsudoFlg = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [M_企業].[決算日]"
	xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
	xSql = xSql & " FROM [M_企業]"
	xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)			'企業CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
	Case Else
		'SQL_SUCCESS
		rintKessanDay     = CLng(xTempTbl(0,0))
		rintGatsudoFlg    = CLng(xTempTbl(1,0))
		afGetKessanDayGatsudoFlg = True
	End Select
	Set xParameterList = Nothing
	
End Function
%>

<%
Function afKaikakeCheck()
'************************************************************************
'*  関数名      : Function afKaikakeCheck
'*  機能概要    : 買掛締チェック
'*  引数        :
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xListCnt
	Dim xList()
	Dim xKaikakeShimeDay
	
	afKaikakeCheck = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " 買掛締年月日 "
	xSql = xSql & " FROM VJ_買掛締"
	xSql = xSql & " WHERE 企業CD = ?"
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	'企業CD…Numeric(8, 0)
	xSql = xSql & " AND   仕入先CD = ?"
	Call xParameterList.AddNumeric(aplngShiiresakiCD, 8, 0)	'仕入先CD…Numeric(8, 0)
	xSql = xSql & " AND   買掛締年月日 >= ?"
	Call xParameterList.AddVarchar(apstrUriageDay, 10)	'売上日…Varchar(10, 0)
	xSql = xSql & " ORDER BY 買掛締年月日 DESC "
	
	'SQL実行
	apintKensaku = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xList, "afKaikakeCheck(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	
	Select Case apintKensaku
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
		afKaikakeCheck = true
		Exit Function
	End Select
	
	xKaikakeShimeDay = xList(0,0)
	If Right(xKaikakeShimeDay ,2) = "99" Then
			xKaikakeShimeDay = Left(xKaikakeShimeDay,8) + "末日"
	End If

	apstrComment = "<CENTER><TABLE>"
	apstrComment = apstrComment  + "<TR><TD class='forMessage' style='" + apCommentFontsize + "'>買掛済みです。</TD></TR>"
	apstrComment = apstrComment  + "<TR><TD class='forMessage' style='" + apCommentFontsize + "'>" + xKaikakeShimeDay + "以前の" + apstrUriageDayLbl + "の入力および修正はできません。</TD></TR>"
	apstrComment = apstrComment + "</TABLE></CENTER>"
	Call asSetErrComment()

	
	afKaikakeCheck = True
	
End Function
%>
<%
Function afBumonCheck()
'************************************************************************
'*  関数名      : Function afBumonCheck
'*  機能概要    : 部門の存在チェック
'*  引数        : 
'*  戻り値      : 
'*  備考        :
'*  更新履歴    : Rev 14.10.20 部門が存在する店舗で部門:0登録される不具合対応 by 安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afBumonCheck = False
	
	Set xParameterList = New ParameterList
	'SQL文
		xSql = "SELECT "
	xSql = xSql & " 企業CD"
	xSql = xSql & " FROM [M_部門]"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [店舗CD] = ?"
	xSql = xSql & " AND [終了日付] >= ?"
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	'企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpoCD, 4, 0)	'店舗CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(apstrKitenDay, 10)	'終了日付…Varchar(10)

	apintKensaku = cfIsExistData_Param(xSql, xParameterList, "afBumonCheck(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case apintKensaku
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
	Case Else
		apintKensaku = COL_BUMONERR
		Set xParameterList = Nothing
		Exit Function
	End Select
	
	afBumonCheck = True
	
	Set xParameterList = Nothing
	
End Function
%>
<%
Function afGetUpdDenpyoNo()
'************************************************************************
'*  関数名　　: afGetUpdDenpyoNo
'*  機能概要　: M_企業の最終伝票番号更新
'*  引数　　　: 
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴  : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
	afGetUpdDenpyoNo = false
	
	Dim xSql
	Dim xParameterList
	Dim xstrSysDate
	Dim xList()
	Dim xListCnt

	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 	  仕入開始伝票番号 "
	xSql = xSql & " 	, 仕入最終伝票番号 "
	xSql = xSql & " 	, 仕入終了伝票番号 "
	xSql = xSql & " FROM "
	xSql = xSql & "   	   M_企業 "
	xSql = xSql & " WHERE 企業CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	'企業CD…Numeric(8, 0)
	
	apintKensaku = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xList, "afGetUpdDenpyoNo(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	
	'SQL実行
	Select Case apintKensaku
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
		Exit Function
	Case Else
		Set xParameterList = Nothing
		If Clng(xList(1,0)) < Clng(xList(2,0)) Then
			aplngDenpyoNum = Clng(xList(1,0)) + 1
		Else
			aplngDenpyoNum = Clng(xList(0,0))
		End If
	End Select
	
	afGetUpdDenpyoNo = true
end Function
%>

<%
Function afDenUpdateCheck()
'************************************************************************
'*  関数名　　: afDenUpdateCheck
'*  機能概要　: 伝票更新チェック
'*  引数　　　: 
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴  : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
	
	afDenUpdateCheck = false
	
	Dim xSql
	Dim xParameterList
	Dim xstrSysDate
	Dim xList()
	Dim xListCnt

	Set xParameterList = New ParameterList
	
	Select Case apintDispPhase
		'▼未出荷伝票一覧から遷移時
		Case CON_PHASE_MISYUKKA, CON_PHASE_ISAN_MI
			xSql = ""
			xSql = xSql & "SELECT"
			xSql = xSql & " 	  更新日付 "
			xSql = xSql & " 	, 出荷確定ﾌﾗｸﾞ "
			xSql = xSql & " FROM "
			xSql = xSql & "   	   S_入出荷予定伝票HF "
			xSql = xSql & " WHERE 企業CD = ? "
			Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	'企業CD…Numeric(8, 0)
			xSql = xSql & "  AND  企業伝票番号 = ? "
			Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)	'伝票番号…Numeric(8, 0)
			
			apintKensaku = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xList, "afDenUpdateCheck(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
			
			'SQL実行
			Select Case apintKensaku
			Case SQL_NG
				Set xParameterList = Nothing
				Exit Function
			Case SQL_DATA_NONE
				Set xParameterList = Nothing
				apstrComment = "<CENTER><TABLE>"
				apstrComment = apstrComment  + "<TR><TD class='forMessage' style='" + apCommentFontsize + "'>他の処理によりデータが変更されています。再度、やり直してください。</TD></TR>"
				apstrComment = apstrComment + "</TABLE></CENTER>"
				Call asSetErrComment()
				Exit Function
			Case Else
				Set xParameterList = Nothing
				If xList(1,0) = "1" Then
					apstrComment = "<CENTER><TABLE>"
					apstrComment = apstrComment  + "<TR><TD class='forMessage' style='" + apCommentFontsize + "'>他の処理により出荷確定されています。再度、やり直してください。</TD></TR>"
					apstrComment = apstrComment + "</TABLE></CENTER>"
					Call asSetErrComment()
					Exit Function
				ElseIf xList(0,0) <> apStrKoushinDate Then
					apstrComment = "<CENTER><TABLE>"
					apstrComment = apstrComment  + "<TR><TD class='forMessage' style='" + apCommentFontsize + "'>他の処理によりデータが変更されています。再度、やり直してください。</TD></TR>"
					apstrComment = apstrComment + "</TABLE></CENTER>"
					Call asSetErrComment()
					Exit Function
				End If
			End Select
	
        '▼出荷伝票一覧、買掛明細照合から遷移時
		Case CON_PHASE_NOMAL, CON_PHASE_URIKAGE, CON_PHASE_ISAN

			xSql = ""
			xSql = xSql & "SELECT"
			xSql = xSql & " 	  更新日付 "
			xSql = xSql & " FROM "
			xSql = xSql & "   	   S_売上伝票HF "
			xSql = xSql & " WHERE 企業CD = ? "
			Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	'企業CD…Numeric(8, 0)
			xSql = xSql & "  AND  企業伝票番号 = ? "
			Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)	'伝票番号…Numeric(8, 0)
			
			apintKensaku = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xList, "afDenUpdateCheck(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
			
			'SQL実行
			Select Case apintKensaku
			Case SQL_NG
				Set xParameterList = Nothing
				Exit Function
			Case SQL_DATA_NONE
				Set xParameterList = Nothing
				apstrComment = "<CENTER><TABLE>"
				apstrComment = apstrComment  + "<TR><TD class='forMessage' style='" + apCommentFontsize + "'>他の処理によりデータが変更されています。再度、やり直してください。</TD></TR>"
				apstrComment = apstrComment + "</TABLE></CENTER>"
				Call asSetErrComment()
				Exit Function
			Case Else
				Set xParameterList = Nothing
				If xList(0,0) <> apStrKoushinDate Then
					apstrComment = "<CENTER><TABLE>"
					apstrComment = apstrComment  + "<TR><TD class='forMessage' style='" + apCommentFontsize + "'>他の処理によりデータが変更されています。再度、やり直してください。</TD></TR>"
					apstrComment = apstrComment + "</TABLE></CENTER>"
					Call asSetErrComment()
					Exit Function
				End If
			End Select
		End Select
		
	afDenUpdateCheck = true
End Function
%>
<%
Function afDenNoTouroku()
'************************************************************************
'*  関数名　　: afDenNoTouroku
'*  機能概要　: 伝票番号登録(新規のみ)
'*  引数　　　: 
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴  : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
	afDenNoTouroku = false
	
	Dim xSql
	Dim xParameterList
	Dim xListCnt

	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " UPDATE "
	xSql = xSql & " 	  M_企業 "
	xSql = xSql & "    SET 仕入最終伝票番号 = ? "
	Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)	'伝票番号…Numeric(8, 0)
	xSql = xSql & " WHERE 企業CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	'企業CD…Numeric(8, 0)
	
	'SQL実行
	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afDenNoTouroku(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
		apintKensaku = SQL_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	afDenNoTouroku = true
end Function
%>

<%
Function afGetKenpinKbn()
'************************************************************************
'*  関数名　　: afGetKenpinKbn
'*  機能概要　: 検品区分取得
'*  引数　　　: 
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴  : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
	afGetKenpinKbn = false
	
	Dim xSql
	Dim xParameterList
	Dim xstrSysDate
	Dim xList()
	Dim xListCnt

	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 	  自動検品区分 "
	xSql = xSql & " FROM "
	xSql = xSql & "   	   M_店舗仕入先選択 "
	xSql = xSql & " WHERE 企業CD   = ? "
	xSql = xSql & "   AND 店舗CD   = ? "
	xSql = xSql & "   AND 仕入先CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	'企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpoCD, 4, 0)	'店舗CD:Numeric(4, 0)
	Call xParameterList.AddNumeric(aplngShiiresakiCD, 8, 0)	'仕入先CD…Numeric(8, 0)
	
	'SQL実行
	apintKensaku = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xList, "afGetKenpinKbn(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)

	Select Case apintKensaku
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
		Exit Function
	Case Else
		apKenpinKbn = xList(0, 0)
	End Select
	
	afGetKenpinKbn = true
end Function
%>


<%
Function afDenpyoInsert_Uriage()
'************************************************************************
'*  関数名　　: afDenpyoInsert_Uriage
'*  機能概要　: 伝票登録処理
'*  引数　　　: 
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴  : Rev 14. 3. 6 新規作成 by安田
'*            : Rev 16.5.27  No.16_007 ホンダ開発(#208)(CLng対応) by 藤本
'*            : Rev 18.6.13  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'************************************************************************
	afDenpyoInsert_Uriage = false
	
	Dim xSql
	Dim xParameterList
	Dim xListCnt
	Dim xRow

	Set xParameterList = New ParameterList
	
	'===============================================================
	'伝票明細部登録(S_売上伝票MF)
	'===============================================================
	for xRow=0 to 5
		xParameterList.Clear()
		If CLng(aparrTuikaFlg(xRow))=9 Then Exit For

		'売上伝票MF登録
		xSql = "INSERT INTO S_売上伝票MF ("
		xSql = xSql & " 企業CD"
		xSql = xSql & ",企業伝票番号"
		xSql = xSql & ",行番号"
		xSql = xSql & ",企業食材CD"
		xSql = xSql & ",業者食材CD"
		xSql = xSql & ",発注数量"
		xSql = xSql & ",出荷数量"
		xSql = xSql & ",売上数量"
		xSql = xSql & ",店舗売上単価"
		xSql = xSql & ",店舗売上金額"
		xSql = xSql & ",売上単価"
		xSql = xSql & ",売上金額"
		xSql = xSql & ",摘要CD"
		xSql = xSql & ",摘要文言"
		xSql = xSql & ",ﾕｰｻﾞID"
		xSql = xSql & ",更新日付)"
		'VALUE
		xSql = xSql & " VALUES ("
		xSql = xSql & "  ? "
		Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	            '企業CD…Numeric(8, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)        	'伝票番号…Numeric(8, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(aparrGyoNum(xRow), 2, 0)	        '行番号…Numeric(2, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddVarchar(aparrKigyoSyokuzaiCD(xRow), 13)	'企業食材CD…Varchar(13)
		xSql = xSql & ", ? "
		Call xParameterList.AddVarchar(aparrGyosyaSyokuzaiCD(xRow), 13)	'業者食材CD…Varchar(13)
		xSql = xSql & ", ? "
		'Call xParameterList.AddNumeric(aparrJuchuNum(xRow), 7, 3)	    '発注数量…Numeric(7, 3)
		Call xParameterList.AddMoney(aparrJuchuNum(xRow))	    		'発注数量…Money
		xSql = xSql & ", ? "
		'Call xParameterList.AddNumeric(aparrSyukkaNum(xRow), 7, 3)	    '出荷数量…Numeric(7, 3)
		Call xParameterList.AddMoney(aparrSyukkaNum(xRow))	    		'出荷数量…Money
		xSql = xSql & ", ? "
		'Call xParameterList.AddNumeric(aparrSyukkaNum(xRow), 7, 3)	    '売上数量…Numeric(7, 3)
		Call xParameterList.AddMoney(aparrSyukkaNum(xRow))	    		'売上数量…Money
		xSql = xSql & ", ? "
		'Call xParameterList.AddNumeric(aparrTenpoTanka(xRow), 7, 2)	'店舗売上単価…Numeric(7, 2)
		Call xParameterList.AddMoney(aparrTenpoTanka(xRow))	    		'店舗売上単価…Money
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(aparrTenpoKingaku(xRow), 8, 0)	'店舗売上金額…Numeric(8, 0)
		xSql = xSql & ", ? "
		'Call xParameterList.AddNumeric(aparrTanka(xRow), 7, 2)	        '売上単価…Numeric(7, 2)
		Call xParameterList.AddMoney(aparrTanka(xRow))	        		'売上単価…Money
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(aparrKingaku(xRow), 8, 0)	    '売上金額…Numeric(8, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(aparrTekiyoCD(xRow), 4, 0)	    '摘要CD…Numeric(4, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddVarchar(aparrTekiyoMongon(xRow), 60)	    '摘要文言…VarChar(60)
		xSql = xSql & ", ? "
		Call xParameterList.AddVarChar(apstrLogonUserId, 8)	            'ユーザID…VarChar(8)
		xSql = xSql & ", ? )"
		Call xParameterList.AddVarchar(apstrSystemDate, 19)	             '更新日付…VarChar(19)
		
		'アクションログ出力
		Call  csPutActionLog_Param("action_asp", "登録", xSql, xParameterList, apstrLogName, "S", aplngKigyoCD)
		
		'SQL実行
		If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afDenpyoInsert_Uriage(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
			apintKensaku = SQL_NG
			Set xParameterList = Nothing
			Exit Function
		End If
	Next
	
	'===============================================================
	'伝票ヘッダー部登録(S_売上伝票HF)
	'===============================================================
	xParameterList.Clear()

	xSql = "INSERT INTO "
	xSql = xSql & " S_売上伝票HF ("
	xSql = xSql & " 			 企業CD"
	xSql = xSql & "				,企業伝票番号"
	xSql = xSql & "				,元企業伝票番号"
	xSql = xSql & "				,仕入先企業伝票番号"
	xSql = xSql & "				,店舗CD"
	xSql = xSql & "				,部門CD"
	xSql = xSql & "				,仕入先CD"
	xSql = xSql & "				,仕入先営業所CD"
	xSql = xSql & "				,科目CD"
	xSql = xSql & "				,発注日"
	xSql = xSql & "				,出荷日"
	xSql = xSql & "				,売上日"
	xSql = xSql & "				,検品区分"
	xSql = xSql & "				,伝票区分"
	xSql = xSql & "				,支払区分"
	xSql = xSql & "				,店舗伝票合計金額"
	xSql = xSql & "				,店舗伝票外税対象金額"
	xSql = xSql & "				,店舗伝票外税消費税金額"
	xSql = xSql & "				,伝票合計金額"
	xSql = xSql & "				,伝票外税対象金額"
	xSql = xSql & "				,伝票外税消費税金額"
	xSql = xSql & "				,確定日時"
	xSql = xSql & "				,伝票発行区分"
	xSql = xSql & "				,更新ﾌﾗｸﾞ"
	xSql = xSql & "				,備考"
	xSql = xSql & "				,摘要設定"
	xSql = xSql & "				,ﾕｰｻﾞID"
	xSql = xSql & "				,更新日付)"
	'未出荷一覧から遷移
	if apintDispPhase = CON_PHASE_MISYUKKA Or apintDispPhase =  CON_PHASE_ISAN_MI then
		xSql = xSql & " SELECT "
		xSql = xSql & " S_入出荷予定伝票HF.企業CD"
		xSql = xSql & ",S_入出荷予定伝票HF.企業伝票番号"
		xSql = xSql & ",S_入出荷予定伝票HF.元企業伝票番号"
		xSql = xSql & ",S_入出荷予定伝票HF.仕入先伝票番号"
		xSql = xSql & ",S_入出荷予定伝票HF.店舗CD"
		xSql = xSql & ",S_入出荷予定伝票HF.部門CD"
		xSql = xSql & ",S_入出荷予定伝票HF.仕入先CD"
		xSql = xSql & ",S_入出荷予定伝票HF.仕入先営業所CD"
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(apintKamokuCD, 8, 0)	'科目CD…Numeric(8, 0)
		xSql = xSql & ",S_入出荷予定伝票HF.発注日"
		xSql = xSql & ",S_入出荷予定伝票HF.仕入日"
		xSql = xSql & ", ? "
		Call xParameterList.AddVarchar(apstrUriageDay, 10)	'売上日…Varchar(10, 0)
		xSql = xSql & ",S_入出荷予定伝票HF.検品区分"
		xSql = xSql & ",S_入出荷予定伝票HF.伝票区分"
		xSql = xSql & ",S_入出荷予定伝票HF.支払区分"
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(aplngTenDenGoukeiMoney, 8, 0)	 '店舗伝票合計金額…Numeric(8, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(aplngTenZeiTaisyoMoney, 8, 0)	 '店舗伝票外税対象金額…Numeric(8, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(apStrTenpoSotozeiSyouhizei, 8, 0) '店舗伝票消費税金額…Numeric(8, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(aplngDenGoukeiMoney, 8, 0)		 '伝票合計金額…Numeric(8, 0) = 税抜
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(aplngZeiTaisyoMoney, 8, 0)		 '伝票外税対象金額…Numeric(8, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(apStrSotozeiSyouhizei, 8, 0)		 '伝票外税消費税金額…Numeric(8, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddVarchar(apstrSystemDate, 19)				 '確定日時…VarChar(19)
		xSql = xSql & ",CASE WHEN S_入出荷予定伝票HF.更新ﾌﾗｸﾞ=9 THEN 1 ELSE S_入出荷予定伝票HF.伝票発行区分 END"
		xSql = xSql & ",S_入出荷予定伝票HF.更新ﾌﾗｸﾞ"
		xSql = xSql & ", ? "
		Call xParameterList.AddVarChar(apstrBiko, 100)	    			 '備考…VarChar(100)
		xSql = xSql & ",S_入出荷予定伝票HF.摘要設定"
		xSql = xSql & ", ? "
		Call xParameterList.AddVarChar(apstrLogonUserId, 8)				 'ユーザID…VarChar(8)
		xSql = xSql & ", ? "
		Call xParameterList.AddVarchar(apstrSystemDate, 19)				 '更新日付…VarChar(19)
		
		xSql = xSql & " FROM S_入出荷予定伝票HF"
		xSql = xSql & " WHERE 企業CD= ? "
		Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	    		 '企業CD…Numeric(8, 0)
		xSql = xSql &   " AND 企業伝票番号= ? "
		Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)			 '伝票番号…Numeric(8, 0)
	'	if agstrKoushinbi<>"" then
	'		xSql = xSql &   " AND 更新日付='" & agstrKoushinbi & "'"
	'	end if
	'新規登録時
	else
		xSql = xSql & " VALUES ("
		xSql = xSql & "	  ? "
		Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	         '企業CD…Numeric(8, 0)
		xSql = xSql & "	, ? "
		Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)	     '伝票番号…Numeric(8, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(aplngMotoDenNum, 8, 0)	     '企業伝票元番号…Numeric(8, 0)
		xSql = xSql & ",0"
		xSql = xSql & "	, ? " 
		Call xParameterList.AddNumeric(apintTenpoCD, 4, 0)   	     '店舗CD:Numeric(4, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(apintBumonCD, 4, 0)	         '部門CD:Numeric(4, 0)
		xSql = xSql & "	, ? "
		Call xParameterList.AddNumeric(aplngShiiresakiCD, 8, 0)	     '仕入先CD…Numeric(8, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(aplngShiireEigyouCD, 8, 0)	 '仕入先営業所CD…Numeric(8, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(apintKamokuCD, 8, 0)	         '科目CD…Numeric(8, 0)
		xSql = xSql & " , ''"				                         '発注日
		xSql = xSql & "	, ? "
		Call xParameterList.AddVarchar(apstrNouhinDate, 10)	         '納品（出荷）日…Varchar(10, 0)
		xSql = xSql & "	, ? "
		Call xParameterList.AddVarchar(apstrUriageDay, 10)      	 '売上日…Varchar(10, 0)
		xSql = xSql & "	, ? "
		Call xParameterList.AddNumeric(apKenpinKbn, 1, 0)	         '検品区分…Numeric(1, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(apintDenKbn, 8, 0)	         '伝票区分…Numeric(1, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(apintShiharaiKbn, 8, 0)	     '支払区分…Numeric(1, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(aplngTenDenGoukeiMoney, 8, 0) '店舗伝票合計金額…Numeric(8, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(aplngTenZeiTaisyoMoney, 8, 0) '店舗伝票外税対象金額…Numeric(8, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(apStrTenpoSotozeiSyouhizei , 8, 0)	'店舗伝票消費税金額…Numeric(8, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(aplngDenGoukeiMoney, 8, 0)	 '伝票合計金額…Numeric(8, 0)=税抜
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(aplngZeiTaisyoMoney, 8, 0)	 '伝票外税対象金額…Numeric(8, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(apStrSotozeiSyouhizei, 8, 0)	 '伝票外税消費税金額…Numeric(8, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddVarchar(apstrSystemDate, 19)	         '確定日時…VarChar(19)
		xSql = xSql & ",0" 
		xSql = xSql & ",0" 
		xSql = xSql & ", ? "
		Call xParameterList.AddVarChar(apstrBiko, 100)	             '備考…VarChar(100)
		xSql = xSql & ",0"'摘要設定
		xSql = xSql & "	, ? "
		Call xParameterList.AddVarChar(apstrLogonUserId, 8)	         'ユーザID…VarChar(8)
		xSql = xSql & "	, ? )"
		Call xParameterList.AddVarchar(apstrSystemDate, 19)	         '更新日付…VarChar(19)
	end if
	
	'アクションログ出力
	Call  csPutActionLog_Param("action_asp", "登録", xSql, xParameterList, apstrLogName, "S", aplngKigyoCD)
	
	'SQL実行
	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afDenpyoInsert_Uriage(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
		apintKensaku = SQL_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	'===============================================================
	' S_売上伝票ｻﾌﾞHF登録
	'===============================================================
	xParameterList.Clear()

	'売上伝票ｻﾌﾞHF登録
	xSql = "INSERT INTO "
	xSql = xSql & " S_売上伝票ｻﾌﾞHF ("
	xSql = xSql & " 	 企業CD"
	xSql = xSql & "		,企業伝票番号"
	xSql = xSql & "		,配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "		,消費税率"
	xSql = xSql & "		,ﾋﾟｯｷﾝｸﾞ日"
	xSql = xSql & "		,伝票内税消費税金額"
	xSql = xSql & "		,店舗伝票内税消費税金額"
	xSql = xSql & "		,ﾕｰｻﾞID"
	xSql = xSql & "		,更新日付)"
	xSql = xSql & " VALUES ("
	xSql = xSql & " ? "
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	        '企業CD…Numeric(8, 0)
	xSql = xSql & ", ? "
	Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)	    '伝票番号…Numeric(8, 0)
	xSql = xSql & ", ? "
	Call xParameterList.AddNumeric(apintHaisouPatternCD, 8, 0)	'配送ﾊﾟﾀｰﾝ…Numeric(8, 0)
	xSql = xSql & ",  ? "
	Call xParameterList.AddNumeric(apintSetSyouhizei, 2, 0)	    '消費税率…Numeric(2, 0)
	xSql = xSql & ", ? "
	Call xParameterList.AddVarChar(apstrPikkingDay, 10)	        'ﾋﾟｯｷﾝｸﾞ日…VarChar(10)
	xSql = xSql & ", ? "
	Call xParameterList.AddNumeric(aplngUtiSyouhizei, 8, 0)	    '伝票内税消費税金額…Numeric(8, 0)
	xSql = xSql & ", ? "
	Call xParameterList.AddNumeric(aplngTenUtiSyouhizei, 8, 0)	'店舗伝票内税消費税金額…Numeric(8, 0)
	xSql = xSql & ", ? "
	Call xParameterList.AddVarChar(apstrLogonUserId, 8)	        'ユーザID…VarChar(8)
	xSql = xSql & ", ? )"
	Call xParameterList.AddVarchar(apstrSystemDate, 19)	        '更新日付…VarChar(19)
	
	'アクションログ出力
	Call  csPutActionLog_Param("action_asp", "登録", xSql, xParameterList, apstrLogName, "S", aplngKigyoCD)
	
	'SQL実行
	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afDenpyoInsert_Uriage(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
		apintKensaku = SQL_NG
		Set xParameterList = Nothing
		Exit Function
	End If

	'===============================================================
	'伝票明細部登録(S_売上伝票ｻﾌﾞMF)
    '<<ソフメリ対象企業または使用日利用企業または小分け入力利用企業の限定登録の限定登録>>
	'===============================================================
    If apintSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST OR apintUsingDateFlg <> P_CON_FLG_USINGDATE_NO_USE OR _
                                                    apintKowakeNyuryokuRiyouFlg <> P_CON_KOWAKE_NYURYOKU_RIYOU_KUBUN_NOTUSE Then
	    for xRow=0 to 5
		    xParameterList.Clear()
		    If CLng(aparrTuikaFlg(xRow))=9 Then Exit For

		    '売上伝票ｻﾌﾞMF登録
            xSql = "INSERT INTO [S_売上伝票ｻﾌﾞMF] ( "
            xSql = xSql & "  [企業CD] "
            xSql = xSql & "  , [企業伝票番号] "
            xSql = xSql & "  , [行番号] "
            xSql = xSql & "  , [発注書兼納品書番号] "
            xSql = xSql & "  , [実施日] "
            xSql = xSql & "  , [食種名] "
            xSql = xSql & "  , [提供時間CD] "
            xSql = xSql & "  , [料理名] "
            xSql = xSql & "  , [発注者] "
            xSql = xSql & "  , [責任者] "
            xSql = xSql & "  , [小分け行番号] "
            xSql = xSql & "  , [ﾕｰｻﾞID] "
            xSql = xSql & "  , [更新日付] "
            xSql = xSql & ") "
		    'VALUE
		    xSql = xSql & " VALUES ("
		    xSql = xSql & "  ? "
		    Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	            '企業CD…Numeric(8, 0)
		    xSql = xSql & ", ? "
		    Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)        	'伝票番号…Numeric(8, 0)
		    xSql = xSql & ", ? "
		    Call xParameterList.AddNumeric(aparrGyoNum(xRow), 2, 0)	        '行番号…Numeric(2, 0)
		    xSql = xSql & ", ? "
		    Call xParameterList.AddNumeric(aplngHacchushoKenNohinshoNum, 12, 0) '発注書兼納品書No…Numeric(12, 0)		    
            If apintSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Then
                xSql = xSql & ", ? "
		        Call xParameterList.AddVarchar(aparrJisshiDate(xRow), 10)	    '実施日…Varchar(10)   
		        xSql = xSql & ", ? "
		        Call xParameterList.AddVarchar(aparrShokusyuName(xRow), 30)	    '食種名…Varchar(30)
		        xSql = xSql & ", ? "
		        Call xParameterList.AddNumeric(aparrTeikyoTimeCode(xRow), 8, 0)	'提供時間CD…Numeric(8, 0)
		        xSql = xSql & ", ? "
		        Call xParameterList.AddVarchar(aparrRyoriName(xRow), 60)	    '料理名…Varchar(60)  
		        xSql = xSql & ", ? "
		        Call xParameterList.AddVarchar(aparrHattyuSha(xRow), 40)	    '発注者…Varchar(60)  
		        xSql = xSql & ", ? "
		        Call xParameterList.AddVarchar(aparrSekininSha(xRow), 40)	    '責任者…Varchar(60)                             
            Else
                xSql = xSql & ", ? "
                Call xParameterList.AddVarchar(apstrUsingDay, 10)	
    		    xSql = xSql & ", ? "
    		    Call xParameterList.AddVarchar("", 30)	    
	    	    xSql = xSql & ", ? "
		        Call xParameterList.AddNumeric(0, 8, 0)	
		        xSql = xSql & ", ? "
		        Call xParameterList.AddVarchar("", 60)	    
    		    xSql = xSql & ", ? "
		        Call xParameterList.AddVarchar("", 40)	    
    		    xSql = xSql & ", ? "
		        Call xParameterList.AddVarchar("", 40)	    
            End if
    		xSql = xSql & ", ? "
            Call xParameterList.AddNumeric(aparrKowakeRecNumList(xRow), 2, 0)	        '小分け行番号…Numeric(2, 0)
		    xSql = xSql & ", ? "
		    Call xParameterList.AddVarChar(apstrLogonUserId, 8)	            'ユーザID…VarChar(8)
		    xSql = xSql & ", ? )"
		    Call xParameterList.AddVarchar(apstrSystemDate, 19)	             '更新日付…VarChar(19)
		
		    'アクションログ出力
		    Call  csPutActionLog_Param("action_asp", "登録", xSql, xParameterList, apstrLogName, "S", aplngKigyoCD)
		
		    'SQL実行
		    If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afDenpyoInsert_Uriage(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
			    apintKensaku = SQL_NG
			    Set xParameterList = Nothing
			    Exit Function
		    End If
	    Next
	End If

	afDenpyoInsert_Uriage = true
end Function
%>

<%
Function afDenpyoInsert_Nyusyukka()
'************************************************************************
'*  関数名　　: afDenpyoInsert_Nyusyukka
'*  機能概要　: 伝票登録処理
'*  引数　　　: 
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴  : Rev 14. 3. 6 新規作成 by安田
'*            : Rev 14.10. 1 マスタ単価自動反映区分不具合対応 by安田
'*            : Rev 16.5.27  No.16_007 ホンダ開発(#208)(CLng対応) by 藤本
'************************************************************************
	afDenpyoInsert_Nyusyukka = false
	
	Dim xSql
	Dim xParameterList
	Dim xListCnt
	Dim xMeisaiListCnt
	Dim xRow

	Set xParameterList = New ParameterList
	
	'===============================================================
	' S_入出荷予定伝票MF登録
	'===============================================================
	xMeisaiListCnt = 0
	for xRow=0 to 5
		xParameterList.Clear()
		If CLng(aparrTuikaFlg(xRow))=9 Then Exit For

		xSql = "INSERT INTO S_入出荷予定伝票MF ("
		xSql = xSql & " 企業CD"
		xSql = xSql & ",企業伝票番号"
		xSql = xSql & ",行番号"
		xSql = xSql & ",企業食材CD"
		xSql = xSql & ",業者食材CD"
		xSql = xSql & ",発注数量"
		xSql = xSql & ",出荷数量"
		xSql = xSql & ",仕入数量"
		xSql = xSql & ",店舗仕入単価"
		xSql = xSql & ",店舗仕入金額"
		xSql = xSql & ",仕入単価"
		xSql = xSql & ",仕入金額"
	'	xSql = xSql & ",摘要CD"
	'	xSql = xSql & ",摘要文言"
		xSql = xSql & ",ﾕｰｻﾞID"
		xSql = xSql & ",更新日付)"
		'VALUE
		xSql = xSql & " VALUES ("
		xSql = xSql & "  ? "
		Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	            '企業CD…Numeric(8, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)	        '伝票番号…Numeric(8, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(aparrGyoNum(xRow), 2, 0)	        '行番号…Numeric(2, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddVarchar(aparrKigyoSyokuzaiCD(xRow), 13)	'企業食材CD…Varchar(13)
		xSql = xSql & ", ? "
		Call xParameterList.AddVarchar(aparrGyosyaSyokuzaiCD(xRow), 13)	'業者食材CD…Varchar(13)
		xSql = xSql & ", 0 "											'発注数量…Numeric(7, 3)
		xSql = xSql & ", ? "
		'Call xParameterList.AddNumeric(aparrSyukkaNum(xRow), 7, 3)	     '出荷数量…Numeric(7, 3)
		Call xParameterList.AddMoney(aparrSyukkaNum(xRow))			     '出荷数量…Money
		xSql = xSql & ", ? "
	'	Call xParameterList.AddNumeric(aparrsyukkanum(xRow), 7, 3)       '仕入数量…Numeric(7, 3)
		Call xParameterList.AddMoney(aparrsyukkanum(xRow))			     '仕入数量…Money
		xSql = xSql & ", ? "
		'Call xParameterList.AddNumeric(aparrTenpoTanka(xRow), 8, 0)	 '店舗仕入単価…Numeric(7, 2)
		Call xParameterList.AddMoney(aparrMasterTenpoTanka(xRow))	      '店舗仕入単価…Money
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(aparrMasterTenpoKingaku(xRow), 8, 0)	 '店舗仕入金額…Numeric(8, 0)
		xSql = xSql & ", ? "
		'Call xParameterList.AddNumeric(aparrTanka(xRow), 8, 0)			  '仕入単価…Numeric(7, 2)
		Call xParameterList.AddMoney(aparrMasterTanka(xRow))	          '仕入単価…Money
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(aparrMasterKingaku(xRow), 8, 0)	  '仕入金額…Numeric(8, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddVarChar(apstrLogonUserId, 8)	'ユーザID…VarChar(8)
		xSql = xSql & ", ? )"
		Call xParameterList.AddVarchar(apstrSystemDate, 19)	'更新日付…VarChar(19)
		
		'アクションログ出力
		Call  csPutActionLog_Param("action_asp", "登録", xSql, xParameterList, apstrLogName, "S", aplngKigyoCD)
		
		'SQL実行
		If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afDenpyoInsert_Nyusyukka(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
			apintKensaku = SQL_NG
			Set xParameterList = Nothing
			Exit Function
		End If
		
		xMeisaiListCnt = xMeisaiListCnt + 1
	Next
	
	
	'===============================================================
	' S_入出荷予定伝票HF
	'===============================================================
	xParameterList.Clear()

	xSql = "INSERT INTO "
	xSql = xSql & " S_入出荷予定伝票HF ("
	xSql = xSql & " 			 企業CD"
	xSql = xSql & "				,企業伝票番号"
	xSql = xSql & "				,元企業伝票番号"
	xSql = xSql & "				,仕入先伝票番号"
	xSql = xSql & "				,店舗CD"
	xSql = xSql & "				,部門CD"
	xSql = xSql & "				,仕入先CD"
	xSql = xSql & "				,仕入先営業所CD"
	xSql = xSql & "				,科目CD"
	xSql = xSql & "				,発注日"
	xSql = xSql & "				,仕入日"
	xSql = xSql & "				,精算仕入日"
	xSql = xSql & "				,検品区分"
	xSql = xSql & "				,伝票区分"
	xSql = xSql & "				,支払区分"
	xSql = xSql & "				,出荷確定ﾌﾗｸﾞ"  '←売上伝票になし
	xSql = xSql & "				,出荷修正ﾌﾗｸﾞ"	'←
	xSql = xSql & "				,明細件数"		'←
	xSql = xSql & "				,検品ﾌﾗｸﾞ"		'←
	xSql = xSql & "				,店舗伝票合計金額"
	xSql = xSql & "				,店舗伝票外税対象金額"
	xSql = xSql & "				,店舗伝票外税消費税金額"
	xSql = xSql & "				,伝票合計金額"
	xSql = xSql & "				,伝票外税対象金額"
	xSql = xSql & "				,伝票外税消費税金額"
	xSql = xSql & "				,検品日時"
	xSql = xSql & "				,伝票発行区分"
	xSql = xSql & "				,更新ﾌﾗｸﾞ"
	xSql = xSql & "				,ﾕｰｻﾞID"
	xSql = xSql & "				,更新日付)"

		xSql = xSql & " VALUES ("
		xSql = xSql & "	  ? "
		Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	        '企業CD…Numeric(8, 0)
		xSql = xSql & "	, ? "
		Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)	    '伝票番号…Numeric(8, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(aplngMotoDenNum, 8, 0)	    '企業伝票元番号…Numeric(8, 0)
		xSql = xSql & ",0"
		xSql = xSql & "	, ? " 
		Call xParameterList.AddNumeric(apintTenpoCD, 4, 0)	        '店舗CD:Numeric(4, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(apintBumonCD, 4, 0)	        '部門CD:Numeric(4, 0)
		xSql = xSql & "	, ? "
		Call xParameterList.AddNumeric(aplngShiiresakiCD, 8, 0)	    '仕入先CD…Numeric(8, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(aplngShiireEigyouCD, 8, 0)	'仕入先営業所CD…Numeric(8, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(apintKamokuCD, 8, 0)	        '科目CD…Numeric(8, 0)
		xSql = xSql & " , ''"				                        '発注日
		xSql = xSql & "	, ? "
		Call xParameterList.AddVarchar(apstrNouhinDate, 10)	        '納品（出荷）日…Varchar(10, 0)
		xSql = xSql & "	, ? "
		Call xParameterList.AddVarchar(apstrUriageDay, 10)	        '売上日…Varchar(10, 0)
		xSql = xSql & "	, ? "
		Call xParameterList.AddNumeric(apKenpinKbn, 1, 0)	        '検品区分…Numeric(1, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(apintDenKbn, 1, 0)	        '伝票区分…Numeric(1, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(apintShiharaiKbn, 1, 0)	    '支払区分…Numeric(1, 0)
		xSql = xSql & ",1" 	                             	        '出荷確定ﾌﾗｸﾞ
		xSql = xSql & ",1" 		                                    '出荷修正ﾌﾗｸﾞ
		xSql = xSql & ", ? " 		
		Call xParameterList.AddNumeric(xMeisaiListCnt, 1, 0)	    '明細件数…Numeric(1, 0)
		xSql = xSql & ",0" 	                                   	    '検品ﾌﾗｸﾞ
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(aplngTenDenGoukeiMoney_Nyusyuka, 8, 0)'店舗伝票合計金額…Numeric(8, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(aplngTenZeiTaisyoMoney_Nyusyuka, 8, 0)'店舗伝票外税対象金額…Numeric(8, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(apStrTenpoSotozeiSyouhizei_Nyusyuka , 8, 0)	'店舗伝票消費税金額…Numeric(8, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(aplngDenGoukeiMoney_Nyusyuka, 8, 0)	'伝票合計金額…Numeric(8, 0)=税抜
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(aplngZeiTaisyoMoney_Nyusyuka, 8, 0)	'伝票外税対象金額…Numeric(8, 0)
		xSql = xSql & ", ? "
		Call xParameterList.AddNumeric(apStrSotozeiSyouhizei_Nyusyuka, 8, 0)	'伝票外税消費税金額…Numeric(8, 0)
		xSql = xSql & ",''"
		xSql = xSql & ",0" 
		xSql = xSql & ",0" 
		xSql = xSql & "	, ? "
		Call xParameterList.AddVarChar(apstrLogonUserId, 8)	         'ユーザID…VarChar(8)
		xSql = xSql & "	, ? )"
		Call xParameterList.AddVarchar(apstrSystemDate, 19)	         '更新日付…VarChar(19)
	
	'アクションログ出力
	Call  csPutActionLog_Param("action_asp", "登録", xSql, xParameterList, apstrLogName, "S", aplngKigyoCD)
	
	'SQL実行
	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afDenpyoInsert_Nyusyukka(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
		apintKensaku = SQL_NG
		Set xParameterList = Nothing
		Exit Function
	End If

	'===============================================================
	' S_入出荷予定伝票ｻﾌﾞMF登録
    '<<ソフメリ対象企業または使用日利用または小分け入力利用企業の限定登録>>
	'===============================================================    
    If apintSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST OR apintUsingDateFlg <> P_CON_FLG_USINGDATE_NO_USE OR _
                                                    apintKowakeNyuryokuRiyouFlg <> P_CON_KOWAKE_NYURYOKU_RIYOU_KUBUN_NOTUSE Then
	    xMeisaiListCnt = 0
	    for xRow=0 to 5
		    xParameterList.Clear()
		    If CLng(aparrTuikaFlg(xRow))=9 Then Exit For

            xSql = "INSERT INTO [S_入出荷予定伝票ｻﾌﾞMF] ( "
            xSql = xSql & "  [企業CD] "
            xSql = xSql & "  , [企業伝票番号] "
            xSql = xSql & "  , [行番号] "
            xSql = xSql & "  , [実施日] "
            xSql = xSql & "  , [食種名] "
            xSql = xSql & "  , [提供時間CD] "
            xSql = xSql & "  , [料理名] "
            xSql = xSql & "  , [ﾕｰｻﾞID] "
            xSql = xSql & "  , [更新日付] "
            xSql = xSql & ") "
		    'VALUE
		    xSql = xSql & " VALUES ("
		    xSql = xSql & "  ? "
		    Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	            '企業CD…Numeric(8, 0)
		    xSql = xSql & ", ? "
		    Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)	        '伝票番号…Numeric(8, 0)
		    xSql = xSql & ", ? "
		    Call xParameterList.AddNumeric(aparrGyoNum(xRow), 2, 0)	        '行番号…Numeric(2, 0)		    
            If apintSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Then
                xSql = xSql & ", ? "
		        Call xParameterList.AddVarchar(aparrJisshiDate(xRow), 10)	    '実施日…Varchar(10)    
    		    xSql = xSql & ", ? "
	    	    Call xParameterList.AddVarchar(aparrShokusyuName(xRow), 30)	    '食種名…Varchar(30)
	    	    xSql = xSql & ", ? "
		        Call xParameterList.AddNumeric(aparrTeikyoTimeCode(xRow), 8, 0)	'提供時間CD…Numeric(8, 0)
		        xSql = xSql & ", ? "
		        Call xParameterList.AddVarchar(aparrRyoriName(xRow), 60)	    '料理名…Varchar(60)            
            Else
                xSql = xSql & ", ? "
                Call xParameterList.AddVarchar(apstrUsingDay, 10)	
    		    xSql = xSql & ", ? "
	    	    Call xParameterList.AddVarchar("", 30)	    
	    	    xSql = xSql & ", ? "
		        Call xParameterList.AddNumeric(0, 8, 0)	
		        xSql = xSql & ", ? "
		        Call xParameterList.AddVarchar("", 60)	    
            End if
		    xSql = xSql & ", ? "
		    Call xParameterList.AddVarChar(apstrLogonUserId, 8)	'ユーザID…VarChar(8)
		    xSql = xSql & ", ? )"
		    Call xParameterList.AddVarchar(apstrSystemDate, 19)	'更新日付…VarChar(19)
		
		    'アクションログ出力
		    Call  csPutActionLog_Param("action_asp", "登録", xSql, xParameterList, apstrLogName, "S", aplngKigyoCD)
		
		    'SQL実行
		    If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afDenpyoInsert_Nyusyukka(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
			    apintKensaku = SQL_NG
			    Set xParameterList = Nothing
			    Exit Function
		    End If
		
		    xMeisaiListCnt = xMeisaiListCnt + 1
	    Next
	End If

	'===============================================================
	' S_入出荷予定伝票ｻﾌﾞHF登録
	'===============================================================
	xParameterList.Clear()

	'入出荷予定伝票ｻﾌﾞHF登録
	xSql = "INSERT INTO "
	xSql = xSql & " S_入出荷予定伝票ｻﾌﾞHF ("
	xSql = xSql & " 	 企業CD"
	xSql = xSql & "		,企業伝票番号"
	xSql = xSql & "		,配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "		,消費税率"
	xSql = xSql & "		,ﾋﾟｯｷﾝｸﾞ日"
	xSql = xSql & "		,伝票内税消費税金額"
	xSql = xSql & "		,店舗伝票内税消費税金額"
	xSql = xSql & "		,ﾕｰｻﾞID"
	xSql = xSql & "		,更新日付)"
	xSql = xSql & " VALUES ("
	xSql = xSql & " ? "
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	          '企業CD…Numeric(8, 0)
	xSql = xSql & ", ? "
	Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)	      '伝票番号…Numeric(8, 0)
	xSql = xSql & ", ? "
	Call xParameterList.AddNumeric(apintHaisouPatternCD, 8, 0)	  '配送ﾊﾟﾀｰﾝ…Numeric(8, 0)
	xSql = xSql & ",  ? "
	Call xParameterList.AddNumeric(apintSetSyouhizei, 2, 0)	      '消費税率…Numeric(2, 0)
	xSql = xSql & ", ? "
	Call xParameterList.AddVarChar(apstrPikkingDay, 10)	          'ﾋﾟｯｷﾝｸﾞ日…VarChar(10)
	xSql = xSql & ", ? "
	Call xParameterList.AddNumeric(aplngUtiSyouhizei_Nyusyuka, 8, 0) 	  '伝票内税消費税金額…Numeric(8, 0)
	xSql = xSql & ", ? "
	Call xParameterList.AddNumeric(aplngTenUtiSyouhizei_Nyusyuka, 8, 0)	  '店舗伝票内税消費税金額…Numeric(8, 0)
	xSql = xSql & ", ? "
	Call xParameterList.AddVarChar(apstrLogonUserId, 8)	          'ユーザID…VarChar(8)
	xSql = xSql & ", ? )"
	Call xParameterList.AddVarchar(apstrSystemDate, 19)	          '更新日付…VarChar(19)
	
	'アクションログ出力
	Call  csPutActionLog_Param("action_asp", "登録", xSql, xParameterList, apstrLogName, "S", aplngKigyoCD)
	
	'SQL実行
	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afDenpyoInsert_Nyusyukka(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
		apintKensaku = SQL_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	afDenpyoInsert_Nyusyukka = true
end Function
%>


<%
Function afDenpyoUpdate_Uriage()
'************************************************************************
'*  関数名　　: afDenpyoUpdate_Uriage
'*  機能概要　: 伝票登録処理
'*  引数　　　: 
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴  : Rev 14. 3. 6 新規作成 by安田
'*            : Rev 16.5.27  No.16_007 ホンダ開発(#208)(CLng対応) by 藤本
'*            : Rev 18.6.13  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'************************************************************************
	afDenpyoUpdate_Uriage = false
	
	Dim xSql
	Dim xParameterList
	Dim xListCnt
    Dim xList()
	Dim xRow

	Set xParameterList = New ParameterList
	
    '===============================================================
	' 入出荷予定伝票の存在チェック
	'===============================================================

	xSql = "SELECT"
	xSql = xSql & " HF.企業CD "
	xSql = xSql & ",ISNULL(SMF.企業CD, 0) "
	xSql = xSql & "FROM "
	xSql = xSql & " S_売上伝票HF HF"
    xSql = xSql & " LEFT JOIN S_売上伝票ｻﾌﾞMF SMF"
    xSql = xSql & " ON HF.企業CD = SMF.企業CD "
    xSql = xSql & " AND HF.企業伝票番号 = SMF.企業伝票番号 "
	xSql = xSql & "WHERE HF.企業CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	'企業CD…Numeric(8, 0)
	xSql = xSql & "  AND HF.企業伝票番号 = ? "
	Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)	'伝票番号…Numeric(8, 0)
			
	apintKensaku = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xList, "afDenUpdateCheck(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
    	           
    Select Case apintKensaku
        Case SQL_NG
            Set xParameterList = Nothing
            Exit Function
        Case SQL_DATA_NONE
            Set xParameterList = Nothing
            afDenpyoUpdate_Uriage = true
            Exit Function
        Case SQL_SUCCESS            
    End Select

    '===============================================================
	'伝票明細部更新(S_売上伝票ｻﾌﾞMF)
    '<<使用日利用企業または小分け入力利用企業の限定登録>>
	'===============================================================
    xParameterList.Clear()
    If apintUsingDateFlg <> P_CON_FLG_USINGDATE_NO_USE or _ 
            apintKowakeNyuryokuRiyouFlg <> P_CON_KOWAKE_NYURYOKU_RIYOU_KUBUN_NOTUSE Then
        
            If CLng(xList(1,0)) <> 0 Then
                xSql = "UPDATE "
		        xSql = xSql & " S_売上伝票ｻﾌﾞMF "
		        xSql = xSql & " SET "
                xSql = xSql & "		実施日 = ? "
	            Call xParameterList.AddVarchar(apstrUsingDay, 10)	           		 '実施日…Varchar(10)  
    	        xSql = xSql & "		,ﾕｰｻﾞID = ? "
	            Call xParameterList.AddVarChar(apstrLogonUserId, 8)	        		 'ユーザID…VarChar(8)
	            xSql = xSql & "		,更新日付 = ? "
	            Call xParameterList.AddVarchar(apstrSystemDate, 19)	        		 '更新日付…VarChar(19)
	            xSql = xSql & "	WHERE 企業CD = ? "
	            Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	        		 '企業CD…Numeric(8, 0)
	            xSql = xSql & "	AND   企業伝票番号 = ? "
	            Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)	    		 '伝票番号…Numeric(8, 0)

		        'アクションログ出力
		        Call  csPutActionLog_Param("action_asp", "登録", xSql, xParameterList, apstrLogName, "S", aplngKigyoCD)
		
		        'SQL実行
		        If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afDenpyoInsert_Uriage(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
			        apintKensaku = SQL_NG
			        Set xParameterList = Nothing
			        Exit Function
                End If
            Else
        	    for xRow=0 to 5
		            xParameterList.Clear()
		            If CLng(aparrTuikaFlg(xRow))=9 Then Exit For

		            '売上伝票ｻﾌﾞMF登録
                    xSql = "INSERT INTO [S_売上伝票ｻﾌﾞMF] ( "
                    xSql = xSql & "  [企業CD] "
                    xSql = xSql & "  , [企業伝票番号] "
                    xSql = xSql & "  , [行番号] "
                    xSql = xSql & "  , [発注書兼納品書番号] "
                    xSql = xSql & "  , [実施日] "
                    xSql = xSql & "  , [食種名] "
                    xSql = xSql & "  , [提供時間CD] "
                    xSql = xSql & "  , [料理名] "
                    xSql = xSql & "  , [発注者] "
                    xSql = xSql & "  , [責任者] "
                    xSql = xSql & "  , [小分け行番号] "
                    xSql = xSql & "  , [ﾕｰｻﾞID] "
                    xSql = xSql & "  , [更新日付] "
                    xSql = xSql & ") "
		            'VALUE
		            xSql = xSql & " VALUES ("
		            xSql = xSql & "  ? "
		            Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	            '企業CD…Numeric(8, 0)
		            xSql = xSql & ", ? "
		            Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)        	'伝票番号…Numeric(8, 0)
		            xSql = xSql & ", ? "
		            Call xParameterList.AddNumeric(aparrGyoNum(xRow), 2, 0)	        '行番号…Numeric(2, 0)
		            xSql = xSql & ", ? "
		            Call xParameterList.AddNumeric(0, 12, 0)                        '発注書兼納品書No…Numeric(12, 0)		    
                    xSql = xSql & ", ? "
                    Call xParameterList.AddVarchar(apstrUsingDay, 10)	            '実施日
    		        xSql = xSql & ", ? "
    		        Call xParameterList.AddVarchar("", 30)	                        '食種名 
	    	        xSql = xSql & ", ? "
		            Call xParameterList.AddNumeric(0, 8, 0)	                        '提供時間CD
		            xSql = xSql & ", ? "
		            Call xParameterList.AddVarchar("", 60)	                        '料理名    
    		        xSql = xSql & ", ? "
		            Call xParameterList.AddVarchar("", 40)	                        '発注者    
    		        xSql = xSql & ", ? "
		            Call xParameterList.AddVarchar("", 40)	                        '責任者    
    		        xSql = xSql & ", ? "
                    Call xParameterList.AddNumeric(aparrKowakeRecNumList(xRow), 2, 0)'小分け行番号…Numeric(2, 0)
		            xSql = xSql & ", ? "
		            Call xParameterList.AddVarChar(apstrLogonUserId, 8)	            'ユーザID…VarChar(8)
		            xSql = xSql & ", ? )"
		            Call xParameterList.AddVarchar(apstrSystemDate, 19)	            '更新日付…VarChar(19)
		
		            'アクションログ出力
		            Call  csPutActionLog_Param("action_asp", "登録", xSql, xParameterList, apstrLogName, "S", aplngKigyoCD)
		
		            'SQL実行
		            If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afDenpyoInsert_Uriage(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
			            apintKensaku = SQL_NG
			            Set xParameterList = Nothing
			            Exit Function
		            End If
	            Next
            End If

    End IF

	'===============================================================
	'伝票明細部更新(S_売上伝票MF)
	'===============================================================
	for xRow=0 to 5
		xParameterList.Clear()
		If CLng(aparrTuikaFlg(xRow))=9 Then Exit For

		'売上伝票MF更新
		xSql = "UPDATE "
		xSql = xSql & " S_売上伝票MF "
		xSql = xSql & " SET "
		xSql = xSql & "      出荷数量 = ? "
		'Call xParameterList.AddNumeric(aparrSyukkaNum(xRow), 7, 3)	    '出荷数量…Numeric(7, 3)
		Call xParameterList.AddMoney(aparrSyukkaNum(xRow))	    		'出荷数量…Money
		xSql = xSql & "		,売上数量 = ? "
		'Call xParameterList.AddNumeric(aparrSyukkaNum(xRow), 7, 3)	    '売上数量…Numeric(7, 3)
		Call xParameterList.AddMoney(aparrSyukkaNum(xRow))	    		'売上数量…Money
		xSql = xSql & "		,店舗売上単価 = ? "
		'Call xParameterList.AddNumeric(aparrTenpoTanka(xRow), 7, 2)	'店舗売上単価…Numeric(7, 2)
		Call xParameterList.AddMoney(aparrTenpoTanka(xRow))	    		'店舗売上単価…Money
		xSql = xSql & "		,店舗売上金額 = ? "
		Call xParameterList.AddNumeric(aparrTenpoKingaku(xRow), 8, 0)	'店舗売上金額…Numeric(8, 0)
		xSql = xSql & "		,売上単価 = ? "
		'Call xParameterList.AddNumeric(aparrTanka(xRow), 7, 2)	        '売上単価…Numeric(7, 2)
		Call xParameterList.AddMoney(aparrTanka(xRow))	        		'売上単価…Money
		xSql = xSql & "		,売上金額 = ? "
		Call xParameterList.AddNumeric(aparrKingaku(xRow), 8, 0)	    '売上金額…Numeric(8, 0)
		xSql = xSql & "		,ﾕｰｻﾞID = ? "
		Call xParameterList.AddVarChar(apstrLogonUserId, 8)	            'ユーザID…VarChar(8)
		xSql = xSql & "		,更新日付 = ? "
		Call xParameterList.AddVarchar(apstrSystemDate, 19)	            '更新日付…VarChar(19)
		xSql = xSql & " WHERE 企業CD = ? "
		Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	            '企業CD…Numeric(8, 0)
		xSql = xSql & " AND   企業伝票番号 = ? "
		Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)	        '伝票番号…Numeric(8, 0)
		xSql = xSql & " AND   行番号 = ? "
		Call xParameterList.AddNumeric(aparrGyoNum(xRow), 2, 0)	        '行番号…Numeric(2, 0)
		
		'アクションログ出力
		Call  csPutActionLog_Param("action_asp", "更新", xSql, xParameterList, apstrLogName, "S", aplngKigyoCD)
		
		'SQL実行
		If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afDenpyoUpdate_Uriage(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
			apintKensaku = SQL_NG
			Set xParameterList = Nothing
			Exit Function
		End If
	Next
	
	'===============================================================
	'伝票ヘッダー部更新(S_売上伝票HF)
	'===============================================================
	xParameterList.Clear()

	xSql = "UPDATE "
	xSql = xSql & " S_売上伝票HF "
	xSql = xSql & " Set "
	xSql = xSql & "		 科目CD = ? "
	Call xParameterList.AddNumeric(apintKamokuCD, 8, 0)	                 '科目CD…Numeric(8, 0)
	xSql = xSql & "		,売上日 = ? "
	Call xParameterList.AddVarchar(apstrUriageDay, 10)	                 '売上日…Varchar(10, 0)
	xSql = xSql & "		,店舗伝票合計金額 = ? "
	Call xParameterList.AddNumeric(aplngTenDenGoukeiMoney, 8, 0)	     '店舗伝票合計金額…Numeric(8, 0)
	xSql = xSql & "		,店舗伝票外税対象金額 = ? "
	Call xParameterList.AddNumeric(aplngTenZeiTaisyoMoney, 8, 0)	     '店舗伝票外税対象金額…Numeric(8, 0)
	xSql = xSql & "		,店舗伝票外税消費税金額 = ? "
	Call xParameterList.AddNumeric(apStrTenpoSotozeiSyouhizei , 8, 0)	 '店舗伝票消費税金額…Numeric(8, 0)
	xSql = xSql & "		,伝票合計金額 = ? "
	Call xParameterList.AddNumeric(aplngDenGoukeiMoney, 8, 0)	         '伝票合計金額…Numeric(8, 0)=税抜
	xSql = xSql & "		,伝票外税対象金額 = ? "
	Call xParameterList.AddNumeric(aplngZeiTaisyoMoney, 8, 0)			 '伝票外税対象金額…Numeric(8, 0)
	xSql = xSql & "		,伝票外税消費税金額 = ? "
	Call xParameterList.AddNumeric(apStrSotozeiSyouhizei, 8, 0)			 '伝票外税消費税金額…Numeric(8, 0)
	xSql = xSql & "		,備考 = ? "
	Call xParameterList.AddVarChar(apstrBiko, 100)	            		 '備考…VarChar(100)
	xSql = xSql & "		,ﾕｰｻﾞID = ? "
	Call xParameterList.AddVarChar(apstrLogonUserId, 8)	        		 'ユーザID…VarChar(8)
	xSql = xSql & "		,更新日付 = ? "
	Call xParameterList.AddVarchar(apstrSystemDate, 19)	        		 '更新日付…VarChar(19)
	xSql = xSql & "	WHERE 企業CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	        		 '企業CD…Numeric(8, 0)
	xSql = xSql & "	AND   企業伝票番号 = ? "
	Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)	    		 '伝票番号…Numeric(8, 0)

	'アクションログ出力
	Call csPutActionLog_Param("action_asp", "更新", xSql, xParameterList, apstrLogName, "S", aplngKigyoCD)
	
	'SQL実行
	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afDenpyoUpdate_Uriage(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
		apintKensaku = SQL_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	'===============================================================
	' S_売上伝票ｻﾌﾞHF更新
	'===============================================================
	xParameterList.Clear()

	'売上伝票ｻﾌﾞHF更新
	xSql = "UPDATE "
	xSql = xSql & " S_売上伝票ｻﾌﾞHF "
	xSql = xSql & " SET "
	xSql = xSql & "		 配送ﾊﾟﾀｰﾝCD = ? "
	Call xParameterList.AddNumeric(apintHaisouPatternCD, 8, 0)	'配送ﾊﾟﾀｰﾝ…Numeric(8, 0)
	xSql = xSql & "		,消費税率 = ? "
	Call xParameterList.AddNumeric(apintSetSyouhizei, 2, 0)	    '消費税率…Numeric(2, 0)
	xSql = xSql & "		,ﾋﾟｯｷﾝｸﾞ日 = ? "
	Call xParameterList.AddVarChar(apstrPikkingDay, 10)	        'ﾋﾟｯｷﾝｸﾞ日…VarChar(10)
	xSql = xSql & "		,伝票内税消費税金額 = ? "
	Call xParameterList.AddNumeric(aplngUtiSyouhizei, 8, 0)	    '伝票内税消費税金額…Numeric(8, 0)
	xSql = xSql & "		,店舗伝票内税消費税金額 = ? "
	Call xParameterList.AddNumeric(aplngTenUtiSyouhizei, 8, 0)	'店舗伝票内税消費税金額…Numeric(8, 0)
	xSql = xSql & "		,ﾕｰｻﾞID = ? "
	Call xParameterList.AddVarChar(apstrLogonUserId, 8)	        'ユーザID…VarChar(8)
	xSql = xSql & "		,更新日付  = ? "
	Call xParameterList.AddVarchar(apstrSystemDate, 19)	        '更新日付…VarChar(19)
	xSql = xSql & " WHERE 企業CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	        '企業CD…Numeric(8, 0)
	xSql = xSql & " AND   企業伝票番号 = ? "
	Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)	    '伝票番号…Numeric(8, 0)	
	
	'アクションログ出力
	Call csPutActionLog_Param("action_asp", "更新", xSql, xParameterList, apstrLogName, "S", aplngKigyoCD)
	
	'SQL実行
	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afDenpyoUpdate_Uriage(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
		apintKensaku = SQL_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	afDenpyoUpdate_Uriage = true
end Function
%>

<%
Function afDenpyoUpdate_Nyusyukka()
'************************************************************************
'*  関数名　　: afDenpyoUpdate_Nyusyukka
'*  機能概要　: 伝票更新処理
'*  引数　　　: 
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴  : Rev 14. 3. 6 新規作成 by安田
'*            : Rev 14.10. 1 マスタ単価自動反映区分不具合対応 by安田
'*            : Rev 16.5.27  No.16_007 ホンダ開発(#208)(CLng対応) by 藤本
'*            : Rev 17.9.25  No.17_040 入出荷予定伝票の存在チェック追加 by 松尾
'*            : Rev 18.6.13  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'************************************************************************
	afDenpyoUpdate_Nyusyukka = false
	
	Dim xSql
	Dim xParameterList
	Dim xListCnt
    Dim xList()
	Dim xMeisaiListCnt
	Dim xRow

	Set xParameterList = New ParameterList
	
    '===============================================================
	' 入出荷予定伝票の存在チェック
	'===============================================================

	xSql = "SELECT"
	xSql = xSql & " HF.企業CD "
	xSql = xSql & ",ISNULL(SMF.企業CD, 0) "
	xSql = xSql & "FROM "
	xSql = xSql & " S_入出荷予定伝票HF HF"
    xSql = xSql & " LEFT JOIN S_入出荷予定伝票ｻﾌﾞMF SMF"
    xSql = xSql & " ON HF.企業CD = SMF.企業CD "
    xSql = xSql & " AND HF.企業伝票番号 = SMF.企業伝票番号 "
	xSql = xSql & "WHERE HF.企業CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	'企業CD…Numeric(8, 0)
	xSql = xSql & "  AND HF.企業伝票番号 = ? "
	Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)	'伝票番号…Numeric(8, 0)
			
	apintKensaku = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xList, "afDenUpdateCheck(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
    	           
    Select Case apintKensaku
        Case SQL_NG
            Set xParameterList = Nothing
            Exit Function
        Case SQL_DATA_NONE
            Set xParameterList = Nothing
            afDenpyoUpdate_Nyusyukka = true
            Exit Function
        Case SQL_SUCCESS            
    End Select

    '===============================================================
	'伝票明細部更新(S_入出荷予定伝票ｻﾌﾞMF)
    '<<使用日利用企業または小分け入力利用企業の限定登録>>
	'===============================================================
    xParameterList.Clear()
    If apintUsingDateFlg <> P_CON_FLG_USINGDATE_NO_USE or _
            apintKowakeNyuryokuRiyouFlg <> P_CON_KOWAKE_NYURYOKU_RIYOU_KUBUN_NOTUSE Then
		
        If CLng(xList(1,0)) <> 0 Then
            xSql = "UPDATE "
		    xSql = xSql & " S_入出荷予定伝票ｻﾌﾞMF "
		    xSql = xSql & " SET "
            xSql = xSql & "		実施日 = ? "
	        Call xParameterList.AddVarchar(apstrUsingDay, 10)	           		 '実施日…Varchar(10)  
    	    xSql = xSql & "		,ﾕｰｻﾞID = ? "
	        Call xParameterList.AddVarChar(apstrLogonUserId, 8)	        		 'ユーザID…VarChar(8)
	        xSql = xSql & "		,更新日付 = ? "
	        Call xParameterList.AddVarchar(apstrSystemDate, 19)	        		 '更新日付…VarChar(19)
	        xSql = xSql & "	WHERE 企業CD = ? "
	        Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	        		 '企業CD…Numeric(8, 0)
	        xSql = xSql & "	AND   企業伝票番号 = ? "
	        Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)	    		 '伝票番号…Numeric(8, 0)

    		'アクションログ出力
		    Call  csPutActionLog_Param("action_asp", "更新", xSql, xParameterList, apstrLogName, "S", aplngKigyoCD)
		
		    'SQL実行
		    If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afDenpyoUpdate_Nyusyukka(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
			    apintKensaku = SQL_NG
			    Set xParameterList = Nothing
			    Exit Function
		    End If
        Else
            for xRow=0 to 5
		        xParameterList.Clear()
		        If CLng(aparrTuikaFlg(xRow))=9 Then Exit For
                xSql = "INSERT INTO [S_入出荷予定伝票ｻﾌﾞMF] ( "
                xSql = xSql & "  [企業CD] "
                xSql = xSql & "  , [企業伝票番号] "
                xSql = xSql & "  , [行番号] "
                xSql = xSql & "  , [検品ﾁｪｯｸﾌﾗｸﾞ] "
                xSql = xSql & "  , [発注書兼納品書番号] "
                xSql = xSql & "  , [実施日] "
                xSql = xSql & "  , [食種名] "
                xSql = xSql & "  , [提供時間CD] "
                xSql = xSql & "  , [料理名] "
                xSql = xSql & "  , [小分け行番号] "
                xSql = xSql & "  , [ﾕｰｻﾞID] "
                xSql = xSql & "  , [更新日付] "
                xSql = xSql & ") "
		        'VALUE
		        xSql = xSql & " VALUES ("
		        xSql = xSql & "  ? "
		        Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	            '企業CD…Numeric(8, 0)
		        xSql = xSql & ", ? "
		        Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)        	'伝票番号…Numeric(8, 0)
		        xSql = xSql & ", ? "
		        Call xParameterList.AddNumeric(aparrGyoNum(xRow), 2, 0)	        '行番号…Numeric(2, 0)
    		    xSql = xSql & ", 0 "                                            '検品ﾁｪｯｸﾌﾗｸﾞ
		        xSql = xSql & ", ? "
		        Call xParameterList.AddNumeric(0, 12, 0)                        '発注書兼納品書No…Numeric(12, 0)		    
                xSql = xSql & ", ? "
                Call xParameterList.AddVarchar(apstrUsingDay, 10)	            '実施日
    		    xSql = xSql & ", ? "
    		    Call xParameterList.AddVarchar("", 30)	                        '食種名 
	    	    xSql = xSql & ", ? "
		        Call xParameterList.AddNumeric(0, 8, 0)	                        '提供時間CD
		        xSql = xSql & ", ? "
		        Call xParameterList.AddVarchar("", 60)	                        '料理名    
    		    xSql = xSql & ", ? "
                Call xParameterList.AddNumeric(aparrKowakeRecNumList(xRow), 2, 0)'小分け行番号…Numeric(2, 0)
		        xSql = xSql & ", ? "
		        Call xParameterList.AddVarChar(apstrLogonUserId, 8)	            'ユーザID…VarChar(8)
		        xSql = xSql & ", ? )"
		        Call xParameterList.AddVarchar(apstrSystemDate, 19)	            '更新日付…VarChar(19)

        		'アクションログ出力
		        Call  csPutActionLog_Param("action_asp", "更新", xSql, xParameterList, apstrLogName, "S", aplngKigyoCD)		
		        'SQL実行
		        If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afDenpyoUpdate_Nyusyukka(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
			        apintKensaku = SQL_NG
			        Set xParameterList = Nothing
			        Exit Function
		        End If
            Next

        End If
    

    End IF

    '===============================================================
	' S_入出荷予定伝票MF更新
	'===============================================================
	for xRow=0 to 5
		xParameterList.Clear()
		If CLng(aparrTuikaFlg(xRow))=9 Then Exit For

		xSql = "UPDATE "
		xSql = xSql & " S_入出荷予定伝票MF "
		xSql = xSql & " SET "
		xSql = xSql & "		 出荷数量 = ? "
		'Call xParameterList.AddNumeric(aparrSyukkaNum(xRow), 7, 3)		'出荷数量…Numeric(7, 3)
		Call xParameterList.AddMoney(aparrSyukkaNum(xRow))				'出荷数量…Money
		xSql = xSql & "		,仕入数量 = ? "
		'Call xParameterList.AddNumeric(aparrSyukkaNum(xRow), 7, 3)		'仕入数量…Numeric(7, 3)
		Call xParameterList.AddMoney(aparrSyukkaNum(xRow))				'仕入数量…Money
		xSql = xSql & "		,店舗仕入単価 = ? "
		'Call xParameterList.AddNumeric(aparrTenpoTanka(xRow), 7, 2)	'店舗仕入単価…Numeric(7, 2)
		Call xParameterList.AddMoney(aparrMasterTenpoTanka(xRow))		'店舗仕入単価…Money
		xSql = xSql & "		,店舗仕入金額 = ? "
		Call xParameterList.AddNumeric(aparrMasterTenpoKingaku(xRow), 8, 0)	'店舗仕入金額…Numeric(8, 0)
		xSql = xSql & "		,仕入単価 = ? "
		'Call xParameterList.AddNumeric(aparrTanka(xRow), 7, 2)			'仕入単価…Numeric(7, 2)
		Call xParameterList.AddMoney(aparrMasterTanka(xRow))			'仕入単価…Money
		xSql = xSql & "		,仕入金額 = ? "
		Call xParameterList.AddNumeric(aparrMasterKingaku(xRow), 8, 0)	'仕入金額…Numeric(8, 0)
		xSql = xSql & "		,ﾕｰｻﾞID = ? "
		Call xParameterList.AddVarChar(apstrLogonUserId, 8)				'ユーザID…VarChar(8)
		xSql = xSql & "		,更新日付 = ? "
		Call xParameterList.AddVarchar(apstrSystemDate, 19)				'更新日付…VarChar(19)
		xSql = xSql & " WHERE 企業CD = ? "
		Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)				'企業CD…Numeric(8, 0)
		xSql = xSql & " AND   企業伝票番号 = ? "
		Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)			'伝票番号…Numeric(8, 0)
		xSql = xSql & " AND   行番号 = ? "
		Call xParameterList.AddNumeric(aparrGyoNum(xRow), 2, 0)			'行番号…Numeric(2, 0)
		
		'アクションログ出力
		Call  csPutActionLog_Param("action_asp", "更新", xSql, xParameterList, apstrLogName, "S", aplngKigyoCD)
		
		'SQL実行
		If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afDenpyoUpdate_Nyusyukka(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
			apintKensaku = SQL_NG
			Set xParameterList = Nothing
			Exit Function
		End If
	Next
	
	
	'===============================================================
	' S_入出荷予定伝票HF更新
	'===============================================================
	xParameterList.Clear()

	xSql = "UPDATE "
	xSql = xSql & " S_入出荷予定伝票HF "
	xSql = xSql & "	SET "
	xSql = xSql & "		 科目CD = ? "
	Call xParameterList.AddNumeric(apintKamokuCD, 8, 0)					'科目CD…Numeric(8, 0)
	xSql = xSql & "		,精算仕入日 = ? "
	Call xParameterList.AddVarchar(apstrUriageDay, 10)					'売上日…Varchar(10, 0)
	xSql = xSql & "		,出荷確定ﾌﾗｸﾞ = 1 "  
	xSql = xSql & "		,出荷修正ﾌﾗｸﾞ = 1 "	
	xSql = xSql & "		,店舗伝票合計金額 = ? "
	Call xParameterList.AddNumeric(aplngTenDenGoukeiMoney_Nyusyuka, 8, 0)		'店舗伝票合計金額…Numeric(8, 0)
	xSql = xSql & "		,店舗伝票外税対象金額 = ? "
	Call xParameterList.AddNumeric(aplngTenZeiTaisyoMoney_Nyusyuka, 8, 0)		'店舗伝票外税対象金額…Numeric(8, 0)
	xSql = xSql & "		,店舗伝票外税消費税金額 = ? "
	Call xParameterList.AddNumeric(apStrTenpoSotozeiSyouhizei_Nyusyuka , 8, 0)	'店舗伝票消費税金額…Numeric(8, 0)
	xSql = xSql & "		,伝票合計金額 = ? "
	Call xParameterList.AddNumeric(aplngDenGoukeiMoney_Nyusyuka, 8, 0)			'伝票合計金額…Numeric(8, 0)=税抜
	xSql = xSql & "		,伝票外税対象金額 = ? "
	Call xParameterList.AddNumeric(aplngZeiTaisyoMoney_Nyusyuka, 8, 0)			'伝票外税対象金額…Numeric(8, 0)
	xSql = xSql & "		,伝票外税消費税金額 = ? "
	Call xParameterList.AddNumeric(apStrSotozeiSyouhizei_Nyusyuka, 8, 0)		'伝票外税消費税金額…Numeric(8, 0)
	xSql = xSql & "		,ﾕｰｻﾞID = ? "
	Call xParameterList.AddVarChar(apstrLogonUserId, 8)					'ユーザID…VarChar(8)
	xSql = xSql & "		,更新日付 = ? "
	Call xParameterList.AddVarchar(apstrSystemDate, 19)					'更新日付…VarChar(19)
	xSql = xSql & "	WHERE 企業CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)					'企業CD…Numeric(8, 0)
	xSql = xSql & " AND   企業伝票番号 = ?"
	Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)				'伝票番号…Numeric(8, 0)
	
	'アクションログ出力
	Call csPutActionLog_Param("action_asp", "更新", xSql, xParameterList, apstrLogName, "S", aplngKigyoCD)
	
	'SQL実行
	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afDenpyoUpdate_Nyusyukka(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
		apintKensaku = SQL_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	'===============================================================
	' S_入出荷予定伝票ｻﾌﾞHF更新
	'===============================================================
	xParameterList.Clear()

	'入出荷予定伝票ｻﾌﾞHF更新
	xSql = "UPDATE "
	xSql = xSql & " S_入出荷予定伝票ｻﾌﾞHF "
	xSql = xSql & " SET "
	xSql = xSql & "		 配送ﾊﾟﾀｰﾝCD = ? "
	Call xParameterList.AddNumeric(apintHaisouPatternCD, 8, 0)	'配送ﾊﾟﾀｰﾝ…Numeric(8, 0)
	xSql = xSql & "		,消費税率 = ? "
	Call xParameterList.AddNumeric(apintSetSyouhizei, 2, 0)		'消費税率…Numeric(2, 0)
	xSql = xSql & "		,ﾋﾟｯｷﾝｸﾞ日 = ? "
		Call xParameterList.AddVarChar(apstrPikkingDay, 10)		'ﾋﾟｯｷﾝｸﾞ日…VarChar(10)
	xSql = xSql & "		,伝票内税消費税金額 = ? "
	Call xParameterList.AddNumeric(aplngUtiSyouhizei_Nyusyuka, 8, 0)	 '伝票内税消費税金額…Numeric(8, 0)
	xSql = xSql & "		,店舗伝票内税消費税金額 = ? "
	Call xParameterList.AddNumeric(aplngTenUtiSyouhizei_Nyusyuka, 8, 0)	'店舗伝票内税消費税金額…Numeric(8, 0)
	xSql = xSql & "		,ﾕｰｻﾞID = ? "
	Call xParameterList.AddVarChar(apstrLogonUserId, 8)	        'ユーザID…VarChar(8)
	xSql = xSql & "		,更新日付 = ? "
	Call xParameterList.AddVarchar(apstrSystemDate, 19)	        '更新日付…VarChar(19)
	xSql = xSql & " WHERE 企業CD = ? "
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	        '企業CD…Numeric(8, 0)
	xSql = xSql & " AND   企業伝票番号 = ? "
	Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)	    '伝票番号…Numeric(8, 0)
	
	'アクションログ出力
	Call csPutActionLog_Param("action_asp", "更新", xSql, xParameterList, apstrLogName, "S", aplngKigyoCD)
	
	'SQL実行
	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afDenpyoUpdate_Nyusyukka(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
		apintKensaku = SQL_NG
		Set xParameterList = Nothing
		Exit Function
	End If

    Set xParameterList = Nothing
	afDenpyoUpdate_Nyusyukka = true
end Function
%>

<%
Function afZaikoKanriInsert()
'************************************************************************
'*  関数名　　: afZaikoKanriInsert
'*  機能概要　: 在庫管理テーブル登録
'*  引数　　　: 
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴  : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
	afZaikoKanriInsert = false
	
	Dim xSql
	Dim xParameterList
	Dim xListCnt
	Dim xMeisaiListCnt
	Dim xRow

	Set xParameterList = New ParameterList
	
	'INSERT
	xSql = "INSERT INTO "
	xSql = xSql & "    WG_卸在庫引当食材 ("
    xSql = xSql & " SESSIONID"
    xSql = xSql & ",作成日時"
    xSql = xSql & ",仕入先CD"
    xSql = xSql & ",業者食材CD"
    xSql = xSql & ",賞味期限"
    xSql = xSql & ",ロット番号"
    xSql = xSql & ",営業所CD"
    xSql = xSql & ",企業CD"
    xSql = xSql & ",店舗CD"
    xSql = xSql & ",データ種別"
    xSql = xSql & ",データ区分"
    xSql = xSql & ",数量"
    xSql = xSql & ",企業伝票番号"
    xSql = xSql & ",行番号"
    xSql = xSql & ",年月日"
    xSql = xSql & ",在庫管理区分1"
    xSql = xSql & ",在庫管理区分2"
    xSql = xSql & ",在庫管理単位"
    xSql = xSql & ",出荷可能期限"
    xSql = xSql & ",ﾕｰｻﾞID)"
    'SELECT
	xSql = xSql & " SELECT "
	xSql = xSql & session.SessionID
	xSql = xSql & ", ? "
	Call xParameterList.AddVarchar(apstrSystemDate, 19)	'更新日付…VarChar(19)
    xSql = xSql & ",S_入出荷予定伝票HF.仕入先CD"
    xSql = xSql & ",S_入出荷予定伝票MF.業者食材CD"
    xSql = xSql & ",''"
    xSql = xSql & ",''"
    xSql = xSql & ",S_入出荷予定伝票HF.仕入先営業所CD"
    xSql = xSql & ",S_入出荷予定伝票HF.企業CD"
    xSql = xSql & ",S_入出荷予定伝票HF.店舗CD"
    xSql = xSql & ",(CASE WHEN S_入出荷予定伝票HF.伝票区分=0 THEN 'S' ELSE 'N' END)"
    xSql = xSql & ",(CASE WHEN S_入出荷予定伝票HF.伝票区分=0 THEN '0' ELSE '2' END)"
    xSql = xSql & ",(CASE WHEN M_食材在庫情報_卸.在庫管理単位=0 THEN S_入出荷予定伝票MF.出荷数量/M_業者企業食材.発注入数"
    xSql = xSql & " ELSE S_入出荷予定伝票MF.出荷数量 END)"
    xSql = xSql & ",S_入出荷予定伝票HF.企業伝票番号"
    xSql = xSql & ",S_入出荷予定伝票MF.行番号"
    xSql = xSql & ",S_入出荷予定伝票HF.仕入日"
    xSql = xSql & ",M_食材在庫情報_卸.在庫管理区分1"
    xSql = xSql & ",M_食材在庫情報_卸.在庫管理区分2"
    xSql = xSql & ",M_食材在庫情報_卸.在庫管理単位"
    xSql = xSql & ",M_食材在庫情報_卸.出荷可能期限"
	xSql = xSql & ",? "
	Call xParameterList.AddVarChar(apstrLogonUserId, 8)	'ユーザID…VarChar(8)
	'FROM
	xSql = xSql & " FROM S_入出荷予定伝票HF"
	xSql = xSql & " INNER JOIN S_入出荷予定伝票MF"
	xSql = xSql &  " ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票MF.企業CD"
	xSql = xSql & " AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号"
	xSql = xSql & " INNER JOIN M_食材在庫情報_卸"
	xSql = xSql &  " ON S_入出荷予定伝票HF.仕入先CD = M_食材在庫情報_卸.業者CD"
	xSql = xSql & " AND S_入出荷予定伝票HF.企業CD = M_食材在庫情報_卸.企業CD"
	xSql = xSql & " AND S_入出荷予定伝票MF.業者食材CD = M_食材在庫情報_卸.業者食材CD"
	xSql = xSql & " LEFT JOIN M_業者企業食材"
	xSql = xSql &  " ON S_入出荷予定伝票HF.仕入先CD = M_業者企業食材.業者CD"
	xSql = xSql & " AND S_入出荷予定伝票HF.企業CD = M_業者企業食材.企業CD"
	xSql = xSql & " AND S_入出荷予定伝票MF.業者食材CD = M_業者企業食材.業者食材CD"
	'WHERE
	xSql = xSql & " WHERE S_入出荷予定伝票HF.企業CD= ? "
	Call xParameterList.AddNumeric(aplngKigyoCD, 8, 0)	      '企業CD…Numeric(8, 0)
	xSql = xSql &   " AND S_入出荷予定伝票HF.企業伝票番号= ? "
	Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)	  '伝票番号…Numeric(8, 0)
	xSql = xSql &   " AND (M_食材在庫情報_卸.業者食材CD IS NOT NULL OR M_食材在庫情報_卸.業者食材CD <> '')"
	xSql = xSql &   " AND M_食材在庫情報_卸.在庫管理区分1 <> 0"
	xSql = xSql &   " AND M_食材在庫情報_卸.在庫管理期間開始日 <= ? "
	Call xParameterList.AddVarchar(apstrNouhinDate, 10)	       '納品（出荷）日…Varchar(10, 0)
	xSql = xSql &   " AND M_食材在庫情報_卸.在庫管理期間終了日 >= ? "
	Call xParameterList.AddVarchar(apstrNouhinDate, 10)	       '納品（出荷）日…Varchar(10, 0)
	
	'SQL実行
	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afZaikoKanriInsert(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
		apintKensaku = SQL_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	afZaikoKanriInsert = true
end Function
%>

<%
Function afZaikoHikiateInsert()
'************************************************************************
'*  関数名　　: afZaikoHikiateInsert
'*  機能概要　: PG_在庫引当プロシージャ起動
'*  引数　　　: 
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴  : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
	afZaikoHikiateInsert = false

	'■■■PG_在庫引当 プロシージャ起動
	Dim apobjCommand	'ストアド実行用
	
	If false Then
		Call csOutputLogTxt(err.number, "asUpdData(koushin.asp):【PG_在庫引当】", "Debug", SESSION("PROCID"))
	End If
	'ｵﾌﾞｼﾞｪｸﾄ生成
	Set apobjCommand = Server.CreateObject ("ADODB.Command")
	'出荷データより在庫引当を行う
	With apobjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = "PG_在庫引当"
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("errcd", 20, 4) '戻り値
		.Parameters.Append .CreateParameter("SessionID", 200, 1, 20, session.SessionID)
		.Parameters.Append .CreateParameter("CreateDate", 200, 1, 23, apstrSystemDate)
		
		'実行
		.Execute
	End With
	
	If Err.number<>0 Then
		Call csOutputLogTxt(Err.Number,"asUpdData(koushin.asp):" & Err.Description & "【PG_在庫引当】", "Error", SESSION("PROCID"))
		apintKensaku = SQL_NG
		Set apobjCommand = Nothing
		Exit Function
	End If
	
	'ｵﾌﾞｼﾞｪｸﾄ解放
	Set apobjCommand = Nothing

	afZaikoHikiateInsert = true
end Function
%>

<%
Sub asKoushinMessage()
'************************************************************************
'*	関数名			: Sub asKoushinMessage() 
'*	機能概要		: 完了文作成(Webkit向け)
'*	引数			: 
'*	備考			:
'*  更新履歴        : Rev 14. 3. 6 新規作成 by安田
'*                  : Rev 16.5.27  No.16_007 ホンダ開発(#208)(CLng対応) by 藤本
'************************************************************************
	Dim xMsg
	xMsg = ""
	Dim xIdx
	Dim xIdx2
	
	Select Case apintDispPhase
	Case CON_PHASE_NOMAL, CON_PHASE_URIKAGE, CON_PHASE_ISAN
		xMsg="売上伝票を更新しました。"
		If CLng(apintSetSyouhizei) <> CLng(apintGenSyouhizei) Then
			xMsg = xMsg & "<BR>(消費税率 " & CLng(apintSetSyouhizei) & "％)"
		End If
				
	Case CON_PHASE_MISYUKKA, CON_PHASE_ISAN_MI
		xMsg="売上伝票を登録しました。【伝票番号：" &aplngDenpyoNum & "】"
		If CLng(apintSetSyouhizei) <> CLng(apintGenSyouhizei) Then
			xMsg = xMsg & "<BR>(消費税率 " & CLng(apintSetSyouhizei) & "％)"
		End If
	Case Else
		xMsg="売上伝票を登録しました。【伝票番号：" &aplngDenpyoNum & "】"
		If CLng(apintSetSyouhizei) <> CLng(apintGenSyouhizei) Then
			xMsg = xMsg & "<BR>(消費税率 " & CLng(apintSetSyouhizei) & "％)"
		End If
	End Select
	
	xMsg = xMsg & apTankaLastMessage
	
	%>
	<input type="hidden" name="hidcurDenpyoNo"    value="<%=aplngDenpyoNum%>" />>
	<input type="hidden" name="hidMessage_UpAjax" value="<% = xMsg %>"/>
	<input type="hidden" name="hidDenpyoFlg"      value="0"/>
	<%
End Sub
%>
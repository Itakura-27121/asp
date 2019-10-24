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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch_js.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tsf050/const.asp"-->

<%
'************************************************************************
'*  ファイル名  : meisai_ajax_update.asp
'*  機能概要    : 検索処理時、確定押下時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev 16.6.2   No.16_007 ホンダ開発(#208) by 藤本
'*              : Rev.17.4.4   No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554)  by 力久
'*              : Rev.17.9.25   No.17_040 未検品一覧からのとき、未検品チェック処理を追加  by 松尾
'*              : Rev.17.12.4  No.17_078 食材検索クエリの参照先テーブル変更 by 矢俣
'*              : Rev.18.6.15  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'*  		    : Rev 18.9.26  No.18_049 タイムアウト・内部エラー改善(s-894) by 松尾み
'************************************************************************
	'■変数宣言
	Dim objBASP
	Dim apintResult
	
	Dim aplngSentakuKigyoCd				'選択企業CD
	Dim aplngTenpoCD					'店舗CD
	Dim aplngShiiresakiCD				'仕入先CD
	Dim apintModeFlag
	Dim apstrSeisanShiireDay			'精算仕入日
	Dim aparrMeisaiSyokuzaiList			'(明細)食材ｺｰﾄﾞ
	Dim aparrMeisaiSyokuzaiNameList		'(明細)企業食材名称(エラーメッセージ用)
	Dim aplngDenpyoNum					'伝票番号
	Dim aplngSumDenpyoMoneyIn			'(ヘッダー)伝票合計金額(税込)
	Dim aplngTenpoSumDenpyoMoneyIn   	'(ヘッダー)店舗伝票合計金額(税込)
	Dim aplngDenSumMoney				'伝票合計金額
	Dim aplngTenDenSumMoney				'店舗伝票合計金額
	Dim apintSelectTenpoIdxFlg			'0:aplngTenpoCDに店舗CD, 1:aplngTenpoCDに店舗Index
	Dim apstrKitenDay
	Dim apKaikakeShimetList()
	Dim apintDefault_DispMode
	Dim apintGatsudoFlg
	Dim apintKessanDay
	Dim aplngMotoDenpyoNum				'元伝票番号
	Dim apintBumonCD					'部門CD
	Dim aplngKamokuCD					'科目CD
	Dim apstrShiireDay					'仕入日
	Dim apintDenpyoKubun				'伝票区分
	Dim apintShiharaiKubun				'支払区分
	Dim apintEigyousyoCD				'営業所CD
	Dim apintTuikaFlg					'追加ﾌﾗｸﾞ
	Dim aplngSotozeiSyouhizei			'外税消費税
	Dim aplngTenpoSotozeiSyouhizei		'店舗外税消費税
	Dim apintBikoKubun					'備考区分
	Dim apstrKigyoBiko					'企業側備考
	Dim aparrGyosyaSyokuzaiCD			'業者食材CDリスト
	Dim aparrHatyuNum					'発注数量リスト
	Dim aparrSyukkaNum					'出荷数量リスト
	Dim aparrTanka						'単価リスト
	Dim aparrTenpoTanka					'店舗単価リスト
	Dim aparrTuikaFlg					'追加ﾌﾗｸﾞリスト
    Dim aparrJisshiDate				    '実施日リスト
    Dim aparrTeikyoTimeCode			    '提供時間CDリスト
    Dim aparrShokusyuName			    '食種名リスト
    Dim aparrRyoriName			        '料理名リスト
	Dim aparrGyoNum						'行番号リスト
	Dim aparrShiireNum					'仕入数量リスト
	Dim aparrKingaku					'金額リスト
	Dim aparrTenpoKingaku				'店舗金額リスト
	Dim aparrTekiyoCD					'摘要CD
	Dim aparrTekiyoMongon				'摘要文言
	Dim apstrHacchuDay					'発注日
	Dim aplngShiireDenpyoNum			'仕入先伝票番号
	Dim spintKenpinKubun				'検品区分
	Dim apintTekiyouSettei				'摘要設定
	Dim aplngHaisouPatternCD			'配送ﾊﾟﾀｰﾝCD
	Dim apintSyouhizeiritu				'消費税率
	Dim apintGenSyouhizeiritu			'現在の消費税率(精算仕入日、新消費税開始日から求めたもの)
	Dim apintDataPhase					'データフェーズ
	Dim aplngUtizeiSyouhizeiMoney		'伝票内税消費税金額
	Dim aplngTenpoUtizeiSyouhizeiMoney	'店舗伝票内税消費税金額
	Dim agcurDenpyoNo					'伝票番号
	Dim agstrLastUpd					'最終更新日付
	Dim agintError						'ｴﾗｰｺｰﾄﾞ
	Dim aglngBikoDispKbn				'備考表示区分
	Dim apstrComment					'エラーコメント
	Dim aplngSumSotozei					'外税対象金額
	Dim aplngTenpoSumSotozei			'店舗外税対象金額
	Dim apintDefault_DispFlg			'画面ﾌﾗｸﾞ(0:新規登録時、1:伝票訂正時、2:差分・伝票登録時)
	Dim apSyokuzaiFlgMMoneyList()		'食材使用可能チェック+マスタ金額
	Dim apCommentFontsize				'コメントフォントサイズ
	Dim aparrSyokuchiList				'諸口区分
	Dim aparrSoubahinList				'相場品区分
	Dim aparrSyokuzaiIDList				'食材ID
	Dim apstrMsg
	Dim apstrLastMsg
	Dim apintIsanKeshiFlg				'違算消込押下判断
	Dim apMsgColspan                    'メッセージ表示Colspan
    Dim apintSoftoMerit_UseFlg          'ソフメリ使用ﾌﾗｸﾞ
    Dim apintUsingDateFlg               '使用日利用区分フラグ
    Dim apintKowakeNyuryokuRiyouFlg     '小分け入力利用区分フラグ
    Dim aparrKowakeRecNumList		    '小分け行番号

	apstrMsg     = ""
	apstrLastMsg = ""
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End()
	End If

    Call csCollectOperationLog("確定")
    	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります

	Set objBASP 					= Server.CreateObject("BASP21")
	apstrLogName     				= cfRequestToCStr("strLogName")
	aplngTenpoCD   					= cfRequestToCLng("intTenpo",0)						'選択された店舗CD
	aplngSentakuKigyoCd   			= cfRequestToCLng("lngSentakuKigyoCD",0)			'選択された企業CD
	aplngShiiresakiCD   			= cfRequestToCLng("lngShiiresakiCD",0)				'選択された仕入先
	apintModeFlag       			= cfRequestToCLng("intModeFlag",0)
	apstrSeisanShiireDay			= cfRequestToCStr("strSeisanShiireDay")				'精算仕入日
	apintDefault_DispMode			= cfRequestToCLng("intDefault_DispMode", 0)   		'画面フェーズ
	apintKessanDay					= cfRequestToCLng("intKessanDay", 0)   '
	apintGatsudoFlg					= cfRequestToCLng("intGatsudoFlg", 0)   '
	aparrMeisaiSyokuzaiList			= cfRequestToCStr("strMeisaiSyokuzaiList")						'(明細)食材ｺｰﾄﾞ
	aparrMeisaiSyokuzaiNameList		= cfRequestToCStrWithBASP("strMeisaiSyokuzaiNameList",objBASP)	'(明細)企業食材名称(エラーメッセージ用)
	aplngDenpyoNum					= cfRequestToCLng("lngDenpyoNum",0)					'伝票番号
	aplngSumDenpyoMoneyIn			= cfRequestToCLng("lngSumDenpyoMoneyIn",0)			'伝票合計金額(税込)
	aplngTenpoSumDenpyoMoneyIn		= cfRequestToCLng("lngTenpoSumDenpyoMoneyIn",0)		'店舗伝票合計金額(税込)
	aplngDenSumMoney				= cfRequestToCLng("lngDenSumMoney",0)				'伝票合計金額
	aplngTenDenSumMoney				= cfRequestToCLng("lngTenDenSumMoney",0)			'店舗伝票合計金額
	apstrKitenDay    	        	= cfRequestToCStr("strKitenDay")
	apintFcMode						= cfRequestToCLng("intFcMode", 0)
	apintSelectTenpoIdxFlg			= cfRequestToCLng("intSelectTenpoIdx", 0)			'店舗セレクトボックスIndex
	aplngMotoDenpyoNum				= cfRequestToCLng("lngMotoDenpyoNum",0)				'元伝票番号
	apintBumonCD					= cfRequestToCLng("intBumonCD",0)					'部門CD
	aplngKamokuCD					= cfRequestToCLng("lngKamokuCD",0)					'科目CD
	apstrShiireDay					= cfRequestToCStr("strShiireDay")					'仕入日
	apintDenpyoKubun				= cfRequestToCLng("intDenpyoKubun",0)				'伝票区分
	apintShiharaiKubun				= cfRequestToCLng("intShiharaiKubun",0)				'支払区分
	apintEigyousyoCD				= cfRequestToCLng("intEigyousyoCD",0)				'営業所CD
	apintTuikaFlg					= cfRequestToCLng("intTuikaFlg",0)					'追加ﾌﾗｸﾞ(データフェーズ)
	aplngSotozeiSyouhizei			= cfRequestToCStr("lngSotozeiSyouhizei")			'外税消費税
	aplngTenpoSotozeiSyouhizei		= cfRequestToCStr("lngTenpoSotozeiSyouhizei")		'店舗外税消費税
	apintBikoKubun					= cfRequestToCLng("intBikoKubun",0)					'備考区分
	apstrKigyoBiko					= cfRequestToCStrWithBASP("strKigyoBiko",objBASP)	'企業側備考
	aparrGyosyaSyokuzaiCD			= cfRequestToCStr("arrGyosyaSyokuzaiCD")			'業者食材CDリスト
	aparrHatyuNum					= cfRequestToCStr("arrHatyuNum")					'発注数量リスト
	aparrSyukkaNum					= cfRequestToCStr("arrSyukkaNum")					'出荷数量リスト
	aparrTanka						= cfRequestToCStr("arrTanka")						'単価リスト
	aparrTenpoTanka					= cfRequestToCStr("arrTenpoTanka")					'店舗単価リスト
	aparrTuikaFlg					= cfRequestToCStr("arrTuikaFlg")					'追加ﾌﾗｸﾞリスト
	aparrGyoNum						= cfRequestToCStr("arrGyoNum")						'行番号リスト
    aparrJisshiDate					= cfRequestToCStr("arrJisshiDate")				    '実施日
    aparrTeikyoTimeCode				= cfRequestToCStr("arrTeikyoTimeCode")			    '提供時間CD
    aparrShokusyuName				= cfRequestToCStrWithBASP("arrShokusyuName",objBASP)	'(明細)食種名
    aparrRyoriName					= cfRequestToCStrWithBASP("arrRyoriName",objBASP)		'(明細)料理名
	aparrShiireNum					= cfRequestToCStr("arrShiireNum")					'仕入数量リスト
	aparrKingaku					= cfRequestToCStr("arrKingaku")						'金額リスト
	aparrTenpoKingaku				= cfRequestToCStr("arrTenpoKingaku")				'店舗金額リスト
	aparrTekiyoCD					= cfRequestToCStr("intTekiyoCD")					'摘要CD
	aparrTekiyoMongon				= cfRequestToCStrWithBASP("strTekiyoMongon",objBASP)'摘要文言
	apstrHacchuDay					= cfRequestToCStr("strHacchuDay")					'発注日
	aplngShiireDenpyoNum			= cfRequestToCLng("lngShiiresakiDenpyoNum",0)		'仕入先伝票番号
	spintKenpinKubun				= cfRequestToCLng("intKenpinKubun",0)				'検品区分
	apintTekiyouSettei				= cfRequestToCLng("intTekiyouSettei",0)				'摘要設定
	aplngHaisouPatternCD			= cfRequestToCLng("lngHaisouPatternCD",0)			'配送ﾊﾟﾀｰﾝCD
	apintSyouhizeiritu				= cfRequestToCLng("intSyouhizeiritu",0)				'消費税率
	apintDataPhase					= cfRequestToCLng("intDataPhase",0)					'データフェーズ
	aplngUtizeiSyouhizeiMoney		= cfRequestToCLng("lngUtizeiSyouhizeiMoney",0)		'伝票内税消費税金額
	aplngTenpoUtizeiSyouhizeiMoney	= cfRequestToCLng("lngTenpoUtizeiSyouhizeiMoney",0)	'店舗伝票内税消費税金額
	aplngSumSotozei					= cfRequestToCLng("lngSumSotozei",0)				'外税対象金額
	aplngTenpoSumSotozei			= cfRequestToCLng("lngTenpoSumSotozei",0)			'店舗外税対象金額
	apintDefault_DispFlg			= cfRequestToCLng("intDefault_DispFlg", 0)			'画面フェーズ
	apintGenSyouhizeiritu			= cfRequestToCLng("intGenSyouhizeiritu",0)			'現消費税率
	agstrLastUpd					= cfRequestToCStr("strKoushinDate")					'更新日付
	aparrSyokuchiList				= cfRequestToCStr("strSyokuchiList")				'諸口区分
	aparrSoubahinList				= cfRequestToCStr("strSoubahinList")				'相場品区分
	aparrSyokuzaiIDList				= cfRequestToCStr("strSyokuzaiIDList")				'食材ID
	apintIsanKeshiFlg				= cfRequestToCLng("intIsanKesiFlg", 0)				'違算消込押下判断
    apintSoftoMerit_UseFlg          = cfRequestToCLng("intSoftoMerit_UseFlg", P_CON_FLG_SOFTOMERIT_USE_KIGYO_NOTEXIST)	'ソフトメリット使用ﾌﾗｸﾞ
    apintUsingDateFlg               = cfRequestToCLng("intUsingDateFlg", P_CON_FLG_USINGDATE_NO_USE)	'使用日利用区分  
    apintKowakeNyuryokuRiyouFlg     = cfRequestToCLng("intKowakeNyuryokuRiyouFlg", P_CON_KOWAKE_NYURYOKU_RIYOU_KUBUN_NOTUSE)	'小分け入力利用区分  
    aparrKowakeRecNumList           = cfRequestToCStr("intKowakeRecNumList")		        '小分け行番号

	Set objBASP = Nothing

	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If

	'--------------------------------------------------
	' 変更時処理
	'--------------------------------------------------
	'メッセージフォントサイズ
	If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
		apCommentFontsize = "style='font-size:12;'"
		apMsgColspan	  = "colspan='2'"
	ElseIf cfEqDeviceType(G_CON_DEVICE_IPAD) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET)Then
		apCommentFontsize = "style='font-size:15;'"
		apMsgColspan	  = "colspan='2'"
	Else
		apCommentFontsize = ""
		apMsgColspan	  = "colspan='3'"
	End If
	
	'▼文字列を配列に変換
	aparrMeisaiSyokuzaiList 	 = split(aparrMeisaiSyokuzaiList,",")		'明細の食材ｺｰﾄﾞ
	aparrMeisaiSyokuzaiNameList  = split(aparrMeisaiSyokuzaiNameList,",")	'明細の企業食材名称(エラーメッセージ用)
	aparrTuikaFlg 			     = split(aparrTuikaFlg,",")					'追加ﾌﾗｸﾞ
	aparrGyosyaSyokuzaiCD 	     = split(aparrGyosyaSyokuzaiCD,",")		    '業者食材CD
	aparrHatyuNum 			     = split(aparrHatyuNum,",")				    '発注数量
	aparrSyukkaNum 			     = split(aparrSyukkaNum,",")			    '出荷数量
	aparrTanka 				     = split(aparrTanka,",")				    '単価
	aparrTenpoTanka 		     = split(aparrTenpoTanka,",")			    '店舗単価
	aparrGyoNum 			     = split(aparrGyoNum,",")				    '行番号
	aparrShiireNum 			     = split(aparrShiireNum,",")			    '仕入数量
	aparrKingaku 			     = split(aparrKingaku,",")				    '金額
	aparrTenpoKingaku 		     = split(aparrTenpoKingaku,",")			    '店舗金額
	aparrTekiyoCD 			     = split(aparrTekiyoCD,",")				    '摘要CD
	aparrTekiyoMongon 		     = split(aparrTekiyoMongon,",")			    '摘要文言
	aparrSyokuchiList 		     = split(aparrSyokuchiList,",")			    '諸口区分
	aparrSoubahinList 		     = split(aparrSoubahinList,",")			    '相場品区分
	aparrSyokuzaiIDList 		 = split(aparrSyokuzaiIDList,",")		    '食材ID
    aparrJisshiDate              = split(aparrJisshiDate,",")	            '実施日
    aparrTeikyoTimeCode          = split(aparrTeikyoTimeCode,",")	        '提供時間CD
    aparrShokusyuName            = split(aparrShokusyuName,",")	            '食種名
    aparrRyoriName               = split(aparrRyoriName,",")	            '料理名
    aparrKowakeRecNumList 	     = split(aparrKowakeRecNumList,",")	        '小分け行番号

	If apintSelectTenpoIdxFlg <> 0 Then  		'店舗セレクトボックス選択時(店舗Index)
		aplngTenpoCD = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngSentakuKigyoCd, apintSelectTenpoIdxFlg, apblnConst_DebugMode)
	End If
	
    '▼未検品チェック（未検品一覧からの遷移時）
    If apintDefault_DispMode = CON_PHASE_MIKENPIN Then
	    If Not(afKenpinCheck()) Then
	        Call asSetErrResult()
        End If
    End If

    If apstrComment = "" Then
	    '▼食材使用可能チェック	+マスタ金額を取得
	    If Not(afSyokuzaiShiyouCheck()) Then
	        Call asSetErrResult()
	    End If
	End If

	If apstrComment = "" Then
		'▼食材承認済みチェック
		If Not(afSyokuzaiSyoninCheck()) Then
		    Call asSetErrResult()
		End If
	End If
	
	If apstrComment = "" Then
		'▼出荷確定、違算、マスタ存在チェック
		If Not(afSyukkaKakuteiIsan_Check()) Then
		    Call asSetErrResult()
		End If
	End If
	
	If apstrComment = "" Then
		'▼備考区分
        If cfEqDeviceType(G_CON_DEVICE_PC) And apintSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Then
            'ソフメリ使用の際は備考が必ず表示される
            aglngBikoDispKbn = 1
        Else
		    If Not(afBikouKubunCheck()) Then
		        Call asSetErrResult()
		    End If
        End If
		
		'▼ストアド
		asUpdData()
	End If
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase


Sub asSetErrResult()
'************************************************************************
'*  関数名　　: Sub asSetErrResult()
'*  機能概要　: エラー時の画面表示セット
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴  : Rev 13. 2. 1 新規作成 by 安田
'*            : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************

		Select Case apintResult
		Case G_CON_RESULT_CODE_NG 'エラー発生
			Response.Clear()
			Response.Write("err")
			Response.End
        Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE 'タイムアウト
			Response.Clear()
			Response.Write("timeout")
			Response.End
		Case G_CON_RESULT_CODE_NO_DATA  '検索結果無し
			Response.Clear()
			Response.Write("data_none")
			Response.End
		End Select

End Sub


Function afBikouKubunCheck()
'************************************************************************
'*  関数名      : Function afBikouKubunCheck
'*  機能概要    : 備考、備考(仕入先)項目非表示
'*  引数        : 
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************

	Dim xSql
	Dim xParameterList
	Dim xstrSysDate
	Dim xList()
	Dim xListCnt
    Dim xResultCode

	afBikouKubunCheck = False

	Set xParameterList = New ParameterList

	xSql = "SELECT"
	xSql = xSql & " 備考区分"
	xSql = xSql & " FROM M_摘要管理"
	xSql = xSql & " WHERE 企業CD = ? "
	xSql = xSql & " AND 仕入先CD = ? "
	Call xParameterList.AddNumeric(aplngSentakuKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngShiiresakiCD, 8, 0)	    '仕入先CD…Numeric(8, 0)

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xListCnt, xList, "afBikouKubunCheck(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		aglngBikoDispKbn = xList(0,0)
    Case SQL_DATA_NONE
		aglngBikoDispKbn = 0
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select


	afBikouKubunCheck = true

End function

Function afKenpinCheck()
'************************************************************************
'*  関数名      : Function afKenpinCheck
'*  機能概要    : 未検品チェック
'*  引数        : 
'*  戻り値      : True:SQLエラー無し False:SQLエラー発生
'*  備考        : 
'*  更新履歴    : Rev 17.9.25 新規作成 by 松尾
'************************************************************************

    Dim xSql
	Dim xParameterList
    Dim xRcdCount
    Dim xResultTbl()
    Dim xResultCode
	
	afKenpinCheck = False

	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT * FROM S_仕入伝票HF "
	xSql = xSql & " WHERE S_仕入伝票HF.企業CD = ? "
	xSql = xSql & " AND   S_仕入伝票HF.企業伝票番号 = ? "
	Call xParameterList.AddNumeric(aplngSentakuKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)	    '伝票番号…Numeric(8, 0)

	'SQL実行

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xRcdCount, xResultTbl, "afKenpinCheck(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        '検品済（異常）
        apstrComment = "<CENTER><TABLE><TR><TD class='forMessage'" + apCommentFontsize + ">他ユーザからの更新があったため更新できませんでした。検索処理から再度行ってください。</TD></TR></TABLE></CENTER>"
        %>
		<input type="hidden" id="hidstrComment"     value="<%=apstrComment%>" />
		<input type="hidden" id="hidErrPointFlg"	value="0">
        <%
    Case SQL_DATA_NONE
        '未検品（正常）
        afKenpinCheck = True
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Exit Function
    End Select

	Set xParameterList = Nothing

End function

Function afSyokuzaiShiyouCheck()
'************************************************************************
'*  関数名      : Function afSyokuzaiShiyouCheck
'*  機能概要    : 食材使用可能チェック +マスタ金額を取得
'*  引数        : 
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev.17.12.4  No.17_078 食材検索クエリの参照先テーブル変更 by 矢俣
'*  		    : Rev 18.9.26  No.18_049 タイムアウト・内部エラー改善(s-894) by 松尾み
'************************************************************************

	Dim xSql
	Dim xParameterList
	Dim xstrSysDate
	Dim xListCnt
	Dim xIdx
	Dim xIdx2
	Dim xPara
	Dim xObjSelectItem
	Dim xDenpyoName
    Dim xResultCode
	
	afSyokuzaiShiyouCheck = False
	apstrComment = ""

	Set xParameterList = New ParameterList

	'サブクエリの準備
	Set xObjSelectItem = New Argument_TenpoShiyoShokuzai
	xObjSelectItem.Select_KigyoItem = True	
	xObjSelectItem.Select_ShiiresakiItem = True	
	xObjSelectItem.Select_BaikaItem = True	
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & "  FNC_企業店舗食材.企業食材CD"			'Index:0
	xSql = xSql & " ,FNC_企業店舗食材.企業食材名称"			'Index:1
	xSql = xSql & ",CASE WHEN IsNull(FNC_企業店舗食材.新単価開始日, '9999/99/99') > ?  THEN FNC_企業店舗食材.本部旧売価	"
    xSql = xSql & "      WHEN IsNull(FNC_企業店舗食材.新単価開始日, '9999/99/99') <= ? THEN FNC_企業店舗食材.本部新売価	"
    xSql = xSql & "      ELSE 0	"
    xSql = xSql & "      END AS 本部売価	"	'Index:2
	xSql = xSql & "	,CASE WHEN IsNull(FNC_企業店舗食材.新単価開始日, '9999/99/99') >  ? "
	xSql = xSql & " 	THEN dbo.fn_GetTenpoShiireTanka(FNC_企業店舗食材.本部旧売価 "
	xSql = xSql & "									   ,FNC_企業店舗食材.店舗旧売価 "
	xSql = xSql & "			  						   ,FNC_企業店舗食材.店舗単価適用ﾌﾗｸﾞ "
	xSql = xSql & "		      						   ,VM_店舗仕入単価設定.UP率 "
	xSql = xSql & "			  						   ,VM_店舗仕入単価設定.UP額 "
	xSql = xSql & "			  						   ,VM_店舗仕入単価端数設定.端数処理区分 "
	xSql = xSql & "			  						   ,VM_店舗仕入単価端数設定.端数桁数) "
	xSql = xSql & " 	WHEN IsNull(FNC_企業店舗食材.新単価開始日, '9999/99/99') <=  ? "
	xSql = xSql & " 	THEN dbo.fn_GetTenpoShiireTanka(FNC_企業店舗食材.本部新売価 "
	xSql = xSql & "									   ,FNC_企業店舗食材.店舗新売価 "
	xSql = xSql & "									   ,FNC_企業店舗食材.店舗単価適用ﾌﾗｸﾞ "
	xSql = xSql & "									   ,VM_店舗仕入単価設定.UP率 "
	xSql = xSql & "									   ,VM_店舗仕入単価設定.UP額 "
	xSql = xSql & "									   ,VM_店舗仕入単価端数設定.端数処理区分 "
	xSql = xSql & "									   ,VM_店舗仕入単価端数設定.端数桁数) "
	xSql = xSql & " 	ELSE 0"
	xSql = xSql & " 	END AS 店舗売価"	'Index:3
	Call xParameterList.AddVarchar(apstrShiireDay, 10)			'ヘッダー.仕入日:Varchar(10, 0)
    Call xParameterList.AddVarchar(apstrShiireDay, 10)			'ヘッダー.仕入日:Varchar(10, 0)
	Call xParameterList.AddVarchar(apstrShiireDay, 10)			'ヘッダー.仕入日:Varchar(10, 0)
	Call xParameterList.AddVarchar(apstrShiireDay, 10)			'ヘッダー.仕入日:Varchar(10, 0)
	
	'伝票表示時
	If apintDataPhase = CON_DATA_SHIIRE Or apintDataPhase = CON_DATA_SHIIRE_SABUNHENPI Then
	'仕入伝票一覧、買掛明細照合から遷移（差分・返品伝票）
		xSql = xSql & "  	,S_仕入伝票MF.仕入単価 "	 		'Index:4
		xSql = xSql & "     ,S_仕入伝票MF.店舗仕入単価 "		'Index:5
		xDenpyoName = "S_仕入伝票MF"
	ElseIf apintDataPhase = CON_DATA_YOTEI Or apintDataPhase = CON_DATA_YOTEI_SABUNHENPI Then
	'未検品伝票一覧から遷移時（差分・返品伝票）
		xSql = xSql & "  	,S_入出荷予定伝票MF.仕入単価 "		'Index:4
		xSql = xSql & "     ,S_入出荷予定伝票MF.店舗仕入単価 "	'Index:5
		xDenpyoName = "S_入出荷予定伝票MF"
	Else
		xSql = xSql & " 	,0 "								'Index:4
		xSql = xSql & "     ,0 "								'Index:5
	End If
	
	'違算消込押下判断
	If apintIsanKeshiFlg = "1" Then
		xSql = xSql & "  	,IsNull(S_売上伝票MF.売上単価, '') "		'Index:6
		xSql = xSql & "     ,IsNull(S_売上伝票MF.店舗売上単価, '') "	'Index:7

	Else
		xSql = xSql & ",CASE WHEN IsNull(FNC_企業店舗食材.新単価開始日, '9999/99/99') > ? THEN FNC_企業店舗食材.本部旧売価	"
	    xSql = xSql & "      WHEN IsNull(FNC_企業店舗食材.新単価開始日, '9999/99/99') <= ? THEN FNC_企業店舗食材.本部新売価	"
	    xSql = xSql & "      ELSE 0	"
	    xSql = xSql & "      END AS 本部売価	"	'Index:6
		xSql = xSql & "	,CASE WHEN IsNull(FNC_企業店舗食材.新単価開始日, '9999/99/99') >  ? "
		xSql = xSql & " 	THEN dbo.fn_GetTenpoShiireTanka(FNC_企業店舗食材.本部旧売価 "
		xSql = xSql & "									   ,FNC_企業店舗食材.店舗旧売価 "
		xSql = xSql & "			  						   ,FNC_企業店舗食材.店舗単価適用ﾌﾗｸﾞ "
		xSql = xSql & "		      						   ,VM_店舗仕入単価設定.UP率 "
		xSql = xSql & "			  						   ,VM_店舗仕入単価設定.UP額 "
		xSql = xSql & "			  						   ,VM_店舗仕入単価端数設定.端数処理区分 "
		xSql = xSql & "			  						   ,VM_店舗仕入単価端数設定.端数桁数) "
		xSql = xSql & " 	WHEN IsNull(FNC_企業店舗食材.新単価開始日, '9999/99/99') <=  ? "
		xSql = xSql & " 	THEN dbo.fn_GetTenpoShiireTanka(FNC_企業店舗食材.本部新売価 "
		xSql = xSql & "									   ,FNC_企業店舗食材.店舗新売価 "
		xSql = xSql & "									   ,FNC_企業店舗食材.店舗単価適用ﾌﾗｸﾞ "
		xSql = xSql & "									   ,VM_店舗仕入単価設定.UP率 "
		xSql = xSql & "									   ,VM_店舗仕入単価設定.UP額 "
		xSql = xSql & "									   ,VM_店舗仕入単価端数設定.端数処理区分 "
		xSql = xSql & "									   ,VM_店舗仕入単価端数設定.端数桁数) "
		xSql = xSql & " 	ELSE 0"
		xSql = xSql & " 	END AS 店舗売価"	'Index:7
		Call xParameterList.AddVarchar(apstrShiireDay, 10)			'ヘッダー.仕入日:Varchar(10, 0)
	    Call xParameterList.AddVarchar(apstrShiireDay, 10)			'ヘッダー.仕入日:Varchar(10, 0)
		Call xParameterList.AddVarchar(apstrShiireDay, 10)			'ヘッダー.仕入日:Varchar(10, 0)
		Call xParameterList.AddVarchar(apstrShiireDay, 10)			'ヘッダー.仕入日:Varchar(10, 0)
	End If
	
	xSql = xSql & " FROM "
	xSql = xSql & " ( "
	xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(aplngSentakuKigyoCd,aplngTenpoCD,xObjSelectItem)
	xSql = xSql & ") AS FNC_企業店舗食材 "
	xSql = xSql & " LEFT JOIN VM_店舗仕入単価設定 WITH(NOLOCK)"
	xSql = xSql &   " ON FNC_企業店舗食材.企業CD     = VM_店舗仕入単価設定.企業CD"
	xSql = xSql &  " AND FNC_企業店舗食材.店舗CD     = VM_店舗仕入単価設定.店舗CD"
	xSql = xSql &  " AND FNC_企業店舗食材.企業食材CD = VM_店舗仕入単価設定.企業食材CD"
	xSql = xSql &  " AND FNC_企業店舗食材.仕入先CD   = VM_店舗仕入単価設定.仕入先CD"
	xSql = xSql &  " AND VM_店舗仕入単価設定.開始日 <=  ? "
	xSql = xSql &  " AND VM_店舗仕入単価設定.終了日 >  ? "
	Call xParameterList.AddVarchar(apstrShiireDay, 10)			'ヘッダー.仕入日:Varchar(10, 0)
	Call xParameterList.AddVarchar(apstrShiireDay, 10)			'ヘッダー.仕入日:Varchar(10, 0)
	
	xSql = xSql & " LEFT JOIN VM_店舗仕入単価端数設定 WITH(NOLOCK)"
	xSql = xSql &   " ON FNC_企業店舗食材.企業CD = VM_店舗仕入単価端数設定.企業CD"
	xSql = xSql &  " AND FNC_企業店舗食材.店舗CD = VM_店舗仕入単価端数設定.店舗CD"
	
	If apintDataPhase = CON_DATA_SHIIRE Or apintDataPhase = CON_DATA_SHIIRE_SABUNHENPI Or apintDataPhase = CON_DATA_YOTEI Or apintDataPhase = CON_DATA_YOTEI_SABUNHENPI Then
	'仕入伝票一覧、買掛明細照合、未検品一覧から遷移
		xSql = xSql & " LEFT JOIN " & xDenpyoName & " WITH(NOLOCK)"
		xSql = xSql & " 	   ON 	FNC_企業店舗食材.企業CD       = " & xDenpyoName & ".企業CD	"
		xSql = xSql & " 	  AND	FNC_企業店舗食材.企業食材CD   = " & xDenpyoName & ".企業食材CD"
	End If
	
	If apintIsanKeshiFlg = "1" Then
	'違算消込押下時
		  xSql = xSql & " LEFT JOIN  S_売上伝票MF WITH(NOLOCK)"
		  xSql = xSql & " 	   ON  " & xDenpyoName & ".企業CD       = S_売上伝票MF.企業CD	"
		  xSql = xSql & " 	  AND  " & xDenpyoName & ".企業伝票番号 = S_売上伝票MF.企業伝票番号"
		  xSql = xSql & " 	  AND  " & xDenpyoName & ".行番号       = S_売上伝票MF.行番号"
	End If
	
	xSql = xSql & " WHERE  FNC_企業店舗食材.企業CD = ? "
	xSql = xSql & "   AND  FNC_企業店舗食材.店舗CD = ? "
	xSql = xSql & "   AND  FNC_企業店舗食材.仕入先CD = ? "
	xSql = xSql & "   AND  FNC_企業店舗食材.開始日 <= ? "
	xSql = xSql & "   AND  FNC_企業店舗食材.終了日 > ? "
	Call xParameterList.AddNumeric(aplngSentakuKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngTenpoCD, 4, 0)	        '店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(aplngShiiresakiCD, 8, 0)	    '仕入先CD…Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrShiireDay, 10)	        '開始日…Varchar(10)
	Call xParameterList.AddVarchar(apstrShiireDay, 10)	        '終了日…Varchar(10)
	
	If apintDataPhase = CON_DATA_SHIIRE Or apintDataPhase = CON_DATA_SHIIRE_SABUNHENPI Or apintDataPhase = CON_DATA_YOTEI Or apintDataPhase = CON_DATA_YOTEI_SABUNHENPI Then
		xSql = xSql & "   AND " & xDenpyoName & ".企業伝票番号 = ? "
		If apintDataPhase = CON_DATA_SHIIRE_SABUNHENPI Or apintDataPhase = CON_DATA_YOTEI_SABUNHENPI Then
			Call xParameterList.AddNumeric(aplngMotoDenpyoNum, 8, 0)	'元伝票番号…Numeric(8, 0
		Else
			Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)		'伝票番号…Numeric(8, 0)
		End If
	End If
	
	For xIdx = 0 To ubound(aparrMeisaiSyokuzaiList)
	    If (xIdx = 0) Then
	        xPara = "?"
	    Else
	       xPara = xPara & ",?"
	    End If
	    Call xParameterList.AddVarchar(aparrMeisaiSyokuzaiList(xIdx), 13)
	Next
	xSql = xSql & "    AND FNC_企業店舗食材.企業食材CD In (" & xPara & ")"
	
	If apintDataPhase = CON_DATA_SHIIRE Or apintDataPhase = CON_DATA_SHIIRE_SABUNHENPI Or apintDataPhase = CON_DATA_YOTEI Or apintDataPhase = CON_DATA_YOTEI_SABUNHENPI Then
		xSql = xSql & "   ORDER BY " & xDenpyoName & ".行番号"
	End If

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xListCnt, apSyokuzaiFlgMMoneyList, "afSyokuzaiShiyouCheck(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'明細部の食材と取得した食材を比較
		For xIdx = 0 To ubound(aparrMeisaiSyokuzaiList)
			If aparrTuikaFlg(xIdx) = "9" Then
				Exit For
			End If
			For xIdx2 = 0 To ubound(apSyokuzaiFlgMMoneyList,2)
				if aparrMeisaiSyokuzaiList(xIdx) = apSyokuzaiFlgMMoneyList(0,xIdx2) Then
		    		Exit For
				Else
					if xIdx2 = ubound(apSyokuzaiFlgMMoneyList,2) Then
						if apstrComment = "" Then
							apstrComment = "<CENTER><TABLE><TR><TD class='forMessage'" + apCommentFontsize + ">食材CD：" + aparrMeisaiSyokuzaiList(xIdx) + "  食材名称：" + aparrMeisaiSyokuzaiNameList(xIdx)
						Else
							apstrComment = apstrComment + "</TD></TR><TR><TD class='forMessage'" + apCommentFontsize + ">食材CD：" + aparrMeisaiSyokuzaiList(xIdx) + "  食材名称：" + aparrMeisaiSyokuzaiNameList(xIdx)
						End If
					End If
				End If
			Next
		Next
    Case SQL_DATA_NONE
		For xIdx = 0 To ubound(aparrMeisaiSyokuzaiList)
			If aparrTuikaFlg(xIdx) = "9" Then
				Exit For
			End If
			
			if apstrComment = "" Then
				apstrComment = "<CENTER><TABLE><TR><TD class='forMessage'" + apCommentFontsize + ">食材CD：" + aparrMeisaiSyokuzaiList(xIdx) + "  食材名称：" + aparrMeisaiSyokuzaiNameList(xIdx)
			Else
				apstrComment = apstrComment + "</TD></TR><TR><TD class='forMessage'" + apCommentFontsize + ">食材CD：" + aparrMeisaiSyokuzaiList(xIdx) + "  食材名称：" + aparrMeisaiSyokuzaiNameList(xIdx)
			End If
		Next
	
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select

	Set xParameterList = Nothing
	
	If apstrComment <> "" Then
		apstrComment = apstrComment + " は、指定の店舗、仕入先では使用できません。</TD></TR></TABLE></CENTER>"	%>
		<input type="hidden" id="hidstrComment"      value="<%=apstrComment%>" />
		<input type="hidden" id="hidErrPointFlg"	value="0">
<%	End If
	afSyokuzaiShiyouCheck = true

End function


Function afSyokuzaiSyoninCheck()
'************************************************************************
'*  関数名      : Function afSyokuzaiSyoninCheck
'*  機能概要    : 食材承認済みチェック
'*  引数        : 
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************

	Dim xSql
	Dim xParameterList
	Dim xListCnt
	Dim xList()
	Dim xSyokuDateList()
	Dim xintGyosu
	Dim xIdx
	Dim xStatusDataNone
	Dim xIdx2
    Dim xResultCode
	afSyokuzaiSyoninCheck = False
	xintGyosu = ""
	
	
	'▼食材マスタ単価チェック
	If apintDataPhase = CON_DATA_SHIIRE Or apintDataPhase = CON_DATA_SHIIRE_SABUNHENPI Or apintDataPhase = CON_DATA_YOTEI Or apintDataPhase = CON_DATA_YOTEI_SABUNHENPI Then
	'【伝票訂正時&差分・返品伝票登録時】---------------------------------------------------
		For xIdx = 0 To 5  '明細仕入単価・店舗単価
			If aparrTuikaFlg(xIdx) = "9" Then Exit For End If
			If aparrSyokuchiList(xIdx) <> "1" And aparrSoubahinList(xIdx) <> "2" Then
				'企業仕入先：伝票単価制御区分:承認済み単価のみ許可時メッセージ
				if Clng(aparrTanka(xIdx)) <> Clng(apSyokuzaiFlgMMoneyList(2,xIdx)) And Clng(aparrTanka(xIdx)) <> Clng(apSyokuzaiFlgMMoneyList(4,xIdx)) And Clng(aparrTenpoTanka(xIdx)) <> Clng(apSyokuzaiFlgMMoneyList(6,xIdx)) Then
					apstrMsg = apstrMsg & "<TR><TD class='forMessage'" & apCommentFontsize & ">" & aparrGyoNum(xIdx) & "行目　</TD>"
					apstrMsg = apstrMsg & "<TD class='forMessage'" & apCommentFontsize & ">食材CD：" & aparrMeisaiSyokuzaiList(xIdx) & "、</TD>"
					If Not cfEqDeviceType(G_CON_DEVICE_PC) Then apstrMsg = apstrMsg & "</TR><TR><TD></TD>" End If
					apstrMsg = apstrMsg & "<TD class='forMessage'" & apCommentFontsize & ">食材名称：" & aparrMeisaiSyokuzaiNameList(xIdx) & "</TD></TR>"
				elseif Clng(aparrTenpoTanka(xIdx)) <> Clng(apSyokuzaiFlgMMoneyList(3,xIdx)) And Clng(aparrTenpoTanka(xIdx)) <> Clng(apSyokuzaiFlgMMoneyList(5,xIdx)) And Clng(aparrTenpoTanka(xIdx)) <> Clng(apSyokuzaiFlgMMoneyList(7,xIdx)) Then
					apstrMsg = apstrMsg & "<TR><TD class='forMessage'" & apCommentFontsize & ">" & aparrGyoNum(xIdx) & "行目　</TD>"
					apstrMsg = apstrMsg & "<TD class='forMessage'" & apCommentFontsize & ">食材CD：" & aparrMeisaiSyokuzaiList(xIdx) & "、</TD>"
			 		If Not cfEqDeviceType(G_CON_DEVICE_PC) Then apstrMsg = apstrMsg & "</TR><TR><TD></TD>" End If
			 		apstrMsg = apstrMsg & "<TD class='forMessage'" & apCommentFontsize & ">食材名称：" & aparrMeisaiSyokuzaiNameList(xIdx) & "</TD></TR>"
				end if
				
				'ラストメッセージ
				if Clng(aparrTanka(xIdx)) <> Clng(apSyokuzaiFlgMMoneyList(2,xIdx)) Then
					apstrLastMsg = apstrLastMsg & "<TR><TD class='forMessage'" & apCommentFontsize & ">" & aparrGyoNum(xIdx) & "行目　</TD>"
					apstrLastMsg = apstrLastMsg & "<TD class='forMessage'" & apCommentFontsize & ">食材CD：" & aparrMeisaiSyokuzaiList(xIdx) & "、</TD>"
					If Not cfEqDeviceType(G_CON_DEVICE_PC) Then apstrLastMsg = apstrLastMsg & "</TR><TR><TD></TD>" End If
					apstrLastMsg = apstrLastMsg & "<TD class='forMessage'" & apCommentFontsize & ">食材名称：" & aparrMeisaiSyokuzaiNameList(xIdx) & "</TD></TR>"
				elseif Clng(aparrTenpoTanka(xIdx)) <> Clng(apSyokuzaiFlgMMoneyList(3,xIdx)) Then
					apstrLastMsg = apstrLastMsg & "<TR><TD class='forMessage'" & apCommentFontsize & ">" & aparrGyoNum(xIdx) & "行目　</TD>"
					apstrLastMsg = apstrLastMsg & "<TD class='forMessage'" & apCommentFontsize & ">食材CD：" & aparrMeisaiSyokuzaiList(xIdx) & "、</TD>"
			 		If Not cfEqDeviceType(G_CON_DEVICE_PC) Then apstrLastMsg = apstrLastMsg & "</TR><TR><TD></TD>" End If
			 		apstrLastMsg = apstrLastMsg & "<TD class='forMessage'" & apCommentFontsize & ">食材名称：" & aparrMeisaiSyokuzaiNameList(xIdx) & "</TD></TR>"
				End If
			End If
		Next
	Else
	'【新規伝票登録時】---------------------------------------------------
		For xIdx = 0 To 5  '明細仕入単価・店舗単価
			If aparrTuikaFlg(xIdx) = "9" Then Exit For End If
			For xIdx2 = 0 To ubound(apSyokuzaiFlgMMoneyList,2)	'本部売価・店舗売価
				 If	aparrMeisaiSyokuzaiList(xIdx) = apSyokuzaiFlgMMoneyList(0,xIdx2) Then
					If (Ccur(aparrTanka(xIdx)) <> Ccur(apSyokuzaiFlgMMoneyList(2,xIdx2)))  And aparrSyokuchiList(xIdx) <> "1" And aparrSoubahinList(xIdx) <> "2" Then
						'企業仕入先：伝票単価制御区分:承認済み単価のみ許可時メッセージ
						apstrMsg = apstrMsg & "<TR><TD class='forMessage'" & apCommentFontsize & ">" & aparrGyoNum(xIdx) & "行目　</TD>"
						apstrMsg = apstrMsg & "<TD class='forMessage'" & apCommentFontsize & ">食材CD：" & aparrMeisaiSyokuzaiList(xIdx) & "、</TD>"
						If Not cfEqDeviceType(G_CON_DEVICE_PC) Then apstrMsg = apstrMsg & "</TR><TR><TD></TD>" End If
						apstrMsg = apstrMsg & "<TD class='forMessage'" & apCommentFontsize & ">食材名称：" & aparrMeisaiSyokuzaiNameList(xIdx) & "</TD></TR>"
						
						'ラストメッセージ
						apstrLastMsg = apstrMsg
		 			ElseIf Ccur(aparrTenpoTanka(xIdx)) <> Ccur(apSyokuzaiFlgMMoneyList(3,xIdx2)) And aparrTenpoKingaku(xIdx) <> 0  And aparrSyokuchiList(xIdx) <> "1" And aparrSoubahinList(xIdx) <> "2"Then
			 			'企業仕入先：伝票単価制御区分:承認済み単価のみ許可時メッセージ
			 			apstrMsg = apstrMsg & "<TR><TD class='forMessage'" & apCommentFontsize & ">" & aparrGyoNum(xIdx) & "行目　</TD>"
			 			apstrMsg = apstrMsg & "<TR><TD class='forMessage'" & apCommentFontsize & ">食材CD：" & aparrMeisaiSyokuzaiList(xIdx) & "、</TD>"
			 			If Not cfEqDeviceType(G_CON_DEVICE_PC) Then apstrMsg = apstrMsg & "</TR><TR><TD></TD>" End If
			 			apstrMsg = apstrMsg & "<TD class='forMessage'" & apCommentFontsize & ">食材名称：" & aparrMeisaiSyokuzaiNameList(xIdx) & "</TD></TR>"
						
						'ラストメッセージ
						apstrLastMsg = apstrMsg
					End If
					Exit For
				End If
			Next
		Next
	End If
	
	If apstrMsg = "" Then 
		afSyokuzaiSyoninCheck = True
		Exit Function
	End If
	
	'▼伝票単価制御区分の取得
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & "  伝票単価制御区分 "
	xSql = xSql & " FROM M_企業仕入先 "
	xSql = xSql & " WHERE 企業CD = ? "
	xSql = xSql & "   AND 仕入先CD = ? "
	Call xParameterList.AddNumeric(aplngSentakuKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngShiiresakiCD, 8, 0)	    '仕入先CD…Numeric(8, 0)
	
	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xListCnt, xList, "afSyokuzaiSyoninCheck(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		If xList(0,0) = "0" Then
			apstrComment = "<CENTER><TABLE><TR><TD class='forMessage'" + apCommentFontsize + apMsgColspan + " >承認済み単価のみ登録および修正可能です。</TD></TR>"
			apstrComment = apstrComment + "<TR><TD class='forMessage'" + apCommentFontsize + apMsgColspan + " >※以下、承認済み単価でない食材</TD></TR>"
			apstrComment = apstrComment + apstrMsg
			apstrComment = apstrComment + "</TABLE></CENTER>"
			%>
			<input type="hidden" id="hidstrComment"      value="<%=apstrComment%>" />
			<input type="hidden" id="hidErrPointFlg"	value="0">
		<%
		End If 
    Case SQL_DATA_NONE
        apintResult = G_CON_RESULT_CODE_NO_DATA
		Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select

	
	Set xParameterList = Nothing
	afSyokuzaiSyoninCheck = true

End function


Function afSyukkaKakuteiIsan_Check()
'************************************************************************
'*  関数名      : Function afSyukkaKakuteiIsan_Check
'*  機能概要    : 出荷確定、違算、マスタ存在チェック
'*  引数        : 
'*  戻り値      : True:存在する False:存在しない
'*  備考        : 
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev.17.4.4   No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554)  by 力久
'************************************************************************

	Dim xSql
	Dim xParameterList
	Dim xstrSysDate
	Dim xSyukkaKakuteiIsanList()
	Dim xList()
	Dim xListCnt
	Dim xstrShiireGatsudo
	Dim xstrUriageGatsudo
    Dim xResultCode
	
	afSyukkaKakuteiIsan_Check = False

	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 	M_企業仕入先.伝票制御区分"
	xSql = xSql & " 	,M_企業仕入先.検品制御区分 "
	xSql = xSql & " 	,M_企業仕入先.締日"
	xSql = xSql & " FROM "
	xSql = xSql & " 	M_企業仕入先 "
	xSql = xSql & " WHERE M_企業仕入先.企業CD = ? "
	xSql = xSql & " AND   M_企業仕入先.仕入先CD = ? "
	Call xParameterList.AddNumeric(aplngSentakuKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngShiiresakiCD, 8, 0)	    '仕入先CD…Numeric(8, 0)

	'SQL実行

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xListCnt, xSyukkaKakuteiIsanList, "afSyukkaKakuteiIsan_Check(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		apintResult = G_CON_RESULT_CODE_NO_DATA
		Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select

	Set xParameterList = Nothing
	
	'伝票制御区分が制御なし以外 または 検品制御区分が制御なし以外 または 新規伝票登録以外
	If CLng(xSyukkaKakuteiIsanList(0,0)) <> 0 Or CLng(xSyukkaKakuteiIsanList(1,0)) <> 0 Or apintDefault_DispFlg <> 0 Then
	
		Set xParameterList = New ParameterList
	
		xSql = ""
		xSql = xSql & "SELECT"
		xSql = xSql & " 	 伝票合計金額 + 伝票外税消費税金額 AS 売上伝票合計金額 "
		xSql = xSql & " 	,店舗伝票合計金額 + 店舗伝票外税消費税金額 AS 売上伝票店舗合計金額 "
		xSql = xSql & " 	,売上日"
		xSql = xSql & " FROM "
		xSql = xSql & " 	S_売上伝票HF "
		xSql = xSql & " WHERE 企業CD = ? "
		xSql = xSql & " AND   企業伝票番号 = ? "
		Call xParameterList.AddNumeric(aplngSentakuKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
		Call xParameterList.AddNumeric(aplngDenpyoNum, 8, 0)  	    '伝票番号…Numeric(8, 0)

		'SQL実行
        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xListCnt, xList, "afSyukkaKakuteiIsan_Check(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
			'▼データが存在する
			'精算仕入日月度
			Call csGetGetudo(apstrSeisanShiireDay, apintKessanDay, apintGatsudoFlg, xstrShiireGatsudo)
			'売上日月度
			Call csGetGetudo(xList(2,0), apintKessanDay, apintGatsudoFlg, xstrUriageGatsudo)
			
			'伝票制御区分が双方伝票確定時の場合
			If CLng(xSyukkaKakuteiIsanList(0,0)) > 1 Then
				'ヘッダー.伝票合計金額 <> 売上伝票合計金額 または ヘッダー.店舗伝票合計金額 <> 売上伝票店舗合計金額
				If aplngSumDenpyoMoneyIn <>  Clng(xList(0,0)) Or aplngTenpoSumDenpyoMoneyIn <>  Clng(xList(1,0)) Then
					If apstrComment <> "" Then apstrComment = apstrComment + "<br>" End If
					apstrComment = "この伝票は違算が発生する為確定することができません。<br>金額を確認してください。"
					%>
						<input type="hidden" id="hidstrComment"      value="<%=apstrComment%>" />
						<input type="hidden" id="hidErrPointFlg"	value="0">
					<%
				'または 精算仕入日の月度 <> 売上日の月度
				ElseIf xstrShiireGatsudo <> xstrUriageGatsudo Then
					If apstrComment <> "" Then apstrComment = apstrComment + "<br>" End If
					apstrComment = "この伝票は違算が発生する為確定できません。<br>精算仕入日を確認してください。"
					%>
						<input type="hidden" id="hidstrComment"      value="<%=apstrComment%>" />
						<input type="hidden" id="hidErrPointFlg"	value="0">
					<%
				End If
			End If

        Case SQL_DATA_NONE
			Set xParameterList = Nothing
			'検品制御区分:未出荷時は検品不可の場合
			If CLng(xSyukkaKakuteiIsanList(1,0)) = 1 Then
				If apstrComment <> "" Then apstrComment = apstrComment + "<br>" End If
				apstrComment = "この伝票は仕入先が出荷確定していない為検品できません。"
				%>
				<input type="hidden" id="hidstrComment"      value="<%=apstrComment%>" />
				<input type="hidden" id="hidErrPointFlg"	value="0">
				<%
				afSyukkaKakuteiIsan_Check = true
				Exit Function
			End If
        Case Else
            'SQL_NG
            apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
			Set xParameterList = Nothing
			Exit Function
        End Select

		Set xParameterList = Nothing

	End If

	afSyukkaKakuteiIsan_Check = true

End function

sub asUpdData()
'************************************************************************
'*  関数名　　: asUpdData
'*  機能概要　: ﾃﾞｰﾀの更新
'*  引数　　　: 
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 13. 2. 1 新規作成 by 安田
'*            : Rev 16.6.2   No.16_007 ホンダ開発(#208) by 藤本
'*            : Rev 18.6.15   No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'************************************************************************
Dim apstrDenpyoDataH	'元企業伝票番号(8),店舗CD(4),部門CD(4),仕入先CD(8),科目CD(8),仕入日(10),精算仕入日(10),伝票区分(1),支払区分(1),営業所CD(3)
						',発注日(10),仕入先伝票番号(8),検品区分(1),摘要設定(1),配送ﾊﾟﾀｰﾝCD(4),消費税率(2,1),伝票内税消費税金額(8),店舗伝票内税消費税金額(8)
Dim apstrDenpyoKingakuH '追加ﾌﾗｸﾞ(1),合計金額(8,1),外税対象金額(8,1),外税消費税金額(8,1),店舗合計金額(8,1),店舗外税対象金額(8,1),店舗外税消費税金額(8,1)
Dim apstrDenpyoBikoH    '企業側備考(100)
Dim apstrDenpyoDataM	'企業食材CD(13),業者食材CD(13),発注数量(10,1),出荷数量(10,1),単価(9),店舗単価(9) ,摘要CD(4,1)
Dim apstrDenpyoKingakuM	'追加ﾌﾗｸﾞ(1),行番号(2),仕入数量(10,1),金額(8,1),店舗金額(8,1)
Dim apstrDenpyoTekiyoM  '摘要文言(60)

Dim xIdx				'ｶｳﾝﾀ
Dim apobjCommand		'ｺﾏﾝﾄﾞ

Dim xlngDenSumKingaku		'伝票合計金額
Dim xlngTenDenSumKingaku	'店舗伝票合計金額

	'確定処理開始
'	Call asPutUserActionLog_Kakutei_Start(agintTsuika)
	
	'桁数分0埋め
	'元企業伝票番号(8)
	aplngMotoDenpyoNum = right("00000000" & aplngMotoDenpyoNum ,8)
	'店舗CD(4)
	aplngTenpoCD = right("0000" & aplngTenpoCD , 4)
	'部門CD(4)
	apintBumonCD = right("0000" & apintBumonCD , 4)
	'仕入先CD(8)
	aplngShiiresakiCD = right("00000000" & aplngShiiresakiCD , 8)
	'科目CD(8)
	aplngKamokuCD = right("00000000" & aplngKamokuCD , 8)
	
	'[営業所]
	apintEigyousyoCD = right("000" & apintEigyousyoCD , 3 )
	'[配送ﾊﾟﾀｰﾝCD]
	aplngHaisouPatternCD = right("0000" & aplngHaisouPatternCD , 4 )
	'[消費税率]
	apintSyouhizeiritu = right("00" & apintSyouhizeiritu , 2 )
	'[伝票内税消費税金額]
	if aplngUtizeiSyouhizeiMoney < 0 then
		aplngUtizeiSyouhizeiMoney = "-" & cfZeroFmt(aplngUtizeiSyouhizeiMoney*(-1),7)
	else
		aplngUtizeiSyouhizeiMoney = cfZeroFmt(aplngUtizeiSyouhizeiMoney,8)
	end if
	'[店舗伝票内税消費税金額]
	if aplngTenpoUtizeiSyouhizeiMoney < 0 then
		aplngTenpoUtizeiSyouhizeiMoney = "-" & cfZeroFmt(aplngTenpoUtizeiSyouhizeiMoney*(-1),7)
	else
		aplngTenpoUtizeiSyouhizeiMoney = cfZeroFmt(aplngTenpoUtizeiSyouhizeiMoney,8)
	end if
	
	'合計金額(8,1)
	xlngDenSumKingaku = Clng(aplngDenSumMoney)
	if xlngDenSumKingaku < 0 then
		xlngDenSumKingaku = "-" & cfZeroFmt(xlngDenSumKingaku*(-1),8)
	else
		xlngDenSumKingaku = "+" & cfZeroFmt(xlngDenSumKingaku,8)
	end if
	'外税対象金額(8,1)
	if aplngSumSotozei < 0 then
		aplngSumSotozei = "-" & cfZeroFmt(aplngSumSotozei*(-1),8)
	else
		aplngSumSotozei = "+" & cfZeroFmt(aplngSumSotozei,8)
	end if
	'外税消費税金額(8,1)
	if aplngSotozeiSyouhizei < 0 then
		aplngSotozeiSyouhizei = "-" & cfZeroFmt(aplngSotozeiSyouhizei*(-1),8)
	else
		aplngSotozeiSyouhizei = "+" & cfZeroFmt(aplngSotozeiSyouhizei,8)
	end if
	'店舗合計金額(8,1)
	xlngTenDenSumKingaku = Clng(aplngTenDenSumMoney)
	if xlngTenDenSumKingaku < 0 then
		xlngTenDenSumKingaku = "-" & cfZeroFmt(xlngTenDenSumKingaku*(-1),8)
	else
		xlngTenDenSumKingaku = "+" & cfZeroFmt(xlngTenDenSumKingaku,8)
	end if
	'店舗外税対象金額(8,1)
	if aplngTenpoSumSotozei < 0 then
		aplngTenpoSumSotozei = "-" & cfZeroFmt(aplngTenpoSumSotozei*(-1),8)
	else
		aplngTenpoSumSotozei = "+" & cfZeroFmt(aplngTenpoSumSotozei,8)
	end if
	'店舗外税消費税金額(8,1)
	if aplngTenpoSotozeiSyouhizei < 0 then
		aplngTenpoSotozeiSyouhizei = "-" & cfZeroFmt(aplngTenpoSotozeiSyouhizei*(-1),8)
	else
		aplngTenpoSotozeiSyouhizei = "+" & cfZeroFmt(aplngTenpoSotozeiSyouhizei,8)
	end if
	
	'仕入先伝票番号(8)
	aplngShiireDenpyoNum = right("00000000" & aplngShiireDenpyoNum , 8)


	'桁数分空白埋め
	'発注日(10)
	apstrHacchuDay = right(Space(10) & apstrHacchuDay,10)
	
	
	'ﾍｯﾀﾞｰﾃﾞｰﾀｾｯﾄ
	apstrDenpyoDataH = aplngMotoDenpyoNum & aplngTenpoCD & apintBumonCD & aplngShiiresakiCD & aplngKamokuCD 
	apstrDenpyoDataH = apstrDenpyoDataH & apstrShiireDay & apstrSeisanShiireDay & apintDenpyoKubun & apintShiharaiKubun & apintEigyousyoCD
	apstrDenpyoDataH = apstrDenpyoDataH	& apstrHacchuDay & aplngShiireDenpyoNum & spintKenpinKubun & apintTekiyouSettei
	apstrDenpyoDataH = apstrDenpyoDataH	& aplngHaisouPatternCD & apintSyouhizeiritu & aplngUtizeiSyouhizeiMoney & aplngTenpoUtizeiSyouhizeiMoney
	
	apstrDenpyoKingakuH = apintTuikaFlg & xlngDenSumKingaku & aplngSumSotozei & aplngSotozeiSyouhizei
	apstrDenpyoKingakuH = apstrDenpyoKingakuH & xlngTenDenSumKingaku & aplngTenpoSumSotozei & aplngTenpoSotozeiSyouhizei
	
	apstrDenpyoBikoH = apstrKigyoBiko
	
	'明細部ﾃﾞｰﾀｾｯﾄ
	for xIdx = 0 to 5
		'発注数量(10,1)
		if aparrHatyuNum(xIdx) < 0 then
			aparrHatyuNum(xIdx) = "-" & cfZeroFmt(aparrHatyuNum(xIdx)*(-1000),10)
		else
			aparrHatyuNum(xIdx) = "+" & cfZeroFmt(aparrHatyuNum(xIdx)*1000,10)
		end if
		'出荷数量(10,1)
		if aparrSyukkaNum(xIdx) < 0 then
			aparrSyukkaNum(xIdx) = "-" & cfZeroFmt(aparrSyukkaNum(xIdx)*(-1000),10)
		else
			aparrSyukkaNum(xIdx) = "+" & cfZeroFmt(aparrSyukkaNum(xIdx)*1000,10)
		end if			

		apstrDenpyoDataM = apstrDenpyoDataM & _
						   right("             " & aparrMeisaiSyokuzaiList(xIdx),13) & _
						   right("             " & aparrGyosyaSyokuzaiCD(xIdx),13) & _
						   aparrHatyuNum(xIdx) & _
						   aparrSyukkaNum(xIdx) & _
						   cfZeroFmt(aparrTanka(xIdx)*100,9) & _
						   cfZeroFmt(aparrTenpoTanka(xIdx)*100,9) &_
						   cfZeroFmt(aparrTekiyoCD(xIdx),4)	

        'ソフメリ区分が１の場合はソフメリ用項目も追加する
        If apintSoftoMerit_UseFlg = P_CON_FLG_SOFTOMERIT_USE_KIGYO_EXIST Then
            apstrDenpyoDataM = apstrDenpyoDataM & _
                                "000000000000" & _
                               RIGHT("          " & aparrJisshiDate(xIdx),10) &_
                               RIGHT("00000000" & aparrTeikyoTimeCode(xIdx),8) &_
                               RIGHT("                              " & aparrShokusyuName(xIdx),30) &_
                               RIGHT("                                                            " & aparrRyoriName(xIdx),60) & _
                               RIGHT("00" & aparrKowakeRecNumList(xIdx), 2)
        Else    
            '使用日利用の場合
            If apintUsingDateFlg <> P_CON_FLG_USINGDATE_NO_USE Then
                apstrDenpyoDataM = apstrDenpyoDataM & _
                                "000000000000" & _
                               RIGHT("          " & aparrJisshiDate(xIdx),10) &_
                               RIGHT("00000000" ,8) &_
                               RIGHT("                              " ,30) &_
                               RIGHT("                                                            " ,60) & _
                               RIGHT("00" & aparrKowakeRecNumList(xIdx), 2)
            Else
                'ソフメリ：OFF　使用日利用：OFF　小分け入力利用区分：ON　の場合
                If apintKowakeNyuryokuRiyouFlg <> P_CON_KOWAKE_NYURYOKU_RIYOU_KUBUN_NOTUSE Then
                    apstrDenpyoDataM = apstrDenpyoDataM & _
                                    "000000000000" & _
                                   RIGHT("          ",10) &_
                                   RIGHT("00000000" ,8) &_
                                   RIGHT("                              " ,30) &_
                                   RIGHT("                                                            " ,60) & _
                                   RIGHT("00" & aparrKowakeRecNumList(xIdx), 2)
                End If
            End If
        End If               

		'仕入数量   
		if aparrShiireNum(xIdx) < 0 then
			aparrShiireNum(xIdx) = "-" & cfZeroFmt(aparrShiireNum(xIdx)*(-1000),10)
		else
			aparrShiireNum(xIdx) = "+" & cfZeroFmt(aparrShiireNum(xIdx)*1000,10)
		end if	
		'金額
		if aparrKingaku(xIdx) < 0 then
			aparrKingaku(xIdx) = "-" & cfZeroFmt(aparrKingaku(xIdx)*(-1),8)
		else
			aparrKingaku(xIdx) = "+" & cfZeroFmt(aparrKingaku(xIdx),8)
		end if
		'店舗金額
		if aparrTenpoKingaku(xIdx) < 0 then
			aparrTenpoKingaku(xIdx) = "-" & cfZeroFmt(aparrTenpoKingaku(xIdx)*(-1),8)
		else
			aparrTenpoKingaku(xIdx) = "+" & cfZeroFmt(aparrTenpoKingaku(xIdx),8)
		end if			
		
		apstrDenpyoKingakuM = apstrDenpyoKingakuM & _
						 trim(aparrTuikaFlg(xIdx)) & _
						 cfZeroFmt(aparrGyoNum(xIdx),2) & _
						 aparrShiireNum(xIdx) & _
						 aparrKingaku(xIdx) & _
						 aparrTenpoKingaku(xIdx)
		
		apstrDenpyoTekiyoM = apstrDenpyoTekiyoM & _
							 right(Space(60) & aparrTekiyoMongon(xIdx),60)
	next
	'▼▼▼トランザクション開始▼▼▼
	objConn.BeginTrans
	
	if apintTuikaFlg = 2 Or apintTuikaFlg = 3 then
		'伝票番号取得
		If Not(asUpdDenpyoNo()) Then
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
		    Call asSetErrResult()
		End If
	else
		agcurDenpyoNo = aplngDenpyoNum
	end if
	'***** ｺﾐｯﾄ *****
	objConn.CommitTrans
	'▲▲▲トランザクション終了▲▲▲
	
	
	'ｵﾌﾞｼﾞｪｸﾄ生成
	Set apobjCommand = Server.CreateObject ("ADODB.Command")
	
	's_仕入伝票更新処理
	With apobjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = "PS_仕入伝票更新2014"  

		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("R_value",3,4)									'戻り値
		.Parameters.Append .CreateParameter("KigyoCd",3,1,,aplngSentakuKigyoCd)				'企業CD
		.Parameters.Append .CreateParameter("KigyoDenpyoNo",3,1,,agcurDenpyoNo)				'企業伝票番号
		.Parameters.Append .CreateParameter("DenpyoDataH",200,1,99,apstrDenpyoDataH)		'ﾍｯﾀﾞｰﾃﾞｰﾀ                    
		.Parameters.Append .CreateParameter("DenpyoKingakuH",200,1,55,apstrDenpyoKingakuH)	'ﾍｯﾀﾞｰﾃﾞｰﾀ（更新）                    
		.Parameters.Append .CreateParameter("DenpyoBikoKbn", 200, 1, 1, aglngBikoDispKbn)	'ﾍｯﾀﾞﾃﾞｰﾀ(備考表示区分)                    
		.Parameters.Append .CreateParameter("DenpyoBikoH",200,1,100,apstrDenpyoBikoH)		'ﾍｯﾀﾞｰﾃﾞｰﾀ（備考）    
		.Parameters.Append .CreateParameter("DenpyoDataM",200,1,1338,apstrDenpyoDataM)		'明細ﾃﾞｰﾀ                    
		.Parameters.Append .CreateParameter("DenpyoKingakuM",200,1,288,apstrDenpyoKingakuM)	'明細ﾃﾞｰﾀ（更新）                    
		.Parameters.Append .CreateParameter("DenpyoTekiyoM",200,1,360,apstrDenpyoTekiyoM)	'明細ﾃﾞｰﾀ（摘要文言）                    
		.Parameters.Append .CreateParameter("UserID",200,1,8,apstrLogonUserId)				'ﾕｰｻﾞｰID
		.Parameters.Append .CreateParameter("LastUpd",200,1,19,agstrLastUpd)				'最終更新日付
                    
		'実行
		.Execute	
	end with
	'エラーｺｰﾄﾞｾｯﾄ
	agintError = apobjCommand.Parameters("R_value").value
	'エラーチェック
	if agintError=0 and agintError<>"" then
	    'エラーなし
	    call asKoushinMessage()

	else
		'エラー発生
		call asErrorMessage(agintError)

	end if
	
end sub

Sub asErrorMessage(xErrCd)
'************************************************************************
'*	関数名			: Sub asErrorHTML_Webkit() 001
'*	機能概要		: エラー文作成(Webkit向け)
'*	引数			: xErrCd : エラーコード
'*	備考			:
'*	更新履歴		: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
	Dim xMsg
	xMsg = ""
	Select Case xErrCd
	case "1"
		xMsg="マスタに必要なデータが存在しませんでした"
	case "11"
		xMsg="対象伝票がありません。<BR>再度検索してください"
	case "2"
		xMsg="コントロールマスタに必要なデータが存在しませんでした"
	case "50"
		xMsg="この伝票は違算が発生する為確定できません<BR>金額,精算仕入日を確認してください"
	case "60"
		xMsg="この伝票は仕入先が出荷確定していない為検品できません"
	case "100"
	'M_企業データなし
		xMsg="企業マスタに必要なデータが存在しませんでした"
	case "200"
	'M_店舗データなし
		xMsg="店舗マスタに必要なデータが存在しませんでした"
	case "300"
	'M_部門データなし
		xMsg="部門マスタに必要なデータが存在しませんでした"
	case "400"
	'M_仕入先データなし
		xMsg="仕入先マスタに必要なデータが存在しませんでした"
	case "500"
	'M_科目データなし
		xMsg="科目マスタに必要なデータが存在しませんでした"
	case "600"
	'M_大分類データなし
		xMsg="大分類マスタに必要なデータが存在しませんでした"
	case "900"
	'S_仕入伝票重複
		xMsg="伝票番号『" & agcurDenpyoNo & "』は<BR>他のユーザにより検品済みです"
	case "990"
	'S_仕入伝票更新済み
		xMsg="伝票番号『" & agcurDenpyoNo & "』は<BR>他のユーザにより更新されています"
	case "54","64","74","84","44","94","104","114"
	'S_仕入伝票HF追加失敗,S_仕入伝票MF追加失敗,S_仕入伝票ｻﾌﾞMF追加失敗,S_入出荷予定伝票HF追加失敗,S_入出荷予定伝票MF追加失敗,S_入出荷予定伝票ｻﾌﾞMF追加失敗,S_仕入伝票ｻﾌﾞHF追加失敗,S_入出荷予定伝票ｻﾌﾞHF追加失敗
		xMsg="データの追加に失敗しました"
	case "55","65","75","85","45","95"
	'S_仕入伝票HF更新失敗,S_仕入伝票MF更新失敗,S_入出荷予定伝票HF更新失敗,S_入出荷予定伝票MF更新失敗,S_仕入伝票ｻﾌﾞHF更新失敗,S_入出荷予定伝票ｻﾌﾞHF更新失敗
		xMsg="データの更新に失敗しました"
	case 99
	'データベースエラー
		xMsg="処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	case else
	'買掛締め済み
		select case left(xErrCd,1)
		case "6","5"
			xMsg=""
		case "7"
			xMsg="在庫締済みです。"
		case "8"
			xMsg="在庫締以降２ヶ月間のデータのみ修正可能です。"
		case "9"
			xMsg="買掛締済みです。"
		case "4"
			xMsg=mid(xErrCd,2,4) & "年" & mid(xErrCd,6,2) & "月の在庫締処理が行われていません"
		end select
		if left(xErrCd,1) <> "4" then
			if mid(xErrCd,8,2)="99" then
				xMsg = xMsg & "『"	& DateAdd("d",-1,DateAdd("m",1,mid(xErrCd,2,4) & "/" & mid(xErrCd,6,2) & "/01")) & "』"
			else
				xMsg = xMsg & "『" & mid(xErrCd,2,4) & "/" & mid(xErrCd,6,2) & "/" & mid(xErrCd,8,2) & "』"
			end if
			if left(xErrCd,1)="8" or left(xErrCd,1)="5" then	
				xMsg = xMsg & "以降の精算仕入日の登録および訂正はできません。"
			else	
				xMsg = xMsg & "以前の精算仕入日の登録および訂正はできません。"
			end if
		end if
	End Select
	
	%>
	<input type="hidden" id="hidstrMessage"      value="<%=xMsg%>" />
	<input type="hidden" id="hidintErrCheck"      value="<%=xErrCd%>" />
	<input type="hidden" id="hidcurDenpyoNo"      value="<%=agcurDenpyoNo%>" />
	<%

End Sub

Sub asKoushinMessage()
'************************************************************************
'*	関数名			: Sub asKoushinMessage() 
'*	機能概要		: 完了文作成(Webkit向け)
'*	引数			: 
'*	備考			:
'*	更新履歴		: Rev 13. 2. 1 新規作成 by 安田
'************************************************************************
	Dim xMsg
	xMsg = ""
	Dim xIdx

	
	Select Case apintTuikaFlg
	case "3", "2"
		xMsg="仕入伝票を登録しました。【伝票番号：" &agcurDenpyoNo & "】"
		If CLng(apintSyouhizeiritu) <> CLng(apintGenSyouhizeiritu) Then
			xMsg = xMsg & "<BR>(消費税率 " & CLng(apintSyouhizeiritu) & "％)"
		End If
		
		if apstrLastMsg <> ""	Then
			xMsg = xMsg & "<BR><BR>※入力された食材単価はマスタ単価と異なっています。<BR>必要に応じて修正を行ってください。"
			
			xMsg = xMsg & "<CENTER><TABLE>"& apstrLastMsg & "</TABLE></CENTER>"
		
		end if
	case else
		xMsg="更新が終了しました。"
		If CLng(apintSyouhizeiritu) <> CLng(apintGenSyouhizeiritu) Then
			xMsg = xMsg & "<BR>(消費税率 " & CLng(apintSyouhizeiritu) & "％)"
		End If
		if apstrLastMsg <> ""	Then
			xMsg = xMsg & "<BR><BR>※入力された食材単価はマスタ単価と異なっています。<BR>必要に応じて修正を行ってください。"
			xMsg = xMsg & "<CENTER><TABLE>"& apstrLastMsg & "</TABLE></CENTER>"
		end if
	End Select
	
	%>
	<input type="hidden" id="hidstrMessage"      value="<%=xMsg%>" />
	<input type="hidden" id="hidintErrCheck"      value="0" />
	<input type="hidden" id="hidcurDenpyoNo"      value="<%=agcurDenpyoNo%>" />
	<%
End Sub

Function asUpdDenpyoNo()
'************************************************************************
'*  関数名　　: asUpdDenpyoNo
'*  機能概要　: M_企業の最終伝票番号更新
'*  引数　　　: 
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 13. 2. 1 新規作成 by 安田
'*            : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************

	asUpdDenpyoNo = false
	
	Dim xSql
	Dim xParameterList
	Dim xstrSysDate
	Dim xList()
	Dim xListCnt
    Dim xResultCode

	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "UPDATE"
	xSql = xSql & " M_企業"
	xSql = xSql & " SET "
	xSql = xSql & "    仕入最終伝票番号 = CASE WHEN 仕入最終伝票番号 + 1> 仕入終了伝票番号 THEN 仕入開始伝票番号 ELSE 仕入最終伝票番号 + 1 END "
	xSql = xSql & "   , ﾕｰｻﾞID = ? "
	xSql = xSql & "   , 更新日付 = ? "
	xSql = xSql & " WHERE 企業CD = ? "
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)	 
	Call xParameterList.AddVarchar(cfSetDateTime(), 19)	
	Call xParameterList.AddNumeric(aplngSentakuKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
	
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xListCnt, "asUpdDenpyoNo(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		'DBアクセスエラー
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing   
		exit function
    End If
	
	call csInsLog_Param(1,xSql,xParameterList,xListCnt)
	
	xParameterList.Clear()
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 	仕入最終伝票番号 "
	xSql = xSql & " FROM "
	xSql = xSql & "    M_企業 "
	xSql = xSql & " WHERE 企業CD = ? "
	Call xParameterList.AddNumeric(aplngSentakuKigyoCd, 8, 0)	'企業CD…Numeric(8, 0))

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xListCnt, xList, "asUpdDenpyoNo(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        agcurDenpyoNo = xList(0,0)
    Case SQL_DATA_NONE
		apintResult = G_CON_RESULT_CODE_NO_DATA
		Set xParameterList = Nothing
		Exit Function
    Case Else
        'SQL_NG
		apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Function
    End Select
	
	Set xParameterList = Nothing
	asUpdDenpyoNo = true
		
end Function


%>

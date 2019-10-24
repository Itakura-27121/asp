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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf420/const.asp"-->
<!--#INCLUDE FILE="../tmf420/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf420/default_html.asp"-->
<!--#INCLUDE FILE="../tmf420/meisai_ajax_search_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 14.04.18 食材却下対応 by樋野
'*              : Rev 14.05.27 M_業者企業食材の大分類・中分類更新追加 by福岡
'*              : Rev 14.09.10 明細表示時の処理速度対応 by佐藤
'*              : Rev 14.09.17 FDB取得処理の回数対応 by佐藤
'*              : Rev 14.10.01 一括承認時のタイムアウト回避対応 by tamura
'*              : Rev 15.1.19  企業食材名称・企業食材ｶﾅ名称未入力時承認は不可とする by福岡
'*              : Rev 15.03.24 企業食材CD・名称未設定時リンク表示対応 by 内田
'*              : Rev 15.4.24  業者食材マスタより同時更新時の不具合対応 by 福岡
'*              : Rev 15.9.14  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 15.9.24  企業食材コード付番ルール頭文字クリア処理追加(バグ対応) by tamura
'*              : Rev 15.11.12 No.15_061 食材承認画面の検索項目追加 by 末永
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応 by 藤本
'************************************************************************
	'■定数宣言
	'【明細Index】
	Const P_CON_COL_STATUS       				= 0		'ステータス
	Const P_CON_COL_TOUROKUDATE 				= 1		'登録日付
	Const P_CON_COL_SYUUSEIDATE 				= 2		'修正日付
	Const P_CON_COL_HANEIDATE 					= 3		'反映日付
	Const P_CON_COL_KAKUNINDATE 				= 4		'確認日付
	Const P_CON_COL_GYOSYANAME 					= 5		'仕入先略称
	Const P_CON_COL_K_SYOKUZAICD 				= 6		'企業食材CD
	Const P_CON_COL_K_SYOKUZAINM 				= 7		'企業食材名称(M_企業食材)
	Const P_CON_COL_G_SYOKUZAINM 				= 8		'企業食材名称(M_業者食材)	
	Const P_CON_COL_G_SYOKUZAINM_KANA 			= 9		'企業食材ｶﾅ名称(M_業者食材)	
	Const P_CON_COL_KIKAKUNM 					= 10	'規格
	Const P_CON_COL_G_NEWTANKADATE 				= 11	'業者新単価開始日
	Const P_CON_COL_G_H_TANKA 					= 12	'業者本部単価
	Const P_CON_COL_G_T_TANKA 					= 13	'業者店舗単価
	Const P_CON_COL_G_NH_TANKA 					= 14	'業者本部新単価
	Const P_CON_COL_G_NT_TANKA 					= 15	'業者店舗新単価
	Const P_CON_COL_K_NEWTANKADATE 				= 16	'新単価開始日
	Const P_CON_COL_K_H_TANKA 					= 17	'本部単価
	Const P_CON_COL_K_T_TANKA 					= 18	'店舗単価
	Const P_CON_COL_K_NH_TANKA 					= 19	'本部新単価
	Const P_CON_COL_K_NT_TANKA 					= 20	'店舗新単価
	Const P_CON_COL_GYOSYACD 					= 21	'業者CD
	Const P_CON_COL_G_SYOKUZAICD 				= 22	'業者食材CD
	Const P_CON_COL_SYOKUZAIID 					= 23	'食材ID
	Const P_CON_COL_TORISTARTDATE 				= 24	'取扱開始日
	Const P_CON_COL_TORIENDDATE 				= 25	'取扱終了日
	Const P_CON_COL_G_DAIBUNRUICD 				= 26	'大分類CD(M_業者食材)
	Const P_CON_COL_G_DAIBUNRUINM 				= 27	'大分類名称(M_業者食材)
	Const P_CON_COL_G_CHUBUNRUICD 				= 28	'中分類CD(M_業者食材)
	Const P_CON_COL_G_CHUBUNRUINM 				= 29	'中分類名称(M_業者食材)
	Const P_CON_COL_K_DAIBUNRUICD 				= 30	'大分類CD(M_企業食材)
	Const P_CON_COL_K_DAIBUNRUINM 				= 31	'大分類名称(M_企業食材)
	Const P_CON_COL_K_CHUBUNRUICD 				= 32	'中分類CD(M_企業食材)
	Const P_CON_COL_K_CHUBUNRUINM 				= 33	'中分類名称(M_企業食材)
	Const P_CON_COL_SOUBAHINKBN 				= 34	'相場品区分
	Const P_CON_COL_G_SOUBAHINKBN 				= 35	'業者相場品区分
	Const P_CON_COL_SYOKUTIKBN 					= 36	'諸口区分
	Const P_CON_COL_SOUBASIYOUKBN 				= 37	'相場品使用区分
	Const P_CON_COL_K_TANKACD 					= 38	'単価単位CD
	Const P_CON_COL_K_TANKANM 					= 39	'単価単位名称
	Const P_CON_COL_G_TANKACD 					= 40	'業者単価単位CD
	Const P_CON_COL_G_TANKANM 					= 41	'業者単価単位名称
	Const P_CON_COL_KIGYOUPDFLG 				= 42    '企業更新ﾌﾗｸﾞ
	Const P_CON_COL_ININFLG 					= 43    '委任ﾌﾗｸﾞ
	Const P_CON_COL_CHK 						= 44	'モードチェック用（設定食材コードの設定有無）
	Const P_CON_COL_TIKUTANKA 					= 45	'食材地区単価
	Const P_CON_COL_TENPOTANKA 					= 46	'食材店舗単価
	Const P_CON_COL_G_T_TANKA_KBN 				= 47	'業者店舗旧単価適用区分
	Const P_CON_COL_G_NT_TANKA_KBN	 			= 48	'業者店舗新単価適用区分
	Const P_CON_COL_K_T_TANKA_KBN 				= 49	'店舗旧単価適用区分
	Const P_CON_COL_K_NT_TANKA_KBN	 			= 50	'店舗新単価適用区分
	Const P_CON_COL_G_TORISTARTDATE				= 51	'業者取扱開始日
	Const P_CON_COL_G_TORIENDDATE 				= 52	'業者取扱終了日
	'--業者2,3価情報
	Const P_CON_COL_G_NEWTANKADATE_SECOND 		= 53	'業者新単価開始日_２価目
	Const P_CON_COL_G_H_TANKA_SECOND 			= 54	'業者本部単価_２価目
	Const P_CON_COL_G_NH_TANKA_SECOND 			= 55	'業者本部新単価_２価目
	Const P_CON_COL_G_T_TANKA_SECOND 			= 56	'業者店舗単価_２価目
	Const P_CON_COL_G_NT_TANKA_SECOND 			= 57	'業者店舗新単価_２価目
	Const P_CON_COL_G_T_TANKA_KBN_SECOND 		= 58	'業者店舗旧単価適用区分_２価目
	Const P_CON_COL_G_NT_TANKA_KBN_SECOND	 	= 59	'業者店舗新単価適用区分_２価目
	Const P_CON_COL_G_NEWTANKADATE_THIRD 		= 60	'業者新単価開始日_３価目
	Const P_CON_COL_G_H_TANKA_THIRD 			= 61	'業者本部単価_３価目
	Const P_CON_COL_G_NH_TANKA_THIRD 			= 62	'業者本部新単価_３価目
	Const P_CON_COL_G_T_TANKA_THIRD 			= 63	'業者店舗単価_３価目
	Const P_CON_COL_G_NT_TANKA_THIRD 			= 64	'業者店舗新単価_３価目
	Const P_CON_COL_G_T_TANKA_KBN_THIRD 		= 65	'業者店舗旧単価適用区分_３価目
	Const P_CON_COL_G_NT_TANKA_KBN_THIRD	 	= 66	'業者店舗新単価適用区分_３価目
	'--企業2,3価情報
	Const P_CON_COL_K_NEWTANKADATE_SECOND 		= 67	'新単価開始日_２価目
	Const P_CON_COL_K_H_TANKA_SECOND 			= 68	'本部単価_２価目
	Const P_CON_COL_K_NH_TANKA_SECOND 			= 69	'本部新単価_２価目
	Const P_CON_COL_K_T_TANKA_SECOND 			= 70	'店舗単価_２価目
	Const P_CON_COL_K_NT_TANKA_SECOND 			= 71	'店舗新単価_２価目
	Const P_CON_COL_K_T_TANKA_KBN_SECOND 		= 72	'店舗旧単価適用区分_２価目
	Const P_CON_COL_K_NT_TANKA_KBN_SECOND	 	= 73	'店舗新単価適用区分_２価目
	Const P_CON_COL_K_NEWTANKADATE_THIRD 		= 74	'新単価開始日_３価目
	Const P_CON_COL_K_H_TANKA_THIRD 			= 75	'本部単価_３価目
	Const P_CON_COL_K_NH_TANKA_THIRD 			= 76	'本部新単価_３価目
	Const P_CON_COL_K_T_TANKA_THIRD 			= 77	'店舗単価_３価目
	Const P_CON_COL_K_NT_TANKA_THIRD 			= 78	'店舗新単価_３価目
	Const P_CON_COL_K_T_TANKA_KBN_THIRD 		= 79	'店舗旧単価適用区分_３価目
	Const P_CON_COL_K_NT_TANKA_KBN_THIRD	 	= 80	'店舗新単価適用区分_３価目
	Const P_CON_COL_G_TANKA_SECOND_EXIST		= 81	'M_業者企業食材_単価_２価目有無
	Const P_CON_COL_G_TANKA_THIRD_EXIST			= 82	'M_業者企業食材_単価_３価目有無
	Const P_CON_COL_KAKUNIN_USE_FLG				= 83	'承認２重化使用ﾌﾗｸﾞ
	Const P_CON_COL_AUTO_NUMBERING_KBN			= 84	'自動付番区分
	Const P_CON_COL_SYOKUZAICD_KETASU_KBN		= 85	'企業食材CD桁数区分
	Const P_CON_COL_SYOKUZAICD_KETASU_VAL		= 86	'企業食材CD桁数
	Const P_CON_COL_SYOKUZAICD_INITIAL_KBN		= 87	'企業食材頭文字区分
	Const P_CON_COL_SYOKUZAICD_INITIAL_VAL		= 88	'企業食材頭文字
	Const P_CON_COL_USECD_RANGE_KBN				= 89	'使用コード範囲区分
	Const P_CON_COL_USECD_RANGE_START			= 90	'使用コード範囲開始
	Const P_CON_COL_USECD_RANGE_END				= 91	'使用コード範囲終了
	Const P_CON_COL_SHORI_TAISHO_FLG 			= 92	'処理対象ﾌﾗｸﾞ
	
	Const P_CON_COL_INPUT_KIGYO_SHOKUZAI_CODE   = 93	'入力企業食材CD
	Const P_CON_COL_SELECT_DAIBUNRUI_CODE	    = 94	'選択大分類CD
	Const P_CON_COL_SELECT_CHUBUNRUI_CODE       = 95	'選択中分類CD
	
	Const P_CON_COL_PROCESSING_FLG  			= 96	'処理中フラグ
	
	'【ステータス区分値】
	Const X_CON_STATUS_SHINKI                   = 0		'ｽﾃｰﾀｽ・新規（未承認）
	Const X_CON_STATUS_KOUSHIN                  = 1		'ｽﾃｰﾀｽ・更新(未承認)
	Const X_CON_STATUS_APPROVED                 = 2		'ｽﾃｰﾀｽ・承認済/未確認
	Const X_CON_STATUS_CHECKED                  = 3		'ｽﾃｰﾀｽ・確認済
	Const X_CON_STATUS_REJECTED_SHINKI          = 8		'ｽﾃｰﾀｽ・却下（新規）
	Const X_CON_STATUS_REJECTED_KOUSHIN         = 9		'ｽﾃｰﾀｽ・却下（更新）
	
	'【食の安心情報】
	Const X_CON_COL_GYOSYA_CD	 			= 0    	'関連付けマスタ業者CD
	Const X_CON_COL_MAKER_CD 				= 1    	'メーカコード
	Const X_CON_COL_MAKER_PRIVATECD	 		= 2  	'メーカプライベートコード
	Const X_CON_COL_COMITEM_CD 				= 3    	'共通商品コード
	Const X_CON_COL_ITF_CD 					= 4    	'ITFコード
	Const X_CON_COL_FDBFLG 					= 5    	'FDBフラグ
	Const X_CON_COL_OWNREGISTFLG 			= 6 	'自社登録フラグ
	
	
	'■変数宣言
	Dim apintKensaku				'検索処理結果
	Dim apstrSearchTime             '検索ボタン押下時刻

    Dim apRequestDataMap
	
	Dim apstrSourceId
	
	Dim xlngRcdNum                  '選択レコード
	Dim xintMaxCount				'表示件数
    Dim xintDataCnt                 '表示データ件数
    Dim xlngCurrentPage             'ページ数
	
	Dim xstrSystemdate              'システム日付
	Dim xstrSessionID               'セッションID
	
	Dim xintStatus				    'ステータス
	Dim xstrShiiresaki			    '仕入先
	Dim xstrTaisyoKikan_From		'対象期間・From
	Dim xstrTaisyoKikan_To			'対象期間・To
	Dim xintShokuzaiCDSearchKbn		'食材コード指定区分
	Dim xstrSyokuzaiCD_From			'食材コード・From
	Dim xstrSyokuzaiCD_To			'食材コード・To
	Dim xstrSyokuzaiCDMulti         '食材コード・複数指定
	Dim xstrSyokuzaiNM		        '食材名称
	Dim xintDaibunrui               '大分類コード
	Dim xstrDaibunruiNM             '大分類名称
	Dim xintChubunrui               '中分類コード
	Dim xstrChubunruiNM             '中分類名称
	Dim xintSort                    '表示順
	Dim xintUpdateToriEndDateKbn    '未承認時更新区分

	Dim apintSearchResult           '検索結果
	Dim aparrMeisaiData()           '検索データ格納配列
	Dim apMeisaiListCnt             '検索データ件数
	
	Dim aparrDaibunruiSelectFlg()     '検索結果・大分類セレクトボックス表示ﾌﾗｸﾞ
	Dim aparrChubunruiSelectFlg()     '検索結果・中分類セレクトボックス表示ﾌﾗｸﾞ
	
	Dim apintSafeofFoodDispFlg      '食の安全サービス使用ﾌﾗｸﾞ

	Dim aparrDaibunruiData()        '大分類データ格納配列
	Dim aparrChubunruiData()        '中分類データ格納配列
	Dim apintChubunruiCnt           '中分類データ取得件数
	Dim xstrKitenDay		        '基点日
    
	Dim aplngShoriTaishoSelectedFlg '他ページ処理対象選択有ﾌﾗｸﾞ

    Dim apstrShiiresakiName
    Dim apstrStatusName
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfValidateSessionConnection) Then
		Response.End
	End If
	
    Set apRequestDataMap = New RequestDataMap

	'SESSIONIDの取得
	xstrSessionID = Session.SessionID
	'システム日付の取得
	xstrSystemdate = cfSetDatetime()
	
	'POSTされた値を取得
	apstrLogName                = apRequestDataMap.GetStr("strLogName")
    agstrLogName                = apstrLogName
	apintDefault_ShoriMode		= apRequestDataMap.GetLng("intShoriMode", P_CON_SHORI_MODE_SYONIN)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
	xlngRcdNum              	= apRequestDataMap.GetLng("lngRcdNumber", 0)
	xintMaxCount            	= apRequestDataMap.GetLng("intMaxCount", 15)
	xintDataCnt                	= apRequestDataMap.GetLng("hidMeisai_DataCnt", 0)
    xlngCurrentPage             = apRequestDataMap.GetLng("selMeisai_Page", 1)
	xintStatus                  = apRequestDataMap.GetLng("intStatus", P_CON_STATUS_UNAPPROVED_SHINKI_KOUSHIN)
	xstrShiiresaki              = apRequestDataMap.GetStr("strShiiresaki")
    '仕入先CDに選択無しが含まれていたら仕入先CDに0をセットする
    If InStr("," & xstrShiiresaki & ",", ",0,") > 0 Then
        xstrShiiresaki = 0
    End If
	xstrTaisyoKikan_From        = apRequestDataMap.GetStr("strTaisyoKikanFrom")
	xstrTaisyoKikan_To          = apRequestDataMap.GetStr("strTaisyoKikanTo")
	xintShokuzaiCDSearchKbn     = apRequestDataMap.GetLng("intShokuzaiCDSearchKbn", P_CON_SEARCH_KUBUN_CODE_SINGLE)
	xstrSyokuzaiCD_From         = apRequestDataMap.GetStr("strSyokuzaiCDFrom")
	xstrSyokuzaiCD_To           = apRequestDataMap.GetStr("strSyokuzaiCDTo")
	xstrSyokuzaiCDMulti         = apRequestDataMap.GetStr("strSyokuzaiCDMulti")
	xstrSyokuzaiNM              = apRequestDataMap.GetStr("strSyokuzaiNM")
	xintDaibunrui               = apRequestDataMap.GetLng("intDaibunrui",0)
	xstrDaibunruiNM             = apRequestDataMap.GetStr("strDainbunruiNM")
	xintChubunrui               = apRequestDataMap.GetStr("lngChubunrui")
	xstrChubunruiNM             = apRequestDataMap.GetStr("strChunbunruiNM")
	xintSort                    = apRequestDataMap.GetLng("intSort",0)
	xstrKitenDay                = apRequestDataMap.GetStr("strKitenDay")
    If apRequestDataMap.GetLng("intUpdateToriEndDateOnly", 0) = 1 Then
        xintUpdateToriEndDateKbn = P_CON_UPDATE_TORI_END_DATE_ONLY
    End If
    If apRequestDataMap.GetLng("intUpdateToriEndDateExcept", 0) = 1 Then
        xintUpdateToriEndDateKbn = P_CON_UPDATE_TORI_END_DATE_EXCEPT
    End If
    If apRequestDataMap.GetLng("intUpdateToriEndDateOnly", 0) = apRequestDataMap.GetLng("intUpdateToriEndDateExcept", 0) Then
        xintUpdateToriEndDateKbn = 0
    End If

    apstrStatusName = apRequestDataMap.GetStr("strStatusName")
    apstrShiiresakiName = apRequestDataMap.GetStr("strShiiresakiName")
    apstrSearchTime = apRequestDataMap.GetStrNullToDefault("hidSearchTime",xstrSystemdate)

    Call csCollectOperationLog("検索実行")
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMeisai_Search_ajaxMain()
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintKensaku
	    Case P_CON_MEISAI_KENSAKU_ERROR		                    'エラー発生
		    Response.Write("err")
	    
	    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE                'エラー（リトライ可能）
		    Response.Write("timeout")
	    
	    Case P_CON_MEISAI_KENSAKU_NONE		                    '検索結果無し
		    Response.Write("data_none")
	    
	    Case P_CON_MEISAI_KENSAKU_SUCCESS	                    '検索成功
	        Call asCreateHtml_SearchResultDiv()     
		    Call asCreateJavascript_Selectbox()	       
	End Select
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
Sub asMeisai_Search_ajaxMain()
'************************************************************************
'*  関数名      : Sub asMeisai_Search_ajaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴　  : Rev 13.11.19 新規作成 by 森川
'*  更新履歴　  : Rev 14.10.01 一括承認時は、データチェック処理時に承認処理を行う様修正 by tamura
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応 by 藤本
'************************************************************************
    Dim xIdx

    '◆[M_業者企業食材_処理中]の削除(指定日時以前の残骸データ)
    If Not afDeleteMGyoshaKigyoShokuzai_Shorichu() Then
        Exit Sub
    End If
    
    '◆明細ワークの登録/更新
    If apstrSourceId = "" Then
        If Not afDeleteWorkData() Then
            Exit Sub
        End If
        If Not afInsertWorkData() Then
            Exit Sub
        End If
    Else
        If Not afUpdateWorkData_Input(xintDataCnt) Then
            Exit Sub
        End If  
    End If

    '◆明細のデータ取得
    If Not afSearchData() Then
        Exit Sub
    End If
        
    '◆大分類のリストデータ取得
    If Not afGetDaibunruiData() Then
        Exit Sub
    End If        

    '◆中分類のリストデータ取得
    If Not afGetDaiChubunruiData() Then
        Exit Sub
    End If          
        
    '◆食の安心情報使用区分を取得する
    If Not afGetSafeOfFoodKbn() Then
    	Exit Sub
    End If
    
    apintKensaku = P_CON_MEISAI_KENSAKU_SUCCESS
    
End Sub

'///////////////////////////////////////▼検索処理関連関数▼/////////////////////////////////////////////////

Function afDeleteMGyoshaKigyoShokuzai_Shorichu()
'************************************************************************
'*  関数名      : Function afDeleteMGyoshaKigyoShokuzai_Shorichu
'*  機能概要    : M_業者企業食材_処理中の指定日以前データ(残骸とみなすデータ)の削除処理
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(新規作成) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xSqlWhere

    afDeleteMGyoshaKigyoShokuzai_Shorichu = False

    xSqlWhere = ""

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & " DELETE FROM [M_業者企業食材_処理中] " 
    xSql = xSql & " WHERE 処理開始日時 < ? "
    Call xParameterList.AddVarchar(CStr(DateAdd("n",P_CON_LIMIT_MINUTES_SHORICHU_TIME * -1,cfSetDatetime())), 19)    '処理開始日時
	
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteMGyoshaKigyoShokuzai_Shorichu(meisai_ajax_search.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    afDeleteMGyoshaKigyoShokuzai_Shorichu = True

End Function

Function afDeleteWorkData()
'************************************************************************
'*  関数名      : Function afDeleteWorkData()
'*  機能概要    : ワークの事前削除
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(新規作成) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afDeleteWorkData = False

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & " DELETE FROM [WTM_業者企業食材_承認一覧] "
    xSql = xSql & " WHERE SESSIONID = ? "
    xSql = xSql & "   AND 作成日時 = ? "
    xSql = xSql & "   AND サーバー名 = ? "
    Call xParameterList.AddVarchar(xstrSessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrSearchTime, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWorkData(meisai_ajax_search.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    afDeleteWorkData = True

End Function

Function afInsertWorkData()
'************************************************************************
'*  関数名      : Function afSearchData()
'*  機能概要    : 明細取得SQLの作成
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(新規作成) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xSqlWhere
    Dim xContinue      'リトライフラグ
    Dim xRetryCount    'リトライ回数


    afInsertWorkData = False

    xSqlWhere = ""

    Set xParameterList = New ParameterList

    xSql = xSql & "INSERT INTO [WTM_業者企業食材_承認一覧] ( "
    xSql = xSql & "  SESSIONID "
    xSql = xSql & "  , [作成日時] "
    xSql = xSql & "  , [ｻｰﾊﾞｰ名] "
    xSql = xSql & "  , [ステータス] "
    xSql = xSql & "  , [登録日付] "
    xSql = xSql & "  , [修正日付] "
    xSql = xSql & "  , [企業反映日付] "
    xSql = xSql & "  , [確認日付] "
    xSql = xSql & "  , [仕入先略称] "
    xSql = xSql & "  , [企業CD] "
    xSql = xSql & "  , [企業食材CD] "
    xSql = xSql & "  , [企業食材名称_企業] "
    xSql = xSql & "  , [企業食材名称_業者] "
    xSql = xSql & "  , [企業食材ｶﾅ名称_業者] "
    xSql = xSql & "  , [規格] "
    xSql = xSql & "  , [業者新単価開始日] "
    xSql = xSql & "  , [業者本部旧売価] "
    xSql = xSql & "  , [業者店舗旧売価] "
    xSql = xSql & "  , [業者本部新売価] "
    xSql = xSql & "  , [業者店舗新売価] "
    xSql = xSql & "  , [新単価開始日] "
    xSql = xSql & "  , [本部旧売価] "
    xSql = xSql & "  , [店舗旧売価] "
    xSql = xSql & "  , [本部新売価] "
    xSql = xSql & "  , [店舗新売価] "
    xSql = xSql & "  , [業者CD] "
    xSql = xSql & "  , [業者食材CD] "
    xSql = xSql & "  , [食材ID] "
    xSql = xSql & "  , [取扱開始日] "
    xSql = xSql & "  , [取扱終了日] "
    xSql = xSql & "  , [大分類CD_業者] "
    xSql = xSql & "  , [大分類名称_業者] "
    xSql = xSql & "  , [中分類CD_業者] "
    xSql = xSql & "  , [中分類名称_業者] "
    xSql = xSql & "  , [大分類CD_企業] "
    xSql = xSql & "  , [大分類名称_企業] "
    xSql = xSql & "  , [中分類CD_企業] "
    xSql = xSql & "  , [中分類名称_企業] "
    xSql = xSql & "  , [相場品区分] "
    xSql = xSql & "  , [業者相場品区分] "
    xSql = xSql & "  , [諸口区分] "
    xSql = xSql & "  , [相場品使用区分] "
    xSql = xSql & "  , [単価単位] "
    xSql = xSql & "  , [単位名称] "
    xSql = xSql & "  , [業者単価単位] "
    xSql = xSql & "  , [業者単位名称] "
    xSql = xSql & "  , [企業更新ﾌﾗｸﾞ] "
    xSql = xSql & "  , [業者委任ﾌﾗｸﾞ] "
    xSql = xSql & "  , [モードチェック] "
    xSql = xSql & "  , [企業CD_地区食材] "
    xSql = xSql & "  , [企業CD_店舗食材] "
    xSql = xSql & "  , [業者店舗旧単価適用区分] "
    xSql = xSql & "  , [業者店舗新単価適用区分] "
    xSql = xSql & "  , [店舗旧単価適用区分] "
    xSql = xSql & "  , [店舗新単価適用区分] "
    xSql = xSql & "  , [業者取扱開始日] "
    xSql = xSql & "  , [業者取扱終了日] "
    xSql = xSql & "  , [業者新単価開始日_2価目] "
    xSql = xSql & "  , [業者本部旧売価_2価目] "
    xSql = xSql & "  , [業者本部新売価_2価目] "
    xSql = xSql & "  , [業者店舗旧売価_2価目] "
    xSql = xSql & "  , [業者店舗新売価_2価目] "
    xSql = xSql & "  , [業者店舗旧単価適用区分_2価目] "
    xSql = xSql & "  , [業者店舗新単価適用区分_2価目] "
    xSql = xSql & "  , [業者新単価開始日_3価目] "
    xSql = xSql & "  , [業者本部旧売価_3価目] "
    xSql = xSql & "  , [業者本部新売価_3価目] "
    xSql = xSql & "  , [業者店舗旧売価_3価目] "
    xSql = xSql & "  , [業者店舗新売価_3価目] "
    xSql = xSql & "  , [業者店舗旧単価適用区分_3価目] "
    xSql = xSql & "  , [業者店舗新単価適用区分_3価目] "
    xSql = xSql & "  , [新単価開始日_2価目] "
    xSql = xSql & "  , [本部旧売価_2価目] "
    xSql = xSql & "  , [本部新売価_2価目] "
    xSql = xSql & "  , [店舗旧売価_2価目] "
    xSql = xSql & "  , [店舗新売価_2価目] "
    xSql = xSql & "  , [店舗旧単価適用区分_2価目] "
    xSql = xSql & "  , [店舗新単価適用区分_2価目] "
    xSql = xSql & "  , [新単価開始日_3価目] "
    xSql = xSql & "  , [本部旧売価_3価目] "
    xSql = xSql & "  , [本部新売価_3価目] "
    xSql = xSql & "  , [店舗旧売価_3価目] "
    xSql = xSql & "  , [店舗新売価_3価目] "
    xSql = xSql & "  , [店舗旧単価適用区分_3価目] "
    xSql = xSql & "  , [店舗新単価適用区分_3価目] "
    xSql = xSql & "  , [業者企業食材_単価_2価目有無] "
    xSql = xSql & "  , [業者企業食材_単価_3価目有無] "
    xSql = xSql & "  , [承認2重化使用ﾌﾗｸﾞ] "
    xSql = xSql & "  , [自動付番区分] "
    xSql = xSql & "  , [企業食材CD桁数区分] "
    xSql = xSql & "  , [企業食材CD桁数] "
    xSql = xSql & "  , [企業食材CD頭文字区分] "
    xSql = xSql & "  , [企業食材CD頭文字] "
    xSql = xSql & "  , [使用コード範囲区分] "
    xSql = xSql & "  , [使用コード範囲開始] "
    xSql = xSql & "  , [使用コード範囲終了] "
    xSql = xSql & "  , [処理中ﾌﾗｸﾞ] "
    xSql = xSql & "  , [行番号] "
    xSql = xSql & ") "
    xSql = xSql & " SELECT "
    xSql = xSql & "   ? "
    xSql = xSql & " , ? "
    xSql = xSql & " , ? "
    Call xParameterList.AddVarchar(xstrSessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrSearchTime, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.ステータス "
    xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.登録日付 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.修正日付 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.企業反映日付 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.確認日付 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.仕入先略称 "
    xSql = xSql & " , ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
	xSql = xSql & ",CASE "
	xSql = xSql & "	WHEN M_企業食材.企業食材CD Is Null "
	xSql = xSql & " THEN"
	xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.企業食材CD "
	xSql = xSql & "	ELSE "
	xSql = xSql & " M_企業食材.企業食材CD "
	xSql = xSql & " END AS 企業食材CD "	
	xSql = xSql & ",M_企業食材.企業食材名称 AS 企業食材名称_企業 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.企業食材名称 AS 企業食材名称_業者 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.企業食材ｶﾅ名称 AS 企業食材ｶﾅ名称_業者 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.規格 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者新単価開始日 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者本部旧売価 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者店舗旧売価 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者本部新売価 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者店舗新売価 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.新単価開始日 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.本部旧売価 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.店舗旧売価 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.本部新売価 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.店舗新売価 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者CD "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者食材CD "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.食材ID "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.取扱開始日 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.取扱終了日 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.大分類CD "
	xSql = xSql & ",業者大分類.大分類名称 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.中分類CD "
	xSql = xSql & ",業者中分類.中分類名称 "
	xSql = xSql & ",M_企業食材.大分類CD "
	xSql = xSql & ",企業大分類.大分類名称 "
	xSql = xSql & ",M_企業食材.中分類CD "
	xSql = xSql & ",企業中分類.中分類名称 "
	xSql = xSql & ",相場品区分 "
	xSql = xSql & ",業者相場品区分 "
	xSql = xSql & ",諸口区分 "
	xSql = xSql & ",相場品使用区分 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.単価単位 "
	xSql = xSql & ",単位名称 "
	xSql = xSql & ",業者単価単位 "
	xSql = xSql & ",業者単位名称 " 
	xSql = xSql & ",企業更新ﾌﾗｸﾞ "
	xSql = xSql & ",業者委任ﾌﾗｸﾞ "
	xSql = xSql & ",CASE "
	xSql = xSql & " WHEN 新規食材.企業食材CD IS NULL "
	xSql = xSql & " THEN "
	xSql = xSql & " CASE "
	xSql = xSql & " WHEN 地区食材.企業食材CD IS NULL "
	xSql = xSql & " THEN "
	xSql = xSql & " 店舗食材.企業食材CD "
	xSql = xSql & " ELSE "
	xSql = xSql & " 地区食材.企業食材CD END "
	xSql = xSql & " ELSE "
	xSql = xSql & " 新規食材.企業食材CD END AS モードチェック "	
	xSql = xSql & ",地区食材.企業CD "
	xSql = xSql & ",店舗食材.企業CD " 
	xSql = xSql & ",業者店舗旧単価適用区分 "
	xSql = xSql & ",業者店舗新単価適用区分 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.店舗旧単価適用区分 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.店舗新単価適用区分 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者取扱開始日 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者取扱終了日 "
	'--業者2,3価情報
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者新単価開始日_２価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者本部旧売価_２価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者本部新売価_２価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者店舗旧売価_２価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者店舗新売価_２価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者店舗旧単価適用区分_２価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者店舗新単価適用区分_２価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者新単価開始日_３価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者本部旧売価_３価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者本部新売価_３価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者店舗旧売価_３価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者店舗新売価_３価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者店舗旧単価適用区分_３価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者店舗新単価適用区分_３価目 "
	'--企業2,3価情報
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.新単価開始日_２価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.本部旧売価_２価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.本部新売価_２価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.店舗旧売価_２価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.店舗新売価_２価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.店舗旧単価適用区分_２価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.店舗新単価適用区分_２価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.新単価開始日_３価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.本部旧売価_３価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.本部新売価_３価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.店舗旧売価_３価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.店舗新売価_３価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.店舗旧単価適用区分_３価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.店舗新単価適用区分_３価目 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者企業食材_単価_２価目有無 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者企業食材_単価_３価目有無 "
	xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.承認２重化使用ﾌﾗｸﾞ "
	xSql = xSql & ",CASE "
	xSql = xSql & "	WHEN M_食材登録ﾙｰﾙ.自動付番区分 Is Null "
	xSql = xSql & " THEN"
	xSql = xSql & " 9 "
	xSql = xSql & "	ELSE "
	xSql = xSql & " M_食材登録ﾙｰﾙ.自動付番区分 "
	xSql = xSql & " END AS 自動付番区分 "
	xSql = xSql & ",M_食材登録ﾙｰﾙ.企業食材CD桁数区分 "
	xSql = xSql & ",M_食材登録ﾙｰﾙ.企業食材CD桁数 "
	xSql = xSql & ",M_食材登録ﾙｰﾙ.企業食材CD頭文字区分 "
	xSql = xSql & ",M_食材登録ﾙｰﾙ.企業食材CD頭文字 "
	xSql = xSql & ",M_食材登録ﾙｰﾙ.使用コード範囲区分 "
	xSql = xSql & ",M_食材登録ﾙｰﾙ.使用コード範囲開始 "
	xSql = xSql & ",M_食材登録ﾙｰﾙ.使用コード範囲終了 "
	xSql = xSql & ",CASE WHEN M_SYORI.食材ID IS NULL THEN 0 ELSE 1 END AS 処理中ﾌﾗｸﾞ"
	xSql = xSql & ",ROW_NUMBER() OVER ("
    '**表示順**=======================================================================================
	xSql = xSql & " ORDER BY "
    'ステータスが「処理中」であるものは最優先で検索結果の最後尾へとまわる
	xSql = xSql & " CASE WHEN M_SYORI.食材ID IS NULL THEN 0 ELSE 1 END "
	Select Case xintSort
	Case P_CON_SORT_SHOKUZAICD
		xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.企業食材CD "
		xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者CD "
		xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者食材CD "
	Case P_CON_SORT_DAIBUNRUI
		xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.大分類CD "
		xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.企業食材CD "
		xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者CD "
		xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者食材CD "
	Case P_CON_SORT_DAIBUNRUI_CHUBUNRUI
		xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.大分類CD "
		xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.中分類CD "
		xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.企業食材CD "
		xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者CD "
		xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者食材CD "
	Case P_CON_SORT_SHIIRESAKI
		xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者CD "
		xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.企業食材CD "
		xSql = xSql & ",WK_業者ﾃﾞｰﾀ取得.業者食材CD "
	End Select
	xSql = xSql & ") AS 行番号 "
    
    '**From句（WK_業者データ取得）**=================================================================================
    xSql = xSql & " FROM "
	xSql = xSql & " ( SELECT "
	xSql = xSql & " CASE WHEN 承認履歴.ステータス IS NULL"
	xSql = xSql & " THEN ( CASE WHEN M_業者企業食材.企業反映日付 IS NULL"
	xSql = xSql & "        THEN 0 "
	xSql = xSql & "        ELSE (CASE WHEN ISNULL(M_業者企業食材.修正日付,M_業者企業食材.登録日付) > M_業者企業食材.企業反映日付 "
	xSql = xSql & "              THEN 1 "
	xSql = xSql & "              ELSE (CASE WHEN M_業者企業食材.確認日付 IS NOT NULL AND  M_業者企業食材.確認日付 > M_業者企業食材.企業反映日付 "
	xSql = xSql & "                    THEN 3 "
	xSql = xSql & "                    ELSE 2 END ) "
	xSql = xSql & "              END ) "
	xSql = xSql & "        END ) "
	xSql = xSql & " ELSE 承認履歴.ステータス END AS ステータス "
	xSql = xSql & ",M_業者企業食材.登録日付 "
	xSql = xSql & ",M_業者企業食材.修正日付 "
	xSql = xSql & ",M_業者企業食材.確認日付 "
	xSql = xSql & ",M_業者企業食材.企業反映日付 "
	xSql = xSql & ",M_企業仕入先.仕入先略称 "
	xSql = xSql & ",M_業者企業食材.企業食材CD "
	xSql = xSql & ",M_業者企業食材.企業食材名称 "
	xSql = xSql & ",M_業者企業食材.企業食材ｶﾅ名称 "	'※絞込用に追加
	xSql = xSql & ",M_業者企業食材.業者食材名称 "	'※絞込用に追加
	xSql = xSql & ",M_業者企業食材.業者食材ｶﾅ名称 "	'※絞込用に追加
	xSql = xSql & ",M_業者企業食材.規格 "
	xSql = xSql & ",M_業者企業食材.業者新単価開始日 "
	xSql = xSql & ",M_業者企業食材.業者本部旧売価 "
	xSql = xSql & ",M_業者企業食材.業者本部新売価 "
	xSql = xSql & ",M_業者企業食材.業者店舗旧売価 "
	xSql = xSql & ",M_業者企業食材.業者店舗新売価 "
	xSql = xSql & ",M_業者企業食材.新単価開始日 "
	xSql = xSql & ",M_業者企業食材.本部旧売価 "
	xSql = xSql & ",M_業者企業食材.本部新売価 "
	xSql = xSql & ",M_業者企業食材.店舗旧売価 "
	xSql = xSql & ",M_業者企業食材.店舗新売価 "
	xSql = xSql & ",M_業者企業食材.業者CD "
	xSql = xSql & ",M_業者企業食材.業者食材CD "
	xSql = xSql & ",M_業者企業食材.企業CD "
	xSql = xSql & ",M_業者企業食材.食材ID "
	xSql = xSql & ",M_業者企業食材.取扱開始日 "
	xSql = xSql & ",M_業者企業食材.取扱終了日 "
	xSql = xSql & ",M_業者企業食材.大分類CD "
	xSql = xSql & ",M_業者企業食材.中分類CD "
	xSql = xSql & ",M_業者企業食材.相場品区分 "
	xSql = xSql & ",M_業者企業食材.業者相場品区分 "
	xSql = xSql & ",M_業者企業食材.諸口区分 "
	xSql = xSql & ",M_企業仕入先.相場品使用区分 "
	xSql = xSql & ",業者単位.単位名称 AS 業者単位名称 "
	xSql = xSql & ",企業単位.単位名称 "
	xSql = xSql & ",M_業者企業食材.業者単価単位 "
	xSql = xSql & ",M_業者企業食材.単価単位 "
	xSql = xSql & ",M_業者企業食材.企業更新ﾌﾗｸﾞ "
	xSql = xSql & ",M_企業仕入先.業者委任ﾌﾗｸﾞ "
	xSql = xSql & ",M_業者企業食材.業者店舗旧単価適用区分 "
	xSql = xSql & ",M_業者企業食材.業者店舗新単価適用区分 "
	xSql = xSql & ",M_業者企業食材.店舗旧単価適用区分 "
	xSql = xSql & ",M_業者企業食材.店舗新単価適用区分 "
	xSql = xSql & ",M_業者企業食材.業者取扱開始日 "
	xSql = xSql & ",M_業者企業食材.業者取扱終了日 "
	'--業者2,3価情報
	xSql = xSql & ",M_業者企業食材_単価_２価目.業者新単価開始日 AS 業者新単価開始日_２価目 "
	xSql = xSql & ",M_業者企業食材_単価_２価目.業者本部旧売価 AS 業者本部旧売価_２価目 "
	xSql = xSql & ",M_業者企業食材_単価_２価目.業者本部新売価 AS 業者本部新売価_２価目 "
	xSql = xSql & ",M_業者企業食材_単価_２価目.業者店舗旧売価 AS 業者店舗旧売価_２価目 "
	xSql = xSql & ",M_業者企業食材_単価_２価目.業者店舗新売価 AS 業者店舗新売価_２価目 "
	xSql = xSql & ",M_業者企業食材_単価_２価目.業者店舗旧単価適用区分 AS 業者店舗旧単価適用区分_２価目 "
	xSql = xSql & ",M_業者企業食材_単価_２価目.業者店舗新単価適用区分 AS 業者店舗新単価適用区分_２価目 "
	xSql = xSql & ",M_業者企業食材_単価_３価目.業者新単価開始日 AS 業者新単価開始日_３価目 "
	xSql = xSql & ",M_業者企業食材_単価_３価目.業者本部旧売価 AS 業者本部旧売価_３価目 "
	xSql = xSql & ",M_業者企業食材_単価_３価目.業者本部新売価 AS 業者本部新売価_３価目 "
	xSql = xSql & ",M_業者企業食材_単価_３価目.業者店舗旧売価 AS 業者店舗旧売価_３価目 "
	xSql = xSql & ",M_業者企業食材_単価_３価目.業者店舗新売価 AS 業者店舗新売価_３価目 "
	xSql = xSql & ",M_業者企業食材_単価_３価目.業者店舗旧単価適用区分 AS 業者店舗旧単価適用区分_３価目 "
	xSql = xSql & ",M_業者企業食材_単価_３価目.業者店舗新単価適用区分 AS 業者店舗新単価適用区分_３価目 "
	'--企業2,3価情報
	xSql = xSql & ",M_業者企業食材_単価_２価目.新単価開始日 AS 新単価開始日_２価目 "
	xSql = xSql & ",M_業者企業食材_単価_２価目.本部旧売価 AS 本部旧売価_２価目 "
	xSql = xSql & ",M_業者企業食材_単価_２価目.本部新売価 AS 本部新売価_２価目 "
	xSql = xSql & ",M_業者企業食材_単価_２価目.店舗旧売価 AS 店舗旧売価_２価目 "
	xSql = xSql & ",M_業者企業食材_単価_２価目.店舗新売価 AS 店舗新売価_２価目 "
	xSql = xSql & ",M_業者企業食材_単価_２価目.店舗旧単価適用区分 AS 店舗旧単価適用区分_２価目 "
	xSql = xSql & ",M_業者企業食材_単価_２価目.店舗新単価適用区分 AS 店舗新単価適用区分_２価目 "
	xSql = xSql & ",M_業者企業食材_単価_３価目.新単価開始日 AS 新単価開始日_３価目 "
	xSql = xSql & ",M_業者企業食材_単価_３価目.本部旧売価 AS 本部旧売価_３価目 "
	xSql = xSql & ",M_業者企業食材_単価_３価目.本部新売価 AS 本部新売価_３価目 "
	xSql = xSql & ",M_業者企業食材_単価_３価目.店舗旧売価 AS 店舗旧売価_３価目 "
	xSql = xSql & ",M_業者企業食材_単価_３価目.店舗新売価 AS 店舗新売価_３価目 "
	xSql = xSql & ",M_業者企業食材_単価_３価目.店舗旧単価適用区分 AS 店舗旧単価適用区分_３価目 "
	xSql = xSql & ",M_業者企業食材_単価_３価目.店舗新単価適用区分 AS 店舗新単価適用区分_３価目 "
	xSql = xSql & ",CASE "
	xSql = xSql & "	WHEN M_業者企業食材_単価_２価目.食材ID IS NULL "
	xSql = xSql & " THEN"
	xSql = xSql & " 0 "
	xSql = xSql & "	ELSE "
	xSql = xSql & " 1 "
	xSql = xSql & " END AS 業者企業食材_単価_２価目有無 "
	xSql = xSql & ",CASE "
	xSql = xSql & "	WHEN M_業者企業食材_単価_３価目.食材ID IS NULL "
	xSql = xSql & " THEN"
	xSql = xSql & " 0 "
	xSql = xSql & "	ELSE "
	xSql = xSql & " 1 "
	xSql = xSql & " END AS 業者企業食材_単価_３価目有無 "
	xSql = xSql & ",M_企業仕入先.承認２重化使用ﾌﾗｸﾞ "
    xSql = xSql & ",M_業者企業食材.発注入数"
    xSql = xSql & ",M_業者企業食材.発注単位"
    xSql = xSql & ",M_業者企業食材.消費税区分"
    xSql = xSql & ",M_業者企業食材.発注区分"
    xSql = xSql & ",M_業者企業食材.物流区分"
    xSql = xSql & ",M_業者企業食材.新二次店開始日"
    xSql = xSql & ",M_業者企業食材.二次店仕入先CD"
    xSql = xSql & ",M_業者企業食材.小数発注"
    xSql = xSql & ",M_業者企業食材.備考"
    xSql = xSql & ",M_業者企業食材.業者発注入数"
    xSql = xSql & ",M_業者企業食材.業者発注単位"
    xSql = xSql & ",M_業者企業食材.業者消費税区分"
    xSql = xSql & ",M_業者企業食材.業者発注区分"
    xSql = xSql & ",M_業者企業食材.業者物流区分"
    xSql = xSql & ",M_業者企業食材.業者新二次店開始日"
    xSql = xSql & ",M_業者企業食材.業者二次店仕入先CD"
    xSql = xSql & ",M_業者企業食材.業者小数発注"
    xSql = xSql & ",M_業者企業食材.業者備考"

	'--From句の取得元----------------------------------------
	xSql = xSql & " FROM "
	xSql = xSql & " M_業者企業食材 WITH(NOLOCK) "
	
	'--M_業者企業食材_承認履歴のJoin
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & " SELECT * FROM M_業者企業食材_承認履歴 WITH(NOLOCK) "
    xSql = xSql & " WHERE NOT EXISTS ( "
    xSql = xSql & " 	SELECT * FROM M_業者企業食材_承認履歴 TMP WITH(NOLOCK) "
    xSql = xSql & " 	WHERE TMP.食材ID = M_業者企業食材_承認履歴.食材ID "
    xSql = xSql & " 	AND TMP.更新日時 > M_業者企業食材_承認履歴.更新日時  "
    xSql = xSql & " ) "
	xSql = xSql & " ) AS 承認履歴"
	xSql = xSql & " ON 承認履歴.[食材ID] = [M_業者企業食材].[食材ID]"
	
	'--M_企業仕入先のJoin
	xSql = xSql & " INNER JOIN "
	xSql = xSql & " M_企業仕入先 WITH(NOLOCK) "
	xSql = xSql & " ON "
    xSql = xSql & " M_業者企業食材.企業CD = M_企業仕入先.企業CD "		
    xSql = xSql & " AND "
    xSql = xSql & " M_業者企業食材.業者CD = M_企業仕入先.仕入先CD " 
    
    '--M_単位（業者用，企業用）のJoin
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " M_単位 AS 業者単位 WITH(NOLOCK) "
    xSql = xSql & " ON "
    xSql = xSql & " M_業者企業食材.業者単価単位 = 業者単位.単位CD " 
    
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " M_単位 AS 企業単位 WITH(NOLOCK) "
    xSql = xSql & " ON "
    xSql = xSql & " M_業者企業食材.単価単位 = 企業単位.単位CD " 
    
    '--M_業者企業食材_単価（２価用，３価用）のJoin
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " M_業者企業食材_単価 AS M_業者企業食材_単価_２価目 WITH(NOLOCK) "
    xSql = xSql & " ON "
    xSql = xSql & " M_業者企業食材.食材ID = M_業者企業食材_単価_２価目.食材ID "
    xSql = xSql & " AND "
    xSql = xSql & " M_業者企業食材_単価_２価目.食材ID枝番 = 2 "
    
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & " M_業者企業食材_単価 AS M_業者企業食材_単価_３価目 WITH(NOLOCK) "
    xSql = xSql & " ON "
    xSql = xSql & " M_業者企業食材.食材ID = M_業者企業食材_単価_３価目.食材ID "
    xSql = xSql & " AND "
    xSql = xSql & " M_業者企業食材_単価_３価目.食材ID枝番 = 3 "
    
    
    xSql = xSql & ") AS WK_業者ﾃﾞｰﾀ取得 "
    
    '**JOIN**==================================================================================================
    '--M_企業食材の旧企業食材CD or 新企業食材CDを取得
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & " SELECT "
    xSql = xSql & " 企業CD "
    xSql = xSql & ",企業食材CD "
    xSql = xSql & ",旧食材ID AS 食材ID "
    xSql = xSql & " FROM "
    xSql = xSql & " M_企業食材 WITH(NOLOCK) "
    xSql = xSql & " WHERE "
    xSql = xSql & " 企業CD = ? "
    	 Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
	xSql = xSql & "  UNION SELECT "
	xSql = xSql & " 企業CD "
	xSql = xSql & ",企業食材CD "
	xSql = xSql & ",新食材ID AS 食材ID "
	xSql = xSql & " FROM "
	xSql = xSql & " M_企業食材 WITH(NOLOCK) "
	xSql = xSql & " WHERE "
	xSql = xSql & "企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
	xSql = xSql & " ) AS 新規食材 "
	xSql = xSql & " ON "
	xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.食材ID = 新規食材.食材ID "
	
	'--M_食材地区単価の旧企業食材CD or 新企業食材CDを取得
	xSql = xSql & " LEFT JOIN ( "
	xSql = xSql & " SELECT "
	xSql = xSql & " 企業CD "
	xSql = xSql & ",企業食材CD "
	xSql = xSql & ",新食材ID AS 食材ID "
	xSql = xSql & " FROM "
	xSql = xSql & " M_食材地区単価 WITH(NOLOCK) "
	xSql = xSql & " WHERE 企業CD = ? "
		 Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
	xSql = xSql & "UNION SELECT "
	xSql = xSql & " 企業CD "
	xSql = xSql & ",企業食材CD "
	xSql = xSql & ",旧食材ID AS 食材ID "
	xSql = xSql & " FROM "
	xSql = xSql & " M_食材地区単価 WITH(NOLOCK) "
	xSql = xSql & " WHERE 企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
	xSql = xSql & ") AS 地区食材 "
	xSql = xSql & " ON "
	xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.食材ID = 地区食材.食材ID " 
	
	'--M_食材店舗単価の旧企業食材CD or 新企業食材CDを取得
	xSql = xSql & " LEFT JOIN ( "
	xSql = xSql & " SELECT "
	xSql = xSql & " 企業CD "
	xSql = xSql & ",企業食材CD "
	xSql = xSql & ",新食材ID AS 食材ID "
	xSql = xSql & " FROM "
	xSql = xSql & " M_食材店舗単価 WITH(NOLOCK) "
	xSql = xSql & " WHERE 企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
	xSql = xSql & " UNION SELECT "
	xSql = xSql & " 企業CD "
	xSql = xSql & ",企業食材CD "
	xSql = xSql & ",旧食材ID AS 食材ID "
	xSql = xSql & " FROM "
	xSql = xSql & " M_食材店舗単価 WITH(NOLOCK) "
	xSql = xSql & " WHERE "
	xSql = xSql & " 企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
	xSql = xSql & " ) AS 店舗食材 "
	xSql = xSql & " ON "
	xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.食材ID = 店舗食材.食材ID "
	
	'--M_企業食材の情報取得
	xSql = xSql & " LEFT JOIN M_企業食材 WITH(NOLOCK) "
	xSql = xSql & " ON "
	xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.企業CD = M_企業食材.企業CD "
	xSql = xSql & " AND "
	xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.企業食材CD = M_企業食材.企業食材CD "
	
	'--M_大分類・M_中分類の情報(業者)の取得
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " M_大分類 AS 業者大分類 WITH(NOLOCK) "
	xSql = xSql & " ON "
	xSql = xSql & " 業者大分類.企業CD = WK_業者ﾃﾞｰﾀ取得.企業CD"
	xSql = xSql & " AND "
	xSql = xSql & " 業者大分類.大分類CD = WK_業者ﾃﾞｰﾀ取得.大分類CD "
	
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " M_中分類 AS 業者中分類 WITH(NOLOCK) "
	xSql = xSql & " ON "
	xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.企業CD = 業者中分類.企業CD "
	xSql = xSql & " AND "
	xSql = xSql & " 業者大分類.大分類CD = 業者中分類.大分類CD "
	xSql = xSql & " AND "
	xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.中分類CD = 業者中分類.中分類CD "	
	
	'--M_大分類・M_中分類の情報(企業)の取得
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " M_大分類 AS 企業大分類 WITH(NOLOCK) "
	xSql = xSql & " ON "
	xSql = xSql & " 企業大分類.企業CD = M_企業食材.企業CD "
	xSql = xSql & " AND "
	xSql = xSql & " 企業大分類.大分類CD = M_企業食材.大分類CD "
	
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " M_中分類 AS 企業中分類 WITH(NOLOCK) "
	xSql = xSql & " ON "
	xSql = xSql & " M_企業食材.企業CD = 企業中分類.企業CD "
	xSql = xSql & " AND "
	xSql = xSql & " 企業大分類.大分類CD = 企業中分類.大分類CD "
	xSql = xSql & " AND "
	xSql = xSql & " M_企業食材.中分類CD = 企業中分類.中分類CD "	
	
	
	'--M_食材登録ﾙｰﾙの情報の取得
	xSql = xSql & " LEFT JOIN M_食材登録ﾙｰﾙ WITH(NOLOCK) "
	xSql = xSql & " ON "
	xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.企業CD = M_食材登録ﾙｰﾙ.企業CD "
	xSql = xSql & " AND "
	xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.業者CD = M_食材登録ﾙｰﾙ.仕入先CD "


	'--M_業者企業食材_承認履歴の情報の取得
	xSql = xSql & " LEFT JOIN M_業者企業食材_承認履歴  M_RIREK WITH(NOLOCK) "
	xSql = xSql & " ON "
	xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.食材ID = M_RIREK.食材ID "
	xSql = xSql & " AND "
	xSql = xSql & " M_RIREK.ステータス IN (8,9) "
	xSql = xSql & " AND M_RIREK.ID = ( "
	xSql = xSql & "     SELECT MAX(ID) AS MAX_ID "
	xSql = xSql & "     FROM  M_業者企業食材_承認履歴 WITH(NOLOCK) "
	xSql = xSql & "     WHERE M_業者企業食材_承認履歴.食材ID = M_RIREK.食材ID ) "
	
	'--M_業者企業食材_処理中の情報の取得
	xSql = xSql & " LEFT JOIN M_業者企業食材_処理中  M_SYORI WITH(NOLOCK) "
	xSql = xSql & " ON WK_業者ﾃﾞｰﾀ取得.食材ID = M_SYORI.食材ID "
		
	'**WHERE条件を取得**
	Call asCreateWhereSQL(xintStatus, xSqlWhere, xParameterList)
	xSql =xSql & xSqlWhere

    xSql = xSql & " OPTION(RECOMPILE) "

	xParameterList.CommandTimeout = 120 'タイムアウト時間延長

    xContinue = False
    xRetryCount = 0

    'リトライループの実装
    Do 
        xContinue = False

        'INSERT実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkData(meisai_ajax_search.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If xDBResult.IsSystemRetryPossible() Then
                If xRetryCount < P_CON_MAX_RETRY_COUNT Then
                    'リトライ可能(継続)
                    xRetryCount = xRetryCount + 1
                    xContinue = True
                Else
                    'リトライ不可(回数超過)
                    apintKensaku = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                    Call csWriteErrorLog("afInsertWorkData(meisai_ajax_search.asp)","リトライ回数を超過しました。")
                    Set xParameterList = Nothing
                    Exit Function
                End If
            Else
                'リトライ不可(その他エラー)
                apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
                Set xParameterList = Nothing
                Exit Function
            End If
        End Select
    Loop While xContinue

    Set xParameterList = Nothing
    afInsertWorkData = True

End Function

Function afSearchData()
'************************************************************************
'*  関数名      : Function afSearchData()
'*  機能概要    : 明細取得SQLの作成
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 14.04.18 食材却下対応 by樋野
'*              : Rev 14.06.20 却下時に日付範囲条件追加 by福岡
'*              : Rev 15.1.19  企業食材名称・企業食材ｶﾅ名称未入力時承認は不可とする by福岡
'*              : Rev 15.9.14  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 15.11.12 No.15_061 食材承認画面の検索項目追加 by 末永
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    
    xlngRecordFrom = xintMaxCount * (xlngCurrentPage - 1) + 1
    xlngRecordTo   = xintMaxCount * xlngCurrentPage
    
    afSearchData = False

    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [WTM_業者企業食材_承認一覧] WITH(NOLOCK) "
    xSql = xSql & " WHERE  SESSIONID = ? "
    xSql = xSql & "   AND   作成日時 = ? "
    xSql = xSql & "   AND サーバー名 = ? "
    Call xParameterList.AddVarchar(xstrSessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrSearchTime, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & " AND [行番号] > 0"
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afSearchData(meisai_ajax_search.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        xlngRcdNum = CLng(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        Set xParameterList = Nothing
        If cfSystemRetryPossible(apintSearchResult) Then
            apintKensaku = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
        End If
        Exit Function
    End Select
    xParameterList.Clear()
    
    '**取得項目**=============================================================================================
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "    [ステータス] "
    xSql = xSql & "  , [登録日付] "
    xSql = xSql & "  , [修正日付] "
    xSql = xSql & "  , [企業反映日付] "
    xSql = xSql & "  , [確認日付] "
    xSql = xSql & "  , [仕入先略称] "
    xSql = xSql & "  , [企業食材CD] "
    xSql = xSql & "  , [企業食材名称_企業] "
    xSql = xSql & "  , [企業食材名称_業者] "
    xSql = xSql & "  , [企業食材ｶﾅ名称_業者] "
    xSql = xSql & "  , [規格] "
    xSql = xSql & "  , [業者新単価開始日] "
    xSql = xSql & "  , [業者本部旧売価] "
    xSql = xSql & "  , [業者店舗旧売価] "
    xSql = xSql & "  , [業者本部新売価] "
    xSql = xSql & "  , [業者店舗新売価] "
    xSql = xSql & "  , [新単価開始日] "
    xSql = xSql & "  , [本部旧売価] "
    xSql = xSql & "  , [店舗旧売価] "
    xSql = xSql & "  , [本部新売価] "
    xSql = xSql & "  , [店舗新売価] "
    xSql = xSql & "  , [業者CD] "
    xSql = xSql & "  , [業者食材CD] "
    xSql = xSql & "  , [食材ID] "
    xSql = xSql & "  , [取扱開始日] "
    xSql = xSql & "  , [取扱終了日] "
    xSql = xSql & "  , [大分類CD_業者] "
    xSql = xSql & "  , [大分類名称_業者] "
    xSql = xSql & "  , [中分類CD_業者] "
    xSql = xSql & "  , [中分類名称_業者] "
    xSql = xSql & "  , [大分類CD_企業] "
    xSql = xSql & "  , [大分類名称_企業] "
    xSql = xSql & "  , [中分類CD_企業] "
    xSql = xSql & "  , [中分類名称_企業] "
    xSql = xSql & "  , [相場品区分] "
    xSql = xSql & "  , [業者相場品区分] "
    xSql = xSql & "  , [諸口区分] "
    xSql = xSql & "  , [相場品使用区分] "
    xSql = xSql & "  , [単価単位] "
    xSql = xSql & "  , [単位名称] "
    xSql = xSql & "  , [業者単価単位] "
    xSql = xSql & "  , [業者単位名称] "
    xSql = xSql & "  , [企業更新ﾌﾗｸﾞ] "
    xSql = xSql & "  , [業者委任ﾌﾗｸﾞ] "
    xSql = xSql & "  , [モードチェック] "
    xSql = xSql & "  , [企業CD_地区食材] "
    xSql = xSql & "  , [企業CD_店舗食材] "
    xSql = xSql & "  , [業者店舗旧単価適用区分] "
    xSql = xSql & "  , [業者店舗新単価適用区分] "
    xSql = xSql & "  , [店舗旧単価適用区分] "
    xSql = xSql & "  , [店舗新単価適用区分] "
    xSql = xSql & "  , [業者取扱開始日] "
    xSql = xSql & "  , [業者取扱終了日] "
    xSql = xSql & "  , [業者新単価開始日_2価目] "
    xSql = xSql & "  , [業者本部旧売価_2価目] "
    xSql = xSql & "  , [業者本部新売価_2価目] "
    xSql = xSql & "  , [業者店舗旧売価_2価目] "
    xSql = xSql & "  , [業者店舗新売価_2価目] "
    xSql = xSql & "  , [業者店舗旧単価適用区分_2価目] "
    xSql = xSql & "  , [業者店舗新単価適用区分_2価目] "
    xSql = xSql & "  , [業者新単価開始日_3価目] "
    xSql = xSql & "  , [業者本部旧売価_3価目] "
    xSql = xSql & "  , [業者本部新売価_3価目] "
    xSql = xSql & "  , [業者店舗旧売価_3価目] "
    xSql = xSql & "  , [業者店舗新売価_3価目] "
    xSql = xSql & "  , [業者店舗旧単価適用区分_3価目] "
    xSql = xSql & "  , [業者店舗新単価適用区分_3価目] "
    xSql = xSql & "  , [新単価開始日_2価目] "
    xSql = xSql & "  , [本部旧売価_2価目] "
    xSql = xSql & "  , [本部新売価_2価目] "
    xSql = xSql & "  , [店舗旧売価_2価目] "
    xSql = xSql & "  , [店舗新売価_2価目] "
    xSql = xSql & "  , [店舗旧単価適用区分_2価目] "
    xSql = xSql & "  , [店舗新単価適用区分_2価目] "
    xSql = xSql & "  , [新単価開始日_3価目] "
    xSql = xSql & "  , [本部旧売価_3価目] "
    xSql = xSql & "  , [本部新売価_3価目] "
    xSql = xSql & "  , [店舗旧売価_3価目] "
    xSql = xSql & "  , [店舗新売価_3価目] "
    xSql = xSql & "  , [店舗旧単価適用区分_3価目] "
    xSql = xSql & "  , [店舗新単価適用区分_3価目] "
    xSql = xSql & "  , [業者企業食材_単価_2価目有無] "
    xSql = xSql & "  , [業者企業食材_単価_3価目有無] "
    xSql = xSql & "  , [承認2重化使用ﾌﾗｸﾞ] "
    xSql = xSql & "  , [自動付番区分] "
    xSql = xSql & "  , [企業食材CD桁数区分] "
    xSql = xSql & "  , [企業食材CD桁数] "
    xSql = xSql & "  , [企業食材CD頭文字区分] "
    xSql = xSql & "  , [企業食材CD頭文字] "
    xSql = xSql & "  , [使用コード範囲区分] "
    xSql = xSql & "  , [使用コード範囲開始] "
    xSql = xSql & "  , [使用コード範囲終了] "
    xSql = xSql & "  , [処理対象ﾌﾗｸﾞ] "
    xSql = xSql & "  , [入力企業食材CD] "
    xSql = xSql & "  , [選択大分類CD] "
    xSql = xSql & "  , [選択中分類CD] "
    xSql = xSql & "  , [処理中ﾌﾗｸﾞ] "
    xSql = xSql & "  , [行番号] "
    xSql = xSql & " FROM [WTM_業者企業食材_承認一覧] WITH(NOLOCK) "
    xSql = xSql & " WHERE  SESSIONID = ? "
    xSql = xSql & "   AND   作成日時 = ? "
    xSql = xSql & "   AND サーバー名 = ? "
    Call xParameterList.AddVarchar(xstrSessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrSearchTime, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    xSql = xSql & " AND [行番号] BETWEEN ? AND ?"
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)      '行番号, numeric(4, 0)

	xSql = xSql & " ORDER BY 行番号 "

	apintSearchResult = cfSelectArrayData_CPT(xSql,xParameterList,apMeisaiListCnt,aparrMeisaiData,"afSearchData(meisai_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) 
    Select Case apintSearchResult
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        Set xParameterList = Nothing
        apintKensaku = P_CON_MEISAI_KENSAKU_NONE
        Exit Function
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        If cfSystemRetryPossible(apintSearchResult) Then
            apintKensaku = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
        End If
        Exit Function
    End Select

    xParameterList.Clear()
    'SQL文(他ページ処理対象選択有ﾌﾗｸﾞの取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " ISNULL(MAX(処理対象ﾌﾗｸﾞ),0) AS 他ページ処理対象選択有ﾌﾗｸﾞ "
    xSql = xSql & " FROM [WTM_業者企業食材_承認一覧] WITH(NOLOCK) "
    xSql = xSql & " WHERE  SESSIONID = ? "
    xSql = xSql & "   AND   作成日時 = ? "
    xSql = xSql & "   AND サーバー名 = ? "
    Call xParameterList.AddVarchar(xstrSessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrSearchTime, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    xSql = xSql & " AND NOT( [行番号] BETWEEN ? AND ? ) "
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)      '行番号, numeric(4, 0)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afSearchData(meisai_ajax_search.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngShoriTaishoSelectedFlg = CLng(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        Set xParameterList = Nothing
        If cfSystemRetryPossible(apintSearchResult) Then
            apintKensaku = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
        End If
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afSearchData = True
        
End Function
	
Sub asCreateWhereSQL(ByVal vStatusKbn, ByRef rSqlWhere, ByRef rParameterList)
'************************************************************************
'*  関数名　　: Sub asCreateWhereSQL()
'*  機能概要　: 明細取得,一括承認時のWhere句を作成する
'*  引数　　　: vStatusKbn       ： ｽﾃｰﾀｽ
'*            : rSqlWhere        ： WHERE句
'*            : rParameterList   ： パラメータリスト
'*  戻り値    : 無し
'*  備考　　　:
'*  更新履歴  : Rev 13.11.19 新規作成 by森川
'*            : Rev 14.04.18 食材却下対応 by樋野
'*            : Rev 15.11.12 No.15_061 食材承認画面の検索項目追加 by 末永
'*            : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応 by 藤本
'************************************************************************
    Dim xarrShiire
    Dim xarrSyokuzai
    
    Dim xSql
    
    Dim xIdx
    Dim xVal

	
	
	xSql = ""
	'**WHERE条件**=====================================================================================
	xSql = xSql & " WHERE "
	xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.企業CD= ? " 
		Call rParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
	
	'--必須項目が登録されていること-----------------
	'---業者食材名称
	xSql = xSql & " AND  "
	xSql = xSql & " IsNULL(WK_業者ﾃﾞｰﾀ取得.業者食材名称,'') <> ''  "

	'---業者食材ｶﾅ名称
	xSql = xSql & " AND "
	xSql = xSql & " IsNULL(WK_業者ﾃﾞｰﾀ取得.業者食材ｶﾅ名称,'') <> ''  "
		
	'---業者食材CD
	xSql = xSql & " AND"
	xSql = xSql & " IsNULL(WK_業者ﾃﾞｰﾀ取得.業者食材CD,'') <> ''  "
	
	
	'--ステータス-----------------
	Select Case vStatusKbn
	Case P_CON_STATUS_ALL
	'*********************************************************************************
	' ◆全件
	' 条件
	'   	登録日付・修正日付が入っていない AND 企業反映日付が対象期間内
	'     OR
	'       修正日付が入っていない AND 登録日付が対象期間内
	'     OR
	'       修正日付が入っている AND 修正日付が対象期間内
	'*********************************************************************************
	
		xSql = xSql & " AND ( "
		
		xSql = xSql & " ( "
		'--登録日付が入ってない かつ 修正日付が入ってない
		xSql = xSql & " IsNull(WK_業者ﾃﾞｰﾀ取得.登録日付,'') = ''  "
		xSql = xSql & " AND "
		xSql = xSql & " IsNull(WK_業者ﾃﾞｰﾀ取得.修正日付,'') = ''  "
		
		xSql = xSql & " AND "
		'--企業反映日付が対象期間内
		xSql = xSql & " IsNull(WK_業者ﾃﾞｰﾀ取得.企業反映日付,'') <> ''  "
		xSql = xSql & " AND "
		xSql = xSql & " (WK_業者ﾃﾞｰﾀ取得.企業反映日付 BETWEEN ? AND ? ) "
			Call rParameterList.AddVarchar(xstrTaisyoKikan_From & " 00:00:00",19)	        '対象期間From…Varchar(19)
			Call rParameterList.AddVarchar(xstrTaisyoKikan_To & " 23:59:59",19)	        '対象期間To…Varchar(19)
		
		xSql = xSql & " ) OR "
				   
		xSql = xSql & " ( "

		'--修正日付が入っていない
		xSql = xSql & " IsNull(WK_業者ﾃﾞｰﾀ取得.修正日付,'') = ''  "
		
		xSql = xSql & " AND "
		'--登録日付が対象期間内
		xSql = xSql & " (WK_業者ﾃﾞｰﾀ取得.登録日付 BETWEEN ? AND ? ) "
			Call rParameterList.AddVarchar(xstrTaisyoKikan_From & " 00:00:00",19)	        '対象期間From…Varchar(19)
			Call rParameterList.AddVarchar(xstrTaisyoKikan_To & " 23:59:59",19)	        '対象期間To…Varchar(19)
			
		xSql = xSql & " ) OR "
				   
		xSql = xSql & " ( "
		
		'--修正日付が対象期間内
		xSql = xSql & " IsNull(WK_業者ﾃﾞｰﾀ取得.修正日付,'') <> ''  "
		xSql = xSql & " AND "
		xSql = xSql & " ( WK_業者ﾃﾞｰﾀ取得.修正日付 BETWEEN ? AND ? )"
			Call rParameterList.AddVarchar(xstrTaisyoKikan_From & " 00:00:00",19)	        '対象期間From…Varchar(19)
			Call rParameterList.AddVarchar(xstrTaisyoKikan_To & " 23:59:59",19)	        '対象期間To…Varchar(19)
		
		xSql = xSql & " )"
		
		xSql = xSql & " )"
		
	Case P_CON_STATUS_UNAPPROVED_SHINKI_ONLY
	'*********************************************************************************
	' ◆未承認（新規）
	'*********************************************************************************
		xSql = xSql & " AND ( "
				
		xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.ステータス = 0 "
		
		xSql = xSql & " AND ( "
		'--登録日付が対象期間内
		xSql = xSql & " (WK_業者ﾃﾞｰﾀ取得.登録日付 BETWEEN ? AND ? ) "
			Call rParameterList.AddVarchar(xstrTaisyoKikan_From & " 00:00:00",19)	        '対象期間From…Varchar(19)
			Call rParameterList.AddVarchar(xstrTaisyoKikan_To & " 23:59:59",19)	        '対象期間To…Varchar(19)
		xSql = xSql & " OR "
		'--修正日付が対象期間内
		xSql = xSql & " (WK_業者ﾃﾞｰﾀ取得.修正日付 BETWEEN ? AND ?) "
			Call rParameterList.AddVarchar(xstrTaisyoKikan_From & " 00:00:00",19)	        '対象期間From…Varchar(19)
			Call rParameterList.AddVarchar(xstrTaisyoKikan_To & " 23:59:59",19)	        '対象期間To…Varchar(19)
		xSql = xSql & " ) "
		
		
		xSql = xSql & " ) "
		
		xSql = xSql & " AND ( "
	
		xSql = xSql & " ISNULL(M_RIREK.ステータス,0) NOT IN (8) "   
		
		xSql = xSql & " ) "    
	
	Case P_CON_STATUS_UNAPPROVED_KOUSHIN_ONLY
	'*********************************************************************************
	' ◆未承認（更新）
	'*********************************************************************************
		xSql = xSql & " AND ("
		
		xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.ステータス = 1 "
		
		xSql = xSql & " AND "
		
		'--登録日付 or 修正日付が対象期間内
		xSql = xSql & " ISNULL(WK_業者ﾃﾞｰﾀ取得.修正日付,WK_業者ﾃﾞｰﾀ取得.登録日付) BETWEEN ? AND ?  "
			Call rParameterList.AddVarchar(xstrTaisyoKikan_From & " 00:00:00",19)	        '対象期間From…Varchar(19)
			Call rParameterList.AddVarchar(xstrTaisyoKikan_To & " 23:59:59",19)	        '対象期間To…Varchar(19)
		
		xSql = xSql & " )"
		
		xSql = xSql & " AND ( "
		
		xSql = xSql & " ISNULL(M_RIREK.ステータス,0) NOT IN (9) "  
		
		xSql = xSql & " ) "   
        
        xSql = xSql & afCreateToriEndDateSql

	Case P_CON_STATUS_UNAPPROVED_SHINKI_KOUSHIN	
	'*********************************************************************************
	' ◆未承認（新規／更新）
	'*********************************************************************************
		
		xSql = xSql & " AND (( "
		
		xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.ステータス = 0 "
		
		xSql = xSql & " )"
		
        xSql = xSql & " OR ( "

		xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.ステータス = 1 "

        xSql = xSql & afCreateToriEndDateSql

        xSql = xSql & " ))"

		xSql = xSql & " AND  "
		
		'--登録日付 or 修正日付が対象期間内
		xSql = xSql & " ISNULL(WK_業者ﾃﾞｰﾀ取得.修正日付,WK_業者ﾃﾞｰﾀ取得.登録日付) BETWEEN ? AND ?  "
			Call rParameterList.AddVarchar(xstrTaisyoKikan_From & " 00:00:00",19)	        '対象期間From…Varchar(19)
			Call rParameterList.AddVarchar(xstrTaisyoKikan_To & " 23:59:59",19)	        '対象期間To…Varchar(19)
		
    	
	Case P_CON_STATUS_UNCHECKED
	'*********************************************************************************
	' ◆未確認（=承認済）
	'*********************************************************************************
		xSql = xSql & " AND ("
		xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.ステータス = 2 "
		
		xSql = xSql & " AND "
		xSql = xSql & " ( WK_業者ﾃﾞｰﾀ取得.確認日付 IS NULL "
		xSql = xSql & " OR "
		xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.確認日付 < WK_業者ﾃﾞｰﾀ取得.企業反映日付 ) "
		
		xSql = xSql & " AND "
		xSql = xSql & " ( WK_業者ﾃﾞｰﾀ取得.企業反映日付 BETWEEN ? AND ? ) "
		    Call rParameterList.AddVarchar(xstrTaisyoKikan_From & " 00:00:00",19)	    '対象期間From…Varchar(19)
			Call rParameterList.AddVarchar(xstrTaisyoKikan_To & " 23:59:59",19)	        '対象期間To…Varchar(19)
		
		xSql = xSql & " )"
		
		
    Case P_CON_STATUS_CHECKED
	'*********************************************************************************
	' ◆確認済
	'*********************************************************************************   
	
	    xSql = xSql & " AND ("
	    xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.ステータス = 3 "
		
		xSql = xSql & " AND "
		xSql = xSql & " ( WK_業者ﾃﾞｰﾀ取得.確認日付 IS NOT NULL "
		xSql = xSql & " AND "
		xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.確認日付 > WK_業者ﾃﾞｰﾀ取得.企業反映日付 ) "
		
		xSql = xSql & " AND "
		
		'--確認日付が対象期間内
		xSql = xSql & " (WK_業者ﾃﾞｰﾀ取得.確認日付 BETWEEN ? AND ? ) "
		    Call rParameterList.AddVarchar(xstrTaisyoKikan_From & " 00:00:00",19)	    '対象期間From…Varchar(19)
			Call rParameterList.AddVarchar(xstrTaisyoKikan_To & " 23:59:59",19)	        '対象期間To…Varchar(19)
		
		xSql = xSql & " )"
	

    Case P_CON_STATUS_REJECT
	'*********************************************************************************
	' ◆却下
	'*********************************************************************************   

        xSql = xSql & " AND ( "
        
        xSql = xSql & " ISNULL(M_RIREK.ステータス,0) IN (8,9) " 
 
' Add -S- Rev 14.6.20
 		xSql = xSql & " AND  "
		
		'--登録日付 or 修正日付が対象期間内
		xSql = xSql & " ISNULL(WK_業者ﾃﾞｰﾀ取得.修正日付,WK_業者ﾃﾞｰﾀ取得.登録日付) BETWEEN ? AND ?  "
			Call rParameterList.AddVarchar(xstrTaisyoKikan_From & " 00:00:00",19)	        '対象期間From…Varchar(19)
			Call rParameterList.AddVarchar(xstrTaisyoKikan_To & " 23:59:59",19)	        '対象期間To…Varchar(19)
' Add -E- Rev 14.6.20
       
        xSql = xSql & " ) "

	End Select
	
    '--検索押下時間-----------------
    xSql = xSql & " AND ("
    xSql = xSql & " CASE "
    xSql = xSql & " WHEN IsNull(WK_業者ﾃﾞｰﾀ取得.修正日付,'') <> '' "
	xSql = xSql & " THEN "
	xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.修正日付 "
	xSql = xSql & " ELSE WK_業者ﾃﾞｰﾀ取得.登録日付 "
	xSql = xSql & " END ) < = ? "
		Call rParameterList.AddVarchar(apstrSearchTime,19)	    '検索ボタン押下時刻…Varchar(19)
	
	'--検索条件入力内容-----------------
	'--仕入先CD
	If xstrShiiresaki <> 0 Then
		xarrShiire = Split(xstrShiiresaki,",")
		xSql = xSql & " AND "
        xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.業者CD IN ( "
            For xIdx = 0 To Ubound(xarrShiire)-1
	            'パラメータ入力用に値をセット
	            xVal = CLng(xarrShiire(xIdx))
	            xSql = xSql & "?,"
	                Call rParameterList.AddNumeric(xVal,8,0)	'仕入先CD…Numeric(8,0)
	        Next
	        xVal = CLng(xarrShiire(xIdx))
	        xSql = xSql & "?) "
	            Call rParameterList.AddNumeric(xVal,8,0)	'仕入先CD…Numeric(8,0)
	End If
	
	'--食材CD
	Select Case xintShokuzaiCDSearchKbn
	Case P_CON_SEARCH_KUBUN_CODE_SINGLE
	'値指定
		If xstrSyokuzaiCD_From <> "" Then
			xSql = xSql & " AND "
	        xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.企業食材CD = ? "
	            Call rParameterList.AddVarchar(xstrSyokuzaiCD_From,13)	'食材CD…Varchar(13)
	    End If
	Case P_CON_SEARCH_KUBUN_CODE_MULTI
	'複数指定
		If xstrSyokuzaiCDMulti <> "" Then
			xarrSyokuzai = Split(Replace(xstrSyokuzaiCDMulti,vbCrLf,vbLf),vbLf)
			xSql = xSql & " AND "
	        xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.企業食材CD IN ( "
	        For xIdx = 0 To Ubound(xarrSyokuzai)-1
	            'パラメータ入力用に値をセット
	            xVal = CStr(xarrSyokuzai(xIdx))
	            xSql = xSql & "?,"
	                Call rParameterList.AddVarchar(xVal,13)	'食材CD…Varchar(13)
	        Next
	        xVal = CStr(xarrSyokuzai(xIdx))
	        xSql = xSql & "?) "
	            Call rParameterList.AddVarchar(xVal,13)	'食材CD…Varchar(13)
	    End If       
	Case P_CON_SEARCH_KUBUN_CODE_FORWARD
	'前方一致
		If xstrSyokuzaiCD_From <> "" Then
			xSql = xSql & " AND "
	        xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.企業食材CD like ? "
	        	Call rParameterList.AddVarchar(xstrSyokuzaiCD_From & "%",14)	'食材CD…Varchar(13)
	    End If
	Case P_CON_SEARCH_KUBUN_CODE_RANGE
	'範囲指定
		If xstrSyokuzaiCD_From <> "" And xstrSyokuzaiCD_To <>"" Then
			xSql = xSql & " AND "
	        xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.企業食材CD BETWEEN ? AND ? "
	        	Call rParameterList.AddVarchar(xstrSyokuzaiCD_From,13)	'食材CD…Varchar(13)
	        	Call rParameterList.AddVarchar(xstrSyokuzaiCD_To,13)	'食材CD…Varchar(13)
	    Else
	    	If xstrSyokuzaiCD_From <> "" Then
	    		xSql = xSql & " AND "
	        	xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.企業食材CD >= ? "
	        		Call rParameterList.AddVarchar(xstrSyokuzaiCD_From,13)	'食材CD…Varchar(13)
	        Else
	        	If xstrSyokuzaiCD_To <> "" Then
	        		xSql = xSql & " AND "
	        		xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.企業食材CD <= ? "
	        			Call rParameterList.AddVarchar(xstrSyokuzaiCD_To,13)	'食材CD…Varchar(13)
	        	End If
	        End If
	    End If
	End Select
	
	'--食材名称
	If xstrSyokuzaiNM <> "" Then
		xSql = xSql & " AND "
	    xSql = xSql & " ( WK_業者ﾃﾞｰﾀ取得.企業食材名称 like ? "
			Call rParameterList.AddVarchar("%" & xstrSyokuzaiNM & "%",52)	'食材名称…Varchar(52)
		xSql = xSql & " OR "
		xSql = xSql & " WK_業者ﾃﾞｰﾀ取得.企業食材ｶﾅ名称 like ? ) "
			Call rParameterList.AddVarchar("%" & xstrSyokuzaiNM & "%",52)	'食材名称…Varchar(52)
	End If
	
	'--大分類
	If CLng(right(xintChubunrui,4)) = 0 And xintDaibunrui <> 0 Then
		xSql = xSql & " AND "
	    xSql = xSql & " ( WK_業者ﾃﾞｰﾀ取得.大分類CD = ? "
	    	Call rParameterList.AddNumeric(xintDaibunrui, 4, 0)	'大分類CD
        xSql = xSql & " OR "
        xSql = xSql & " M_企業食材.大分類CD = ? ) "
            Call rParameterList.AddNumeric(xintDaibunrui, 4, 0)	'大分類CD	    	        
	End If
	
	'--中分類
	If CLng(right(xintChubunrui,4)) <> 0 then
		xSql = xSql & " AND ( "
	    xSql = xSql & " ( WK_業者ﾃﾞｰﾀ取得.大分類CD = ? "
	    	Call rParameterList.AddNumeric(CLng(left(xintChubunrui,4)), 4, 0)	'大分類CD
	    xSql = xSql & " OR "
	    xSql = xSql & " M_企業食材.大分類CD = ? ) "
	        Call rParameterList.AddNumeric(CLng(left(xintChubunrui,4)), 4, 0)	'大分類CD
	    xSql = xSql & " AND "
	    xSql = xSql & " ( WK_業者ﾃﾞｰﾀ取得.中分類CD = ? "
	        Call rParameterList.AddNumeric(CLng(right(xintChubunrui,4)), 4, 0)	'中分類CD
	    xSql = xSql & " OR "
	    xSql = xSql & " M_企業食材.中分類CD = ? ) "
	    	Call rParameterList.AddNumeric(CLng(right(xintChubunrui,4)), 4, 0)	'中分類CD
	    xSql = xSql & " ) "
	End If
	
	rSqlWhere = xSql
	
	
End Sub

Function afCreateToriEndDateSql()
'************************************************************************
'*  関数名      : Function afCreateToriEndDateSql()
'*  機能概要    : 未承認更新時、取扱終了日のみの更新有無チェックSqlを取得
'*  引数        : 
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 15.11.12 No.15_061 食材承認画面の検索項目追加 by 末永
'************************************************************************
    Dim xSql
    xSql = ""

    Select Case xintUpdateToriEndDateKbn
    Case P_CON_UPDATE_TORI_END_DATE_ONLY    
        xSql = xSql & " AND WK_業者ﾃﾞｰﾀ取得.相場品区分 = WK_業者ﾃﾞｰﾀ取得.業者相場品区分"
        xSql = xSql & " AND WK_業者ﾃﾞｰﾀ取得.新単価開始日 = WK_業者ﾃﾞｰﾀ取得.業者新単価開始日"
        xSql = xSql & " AND WK_業者ﾃﾞｰﾀ取得.本部旧売価 = WK_業者ﾃﾞｰﾀ取得.業者本部旧売価"
        xSql = xSql & " AND WK_業者ﾃﾞｰﾀ取得.本部新売価 = WK_業者ﾃﾞｰﾀ取得.業者本部新売価"
        xSql = xSql & " AND WK_業者ﾃﾞｰﾀ取得.店舗旧売価 = WK_業者ﾃﾞｰﾀ取得.業者店舗旧売価"
        xSql = xSql & " AND WK_業者ﾃﾞｰﾀ取得.店舗新売価 = WK_業者ﾃﾞｰﾀ取得.業者店舗新売価"
        xSql = xSql & " AND WK_業者ﾃﾞｰﾀ取得.店舗旧単価適用区分 = WK_業者ﾃﾞｰﾀ取得.業者店舗旧単価適用区分"
        xSql = xSql & " AND WK_業者ﾃﾞｰﾀ取得.店舗新単価適用区分 = WK_業者ﾃﾞｰﾀ取得.業者店舗新単価適用区分"
        xSql = xSql & " AND WK_業者ﾃﾞｰﾀ取得.単価単位 = WK_業者ﾃﾞｰﾀ取得.業者単価単位"
        xSql = xSql & " AND WK_業者ﾃﾞｰﾀ取得.発注入数 = WK_業者ﾃﾞｰﾀ取得.業者発注入数"
        xSql = xSql & " AND WK_業者ﾃﾞｰﾀ取得.発注単位 = WK_業者ﾃﾞｰﾀ取得.業者発注単位"
        xSql = xSql & " AND WK_業者ﾃﾞｰﾀ取得.消費税区分 = WK_業者ﾃﾞｰﾀ取得.業者消費税区分"
        xSql = xSql & " AND WK_業者ﾃﾞｰﾀ取得.発注区分 = WK_業者ﾃﾞｰﾀ取得.業者発注区分"
        xSql = xSql & " AND WK_業者ﾃﾞｰﾀ取得.物流区分 = WK_業者ﾃﾞｰﾀ取得.業者物流区分"
        xSql = xSql & " AND WK_業者ﾃﾞｰﾀ取得.新二次店開始日 = WK_業者ﾃﾞｰﾀ取得.業者新二次店開始日"
        xSql = xSql & " AND WK_業者ﾃﾞｰﾀ取得.二次店仕入先CD = WK_業者ﾃﾞｰﾀ取得.業者二次店仕入先CD"
        xSql = xSql & " AND WK_業者ﾃﾞｰﾀ取得.小数発注 = WK_業者ﾃﾞｰﾀ取得.業者小数発注"
        xSql = xSql & " AND WK_業者ﾃﾞｰﾀ取得.備考 = WK_業者ﾃﾞｰﾀ取得.業者備考"
        xSql = xSql & " AND WK_業者ﾃﾞｰﾀ取得.取扱開始日 = WK_業者ﾃﾞｰﾀ取得.業者取扱開始日"


    Case P_CON_UPDATE_TORI_END_DATE_EXCEPT
        xSql = xSql & " AND (WK_業者ﾃﾞｰﾀ取得.相場品区分 <> WK_業者ﾃﾞｰﾀ取得.業者相場品区分"
        xSql = xSql & " OR WK_業者ﾃﾞｰﾀ取得.新単価開始日 <> WK_業者ﾃﾞｰﾀ取得.業者新単価開始日"
        xSql = xSql & " OR WK_業者ﾃﾞｰﾀ取得.本部旧売価 <> WK_業者ﾃﾞｰﾀ取得.業者本部旧売価"
        xSql = xSql & " OR WK_業者ﾃﾞｰﾀ取得.本部新売価 <> WK_業者ﾃﾞｰﾀ取得.業者本部新売価"
        xSql = xSql & " OR WK_業者ﾃﾞｰﾀ取得.店舗旧売価 <> WK_業者ﾃﾞｰﾀ取得.業者店舗旧売価"
        xSql = xSql & " OR WK_業者ﾃﾞｰﾀ取得.店舗新売価 <> WK_業者ﾃﾞｰﾀ取得.業者店舗新売価"
        xSql = xSql & " OR WK_業者ﾃﾞｰﾀ取得.店舗旧単価適用区分 <> WK_業者ﾃﾞｰﾀ取得.業者店舗旧単価適用区分"
        xSql = xSql & " OR WK_業者ﾃﾞｰﾀ取得.店舗新単価適用区分 <> WK_業者ﾃﾞｰﾀ取得.業者店舗新単価適用区分"
        xSql = xSql & " OR WK_業者ﾃﾞｰﾀ取得.単価単位 <> WK_業者ﾃﾞｰﾀ取得.業者単価単位"
        xSql = xSql & " OR WK_業者ﾃﾞｰﾀ取得.発注入数 <> WK_業者ﾃﾞｰﾀ取得.業者発注入数"
        xSql = xSql & " OR WK_業者ﾃﾞｰﾀ取得.発注単位 <> WK_業者ﾃﾞｰﾀ取得.業者発注単位"
        xSql = xSql & " OR WK_業者ﾃﾞｰﾀ取得.消費税区分 <> WK_業者ﾃﾞｰﾀ取得.業者消費税区分"
        xSql = xSql & " OR WK_業者ﾃﾞｰﾀ取得.発注区分 <> WK_業者ﾃﾞｰﾀ取得.業者発注区分"
        xSql = xSql & " OR WK_業者ﾃﾞｰﾀ取得.物流区分 <> WK_業者ﾃﾞｰﾀ取得.業者物流区分"
        xSql = xSql & " OR WK_業者ﾃﾞｰﾀ取得.新二次店開始日 <> WK_業者ﾃﾞｰﾀ取得.業者新二次店開始日"
        xSql = xSql & " OR WK_業者ﾃﾞｰﾀ取得.二次店仕入先CD <> WK_業者ﾃﾞｰﾀ取得.業者二次店仕入先CD"
        xSql = xSql & " OR WK_業者ﾃﾞｰﾀ取得.小数発注 <> WK_業者ﾃﾞｰﾀ取得.業者小数発注"
        xSql = xSql & " OR WK_業者ﾃﾞｰﾀ取得.備考 <> WK_業者ﾃﾞｰﾀ取得.業者備考"
        xSql = xSql & " OR WK_業者ﾃﾞｰﾀ取得.取扱開始日 <> WK_業者ﾃﾞｰﾀ取得.業者取扱開始日"
        xSql = xSql & ")"
	End Select

    afCreateToriEndDateSql = xSql

End Function

Function afGetSafeOfFoodKbn()
'************************************************************************
'*  関数名      : Function afGetSafeOfFoodKbn()
'*  機能概要    : 食の安全サービス使用区分の取得
'*  引数        : 
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 15.9.14  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	Dim xData
	
	afGetSafeOfFoodKbn = False
	
	Set xParameterList = New ParameterList
	
	xSql = " SELECT "
	xSql = xSql & " 食の安心情報ｻｰﾋﾞｽ使用区分 "
	xSql = xSql & " FROM "
	xSql = xSql & " M_企業修正 "
	xSql = xSql & " WHERE "
	xSql = xSql & " 企業CD= ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
	
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xData, "afGetSafeOfFoodKbn(meisai_ajax_search.asp)",apstrLogName,apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apintSafeofFoodDispFlg = cfTryCLng(xData,0)
    Case SQL_DATA_NONE
        apintSafeofFoodDispFlg = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintKensaku = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
	Set xParameterList = Nothing
	
	afGetSafeOfFoodKbn = True

End Function

Function afGetFDBData(ByVal vlngGyosyaCD, ByVal vstrSyokuzaiCD,ByRef rintFlg, ByRef rResultData())
'************************************************************************
'*  関数名      : Function afGetFDBData()
'*  機能概要    : FDB商品情報の取得
'*  引数        : ByVal vlngGyosyaCD   : 業者CD
'*              : ByVal vstrSyokuzaiCD : 業者食材CD
'*              : ByRef rintFlg		   : 品質情報表示ﾌﾗｸﾞ
'*              : ByRef rResultData	   : 検索データ格納配列
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 14.09.17 FDB取得処理回数対応（優先順位1～5を一度で取得） by佐藤
'*              : Rev 15.9.14  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'************************************************************************
	Const X_CON_TBLFLG_MAKER_SHIIRE_SYOHIN = 0		'M_FDB商品関連_企業・TBLFLG：ﾒｰｶｰ／仕入先登録商品
	Const X_CON_TBLFLG_GAISYOKUKIGYO_SYOHIN = 1		'M_FDB商品関連_企業・TBLFLG：外食企業登録商品
	
	Dim xFromTbl		'M_FDB商品関連_企業 or M_FDB商品関連
	Dim xJoinTbl		'M_FDB商品情報_商品基本他_企業 or M_FDB商品情報_商品基本他
	
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	Dim xintCnt
	
	Dim xIdx
	
	afGetFDBData = False
	
	Set xParameterList = New ParameterList
	
	For xIdx = 1 to 5
	
	    'データ取得テーブルの設定
	    Select Case xIdx
	    Case 1
	    '1：【関連付けﾕｰｻﾞ=企業,登録ﾕｰｻﾞ=企業】
		    xFromTbl = "M_FDB商品関連_企業"
		    xJoinTbl = "M_FDB商品情報_商品基本他_企業"
	    Case 2
	    '2：【関連付けﾕｰｻﾞ=企業（企業指定有）,登録ﾕｰｻﾞ=仕入先 or ﾒｰｶｰ】
		    xFromTbl = "M_FDB商品関連_企業"
		    xJoinTbl = "M_FDB商品情報_商品基本他"
	    Case 3
	    '3：【関連付けﾕｰｻﾞ=企業（企業指定無）,登録ﾕｰｻﾞ=仕入先orメーカー】
		    xFromTbl = "M_FDB商品関連_企業"
		    xJoinTbl = "M_FDB商品情報_商品基本他"
	    Case 4
	    '4：【関連付けﾕｰｻﾞ=仕入先（企業指定有）,登録ﾕｰｻﾞ=仕入先orメーカー】
		    xFromTbl = "M_FDB商品関連"
		    xJoinTbl = "M_FDB商品情報_商品基本他"
	    Case 5
	    '5：【関連付けﾕｰｻﾞ=仕入先（企業指定無）,登録ﾕｰｻﾞ=仕入先orメーカー】
		    xFromTbl = "M_FDB商品関連"
		    xJoinTbl = "M_FDB商品情報_商品基本他"
	    End Select
    	
	    '優先順位が1以外の場合はUNION
	    If xIdx <> 1 Then
		    xSql = xSql & " UNION "
	    End If
    	
	    xSql = xSql & "SELECT "
    	
	    If xIdx = 1 Then
		    xSql = xSql & " FDB商品関連.企業CD "
	    Else
		    xSql = xSql & " FDB商品関連.業者CD "
	    End If
    	
	    xSql = xSql & ",FDB商品関連.メーカーコード "
	    xSql = xSql & ",FDB商品関連.メーカープライベートコード "
	    xSql = xSql & ",FDB商品関連.共通商品コード "
	    xSql = xSql & ",FDB商品関連.ITFコード "
	    xSql = xSql & ",FDB商品関連.FDBFLG "
	    xSql = xSql & ",? AS 自社登録フラグ "
        If xIdx = 1 Then
	        Call xParameterList.AddNumeric(1,1,0)	'自社登録フラグ…Numeric(1,0)
        Else 
	        Call xParameterList.AddNumeric(0,1,0)	'自社登録フラグ…Numeric(1,0)
        End If
  
 	    xSql = xSql & "," & xIdx & " AS 優先フラグ "
   		
	    xSql = xSql & " FROM "
	    xSql = xSql & xFromTbl & " AS FDB商品関連 "
    	
	    xSql = xSql & " LEFT JOIN "
	    xSql = xSql & xJoinTbl & " AS FDB商品情報 "
	    xSql = xSql & " ON "
	    If xIdx = 1 Then
		    xSql = xSql & " FDB商品関連.企業CD = FDB商品情報.企業CD "
	    Else
		    xSql = xSql & " ( "
		    xSql = xSql & " CASE "
		    xSql = xSql & " WHEN FDB商品関連.FDBFLG = 1 "
		    xSql = xSql & " THEN 0 "
		    xSql = xSql & " ELSE FDB商品関連.業者CD "
		    xSql = xSql & " END "
	        xSql = xSql & " ) = FDB商品情報.業者CD "
	    End If
	    xSql = xSql & " AND "
	    xSql = xSql & " FDB商品関連.メーカーコード = FDB商品情報.メーカーコード "
	    xSql = xSql & " AND "
	    xSql = xSql & " FDB商品関連.メーカープライベートコード = FDB商品情報.メーカープライベートコード "
	    xSql = xSql & " AND "
	    xSql = xSql & " FDB商品関連.共通商品コード = FDB商品情報.共通商品コード "
    	
	    If xIdx <> 1 Then
		    'M_FDBASPIT使用期間のJOIN
		    xSql = xSql & " LEFT JOIN "
		    xSql = xSql & " M_FDBASPIT使用期間 "
		    xSql = xSql & " ON "
		    xSql = xSql & " FDB商品情報.業者CD = M_FDBASPIT使用期間.業者CD "
		    xSql = xSql & " AND "
	        xSql = xSql & " FDB商品情報.メーカーコード = M_FDBASPIT使用期間.メーカーコード "
		    xSql = xSql & " AND "
		    xSql = xSql & " FDB商品情報.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード "
		    xSql = xSql & " AND "
		    xSql = xSql & " FDB商品情報.共通商品コード = M_FDBASPIT使用期間.共通商品コード "
	    End If
    	
	    xSql = xSql & " WHERE "
	    xSql = xSql & " FDB商品関連.業者CD = ? "
	    Call xParameterList.AddNumeric(vlngGyosyaCD,8,0)	'業者CD…Numeric(8,0)
    	
	    xSql = xSql & " AND "
	    xSql = xSql & " FDB商品関連.企業CD = ? "
	    Select Case xIdx
	    Case 1,2,4
		    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
	    Case 3,5
		    Call xParameterList.AddNumeric(0,8,0)	'企業CD(=0)…Numeric(8,0)
	    End Select
    	
	    xSql = xSql & " AND "
	    xSql = xSql & " FDB商品関連.業者食材CD = ? "
	    Call xParameterList.AddVarchar(vstrSyokuzaiCD ,13)	'業者食材CD…Varchar(13)	
	    If xIdx = 1 Then
		    xSql = xSql & " AND "
		    xSql = xSql & " FDB商品関連.TBLFLG= ? "
		    Call xParameterList.AddNumeric(X_CON_TBLFLG_GAISYOKUKIGYO_SYOHIN,1,0)	'TBLFLG…Numeric(1,0)
	    ElseIf xIdx = 2 or xIdx = 3 Then
		    xSql = xSql & " AND "
		    xSql = xSql & " FDB商品関連.TBLFLG= ? "
		    Call xParameterList.AddNumeric(X_CON_TBLFLG_MAKER_SHIIRE_SYOHIN,1,0)	'TBLFLG…Numeric(1,0)
	    End If
    	
	    If xIdx <> 1 Then
		    xSql = xSql & " AND "
		    xSql = xSql & " ( "
		    xSql = xSql & " CASE "
		    xSql = xSql & " WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用開始日, '') = '' "
		    xSql = xSql & " THEN '0000/00/00' "
		    xSql = xSql & " ELSE M_FDBASPIT使用期間.ASPIT使用開始日 "
		    xSql = xSql & " END "
	        xSql = xSql & " ) < = ? "
    	    Call xParameterList.AddVarchar(Left(xstrSystemdate,10),10)	'システム日付…Varchar(10)
    	    
	        xSql = xSql & " AND "
		    xSql = xSql & " ( "
		    xSql = xSql & " CASE "
		    xSql = xSql & " WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用終了日, '') = '' "
		    xSql = xSql & " THEN '9999/99/99' "
		    xSql = xSql & " ELSE M_FDBASPIT使用期間.ASPIT使用終了日 "
		    xSql = xSql & " END "
	        xSql = xSql & " ) > = ? "
    	    Call xParameterList.AddVarchar(Format(DateAdd("yyyy",-1,now()),"yyyy/mm/dd"),10)	'システム日付-1年…Varchar(10)
	    End If	
	
	Next
	
	xSql = xSql & " ORDER BY 優先フラグ"
	
    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xintCnt, rResultData, "afGetFDBData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rintFlg = 1
    Case SQL_DATA_NONE
        rintFlg = 0
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Response.Clear()
        If cfSystemRetryPossible(xResultCode) Then
            Response.Write("timeout")
        Else
            Response.Write("err")
        End If
        Response.End
        Exit Function
    End Select
    Set xParameterList = Nothing
	
	afGetFDBData = True
	

End Function

Function afGetDaibunruiData()
'************************************************************************
'*  関数名      : Function afGetDaibunruiData()
'*  機能概要    : 大分類のリストデータ取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 14.09.10 新規作成 by 佐藤
'*              : Rev 15.9.14  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'************************************************************************
	
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	Dim xintCnt
	
	afGetDaibunruiData = False
	
	Set xParameterList = New ParameterList
	
    xSql = "SELECT"
    xSql = xSql & " [M_大分類].[大分類CD]"
    xSql = xSql & ",[M_大分類].[大分類名称]"
    xSql = xSql & ",[M_大分類].[企業CD]"
    xSql = xSql & " FROM [M_大分類]"
    xSql = xSql & " INNER JOIN "
    xSql = xSql & "(SELECT"
    xSql = xSql & " 企業CD"
    xSql = xSql & ",MIN(表示順) AS 表示順"
    xSql = xSql & " FROM ("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, xstrKitenDay, "0", "0", xParameterList)
    xSql = xSql & ") AS WK_店舗"
    xSql = xSql & " GROUP BY "
    xSql = xSql & " 企業CD"
    xSql = xSql & ") AS WK_企業"
    xSql = xSql & " ON WK_企業.企業CD = [M_大分類].[企業CD]"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " WK_企業.表示順"
    xSql = xSql & ",[M_大分類].[企業CD]"
    xSql = xSql & ",[M_大分類].[大分類CD]"
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xintCnt, aparrDaibunruiData, "afGetDaibunruiData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Response.Clear()
        If cfSystemRetryPossible(xResultCode) Then
            Response.Write("timeout")
        Else
            Response.Write("err")
        End If
        Response.End
        Exit Function
    End Select
    Set xParameterList = Nothing
	
	afGetDaibunruiData = True

End Function

Function afGetDaiChubunruiData()
'************************************************************************
'*  関数名      : Function afGetDaiChubunruiData()
'*  機能概要    : 大分類・中分類のリストデータ取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 14.09.10 新規作成 by 佐藤
'*              : Rev 15.9.14  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'************************************************************************
	
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	Dim xintCnt
	
	Dim xIdx
	Dim xWhere_Daibunrui    '大分類CDWhere条件用
	Dim xDaibunrui_back     '大分類CD比較用
	Dim xIdx_d
	Dim xDaibunruiCd
	
	afGetDaiChubunruiData = False
	
	Set xParameterList = New ParameterList
	
	xSql = "SELECT"
	xSql = xSql & " [M_中分類].[中分類CD]"
	xSql = xSql & ",[M_中分類].[中分類名称]"
	xSql = xSql & ",[M_中分類].[企業CD]"
	xSql = xSql & ",[M_中分類].[大分類CD]"
	xSql = xSql & " FROM [M_中分類]"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & "(SELECT"
	xSql = xSql & " 企業CD"
	xSql = xSql & ",MIN(表示順) AS 表示順"
	xSql = xSql & " FROM ("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, xstrKitenDay, "0", "0", xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " GROUP BY "
	xSql = xSql & " 企業CD"
	xSql = xSql & ") AS WK_企業"
	xSql = xSql & " ON WK_企業.企業CD = [M_中分類].[企業CD]"
   
    xDaibunrui_back = ""
    
    '明細表示分の大分類CDで中分類リストを抽出する
    For xIdx = 0 To UBound(aparrMeisaiData, 2)
    
        For xIdx_d = 0 To 1
        
            If (xIdx_d = 0) Then
            'M_業者企業食材・大分類CD
                xDaibunruiCd = aparrMeisaiData(P_CON_COL_G_DAIBUNRUICD, xIdx)
            Else
            'M_企業食材・大分類CD
                xDaibunruiCd = aparrMeisaiData(P_CON_COL_K_DAIBUNRUICD, xIdx)
            End If
            
            If (xDaibunruiCd <> "0") and Not Isnull(xDaibunruiCd) Then

	            If xDaibunrui_back = "" Then
                    xWhere_Daibunrui = xWhere_Daibunrui & "?"
        	        
                    Call xParameterList.AddNumeric(xDaibunruiCd, 4, 0)		'大分類CD…Numeric(4, 0)	

                    '大分類CDを比較用にセット
	                xDaibunrui_back = xDaibunruiCd
    	            
	            Else
	            
	                'すでに条件に同じ大分類CDがあったら条件に追加しない
	                If (InStr(xDaibunrui_back, xDaibunruiCd) = 0) Then
    	                
	                    If xWhere_Daibunrui = "" Then
		                    xWhere_Daibunrui = xWhere_Daibunrui & "?"
	                    Else
		                    xWhere_Daibunrui = xWhere_Daibunrui & ", ?"
	                    End If
            	        
	                    Call xParameterList.AddNumeric(xDaibunruiCd, 4, 0)		'大分類CD…Numeric(4, 0)	
    	                
	                    '大分類CDを比較用にセット
	                    xDaibunrui_back = xDaibunrui_back & "," & xDaibunruiCd
	                End If    
	            End If
            End If            
            
        Next

    Next    	
	
    if (xWhere_Daibunrui <> "") Then
        xSql = xSql & " WHERE [M_中分類].[大分類CD] IN (" & xWhere_Daibunrui & ")"
    End If
	
	xSql = xSql & " ORDER BY"
	xSql = xSql & " WK_企業.表示順"
	xSql = xSql & ",[M_中分類].[企業CD]"
	xSql = xSql & ",[M_中分類].[大分類CD]"
	xSql = xSql & ",[M_中分類].[中分類CD]"
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apintChubunruiCnt, aparrChubunruiData, "afGetDaiChubunruiData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Response.Clear()
        If cfSystemRetryPossible(xResultCode) Then
            Response.Write("timeout")
        Else
            Response.Write("err")
        End If
        Set xParameterList = Nothing
        Response.End
        Exit Function
    End Select
	Set xParameterList = Nothing
	
	afGetDaiChubunruiData = True

End Function

Function afGetQualityValue_SecretFlg(ByVal vDataTbl(), ByRef rQualityFlg, ByRef rValueFlg)
'************************************************************************
'*  関数名      : Function afGetQualityValue_SecretFlg()
'*  機能概要    : 品質・価格非公開フラグの取得
'*  引数        : ByVal vDataTbl    : FDB商品情報配列 (IN)
'*              : ByRef rQualityFlg : 品質非公開ﾌﾗｸﾞ (OUT)
'*              : ByRef rValueFlg   : 価格非公開ﾌﾗｸﾞ(OUT)
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 15.9.14  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	Dim xintCnt
	Dim xTempTbl()
	
	afGetQualityValue_SecretFlg = False
	
	Set xParameterList = New ParameterList
	
	xSql = " SELECT "
	xSql = xSql & " M_FDB公開商品.品質非公開ﾌﾗｸﾞ "
	xSql = xSql & ",M_FDB公開商品.価格非公開ﾌﾗｸﾞ "
	xSql = xSql & " FROM "
	xSql = xSql & " M_FDB公開商品 "
	xSql = xSql & " WHERE "
	xSql = xSql & " M_FDB公開商品.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
	xSql = xSql & " AND "
	xSql = xSql & " M_FDB公開商品.業者CD = ? "
		Call xParameterList.AddNumeric(vDataTbl(X_CON_COL_GYOSYA_CD,0),8,0)	'業者CD…Numeric(8,0)
	xSql = xSql & " AND "
	xSql = xSql & " M_FDB公開商品.メーカーコード = ? "
		Call xParameterList.AddVarchar(vDataTbl(X_CON_COL_MAKER_CD,0),9)	'メーカーコード…Varchar(9)
	xSql = xSql & " AND "
	xSql = xSql & " M_FDB公開商品.メーカープライベートコード = ? "
		Call xParameterList.AddVarchar(vDataTbl(X_CON_COL_MAKER_PRIVATECD,0),13)	'メーカープライベートコード…Varchar(13)
	xSql = xSql & " AND "
	xSql = xSql & " M_FDB公開商品.共通商品コード = ? "
		Call xParameterList.AddVarchar(vDataTbl(X_CON_COL_COMITEM_CD,0),13)	'共通商品コード…Varchar(13)
		
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xintCnt, xTempTbl, "afGetQualityValue_SecretFlg(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rQualityFlg = xTempTbl(0,0)
        rValueFlg = xTempTbl(1,0)
    Case SQL_DATA_NONE
        rQualityFlg = 0
        rValueFlg = 0
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Response.Clear()
        If cfSystemRetryPossible(xResultCode) Then
            Response.Write("timeout")
        Else
            Response.Write("err")
        End If
        Response.End
        Exit Function
    End Select
	Set xParameterList = Nothing
	
	afGetQualityValue_SecretFlg = True


End Function

'///////////////////////////////////////▼表示処理関連関数▼/////////////////////////////////////////////////
Sub asCreateHtml_SearchResultDiv()
'************************************************************************
'*  関数名      : Sub asCreateHtml_SearchResultDiv() 
'*  機能概要    : 検索結果部(divMeisai)のHTMLを出力する
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 14.04.18 食材却下対応 by樋野
'*              : Rev 15.11.12 No.15_061 食材承認画面の検索項目追加 by 末永
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応 by 藤本
'************************************************************************
    Dim xArrShiire
    Dim xFromDayLbl
    Dim xToDayLbl
    Dim xYoubi
    Dim xDaibunruiLbl
    Dim xChubunruiLbl

    If apstrSourceId = "" Then
    
        '◆ステータス
        Select Case xintStatus
        Case P_CON_STATUS_ALL
            apstrStatusName = "全件"
        Case P_CON_STATUS_UNAPPROVED_SHINKI_ONLY
            apstrStatusName = "未承認（新規のみ）"
        Case P_CON_STATUS_UNAPPROVED_KOUSHIN_ONLY
            Select Case xintUpdateToriEndDateKbn
            Case P_CON_UPDATE_TORI_END_DATE_ONLY
                apstrStatusName = "未承認（更新のみ）（取扱終了日の更新のみ）"
            Case P_CON_UPDATE_TORI_END_DATE_EXCEPT
                apstrStatusName = "未承認（更新のみ）（取扱終了日の更新を除く）"
            Case Else
                apstrStatusName = "未承認（更新のみ）"
            End Select
        Case P_CON_STATUS_UNAPPROVED_SHINKI_KOUSHIN
            Select Case xintUpdateToriEndDateKbn
            Case P_CON_UPDATE_TORI_END_DATE_ONLY
                apstrStatusName = "未承認（新規／更新）（取扱終了日の更新のみ）"
            Case P_CON_UPDATE_TORI_END_DATE_EXCEPT
                apstrStatusName = "未承認（新規／更新）（取扱終了日の更新を除く）"
            Case Else
                apstrStatusName = "未承認（新規／更新）"
            End Select
        Case P_CON_STATUS_UNCHECKED
            apstrStatusName = "未確認"
        Case P_CON_STATUS_CHECKED
            apstrStatusName = "確認済"
        Case P_CON_STATUS_REJECT
            apstrStatusName = "却下"        
        End Select
    
        '◆仕入先
        If xstrShiiresaki = 0 Then
            apstrShiiresakiName = "選択無し"
        Else
            xarrShiire = Split(xstrShiiresaki,",")       
            apstrShiiresakiName = xarrShiire(0) & "  " & aparrMeisaiData(P_CON_COL_GYOSYANAME,0)
            If UBound(xarrShiire) <> 0 Then
                apstrShiiresakiName = apstrShiiresakiName & " 他" & UBound(xarrShiire) & "仕入先"
            End If 
        End If    
    
    
        '◆対象期間
        '--From
        xFromDayLbl = left(xstrTaisyoKikan_From,4) & "年" & mid(xstrTaisyoKikan_From,6,2) & "月" & right(xstrTaisyoKikan_From,2) & "日("
        xFromDayLbl = xFromDayLbl & WeekDayName(Weekday(xstrTaisyoKikan_From), True) & ")"
        '--To
        xToDayLbl = left(xstrTaisyoKikan_To,4) & "年" & mid(xstrTaisyoKikan_To,6,2) & "月" & right(xstrTaisyoKikan_To,2) & "日("
        xToDayLbl = xToDayLbl & WeekDayName(Weekday(xstrTaisyoKikan_To), True) & ")"
    
        '◆大分類
        If xintDaibunrui = 0 Then
            xDaibunruiLbl = "選択無し"
        Else
            xDaibunruiLbl = xintDaibunrui & "　" & xstrDaibunruiNM
        End If
    
        '◆中分類
        If CLng(right(xintChubunrui,4)) = 0 Then
            xChubunruiLbl = "選択無し"
        Else
            xChubunruiLbl = CLng(right(xintChubunrui,4)) & "　" & xstrChubunruiNM
        End If


        %>

        <!--検索実行条件表示部-->
        <div id="divMeisai_KensakuJoken" class="divKensakuFrame" style="height:auto; width:800px">
        <table width="100%">
            <colgroup>
                <col width="80">
		        <col width="20">
		        <col width="300">
		        <col width="80">
		        <col width="20">
		        <col width="300">
            </colgroup>
            <tr>
                <td>ステータス</td>
                <td>&nbsp;：&nbsp;</td>
                <td colspan="4" class="cell_left"><%=apstrStatusName%></td>
            </tr>
            <tr>
                <td>仕入先名</td>
                <td>&nbsp;：&nbsp;</td>
                <td colspan="4"><%=apstrShiiresakiName %></td>
            </tr>
            <tr>
                <td>対象期間</td>
                <td>&nbsp;：&nbsp;</td>
                <td colspan="4"><%=xFromDayLbl %>&nbsp;～&nbsp;<%=xToDayLbl %></td>
            </tr>
            <tr>
                <td>大分類名</td>
                <td>&nbsp;：&nbsp;</td>
                <td><%=xDaibunruiLbl %></td>
                <td>中分類名</td>
                <td>&nbsp;：&nbsp;</td>
                <td><%=xChubunruiLbl %></td>
        
            </tr>     

        </table>
        </div>

        <!--データチェック結果表示部-->
        <div id="divMeisai_DataCheckResult" >
        </div>
        <br>
        <!--明細表示部-->
        <div id="divMeisai_Meisai">
    <%  
    End If
    
    Call asCreateHtml_PgaeButton()      'ページボタン部のHTML
    Call asCreateHtml_Meisai_Search()   '明細部のHTML

    If apstrSourceId = "" Then
        %>
        </div>
        <%
        Call asCreateHtml_Meisai_Search_Bottom()   '明細下部のHTML
    End If
End Sub 


Sub asCreateHtml_PgaeButton()
'************************************************************************
'*  関数名      : Sub asCreateHtml_PgaeButton() 
'*  機能概要    : ボタン部のHTMLを出力する
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応 by 藤本
'************************************************************************
    Dim xPageMax    		'総ページ数
    Dim xVisibleBtnPrev     '前ページボタン・表示ﾌﾗｸﾞ
    Dim xVisibleBtnNext     '次ページボタン・表示ﾌﾗｸﾞ
    Dim xFirstPageFlg       '先頭ページﾌﾗｸﾞ
    Dim xLastPageFlg        '最終ページﾌﾗｸﾞ
    
    Dim xIdx
    
    '◆ページ遷移ボタンの設定
    '--総ページ数
    xPageMax = (CLng(xlngRcdNum) + CLng(xintMaxCount) -1 ) \CLng(xintMaxCount)
    xFirstPageFlg = cfIIf(xlngCurrentPage = 1,1,0)
    xLastPageFlg  = cfIIf(xlngCurrentPage = xPageMax,1,0)
    
    '--ボタン表示制御
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If xlngCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If xlngRcdNum > 0 And xlngCurrentPage < xPageMax Then
        xVisibleBtnNext = "visible"
    End If


'検索処理結果HTMLを作成
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>

<!--メッセージ-->
<div class="forMessage" style="width:900px; text-align:left;">
   文字が赤色になっている箇所は、仕入先様が変更された項目になります。 
</div>
<!--ページボタン表示部-->
<div id="divMeisaiPageButtons">
	<table>
	<tr>
		<td width="125px">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_INPAGE %>" id="imgSelectAll" class="img_button"  alt="ページ内全選択" />
		</td>
		<td width="160px">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL_INPAGE %>" id="imgSelectAll_Cancel" class="img_button"  alt="ページ内全選択解除"/>
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgMeisai_PagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
			 onclick="asMeisai_Redisplay(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgMeisai_PagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
			 onclick="asMeisai_Redisplay(this);" />
		</td>
		<td width="140px" class="cell_right" nowrap>
			<select id="selMeisai_Page" class="selNum4" style="vertical-align:middle;">
			<%	For xIdx = 1 To xPageMax %>
				<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xlngCurrentPage) %>><% = xIdx %></option>
			<%	Next %>
			</select>
			/<% = xPageMax %>ページ
		</td>
		<td width="60px" class="cell_left" nowrap>
			（<% = xlngRcdNum %>件）
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgMeisai_PageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
			 onclick="asMeisai_Redisplay(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgMeisai_PageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
			 onclick="asMeisai_Redisplay(this);" />
		</td>
		<td width="250px" class="cell_right">
			表示件数
			<select id="selMeisai_MaxCount" class="selNum3">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<%= aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xintMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>
	<!--ページ遷移用hidden項目-->
	<input type="hidden" id="hidMeisai_RcdNumber" name="hidMeisai_RcdNumber" value = "<%=xlngRcdNum %>" >
	<input type="hidden" id="hidMeisai_MaxCount" name="hidMeisai_MaxCount" value = "<%=xintMaxCount %>" >	
	<input type="hidden" id="hidMeisai_PageMax" name="hidMeisai_PageMax" value = "<%=xPageMax %>">
	<input type="hidden" id="hidMeisai_SelectedPage" name="hidMeisai_SelectedPage" value = "<% cwStr(xlngCurrentPage) %>">
	<input type="hidden" id="hidMeisai_DataCnt" name="hidMeisai_DataCnt" value = "<% cwStr(apMeisaiListCnt) %>">
	<input type="hidden" id="hidSearchTime" name="hidSearchTime" value = "<%=apstrSearchTime %>">
	<input type="hidden" id="hidIkkatsuFlg" name="hidIkkatsuFlg" >
	<input type="hidden" id="hidShoriTaishoSelectedFlg" name="hidShoriTaishoSelectedFlg" value = "<%cwStr(aplngShoriTaishoSelectedFlg) %>">
	<!--ページ再表示用hidden項目-->
	<input type="hidden" id="hidFirstPageFlg" name="hidFirstPageFlg" value = "<%=xFirstPageFlg %>">
	<input type="hidden" id="hidLastPageFlg" name="hidLastPageFlg" value = "<%=xLastPageFlg %>">
	<input type="hidden" id="hidMeisai_TotalCount" name="hidMeisai_TotalCount" value = "<%cwStr(xlngRcdNum) %>" >	
	<!--検索条件保持用hidden項目-->
	<input type="hidden" id="strStatusName"                 name="strStatusName"                 value = "<% cwStr(apstrStatusName) %>">
	<input type="hidden" id="strShiiresakiName"             name="strShiiresakiName"             value = "<% cwStr(apstrShiiresakiName) %>">
	<input type="hidden" id="strTaisyoKikanFrom"            name="strTaisyoKikanFrom"            value = "<% cwStr(xstrTaisyoKikan_From) %>">
	<input type="hidden" id="strTaisyoKikanTo"              name="strTaisyoKikanTo"              value = "<% cwStr(xstrTaisyoKikan_To) %>">
	<input type="hidden" id="intShokuzaiCDSearchKbn"        name="intShokuzaiCDSearchKbn"        value = "<% cwStr(xintShokuzaiCDSearchKbn) %>">
	<input type="hidden" id="strSyokuzaiCDFrom"             name="strSyokuzaiCDFrom"             value = "<% cwStr(xstrSyokuzaiCD_From) %>">
	<input type="hidden" id="strSyokuzaiCDTo"               name="strSyokuzaiCDTo"               value = "<% cwStr(xstrSyokuzaiCD_To) %>">
	<input type="hidden" id="strSyokuzaiCDMulti"            name="strSyokuzaiCDMulti"            value = "<% cwStr(xstrSyokuzaiCDMulti) %>">
    <input type="hidden" id="strSyokuzaiNM"                 name="strSyokuzaiNM"                 value = "<% cwStr(xstrSyokuzaiNM) %>">
	<input type="hidden" id="strDainbunruiNM"               name="strDainbunruiNM"               value = "<% cwStr(xstrDaibunruiNM) %>">
	<input type="hidden" id="strChunbunruiNM"               name="strChunbunruiNM"               value = "<% cwStr(xstrChubunruiNM) %>">
	<input type="hidden" id="intSort"                       name="intSort"                       value = "<% cwStr(xintSort) %>">
    
	<input type="hidden" id="strSourceId" name="strSourceId" >
	</div>


<%
End Sub

Sub asCreateHtml_Meisai_Search()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search() 
'*  機能概要    : 検索結果明細部のHTMLを出力する
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 14.04.18 食材却下対応 by樋野
'*              : Rev 14.09.17 FDB取得処理回数対応（優先順位1～5を一度で取得） by佐藤
'*              : Rev 15.1.19  企業食材名称・企業食材ｶﾅ名称未入力時承認は不可とする by福岡
'*              : Rev 15.03.24 企業食材CD・名称未設定時リンク表示対応 by 内田
'*              : Rev 15.9.24  企業食材コード付番ルール頭文字クリア処理追加(バグ対応) by tamura
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応 by 藤本
'************************************************************************
	'■定数宣言
	'【文字色変更用】
	Const X_CON_CELL_TORISTARTDATE		        = 0		'取扱開始日
	Const X_CON_CELL_TORIENDDATE		        = 1		'取扱終了日
	Const X_CON_CELL_SOUBAHIN			        = 2		'相場品区分（企相／業相）
	Const X_CON_CELL_SYOKUZAINM			        = 3		'企業食材名
	Const X_CON_CELL_DAIBUNRUINM		        = 4		'大分類名
	Const X_CON_CELL_CHUBUNRUINM		        = 5		'中分類名
	Const X_CON_CELL_TANNI				        = 6		'単位
	Const X_CON_CELL_TANKASTARTDATE		        = 7		'新単価開始日
	Const X_CON_CELL_HONBUTANKA			        = 8		'本部単価
	Const X_CON_CELL_HONBUTANKA_NEW		        = 9		'本部新単価
	Const X_CON_CELL_TENPOTANKA			        = 10	'店舗単価
	Const X_CON_CELL_TENPOTANKA_NEW		        = 11	'店舗新単価
	Const X_CON_CELL_TANKAKBN			        = 12	'単価適用区分
	Const X_CON_CELL_TANKAKBN_NEW		        = 13	'新単価適用区分
	'--2価目
	Const X_CON_CELL_TANKASTARTDATE_SECOND		= 14	'新単価開始日
	Const X_CON_CELL_HONBUTANKA_SECOND			= 15	'本部単価
	Const X_CON_CELL_HONBUTANKA_NEW_SECOND		= 16	'本部新単価
	Const X_CON_CELL_TENPOTANKA_SECOND			= 17	'店舗単価
	Const X_CON_CELL_TENPOTANKA_NEW_SECOND		= 18	'店舗新単価
	Const X_CON_CELL_TANKAKBN_SECOND			= 19	'単価適用区分
	Const X_CON_CELL_TANKAKBN_NEW_SECOND		= 20	'新単価適用区分
	'--3価目
	Const X_CON_CELL_TANKASTARTDATE_THIRD		= 21	'新単価開始日
	Const X_CON_CELL_HONBUTANKA_THIRD			= 22	'本部単価
	Const X_CON_CELL_HONBUTANKA_NEW_THIRD		= 23	'本部新単価
	Const X_CON_CELL_TENPOTANKA_THIRD			= 24	'店舗単価
	Const X_CON_CELL_TENPOTANKA_NEW_THIRD		= 25	'店舗新単価
	Const X_CON_CELL_TANKAKBN_THIRD			    = 26	'単価適用区分
	Const X_CON_CELL_TANKAKBN_NEW_THIRD		    = 27	'新単価適用区分
		
	
	'【食材コード・input区分】
	Const X_CON_INPUT_LABEL			= 0		'ラベル
	Const X_CON_INPUT_TEXT			= 1		'テキストボックス

	'■変数宣言
	Dim xSouba_Kigyo		    '相場品区分（企相）
	Dim xSouba_Gyosya		    '業者相場品区分（業相）
	Dim xStatusKbn			    'ｽﾃｰﾀｽ
	Dim xStatusLbl			    'ｽﾃｰﾀｽ（ラベル）
    Dim xIsStatusProcessing     'ｽﾃｰﾀｽが処理中の場合にTrue , それ以外はFalse
	Dim xChangeDay			    '変更日
	Dim xToriStartDate		    '取扱開始日
	Dim xToriEndDate		    '取扱終了日
	Dim xTankaFlg			    '地区単価・店舗単価の設定制御
	Dim xSyokuzaiCD			    '企業食材コード
	Dim xSyokuzaiCDInitialLbl   '企業食材コード頭文字（ラベル）
	Dim xSyokuzaiCDLbl		    '企業食材コード（ラベル）
	'-----------表示切替項目-------------------
	Dim xTanni					'単位
	Dim xTankaStartDate			'新単価開始日
	Dim xHonbuTanka				'本部単価
	Dim xHonbuTankaNew			'本部新単価
	Dim xTenpoTanka				'店舗単価
	Dim xTenpoTankaVal			'店舗単価計算結果
	Dim xTenpoTankaNew			'店舗新単価
	Dim xTenpoTankaNewVal		'店舗新単価計算結果
	Dim xTankaTekiyouKbn		'単価適用区分
	Dim xTankaTekiyouKbnLbl		'単価適用区分ラベル
	Dim xTankaTekiyouKbnNew		'新単価適用区分
	Dim xTankaTekiyouKbnNewLbl	'新単価適用区分ラベル
	'---業者委任フラグにより制御されるもの
	Dim xSyokuzaiNM				'企業食材名
	Dim xDaibunruiCD			'大分類コード
	Dim xDaibunruiNM			'大分類名
	Dim xChubunruiCD			'中分類コード
	Dim xChubunruiNM			'中分類名
	
	'--２価目以降を表示する場合のみ使用
	Dim xTankaStartDate_Second			'新単価開始日（２価目）
	Dim xHonbuTanka_Second				'本部単価（２価目）
	Dim xHonbuTankaNew_Second			'本部新単価（２価目）
	Dim xTenpoTanka_Second				'店舗単価（２価目）
	Dim xTenpoTankaVal_Second			'店舗単価計算結果（２価目）
	Dim xTenpoTankaNew_Second			'店舗新単価（２価目）
	Dim xTenpoTankaNewVal_Second		'店舗新単価計算結果（２価目）
	Dim xTankaTekiyouKbn_Second			'単価適用区分（２価目）
	Dim xTankaTekiyouKbnLbl_Second		'単価適用区分ラベル（２価目）
	Dim xTankaTekiyouKbnNew_Second		'新単価適用区分（２価目）
	Dim xTankaTekiyouKbnNewLbl_Second	'新単価適用区分ラベル（２価目）
	Dim xTankaStartDate_Third			'新単価開始日（３価目）
	Dim xHonbuTanka_Third				'本部単価（３価目）
	Dim xHonbuTankaNew_Third			'本部新単価（３価目）
	Dim xTenpoTanka_Third				'店舗単価（３価目）
	Dim xTenpoTankaVal_Third			'店舗単価計算結果（３価目）
	Dim xTenpoTankaNew_Third			'店舗新単価（３価目）
	Dim xTenpoTankaNewVal_Third			'店舗新単価計算結果（３価目）
	Dim xTankaTekiyouKbn_Third			'単価適用区分（３価目）
	Dim xTankaTekiyouKbnLbl_Third		'単価適用区分ラベル（３価目）
	Dim xTankaTekiyouKbnNew_Third		'新単価適用区分（３価目）
	Dim xTankaTekiyouKbnNewLbl_Third	'新単価適用区分ラベル（３価目）
	
	'--食の安心情報サービス関連
	Dim xQualityInfoDispFlg		'品質情報img表示ﾌﾗｸﾞ
	Dim xarrFDBData()
	Dim xSecretQualityFlg		'品質非公開ﾌﾗｸﾞ
	Dim xSecretValueFlg			'価格非公開ﾌﾗｸﾞ
	
	Dim xWidth					'テーブルの幅
	Dim xTankaSecondDispFlg		'２価目以降表示ﾌﾗｸﾞ
	Dim xKakuninUseFlg          '承認二重化使用ﾌﾗｸﾞ
	Dim xDisableFlg				'チェックボックス・非活性ﾌﾗｸﾞ
	Dim xAutoNumberingErrFlg	'自動付番エラーﾌﾗｸﾞ（頭文字+業者食材CDで自動付番の場合）
	Dim xBGColor				'背景色変更用クラス
	Dim xFontColor()			'文字色変更用クラス
	Dim xRowspan				'相場品区分表示セル用
	Dim xBorderLine             '相場品区分表示セルの枠線
	Dim xCompareDate			'表示切替判断用・比較日付
	Dim xinputFlg				'企業食材コード・ラベル／テキストボックス判断用(0:ラベル 1:テキストボックス)
	Dim xSyokuzaiCDKeta         '企業食材コード・数字部桁数
	Dim xIdx
	Dim xIdx_d
	Dim xDaiChubunruiCD

    Dim xDaiBunruiSelect_InitVal  '大分類セレクト初期値
    Dim xChuBunruiSelect_InitVal  '中分類セレクト初期値
	

    '大分類セレクト，中分類セレクト表示ﾌﾗｸﾞ格納配列の初期化
    Redim aparrDaibunruiSelectFlg(Ubound(aparrMeisaiData,2))
	Redim aparrChubunruiSelectFlg(Ubound(aparrMeisaiData,2))

	'２価目以降表示ﾌﾗｸﾞの判定
	xTankaSecondDispFlg = 0
	For xIdx = 0 To UBound(aparrMeisaiData,2)
		If CLng(aparrMeisaiData(P_CON_COL_G_TANKA_SECOND_EXIST,xIdx)) = 1 Then
			xTankaSecondDispFlg = 1
		ElseIf CLng(aparrMeisaiData(P_CON_COL_G_TANKA_THIRD_EXIST,xIdx)) = 1 Then
			xTankaSecondDispFlg = 1
		End If
	Next
	
	'テーブルの幅の設定
	If xTankaSecondDispFlg = 1 Then
		xWidth = 2000
	Else
		xWidth = 1200
	End If
%>
<!--明細表示部-->
<table class="tbl_radius tbl_shadow tbl_border" style="width:<%=xWidth%>px; border-top-style:none; border-left-style:none;">

<%If xTankaSecondDispFlg = 1 Then%>
<!--２価目以降表示する場合▼-->
	<tr>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<td></td>
		<%If apintSafeofFoodDispFlg = 1 Then%>
			<td></td>
		<%End If%>
		<td class="cell_header2 cell_center" colspan="4">２価</td>
		<td class="cell_header2 cell_center" colspan="4">３価</td>
	</tr>
<%End If%>

<tr>
	<td class="cell_header2 cell_center" nowrap>ｽﾃｰﾀｽ</td>
	<td class="cell_header2 cell_center" nowrap>変更日</td>
	<td class="cell_header2 cell_center"nowrap>開始日</td>
	<td class="cell_header2 cell_center" nowrap>企相</td>
	<td class="cell_header2 cell_center" style = "width:130px;" nowrap>企業食材ｺｰﾄﾞ</td>
	<td class="cell_header2 cell_center" colspan = "6" nowrap>企業食材名</td>
	<td class="cell_header2 cell_center" colspan = "2" nowrap>規格</td>
	<td class="cell_header2 cell_center" colspan = "2" nowrap>単位</td>
	<td class="cell_header2 cell_center" nowrap>本部単価</td>
	<td class="cell_header2 cell_center" nowrap>店舗単価</td>
	<td class="cell_header2 cell_center" nowrap>単価適用区分</td>
	<%If apintSafeofFoodDispFlg = 1 Then%>
		<td rowspan="2" class="cell_header2 cell_center cell_Underline" nowrap>商品<br>情報</td>
	<%End If%>
	<%If xTankaSecondDispFlg = 1 Then%>
	<!--２価目以降表示する場合▼-->
	<td class="cell_header2 cell_center" nowrap></td>
	<td class="cell_header2 cell_center" nowrap>本部単価</td>
	<td class="cell_header2 cell_center" nowrap>店舗単価</td>
	<td class="cell_header2 cell_center" nowrap>単価適用区分</td>
	<td class="cell_header2 cell_center"></td>
	<td class="cell_header2 cell_center" nowrap>本部単価</td>
	<td class="cell_header2 cell_center" nowrap>店舗単価</td>
	<td class="cell_header2 cell_center" nowrap>単価適用区分</td>
	<%End If%>
</tr>
<tr>
	<td class="cell_header2 cell_center cell_Underline" nowrap>更新</td>
	<td class="cell_header2 cell_center cell_Underline" nowrap>更新日</td>
	<td class="cell_header2 cell_center cell_Underline" nowrap>終了日</td>
	<td class="cell_header2 cell_center cell_Underline" nowrap>業相</td>
	<td class="cell_header2 cell_center cell_Underline" nowrap>仕入先名</td>
	<td class="cell_header2 cell_center cell_Underline" colspan = "4" style = "width:200px;" nowrap>大分類</td>
	<td class="cell_header2 cell_center cell_Underline" colspan = "4" style = "width:200px;" nowrap>中分類</td>
	<td class="cell_header2 cell_center cell_Underline" colspan = "2" nowrap>新単価開始日</td>
	<td class="cell_header2 cell_center cell_Underline" nowrap>本部新単価</td>
	<td class="cell_header2 cell_center cell_Underline" nowrap>店舗新単価</td>
	<td class="cell_header2 cell_center cell_Underline" nowrap>新単価適用区分</td>
	<%If xTankaSecondDispFlg = 1 Then%>
	<!--２価目以降表示する場合▼-->
	<td class="cell_header2 cell_center cell_Underline" nowrap>新単価開始日</td>
	<td class="cell_header2 cell_center cell_Underline" nowrap>本部新単価</td>
	<td class="cell_header2 cell_center cell_Underline" nowrap>店舗新単価</td>
	<td class="cell_header2 cell_center cell_Underline" nowrap>新単価適用区分</td>
	<td class="cell_header2 cell_center cell_Underline" nowrap>新単価開始日</td>
	<td class="cell_header2 cell_center cell_Underline" nowrap>本部新単価</td>
	<td class="cell_header2 cell_center cell_Underline" nowrap>店舗新単価</td>
	<td class="cell_header2 cell_center cell_Underline" nowrap>新単価適用区分</td>
	<%End If%>
</tr>

<% For xIdx = 0 To Ubound(aparrMeisaiData,2)
	
	'◆文字色変更用クラス格納配列の初期化
	Redim xFontColor(27)
	
	'◆食の安心情報の取得	
	If apintSafeofFoodDispFlg = 1 Then
    	'--食の安心情報の取得
    	If Not afGetFDBData(aparrMeisaiData(P_CON_COL_GYOSYACD, xIdx),aparrMeisaiData(P_CON_COL_G_SYOKUZAICD, xIdx),xQualityInfoDispFlg, xarrFDBData) Then
    		Exit Sub
    	End If    	
    	
    	'--品質・価格非公開フラグの取得
    	If xQualityInfoDispFlg = 1 Then
    		If Not afGetQualityValue_SecretFlg(xarrFDBData, xSecretQualityFlg, xSecretValueFlg) Then
    			Exit Sub
    		End If
    	End If
    	
    End If
	
	'◆承認２重化使用ﾌﾗｸﾞの設定
	If IsNull(aparrMeisaiData(P_CON_COL_KAKUNIN_USE_FLG,xIdx)) = True Then
	    xKakuninUseFlg = 0
	Else
	    If CLng(aparrMeisaiData(P_CON_COL_KAKUNIN_USE_FLG,xIdx)) = 1 Then
	        xKakuninUseFlg = 1
	    Else
	        xKakuninUseFlg = 0
	    End If
	End If 
	
	'◆ステータス
	xStatusKbn = cfTryCLng(aparrMeisaiData(P_CON_COL_STATUS,xIdx),0)
    xIsStatusProcessing = (CLng(aparrMeisaiData(P_CON_COL_PROCESSING_FLG,xIdx)) = 1)
    If xIsStatusProcessing Then
	    xStatusLbl = "承認中"
    Else
	    Select Case xStatusKbn
	    Case X_CON_STATUS_SHINKI
	        xStatusLbl = "新規"
	    Case X_CON_STATUS_KOUSHIN
	        xStatusLbl = "更新"
	    Case X_CON_STATUS_APPROVED
	        If xKakuninUseFlg = 0 Then
	            xStatusLbl = "承認済"
	        Else
	            xStatusLbl = "未確認"
	        End If
	    Case X_CON_STATUS_CHECKED
	        xStatusLbl = "確認済"
	    Case X_CON_STATUS_REJECTED_SHINKI,X_CON_STATUS_REJECTED_KOUSHIN
	        xStatusLbl = "却下"
	    End Select
    End If

	'◆背景色の設定
	'*承認処理時
	If apintDefault_ShoriMode = P_CON_SHORI_MODE_SYONIN Then
        If xIsStatusProcessing Then
	        xBGColor = "cell_field_Yellow"
        Else
            Select Case xStatusKbn
            '未承認時→通常
            Case X_CON_STATUS_SHINKI,X_CON_STATUS_KOUSHIN
	            xBGColor = ""
            '却下→青
            Case X_CON_STATUS_REJECTED_SHINKI,X_CON_STATUS_REJECTED_KOUSHIN
	            xBGColor = "cell_field_Blue"
            '承認済時
            '--食材設定有→オレンジ
            '--食材設定無し→グレー
            Case Else
	            If IsNull(aparrMeisaiData(P_CON_COL_CHK,xIdx)) and IsNull(aparrMeisaiData(P_CON_COL_TIKUTANKA,xIdx)) and IsNull(aparrMeisaiData(P_CON_COL_TENPOTANKA,xIdx)) then
		            xBGColor = "cell_field_gray"
	            Else
		            xBGColor = "cell_field_orange"
	            End If
            End Select
        End If
	'*確認処理時
	ElseIf apintDefault_ShoriMode = P_CON_SHORI_MODE_KAKUNIN Then
        If xIsStatusProcessing Then
	        xBGColor = "cell_field_Yellow"
        Else
		    '確認済時
		    If xStatusKbn = X_CON_STATUS_CHECKED Then
			    '--食材設定有→オレンジ
		        '--食材設定無し→グレー    
			    If IsNull(aparrMeisaiData(P_CON_COL_CHK,xIdx)) and IsNull(aparrMeisaiData(P_CON_COL_TIKUTANKA,xIdx)) and IsNull(aparrMeisaiData(P_CON_COL_TENPOTANKA,xIdx)) then
				    xBGColor = "cell_field_gray"
			    Else
				    xBGColor = "cell_field_orange"
			    End If
		    '未確認時→通常
		    Else
			    '却下→青
			    If xStatusKbn = X_CON_STATUS_REJECTED_SHINKI or xStatusKbn = X_CON_STATUS_REJECTED_KOUSHIN Then			   
				    xBGColor = "cell_field_Blue"
			    '未確認時→通常
			    Else				
				    xBGColor = ""
			    End If
		    End If
        End If
	End If
	
	
	
	
	'◆変更日
	'修正日付が入っていなくて登録日付が入っていれば登録日付
	'修正日付が入っていれば　　　　　　　　　　　　修正日付
	If (aparrMeisaiData(P_CON_COL_SYUUSEIDATE,xIdx) = "") or _
		(IsNull(aparrMeisaiData(P_CON_COL_SYUUSEIDATE,xIdx)) = true) then
		xChangeDay = cfSetSpace(left(aparrMeisaiData(P_CON_COL_TOUROKUDATE,xIdx),10))
	Else
		xChangeDay = cfSetSpace(left(aparrMeisaiData(P_CON_COL_SYUUSEIDATE,xIdx),10))
	End If
	
	'◆取扱開始日
	'取扱開始日 = 業者取扱開始日 または ｽﾃｰﾀｽが"承認済（未確認）","確認済"の場合 → 取扱開始日（文字色：黒）
	If CStr(aparrMeisaiData(P_CON_COL_TORISTARTDATE,xIdx)) = CStr(aparrMeisaiData(P_CON_COL_G_TORISTARTDATE,xIdx)) _
	 or xStatusKbn = X_CON_STATUS_APPROVED or xStatusKbn = X_CON_STATUS_CHECKED then
		xFontColor(X_CON_CELL_TORISTARTDATE) = ""
		xToriStartDate = cfSetSpace(right(aparrMeisaiData(P_CON_COL_TORISTARTDATE,xIdx),8))
	'取扱開始日 <> 業者取扱開始日 かつ ｽﾃｰﾀｽが未承認の場合  → 業者取扱開始日（文字色：赤）
	Else
		xFontColor(X_CON_CELL_TORISTARTDATE) = "cell_Redcharacter"
		xToriStartDate = cfSetSpace(right(aparrMeisaiData(P_CON_COL_G_TORISTARTDATE,xIdx),8))
	End If
	
	'◆取扱終了日
	'取扱終了日 = 業者取扱終了日 または ｽﾃｰﾀｽが"承認済（未確認）","確認済"の場合 → 取扱終了日（文字色：黒）
	If CStr(aparrMeisaiData(P_CON_COL_TORIENDDATE,xIdx))=CStr(aparrMeisaiData(P_CON_COL_G_TORIENDDATE,xIdx)) _
	 Or xStatusKbn = X_CON_STATUS_APPROVED Or xStatusKbn = X_CON_STATUS_CHECKED then
		xFontColor(X_CON_CELL_TORIENDDATE) = ""
		If aparrMeisaiData(P_CON_COL_TORIENDDATE,xIdx) <> "9999/99/99" then
			xToriEndDate = cfSetSpace(right(aparrMeisaiData(P_CON_COL_TORIENDDATE,xIdx),8))
		Else
			xToriEndDate = ""
		End If
	'取扱終了日 <> 業者取扱終了日 かつ ｽﾃｰﾀｽが未承認の場合 → 業者取扱終了日（文字色：赤）
	Else
		xFontColor(X_CON_CELL_TORIENDDATE) = "cell_Redcharacter"
		If aparrMeisaiData(P_CON_COL_G_TORIENDDATE,xIdx) <> "9999/99/99" then
			xToriEndDate = cfSetSpace(right(aparrMeisaiData(P_CON_COL_G_TORIENDDATE,xIdx),8))
		Else
			xToriEndDate = "設定なし"
		End If
	End If
	
	'◆相場品区分
	If cfTryCLng(aparrMeisaiData(P_CON_COL_SYOKUTIKBN,xIdx),0)=1 then
		'諸口
		xSouba_Kigyo="諸口"
		xSouba_Gyosya="諸口"
	Else
		'相場品区分（企相）
		Select Case cfTryCLng(aparrMeisaiData(P_CON_COL_SOUBAHINKBN,xIdx),0)
		Case 0	'通常品
			xSouba_Kigyo = "通常"
		Case 1	'相場品(通常)
			xSouba_Kigyo = "通相"
		Case 2	'相場品
			xSouba_Kigyo = "相場"
		End Select
		'業者相場品区分（業相）
		Select Case cfTryCLng(aparrMeisaiData(P_CON_COL_G_SOUBAHINKBN,xIdx),0)
		Case 0	'通常品
			xSouba_Gyosya = "通常"
		Case 1	'相場品(通常)
			xSouba_Gyosya = "通相"
		Case 2	'相場品
			xSouba_Gyosya = "相場"
		End Select
	End If
	'新規の場合
	If xStatusKbn = X_CON_STATUS_SHINKI Then
		xSouba_Kigyo = xSouba_Gyosya
	End If
	'--文字色・セルの高さの設定
	If cfTryCLng(aparrMeisaiData(P_CON_COL_SOUBAHINKBN,xIdx),0)<>cfTryCLng(aparrMeisaiData(P_CON_COL_G_SOUBAHINKBN,xIdx),0) and xStatusKbn = X_CON_STATUS_KOUSHIN then
		xFontColor(X_CON_CELL_SOUBAHIN) = "cell_Redcharacter"
		xRowspan = 1
		xBorderLine =""
	Else
		xFontColor(X_CON_CELL_SOUBAHIN) = ""
		xRowspan = 2
		xBorderLine ="border-bottom-width:2px;"
	End If
	
	'◆企業食材コード
	'*承認モード時
	If apintDefault_ShoriMode = P_CON_SHORI_MODE_SYONIN Then
		'新規
		If xStatusKbn = X_CON_STATUS_SHINKI Then
			'企業食材ﾏｽﾀに存在しているか？
			If (IsNull(aparrMeisaiData(P_CON_COL_K_SYOKUZAINM,xIdx))) then	
				'存在→地区単価・店舗単価設定可
				xTankaFlg = 1
			Else
				'未存在→地区単価・店舗単価設定不可
				xTankaFlg = 0
			End If
		'更新
		ElseIf xStatusKbn = X_CON_STATUS_KOUSHIN Then
			'企業食材マスタに存在 かつ 設定食材CDが設定済みか？
			If (isNull(aparrMeisaiData(P_CON_COL_K_SYOKUZAINM,xIdx)) and not isNull(aparrMeisaiData(P_CON_COL_CHK,xIdx))) then	
				'地区単価・店舗単価設定可
				xTankaFlg = 1
			Else
				'地区単価・店舗単価設定不可
				xTankaFlg = 0
			End If
		End If
	'*確認モード時
	ElseIf apintDefault_ShoriMode = P_CON_SHORI_MODE_KAKUNIN Then
	    xTankaFlg = 0
	End If
	
	If xStatusKbn = X_CON_STATUS_SHINKI Then
		'食材コードが入力されているかどうか
		If cfTryCStr(aparrMeisaiData(P_CON_COL_K_SYOKUZAICD,xIdx)) <> "" Then
			xSyokuzaiCD = cfTryCStr(aparrMeisaiData(P_CON_COL_K_SYOKUZAICD,xIdx))
		Else
			Select Case cfTryCLng(aparrMeisaiData(P_CON_COL_AUTO_NUMBERING_KBN,xIdx),P_CON_AUTONUMBERING_DATA_NONE)
			Case P_CON_AUTONUMBERING_DATA_NONE		'自動付番区分・データなし
				xinputFlg = X_CON_INPUT_TEXT
				xSyokuzaiCD = ""
				xSyokuzaiCDKeta = 13
				xSyokuzaiCDInitialLbl = ""
			Case P_CON_AUTONUMBERING_NOTUSE			'自動付番区分・使用しない
				xinputFlg = X_CON_INPUT_TEXT
				'--桁数指定
				If cfTryCLng(aparrMeisaiData(P_CON_COL_SYOKUZAICD_KETASU_KBN,xIdx),P_CON_AUTONUMBERING_SHITEI_NONE) = P_CON_AUTONUMBERING_SHITEI_NONE Then
				    xSyokuzaiCDKeta = 13
				Else
				    xSyokuzaiCDKeta = cfTryCLng(aparrMeisaiData(P_CON_COL_SYOKUZAICD_KETASU_VAL,xIdx),13)
				End If
				'--頭文字指定
				If cfTryCLng(aparrMeisaiData(P_CON_COL_SYOKUZAICD_INITIAL_KBN,xIdx),P_CON_AUTONUMBERING_SHITEI_NONE) = P_CON_AUTONUMBERING_SHITEI_NONE Then
					xSyokuzaiCDInitialLbl = ""
				Else
					xSyokuzaiCDInitialLbl = aparrMeisaiData(P_CON_COL_SYOKUZAICD_INITIAL_VAL,xIdx)
					xSyokuzaiCDKeta = xSyokuzaiCDKeta - Len(xSyokuzaiCDInitialLbl)
				End If
				'--範囲指定
				If cfTryCLng(aparrMeisaiData(P_CON_COL_USECD_RANGE_KBN,xIdx),P_CON_AUTONUMBERING_SHITEI_NONE) = P_CON_AUTONUMBERING_SHITEI_EXIST Then
				    xSyokuzaiCDKeta = Len(cfTryCStr(aparrMeisaiData(P_CON_COL_USECD_RANGE_START,xIdx)))
				End If
				
				xSyokuzaiCD = ""
			Case P_CON_AUTONUMBERING_USE_RANGE		'自動付番区分・使用コード範囲に従って自動付番
				xinputFlg = X_CON_INPUT_LABEL
				xSyokuzaiCD = ""
				xSyokuzaiCDLbl = "（自動付番）"
				xAutoNumberingErrFlg = 0
			Case P_CON_AUTONUMBERING_USE_G_SYOKUZAICD	'自動付番区分・頭文字+業者食材コードで自動付番
				xinputFlg = X_CON_INPUT_LABEL
				xSyokuzaiCD = aparrMeisaiData(P_CON_COL_G_SYOKUZAICD,xIdx)
				'--範囲指定ありの場合
				If cfTryCLng(aparrMeisaiData(P_CON_COL_USECD_RANGE_KBN,xIdx),P_CON_AUTONUMBERING_SHITEI_NONE) = P_CON_AUTONUMBERING_SHITEI_EXIST Then
				    If Len(xSyokuzaiCD) > Len(cfTryCStr(aparrMeisaiData(P_CON_COL_USECD_RANGE_START,xIdx))) Then
				        xAutoNumberingErrFlg = 1
				    Else
				        '範囲に合うよう0埋めする
				        xSyokuzaiCD = Right("0000000000000" & xSyokuzaiCD, Len(cfTryCStr(aparrMeisaiData(P_CON_COL_USECD_RANGE_START,xIdx))))
				        If xSyokuzaiCD < cfTryCStr(aparrMeisaiData(P_CON_COL_USECD_RANGE_START,xIdx)) Or xSyokuzaiCD > cfTryCStr(aparrMeisaiData(P_CON_COL_USECD_RANGE_END,xIdx)) Then
				            '--範囲外の場合
				            xAutoNumberingErrFlg = 1
				        Else
				            xAutoNumberingErrFlg = 0    
				        End If
				    End If
				End If
				If cfTryCLng(aparrMeisaiData(P_CON_COL_SYOKUZAICD_INITIAL_KBN,xIdx),P_CON_AUTONUMBERING_SHITEI_NONE) = P_CON_AUTONUMBERING_SHITEI_EXIST Then
					xSyokuzaiCD = aparrMeisaiData(P_CON_COL_SYOKUZAICD_INITIAL_VAL,xIdx) & xSyokuzaiCD
				End If
				xSyokuzaiCDLbl = xSyokuzaiCD
			End Select
		End If
	Else
		xSyokuzaiCD = cfTryCStr(aparrMeisaiData(P_CON_COL_K_SYOKUZAICD,xIdx))
	End If
	
	'◆表示切替項目の設定
	'企業情報をセット
	xTanni				= aparrMeisaiData(P_CON_COL_K_TANKANM,xIdx)																 '単位
	xTankaStartDate		= aparrMeisaiData(P_CON_COL_K_NEWTANKADATE,xIdx)        												 '新単価開始日
	xHonbuTanka			= aparrMeisaiData(P_CON_COL_K_H_TANKA,xIdx)             												 '本部単価
	xHonbuTankaNew		= aparrMeisaiData(P_CON_COL_K_NH_TANKA,xIdx)            												 '本部新単価
	xTenpoTanka			= aparrMeisaiData(P_CON_COL_K_T_TANKA,xIdx)             												 '店舗単価
	xTenpoTankaNew		= aparrMeisaiData(P_CON_COL_K_NT_TANKA,xIdx)            												 '店舗新単価
	xTankaTekiyouKbn	= cfTryCLng(aparrMeisaiData(P_CON_COL_K_T_TANKA_KBN,xIdx),P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)       '単価適用区分
	xTankaTekiyouKbnNew = cfTryCLng(aparrMeisaiData(P_CON_COL_K_NT_TANKA_KBN,xIdx),P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)      '新単価適用区分
	xSyokuzaiNM			= aparrMeisaiData(P_CON_COL_K_SYOKUZAINM,xIdx)				                                             '企業食材名
	xDaibunruiCD		= aparrMeisaiData(P_CON_COL_K_DAIBUNRUICD,xIdx)         	                                             '大分類コード
    xDaibunruiNM		= aparrMeisaiData(P_CON_COL_K_DAIBUNRUINM,xIdx)         	                                             '大分類名
	xChubunruiCD		= aparrMeisaiData(P_CON_COL_K_CHUBUNRUICD,xIdx)         	                                             '中分類コード
    xChubunruiNM		= aparrMeisaiData(P_CON_COL_K_CHUBUNRUINM,xIdx)         	                                             '中分類名
    
    '--文字色の初期化
    xFontColor(X_CON_CELL_SYOKUZAINM) 		= ""
    xFontColor(X_CON_CELL_DAIBUNRUINM) 		= ""
    xFontColor(X_CON_CELL_CHUBUNRUINM) 		= ""
    xFontColor(X_CON_CELL_TANNI) 			= ""
    xFontColor(X_CON_CELL_TANKASTARTDATE) 	= ""
    xFontColor(X_CON_CELL_HONBUTANKA) 		= ""
    xFontColor(X_CON_CELL_HONBUTANKA_NEW) 	= ""
    xFontColor(X_CON_CELL_TENPOTANKA) 		= ""
    xFontColor(X_CON_CELL_TENPOTANKA_NEW) 	= ""
    xFontColor(X_CON_CELL_TANKAKBN) 		= ""
    xFontColor(X_CON_CELL_TANKAKBN_NEW) 	= ""
    '２価目
    xFontColor(X_CON_CELL_TANKASTARTDATE_SECOND) 	= ""
    xFontColor(X_CON_CELL_HONBUTANKA_SECOND) 		= ""
    xFontColor(X_CON_CELL_HONBUTANKA_NEW_SECOND) 	= ""
    xFontColor(X_CON_CELL_TENPOTANKA_SECOND) 		= ""
    xFontColor(X_CON_CELL_TENPOTANKA_NEW_SECOND) 	= ""
    xFontColor(X_CON_CELL_TANKAKBN_SECOND) 		    = ""
    xFontColor(X_CON_CELL_TANKAKBN_NEW_SECOND) 	    = ""
    '３価目
    xFontColor(X_CON_CELL_TANKASTARTDATE_THIRD) 	= ""
    xFontColor(X_CON_CELL_HONBUTANKA_THIRD) 		= ""
    xFontColor(X_CON_CELL_HONBUTANKA_NEW_THIRD) 	= ""
    xFontColor(X_CON_CELL_TENPOTANKA_THIRD) 		= ""
    xFontColor(X_CON_CELL_TENPOTANKA_NEW_THIRD) 	= ""
    xFontColor(X_CON_CELL_TANKAKBN_THIRD) 		    = ""
    xFontColor(X_CON_CELL_TANKAKBN_NEW_THIRD) 	    = ""
    
    
    '比較日付の設定
    '修正日付が未設定ならば登録日付
    If aparrMeisaiData(P_CON_COL_SYUUSEIDATE,xIdx)="" or isNull(aparrMeisaiData(P_CON_COL_SYUUSEIDATE,xIdx)) then
		xCompareDate = aparrMeisaiData(P_CON_COL_TOUROKUDATE,xIdx)	'登録日付
	Else
		xCompareDate = aparrMeisaiData(P_CON_COL_SYUUSEIDATE,xIdx)	'修正日付
	End If
	
	' 設定食材CDがNULLまたは取得した比較日付が企業反映日付よりも未来ならば業者側の情報を取得
	If isNull(aparrMeisaiData(P_CON_COL_CHK,xIdx)) or xCompareDate > aparrMeisaiData(P_CON_COL_HANEIDATE,xIdx) then
    	xTanni				= aparrMeisaiData(P_CON_COL_G_TANKANM,xIdx)		
    	xTankaStartDate		= aparrMeisaiData(P_CON_COL_G_NEWTANKADATE,xIdx)
    	xHonbuTanka			= aparrMeisaiData(P_CON_COL_G_H_TANKA,xIdx)     
    	xHonbuTankaNew		= aparrMeisaiData(P_CON_COL_G_NH_TANKA,xIdx)    
    	xTenpoTanka			= aparrMeisaiData(P_CON_COL_G_T_TANKA,xIdx)     
    	xTenpoTankaNew		= aparrMeisaiData(P_CON_COL_G_NT_TANKA,xIdx)    
    	xTankaTekiyouKbn	= cfTryCLng(aparrMeisaiData(P_CON_COL_G_T_TANKA_KBN,xIdx),P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
    	xTankaTekiyouKbnNew = cfTryCLng(aparrMeisaiData(P_CON_COL_G_NT_TANKA_KBN,xIdx),P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU)
    	' 委任フラグがオンまたは設定食材CDがNULLならば
		If cfTryCLng(aparrMeisaiData(P_CON_COL_ININFLG,xIdx),0) = 1 or isNull(aparrMeisaiData(P_CON_COL_CHK,xIdx)) then
			xSyokuzaiNM			= aparrMeisaiData(P_CON_COL_G_SYOKUZAINM,xIdx)	
    	    xDaibunruiCD		= aparrMeisaiData(P_CON_COL_G_DAIBUNRUICD,xIdx)
    	    xDaibunruiNM		= aparrMeisaiData(P_CON_COL_G_DAIBUNRUINM,xIdx)
    	    xChubunruiCD		= aparrMeisaiData(P_CON_COL_G_CHUBUNRUICD,xIdx)
    	    xChubunruiNM		= aparrMeisaiData(P_CON_COL_G_CHUBUNRUINM,xIdx)
    	End If
    	
    	'--文字色の設定--
    	'ｽﾃｰﾀｽが更新 かつ 中分類コードがNULLでないならば
    	If xStatusKbn = X_CON_STATUS_KOUSHIN and not IsNull(aparrMeisaiData(P_CON_COL_K_CHUBUNRUICD,xIdx)) Then
    		'---単位
    		'企業情報と業者情報が異なる場合→文字色：赤
    		If aparrMeisaiData(P_CON_COL_K_TANKANM,xIdx) <> aparrMeisaiData(P_CON_COL_G_TANKANM,xIdx) Then
    			xFontColor(X_CON_CELL_TANNI) = "cell_Redcharacter"
    		End If
    		'---新単価開始日
    		'企業情報と業者情報が異なる場合→文字色：赤
    		If aparrMeisaiData(P_CON_COL_K_NEWTANKADATE,xIdx) <> aparrMeisaiData(P_CON_COL_G_NEWTANKADATE,xIdx) Then
    			xFontColor(X_CON_CELL_TANKASTARTDATE) = "cell_Redcharacter"
    		End If
    		'---本部単価
    		'企業情報と業者情報が異なる場合→文字色：赤
    		If aparrMeisaiData(P_CON_COL_K_H_TANKA,xIdx) <> aparrMeisaiData(P_CON_COL_G_H_TANKA,xIdx) Then
    			xFontColor(X_CON_CELL_HONBUTANKA) = "cell_Redcharacter"
    		End If
    		'---本部新単価
    		'企業情報と業者情報が異なる場合→文字色：赤
    		If aparrMeisaiData(P_CON_COL_K_NH_TANKA,xIdx) <> aparrMeisaiData(P_CON_COL_G_NH_TANKA,xIdx) Then
    			xFontColor(X_CON_CELL_HONBUTANKA_NEW) = "cell_Redcharacter"
    		End If
    		'---店舗単価
    		'企業情報と業者情報が異なる場合→文字色：赤
    		If aparrMeisaiData(P_CON_COL_K_T_TANKA,xIdx) <> aparrMeisaiData(P_CON_COL_G_T_TANKA,xIdx) Then
    			xFontColor(X_CON_CELL_TENPOTANKA) = "cell_Redcharacter"
    		End If
    		'---店舗新単価
    		'企業情報と業者情報が異なる場合→文字色：赤
    		If aparrMeisaiData(P_CON_COL_K_NT_TANKA,xIdx) <> aparrMeisaiData(P_CON_COL_G_NT_TANKA,xIdx) Then
    			xFontColor(X_CON_CELL_TENPOTANKA_NEW) = "cell_Redcharacter"
    		End If
    
    		'---食材名称
    		'委任フラグがON かつ 企業情報と業者情報が異なる場合→文字色：赤
    		If cfTryCLng(aparrMeisaiData(P_CON_COL_ININFLG,xIdx),0) = 1 And _
    		 aparrMeisaiData(P_CON_COL_K_SYOKUZAINM,xIdx) <> aparrMeisaiData(P_CON_COL_G_SYOKUZAINM,xIdx) Then
    			xFontColor(X_CON_CELL_SYOKUZAINM) = "cell_Redcharacter"
    		End If
    		'---大分類名
    		'委任フラグがON かつ 企業情報と業者情報が異なる場合→文字色：赤
    		If cfTryCLng(aparrMeisaiData(P_CON_COL_ININFLG,xIdx),0) = 1 And _
    		 CStr(aparrMeisaiData(P_CON_COL_K_DAIBUNRUICD,xIdx)) <> CStr(aparrMeisaiData(P_CON_COL_G_DAIBUNRUICD,xIdx)) Then
    			xFontColor(X_CON_CELL_DAIBUNRUINM) = "cell_Redcharacter"
    		End If
    		'---中分類名
    		'委任フラグがON かつ 企業情報と業者情報が異なる場合→文字色：赤
    		If cfTryCLng(aparrMeisaiData(P_CON_COL_ININFLG,xIdx),0) = 1 And _
    		 CStr(aparrMeisaiData(P_CON_COL_K_CHUBUNRUICD,xIdx)) <>CStr(aparrMeisaiData(P_CON_COL_G_CHUBUNRUICD,xIdx)) Then
    			xFontColor(X_CON_CELL_CHUBUNRUINM) = "cell_Redcharacter"
    		End If

    	End If
 
    End If
    
    '◆新単価開始日のフォーマット
    If xTankaStartDate <> "9999/99/99" then
		xTankaStartDate = cfSetSpace(right(xTankaStartDate,8))
	Else
		xTankaStartDate = ""
	End If
    
    '◆店舗単価，単価適用区分の取得
    Call asCalcTenpoTanka(xHonbuTanka, xTenpoTanka, xTankaTekiyouKbn, xTenpoTankaVal, xTankaTekiyouKbnLbl)
    '◆店舗新単価，新単価適用区分の取得
    Call asCalcTenpoTanka(xHonbuTankaNew, xTenpoTankaNew, xTankaTekiyouKbnNew, xTenpoTankaNewVal, xTankaTekiyouKbnNewLbl)
    
    '◆２価目、３価目のデータ取得（２価目以降表示フラグが1の時のみ）
    If xTankaSecondDispFlg = 1 Then
    	xTankaStartDate_Second			= aparrMeisaiData(P_CON_COL_G_NEWTANKADATE_SECOND,xIdx)        
    	xHonbuTanka_Second				= aparrMeisaiData(P_CON_COL_G_H_TANKA_SECOND,xIdx)             
    	xHonbuTankaNew_Second			= aparrMeisaiData(P_CON_COL_G_NH_TANKA_SECOND,xIdx)            
    	xTenpoTanka_Second				= aparrMeisaiData(P_CON_COL_G_T_TANKA_SECOND,xIdx)             
    	xTenpoTankaNew_Second			= aparrMeisaiData(P_CON_COL_G_NT_TANKA_SECOND,xIdx)            
    	xTankaTekiyouKbn_Second			= aparrMeisaiData(P_CON_COL_G_T_TANKA_KBN_SECOND,xIdx)
    	xTankaTekiyouKbnNew_Second		= aparrMeisaiData(P_CON_COL_G_NT_TANKA_KBN_SECOND,xIdx)
    	xTankaStartDate_Third			= aparrMeisaiData(P_CON_COL_G_NEWTANKADATE_THIRD,xIdx)      
    	xHonbuTanka_Third				= aparrMeisaiData(P_CON_COL_G_H_TANKA_THIRD,xIdx)           
    	xHonbuTankaNew_Third			= aparrMeisaiData(P_CON_COL_G_NH_TANKA_THIRD,xIdx)          
    	xTenpoTanka_Third				= aparrMeisaiData(P_CON_COL_G_T_TANKA_THIRD,xIdx)           
    	xTenpoTankaNew_Third			= aparrMeisaiData(P_CON_COL_G_NT_TANKA_THIRD,xIdx)          
    	xTankaTekiyouKbn_Third			= aparrMeisaiData(P_CON_COL_G_T_TANKA_KBN_THIRD,xIdx)
    	xTankaTekiyouKbnNew_Third		= aparrMeisaiData(P_CON_COL_G_NT_TANKA_KBN_THIRD,xIdx)
    	
    	If CLng(aparrMeisaiData(P_CON_COL_G_TANKA_SECOND_EXIST,xIdx)) = 1 Then
	    	'--店舗単価，単価適用区分の取得（２価目）
	    	Call asCalcTenpoTanka(xHonbuTanka_Second, xTenpoTanka_Second, xTankaTekiyouKbn_Second, xTenpoTankaVal_Second, xTankaTekiyouKbnLbl_Second)
	    	'--新店舗単価，新単価適用区分の取得（２価目）
	    	Call asCalcTenpoTanka(xHonbuTankaNew_Second, xTenpoTankaNew_Second, xTankaTekiyouKbnNew_Second, xTenpoTankaNewVal_Second, xTankaTekiyouKbnNewLbl_Second)
	    	
	    	'--文字色の設定（２価目）--
	    	'ｽﾃｰﾀｽが更新 かつ 中分類コードがNULLでないならば
    	    If xStatusKbn = X_CON_STATUS_KOUSHIN and not IsNull(aparrMeisaiData(P_CON_COL_K_CHUBUNRUICD,xIdx)) Then
	    	    '---新単価開始日
    		    '企業情報と業者情報が異なる場合→文字色：赤
    		    If aparrMeisaiData(P_CON_COL_K_NEWTANKADATE_SECOND,xIdx) <> aparrMeisaiData(P_CON_COL_G_NEWTANKADATE_SECOND,xIdx) Then
    			    xFontColor(X_CON_CELL_TANKASTARTDATE_SECOND) = "cell_Redcharacter"
    		    End If
    		    '---本部単価
    		    '企業情報と業者情報が異なる場合→文字色：赤
    		    If aparrMeisaiData(P_CON_COL_K_H_TANKA_SECOND,xIdx) <> aparrMeisaiData(P_CON_COL_G_H_TANKA_SECOND,xIdx) Then
    			    xFontColor(X_CON_CELL_HONBUTANKA_SECOND) = "cell_Redcharacter"
    		    End If
    		    '---本部新単価
    		    '企業情報と業者情報が異なる場合→文字色：赤
    		    If aparrMeisaiData(P_CON_COL_K_NH_TANKA_SECOND,xIdx) <> aparrMeisaiData(P_CON_COL_G_NH_TANKA_SECOND,xIdx) Then
    			    xFontColor(X_CON_CELL_HONBUTANKA_NEW_SECOND) = "cell_Redcharacter"
    		    End If
    		    '---店舗単価
    		    '企業情報と業者情報が異なる場合→文字色：赤
    		    If aparrMeisaiData(P_CON_COL_K_T_TANKA_SECOND,xIdx) <> aparrMeisaiData(P_CON_COL_G_T_TANKA_SECOND,xIdx) Then
    			    xFontColor(X_CON_CELL_TENPOTANKA_SECOND) = "cell_Redcharacter"
    		    End If
    		    '---店舗新単価
    		    '企業情報と業者情報が異なる場合→文字色：赤
    		    If aparrMeisaiData(P_CON_COL_K_NT_TANKA_SECOND,xIdx) <> aparrMeisaiData(P_CON_COL_G_NT_TANKA_SECOND,xIdx) Then
    			    xFontColor(X_CON_CELL_TENPOTANKA_NEW_SECOND) = "cell_Redcharacter"
    		    End If
    		End If
	    	
	    	'--数値のフォーマット
	    	xHonbuTanka_Second    		= FormatNumber(cfSetZero(xHonbuTanka_Second),2,-1)
	    	xTenpoTanka_Second    		= FormatNumber(cfSetZero(xTenpoTanka_Second),2,-1)
	    	xTenpoTankaVal_Second 		= FormatNumber(cfSetZero(xTenpoTankaVal_Second),2,-1)
	    	xHonbuTankaNew_Second 		= FormatNumber(cfSetZero(xHonbuTankaNew_Second),2,-1)
	    	xTenpoTankaNew_Second 		= FormatNumber(cfSetZero(xTenpoTankaNew_Second),2,-1)
	    	xTenpoTankaNewVal_Second	= FormatNumber(cfSetZero(xTenpoTankaNewVal_Second),2,-1)
	    Else
	    	xHonbuTanka_Second    = ""
	    	xTenpoTanka_Second    = ""
	    	xHonbuTankaNew_Second = ""
	    	xTenpoTankaNew_Second = ""
	    	xTenpoTankaVal_Second = ""
	    	xTenpoTankaNewVal_Second = ""
	    	xTankaTekiyouKbnLbl_Second = ""
	    	xTankaTekiyouKbnNewLbl_Second = ""
	    End If
    	
    	If CLng(aparrMeisaiData(P_CON_COL_G_TANKA_THIRD_EXIST,xIdx)) = 1 Then
	    	'--店舗単価，単価適用区分の取得（３価目）
	    	Call asCalcTenpoTanka(xHonbuTanka_Third, xTenpoTanka_Third, xTankaTekiyouKbn_Third, xTenpoTankaVal_Third, xTankaTekiyouKbnLbl_Third)
	    	'--新店舗単価，新単価適用区分の取得（３価目）
	    	Call asCalcTenpoTanka(xHonbuTankaNew_Third, xTenpoTankaNew_Third, xTankaTekiyouKbnNew_Third, xTenpoTankaNewVal_Third, xTankaTekiyouKbnNewLbl_Third)
	    	
	    	'--文字色の設定（３価目）--
	    	'ｽﾃｰﾀｽが更新 かつ 中分類コードがNULLでないならば
    	    If xStatusKbn = X_CON_STATUS_KOUSHIN and not IsNull(aparrMeisaiData(P_CON_COL_K_CHUBUNRUICD,xIdx)) Then
	    	    '---新単価開始日
    		    '企業情報と業者情報が異なる場合→文字色：赤
    		    If aparrMeisaiData(P_CON_COL_K_NEWTANKADATE_THIRD,xIdx) <> aparrMeisaiData(P_CON_COL_G_NEWTANKADATE_THIRD,xIdx) Then
    			    xFontColor(X_CON_CELL_TANKASTARTDATE_THIRD) = "cell_Redcharacter"
    		    End If
    		    '---本部単価
    		    '企業情報と業者情報が異なる場合→文字色：赤
    		    If aparrMeisaiData(P_CON_COL_K_H_TANKA_THIRD,xIdx) <> aparrMeisaiData(P_CON_COL_G_H_TANKA_THIRD,xIdx) Then
    			    xFontColor(X_CON_CELL_HONBUTANKA_THIRD) = "cell_Redcharacter"
    		    End If
    		    '---本部新単価
    		    '企業情報と業者情報が異なる場合→文字色：赤
    		    If aparrMeisaiData(P_CON_COL_K_NH_TANKA_THIRD,xIdx) <> aparrMeisaiData(P_CON_COL_G_NH_TANKA_THIRD,xIdx) Then
    			    xFontColor(X_CON_CELL_HONBUTANKA_NEW_THIRD) = "cell_Redcharacter"
    		    End If
    		    '---店舗単価
    		    '企業情報と業者情報が異なる場合→文字色：赤
    		    If aparrMeisaiData(P_CON_COL_K_T_TANKA_THIRD,xIdx) <> aparrMeisaiData(P_CON_COL_G_T_TANKA_THIRD,xIdx) Then
    			    xFontColor(X_CON_CELL_TENPOTANKA_THIRD) = "cell_Redcharacter"
    		    End If
    		    '---店舗新単価
    		    '企業情報と業者情報が異なる場合→文字色：赤
    		    If aparrMeisaiData(P_CON_COL_K_NT_TANKA_THIRD,xIdx) <> aparrMeisaiData(P_CON_COL_G_NT_TANKA_THIRD,xIdx) Then
    			    xFontColor(X_CON_CELL_TENPOTANKA_NEW_THIRD) = "cell_Redcharacter"
    		    End If
	    	End If
	    	
	    	'--数値のフォーマット
	    	xHonbuTanka_Third    		= FormatNumber(cfSetZero(xHonbuTanka_Third),2,-1)
	    	xTenpoTanka_Third    		= FormatNumber(cfSetZero(xTenpoTanka_Third),2,-1)
	    	xTenpoTankaVal_Third 		= FormatNumber(cfSetZero(xTenpoTankaVal_Third),2,-1)
	    	xHonbuTankaNew_Third 		= FormatNumber(cfSetZero(xHonbuTankaNew_Third),2,-1)
	    	xTenpoTankaNew_Third 		= FormatNumber(cfSetZero(xTenpoTankaNew_Third),2,-1)
	    	xTenpoTankaNewVal_Third		= FormatNumber(cfSetZero(xTenpoTankaNewVal_Third),2,-1)
	    Else
	    	xHonbuTanka_Third    = ""
	    	xTenpoTanka_Third    = ""
	    	xHonbuTankaNew_Third = ""
	    	xTenpoTankaNew_Third = ""
	    	xTenpoTankaVal_Third = ""
	    	xTenpoTankaNewVal_Third = ""
	    	xTankaTekiyouKbnLbl_Third = ""
	    	xTankaTekiyouKbnNewLbl_Third = ""
	    End If
	    
	    '◆新単価開始日（２価目）のフォーマット
	    If xTankaStartDate_Second <> "9999/99/99" then
			xTankaStartDate_Second = cfSetSpace(right(xTankaStartDate_Second,8))
		Else
			xTankaStartDate_Second = ""
		End If
		
		'◆新単価開始日（３価目）のフォーマット
	    If xTankaStartDate_Third <> "9999/99/99" then
			xTankaStartDate_Third = cfSetSpace(right(xTankaStartDate_Third,8))
		Else
			xTankaStartDate_Third = ""
		End If
    	
    End If
    
    '◆チェックボックス
    If xIsStatusProcessing Then
	    xDisableFlg = "disabled"
    Else
	    '承認処理時
	    If apintDefault_ShoriMode = P_CON_SHORI_MODE_SYONIN Then
		    '承認済→非活性
		    Select Case xStatusKbn
		    Case X_CON_STATUS_APPROVED, X_CON_STATUS_CHECKED,X_CON_STATUS_REJECTED_SHINKI, X_CON_STATUS_REJECTED_KOUSHIN
		        xDisableFlg = "disabled"
		    Case Else
		        xDisableFlg = ""
		    End Select

	    '確認処理時
	    Else
		    '承認済→活性
		    If xKakuninUseFlg = 1 AND xStatusKbn = X_CON_STATUS_APPROVED Then
			    xDisableFlg = ""
		    '承認済以外→非活性
		    Else
			    xDisableFlg = "disabled"
		    End If
	    End If
    End If
	'業者相場品区分が"相場品(=2)" かつ 相場品使用区分が"0"の場合
	If cfTryCLng(aparrMeisaiData(P_CON_COL_G_SOUBAHINKBN,xIdx),0) = 2 And cfTryCLng(aparrMeisaiData(P_CON_COL_SOUBASIYOUKBN,xIdx),0) = 0 Then
		xDisableFlg = "disabled"
	End If
	'設定食材コードがNULLでない かつ 委任フラグがオン かつ 業者大分類CD=0の場合
	If isNull(aparrMeisaiData(P_CON_COL_CHK,xIdx))=False And cfTryCLng(aparrMeisaiData(P_CON_COL_ININFLG,xIdx),0) = 1 _
	 And CLng(aparrMeisaiData(P_CON_COL_G_DAIBUNRUICD,xIdx)) = 0 Then
		xDisableFlg = "disabled"
	End If
	'企業食材名称 Or 企業食材ｶﾅ名称が""の場合
	If cfNullToDefault(aparrMeisaiData(P_CON_COL_G_SYOKUZAINM,xIdx), "")  = "" Or _
	   cfNullToDefault(aparrMeisaiData(P_CON_COL_G_SYOKUZAINM_KANA,xIdx), "") = "" Then
		xDisableFlg = "disabled"
	End If
	
	'◆大分類CD,中分類CD
	'セレクトボックス表示ﾌﾗｸﾞを0(=False)にセット
	aparrDaibunruiSelectFlg(xIdx)=0
	aparrChubunruiSelectFlg(xIdx)=0
	
%>

	<tr>
		<!--ｽﾃｰﾀｽ-->
		<td class = "cell_field cell_center <%= xBGColor%>" nowrap>
			<%=xStatusLbl%>
		</td>
		<!--変更日-->
		<td class = "cell_field cell_center <%= xBGColor%>" nowrap>
			<%=right(xChangeDay,8)%>
		</td>
		<!--取扱開始日-->
		<td class = "cell_field <%= xBGColor%> cell_center <%= xFontColor(X_CON_CELL_TORISTARTDATE)%>" nowrap>
			<%= xToriStartDate %>
		</td>
		<!--相場品区分-->
		<td class = "cell_field <%= xBGColor%> cell_center <%= xFontColor(X_CON_CELL_SOUBAHIN)%>" style = "<%=xBorderLine%>" rowspan = "<%=xRowspan%>" nowrap>
			<%=xSouba_Kigyo%>
		</td>
		<!--企業食材コード-->
		<td class = "cell_field cell_right <%= xBGColor%>" nowrap>
		<%If apintDefault_ShoriMode = P_CON_SHORI_MODE_SYONIN AND (xStatusKbn = X_CON_STATUS_SHINKI OR xStatusKbn = X_CON_STATUS_KOUSHIN) And Not xIsStatusProcessing  Then
		'承認モード かつ ｽﾃｰﾀｽが新規 or 更新 の場合%>
			<%If xStatusKbn = X_CON_STATUS_SHINKI AND aparrMeisaiData(P_CON_COL_K_SYOKUZAICD,xIdx)="" Then 
			 'ｽﾃｰﾀｽが新規 かつ 企業食材コードがNULLの場合%>
			 	<%If xinputFlg = X_CON_INPUT_LABEL Then%>
			 	    <% cwStr(xSyokuzaiCDLbl) %>
			 	    <input Type="hidden" id="hidAutoNumberingErrFlg_<% =xIdx %>" value="<%=xAutoNumberingErrFlg%>">
			 	    <input Type="hidden" id="hidAutoNumberingSyokuzaiCd_<% =xIdx %>" value="<%=xSyokuzaiCDLbl%>" />
			 	<%Else%>
			 	    <%If xSyokuzaiNM <> "" Then %>
    					<% cwStr(xSyokuzaiCDInitialLbl) %><input type="text" class="txt_right MeisaiSyokuzaiCD txtNum<%=xSyokuzaiCDKeta %>" id="txtSyokuzaiCD_Meisai<%=xIdx%>"  maxlength="<%=xSyokuzaiCDKeta %>" value="<%cwStr(aparrMeisaiData(P_CON_COL_INPUT_KIGYO_SHOKUZAI_CODE,xIdx))%>">
    				<%Else 
    				    '企業食材名称が未設定の場合%>
				        <a href="Javascript:asOpenWin_SyokuzaiSyonin(<% =xIdx %>)">
				        未設定</a>
                    <%End If %>
				<%End If%>
			<%Else%>
				<a href="Javascript:asOpenWin_SyokuzaiSyonin(<% =xIdx %>)">
				<% cwStr(xSyokuzaiCD) %>
				</a>
			<%End If%>
		<%ElseIf apintDefault_ShoriMode = P_CON_SHORI_MODE_KAKUNIN And xStatusKbn <> X_CON_STATUS_SHINKI And Not xIsStatusProcessing then %>
		    <a href="Javascript:asOpenWin_SyokuzaiSyonin(<% =xIdx %>)">
			<% cwStr(xSyokuzaiCD) %>
			</a>
		<%Else %>
			<% cwStr(xSyokuzaiCD) %>
		<%End If%>
		
		<!--自動付番用hidden項目-->
		<input Type="hidden" id="hidSyokuzaiCD_AutoNumberingKbn_<%=xIdx%>" value="<%=(aparrMeisaiData(P_CON_COL_AUTO_NUMBERING_KBN,xIdx))%>">
		<input Type="hidden" id="hidSyokuzaiCD_InitialKbn_<%=xIdx%>" value="<%=(aparrMeisaiData(P_CON_COL_SYOKUZAICD_INITIAL_KBN,xIdx))%>">
		<input Type="hidden" id="hidSyokuzaiCD_InitialVal_<%=xIdx%>" value="<%=(aparrMeisaiData(P_CON_COL_SYOKUZAICD_INITIAL_VAL,xIdx))%>">
		<input Type="hidden" id="hidSyokuzaiCD_KetaKbn_<%=xIdx%>" value="<%=(aparrMeisaiData(P_CON_COL_SYOKUZAICD_KETASU_KBN,xIdx))%>">
		<input Type="hidden" id="hidSyokuzaiCD_Keta_<%=xIdx%>" value="<%=(aparrMeisaiData(P_CON_COL_SYOKUZAICD_KETASU_VAL,xIdx))%>"><!--食材コード・頭文字を含む桁数-->
		<input Type="hidden" id="hidSyokuzaiCD_KetaNum_<%=xIdx%>" value="<%=xSyokuzaiCDKeta%>">                                     <!--食材コード・数字部の桁数（入力チェック時に使用）-->
		<input Type="hidden" id="hidSyokuzaiCD_Range_<%=xIdx%>" value="<%=(aparrMeisaiData(P_CON_COL_USECD_RANGE_KBN,xIdx))%>" >
		<input Type="hidden" id="hidSyokuzaiCD_Start_<%=xIdx%>" value="<%=(aparrMeisaiData(P_CON_COL_USECD_RANGE_START,xIdx))%>" >
		<input Type="hidden" id="hidSyokuzaiCD_End_<%=xIdx%>" value="<%=(aparrMeisaiData(P_CON_COL_USECD_RANGE_END,xIdx))%>" >
		</td>
		<!--企業食材名-->
		<td class = "cell_field <%= xBGColor%> cell_left <%= xFontColor(X_CON_CELL_SYOKUZAINM)%>" colspan="6" nowrap>
		<%If apintDefault_ShoriMode = P_CON_SHORI_MODE_SYONIN AND (xStatusKbn = X_CON_STATUS_SHINKI OR xStatusKbn = X_CON_STATUS_KOUSHIN) And Not xIsStatusProcessing  Then
		'承認モード かつ ｽﾃｰﾀｽが新規 or 更新 の場合%>
			<%If xStatusKbn = X_CON_STATUS_SHINKI AND aparrMeisaiData(P_CON_COL_K_SYOKUZAICD,xIdx)="" Then 
			 'ｽﾃｰﾀｽが新規 かつ 企業食材コードがNULLの場合%>
			 	<%If xinputFlg = X_CON_INPUT_LABEL Then%>
                    <a href="Javascript:asOpenWin_SyokuzaiSyonin(<% =xIdx %>)">
                    <% cwStr(xSyokuzaiNM) %>
			 	<%Else%>
					<a href="Javascript:asOpenWin_SyokuzaiSyonin(<% =xIdx %>)">
					<% cwStr(xSyokuzaiNM) %>
				<%End If%>
			<%Else%>
				<a href="Javascript:asOpenWin_SyokuzaiSyonin(<% =xIdx %>)">
				<% cwStr(xSyokuzaiNM) %>
				</a>
			<%End If%>
		<%ElseIf apintDefault_ShoriMode = P_CON_SHORI_MODE_KAKUNIN And xStatusKbn <> X_CON_STATUS_SHINKI And Not xIsStatusProcessing then %>
		    <a href="Javascript:asOpenWin_SyokuzaiSyonin(<% =xIdx %>)">
			<% cwStr(xSyokuzaiNM) %>
			</a>
		<%Else %>
			<% cwStr(xSyokuzaiNM) %>
		<%End If%>
		</td>		
		<!--規格-->
		<td class = "cell_field cell_left <%= xBGColor%>" colspan="2" nowrap>
			<% cwStr(aparrMeisaiData(P_CON_COL_KIKAKUNM,xIdx))%>
		</td>
		<!--単位-->
		<td class = "cell_field <%= xBGColor%> cell_left <%= xFontColor(X_CON_CELL_TANNI)%>" colspan="2" nowrap>
			<% cwStr(xTanni)%>
		</td>
		<!--本部単価-->
		<td class = "cell_field <%= xBGColor%> cell_right <%= xFontColor(X_CON_CELL_HONBUTANKA)%>" nowrap>
			<%=FormatNumber(cfSetZero(xHonbuTanka),2,-1)%>
		</td>
		<!--店舗単価-->
		<td class = "cell_field <%= xBGColor%> cell_right <%= xFontColor(X_CON_CELL_TENPOTANKA)%>" nowrap>
			<%=FormatNumber(cfSetZero(xTenpoTankaVal),2,-1)%>
		</td>
		<!--単価適用区分-->
		<td class = "cell_field <%= xBGColor%> cell_right <%= xFontColor(X_CON_CELL_TANKAKBN)%>" nowrap>
			<%=FormatNumber(cfSetZero(xTenpoTanka),2,-1)%><%=xTankaTekiyouKbnLbl%>
		</td>
		<%If apintSafeofFoodDispFlg = 1 Then%>
			<!--商品情報-->
			<td class = "cell_field <%= xBGColor%> cell_center cell_Underline" rowspan = "2" nowrap>
				<%If xQualityInfoDispFlg = 1 Then%>
				    <%If cfEqDeviceType(G_CON_DEVICE_PC) Then   'パソコンの場合%>
					    <img class="img_button MeisaiShohinInfo" id="imgShohinInfo<%=xIdx%>"	alt="商品情報"  src="images/imgShohin.gif">
					    <!--商品情報表示用hidden項目-->
					    <input type="hidden" id="hidFDBGyosyaCD<%=xIdx %>"     value="<%= xarrFDBData(X_CON_COL_GYOSYA_CD,0)%>">
					    <input type="hidden" id="hidFDBMakerCD<%=xIdx %>"     value="<%= xarrFDBData(X_CON_COL_MAKER_CD,0)%>">
					    <input type="hidden" id="hidFDBMakerPrivateCD<%=xIdx %>"     value="<%= xarrFDBData(X_CON_COL_MAKER_PRIVATECD,0)%>">
					    <input type="hidden" id="hidFDBCommonItemCD<%=xIdx %>"     value="<%= xarrFDBData(X_CON_COL_COMITEM_CD,0)%>">
					    <input type="hidden" id="hidFDBITFCD<%=xIdx %>"     value="<% =xarrFDBData(X_CON_COL_ITF_CD,0)%>">
					    <input type="hidden" id="hidFDBFLG<%=xIdx %>"     value="<% =xarrFDBData(X_CON_COL_FDBFLG,0)%>">
					    <input type="hidden" id="hidFDBOwnRegistFlg<%=xIdx %>"     value="<%= xarrFDBData(X_CON_COL_OWNREGISTFLG,0)%>">
					    <input type="hidden" id="hidSecretQualityFlg<%=xIdx %>"     value="<%=xSecretQualityFlg%>">
					    <input type="hidden" id="hidSecretValueFlg<%=xIdx %>"     value="<%=xSecretValueFlg%>">
					<%Else  'タブレットの場合%>
					    有
					<%End If%>
					
				<%End If%>
			</td>
		<%End If%>
		<%If xTankaSecondDispFlg = 1 Then%>
		<!--２価目以降表示する場合▼-->
			<!--空白セル-->
			<td class="cell_field <%= xBGColor%>"></td>
			<!--本部単価（２価目）-->
			<td class = "cell_field <%= xBGColor%> cell_right <%=xFontColor(X_CON_CELL_HONBUTANKA_SECOND) %>" nowrap>
				<%=xHonbuTanka_Second%>
			</td>
			<!--店舗単価（２価目）-->
			<td class = "cell_field <%= xBGColor%> cell_right <%= xFontColor(X_CON_CELL_TENPOTANKA_SECOND)%>" nowrap>
				<%=xTenpoTankaVal_Second%>
			</td>
			<!--単価適用区分（２価目）-->
			<td class = "cell_field <%= xBGColor%> cell_right <%= xFontColor(X_CON_CELL_TANKAKBN_SECOND)%>" nowrap>
				<%=xTenpoTanka_Second%><%=xTankaTekiyouKbnLbl_Second%>
			</td>
			<!--空白セル-->
			<td class="cell_field <%= xBGColor%>"></td>
			<!--本部単価（３価目）-->
			<td class = "cell_field <%= xBGColor%> cell_right <%=xFontColor(X_CON_CELL_HONBUTANKA_THIRD) %>" nowrap>
				<%=xHonbuTanka_Third%>
			</td>
			<!--店舗単価（３価目）-->
			<td class = "cell_field <%= xBGColor%> cell_right <%= xFontColor(X_CON_CELL_TENPOTANKA_THIRD)%>" nowrap>
				<%=xTenpoTankaVal_Third%>
			</td>
			<!--単価適用区分（３価目）-->
			<td class = "cell_field <%= xBGColor%> cell_right <%= xFontColor(X_CON_CELL_TANKAKBN_THIRD)%>" nowrap>
				<%=xTenpoTanka_Third%><%=xTankaTekiyouKbnLbl_Third%>
			</td>
		<%End If%>
	</tr>
	<tr>
		<!--チェックボックス-->
		<td class = "cell_field cell_center <%= xBGColor%> cell_Underline" nowrap>
			<input type="checkbox" class="MeisaiCheckBox" id="chkSentaku<%=xIdx%>" value="1" <% cwStr(cfCompareToChecked(aparrMeisaiData(P_CON_COL_SHORI_TAISHO_FLG,xIdx), "1")) %>  <%=xDisableFlg%>>
		</td>
		<!--更新日-->
		<td class = "cell_field cell_center <%= xBGColor%> cell_Underline" nowrap>
			<%= cfSetSpace(mid(aparrMeisaiData(P_CON_COL_HANEIDATE,xIdx),3,8)) %>
		</td>
		<!--取扱終了日-->
		<td class = "cell_field <%= xBGColor%> cell_center <%= xFontColor(X_CON_CELL_TORIENDDATE)%> cell_Underline" nowrap>
			<%=xToriEndDate%>
		</td>
		<%If cfTryCLng(aparrMeisaiData(P_CON_COL_SOUBAHINKBN,xIdx),0)<>cfTryCLng(aparrMeisaiData(P_CON_COL_G_SOUBAHINKBN,xIdx),0) and xStatusKbn = X_CON_STATUS_KOUSHIN then%>
			<!--業者相場品区分-->
			<td class = "cell_field <%= xBGColor%> cell_center <%= xFontColor(X_CON_CELL_SOUBAHIN)%> cell_Underline" rowspan = "<%=xRowspan%>" nowrap>
				<%=xSouba_Gyosya%>
			</td>
		<%End If%>
		<!--仕入先名-->
		<td class = "cell_field cell_left <%= xBGColor%> cell_Underline" nowrap>
			<% cwStr(cfSetSpace(aparrMeisaiData(P_CON_COL_GYOSYANAME,xIdx))) %>
		</td>
		<!--大分類-->
		<td class = "cell_field <%= xBGColor%> cell_left <%= xFontColor(X_CON_CELL_DAIBUNRUINM)%> cell_Underline" colspan="4" nowrap>
		<%If apintDefault_ShoriMode = P_CON_SHORI_MODE_SYONIN AND xStatusKbn = X_CON_STATUS_SHINKI Then
		'承認モード かつ ｽﾃｰﾀｽが新規 の場合%>
			<%If CLng(xDaibunruiCD) = 0 And Not xIsStatusProcessing Then
			 '大分類コードが未設定の場合→セレクトボックス
			    '--大分類セレクト表示ﾌﾗｸﾞを1(=True)にする
			    aparrDaibunruiSelectFlg(xIdx) = 1%>
			    
			 	<select id="idDaibunruiSelector_Meisai<%=xIdx%>" class = "MeisaiDaibunruiCD WaitTarget" name="selDaibunrui_Meisai" style="width:200px;" >
			        <option value="0" <% cwStr(cfCompareToSelected(aparrMeisaiData(P_CON_COL_SELECT_DAIBUNRUI_CODE,xIdx), "0")) %>>選択無し</option>
			        <% For xIdx_d = 0 To UBound(aparrDaibunruiData,2) %>
				        <option value="<% = aparrDaibunruiData(0,xIdx_d) %>" <% cwStr(cfCompareToSelected(aparrMeisaiData(P_CON_COL_SELECT_DAIBUNRUI_CODE,xIdx), aparrDaibunruiData(0,xIdx_d))) %>><% = aparrDaibunruiData(1,xIdx_d) %></option>
			        <% Next %>			   
			    </select>			    
			<%Else %>
				<% cwStr(xDaibunruiNM)%>
			<%End If%>
		<%Else%>
			<% cwStr(xDaibunruiNM)%>
		<%End If%>
		</td>
		<!--中分類-->
		<td class = "cell_field <%= xBGColor%> cell_left <%= xFontColor(X_CON_CELL_CHUBUNRUINM)%> cell_Underline" colspan="4" nowrap>
		<%If apintDefault_ShoriMode = P_CON_SHORI_MODE_SYONIN AND xStatusKbn = X_CON_STATUS_SHINKI Then 
		'承認モード かつ ｽﾃｰﾀｽが新規 or 更新の場合%>
			<%If CLng(xChubunruiCD) = 0 And Not xIsStatusProcessing Then 
			    If CLng(xDaibunruiCD) = 0 Then 
			    '大分類選未選択→初期表示は「選択なし」のみリスト
			%>    
			 	    <select id="idChubunruiSelector_Meisai<%=xIdx%>" class = "MeisaiChubunruiCD WaitTarget" name="selChubunrui_Meisai" style="width:200px;" >
			            <option value="0" selected>選択無し</option>
			        </select>			    
			   <% Else
			      '大分類選択済み→中分類のリスト 
			   %>
			 	    <select id="idChubunruiSelector_Meisai<%=xIdx%>" class = "MeisaiChubunruiCD WaitTarget" name="selChubunrui_Meisai" style="width:200px;" >
			            <option value="0" <% cwStr(cfCompareToSelected(aparrMeisaiData(P_CON_COL_SELECT_CHUBUNRUI_CODE,xIdx), "0")) %>>選択無し</option>
			            <%  If apintChubunruiCnt > 0 Then
                                For xIdx_d = 0 To UBound(aparrChubunruiData,2)
                                    If (CLng(aparrChubunruiData(3,xIdx_d)) = CLng(xDaibunruiCD)) Then 
                                        xDaiChubunruiCD = Right("0000" & aparrChubunruiData(3, xIdx_d), 4) & Right("0000" & aparrChubunruiData(0, xIdx_d), 4)
			            %>
			                                <option value="<% = xDaiChubunruiCD %>" <% cwStr(cfCompareToSelected(aparrMeisaiData(P_CON_COL_SELECT_CHUBUNRUI_CODE,xIdx), aparrChubunruiData(0, xIdx_d))) %>><% = aparrChubunruiData(1,xIdx_d) %></option>
			            <%           End If %> 
			            <%      Next 		            
			                End If
			           %>	 
			        </select>				    
			    
			    <%End If
			
			 '中分類コードがNULLの場合→セレクトボックス
			    '--中分類セレクト表示ﾌﾗｸﾞを1(=True)にする
			    aparrChubunruiSelectFlg(xIdx) = 1

                If aparrMeisaiData(P_CON_COL_SELECT_CHUBUNRUI_CODE,xIdx) = "0" Then
                    xChuBunruiSelect_InitVal      = 0
                Else
                    xChuBunruiSelect_InitVal      = RIGHT("000" & CStr(aparrMeisaiData(P_CON_COL_SELECT_DAIBUNRUI_CODE,xIdx)),4) & _
                                                    RIGHT("000" & CStr(aparrMeisaiData(P_CON_COL_SELECT_CHUBUNRUI_CODE,xIdx)),4)
                End If
			    %>

			    <input type="hidden" id="idChubunruiSelector_Meisai<%=xIdx%>_InitValue"     value="<% cwStr(xChuBunruiSelect_InitVal) %>">
			    <input type="hidden" id="idChubunruiSelector_Meisai<%=xIdx%>_FlagNoSelect"  value="2">
			    <input type="hidden" id="idChubunruiSelector_Meisai<%=xIdx%>_ValueType"     value="<% = G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_DAI_CHU_BUNRUI %>">
			    <input type="hidden" id="idChubunruiSelector_Meisai<%=xIdx%>_IdDaiBunrui" value="idDaibunruiSelector_Meisai<%=xIdx%>">
			    <input type="hidden" id="idChubunruiSelector_Meisai<%=xIdx%>_FlagKeepSelected" value="1">
			    <%If aparrDaibunruiSelectFlg(xIdx) = 0 Then %>
			    	<input type="hidden" id="idDaibunruiSelector_Meisai<%=xIdx%>" value="<% = xDaibunruiCD %>">
			    <%End If %>
			<%Else%>
				<% cwStr(xChubunruiNM)%>
			<%End If%>
		<%Else%>
			<% cwStr(xChubunruiNM)%>
		<%End If%>
		</td>
		<!--新単価開始日-->
		<td class = "cell_field <%= xBGColor%> cell_center <%= xFontColor(X_CON_CELL_TANKASTARTDATE)%> cell_Underline" colspan="2" nowrap>
			<%=xTankaStartDate%>
		</td>
		
		<!--本部新単価-->
		<td class = "cell_field <%= xBGColor%> cell_right <%= xFontColor(X_CON_CELL_HONBUTANKA_NEW)%> cell_Underline" nowrap>
			<%=FormatNumber(cfSetZero(xHonbuTankaNew),2,-1)%>
		</td>
		<!--店舗新単価-->
		<td class = "cell_field <%= xBGColor%> cell_right <%= xFontColor(X_CON_CELL_TENPOTANKA_NEW)%> cell_Underline" nowrap>
			<%=FormatNumber(cfSetZero(xTenpoTankaNewVal),2,-1)%>
		</td>
		<!--新単価適用区分-->
		<td class = "cell_field <%= xBGColor%> cell_right <%= xFontColor(X_CON_CELL_TANKAKBN_NEW)%> cell_Underline" nowrap>
			<%=FormatNumber(cfSetZero(xTenpoTankaNew),2,-1)%><%=xTankaTekiyouKbnNewLbl%>
		</td>
		<%If xTankaSecondDispFlg = 1 Then%>
		<!--２価目以降表示する場合▼-->
			<!--新単価開始日（２価目）-->
			<td class = "cell_field <%= xBGColor%> cell_center <%= xFontColor(X_CON_CELL_TANKASTARTDATE_SECOND)%> cell_Underline" nowrap>
				<%=xTankaStartDate_Second%>
			</td>
			<!--本部新単価（２価目）-->
			<td class = "cell_field <%= xBGColor%> cell_right <%= xFontColor(X_CON_CELL_HONBUTANKA_NEW_SECOND)%> cell_Underline" nowrap>
				<%=xHonbuTankaNew_Second%>
			</td>
			<!--店舗新単価（２価目）-->
			<td class = "cell_field <%= xBGColor%> cell_right <%= xFontColor(X_CON_CELL_TENPOTANKA_NEW_SECOND)%> cell_Underline" nowrap>
				<%=xTenpoTankaNewVal_Second%>
			</td>
			<!--新単価適用区分（２価目）-->
			<td class = "cell_field <%= xBGColor%> cell_right <%= xFontColor(X_CON_CELL_TANKAKBN_NEW_SECOND)%> cell_Underline" nowrap>
				<%=xTenpoTankaNew_Second%><%=xTankaTekiyouKbnNewLbl_Second%>
			</td>
			<!--新単価開始日（３価目）-->
			<td class = "cell_field <%= xBGColor%> cell_center <%= xFontColor(X_CON_CELL_TANKASTARTDATE_THIRD)%> cell_Underline" nowrap>
				<%=xTankaStartDate_Third%>
			</td>
			<!--本部新単価（３価目）-->
			<td class = "cell_field <%= xBGColor%> cell_right <%= xFontColor(X_CON_CELL_HONBUTANKA_NEW_THIRD)%> cell_Underline" nowrap>
				<%=xHonbuTankaNew_Third%>
			</td>
			<!--店舗新単価（３価目）-->
			<td class = "cell_field <%= xBGColor%> cell_right <%= xFontColor(X_CON_CELL_TENPOTANKA_NEW_THIRD)%> cell_Underline" nowrap>
				<%=xTenpoTankaNewVal_Third%>
			</td>
			<!--新単価適用区分（３価目）-->
			<td class = "cell_field <%= xBGColor%> cell_right <%= xFontColor(X_CON_CELL_TANKAKBN_NEW_THIRD)%> cell_Underline" nowrap>
				<%=xTenpoTankaNew_Third%><%=xTankaTekiyouKbnNewLbl_Third%>
			</td>
		<%End If%>
		
		<!--承認／確認処理用hidden項目(食材承認ウィンドウ表示時にも使用)-->
		<input type ="hidden" id = "hidStatus<%=xIdx %>"               value= "<% = xStatusKbn%>" />
		<input type ="hidden" id = "hidGyosyaCD<%=xIdx %>"             value= "<% = aparrMeisaiData(P_CON_COL_GYOSYACD,xIdx)%>" />
		<input type ="hidden" id = "hidGyosyaSyokuzaiCD<%=xIdx %>"     value= "<% = aparrMeisaiData(P_CON_COL_G_SYOKUZAICD,xIdx)%>" />
		<input type ="hidden" id = "hidKigyoSyokuzaiCD<%=xIdx %>"      value= "<% = xSyokuzaiCD%>" />
		<input type ="hidden" id = "hidDaibunruiCD<%=xIdx %>"          value= "<% = xDaibunruiCD%>" />
		<input type ="hidden" id = "hidChubunruiCD<%=xIdx %>"          value= "<% = xChubunruiCD%>" />
		<input type ="hidden" id = "hidSyokuzaiID<%=xIdx %>"           value= "<% = aparrMeisaiData(P_CON_COL_SYOKUZAIID,xIdx)%>" />
		<input type ="hidden" id = "hidDaibunruiSelectFlg<%=xIdx %>"   value= "<% = aparrDaibunruiSelectFlg(xIdx)%>" />
		<input type ="hidden" id = "hidChubunruiSelectFlg<%=xIdx %>"   value= "<% = aparrChubunruiSelectFlg(xIdx)%>" />
		<input type ="hidden" id = "hidTankaSecondExistFlg<%=xIdx %>"  value= "<% = aparrMeisaiData(P_CON_COL_G_TANKA_SECOND_EXIST,xIdx)%>" />
		<input type ="hidden" id = "hidTankaThirdExistFlg<%=xIdx %>"   value= "<% = aparrMeisaiData(P_CON_COL_G_TANKA_THIRD_EXIST,xIdx)%>" />
		<input type ="hidden" id = "hidTankaFlg<%=xIdx %>"             value= "<% = xTankaFlg%>" />                <!--食材承認表示時に使用-->
	</tr>
<% Next%>

</table>	
<%
End Sub

Sub asCreateHtml_Meisai_Search_Bottom()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Bottom() 
'*  機能概要    : 検索結果明細下部のHTMLを出力する
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(新規作成) by 藤本
'************************************************************************    
	Dim xSortLbl                '表示順（ラベル）
	
	'表示順の取得
	Select Case xintSort
	Case P_CON_SORT_SHOKUZAICD
	    xSortLbl = "企業食材コード"
	Case P_CON_SORT_DAIBUNRUI
	    xSortLbl = "大分類"
	Case P_CON_SORT_DAIBUNRUI_CHUBUNRUI
	    xSortLbl = "大分類／中分類"
	Case P_CON_SORT_SHIIRESAKI
	    xSortLbl = "仕入先"
	End Select
%>
<br>
<span class="left">（表示順&nbsp;：&nbsp;<%=xSortLbl%>）</span>
<br/>
<br/>
<!--各色説明部-->
<div  class="divKensakuFrame" style="width:800px;">
<label class="cell_field">&nbsp&nbsp&nbsp&nbsp</label>
    ：&nbsp&nbsp 未承認
<label class="cell_field cell_field_orange" style="margin-left:50px;">&nbsp&nbsp&nbsp&nbsp</label>
    ：&nbsp&nbsp 使用可能食材
<label class="cell_field cell_field_gray" style="margin-left:50px;">&nbsp&nbsp&nbsp&nbsp</label>
    ：&nbsp&nbsp 使用不可食材
<label class="cell_field cell_field_Blue" style="margin-left:50px;">&nbsp&nbsp&nbsp&nbsp</label>
    ：&nbsp&nbsp 却下
<label class="cell_field cell_field_Yellow" style="margin-left:50px;">&nbsp&nbsp&nbsp&nbsp</label>
    ：&nbsp&nbsp 承認中
</div>
<%
End Sub
%>

<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田 Rev.16.5.19 No.16_007 ホンダ開発 by 末永
'*  更新履歴    : Rev.16.5.20  No.16_007 ホンダ開発 by 佐藤
'************************************************************************

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True
'  デバッグ情報コレクション
Dim apDebugInformation

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_SHIIRE

'【タイトル】
Dim P_CON_TITLE_BROWSER 
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13011
'Const P_CON_SUB_TITLE_NO = 0
Dim P_CON_SUB_TITLE_NO
Dim apstrSubTitle

'【項目説明】
Set apDescriptionIdList = CreateObject("Scripting.Dictionary")
Call apDescriptionIdList.Add("TankaTani", 1)
Call apDescriptionIdList.Add("HacchuIrisu", 1)
Call apDescriptionIdList.Add("HacchuTani", 1)
Call apDescriptionIdList.Add("HacchuKubun", 1)
Call apDescriptionIdList.Add("ButsuryuKubun", 1)
Call apDescriptionIdList.Add("DecimalHacchu", 1)
Call apDescriptionIdList.Add("ShokuzaiBikou", 1)
Call apDescriptionIdList.Add("HonbuZaikoTani", 1)
Call apDescriptionIdList.Add("HonbuHacchuTani", 1)
Call apDescriptionIdList.Add("HonbuIrisu", 1)
Call apDescriptionIdList.Add("GyoshaTankaTani", 1)
Call apDescriptionIdList.Add("GyoshaHacchuIrisu", 1)
Call apDescriptionIdList.Add("GyoshaHacchuTani", 1)
Call apDescriptionIdList.Add("GyoshaHacchuKubun", 1)
Call apDescriptionIdList.Add("GyoshaButuryuKubun", 1)
Call apDescriptionIdList.Add("HacchuIrisu2", 1)
Call apDescriptionIdList.Add("HacchuTani2", 1)
Call apDescriptionIdList.Add("HacchuIrisu3", 1)
Call apDescriptionIdList.Add("HacchuTani3", 1)
Call apDescriptionIdList.Add("GyoshaHacchuIrisu2", 1)
Call apDescriptionIdList.Add("GyoshaHacchuTani2", 1)
Call apDescriptionIdList.Add("GyoshaHacchuIrisu3", 1)
Call apDescriptionIdList.Add("GyoshaHacchuTani3", 1)
Call apDescriptionIdList.Add("GyoshaDecimalHacchu", 1)
Call apDescriptionIdList.Add("HK_SentakuHissuItem2", 1)
Call apDescriptionIdList.Add("KoteiKoumoku", 1)
Call apDescriptionIdList.Add("ShuturyokuFormat", 1)
Call apDescriptionIdList.Add("StatusLayer", 1)
Call apDescriptionIdList.Add("ShokuzaiTankaHenkouShien", 1)
Call apDescriptionIdList.Add("ShokuchiKubun", 1)
Call apDescriptionIdList.Add("SoubahinKubun", 1)
Call apDescriptionIdList.Add("ShohinInfoManageKubun", 1)
Call apDescriptionIdList.Add("RelatedShohinInfo", 1)
Call apDescriptionIdList.Add("Kakunin", 1)
Call apDescriptionIdList.Add("Status", 1)
Call apDescriptionIdList.Add("GyoshaSoubahinKubun", 1)



'【セッションID】
'Ajax呼出時に設定
Dim apstrSessionID

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
apstrComType		 = Trim(Session("ComType"))

'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【作成日時】
'Ajax呼出時は適切に受け渡すこと
Dim apstrDateTime

'【マスタ参照区分】
'0:G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION			（M_企業選択を参照）
'1:G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI			（M_企業仕入先を参照）
'2:G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO			（M_仕入先営業所設定を参照）
'3:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION	（M_店舗仕入先選択を参照）
Dim apintMstReferType
apintMstReferType = G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION

'【メンテナンス企業限定フラグ】
Dim apblnFlagMaintenanceOnly
apblnFlagMaintenanceOnly = False

'【ログオン仕入先CD】
Dim aplngLogonShiiresakiCd
aplngLogonShiiresakiCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId	= Trim(Session("LogonId"))

'【店舗区分】
'0:G_CON_TENPO_KBN_TENPO（店舗）
'1:G_CON_TENPO_KBN_TENPO_HONBU（店舗+本部）
'2:G_CON_TENPO_KBN_TENPO_HAISOU（店舗+配送）
'3:G_CON_TENPO_KBN_HONBU_HAISOU（本部+配送）
'4:G_CON_TENPO_KBN_HAISOU（配送）
'9:G_CON_TENPO_KBN_ALL（全て）
'※店舗関連共通部品の未使用時は不要
Dim apintTenpoKbn
apintTenpoKbn = G_CON_TENPO_KBN_ALL

'【処理モード】
Const P_CON_SHORI_MODE_MEISAI	  = 1	'明細検索・表示画面表示
Const P_CON_SHORI_MODE_TOUROKU	  = 3	'登録画面(*)
Const P_CON_SHORI_MODE_KOUMOKU	  = 4	'画面表示項目設定
Const P_CON_SHORI_MODE_CONFIRM    = 5   '確認画面
Const P_CON_SHORI_MODE_RESULT     = 6   '処理結果画面
Const P_CON_SHORI_MODE_KOUMOKU_DL = 7   'ダウンロード表示項目設定

'【HTMLタイプ】
Const P_CON_HTML_TYPE_READ_ONLY				 	 = 1	'読み取り専用
Const P_CON_HTML_TYPE_EDITABLE_ONLY			 	 = 2	'編集
Const P_CON_HTML_TYPE_READ_EDITABLE			 	 = 3	'読み取り・編集切替可

'【呼び出し元画面区分】
Const P_CON_OPEN_KBN_ICHIRAN        = 1     '一覧表示から
Const P_CON_OPEN_KBN_SHINKI         = 2     '新規画面から
Const P_CON_OPEN_KBN_SHOHININFO     = 3     '商品情報から
Const P_CON_OPEN_KBN_TOROKUIRAI_SHOKUZAI  = 4     '登録依頼一覧(食材)から(新規画面)
Const P_CON_OPEN_KBN_TOROKUIRAI_MITSUMORI = 5     '登録依頼一覧(見積)から(修正画面)

'【エラーコード】
Const P_CON_ERROR_CODE_JUCHUKIHON_NONE              = 1	    '「受注基本マスタが登録されていません。」
Const P_CON_ERROR_CODE_KIGYO_NONE                   = 2	    '「企業マスタが登録されていません。」
Const P_CON_ERROR_CODE_DISPKOUMOKU_NONE             = 3     '「企業食材一覧表示項目マスタが登録されていません。」
Const P_CON_ERROR_CODE_DAIBUNRUI_NONE               = 4     '「大分類マスタが登録されていません。」
Const P_CON_ERROR_CODE_SHOKUZAI_DELETED_DISPLAY     = 5     '「業者食材コード「*****」は、他のユーザによりデータが削除されています。」（マスタ画面起動時に使用）
Const P_CON_ERROR_CODE_UNAVAIRABLE_FOR_TOUROKURULE  = 6     '「食材登録ルール設定により、食材の新規登録ができません。」
Const P_CON_ERROR_CODE_SOUBAHIN_UNAVAIRABLE         = 7     '「相場品使用区分が「使用不可」のため「相場品の登録」はできません。」
Const P_CON_ERROR_CODE_GYOSHASHOKUZAI_REGISTERED    = 8     '「業者コード「****」・業者食材コード「****」・<br>企業コード「****」はすでに登録済みです。」
Const P_CON_ERROR_CODE_AUTONUMBERING_KETA           = 9     '「食材登録ルールによる企業食材コードの自動付番にてルールエラーが発生しました。 _
                                                            '  （桁数オーバー　自動付番コード：xxxxxx）自動付番ルールを見直してください。」
Const P_CON_ERROR_CODE_AUTONUMBERING_RANGE          = 10    '「食材登録ルールによる企業食材コードの自動付番にてルールエラーが発生しました。 _
                                                            '  （使用コード範囲外　自動付番コード：xxxxxx）自動付番ルールを見直してください。」
Const P_CON_ERROR_CODE_REGISTRULE_KETA              = 11    '「食材登録ルール設定の桁数○桁以上の値が入力されています。（※頭文字込み）」
Const P_CON_ERROR_CODE_REGISTRULE_RANGE             = 12    '「食材登録ルール設定の使用コード範囲外のコードが入力されています。」
Const P_CON_ERROR_CODE_KIGYOSHOKUZAI_REGISTERED     = 13    '「業者コード「****」・企業食材コード「****」・<br>企業コード「****」はすでに登録があります。」（※エラーにはせず確認するだけ）
Const P_CON_ERROR_CODE_SHOKUZAI_DELETED_TOUROKU     = 14    '「業者コード「****」・業者食材コード「****」・<br>企業コード「****」は、他のユーザによりすでにデータが削除されています。」（マスタ・確認画面で使用）
Const P_CON_ERROR_CODE_UPDATED_BY_KIGYO             = 15    '「他のユーザから更新があった為、更新できません。」
Const P_CON_ERROR_CODE_USED_BY_KIGYO                = 16    '「企業食材で使用中のため削除できません。」
Const P_CON_ERROR_CODE_EXIST_SHIMEMAE_DATA          = 17    '「変更前の配送パターンで、発注締前のデータが存在します。...」
Const P_CON_ERROR_CODE_AUTONUMBERING_CODE_NONE      = 18    '「企業食材コードが最大値まで使用されています。自動付番できません。<br>食材登録ルールを見直してください。」
Const P_CON_ERROR_CODE_AUTONUMBERING_REGISTERED     = 19    '「自動付番した企業食材コード「****」が他のユーザにより先に登録されました。企業食材コードが最大値まで使用されています。...」
Const P_CON_ERROR_CODE_AUTONUMBERING_RECONFIRM      = 20    '「自動付番した企業食材コード「****」が他のユーザにより先に登録されました。...」（※エラーにはせず再確認するだけ）
Const P_CON_ERROR_CODE_SYOHIN_INFO_UNAVAIRABLE      = 21    '「関連商品情報で関連付けできない商品が選択されています。関連削除ボタンを押してください。」
Const P_CON_ERROR_CODE_SYOHIN_INFO_UNAVAIRABLE_BY_ALLKIGYO  = 22 '「関連商品情報で関連付けできない商品が選択されています。関連削除ボタンを押してください。」

Const P_CON_ERROR_CODE_ERROR_ELSE                   = 99	'「処理がタイムアウトになりました。<br>時間をおいて再度実行してください。」

'【区分値】
'***検索部で使用***
'表示件数初期値
Const P_CON_MEISAI_MAX_COUNT_DEFAULT = 15

'処理結果
Const P_CON_RESULT_SUCCESS = 1	'処理成功
Const P_CON_RESULT_NONE    = 2	'データ無し
Const P_CON_RESULT_ERROR   = 3	'処理エラー

'--食材コード指定区分
Const P_CON_SEARCH_KUBUN_CODE_SINGLE		= 1			'値指定
Const P_CON_SEARCH_KUBUN_CODE_MULTI			= 2			'複数指定
Const P_CON_SEARCH_KUBUN_CODE_FORWARD		= 3			'前方一致
Const P_CON_SEARCH_KUBUN_CODE_RANGE			= 4			'範囲指定
Const P_CON_RAD_GYOSHARANGE_DEFAULT         = 1         'ﾃﾞﾌｫﾙﾄ値

'--取扱食材
Const P_CON_TORIATSUKAI_SHOKUZAI_ALL        = 0         '全て
Const P_CON_TORIATSUKAI_SHOKUZAI_USE_NOW    = 1         '取扱中
Const P_CON_TORIATSUKAI_SHOKUZAI_USE_END    = 2         '取扱終了
Const P_CON_RAD_TORIATUKAI_DEFAULT          = 1         'ﾃﾞﾌｫﾙﾄ値

'***マスタで使用***
'--食材登録ルール区分値
Const P_CON_SHOKUZAI_REGIST_RULE_INPUT_DISABLED = 1     '入力不可
Const P_CON_SHOKUZAI_REGIST_RULE_INPUT_REQUIRED = 2     '入力必須
Const P_CON_SHOKUZAI_REGIST_RULE_INPUT_OPTIONAL = 3     '入力任意
Const P_CON_SHOKUZAI_REGIST_RULE_DEFAULT_NONE   = 1     '初期値なし
Const P_CON_SHOKUZAI_REGIST_RULE_DEFAULT_EXIST  = 2     '初期値あり
Const P_CON_SHOKUZAI_REGIST_RULE_SETTEI_NONE    = 1     '設定なし
Const P_CON_SHOKUZAI_REGIST_RULE_SETTEI_EXIST   = 2     '設定あり

'--承認区分
Const P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI       = 0    '未承認（新規）
Const P_CON_SHONIN_KUBUN_UNAPPROVED_KOUSHIN      = 1    '未承認（更新）
Const P_CON_SHONIN_KUBUN_APPROVED                = 2    '承認済
Const P_CON_SHONIN_KUBUN_PENDING_REJECT          = 8    '却下保留
Const P_CON_SHONIN_KUBUN_REJECTED                = 9    '却下

'--自動承認区分
Const P_CON_AUTOAPPROVE_KUBUN_NONE          = 0  '承認なし
Const P_CON_AUTOAPPROVE_KUBUN_SHINKI_ONLY   = 1  '承認あり（新規のみ）
Const P_CON_AUTOAPPROVE_KUBUN_KOUSHIN_ONLY  = 2  '承認あり（更新のみ）
Const P_CON_AUTOAPPROVE_KUBUN_BOTH          = 3  '承認あり（新規食材・更新食材両方）

'--商品情報管理区分
Const P_CON_SHOHIN_INFO_MANAGE_KUBUN_TRUE        = 0    '対象
Const P_CON_SHOHIN_INFO_MANAGE_KUBUN_FALSE       = 1    '対象外

'--関連商品情報
Const P_CON_RELATED_SHOHIN_INFO_EACH             = 0    '企業毎
Const P_CON_RELATED_SHOHIN_INFO_ALL              = 1    '全企業

'--店舗単価適用区分
Const P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE	 = 0	'UP率(％)
Const P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_GAKU	 = 1	'UP金額
Const P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU	 = 2	'固定金額

'--小数発注
Const P_CON_DECIMAL_HACCHU_FALSE				 = 0	'しない
Const P_CON_DECIMAL_HACCHU_TRUE					 = 1	'する

'--消費税区分
Const P_CON_TAX_KUBUN_SOTOZEI					 = 0	'外税
Const P_CON_TAX_KUBUN_UCHIZEI					 = 1	'内税
Const P_CON_TAX_KUBUN_HIKAZEI					 = 2	'非課税

'--発注区分
Const P_CON_HACCHU_KUBUN_NORMAL					 = 0	'通常
Const P_CON_HACCHU_KUBUN_SECONDARY_ORDER		 = 1	'二次店発注

'--物流区分
Const P_CON_BUTSURYU_CHOKUSOU					 = 0	'直送
Const P_CON_BUTSURYU_IKKATSU_BUTSURYU			 = 1	'一括物流
Const P_CON_BUTSURYU_KYODOU_HAISOU				 = 2	'共同配送

'--諸口区分
Const P_CON_SHOKUCHI_KUBUN_IPPAN				 = 0	'一般
Const P_CON_SHOKUCHI_KUBUN_SHOKUCHI				 = 1	'諸口

'--相場品区分
Const P_CON_SOUBAHIN_KUBUN_NORMAL				 = 0	'通常品
Const P_CON_SOUBAHIN_KUBUN_SOUBAHIN_NORMAL		 = 1	'相場品(通常)
Const P_CON_SOUBAHIN_KUBUN_SOUBAHIN				 = 2	'相場品

'--温度帯
Const P_CON_TEMPERATURE_ZONE_NONE	             = 0	'選択無し
Const P_CON_TEMPERATURE_ZONE_NOMAL	             = 1	'常温
Const P_CON_TEMPERATURE_ZONE_REFRIGERATION	     = 2	'冷蔵
Const P_CON_TEMPERATURE_ZONE_FREEZING	         = 3	'冷凍

'--企業更新ﾌﾗｸﾞ
Const P_CON_KIGYO_UPD_FLG_FALSE                  = 0    '更新無し
Const P_CON_KIGYO_UPD_FLG_TRUE                   = 1    '更新済み

'--食材自動切換区分
Const P_CON_AUTOSWITCH_KUBUN_OFF                 = 0  '切替なし
Const P_CON_AUTOSWITCH_KUBUN_ON                  = 1  '切替あり

'***項目設定で使用***
'表示項目設定（左）
Const P_CON_KOUMOKU_DEFAULT_ID          = 0      '項目ID
Const P_CON_KOUMOKU_DEFAULT_NAME        = 1      '項目名
Const P_CON_KOUMOKU_DEFAULT_ID_SUB      = 2      '項目ID(設定済み分)
Const P_CON_KOUMOKU_DEFAULT_KOTEI       = 3      '固定項目区分
Const P_CON_KOUMOKU_DEFAULT_SETUMEI     = 4      '項目説明ID
Const P_CON_KOUMOKU_DEFAULT_HISSU       = 5      '選択必須区分
Const P_CON_KOUMOKU_DEFAULT_FORMAT      = 6      '出力フォーマット

'表示項目設定（右）
Const P_CON_KOUMOKU_ID      = 0      '項目ID
Const P_CON_KOUMOKU_NAME    = 1      '項目名
Const P_CON_KOUMOKU_KOTEI   = 2      '固定項目区分
Const P_CON_KOUMOKU_ORDER   = 3      '項目順
Const P_CON_KOUMOKU_FORMAT  = 4      '出力フォーマット
Const P_CON_KOUMOKU_HISSU   = 5      '選択必須区分

Const P_CON_BUTTON_HIDE = 0 '上書ﾎﾞﾀﾝ非表示
Const P_CON_BUTTON_SHOW = 1 '上書ﾎﾞﾀﾝ表示

'***明細表示部で使用***
'検索明細項目（データ判別必須分）
Const P_CON_MEISAI_KOUSINFLG                    = 0     '企業更新ﾌﾗｸﾞ
Const P_CON_MEISAI_SHOUNIN                      = 1     '承認区分
Const P_CON_MEISAI_UNMATCH                      = 2     '単価ｱﾝﾏｯﾁ区分
Const P_CON_MEISAI_SHOKUZAIFLG                  = 3     '食材FLG
Const P_CON_MEISAI_DAIBUNRUIFLG                 = 4     '大分類FLG
Const P_CON_MEISAI_CHUBUNRUIFLG                 = 5     '中分類FLG
Const P_CON_MEISAI_ENDDAY                       = 6     '取扱終了日
Const P_CON_MEISAI_SHOKUZAINM                   = 7     '業者食材名称
Const P_CON_MEISAI_SHIKUZAINM_KANA              = 8     '業者食材ｶﾅ名称
Const P_CON_MEISAI_TENPOTANKA_KUBUN             = 9     '店舗旧単価適用区分
Const P_CON_MEISAI_TENPOTANKA_KUBUN2            = 10    '店舗旧単価適用区分2
Const P_CON_MEISAI_TENPOTANKA_KUBUN3            = 11    '店舗旧単価適用区分3
Const P_CON_MEISAI_SINTENPOTANKA_KUBUN          = 12    '店舗新単価適用区分
Const P_CON_MEISAI_SINTENPOTANKA_KUBUN2         = 13    '店舗新単価適用区分2
Const P_CON_MEISAI_SINTENPOTANKA_KUBUN3         = 14    '店舗新単価適用区分3
Const P_CON_MEISAI_GYOSHATENPOTANKA_KUBUN       = 15    '業者店舗旧単価適用区分
Const P_CON_MEISAI_GYOSHATENPOTANKA_KUBUN2      = 16    '業者店舗旧単価適用区分2
Const P_CON_MEISAI_GYOSHATENPOTANKA_KUBUN3      = 17    '業者店舗旧単価適用区分3
Const P_CON_MEISAI_SINGYOSHATENPOTANKA_KUBUN    = 18    '業者店舗新単価適用区分
Const P_CON_MEISAI_SINGYOSHATENPOTANKA_KUBUN2   = 19    '業者店舗新単価適用区分2
Const P_CON_MEISAI_SINGYOSHATENPOTANKA_KUBUN3   = 20    '業者店舗新単価適用区分3
Const P_CON_MEISAI_TENPOTANKA                   = 21    '店舗旧単価
Const P_CON_MEISAI_TENPOTANKA2                  = 22    '店舗旧単価2
Const P_CON_MEISAI_TENPOTANKA3                  = 23    '店舗旧単価3
Const P_CON_MEISAI_SINTENPOTANKA                = 24    '店舗新単価
Const P_CON_MEISAI_SINTENPOTANKA2               = 25    '店舗新単価2
Const P_CON_MEISAI_SINTENPOTANKA3               = 26    '店舗新単価3
Const P_CON_MEISAI_GYOSHATENPOTANKA             = 27    '業者店舗旧単価
Const P_CON_MEISAI_GYOSHATENPOTANKA2            = 28    '業者店舗旧単価2
Const P_CON_MEISAI_GYOSHATENPOTANKA3            = 29    '業者店舗旧単価3
Const P_CON_MEISAI_SINGYOSHATENPOTANKA          = 30    '業者店舗新単価
Const P_CON_MEISAI_SINGYOSHATENPOTANKA2         = 31    '業者店舗新単価2
Const P_CON_MEISAI_SINGYOSHATENPOTANKA3         = 32    '業者店舗新単価3
Const P_CON_MEISAI_HONBUTANKA                   = 33    '本部旧単価
Const P_CON_MEISAI_HONBUTANKA2                  = 34    '本部旧単価2
Const P_CON_MEISAI_HONBUTANKA3                  = 35    '本部旧単価3
Const P_CON_MEISAI_SINHONBUTANKA                = 36    '本部新単価
Const P_CON_MEISAI_SINHONBUTANKA2               = 37    '本部新単価2
Const P_CON_MEISAI_SINHONBUTANKA3               = 38    '本部新単価3
Const P_CON_MEISAI_GYOSHAHONBUTANKA             = 39    '業者本部旧単価
Const P_CON_MEISAI_GYOSHAHONBUTANKA2            = 40    '業者本部旧単価2
Const P_CON_MEISAI_GYOSHAHONBUTANKA3            = 41    '業者本部旧単価3
Const P_CON_MEISAI_SINGYOSHAHONBUTANKA          = 42    '業者本部新単価
Const P_CON_MEISAI_SINGYOSHAHONBUTANKA2         = 43    '業者本部新単価2
Const P_CON_MEISAI_SINGYOSHAHONBUTANKA3         = 44    '業者本部新単価3
Const P_CON_MEISAI_MOROKUCHI                    = 45    '諸口区分
Const P_CON_MEISAI_SHOKUZAIID                   = 46    '食材ID
Const P_CON_MEISAI_GYOSHA_FOOD_CD               = 47    '業者食材コード
Const P_CON_MEISAI_SINKAISI                     = 48    '新単価開始日
Const P_CON_MEISAI_SINKAISI2                    = 49    '新単価開始日2
Const P_CON_MEISAI_SINKAISI3                    = 50    '新単価開始日3
Const P_CON_MEISAI_SINGYOSHAKAISI               = 51    '業者新単価開始日
Const P_CON_MEISAI_SINGYOSHAKAISI2              = 52    '業者新単価開始日2
Const P_CON_MEISAI_SINGYOSHAKAISI3              = 53    '業者新単価開始日3
Const P_CON_MEISAI_HAISOU_CD                    = 54    '配送ﾊﾟﾀｰﾝｺｰﾄﾞ
Const P_CON_MEISAI_START                        = 55    '実際に表示するデータの開始位置

'DL明細項目
Const P_CON_DL_HAISOU                           = 0     '配送ﾊﾟﾀｰﾝｺｰﾄﾞ
Const P_CON_DL_BIKOU1                           = 1     '備考
Const P_CON_DL_BIKOU2                           = 2     '備考2
Const P_CON_DL_BIKOU3                           = 3     '備考3
Const P_CON_DL_GYOSHA_BIKOU1                    = 4     '業者備考
Const P_CON_DL_GYOSHA_BIKOU2                    = 5     '業者備考2
Const P_CON_DL_GYOSHA_BIKOU3                    = 6     '業者備考3
Const P_CON_DL_START                            = 7     '実際に表示するデータの開始位置


'-----ｱｯﾌﾟﾛｰﾄﾞ用-------------
'■■■アップロード
Const P_CON_SHORI_MODE_UPLOAD           = 0             'アップロード初期画面
Const P_CON_SHORI_MODE_UPLOAD_HISTORY   = 1             'アップロード履歴画面
'■■■添付資料
Const P_CON_SHORI_MODE_ATTACHE              = "0"       '添付資料初期画面
Const P_CON_SHORI_MODE_ATTACHE_DOWNLOAD     = "1"       '添付資料ダウンロード画面
Const P_CON_SHORI_MODE_SYOHIN_INFO_DOWNLOAD = "2"       '商品情報ダウンロード処理
Const P_CON_SHORI_MODE_ATTACHE_DELETE       = "3"       '添付資料削除処理

'L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_企業食材用
Const P_CON_JIKONITIJI      = 0		'実行日時
Const P_CON_KIGYOCD         = 1		'企業CD
Const P_CON_USERID          = 2		'ﾕｰｻﾞID
Const P_CON_SYORISTATUS     = 3		'処理ｽﾃｰﾀｽ
Const P_CON_TAISYO_KENSU    = 4	    '対象件数
Const P_CON_SYORI_KENSU     = 5	    '処理件数
Const P_CON_ERR_KENSU       = 6	    'ｴﾗｰ件数
Const P_CON_FILENM          = 7		'送信ﾌｧｲﾙ名
Const P_CON_BACKUP_FILENM   = 8		'ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙ名
Const P_CON_ERR_FILENM      = 9		'ｴﾗｰﾌｧｲﾙ名
Const P_CON_SYORIID         = 10	'処理ID

'画面スタート区分
Dim aplngRequest_StartMode
Const P_CON_START_MODE_NORMAL           = 1     '通常
Const P_CON_START_MODE_SENNI_TMFK00     = 2     '画面遷移(tmfk00からの遷移時)
Const P_CON_START_MODE_SENNI_TMFK20     = 3     '画面遷移(tmfk20からの遷移時) 

'【数値設定】
Const P_CON_MAX_JYOKEN_MULTI = 500			'-- 複数指定最大値

'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 5

'終了日規定値としての"9999/99/99"
Const P_CON_DATE_ALL_9 = "9999/99/99"

'売価関連情報テーブルの幅
Const P_CON_BAIKA_TABLE_WIDTH_1 = "514px"
Const P_CON_BAIKA_TABLE_WIDTH_2 = "866px"
Const P_CON_BAIKA_TABLE_WIDTH_3 = "1218px"
Const P_CON_BAIKA_TABLE_WIDTH_READONLY_1 = "404px"
Const P_CON_BAIKA_TABLE_WIDTH_READONLY_2 = "646px"
Const P_CON_BAIKA_TABLE_WIDTH_READONLY_3 = "888px"
Const P_CON_BAIKA_TABLE_WIDTH_NEW_1 = "392px"
Const P_CON_BAIKA_TABLE_WIDTH_NEW_2 = "622px"
Const P_CON_BAIKA_TABLE_WIDTH_NEW_3 = "852px"

Const P_CON_TANKASHURYO_DISP = "単価終了日："


'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100

'【パス】
'Const P_CON_URL_GOTO_ORDERBOOK_MST = "../../../food/gm/gmfa20/default.asp"    '一次リリース用
Const P_CON_URL_GOTO_ORDERBOOK_MST = "../tmfa20/default.asp"

'【画像パス】
'コマンドボタン

Const P_CON_IMG_CMD_KOUMOKU   = "../tmf490/images/cmd_Koumoku.gif"    '表示項目設定
Const P_CON_IMG_CMD_OVERWRITE = "../tmf490/images/cmd_OverWrite.gif"  '企業情報上書更新

'ボタン
Const P_CON_IMG_BTN_EDIT_TANKA			     = "../tmf490/images/EditTanka.gif"					    '単価変更
Const P_CON_IMG_BTN_REFLECT_TANKA		     = "../tmf490/images/ReflectTanka.gif"				    '単価変更反映
Const P_CON_IMG_BTN_REFLECT_TANKA_1		     = "../tmf490/images/ReflectTanka1.gif"				    '単価１変更反映
Const P_CON_IMG_BTN_REFLECT_TANKA_2		     = "../tmf490/images/ReflectTanka2.gif"				    '単価２変更反映
Const P_CON_IMG_BTN_REFLECT_TANKA_3		     = "../tmf490/images/ReflectTanka3.gif"				    '単価３変更反映
Const P_CON_IMG_BTN_ADD_TANKA			     = "../tmf490/images/AddTanka.gif"					    '単価追加
Const P_CON_IMG_BTN_DELETE_TANKA		     = "../tmf490/images/DeleteTanka.gif"				    '単価削除
Const P_CON_IMG_BTN_GOTO_ORDERBOOK_MST	     = "../tmf490/images/GotoOrderBookMaster.gif"		    'オーダーブックマスタ（食材指定）へ
Const P_CON_IMG_BTN_GOTO_ORDERBOOK_MST_DIS	 = "../tmf490/images/GotoOrderBookMaster_Disabled.gif"	'オーダーブックマスタ（食材指定）へ(非活性)


'その他
Const P_CON_IMG_CMD_ITEM_SETTING    = "../tmf490/images/DisplayItemSettring.gif"	'表示項目設定を行う
Const P_CON_IMG_CMD_STANDARD_ITEM   = "../tmf490/images/StandardDisplayItem.gif"	'標準表示項目に戻す
%>

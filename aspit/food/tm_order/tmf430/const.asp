<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14.6.20  「M_食材登録ﾙｰﾙ.商品情報管理更新権限区分」追加対応 by 森川
'*              : Rev 14.8.20 半製品取扱開始日・終了日」の表示対応 by 末永
'*              : Rev 18.7.11  No.18_027 小分け対象区分 追加対応 by 松尾み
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
apintConst_SystemPortalId = SYS_PORTAL_ID_ORDER

'【タイトル】
'Const P_CON_TITLE_BROWSER = "食材承認"	'ブラウザのタイトルバーに表示されるタイトル
Dim P_CON_TITLE_BROWSER
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13009
Dim P_CON_SUB_TITLE_NO
Dim apstrSubTitle

'【項目説明】
Set apDescriptionIdList = CreateObject("Scripting.Dictionary")
Call apDescriptionIdList.Add("ShokuzaiOyaCd", 1)
Call apDescriptionIdList.Add("ShiireKubun", 1)
Call apDescriptionIdList.Add("KeihiKubun", 1)
Call apDescriptionIdList.Add("TanabanKubun", 1)
Call apDescriptionIdList.Add("ShohinKubun", 1)
Call apDescriptionIdList.Add("JishaKanriKoumoku", 1)
Call apDescriptionIdList.Add("LossKanriTaishoKubun", 1)
Call apDescriptionIdList.Add("ShokuzaiTankaHenkouShien", 1)
Call apDescriptionIdList.Add("HacchuTani", 1)
Call apDescriptionIdList.Add("HacchuIrisu", 1)
Call apDescriptionIdList.Add("ShokuzaiBikou", 1)
Call apDescriptionIdList.Add("TankaTani", 1)
Call apDescriptionIdList.Add("DecimalHacchu", 1)
Call apDescriptionIdList.Add("HacchuKubun", 1)
Call apDescriptionIdList.Add("ButsuryuKubun", 1)
Call apDescriptionIdList.Add("ShokuchiKubun", 1)
Call apDescriptionIdList.Add("SoubahinKubun", 1)
Call apDescriptionIdList.Add("ZaikoTani", 1)
Call apDescriptionIdList.Add("ChouriTani", 1)
Call apDescriptionIdList.Add("ChouriRate", 1)
Call apDescriptionIdList.Add("HaikiRate", 1)
Call apDescriptionIdList.Add("HaisouBumon", 1)
Call apDescriptionIdList.Add("NewFurikaeTankaBeginDate", 1)
Call apDescriptionIdList.Add("OldFurikaeTanka", 1)
Call apDescriptionIdList.Add("NewFurikaeTanka", 1)

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
apstrComType		 = Trim(Session("ComType"))

'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim apintFcMode

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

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
Const P_CON_SHORI_MODE_SHOKUZAI_SHONIN		 	 = 1	'食材承認画面
Const P_CON_SHORI_MODE_KIGYO_SHOKUZAI_SHOKUZAI	 = 2	'企業食材マスタ(食材)画面
Const P_CON_SHORI_MODE_KIGYO_SHOKUZAI_HANSEIHIN	 = 3	'企業食材マスタ(半製品)画面
Const P_CON_SHORI_MODE_KIGYO_SHOKUZAI_NEW		 = 4	'企業食材マスタ(新規登録)画面
Const P_CON_SHORI_MODE_KIGYO_SHOKUZAI_FDB		 = 5	'企業食材マスタ(FDB食材)画面
Const P_CON_SHORI_MODE_GYOSHA_KIGYO_SHOKUZAI	 = 6	'業者企業食材マスタ画面
Const P_CON_SHORI_MODE_CONFIRM				 	 = 8	'確認画面
Const P_CON_SHORI_MODE_RESULT_MESSAGE		 	 = 9	'結果メッセージ画面

'【データモード（旧版ロジック移植）】
Const DATA_INS_INS			 = 1	'新規(M_企業食材にない)
Const DATA_INS_UPD			 = 2	'新規(M_企業食材にある)
Const DATA_UPD_OLD			 = 3	'更新(旧仕入先)
'Const DATA_UPD_NEW			 = 4	'更新(新仕入先)
Const DATA_INS_INS_ICHIRAN	 = 5	'一覧遷移時新規(M_企業食材にない)
Const DATA_INS_UPD_ICHIRAN	 = 6	'一覧遷移時新規(M_企業食材にある)
Const DATA_UPD_OLD_ICHIRAN	 = 7	'一覧遷移時更新(旧仕入先)
'Const DATA_UPD_NEW_ICHIRAN	 = 8	'一覧遷移時更新(新仕入先)
Const DATA_UPD_TT_ICHIRAN	 = 9	'一覧遷移時更新(地区単価設定)
'Const DATA_DELETE			 = 10


'【HTMLタイプ】
Const P_CON_HTML_TYPE_READ_ONLY				 	 = 1	'読み取り専用
Const P_CON_HTML_TYPE_EDITABLE_ONLY			 	 = 2	'編集
Const P_CON_HTML_TYPE_READ_EDITABLE			 	 = 3	'読み取り・編集切替可

'【半製品取扱開始・終了日表示フラグ】
Dim apintHanseihinUsableDateDisp		'半製品取扱開始日・半製品取扱終了日表示ﾌﾗｸﾞ
apintHanseihinUsableDateDisp = True

'【区分値】
'使用食材設定区分
Const P_CON_SHIYOU_SHOKUZAI_SETTEI_KUBUN_GYOTAI	 = 0	'業態
Const P_CON_SHIYOU_SHOKUZAI_SETTEI_KUBUN_TENPO	 = 1	'店舗
Const P_CON_SHIYOU_SHOKUZAI_SETTEI_KUBUN_MIX	 = 9	'複合


'半製品区分
Const P_CON_HANSEIHIN_KUBUN_SHOKUZAI			 = 0	'食材
Const P_CON_HANSEIHIN_KUBUN_HANSEIHIN			 = 1	'半製品

'仕入区分
Const P_CON_SHIIRE_KUBUN_SHIIRE					 = 0	'仕入
Const P_CON_SHIIRE_KUBUN_HONBU_SHUKKO			 = 1	'本部出庫
'経費区分
Const P_CON_KEIHI_KUBUN_SHIIRE					 = 0	'仕入
Const P_CON_KEIHI_KUBUN_SHOUMOUHIN				 = 1	'消耗品
'商品情報管理区分
Const P_CON_SHOHININFO_KANRI_KUBUN_COVERED       = 0    '対象
Const P_CON_SHOHININFO_KANRI_KUBUN_NOTCOVERED    = 1    '対象外
'商品区分（PB/NB区分）
Const P_CON_SHOHIN_KUBUN_NB						 = 1	'NB商品
Const P_CON_SHOHIN_KUBUN_PB						 = 2	'PB商品
'ロス管理対象区分
Const P_CON_LOSS_KANRI_TAISHO_KUBUN_EXCLUDED 	 = 0	'対象外
Const P_CON_LOSS_KANRI_TAISHO_KUBUN_TANA_HAIKI 	 = 1	'対象(棚ロス、廃棄ロス)
Const P_CON_LOSS_KANRI_TAISHO_KUBUN_HAIKI_ONLY 	 = 2	'対象(廃棄ロスのみ)

'小分け対象区分
Const P_CON_KOWAKE_TAISHO_KUBUN_COVERED          = 1    '対象
Const P_CON_KOWAKE_TAISHO_KUBUN_NOTCOVERED       = 0    '対象外

'小分け入力利用区分
Const P_CON_KOWAKE_NYURYOKU_RIYOU_KUBUN_NOTUSE   = 0    '利用しない
Const P_CON_KOWAKE_NYURYOKU_RIYOU_KUBUN_EACH     = 1    '食材毎に利用設定
Const P_CON_KOWAKE_NYURYOKU_RIYOU_KUBUN_USE      = 2    '利用する

'店舗単価適用区分
Const P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE	 = 0	'UP率(％)
Const P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_GAKU	 = 1	'UP金額
Const P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU	 = 2	'固定金額

'小数発注
Const P_CON_DECIMAL_HACCHU_FALSE				 = 0	'しない
Const P_CON_DECIMAL_HACCHU_TRUE					 = 1	'する
'消費税区分
Const P_CON_TAX_KUBUN_SOTOZEI					 = 0	'外税
Const P_CON_TAX_KUBUN_UCHIZEI					 = 1	'内税
Const P_CON_TAX_KUBUN_HIKAZEI					 = 2	'非課税

'発注区分(食材用)
Const P_CON_HACCHU_KUBUN_NORMAL					 = 0	'通常
Const P_CON_HACCHU_KUBUN_SECONDARY_ORDER		 = 1	'二次店発注

'物流区分
Const P_CON_BUTSURYU_CHOKUSOU					 = 0	'直送
Const P_CON_BUTSURYU_IKKATSU_BUTSURYU			 = 1	'一括物流
Const P_CON_BUTSURYU_KYODOU_HAISOU				 = 2	'共同配送
'諸口区分
Const P_CON_SHOKUCHI_KUBUN_IPPAN				 = 0	'一般
Const P_CON_SHOKUCHI_KUBUN_SHOKUCHI				 = 1	'諸口
'相場品区分
Const P_CON_SOUBAHIN_KUBUN_NORMAL				 = 0	'通常品
Const P_CON_SOUBAHIN_KUBUN_SOUBAHIN_NORMAL		 = 1	'相場品(通常)
Const P_CON_SOUBAHIN_KUBUN_SOUBAHIN				 = 2	'相場品

'仕入先発注区分(M_仕入先.発注区分)
Const P_CON_SHIIRESAKI_HACCHU_KUBUN_WEB_DAT		 = 0	'WEB(DAT)
Const P_CON_SHIIRESAKI_HACCHU_KUBUN_FTP			 = 1	'FTP
Const P_CON_SHIIRESAKI_HACCHU_KUBUN_WEB			 = 2	'WEB
Const P_CON_SHIIRESAKI_HACCHU_KUBUN_FAX			 = 3	'FAX
Const P_CON_SHIIRESAKI_HACCHU_KUBUN_NOJOIN		 = 4	'未参加

'食材使用選択
Const P_CON_SHOKUZAI_USE_SELECT_NONE			 = 0	'未選択
Const P_CON_SHOKUZAI_USE_SELECT_SELECTED		 = 1	'選択済
Const P_CON_SHOKUZAI_USE_SELECT_ALL				 = 9	'全て
'指定条件(コード)
Const P_CON_CODE_METHOD_VALUE					 = 1	'値指定
Const P_CON_CODE_METHOD_MULTIPLE				 = 2	'複数指定
Const P_CON_CODE_METHOD_PREFIX_SEARCH 			 = 3	'前方一致
Const P_CON_CODE_METHOD_RANGE					 = 4	'範囲指定
'指定条件(名称)
Const P_CON_NAME_METHOD_FUZZY_SEARCH			 = 1	'曖昧
Const P_CON_NAME_METHOD_EXACT_MATCH				 = 2	'完全一致
Const P_CON_NAME_METHOD_PREFIX_MATCH			 = 3	'前方一致
Const P_CON_NAME_METHOD_SUFFIX_MATCH			 = 4	'後方一致

'配送区分
Const P_CON_HAISOU_KUBUN_TOKUTEI_HAISOU			 = 0	'特定配送部門
Const P_CON_HAISOU_KUBUN_TENPO_HAISOU			 = 1	'店舗配送部門(店舗とﾘﾝｸされた配送部門)

'承認ステータス
Const P_CON_SHONIN_STATUS_APPLY_NEW				 = 0	'未承認(新規)
Const P_CON_SHONIN_STATUS_APPLY_UPDATE			 = 1	'未承認(更新)
Const P_CON_SHONIN_STATUS_APPROVED				 = 2	'承認済み
Const P_CON_SHONIN_STATUS_CONFIRMED				 = 3	'確認済み
Const P_CON_SHONIN_STATUS_REJECTED_NEW			 = 8	'却下(新規)
Const P_CON_SHONIN_STATUS_REJECTED_UPDATE		 = 9	'却下(更新)

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 15

'開始日規定値としての"0000/00/00"
Const P_CON_DATE_ALL_0 = "0000/00/00"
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

'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100

'【画像パス】
'コマンドボタン
Const P_CON_IMG_CMD_REGIST_SHOKUZAI		 = "../tmf430/images/cmd_regist_shokuzai.gif"		'業者食材登録
Const P_CON_IMG_CMD_SHOW_SHOHIN_INFO	 = "../tmf430/images/cmd_show_shohin_info.gif"		'商品情報表示
Const P_CON_IMG_CMD_REGIST_SHOHIN_INFO	 = "../tmf430/images/cmd_regist_shohin_info.gif"	'商品情報登録
Const P_CON_IMG_CMD_SETTING_SHIIRESAKI	 = "../tmf430/images/cmd_setting_shiiresaki.gif"	'仕入先設定
Const P_CON_IMG_CMD_REJECT				 = "../tmf430/images/cmd_reject.gif"				'却下
Const P_CON_IMG_CMD_APPROVE				 = "../tmf430/images/cmd_approve.gif"				'承認
'ボタン
Const P_CON_IMG_BTN_EDIT_TANKA			 = "../tmf430/images/EditTanka.gif"					'単価変更
Const P_CON_IMG_BTN_REFLECT_TANKA		 = "../tmf430/images/ReflectTanka.gif"				'単価変更反映
Const P_CON_IMG_BTN_REFLECT_TANKA_1		 = "../tmf430/images/ReflectTanka1.gif"				'単価１変更反映
Const P_CON_IMG_BTN_REFLECT_TANKA_2		 = "../tmf430/images/ReflectTanka2.gif"				'単価２変更反映
Const P_CON_IMG_BTN_REFLECT_TANKA_3		 = "../tmf430/images/ReflectTanka3.gif"				'単価３変更反映
Const P_CON_IMG_BTN_ADD_TANKA			 = "../tmf430/images/AddTanka.gif"					'単価追加
Const P_CON_IMG_BTN_DELETE_TANKA		 = "../tmf430/images/DeleteTanka.gif"				'単価削除
Const P_CON_IMG_MOVE_SEARCH				 = "../tmf430/images/MoveSearch.gif"				'絞込み条件に戻る
Const P_CON_IMG_BTN_GOTO_ORDERBOOK_MST	 = "../tmf430/images/GotoOrderBookMaster.gif"		'オーダーブックマスタ（食材指定）へ
Const P_CON_IMG_BTN_SETTING_SHIIRESAKI	 = "../tmf430/images/Goto_setting_shiiresaki.gif"	'仕入先設定へ

'【画面遷移先URL】
'Const P_CON_ORDER_BOOK_MASTER_URL		 = "../../../food/tm_order/tmfa20/default.asp"		'オーダーブックマスタ（食材指定）
Const P_CON_ORDER_BOOK_MASTER_URL		 = "../../../food/gm/gmfa20/default.asp"			'オーダーブックマスタ（食材指定）・旧
Const P_CON_SETTING_SHIIRESAKI_URL		 = "../../../food/tm_order/tmf910/default.asp"		'食材仕入先設定
Const P_CON_REGIST_SHOHININFO_URL		 = "../../../Safetyfood/fm/fmf025/default.asp"		'商品情報登録
Const P_CON_SHOW_SHOHININFO_URL			 = "../../../Safetyfood/fm/fmf020/default.asp"		'商品情報表示

%>

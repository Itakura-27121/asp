<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'*              : Rev 19.9.20 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 白水
'************************************************************************

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'  デバッグ情報コレクション
Dim apDebugInformation

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【タイトル】
Const P_CON_TITLE_BROWSER = "メニューマスタＵＬ/ＤＬ"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13044
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle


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

Dim aplngLogonTenpoCd
aplngLogonTenpoCd = cfTryCLng(Trim(Session("wk_BrcCD")), 0)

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
apintTenpoKbn = G_CON_TENPO_KBN_TENPO


'【処理モード】
Const P_CON_SHORI_MODE_MEISAI	= 1		'明細検索・表示画面表示
Const P_CON_SHORI_MODE_DOWNLOAD	= 4		'ダウンロード

'【区分値】
'単位
Const P_CON_TANI_GYOTAI		    = 0 '業態メニュー
Const P_CON_TANI_TENPO		    = 1 '店舗メニュー

'対象データ
Const P_CON_TAISHO_MENU		    = 0 'メニュー
Const P_CON_TAISHO_MENUBUMON	= 1 'メニュー部門

'ファイル出力形式
Const P_CON_FILETYPE_CSV		= 0 'CSV
Const P_CON_FILETYPE_KOTEI		= 1 '固定長

'固定長ﾍｯﾀﾞｰ出力
Const P_CON_HEADER_ARI		    = 0 '出力あり
Const P_CON_HEADER_NASHI		= 1 '出力なし

'店舗情報
Const P_CON_TENPO_INFO_ARI		= 0 '出力あり
Const P_CON_TENPO_INFO_NASHI	= 1 '出力なし

'店舗情報出力項目
Const P_CON_TENPO_ITEM_CD		= 0 '店舗ｺｰﾄﾞ
Const P_CON_TENPO_ITEM_NM		= 1 '店舗名
Const P_CON_TENPO_ITEM_CDNM		= 2 '店舗ｺｰﾄﾞ/店舗名

'店舗情報出力方式
Const P_CON_TENPO_FORMAT_HEADER	= 0 'ﾍｯﾀﾞｰ出力
Const P_CON_TENPO_FORMAT_ITEM	= 1 '項目追加出力

'重複ﾒﾆｭｰ情報出力
Const P_CON_MENU_INFO_ALL	    = 0 '全て
Const P_CON_MENU_INFO_MERGE		= 1 'マージ

'ソート順
Const P_CON_DEFAULT_SORT_TENPO_CD               = 1 '店舗ｺｰﾄﾞ
Const P_CON_DEFAULT_SORT_TENPO_BUMON_MENU_CD    = 2 'ﾒﾆｭｰ部門ｺｰﾄﾞ
Const P_CON_DEFAULT_SORT_TENPO_MENU_CD          = 3 'ﾒﾆｭｰｺｰﾄﾞ


Const P_CON_FORREADING	= 1 '読み込み
Const P_CON_MENU_POINT	    = "メニューコード	ＪＡＮコード	部門コード	部門名	セレクト商品有効フラグ	商品フラグ（０：通常、１：セレクト商品）	メニュー名	レシート印刷名	ＫＰ印刷名	ボタン表示名	売価１（税抜）	売価１（税込）	売価２（税抜）	売価２（税込）	売価３（税抜）	売価３（税込）	売価４（税抜）	売価４（税込）	原価	税区分	サービス料フラグ	価格変更許可フラグ	値割引許可フラグ	テイクアウト専用フラグ	中止フラグ	オープン単価フラグ"
Const P_CON_MENU_POINT_NEW	= "メニューコード	ＪＡＮコード	部門コード	部門名	セレクト商品有効フラグ	商品フラグ（０：通常、１：セレクト商品）	メニュー名	レシート印刷名	ＫＰ印刷名	ボタン表示名	売価１（税抜）	売価１（税込）	売価２（税抜）	売価２（税込）	売価３（税抜）	売価３（税込）	売価４（税抜）	売価４（税込）	原価	税区分	税率区分	サービス料フラグ	価格変更許可フラグ	値割引許可フラグ	テイクアウト専用フラグ	中止フラグ	オープン単価フラグ"
Const P_SHORI_KBN	    = 9 '処理区分

Const P_CON_MISENTAKU		= 9 '未選択


'ステータス
Const P_CON_STATUS_ERROR_TIMEOUT	= 999	'タイムアウトエラー
Const P_CON_STATUS_ERROR_SYNC		= 9999	'同期通信エラー

Const P_CON_ERR_TENPO_MULTISELECT = "複数店舗選択の場合は、ﾌｧｲﾙ出力形式が固定長での出力ができません。1店舗のみ選択しなおしてください。"
Const P_CON_MSG_SHORI_TAISHO_NASHI = "処理対象の店舗がありません。"

%>

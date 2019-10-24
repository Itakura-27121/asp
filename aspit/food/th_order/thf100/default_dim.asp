<!-- default_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : default_const.asp、default_vbs.aspより処理を移植
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************

'■■■default_const.aspより
'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True
'  デバッグ情報コレクション
Dim apDebugInformation

'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim apintFcMode

'【タイトル】
Dim apstrTitle

'【サブタイトル】
Dim apstrSubTitle



'■■■default_vbs.aspより
'エラーコード
Dim apintDefault_ErrCd
    apintDefault_ErrCd = G_CON_RESULT_CODE_SUCCESSFUL

'処理モード
Dim apintDefault_ShoriMode
    apintDefault_ShoriMode    = P_CON_SHORI_MODE_MEISAI


'■変数宣言(セレクト・レイヤ向け)
Dim apstrKitenDay                               '基点日
Dim apintKessanDay                              '決算日
Dim apintGatsudoFlg                             '月度ﾌﾗｸﾞ
Dim apstrGatsudo                                '月度
Dim apstrEndDay                                 '月度終了日


'■画面遷移引継ぎ用変数（発注状況一覧では使用しない変数）
Dim apintReqHatchuBunruiShubetsu                '発注分類種別(0:店舗、1:業態)
Dim apstrReqHatchuBunruiCD                      '発注分類CD
Dim apintReqZenshuJissekiHyojiKubun             '前週実績表示区分(0:実績未使用 1:実績使用)
Dim apintReqJidoHyojiKubun                      '自動表示区分(0:非表示、1:表示)
Dim apintReqHyojijun                            '表示順
Dim apintReqHyojiKensakuKomokuHatchuBunrui      '表示検索項目_発注分類(0:検索後非表示 1:検索後表示)
Dim apintReqHyojiKensakuKomokuShiiresaki        '表示検索項目_仕入先(0:検索後非表示 1:検索後表示)
Dim apintReqHyojiKensakuKomokuHaisoPattern      '表示検索項目_配送パターン(0:検索後非表示 1:検索後表示)
Dim apintReqHyojiKensakuKomokuShokuzaiDaibunrui '表示検索項目_食材大分類(0:検索後非表示 1:検索後表示)
Dim apintReqHyojiKensakuKomokuShokuzaiChubunrui '表示検索項目_食材中分類(0:検索後非表示 1:検索後表示)
Dim apintReqHyojiKensakuKomokuShokuzaiCD        '表示検索項目_食材コード(0:検索後非表示 1:検索後表示)
Dim apintReqHyojiKensakuKomokuShokuzaiMeisho    '表示検索項目_食材名称(0:検索後非表示 1:検索後表示)
Dim apintReqShiteiKamokuCD                      '指定科目CD
Dim apstrReqShiteiKamokuMeisho                  '指定科目名称（※画面には表示するが動作には影響しない）



'■検索画面用変数
Dim apstrReqHatchuSoteibi                       '発注想定日
Dim apintReqTenpoCd                             '店舗CD
Dim apstrReqTenpoMeisho                         '店舗名称
Dim apintReqBumonCd                             '部門CD
Dim apintReqBumonCdChangedFlg                   '部門CD変更フラグ
Dim apintReqZenBumonFlag                        '全部門フラグ(0:通常、1:全部門)
Dim apblnBumonIsEditable                        '部門選択可否(True:<select>、False:ラベル)

'・表示制御関連
Dim aplngInitialSearchMode                      '明細初期表示モード
'・表示制御関連(True：表示、False：非表示)
Dim apblnShowCmdOrderConditionSetting           '発注条件設定ボタンの表示可否
Dim apblnShowHacchuShiiresakiGroup              '仕入先グループセレクトの表示可否
Dim apblnShowTuikaHaisouDesc                    '追加配送関連項目画面説明の表示可否

'・発注日関連
Dim apstrHachubiChangeTime                      '発注日切替時刻（※[M_ｺﾝﾄﾛｰﾙ]に定義してある"04:00"）
Dim apstrHachubi                                '発注日





'■Ajax処理用変数
Dim apstrSourceId                       'イベント起動元ID
Dim apstrBaseDay                        '基点日
Dim aplngShiiresakiType                 '0:選択無し or 1:仕入先 or 2:配送部門
Dim aplngShiiresakiGroupCd              '仕入先グループCD
Dim apstrReqShiiresakiCD                '仕入先CD
Dim apstrReqHaisoBumonCD                '配送部門CD
Dim apstrReqHaisoPatternCD              '配送パターンCD
Dim apstrReqWorkCreateDateTime_THF100   '発注状況一覧ワーク作成日時


'・明細データ表示用項目
Dim aplngDisplayCount               '表示件数
Dim aplngRcdNumber                  'レコード位置
Dim aplngPageHoukou                 'ページ方向（0:初回、1:次ページ処理、その他:前ページ処理）
Dim apintRcdCount                   '明細データレコード数
Dim aparrMeisaiData()               '明細データ
Dim apintMeisai_SqlResult           '明細検索結果コード



'・comment_ajax.aspで利用
Dim apstrReqBumonMeisho                         '部門名称



'■一時的な変数
Dim apstrNowDate        '現在日時
Dim apstrShiiresaki     '仕入先名セレクトの値（１桁目について、"0":選択無し、"1":仕入先、"2":配送部門）
Dim apObjVbs_Order      '【発注関連共通関数用】
Dim apRequestDataMap    'パラメータリスト取得用
Dim apPageMoveUtil      '画面遷移用


%>

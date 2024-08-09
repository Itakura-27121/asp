<!-- default_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************

'【デバッグモードフラグ】※food/common/const.aspで定義
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
agblnDebugMode = False
'agblnDebugMode = True
'  デバッグ情報コレクション
Dim apDebugInformation

'【ログ出力用名称】※food/common/const.aspで定義
'Ajax呼出時は適切に受け渡すこと
'Dim agstrLogName

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim aplngFcMode

'【配送部門ﾌﾗｸﾞ】※ログイン店舗が配送部門か否か（店舗ログイン時のみ使用）
Dim apblnIsHaisouBumon

'【タイトル】
Dim apstrTitle

'【サブタイトル】
Dim apstrSubTitle

'【結果コード】
Dim aplngResultCode
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL

'【処理モード】
Dim aplngDefault_ShoriMode
    aplngDefault_ShoriMode = P_CON_SHORI_MODE_KENSAKU

'【セレクト・レイヤ向け】
Dim apstrKitenDay               '基点日
Dim aplngKessanDay              '決算日
Dim aplngGatsudoFlg             '月度ﾌﾗｸﾞ
Dim apstrGatsudo                '月度
Dim apstrEndDay                 '月度終了日


'【検索画面用】
Dim aplngDisplayCount                           '表示件数
Dim aplngKouteihyoSearchTarget                  '調理工程表検索対象
Dim aplngNotCreated_TemporarySaveKubun          '未作成_一時保存区分
Dim apblnCreatedStatus_ExistTemp                '作成済み（一時保存データ有）
Dim apblnCreatedStatus_Complete_Open            '作成済み（作成完了[公開中]）
Dim apblnCreatedStatus_Complete_NotOpenLatest   '作成済み（作成完了[最新データ未公開]）
Dim apblnCreatedStatus_Complete_NotOpen         '作成済み（作成完了[未公開]）
Dim apblnCreatedStatus_StopOpening              '作成済み（公開停止）
Dim aplngKouteihyoLayoutCode                    '調理工程表レイアウトCD
Dim apdateLatestUpdateDateFrom                  '最終更新日（最終公開日）From
Dim apdateLatestUpdateDateTo          	        '最終更新日（最終公開日）To
Dim aplngChouriKouteiKubun                      '調理工程区分(1:半製品食材、2:業態メニュー、3:店舗メニュー)　※ 検索条件部では「検索対象」
Dim aplngZeihyojiKubun                          '税表示区分

'明細部の表示制御用
Dim apblnIsDisplay_CreateStatus         '作成ステータス表示ﾌﾗｸﾞ
Dim apblnIsDisplay_OpenTCF090Buttons    '各操作ボタン（tcf090起動ボタン）表示ﾌﾗｸﾞ
Dim apblnIsDisplay_KoukaiStatus         '公開ステータス表示ﾌﾗｸﾞ
Dim apblnIsDisplay_KoukaiSetteiButtons  '公開設定ボタン表示ﾌﾗｸﾞ
Dim apblnIsDisplay_OpenTCR120Button     '工程表出力ボタン表示ﾌﾗｸﾞ
Dim apblnIsDisplay_OpenTCF100Button     '変更履歴ボタン表示ﾌﾗｸﾞ
Dim apblnIsDisplay_UpdateDatetime       '調理工程表更新日時表示ﾌﾗｸﾞ
Dim apblnIsDisplay_LatestKoukaiDatetime '最終公開日時時表示ﾌﾗｸﾞ
Dim apblnIsDisplay_MenuNewOldKubun      '新区分表示ﾌﾗｸﾞ
Dim apblnIsDisplay_StartDate        	'メニュー/半製品開始日表示ﾌﾗｸﾞ
Dim apblnIsDisplay_SelectedLayout       '選択レイアウト表示ﾌﾗｸﾞ

Dim apstrSelGyotai                      '選択業態CD（複数選択有、カンマ区切り）
Dim apstrSelTenpo                       '選択店舗INDEX（複数選択有、カンマ区切り）
Dim apstrSelMenuGroup                   '選択メニューグループCD（複数選択有、カンマ区切り）
Dim apstrSelMenuBumon                   '選択メニュー部門CD（複数選択有、カンマ区切り）
Dim apstrSelMenuBunrui1                 '選択メニュー分類1CD（複数選択有、カンマ区切り）
Dim apstrSelMenuBunrui2                 '選択メニュー分類2CD（複数選択有、カンマ区切り）
Dim apstrSelDaiChuBunrui                '選択食材大中分類CD（複数選択有、カンマ区切り）

Dim aplngMenuCodeShiteiMethod           'メニューコード(指定条件)
Dim apstrMenuCodeFrom                   'メニューコード（From）
Dim apstrMenuCodeTo                     'メニューコード（To）
Dim apstrMenuCode                       'メニューコード（複数指定）
Dim apstrMenuName                       'メニュー名称

Dim aplngHanseihinCodeShiteiMethod      '半製品コード(指定条件)
Dim apstrHanseihinCodeFrom              '半製品コード（From）
Dim apstrHanseihinCodeTo                '半製品コード（To）
Dim apstrHanseihinCode                  '半製品コード（複数指定）
Dim apstrHanseihinName                  '半製品名称

Dim apdateKijunDate                     '基準日
Dim apblnNowUsing                       '取扱中
Dim apblnBeforeUsing                    '取扱前　
Dim apblnEndUsing                       '終了

Dim apstrKigyoShokuzaiCode              '食材コード（レイヤー指定）
Dim aplngShokuzaiCodeShiteiMethod       '食材コード(指定条件)
Dim apstrShokuzaiCodeFrom               '食材コード（From）
Dim apstrShokuzaiCodeTo                 '食材コード（To）
Dim apstrShokuzaiCode                   '食材コード（複数指定）
Dim apstrShokuzaiName                   '食材名称



Dim apstrSearchKeyWord                  '検索ワード
Dim aplngKeyWordSearchMethod            'キーワード検索方法（0:AND検索 1:OR検索）

Dim aplngPageHoukou             'ページ切り替え用
Dim aplngRcdNumber              'レコード番号
Dim apstrWorkCreateDate         'ワーク作成日時
Dim apstrUpdateDate             '更新日付
Dim aplngDataCount              'データ件数
Dim apLayoutListDBResult        'レイアウトリストのDBResult
Dim apMeisaiDBResult            '明細表示用のDBResult
Dim apLayerMeisaiDBResult       '明細表示（レイヤー）用のDBResult
Dim aplngCurrentPage            '現在ページ
Dim apstrSourceId               'イベント起動元ID
Dim apRequestDataMap
Dim apPageMoveUtil
Dim aplngPageMove

'店舗ログイン時のみ使用
Dim apblnReferGyotaiMenuFlg     '業態メニュー参照ﾌﾗｸﾞ
Dim aplngReferGyotaiCode        '参照業態CD(店舗が所属する業態CD)

'帳票出力処理前データチェック用
Dim apstrTCR120ButtonName       '帳票出力時のボタン名
Dim apstrTCR120KouteihyoIdList  '調理工程表出力対象の調理工程表ID（複数選択有、カンマ区切り）
Dim aplngTCR120KouteihyoIdCount '調理工程表出力対象件数

'公開処理用
Dim aplngKoukaiButtonKubun      '公開ボタンの区分
Dim apstrTCP130ShoriId          'バッチ起動時の処理ID
Dim apstrTCP130KouteihyoIdList  'バッチ処理対象の調理工程表ID（複数選択有、カンマ区切り）
Dim aplngTCP130KouteihyoIdCount 'バッチ処理処理対象件数

'レイアウト変更レイヤ用
Dim apstrChouriKouteihyoId      '調理工程表ID(0：新規作成と判断)
Dim aplngGyotaiCd               '業態CD
Dim apstrGyotaiName             '業態名称
Dim aplngTenpoCd                '店舗CD
Dim apstrTenpoName              '店舗名称
Dim aplngNewOldKubun            '新旧区分(0：現、2：新)



%>

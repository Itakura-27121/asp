<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************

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

'【タイトル】
Dim apstrTitle

'【サブタイトル】
Dim apstrSubTitle

'【エラーコード】
Dim aplngErrorCode
    aplngErrorCode = G_CON_RESULT_CODE_SUCCESSFUL

'【処理モード】
Dim aplngDefault_ShoriMode
    aplngDefault_ShoriMode = P_CON_SHORI_MODE_KENSAKU

'【セレクト・レイヤ向け】
Dim apstrKitenDay                   '基点日
Dim aplngKessanDay                  '決算日
Dim aplngGatsudoFlg                 '月度ﾌﾗｸﾞ
Dim apstrGatsudo                    '月度
Dim apstrEndDay                     '月度終了日
Dim apstrDefDate			        '初期表示日付
Dim aplngKessanMonth                '決算月
Dim aplngNendoFlg                   '年度ﾌﾗｸﾞ

'【検索画面用】
Dim aplngDisplayCount               '表示件数
Dim aplngResultCode                 '結果コード
Dim apstrWorkCreateDate             'ワーク作成日時
Dim apstrUpdateDate                 '更新日付
Dim aplngDataCount                  'データ件数
Dim apMeisaiDBResult                '明細表示用のDBResult
Dim aplngCurrentPage                '現在ページ
Dim apstrSourceId                   'イベント起動元ID
Dim apRequestDataMap
Dim apPageMoveUtil

'【マスタ情報】
Dim apintBunseki			        '分析時間
Dim apstrMinTime			        '営業開始時間
Dim apstrMaxTime			        '営業終了時間
Dim apstrPrevTime			        '出力時間区分

'【検索条件】
Dim apintJyoken					    '検索条件(年度/月度/日)
Dim apintKikan                      '検索条件(単日/範囲)
Dim apstrFromYear			        '対象期間(FROM)年(日度)
Dim apstrFromMonth			        '対象期間(FROM)月(日度)
Dim apstrFromDay			        '対象期間(FROM)日(日度)
Dim apstrToYear				        '対象期間(TO)年(日度)
Dim apstrToMonth			        '対象期間(TO)月(日度)
Dim apstrToDay				        '対象期間(TO)日(日度)
Dim apstrFromGetuY			        '対象期間(FROM)月(月度)
Dim apstrFromGetuM			        '対象期間(FROM)日(月度)
Dim apstrToGetuY			        '対象期間(TO)月(月度)
Dim apstrToGetuM			        '対象期間(TO)日(月度)
Dim apstrFromNenY			        '対象期間(FROM)年(年度)
Dim apstrToNenY				        '対象期間(TO)年(年度)
Dim apstrFromHour			        '時間指定(FROM)時間
Dim apstrFromMin			        '時間指定(FROM)分
Dim apstrToHour				        '時間指定(TO)時間
Dim apstrToMin				        '時間指定(TO)分
Dim apstrSortChiku			        '出力内容(地区)
Dim apstrSortGyotai			        '出力内容(業態)
Dim apintShuturyoku			        '出力内容(店舗)
Dim apstrChikuInit			        '地区名称(ﾘｽﾄ)
Dim apstrGyotaiInit			        '業態名称(ﾘｽﾄ)
Dim apstrTenpoInit			        '店舗名称(ﾘｽﾄ)

'表示最小年
Dim apstrMinFromYear                '日指定時

'表示最大年
Dim apstrMaxFromYear                '日指定時

Dim aplngKigyoCD                    '企業セレクトの企業CD
Dim apKigyoShuuseiMstDBResult       '企業修正マスタのDBResult
Dim apTaishouKigyoDBResult          '対象企業のDBResult
Dim apKyakusouMstDBResult           '客層マスタのDBResult
Dim apSelTenpoDataDBResult          '明細の店舗セレクトボックスのDBResult
Dim aplngSelKigyoCD                 '明細の店舗セレクトボックスの企業CD
Dim aplngSelTenpoCD                 '明細の店舗セレクトボックスの店舗CD
Dim apSelJouiDataDBResult           '明細の上位セレクトボックスのDBResult
Dim aplngSelJouiCD                  '明細の上位セレクトボックスの上位CD

Dim aplngShiteiTani                 '対象期間の指定単位
Dim aplngShiteiHani                 '対象期間の指定範囲
Dim aplngShuturyokuPattern          '出力パターン
Dim aplngShuturyokuJun              '出力順
Dim aplngShuturyokuKbn              '出力区分
Dim aplngShuturyokuNaiyou           '出力内容
Dim aplngShuturyokuTaniKyakusuu     '組数・客数出力単位
Dim aplngShuturyokuTaniKingaku      '金額出力単位
Dim apstrSelJikantai                'セレクトボックスの時間帯
Dim aplngJikantaiKigyoCD            'セレクトボックスの時間帯の企業CD
Dim aplngJikantaiGyotaiCD           'セレクトボックスの時間帯の業態CD
Dim aplngJikantaiShuturyokujun      'セレクトボックスの時間帯の出力順
Dim apstrSelFromHour			    'セレクトボックスの(FROM)時間
Dim apstrSelFromMin			        'セレクトボックスの(FROM)分
Dim apstrSelToHour				    'セレクトボックスの(TO)時間
Dim apstrSelToMin				    'セレクトボックスの(TO)分
Dim aplngSelKyakusou                'セレクトボックスの客層
Dim aplngSelKoumoku                 'セレクトボックスの項目
Dim apstrTaishoubiFrom              '対象日(FROM)
Dim apstrTaishoubiTo                '対象日(TO)
Dim apstrTaishoubi                  '対象日(表示用)
Dim apstrYearF                      '対象期間(FROM)年
Dim apstrMonthF                     '対象期間(FROM)月
Dim apstrDayF                       '対象期間(FROM)日
Dim apstrYearT                      '対象期間(TO)年
Dim apstrMonthT                     '対象期間(TO)月
Dim apstrDayT                       '対象期間(TO)日

Dim apReferLimitNendoGatsudo        '参照年度・参照月度
Dim apReferLimitDate                '参照日
Dim apstrWorkCreateDate_LimitDate   '参照期間のワーク作成日時
Dim aplngKigyoSelector              '選択企業CD
Dim apstrChikuSelectorCsv           '選択地区CDリストCSV
Dim apstrGyotaiSelectorCsv          '選択業態CDリストCSV
Dim apstrTenpoSelectorCsv           '選択店舗CDリストCSV
Dim aplngSelMeisaiCnt               '明細セレクトのカウント
Dim apblnSougoukeiShuturyoku        '総合計出力フラグ(True:出力する,False:出力しない)
Dim aplngCheckMst                   '相違ありのマスタを判断
Dim apstrSanshoNendo                '参照年度
Dim apstrSanshoGatudo               '参照月度
Dim apstrSanshoDay                  '参照日付
Dim apstrSanshoSysDate              '参照年度と比較するためのSYS年度
Dim apstrSanshoDisp                 '参照情報
Dim apintResult                     '処理結果
Dim apblnSanshoChkFlg               '参照期間チェックフラグ(True:チェックする,False:チェックしない)
Dim apblnCategoryLayoutFlg          'カテゴリ別のレイアウトフラグ(True:24時間レイアウト,False:16時間レイアウト)

'【帳票出力用】
Dim bHeaderAdded                    'SendHTMLHeader内で使用するグローバル変数（※変数名固定）
Dim apstrPdfType                    '"tarc10_1":縦帳票(時間帯別・時間別・客層別)、"tarc10_2":横帳票(カテゴリ別:24時間レイアウト)、"tarc10_3":横帳票(カテゴリ別:16時間レイアウト)
Dim apstrPdfName                    'PDFファイル名
%>

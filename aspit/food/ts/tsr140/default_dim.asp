<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'*              : Rev 23.4.12  V2A9-453 納品明細書の保持期間の延長対応（s-1207） by 吉田
'*              : Rev 24.10.31 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 山下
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
Dim apstrKitenDay               '基点日
Dim aplngKessanDay              '決算日
Dim aplngGatsudoFlg             '月度ﾌﾗｸﾞ
Dim apstrGatsudo                '月度
Dim apstrEndDay                 '月度終了日


'【検索画面用】
Dim apstrDenpyoBangouFrom           '伝票番号(From)
Dim apstrDenpyoBangouTo             '伝票番号(To)
Dim apstrDenpyoBangou               '伝票番号(複数)
Dim aplngCodeMethod                 '伝票番号(指定条件)
Dim aplngShiirebiSearchMode         '仕入日検索モード【1：売上日が軽減税率開始より前 2：売上日が軽減税率開始以降 3：売上日が軽減税率開始日を跨ぐ】
Dim apdateSeisanShiireFrom          '精算仕入日(From)
Dim apdateSeisanShiireTo            '精算仕入日(To)
Dim aplngDisplayCount               '表示件数
Dim apDenpyoKubun                   '伝票区分
Dim aplngTenpo                      '店舗インデックス
Dim apstrTenpoName                  '店舗名
Dim aplngShiiresaki                 '仕入先
Dim apstrShiiresakiName             '仕入先名
Dim apMeishoShubetu                 '仕入先名称種別
Dim aplngDenpyoBangou               '伝票番号
Dim apDenpyoHakkou                  '伝票発行
Dim apstrShiireKingakuFrom          '仕入先額(From)
Dim apstrShiireKingakuTo            '仕入先額(To)
Dim apblnIsError                    'エラー区分
Dim aplngResultCode                 '結果コード
Dim apstrWorkCreateDate             'ワーク作成日時
Dim aplngDataCount                  'データ件数
Dim aplngTmpCount                   '店舗カウント
Dim apMeisaiDBResult                '明細表示用のDBResult
Dim aplngCurrentPage                '現在ページ
Dim aplngPageHoukou                 'ページ方向
Dim xstrDispDenpyoNo                '画面に表示されている伝票番号(カンマ区切り)
Dim aplngRcdNumber                  '行番号
Dim apstrSelectFlgList              '選択ﾌﾗｸﾞ=1のリスト
Dim apstrNotSelectFlgList           '選択ﾌﾗｸﾞ=0のリスト
Dim apstrSelectTableKubunList       '選択ﾌﾗｸﾞ=1のテーブル区分リスト
Dim apstrNotSelectTableKubunList    '選択ﾌﾗｸﾞ=0のテーブル区分リスト
Dim apstrSourceId                   'イベント起動元ID
Dim apRequestDataMap                'データマップ
Dim apPageMoveUtil
Dim aplngPageMove
Dim aplngSelectFlgCount         'すべての選択ﾌﾗｸﾞのカウント
Dim aplngCurrentCount           '現在のページの選択ﾌﾗｸﾞのカウント
Dim apSelectDataCount           '選択データ出力押下時の選択ﾌﾗｸﾞのカウント
Dim aphid1DenpyoHyoji           '1伝票表示するボタンのﾌﾗｸﾞ
Dim apstrReducedTaxStartDate    '軽減税率開始日
Dim apstrIsDensiChoboNouhin     '電子帳簿利用区分_納品明細書(0:利用しない 1:利用する)
Dim apPdfOutputLoopFrom         '帳票発行時ループ回数From
Dim apPdfOutputLoopTo           '帳票発行時ループ回数To
Dim aplngOutputMethod               '出力形式
Dim aplngOutputCondition_Subjects   '表示条件:科目計
Dim aplngOutputCondition_Total      '表示条件:総計
Dim aplngAhead                      '控え出力方法
Dim aplngOutputTarget_Report        '出力対象:納品明細書
Dim aplngOutputTarget_Ahead         '出力対象:納品明細書(控)
Dim aplngPushSelectAll              '全選択ボタン押下ﾌﾗｸﾞ
Dim aplngIsSelectAll                '1:全選択, 0:全選択解除
Dim aplngLimitMinYear               '参照期間年度(yyyy)
Dim apstrLimitDate                  '参照期間の開始日付(yyyy/MM/dd)
Dim apstrLimitDateMessage           '参照期間メッセージ
Dim apstrProgramKey                 'プログラム識別キー

'【帳票出力用】
Dim bHeaderAdded                   'SendHTMLHeader内で使用するグローバル変数（※変数名固定）
Dim apstrPdfType                   '"sample_1":縦の帳票、"sample_2":横の帳票
Dim apstrPdfName(2)                'PDFファイル名

'【登録伝票数確認用】
Dim aplngInsertCount               'SVS_納品明細書・SVS_納品明細書kへの登録伝票数

%>

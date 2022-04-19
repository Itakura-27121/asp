<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はconst.asp
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'*              : Rev 22.4.18 No.362 営業コメント入力設定マスタ明細増対応（help-7651） by 川上
'************************************************************************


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

'【エラーコード】
Dim apintErrorCode
    apintErrorCode = G_CON_RESULT_CODE_SUCCESSFUL

'【処理モード】
Dim apintDefault_ShoriMode
    apintDefault_ShoriMode = P_CON_SHORI_MODE_DEFAULT

'【セレクト・レイヤ向け】
Dim apstrKitenDay               '基点日
Dim apintKessanDay              '決算日
Dim apintGatsudoFlg             '月度ﾌﾗｸﾞ
Dim apstrGatsudo                '月度
Dim apstrEndDay                 '月度終了日


'【検索画面用】
Dim apstrPrototypeCodeFrom      'コード(From)
Dim apstrPrototypeCodeTo        'コード(To)
Dim apstrPrototypeCode          'コード(複数)
Dim apintPrototypeCodeMethod    'コード(指定条件)
Dim apstrPrototypeName          '名称
Dim aplngPrototypeAmount        '数量
Dim apdateUpdateDateFrom        '更新日付(From)
Dim apdateUpdateDateTo          '更新日付(To)
Dim apdateRangeDateFrom         '日付範囲(From)
Dim apdateRangeDateTo           '日付範囲(To)
Dim apintRangeDateDays          '日付範囲(日数)
Dim apintDisplayCount           '表示件数
Dim apblnIsError                'エラー区分
Dim apintResultCode             '結果コード
Dim apstrWorkCreateDate         'ワーク作成日時
Dim apstrUpdateDate             '更新日付
Dim aplngDataCount              'データ件数
Dim aplngRecordCnt              '表示レコード件数
Dim aparrRecordTbl()            '表示レコード配列
Dim apintCurrentPage            '現在ページ
Dim apstrSourceId               'イベント起動元ID
Dim apRequestDataMap
Dim apPageMoveUtil
Dim apintPageMove

Dim apintSetupRadio             '検索時の設定済みラジオボタン
Dim apbolCheckKigyoKyotsu       '検索時の企業共通チェックボックス
Dim apbolCheckGyotaiKyotsu      '検索時の業態共通チェックボックス
Dim apbolCheckTenpoKobetsu      '検索時の店舗個別チェックボックス
Dim apstrSelectedGyotai         '検索時の業態選択対象（文字列）
Dim apstrSelectedTenpo          '検索時の店舗選択対象（文字列、,区切りで来る）
Dim apstrSelectedGyotaiName     '検索時の業態選択対象名（文字列）
Dim apstrSelectedTenpoName      '検索時の店舗選択対象名（文字列、,区切りで来る）

Dim apdateDisplayDateFrom() 
ReDim apdateDisplayDateFrom(P_CON_MAX_AT_PATTERN) 
Dim apdateDisplayDateTo() 
ReDim apdateDisplayDateTo(P_CON_MAX_AT_PATTERN)   

Dim apSelectedGyotai
Dim apSelectedGyotaiName
Dim apSelectedTenpo
Dim apSelectedTenpoName

%>

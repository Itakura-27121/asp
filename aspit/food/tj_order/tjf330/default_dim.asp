<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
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

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim aplngFcMode

'【セレクト・レイヤ向け】
Dim apstrKitenDay               '基点日
Dim aplngKessanDay              '決算日
Dim aplngGatsudoFlg             '月度ﾌﾗｸﾞ
Dim apstrGatsudo                '月度
Dim apstrEndDay                 '月度終了日

'【検索画面用】
Dim apstrPrototypeCodeFrom      'コード(From)
Dim apstrPrototypeCodeTo        'コード(To)
Dim apstrPrototypeCode          'コード(複数)
Dim aplngPrototypeCodeMethod    'コード(指定条件)
Dim apstrPrototypeName          '名称
Dim aplngPrototypeAmount        '数量
Dim apdateUpdateDateFrom        '更新日付(From)
Dim apdateUpdateDateTo          '更新日付(To)
Dim apdateRangeDateFrom         '日付範囲(From)
Dim apdateRangeDateTo           '日付範囲(To)
Dim aplngRangeDateDays          '日付範囲(日数)
Dim aplngDisplayCount           '表示件数
Dim apblnIsError                'エラー区分
Dim aplngResultCode             '結果コード
Dim apstrWorkCreateDate         'ワーク作成日時
Dim apstrWorkCreateDate_M       'ワーク作成日時
Dim apstrWorkCreateDate_S       'ワーク作成日時
Dim apstrUpdateDate             '更新日付
Dim aplngDataCount              'データ件数
Dim apMeisaiDBResult            '明細表示用のDBResult
Dim aplngCurrentPage            '現在ページ
Dim apstrSourceId               'イベント起動元ID
Dim apRequestDataMap
Dim apPageMoveUtil
Dim aplngPageMove

Dim apstrKigyoCode                  '企業CD
Dim apstrKigyoName                  '企業名

Dim apstrShiiresakiCode             '仕入先CD
Dim apstrShiiresakiName             '仕入先名称

Dim aplngEntryType                  'コード(指定条件)
Dim aplngIraiDayShitei              '依頼日日付指定
Dim aplngKaitouKigenShitei          '見積回答期限指定
Dim aplngTargetShitei               '対象指定
    
Dim apdateIraiDayDateFrom           '依頼日(From)
Dim apdateIraiDayDateTo             '依頼日(To)
Dim apdateKaitouKigenDateFrom       '見積回答期限(From)
Dim apdateKaitouKigenDateTo         '見積回答期限(To)
Dim apblnTankaEndDayAllUpdate       '単価終了日一括置換(チェックボックス)

Dim apstrKigyoShokuzaiCodeFrom      '企業食材コード(From)
Dim apstrKigyoShokuzaiCodeTo        '企業食材コード(To)
Dim apstrKigyoShokuzaiCode          '企業食材コード(複数)
Dim aplngKigyoShokuzaiCodeMethod    '企業食材コード(指定条件)
Dim apstrKigyoShokuzaiName          '企業食材名称

Dim aplngAllSelectOrCansel          '0:変化なし 1:全選択 2:全選択解除

Dim aplngRecordNum                  '明細件数
Dim apblnShokuzaiCd_DuplicateFlg    '食材コード重複用フラグ
Dim apstrMessage_ShokuzaiCd_Duplicate  '食材コード重複用ﾒｯｾｰｼﾞ
Dim apblnFutureDate_ConfigFlg       '未来日設定済み確認用フラグ
Dim apstrMessage_FutureDate_Config  '未来日設定済み確認用ﾒｯｾｰｼﾞ
Dim apblnPastDate_CheckFlg          '過去日確認用フラグ
Dim apstrMessage_PastDate_Check     '過去日確認用ﾒｯｾｰｼﾞ

Dim aplngKaitouKubunCode            '回答区分CD
Dim apstrShiiresakiComment          '仕入先コメント
Dim apstrKigyoComment               '企業コメント
Dim aplngPushButtonKubun            '押下ボタン区分


Dim apMTourokuMitsumoriIraiKaitouhtml   '回答区分セレクトボックスhtml


%>

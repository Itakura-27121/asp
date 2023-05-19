<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 23.4.24  V2A9-488トーホー様買掛システム（1次フェーズ) by 徳永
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
    apintDefault_ShoriMode = P_CON_SHORI_MODE_KENSAKU

'【セレクト・レイヤ向け】
Dim apstrKitenDay               '基点日
Dim apintKessanDay              '決算日
Dim apintGatsudoFlg             '月度ﾌﾗｸﾞ
Dim apstrGatsudo                '月度
Dim apstrEndDay                 '月度終了日

Dim apblnExist_UriageKihon      '売上基本マスタ

'【検索画面用】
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
Dim apintJushinNaiyoCnt			'受信内容数
Dim aparrJushinNaiyoTbl()		'受信内容リスト
Dim aplngMailAddressID			'メールアドレスID
Dim apstrMailAddress			'メールアドレス
Dim aplngCurrentMailAddressId
Dim apstrSelJushinNaiyo			'受信内容 (ﾁｪｯｸﾘｽﾄ)
Dim aparrSelJushinNaiyoTbl		'受信内容 (ﾁｪｯｸﾘｽﾄ)
Dim apintMailConfigCnt			'ﾒｰﾙｱﾄﾞﾚｽ設定数
Dim aparrMailConfigTbl()		'ﾒｰﾙｱﾄﾞﾚｽ設定ﾘｽﾄ
Dim apintSelEigyoshoCd
Dim aplngSelKigyoCd
Dim aparrSelKigyoCdTbl
Dim aplngSelShiiresakiCd
Dim apstrJushinConfigName		'受信設定名称
Dim apintMailAddressUpdateKbn	'ﾒｰﾙｱﾄﾞﾚｽ更新区分 (0:新規 1:修正 2:削除 3:複写登録)
Dim apintMailConfigUpdateKbn	'ﾒｰﾙ受信設定更新区分 (0:新規 1:修正 2:削除)
Dim apblnSendMailFlg			'空メール送信フラグ
Dim aplngShiiresakiCd			'仕入先CD
Dim apintEigyoshoCd				'営業所CD
Dim apstrEigyoshoName			'営業所名
Dim aplngKigyoCd				'企業CD
Dim apstrKigyoName				'企業名
Dim apintTenpoCd				'店舗CD
Dim apstrTenpoName				'店舗名
Dim	apintShokuzaiMeisaiDispKbn	'食材明細表示区分
Dim apintJuchuMeisaiDispKbn		'受注明細表示区分
Dim apintSendingKbn				'送信区分
Dim apstrSendingTime			'送信時刻
Dim apintGyomuNaiyo				'業務内容
Dim apintSelectKbn				'選択区分 (1:営業所 2:店舗)
Dim apstrSendingTimeKbnCSV
Dim apstrSelKigyoName			'選択企業名称
Dim apstrSelEigyoshoName		'選択営業所名称
Dim apstrSelShiiresakiName		'選択仕入先名称
Dim	apstrSelJushinNaiyoName		'選択受信内容名称
Dim apstrShiiresakiName
Dim apintTohoNewFlg             '企業マスタ管理パターン「専用（トーホー発注）」フラグ
%>

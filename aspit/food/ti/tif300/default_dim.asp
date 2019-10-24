<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はconst.asp
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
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
Dim apintKessanDay              '決算日
Dim apintGatsudoFlg             '月度ﾌﾗｸﾞ
Dim apstrGatsudo                '月度
Dim apstrEndDay                 '月度終了日


'【検索画面用】
Dim apdateUpdateDateFrom        '更新日付(From)
Dim apdateUpdateDateTo          '更新日付(To)
Dim apintDisplayCount           '表示件数
Dim apblnIsError                'エラー区分

Dim apstrTenpoCdBfr             '店舗CD１（移行元）
Dim apstrTenpoCdAft             '店舗CD２（移行先）
Dim apstrAreaCdBfr              '地域CD１（移行元）
Dim apstrAreaCdAft              '地域CD２（移行先）

Dim apstrInputPassword          'ﾊﾟｽﾜｰﾄﾞ

Dim apintReDisplayKbn           '再表示部分の判断ﾌﾗｸﾞ（ 0:明細初期表示(検索実行時)  1:移行元明細再表示  2:移行先明細再表示 ）

Dim apintPasswordUnMatchedFlg   'ﾊﾟｽﾜｰﾄﾞが一致しなかった場合に立てるﾌﾗｸﾞ
Dim aplngPasswordCnt            'ﾊﾟｽﾜｰﾄﾞcnt
Dim aparrPasswordTbl()          'ﾊﾟｽﾜｰﾄﾞ格納配列

'【検索画面(ajax処理)用】
Dim apintResultCode             '結果コード
Dim apstrWorkCreateDate         'ワーク作成日時
Dim apstrUpdateDate             '更新日付
Dim aplngDataCount_Bfr          'データ件数（移行元）
Dim aplngDataCount_Aft          'データ件数（移行先）
Dim aplngRecordCnt_Bfr          '表示レコード件数（移行元）
Dim aparrRecordTbl_Bfr()        '表示レコード配列（移行元）
Dim aplngRecordCnt_Aft          '表示レコード件数（移行先）
Dim aparrRecordTbl_Aft()        '表示レコード配列（移行先）
Dim apintCurrentPage            '現在ページ
Dim apintRdoAreaSelect          'ラジオボタン選択CODE
Dim apstrSourceId               'イベント起動元ID
Dim apRequestDataMap

'【更新画面(ajax処理)用】
Dim apintLastKokyakuNum         '移行先の顧客CD最終番号
Dim apintKounyuFlg
Dim apintClaimFlg
Dim apintBikouFlg
Dim apintBikou2Flg

%>

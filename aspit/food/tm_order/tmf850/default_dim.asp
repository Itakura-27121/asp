<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はconst.asp
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'*  　　　　    : Rev 16.03.01 No.15_068 配送部門の振替伝票制御 by 江崎
'*  　　　　    : Rev 16.05.09 No.16_009 棚卸入力検索条件(半製品）追加 by 江崎
'*  　　　　    : Rev 16.05.30 No.16_007 ホンダ開発(病院給食) 備考追加 by 佐藤
'*              : Rev 19.9.4 No.19_018  月末棚卸を行う際の未来日チェックに関する改修の件(s-958) by 田中(瑞)
'*              : Rev 22.2.22 No.240  棚卸入力における半製品の評価単価自動更新（s-1100） by 川上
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
    apintDefault_ShoriMode = P_CON_SHORI_MODE_ZAIKO

'【セレクト・レイヤ向け】
Dim apstrKitenDay                               '基点日
Dim apintKessanDay                              '決算日
Dim apintGatsudoFlg                             '月度ﾌﾗｸﾞ
Dim apstrGatsudo                                '月度
Dim apstrEndDay                                 '月度終了日

'【更新画面用】
Dim apstrShimeYear                              '在庫締済み年月(年)
Dim apstrShimeMonth                             '在庫締済み年月(月)
Dim apintchkTargetTankaAraigae                  '単価洗い替え対象
Dim apintTanaorosiSyokuzaiMethod                '棚卸未入力食材の管理方法
Dim apintKeihiKamokuMethod                      '経費科目在庫計上区分
Dim apintTankaCalcUnitMethod                    '単価計算単位
Dim apintTankaCalcKubunMethod                   '単価計算区分(食材)
Dim apintTankaCalcKubunHanSeihinMethod          '単価計算区分(半製品)
Dim apintTankaCalcDetailMethod                  '単価計算詳細（引継期間）
Dim apintTanaorosiImplementUnitMethod           '棚卸実施単位
Dim apintTanaorosiImplementKubunMethod          '棚卸実施区分
Dim apintTanaorosiCalUseKubunMethod             '棚卸カレンダー使用区分
Dim apintTanaorosiEndMonthKubunMethod           '月末棚卸区分
Dim apintchkTanaorosiOnlyEndMonth               '月末のみ実施
Dim apintTanaorosiWeekKubunMethod               '週棚卸区分
Dim apintChkTanaorosiYoubi                      '棚卸曜日指定
Dim apintChkTanaorosiYoubi_1                    '曜日棚卸区分1
Dim apintChkTanaorosiYoubi_2                    '曜日棚卸区分2
Dim apintChkTanaorosiYoubi_3                    '曜日棚卸区分3
Dim apintChkTanaorosiYoubi_4                    '曜日棚卸区分4
Dim apintChkTanaorosiYoubi_5                    '曜日棚卸区分5
Dim apintChkTanaorosiYoubi_6                    '曜日棚卸区分6
Dim apintChkTanaorosiYoubi_7                    '曜日棚卸区分7
Dim apintTanaorosiDispKubunMethod               '棚卸日表示区分
Dim apintTanaorosiDispRecentKubunMethod         '棚卸日表示区分（前日直近/当日直近）
Dim apintChkTanaorosiUseUnit_1                  '棚卸使用単位
Dim apintChkTanaorosiUseUnit_11                 '棚卸使用単位
Dim apintChkTanaorosiUseUnit_2                  '棚卸使用単位
Dim apintChkTanaorosiUseUnit_3                  '棚卸使用単位
Dim apintChkTanaorosiUseUnit_4                  '棚卸使用単位
Dim apintChkJissekiDispKubun_1                  '実績データ表示区分
Dim apintChkJissekiDispKubun_2                  '実績データ表示区分
Dim apintChkJissekiDispKubun_3                  '実績データ表示区分
Dim apintChkJissekiDispKubun_4                  '実績データ表示区分
Dim apintTanaorosiRequiredSyokuzaiMethod        '棚卸入力必須食材条件
Dim apintTanaorosiNumValidChkMethod             '棚卸入力数妥当性ﾁｪｯｸ機能
Dim apintHaisoAutoFurikaeMethod                 '配送部門発注の自動振替機能
Dim apintHaisoFurikaeTenpoControlMethod         '配送部門の振替店舗制御機能
Dim apintHaisoFurikaeShokuzaiControlMethod      '配送部門の振替食材制御機能
Dim apintTenpoHanseihinControl                  '半製品区分制御機能使用ﾌﾗｸﾞ
Dim apintBikoDispMethod                         '備考表示ﾌﾗｸﾞ
Dim apintTanaorosiEndMonthFutureDayPermission   '当月末棚卸未来日許可ﾌﾗｸﾞ


Dim apintDataTransferFlg                        'データ移行済みフラグ(現在設定)
Dim apstrMonthReCalc                            '再計算用月
Dim apstrZaikoZennen                            '検索用前年
Dim apstrZaikoTonen                             '検索用当年
Dim apstrShimeYearSel                           '選択された締年月(年) 
Dim apstrShimeMonthSel                          '選択された締年月(月)
Dim apintTankaCalcDetailMethodMonth             '単価計算詳細(引継期間)月表示用
Dim apintShimeYmJudge                           '締年月表示判定用
Dim apintShimeYIdx                              '締年月表示判定用(年)
Dim apintShimeMIdx                              '締年月表示判定用(月)
Dim apintTanaJudge                              '棚卸実施区分表示判定用
Dim apintTranseferJudge                         '更新MSG表示判定用(現在データ存在確認)
Dim apintBikoJudge                              '備考表示判定用



'【共通用】
Dim apblnIsError                                'エラー区分
Dim apstrSourceId                               'イベント起動元ID
Dim apRequestDataMap
Dim apPageMoveUtil

%>

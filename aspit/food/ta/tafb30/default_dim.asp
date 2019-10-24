<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はconst.asp
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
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


'【検索画面用】
Dim apdateUriageDate            '売上日
Dim apintTenpoCd                '店舗CD
Dim apintTenpoIndex             '店舗表示順
Dim apstrTenpoName              '店舗名
Dim aplngKigyoCd                '企業CD（SVRﾛｸﾞｲﾝ時：0、その他：ﾛｸﾞｲﾝ企業CD）
Dim apblnTenpoSelectDispFlg     '店舗セレクト表示ﾌﾗｸﾞ(True:表示、False:非表示)
Dim apblnMoveTo_UriageNipo      '売上日報入力遷移表示ﾌﾗｸﾞ
Dim apblnMoveTo_UriageTime      '売上時間別入力遷移表示ﾌﾗｸﾞ
Dim apblnMoveTo_UriageMenu      '売上ﾒﾆｭｰ別入力遷移表示ﾌﾗｸﾞ
'【Ajax用】
Dim apstrStartDay_Month           '月次開始日
Dim apstrEndDay_Month             '月次終了日
Dim apstrStartDay_Week            '週次開始日
Dim apstrEndDay_Week              '週次終了日
Dim aparrDispCategory()           '表示カテゴリ
Dim aparrDispCategoryCnt          '表示カテゴリ件数
Dim aparrUriageMeisaiInfo()       '売上明細表示情報
Dim apintUriageMeisaiInfoCnt      '売上明細表示情報表示件数
Dim apintJissekiKomoku_ColNum     '実績項目列数
Dim aparrJissekiItem1Info         '実績項目1表示情報
Dim aparrJissekiItem2Info         '実績項目2表示情報
Dim aparrJissekiItem3Info         '実績項目3表示情報
Dim aparrJissekiItem1Cnt          '実績項目1件数
Dim aparrJissekiItem2Cnt          '実績項目2件数
Dim aparrJissekiItem3Cnt          '実績項目3件数
Dim apintJissekiItem1MaxCnt       '実績項目1項目最大表示位置
Dim apintJissekiItem2MaxCnt       '実績項目2項目最大表示位置
Dim apintJissekiItem3MaxCnt       '実績項目3項目最大表示位置
Dim apblnHonbuCommentFlg          '本部コメント編集判断(True：編集可、False：編集不可)
Dim aparrPortalComment()          'ポータルコメント
Dim aparrUriageComment()          '売上コメント
Dim aparrUriateComment_RowName()  '売上コメント(行名)
Dim apblnUriateCommentExistsFlg   '売上コメント存在ﾌﾗｸﾞ(True:あり、False:なし)
Dim apstrKinyusyaName             '記入者名
Dim apstrUpdateDate               'コメント情報部更新日付
Dim apintGyotaiCd                 '業態CD
Dim apblnUriageInfoInputKengen    '売上情報入力権限(True:あり、False:なし)
Dim apblnCommentInfoInputKengen   'コメント入力権限(True:あり、False:なし)
Dim apblnNipoInputFlg             '日報入力判断ﾌﾗｸﾞ(True:日報入力あり、False:日報入力なし)
Dim aparrKengenKomoku()           '権限項目
Dim apblnCategoryDataFlg          'マスタ内容反映ボタン表示ﾌﾗｸﾞ
Dim apintCategoryHaneiPressedFlg  'マスタ内容反映ボタン押下ﾌﾗｸﾞ
Dim apintUpdate_UriageComment_DayFlg   '日別売上コメント更新ﾌﾗｸﾞ
Dim apintUpdate_UriageComment_WeekFlg  '週別売上コメント更新ﾌﾗｸﾞ
Dim apintUpdate_UriageComment_MonthFlg '月別売上コメント更新ﾌﾗｸﾞ
Dim apintUpdate_UriageMeisaiFlg        '売上コメント更新ﾌﾗｸﾞ
Dim apblnHeitenTenpoFlg                '閉店店舗ﾌﾗｸﾞ(True:閉店)
'▼回答コメントレイヤ用
Dim apblnExistKaitoCommentJokyo   '回答ｺﾒﾝﾄ状況存在
Dim aplngKaitoshaCount            '回答者数
Dim apstrCommentInfo_Comment      '回答レイヤコメント
Dim apstrKaitoshaKoumokuName      '回答/確認設定名
Dim apintKaitoshaYouKaitoNum      '要回答項目ID
Dim apintKaitoshaYouKakuninNum    '要確認項目ID
Dim apintKaitoshaKakuninHuyoNum   '確認不要項目ID
Dim apstrKaitoshaYouKaitoName     '要回答名
Dim apstrKaitoshaYouKakuninName   '要確認名
Dim apstrKaitoshaKakuninHuyoName  '確認不要名
Dim apintUpdateMode               '更新方法(0:マスタ内容更新、1:表示内容更新)
'▼売上実績事前取得
Dim apintRoundKbn                 '丸め区分
Dim aparrJissekiJizenItem()       '事前取得項目格納配列
ReDim aparrJissekiJizenItem(P_CON_SYUKEI_MAX, P_CON_KOMOKU_MAX)

'▼売上コメントレイヤ用
Dim apintColKbn                   '列区分
Dim apintRowKbn                   '行区分
Dim apstrUriageCommentText        '売上レイヤコメント
'▼コメント情報部関係変数
Dim aparrCommentInfo()            'コメント権限格納配列
Dim aparrCommentInfoCnt           'コメント権限人数
Dim apintCommentInfoInsert()      'コメント状況登録
Dim apintCommentInfoInsertCnt     'コメント状況登録件数
Dim apintCommentInfoFormerInsertCnt 'コメント登録する前の件数
Dim apintCommentInfo_Hoko         '回答方向
Dim aplngCommentInfo_NipoKigyoCD  '日報入力者企業CD
Dim apstrCommentInfo_NipoUserId   '日報入力者ﾕｰｻﾞID
Dim aplngCommentInfo_KaitoKigyoCD '回答者企業CD
Dim apstrCommentInfo_KaitoUserId  '回答者ﾕｰｻﾞID
Dim apstrCommentInfo_TourokuDate  '登録日付
Dim apintJotaiShiborikomi         '状態絞り込み
Dim apstrYokyusya_Name            '要求者名
Dim apstrYokyusya_ID              '要求者ﾕｰｻﾞID
Dim aplngYokyusya_KigyoCD         '要求者企業CD
Dim apstrYokyu_Kaitosya_ID        '回答者ﾕｰｻﾞID
Dim aplngYokyu_Kaitosya_KigyoCD   '回答者企業CD
Dim apblnRequestFlg               '要求者ﾌﾗｸﾞ
Dim apblnAcceptRequestFlg         '要求を受けているかどうかのﾌﾗｸﾞ
Dim apintCommentInsertUpdateFlg   'コメント入力更新ﾌﾗｸﾞ
Dim apblnKaitoSyokiFlg            '回答初期ﾌﾗｸﾞ
'売上入力遷移用
Dim apintMoveCount                '画面遷移回数のカウント値
Dim apstrCookieCount
Dim apstrNextSearchExecuteFlg
Dim apstrKensakuOn
Dim apstrCookieURL
Dim aplngSelIndx
Dim apstrSelUriage
Dim apstrSeniMotoURL
'他画面遷移元用
Dim apstrMoveFrom
Dim apstrMoveFrom_UriageDate
Dim apintMoveFrom_TenpoIdx
Dim apintMoveFrom_TenpoCD
Dim apintMoveFrom_DispPosition
Dim apstrMoveFrom_TaishoKikanFrom
Dim apstrMoveFrom_TaishoKikanTo
Dim apstrMoveFrom_SelTenpoCD
Dim apstrMoveFrom_SelChikuCD
Dim apstrMoveFrom_SelGyotaiCD
Dim apstrMoveFrom_TenpoName
'権限項目設定明細区分取得用
Dim apintSearchKengenSetKbn   '要求先権限項目設定(1:売上入力者、2:回答者)
Dim aplngSearchKigyoCD        '要求先企業CD
Dim apstrSearchUserID         '要求先ﾕｰｻﾞID
Dim apintKengenMeisaiKbn      '権限項目設定明細区分(1:要回答、2:要確認、3:確認不要)

Dim apintResultCode             '結果コード
Dim apstrWorkCreateDate         'ワーク作成日時
Dim apstrCommentCreateDate      'コメント入力日時
Dim apstrSourceId               'イベント起動元ID
Dim apRequestDataMap
Dim apPageMoveUtil
%>

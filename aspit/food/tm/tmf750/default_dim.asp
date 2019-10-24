<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 16.2.8 No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 By 酒匂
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
Dim apblnMasterExistFlag        'マスタの存在フラグ
Dim aplngHaikiKubun             '廃棄区分
Dim apstrHaikiRiyuuCodeFrom     '廃棄理由コード(From)
Dim apstrHaikiRiyuuCodeTo       '廃棄理由コード(To)
Dim aplngHaikiRiyuuCodeMethod   '廃棄理由コード(指定条件)
Dim apstrHaikiRiyuuName         '廃棄理由名称    
    
Dim apMeisaiDBResult            '明細表示用のDBResult
Dim aplngRcdNumber              '検索開始レコード位置
Dim aplngPageHoukou             '初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
Dim aplngCurrentPage            '現在ページ
Dim aplngResultCode             '結果コード
Dim aplngResultMessage          '結果メッセージ
Dim aplngDisplayCount           '表示件数
Dim apstrSourceId               'イベント起動元ID
Dim apRequestDataMap
Dim apPageMoveUtil
Dim apblnIsError
    

'【新規登録or更新or削除用】
Dim aplngRegistMode             '新規登録or更新or削除
Dim aplngHaikiKubun_Regist      '廃棄区分
Dim apstrHaikiRiyuuCode_Regist  '廃棄理由コード  
Dim apstrHaikiRiyuuName_Regist  '廃棄理由名称  
Dim aplngSyokiHyojiFlag_Regist  '初期表示フラグ  
Dim apstrSyokiHyojiMasterName(1)'初期表示廃棄理由名称
%>

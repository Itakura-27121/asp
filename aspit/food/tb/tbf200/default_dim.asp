<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 16.10.24 新規作成 by 藤本
'*              : Rev 18.1.22  No.17_070  勤怠データダウンロードの検索条件追加（s-762）
'************************************************************************

'■変数宣言
Dim apRequestDataMap
Dim apstrProgramId      'プログラムID
Dim aplngFcMode			'FCモード(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim apstrKitenDay		'基点日
Dim apstrShimeDay		'締日
Dim aplngGatsudoFlg		'月度フラグ
Dim apblnRequireKigyoFlg'月度時企業選択必須フラグ
Dim apblnOnlyKigyoBusho '全ての店舗で部署管理単位が企業単位で管理の場合にTrue

'ダウンロード条件
Dim aplngTargetData		'対象データ
Dim aplngSearchJyoken	'検索条件
Dim aplngTargetKikan	'対象期間
Dim apstrTaishoDateFrom	'対象期間(From)
Dim apstrTaishoDateTo	'対象期間(To)
Dim apstrKigyo			'企業CD
Dim apstrKigyoName      '企業名称
Dim apstrTenpo			'店舗CD
Dim apstrTenpoName      '店舗名称
Dim aplngHyojiTaisho	'表示対象データ
Dim apstrBusho			'部署CD
Dim apstrBushoName		'部署名称
Dim apIsChkShainKubun1	'従業員区分(社員)
Dim apIsChkShainKubun2	'従業員区分(パート)
Dim apIsChkShainKubun3	'従業員区分(アルバイト)
Dim aplngTaishokuDisp	'退職者
Dim apstrKanriKbn1		'管理区分1
Dim apstrKanriKbn1Name	'管理区分1名称
Dim apstrKanriKbn2		'管理区分2
Dim apstrKanriKbn2Name	'管理区分2名称
Dim apstrKanriKbn3		'管理区分3
Dim apstrKanriKbn3Name	'管理区分3名称
Dim apstrShainCdFrom	'従業員コード(From)
Dim apstrShainCdTo		'従業員コード(To)
Dim aplngShainCdKbn		'従業員コード(指定区分)
Dim apstrShainName		'氏名
Dim aplngShainNameKbn	'氏名(指定区分)
Dim apblnDLTaishoDisplay    'DL対象表示ﾌﾗｸﾞ
Dim aplngDLTaisho     	'DL対象
Dim apIsChkDLTaisho_Error               'DL対象(エラー)
Dim apIsChkDLTaisho_ModifyExist         'DL対象(修正あり)
Dim apIsChkDLTaisho_NotExistTimeStamp   'DL対象(打刻なし)
Dim aplngDlPattern  	'DLパターン
Dim aplngKintaiPattern  'DLパターンにおける勤怠ﾊﾟﾀｰﾝ区分
Dim apstrDlFileName		'DLファイル名
Dim aplngArchiveType	'圧縮形式

Dim apstrShoriId        '処理ID

Dim apstrTankaTblSet()	'単価テーブル設定対象View配列
Dim apstrDlPatternName 	'DLパターン名称(Ajax取得用)
%>

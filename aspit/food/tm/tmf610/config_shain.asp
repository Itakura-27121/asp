<!-- config_shain -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="config_shain_Control.asp"-->
<%
'************************************************************************
'*  ファイル名  : config_shain.asp
'*  機能概要    : 従業員マスタ：従業員マスタ画面処理
'*  備考        : default.aspから即INCLUDEされる
'*  更新履歴    : Rev 11.5.13  新規作成 by 吉村
'*              : Rev 11.9.6   ｳｨﾝｽﾞｼﾞｬﾊﾟﾝ様要望対応,管理区分2,3追加対応 by 池松
'*              : Rev 12.1.11  No.303 新勤怠管理 by 吉村
'*              : Rev 12.4.11  No.303 新勤怠管理(2次フェーズ) by 神田
'*              : Rev 12.6.1   従業員情報が管理者ログインで削除できなかった問題の対応 by 吉村
'*              : Rev 12.6.26  異動チェックロジックの修正（ＦＣ店舗設定なし間の異動をＯＫ） by 吉村
'*              : Rev 12.9.4   更新後表示内容追加対応 by 佐藤
'*              : Rev 14.9.11  勤怠基本マスタからの項目取得（研修情報）
'*              : Rev 15.6.8   応援交通費対応 by 田中
'*              : Rev 15.8.12  従業員別応援先店舗マスタ登録にてエラーとなる不具合対応 by 高木
'*              : Rev 15.8.17  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'*              : Rev 15.11.17 エラー検知対応 by 力久
'*              : Rev 15.12.3  №15_053 勤怠強制更新対応 by 佐藤
'*              : Rev 16.3.23  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 吉村
'************************************************************************
Dim apintTenpoKbn			'店舗区分(0:店舗、1:本部  2:配送)
Dim apintShoninKbn			'本部承認区分
Dim aplngBushoKanriTanni    '部署管理単位
Dim apDataTbl()				'従業員データ
Dim apOuenTenpoDataTbl()	'応援店舗データ
Dim apOuenTenpoDataCnt		'応援店舗データ総数
Dim apKanriKbnNm			'管理区分名称
Dim apShainKbnTbl()			'社員区分データ
Dim apSeibetsuTbl(1,1)		'性別データ
Dim apKikonKbnTbl(1,1)		'既婚区分データ
Dim apKoujoKbnTbl(1,1)		'控除区分データ
Dim apShiftRankTbl(1,2)		'ｼﾌﾄﾗﾝｸデータ
Dim apOuenKbnTbl(1,1)		'応援区分データ
Dim apShuttaikinKbnTbl(1,1)	'出退勤管理区分データ
Dim apKoutsuhiKbnTbl(1,2)	'交通費区分データ
Dim apUpKbnTbl(1,2)			'単価UP適用区分データ
Dim apKigyoTbl()			'企業データ
Dim apKigyoCnt				'企業データ件数
Dim apTenpoTbl()			'店舗データ
Dim apTenpoCnt				'店舗データ件数
Dim apBusyoTbl()			'部署データ
Dim apBusyoCnt				'部署データ件数
Dim apKanriKbnTbl()			'管理区分データ
Dim apKanriKbnCnt			'管理区分データ件数
Dim apWorkTimeWarningTbl()	'勤務時間警告管理区分データ
Dim apWorkTimeWarningCnt	'勤務時間警告管理区分件数
Dim apTenpoNm				'店舗名称（閉店店舗対応）
Dim apTenpoNm_N				'新店舗名称（閉店店舗対応）
Dim apLastNumberTbl()		'最終番号データ
Dim apKigyoTbl_S()			'企業リスト（店舗検索用）
Dim apTenpoTbl_S()			'店舗リスト（店舗検索用）
Dim apTenpoCnt_S			'店舗リスト件数（店舗検索用）
Dim apOuenTenpoKintaiDataTbl()	'応援店舗データ（勤怠基本マスタ）
Dim apOuenTenpoKintaiDataCnt	'応援店舗データ総数（勤怠基本マスタ）

Dim agstrLastShime		'締日TO
Dim agstrLastShimePA	'締日PATO
Dim aglngTenpoCd		'店舗CD
Dim agstrShime()		'勤怠締配列
Dim aglngShimeCnt		'検索勤怠締数
Dim agstrShimeShukei()	'勤怠締集計配列
Dim aglngShimeShukeiCnt	'検索勤怠締集計数
Dim agstrKintaiK()		'勤怠基本マスタ
Dim agstrTankaGatudo	'新単価開始日の月度

'検索条件保持、再検索用変数
Dim apstrSearchDispMaxCnt		'表示件数
Dim apstrSearchSortOrder		'表示順
Dim apstrSearchSelKigyoCd		'選択企業名(R)
Dim apstrSearchSelTenpoCd		'選択店舗CD
Dim apstrSearchSelBushoCd		'選択部署CD
Dim apstrSearchShainCdFrom		'従業員CD(FROM)
Dim apstrSearchShainCdTo		'従業員CD(TO)
Dim apstrSearchCdType			'指定条件(値/範囲)
Dim apstrSearchShainNm			'従業員名
Dim apstrSearchNmType			'名称検索条件(部分一致/完全/前方/後方一致)
Dim apstrSearchRetire			'退職者
Dim apstrSearchShonin			'承認結果
Dim apstrSearchKanriKubun		'管理区分
Dim apstrSearchKanriKubun2		'管理区分2
Dim apstrSearchKanriKubun3		'管理区分3
Dim apstrSearchYukokigenYear	'表示条件 有効期限(年)
Dim apstrSearchYukokigenMonth	'表示条件 有効期限(月)
Dim apstrSearchYukokigenDay		'表示条件 有効期限(日)
Dim apstrSearchRecNo			'ページ番号
Dim apstrSearchExecFlg			'検索実行ﾌﾗｸﾞ
Dim apstrSearchHoukou			'検索方向(次/前)


Dim apDataTbl_before()		    '従業員データ（変更前）
Dim apDataTbl_after()		    '従業員データ（変更後）
Dim apstrSaikeisan_Gatudo()	    '月度データ

Dim apblnSaikeisanFlg           '再計算変更フラグ(True：変更あり,False：変更なし)

Dim aplngSaikeisanKbn_Jinkenhi	    '再計算対象区分(人件費)(0：対象外,1：対象)
Dim aplngSaikeisanKbn_Kotsuhi	    '再計算対象区分(交通費)(0：対象外,10：対象)
Dim aplngSaikeisanKbn_Shozoku	    '再計算対象区分(所属変更)(0：対象外,100：対象)
Dim aplngSaikeisanKbn_OuenKotsuhi	'再計算対象区分(応援交通費)(0：対象外,10：対象)
Dim aplngSaikeisanKbn_TenpoHenko	'再計算対象区分(店舗)(0：対象外,1：対象)

Const P_COL_SAIKEISAN_GATUDO	= 0	        '月度
Const P_COL_SAIKEISAN_GATUDO_STA	= 1	    '月度開始日
Const P_COL_SAIKEISAN_GATUDO_END	= 2	    '月度終了日
Const P_COL_SAIKEISAN_KBN_JINKENHI	= 3	    '再計算対象区分(人件費)(0：対象外,1：対象)
Const P_COL_SAIKEISAN_KBN_KOTSUHI	= 4	    '再計算対象区分(交通費)(0：対象外,10：対象)
Const P_COL_SAIKEISAN_KBN_SHOZOKU	= 5	    '再計算対象区分(所属)(0：対象外,100：対象)
Const P_COL_SAIKEISAN_KBN_TENPO_JINKENHI	= 6	    '再計算対象区分(店舗変更_人件費)(0：対象外,1：対象)
Const P_COL_SAIKEISAN_KBN_TENPO_KOTSUHI	    = 7	    '再計算対象区分(店舗変更_交通費)(0：対象外,10：対象)
Const P_COL_SAIKEISAN_KBN_OUEN_KOTSUHI	    = 8	    '再計算対象区分(応援交通費)(0：対象外,10：対象)

Const P_ROW_TOGETU	= 0	    '当月度
Const P_ROW_ZENGETU	= 1	    '前月度
Const P_ROW_ZENZENGETU= 2	'前々月度

'再計算対象区分
Const P_SAIKEISAN_KBN_TAISHOGAI	= 0	    '0：対象外
Const P_SAIKEISAN_KBN_JINKENHI	= 1	    '1：人件費
Const P_SAIKEISAN_KBN_KOTSUHI	= 10	'10：交通費
Const P_SAIKEISAN_KBN_SHOZOKU	= 100	'100：所属変更

'入力元区分
Const P_NYURYOKUMOTO_KBN        = 10	'10：従業員マスタ画面

Const P_ITEM_OLD	= 0	        '旧項目
Const P_ITEM_NEW	= 1	        '新項目

'交通費区分  
Const P_KOTSUHI_KBN_TSUKI	= 0	    '月単位
Const P_KOTSUHI_KBN_HI	    = 1	    '日単位
Const P_KOTSUHI_KBN_HIJOGEN	= 2	    '日単位(上限有り)

'給与区分
Const P_KYUYO_KBN_GEKKYU	= 0	    '月給
Const P_KYUYO_KBN_NIKKYU	= 1	    '日給
Const P_KYUYO_KBN_JIKYU	    = 2	    '時給

'社員区分
Const P_SHAIN_KBN_SHAIN	= 0	    '社員
Const P_SHAIN_KBN_PART	= 1	    'パート
Const P_SHAIN_KBN_BAITO	= 2	    'アルバイト

'共通変数の初期化
Dim	agintDefault_FcMode
Dim	agstrDefault_KitenDay
Dim	agstrDefault_ShimeDay
Dim	agintDefault_GatsudoFlg

'従業員データ関連定数（from M_社員）
Const P_CON_COL_LAST			= 175	'最終列INDEX（ReDim用）
Const P_CON_COL_KIGYOCD			= 0		'企業CD
Const P_CON_COL_SHAINCD			= 1		'社員CD
Const P_CON_COL_SHAINKBN		= 2		'社員区分
Const P_CON_COL_ID				= 3		'ID番号
Const P_CON_COL_SYAINNM			= 4		'氏名
Const P_CON_COL_KANA			= 5		'ｶﾅ氏名
Const P_CON_COL_SEIBETSU		= 6		'性別
Const P_CON_COL_KIKON			= 7		'既婚情報
Const P_CON_COL_KOUJO			= 8		'控除
Const P_CON_COL_OUEN			= 9		'応援区分
Const P_CON_COL_SHIFT			= 10	'ｼﾌﾄ用ﾗﾝｸ
Const P_CON_COL_SHUTTAIKIN		= 11	'出退勤管理区分
Const P_CON_COL_BIRTHDAY		= 12	'生年月日
Const P_CON_COL_YUBIN			= 13	'郵便番号
Const P_CON_COL_ADDRESS1		= 14	'住所1
Const P_CON_COL_ADDRESS2		= 15	'住所2
Const P_CON_COL_TEL				= 16	'電話番号
Const P_CON_COL_KEITAI			= 17	'携帯電話番号
Const P_CON_COL_MAIL			= 18	'ﾒｰﾙｱﾄﾞﾚｽ
Const P_CON_COL_NYUSYABI		= 19	'入社年月日
Const P_CON_COL_TAISYABI		= 20	'退社年月日
Const P_CON_COL_TENPOKAISHI		= 21	'新店舗開始日
Const P_CON_COL_TENPO			= 22	'店舗CD
Const P_CON_COL_BUSYO			= 23	'部署CD
Const P_CON_COL_TENPO_N			= 24	'新店舗CD
Const P_CON_COL_BUSYO_N			= 25	'新部署CD
Const P_CON_COL_KYUYO			= 26	'給与区分
Const P_CON_COL_TANKAKAISHI		= 27	'新単価開始日
Const P_CON_COL_DAILY			= 28	'日給
Const P_CON_COL_KIHONTANKA		= 29	'基本単価
Const P_CON_COL_TANKA1			= 30	'単価1
Const P_CON_COL_TANKA2			= 31	'単価2
Const P_CON_COL_TANKA3			= 32	'単価3
Const P_CON_COL_TANKA4			= 33	'単価4
Const P_CON_COL_UPKBN			= 34	'単価UP適用区分
Const P_CON_COL_DAILY_N			= 35	'新日給
Const P_CON_COL_KIHONTANKA_N	= 36	'新基本単価
Const P_CON_COL_TANKA1_N		= 37	'新単価1
Const P_CON_COL_TANKA2_N		= 38	'新単価2
Const P_CON_COL_TANKA3_N		= 39	'新単価3
Const P_CON_COL_TANKA4_N		= 40	'新単価4
Const P_CON_COL_UPKBN_N			= 41	'新単価UP適用区分
Const P_CON_COL_KOUTSUHIKBN		= 42	'交通費区分
Const P_CON_COL_KOUTSUHI		= 43	'交通費
Const P_CON_COL_SHUKKINKBN_SUN	= 44	'出勤区分0
Const P_CON_COL_SHUKKIN_F_SUN	= 45	'出勤時間開始0
Const P_CON_COL_SHUKKIN_T_SUN	= 46	'出勤時間終了0
Const P_CON_COL_SHUKKINKBN_MON	= 47	'出勤区分1
Const P_CON_COL_SHUKKIN_F_MON	= 48	'出勤時間開始1
Const P_CON_COL_SHUKKIN_T_MON	= 49	'出勤時間終了1
Const P_CON_COL_SHUKKINKBN_TUE	= 50	'出勤区分2
Const P_CON_COL_SHUKKIN_F_TUE	= 51	'出勤時間開始2
Const P_CON_COL_SHUKKIN_T_TUE	= 52	'出勤時間終了2
Const P_CON_COL_SHUKKINKBN_WED	= 53	'出勤区分3
Const P_CON_COL_SHUKKIN_F_WED	= 54	'出勤時間開始3
Const P_CON_COL_SHUKKIN_T_WED	= 55	'出勤時間終了3
Const P_CON_COL_SHUKKINKBN_THU	= 56	'出勤区分4
Const P_CON_COL_SHUKKIN_F_THU	= 57	'出勤時間開始4
Const P_CON_COL_SHUKKIN_T_THU	= 58	'出勤時間終了4
Const P_CON_COL_SHUKKINKBN_FRI	= 59	'出勤区分5
Const P_CON_COL_SHUKKIN_F_FRI	= 60	'出勤時間開始5
Const P_CON_COL_SHUKKIN_T_FRI	= 61	'出勤時間終了5
Const P_CON_COL_SHUKKINKBN_SAT	= 62	'出勤区分6
Const P_CON_COL_SHUKKIN_F_SAT	= 63	'出勤時間開始6
Const P_CON_COL_SHUKKIN_T_SAT	= 64	'出勤時間終了6
Const P_CON_COL_SHUKKINKBN_SYU	= 65	'出勤区分7
Const P_CON_COL_SHUKKIN_F_SYU	= 66	'出勤時間開始7
Const P_CON_COL_SHUKKIN_T_SYU	= 67	'出勤時間終了7
Const P_CON_COL_BASE_F_SUN		= 68	'基本開始時間0
Const P_CON_COL_BASE_T_SUN		= 69	'基本終了時間0
Const P_CON_COL_BASEKINMU_SUN	= 70	'基本勤務時間0
Const P_CON_COL_BASE_F_MON		= 71	'基本開始時間1
Const P_CON_COL_BASE_T_MON		= 72	'基本終了時間1
Const P_CON_COL_BASEKINMU_MON	= 73	'基本勤務時間1
Const P_CON_COL_BASE_F_TUE		= 74	'基本開始時間2
Const P_CON_COL_BASE_T_TUE		= 75	'基本終了時間2
Const P_CON_COL_BASEKINMU_TUE	= 76	'基本勤務時間2
Const P_CON_COL_BASE_F_WED		= 77	'基本開始時間3
Const P_CON_COL_BASE_T_WED		= 78	'基本終了時間3
Const P_CON_COL_BASEKINMU_WED	= 79	'基本勤務時間3
Const P_CON_COL_BASE_F_THU		= 80	'基本開始時間4
Const P_CON_COL_BASE_T_THU		= 81	'基本終了時間4
Const P_CON_COL_BASEKINMU_THU	= 82	'基本勤務時間4
Const P_CON_COL_BASE_F_FRI		= 83	'基本開始時間5
Const P_CON_COL_BASE_T_FRI		= 84	'基本終了時間5
Const P_CON_COL_BASEKINMU_FRI	= 85	'基本勤務時間5
Const P_CON_COL_BASE_F_SAT		= 86	'基本開始時間6
Const P_CON_COL_BASE_T_SAT		= 87	'基本終了時間6
Const P_CON_COL_BASEKINMU_SAT	= 88	'基本勤務時間6
Const P_CON_COL_BASE_F_SYU		= 89	'基本開始時間7
Const P_CON_COL_BASE_T_SYU		= 90	'基本終了時間7
Const P_CON_COL_BASEKINMU_SYU	= 91	'基本勤務時間7
Const P_CON_COL_REST_F_SUN		= 92	'休憩開始時間0
Const P_CON_COL_REST_T_SUN		= 93	'休憩終了時間0
Const P_CON_COL_REST_F_MON		= 94	'休憩開始時間1
Const P_CON_COL_REST_T_MON		= 95	'休憩終了時間1
Const P_CON_COL_REST_F_TUE		= 96	'休憩開始時間2
Const P_CON_COL_REST_T_TUE		= 97	'休憩終了時間2
Const P_CON_COL_REST_F_WED		= 98	'休憩開始時間3
Const P_CON_COL_REST_T_WED		= 99	'休憩終了時間3
Const P_CON_COL_REST_F_THU		= 100	'休憩開始時間4
Const P_CON_COL_REST_T_THU		= 101	'休憩終了時間4
Const P_CON_COL_REST_F_FRI		= 102	'休憩開始時間5
Const P_CON_COL_REST_T_FRI		= 103	'休憩終了時間5
Const P_CON_COL_REST_F_SAT		= 104	'休憩開始時間6
Const P_CON_COL_REST_T_SAT		= 105	'休憩終了時間6
Const P_CON_COL_REST_F_SYU		= 106	'休憩開始時間7
Const P_CON_COL_REST_T_SYU		= 107	'休憩終了時間7
Const P_CON_COL_SHONINKBN		= 108	'本部承認区分
Const P_CON_COL_KANRIKUBUN		= 109	'管理区分
Const P_CON_COL_GEKKYU			= 110	'月給
Const P_CON_COL_GEKKYU_N		= 111	'新月給
Const P_CON_COL_BIKO			= 112	'備考
Const P_CON_COL_KANRIKUBUN2		= 113	'管理区分2
Const P_CON_COL_KANRIKUBUN3		= 114	'管理区分3
Const P_CON_COL_HYOKA			= 115	'評価
Const P_CON_COL_KOUTSUHI_LIMIT	= 116	'交通費上限
Const P_CON_COL_TIMERECORDER_PW = 117	'ﾀｲﾑﾚｺｰﾀﾞｰﾊﾟｽﾜｰﾄﾞ
Const P_CON_COL_KENSYUSYA_KUBUN  			= 118	'[研修者区分]
Const P_CON_COL_KENSYU_KANRYOBI   			= 119	'[研修完了日]
Const P_CON_COL_KENSYU_KIKAN_SETTEI_KUBUN	= 120	'[研修期間設定区分]
Const P_CON_COL_KENSYU_KIKAN_KUBUN			= 121	'[研修期間区分]
Const P_CON_COL_KENSYU_KIKAN_GATUBI_KUBUN	= 122	'[研修在籍期間月日区分]
Const P_CON_COL_KENSYU_KIKAN				= 123	'[研修期間]
Const P_CON_COL_SHIFT_PATTERN_CD_0	= 124	'シフトパターンCD0
Const P_CON_COL_SHIFT_PATTERN_CD_1	= 125	'シフトパターンCD1
Const P_CON_COL_SHIFT_PATTERN_CD_2	= 126	'シフトパターンCD2
Const P_CON_COL_SHIFT_PATTERN_CD_3	= 127	'シフトパターンCD3
Const P_CON_COL_SHIFT_PATTERN_CD_4	= 128	'シフトパターンCD4
Const P_CON_COL_SHIFT_PATTERN_CD_5	= 129	'シフトパターンCD5
Const P_CON_COL_SHIFT_PATTERN_CD_6	= 130	'シフトパターンCD6
Const P_CON_COL_SHIFT_PATTERN_CD_7	= 131	'シフトパターンCD7
Const P_CON_COL_REST_F_SUN_2		= 132	'休憩開始時間0_2
Const P_CON_COL_REST_T_SUN_2		= 133	'休憩終了時間0_2
Const P_CON_COL_REST_F_SUN_3		= 134	'休憩開始時間0_3
Const P_CON_COL_REST_T_SUN_3		= 135	'休憩終了時間0_3
Const P_CON_COL_REST_F_MON_2		= 136	'休憩開始時間1_2
Const P_CON_COL_REST_T_MON_2		= 137	'休憩終了時間1_2
Const P_CON_COL_REST_F_MON_3		= 138	'休憩開始時間1_3
Const P_CON_COL_REST_T_MON_3		= 139	'休憩終了時間1_3
Const P_CON_COL_REST_F_TUE_2		= 140	'休憩開始時間2_2
Const P_CON_COL_REST_T_TUE_2		= 141	'休憩終了時間2_2
Const P_CON_COL_REST_F_TUE_3		= 142	'休憩開始時間2_3
Const P_CON_COL_REST_T_TUE_3		= 143	'休憩終了時間2_3
Const P_CON_COL_REST_F_WED_2		= 144	'休憩開始時間3_2
Const P_CON_COL_REST_T_WED_2		= 145	'休憩終了時間3_2
Const P_CON_COL_REST_F_WED_3		= 146	'休憩開始時間3_3
Const P_CON_COL_REST_T_WED_3		= 147	'休憩終了時間3_3
Const P_CON_COL_REST_F_THU_2		= 148	'休憩開始時間4_2
Const P_CON_COL_REST_T_THU_2		= 149	'休憩終了時間4_2
Const P_CON_COL_REST_F_THU_3		= 150	'休憩開始時間4_3
Const P_CON_COL_REST_T_THU_3		= 151	'休憩終了時間4_3
Const P_CON_COL_REST_F_FRI_2		= 152	'休憩開始時間5_2
Const P_CON_COL_REST_T_FRI_2		= 153	'休憩終了時間5_2
Const P_CON_COL_REST_F_FRI_3		= 154	'休憩開始時間5_3
Const P_CON_COL_REST_T_FRI_3		= 155	'休憩終了時間5_3
Const P_CON_COL_REST_F_SAT_2		= 156	'休憩開始時間6_2
Const P_CON_COL_REST_T_SAT_2		= 157	'休憩終了時間6_2
Const P_CON_COL_REST_F_SAT_3		= 158	'休憩開始時間6_3
Const P_CON_COL_REST_T_SAT_3		= 159	'休憩終了時間6_3
Const P_CON_COL_REST_F_SYU_2		= 160	'休憩開始時間7_2
Const P_CON_COL_REST_T_SYU_2		= 161	'休憩終了時間7_2
Const P_CON_COL_REST_F_SYU_3		= 162	'休憩開始時間7_3
Const P_CON_COL_REST_T_SYU_3		= 163	'休憩終了時間7_3
Const P_CON_COL_WORK_KEIKOKU_KBN_CD = 164	'労働時間警告管理設定
Const P_CON_COL_JINKENHI_KEIKOKU_MAN	= 165	'人件費警告金額_万円
Const P_CON_COL_PASSPORT_KIGEN_F	= 166	'パスポート有効期間開始
Const P_CON_COL_PASSPORT_KIGEN_T	= 167	'パスポート有効期間終了
Const P_CON_COL_VISA_KIGEN_F		= 168	'ビザ有効期間開始
Const P_CON_COL_VISA_KIGEN_T		= 169	'ビザ有効期間終了
Const P_CON_COL_ZAIRYU_KIGEN_F		= 170	'在留期間開始
Const P_CON_COL_ZAIRYU_KIGEN_T		= 171	'在留期間終了

Const P_CON_COL_KOUTSUHIKAISHI		= 172	'新交通費開始日
Const P_CON_COL_KOUTSUHI_N		    = 173	'新交通費

Const P_CON_COL_OUEN_OUENKOTUHI		= 174	    '応援交通費
Const P_CON_COL_OUEN_KOTUHISHIHARAIMOTO	= 175	'交通費支払元


'従業員データ関連定数( from M_勤怠基本マスタ）
Const P_CON_COL_KIHON_LAST			= 12
Const P_CON_COL_KIHON_KENSYU_KANRYOJI_SYORIKUBUN			= 2
Const P_CON_COL_KIHON_SYAIN_KENSYU_KIKAN_KUBUN				= 3
Const P_CON_COL_KIHON_SYAIN_KENSYU_KIKAN_GETUHI_KUBUN		= 4
Const P_CON_COL_KIHON_SYAIN_KENSYU_KIKAN					= 5
Const P_CON_COL_KIHON_PART_KENSYU_KIKAN_KUBUN				= 6
Const P_CON_COL_KIHON_PART_KENSYU_KIKAN_GETUHI_KUBUN		= 7
Const P_CON_COL_KIHON_PART_KENSYU_KIKAN						= 8
Const P_CON_COL_KIHON_ARBEIT_KENSYU_KIKAN_KUBUN				= 9
Const P_CON_COL_KIHON_ARBEIT_KENSYU_KIKAN_GETUHI_KUBUN		= 10
Const P_CON_COL_KIHON_ARBEIT_KENSYU_KIKAN					= 11

	'従業員別応援店舗データ定数
Const P_CON_OUEN_LAST           = 4		'最終列INDEX（ReDim用）
Const P_CON_OUEN_KIGYOCD        = 0		'企業CD
Const P_CON_OUEN_SHAINCD        = 1		'社員CD
Const P_CON_OUEN_OUENTENPOCD    = 2		'応援先店舗CD
Const P_CON_OUEN_OUENKOTSUHI    = 3		'応援交通費
Const P_CON_OUEN_KOTSUHISIHARAIMOTO = 4 '交通費支払元

Const P_CON_BUSHO_KANNRI_KIGYO = 0      '部署管理単位 企業単位
Const P_CON_BUSHO_KANNRI_TENPO = 1      '部署管理単位 店舗単位

Const P_DATE_TYPE_TANKA	    = 0	'新単価開始日
Const P_DATE_TYPE_KOTSUHI	= 1	'新交通費開始日


	'メイン処理
	Call asMain

Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain 
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.5.13  新規作成 by 吉村
'*              : Rev 12.1.11  No.303 新勤怠管理 by 吉村
'*              : Rev 14.9.11  勤怠基本マスタからの項目取得（研修情報）
'*              : Rev 15.6.8   応援交通費対応 by 田中
'*              : Rev 15.8.12  従業員別応援先店舗マスタ登録にてエラーとなる不具合対応 by 高木
'*              : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'*              : Rev 15.11.13 No15-053 エラー検知対応 by 力久
'*              : Rev 15.12.03 №15_053 勤怠強制更新対応 by 佐藤
'*              : Rev 16.3.23  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 吉村
'************************************************************************
Dim xOuenDataPrevListTbl()	'従業員別応援先店舗データ(更新前)
Dim xOuenDataPrevListCnt	'従業員別応援先店舗データ(更新前)件数
Dim xOuenTenpoTbl()			'応援店舗リスト
Dim xOuenTenpoKotuhiTbl()	'応援交通費リスト
Dim xOuenTenpoSiharaimotoTbl()	'交通費支払元リスト
Dim xOuenTenpoCnt			'応援店舗リスト件数
Dim xUpdateDate
Dim xValid
Dim xIdx
Dim xblnSaikeisanFlg
    	
	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not(cfValidateSessionConnection) Then
		Exit Sub
	End If
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	agstrUserId = CStr(SESSION("LogonID"))
	If afIsTMF611() Then
		agstrKigyoCd = cfNullToDefault(CStr(Request("hidKigyoCd")), CStr(SESSION("WK_ComCD")))
	Else
		agstrKigyoCd = CStr(SESSION("WK_ComCD"))
	End If
	agstrShainCd = CStr(Request("hidShainCd"))
	agstrPhase = CStr(Request("hidPhase"))
	Select Case agstrPhase
	Case P_CON_PHASE_SEARCH
	Case P_CON_PHASE_SELECT
	Case P_CON_PHASE_NEW
	Case P_CON_PHASE_COPY
	Case P_CON_PHASE_RETRY
	Case P_CON_PHASE_DELETE
	Case P_CON_PHASE_INSERT
	Case P_CON_PHASE_UPDATE
	Case Else
		agstrPhase = P_CON_PHASE_SEARCH
	End Select
	
	'共通変数の初期化
	agintDefault_FcMode     = CLng(Right(Session("PROCID") ,1))
	agstrDefault_KitenDay   = ""
	agstrDefault_ShimeDay   = ""
	agintDefault_GatsudoFlg = 0
	'共通引継値取得
	If Trim(CStr(Request("hidFcMode"))) <> "" Then
		agintDefault_FcMode = CLng(Trim(CStr(Request("hidFcMode"))))
	End If
	If Trim(CStr(Request("hidKitenDay"))) <> "" Then
		agstrDefault_KitenDay = Trim(CStr(Request("hidKitenDay")))
	End If
	If Trim(CStr(Request("hidShimeDay"))) <> "" Then
		agstrDefault_ShimeDay = Trim(CStr(Request("hidShimeDay")))
	End If
	If Trim(CStr(Request("hidGatsudoFlg"))) <> "" Then
		agintDefault_GatsudoFlg = Trim(CStr(Request("hidGatsudoFlg")))
	End If
	'更新日付用
	xUpdateDate = cfSetDateTime()
	
	If CStr(Request("hidPhase")) = P_CON_PHASE_SELECT Then
		'アクセスログの出力
		Call csWriteAccessLog("従業員マスタ")
	End If
	
	'DB接続
	If Not(cfConnectDatabase) Then
		agstrMessage = MSG_ERR001
		'エラーログ
		Call csOutputLogTxt(err.number, "asMain(config_shain.asp):" & err.Description, "Error", SESSION("PROCID"))
		Call asGotoErrorPage
		Response.End()
		Exit Sub
	End If
	
	'店舗区分取得
	If Not(afGetTenpoKbn(apintTenpoKbn, SESSION("WK_ComCD"), SESSION("WK_BrcCD"))) Then
		Call cfCloseDatabase
		Call asGotoErrorPage
		Response.End()
		Exit Sub
	End If
	
	'本部承認区分取得
	If Not(afGetShoninKbn(apintShoninKbn)) Then
		Call cfCloseDatabase
		Call asGotoErrorPage
		Response.End()
		Exit Sub
	End If
	
	'更新系処理
	Select Case agstrPhase
	Case P_CON_PHASE_INSERT
        Call csCollectOperationLog("登録処理")
		'登録処理
		xValid = True
		
		If xValid Then
			'異動チェック
			If Not(afCheckTenpoOwner()) Then
				agstrPhase = P_CON_PHASE_COPY
				xValid = False
			End If
		End If
		If xValid Then
			'部署チェック
			If Request("selBusyo") = "" Then
				'部署マスタが登録されていません。
				agstrMessage = Replace(MSG_INF005, "{0}", "部署")
				agstrPhase = P_CON_PHASE_COPY
				xValid = False
            End If
			'部署管理単位取得
			If Not(afGetBushoKanriTanni(aplngBushoKanriTanni)) Then
				Call cfCloseDatabase
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
			If aplngBushoKanriTanni = 1 AND cfNullToDefault(Request("hidTaisyabi"), "9999/99/99") >= Left(CStr(Now),10) Then
				'部署チェック
                If Not afCheckTenpoBushoSettei() Then
					'店舗部署設定マスタが登録されていません。
					agstrMessage = Replace(MSG_INF005, "{0}", "店舗部署設定")
					agstrPhase = P_CON_PHASE_COPY
					xValid = False
                End If
            End If
		End If
		If xValid Then
			'締日チェック
			If Not(afCheckShime(P_DATE_TYPE_TANKA)) Then
				'新単価開始日は締日以前の日付には設定できません
				agstrMessage = MSG_ERR008
				agstrPhase = P_CON_PHASE_COPY
				xValid = False
			End If
		End If
		If xValid Then
			'新単価開始日・月度開始日チェック
			If Not(afCheckNewKaishi_Gatsudo(P_DATE_TYPE_TANKA)) Then
				agstrPhase = P_CON_PHASE_COPY
				xValid = False
			End If
		End If
		If xValid Then
			'締日チェック
			If Not(afCheckShime(P_DATE_TYPE_KOTSUHI)) Then
				'新交通費開始日は締日以前の日付には設定できません
				agstrMessage = "新交通費開始日は締日以前の日付には設定できません"
				agstrPhase = P_CON_PHASE_COPY
				xValid = False
			End If
		End If
		If xValid Then
			'新交通費開始日・月度開始日チェック
			If Not(afCheckNewKaishi_Gatsudo(P_DATE_TYPE_KOTSUHI)) Then
				agstrPhase = P_CON_PHASE_COPY
				xValid = False
			End If
		End If

		If xValid Then
			' 社員の存在チェック
			If afExist_Shain() Then
				'従業員コード「agstrShainCd」は登録済みです
				agstrMessage = Replace(MSG_ERR009, "{0}", agstrShainCd)
				agstrPhase = P_CON_PHASE_COPY
				xValid = False
			End If
		End If

		If xValid Then
			
			objConn.BeginTrans
	        '店舗データ取得
	        If Not(afGetTenpoData(apTenpoTbl, apTenpoCnt)) Then
		        Call cfCloseDatabase
		        Call asGotoErrorPage
		        Response.End()
		        Exit Sub
	        End If

			'応援店舗リストの取得
			Call GetOuenTenpoList(xOuenTenpoCnt, xOuenTenpoTbl, xOuenTenpoKotuhiTbl, xOuenTenpoSiharaimotoTbl)
			
			'従業員別応援先店舗マスタの登録
			For xIdx = 0 To xOuenTenpoCnt - 1
				If Not(afInsert_OuenTenpo(xOuenTenpoTbl(xIdx), xUpdateDate, xOuenTenpoKotuhiTbl(xIdx), xOuenTenpoSiharaimotoTbl(xIdx))) Then
					objConn.RollbackTrans
					Call cfCloseDatabase
					Call asGotoErrorPage
					Response.End()
					Exit Sub
				End If
			Next
			'従業員マスタの登録
			If Not(afInsert_Shain(xUpdateDate)) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
			'Z_従業員情報更新管理へ登録（従業員マスタのトリガーで実施）
			
			objConn.CommitTrans
			
			'更新後表示内容
			Select Case CLng(Request("rdoKoshinDisp"))
			Case 0'更新後従業員検索結果へ
				agstrPhase = P_CON_PHASE_SEARCH
			
			Case 1'更新後従業員検索条件へ
				agstrPhase = P_CON_PHASE_SEARCH
			
			Case 2'更新後従業員検索を表示しない
				'DB切断
				Call cfCloseDatabase			
				'「登録が終了しました」
				Call asMake_Html_Message(MSG_INF001, "")			
				Response.End()
				Exit Sub
			End Select


		End If
	Case P_CON_PHASE_UPDATE
        Call csCollectOperationLog("更新処理")
		'更新処理
		xValid = True

		If xValid Then
			'異動チェック
			If Not(afCheckTenpoOwner()) Then
				agstrPhase = P_CON_PHASE_RETRY
				xValid = False
			End If
		End If
		If xValid Then
			'部署管理単位取得
			If Not(afGetBushoKanriTanni(aplngBushoKanriTanni)) Then
				Call cfCloseDatabase
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
			If aplngBushoKanriTanni = 1 AND cfNullToDefault(Request("hidTaisyabi"), "9999/99/99") >= Left(CStr(Now),10) Then
                If Not afCheckTenpoBushoSettei() Then
					'店舗部署設定マスタが登録されていません。
					agstrMessage = Replace(MSG_INF005, "{0}", "店舗部署設定")
					agstrPhase = P_CON_PHASE_RETRY
					xValid = False
                End If
			End If
		End If
		If xValid Then
			'締日チェック
			If Not(afCheckShime(P_DATE_TYPE_TANKA)) Then
				'新単価開始日は締日以前の日付には設定できません
				agstrMessage = MSG_ERR008
				agstrPhase = P_CON_PHASE_RETRY
				xValid = False
			End If
		End If
		If xValid Then
			'新単価開始日・月度開始日チェック
			If Not(afCheckNewKaishi_Gatsudo(P_DATE_TYPE_TANKA)) Then
				agstrPhase = P_CON_PHASE_RETRY
				xValid = False
			End If
		End If

		If xValid Then
			'締日チェック
			If Not(afCheckShime(P_DATE_TYPE_KOTSUHI)) Then
				agstrMessage = "新交通費開始日は締日以前の日付には設定できません"
				agstrPhase = P_CON_PHASE_RETRY
				xValid = False
			End If
		End If
		If xValid Then
			'新交通費開始日・月度開始日チェック
			If Not(afCheckNewKaishi_Gatsudo(P_DATE_TYPE_KOTSUHI)) Then
				agstrPhase = P_CON_PHASE_RETRY
				xValid = False
			End If
		End If


		If xValid Then
			' 社員の存在チェック
			If Not(afExist_Shain()) Then
				'従業員コード「agstrShainCd」は、他のユーザにより<br>データが削除されています
				agstrMessage = Replace(MSG_ERR010, "{0}", agstrShainCd)
				Call cfCloseDatabase
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
		End If

        '再計算チェック
        If xValid Then
            '再計算対象チェック処理
	        If (afSaiKeisanTaisho()) Then
                xblnSaikeisanFlg = True
            Else
                If (agstrMessage = "") Then
                    xblnSaikeisanFlg = False
                Else
                'エラーメッセージあり
 				    Call cfCloseDatabase
				    Call asGotoErrorPage
				    Response.End()
				    Exit Sub                   
                End If
            End If
        End If


		If xValid Then
			
			objConn.BeginTrans
			
			'従業員の応援先店舗リスト取得(更新前)
			If Not(afGetOuenTenpoListAll(xOuenDataPrevListCnt, xOuenDataPrevListTbl)) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
			
	        '店舗データ取得
	        If Not(afGetTenpoData(apTenpoTbl, apTenpoCnt)) Then
		        Call cfCloseDatabase
		        Call asGotoErrorPage
		        Response.End()
		        Exit Sub
	        End If

			'応援店舗リストの取得
			Call GetOuenTenpoList(xOuenTenpoCnt, xOuenTenpoTbl, xOuenTenpoKotuhiTbl, xOuenTenpoSiharaimotoTbl)
			
            '応援可能先店舗タブを押下してない場合、以下登録処理を行わない
			If Trim(Request("hidOuenTabPush")) = "True" or CStr(Trim(Request("selOuen"))) = "0" Then
			    '従業員別応援先店舗マスタの登録（DELETE-INSERT）
			    If Not(afDelete_OuenTenpo()) Then
				    objConn.RollbackTrans
				    Call cfCloseDatabase
				    Call asGotoErrorPage
				    Response.End()
				    Exit Sub
			    End If
			    For xIdx = 0 To xOuenTenpoCnt - 1
				    If Not(afInsert_OuenTenpo(xOuenTenpoTbl(xIdx), xUpdateDate, xOuenTenpoKotuhiTbl(xIdx), xOuenTenpoSiharaimotoTbl(xIdx))) Then
					    objConn.RollbackTrans
					    Call cfCloseDatabase
					    Call asGotoErrorPage
					    Response.End()
					    Exit Sub
				    End If
			    Next
			End If

			'従業員マスタの更新
			If Not(afUpdate_Shain(xUpdateDate)) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If

			'Z_従業員情報更新管理へ登録（従業員マスタのトリガーの範囲外を処理）
			For xIdx = 0 To xOuenDataPrevListCnt - 1
				If Not(afIsContains(xOuenTenpoTbl, xOuenTenpoCnt, CStr(xOuenDataPrevListTbl(0, xIdx)))) Then
					'更新によって除かれたものを対象
					If Not(afInsertOrUpdate_JugyoinUpdManage(CStr(xOuenDataPrevListTbl(0, xIdx)), xUpdateDate)) Then
						objConn.RollbackTrans
						Call cfCloseDatabase
						Call asGotoErrorPage
						Response.End()
						Exit Sub
					End If
				End If
			Next

            apblnSaikeisanFlg = False

            '再計算登録処理
            If (xblnSaikeisanFlg) Then
                '月度ごと
                For xIdx = 0 To P_ROW_ZENZENGETU

                    '勤怠データの存在チェック(該当データありの場合のみ、再計算対象テーブルへの登録処理を行う)
                    If (afIsExist_KintaiData(apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO_STA,xIdx),apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO_END,xIdx))) Then
                    
                        '再計算対象区分(人件費)
                        If (apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_JINKENHI, xIdx) <> P_SAIKEISAN_KBN_TAISHOGAI) Then
			                If Not(afInsert_SaikeisanTaisho(apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO, xIdx),apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_JINKENHI, xIdx))) Then
				                objConn.RollbackTrans
				                Call cfCloseDatabase
				                Call asGotoErrorPage
				                Response.End()
				                Exit Sub
			                End If
                            apblnSaikeisanFlg = True                        
                        End If

                        '再計算対象区分(交通費)
                        If (apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_KOTSUHI, xIdx) <> P_SAIKEISAN_KBN_TAISHOGAI) Then
			                If Not(afInsert_SaikeisanTaisho(apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO, xIdx),apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_KOTSUHI, xIdx))) Then
				                objConn.RollbackTrans
				                Call cfCloseDatabase
				                Call asGotoErrorPage
				                Response.End()
				                Exit Sub
			                End If       
                            apblnSaikeisanFlg = True                        
                        End If

                        '再計算対象区分(所属)
                        If (apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_SHOZOKU, xIdx) <> P_SAIKEISAN_KBN_TAISHOGAI) Then
			                If Not(afInsert_SaikeisanTaisho(apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO, xIdx),apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_SHOZOKU, xIdx))) Then
				                objConn.RollbackTrans
				                Call cfCloseDatabase
				                Call asGotoErrorPage
				                Response.End()
				                Exit Sub
			                End If
                            apblnSaikeisanFlg = True                               
                        End If
                    Else
                        If (agstrMessage = "") Then
                            xblnSaikeisanFlg = False
                        Else
                        'エラーメッセージあり
 				            Call cfCloseDatabase
				            Call asGotoErrorPage
				            Response.End()
				            Exit Sub                   
                        End If
                    End If
                Next
            End If


			objConn.CommitTrans
			
			'更新後表示内容
			Select Case CLng(Request("rdoKoshinDisp"))
			Case 0'更新後従業員検索結果へ
				agstrPhase = P_CON_PHASE_SEARCH
			
			Case 1'更新後従業員検索条件へ
				agstrPhase = P_CON_PHASE_SEARCH
			
			Case 2'更新後従業員検索を表示しない
				'DB切断
				Call cfCloseDatabase
				'「更新が終了しました」
				Call asMake_Html_Message(MSG_INF003, "")
				Response.End()
				Exit Sub
			End Select			

		End If
	Case P_CON_PHASE_DELETE
        Call csCollectOperationLog("削除処理")

		'削除処理
		
		objConn.BeginTrans
		
		'従業員の応援先店舗リスト取得(更新前)
		If Not(afGetOuenTenpoListAll(xOuenDataPrevListCnt, xOuenDataPrevListTbl)) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		
		'従業員別応援先店舗マスタの削除
		If Not(afDelete_OuenTenpo()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		'従業員マスタの削除
		If Not(afDelete_Shain()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		'Z_従業員情報更新管理へ登録
		For xIdx = 0 To xOuenDataPrevListCnt - 1
			If Not(afInsertOrUpdate_JugyoinUpdManage(CStr(xOuenDataPrevListTbl(0, xIdx)), xUpdateDate)) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
		Next
		
		objConn.CommitTrans
		
		
		'更新後表示内容
		Select Case CLng(Request("rdoKoshinDisp"))
		Case 0'更新後従業員検索結果へ
			agstrPhase = P_CON_PHASE_SEARCH
			
		Case 1'更新後従業員検索条件へ
			agstrPhase = P_CON_PHASE_SEARCH
			
		Case 2'更新後従業員検索を表示しない
			'DB切断
			Call cfCloseDatabase			
			'「削除が終了しました」
			Call asMake_Html_Message(MSG_INF002, "")
			Response.End()
			Exit Sub
		End Select		
		
	End Select
	
	If agstrPhase = P_CON_PHASE_SELECT Then
        
		'社員データ取得
		If Not(afGetShainData(apDataTbl)) Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		'M_勤怠基本取得(一意な社員の研修情報)
		If Not(asGetKintaiK()) Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		'店舗名称取得（閉店店舗対応）
		If Not(afGetTenpoNm(apDataTbl(P_CON_COL_TENPO, 0), apTenpoNm)) Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		If CLng(apDataTbl(P_CON_COL_TENPO_N, 0)) <> 0 Then
			'新店舗名称（閉店店舗対応）
			If Not(afGetTenpoNm(apDataTbl(P_CON_COL_TENPO_N, 0), apTenpoNm_N)) Then
				Call cfCloseDatabase
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
		End If
		'応援店舗データ取得
		If Not( afGetOuenTenpoData(apOuenTenpoDataCnt, apOuenTenpoDataTbl) ) Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
        '応援店舗データ取得(初期設定時は勤怠基本マスタから取得)
        If apOuenTenpoDataCnt = 0 Then
		    If Not( afGetOuenTenpoKintaiMData(apOuenTenpoKintaiDataCnt, apOuenTenpoKintaiDataTbl) ) Then
			    Call cfCloseDatabase
			    Call asGotoErrorPage
			    Response.End()
			    Exit Sub
		    End If
		End If
	End If
	
	If agstrPhase = P_CON_PHASE_SELECT or agstrPhase = P_CON_PHASE_COPY Then
			'労働時間警告管理設定データ取得
		If Not(afGetKigyoHenkeiSyosaiPatternData(apWorkTimeWarningTbl,apWorkTimeWarningCnt)) Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If

	    '店舗データ取得
	    If Not(afGetTenpoData(apTenpoTbl, apTenpoCnt)) Then
		    Call cfCloseDatabase
		    Call asGotoErrorPage
		    Response.End()
		    Exit Sub
	    End If

	End If
	
	'社員区分、性別、既婚区分、控除区分、ｼﾌﾄﾗﾝｸ、応援区分、出退勤管理区分、交通費区分の初期化
	Call asInisializeDatas()
	
	Select Case agstrPhase
	Case P_CON_PHASE_COPY
		'複写処理
		Call asCopyFromRequest(apDataTbl)
		Call asCopyOuenTenpoFromRequest()
	Case P_CON_PHASE_RETRY
		'明細をRequestから取得
		Call asCopyFromRequest(apDataTbl)
		Call asCopyOuenTenpoFromRequest()
		'店舗名称取得（閉店店舗対応）
		apTenpoNm = Request("hidTenpoNm")
		apTenpoNm_N = Request("hidTenpoNm_N")
		
		agstrPhase = P_CON_PHASE_SELECT
	End Select
	
	If agstrPhase <> P_CON_PHASE_SEARCH Then
		If agstrKigyoCd <> "" Then
			'管理区分名称取得
			If Not(afGetKanriKbnNm(apKanriKbnNm)) Then
				Call cfCloseDatabase
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
		End If
	End If
	
	If afIsTMF611() Then
		'企業データ取得
		If Not(afGetKigyoData(apKigyoTbl, apKigyoCnt)) Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
	End If
	'店舗データ取得
	If Not(afGetTenpoData(apTenpoTbl, apTenpoCnt)) Then
		Call cfCloseDatabase
		Call asGotoErrorPage
		Response.End()
		Exit Sub
	End If
	If afIsTMF611() Then
		If Not(afGetTenpoDataForShainSearch(apTenpoTbl_S, apTenpoCnt_S)) Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
	End If
	'部署データ取得
	If Not(afGetBusyoData(apBusyoTbl, apBusyoCnt)) Then
		Call cfCloseDatabase
		Call asGotoErrorPage
		Response.End()
		Exit Sub
	End If
	'管理区分データ取得
	If afIsTMF611() Then
		If Not(afGetKanriKbnData(apKanriKbnTbl, apKanriKbnCnt)) Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
	End If

	'ヘッダ表示制御
	Select Case agstrPhase
	Case P_CON_PHASE_SELECT
		'明細表示
        Call csCollectOperationLog("明細表示")
		agblnImgDeleteVisible = (CStr(SESSION("ComType")) = CON_ASPIT)
		agblnImgCopyVisible = True
		agblnImgUpdateVisible = True
	Case P_CON_PHASE_NEW
		'新規登録
        Call csCollectOperationLog("新規登録")
		Call asSetDefaultValue()
		Call asSetOuenTenpoDefaultValue()
		agblnImgInsertVisible = True
	Case P_CON_PHASE_COPY
		'複写登録
        Call csCollectOperationLog("複写登録")
		agstrPhase = P_CON_PHASE_NEW
		agblnImgInsertVisible = True
	End Select
	
	'最終番号データ取得
	If Not(afGetLastNumberData(apLastNumberTbl, SESSION("WK_ComCD"), SESSION("WK_BrcCD"))) Then
		Call cfCloseDatabase
		Call asGotoErrorPage
		Response.End()
		Exit Sub
	End If
	
	'決算日、月度フラグなど取得
	If Not (afGetHiduke) Then
		Call cfCloseDatabase
		Call asGotoErrorPage
		Response.End()
		Exit Sub
	End If
	
	'店舗一覧を登録
	Select Case cfCheckTenpoListMasterTable(agintDefault_FcMode, Session("wk_ComCd"), Session("wk_BrcCd"), Session("LogonId"), agstrDefault_KitenDay, 1)
		Case SQL_DATA_NONE,SQL_NG
			agstrMessage = MSG_ERR001
			Call cfCloseDatabase
			Call asGotoErrorPage
			Exit Sub
	End Select

	'DB切断
	Call cfCloseDatabase

	'検索条件設定
	Call asSetSearchCondition
	
	'検索結果画面表示
	Call asMake_Html()
	If CStr(Request("hidPhase")) = P_CON_PHASE_SELECT Then
		'アクセスログの出力
		Call csWriteAccessLogSuccess("従業員マスタ")
	End If
	Response.End()
	Exit Sub
	
End Sub

'******
'*----- HTMLの枠と初期ロードJavaScript処理
'******

Sub asMake_Html()
'************************************************************************
'*	関数名			: Sub asMake_Html
'*	機能概要		: HTML作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*                  : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
'Dim apKanriKbnTbl()	'管理区分リスト（登録用）
Dim xKanriKbnSelected
Dim xIsClosed
Dim xYear
Dim xMonth
Dim xDay
Dim xHour
Dim xMinute
Dim xTemp
Dim xIdx
Dim xIdx2
Dim xId
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta name="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title><% = P_CON_TITLE %></title>
<%	Call csIncludeCommonCssHtmlHeader() %>
<link rel="StyleSheet" type="text/css" href="<% = TM_CSS %>">
<link rel="StyleSheet" type="text/css" href="<% = P_CON_CSS_TMF610 %>">
<%	Call csIncludeCommonJavascriptHtmlHeader() %>
<script type="text/javascript" src="<% = P_CON_JS_ECL %>"></script>
<% Call csCreateTenpoMultiSearchIncludeHtml() %>

<script type="text/javascript" language="JavaScript">
<!--
var apKigyoCd = <% = agstrKigyoCd %>;
var apTenpoCd = <% = SESSION("WK_BrcCD") %>;
var apIsTMF611 = <% = cfBoolToJs(afIsTMF611()) %>;
var apintTenpoKbn = <% = apintTenpoKbn %>;
var apintShoninKbn = <% = apintShoninKbn %>;
var apstrWeekdayIdList	= new Array("Sun","Mon","Tue","Wed","Thu","Fri","Sat","Syu");
	
	history.forward();
	
/**
 * 初期ロード処理
 */
$(document).ready(function(){
	// コマンドボタン表示制御
	$("#imgDelete").toggle(<% = cfBoolToJs(agblnImgDeleteVisible) %>);
	$("#imgCopy").toggle(<% = cfBoolToJs(agblnImgCopyVisible) %>);
	$("#imgUpdate").toggle(<% = cfBoolToJs(agblnImgUpdateVisible) %>);
	$("#imgInsert").toggle(<% = cfBoolToJs(agblnImgInsertVisible) %>);
	
	<%	If afIsTMF611() Then %>
//	asjChangeSearchKigyoList();
	asjLoadSearchKigyoList();
	<%	End If %>
	asjLoadCookieData();
	//従業員検索部初期設定（表示条件下部）
	asDispYukokigenText();
	<%
		If agstrPhase = P_CON_PHASE_SEARCH Then 
	%>
	// 従業員検索部レイヤ表示
	setTimeout('cfOpenPopup("divSearchShainArea")',300);
	<%		Else %>
	// 入力制御等初期化処理
	asjFormInitialize();
	<%	End If %>
});

//ブランクチェック
<%	Call csFuncIsBlank %>

//全角チェック
<%	Call csFuncChkZenkaku %>

//日付妥当性チェック
<%	Call csFuncChkDate %>

//数値チェック（桁指定あり）
<%	Call csFuncIsNumeric2 %>

//文字数をカウント(全角は2文字)
<%	Call csFuncChkLength %>

//SQL文チェック
<%	Call csFuncChkSQL %>

//全角文字から半角文字へ変換
<%	Call csFuncToHankaku %>

//コードチェック(数字のみ許可)
<%	Call csFuncIsCode %>

//数値大小比較チェック
<%	Call csFuncNumcompare %>

//-->
</script>

<script type="text/javascript" src="<% = P_CON_JS_TMF610_CONFIG_SHAIN %>"></script>
<script type="text/javascript" src="../../te/common/shift_pattern/ShiftPatternData.js?20141027185800"></script>
<%	If agstrPhase = P_CON_PHASE_SEARCH Then %>
	<% Call asIncludeTenpoSearchHeader_Param(True, agblnDegugMode)     '店舗検索レイヤ：%>
	<% Call asIncludeBushoSelectHeader_Param("selBushoList", agblnDegugMode) %>
<% Else %>
    <% If apDataTbl(P_CON_COL_TAISYABI, 0) = "" OR apDataTbl(P_CON_COL_TAISYABI, 0) >= Left(CStr(Now),10) Then     '対象従業員が退職者でない場合 %>
	    <% Call asIncludeBushoSelectHeader_Param("selBusyo", agblnDegugMode) %>
	    <% Call asIncludeBushoSelectHeader_Param("selBusyo_N", agblnDegugMode) %>
    <% End If %>
<% End If %>

<%	'クッキー操作関数 %>
<%	Call csGetCookie %>
<%	Call csSetCookie %>
<%
If afIsTMF611() Then
	'動的リストボックス作成用
	Call asSetMakeSecondArray()
End If
%>

<% Call csIncludeCommonJavascriptHtmlHeader() %>


</head>
<body onload="asjSearchAgainExecute('<%=Request("hidSearchClickFlg")%>');">
<div class="divHeader">
	<div class="divCommand">
		<%'コマンド用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="command.asp"-->
	</div>
	<div class="divTitle">
		<%'コマンド用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="title.asp"-->
	</div>
</div>
<div class="divMain">
	<%	If agstrPhase = P_CON_PHASE_SEARCH Then %>
	<form action="default.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
		<input type="hidden" id="hidStartMode" name="hidStartMode" value="<% = Request("hidStartMode") %>" />
		<input type="hidden" id="hidPhase" name="hidPhase" value="<% = P_CON_PHASE_SELECT %>" />
		<input type="hidden" id="hidKigyoCd" name="hidKigyoCd" />
		<input type="hidden" id="hidTenpoCd" name="hidTenpoCd" />
		<input type="hidden" id="hidShainCd" name="hidShainCd" />
		
<%		'検索条件保持用hidden %>
		<input type="hidden" name="hidSearchDispMaxCnt"  value="<%=apstrSearchDispMaxCnt%>" />
		<input type="hidden" name="hidSearchSortOrder"   value="<%=apstrSearchSortOrder%>" />
		<input type="hidden" name="hidSearchSelKigyoCd"  value="<%=apstrSearchSelKigyoCd%>" />
		<input type="hidden" name="hidSearchSelTenpoCd"  value="<%=apstrSearchSelTenpoCd%>" />
		<input type="hidden" name="hidSearchSelBushoCd"  value="<%=apstrSearchSelBushoCd%>" />
		<input type="hidden" name="hidSearchShainCdFrom" value="<%=apstrSearchShainCdFrom%>" />
		<input type="hidden" name="hidSearchShainCdTo"   value="<%=apstrSearchShainCdTo%>" />
		<input type="hidden" name="hidSearchCdType"      value="<%=apstrSearchCdType%>" />
		<input type="hidden" name="hidSearchShainNm"	 value="<%=apstrSearchShainNm%>" />
		<input type="hidden" name="hidSearchNmType"      value="<%=apstrSearchNmType%>" />
		<input type="hidden" name="hidSearchRetire"      value="<%=apstrSearchRetire%>" />
		<input type="hidden" name="hidSearchShonin"      value="<%=apstrSearchShonin%>" />
		<input type="hidden" name="hidSearchKanriKubun"  value="<%=apstrSearchKanriKubun%>" />
		<input type="hidden" name="hidSearchKanriKubun2" value="<%=apstrSearchKanriKubun2%>" />
		<input type="hidden" name="hidSearchKanriKubun3" value="<%=apstrSearchKanriKubun3%>" />
		<input type="hidden" name="hidSearchYukokigenYear" value="<%=apstrSearchYukokigenYear%>" />
		<input type="hidden" name="hidSearchYukokigenMonth" value="<%=apstrSearchYukokigenMonth%>" />
		<input type="hidden" name="hidSearchYukokigenDay" value="<%=apstrSearchYukokigenDay%>" />
		<input type="hidden" name="hidSearchRecNo"    id="hidSearchRecNo"  value="<%=apstrSearchRecNo%>" />
		<input type="hidden" name="hidSearchHoukou"   id="hidSearchHoukou" value="<%=apstrSearchHoukou%>" />
		<input type="hidden" name="hidSearchExecFlg"  id="hidSearchExecFlg" value="<%=apstrSearchExecFlg%>" />
		<input type="hidden" name="hidSearchClickFlg" id="hidSearchClickFlg" value="<%=Request("hidSearchClickFlg")%>" />
		
		<input type="hidden" name="hidSearchFcMode"         value="<%=agintDefault_FcMode%>" />
		<input type="hidden" name="hidSearchLogonKigyoCd"   value="<%=aplngLogonKigyoCd%>" />
		<input type="hidden" name="hidSearchLogonUserId"    value="<%=apstrLogonUserId%>" />
		<input type="hidden" name="hidSearchDebugMode"      value="<%=agblnDegugMode%>" />
        
        </form>
	<%	Else %>
	<%'メイン用のASPファイルをインクルード%>
	<!--#INCLUDE FILE="config_shain_main.asp"-->
	<%	End If %>
</div>
<% '【POPUP】従業員検索部 %>
<div id="divSearchShainArea" class="PopupWrapper divSearchShainArea">
	<%'従業員検索画面（レイヤ）用のASPファイルをインクルード%>
	<!--#INCLUDE FILE="sub_search_shain_search.asp"-->
</div>
<% '【POPUP】最終番号検索部 %>
<div id="divLastNumberArea" class="PopupWrapper divLastNumberArea">
	<%'最終番号検索画面（レイヤ）用のASPファイルをインクルード%>
	<!--#INCLUDE FILE="sub_last_number.asp"-->
</div>
        
</div>
<%'【POPUP】店舗検索画面%>
<%Call asCreateTenpoSearchLayerHtml_Param(True)%>
<% 'ポップアップ時背景 %>
<%	Call csCommonDivHtmlSecond() %>

</body>
</html>
<%
End Sub

'******
'*----- JavaScript動的リストボックス作成関連の関数群
'******

Sub asSetMakeSecondArray()
'************************************************************************
'*	関数名			: Sub asSetMakeSecondArray
'*	機能概要		: 企業リスト,店舗リスト,部署リストの動的リストボックス作成用配列セット
'*					: 管理区分リスト用もセットする
'*	引数			: なし
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'************************************************************************
Dim xTemp
Dim apTenpoTbl_N()	'新店舗リスト
Dim apBusyoTbl_N()	'新部署リスト


	'企業リスト,店舗リスト,部署リストの動的リストボックス作成用配列セット
	'新店舗,新部署表示用配列作成
	'リストボックスの先頭が空白になるように作成
	call asCopyArrayAddBlank(apTenpoTbl, apTenpoTbl_N)
	call asCopyArrayAddBlank(apBusyoTbl, apBusyoTbl_N)
	'リストボックスの先頭がNOSELECT,選択なしになるように作成
	call asCopyArrayAddNoSelect(apKanriKbnTbl, apKanriKbnTbl)
	'従業員検索用の企業リストを作成する
	call asCopyKigyoArrayForSearchShain(apKigyoTbl_S)
	
	xTemp = SQL_SUCCESS
	
	'動的リストボックス用の配列作成	
	cgstrSecondValueNm	= "valTenpo"						'店舗リストボックスVALUE JavaScript格納配列名
	cgstrSecondTextNm = "txtTenpo"							'店舗リストボックスTEXT JavaScript格納配列名
	cgstrSecondCountNm	= "cntTenpo"						'店舗リストカウント JavaScript格納配列名
	call csMoveArray(apKigyoTbl,cgintFirst)					'配列セット(企業)
	call csMoveArray(apTenpoTbl,cgintSecond)				'配列セット(店舗)
	call csMakeSecondArray(xTemp,apKigyoCnt,0,0,1,2)		'JavaScript配列セット
	
	cgstrSecondValueNm	= "valBusyo"						'部署リストボックスVALUE JavaScript格納配列名
	cgstrSecondTextNm = "txtBusyo"							'部署リストボックスTEXT JavaScript格納配列名
	cgstrSecondCountNm	= "cntBusyo"						'部署リストカウント JavaScript格納配列名
	call csMoveArray(apBusyoTbl,cgintSecond)				'配列セット(部署)
	call csMakeSecondArray(xTemp,apKigyoCnt,0,0,1,2)		'JavaScript配列セット
	
	cgstrSecondValueNm	= "valKanriKbn"						'管理区分リストボックスVALUE JavaScript格納配列名
	cgstrSecondTextNm = "txtKanriKbn"						'管理区分リストボックスTEXT JavaScript格納配列名
	cgstrSecondCountNm	= "cntKanriKbn"						'管理区分リストカウント JavaScript格納配列名
	call csMoveArray(apKanriKbnTbl,cgintSecond)				'配列セット(管理区分)
	call csMakeSecondArray(xTemp,apKigyoCnt,0,0,1,2)		'JavaScript配列セット
	
	cgstrSecondValueNm	= "valTenpo_N"						'店舗リストボックスVALUE JavaScript格納配列名
	cgstrSecondTextNm = "txtTenpo_N"						'店舗リストボックスTEXT JavaScript格納配列名
	cgstrSecondCountNm	= "cntTenpo_N"						'店舗リストカウント JavaScript格納配列名
	call csMoveArray(apKigyoTbl,cgintFirst)					'配列セット(企業)
	call csMoveArray(apTenpoTbl_N,cgintSecond)				'配列セット(店舗)
	call csMakeSecondArray(xTemp,apKigyoCnt,0,0,1,2)		'JavaScript配列セット
	
	cgstrSecondValueNm	= "valBusyo_N"						'部署リストボックスVALUE JavaScript格納配列名
	cgstrSecondTextNm = "txtBusyo_N"						'部署リストボックスTEXT JavaScript格納配列名
	cgstrSecondCountNm	= "cntBusyo_N"						'部署リストカウント JavaScript格納配列名
	call csMoveArray(apBusyoTbl_N,cgintSecond)				'配列セット(部署)
	call csMakeSecondArray(xTemp,apKigyoCnt,0,0,1,2)		'JavaScript配列セット
	
	cgstrSecondValueNm	= "valTenpo_S"						'店舗リストボックスVALUE JavaScript格納配列名
	cgstrSecondTextNm = "txtTenpo_S"						'店舗リストボックスTEXT JavaScript格納配列名
	cgstrSecondCountNm	= "cntTenpo_S"						'店舗リストカウント JavaScript格納配列名
	call csMoveArray(apKigyoTbl_S,cgintFirst)				'配列セット(企業)
	call csMoveArray(apTenpoTbl_S,cgintSecond)				'配列セット(店舗)
	call csMakeSecondArray(xTemp,apKigyoCnt+1,0,0,1,2)		'JavaScript配列セット

	call csChgSecondListValue
End Sub

Sub asCopyArrayAddBlank(ByVal vInArray(), ByRef rOutArray())
'************************************************************************
'*	関数名			: Sub asCopyArrayAddBlank
'*	機能概要		: リストボックスの先頭が空白になるように作成
'*	引数			: vInArray : 空白挿入前配列
'*					: rOutArray: 空白挿入後配列
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*				    : Rev 15.11.13 No15-053 エラー検知対応 by 力久
'************************************************************************
Dim xIdxK
Dim xIdxIn

On Error Resume Next

	xIdxIn=0


	For xIdxK = 0 To UBound(apKigyoTbl,2)
		ReDim Preserve rOutArray(2, xIdxK + xIdxIn)
		rOutArray(0, xIdxK + xIdxIn) = apKigyoTbl(0,xIdxK)
		rOutArray(1, xIdxK + xIdxIn) = 0
		rOutArray(2, xIdxK + xIdxIn) = ""
		' vInArrayの未投入INDEXの企業CD と OUT投入済みの企業CDを比較し、等しい間ループ
		Do While StrComp(CStr(vInArray(0,xIdxIn)), cstr(apKigyoTbl(0,xIdxK))) = 0
			If xIdxIn > UBound(vInArray,2) Then
				Exit Do
			End If
			Redim Preserve rOutArray(2, xIdxK + xIdxIn + 1)
			rOutArray(0, xIdxK + xIdxIn + 1) = vInArray(0, xIdxIn)
			rOutArray(1, xIdxK + xIdxIn + 1) = vInArray(1, xIdxIn)
			rOutArray(2, xIdxK + xIdxIn + 1) = vInArray(2, xIdxIn)
			xIdxIn = xIdxIn + 1
			If xIdxIn > UBound(vInArray,2) Then
				Exit Do
			End If
		Loop
	Next
End Sub

Sub asCopyArrayAddNoSelect(ByVal vInArray(), ByRef rOutArray())
'************************************************************************
'*	関数名			: Sub asCopyArrayAddNoSelect
'*	機能概要		: リストボックスの先頭がNOSELECT,選択なしになるように作成
'*	引数			: vInArray : NOSELECT,選択なし挿入前配列
'*					: rOutArray: NOSELECT,選択なし挿入後配列
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*				    : Rev 15.11.13 No15-053 エラー検知対応 by 力久
'************************************************************************
Dim xIdxK
Dim xIdxIn

On Error Resume Next

	xIdxIn=0
	For xIdxK = 0 To UBound(apKigyoTbl,2)
		ReDim Preserve rOutArray(2,xIdxK + xIdxIn)
		rOutArray(0, xIdxK + xIdxIn) = apKigyoTbl(0,xIdxK)
		rOutArray(1, xIdxK + xIdxIn) = "NOSELECT"
		rOutArray(2, xIdxK + xIdxIn) = "選択なし"
		
		' vInArrayの未投入INDEXの企業CD と OUT投入済みの企業CDを比較し、等しい間ループ
		Do While StrComp(cstr(vInArray(0,xIdxIn)),cstr(apKigyoTbl(0,xIdxK))) = 0
			If xIdxIn > UBound(vInArray,2) Then
				Exit Do
			End If
			Redim Preserve rOutArray(2,xIdxK + xIdxIn + 1)
			rOutArray(0, xIdxK + xIdxIn + 1) = vInArray(0, xIdxIn)
			rOutArray(1, xIdxK + xIdxIn + 1) = vInArray(1, xIdxIn)
			rOutArray(2, xIdxK + xIdxIn + 1) = vInArray(2, xIdxIn)
			xIdxIn = xIdxIn + 1
			If xIdxIn > UBound(vInArray,2) Then
				Exit Do
			End If
		Loop
	Next
End Sub

Sub asCopyKigyoArrayForSearchShain(ByRef rOutArray())
'************************************************************************
'*	関数名			: Sub asCopyKigyoArrayForSearchShain
'*	機能概要		: 従業員検索用の企業リストを作成
'*	引数			: rOutArray: 従業員検索用の企業リスト
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'************************************************************************
Dim xIdx
	ReDim Preserve rOutArray(1, xIdx)
	rOutArray(0, xIdx) = 0
	rOutArray(1, xIdx) = "選択なし"
	
	For xIdx = 0 To UBound(apKigyoTbl, 2)
		ReDim Preserve rOutArray(1, xIdx + 1)
		rOutArray(0, xIdx + 1) = apKigyoTbl(0, xIdx) 
		rOutArray(1, xIdx + 1) = apKigyoTbl(1, xIdx)
	Next
End Sub

'******
'*----- 配列初期化関連の関数群
'******

Sub asSetDefaultValue()
'************************************************************************
'*	関数名			: Sub asSetDefaultValue
'*	機能概要		: 従業員データの初期値を設定する
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.5.13  新規作成 by 吉村
'*					: Rev 11.9.6   検索条件保持対応、管理区分2,3追加対応 by 池松
'*					: Rev 12.1.11  No.303 新勤怠管理 by 吉村
'*					: Rev 15.6.8   応援交通費対応 by 吉村
'*                  : Rev 15.12.03 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
	ReDim apDataTbl(P_CON_COL_LAST,0)
	ReDim agstrKintaiK(P_CON_COL_KIHON_LAST,0)
	'企業CD
	apDataTbl(P_CON_COL_KIGYOCD, 0)			= agstrKigyoCd
	If afIsTMF611() Then
		apDataTbl(P_CON_COL_KIGYOCD, 0)		= apKigyoTbl(0,0)
	End If
	'社員CD
	apDataTbl(P_CON_COL_SHAINCD, 0)			= ""
	'社員区分
	apDataTbl(P_CON_COL_SHAINKBN, 0)		= "0"
	If apintTenpoKbn <> 1 Then
		apDataTbl(P_CON_COL_SHAINKBN, 0)	= "1"
	End If
	apDataTbl(P_CON_COL_ID, 0)				= "0"
	apDataTbl(P_CON_COL_SYAINNM, 0)			= ""
	apDataTbl(P_CON_COL_KANA, 0)			= ""
	apDataTbl(P_CON_COL_SEIBETSU, 0)		= "0"
	apDataTbl(P_CON_COL_KIKON, 0)			= "0"
	apDataTbl(P_CON_COL_KOUJO, 0)			= "0"
	apDataTbl(P_CON_COL_OUEN, 0)			= "0"
	apDataTbl(P_CON_COL_SHIFT, 0)			= "0"
	apDataTbl(P_CON_COL_SHUTTAIKIN, 0)		= "0"
	apDataTbl(P_CON_COL_BIRTHDAY, 0)		= ""
	apDataTbl(P_CON_COL_YUBIN, 0)			= ""
	apDataTbl(P_CON_COL_ADDRESS1, 0)		= ""
	apDataTbl(P_CON_COL_ADDRESS2, 0)		= ""
	apDataTbl(P_CON_COL_TEL, 0)				= ""
	apDataTbl(P_CON_COL_KEITAI, 0)			= ""
	apDataTbl(P_CON_COL_MAIL, 0)			= ""
	apDataTbl(P_CON_COL_NYUSYABI, 0)		= Left(cfSetDatetime(),10)
	apDataTbl(P_CON_COL_TAISYABI, 0)		= ""
	apDataTbl(P_CON_COL_TENPOKAISHI, 0)		= ""
	apDataTbl(P_CON_COL_TENPO, 0)			= SESSION("WK_BrcCD")
	apDataTbl(P_CON_COL_BUSYO, 0)			= apBusyoTbl(0,0)
	apDataTbl(P_CON_COL_TENPO_N, 0)			= "0"
	apDataTbl(P_CON_COL_BUSYO_N, 0)			= "0"
	apDataTbl(P_CON_COL_KYUYO, 0)			= "2"
	apDataTbl(P_CON_COL_TANKAKAISHI, 0)		= ""
	apDataTbl(P_CON_COL_DAILY, 0)			= "0"
	apDataTbl(P_CON_COL_KIHONTANKA, 0)		= "0"
	apDataTbl(P_CON_COL_TANKA1, 0)			= "0"
	apDataTbl(P_CON_COL_TANKA2, 0)			= "0"
	apDataTbl(P_CON_COL_TANKA3, 0)			= "0"
	apDataTbl(P_CON_COL_TANKA4, 0)			= "0"
	apDataTbl(P_CON_COL_UPKBN, 0)			= "0"
	apDataTbl(P_CON_COL_DAILY_N, 0)			= "0"
	apDataTbl(P_CON_COL_KIHONTANKA_N, 0)	= "0"
	apDataTbl(P_CON_COL_TANKA1_N, 0)		= "0"
	apDataTbl(P_CON_COL_TANKA2_N, 0)		= "0"
	apDataTbl(P_CON_COL_TANKA3_N, 0)		= "0"
	apDataTbl(P_CON_COL_TANKA4_N, 0)		= "0"
	apDataTbl(P_CON_COL_UPKBN_N, 0)			= "0"
	apDataTbl(P_CON_COL_KOUTSUHIKBN, 0)		= "0"
	apDataTbl(P_CON_COL_KOUTSUHI, 0)		= "0"
	'出勤区分0～7/出勤時間開始0～7/出勤時間終了0～7
	apDataTbl(P_CON_COL_SHUKKINKBN_SUN, 0)	= "1"
	apDataTbl(P_CON_COL_SHUKKIN_F_SUN, 0)	= "00:00"
	apDataTbl(P_CON_COL_SHUKKIN_T_SUN, 0)	= "00:00"
	apDataTbl(P_CON_COL_SHUKKINKBN_MON, 0)	= "1"
	apDataTbl(P_CON_COL_SHUKKIN_F_MON, 0)	= "00:00"
	apDataTbl(P_CON_COL_SHUKKIN_T_MON, 0)	= "00:00"
	apDataTbl(P_CON_COL_SHUKKINKBN_TUE, 0)	= "1"
	apDataTbl(P_CON_COL_SHUKKIN_F_TUE, 0)	= "00:00"
	apDataTbl(P_CON_COL_SHUKKIN_T_TUE, 0)	= "00:00"
	apDataTbl(P_CON_COL_SHUKKINKBN_WED, 0)	= "1"
	apDataTbl(P_CON_COL_SHUKKIN_F_WED, 0)	= "00:00"
	apDataTbl(P_CON_COL_SHUKKIN_T_WED, 0)	= "00:00"
	apDataTbl(P_CON_COL_SHUKKINKBN_THU, 0)	= "1"
	apDataTbl(P_CON_COL_SHUKKIN_F_THU, 0)	= "00:00"
	apDataTbl(P_CON_COL_SHUKKIN_T_THU, 0)	= "00:00"
	apDataTbl(P_CON_COL_SHUKKINKBN_FRI, 0)	= "1"
	apDataTbl(P_CON_COL_SHUKKIN_F_FRI, 0)	= "00:00"
	apDataTbl(P_CON_COL_SHUKKIN_T_FRI, 0)	= "00:00"
	apDataTbl(P_CON_COL_SHUKKINKBN_SAT, 0)	= "1"
	apDataTbl(P_CON_COL_SHUKKIN_F_SAT, 0)	= "00:00"
	apDataTbl(P_CON_COL_SHUKKIN_T_SAT, 0)	= "00:00"
	apDataTbl(P_CON_COL_SHUKKINKBN_SYU, 0)	= "1"
	apDataTbl(P_CON_COL_SHUKKIN_F_SYU, 0)	= "00:00"
	apDataTbl(P_CON_COL_SHUKKIN_T_SYU, 0)	= "00:00"
	'基本開始時間0～7/基本終了時間0～7/基本勤務時間0～7
	apDataTbl(P_CON_COL_BASE_F_SUN, 0)		= "00:00"
	apDataTbl(P_CON_COL_BASE_T_SUN, 0)		= "00:00"
	apDataTbl(P_CON_COL_BASEKINMU_SUN, 0)	= "8"
	apDataTbl(P_CON_COL_BASE_F_MON, 0)		= "00:00"
	apDataTbl(P_CON_COL_BASE_T_MON, 0)		= "00:00"
	apDataTbl(P_CON_COL_BASEKINMU_MON, 0)	= "8"
	apDataTbl(P_CON_COL_BASE_F_TUE, 0)		= "00:00"
	apDataTbl(P_CON_COL_BASE_T_TUE, 0)		= "00:00"
	apDataTbl(P_CON_COL_BASEKINMU_TUE, 0)	= "8"
	apDataTbl(P_CON_COL_BASE_F_WED, 0)		= "00:00"
	apDataTbl(P_CON_COL_BASE_T_WED, 0)		= "00:00"
	apDataTbl(P_CON_COL_BASEKINMU_WED, 0)	= "8"
	apDataTbl(P_CON_COL_BASE_F_THU, 0)		= "00:00"
	apDataTbl(P_CON_COL_BASE_T_THU, 0)		= "00:00"
	apDataTbl(P_CON_COL_BASEKINMU_THU, 0)	= "8"
	apDataTbl(P_CON_COL_BASE_F_FRI, 0)		= "00:00"
	apDataTbl(P_CON_COL_BASE_T_FRI, 0)		= "00:00"
	apDataTbl(P_CON_COL_BASEKINMU_FRI, 0)	= "8"
	apDataTbl(P_CON_COL_BASE_F_SAT, 0)		= "00:00"
	apDataTbl(P_CON_COL_BASE_T_SAT, 0)		= "00:00"
	apDataTbl(P_CON_COL_BASEKINMU_SAT, 0)	= "8"
	apDataTbl(P_CON_COL_BASE_F_SYU, 0)		= "00:00"
	apDataTbl(P_CON_COL_BASE_T_SYU, 0)		= "00:00"
	apDataTbl(P_CON_COL_BASEKINMU_SYU, 0)	= "8"
	'休憩開始時間0～7/休憩終了時間0～7
	apDataTbl(P_CON_COL_REST_F_SUN, 0)		= ""
	apDataTbl(P_CON_COL_REST_T_SUN, 0)		= ""
	apDataTbl(P_CON_COL_REST_F_MON, 0)		= ""
	apDataTbl(P_CON_COL_REST_T_MON, 0)		= ""
	apDataTbl(P_CON_COL_REST_F_TUE, 0)		= ""
	apDataTbl(P_CON_COL_REST_T_TUE, 0)		= ""
	apDataTbl(P_CON_COL_REST_F_WED, 0)		= ""
	apDataTbl(P_CON_COL_REST_T_WED, 0)		= ""
	apDataTbl(P_CON_COL_REST_F_THU, 0)		= ""
	apDataTbl(P_CON_COL_REST_T_THU, 0)		= ""
	apDataTbl(P_CON_COL_REST_F_FRI, 0)		= ""
	apDataTbl(P_CON_COL_REST_T_FRI, 0)		= ""
	apDataTbl(P_CON_COL_REST_F_SAT, 0)		= ""
	apDataTbl(P_CON_COL_REST_T_SAT, 0)		= ""
	apDataTbl(P_CON_COL_REST_F_SYU, 0)		= ""
	apDataTbl(P_CON_COL_REST_T_SYU, 0)		= ""
	'休憩開始時間2_0～7/休憩終了時間2～7
	apDataTbl(P_CON_COL_REST_F_SUN_2, 0)		= ""
	apDataTbl(P_CON_COL_REST_T_SUN_2, 0)		= ""
	apDataTbl(P_CON_COL_REST_F_MON_2, 0)		= ""
	apDataTbl(P_CON_COL_REST_T_MON_2, 0)		= ""
	apDataTbl(P_CON_COL_REST_F_TUE_2, 0)		= ""
	apDataTbl(P_CON_COL_REST_T_TUE_2, 0)		= ""
	apDataTbl(P_CON_COL_REST_F_WED_2, 0)		= ""
	apDataTbl(P_CON_COL_REST_T_WED_2, 0)		= ""
	apDataTbl(P_CON_COL_REST_F_THU_2, 0)		= ""
	apDataTbl(P_CON_COL_REST_T_THU_2, 0)		= ""
	apDataTbl(P_CON_COL_REST_F_FRI_2, 0)		= ""
	apDataTbl(P_CON_COL_REST_T_FRI_2, 0)		= ""
	apDataTbl(P_CON_COL_REST_F_SAT_2, 0)		= ""
	apDataTbl(P_CON_COL_REST_T_SAT_2, 0)		= ""
	apDataTbl(P_CON_COL_REST_F_SYU_2, 0)		= ""
	apDataTbl(P_CON_COL_REST_T_SYU_2, 0)		= ""
	'休憩開始時間3_0～7/休憩終了時間3～7
	apDataTbl(P_CON_COL_REST_F_SUN_3, 0)		= ""
	apDataTbl(P_CON_COL_REST_T_SUN_3, 0)		= ""
	apDataTbl(P_CON_COL_REST_F_MON_3, 0)		= ""
	apDataTbl(P_CON_COL_REST_T_MON_3, 0)		= ""
	apDataTbl(P_CON_COL_REST_F_TUE_3, 0)		= ""
	apDataTbl(P_CON_COL_REST_T_TUE_3, 0)		= ""
	apDataTbl(P_CON_COL_REST_F_WED_3, 0)		= ""
	apDataTbl(P_CON_COL_REST_T_WED_3, 0)		= ""
	apDataTbl(P_CON_COL_REST_F_THU_3, 0)		= ""
	apDataTbl(P_CON_COL_REST_T_THU_3, 0)		= ""
	apDataTbl(P_CON_COL_REST_F_FRI_3, 0)		= ""
	apDataTbl(P_CON_COL_REST_T_FRI_3, 0)		= ""
	apDataTbl(P_CON_COL_REST_F_SAT_3, 0)		= ""
	apDataTbl(P_CON_COL_REST_T_SAT_3, 0)		= ""
	apDataTbl(P_CON_COL_REST_F_SYU_3, 0)		= ""
	apDataTbl(P_CON_COL_REST_T_SYU_3, 0)		= ""
	
	apDataTbl(P_CON_COL_SHONINKBN, 0)		= "0"
	apDataTbl(P_CON_COL_KANRIKUBUN, 0)		= "0"
	apDataTbl(P_CON_COL_KANRIKUBUN2, 0)		= "0"
	apDataTbl(P_CON_COL_KANRIKUBUN3, 0)		= "0"
	apDataTbl(P_CON_COL_GEKKYU, 0)			= ""
	apDataTbl(P_CON_COL_GEKKYU_N, 0)		= ""
	apDataTbl(P_CON_COL_BIKO, 0)			= ""
	apDataTbl(P_CON_COL_HYOKA, 0)			= ""
	apDataTbl(P_CON_COL_KOUTSUHI_LIMIT, 0)	= "0"
	
	apDataTbl(P_CON_COL_KENSYUSYA_KUBUN, 0) = "0"
	apDataTbl(P_CON_COL_KENSYU_KANRYOBI, 0) = ""
	apDataTbl(P_CON_COL_KENSYU_KIKAN_SETTEI_KUBUN, 0) = "0"
	apDataTbl(P_CON_COL_KENSYU_KIKAN_KUBUN, 0) = "0"
	apDataTbl(P_CON_COL_KENSYU_KIKAN_GATUBI_KUBUN, 0) = "0"
	apDataTbl(P_CON_COL_KENSYU_KIKAN, 0) = ""
	
	apDataTbl(P_CON_COL_SHIFT_PATTERN_CD_0,0) = "-1"
	apDataTbl(P_CON_COL_SHIFT_PATTERN_CD_1,0) = "-1"
	apDataTbl(P_CON_COL_SHIFT_PATTERN_CD_2,0) = "-1"
	apDataTbl(P_CON_COL_SHIFT_PATTERN_CD_3,0) = "-1"
	apDataTbl(P_CON_COL_SHIFT_PATTERN_CD_4,0) = "-1"
	apDataTbl(P_CON_COL_SHIFT_PATTERN_CD_5,0) = "-1"
	apDataTbl(P_CON_COL_SHIFT_PATTERN_CD_6,0) = "-1"
	apDataTbl(P_CON_COL_SHIFT_PATTERN_CD_7,0) = "-1"
	
	apDataTbl(P_CON_COL_WORK_KEIKOKU_KBN_CD,0) = "-1"
	apDataTbl(P_CON_COL_JINKENHI_KEIKOKU_MAN,0) = 0
	apDataTbl(P_CON_COL_PASSPORT_KIGEN_F,0) = "0000/00/00"
	apDataTbl(P_CON_COL_PASSPORT_KIGEN_T,0) = "9999/99/99"
	apDataTbl(P_CON_COL_VISA_KIGEN_F,0) = "0000/00/00"
	apDataTbl(P_CON_COL_VISA_KIGEN_T,0) = "9999/99/99"
	apDataTbl(P_CON_COL_ZAIRYU_KIGEN_F,0) = "0000/00/00"
	apDataTbl(P_CON_COL_ZAIRYU_KIGEN_T,0) = "9999/99/99"
	apDataTbl(P_CON_COL_OUEN_OUENKOTUHI,0) = "0"
	apDataTbl(P_CON_COL_OUEN_KOTUHISHIHARAIMOTO,0) = "0"

    apDataTbl(P_CON_COL_KOUTSUHIKAISHI,0) = ""
	apDataTbl(P_CON_COL_KOUTSUHI_N,0) = "0"

	
	call asGetKintaiK()

End Sub

Sub asSetOuenTenpoDefaultValue()
'************************************************************************
'*	関数名			: Sub asSetOuenTenpoDefaultValue
'*	機能概要		: 応援先店舗データの初期値を設定する
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 12.4.11  新規作成 by 神田
'************************************************************************

	'全店舗応援
	apOuenTenpoDataCnt = 0
	Erase apOuenTenpoDataTbl

End Sub

Sub asCopyFromRequest(ByRef rListTbl())
'************************************************************************
'*	関数名			: Sub asCopyFromRequest
'*	機能概要		: Requestパラメータを従業員データにコピーする
'*	引数			: ByRef rListTbl：従業員データ(OUT)
'*	備考			:
'*	更新履歴		: Rev 11.5.13  新規作成 by 吉村
'*					: Rev 11.9.6   検索条件保持対応、管理区分2,3追加対応 by 池松
'*					: Rev 12.1.11  No.303 新勤怠管理 by 吉村
'*  		        : Rev 15.12.08 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
	ReDim rListTbl(P_CON_COL_LAST,0)
	ReDim agstrKintaiK(P_CON_COL_KIHON_LAST,0)
	rListTbl(P_CON_COL_KIGYOCD, 0)			= Request("hidKigyoCd")
	rListTbl(P_CON_COL_SHAINCD, 0)			= Request("hidShainCd")
	rListTbl(P_CON_COL_SHAINKBN, 0)		= Request("selShainKbn")
	rListTbl(P_CON_COL_ID, 0)				= Request("hidID")
	rListTbl(P_CON_COL_SYAINNM, 0)			= Request("hidShainNm")
	rListTbl(P_CON_COL_KANA, 0)			= Request("hidKana")
	rListTbl(P_CON_COL_SEIBETSU, 0)		= Request("selSeibetsu")
	rListTbl(P_CON_COL_KIKON, 0)			= Request("selKikon")
	rListTbl(P_CON_COL_KOUJO, 0)			= Request("selKoujo")
	rListTbl(P_CON_COL_OUEN, 0)			= Request("selOuen")
	rListTbl(P_CON_COL_SHIFT, 0)			= Request("selShift")
	rListTbl(P_CON_COL_SHUTTAIKIN, 0)		= Request("selShuttaikin")
	rListTbl(P_CON_COL_BIRTHDAY, 0)		= Request("hidBirthday")
	rListTbl(P_CON_COL_YUBIN, 0)			= Request("hidYubin")
	rListTbl(P_CON_COL_ADDRESS1, 0)		= Request("hidAddress1")
	rListTbl(P_CON_COL_ADDRESS2, 0)		= Request("hidAddress2")
	rListTbl(P_CON_COL_TEL, 0)				= Request("hidTel")
	rListTbl(P_CON_COL_KEITAI, 0)			= Request("hidKeitai")
	rListTbl(P_CON_COL_MAIL, 0)			= Request("hidMail")
	rListTbl(P_CON_COL_NYUSYABI, 0)		= Request("hidNyusyabi")
	rListTbl(P_CON_COL_TAISYABI, 0)		= Request("hidTaisyabi")
	rListTbl(P_CON_COL_TENPOKAISHI, 0)		= Request("selTenpoKaishi")
	rListTbl(P_CON_COL_TENPO, 0)			= Request("selTenpo")
	rListTbl(P_CON_COL_BUSYO, 0)			= Request("selBusyo")
	rListTbl(P_CON_COL_TENPO_N, 0)			= cfNullToDefault(Request("selTenpo_N"), "0")
	rListTbl(P_CON_COL_BUSYO_N, 0)			= cfNullToDefault(Request("selBusyo_N"), "0")
	rListTbl(P_CON_COL_KYUYO, 0)			= Request("selKyuyo")
	rListTbl(P_CON_COL_TANKAKAISHI, 0)		= Request("hidTankakaishi")
	rListTbl(P_CON_COL_DAILY, 0)			= Request("hidDaily")
	rListTbl(P_CON_COL_KIHONTANKA, 0)		= Request("hidKihonTanka")
	rListTbl(P_CON_COL_TANKA1, 0)			= Request("hidTanka1")
	rListTbl(P_CON_COL_TANKA2, 0)			= Request("hidTanka2")
	rListTbl(P_CON_COL_TANKA3, 0)			= Request("hidTanka3")
	rListTbl(P_CON_COL_TANKA4, 0)			= Request("hidTanka4")
	rListTbl(P_CON_COL_UPKBN, 0)			= Request("hidUpKbn")
	rListTbl(P_CON_COL_DAILY_N, 0)			= Request("hidDaily_N")
	rListTbl(P_CON_COL_KIHONTANKA_N, 0)	= Request("hidKihonTanka_N")
	rListTbl(P_CON_COL_TANKA1_N, 0)		= Request("hidTanka1_N")
	rListTbl(P_CON_COL_TANKA2_N, 0)		= Request("hidTanka2_N")
	rListTbl(P_CON_COL_TANKA3_N, 0)		= Request("hidTanka3_N")
	rListTbl(P_CON_COL_TANKA4_N, 0)		= Request("hidTanka4_N")
	rListTbl(P_CON_COL_UPKBN_N, 0)			= cfNullToDefault(Request("hidUpKbn_N"), "0")
	rListTbl(P_CON_COL_KOUTSUHIKBN, 0)		= Request("selKoutsuhiKbn")
	rListTbl(P_CON_COL_KOUTSUHI, 0)		= Request("hidKoutsuhi")
	'出勤区分0～7/出勤時間開始0～7/出勤時間終了0～7
	rListTbl(P_CON_COL_SHUKKINKBN_SUN, 0)	= Request("hidShukkinKbn_Sun")
	rListTbl(P_CON_COL_SHUKKIN_F_SUN, 0)	= cfCheckNullToDefault(Request("hidShukkin_F_Sun"), Request("hidShukkin_F_Sun"), "00:00")
	rListTbl(P_CON_COL_SHUKKIN_T_SUN, 0)	= cfCheckNullToDefault(Request("hidShukkin_F_Sun"), Request("hidShukkin_T_Sun"), "00:00")
	rListTbl(P_CON_COL_SHUKKINKBN_MON, 0)	= Request("hidShukkinKbn_Mon")
	rListTbl(P_CON_COL_SHUKKIN_F_MON, 0)	= cfCheckNullToDefault(Request("hidShukkin_F_Mon"), Request("hidShukkin_F_Mon"), "00:00")
	rListTbl(P_CON_COL_SHUKKIN_T_MON, 0)	= cfCheckNullToDefault(Request("hidShukkin_F_Mon"), Request("hidShukkin_T_Mon"), "00:00")
	rListTbl(P_CON_COL_SHUKKINKBN_TUE, 0)	= Request("hidShukkinKbn_Tue")
	rListTbl(P_CON_COL_SHUKKIN_F_TUE, 0)	= cfCheckNullToDefault(Request("hidShukkin_F_Tue"), Request("hidShukkin_F_Tue"), "00:00")
	rListTbl(P_CON_COL_SHUKKIN_T_TUE, 0)	= cfCheckNullToDefault(Request("hidShukkin_F_Tue"), Request("hidShukkin_T_Tue"), "00:00")
	rListTbl(P_CON_COL_SHUKKINKBN_WED, 0)	= Request("hidShukkinKbn_Wed")
	rListTbl(P_CON_COL_SHUKKIN_F_WED, 0)	= cfCheckNullToDefault(Request("hidShukkin_F_Wed"), Request("hidShukkin_F_Wed"), "00:00")
	rListTbl(P_CON_COL_SHUKKIN_T_WED, 0)	= cfCheckNullToDefault(Request("hidShukkin_F_Wed"), Request("hidShukkin_T_Wed"), "00:00")
	rListTbl(P_CON_COL_SHUKKINKBN_THU, 0)	= Request("hidShukkinKbn_Thu")
	rListTbl(P_CON_COL_SHUKKIN_F_THU, 0)	= cfCheckNullToDefault(Request("hidShukkin_F_Thu"), Request("hidShukkin_F_Thu"), "00:00")
	rListTbl(P_CON_COL_SHUKKIN_T_THU, 0)	= cfCheckNullToDefault(Request("hidShukkin_F_Thu"), Request("hidShukkin_T_Thu"), "00:00")
	rListTbl(P_CON_COL_SHUKKINKBN_FRI, 0)	= Request("hidShukkinKbn_Fri")
	rListTbl(P_CON_COL_SHUKKIN_F_FRI, 0)	= cfCheckNullToDefault(Request("hidShukkin_F_Fri"), Request("hidShukkin_F_Fri"), "00:00")
	rListTbl(P_CON_COL_SHUKKIN_T_FRI, 0)	= cfCheckNullToDefault(Request("hidShukkin_F_Fri"), Request("hidShukkin_T_Fri"), "00:00")
	rListTbl(P_CON_COL_SHUKKINKBN_SAT, 0)	= Request("hidShukkinKbn_Sat")
	rListTbl(P_CON_COL_SHUKKIN_F_SAT, 0)	= cfCheckNullToDefault(Request("hidShukkin_F_Sat"), Request("hidShukkin_F_Sat"), "00:00")
	rListTbl(P_CON_COL_SHUKKIN_T_SAT, 0)	= cfCheckNullToDefault(Request("hidShukkin_F_Sat"), Request("hidShukkin_T_Sat"), "00:00")
	rListTbl(P_CON_COL_SHUKKINKBN_SYU, 0)	= Request("hidShukkinKbn_Syu")
	rListTbl(P_CON_COL_SHUKKIN_F_SYU, 0)	= cfCheckNullToDefault(Request("hidShukkin_F_Syu"), Request("hidShukkin_F_Syu"), "00:00")
	rListTbl(P_CON_COL_SHUKKIN_T_SYU, 0)	= cfCheckNullToDefault(Request("hidShukkin_F_Syu"), Request("hidShukkin_T_Syu"), "00:00")
	'基本開始時間0～7/基本終了時間0～7/基本勤務時間0～7
	rListTbl(P_CON_COL_BASE_F_SUN, 0)		= Request("hidBase_F_Sun")
	rListTbl(P_CON_COL_BASE_T_SUN, 0)		= Request("hidBase_T_Sun")
	rListTbl(P_CON_COL_BASEKINMU_SUN, 0)	= cfNullToDefault(Request("hidBaseKinmu_Sun"), "8")
	rListTbl(P_CON_COL_BASE_F_MON, 0)		= Request("hidBase_F_Mon")
	rListTbl(P_CON_COL_BASE_T_MON, 0)		= Request("hidBase_T_Mon")
	rListTbl(P_CON_COL_BASEKINMU_MON, 0)	= cfNullToDefault(Request("hidBaseKinmu_Mon"), "8")
	rListTbl(P_CON_COL_BASE_F_TUE, 0)		= Request("hidBase_F_Tue")
	rListTbl(P_CON_COL_BASE_T_TUE, 0)		= Request("hidBase_T_Tue")
	rListTbl(P_CON_COL_BASEKINMU_TUE, 0)	= cfNullToDefault(Request("hidBaseKinmu_Tue"), "8")
	rListTbl(P_CON_COL_BASE_F_WED, 0)		= Request("hidBase_F_Wed")
	rListTbl(P_CON_COL_BASE_T_WED, 0)		= Request("hidBase_T_Wed")
	rListTbl(P_CON_COL_BASEKINMU_WED, 0)	= cfNullToDefault(Request("hidBaseKinmu_Wed"), "8")
	rListTbl(P_CON_COL_BASE_F_THU, 0)		= Request("hidBase_F_Thu")
	rListTbl(P_CON_COL_BASE_T_THU, 0)		= Request("hidBase_T_Thu")
	rListTbl(P_CON_COL_BASEKINMU_THU, 0)	= cfNullToDefault(Request("hidBaseKinmu_Thu"), "8")
	rListTbl(P_CON_COL_BASE_F_FRI, 0)		= Request("hidBase_F_Fri")
	rListTbl(P_CON_COL_BASE_T_FRI, 0)		= Request("hidBase_T_Fri")
	rListTbl(P_CON_COL_BASEKINMU_FRI, 0)	= cfNullToDefault(Request("hidBaseKinmu_Fri"), "8")
	rListTbl(P_CON_COL_BASE_F_SAT, 0)		= Request("hidBase_F_Sat")
	rListTbl(P_CON_COL_BASE_T_SAT, 0)		= Request("hidBase_T_Sat")
	rListTbl(P_CON_COL_BASEKINMU_SAT, 0)	= cfNullToDefault(Request("hidBaseKinmu_Sat"), "8")
	rListTbl(P_CON_COL_BASE_F_SYU, 0)		= Request("hidBase_F_Syu")
	rListTbl(P_CON_COL_BASE_T_SYU, 0)		= Request("hidBase_T_Syu")
	rListTbl(P_CON_COL_BASEKINMU_SYU, 0)	= cfNullToDefault(Request("hidBaseKinmu_Syu"), "8")
	'ｼﾌﾄﾊﾟﾀｰﾝCD
	rListTbl(P_CON_COL_SHIFT_PATTERN_CD_0, 0) = Request("hidShiftPattern_Sun")
	rListTbl(P_CON_COL_SHIFT_PATTERN_CD_1, 0) = Request("hidShiftPattern_Mon")
	rListTbl(P_CON_COL_SHIFT_PATTERN_CD_2, 0) = Request("hidShiftPattern_Tue")
	rListTbl(P_CON_COL_SHIFT_PATTERN_CD_3, 0) = Request("hidShiftPattern_Wed")
	rListTbl(P_CON_COL_SHIFT_PATTERN_CD_4, 0) = Request("hidShiftPattern_Thu")
	rListTbl(P_CON_COL_SHIFT_PATTERN_CD_5, 0) = Request("hidShiftPattern_Fri")
	rListTbl(P_CON_COL_SHIFT_PATTERN_CD_6, 0) = Request("hidShiftPattern_Sat")
	rListTbl(P_CON_COL_SHIFT_PATTERN_CD_7, 0) = Request("hidShiftPattern_Syu")
	'休憩開始時間1_0～7/休憩終了時間1_0～7
	rListTbl(P_CON_COL_REST_F_SUN, 0)		= Request("hidRest1_F_Sun")
	rListTbl(P_CON_COL_REST_T_SUN, 0)		= Request("hidRest1_T_Sun")
	rListTbl(P_CON_COL_REST_F_MON, 0)		= Request("hidRest1_F_Mon")
	rListTbl(P_CON_COL_REST_T_MON, 0)		= Request("hidRest1_T_Mon")
	rListTbl(P_CON_COL_REST_F_TUE, 0)		= Request("hidRest1_F_Tue")
	rListTbl(P_CON_COL_REST_T_TUE, 0)		= Request("hidRest1_T_Tue")
	rListTbl(P_CON_COL_REST_F_WED, 0)		= Request("hidRest1_F_Wed")
	rListTbl(P_CON_COL_REST_T_WED, 0)		= Request("hidRest1_T_Wed")
	rListTbl(P_CON_COL_REST_F_THU, 0)		= Request("hidRest1_F_Thu")
	rListTbl(P_CON_COL_REST_T_THU, 0)		= Request("hidRest1_T_Thu")
	rListTbl(P_CON_COL_REST_F_FRI, 0)		= Request("hidRest1_F_Fri")
	rListTbl(P_CON_COL_REST_T_FRI, 0)		= Request("hidRest1_T_Fri")
	rListTbl(P_CON_COL_REST_F_SAT, 0)		= Request("hidRest1_F_Sat")
	rListTbl(P_CON_COL_REST_T_SAT, 0)		= Request("hidRest1_T_Sat")
	rListTbl(P_CON_COL_REST_F_SYU, 0)		= Request("hidRest1_F_Syu")
	rListTbl(P_CON_COL_REST_T_SYU, 0)		= Request("hidRest1_T_Syu")
	'休憩開始時間2_0～7/休憩終了時間2_0～7
	rListTbl(P_CON_COL_REST_F_SUN_2, 0)		= Request("hidRest2_F_Sun")
	rListTbl(P_CON_COL_REST_T_SUN_2, 0)		= Request("hidRest2_T_Sun")
	rListTbl(P_CON_COL_REST_F_MON_2, 0)		= Request("hidRest2_F_Mon")
	rListTbl(P_CON_COL_REST_T_MON_2, 0)		= Request("hidRest2_T_Mon")
	rListTbl(P_CON_COL_REST_F_TUE_2, 0)		= Request("hidRest2_F_Tue")
	rListTbl(P_CON_COL_REST_T_TUE_2, 0)		= Request("hidRest2_T_Tue")
	rListTbl(P_CON_COL_REST_F_WED_2, 0)		= Request("hidRest2_F_Wed")
	rListTbl(P_CON_COL_REST_T_WED_2, 0)		= Request("hidRest2_T_Wed")
	rListTbl(P_CON_COL_REST_F_THU_2, 0)		= Request("hidRest2_F_Thu")
	rListTbl(P_CON_COL_REST_T_THU_2, 0)		= Request("hidRest2_T_Thu")
	rListTbl(P_CON_COL_REST_F_FRI_2, 0)		= Request("hidRest2_F_Fri")
	rListTbl(P_CON_COL_REST_T_FRI_2, 0)		= Request("hidRest2_T_Fri")
	rListTbl(P_CON_COL_REST_F_SAT_2, 0)		= Request("hidRest2_F_Sat")
	rListTbl(P_CON_COL_REST_T_SAT_2, 0)		= Request("hidRest2_T_Sat")
	rListTbl(P_CON_COL_REST_F_SYU_2, 0)		= Request("hidRest2_F_Syu")
	rListTbl(P_CON_COL_REST_T_SYU_2, 0)		= Request("hidRest2_T_Syu")
	'休憩開始時間3_0～7/休憩終了時間3_0～7
	rListTbl(P_CON_COL_REST_F_SUN_3, 0)		= Request("hidRest3_F_Sun")
	rListTbl(P_CON_COL_REST_T_SUN_3, 0)		= Request("hidRest3_T_Sun")
	rListTbl(P_CON_COL_REST_F_MON_3, 0)		= Request("hidRest3_F_Mon")
	rListTbl(P_CON_COL_REST_T_MON_3, 0)		= Request("hidRest3_T_Mon")
	rListTbl(P_CON_COL_REST_F_TUE_3, 0)		= Request("hidRest3_F_Tue")
	rListTbl(P_CON_COL_REST_T_TUE_3, 0)		= Request("hidRest3_T_Tue")
	rListTbl(P_CON_COL_REST_F_WED_3, 0)		= Request("hidRest3_F_Wed")
	rListTbl(P_CON_COL_REST_T_WED_3, 0)		= Request("hidRest3_T_Wed")
	rListTbl(P_CON_COL_REST_F_THU_3, 0)		= Request("hidRest3_F_Thu")
	rListTbl(P_CON_COL_REST_T_THU_3, 0)		= Request("hidRest3_T_Thu")
	rListTbl(P_CON_COL_REST_F_FRI_3, 0)		= Request("hidRest3_F_Fri")
	rListTbl(P_CON_COL_REST_T_FRI_3, 0)		= Request("hidRest3_T_Fri")
	rListTbl(P_CON_COL_REST_F_SAT_3, 0)		= Request("hidRest3_F_Sat")
	rListTbl(P_CON_COL_REST_T_SAT_3, 0)		= Request("hidRest3_T_Sat")
	rListTbl(P_CON_COL_REST_F_SYU_3, 0)		= Request("hidRest3_F_Syu")
	rListTbl(P_CON_COL_REST_T_SYU_3, 0)		= Request("hidRest3_T_Syu")
	
	rListTbl(P_CON_COL_SHONINKBN, 0)		= Request("hidShoninKbn")
	'管理区分
	rListTbl(P_CON_COL_KANRIKUBUN, 0)		= Request("selKanriKubun")
	If (IsNull(Request("selKanriKubun")) OR IsEmpty(Request("selKanriKubun")) OR Request("selKanriKubun") = "NOSELECT") Then
		rListTbl(P_CON_COL_KANRIKUBUN, 0)	= "0"
	End If
	rListTbl(P_CON_COL_KANRIKUBUN2, 0)		= Request("selKanriKubun2")
	If (IsNull(Request("selKanriKubun2")) OR IsEmpty(Request("selKanriKubun2")) OR Request("selKanriKubun2") = "NOSELECT") Then
		rListTbl(P_CON_COL_KANRIKUBUN2, 0)	= "0"
	End If
	rListTbl(P_CON_COL_KANRIKUBUN3, 0)		= Request("selKanriKubun3")
	If (IsNull(Request("selKanriKubun3")) OR IsEmpty(Request("selKanriKubun3")) OR Request("selKanriKubun3") = "NOSELECT") Then
		rListTbl(P_CON_COL_KANRIKUBUN3, 0)	= "0"
	End If
	
	rListTbl(P_CON_COL_GEKKYU, 0)			= Request("hidGekkyu")
	rListTbl(P_CON_COL_GEKKYU_N, 0)		= Request("hidGekkyu_N")
	rListTbl(P_CON_COL_BIKO, 0)			= Request("txtBiko")
	rListTbl(P_CON_COL_HYOKA, 0)			= Request("txtHyoka")
	rListTbl(P_CON_COL_KOUTSUHI_LIMIT, 0)	= Request("hidKoutsuhiLimit")
	
	rListTbl(P_CON_COL_KENSYUSYA_KUBUN, 0)				 = Request("rdoKensyusyaYesNo")
	If( cfNullToDefault(Request("dateKensyuKanryoDate_Y"),"") <> "" AND cfNullToDefault(Request("dateKensyuKanryoDate_M"),"") <> "" AND cfNullToDefault(Request("dateKensyuKanryoDate_D"),"") <> "" )Then
		rListTbl(P_CON_COL_KENSYU_KANRYOBI, 0)				 = Request("dateKensyuKanryoDate_Y") & "/" & Request("dateKensyuKanryoDate_M") & "/" & Request("dateKensyuKanryoDate_D")
	Else
		rListTbl(P_CON_COL_KENSYU_KANRYOBI, 0)				 = ""
	End If
	rListTbl(P_CON_COL_KENSYU_KIKAN_SETTEI_KUBUN, 0)	 = Request("rdoKensyukikanSettei")
	rListTbl(P_CON_COL_KENSYU_KIKAN_KUBUN, 0)			 = Request("rdoKensyuKikan")
	rListTbl(P_CON_COL_KENSYU_KIKAN_GATUBI_KUBUN, 0)	 = Request("GatuhiTanni")
	rListTbl(P_CON_COL_KENSYU_KIKAN, 0)				 = Request("KensyuKikan")
	
	agstrKintaiK(P_CON_COL_KIHON_SYAIN_KENSYU_KIKAN_KUBUN, 0)			 = Request("hidRdoKensyukikanKubun_FromKihonM_syain")
	agstrKintaiK(P_CON_COL_KIHON_SYAIN_KENSYU_KIKAN_GETUHI_KUBUN, 0)	 = Request("hidRdoKensyukikanGatuhiTanni_FromKihonM_syain")
	agstrKintaiK(P_CON_COL_KIHON_SYAIN_KENSYU_KIKAN, 0)					 = cfIIF(Request("hidKensyukikan_FromKihonM_syain") <> "" , Request("hidKensyukikan_FromKihonM_syain") , null )
	agstrKintaiK(P_CON_COL_KIHON_PART_KENSYU_KIKAN_KUBUN, 0)			 = Request("hidRdoKensyukikanKubun_FromKihonM_part")
	agstrKintaiK(P_CON_COL_KIHON_PART_KENSYU_KIKAN_GETUHI_KUBUN, 0)		 = Request("hidRdoKensyukikanGatuhiTanni_FromKihonM_part")
	agstrKintaiK(P_CON_COL_KIHON_PART_KENSYU_KIKAN, 0)					 = cfIIF(Request("hidKensyukikan_FromKihonM_part") <> "" , Request("hidKensyukikan_FromKihonM_part") , null )
	agstrKintaiK(P_CON_COL_KIHON_ARBEIT_KENSYU_KIKAN_KUBUN, 0)			 = Request("hidRdoKensyukikanKubun_FromKihonM_arbeit")
	agstrKintaiK(P_CON_COL_KIHON_ARBEIT_KENSYU_KIKAN_GETUHI_KUBUN, 0)	 = Request("hidRdoKensyukikanGatuhiTanni_FromKihonM_arbeit")
	agstrKintaiK(P_CON_COL_KIHON_ARBEIT_KENSYU_KIKAN, 0)				 = cfIIF(Request("hidKensyukikan_FromKihonM_arbeit") <> "" , Request("hidKensyukikan_FromKihonM_arbeit") , null )
	
	rListTbl(P_CON_COL_WORK_KEIKOKU_KBN_CD,0)							 = cfNullToDefault( Request("selRodoJikanKeikokuKubun"),0)			'[労働時間警告管理設定CD]
	rListTbl(P_CON_COL_JINKENHI_KEIKOKU_MAN,0)							 = cfNullToDefault( Request("txtJinkenhiKeikokuKin") , 0 )			'[人件費警告金額_万円]
	rListTbl(P_CON_COL_PASSPORT_KIGEN_F,0)								 = Request("hidPassportKigen_F")									'[パスポート有効期間開始]
	rListTbl(P_CON_COL_PASSPORT_KIGEN_T,0)								 = Request("hidPassportKigen_T")									'[パスポート有効期間終了]
	rListTbl(P_CON_COL_VISA_KIGEN_F,0)									 = Request("hidVisaKigen_F")										'[ビザ有効期間開始]
	rListTbl(P_CON_COL_VISA_KIGEN_T,0)									 = Request("hidVisaKigen_T")										'[ビザ有効期間終了]
	rListTbl(P_CON_COL_ZAIRYU_KIGEN_F,0)								 = Request("hidZairyuKikan_F")										'[在留有効期間開始]
	rListTbl(P_CON_COL_ZAIRYU_KIGEN_T,0)								 = Request("hidZairyuKikan_T")										'[在留有効期間終了]

    rListTbl(P_CON_COL_OUEN_OUENKOTUHI,0)                               = Request("txtOuenKotsuhi")                                        '[応援交通費]
    rListTbl(P_CON_COL_OUEN_KOTUHISHIHARAIMOTO,0)                       = Request("hidrdoShiharai")                                        '[交通費支払元]

    rListTbl(P_CON_COL_KOUTSUHIKAISHI,0)                                = Request("hidKotsuhiKaishi")                                     '[新交通費開始日]
    rListTbl(P_CON_COL_KOUTSUHI_N,0)                                    = Request("hidKoutsuhi_N")                                        '[新交通費]


End Sub

Sub asCopyOuenTenpoFromRequest()
'************************************************************************
'*	関数名			: Sub asCopyOuenTenpoFromRequest
'*	機能概要		: Requestパラメータを応援先店舗データにコピーする
'*	引数			: 無し
'*	備考			: apOuenTenpoDataCnt：応援先店舗の件数をセットする（全店舗応援の場合は０件）
'*	                : apOuenTenpoDataTbl：応援先店舗のデータをセットする
'*	更新履歴		: Rev 12.4.11  新規作成 by 神田
'*                  : Rev 15.6.8   応援交通費対応 by 田中
'************************************************************************
Dim xIdx                        '店舗毎情報取得Index
Dim xIdx2                       '明細行用Index
Dim xAllTenpoOuenCheck          '全店舗チェック
Dim xTenpoOuenCheck             '店舗チェック
Dim xTenpoOuenKotsuhi           '応援交通費
Dim xTenpoShiharaimoto          '交通費支払元
Dim xTourokuArray               '選択店舗格納用配列
Dim xTourokuKotsuhiArray        '選択店舗応援交通費格納用配列
Dim xTourokuShiharaimotoArray   '選択店舗交通費支払元格納用配列
Dim xGetCntFlg                  '取得件数判定ﾌﾗｸﾞ
Dim xGaitou                     '選択店舗該当ﾌﾗｸﾞ
Dim xGaitouCnt                  '選択店舗該当件数
Dim xFcOwnerIndex               'FC用Index

	'全店舗応援チェック・店舗応援チェック
	xAllTenpoOuenCheck = CStr(Trim(Request("chkAllTenpoOuen")))
	xTenpoOuenCheck    = CStr(Trim(Request("chkTenpoOuen")))
    xTenpoOuenKotsuhi   = apDataTbl(P_CON_COL_OUEN_OUENKOTUHI,0)
    xTenpoShiharaimoto = apDataTbl(P_CON_COL_OUEN_KOTUHISHIHARAIMOTO,0)
    xGetCntFlg = 0

	If xAllTenpoOuenCheck = "1" Or xTenpoOuenCheck = "" Then
		'全店舗応援
		apOuenTenpoDataCnt = 0
		Erase apOuenTenpoDataTbl
	Else
		'指定店舗応援
		If InStr(1, xTenpoOuenCheck, ",") > 0 Then
		'複数ある
			xTourokuArray = Split(xTenpoOuenCheck, ",")
			xTourokuKotsuhiArray = Split(xTenpoOuenKotsuhi, ",")
			xTourokuShiharaimotoArray = Split(xTenpoShiharaimoto, ",")
            If UBound(xTourokuKotsuhiArray, 1) <> UBound(xTourokuShiharaimotoArray, 1) Then
                xGetCntFlg = 1
            End If
			'件数
			apOuenTenpoDataCnt = Ubound(xTourokuArray, 1) + 1
			'データ
			ReDim apOuenTenpoDataTbl(P_CON_OUEN_LAST, Ubound(xTourokuArray, 1))
            xGaitouCnt = 0
            xGaitou = 0
            '本部とｼﾞｰｻﾞｰで取得indexが1つずれるため、ﾛｸﾞｲﾝ判定
	        If afIsTMF611() Then
		        xFcOwnerIndex = 1
            Else
		        xFcOwnerIndex = 0
	        End If
			For xIdx2 = 0 To Ubound(xTourokuArray, 1)
                For xIdx = 0 To apTenpoCnt - 1
                    If CStr(Trim(xTourokuArray(xIdx2))) = CStr(apTenpoTbl(0 + xFcOwnerIndex, xIdx)) Then
                        If xGaitou = 0 Then
				            apOuenTenpoDataTbl(P_CON_OUEN_KIGYOCD, xIdx2) = Request("hidKigyoCd")
				            apOuenTenpoDataTbl(P_CON_OUEN_SHAINCD, xIdx2) = Request("hidShainCd")
				            apOuenTenpoDataTbl(P_CON_OUEN_OUENTENPOCD, xIdx2) = Trim(xTourokuArray(xGaitouCnt))
                            If xGetCntFlg = 0 Then
    				            apOuenTenpoDataTbl(P_CON_OUEN_OUENKOTSUHI, xIdx2) = Trim(xTourokuKotsuhiArray(xIdx))
                            Else
	    			            apOuenTenpoDataTbl(P_CON_OUEN_OUENKOTSUHI, xIdx2) = Trim(xTourokuKotsuhiArray(xGaitouCnt))
                            End If
				            apOuenTenpoDataTbl(P_CON_OUEN_KOTSUHISIHARAIMOTO, xIdx2) = CStr(Trim(Request("rdoShiharai_" & xIdx)))
                            xGaitouCnt = xGaitouCnt + 1
                            xGaitou = 1
                        End If
                    End If
			    Next
                xGaitou = 0
			Next
		Else
		'一つしかない
			'件数
			apOuenTenpoDataCnt = 1
			'データ
			ReDim apOuenTenpoDataTbl(P_CON_OUEN_LAST, 0)
			apOuenTenpoDataTbl(P_CON_OUEN_KIGYOCD, 0) = Request("hidKigyoCd")
			apOuenTenpoDataTbl(P_CON_OUEN_SHAINCD, 0) = Request("hidShainCd")
			apOuenTenpoDataTbl(P_CON_OUEN_OUENTENPOCD, 0) = xTenpoOuenCheck
			apOuenTenpoDataTbl(P_CON_OUEN_OUENKOTSUHI, 0) = xTenpoOuenKotsuhi
			xTourokuShiharaimotoArray = Split(xTenpoShiharaimoto, ",")
            '本部とｼﾞｰｻﾞｰで取得indexが1つずれるため、ﾛｸﾞｲﾝ判定
	        If afIsTMF611() Then
		        xFcOwnerIndex = 1
            Else
		        xFcOwnerIndex = 0
	        End If
            For xIdx = 0 To apTenpoCnt - 1
                If CStr(xTenpoOuenCheck) = CStr(apTenpoTbl(0 + xFcOwnerIndex, xIdx)) Then
			        apOuenTenpoDataTbl(P_CON_OUEN_KOTSUHISIHARAIMOTO, 0) = CStr(Trim(Request("rdoShiharai_" & xIdx)))
                End If
            Next
		End If
	End If

End Sub

Sub asInisializeDatas()
'************************************************************************
'*	関数名			: Sub asInisializeDatas
'*	機能概要		: 社員区分、性別、既婚区分、控除区分、ｼﾌﾄﾗﾝｸ、応援区分、出退勤管理区分、交通費区分の初期化
'*	引数			: なし
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'************************************************************************
	'社員区分
	If apintTenpoKbn = 1 Then
		ReDim apShainKbnTbl(1,2)
		apShainKbnTbl(0,0) = 0
		apShainKbnTbl(0,1) = 1
		apShainKbnTbl(0,2) = 2
		apShainKbnTbl(1,0) = "社員"
		apShainKbnTbl(1,1) = "パート"
		apShainKbnTbl(1,2) = "アルバイト"
	Else
		ReDim apShainKbnTbl(1,1)
		apShainKbnTbl(0,0) = 1
		apShainKbnTbl(0,1) = 2
		apShainKbnTbl(1,0) = "パート"
		apShainKbnTbl(1,1) = "アルバイト"
	End If
	'性別
	apSeibetsuTbl(0,0) = 0 
	apSeibetsuTbl(0,1) = 1
	apSeibetsuTbl(1,0) = "男" 
	apSeibetsuTbl(1,1) = "女" 
	'既婚区分
	apKikonKbnTbl(0,0) = 0
	apKikonKbnTbl(0,1) = 1
	apKikonKbnTbl(1,0) = "未婚"
	apKikonKbnTbl(1,1) = "既婚"
	'控除区分
	apKoujoKbnTbl(0,0) = 0
	apKoujoKbnTbl(0,1) = 1
	apKoujoKbnTbl(1,0) = "無"
	apKoujoKbnTbl(1,1) = "有"
	'ｼﾌﾄﾗﾝｸ
	apShiftRankTbl(0,0) = 0
	apShiftRankTbl(0,1) = 1
	apShiftRankTbl(0,2) = 2
	apShiftRankTbl(1,0) = "Ａ"
	apShiftRankTbl(1,1) = "Ｂ"
	apShiftRankTbl(1,2) = "Ｃ"
	'応援区分
	apOuenKbnTbl(0,0) = 0
	apOuenKbnTbl(0,1) = 1
	apOuenKbnTbl(1,0) = "無"
	apOuenKbnTbl(1,1) = "有"
	'出退勤管理区分
	apShuttaikinKbnTbl(0,0) = 0
	apShuttaikinKbnTbl(0,1) = 1
	apShuttaikinKbnTbl(1,0) = "出退勤管理"
	apShuttaikinKbnTbl(1,1) = "出勤管理"
	'交通費区分
	apKoutsuhiKbnTbl(0,0) = 0
	apKoutsuhiKbnTbl(0,1) = 1
	apKoutsuhiKbnTbl(0,2) = 2
	apKoutsuhiKbnTbl(1,0) = "月単位"
	apKoutsuhiKbnTbl(1,1) = "日単位"
	apKoutsuhiKbnTbl(1,2) = "日単位(上限あり)"
	'単価UP適用区分
	apUpKbnTbl(0,0) = 0
	apUpKbnTbl(0,1) = 1
	apUpKbnTbl(0,2) = 2
	apUpKbnTbl(1,0) = "基本設定に準拠"
	apUpKbnTbl(1,1) = "単価UP適用する"
	apUpKbnTbl(1,2) = "単価UP適用しない"
End Sub

'******
'*----- 締日チェック
'******

Function afCheckShime(ByVal vDateType)
'************************************************************************
'*	関数名			: Function afCheckShime
'*	機能概要		: 締日チェック
'*  引数　　　　　　: ByVal vDateType   :対象日付(0:新単価開始日/1:新交通費開始日)
'*	戻り値			: True:チェックOK、False:チェックNG
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'*                  : Rev 15.8.17  №15_035 店舗ごとに部署作成・時間表記対応  CInt→CLng対応 by 藤本
'*				    : Rev 15.11.13 No15-053 エラー検知対応 by 力久
'*                  : Rev 15.12.03 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim apstrTenpoKaishi
Dim apstrKaishiDate

Dim apstrTankaGatudo
Dim apstrTankaGatudoPA
Dim apstrShimeDay
Dim apstrTempDay
Dim i
	
	afCheckShime = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afCheckShime = True
		Exit Function
	End If

    If (vDateType = P_DATE_TYPE_TANKA) Then
        apstrKaishiDate = Request("hidTankaKaishi")
    Else
        apstrKaishiDate = Request("hidKotsuhiKaishi")
    End If
	
	If (apstrKaishiDate = "") Then
		afCheckShime = True
		Exit Function
	End If
	
	apstrTenpoKaishi = Request("selTenpoKaishi")
	
	If apstrTenpoKaishi = "" Then
		apstrTenpoKaishi = "9999/01/01"
	End If
	
	'新単価開始日(or新交通費開始日)の店舗を取得
	If cDate(apstrKaishiDate) >= cDate(apstrTenpoKaishi) Then
		aglngTenpoCd = Request("selTenpo_N")
	Else
		aglngTenpoCd = Request("selTenpo")
	End If
	
	'締ファイル取得
	If Not(asGetShimeF()) Then
		Exit Function
	End If
	
	'M_勤怠基本取得
	If Not(asGetKintaiK()) Then
		Exit Function
	End If
	
	'締日,月度取得
	'企業、店舗で遅いほうの締日を取得する。新単価開始日(or新交通費開始日)の月度を同時に取得
	agstrLastShime = "0001/01/01"
	
	For i = 0 to CLng(aglngShimeCnt) - 1
		If agstrShime(0,i) <> "0" Then
			call csGetGetudoDate(agstrShime(0,i),CLng(agstrKintaiK(0,0)),CLng(agstrKintaiK(1,0)),apstrTempDay,apstrShimeDay)		'月度開始日･終了日取得
			If cDate(apstrShimeDay) > cDate(agstrLastShime) Then
				agstrLastShime = apstrShimeDay
			End If
		End If
	next
	
	'月度取得
	Call csGetGetudo(apstrKaishiDate,CLng(agstrKintaiK(0,0)),CLng(agstrKintaiK(1,0)),agstrTankaGatudo)
	
	'締集計ファイル取得
	If Not(asGetShimeShukeiF()) Then
		Exit Function
	End If
	
	'社員の勤怠締集計ファイルが存在する場合はエラー
	If aglngShimeShukeiCnt > 0 Then
		Exit Function
	End If
	
	'新単価開始日(or新交通費開始日)がB_勤怠締Fの締日以前はエラー 
	If agstrLastShime <> "0001/01/01" Then
		If cDate(agstrLastShime) >= cDate(apstrKaishiDate) Then
			Exit Function
		End If
	End If
	
	afCheckShime = True
	
End Function


Function afCheckNewKaishi_Gatsudo(ByVal vDateType)
'************************************************************************
'*  関数名　　　　　: Function afCheckNewKaishi_Gatsudo
'*  機能概要　　　　: 新単価開始日(or新交通費開始日)チェック
'*  引数　　　　　　: ByVal vDateType   :対象日付(0:新単価開始日/1:新交通費開始日)
'*  戻り値　　　　　: True:チェックOK、False:チェックNG
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 12.10.17 新規作成 by 神田
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'*                  : Rev 15.12.03 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xTenpoKaishi
Dim xKaishiDate
Dim xTenpoCode
Dim xSql
Dim xCount
Dim xData()
Dim xHiduke
Dim xResultCode



	afCheckNewKaishi_Gatsudo = False

    If (vDateType = P_DATE_TYPE_TANKA) Then
        xKaishiDate = Request("hidTankaKaishi")
    Else
        xKaishiDate = Request("hidKotsuhiKaishi")
    End If


	'新単価開始日(or新交通費開始日)が入力されていない場合は、処理終了
	If (xKaishiDate = "") Then
		afCheckNewKaishi_Gatsudo = True
		Exit Function
	End If

	'新単価開始日かつ月給以外の場合は、処理終了
	If CStr(Request("selKyuyo")) <> "0" And (vDateType = P_DATE_TYPE_TANKA) Then
		afCheckNewKaishi_Gatsudo = True
		Exit Function
	End If

    '新交通費開始日かつ交通費区分が月単位以外の場合は、処理終了
    If CStr(Request("selKoutsuhiKbn")) <> "0" And (vDateType = P_DATE_TYPE_KOTSUHI) Then
		afCheckNewKaishi_Gatsudo = True
		Exit Function
	End If

	'新店舗開始日・新単価開始日(or新交通費開始日)をセット
	xTenpoKaishi = Request("selTenpoKaishi")
	If xTenpoKaishi = "" Then
		xTenpoKaishi = "9999/01/01"
	End If

	'新単価開始日(or新交通費開始日)時点での店舗CDを取得
	If cDate(xKaishiDate) >= cDate(xTenpoKaishi) Then
		xTenpoCode = Request("selTenpo_N")
	Else
		xTenpoCode = Request("selTenpo")
	End If

	'M_勤怠基本を取得
	xSql = ""
	xSql = xSql & " SELECT "
	If Request("selShainKbn") = "0" Then
		'社員を選択した場合
		xSql = xSql & "  締日 "
	Else
		'パート、アルバイトを選択した場合
		xSql = xSql & "  締日PA "
	End If

	xSql = xSql & "   FROM VM_店舗別勤怠設定 "
	xSql = xSql & "  WHERE 企業CD = " & agstrKigyoCd
	xSql = xSql & "    AND 店舗CD = " & xTenpoCode

    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCount, xData, "afCheckNewKaishi_Gatsudo(config_shain.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			agstrMessage = MSG_ERR001
        Else
			agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select

	'日にちを設定
	If CStr(xData(0,0)) = "99" Then
		'締日が月末の場合
		xHiduke = "01"
	Else
		'締日が月末以外
		xHiduke = CLng(xData(0,0)) + 1
		xHiduke = Right("0" & xHiduke, 2)
	End If

	'新単価開始日(or新交通費開始日)の日と月度開始日の日を比較
	If CStr(Right(xKaishiDate, 2)) <> CStr(xHiduke) Then
		'エラー
        If (vDateType = P_DATE_TYPE_TANKA) Then
		    agstrMessage = "月給の場合、新単価開始日は月度開始日しか入力出来ません。"
        Else
		    agstrMessage = "交通費支給が月単位の場合、新交通費開始日は月度開始日しか入力出来ません。"
        End If
		Exit Function
	End If



	afCheckNewKaishi_Gatsudo = True

End Function


Function afSaiKeisanTaisho()
'************************************************************************
'*  関数名　　　　　: Function afSaiKeisanTaisho
'*  機能概要　　　　: 再計算対象チェック処理
'*  引数　　　　　　: なし
'*  戻り値　　　　　: True:再計算対象あり、False:再計算対象なし
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 15.12.03 新規作成 by 佐藤
'************************************************************************
Dim xGatudo
Dim xStartDay
Dim xEndDay

Dim xSql
Dim xCount
Dim xData()
Dim xParameterList
Dim xResultCode
Dim xIdx
Dim xResult

    afSaiKeisanTaisho = False

    Redim apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_OUEN_KOTSUHI,P_ROW_ZENZENGETU)

    '■社員データ取得
    If Not(afGetShainData(apDataTbl_before)) Then
	    Exit Function
    End If 

    'Request項目をapDataTbl_after()にセット
	Call asCopyFromRequest(apDataTbl_after)


    '■項目変更チェック
    '============================人件費============================
    Call afItemCheck_Jinkenhi()

    '============================交通費============================
    Call afItemCheck_Kotsuhi()

    '============================所属変更============================
    Call afItemCheck_Shozoku()

    '============================応援交通費============================
    aplngSaikeisanKbn_OuenKotsuhi = P_SAIKEISAN_KBN_KOTSUHI
    '応援可能先店舗タブを押下してない場合は再計算対象外
    If Trim(Request("hidOuenTabPush")) = "False" Then
	    If (afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_OUEN,0)),Clng(apDataTbl_after(P_CON_COL_OUEN,0)))) Then
            '変更項目なし
            aplngSaikeisanKbn_OuenKotsuhi = P_SAIKEISAN_KBN_TAISHOGAI   
        End If
    End If

    '全項目変更なしなら処理を抜ける
    If (aplngSaikeisanKbn_Jinkenhi = P_SAIKEISAN_KBN_TAISHOGAI) And (aplngSaikeisanKbn_Kotsuhi = P_SAIKEISAN_KBN_TAISHOGAI) And _
       (aplngSaikeisanKbn_Shozoku = P_SAIKEISAN_KBN_TAISHOGAI) And (aplngSaikeisanKbn_OuenKotsuhi = P_SAIKEISAN_KBN_TAISHOGAI) Then
        Exit Function
    End If


    '■月度データ取得
    If Not(afGetGetsudoData()) Then
        Exit Function
    End If


    Set xParameterList = New ParameterList

    '月度ごとに再計算判定処理
    For xIdx = 0 To 2
       xParameterList.Clear()

        '■勤怠締めチェック（B_勤怠締集計F）
	    xSql = " SELECT "
		xSql = xSql & "  企業CD "
	    xSql = xSql & "   FROM B_勤怠締集計F "
	    xSql = xSql & "  WHERE 企業CD = ?"
	    xSql = xSql & "    AND 社員CD = ?"
	    xSql = xSql & "    AND 年月 = ?"
        Call xParameterList.AddNumeric(agstrKigyoCd, 8, 0)   '企業CD, Numeric(8)
        Call xParameterList.AddNumeric(agstrShainCd, 8, 0)   '社員CD, Numeric(8)
        Call xParameterList.AddVarchar(apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO,xIdx), 7)      '年月,   Varchar(7)

        'SQL実行
        xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afSaiKeisanTaisho(config_shain.asp)", SESSION("PROCID"), apblnConst_DebugMode)        
        Select Case xResultCode
        Case SQL_SUCCESS
            'データが存在する場合はその月度は再計算対象外となる
            apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_JINKENHI,xIdx) = P_SAIKEISAN_KBN_TAISHOGAI    '0：対象外
            apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_KOTSUHI,xIdx) = P_SAIKEISAN_KBN_TAISHOGAI
            apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_SHOZOKU,xIdx) = P_SAIKEISAN_KBN_TAISHOGAI
            apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_TENPO_JINKENHI,xIdx) = P_SAIKEISAN_KBN_TAISHOGAI
            apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_TENPO_KOTSUHI,xIdx) = P_SAIKEISAN_KBN_TAISHOGAI
            apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_OUEN_KOTSUHI,xIdx) = P_SAIKEISAN_KBN_TAISHOGAI
            
        Case SQL_DATA_NONE

            xParameterList.Clear()

            '■再計算対象チェック（B_勤怠再計算対象）
	        xSql = " SELECT "
		    xSql = xSql & "  ISNULL(SUM(再計算対象区分),0) "
	        xSql = xSql & "   FROM B_勤怠再計算対象 "
	        xSql = xSql & "  WHERE 企業CD = ?"
	        xSql = xSql & "    AND 社員CD = ?"
	        xSql = xSql & "    AND 対象月度 = ?"
	        xSql = xSql & "    AND 入力元区分 = ?"
            Call xParameterList.AddNumeric(agstrKigyoCd, 8, 0)      '企業CD, Numeric(8)
            Call xParameterList.AddNumeric(agstrShainCd, 8, 0)      '社員CD, Numeric(8)
            Call xParameterList.AddVarchar(apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO,xIdx), 7)      '対象月度,   Varchar(7)
            Call xParameterList.AddNumeric(P_NYURYOKUMOTO_KBN, 2, 0)   '入力元区分, Numeric(1)

            'SQL実行
            xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xResult, "afSaiKeisanTaisho(config_shain.asp)", SESSION("PROCID"), apblnConst_DebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
                'データが存在する場合はその月度は再計算対象外となる
                xResult = Right("000" & Cstr(xResult),3)
                '100の位：所属変更    
                If (Left(xResult,1) = 1) Then
                    apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_SHOZOKU,xIdx) = P_SAIKEISAN_KBN_TAISHOGAI         '0：対象外
                End If
                '10の位：交通費
                If (Mid(xResult,2,1) = 1) Then
                    apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_KOTSUHI,xIdx) = P_SAIKEISAN_KBN_TAISHOGAI         '0：対象外
                    apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_TENPO_KOTSUHI,xIdx) = P_SAIKEISAN_KBN_TAISHOGAI   '0：対象外
                    apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_OUEN_KOTSUHI,xIdx) = P_SAIKEISAN_KBN_TAISHOGAI
                End If
                '1の位：人件費
                If (Right(xResult,1) = 1) Then
                    apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_JINKENHI,xIdx) = P_SAIKEISAN_KBN_TAISHOGAI        '0：対象外
                    apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_TENPO_JINKENHI,xIdx) = P_SAIKEISAN_KBN_TAISHOGAI  '0：対象外
                End If

           Case SQL_DATA_NONE
           Case Else
                'SQL_NG
                If cfSystemRetryPossible(xResultCode) Then
	                agstrMessage = MSG_ERR001
                Else
	                agstrMessage = MSG_ERR057
                End If
                Set xParameterList = Nothing
                Exit Function
            End Select

        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
	            agstrMessage = MSG_ERR001
            Else
	            agstrMessage = MSG_ERR057
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
    Next

    Set xParameterList = Nothing


    '月度ごとに項目判定処理
    For xIdx = 0 To 2

        '============================人件費============================
        If (apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_JINKENHI,xIdx) <> P_SAIKEISAN_KBN_TAISHOGAI) Then
            '項目ごとに判定処理
            If (afSaiKeisanTaisho_Jinkenhi(xIdx)) Then
                '再計算対象なしの場合は、『人件費』に対象外をセット
                apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_JINKENHI,xIdx) = P_SAIKEISAN_KBN_TAISHOGAI
            Else
                '再計算対象ありの場合は、『店舗変更（人件費）』に対象外をセット（影響チェックを行う必要がないため）
                apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_TENPO_JINKENHI,xIdx) = P_SAIKEISAN_KBN_TAISHOGAI
            End If
        End If
        
        '============================交通費============================
        If (apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_KOTSUHI,xIdx) <> P_SAIKEISAN_KBN_TAISHOGAI) Then
            '項目ごとに判定処理
            If (afSaiKeisanTaisho_Kotsuhi(xIdx)) Then
                '再計算対象なしの場合は、『交通費』に対象外をセット
                apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_KOTSUHI,xIdx) = P_SAIKEISAN_KBN_TAISHOGAI
            Else
                '再計算対象ありの場合は、『店舗変更（交通費）』『応援交通費』に対象外をセット（影響チェックを行う必要がないため）
                apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_TENPO_KOTSUHI,xIdx) = P_SAIKEISAN_KBN_TAISHOGAI
                apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_OUEN_KOTSUHI,xIdx) = P_SAIKEISAN_KBN_TAISHOGAI

            End If
        End If

        '============================所属============================
        If (apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_SHOZOKU,xIdx) <> P_SAIKEISAN_KBN_TAISHOGAI) Then
            '項目ごとに判定処理
            If (afKaishibi_Check(xIdx,P_CON_COL_TENPOKAISHI)) Then
                '再計算対象なしの場合は、『所属』に対象外をセット
                apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_SHOZOKU,xIdx) = P_SAIKEISAN_KBN_TAISHOGAI
            End If
        End If

        '============================店舗変更（人件費）============================
        If (apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_TENPO_JINKENHI,xIdx) <> P_SAIKEISAN_KBN_TAISHOGAI) Then
            If Not(afKaishibi_Tenpo_Check(xIdx, P_COL_SAIKEISAN_KBN_TENPO_JINKENHI)) Then
                If (agstrMessage = "") Then
                    '再計算対象ありの場合は、『人件費』に対象(再計算対象区分:1)をセット
                    apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_JINKENHI,xIdx) = P_SAIKEISAN_KBN_JINKENHI
                Else
                    Exit Function
                End If
            End If
        End If


       '============================店舗変更（交通費）============================
        '交通費区分=2(日単位：上限あり)かつ交通費上限=0の場合のみチェック
        If (Clng(apDataTbl_after(P_CON_COL_KOUTSUHIKBN,0)) = P_KOTSUHI_KBN_HIJOGEN AND Clng(apDataTbl_after(P_CON_COL_KOUTSUHI_LIMIT,0)) = 0) Then
            If (apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_TENPO_KOTSUHI,xIdx) <> P_SAIKEISAN_KBN_TAISHOGAI) Then

                If Not(afKaishibi_Tenpo_Check(xIdx, P_COL_SAIKEISAN_KBN_TENPO_KOTSUHI)) Then
                    If (agstrMessage = "") Then
                        '再計算対象ありの場合は、『応援交通費』に対象外をセット（影響チェックを行う必要がないため）
                        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_OUEN_KOTSUHI,xIdx) = P_SAIKEISAN_KBN_TAISHOGAI

                        '再計算対象ありの場合は、『交通費』に対象(再計算対象区分:10)をセット
                        apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_KOTSUHI,xIdx) = P_SAIKEISAN_KBN_KOTSUHI
                    Else
                        Exit Function
                    End If
                End If
            End If
        End If

        '============================応援交通費============================ 
        If (xIdx = 0) Then
            '応援交通費の変更チェック
            If (afSaiKeisanTaisho_OuenKotsuhi()) Then
                apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_OUEN_KOTSUHI,P_ROW_TOGETU) = P_SAIKEISAN_KBN_TAISHOGAI
                apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_OUEN_KOTSUHI,P_ROW_ZENGETU) = P_SAIKEISAN_KBN_TAISHOGAI
                apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_OUEN_KOTSUHI,P_ROW_ZENZENGETU) = P_SAIKEISAN_KBN_TAISHOGAI
            End If
        End If
        
        If (apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_OUEN_KOTSUHI,xIdx) <> P_SAIKEISAN_KBN_TAISHOGAI) Then
            '応援データの存在チェック
            If (afIsExist_OuenData(apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO_STA,xIdx),apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO_END,xIdx))) Then
                '応援データありの場合は、『交通費』に対象(再計算対象区分:10)をセット
                apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_KBN_KOTSUHI,xIdx) = P_SAIKEISAN_KBN_KOTSUHI
            Else
                If (agstrMessage <> "") Then
                    Exit Function
                End If
            End If
        End If
    Next

    afSaiKeisanTaisho = True

    
End Function

Sub afItemCheck_Jinkenhi()
'************************************************************************
'*  関数名　　　　　: Sub afItemCheck_Jinkenhi
'*  機能概要　　　　: 項目変更チェック処理(人件費)
'*  引数　　　　　　: なし
'*  戻り値　　　　　: なし
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 15.12.03 新規作成 by 佐藤
'************************************************************************

    aplngSaikeisanKbn_Jinkenhi = P_SAIKEISAN_KBN_JINKENHI

    '【社員区分】
	If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_SHAINKBN,0)),Clng(apDataTbl_after(P_CON_COL_SHAINKBN,0)))) Then
		Exit Sub
	End If

    '【給与区分】
	If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_KYUYO,0)),Clng(apDataTbl_after(P_CON_COL_KYUYO,0)))) Then
		Exit Sub
	End If

    '【新単価開始日】
	If Not(afItemChange_Check(apDataTbl_before(P_CON_COL_TANKAKAISHI,0),apDataTbl_after(P_CON_COL_TANKAKAISHI,0))) Then
		Exit Sub
	End If

    '【人件費・旧項目】
    If Not(afSaiKeisanTaisho_Jinkenhi_Tanka(P_ITEM_OLD, P_ITEM_OLD)) Then
        Exit Sub
    End If

    '新項目
    If (apDataTbl_after(P_CON_COL_TANKAKAISHI,0) <> "") Then
        '【人件費・新項目】
        If Not(afSaiKeisanTaisho_Jinkenhi_Tanka(P_ITEM_NEW, P_ITEM_NEW)) Then
            Exit Sub
        End If
    End If


    '変更項目なし
    aplngSaikeisanKbn_Jinkenhi = P_SAIKEISAN_KBN_TAISHOGAI

End Sub

Sub afItemCheck_Kotsuhi()
'************************************************************************
'*  関数名　　　　　: Sub afItemCheck_Kotsuhi
'*  機能概要　　　　: 項目変更チェック処理(交通費)
'*  引数　　　　　　: なし
'*  戻り値　　　　　: なし
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 15.12.03 新規作成 by 佐藤
'************************************************************************

    aplngSaikeisanKbn_Kotsuhi = P_SAIKEISAN_KBN_KOTSUHI

    '項目変更チェック
    '【交通費区分】
	If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_KOUTSUHIKBN,0)),Clng(apDataTbl_after(P_CON_COL_KOUTSUHIKBN,0)))) Then
		Exit Sub
	End If

    '【交通費上限】
    '交通費区分:日単位(上限有り)の場合のみチェック
    If (Clng(apDataTbl_after(P_CON_COL_KOUTSUHIKBN,0)) = P_KOTSUHI_KBN_HIJOGEN) Then
	    If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_KOUTSUHI_LIMIT,0)),Clng(apDataTbl_after(P_CON_COL_KOUTSUHI_LIMIT,0)))) Then
		    Exit Sub
	    End If
    End If

    '【新交通費開始日】
	If Not(afItemChange_Check(apDataTbl_before(P_CON_COL_KOUTSUHIKAISHI,0),apDataTbl_after(P_CON_COL_KOUTSUHIKAISHI,0))) Then
		Exit Sub
	End If

    '【交通費・旧項目】
	If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_KOUTSUHI,0)),Clng(apDataTbl_after(P_CON_COL_KOUTSUHI,0)))) Then
		Exit Sub
	End If

    '新項目
    If (apDataTbl_after(P_CON_COL_KOUTSUHIKAISHI,0) <> "") Then
        '【交通費・新項目】
	    If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_KOUTSUHI_N,0)),Clng(apDataTbl_after(P_CON_COL_KOUTSUHI_N,0)))) Then
		    Exit Sub
	    End If
    End If

    '変更項目なし
    aplngSaikeisanKbn_Kotsuhi = P_SAIKEISAN_KBN_TAISHOGAI

End Sub

Sub afItemCheck_Shozoku()
'************************************************************************
'*  関数名　　　　　: Sub afItemCheck_Shozoku
'*  機能概要　　　　: 項目変更チェック処理(所属)
'*  引数　　　　　　: なし
'*  戻り値　　　　　: なし
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 15.12.03 新規作成 by 佐藤
'************************************************************************

    aplngSaikeisanKbn_Shozoku = P_SAIKEISAN_KBN_SHOZOKU
    aplngSaikeisanKbn_TenpoHenko = P_SAIKEISAN_KBN_JINKENHI

    '【新店舗開始日】
	If Not(afItemChange_Check(apDataTbl_before(P_CON_COL_TENPOKAISHI,0),apDataTbl_after(P_CON_COL_TENPOKAISHI,0))) Then
		Exit Sub
	End If

    '【店舗CD】
	If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_TENPO,0)),Clng(apDataTbl_after(P_CON_COL_TENPO,0)))) Then
		Exit Sub
	End If

    '【新店舗CD】
	If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_TENPO_N,0)),Clng(apDataTbl_after(P_CON_COL_TENPO_N,0)))) Then
		Exit Sub
	End If

    aplngSaikeisanKbn_TenpoHenko = P_SAIKEISAN_KBN_TAISHOGAI


    '【部署CD】
	If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_BUSYO,0)),Clng(apDataTbl_after(P_CON_COL_BUSYO,0)))) Then
		Exit Sub
	End If

    '【新部署CD】
	If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_BUSYO_N,0)),Clng(apDataTbl_after(P_CON_COL_BUSYO_N,0)))) Then
		Exit Sub
	End If

    '変更項目なし
    aplngSaikeisanKbn_Shozoku = P_SAIKEISAN_KBN_TAISHOGAI

End Sub

Function GetOuenTenpoList_check(ByVal rListCnt_before, ByVal rListTbl_before())
'************************************************************************
'*	関数名			: Sub GetOuenTenpoList
'*	機能概要		: 応援店舗リストの取得
'*	引数			: ByRef rListCnt_before：変更前応援店舗リストデータ数(OUT)
'*					: ByRef rListTbl_before：変更前応援店舗リストデータ(OUT)
'*  戻り値　　　　　: True:再計算対象なし、False:再計算対象あり
'*	備考			:
'*  更新履歴　　　　: Rev 15.12.03 新規作成 by 佐藤
'************************************************************************
Dim xTenpoOuenCheck             '店舗チェック
Dim xTenpoOuenKotsuhi           '応援交通費
Dim xArrayOuenKotuhi            '選択店舗応援交通費格納用配列
Dim xIdx                        '店舗毎情報取得Index
Dim xIdx2                       '明細行用Index

Dim xblnCheckFlg
Dim xListTbl_after
	
    GetOuenTenpoList_check = False

	'全店舗応援にチェック有
	If CStr(Trim(Request("chkAllTenpoOuen"))) = "1" Then
        If (rListCnt_before = 0) Then
            GetOuenTenpoList_check = True
        End If
        Exit Function
	End If

	xTenpoOuenCheck = CStr(Trim(Request("chkTenpoOuen")))
	If xTenpoOuenCheck = "" Then
		'どの店舗にもチェックなし
        If (rListCnt_before = 0) Then
            GetOuenTenpoList_check = True
        End If
        Exit Function
	End If

	If InStr(1, xTenpoOuenCheck, ",") > 0 Then
        '選択店舗が複数
        xListTbl_after = Split(xTenpoOuenCheck, ",")
    	xTenpoOuenKotsuhi = CStr(Trim(Request("txtOuenKotsuhi")))
		xArrayOuenKotuhi = Split(xTenpoOuenKotsuhi, ",")
        
        '①件数チェック
        If ((rListCnt_before - 1) <> Ubound(xListTbl_after)) Then
            Exit Function
        End IF

        '②画面⇒マスタチェック
        For xIdx = 0 To Ubound(xListTbl_after)
            xblnCheckFlg = False

            For xIdx2 = 0 To rListCnt_before - 1

                '応援先店舗CDのチェック     
                If ( CStr(Trim(xListTbl_after(xIdx)))= CStr(rListTbl_before(2,xIdx2))) Then
                    '応援交通費
                    If (CStr(Trim(xArrayOuenKotuhi(xIdx))) = CStr(rListTbl_before(3,xIdx2))) Then
                        xblnCheckFlg = True
                    Else
                        Exit Function
                    End If

                    '交通費支払元
                    If (CStr(Trim(Request("rdoShiharai_" & xIdx))) = CStr(rListTbl_before(4,xIdx2))) Then
                        xblnCheckFlg = True
                    Else
                        Exit Function
                    End If
                    Exit For
                End If
            Next

            If Not(xblnCheckFlg) Then
                Exit Function
            End If
        Next

        '③マスタ⇒画面チェック
        For xIdx = 0 To rListCnt_before - 1
            xblnCheckFlg = False

            For xIdx2 = 0 To Ubound(xListTbl_after)

                '応援先店舗CDのチェック     
                If (CStr(rListTbl_before(2,xIdx)) = CStr(Trim(xListTbl_after(xIdx2)))) Then
                    xblnCheckFlg = True
                    Exit For
                End If
            Next

            If Not(xblnCheckFlg) Then
                Exit Function
            End If
        Next
	Else
        '選択店舗が１つ

        '①件数チェック
        If ((rListCnt_before) <> 1) Then
            Exit Function
        End IF

        '②画面⇒マスタチェック
        xblnCheckFlg = False

        For xIdx2 = 0 To rListCnt_before - 1

            '応援先店舗CDのチェック     
            If (CStr(xTenpoOuenCheck)= CStr(rListTbl_before(2,xIdx2))) Then
                '応援交通費
                If (CStr(Trim(Request("txtOuenKotsuhi"))) = CStr(rListTbl_before(3,xIdx2))) Then
                    xblnCheckFlg = True
                Else
                    Exit Function
                End If

                '交通費支払元
                If (CStr(Trim(Request("rdoShiharai_0"))) = CStr(rListTbl_before(4,xIdx2))) Then
                    xblnCheckFlg = True
                Else
                    Exit Function
                End If
                Exit For
            End If
        Next

        If Not(xblnCheckFlg) Then
            Exit Function
        End If

        '③マスタ⇒画面チェック
        For xIdx = 0 To rListCnt_before - 1
            xblnCheckFlg = False

            '応援先店舗CDのチェック     
            If (CStr(rListTbl_before(2,xIdx)) = CStr(xTenpoOuenCheck)) Then
                xblnCheckFlg = True
                Exit For
            End If
        Next

        If Not(xblnCheckFlg) Then
            Exit Function
        End If

	End If
	
    GetOuenTenpoList_check = True
End Function


Function afKaishibi_Tenpo_Check(ByVal vIdx, ByVal vKbn)
'************************************************************************
'*  関数名　　　　　: Function afKaishibi_Tenpo_Check
'*  機能概要　　　　: 再計算対象チェック(店舗変更)
'*	引数			: vIdx：インデックス
'*	    			: vKbn：再計算対象区分(P_COL_SAIKEISAN_KBN_TENPO_JINKENHI:人件費/P_COL_SAIKEISAN_KBN_TENPO_KOTSUHI:交通費)
'*  戻り値　　　　　: True:再計算対象なし、False:再計算対象あり
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 15.12.03 新規作成 by 佐藤
'************************************************************************
Dim xTenpoCd_before
Dim xTenpoCd_after

    afKaishibi_Tenpo_Check = False

    '開始日変更チェック
	If Not(afItemChange_Check(apDataTbl_before(P_CON_COL_TENPOKAISHI,0),apDataTbl_after(P_CON_COL_TENPOKAISHI,0))) Then
    '◆変更あり

        '月度開始日 < 『変更前の新店舗開始日』or『変更後の新店舗開始日』 ≦ 月度終了日の場合は再計算対象となる
        '＜変更前の新店舗開始日＞or＜変更後の新店舗開始日＞
        If ((apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO_STA,vIdx) < apDataTbl_before(P_CON_COL_TENPOKAISHI,0)) And _
           (apDataTbl_before(P_CON_COL_TENPOKAISHI,0) <= apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO_END,vIdx))) Or _
           ((apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO_STA,vIdx) < apDataTbl_after(P_CON_COL_TENPOKAISHI,0)) And _
           (apDataTbl_after(P_CON_COL_TENPOKAISHI,0) <= apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO_END,vIdx))) Then


            '【変更前：店舗CD】/【変更後：店舗CD】       
 	        If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_TENPO, 0)),Clng(apDataTbl_after(P_CON_COL_TENPO, 0)))) Then
                If (vKbn = P_COL_SAIKEISAN_KBN_TENPO_JINKENHI) Then
                '店舗変更(人件費)
                    '●勤怠基本ｶｳﾝﾄ単価設定の変更チェック
                    If Not(afIsExist_CountTanka(Clng(apDataTbl_before(P_CON_COL_TENPO,0)),Clng(apDataTbl_after(P_CON_COL_TENPO,0)))) Then
                       '該当データなしなら、再計算対象となる
                        Exit Function
                    End If

                    '●単価時間設定の変更チェック 
                    If Not(afIsExist_TankaTime(Clng(apDataTbl_before(P_CON_COL_TENPO,0)),Clng(apDataTbl_after(P_CON_COL_TENPO,0)))) Then
                        '該当データなしなら、再計算対象となる
                        Exit Function
                    End If
                    
                Else
                '店舗変更(交通費)
                    '●勤怠基本交通費設定の変更チェック 
                    If Not(afIsExist_KihonKotsuhi(Clng(apDataTbl_before(P_CON_COL_TENPO,0)),Clng(apDataTbl_after(P_CON_COL_TENPO,0)))) Then
                        '該当データなしなら、再計算対象となる
                        Exit Function
                    End If
                End If
	        End If

            '【変更前：店舗CD】/【変更後：新店舗CD】       
 	        If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_TENPO, 0)),Clng(apDataTbl_after(P_CON_COL_TENPO_N, 0)))) Then
                If (vKbn = P_COL_SAIKEISAN_KBN_TENPO_JINKENHI) Then
                '店舗変更(人件費)

                    '●勤怠基本ｶｳﾝﾄ単価設定の変更チェック
                    If Not(afIsExist_CountTanka(Clng(apDataTbl_before(P_CON_COL_TENPO,0)),Clng(apDataTbl_after(P_CON_COL_TENPO_N,0)))) Then
                        '該当データなしなら、再計算対象となる
                        Exit Function
                    End If

                    '●単価時間設定の変更チェック
                    If Not(afIsExist_TankaTime(Clng(apDataTbl_before(P_CON_COL_TENPO,0)),Clng(apDataTbl_after(P_CON_COL_TENPO_N,0)))) Then
                        '該当データなしなら、再計算対象となる
                        Exit Function
                    End If
                Else
                '店舗変更(交通費)

                    '●勤怠基本交通費設定の変更チェック 
                    If Not(afIsExist_KihonKotsuhi(Clng(apDataTbl_before(P_CON_COL_TENPO,0)),Clng(apDataTbl_after(P_CON_COL_TENPO_N,0)))) Then
                        '該当データなしなら、再計算対象となる
                        Exit Function
                    End If
                End If
	        End If

            '【変更前：新店舗CD】/【変更後：店舗CD】       
 	        If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_TENPO_N, 0)),Clng(apDataTbl_after(P_CON_COL_TENPO, 0)))) Then
                If (vKbn = P_COL_SAIKEISAN_KBN_TENPO_JINKENHI) Then
                '店舗変更(人件費)
                    '●勤怠基本ｶｳﾝﾄ単価設定の変更チェック
                    If Not(afIsExist_CountTanka(Clng(apDataTbl_before(P_CON_COL_TENPO_N,0)),Clng(apDataTbl_after(P_CON_COL_TENPO,0)))) Then
                        '該当データなしなら、再計算対象となる
                        Exit Function
                    End If

                    '●単価時間設定の変更チェック
                    If Not(afIsExist_TankaTime(Clng(apDataTbl_before(P_CON_COL_TENPO_N,0)),Clng(apDataTbl_after(P_CON_COL_TENPO,0)))) Then
                        '該当データなしなら、再計算対象となる
                        Exit Function
                    End If
                Else
                '店舗変更(交通費)
                    '●勤怠基本交通費設定の変更チェック 
                    If Not(afIsExist_KihonKotsuhi(Clng(apDataTbl_before(P_CON_COL_TENPO_N,0)),Clng(apDataTbl_after(P_CON_COL_TENPO,0)))) Then
                        '該当データなしなら、再計算対象となる
                        Exit Function
                    End If

                End If
	        End If

            '【変更前：新店舗CD】/【変更後：新店舗CD】       
 	        If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_TENPO_N, 0)),Clng(apDataTbl_after(P_CON_COL_TENPO_N, 0)))) Then
                If (vKbn = P_COL_SAIKEISAN_KBN_TENPO_JINKENHI) Then
                '店舗変更(人件費)
                    '●勤怠基本ｶｳﾝﾄ単価設定の変更チェック
                    If Not(afIsExist_CountTanka(Clng(apDataTbl_before(P_CON_COL_TENPO_N,0)),Clng(apDataTbl_after(P_CON_COL_TENPO_N,0)))) Then
                        '該当データなしなら、再計算対象となる
                        Exit Function
                    End If

                    '●単価時間設定の変更チェック
                    If Not(afIsExist_TankaTime(Clng(apDataTbl_before(P_CON_COL_TENPO_N,0)),Clng(apDataTbl_after(P_CON_COL_TENPO_N,0)))) Then
                        '該当データなしなら、再計算対象となる
                        Exit Function
                    End If
                Else
                '店舗変更(交通費)
                    '●勤怠基本交通費設定の変更チェック 
                    If Not(afIsExist_KihonKotsuhi(Clng(apDataTbl_before(P_CON_COL_TENPO_N,0)),Clng(apDataTbl_after(P_CON_COL_TENPO_N,0)))) Then
                        '該当データなしなら、再計算対象となる
                        Exit Function
                    End If
                End If
	        End If
        End If

        
        '■①変更前の値を取得
        '新店舗開始日= "" OR 月度終了日＜新店舗開始日
        If (apDataTbl_before(P_CON_COL_TENPOKAISHI,0) = "") OR (apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO_END,vIdx) < apDataTbl_before(P_CON_COL_TENPOKAISHI,0)) Then
            '＜①:旧項目＞
            xTenpoCd_before = P_ITEM_OLD
        Else
            '＜①:新項目＞
            xTenpoCd_before = P_ITEM_NEW + 1
        End If
        
        '■②変更後の値を取得
        '新店舗開始日= "" OR 月度終了日＜新店舗開始日
        If (apDataTbl_after(P_CON_COL_TENPOKAISHI,0) = "") OR (apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO_END,vIdx) < apDataTbl_after(P_CON_COL_TENPOKAISHI,0)) Then
            '＜②:旧項目＞
            xTenpoCd_after = P_ITEM_OLD
        Else
            '＜②:新項目＞
            xTenpoCd_after = P_ITEM_NEW + 1
        End If


        '■変更前と変更後(①と②)の値の変更チェック
        '【店舗CD】        
 	    If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_TENPO + xTenpoCd_before,0)),Clng(apDataTbl_after(P_CON_COL_TENPO + xTenpoCd_after,0)))) Then
            If (vKbn = P_COL_SAIKEISAN_KBN_TENPO_JINKENHI) Then
                '店舗変更(人件費)
                '●勤怠基本ｶｳﾝﾄ単価設定の変更チェック
                If Not(afIsExist_CountTanka(Clng(apDataTbl_before(P_CON_COL_TENPO + xTenpoCd_before,0)),Clng(apDataTbl_after(P_CON_COL_TENPO + xTenpoCd_after,0)))) Then
                    '該当データなしなら、再計算対象となる
                    Exit Function
                End If

                '●単価時間設定の変更チェック
                If Not(afIsExist_TankaTime(Clng(apDataTbl_before(P_CON_COL_TENPO + xTenpoCd_before,0)),Clng(apDataTbl_after(P_CON_COL_TENPO + xTenpoCd_after,0)))) Then
                    '該当データなしなら、再計算対象となる
                    Exit Function
                End If
            Else
            '店舗変更(交通費)
                '●勤怠基本交通費設定の変更チェック 
                If Not(afIsExist_KihonKotsuhi(Clng(apDataTbl_before(P_CON_COL_TENPO + xTenpoCd_before,0)),Clng(apDataTbl_after(P_CON_COL_TENPO + xTenpoCd_after,0)))) Then
                    '該当データなしなら、再計算対象となる
                    Exit Function
                End If
            End If
	    End If


	Else
    '◆変更なし
        '月度開始日＜新店舗開始日 ⇒ 旧項目の変更チェック
        If (apDataTbl_before(P_CON_COL_TENPOKAISHI,0) = "") OR (apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO_STA,vIdx) < apDataTbl_before(P_CON_COL_TENPOKAISHI,0)) Then
            '＜旧項目＞
            '【店舗CD】        
 	        If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_TENPO,0)),Clng(apDataTbl_after(P_CON_COL_TENPO,0)))) Then
                If (vKbn = P_COL_SAIKEISAN_KBN_TENPO_JINKENHI) Then
                '店舗変更(人件費)
                    '●勤怠基本ｶｳﾝﾄ単価設定の変更チェック
                    If Not(afIsExist_CountTanka(Clng(apDataTbl_before(P_CON_COL_TENPO,0)),Clng(apDataTbl_after(P_CON_COL_TENPO,0)))) Then
                        '該当データなしなら、再計算対象となる
                        Exit Function
                    End If

                    '●単価時間設定の変更チェック
                    If Not(afIsExist_TankaTime(Clng(apDataTbl_before(P_CON_COL_TENPO,0)),Clng(apDataTbl_after(P_CON_COL_TENPO,0)))) Then
                        '該当データなしなら、再計算対象となる
                        Exit Function
                    End If
                Else
                '店舗変更(交通費)
                    '●勤怠基本交通費設定の変更チェック 
                    If Not(afIsExist_KihonKotsuhi(Clng(apDataTbl_before(P_CON_COL_TENPO,0)),Clng(apDataTbl_after(P_CON_COL_TENPO,0)))) Then
                        '該当データなしなら、再計算対象となる
                        Exit Function
                    End If
                End If		       
    
	        End If
        End If

        '新店舗開始日≦月度終了日 ⇒ 新項目の変更チェック
        If (apDataTbl_before(P_CON_COL_TENPOKAISHI,0) <> "") Then
            If (apDataTbl_before(P_CON_COL_TENPOKAISHI,0) <= apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO_END,vIdx)) Then
                '＜新項目＞
                '【店舗CD】        
 	            If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_TENPO_N,0)),Clng(apDataTbl_after(P_CON_COL_TENPO_N,0)))) Then
                    If (vKbn = P_COL_SAIKEISAN_KBN_TENPO_JINKENHI) Then
                    '店舗変更(人件費)
                        '●勤怠基本ｶｳﾝﾄ単価設定の変更チェック
                        If Not(afIsExist_CountTanka(Clng(apDataTbl_before(P_CON_COL_TENPO_N,0)),Clng(apDataTbl_after(P_CON_COL_TENPO_N,0)))) Then
                            '該当データなしなら、再計算対象となる
                            Exit Function
                        End If

                        '●単価時間設定の変更チェック
                        If Not(afIsExist_TankaTime(Clng(apDataTbl_before(P_CON_COL_TENPO_N,0)),Clng(apDataTbl_after(P_CON_COL_TENPO_N,0)))) Then
                            '該当データなしなら、再計算対象となる
                            Exit Function
                        End If    
                    Else

                    '店舗変更(交通費)
                        '●勤怠基本交通費設定の変更チェック 
                        If Not(afIsExist_KihonKotsuhi(Clng(apDataTbl_before(P_CON_COL_TENPO_N,0)),Clng(apDataTbl_after(P_CON_COL_TENPO_N,0)))) Then
                            '該当データなしなら、再計算対象となる
                            Exit Function
                        End If
                    End If
	            End If
            End If
        End If


    End If

    afKaishibi_Tenpo_Check = True


End Function

Function afSaiKeisanTaisho_Jinkenhi(ByVal vIdx)
'************************************************************************
'*  関数名　　　　　: Function afSaiKeisanTaisho_Jinkenhi
'*  機能概要　　　　: 再計算対象チェック(人件費)
'*  引数　　　　　　: ByVal vIdx：インデックス
'*  戻り値　　　　　: True:再計算対象なし、False:再計算対象あり
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 15.12.03 新規作成 by 佐藤
'************************************************************************

	afSaiKeisanTaisho_Jinkenhi = False

    '==============人件費==============
    '【社員区分】
    '(前)ﾊﾟｰﾄ→(後)ｱﾙﾊﾞｲﾄ、(前)ｱﾙﾊﾞｲﾄ→(後)ﾊﾟｰﾄの場合は変更なし
    Select Case Clng(apDataTbl_before(P_CON_COL_SHAINKBN,0))
	Case P_SHAIN_KBN_SHAIN '社員
        'ﾊﾟｰﾄ or ｱﾙﾊﾞｲﾄに変更した場合は再計算対象　
        If (Clng(apDataTbl_after(P_CON_COL_SHAINKBN,0)) = P_SHAIN_KBN_PART or Clng(apDataTbl_after(P_CON_COL_SHAINKBN,0)) = P_SHAIN_KBN_BAITO) Then
		    Exit Function
	    End If

	Case P_SHAIN_KBN_PART,P_SHAIN_KBN_BAITO 'パート,アルバイト
        '社員に変更した場合は再計算対象
        If (Clng(apDataTbl_after(P_CON_COL_SHAINKBN,0)) = P_SHAIN_KBN_SHAIN) Then
		    Exit Function
	    End If
	End Select


    '0円チェック
 	If  (Clng(apDataTbl_before(P_CON_COL_GEKKYU,0)) = 0 AND Clng(apDataTbl_after(P_CON_COL_GEKKYU,0)) = 0) AND _
        (Clng(apDataTbl_before(P_CON_COL_DAILY,0)) = 0 AND Clng(apDataTbl_after(P_CON_COL_DAILY,0)) = 0) AND _
        (Clng(apDataTbl_before(P_CON_COL_KIHONTANKA,0)) = 0 AND Clng(apDataTbl_after(P_CON_COL_KIHONTANKA,0)) = 0) AND _
        (Clng(apDataTbl_before(P_CON_COL_TANKA1,0)) = 0 AND Clng(apDataTbl_after(P_CON_COL_TANKA1,0)) = 0) AND _
        (Clng(apDataTbl_before(P_CON_COL_TANKA2,0)) = 0 AND Clng(apDataTbl_after(P_CON_COL_TANKA2,0)) = 0) AND _
        (Clng(apDataTbl_before(P_CON_COL_TANKA3,0)) = 0 AND Clng(apDataTbl_after(P_CON_COL_TANKA3,0)) = 0) AND _
        (Clng(apDataTbl_before(P_CON_COL_TANKA4,0)) = 0 AND Clng(apDataTbl_after(P_CON_COL_TANKA4,0)) = 0)  Then

        If (apDataTbl_after(P_CON_COL_TANKAKAISHI,0) = "") Then
            afSaiKeisanTaisho_Jinkenhi = True
		    Exit Function
        Else

 	        If  (Clng(apDataTbl_before(P_CON_COL_GEKKYU_N,0)) = 0 AND Clng(apDataTbl_after(P_CON_COL_GEKKYU_N,0)) = 0) AND _
                (Clng(apDataTbl_before(P_CON_COL_DAILY_N,0)) = 0 AND Clng(apDataTbl_after(P_CON_COL_DAILY_N,0)) = 0) AND _
                (Clng(apDataTbl_before(P_CON_COL_KIHONTANKA_N,0)) = 0 AND Clng(apDataTbl_after(P_CON_COL_KIHONTANKA_N,0)) = 0) AND _
                (Clng(apDataTbl_before(P_CON_COL_TANKA1_N,0)) = 0 AND Clng(apDataTbl_after(P_CON_COL_TANKA1_N,0)) = 0) AND _
                (Clng(apDataTbl_before(P_CON_COL_TANKA2_N,0)) = 0 AND Clng(apDataTbl_after(P_CON_COL_TANKA2_N,0)) = 0) AND _
                (Clng(apDataTbl_before(P_CON_COL_TANKA3_N,0)) = 0 AND Clng(apDataTbl_after(P_CON_COL_TANKA3_N,0)) = 0) AND _
                (Clng(apDataTbl_before(P_CON_COL_TANKA4_N,0)) = 0 AND Clng(apDataTbl_after(P_CON_COL_TANKA4_N,0)) = 0)  Then
                afSaiKeisanTaisho_Jinkenhi = True
		        Exit Function
            End If
        End If

    End If 

    '【給与区分】
	If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_KYUYO,0)),Clng(apDataTbl_after(P_CON_COL_KYUYO,0)))) Then
		Exit Function
	End If

    '【新単価開始日】
	If Not(afKaishibi_Check(vIdx,P_CON_COL_TANKAKAISHI)) Then
		Exit Function
    End If

	afSaiKeisanTaisho_Jinkenhi = True

End Function

Function afSaiKeisanTaisho_Kotsuhi(ByVal vIdx)
'************************************************************************
'*  関数名　　　　　: Function afSaiKeisanTaisho_Kotsuhi
'*  機能概要　　　　: 再計算対象チェック(交通費)
'*  引数　　　　　　: ByVal vIdx：インデックス
'*  戻り値　　　　　: True:再計算対象なし、False:再計算対象あり
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 15.12.03 新規作成 by 佐藤
'************************************************************************

    afSaiKeisanTaisho_Kotsuhi = False

    '==============交通費==============
 	If (Clng(apDataTbl_before(P_CON_COL_KOUTSUHI,0)) = 0 AND Clng(apDataTbl_after(P_CON_COL_KOUTSUHI,0)) = 0) Then
        If (apDataTbl_after(P_CON_COL_KOUTSUHIKAISHI,0) = "") Then
            afSaiKeisanTaisho_Kotsuhi = True
		    Exit Function
        Else
 	        If (Clng(apDataTbl_before(P_CON_COL_KOUTSUHI_N,0)) = 0 AND Clng(apDataTbl_after(P_CON_COL_KOUTSUHI_N,0)) = 0) Then
                afSaiKeisanTaisho_Kotsuhi = True
		        Exit Function
            End If 
        End If
	End If

    '【交通費区分】
	If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_KOUTSUHIKBN,0)),Clng(apDataTbl_after(P_CON_COL_KOUTSUHIKBN,0)))) Then
		Exit Function
	End If

    '【交通費上限】
    '交通費区分:日単位(上限有り)の場合のみチェック
    If (Clng(apDataTbl_after(P_CON_COL_KOUTSUHIKBN,0)) = P_KOTSUHI_KBN_HIJOGEN) Then
	    If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_KOUTSUHI_LIMIT,0)),Clng(apDataTbl_after(P_CON_COL_KOUTSUHI_LIMIT,0)))) Then
		    Exit Function
	    End If
    End If

    '【新交通費開始日】
	If Not(afKaishibi_Check(vIdx, P_CON_COL_KOUTSUHIKAISHI)) Then
		Exit Function
    End If

    afSaiKeisanTaisho_Kotsuhi = True


End Function

Function afKaishibi_Check(ByVal vIdx, ByVal vCol_Kaishibi)
'************************************************************************
'*  関数名　　　　　: Function afKaishibi_Check
'*  機能概要　　　　: 再計算対象チェック
'*  引数　　　　　　: ByVal vIdx：インデックス
'*	    			: ByVal vCol_Kaishibi：開始日
'*  戻り値　　　　　: True:再計算対象なし、False:再計算対象あり
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 15.12.03 新規作成 by 佐藤
'************************************************************************
Dim xItem_before
Dim xItem_after

    afKaishibi_Check = False


    '開始日変更チェック
	If Not(afItemChange_Check(apDataTbl_before(vCol_Kaishibi,0),apDataTbl_after(vCol_Kaishibi,0))) Then
    '◆変更あり

        '月度開始日 < 新単価(or新店舗or新交通費)開始日 ≦ 月度終了日の場合は再計算対象となる
        '＜変更前の新単価開始日＞
        If (apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO_STA,vIdx) < apDataTbl_before(vCol_Kaishibi,0)) And _
           (apDataTbl_before(vCol_Kaishibi,0) <= apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO_END,vIdx)) Then
           Exit Function
        End If

        '＜変更後の新単価(or新店舗or新交通費)開始日＞
        If (apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO_STA,vIdx) < apDataTbl_after(vCol_Kaishibi,0)) And _
           (apDataTbl_after(vCol_Kaishibi,0) <= apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO_END,vIdx)) Then
            Exit Function
        End If
        
        '■①変更前の値を取得
        '新単価(or新店舗or新交通費)開始日= "" OR 月度終了日＜新単価(or新店舗or新交通費)開始日
        If (apDataTbl_before(vCol_Kaishibi,0) = "") OR (apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO_END,vIdx) < apDataTbl_before(vCol_Kaishibi,0)) Then
            '＜①:旧項目＞
            xItem_before = P_ITEM_OLD
        Else
            '＜①:新項目＞
            xItem_before = P_ITEM_NEW
        End If
        
        '■②変更後の値を取得
        '新単価(or新店舗or新交通費)開始日= "" OR 月度終了日＜新単価(or新店舗or新交通費)開始日
        If (apDataTbl_after(vCol_Kaishibi,0) = "") OR (apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO_END,vIdx) < apDataTbl_after(vCol_Kaishibi,0)) Then
            '＜②:旧項目＞
            xItem_after = P_ITEM_OLD
        Else
            '＜②:新項目＞
            xItem_after = P_ITEM_NEW
        End If

        '■変更前と変更後(①と②)の値の変更チェック
        Select Case Clng(vCol_Kaishibi)
        Case P_CON_COL_TANKAKAISHI 
        '【新単価開始日】
            If Not(afSaiKeisanTaisho_Jinkenhi_Tanka(xItem_before, xItem_after)) Then
                Exit Function
            End If

        Case P_CON_COL_KOUTSUHIKAISHI   
        '【新交通費開始日】
            If Not(afSaiKeisanTaisho_Kotsuhi_Tanka(xItem_before, xItem_after)) Then
                Exit Function
            End If

        Case P_CON_COL_TENPOKAISHI   
        '【新店舗開始日】
            If Not(afSaiKeisanTaisho_Kotsuhi_Shozoku(xItem_before, xItem_after)) Then
                Exit Function
            End If

        End Select

	Else
    '◆変更なし
        '月度開始日＜新単価(or新店舗or新交通費)開始日 ⇒ 旧項目の変更チェック
        If (apDataTbl_before(vCol_Kaishibi,0) = "") OR (apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO_STA,vIdx) < apDataTbl_before(vCol_Kaishibi,0)) Then
            '＜旧項目＞
            Select Case Clng(vCol_Kaishibi)
            Case P_CON_COL_TANKAKAISHI 
            '【新単価開始日】
                If Not(afSaiKeisanTaisho_Jinkenhi_Tanka(P_ITEM_OLD,P_ITEM_OLD)) Then
                    Exit Function
                End If

            Case P_CON_COL_KOUTSUHIKAISHI
            '【新交通費開始日】 
                If Not(afSaiKeisanTaisho_Kotsuhi_Tanka(P_ITEM_OLD, P_ITEM_OLD)) Then
                    Exit Function
                End If

            Case P_CON_COL_TENPOKAISHI   
            '【新店舗開始日】
                If Not(afSaiKeisanTaisho_Kotsuhi_Shozoku(P_ITEM_OLD, P_ITEM_OLD)) Then
                    Exit Function
                End If
            End Select
        End If

        '新単価(or新店舗or新交通費)開始日≦月度終了日 ⇒ 新項目の変更チェック
        If (apDataTbl_before(vCol_Kaishibi,0) <> "") Then
            If (apDataTbl_before(vCol_Kaishibi,0) <= apstrSaikeisan_Gatudo(P_COL_SAIKEISAN_GATUDO_END,vIdx)) Then
                '＜新項目＞
                Select Case Clng(vCol_Kaishibi)
                Case P_CON_COL_TANKAKAISHI 
                '【新単価開始日】
                    If Not(afSaiKeisanTaisho_Jinkenhi_Tanka(P_ITEM_NEW,P_ITEM_NEW)) Then
                        Exit Function
                    End If

                Case P_CON_COL_KOUTSUHIKAISHI
                '【新交通費開始日】 
                    If Not(afSaiKeisanTaisho_Kotsuhi_Tanka(P_ITEM_NEW, P_ITEM_NEW)) Then
                        Exit Function
                    End If
                Case P_CON_COL_TENPOKAISHI   
                '【新店舗開始日】
                    If Not(afSaiKeisanTaisho_Kotsuhi_Shozoku(P_ITEM_NEW, P_ITEM_NEW)) Then
                        Exit Function
                    End If
                End Select

            End If
        End If
    End If

    afKaishibi_Check = True


End Function

Function afSaiKeisanTaisho_Jinkenhi_Tanka(ByVal vFlg_Before, ByVal vFlg_After)
'************************************************************************
'*  関数名　　　　　: Function afSaiKeisanTaisho_Jinkenhi_Tanka
'*  機能概要　　　　: 再計算対象チェック(人件費_単価)
'*	引数			: vFlg_Before：変更前項目フラグ(0:旧項目/1:新項目)
'*	    			: vFlg_After ：変更後項目フラグ(0:旧項目/1:新項目)
'*  戻り値　　　　　: True:再計算対象なし、False:再計算対象あり
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 15.12.03 新規作成 by 佐藤
'************************************************************************
Dim xIndexBefore_1
Dim xIndexBefore_7
Dim xIndexAfter_1
Dim xIndexAfter_7

     
    afSaiKeisanTaisho_Jinkenhi_Tanka = False

    If (vFlg_Before = P_ITEM_OLD) Then
        xIndexBefore_1 = 0
        xIndexBefore_7 = 0
    Else
        xIndexBefore_1 = 1
        xIndexBefore_7 = 7
    End If

    If (vFlg_After = P_ITEM_OLD) Then
        xIndexAfter_1 = 0
        xIndexAfter_7 = 0
    Else
        xIndexAfter_1 = 1
        xIndexAfter_7 = 7    
    End If


    '＜給与区分＞
    Select Case Clng(apDataTbl_after(P_CON_COL_KYUYO,0))
    Case 0 '月給
        '【月給】
 	    If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_GEKKYU + xIndexBefore_1,0)),Clng(apDataTbl_after(P_CON_COL_GEKKYU + xIndexAfter_1,0)))) Then
		    Exit Function
	    End If  
    Case 1 '日給
        '【日給】
 	    If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_DAILY + xIndexBefore_7,0)),Clng(apDataTbl_after(P_CON_COL_DAILY + xIndexAfter_7,0)))) Then
		    Exit Function
	    End If  

    Case 2 '時給
        '【基本単価】
 	    If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_KIHONTANKA + xIndexBefore_7,0)),Clng(apDataTbl_after(P_CON_COL_KIHONTANKA + xIndexAfter_7,0)))) Then
		    Exit Function
	    End If 

        '【単価1】
 	    If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_TANKA1 + xIndexBefore_7,0)),Clng(apDataTbl_after(P_CON_COL_TANKA1 + xIndexAfter_7,0)))) Then
		    Exit Function
	    End If 

        '【単価2】
 	    If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_TANKA2 + xIndexBefore_7,0)),Clng(apDataTbl_after(P_CON_COL_TANKA2 + xIndexAfter_7,0)))) Then
		    Exit Function
	    End If 

        '【単価3】
 	    If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_TANKA3 + xIndexBefore_7,0)),Clng(apDataTbl_after(P_CON_COL_TANKA3 + xIndexAfter_7,0)))) Then
		    Exit Function
	    End If 

        '【単価4】
 	    If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_TANKA4 + xIndexBefore_7,0)),Clng(apDataTbl_after(P_CON_COL_TANKA4 + xIndexAfter_7,0)))) Then
		    Exit Function
	    End If 

        '【単価UP適用区分】
 	    If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_UPKBN + xIndexBefore_7,0)),Clng(apDataTbl_after(P_CON_COL_UPKBN + xIndexAfter_7,0)))) Then
		    Exit Function
	    End If 
	End Select

    afSaiKeisanTaisho_Jinkenhi_Tanka = True


End Function

Function afSaiKeisanTaisho_Kotsuhi_Tanka(ByVal vFlg_Before, ByVal vFlg_After)
'************************************************************************
'*  関数名　　　　　: Function afSaiKeisanTaisho_Kotsuhi
'*  機能概要　　　　: 再計算対象チェック(交通費_交通費)
'*	引数			: vFlg_Before：変更前項目フラグ(0:旧項目/1:新項目)
'*	    			: vFlg_After ：変更後項目フラグ(0:旧項目/1:新項目)
'*  戻り値　　　　　: True:再計算対象なし、False:再計算対象あり
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 15.12.03 新規作成 by 佐藤
'************************************************************************
Dim xItem_before
Dim xItem_after

    afSaiKeisanTaisho_Kotsuhi_Tanka = False

    '【交通費】
    '＜変更前＞
    If (vFlg_Before = P_ITEM_OLD) Then
        xItem_before = P_CON_COL_KOUTSUHI
    Else
        xItem_before = P_CON_COL_KOUTSUHI_N
    End If

    '＜変更後＞
    If (vFlg_After = P_ITEM_OLD) Then
        xItem_after = P_CON_COL_KOUTSUHI
    Else
        xItem_after = P_CON_COL_KOUTSUHI_N
    End If
            
	If Not(afItemChange_Check(Clng(apDataTbl_before(xItem_before,0)),Clng(apDataTbl_after(xItem_after,0)))) Then
        Exit Function
    End If 

    afSaiKeisanTaisho_Kotsuhi_Tanka = True


End Function

Function afSaiKeisanTaisho_Kotsuhi_Shozoku(ByVal vFlg_Before, ByVal vFlg_After)
'************************************************************************
'*  関数名　　　　　: Function afSaiKeisanTaisho_Kotsuhi_Shozoku
'*  機能概要　　　　: 再計算対象チェック(交通費_交通費)
'*	引数			: vFlg_Before：変更前項目フラグ(0:旧項目/1:新項目)
'*	    			: vFlg_After ：変更後項目フラグ(0:旧項目/1:新項目)
'*  戻り値　　　　　: True:再計算対象なし、False:再計算対象あり
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 15.12.03 新規作成 by 佐藤
'************************************************************************
Dim xIndexBefore
Dim xIndexAfter

    afSaiKeisanTaisho_Kotsuhi_Shozoku = False

    '【交通費】
    '＜変更前＞
    If (vFlg_Before = P_ITEM_OLD) Then
        xIndexBefore = 0
    Else
        xIndexBefore = 2
    End If

    '＜変更後＞
    If (vFlg_After = P_ITEM_OLD) Then
        xIndexAfter = 0
    Else
        xIndexAfter = 2
    End If


    '【店舗CD】        
 	If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_TENPO + xIndexBefore,0)),Clng(apDataTbl_after(P_CON_COL_TENPO + xIndexAfter,0)))) Then
		Exit Function
	End If

    '【部署CD】        
 	If Not(afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_BUSYO + xIndexBefore,0)),Clng(apDataTbl_after(P_CON_COL_BUSYO + xIndexAfter,0)))) Then
		Exit Function
	End If

    afSaiKeisanTaisho_Kotsuhi_Shozoku = True


End Function

Function afSaiKeisanTaisho_OuenKotsuhi()
'************************************************************************
'*  関数名　　　　　: Function afSaiKeisanTaisho_OuenKotsuhi
'*  機能概要　　　　: 項目変更チェック処理(応援交通費)
'*  引数　　　　　　: なし
'*  戻り値　　　　　: True:再計算対象なし、False:再計算対象あり
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 15.12.03 新規作成 by 佐藤
'************************************************************************
Dim xOuenTenpoTbl_before()		'応援店舗リスト(マスタ)
Dim xOuenTenpoCnt_before		'応援店舗リスト件数(マスタ)

    afSaiKeisanTaisho_OuenKotsuhi = False

    '応援可能先店舗タブを押下してない場合は再計算対象外
    If Trim(Request("hidOuenTabPush")) = "False" Then
        '応援区分も変更なし
	    If (afItemChange_Check(Clng(apDataTbl_before(P_CON_COL_OUEN,0)),Clng(apDataTbl_after(P_CON_COL_OUEN,0)))) Then
            '変更項目なし
            afSaiKeisanTaisho_OuenKotsuhi = True
            Exit Function
        End If
    End If

    '応援区分：無の場合もチェックなし
    If (Clng(apDataTbl_before(P_CON_COL_OUEN,0)) = 0 And Clng(apDataTbl_after(P_CON_COL_OUEN,0)) = 0) Then
        afSaiKeisanTaisho_OuenKotsuhi = True
        Exit Function
    End If
    
    '応援区分を有⇒無に変更した場合も再計算対象外
    If (Clng(apDataTbl_before(P_CON_COL_OUEN,0)) = 1 AND Clng(apDataTbl_after(P_CON_COL_OUEN,0)) = 0) Then
        afSaiKeisanTaisho_OuenKotsuhi = True
        Exit Function
    End If        

    '①マスタ（M_従業員別応援先店舗）のデータを取得
	If Not(afGetOuenTenpoData(xOuenTenpoCnt_before, xOuenTenpoTbl_before)) Then
        Exit Function
    End If

    '店舗マスタ取得
	If Not(afGetTenpoData(apTenpoTbl, apTenpoCnt)) Then
		Exit Function
	End If

    '②画面項目を取得
	If Not(GetOuenTenpoList_check(xOuenTenpoCnt_before, xOuenTenpoTbl_before)) Then
        Exit Function
    End If


    '変更項目なし
    afSaiKeisanTaisho_OuenKotsuhi = True

End Function
Function afItemChange_Check(ByVal vItem_Before, ByVal vItem_After)
'************************************************************************
'*  関数名　　　　　: Function afItemChange_Check
'*  機能概要　　　　: 変更チェック
'*	引数			: vItem_Before：変更前項目
'*	    			: vItem_After ：変更後項目
'*  戻り値　　　　　: True:変更なし、False:変更あり
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 15.12.03 新規作成 by 佐藤
'************************************************************************

	afItemChange_Check = False

    If (vItem_Before <> vItem_After) Then
        Exit Function
    End If

	afItemChange_Check = True

End Function

Sub asSetSearchCondition()
'************************************************************************
'*	関数名			: Sub asSetSearchCondition
'*	機能概要		: 検索条件の設定
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.9.6 新規作成 by 池松
'*					: Rev 12.1.11  No.303 新勤怠管理 by 吉村
'*                  : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
	
	'Requestﾊﾟﾗﾒｰﾀより検索条件を設定する
	apstrSearchDispMaxCnt  = Request("hidSearchDispMaxCnt")
	apstrSearchSortOrder   = Request("hidSearchSortOrder")
	apstrSearchSelKigyoCd  = Request("hidSearchSelKigyoCd")
	apstrSearchSelTenpoCd  = Request("hidSearchSelTenpoCd")
	apstrSearchSelBushoCd  = Request("hidSearchSelBushoCd")
	apstrSearchShainCdFrom = Request("hidSearchShainCdFrom")
	apstrSearchShainCdTo   = Request("hidSearchShainCdTo")
	apstrSearchCdType      = Request("hidSearchCdType")
	apstrSearchShainNm     = Request("hidSearchShainNm")
	apstrSearchNmType      = Request("hidSearchNmType")
	apstrSearchRetire      = Request("hidSearchRetire")
	apstrSearchShonin      = Request("hidSearchShonin")
	apstrSearchExecFlg     = Request("hidSearchExecFlg")
	apstrSearchRecNo       = Request("hidSearchRecNo")
	apstrSearchHoukou	   = Request("hidSearchHoukou")
	apstrSearchKanriKubun  = Request("hidSearchKanriKubun")
	apstrSearchKanriKubun2 = Request("hidSearchKanriKubun2")
	apstrSearchKanriKubun3 = Request("hidSearchKanriKubun3")
	apstrSearchYukokigenYear = Request("hidSearchYukokigenYear")
	apstrSearchYukokigenMonth = Request("hidSearchYukokigenMonth")
	apstrSearchYukokigenDay = Request("hidSearchYukokigenDay")
	
	'取得値が空の場合、初期値を設定(ﾃｷｽﾄﾎﾞｯｸｽ項目除く)
	If apstrSearchDispMaxCnt  = "" Then apstrSearchDispMaxCnt = "15" End If
	If apstrSearchSortOrder   = "" Then apstrSearchSortOrder = "1"   End if
	If apstrSearchSelTenpoCd  = "" Then apstrSearchSelTenpoCd = "NOSELECT" End If
	If apstrSearchSelBushoCd  = "" Then apstrSearchSelBushoCd = "0" End If
	If apstrSearchCdType = ""  Then apstrSearchCdType = "0" End If
	If apstrSearchNmType = ""  Then apstrSearchNmType = "0" End If
	If apstrSearchRetire = ""  Then apstrSearchRetire = "0" End If
	If apstrSearchShonin = ""  Then apstrSearchShonin = "1" End If
	If apstrSearchExecFlg = "" Then apstrSearchExecFlg = "0" End If
	If apstrSearchRecNo = ""   Then apstrSearchRecNo = "0" End If
	If apstrSearchHoukou = ""  Then apstrSearchHoukou = "0" End If
	If apstrSearchKanriKubun = "" Then apstrSearchKanriKubun = "0" End If
	If apstrSearchKanriKubun2 = "" Then apstrSearchKanriKubun2 = "0" End If
	If apstrSearchKanriKubun3 = "" Then apstrSearchKanriKubun3 = "0" End If
	
End Sub

Function afGetHiduke()
'************************************************************************
'*	関数名			: Function afGetHiduke() 
'*	機能概要		: 企業マスタの設定値を取得
'*	引数			: なし
'*	戻り値			: True:成功 False:失敗
'*	備考			:
'*	更新履歴		: Rev 11.9.8 新規作成 by 池松
'*                  : Rev 15.8.17  №15_035 店舗ごとに部署作成・時間表記対応  CInt→CLng対応 by 藤本
'*                  : Rev 15.11.17 エラー検知対応 by 力久
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xstrCreateDate
	Dim xstrKessanM		'決算月
	Dim xstrKessanD		'決算日
	Dim xintNendoFlg	'年度ﾌﾗｸﾞ
	Dim xintGetudoFlg	'月度ﾌﾗｸﾞ
	Dim xintDefDay		'初期日付
	Dim xintGetsudo
	Dim xintDispDefYear		'初期表示年度
	Dim xintDispDefMonth	'初期表示年月度
	Dim xintDispDefDay		'初期表示年月日
    Dim xTemp
    Dim xResultCode
	
	afGetHiduke = False
	
	xstrCreateDate = cfSetDatetime()
	
	'決算月・決算日を抽出
	xSql = ""
	xSql = xSql & "SELECT M_企業.決算月"
	xSql = xSql & "     , M_企業.決算日"
	xSql = xSql & "     , M_企業.年度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.月度ﾌﾗｸﾞ"
	xSql = xSql & "     , ISNULL(M_企業修正.売上初期日付, 0)"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_企業.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_企業.企業CD = " & Session("wk_ComCd")

    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, xTempTbl, "afGetHiduke(default_Control.asp)", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		agstrMessage = MSG_ERR001
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			agstrMessage = MSG_ERR001
        Else
			agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	'取得企業情報をセット
	xstrKessanD   = Right("00" & xTempTbl(1,0),2)	'決算日
	xstrKessanM   = Right("00" & xTempTbl(0,0),2)	'決算月
	xintNendoFlg  = CLng(xTempTbl(2,0))				'年度ﾌﾗｸﾞ
	xintGetudoFlg = CLng(xTempTbl(3,0))				'月度ﾌﾗｸﾞ
	xintDefDay    = CLng(xTempTbl(4,0))				'初期日付
	
	'基点日の算出
	Call csGetGetudo(xstrCreateDate, xstrKessanD ,xintGetudoFlg, xintGetsudo)
	Call csGetGetudoDate(xintGetsudo, xstrKessanD, xintGetudoFlg, agstrDefault_KitenDay, xTemp)
	
	'初期表示年月日を算出
	xintDispDefDay = Format(DateAdd("d", (-1 * xintDefDay), xstrCreateDate), "yyyy/mm/dd")
	'初期表示月度を算出
	Call csGetGetudo(xintDispDefDay, xstrKessanD, xintGetudoFlg, xintDispDefMonth)
	'初期表示年度を算出
	xintDispDefYear = cfGetTaisyoNendo(xintDispDefMonth, xstrKessanM, xstrKessanD, xintNendoFlg, xintGetudoFlg)
	
	'締日、月度フラグを保持
	agstrDefault_ShimeDay   = xstrKessanD
	agintDefault_GatsudoFlg = xintGetudoFlg
	
	'正常終了
	afGetHiduke = True
	
End Function


'******
'*----- 更新処理向け
'******

Sub GetOuenTenpoList(ByRef rListCnt, ByRef rListTbl(), ByRef rListKotuhiTbl(), ByRef rListSiharaimotoTbl())
'************************************************************************
'*	関数名			: Sub GetOuenTenpoList
'*	機能概要		: 応援店舗リストの取得
'*	引数			: ByRef rListCnt：応援店舗リストデータ数(OUT)
'*					: ByRef rListTbl：応援店舗リストデータ(OUT)
'*					: ByRef rListKotuhiTbl：応援店舗応援交通費リストデータ(OUT)
'*					: ByRef rListKotuhiTbl：応援店舗応援交通費支払元リストデータ(OUT)
'*	備考			:
'*	更新履歴		: Rev 12.6.1  Function afTouroku_OuenTenpoから分離 by 吉村
'*	　　　　		: Rev 15.6.8  応援交通費対応 by 田中
'*          　　　　: Rev 15.12.03 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim xTenpoOuenCheck             '店舗チェック
Dim xTenpoOuenKotsuhi           '応援交通費
Dim xTenpoKotuhiSiharaimoto     '交通費支払元
Dim xArray                      '選択店舗格納用配列
Dim xArrayOuenKotuhi            '選択店舗応援交通費格納用配列
Dim xArrayKotuhiSiharaimoto     '選択店舗交通費支払元格納用配列
Dim xIdx                        '店舗毎情報取得Index
Dim xIdx2                       '明細行用Index
Dim xGaitouCnt                  '選択店舗該当件数
Dim xGetCntFlg                  '取得件数判定ﾌﾗｸﾞ
Dim xGaitou                     '選択店舗該当ﾌﾗｸﾞ
Dim xFcOwnerIndex               'FC用Index
	
	If CStr(Trim(Request("selOuen"))) <> "1" Then
		'応援ﾌﾗｸﾞ = 0[応援不可]
		Erase rListTbl
		rListCnt = 0
		Exit Sub
	End If
	If CStr(Trim(Request("chkAllTenpoOuen"))) = "1" Then
		'全店舗応援にチェック有
		Erase rListTbl
		rListCnt = 0
		Exit Sub
	End If
	xTenpoOuenCheck = CStr(Trim(Request("chkTenpoOuen")))
	If xTenpoOuenCheck = "" Then
		'どの店舗にもチェックなし
		Erase rListTbl
		rListCnt = 0
		Exit Sub
	End If
	If InStr(1, xTenpoOuenCheck, ",") > 0 Then
        '選択店舗が複数
        xGetCntFlg = 0 
		xArray = Split(xTenpoOuenCheck, ",")
		rListCnt = Ubound(xArray) + 1
		ReDim rListTbl(Ubound(xArray))
		ReDim rListKotuhiTbl(Ubound(xArray))
		ReDim rListSiharaimotoTbl(Ubound(xArray))
    	xTenpoOuenKotsuhi = CStr(Trim(Request("txtOuenKotsuhi")))
		xArrayOuenKotuhi = Split(xTenpoOuenKotsuhi, ",")
		xArrayKotuhiSiharaimoto = Split(xTenpoOuenCheck, ",")
        If UBound(xArrayKotuhiSiharaimoto, 1) <> Ubound(xArrayOuenKotuhi, 1) Then
            xGetCntFlg = 1
        End If
        xGaitouCnt = 0
        xGaitou = 0
        '本部とｼﾞｰｻﾞｰで取得indexが1つずれるため、ﾛｸﾞｲﾝ判定
	    If afIsTMF611() Then
            xFcOwnerIndex = 1
        Else
            xFcOwnerIndex = 0
        End If

        For xIdx2 = 0 To rListCnt - 1
            For xIdx = 0 To apTenpoCnt - 1
                If CStr(Trim(xArray(xIdx2))) = CStr(apTenpoTbl(0 + xFcOwnerIndex, xIdx)) Then
                    If xGaitou = 0 Then
			            rListTbl(xIdx2) = Trim(xArray(xGaitouCnt))
                        If xGetCntFlg = 0 Then
	    		            rListKotuhiTbl(xIdx2) = Trim(xArrayOuenKotuhi(xGaitouCnt))
                        Else
        		            rListKotuhiTbl(xIdx2) = Trim(xArrayOuenKotuhi(xIdx))
                        End If    
                        rListSiharaimotoTbl(xIdx2) = CStr(Trim(Request("rdoShiharai_" & xIdx)))
                        xGaitouCnt = xGaitouCnt + 1
                        xGaitou = 1
                        exit for
                    End If
                End If
            Next
            xGaitou = 0
        Next


	Else
        '選択店舗が１つ
		rListCnt = 1
		ReDim rListTbl(0)
		ReDim rListKotuhiTbl(0)
		ReDim rListSiharaimotoTbl(0)
        '本部とｼﾞｰｻﾞｰで取得indexが1つずれるため、ﾛｸﾞｲﾝ判定
	    If afIsTMF611() Then
            xFcOwnerIndex = 1
        Else
            xFcOwnerIndex = 0
        End If

        For xIdx = 0 To apTenpoCnt - 1
            If CStr(xTenpoOuenCheck) = CStr(apTenpoTbl(0 + xFcOwnerIndex, xIdx)) Then
		        rListTbl(0) = xTenpoOuenCheck
		        rListKotuhiTbl(0) =CStr(Trim(Request("txtOuenKotsuhi")))
		        rListSiharaimotoTbl(0) = CStr(Trim(Request("rdoShiharai_" & xIdx)))
                Exit For
            End If 
        Next 

	End If
	
End Sub

Function afIsContains(ByVal vListTbl(), ByVal vListCount, ByVal vTenpoCd)
'************************************************************************
'*	関数名			: Function afIsContains
'*	機能概要		: 指定店舗CDがリストに含まれているか判定する
'*	引数			: ByVal vListTbl  ：応援店舗リストデータ(IN)
'*					: ByVal vListCount：応援店舗リストデータ数(IN)
'*					: ByVal vTenpoCd  ：店舗CD(IN)
'*	戻り値			: True:含まれる、False:含まれない
'*	備考			:
'*	更新履歴		: Rev 12.6.1  Function afTouroku_OuenTenpoから分離 by 吉村
'************************************************************************
Dim xIdx
	
	afIsContains = False
	
	If vListCount > 0 Then
		For xIdx = 0 To Ubound(vListTbl)
			If CStr(vListTbl(xIdx)) = CStr(vTenpoCd) Then
				afIsContains = True
				Exit Function
			End If
		Next
	End If
	
End Function
%>

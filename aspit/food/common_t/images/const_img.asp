<!-- Rev 22.9.22 const_img.asp -->
<%
'************************************************************************
'*  ファイル名  : const_img.asp
'*  機能概要    : システム上で共通使用する画像のパスを全て定数宣言する
'*  備考        : このファイルの更新時は今後更新履歴は書かない。
'*              : ★更新履歴の２行目以降は定期的に削除して差し替えること
'*  更新履歴    : Rev 14.10.30 新規作成 vbs_const.asp から分離 吉村
'*              : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'*              : Rev 24.6.17 V2A9-856 iOS17・Android13対応（s-1248） by 横尾
'************************************************************************
'★★★ 注意事項 ★★★
' ファイル名・定数名の命名時はすでにあるものを参考にすること
' プレフィックスを他と合わせること
' コマンドボタンなどアクションと起点となるボタンの固有部分は原則「動詞」+「名詞」とすること

'更新リビジョン
Const COMMON_T_GIF_REVISION = "24.7.25"
'------------------------------------------------------
' 画像ファイルパス
'------------------------------------------------------
'背景
Const G_CON_IMG_BG_SM_TA						= "../../../food/common_t/images/background/sm_ta.gif"					'ポータルシステムメニュー背景(ta)
Const G_CON_IMG_BG_SM_TB						= "../../../food/common_t/images/background/sm_tb.gif"					'ポータルシステムメニュー背景(tb)
Const G_CON_IMG_BG_SSM_TA						= "../../../food/common_t/images/background/ssm_ta.gif"					'ポータルサブシステムメニュー背景(ta)
Const G_CON_IMG_BG_SSM_TB						= "../../../food/common_t/images/background/ssm_tb.gif"					'ポータルサブシステムメニュー背景(tb)

'カレンダー
Const G_CON_IMG_CALENDER						= "../../../food/common_t/images/calender/calender.gif"					'カレンダーアイコン
Const G_CON_IMG_CALENDER_DIS					= "../../../food/common_t/images/calender/calender_disabled.gif"		'カレンダーアイコン(使用不可)


'------------------------------------------------------
' food/common_t/images/button 配下の画像
'★同系統の操作をするボタンは集めたい

'開閉操作系
'推奨名…"ToggleXXXXXClose" ＆ "ToggleXXXXXOpen"

Const G_CON_IMG_BTN_TOGGLE_BASE_LAYOUT_CLOSE	= "../../../food/common_t/images/button/ToggleBaseLayoutClose.gif"		'標準レイアウトを閉じるボタン
Const G_CON_IMG_BTN_TOGGLE_BASE_LAYOUT_OPEN		= "../../../food/common_t/images/button/ToggleBaseLayoutOpen.gif"		'標準レイアウトを開くボタン

Const G_CON_IMG_BTN_CLOSE_LAYER					= "../../../food/common_t/images/button/CloseLayer.gif"					'レイヤーの閉じるボタン
Const G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA		= "../../../food/common_t/images/button/CloseSearchLayer_ta.gif"		'売上管理検索条件レイヤーを閉じるボタン
Const G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA		= "../../../food/common_t/images/button/OpenSearchLayer_ta.gif"			'売上管理検索条件レイヤーを開くボタン
Const G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TB		= "../../../food/common_t/images/button/CloseSearchLayer_tb.gif"		'勤怠管理検索条件レイヤーを閉じるボタン
Const G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB		= "../../../food/common_t/images/button/OpenSearchLayer_tb.gif"			'勤怠管理検索条件レイヤーを開くボタン
Const G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TF		= "../../../food/common_t/images/button/CloseSearchLayer_tf.gif"		'小口管理検索条件レイヤーを閉じるボタン
Const G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TF		= "../../../food/common_t/images/button/OpenSearchLayer_tf.gif"			'小口管理検索条件レイヤーを開くボタン
Const G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH		= "../../../food/common_t/images/button/CloseSearchLayer_th.gif"		'発注管理検索条件レイヤーを閉じるボタン
Const G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TH		= "../../../food/common_t/images/button/OpenSearchLayer_th.gif"			'発注管理検索条件レイヤーを開くボタン
Const G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TJ		= "../../../food/common_t/images/button/CloseSearchLayer_tj.gif"		'業者_受注管理検索条件レイヤーを閉じるボタン
Const G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TJ		= "../../../food/common_t/images/button/OpenSearchLayer_tj.gif"			'業者_受注管理検索条件レイヤーを開くボタン
Const G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TG		= "../../../food/common_t/images/button/CloseSearchLayer_tg.gif"		'在庫管理検索条件レイヤーを閉じるボタン
Const G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TG		= "../../../food/common_t/images/button/OpenSearchLayer_tg.gif"			'在庫管理検索条件レイヤーを開くボタン
Const G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TN		= "../../../food/common_t/images/button/CloseSearchLayer_tn.gif"		'国分受発注検索条件レイヤーを閉じるボタン
Const G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TN		= "../../../food/common_t/images/button/OpenSearchLayer_tn.gif"			'国分受発注検索条件レイヤーを開くボタン


'PDF操作系
Const G_CON_IMG_BTN_PDF_CLEAR					= "../../../food/common_t/images/button/PdfClear.gif"					'PDFのクリアボタン
Const G_CON_IMG_BTN_PDF_CLOSE					= "../../../food/common_t/images/button/PdfClose.gif"					'PDFの閉じるボタン
Const G_CON_IMG_BTN_PDF_SETTEI					= "../../../food/common_t/images/button/PdfSettei.gif"					'PDFの設定ボタン



'（形状問わず）登録系
'推奨名…"InsertXXX"


'（形状問わず）保存系
'推奨名…"SaveXXX"


'（形状問わず）複写系
'推奨名…"CopyXXX"
Const G_CON_IMG_BTN_COPY						= "../../../food/common_t/images/button/Copy.gif"						'長方形・複写
Const G_CON_IMG_BTN_COPY_SHORT					= "../../../food/common_t/images/button/CopyShort.gif"					'長方形・複写ボタン(小)
Const G_CON_IMG_BTN_COPY_SHORT_OFF				= "../../../food/common_t/images/button/CopyShort_off.gif"				'長方形・複写ボタン(小)(無効)
Const G_CON_IMG_BTN_COPY_DETAILSDISP			= "../../../food/common_t/images/button/CopyDetailsDisp.gif"			'長方形・複写内容表示
Const G_CON_IMG_BTN_COPY_EXEC					= "../../../food/common_t/images/button/CopyExec.gif"					'長方形・複写実行
Const G_CON_IMG_BTN_COPYMOTO_TENPO				= "../../../food/common_t/images/button/CopyMotoTenpo.gif"				'角丸型・複写元店舗確定
Const G_CON_IMG_BTN_COPYSAKI_TENPO				= "../../../food/common_t/images/button/CopySakiTenpo.gif"				'角丸型・複写先店舗確定
Const G_CON_IMG_BTN_COPYMOTO_KAKUTEI			= "../../../food/common_t/images/button/CopyMotoKakutei.png"			'角丸型・複写元確定
Const G_CON_IMG_BTN_COPYSAKI_KAKUTEI			= "../../../food/common_t/images/button/CopySakiKakutei.png"			'角丸型・複写先確定
Const G_CON_IMG_BTN_COPY_OVERWRITE_COPYSAKI		= "../../../food/common_t/images/button/CopyOverwriteCopySaki.gif"		'角丸型・複写先に上書き複写
Const G_CON_IMG_BTN_COPY_ONLY_CHORIKOUTEI_NONE	= "../../../food/common_t/images/button/CopyOnlyChorikouteiNone.gif"	'角丸型・存在しない調理工程表のみ複写
Const G_CON_IMG_BTN_SUB_TASSEIRITSU_COPY		= "../../../food/common_t/images/button/SubTasseiritsuCopy.gif"			'角丸型・当年予算金額×曜日別達成率を複写ボタン
Const G_CON_IMG_BTN_ZENNENCOPY					= "../../../food/common_t/images/button/SubZennenCopy.gif"				'角丸型・明細部の前年情報複写ボタン(予算比率入力で使用)
Const G_CON_IMG_BTN_TEIKEIBUN_COPY				= "../../../food/common_t/images/button/SubTeikeibunCopy.gif"			'角丸型・定型文をコピーボタン
Const G_CON_IMG_BTN_ZENKAIBUN_COPY				= "../../../food/common_t/images/button/SubZenkaiHonbunCopy.gif"		'角丸型・前回本文をコピーボタン
Const G_CON_IMG_BTN_SUB_COPYINSERT				= "../../../food/common_t/images/button/SubCopyInsert.gif"				'正方形・サブ画面の複写登録ボタン

'（形状問わず）更新系
'推奨名…"UpdateXXX"


'（形状問わず）削除系
'推奨名…"DeleteXXX"


'（形状問わず）反映系
'推奨名…"ReflectXXX"
Const G_CON_IMG_BTN_REFLECT	    				= "../../../food/common_t/images/button/Reflect.gif"					'長方形・反映ボタン
Const G_CON_IMG_BTN_REFLECT_ALL					= "../../../food/common_t/images/button/ReflectAll.gif"					'長方形・全反映ボタン
Const G_CON_IMG_BTN_REFLECT_TO_LIST				= "../../../food/common_t/images/button/ReflectToList.gif"				'長方形・一覧に反映させるボタン
Const G_CON_IMG_BTN_REFLECT_PLANNED_VALUE		= "../../../food/common_t/images/button/ReflectPlannedValue.gif"		'長方形・計画値を反映ボタン
Const G_CON_IMG_BTN_REFLECT_ACTUAL_VALUE		= "../../../food/common_t/images/button/ReflectActualValue.gif"			'長方形・実績値を反映ボタン
Const G_CON_IMG_BTN_REFLECTION_SELECT			= "../../../food/common_t/images/button/ReflectionOfSelected.gif"		'長方形・選択分を反映ボタン
Const G_CON_IMG_BTN_MEISAI_HANEI				= "../../../food/common_t/images/button/Meisai_Hanei.gif"			    '長方形・(チェック)反映ボタン
Const G_CON_IMG_BTN_SUB_MEISAI_HANEI			= "../../../food/common_t/images/button/SubMeisaiHanei.gif"				'長方形・反映ボタン
Const G_CON_IMG_BTN_SUB_MEISAI_HANEI_OFF		= "../../../food/common_t/images/button/SubMeisaiHanei_off.gif"			'長方形・反映ボタン（無効）
Const G_CON_IMG_BTN_REFLECTION_BY_SHIFT			= "../../../food/common_t/images/button/ReflectionByShift.gif"			'角丸型・シフト反映ボタン
Const G_CON_IMG_BTN_ALL_REFLECTION				= "../../../food/common_t/images/button/AllReflection.gif"				'角丸型・一括反映ボタン
Const G_CON_IMG_BTN_ALL_REFLECTION_BY_SHIFT		= "../../../food/common_t/images/button/AllReflectionByShift.gif"		'角丸型・シフト上書反映ボタン
Const G_CON_IMG_BTN_ALL_APPLY_REFLECTION		= "../../../food/common_t/images/button/AllApplyReflection.gif"			'角丸型・申請(休暇)一括反映ボタン
Const G_CON_IMG_BTN_SUB_HANEI					= "../../../food/common_t/images/button/SubHanei.gif"					'角丸型・(回り矢印)反映ボタン
Const G_CON_IMG_BTN_SUB_HANEI_ALL				= "../../../food/common_t/images/button/SubHaneiAll.gif"				'角丸型・(回り矢印)全て反映ボタン
Const G_CON_IMG_BTN_SUB_MST_TANKA_HANEI			= "../../../food/common_t/images/button/SubMstTankaHanei.gif"			'角丸型・マスタ単価反映ボタン


'（形状問わず）帳票出力系
'推奨名…"PreviewXXX"
Const G_CON_IMG_BTN_PREVIEW_SAMPLE_HONBU		= "../../../food/common_t/images/button/PreviewSampleHonbu.gif"			'長方形・サンプル(本部用)ボタン
Const G_CON_IMG_BTN_PREVIEW_SAMPLE_TENPO		= "../../../food/common_t/images/button/PreviewSampleTenpo.gif"			'長方形・サンプル(店舗用)ボタン
Const G_CON_IMG_BTN_PREVIEW_CREATED_DATA		= "../../../food/common_t/images/button/PreviewCreatedData.gif"			'長方形・作成完了ﾃﾞｰﾀ出力ボタン
Const G_CON_IMG_BTN_PREVIEW_KOUKAI_DATA			= "../../../food/common_t/images/button/PreviewKoukaiData.gif"			'長方形・公開中ﾃﾞｰﾀ出力ボタン
Const G_CON_IMG_BTN_PREVIEW_RECTANGLE			= "../../../food/common_t/images/button/Preview_Rectangle.gif"			'長方形・プレビューボタン


'（形状問わず）画面遷移系
'推奨名…"GotoXXX"
Const G_CON_IMG_BTN_GOTO_TCF080					= "../../../food/common_t/images/button/GotoTCF080.gif"					'角丸型・調理工程表画面へボタン



'↓以下未整理
Const G_CON_IMG_BTN_APPEND						        = "../../../food/common_t/images/button/Append.gif" 
Const G_CON_IMG_BTN_PORTAL_MENU					        = "../../../food/common_t/images/button/PortalMenulist.gif?Rev=" & COMMON_T_GIF_REVISION	        'ポータルのメニューボタン
Const G_CON_IMG_BTN_PORTAL_TOGGLE_DW			        = "../../../food/common_t/images/button/PortalToggleDown.gif"			        'ポータルの表示切替ボタン(down)
Const G_CON_IMG_BTN_PORTAL_TOGGLE_UP			        = "../../../food/common_t/images/button/PortalToggleUp.gif"				        'ポータルの表示切替ボタン(up)
Const G_CON_IMG_BTN_SUB_NEXT_DATA				        = "../../../food/common_t/images/button/SubNextData.gif"				        'サブ画面の次データボタン(up)
Const G_CON_IMG_BTN_SUB_PREV_DATA				        = "../../../food/common_t/images/button/SubPrevData.gif"				        'サブ画面の前データボタン(up)
Const G_CON_IMG_BTN_SUB_NEXT                            = "../../../food/common_t/images/button/SubNext.gif"                            'サブ画面の次へボタン(up)
Const G_CON_IMG_BTN_SUB_PREV                            = "../../../food/common_t/images/button/SubPrev.gif"                            'サブ画面の前へボタン(up)
Const G_CON_IMG_BTN_SUB_CLEAR					        = "../../../food/common_t/images/button/SubClear.gif"					        'サブ画面のクリアボタン(up)
Const G_CON_IMG_BTN_SUB_RESET					        = "../../../food/common_t/images/button/SubReset.gif"					        'サブ画面のリセットボタン(up)
Const G_CON_IMG_BTN_SUB_SEARCH					        = "../../../food/common_t/images/button/SubSearch.gif"					        'サブ画面の検索ボタン(up)
Const G_CON_IMG_BTN_SUB_SEARCH_NEWTANKA			        = "../../../food/common_t/images/button/SubNewTankaSearch.gif"			        'サブ画面の最新単価検索ボタン
Const G_CON_IMG_BTN_SUB_SEARCH_AGAIN			        = "../../../food/common_t/images/button/SubSearchAgain.gif"				        'サブ画面の再検索ボタン
Const G_CON_IMG_BTN_SUB_SELECT_ALL				        = "../../../food/common_t/images/button/SubSelectAll.gif"				        'サブ画面の全選択ボタン
Const G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL		        = "../../../food/common_t/images/button/SubSelectAllCancel.gif"			        'サブ画面の全選択解除ボタン
Const G_CON_IMG_BTN_SUB_SAVE					        = "../../../food/common_t/images/button/SubSave.gif"					        'サブ画面の保存ボタン
Const G_CON_IMG_BTN_SUB_SHONIN					        = "../../../food/common_t/images/button/SubShonin.gif"					        'サブ画面の承認ボタン
Const G_CON_IMG_BTN_SUB_TRANSMIT				        = "../../../food/common_t/images/button/SubTransmit.gif"				        'サブ画面の送信ボタン
Const G_CON_IMG_BTN_SUB_INSERT					        = "../../../food/common_t/images/button/SubInsert.gif"					        'サブ画面の登録ボタン
Const G_CON_IMG_BTN_SUB_UPDATE					        = "../../../food/common_t/images/button/SubUpdate.gif"					        'サブ画面の更新ボタン
Const G_CON_IMG_BTN_SUB_DELETE					        = "../../../food/common_t/images/button/SubDelete.gif"					        'サブ画面の削除ボタン
Const G_CON_IMG_BTN_SUB_RETURN					        = "../../../food/common_t/images/button/SubReturn.gif"					        'サブ画面の戻るボタン
Const G_CON_IMG_BTN_SUB_ADD_ROW					        = "../../../food/common_t/images/button/SubAddRow.gif"					        'サブ画面の行追加ボタン
Const G_CON_IMG_BTN_SUB_ADD_USER				        = "../../../food/common_t/images/button/SubAddUser.gif"					        'サブ画面のユーザ追加ボタン
Const G_CON_IMG_BTN_SUB_ADD_MEISAI				        = "../../../food/common_t/images/button/SubAddMeisai.gif"				        'サブ画面の明細追加ボタン
Const G_CON_IMG_BTN_SUB_OUTPUT					        = "../../../food/common_t/images/button/SubOutput.gif"					        'サブ画面の出力ボタン
Const G_CON_IMG_BTN_SUB_REDISPLAY				        = "../../../food/common_t/images/button/SubRedisplay.gif"				        'サブ画面の再表示ボタン
Const G_CON_IMG_BTN_SUB_SETTEI					        = "../../../food/common_t/images/button/SubSettei.gif"					        'サブ画面の設定ボタン
Const G_CON_IMG_BTN_SUB_MAIL_SEND				        = "../../../food/common_t/images/button/SubMailSend.gif"				        'サブ画面のメール送信ボタン
Const G_CON_IMG_BTN_SUB_NOTICE_SEND				        = "../../../food/common_t/images/button/SubNoticeSend.gif"				        'サブ画面の通知送信ボタン
Const G_CON_IMG_BTN_SUB_EDIT					        = "../../../food/common_t/images/button/SubEdit.gif"					        '明細部の編集ボタン
Const G_CON_IMG_BTN_SUB_MODIFY					        = "../../../food/common_t/images/button/SubModify.gif"					        '明細部の修正ボタン
Const G_CON_IMG_BTN_SUB_SETTING					        = "../../../food/common_t/images/button/SubSetting.gif"					        '明細部の設定ボタン
Const G_CON_IMG_BTN_SUB_SETTING_OFF				        = "../../../food/common_t/images/button/SubSetting_off.gif"				        '明細部の設定ボタン（無効）
Const G_CON_IMG_BTN_SUB_DISPSETTEI				        = "../../../food/common_t/images/button/SubDispSettei.gif"				        '明細部の設定表示ボタン
Const G_CON_IMG_BTN_SUB_BROWSE					        = "../../../food/common_t/images/button/SubBrowse.gif"					        '明細部の閲覧ボタン
Const G_CON_IMG_BTN_SUB_COPY					        = "../../../food/common_t/images/button/SubCopy.gif"					        '明細部の複製ボタン
Const G_CON_IMG_BTN_SUB_DELETE2					        = "../../../food/common_t/images/button/SubDelete2.gif"					        '明細部の削除ボタン
Const G_CON_IMG_BTN_SUB_REMOVE					        = "../../../food/common_t/images/button/SubRemove.gif"					        '明細部の解除ボタン
Const G_CON_IMG_BTN_SUB_ADD						        = "../../../food/common_t/images/button/SubAdd.gif"						        '明細部の追加ボタン
Const G_CON_IMG_BTN_SUB_DOWNLOAD				        = "../../../food/common_t/images/button/SubDownload.gif"				        '明細部のダウンロードボタン
Const G_CON_IMG_BTN_SUB_OUTPUT_SAMPLE			        = "../../../food/common_t/images/button/SubOutputSample.gif"			        '明細部のサンプル出力ボタン
Const G_CON_IMG_BTN_SUB_GO_DETAIL				        = "../../../food/common_t/images/button/SubGoDetail.gif"				        '詳細設定ボタン
Const G_CON_IMG_BTN_SUB_ADDTION					        = "../../../food/common_t/images/button/SubAddition.gif"				        '明細部の追加ボタン
Const G_CON_IMG_BTN_SUB_NOADDTION				        = "../../../food/common_t/images/button/SubNoAdd.gif"					        '明細部の追加済ボタン
Const G_CON_IMG_BTN_SUB_CONFIG_FORMULA			        = "../../../food/common_t/images/button/SubConfigFormula.gif"			        '明細部の計算式設定ボタン
Const G_CON_IMG_BTN_SUB_CONFIG_STRING			        = "../../../food/common_t/images/button/SubConfigString.gif"			        '明細部の文字列設定ボタン
Const G_CON_IMG_BTN_SUB_TEMPSAVE				        = "../../../food/common_t/images/button/SubTempSave.gif"				        '一時保存ボタン
Const G_CON_IMG_BTN_SUB_TEMPDELETE				        = "../../../food/common_t/images/button/SubTempDelete.gif"				        '一時削除ボタン
Const G_CON_IMG_BTN_SUB_ADD_OUEN				        = "../../../food/common_t/images/button/SubAddOuen.gif"					        '応援先追加ボタン
Const G_CON_IMG_BTN_SUB_ADD_MENU				        = "../../../food/common_t/images/button/AddMenu.gif"					        'ﾒﾆｭｰ追加ボタン
Const G_CON_IMG_BTN_SUB_ADD_TENPO				        = "../../../food/common_t/images/button/AddTenpo.gif"					        '店舗追加ボタン
Const G_CON_IMG_BTN_MAXIMIZE					        = "../../../food/common_t/images/button/Maximize.gif"					        'テーブル項目の最大化ボタン
Const G_CON_IMG_BTN_MINIMIZE					        = "../../../food/common_t/images/button/Minimize.gif"					        'テーブル項目の最小化ボタン
Const G_CON_IMG_BTN_MAXIMIZE_TB					        = "../../../food/common_t/images/button/Maximize_tb.gif"				        'テーブル項目の最大化ボタン(tb系)
Const G_CON_IMG_BTN_MINIMIZE_TB					        = "../../../food/common_t/images/button/Minimize_tb.gif"				        'テーブル項目の最小化ボタン(tb系)
Const G_CON_IMG_BTN_MAXIMIZE_BLACK				        = "../../../food/common_t/images/button/Maximize_black.gif"				        'テーブル項目の最大化ボタン(black)
Const G_CON_IMG_BTN_MINIMIZE_BLACK				        = "../../../food/common_t/images/button/Minimize_black.gif"				        'テーブル項目の最小化ボタン(black)
Const G_CON_IMG_BTN_ALLDATA_PDF					        = "../../../food/common_t/images/button/SubAllDataPDF.gif"				        '明細部の全データ出力ボタン
Const G_CON_IMG_BTN_SELECTDATA_PDF				        = "../../../food/common_t/images/button/SubSelectedDataPDF.gif"			        '明細部の選択データ出力ボタン
Const G_CON_IMG_BTN_DATA_PDF					        = "../../../food/common_t/images/button/SubDataPDF.gif"					        '明細部のデータ出力ボタン（店舗ログイン時）
Const G_CON_IMG_BTN_NENYOSAN					        = "../../../food/common_t/images/button/SubNenyosanApportion.gif"		        '明細部の年予算振分ボタン(月別予算入力で使用)
Const G_CON_IMG_BTN_TUKIYOSAN					        = "../../../food/common_t/images/button/SubTukiyosanApportion.gif"		        '明細部の年予算振分ボタン(日別予算入力で使用)
Const G_CON_IMG_BTN_CLOSE_MEISAI				        = "../../../food/common_t/images/button/CloseMeisai.gif"				        '明細部の項目閉じるボタン(売上比較分析で使用)
Const G_CON_IMG_BTN_HOLIDAY_SETTING				        = "../../../food/common_t/images/button/HolidaySetting.gif"				        '休日設定ボタン
Const G_CON_IMG_BTN_PREVIEW						        = "../../../food/common_t/images/button/Preview.gif"					        'プレビューボタン
Const G_CON_IMG_BTN_RECALCULATION				        = "../../../food/common_t/images/button/Recalculation.gif"				        '再計算ボタン
Const G_CON_IMG_BTN_TEXT_INPUT					        = "../../../food/common_t/images/button/TextInput.gif"					        'text入力ボタン
Const G_CON_IMG_BTN_ARROW_SINGLE				        = "../../../food/common_t/images/button/ArrowSingle.gif"				        '矢印(1個)ボタン
Const G_CON_IMG_BTN_ARROW_DOUBLE				        = "../../../food/common_t/images/button/ArrowDouble.gif"				        '矢印(2個)ボタン
Const G_CON_IMG_BTN_CHECK						        = "../../../food/common_t/images/button/Check.gif"						        '確認ボタン
Const G_CON_IMG_BTN_EMPLOYEE_CHECK				        = "../../../food/common_t/images/button/CheckEmployee.gif"				        '社員確認ボタン
Const G_CON_IMG_BTN_PA_CHECK					        = "../../../food/common_t/images/button/CheckPA.gif"					        'PA確認ボタン
Const G_CON_IMG_BTN_RELEASE						        = "../../../food/common_t/images/button/Release.gif"					        '解除ボタン
Const G_CON_IMG_BTN_EMPLOYEE_RELEASE			        = "../../../food/common_t/images/button/ReleaseEmployee.gif"			        '社員解除ボタン
Const G_CON_IMG_BTN_PA_RELEASE					        = "../../../food/common_t/images/button/ReleasePA.gif"					        'PA解除ボタン
Const G_CON_IMG_BTN_INITIALSETTING				        = "../../../food/common_t/images/button/InitialSetting.gif"				        '初期設定ボタン
Const G_CON_IMG_BTN_CLEAR_SHORT					        = "../../../food/common_t/images/button/ClearShort.gif"					        'クリアボタン(小)
Const G_CON_IMG_BTN_ALL_DISPLAY					        = "../../../food/common_t/images/button/Alldisplay.gif"					        '全項目表示ボタン
Const G_CON_IMG_BTN_SETTING_EXCLUDE_DAY			        = "../../../food/common_t/images/button/SettingExcludeDay.gif"			        '売上除外日選択ボタン
Const G_CON_IMG_BTN_PAGE_PREV2					        = "../../../food/common_t/images/button/PagePrev2.gif"					        '『先頭ページに戻る』ボタン
Const G_CON_IMG_BTN_PAGE_PREV					        = "../../../food/common_t/images/button/PagePrev.gif"					        '『前ページに戻る』ボタン
Const G_CON_IMG_BTN_PAGE_NEXT					        = "../../../food/common_t/images/button/PageNext.gif"					        '『次ページに進む』ボタン
Const G_CON_IMG_BTN_PAGE_NEXT2					        = "../../../food/common_t/images/button/PageNext2.gif"					        '『最終ページに進む』ボタン
Const G_CON_IMG_BTN_STEP_PREV					        = "../../../food/common_t/images/button/StepPrev.gif"					        '『前のステップへ戻る』ボタン
Const G_CON_IMG_BTN_FILE						        = "../../../food/common_t/images/button/File.gif"						        '『ファイル』ボタン
Const G_CON_IMG_BTN_TOGGLE_CLOSE				        = "../../../food/common_t/images/button/ToggleClose.gif"				        '『閉じる』ボタン
Const G_CON_IMG_BTN_TOGGLE_OPEN					        = "../../../food/common_t/images/button/ToggleOpen.gif"					        '『開く』ボタン
Const G_CON_IMG_BTN_TOGGLE2_CLOSE				        = "../../../food/common_t/images/button/Toggle2Close.gif"				        '『閉じる』（∧）ボタン
Const G_CON_IMG_BTN_TOGGLE2_OPEN				        = "../../../food/common_t/images/button/Toggle2Open.gif"				        '『開く』（∨）ボタン
Const G_CON_IMG_BTN_SUB_CONFIG					        = "../../../food/common_t/images/button/SubConfig.gif"					        '設定ボタン
Const G_CON_IMG_BTN_SUB_CONFIG2					        = "../../../food/common_t/images/button/SubConfig2.gif"					        '設定ボタン
Const G_CON_IMG_BTN_SUB_ADD_ALL					        = "../../../food/common_t/images/button/SubAddAll.gif"					        'サブ画面の全て追加ボタン
Const G_CON_IMG_BTN_SUB_RELEASE_ALL				        = "../../../food/common_t/images/button/SubReleaseAll.gif"				        'サブ画面の全て解除ボタン
Const G_CON_IMG_BTN_SUB_SEPARATE_DEL			        = "../../../food/common_t/images/button/SubSeparateSettingDel.gif"		        'サブ画面の個別設定削除ボタン
Const G_CON_IMG_BTN_SEPARATE_SETTING			        = "../../../food/common_t/images/button/SeparateSetting.gif"			        '個別設定ボタン
Const G_CON_IMG_BTN_SETTING_MODIFY				        = "../../../food/common_t/images/button/SettingModify.gif"				        '設定修正ボタン
Const G_CON_IMG_BTN_MODIFY_DATA					        = "../../../food/common_t/images/button/ModifyData.gif"					        'データ修正ボタン
Const G_CON_IMG_BTN_NYURYOKU_ORANGE				        = "../../../food/common_t/images/button/Nyuryoku_orange.gif"			        '入力ボタン(orange)
Const G_CON_IMG_BTN_CANCEL_DENPYO				        = "../../../food/common_t/images/button/CancelDenpyo.gif"				        '伝票取消ボタン
Const G_CON_IMG_BTN_ISAN_DISP					        = "../../../food/common_t/images/button/IsanDisp.gif"					        '違算情報表示ボタン
Const G_CON_IMG_BTN_ISAN_NON_DISP				        = "../../../food/common_t/images/button/IsanNonDisp.gif"				        '違算情報非表示ボタン
Const G_CON_IMG_BTN_ISAN_KESHIKOMI				        = "../../../food/common_t/images/button/IsanKeshikomi.gif"				        '違算消込ボタン
Const G_CON_IMG_BTN_MODIFY						        = "../../../food/common_t/images/button/Modify.gif"						        '修正を行うボタン
Const G_CON_IMG_BTN_OUTPUT_RETURNMEISAI			        = "../../../food/common_t/images/button/OutputReturnMeisai.gif"			        '返品明細書を出力するボタン
Const G_CON_IMG_BTN_RETURN_LIST					        = "../../../food/common_t/images/button/ReturnList.gif"					        '一覧に戻るボタン
Const G_CON_IMG_BTN_STRETCH_NEWDENPYO_INSERT	        = "../../../food/common_t/images/button/StretchNewDenpyoInsert.gif"		        '続けて新規伝票登録を行うボタン
Const G_CON_IMG_BTN_NEWDENPYO_INSERT			        = "../../../food/common_t/images/button/NewDenpyoInsert.gif"			        '新規伝票登録を行うボタン
Const G_CON_IMG_BTN_ADD_SYOKUZAI_SELECT			        = "../../../food/common_t/images/button/AddSyokuzaiSelect.gif"			        '追加食材選択ボタン
Const G_CON_IMG_BTN_FILE_HEADER_OFF				        = "../../../food/common_t/images/button/FileHeader_off.gif"				        'ダウンロードパターン設定・ファイルヘッダ
Const G_CON_IMG_BTN_FILE_HEADER_ON				        = "../../../food/common_t/images/button/FileHeader_on.gif"				        'ダウンロードパターン設定・ファイルヘッダ
Const G_CON_IMG_BTN_DATA_HEADER_OFF				        = "../../../food/common_t/images/button/DataHeader_off.gif"				        'ダウンロードパターン設定・伝票ヘッダ
Const G_CON_IMG_BTN_DATA_HEADER_ON				        = "../../../food/common_t/images/button/DataHeader_on.gif"				        'ダウンロードパターン設定・伝票ヘッダ
Const G_CON_IMG_BTN_DATA_MEISAI_OFF				        = "../../../food/common_t/images/button/DataMeisai_off.gif"				        'ダウンロードパターン設定・明細
Const G_CON_IMG_BTN_DATA_MEISAI_ON				        = "../../../food/common_t/images/button/DataMeisai_on.gif"				        'ダウンロードパターン設定・明細
Const G_CON_IMG_BTN_FILE_FOOTER_OFF				        = "../../../food/common_t/images/button/FileFooter_off.gif"				        'ダウンロードパターン設定・ファイルフッタ
Const G_CON_IMG_BTN_FILE_FOOTER_ON				        = "../../../food/common_t/images/button/FileFooter_on.gif"				        'ダウンロードパターン設定・ファイルフッタ
Const G_CON_IMG_BTN_FILE_END_OFF				        = "../../../food/common_t/images/button/FileEnd_off.gif"				        'ダウンロードパターン設定・ファイルエンド
Const G_CON_IMG_BTN_FILE_END_ON					        = "../../../food/common_t/images/button/FileEnd_on.gif"					        'ダウンロードパターン設定・ファイルエンド
Const G_CON_IMG_MOVE_SEARCH						        = "../../../food/common_t/images/button/MoveSearch.gif"					        '『検索画面へ』ボタン
Const G_CON_IMG_MOVE_INSERT						        = "../../../food/common_t/images/button/MoveInsert.gif"					        '『新規登録画面へ』ボタン
Const G_CON_IMG_DISP_SYOKUZAI					        = "../../../food/common_t/images/button/DispSyokuzai.gif"				        '『食材表示』ボタン
Const G_CON_IMG_BTN_DISP_SETTRING				        = "../../../food/common_t/images/button/DisplayItemSettring.gif"		        '表示項目設定を行うボタン
Const G_CON_IMG_BTN_DISP_STANDARD				        = "../../../food/common_t/images/button/StandardDisplayItem.gif"		        '標準表示項目に戻すボタン
Const G_CON_IMG_BTN_OUT_SETTRING				        = "../../../food/common_t/images/button/OutputItemSet.gif"				        '出力項目設定を行うボタン
Const G_CON_IMG_BTN_OUT_STANDARD				        = "../../../food/common_t/images/button/StandardOutputItem.gif"			        '標準出力項目に戻すボタン
Const G_CON_IMG_BTN_DENPYO_DISP					        = "../../../food/common_t/images/button/DenpyoDisp.gif"					        '伝票表示ボタン
Const G_CON_IMG_BTN_DENPYO_DISP_S				        = "../../../food/common_t/images/button/DenpyoDisp_S.gif"				        '伝票表示ボタン(ｽﾏﾎ用)
Const G_CON_IMG_BTN_SHITEINASHI					        = "../../../food/common_t/images/button/ShiteiNashi.gif"				        '指定無しボタン
Const G_CON_IMG_BTN_SELECTPART					        = "../../../food/common_t/images/button/SelectPart.gif"					        '選択分ボタン
Const G_CON_IMG_BTN_SELECTPART_FALSE			        = "../../../food/common_t/images/button/SelectPart_False.gif"			        '未選択分ボタン
Const G_CON_IMG_BTN_SELECTPART_ALL				        = "../../../food/common_t/images/button/SelectPart_All.gif"				        '全件ボタン
Const G_CON_IMG_BTN_CLEAR_MEDIUM				        = "../../../food/common_t/images/button/ClearMedium.gif"				        '【クリア】ボタン(中）
Const G_CON_IMG_BTN_CLEAR_MEDIUM_OFF			        = "../../../food/common_t/images/button/ClearMedium_off.gif"			        '【クリア】ボタン(中）無効
Const G_CON_IMG_BTN_CLEAR_ALL					        = "../../../food/common_t/images/button/ClearAll.gif"					        '【全クリア】ボタン
Const G_CON_IMG_BTN_OUTPUT_NOUHINMEISAI			        = "../../../food/common_t/images/button/OutputNouhinMeisai.gif"			        '納品明細書を出力するボタン
Const G_CON_IMG_BTN_DOWNLOAD_YELLOW				        = "../../../food/common_t/images/button/Download_Yellow.gif"	
Const G_CON_IMG_BTN_GYOTAI_TENPO				        = "../../../food/common_t/images/button/Gyotai_Tenpo.gif"	
Const G_CON_IMG_BTN_OBPRINT						        = "../../../food/common_t/images/button/OBPrint.gif"	
Const G_CON_IMG_BTN_1WEEK_AFTER					        = "../../../food/common_t/images/button/1weekAfter.gif"					        '1週間後へボタン
Const G_CON_IMG_BTN_1WEEK_BEFORE				        = "../../../food/common_t/images/button/1weekBefore.gif"				        '1週間前へボタン
Const G_CON_IMG_BTN_6WEEK_AFTER					        = "../../../food/common_t/images/button/6weekAfter.gif"					        '6週間後へボタン
Const G_CON_IMG_BTN_6WEEK_BEFORE				        = "../../../food/common_t/images/button/6weekBefore.gif"				        '6週間前へボタン
Const G_CON_IMG_BTN_CHK_DISABLED				        = "../../../food/common_t/images/button/ChkDisabled.gif"				        'チェックボックス非活性ボタン
Const G_CON_IMG_BTN_DELETE_ROW					        = "../../../food/common_t/images/button/DeleteRow.gif"					        '明細部の行削除ボタン
Const G_CON_IMG_BTN_ALLSETTING					        = "../../../food/common_t/images/button/AllSetting.gif"					        '一括設定
Const G_CON_IMG_BTN_ALLSETTING_SHORT    		        = "../../../food/common_t/images/button/AllSetting_Short.gif"			        '一括設定
Const G_CON_IMG_BTN_ALLCLEAR					        = "../../../food/common_t/images/button/AllClear.gif"					        '一括クリア
Const G_CON_IMG_BTN_COPY_YAJIRUSHI				        = "../../../food/common_t/images/button/CopyYajirushi.png"				        'コピー↓
Const G_CON_IMG_BTN_JISSEKI						        = "../../../food/common_t/images/button/Jisseki.gif"					        '実績
Const G_CON_IMG_BTN_JISSEKIINFOKAKUTEI			        = "../../../food/common_t/images/button/JissekiInfoKakutei.gif"			        '実績元情報確定
Const G_CON_IMG_BTN_SAIKEISAN					        = "../../../food/common_t/images/button/Saikeisan.gif"					        '再計算
Const G_CON_IMG_BTN_SETTINGTENPO				        = "../../../food/common_t/images/button/SettingTenpo.gif"				        '設定対象店舗確定
Const G_CON_IMG_BTN_SHIBORIKOMI_CANCEL			        = "../../../food/common_t/images/button/ShiborikomiCancel.gif"			        '絞込み解除
Const G_CON_IMG_BTN_SHIBORIKOMI_EXEC			        = "../../../food/common_t/images/button/ShiborikomiExec.gif"			        '明細絞込み実行
Const G_CON_IMG_BTN_SHOKUZAIKAKUTEI				        = "../../../food/common_t/images/button/ShokuzaiKakutei.gif"			        '食材絞込み条件確定
Const G_CON_IMG_BTN_COLOR_DISCRIPTION			        = "../../../food/common_t/images/button/ColorDiscription.gif"			        '色説明ボタン
Const G_CON_IMG_BTN_MEISAI_KAIJO				        = "../../../food/common_t/images/button/Meisai_Kaijo.gif"			            '解除ボタン
Const G_CON_IMG_BTN_NEW_CREATE					        = "../../../food/common_t/images/button/NewCreate.gif"					        '新規作成ボタン
Const G_CON_IMG_BTN_SETTING_DOWNLOAD_TASK		        = "../../../food/common_t/images/button/SettingDownloadTask.gif"		        '定期出力設定ボタン
Const G_CON_IMG_BTN_SETTING_DOWNLOAD_CONDITION	        = "../../../food/common_t/images/button/SettingDownloadCondition.gif"	        '抽出条件設定ボタン
Const G_CON_IMG_BTN_INPUT_HACCHU_COMMENT	            = "../../../food/common_t/images/button/InputHacchuuComment.gif"	            '発注コメント入力ボタン
Const G_CON_IMG_BTN_REG_STATUS_CHECK	                = "../../../food/common_t/images/button/RegStatusCheck.gif"	                    '登録状況を確認するボタン
Const G_CON_IMG_BTN_HELP	                            = "../../../food/common_t/images/button/SubHelp.gif"	                        'ヘルプボタン
Const G_CON_IMG_BTN_EDIT_GRAY					        = "../../../food/common_t/images/button/EditGray.gif"					        'サブ画面の編集ボタン
Const G_CON_IMG_BTN_EDIT_GRAY_LONG				        = "../../../food/common_t/images/button/EditGrayLong.gif"				        'サブ画面の編集ボタン（横長）
Const G_CON_IMG_BTN_FILTER_BY_ALL				        = "../../../food/common_t/images/button/FilterByAll.jpg"				        '(絞込用)「全て」ボタン
Const G_CON_IMG_BTN_FILTER_BY_ERROR				        = "../../../food/common_t/images/button/FilterByError.gif"				        '(絞込用)「Ｅ」(エラー)ボタン
Const G_CON_IMG_BTN_FILTER_BY_WARNING			        = "../../../food/common_t/images/button/FilterByWarning.gif"			        '(絞込用)「Ｗ」(警告)ボタン
Const G_CON_IMG_BTN_FILTER_BY_DISCON			        = "../../../food/common_t/images/button/FilterByDiscon.jpg"				        '(絞込用)「取扱終了分のみ表示」ボタン
Const G_CON_IMG_BTN_REDISPLAY					        = "../../../food/common_t/images/button/Redisplay.gif"					        '再表示ボタン
Const G_CON_IMG_BTN_DESCRIPTION					        = "../../../food/common_t/images/button/Description.gif"				        '説明ボタン
Const G_CON_IMG_BTN_NEWDENPYO_HEADERINFO_USE	        = "../../../food/common_t/images/button/HeadeInfoUseNewDenpyo.gif"		        'ﾍｯﾀﾞ情報を保持し新規伝票を作成
Const G_CON_IMG_BTN_ADD_MEISAI					        = "../../../food/common_t/images/button/AddMeisai.gif"					        '追加するボタン
Const G_CON_IMG_BTN_UPDATE_MEISAI				        = "../../../food/common_t/images/button/UpdateMeisai.gif"				        '内容変更・削除するボタン
Const G_CON_IMG_BTN_UPDATE_MAILADDRESS			        = "../../../food/common_t/images/button/UpdateMailAddress.gif"			        'メールアドレスを設定修正するボタン
Const G_CON_IMG_BTN_KAKUTEI_OF_INPUTNUMBER		        = "../../../food/common_t/images/button/KakuteiOfInputNumber.gif"		        '(数値入力表示用)確定ボタン
Const G_CON_IMG_BTN_SAVE_DOWNLOAD_CONDITION		        = "../../../food/common_t/images/button/SaveDownloadCondition.gif"		        'パターン設定上書き保存ボタン
Const G_CON_IMG_BTN_SORT						        = "../../../food/common_t/images/button/Sort.gif"						        '並び替えボタン
Const G_CON_IMG_BTN_OUTPUTTARGET_SELECTALL		        = "../../../food/common_t/images/button/OutputTargetSelectAll.gif"		        '出力項目全選択ボタン
Const G_CON_IMG_BTN_OUTPUTTARGET_SELECTALLCANCEL        = "../../../food/common_t/images/button/OutputTargetSelectAllCancel.gif"        '出力項目全選択解除ボタン
Const G_CON_IMG_BTN_START_DOWNLOAD				        = "../../../food/common_t/images/button/StartDownload.gif"				        'ダウンロード開始ボタン
Const G_CON_IMG_BTN_SAVE_DOWNLOAD_PATTERN_DETAIL        = "../../../food/common_t/images/button/SaveDownloadPatternDetail.gif"	        'DLパターン出力項目上書き保存ボタン
Const G_CON_IMG_BTN_CREATE_DOWNLOAD_PATTERN		        = "../../../food/common_t/images/button/CreateDownloadPattern.gif"		        'DLパターン新規作成ボタン
Const G_CON_IMG_BTN_NARROW						        = "../../../food/common_t/images/button/Narrow.gif"					            '絞り込みボタン
Const G_CON_IMG_BTN_ALL_DISP					        = "../../../food/common_t/images/button/AllDisp.gif"		    		        '全表示ボタン
Const G_CON_IMG_BTN_FOR_JUGYOIN_MASTER  		        = "../../../food/common_t/images/button/forJugyoinMaster.gif"		            '従業員マスタへ ボタン
Const G_CON_IMG_BTN_FOR_KINTAI_KIHON_MASTER             = "../../../food/common_t/images/button/forKintaiKihonMaster.gif"		        '勤怠基本マスタへ ボタン
Const G_CON_IMG_BTN_CHECK_RIREKI_ALL                    = "../../../food/common_t/images/button/CheckRirekiAll.gif"                     '全ての変更履歴を確認 ボタン
Const G_CON_IMG_BTN_GUIDE_KINTAI_RECALCULATION          = "../../../food/common_t/images/button/GuideKintaiRecalculation.gif"           '勤怠再計算への影響説明 ボタン
Const G_CON_IMG_BTN_MOVE_KINTAI_RECALCULATION           = "../../../food/common_t/images/button/MoveKintaiRecalculation.gif"            '違算人件費チェック／再計算へ ボタン
Const G_CON_IMG_BTN_SHOW_RUIKEI_AND_GENKA		        = "../../../food/common_t/images/button/ShowRuikeiAndGenka.gif"			        '累計金額/原価表示ボタン
Const G_CON_IMG_BTN_SHOW_BUNRUIBETSU_SHUKEI		        = "../../../food/common_t/images/button/ShowBunruibetsuShukei.gif"		        '商品分類別集計ボタン
Const G_CON_IMG_BTN_CHOOSE              		        = "../../../food/common_t/images/button/choose.gif"		                        '選択ボタン
Const G_CON_IMG_BTN_SEARCHOPTION_OPEN                   = "../../../food/common_t/images/button/SearchOptionOpen.gif"                   '検索オプション開くボタン
Const G_CON_IMG_BTN_SEARCHOPTION_CLOSE                  = "../../../food/common_t/images/button/SearchOptionClose.gif"                  '検索オプション閉じるボタン
Const G_CON_IMG_BTN_IRAI_TORIKESHI                      = "../../../food/common_t/images/button/IraiTorikeshi.gif"                      '依頼取消ボタン
Const G_CON_IMG_BTN_SUB_DETAIL                          = "../../../food/common_t/images/button/SubDetail.gif"                          '詳細ボタン
Const G_CON_IMG_BTN_KAIKAKEJOKYO_ICHIRAN                = "../../../food/common_t/images/button/Kaikakejokyoichiran.gif"                '買掛締状況一覧ボタン
Const G_CON_IMG_BTN_SCREEN_DESCRIPTION                  = "../../../food/common_t/images/button/ScreenDescription.gif"                  '画面説明ボタン    
Const G_CON_IMG_BTN_SUB_PREVIEW              	        = "../../../food/common_t/images/button/SubPreview.gif"		                    'ﾌﾟﾚﾋﾞｭｰ
Const G_CON_IMG_BTN_SUB_DOWNLOAD_IMG           	        = "../../../food/common_t/images/button/SubDownloadImg.gif"		                'DL
Const G_CON_IMG_BTN_SUB_DELETE_IMG           	        = "../../../food/common_t/images/button/SubDeleteImg.gif"		                '削除
Const G_CON_IMG_BTN_SUB_JOKEN_CHANGE         	        = "../../../food/common_t/images/button/SubJokenChange.gif"		                '履歴確認/条件変更
Const G_CON_IMG_BTN_PREVIEW_NEXT_WEEK                   = "../../../food/common_t/images/button/PreviewNextWeek.gif"                    '翌週分をプレビューボタン
Const G_CON_IMG_BTN_DOWNLOAD_NEXT_WEEK                  = "../../../food/common_t/images/button/DownloadNextWeek.gif"                   '翌週分をダウンロードボタン
Const G_CON_IMG_BTN_CLOSE_SEARCHCRITERIA                = "../../../food/common_t/images/button/CloseSearchCriteria.gif"                '検索条件閉じるボタン
Const G_CON_IMG_BTN_BACK_TO_SEARCHCRITERIA              = "../../../food/common_t/images/button/BackToSearchCriteria.gif"               '検索条件に戻るボタン
Const G_CON_IMG_BTN_MOVE_PREV_MONTH                     = "../../../food/common_t/images/button/MovePrevMonth.gif"                      '前月ボタン
Const G_CON_IMG_BTN_MOVE_NEXT_MONTH                     = "../../../food/common_t/images/button/MoveNextMonth.gif"                      '翌月ボタン
Const G_CON_IMG_BTN_ASSIGN                              = "../../../food/common_t/images/button/Assign.gif"                             '指定ボタン
Const G_CON_IMG_BTN_CONFIRM_SEPARATE_SETTING	        = "../../../food/common_t/images/button/ConfirmSeparateSetting.gif"             '個別設定確認ボタン
Const G_CON_IMG_BTN_PREVIEW_PDF	                        = "../../../food/common_t/images/button/PreviewPdf.gif"                         '帳票表示ボタン
Const G_CON_IMG_BTN_ADD_KOUTEI	                        = "../../../food/common_t/images/button/AddKoutei.gif"                          '工程追加ボタン
Const G_CON_IMG_BTN_DELETE_KOUTEI                       = "../../../food/common_t/images/button/DeleteKoutei.gif"                       '工程削除ボタン
Const G_CON_IMG_BTN_CHECK_IMAGE	                        = "../../../food/common_t/images/button/CheckImage.gif"                         '画像確認ボタン
Const G_CON_IMG_BTN_DELETE_IMAGE                        = "../../../food/common_t/images/button/DeleteImage.gif"                        '画像削除ボタン
Const G_CON_IMG_BTN_RESTART_CREATION                    = "../../../food/common_t/images/button/RestartCreation.gif"                    '作成作業再開ボタン
Const G_CON_IMG_BTN_GOTO_RECIPE_MASTER                  = "../../../food/common_t/images/button/GotoRecipeMaster.gif"                   'レシピマスタ遷移ボタン
Const G_CON_IMG_BTN_IKKATSUHANEI_SAFETYFOOD             = "../../../food/common_t/images/button/IkkatsuHanei_SafetyFood.gif"            '食の安心情報一括反映ボタン
Const G_CON_IMG_BTN_KOUKAI_CHOURIKOUTEI                 = "../../../food/common_t/images/button/Koukai_ChouriKoutei.gif"                '調理工程の公開ボタン
Const G_CON_IMG_BTN_SELECT_HIKOUKAITENPO                = "../../../food/common_t/images/button/Select_HikoukaiTenpo.gif"               '調理工程の非公開店舗選択ボタン
Const G_CON_IMG_BTN_CHANGE_LAYOUT_AND_EDIT              = "../../../food/common_t/images/button/ChangeLayoutAndEdit.gif"                'レイアウトを変更して編集ボタン
Const G_CON_IMG_BTN_EDIT_ORANGE                         = "../../../food/common_t/images/button/EditOrange.gif"                         '編集（オレンジ）ボタン
Const G_CON_IMG_BTN_KOUKAI_LATEST_DATA                  = "../../../food/common_t/images/button/KoukaiLatestData.gif"                   '最新データを公開ボタン
Const G_CON_IMG_BTN_RESUME_KOUKAI                       = "../../../food/common_t/images/button/ResumeKoukai.gif"                       '公開再開ボタン
Const G_CON_IMG_BTN_START_KOUKAI                        = "../../../food/common_t/images/button/StartKoukai.gif"                        '長方形・公開開始ボタン
Const G_CON_IMG_BTN_STOP_KOUKAI                         = "../../../food/common_t/images/button/StopKoukai.gif"                         '長方形・公開停止ボタン
Const G_CON_IMG_BTN_START_KOUKAI_ROUNDED_RECT           = "../../../food/common_t/images/button/StartKoukai_Rounded_Rect.gif"           '角丸型・公開開始ボタン
Const G_CON_IMG_BTN_NEW_CREATE_SQUARE                   = "../../../food/common_t/images/button/NewCreate_Square.gif"                   '新規作成（長方形）ボタン
Const G_CON_IMG_BTN_SELECT_CANCEL_ALL_KOUKAI_TARGET     = "../../../food/common_t/images/button/SelectCancelPageAll_KoukaiTarget.gif"   'ﾍﾟｰｼﾞ内公開対象を全選択解除ボタン
Const G_CON_IMG_BTN_SELECT_CANCEL_ALL_PREVIEW_TARGET    = "../../../food/common_t/images/button/SelectCancelPageAll_PreviewTarget.gif"  'ﾍﾟｰｼﾞ内出力対象を全選択解除ボタン
Const G_CON_IMG_BTN_SELECT_ALL_KOUKAI_TARGET            = "../../../food/common_t/images/button/SelectPageAll_KoukaiTarget.gif"         'ﾍﾟｰｼﾞ内公開対象を全選択ボタン
Const G_CON_IMG_BTN_SELECT_ALL_PREVIEW_TARGET           = "../../../food/common_t/images/button/SelectPageAll_PreviewTarget.gif"        'ﾍﾟｰｼﾞ内出力対象を全選択ボタン
Const G_CON_IMG_BTN_SETTING_KOUKAISAKI                  = "../../../food/common_t/images/button/SettingKoukaisaki.gif"                  '長方形・公開先設定ボタン
Const G_CON_IMG_BTN_SETTING_KOUKAISAKI_ROUNDED_RECT     = "../../../food/common_t/images/button/SettingKoukaisaki_Rounded_Rect.gif"     '角丸型・公開先設定ボタン
Const G_CON_IMG_BTN_SHOW_HISTORY                        = "../../../food/common_t/images/button/ShowHistory.gif"                        '履歴表示ボタン
Const G_CON_IMG_BTN_COPY_SQUARE_YELLOW                  = "../../../food/common_t/images/button/Copy_Square_Yellow.gif"                 '複写ボタン(高さ20px)
Const G_CON_IMG_BTN_CHANGE_ALL                          = "../../../food/common_t/images/button/ChangeAll.gif"                          '一括変更ボタン
Const G_CON_IMG_BTN_CREATE_CHOICE_LAYOUT                = "../../../food/common_t/images/button/CreateChoiceLayout.gif"                 '調理工程表作成ボタン
Const G_CON_IMG_BTN_CONTINUE_CHOICE_LAYOUT              = "../../../food/common_t/images/button/ContinueChoiceLayout.gif"               '続行ボタン
Const G_CON_IMG_BTN_CHANGE_CHOICE_LAYOUT                = "../../../food/common_t/images/button/ChangeChoiceLayout.gif"                 'レイアウトを変更して編集ボタン
Const G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL_INPAGE        = "../../../food/common_t/images/button/SubSelectAllCancelInPage.gif"           'ページ内全選択解除ボタン
Const G_CON_IMG_BTN_SUB_SELECT_ALL_INPAGE               = "../../../food/common_t/images/button/SubSelectAllInPage.gif"                 'ページ内全選択ボタン
Const G_CON_IMG_BTN_EXPLAIN                             = "../../../food/common_t/images/button/Explain.gif"                            '説明ボタン
Const G_CON_IMG_BTN_EIGYOSHO_INFO_SETTING               = "../../../food/common_t/images/button/EigyoshoInfoSetting.gif"                '営業所情報設定ボタン
Const G_CON_IMG_BTN_EIGYOSHO_SETTING                    = "../../../food/common_t/images/button/EigyoshoSetting.gif"                    '営業所設定ボタン
Const G_CON_IMG_BTN_EIGYOSHO_SETTING_GRAY               = "../../../food/common_t/images/button/EigyoshoSettingGray.gif"                '営業所設定ボタン(非活性)
Const G_CON_IMG_BTN_RETURN_TO_LABEL                     = "../../../food/common_t/images/button/ReturnToLabel.gif"                      'ラベルに戻すボタン
Const G_CON_IMG_BTN_SHOW_BUTTON_DESCRIPTION             = "../../../food/common_t/images/button/ShowButtonDescription.gif"              'ボタン説明ボタン
Const G_CON_IMG_BTN_SENTAKU_IKKATSU_KAIJO               = "../../../food/common_t/images/button/SentakuIkkatsuKaijo.gif"                '選択一括解除ボタン
Const G_CON_IMG_BTN_SUB_EXECUTE                         = "../../../food/common_t/images/button/SubExecute.gif"                         '実行ボタン
Const G_CON_IMG_BTN_SUB_REJECT                          = "../../../food/common_t/images/button/SubReject.gif"                          '却下ボタン
Const G_CON_IMG_BTN_SHOKUZAI_SHONIN_ROUTE_SETTING       = "../../../food/common_t/images/button/ShokuzaiShoninRouteSetting.gif"         '「食材承認ルート設定画面へ」ボタン
Const G_CON_IMG_BTN_SHONIN_ROUTE_ALL_UPDATE             = "../../../food/common_t/images/button/ShoninRouteAllUpdate.gif"               '承認ルート一括更新ボタン
'------------------------------------------------------
' food/common_t/images/command 配下の画像

'コマンド部ボタン(共通系・汎用系)
Const G_CON_IMG_CMD_HELP						= "../../../food/common_t/images/command/Help.gif?ver=20180626"			'コマンドの『マニュアル』ボタン
Const G_CON_IMG_CMD_CLOSE_WIN					= "../../../food/common_t/images/command/CloseWindow.gif"				'コマンドの『閉じる』ボタン
Const G_CON_IMG_CMD_BACK_TO_MENU				= "../../../food/common_t/images/command/BackToMenu.gif"				'コマンドの『メニューに戻る』ボタン
Const G_CON_IMG_CMD_BACK_TO_TOP					= "../../../food/common_t/images/command/BackToTop.gif"					'コマンドの『TOP』ボタン
Const G_CON_IMG_CMD_BACK_TO_PREURL				= "../../../food/common_t/images/command/BackToPreURL.gif"				'コマンドの『戻る』ボタン
Const G_CON_IMG_CMD_LOGOFF						= "../../../food/common_t/images/command/LogOff.gif"					'コマンドの『ログオフ』ボタン
Const G_CON_IMG_CMD_END							= "../../../food/common_t/images/command/End.gif"						'コマンドの『終了』ボタン
Const G_CON_IMG_CMD_UPDATE						= "../../../food/common_t/images/command/Update.gif"					'コマンドの『更新』ボタン
Const G_CON_IMG_CMD_UPDATE_AND_SHOW				= "../../../food/common_t/images/command/UpdateAndShow.gif"				'コマンドの『更新して再表示』ボタン
Const G_CON_IMG_CMD_DELETE						= "../../../food/common_t/images/command/Delete.gif"					'コマンドの『削除』ボタン
Const G_CON_IMG_CMD_DELETE2						= "../../../food/common_t/images/command/Delete2.gif"					'コマンドの『削除(赤)』ボタン
Const G_CON_IMG_CMD_INSERT						= "../../../food/common_t/images/command/Insert.gif"					'コマンドの『新規登録』ボタン
Const G_CON_IMG_CMD_COPY						= "../../../food/common_t/images/command/Copy.gif"						'コマンドの『複写登録』ボタン
Const G_CON_IMG_CMD_DOWNLOAD					= "../../../food/common_t/images/command/Download.gif"					'コマンドの『ダウンロード』ボタン
Const G_CON_IMG_CMD_UPLOAD						= "../../../food/common_t/images/command/Upload.gif"					'コマンドの『アップロード』ボタン
Const G_CON_IMG_CMD_UPLOAD_HISTORY				= "../../../food/common_t/images/command/UploadHistory.gif"				'コマンドの『UL履歴』ボタン
Const G_CON_IMG_CMD_DOWNLOAD_EXECUTE_HISTORY	= "../../../food/common_t/images/command/DownloadExecuteHistory.gif"	'コマンドの『ダウンロード実行履歴』ボタン
Const G_CON_IMG_CMD_EXECUTE						= "../../../food/common_t/images/command/Execute.gif"					'コマンドの『実行』ボタン
Const G_CON_IMG_CMD_MEISAI						= "../../../food/common_t/images/command/Meisai.gif"					'コマンドの『明細表示』ボタン
Const G_CON_IMG_CMD_PREVIEW						= "../../../food/common_t/images/command/Preview.gif"					'コマンドの『プレビュー』ボタン
Const G_CON_IMG_CMD_PREVIEW_ALL					= "../../../food/common_t/images/command/PreviewAll.gif"				'コマンドの『プレビュー(全件)』ボタン
Const G_CON_IMG_CMD_PREVIEW_YET					= "../../../food/common_t/images/command/PreviewYet.gif"				'コマンドの『プレビュー(未出力)』ボタン
Const G_CON_IMG_CMD_PREVIEW_HISTORY				= "../../../food/common_t/images/command/PreviewHistory.gif"			'コマンドの『プレビュー履歴』ボタン
Const G_CON_IMG_CMD_PREVIEW_SETTING_IMAGE		= "../../../food/common_t/images/command/PreviewSettingImage.gif"		'コマンドの『設定したイメージを確認』ボタン
Const G_CON_IMG_CMD_PREVIEW_SETTING_IMAGE_HONBU	= "../../../food/common_t/images/command/PreviewSettingImageHonbu.gif"	'コマンドの『設定したイメージを確認(本部用)』ボタン
Const G_CON_IMG_CMD_PREVIEW_SETTING_IMAGE_TENPO	= "../../../food/common_t/images/command/PreviewSettingImageTenpo.gif"	'コマンドの『設定したイメージを確認(店舗用)』ボタン
Const G_CON_IMG_CMD_EXCEL_DL					= "../../../food/common_t/images/command/ExcelDL.gif"					'コマンドの『Excel出力』ボタン
Const G_CON_IMG_CMD_PDF							= "../../../food/common_t/images/command/Pdf.gif"						'コマンドの『帳票設定』ボタン
Const G_CON_IMG_CMD_SEARCHEXECUTE				= "../../../food/common_t/images/command/SearchExecute.gif"				'コマンドの『検索実行』ボタン
Const G_CON_IMG_CMD_SEARCH_AGAIN				= "../../../food/common_t/images/command/SearchAgain.gif"				'コマンドの『再検索』ボタン
Const G_CON_IMG_CMD_CHECK						= "../../../food/common_t/images/command/Check.gif"						'コマンドの『確認』ボタン
Const G_CON_IMG_CMD_COPYCANCEL					= "../../../food/common_t/images/command/CopyCancel.gif"				'コマンドの『複写中止』ボタン
Const G_CON_IMG_CMD_APPLY						= "../../../food/common_t/images/command/Apply.gif"						'コマンドの『申請』ボタン
Const G_CON_IMG_CMD_PUBLISH						= "../../../food/common_t/images/command/Publish.gif"					'コマンドの『発行』ボタン
Const G_CON_IMG_CMD_HAKKOU						= "../../../food/common_t/images/command/Hakkou.gif"					'コマンドの『発行』ボタン

'コマンド部ボタン(固有系)
Const G_CON_IMG_CMD_CONF_BASE					= "../../../food/common_t/images/command/ConfigBase.gif"				'コマンドの『基本設定』ボタン
Const G_CON_IMG_CMD_CONF_KINMU_KBN				= "../../../food/common_t/images/command/ConfigKinmuKubun.gif"			'コマンドの『勤務区分設定』ボタン
Const G_CON_IMG_CMD_CONF_TIME_ZONE				= "../../../food/common_t/images/command/ConfigTimeZone.gif"			'コマンドの『時間帯設定』ボタン
Const G_CON_IMG_CMD_INPUT_JYOKEN				= "../../../food/common_t/images/command/InputJyoken.gif"				'コマンドの『条件入力』ボタン
Const G_CON_IMG_CMD_SEARCH_LAST_NUM				= "../../../food/common_t/images/command/SearchLastNumber.gif"			'コマンドの『最終番号検索』ボタン
Const G_CON_IMG_CMD_SIMEEXECUTE					= "../../../food/common_t/images/command/SimeExecute.gif"				'コマンドの『締実行』ボタン
Const G_CON_IMG_CMD_GRAPH						= "../../../food/common_t/images/command/Graph.gif"						'コマンドの『グラフ出力』ボタン
Const G_CON_IMG_CMD_DETAILANALYZE				= "../../../food/common_t/images/command/DetailAnalyze.gif"				'コマンドの『詳細分析』ボタン
Const G_CON_IMG_CMD_CONFIG						= "../../../food/common_t/images/command/Config.gif"					'コマンドの『環境設定』ボタン
Const G_CON_IMG_CMD_USER_CONFIG					= "../../../food/common_t/images/command/UserConfig.gif"				'コマンドの『ｼﾝｸﾞﾙｻｲﾝｵﾝﾕｰｻﾞ設定』ボタン
Const G_CON_IMG_CMD_NIKKEI_COMPARE				= "../../../food/common_t/images/command/NikkeiCompare.gif"				'コマンドの『日計比較』ボタン
Const G_CON_IMG_CMD_JIKANTAI_COMPARE			= "../../../food/common_t/images/command/JikantaiCompare.gif"			'コマンドの『時間帯比較』ボタン
Const G_CON_IMG_CMD_JIKAN_COMPARE				= "../../../food/common_t/images/command/JikanCompare.gif"				'コマンドの『時間比較』ボタン
Const G_CON_IMG_CMD_BUMON_COMPARE				= "../../../food/common_t/images/command/BumonCompare.gif"				'コマンドの『部門比較』ボタン
Const G_CON_IMG_CMD_MENU_COMPARE				= "../../../food/common_t/images/command/MenuCompare.gif"				'コマンドの『ﾒﾆｭｰ比較』ボタン
Const G_CON_IMG_CMD_FILEDOWNLOAD				= "../../../food/common_t/images/command/FileDownload.gif"				'コマンドの『ﾌｧｲﾙﾚｲｱｳﾄDL』ボタン
Const G_CON_IMG_CMD_HASU_SETTEI					= "../../../food/common_t/images/command/ConfigHasu.gif"				'コマンドの『端数設定』ボタン
Const G_CON_IMG_CMD_KAKAKU_SETTEI				= "../../../food/common_t/images/command/ConfigKakaku.gif"				'コマンドの『価格設定』ボタン
Const G_CON_IMG_CMD_SHOHIN_INFO					= "../../../food/common_t/images/command/ShohinInfo.gif"				'コマンドの『商品情報』ボタン
Const G_CON_IMG_CMD_ITF_INFO					= "../../../food/common_t/images/command/ITFInfo.gif"					'コマンドの『ITF情報』ボタン
Const G_CON_IMG_CMD_PATTERN_CONFIG				= "../../../food/common_t/images/command/PatternConfig.gif"				'コマンドの『パターン設定』ボタン
Const G_CON_IMG_CMD_CONVERT_CONFIG				= "../../../food/common_t/images/command/ConvertConfig.gif"				'コマンドの『変換表設定』ボタン
Const G_CON_IMG_CMD_SENPOU_HUTAN_TESURYO_SETTEI = "../../../food/common_t/images/command/SenpouHutanTesuryoSettei.gif"	'コマンドの『先方負担手数料設定』ボタン
Const G_CON_IMG_CMD_ORDERS_RECEIVED_BY_STORE	= "../../../food/common_t/images/command/OrdersReceivedByStore.gif"		'コマンドの『店舗別受注状況』ボタン
Const G_CON_IMG_CMD_CHECK_BY_STORE				= "../../../food/common_t/images/command/CheckByStore.gif"				'コマンドの『店舗確認』ボタン
Const G_CON_IMG_CMD_ALLUPDATE					= "../../../food/common_t/images/command/AllUpdate.gif"					'コマンドの『強制更新』ボタン
Const G_CON_IMG_CMD_KINTAI_INPUTCTRL			= "../../../food/common_t/images/command/KintaiInputCtrl.gif"			'コマンドの『勤怠入力制御』ボタン
Const G_CON_IMG_CMD_TIMEREC_INPUTCTRL			= "../../../food/common_t/images/command/TimeRecInputCtrl.gif"			'コマンドの『ﾀｲﾑﾚｺｰﾀﾞｰ入力制御』ボタン
Const G_CON_IMG_CMD_RELEASEEXECUTE				= "../../../food/common_t/images/command/ReleaseExecute.gif"			'コマンドの『検索実行(解除)』ボタン
Const G_CON_IMG_CMD_SHIMERELEASE				= "../../../food/common_t/images/command/ShimeRelease.gif"				'コマンドの『締解除』ボタン
Const G_CON_IMG_CMD_REDISPLAY					= "../../../food/common_t/images/command/Redisplay.gif"					'コマンドの『画面再表示』ボタン
Const G_CON_IMG_CMD_CONFIG_GPSALLOW				= "../../../food/common_t/images/command/ConfigGpsAllow.gif"			'コマンドの『許可範囲設定』ボタン
Const G_CON_IMG_CMD_CONF_THRESHOLD				= "../../../food/common_t/images/command/ConfigThreshold.gif"			'コマンドの『閾値設定』ボタン
Const G_CON_IMG_CMD_CONF_SALE_PROMOTION			= "../../../food/common_t/images/command/ConfigSalePromotion.gif"		'コマンドの『販促設定』ボタン
Const G_CON_IMG_CMD_RECALCULATION				= "../../../food/common_t/images/command/Recalculation.gif"				'コマンドの『再計算』ボタン
Const G_CON_IMG_CMD_ORDERS_CONTENTS_DISPLAY		= "../../../food/common_t/images/command/OrdersContentsDisplay.gif"		'コマンドの『受注内容表示』ボタン
Const G_CON_IMG_CMD_SHIFT_ALIGNMENT				= "../../../food/common_t/images/command/ShiftAlignment.gif"			'コマンドの『人員配置』ボタン
Const G_CON_IMG_CMD_MAIL_SEND					= "../../../food/common_t/images/command/MailSend.gif"					'コマンドの『メール送信』ボタン
Const G_CON_IMG_CMD_CONF_TEIKI_MAIL_SEND		= "../../../food/common_t/images/command/ConfigTeikiMailSend.gif"		'コマンドの『定期メール送信設定』ボタン
Const G_CON_IMG_CMD_NOTICE_SEND					= "../../../food/common_t/images/command/NoticeSend.gif"				'コマンドの『通知送信』ボタン
Const G_CON_IMG_CMD_CONF_TEIKI_NOTICE_SEND		= "../../../food/common_t/images/command/ConfigTeikiNoticeSend.gif"		'コマンドの『定期通知送信設定』ボタン
Const G_CON_IMG_CMD_SECURITY_CONFIG				= "../../../food/common_t/images/command/SecurityConfig.gif"			'コマンドの『ｾｷｭﾘﾃｨ設定』ボタン
Const G_CON_IMG_CMD_WARN_CONFIG					= "../../../food/common_t/images/command/WarnConfig.gif"				'コマンドの『警告設定』ボタン
Const G_CON_IMG_CMD_WARNDETAOLS_CONFIG			= "../../../food/common_t/images/command/WarnDetailsConfig.gif"			'コマンドの『警告詳細設定』ボタン
Const G_CON_IMG_CMD_WARNDETAILS_SELECT			= "../../../food/common_t/images/command/WarnDetailsSelect.gif"			'コマンドの『警告詳細選択』ボタン
Const G_CON_IMG_CMD_UPDATE_LASTWEEK				= "../../../food/common_t/images/command/UpdateLastWeek.gif"			'コマンドの『更新して前週』ボタン
Const G_CON_IMG_CMD_UPDATE_NEXTWEEK				= "../../../food/common_t/images/command/UpdateNextWeek.gif"			'コマンドの『更新して次週』ボタン
Const G_CON_IMG_BTN_WARN_RECALCULATION			= "../../../food/common_t/images/command/WarnRecalculation.gif"			'コマンドの『警告再計算』ボタン（？）
Const G_CON_IMG_CMD_HANNEI_FROM_JISSEKI			= "../../../food/common_t/images/command/HanneiFromJisseki.gif"			'コマンドの『実績から反映』ボタン
Const G_CON_IMG_CMD_KAKUTEI						= "../../../food/common_t/images/command/Kakutei.gif"					'コマンドの『確定』ボタン
Const G_CON_IMG_CMD_KINYULISTOUTPUT				= "../../../food/common_t/images/command/KinyuListOutput.gif"			'コマンドの『記入表出力』ボタン
Const G_CON_IMG_CMD_ORDER_ENTERED_SEARCH		= "../../../food/common_t/images/command/OrderEnteredSearch.png"		'コマンドの『発注入力済検索』ボタン
Const G_CON_IMG_CMD_ORDER_STATUS_LIST			= "../../../food/common_t/images/command/OrderStatusList.png"			'コマンドの『発注状況一覧』ボタン
Const G_CON_IMG_CMD_ORDER_CONDITION_SETTING		= "../../../food/common_t/images/command/OrderConditionSetting.png"		'コマンドの『発注条件設定』ボタン
Const G_CON_IMG_CMD_ORDER_BASE_SETTING			= "../../../food/common_t/images/command/OrderBaseSetting.gif"			'コマンドの『発注基本設定』ボタン
Const G_CON_IMG_CMD_ORDER_INPUT_SETTING			= "../../../food/common_t/images/command/OrderInputSetting.gif"			'コマンドの『発注入力項目制御設定』ボタン
Const G_CON_IMG_CMD_ORDER_WEEK_INPUT_SETTING	= "../../../food/common_t/images/command/OrderWeekInputSetting.gif"		'コマンドの『週間発注入力項目制御設定』ボタン
Const G_CON_IMG_CMD_ORDER_INPUT					= "../../../food/common_t/images/command/OrderInput.gif"				'コマンドの『発注入力』ボタン
Const G_CON_IMG_CMD_WEEK_ORDER_INPUT			= "../../../food/common_t/images/command/WeekOrderInput.gif"			'コマンドの『週間発注入力』ボタン
Const G_CON_IMG_CMD_ESTIMATE_INPUT				= "../../../food/common_t/images/command/EstimateInput.gif"				'コマンドの『見積入力』ボタン
Const G_CON_IMG_CMD_ESTIMATE_INPUT_FOR_FS		= "../../../food/common_t/images/command/EstimateInputForFS.gif"		'コマンドの『FS事業部専用見積入力』ボタン
Const G_CON_IMG_CMD_PRINT_ESTIMATE				= "../../../food/common_t/images/command/PrintEstimate.gif"				'コマンドの『見積書発行』ボタン
Const G_CON_IMG_CMD_PRINT_RENRAKU_HYO			= "../../../food/common_t/images/command/PrintRenrakuHyo.gif"			'コマンドの『連絡表発行』ボタン
Const G_CON_IMG_CMD_URIBIUPD_SENI				= "../../../food/common_t/images/command/UribiUpdSeni.gif"				'コマンドの『売上日更新』ボタン
Const G_CON_IMG_CMD_EIGYOBIKAKUTEI_SENI			= "../../../food/common_t/images/command/EigyobiKakuteiSeni.gif"		'コマンドの『営業日確定』ボタン
Const G_CON_IMG_CMD_FURIKAEDENPYO_SEARCH		= "../../../food/common_t/images/command/TransferSearch.gif"			'コマンドの『振替伝票検索』ボタン
Const G_CON_IMG_CMD_APPROVE						= "../../../food/common_t/images/command/Approve.gif"					'コマンドの『承認』ボタン
Const G_CON_IMG_CMD_APPROVE_ALL					= "../../../food/common_t/images/command/ApproveAll.gif"				'コマンドの『一括承認』ボタン
Const G_CON_IMG_CMD_KAKUNIN						= "../../../food/common_t/images/command/Kakunin.gif"					'コマンドの『確認』ボタン
Const G_CON_IMG_CMD_KAKUNIN_ALL					= "../../../food/common_t/images/command/KakuninAll.gif"				'コマンドの『一括確認』ボタン
Const G_CON_IMG_CMD_APPROVE_HISTORY				= "../../../food/common_t/images/command/ApproveHistory.gif"			'コマンドの『承認履歴』ボタン
Const G_CON_IMG_CMD_APPROVE_HISTORY_SEARCH		= "../../../food/common_t/images/command/ApproveHistorySearch.gif"		'コマンドの『承認履歴検索』ボタン
Const G_CON_IMG_CMD_APPROVE_EXECUTE_HISTORY     = "../../../food/common_t/images/command/ApproveExecuteHistory.gif"     'コマンドの『承認実行履歴』ボタン
Const G_CON_IMG_CMD_HS_SETTEI_SP				= "../../../food/common_t/images/command/HaisoShimejikanSetteiSp.gif"	'コマンドの『配送締時間(臨時)』ボタン
Const G_CON_IMG_CMD_CHK_CALENDER				= "../../../food/common_t/images/command/HaisoCheckCalendar.gif"		'コマンドの『配送確認カレンダ』ボタン
Const G_CON_IMG_CMD_RETURNDENPYO_INSERT			= "../../../food/common_t/images/command/ReturnDenpyoInsert.gif"		'コマンドの『返品伝票登録』ボタン
Const G_CON_IMG_CMD_SABUNDENPYO_INSERT			= "../../../food/common_t/images/command/SabunDenpyoInsert.gif"			'コマンドの『差分伝票登録』ボタン
Const G_CON_IMG_CMD_TEISEIDENPYO_INSERT			= "../../../food/common_t/images/command/TeiseiDenpyoInsert.gif"		'コマンドの『訂正伝票登録』ボタン
Const G_CON_IMG_CMD_SHIIREDENPYO_LIST			= "../../../food/common_t/images/command/ShiireDenpyoList.gif"			'コマンドの『仕入伝票一覧』ボタン
Const G_CON_IMG_CMD_SHIIREDENPYO_INSERT			= "../../../food/common_t/images/command/ShiireDenpyoInsert.gif"		'コマンドの『仕入伝票登録』ボタン
Const G_CON_IMG_CMD_DENPYO						= "../../../food/common_t/images/command/Denpyo.gif"					'コマンドの『伝票表示』ボタン
Const G_CON_IMG_CMD_KOUMOKU_SET					= "../../../food/common_t/images/command/KoumokuSet.gif"				'コマンドの『表示項目設定』ボタン
Const G_CON_IMG_CMD_KOUMOKU_SET_DL				= "../../../food/common_t/images/command/KoumokuSetDL.gif"				'コマンドの『DL出力項目設定』ボタン
Const G_CON_IMG_CMD_MOVE_SEARCH					= "../../../food/common_t/images/command/MoveSearch.gif"				'コマンドの『検索画面へ』ボタン
Const G_CON_IMG_CMD_OVERWRITE					= "../../../food/common_t/images/command/OverWrite.gif"					'コマンドの『企業情報上書更新』ボタン
Const G_CON_IMG_CMD_KENPIN						= "../../../food/common_t/images/command/Kenpin.gif"					'コマンドの『検品処理』ボタン
Const G_CON_IMG_CMD_OBMASTER					= "../../../food/common_t/images/command/OBMaster.gif"					'コマンドの『OBマスタ』ボタン
Const G_CON_IMG_CMD_URIAGEDENPYO_INSERT			= "../../../food/common_t/images/command/UriageDenpyoInsert.gif"		'コマンドの『売上伝票登録』ボタン
Const G_CON_IMG_CMD_NOHIN_MEISAISHO				= "../../../food/common_t/images/command/NohinMeisaisho.gif"			'コマンドの『納品明細書』ボタン
Const G_CON_IMG_CMD_NOHIN_HENPIN_MEISAISHO		= "../../../food/common_t/images/command/NohinHenpinMeisaisho.gif"		'コマンドの『納品/返品明細書』ボタン
Const G_CON_IMG_CMD_SHUKKA_KAKUTEI				= "../../../food/common_t/images/command/ShukkaKakutei.gif"				'コマンドの『出荷確定』ボタン
Const G_CON_IMG_CMD_MST_TANKA_HANEI				= "../../../food/common_t/images/command/MstTankaHanei.gif"				'コマンドの『マスタ単価反映』ボタン
Const G_CON_IMG_CMD_SYUKKADENPYO_LIST			= "../../../food/common_t/images/command/SyukkaDenpyoList.gif"
Const G_CON_IMG_CMD_TOUROKUSTATUSDL				= "../../../food/common_t/images/command/TourokuStatusDL.gif"			'コマンドの『出荷伝票一覧』ボタン
Const G_CON_IMG_CMD_MISYUKKA_LIST				= "../../../food/common_t/images/command/MiSyukkaList.gif"				'コマンドの『未出荷一覧』ボタン
Const G_CON_IMG_CMD_TITLE_TOUROKU				= "../../../food/common_t/images/command/TitleTouroku.gif"				'コマンドの『タイトル登録』ボタン
Const G_CON_IMG_CMD_HACCHUBUNRUI				= "../../../food/common_t/images/command/OrderMaster.gif"				'コマンドの『発注分類マスタ』ボタン
Const G_CON_IMG_CMD_ENDDATEMASTER				= "../../../food/common_t/images/command/EndDateMaster.gif"				'コマンドの『店舗別食材取扱終了設定』ボタン
Const G_CON_IMG_CMD_OBPRINT						= "../../../food/common_t/images/command/OBPrint.gif"					'コマンドの『OB印刷』ボタン
Const G_CON_IMG_CMD_OBDOWNLOAD					= "../../../food/common_t/images/command/OBDownload.gif"				'コマンドの『OBﾀﾞｳﾝﾛｰﾄﾞ』ボタン
Const G_CON_IMG_CMD_OBFOOD_SELECT				= "../../../food/common_t/images/command/OBFoodSelect.gif"				'コマンドの『OB食材指定』ボタン
Const G_CON_IMG_CMD_SIIRE_ICHIRAN				= "../../../food/common_t/images/command/SiireIchiran.gif"				'コマンドの『仕入先一覧表示』ボタン
Const G_CON_IMG_CMD_MSTSUPPORT					= "../../../food/common_t/images/command/MstSupport.gif"				'コマンドの『マスタ作成支援』ボタン
Const G_CON_IMG_CMD_MSTSUPPORTCANCEL			= "../../../food/common_t/images/command/MstSupportCancel.gif"			'コマンドの『マスタ作成支援中止』ボタン
Const G_CON_IMG_CMD_INTERVAL_DOWNLOAD_HISTORY	= "../../../food/common_t/images/command/IntervalDownloadHistory.gif"	'コマンドの『定期出力実行履歴』ボタン
Const G_CON_IMG_CMD_BLANK_OVERLAP_CHECK			= "../../../food/common_t/images/command/BlankOverlapCheck.gif"			'コマンドの『空番・重複確認』ボタン
Const G_CON_IMG_CMD_DATA_OUTPUT					= "../../../food/common_t/images/command/DataOutput.gif"				'コマンドの『データ出力』ボタン
Const G_CON_IMG_CMD_URIAGEMENU_INPUT			= "../../../food/common_t/images/command/UriageMenuInput.gif"			'コマンドの『売上ﾒﾆｭｰ別入力』ボタン
Const G_CON_IMG_CMD_URIAGETIME_INPUT			= "../../../food/common_t/images/command/UriageTimeInput.gif"			'コマンドの『売上時間別入力』ボタン
Const G_CON_IMG_CMD_RELOAD					    = "../../../food/common_t/images/command/Reload.gif"					'コマンドの『再表示』ボタン
Const G_CON_IMG_CMD_ZAIKOSHIME					= "../../../food/common_t/images/command/ZaikoShime.gif"				'コマンドの『在庫締』ボタン
Const G_CON_IMG_CMD_ZAIKOSHIME_EXECUTE			= "../../../food/common_t/images/command/ZaikoShimeExecute.gif"			'コマンドの『在庫締処理実行』ボタン
Const G_CON_IMG_CMD_TANKAARAIGAE				= "../../../food/common_t/images/command/TankaAraigae.gif"				'コマンドの『単価洗い替え』ボタン
Const G_CON_IMG_CMD_TANKAARAIGAE_EXECUTE		= "../../../food/common_t/images/command/TankaAraigaeExecute.gif"		'コマンドの『単価洗い替え処理実行』ボタン
Const G_CON_IMG_CMD_TANKA_SAIKEISAN				= "../../../food/common_t/images/command/TankaSaikeisan.gif"			'コマンドの『単価再計算』ボタン
Const G_CON_IMG_CMD_TANKA_SAIKEISAN_EXECUTE		= "../../../food/common_t/images/command/TankaSaikeisanExecute.gif"		'コマンドの『単価再計算処理実行』ボタン
Const G_CON_IMG_CMD_INSERT_MAILADDRESS			= "../../../food/common_t/images/command/InsertMailAddress.gif"			'コマンドの『メールアドレス新規・追加登録』ボタン
Const G_CON_IMG_CMD_UPDATE_DL_CONFIG_ALL		= "../../../food/common_t/images/command/UpdateDLConfigAll.gif"			'コマンドの『DL使用一括更新』ボタン
Const G_CON_IMG_CMD_TENPO_BUSHO_SETTEI_MASTER	= "../../../food/common_t/images/command/TenpoBushoSetteiMaster.gif"	'コマンドの『店舗部署設定マスタ』ボタン
Const G_CON_IMG_CMD_BUSHO_MASTER	            = "../../../food/common_t/images/command/BushoMaster.gif"	            'コマンドの『部署マスタ』ボタン
Const G_CON_IMG_CMD_KINTAI_KIHON_MASTER         = "../../../food/common_t/images/command/KintaiKihonMaster.gif"	        'コマンドの『勤怠基本マスタへ』ボタン
Const G_CON_IMG_CMD_STAFF_MASTER                = "../../../food/common_t/images/command/StaffMaster.gif"   	        'コマンドの『従業員マスタへ』ボタン
Const G_CON_IMG_CMD_RECALC_EXECUTE_RIREKI       = "../../../food/common_t/images/command/RecalcExecuteRireki.gif"       'コマンドの『再計算実行履歴』ボタン
Const G_CON_IMG_CMD_RECALC_JINKENHI             = "../../../food/common_t/images/command/RecalcJinkenhi.gif"            'コマンドの『人件費のみ再計算』ボタン
Const G_CON_IMG_CMD_RECALC_KOUTSUHI             = "../../../food/common_t/images/command/RecalcKoutsuhi.gif"            'コマンドの『交通費のみ再計算』ボタン
Const G_CON_IMG_CMD_RECALC_ALL                  = "../../../food/common_t/images/command/RecalcAll.gif"                 'コマンドの『全て再計算』ボタン
Const G_CON_IMG_CMD_BACK_TO_LIST                = "../../../food/common_t/images/command/BackToList.gif"                'コマンドの『一覧表示へ戻る』ボタン
Const G_CON_IMG_CMD_DOWNLOAD_MATERIAL           = "../../../food/common_t/images/command/DownloadMaterial.gif"          'コマンドの『資料DL』ボタン
Const G_CON_IMG_CMD_GYOSHA_SHOKUZAI             = "../../../food/common_t/images/command/GotoGyoshaShokuzai.gif"        'コマンドの『業者食材一覧』遷移ボタン仮作成
Const G_CON_IMG_CMD_KIGYO_SHOKUZAI              = "../../../food/common_t/images/command/GotoKigyoShokuzai.gif"         'コマンドの『企業食材一覧』遷移ボタン仮作成
Const G_CON_IMG_CMD_SETTEI_JYOKYO               = "../../../food/common_t/images/command/GotoSetteiJyokyo.gif"          'コマンドの『設定状況確認』遷移ボタン仮作成
Const G_CON_IMG_CMD_SHOKUZAI_SHONIN             = "../../../food/common_t/images/command/GotoShokuzaiShonin.gif"        'コマンドの『食材承認一覧』遷移ボタン仮作成
Const G_CON_IMG_CMD_TENPO_SHIIRESAKI            = "../../../food/common_t/images/command/GotoTenpoShiiresaki.gif"       'コマンドの『店舗仕入先選択』遷移ボタン仮作成
Const G_CON_IMG_CMD_TENPO_ENDDAYSETTEI          = "../../../food/common_t/images/command/GotoEndDaySettei.gif"          'コマンドの『終了日設定』遷移ボタン仮作成
Const G_CON_IMG_CMD_TANKAHENKOUNASHI_KAITOU     = "../../../food/common_t/images/command/TankaHenkouNashiAllKaitou.gif" 'コマンドの『単価変更無し一括回答』ボタン
Const G_CON_IMG_CMD_OUTPUT_EXECUTEHISTORY       = "../../../food/common_t/images/command/OutputExecuteHistory.gif"      'コマンドの『出力履歴』ボタン
Const G_CON_IMG_CMD_GOTO_URIKAKESHOGO           = "../../../food/common_t/images/command/GotoUrikakeshogo.gif"          'コマンドの『売掛照合』ボタン
Const G_CON_IMG_CMD_HISTORY_SEARCH              = "../../../food/common_t/images/command/HistorySearch.gif"             'コマンドの『履歴検索』ボタン
Const G_CON_IMG_CMD_GOTO_SHIIRESAKI_GROUP_MASTER= "../../../food/common_t/images/command/GotoShiiresakiGroupMaster.gif" 'コマンドの『仕入先グループマスタ』ボタン
Const G_CON_IMG_CMD_SAVE_TEMPORARY              = "../../../food/common_t/images/command/SaveTemporary.gif"             'コマンドの『一時保存』ボタン
Const G_CON_IMG_CMD_COMPLETE_CREATION           = "../../../food/common_t/images/command/CompleteCreation.gif"          'コマンドの『作成完了』ボタン
Const G_CON_IMG_CMD_EXECUTE_HISTORY             = "../../../food/common_t/images/command/ExecuteHistory.gif"            'コマンドの『実行履歴』ボタン
Const G_CON_IMG_CMD_CHANGE_LAYOUT_ALL           = "../../../food/common_t/images/command/ChangeLayoutAll.gif"           'コマンドの『レイアウト一括変更』ボタン
Const G_CON_IMG_CMD_COPY_CHORI_KOUTEIHYO        = "../../../food/common_t/images/command/CopyChoriKouteihyo.gif"        'コマンドの『調理工程表の複写』ボタン
Const G_CON_IMG_CMD_EXPOSE                      = "../../../food/common_t/images/command/Expose.gif"                    'コマンドの『公開』ボタン
Const G_CON_IMG_CMD_EXPOSE_RESUME               = "../../../food/common_t/images/command/Expose_Resume.gif"             'コマンドの『公開再開』ボタン
Const G_CON_IMG_CMD_EXPOSE_NEWDATA              = "../../../food/common_t/images/command/Expose_NewData.gif"            'コマンドの『最新データで公開』ボタン
Const G_CON_IMG_CMD_URIAGEREPORT_CONFIG         = "../../../food/common_t/images/command/UriageReportConfig.gif"        'コマンドの『売上報告送信設定』ボタン
Const G_CON_IMG_CMD_GOTO_TORIHIKI_SETTING_MASTER= "../../../food/common_t/images/command/GotoTorihikiSettingMaster.gif" 'コマンドの『取引設定マスタ』ボタン
Const G_CON_IMG_CMD_SEIKYUSHO                   = "../../../food/common_t/images/command/Seikyusho.gif"                 'コマンドの『請求書』ボタン
Const G_CON_IMG_CMD_GOTO_URIAGE_UPLOAD			= "../../../food/common_t/images/command/GotoUriageUpload.gif"			'コマンドの『売上アップロード』ボタン
Const G_CON_IMG_CMD_ORDERS_PROSPECTS			= "../../../food/common_t/images/command/JuchuYotei.gif"			    'コマンドの『受注予定照会』ボタン
Const G_CON_IMG_CMD_ORDERS_INQUIRY			    = "../../../food/common_t/images/command/JuchuShokai.gif"			    'コマンドの『受注照会』ボタン
Const G_CON_IMG_CMD_URI_KOG_GEN_SHIWAKE_CONFIG  = "../../../food/common_t/images/command/UriKogGenShiwakeConfig.gif"    'コマンドの『売上・小口現金仕訳設定』ボタン
Const G_CON_IMG_CMD_JISHA_KANRI_CODE_DOWNLOAD   = "../../../food/common_t/images/command/JishaKanriCodeDownload.gif"    'コマンドの『自社管理コードダウンロード』ボタン
Const G_CON_IMG_CMD_JISHA_KANRI_CODE_UPLOAD     = "../../../food/common_t/images/command/JishaKanriCodeUpload.gif"      'コマンドの『自社管理コードアップロード』ボタン

'↓定数命名違反
Const G_CON_IMG_ICON_TMF_KYUJITSU						= "../../../food/common_t/images/button/tmfKyujitsu.gif"					'休日設定ボタン
Const G_CON_IMG_ICON_TMF_KYUJITSU_GRAY					= "../../../food/common_t/images/button/tmfKyujitsuGray.gif"				'休日未設定ボタン
Const G_CON_IMG_ICON_TMF_TUIKAHAISO						= "../../../food/common_t/images/button/tmfTuikaHaiso.gif"					'追加配送設定ボタン
Const G_CON_IMG_ICON_TMF_TUIKAHAISO_GRAY				= "../../../food/common_t/images/button/tmfTuikaHaisoGray.gif"				'追加配送未設定ボタン
Const G_CON_IMG_ICON_TMF_SHIMETIME						= "../../../food/common_t/images/button/tmfShimeTime.gif"					'締時間設定ボタン
Const G_CON_IMG_ICON_TMF_SHIMETIME_GRAY					= "../../../food/common_t/images/button/tmfShimeTimeGray.gif"				'締時間未設定ボタン
Const G_CON_IMG_ICON_TMF_SETTING						= "../../../food/common_t/images/button/tmfSetting.gif"						'設定ボタン
Const G_CON_IMG_ICON_TMF_SETTING_GRAY					= "../../../food/common_t/images/button/tmfSettingGray.gif"					'設定済ボタン
Const G_CON_IMG_ICON_SELECT_SIIRE_PREVIEW				= "../../../food/common_t/images/button/SelectSiirePreview.gif"				'選択した仕入先のﾌﾟﾚﾋﾞｭｰボタン



'------------------------------------------------------
' food/common_t/images/icon 配下の画像

'アイコン
Const G_CON_IMG_ICON_SEARCH_ICON				= "../../../food/common_t/images/icon/SearchIcon.gif"					'検索アイコン・検索レイヤ表示用(※Rev 16.8.22以降)
Const G_CON_IMG_ICON_SEARCH_GLASS				= "../../../food/common_t/images/icon/SearchGlass.gif"					'検索アイコン・検索レイヤ表示用・旧(※Rev 16.6.15以前)
Const G_CON_IMG_ICON_SEARCH_ICON_TA				= "../../../food/common_t/images/icon/SearchIcon_TA.gif"				'検索アイコン・検索レイヤ表示用(TA系・※Rev 17.2.8時点で未配置)
Const G_CON_IMG_ICON_SEARCH_ICON_TB				= "../../../food/common_t/images/icon/SearchIcon_TB.gif"				'検索アイコン・検索レイヤ表示用(TB系)
Const G_CON_IMG_ICON_SEARCH_ICON_TC				= "../../../food/common_t/images/icon/SearchIcon_TC.gif"				'検索アイコン・検索レイヤ表示用(TC系)
Const G_CON_IMG_ICON_SEARCH_ICON_TE				= "../../../food/common_t/images/icon/SearchIcon_TE.gif"				'検索アイコン・検索レイヤ表示用(TE系・※Rev 17.2.8時点で未配置)
Const G_CON_IMG_ICON_SEARCH_ICON_TF				= "../../../food/common_t/images/icon/SearchIcon_TF.gif"				'検索アイコン・検索レイヤ表示用(TF系・※Rev 17.2.8時点で未配置)
Const G_CON_IMG_ICON_SEARCH_ICON_TG				= "../../../food/common_t/images/icon/SearchIcon_TG.gif"				'検索アイコン・検索レイヤ表示用(TG系・※Rev 17.2.8時点で未配置)
Const G_CON_IMG_ICON_SEARCH_ICON_TH				= "../../../food/common_t/images/icon/SearchIcon_TH.gif"				'検索アイコン・検索レイヤ表示用(TH系・※Rev 17.2.8時点で未配置)
Const G_CON_IMG_ICON_SEARCH_ICON_TI				= "../../../food/common_t/images/icon/SearchIcon_TI.gif"				'検索アイコン・検索レイヤ表示用(TI系・※Rev 17.2.8時点で未配置)
Const G_CON_IMG_ICON_SEARCH_ICON_TJ				= "../../../food/common_t/images/icon/SearchIcon_TJ.gif"				'検索アイコン・検索レイヤ表示用(TJ系)
Const G_CON_IMG_ICON_SEARCH_ICON_TK				= "../../../food/common_t/images/icon/SearchIcon_TK.gif"				'検索アイコン・検索レイヤ表示用(TK系・※Rev 17.2.8時点で未配置)
Const G_CON_IMG_ICON_SEARCH_ICON_TM				= "../../../food/common_t/images/icon/SearchIcon_TM.gif"				'検索アイコン・検索レイヤ表示用(TM系)
Const G_CON_IMG_ICON_SEARCH_ICON_TN				= "../../../food/common_t/images/icon/SearchIcon_TN.gif"				'検索アイコン・検索レイヤ表示用(TN系・※Rev 17.2.8時点で未配置)
Const G_CON_IMG_ICON_SEARCH_ICON_TS				= "../../../food/common_t/images/icon/SearchIcon_TS.gif"				'検索アイコン・検索レイヤ表示用(TS系)
Const G_CON_IMG_ICON_SEARCH_ICON_TU				= "../../../food/common_t/images/icon/SearchIcon_TU.gif"				'検索アイコン・検索レイヤ表示用(TU系)
Const G_CON_IMG_ICON_SEARCH_ICON_TZ				= "../../../food/common_t/images/icon/SearchIcon_TZ.gif"				'検索アイコン・検索レイヤ表示用(TZ系・※Rev 17.2.8時点で未配置)

Const G_CON_IMG_ICON_NEXT_MARK					= "../../../food/common_t/images/icon/NextMark.gif"						'
Const G_CON_IMG_ICON_PASSWORD					= "../../../food/common_t/images/icon/Password.gif"						'
Const G_CON_IMG_ICON_AJAX_WAIT					= "../../../food/common_t/images/icon/AjaxWait.gif"						'
Const G_CON_IMG_ICON_SHOHIN_RANK_1				= "../../../food/common_t/images/icon/shohin_rank_1.gif"				'食の安心・ランキングの順位表示用
Const G_CON_IMG_ICON_SHOHIN_RANK_2				= "../../../food/common_t/images/icon/shohin_rank_2.gif"				'食の安心・ランキングの順位表示用
Const G_CON_IMG_ICON_SHOHIN_RANK_3				= "../../../food/common_t/images/icon/shohin_rank_3.gif"				'食の安心・ランキングの順位表示用
Const G_CON_IMG_ICON_SHOHIN_RANK_4				= "../../../food/common_t/images/icon/shohin_rank_4.gif"				'食の安心・ランキングの順位表示用
Const G_CON_IMG_ICON_SHOHIN_RANK_5				= "../../../food/common_t/images/icon/shohin_rank_5.gif"				'食の安心・ランキングの順位表示用
Const G_CON_IMG_ICON_SHOHIN_RANK_6				= "../../../food/common_t/images/icon/shohin_rank_6.gif"				'食の安心・ランキングの順位表示用
Const G_CON_IMG_ICON_SHOHIN_RANK_7				= "../../../food/common_t/images/icon/shohin_rank_7.gif"				'食の安心・ランキングの順位表示用
Const G_CON_IMG_ICON_SHOHIN_RANK_8				= "../../../food/common_t/images/icon/shohin_rank_8.gif"				'食の安心・ランキングの順位表示用
Const G_CON_IMG_ICON_SHOHIN_RANK_9				= "../../../food/common_t/images/icon/shohin_rank_9.gif"				'食の安心・ランキングの順位表示用
Const G_CON_IMG_ICON_SHOHIN_RANK_10				= "../../../food/common_t/images/icon/shohin_rank_10.gif"				'食の安心・ランキングの順位表示用
Const G_CON_IMG_ICON_KEYWORD_RANK_1				= "../../../food/common_t/images/icon/keyword_rank_1.gif"				'食の安心・ランキングの順位表示用
Const G_CON_IMG_ICON_KEYWORD_RANK_2				= "../../../food/common_t/images/icon/keyword_rank_2.gif"				'食の安心・ランキングの順位表示用
Const G_CON_IMG_ICON_KEYWORD_RANK_3				= "../../../food/common_t/images/icon/keyword_rank_3.gif"				'食の安心・ランキングの順位表示用
Const G_CON_IMG_ICON_KEYWORD_RANK_4				= "../../../food/common_t/images/icon/keyword_rank_4.gif"				'食の安心・ランキングの順位表示用
Const G_CON_IMG_ICON_KEYWORD_RANK_5				= "../../../food/common_t/images/icon/keyword_rank_5.gif"				'食の安心・ランキングの順位表示用
Const G_CON_IMG_ICON_KEYWORD_RANK_6				= "../../../food/common_t/images/icon/keyword_rank_6.gif"				'食の安心・ランキングの順位表示用
Const G_CON_IMG_ICON_KEYWORD_RANK_7				= "../../../food/common_t/images/icon/keyword_rank_7.gif"				'食の安心・ランキングの順位表示用
Const G_CON_IMG_ICON_KEYWORD_RANK_8				= "../../../food/common_t/images/icon/keyword_rank_8.gif"				'食の安心・ランキングの順位表示用
Const G_CON_IMG_ICON_KEYWORD_RANK_9				= "../../../food/common_t/images/icon/keyword_rank_9.gif"				'食の安心・ランキングの順位表示用
Const G_CON_IMG_ICON_KEYWORD_RANK_10			= "../../../food/common_t/images/icon/keyword_rank_10.gif"				'食の安心・ランキングの順位表示用
Const G_CON_IMG_ICON_NOIMAGE					= "../../../food/common_t/images/icon/noimage.gif"						'食の安心・商品なし表示用
Const G_CON_IMG_ICON_NOIMAGE_DETAIL				= "../../../food/common_t/images/icon/noimage2.gif"						'食の安心・商品なし表示用(商品詳細画面用)
Const G_CON_IMG_ICON_TREE_CLOSE					= "../../../food/common_t/images/icon/tree_close.gif"					'ダウンロードパターン設定・明細閉
Const G_CON_IMG_ICON_TREE_OPEN					= "../../../food/common_t/images/icon/tree_open.gif"					'ダウンロードパターン設定・明細開
Const G_CON_IMG_ICON_STEP1_OFF					= "../../../food/common_t/images/icon/Step1_off.gif"					'ダウンロードパターン設定・ステップ1
Const G_CON_IMG_ICON_STEP1_ON					= "../../../food/common_t/images/icon/Step1_on.gif"						'ダウンロードパターン設定・ステップ1
Const G_CON_IMG_ICON_STEP2_OFF					= "../../../food/common_t/images/icon/Step2_off.gif"					'ダウンロードパターン設定・ステップ2
Const G_CON_IMG_ICON_STEP2_ON					= "../../../food/common_t/images/icon/Step2_on.gif"						'ダウンロードパターン設定・ステップ2
Const G_CON_IMG_ICON_STEP3_OFF					= "../../../food/common_t/images/icon/Step3_off.gif"					'ダウンロードパターン設定・ステップ3
Const G_CON_IMG_ICON_STEP3_ON					= "../../../food/common_t/images/icon/Step3_on.gif"						'ダウンロードパターン設定・ステップ3
Const G_CON_IMG_ICON_STEP4_OFF					= "../../../food/common_t/images/icon/Step4_off.gif"					'ダウンロードパターン設定・ステップ4
Const G_CON_IMG_ICON_STEP4_ON					= "../../../food/common_t/images/icon/Step4_on.gif"						'ダウンロードパターン設定・ステップ4
Const G_CON_IMG_ICON_STEP5_OFF					= "../../../food/common_t/images/icon/Step5_off.gif"					'ダウンロードパターン設定・ステップ5
Const G_CON_IMG_ICON_STEP5_ON					= "../../../food/common_t/images/icon/Step5_on.gif"						'ダウンロードパターン設定・ステップ5
Const G_CON_IMG_ICON_COPY_STEP1_OFF				= "../../../food/common_t/images/icon/Copy_Step1_off.gif"				'複写登録設定・ステップ1
Const G_CON_IMG_ICON_COPY_STEP1_ON				= "../../../food/common_t/images/icon/Copy_Step1_on.gif"				'複写登録設定・ステップ1
Const G_CON_IMG_ICON_COPY_STEP2_OFF				= "../../../food/common_t/images/icon/Copy_Step2_off.gif"				'複写登録設定・ステップ2
Const G_CON_IMG_ICON_COPY_STEP2_ON				= "../../../food/common_t/images/icon/Copy_Step2_on.gif"				'複写登録設定・ステップ2
Const G_CON_IMG_ICON_COPY_STEP3_OFF				= "../../../food/common_t/images/icon/Copy_Step3_off.gif"				'複写登録設定・ステップ3
Const G_CON_IMG_ICON_COPY_STEP3_ON				= "../../../food/common_t/images/icon/Copy_Step3_on.gif"				'複写登録設定・ステップ3
Const G_CON_IMG_ICON_KAKUTEI_NYURYOKU_NOHIMBI	= "../../../food/common_t/images/icon/KakuteiNyuryokuNohimbi.gif"		'確定入力納品日

Const G_CON_IMG_ICON_MARK_RESET					= "../../../food/common_t/images/icon/mark_reset.gif"					'入力リセット用マーク
Const G_CON_IMG_ICON_MARK_SEARCH				= "../../../food/common_t/images/icon/mark_search.gif"					'検索実行用マーク
Const G_CON_IMG_ICON_PDF						= "../../../food/common_t/images/icon/pdf.gif"							'PDFマーク
Const G_CON_IMG_ICON_REQUIRED					= "../../../food/common_t/images/icon/required.gif"						'必須マーク
Const G_CON_IMG_ICON_CAUTION					= "../../../food/common_t/images/icon/caution.gif"						'注意[！]マーク
Const G_CON_IMG_ICON_CONSTRUCTION				= "../../../food/common_t/images/icon/construction.png"					'工事中マーク
Const G_CON_IMG_ICON_ARROW						= "../../../food/common_t/images/icon/arrow.gif"						'矢印
Const G_CON_IMG_ICON_ARROW_RIGHT				= "../../../food/common_t/images/icon/Arrow_Right.gif"					'右矢印
Const G_CON_IMG_ICON_ARROW_RIGHT_BIG			= "../../../food/common_t/images/icon/Arrow_Right_big.gif"				'右矢印(大)
Const G_CON_IMG_ICON_INPUT						= "../../../food/common_t/images/icon/input.gif"						'入力
Const G_CON_IMG_ICON_SETTING_GEAR				= "../../../food/common_t/images/icon/SettingGear.gif"					'設定（歯車）

Const G_CON_IMG_ICON_SUPPORT_STEP1_OFF					= "../../../food/common_t/images/icon/Support_Step1_off.gif"				'ステップ1(OFF)
Const G_CON_IMG_ICON_SUPPORT_STEP1_ON					= "../../../food/common_t/images/icon/Support_Step1_on.gif"					'ステップ1(ON)
Const G_CON_IMG_ICON_SUPPORT_STEP2_DEFAULT_OFF			= "../../../food/common_t/images/icon/Support_Step2_default_off.png"		'ステップ2デフォルト(OFF)
Const G_CON_IMG_ICON_SUPPORT_STEP2_OFF					= "../../../food/common_t/images/icon/Support_Step2_off.gif"				'ステップ2(OFF)
Const G_CON_IMG_ICON_SUPPORT_STEP2_ON					= "../../../food/common_t/images/icon/Support_Step2_on.gif"					'ステップ2(ON)
Const G_CON_IMG_ICON_SUPPORT_STEP2FUKUSHAMOTO_OFF		= "../../../food/common_t/images/icon/Support_Step2FukushaMoto_off.png"		'ステップ2_複写元(OFF)
Const G_CON_IMG_ICON_SUPPORT_STEP2FUKUSHAMOTO_ON		= "../../../food/common_t/images/icon/Support_Step2FukushaMoto_on.png"		'ステップ2_複写元(ON)
Const G_CON_IMG_ICON_SUPPORT_STEP3_DEFAULT_OFF			= "../../../food/common_t/images/icon/Support_Step3_default_off.png"		'ステップ3デフォルト(OFF)
Const G_CON_IMG_ICON_SUPPORT_STEP3_OFF					= "../../../food/common_t/images/icon/Support_Step3_off.gif"				'ステップ3(OFF)
Const G_CON_IMG_ICON_SUPPORT_STEP3_ON					= "../../../food/common_t/images/icon/Support_Step3_on.gif"					'ステップ3(ON)
Const G_CON_IMG_ICON_SUPPORT_STEP3FUKUSHASAKI_OFF		= "../../../food/common_t/images/icon/Support_Step3FukushaSaki_off.png"		'ステップ3_複写先(OFF)
Const G_CON_IMG_ICON_SUPPORT_STEP3FUKUSHASAKI_ON		= "../../../food/common_t/images/icon/Support_Step3FukushaSaki_on.png"		'ステップ3_複写先(ON)
Const G_CON_IMG_ICON_SUPPORT_STEP4_DEFAULT_OFF			= "../../../food/common_t/images/icon/Support_Step4_default_off.gif"		'ステップ4デフォルト(OFF)
Const G_CON_IMG_ICON_SUPPORT_STEP4_FUKUSHA_OFF			= "../../../food/common_t/images/icon/Support_Step4_Fukusha_off.gif"		'ステップ4複写(OFF)
Const G_CON_IMG_ICON_SUPPORT_STEP4_FUKUSHA_ON			= "../../../food/common_t/images/icon/Support_Step4_Fukusha_on.gif"			'ステップ4複写(ON)
Const G_CON_IMG_ICON_SUPPORT_STEP4FUKUSHAKAKUNIN_OFF	= "../../../food/common_t/images/icon/Support_Step4FukushaKakunin_off.png"	'ステップ4_複写確認(OFF)
Const G_CON_IMG_ICON_SUPPORT_STEP4FUKUSHAKAKUNIN_ON		= "../../../food/common_t/images/icon/Support_Step4FukushaKakunin_on.png"	'ステップ4_複写確認(ON)
Const G_CON_IMG_ICON_SUPPORT_STEP4_JISSEKI_OFF			= "../../../food/common_t/images/icon/Support_Step4_Jisseki_off.gif"		'ステップ4実績(OFF)
Const G_CON_IMG_ICON_SUPPORT_STEP4_JISSEKI_ON			= "../../../food/common_t/images/icon/Support_Step4_Jisseki_on.gif"			'ステップ4実績(ON)
Const G_CON_IMG_ICON_SUPPORT_STEP5_DEFAULT_OFF			= "../../../food/common_t/images/icon/Support_Step5_default_off.gif"		'ステップ5デフォルト(OFF)
Const G_CON_IMG_ICON_SUPPORT_STEP5_OFF					= "../../../food/common_t/images/icon/Support_Step5_off.gif"				'ステップ5(OFF)
Const G_CON_IMG_ICON_SUPPORT_STEP5_ON					= "../../../food/common_t/images/icon/Support_Step5_on.gif"					'ステップ5(ON)
Const G_CON_IMG_ICON_SUPPORT_STEP5MEISAIKAKUNIN_OFF		= "../../../food/common_t/images/icon/Support_Step5MeisaiKakunin_off.png"	'ステップ5_明細確認(OFF)
Const G_CON_IMG_ICON_SUPPORT_STEP5MEISAIKAKUNIN_ON		= "../../../food/common_t/images/icon/Support_Step5MeisaiKakunin_on.png"	'ステップ5_明細確認(ON)


'その他画像
Const G_CON_IMG_HELPDESK						= "../../../food/common_t/help//help.gif"								'ヘルプデスク用
%>

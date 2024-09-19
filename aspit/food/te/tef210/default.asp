<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 24.9.5 -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 期間シフト入力・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*              : ★注意事項★
'*              : この機能では検索結果データの見た目と実データ（DB）を非同期に処理する。
'*              : そのため一つのアクションに対して、JavaScriptとVBScriptの二か所で処理が行われるものが多い。
'*              : また上記を実現するため、やや複雑な構造のJSONデータを多用する
'*              : このファイル末尾の説明を参照しておくこと
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.14  セレクトボックス消滅バグ対応 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 15.8.31  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'*              : Rev 15.10.14 №15_035 店舗ごとに部署作成・時間表記対応 部署連動対応 by 佐藤
'*              : Rev 16.1.13  tb/common → tb/common_old に変更（エラー検知ログ未対応のため）  by 土井
'*              : Rev 16.4.11  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*              : Rev 17.9.27  No.17_055 シフト休憩対応（s-759） 休憩時間入力対応 by 吉村
'*              : Rev 18.6.4   タイムアウトエラー改善(help-2604) by 末永
'*              : Rev 20.6.15  No.159 シフト入力で2桁の勤務区分を対応（s-1068） by 吉村み
'*              : Rev 21.10.6  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 松尾
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No14,16 by 吉村
'*              : Rev 22.7.7   V2A9-301 ios15-ipados15対応（s-1139） by 中間
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 23.4.6   V2A9-616 期間シフト入力の社員シフト人件費修正対応(help-9199) by 末永
'*              : Rev 24.8.20  V2A9-856 iOS17・Android13対応（s-1248） by 堺
'*              : Rev 24.9.5   V2A9-1121 help-12327 期間シフト入力のカウントがどのように計算されているのか by 吉村
'************************************************************************
%>
<%'共通系INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->          <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->	<% 'マルチデバイス対応 %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->

<%'セレクト・検索レイヤ関連INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/busho/BushoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/busho/BushoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kanrikubun/KanriKubunSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kanrikubun/KanriKubunSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/jugyoin/JugyoinSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/jugyoin/JugyoinSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->

<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tef210/const.asp"-->
<!--#INCLUDE FILE="../tef210/default_html.asp"-->
<!--#INCLUDE FILE="../tef210/default_js.asp"-->
<!--#INCLUDE FILE="../tef210/default_vbs.asp"-->

<!--#INCLUDE FILE="../tef210/meisai_html.asp"-->
<!--#INCLUDE FILE="../tef210/meisai_js.asp"-->
<!--#INCLUDE FILE="../tef210/meisai_vbs.asp"-->

<!--#INCLUDE FILE="../tef210/meisai_jinkenhi_vbs.asp"-->
<!--#INCLUDE FILE="../tef210/meisai_search_html.asp"-->
<!--#INCLUDE FILE="../tef210/meisai_search_vbs.asp"-->


<%
SESSION("PROCID") = "tef210"
If apblnConst_DebugMode Then
    apstrLogName = SESSION("PROCID") & "_DebugMode"
Else
    apstrLogName = SESSION("PROCID")
End If
apintFcMode = G_CON_FC_MODE_NORMAL


Call asInitialize_Default()


'フォルダ説明
'　================================================================
'　|
'　|●images
'　|　このプログラムでのみ利用する画像ファイルを配置する。
'　|
'　================================================================
'
'
'ファイル説明
'　================================================================
'　|
'　|●default_***.asp
'　|　画面処理と表示の制御、全画面共通の処理
'　|
'　|●meisai_html.asp
'　|　meisai_js.asp
'　|　meisai_vbs.asp
'　|　明細検索画面の処理
'　|
'　|●meisai_ajax_search.asp
'　|　meisai_search_html.asp
'　|　meisai_search_vbs.asp
'　|　明細検索処理
'　|
'　|●meisai_ajax_sync.asp
'　|　明細画面情報をワークDB反映する処理
'　|
'　|●meisai_ajax_update.asp
'　|　更新処理
'　|
'　|●meisai_jinkenhi_vbs.asp
'　|　人件費計算処理
'　|
'　|●kintaiKihon_ajax.asp
'　|　勤怠基本マスタ情報及び勤怠基本勤務区分設定取得のajax処理
'　|
'　|●const.asp
'　|　各種定数および、定数的に使用するモジュールグローバル変数を宣言
'　|
'　|●command.asp
'　|　画面コマンドボタン部のHTML
'　|
'　|●error.asp
'　|　エラー画面のHTML
'　|
'　|●program.css
'　|　プログラム固有のスタイルシート(PC用)
'　|
'　|●program_tablet.css
'　|　プログラム固有のスタイルシート(タブレット用)
'　|
'　|●title.asp
'　|　画面タイトル部のHTML
'　|
'　================================================================
'
'
'JSONデータ構造の説明（勤怠基本情報）
'※JavaScript中では、グローバル変数「apKintaiKihon」に格納'
'
'apKintaiKihon.intResultCode                    : 結果コード'
'apKintaiKihon.intShimeDay                      : 締日(社員)'
'apKintaiKihon.intGatsudoFlg                    : 月度フラグ(社員)'
'apKintaiKihon.intShimeDay_PA                   : 締日(ＰＡ)'
'apKintaiKihon.intGatsudoFlg_PA                 : 月度フラグ(ＰＡ)'
'apKintaiKihon.blnSingleSetting                 : 単一設定フラグ'
'apKintaiKihon.intWorkMarumeMinute              : 出勤時間まるめ分'
'apKintaiKihon.intLeaveMarumeMinute             : 退勤時間まるめ分'
'apKintaiKihon.intRestMarumeMinute              : 休憩時間まるめ分'
'apKintaiKihon.strShiftBeginTime                : [M_ｼﾌﾄ基本].[開始時間]'
'apKintaiKihon.WORK_KUBUN_CNT                   : 勤務区分数'
'apKintaiKihon.workKubun                        : 勤務区分リスト'
'apKintaiKihon.workKubun[xIdx].workKubun        : 勤務区分'
'apKintaiKihon.workKubun[xIdx].workKubunName    : 勤務区分名'
'apKintaiKihon.workKubun[xIdx].workKubunType    : 勤務区分種別'
'
'
'
'JSONデータ構造の説明（検索結果）
'※JavaScript中では、グローバル変数「apMeisaiSearchResult」に格納'
'
'apMeisaiSearchResult.intResultCode         : 結果コード'
'apMeisaiSearchResult.strWorkCreateDate     : ワーク作成日時'
'apMeisaiSearchResult.dateTargetKikanFrom   : 対象期間(From)'
'apMeisaiSearchResult.dateTargetKikanTo     : 対象期間(To)'
'apMeisaiSearchResult.lngKigyo              : 検索条件：企業名'
'apMeisaiSearchResult.intTenpo              : 検索条件：店舗名'
'apMeisaiSearchResult.intTenpoCd            : 検索条件：店舗CD'
'apMeisaiSearchResult.intBusho              : 検索条件：部署名'
'apMeisaiSearchResult.intJugyoinKubun       : 検索条件：従業員区分'
'apMeisaiSearchResult.strJugyoinCd          : 検索条件：従業員'
'apMeisaiSearchResult.intAgeKubun           : 検索条件：年齢'
'apMeisaiSearchResult.intKanrikubun1        : 検索条件：管理区分'
'apMeisaiSearchResult.intKanrikubun2        : 検索条件：管理区分'
'apMeisaiSearchResult.intKanrikubun3        : 検索条件：管理区分'
'apMeisaiSearchResult.intSortOrder          : 検索条件：表示順'
'apMeisaiSearchResult.intInputMethod        : 検索条件：入力方法区分'
'apMeisaiSearchResult.intInputDirection     : 検索条件：入力方向切換区分'
'apMeisaiSearchResult.intInputRestTime      : 検索条件：休憩入力区分'
'apMeisaiSearchResult.blnShowTotalInfo      : 検索条件：総計情報表示制御'
'apMeisaiSearchResult.blnShowDailySum       : 検索条件：縦計初期表示制御'
'apMeisaiSearchResult.blnShowSumNumber      : 検索条件：合計シフト人数表示'
'apMeisaiSearchResult.blnShowRequiredNumber : 検索条件：必要合計人数表示'
'apMeisaiSearchResult.blnShowSumHour        : 検索条件：合計シフト時間表示'
'apMeisaiSearchResult.blnCalculateTiming    : 検索条件：労働時間再計算実施'
'apMeisaiSearchResult.visibleJugyoinKubun   : 従業員表示項目：従業員区分'
'apMeisaiSearchResult.visibleJugyoinCode    : 従業員表示項目：従業員CD'
'apMeisaiSearchResult.visibleNenshosha      : 従業員表示項目：年少者'
'apMeisaiSearchResult.visibleKanriKubun     : 従業員表示項目：管理区分'
'apMeisaiSearchResult.visibleShiftRank      : 従業員表示項目：ランク'
'apMeisaiSearchResult.visibleHyouka         : 従業員表示項目：評価'
'apMeisaiSearchResult.MAX_CELL_HEIGHT       : セル高さ最大値'
'apMeisaiSearchResult.TOTAL_CELL_HEIGHT     : セル高さ合計'
'apMeisaiSearchResult.PATTERN_COUNT         : パターン数(パターン外を含まない)'
'apMeisaiSearchResult.TIME_ZONE_COUNT       : 時間帯数'
'apMeisaiSearchResult.JUGYOIN_COUNT         : 従業員数'
'apMeisaiSearchResult.DAY_COUNT             : 対象期間日数'
'apMeisaiSearchResult.patternInfoList                   : パターン情報配列'
'apMeisaiSearchResult.patternInfoList[xIdx].patternCd   : パターンCD'
'apMeisaiSearchResult.patternInfoList[xIdx].patternName : パターン名称'
'apMeisaiSearchResult.patternInfoList[xIdx].patternAbbr : パターン略称'
'apMeisaiSearchResult.patternInfoList[xIdx].workTime_F  : 開始時刻'
'apMeisaiSearchResult.patternInfoList[xIdx].workTime_T  : 終了時刻'
'apMeisaiSearchResult.patternInfoList[xIdx].restTime1_F : 休憩開始時刻1'
'apMeisaiSearchResult.patternInfoList[xIdx].restTime1_T : 休憩終了時刻1'
'apMeisaiSearchResult.patternInfoList[xIdx].restTime2_F : 休憩開始時刻2'
'apMeisaiSearchResult.patternInfoList[xIdx].restTime2_T : 休憩終了時刻2'
'apMeisaiSearchResult.patternInfoList[xIdx].restTime3_F : 休憩開始時刻3'
'apMeisaiSearchResult.patternInfoList[xIdx].restTime3_T : 休憩終了時刻3'
'apMeisaiSearchResult.patternInfoList[xIdx].isSuppress  : 表示制御区分(0:表示する 1:表示しない)'
'apMeisaiSearchResult.timeZoneList                      : 時間帯情報配列'
'apMeisaiSearchResult.timeZoneList[xIdx].timeZoneAbbr   : 時間帯略称'
'apMeisaiSearchResult.timeZoneList[xIdx].timeZone_F     : 開始時刻'
'apMeisaiSearchResult.timeZoneList[xIdx].timeZone_T     : 終了時刻'
'apMeisaiSearchResult.dateDataList               : 年月日データリスト配列'
'apMeisaiSearchResult.dateDataList[xCol].date    : 年月日'
'apMeisaiSearchResult.dateDataList[xCol].weekday : 曜日情報(0:日曜日～6:土曜日、7:祝祭日)'
'apMeisaiSearchResult.jugyoinDataList                        : 従業員データリスト'
'apMeisaiSearchResult.jugyoinDataList[xRow].shainCd          : 社員CD'
'apMeisaiSearchResult.jugyoinDataList[xRow].shainName        : 社員名称'
'apMeisaiSearchResult.jugyoinDataList[xRow].jugyoinKubunAbbr : 従業員区分略称'
'apMeisaiSearchResult.jugyoinDataList[xRow].workTime         : 労働時間'
'apMeisaiSearchResult.jugyoinDataList[xRow].workSetting                   : 従業員マスタ労働時間設定データリスト（xIdx:0～7）'
'apMeisaiSearchResult.jugyoinDataList[xRow].workSetting[xIdx].workOrRest  : 出勤区分（0:出勤、1:公休）'
'apMeisaiSearchResult.jugyoinDataList[xRow].workSetting[xIdx].patternCd   : 出勤ｼﾌﾄﾊﾟﾀｰﾝCD'
'apMeisaiSearchResult.jugyoinDataList[xRow].workSetting[xIdx].workTime_F  : 出勤時間開始'
'apMeisaiSearchResult.jugyoinDataList[xRow].workSetting[xIdx].workTime_T  : 出勤時間終了'
'apMeisaiSearchResult.jugyoinDataList[xRow].workSetting[xIdx].restTime1_F : 休憩開始時刻1'
'apMeisaiSearchResult.jugyoinDataList[xRow].workSetting[xIdx].restTime1_T : 休憩終了時刻1'
'apMeisaiSearchResult.jugyoinDataList[xRow].workSetting[xIdx].restTime2_F : 休憩開始時刻2'
'apMeisaiSearchResult.jugyoinDataList[xRow].workSetting[xIdx].restTime2_T : 休憩終了時刻2'
'apMeisaiSearchResult.jugyoinDataList[xRow].workSetting[xIdx].restTime3_F : 休憩開始時刻3'
'apMeisaiSearchResult.jugyoinDataList[xRow].workSetting[xIdx].restTime3_T : 休憩終了時刻3'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData                    : 従業員シフトパターンデータリスト'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].workKubun    : 勤務区分'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].patternCd    : パターンCD'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].workTime_F   : 開始時刻'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].workTime_T   : 終了時刻'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].restTime1_F  : 休憩開始時刻1'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].restTime1_T  : 休憩終了時刻1'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].restTime2_F  : 休憩開始時刻2'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].restTime2_T  : 休憩終了時刻2'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].restTime3_F  : 休憩開始時刻3'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].restTime3_T  : 休憩終了時刻3'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].applyKubun   : 申請区分（0:なし、1:勤務:○、2:休暇:×、3:オマカセ:任）'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].settingKubun : 設定区分（1:勤務設定・申請データ・複写、2:入力データ、3:未更新データ、4:応援、9:編集不可）'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].isOuen       : 応援フラグ（当日の所属が指定検索条件と一致しない場合1）'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].workKubunName: 勤務区分名称（応援データのみ適用）'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].registed.workKubun      : （登録情報）勤務区分'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].registed.patternCd      : （登録情報）パターンCD'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].registed.workTime_F     : （登録情報）開始時刻'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].registed.workTime_T     : （登録情報）終了時刻'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].registed.restTime1_F    : （登録情報）休憩開始時刻1'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].registed.restTime1_T    : （登録情報）休憩終了時刻1'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].registed.restTime2_F    : （登録情報）休憩開始時刻2'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].registed.restTime2_T    : （登録情報）休憩終了時刻2'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].registed.restTime3_F    : （登録情報）休憩開始時刻3'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].registed.restTime3_T    : （登録情報）休憩終了時刻3'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].ouenData                    : 応援シフトデータリスト'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].ouenData[xIdx].tenpoCode    : 店舗CD'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].ouenData[xIdx].bushoCode    : 部署CD'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].ouenData[xIdx].tenpoName    : 店舗名'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].ouenData[xIdx].bushoName    : 部署名'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].ouenData[xIdx].workTime_F   : 開始時刻'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].ouenData[xIdx].workTime_T   : 終了時刻'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].apply.count       : （申請情報）申請数'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].apply.workKubun   : （申請情報）勤務区分'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].apply.workTime_F  : （申請情報）開始時刻'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].apply.workTime_T  : （申請情報）終了時刻'
'apMeisaiSearchResult.jugyoinDataList[xRow].shiftData[xCol].apply.delegateFlg : （申請情報）出勤OKﾌﾗｸﾞ'
'apMeisaiSearchResult.intKikanKubun     : （シフト申請一覧用）対象期間区分'
'apMeisaiSearchResult.dateTargetGatsudo : （シフト申請一覧用）対象期間(月度)'
'apMeisaiSearchResult.intFcMode         : （シフト申請一覧用）FCMode'
'apMeisaiSearchResult.strKitenDay       : （シフト申請一覧用）基点日'
'apMeisaiSearchResult.hidBackInfo       : （画面遷移用）戻る遷移用パラメータ'
%>

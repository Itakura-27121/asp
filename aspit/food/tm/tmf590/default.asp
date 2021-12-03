<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 21.12.2 -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 勤怠基本マスタ：開始画面
'*  備考        :
'*  更新履歴    : Rev 11.4.28  版数を001とする by 吉村
'*              : Rev 11.9.2   勤怠応援先人件費対応 by 橋本
'*              : Rev 11.12.14 新勤怠管理対応 by 高木
'*              : Rev 12.7.2   人件費表示時給者・日給者・月給者初期値変更 by 西野
'*              : Rev 12.7.27  ﾀｲﾑﾚｺｰﾀﾞｰのﾎﾞﾀﾝの改善 by 高木
'*              : Rev 12.9.21  新勤怠管理(4次) 項目追加(ｺﾒﾝﾄ入力方法、ﾒｰﾙﾊﾟｽﾜｰﾄﾞ)、仕様追加 by 高木
'*              : Rev 14.4.24  日付切替区分追加 by 樋野
'*              : Rev 14.7.15  勤怠データ（時間）の端数処理機能追加 by 安田
'*              : Rev 14.8.27  研修情報項目の追加 by 藤本
'*              : Rev 14.10.17 勤怠ｼﾌﾄ時間帯画面の追加 ( & include.aspの廃止) by 藤本
'*              : Rev 14.12.12 勤怠改修４次 by 内田
'*              : Rev 15.6.8   応援交通費対応 by 田中
'*              : Rev 15.6.8   No.15_019 従業員マスタ(応援交通費) 既存バグの修正 by 吉村
'*              : Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*              : Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'*              : Rev 21.12.2  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No24 by 吉村
'************************************************************************

	SESSION("PROCID") = "TMF590"

' 初期画面は、基本設定画面
%>
<!--#INCLUDE FILE="config_base.asp"-->

<%	If False Then %>
<!--

☆ MEMO！！

○ファイル一覧

・default.asp				：開始画面のこのファイルです
・command.asp				：ヘッダ部分のコマンド画面を表示します
・title.asp					：ヘッダ部分のタイトル画面を表示します
・message.asp				：メッセージブロック表示用のASPファイルです
・0common_vbscript.asp		：VBScriptのプロジェクト内共通処理を記述したASPファイルです
・tmf590.css				：勤怠基本マスタ固有スタイルのCSSファイルです

・config_base.asp			：基本設定画面の制御処理とSQLを記述したASPファイルです
・config_base_main.asp		：基本設定画面のHTMLを記述したASPファイルです
・config_base.js			：基本設定画面のJavaScript関数を記述したjsファイルです
・config_timezone.asp		：単価時間帯設定画面の制御処理とSQLを記述したASPファイルです
・config_timezone_main.asp	：単価時間帯設定画面のHTMLを記述したASPファイルです
・config_timezone.js		：単価時間帯設定画面のJavaScript関数を記述したjsファイルです
・config_work_kbn.asp		：勤務区分設定画面の制御処理とSQLを記述したASPファイルです
・config_work_kbn_main.asp	：勤務区分設定画面の明細画面HTMLを記述したASPファイルです
・config_work_kbn.js		：勤務区分設定画面のJavaScript関数を記述したjsファイルです

・config_inputctrl_list.asp			：勤怠入力制御設定一覧画面の制御処理とSQLを記述したASPファイルです
・config_inputctrl_list_main.asp	：勤怠入力制御設定一覧画面のHTMLを記述したASPファイルです
・config_inputctrl_list_js.asp		：勤怠入力制御設定一覧画面のJavaScript関数を記述したjsファイルです
・config_inputctrl_set.asp			：勤怠入力制御設定画面の制御処理とSQLを記述したASPファイルです
・config_inputctrl_set_main.asp		：勤怠入力制御設定画面のHTMLを記述したASPファイルです
・config_inputctrl_set_js.asp		：勤怠入力制御設定画面のJavaScript関数を記述したjsファイルです
・config_inputctrl_set_save.asp		：勤怠入力制御設定画面の更新制御処理とSQLを記述したASPファイルです
・config_timeinputctrl_list.asp		：ﾀｲﾑﾚｺｰﾀﾞｰ入力制御設定一覧画面の制御処理とSQLを記述したASPファイルです
・config_timeinputctrl_list_main.asp：ﾀｲﾑﾚｺｰﾀﾞｰ入力制御設定一覧画面のHTMLを記述したASPファイルです
・config_timeinputctrl_list_js.asp	：ﾀｲﾑﾚｺｰﾀﾞｰ入力制御設定一覧画面のJavaScript関数を記述したjsファイルです
・config_timeinputctrl_set.asp		：ﾀｲﾑﾚｺｰﾀﾞｰ入力制御設定画面の制御処理とSQLを記述したASPファイルです
・config_timeinputctrl_set_main.asp	：ﾀｲﾑﾚｺｰﾀﾞｰ入力制御設定画面のHTMLを記述したASPファイルです
・config_timeinputctrl_set_js.asp	：ﾀｲﾑﾚｺｰﾀﾞｰ入力制御設定画面のJavaScript関数を記述したjsファイルです
・config_timeinputctrl_set_save.asp	：ﾀｲﾑﾚｺｰﾀﾞｰ入力制御設定画面の更新制御処理とSQLを記述したASPファイルです
・config_timeinputctrl_ajax.asp		：ﾀｲﾑﾚｺｰﾀﾞｰ入力制御設定画面の削除制御処理とSQLを記述したASPファイルです

・config_work_shift_time.asp		：勤怠ｼﾌﾄ時間帯設定の制御処理とSQLを記述したASPファイルです
・config_work_shift_time_main.asp	：勤怠ｼﾌﾄ時間帯設定のHTMLを記述したASPファイルです
・config_work_shift_time.js			：勤怠ｼﾌﾄ時間帯設定のJavaScript関数を記述したjsファイルです

・sub_travel_cost.asp					：交通費上限店舗個別設定画面（レイヤ）の制御処理とSQLを記述したASPファイルです
・sub_travel_cost_HTML.asp				：交通費上限店舗個別設定画面（レイヤ）のHTMLを記述したASPファイルです
・sub_count_tanka.asp					：カウント単価設定画面（レイヤ）の制御処理とSQLを記述したASPファイルです
・sub_count_tanka_HTML.asp				：カウント単価設定画面（レイヤ）のHTMLを記述したASPファイルです
・sub_hasushori_switch      			：端数処理画面（レイヤ）の制御処理とHTMLを記述したASPファイルです
・sub_kensyu_kanryo_syori_naiyou.asp	: 研修完了後処理内容画面（レイヤ）の制御処理とHTMLを記述したASPファイルです
・sub_jinkenhi_ruikei_kaishibi.asp		: 人件費累計開始日(レイヤ）の制御処理とHTMLを記述したASPファイルです。

○店舗検索画面(カウント単価用、及び単価時間帯設定開始時)

・"../../common_t/search_tenpo/"配下を使用していましたが、"../tmf590/search_tenpo/"を使用するように修正しました。
・default.asp		：店舗検索画面の検索条件HTMLを記述したASPファイルです
・search_sql.asp	：店舗検索の制御処理とSQLを記述したASPファイルです
・search_result.asp	：店舗検索結果画面のHTMLを記述したASPファイルです
・search_tenpo.js	：店舗検索画面（検索結果含む）のJavaScript関数を記述したjsファイルです

-->
<%	End If %>

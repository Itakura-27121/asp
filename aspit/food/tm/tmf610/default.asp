<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 21.8.11 -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->
<!--#INCLUDE FILE="../../common/javascript.asp"-->
<!--#INCLUDE FILE="../../common/javacheck.asp"-->
<!--#INCLUDE FILE="../../common/make_list.asp"-->
<!--#INCLUDE FILE="../../common/cTime.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../common_t/fcTenpoSelect/fcTenpoSelect.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common_js.asp"-->

<!--#INCLUDE FILE="tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="busho/BushoSelect.asp"-->
<!--#INCLUDE FILE="busho/BushoSelect_js.asp"-->
<!--#INCLUDE FILE="0common_vbscript.asp"-->

<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 従業員マスタ：開始画面
'*  備考        :
'*  更新履歴    : Rev 11.5.13  新規作成 by 吉村
'*              : Rev 11.9.6   検索条件保持対応、管理区分2,3追加対応 by 池松
'*              : Rev 12.1.11  No.303 新勤怠管理 by 吉村
'*              : Rev 12.4.11  No.303 新勤怠管理(2次フェーズ) by 神田
'*              : Rev 12.6.1   従業員情報が管理者ログインで削除できなかった問題の対応 by 吉村
'*              : Rev 12.6.26  異動チェックロジックの修正（ＦＣ店舗設定なし間の異動をＯＫ） by 吉村
'*              : Rev 12.9.4   更新後表示内容追加対応 by 佐藤
'*              : Rev 12.6.30  従業員区分、給与区分変更時警告メッセージ表示 by 田坂
'*              : Rev 14.9.11  研修者情報欄を追加 by 藤本
'*              : Rev 14.11.12 勤怠ｼﾌﾄ3次対応 by 藤本
'*              : Rev 15.6.8   応援交通費対応 by 田中
'*              : Rev 15.7.14  FCジーログイン時のエラー対応 by 高木
'*              : Rev 15.8.12  従業員別応援先店舗マスタ登録にてエラーとなる不具合対応 by 高木
'*              : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本 
'*              : Rev 15.12.3  №15_053 勤怠強制更新対応 by 佐藤
'*              : Rev 16.3.23  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 吉村
'*              : Rev 17.10.18 【保守対応】ジーログイン時に、従業員の所属店舗が正しく初期選択されない不具合対応 by 末永
'*              : Rev 18.9.20  No.18_037 レスポンス改善(s-867) by 松尾み
'*              : Rev 19.3.19 勤怠2018リリースによるエラー対応 by tamura
'*              : Rev 21.8.11  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 倉元
'************************************************************************

	SESSION("PROCID") = "TMF610"

' 初期画面は、従業員マスタ画面
%>
<!--#INCLUDE FILE="config_shain.asp"-->

<%	If False Then %>
<!--

☆ MEMO！！

○ファイル一覧

・default.asp					：開始画面のこのファイルです
・command.asp					：ヘッダ部分のコマンド画面を表示します
・title.asp						：ヘッダ部分のタイトル画面を表示します
・message.asp					：メッセージブロック表示用のASPファイルです
・0common_vbscript.asp			：VBScriptのプロジェクト内共通処理を記述したASPファイルです
・tmf610.css					：勤怠基本マスタ固有スタイルのCSSファイルです

・config_shain.asp				：従業員マスタ画面の制御処理とSQLを記述したASPファイルです
・config_shain_main.asp			：従業員マスタ画面のHTMLを記述したASPファイルです
・config_shain.js				：従業員マスタ画面のJavaScript関数を記述したjsファイルです

・sub_search_shain.asp			：従業員検索画面（レイヤ）の制御処理とSQLを記述したASPファイルです
・sub_search_shain_search.asp	：従業員検索画面（レイヤ）の検索条件HTMLを記述したASPファイルです
・sub_search_shain_result.asp	：従業員検索画面（レイヤ）の検索結果HTMLを記述したASPファイルです
・sub_last_number.asp			：最終番号検索画面（レイヤ）の制御処理とSQLを記述したASPファイルです
・sub_last_number_result.asp	：最終番号検索画面（レイヤ）の検索結果HTMLを記述したASPファイルです




企業CD	<% = apDataTbl(P_CON_COL_KIGYOCD, 0) %>
社員CD	<% = apDataTbl(P_CON_COL_SHAINCD, 0) %>
社員区分	<% = apDataTbl(P_CON_COL_SHAINKBN, 0) %>
ID番号	<% = apDataTbl(P_CON_COL_ID, 0) %>
氏名	<% = apDataTbl(P_CON_COL_SYAINNM, 0) %>
ｶﾅ氏名	<% = apDataTbl(P_CON_COL_KANA, 0) %>
性別	<% = apDataTbl(P_CON_COL_SEIBETSU, 0) %>
既婚情報	<% = apDataTbl(P_CON_COL_KIKON, 0) %>
控除	<% = apDataTbl(P_CON_COL_KOUJO, 0) %>
応援区分	<% = apDataTbl(P_CON_COL_OUEN, 0) %>
ｼﾌﾄ用ﾗﾝｸ	<% = apDataTbl(P_CON_COL_SHIFT, 0) %>
出退勤管理区分	<% = apDataTbl(P_CON_COL_SHUTTAIKIN, 0) %>
生年月日	<% = apDataTbl(P_CON_COL_BIRTHDAY, 0) %>
郵便番号	<% = apDataTbl(P_CON_COL_YUBIN, 0) %>
住所1	<% = apDataTbl(P_CON_COL_ADDRESS1, 0) %>
住所2	<% = apDataTbl(P_CON_COL_ADDRESS2, 0) %>
電話番号	<% = apDataTbl(P_CON_COL_TEL, 0) %>
携帯電話番号	<% = apDataTbl(P_CON_COL_KEITAI, 0) %>
ﾒｰﾙｱﾄﾞﾚｽ	<% = apDataTbl(P_CON_COL_MAIL, 0) %>
入社年月日	<% = apDataTbl(P_CON_COL_NYUSYABI, 0) %>
退社年月日	<% = apDataTbl(P_CON_COL_TAISYABI, 0) %>
新店舗開始日	<% = apDataTbl(P_CON_COL_TENPOKAISHI, 0) %>
店舗CD	<% = apDataTbl(P_CON_COL_TENPO, 0) %>
部署CD	<% = apDataTbl(P_CON_COL_BUSYO, 0) %>
新店舗CD	<% = apDataTbl(P_CON_COL_TENPO_N, 0) %>
新部署CD	<% = apDataTbl(P_CON_COL_BUSYO_N, 0) %>
給与区分	<% = apDataTbl(P_CON_COL_KYUYO, 0) %>
新単価開始日	<% = apDataTbl(P_CON_COL_TANKAKAISHI, 0) %>
日給	<% = apDataTbl(P_CON_COL_DAILY, 0) %>
基本単価	<% = apDataTbl(P_CON_COL_KIHONTANKA, 0) %>
単価1	<% = apDataTbl(P_CON_COL_TANKA1, 0) %>
単価2	<% = apDataTbl(P_CON_COL_TANKA2, 0) %>
単価3	<% = apDataTbl(P_CON_COL_TANKA3, 0) %>
単価4	<% = apDataTbl(P_CON_COL_TANKA4, 0) %>
単価UP適用区分	<% = apDataTbl(P_CON_COL_UPKBN, 0) %>
新日給	<% = apDataTbl(P_CON_COL_DAILY_N, 0) %>
新基本単価	<% = apDataTbl(P_CON_COL_KIHONTANKA_N, 0) %>
新単価1	<% = apDataTbl(P_CON_COL_TANKA1_N, 0) %>
新単価2	<% = apDataTbl(P_CON_COL_TANKA2_N, 0) %>
新単価3	<% = apDataTbl(P_CON_COL_TANKA3_N, 0) %>
新単価4	<% = apDataTbl(P_CON_COL_TANKA4_N, 0) %>
新単価UP適用区分	<% = apDataTbl(P_CON_COL_UPKBN_N, 0) %>
交通費区分	<% = apDataTbl(P_CON_COL_KOUTSUHIKBN, 0) %>
交通費	<% = apDataTbl(P_CON_COL_KOUTSUHI, 0) %>
出勤区分0	<% = apDataTbl(P_CON_COL_SHUKKINKBN_SUN, 0) %>
出勤時間開始0	<% = apDataTbl(P_CON_COL_SHUKKIN_F_SUN, 0) %>
出勤時間終了0	<% = apDataTbl(P_CON_COL_SHUKKIN_T_SUN, 0) %>
出勤区分1	<% = apDataTbl(P_CON_COL_SHUKKINKBN_MON, 0) %>
出勤時間開始1	<% = apDataTbl(P_CON_COL_SHUKKIN_F_MON, 0) %>
出勤時間終了1	<% = apDataTbl(P_CON_COL_SHUKKIN_T_MON, 0) %>
出勤区分2	<% = apDataTbl(P_CON_COL_SHUKKINKBN_TUE, 0) %>
出勤時間開始2	<% = apDataTbl(P_CON_COL_SHUKKIN_F_TUE, 0) %>
出勤時間終了2	<% = apDataTbl(P_CON_COL_SHUKKIN_T_TUE, 0) %>
出勤区分3	<% = apDataTbl(P_CON_COL_SHUKKINKBN_WED, 0) %>
出勤時間開始3	<% = apDataTbl(P_CON_COL_SHUKKIN_F_WED, 0) %>
出勤時間終了3	<% = apDataTbl(P_CON_COL_SHUKKIN_T_WED, 0) %>
出勤区分4	<% = apDataTbl(P_CON_COL_SHUKKINKBN_THU, 0) %>
出勤時間開始4	<% = apDataTbl(P_CON_COL_SHUKKIN_F_THU, 0) %>
出勤時間終了4	<% = apDataTbl(P_CON_COL_SHUKKIN_T_THU, 0) %>
出勤区分5	<% = apDataTbl(P_CON_COL_SHUKKINKBN_FRI, 0) %>
出勤時間開始5	<% = apDataTbl(P_CON_COL_SHUKKIN_F_FRI, 0) %>
出勤時間終了5	<% = apDataTbl(P_CON_COL_SHUKKIN_T_FRI, 0) %>
出勤区分6	<% = apDataTbl(P_CON_COL_SHUKKINKBN_SAT, 0) %>
出勤時間開始6	<% = apDataTbl(P_CON_COL_SHUKKIN_F_SAT, 0) %>
出勤時間終了6	<% = apDataTbl(P_CON_COL_SHUKKIN_T_SAT, 0) %>
出勤区分7	<% = apDataTbl(P_CON_COL_SHUKKINKBN_SYU, 0) %>
出勤時間開始7	<% = apDataTbl(P_CON_COL_SHUKKIN_F_SYU, 0) %>
出勤時間終了7	<% = apDataTbl(P_CON_COL_SHUKKIN_T_SYU, 0) %>
基本開始時間0	<% = apDataTbl(P_CON_COL_BASE_F_SUN, 0) %>
基本終了時間0	<% = apDataTbl(P_CON_COL_BASE_T_SUN, 0) %>
基本勤務時間0	<% = apDataTbl(P_CON_COL_BASEKINMU_SUN, 0) %>
基本開始時間1	<% = apDataTbl(P_CON_COL_BASE_F_MON, 0) %>
基本終了時間1	<% = apDataTbl(P_CON_COL_BASE_T_MON, 0) %>
基本勤務時間1	<% = apDataTbl(P_CON_COL_BASEKINMU_MON, 0) %>
基本開始時間2	<% = apDataTbl(P_CON_COL_BASE_F_TUE, 0) %>
基本終了時間2	<% = apDataTbl(P_CON_COL_BASE_T_TUE, 0) %>
基本勤務時間2	<% = apDataTbl(P_CON_COL_BASEKINMU_TUE, 0) %>
基本開始時間3	<% = apDataTbl(P_CON_COL_BASE_F_WED, 0) %>
基本終了時間3	<% = apDataTbl(P_CON_COL_BASE_T_WED, 0) %>
基本勤務時間3	<% = apDataTbl(P_CON_COL_BASEKINMU_WED, 0) %>
基本開始時間4	<% = apDataTbl(P_CON_COL_BASE_F_THU, 0) %>
基本終了時間4	<% = apDataTbl(P_CON_COL_BASE_T_THU, 0) %>
基本勤務時間4	<% = apDataTbl(P_CON_COL_BASEKINMU_THU, 0) %>
基本開始時間5	<% = apDataTbl(P_CON_COL_BASE_F_FRI, 0) %>
基本終了時間5	<% = apDataTbl(P_CON_COL_BASE_T_FRI, 0) %>
基本勤務時間5	<% = apDataTbl(P_CON_COL_BASEKINMU_FRI, 0) %>
基本開始時間6	<% = apDataTbl(P_CON_COL_BASE_F_SAT, 0) %>
基本終了時間6	<% = apDataTbl(P_CON_COL_BASE_T_SAT, 0) %>
基本勤務時間6	<% = apDataTbl(P_CON_COL_BASEKINMU_SAT, 0) %>
基本開始時間7	<% = apDataTbl(P_CON_COL_BASE_F_SYU, 0) %>
基本終了時間7	<% = apDataTbl(P_CON_COL_BASE_T_SYU, 0) %>
基本勤務時間7	<% = apDataTbl(P_CON_COL_BASEKINMU_SYU, 0) %>
休憩開始時間0	<% = apDataTbl(P_CON_COL_REST_F_SUN, 0) %>
休憩終了時間0	<% = apDataTbl(P_CON_COL_REST_T_SUN, 0) %>
休憩開始時間1	<% = apDataTbl(P_CON_COL_REST_F_MON, 0) %>
休憩終了時間1	<% = apDataTbl(P_CON_COL_REST_T_MON, 0) %>
休憩開始時間2	<% = apDataTbl(P_CON_COL_REST_F_TUE, 0) %>
休憩終了時間2	<% = apDataTbl(P_CON_COL_REST_T_TUE, 0) %>
休憩開始時間3	<% = apDataTbl(P_CON_COL_REST_F_WED, 0) %>
休憩終了時間3	<% = apDataTbl(P_CON_COL_REST_T_WED, 0) %>
休憩開始時間4	<% = apDataTbl(P_CON_COL_REST_F_THU, 0) %>
休憩終了時間4	<% = apDataTbl(P_CON_COL_REST_T_THU, 0) %>
休憩開始時間5	<% = apDataTbl(P_CON_COL_REST_F_FRI, 0) %>
休憩終了時間5	<% = apDataTbl(P_CON_COL_REST_T_FRI, 0) %>
休憩開始時間6	<% = apDataTbl(P_CON_COL_REST_F_SAT, 0) %>
休憩終了時間6	<% = apDataTbl(P_CON_COL_REST_T_SAT, 0) %>
休憩開始時間7	<% = apDataTbl(P_CON_COL_REST_F_SYU, 0) %>
休憩終了時間7	<% = apDataTbl(P_CON_COL_REST_T_SYU, 0) %>
本部承認区分	<% = apDataTbl(P_CON_COL_SHONINKBN, 0) %>
管理区分	<% = apDataTbl(P_CON_COL_KANRIKUBUN, 0) %>
月給	<% = apDataTbl(P_CON_COL_GEKKYU, 0) %>
新月給	<% = apDataTbl(P_CON_COL_GEKKYU_N, 0) %>
備考	<% = apDataTbl(P_CON_COL_BIKO, 0) %>
管理区分2	<% = apDataTbl(P_CON_COL_KANRIKUBUN2, 0) %>
管理区分3	<% = apDataTbl(P_CON_COL_KANRIKUBUN3, 0) %>
評価	<% = apDataTbl(P_CON_COL_HYOKA, 0) %>
交通費上限	<% = apDataTbl(P_CON_COL_KOUTSUHI_LIMIT, 0) %>

研修者区分 <% = apDataTbl(P_CON_COL_KENSYUSYA_KUBUN, 0) %>
研修完了日 <% = apDataTbl(P_CON_COL_KENSYU_KANRYOBI, 0) %>
研修期間設定区分 <% = apDataTbl(P_CON_COL_KENSYU_KIKAN_SETTEI_KUBUN, 0) %>
研修期間区分 <% = apDataTbl(P_CON_COL_KENSYU_KIKAN_KUBUN, 0) %>
研修期間月日区分 <% = apDataTbl(P_CON_COL_KENSYU_KIKAN_GATUBI_KUBUN, 0) %>
研修期間 <% = apDataTbl(P_CON_COL_KENSYU_KIKAN, 0) %>

ｼﾌﾄﾊﾟﾀｰﾝCD0 <% = apDataTbl(P_CON_COL_SHIFT_PATTERN_CD_0,0) %>
ｼﾌﾄﾊﾟﾀｰﾝCD1 <% = apDataTbl(P_CON_COL_SHIFT_PATTERN_CD_1,0) %>
ｼﾌﾄﾊﾟﾀｰﾝCD2 <% = apDataTbl(P_CON_COL_SHIFT_PATTERN_CD_2,0) %>
ｼﾌﾄﾊﾟﾀｰﾝCD3 <% = apDataTbl(P_CON_COL_SHIFT_PATTERN_CD_3,0) %>
ｼﾌﾄﾊﾟﾀｰﾝCD4 <% = apDataTbl(P_CON_COL_SHIFT_PATTERN_CD_4,0) %>
ｼﾌﾄﾊﾟﾀｰﾝCD5 <% = apDataTbl(P_CON_COL_SHIFT_PATTERN_CD_5,0) %>
ｼﾌﾄﾊﾟﾀｰﾝCD6 <% = apDataTbl(P_CON_COL_SHIFT_PATTERN_CD_6,0) %>
ｼﾌﾄﾊﾟﾀｰﾝCD7 <% = apDataTbl(P_CON_COL_SHIFT_PATTERN_CD_7,0) %>

休憩開始時間0_2 <% = apDataTbl(P_CON_COL_REST_F_SUN_2,0) %>
休憩終了時間0_2 <% = apDataTbl(P_CON_COL_REST_T_SUN_2,0) %>
休憩開始時間0_3 <% = apDataTbl(P_CON_COL_REST_F_SUN_3,0) %>
休憩終了時間0_3 <% = apDataTbl(P_CON_COL_REST_T_SUN_3,0) %>
休憩開始時間1_2 <% = apDataTbl(P_CON_COL_REST_F_MON_2,0) %>
休憩終了時間1_2 <% = apDataTbl(P_CON_COL_REST_T_MON_2,0) %>
休憩開始時間1_3 <% = apDataTbl(P_CON_COL_REST_F_MON_3,0) %>
休憩終了時間1_3 <% = apDataTbl(P_CON_COL_REST_T_MON_3,0) %>
休憩開始時間2_2 <% = apDataTbl(P_CON_COL_REST_F_TUE_2,0) %>
休憩終了時間2_2 <% = apDataTbl(P_CON_COL_REST_T_TUE_2,0) %>
休憩開始時間2_3 <% = apDataTbl(P_CON_COL_REST_F_TUE_3,0) %>
休憩終了時間2_3 <% = apDataTbl(P_CON_COL_REST_T_TUE_3,0) %>
休憩開始時間3_2 <% = apDataTbl(P_CON_COL_REST_F_WED_2,0) %>
休憩終了時間3_2 <% = apDataTbl(P_CON_COL_REST_T_WED_2,0) %>
休憩開始時間3_3 <% = apDataTbl(P_CON_COL_REST_F_WED_3,0) %>
休憩終了時間3_3 <% = apDataTbl(P_CON_COL_REST_T_WED_3,0) %>
休憩開始時間4_2 <% = apDataTbl(P_CON_COL_REST_F_THU_2,0) %>
休憩終了時間4_2 <% = apDataTbl(P_CON_COL_REST_T_THU_2,0) %>
休憩開始時間4_3 <% = apDataTbl(P_CON_COL_REST_F_THU_3,0) %>
休憩終了時間4_3 <% = apDataTbl(P_CON_COL_REST_T_THU_3,0) %>
休憩開始時間5_2 <% = apDataTbl(P_CON_COL_REST_F_FRI_2,0) %>
休憩終了時間5_2 <% = apDataTbl(P_CON_COL_REST_T_FRI_2,0) %>
休憩開始時間5_3 <% = apDataTbl(P_CON_COL_REST_F_FRI_3,0) %>
休憩終了時間5_3 <% = apDataTbl(P_CON_COL_REST_T_FRI_3,0) %>
休憩開始時間6_2 <% = apDataTbl(P_CON_COL_REST_F_SAT_2,0) %>
休憩終了時間6_2 <% = apDataTbl(P_CON_COL_REST_T_SAT_2,0) %>
休憩開始時間6_3 <% = apDataTbl(P_CON_COL_REST_F_SAT_3,0) %>
休憩終了時間6_3 <% = apDataTbl(P_CON_COL_REST_T_SAT_3,0) %>
休憩開始時間7_2 <% = apDataTbl(P_CON_COL_REST_F_SYU_2,0) %>
休憩終了時間7_2 <% = apDataTbl(P_CON_COL_REST_T_SYU_2,0) %>
休憩開始時間7_3 <% = apDataTbl(P_CON_COL_REST_F_SYU_3,0) %>
休憩終了時間7_3 <% = apDataTbl(P_CON_COL_REST_T_SYU_3,0) %>

労働時間警告管理設定CD <% = apDataTbl(P_CON_COL_WORK_KEIKOKU_KBN_CD,0) %>
人件費警告金額_万円 <% = apDataTbl(P_CON_COL_JINKENHI_KEIKOKU_MAN,0)  %>
パスポート有効期間開始 <% = apDataTbl(P_CON_COL_PASSPORT_KIGEN_F,0) %>
パスポート有効期間終了 <% = apDataTbl(P_CON_COL_PASSPORT_KIGEN_T,0) %>
ビザ有効期間開始 <% = apDataTbl(P_CON_COL_VISA_KIGEN_F,0) %>
ビザ有効期間終了 <% = apDataTbl(P_CON_COL_VISA_KIGEN_T,0) %>
在留有効期間開始 <% = apDataTbl(P_CON_COL_ZAIRYU_KIGEN_F,0) %>
在留有効期間終了 <% = apDataTbl(P_CON_COL_ZAIRYU_KIGEN_T,0) %>
	

-->
<%	End If %>

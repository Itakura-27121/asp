<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : tmf310RecipeLayer.asp
'*  機能概要    : 「レシピ設定レイヤ」
'*  備考        : 
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.1.11 廃棄率を金額に加味するための処理を追加 by 吉村
'************************************************************************

'ファイル説明
'　================================================================
'　|●tmf310RecipeLayer.asp
'　|　説明用ファイル(処理なし)
'　|
'　|●tmf310RecipeLayer.css
'　|　レシピ設定レイヤ共通CSS
'　|
'　|
'　|●tmf310RecipeLayer_ajax.asp
'　|●tmf310RecipeLayer_ajax_html.asp
'　|●tmf310RecipeLayer_ajax_js.asp
'　|　レシピ設定レイヤ用asp（検索・表示ajax処理・HTML・JavaScript関数定義）
'　|
'　|
'　|●tmf310RecipeLayer_shokuzai_pop.asp
'　|●tmf310RecipeLayer_shokuzai_pop_html.asp
'　|●tmf310RecipeLayer_shokuzai_pop_js.asp
'　|　食材検索ポップアップウィンドウ（画面表示・HTML・JavaScript関数定義）
'　|
'　|
'　|●tmf310RecipeLayer_shokuzai_search_ajax.asp
'　|●tmf310RecipeLayer_shokuzai_search_ajax_html.asp
'　|●tmf310RecipeLayer_shokuzai_search_ajax_js.asp
'　|　食材検索の検索後画面（検索処理ajax処理・HTML・JavaScript関数定義）
'　|
'　|
'　|●tmf310RecipeLayer_write_const.asp
'　|●tmf310RecipeLayer_write_common_js.asp
'　|　レシピ設定レイヤ共通系（定数宣言・JavaScript関数定義）
'　|
'　|●tmf310RecipeLayer_write_html.asp
'　|　レシピ設定レイヤの表示場所を書き込む処理
'　|
'　================================================================
%>

<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 25.09.05 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「棚卸入力」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.8.11  タイムアウトエラーにローカル一時テーブルの利用で対応 by 吉村
'*              :              検索実行にてタイムアウトになる不具合対応 by 高木
'*              :              発注分類登録がない食材で棚卸実施日に実棚があるのみの場合に画面に表示されないバグを修正 by 高木
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応・取扱終了分表示対応 by 吉村
'*              : Rev 15.11.5  G_生産入庫F登録・更新時SQL修正 by 末永
'*              : Rev 15.11.30 検索実行にてタイムアウトになる不具合対応(kensakuLoad_meisai.asp afInsertWork_UpdateAmounts_InsertShokuzai_MeisaiSearch) by tamura
'*              : Rev 15.12.3  検索実行にてタイムアウトになる不具合対応(検索実行時 G_振替Fにインデックスを指定) by tamura
'*              : Rev 16.2.3   操作監視履歴作成処理を追加 by 田坂
'*              : Rev 16.2.3   更新時トランザクション範囲の見直し、タイムアウトエラー対応でSQLの分割を実施 by 吉村
'*              : Rev 16.2.8   タイムアウトエラー対応でインデックス指定、WITH(NOLOCK)、tempテーブル使用追加、ワーク事前削除コメントアウト化対応 (kensakuLoad_meisai.asp)
'*              :              W/E判断部バグ修正(default_vbsfunction.asp),単価/本部単価有効桁数(3⇒2)バグ修正(kensakuAjax_update.asp) by tamura
'*              :              半製品の抽出条件を修正 by 鈴木
'*              : Rev 16.2.8   タイムアウトエラー対応で最初のINSERTに一時テーブル利用 by 吉村
'*              : Rev 16.2.29  棚卸後振替入庫数量に正しく値が入らないバグ対応 by tamura
'*              :              大分類/中分類順指定時の表示順修正 by 土井
'*              : Rev 16.3.9   在庫取扱中かどうかの判断の不具合修正（取扱終了日は取扱中に含む） 
'*                             部門セレクトから値が渡ってこなかった場合の対策    by 森川
'*              : Rev 16.3.28  大分類、中分類ヘッダ表示対応 by 末永
'*              : Rev 16.4.19  棚卸カレンダの仕様変更対応 by 土井
'*              : Rev 16.4.26  No.16_009 棚卸入力検索条件(半製品）追加 『検索条件「半製品区分の「半製品のみ」非活性条件を追加』by 江崎
'*              : Rev 16.6.3   No.16_007 ホンダ開発  by 末永
'*              : Rev 16.8.9   No.16_017 棚卸入力ユーザレスポンス対応 by 末永
'*              : Rev 16.10.3  DBタイムアウト対応 by 末永
'*              : Rev 17.1.11  棚卸カレンダーの初期値選択で未来日を選択しないよう修正 by 末永
'*              : Rev.17.3.3   検索実行時タイムアウトエラー対応 by 末永
'*              : Rev.17.10.12 No.16_070 【その他】サーバ負荷とエラー対策(s-9) by 吉村
'*              :              W/E判断部バグ修正(default_vbsfunction.asp) by tamura
'*              : Rev.17.12.4  No.17_078 食材検索クエリの参照先テーブル変更 by 矢俣
'*              : Rev 18.9.19  No.18_048  【ウオクニ様対応含】棚卸入力画面の発注分類表示制御(s-880) 新規作成 by 藤本
'*              : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'*              : Rev 19.4.17  【保守対応】他ユーザ検索実行時のアラート非表示対応(help-3927) by 末永
'*              : Rev 19.7.9   No.19_011 棚卸入力Ｗボタン仕様の件(s-932) 
'*              :              No.19_014 棚棚卸入力Ｗボタン「部門＝未設定」時の仕様の件(s-963) by tamura
'*              : Rev 19.8.5   検索実行時の件数取得不具合修正(help-4016) by 末永
'*              : Rev 19.9.10 No.19_018  月末棚卸を行う際の未来日チェックに関する改修の件(s-958) by 田中(瑞)
'*              : Rev 19.11.19 No.19_035  ios12,android9対応(s-978) by 川浪
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 20.3.10  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'*              : Rev 21.12.16 【保守対応】No.315 棚卸入力タイムアウト対応（help-7219） by tamura
'*              : Rev 22.2.18  No.240 棚卸入力における半製品の評価単価自動更新（s-1100） by 鈴木
'*              : Rev 22.3.24  No.318 レスポンス向上対応（s-1144） by tamura
'*              : Rev 22.6.7   V2A9-390 棚卸入力画面 金額が開くたびに変わる(help-7937) by 鈴木
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by中間
'*              : Rev 23.2.8   V2A9-398 棚卸関連機能の改修（先行着手分) by 村山
'*              : Rev 23.2.20   V2A9-104 食材マスタ自動削除プログラム構築 削除予定食材を非表示とする by 川上
'*              : Rev 23.4.06  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 23.4.06  V2A9-419 iOS16・Android12対応（s-1161）ランクAB_No.6 by 川上
'*              : Rev 23.8.07  V2A9-482 棚卸関連機能の改修（s-1172）※２次着手分 by 山下
'*              : Rev 23.8.18  V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'*              : Rev 25.9.5  V2A9-1105 スマートフォン・タブレット端末のAndroid14対応（s-1366） by川﨑
'************************************************************************
%>
<!--#INCLUDE FILE="../tgf200/include_default.asp"-->
<%
SESSION("PROCID") = "tgf200"
If apblnConst_DebugMode Then
    apstrLogName = SESSION("PROCID") & "_DebugMode"
Else
    apstrLogName = SESSION("PROCID")
End If
apintFcMode = G_CON_FC_MODE_NORMAL


Call asInitialize_Default()


'ファイル説明（画面依存）
'　================================================================
'　|
'　|●kensaku_***.asp
'　|　検索画面の処理
'　|
'　|●kensakuLoad_meisai.asp
'　|　明細検索処理時のajax処理
'　|
'　|●kensakuAjax_getTanaoroshiDateList.asp
'　|　[M_在庫ｺﾝﾄﾛｰﾙ]情報及び棚卸カレンダー情報取得のajax処理
'　|
'　|●kensakuAjax_update.asp
'　|　明細更新処理時のajax処理
'　|
'　|●objZaikoCtl.asp
'　|　[M_在庫ｺﾝﾄﾛｰﾙ]の情報格納用クラスの定義asp
'　|
'　================================================================
'
'
'ファイル説明（画面非依存＋デバイス依存追加）
'　================================================================
'　|
'　|●default.asp
'　|　初期呼び出しファイル
'　|
'　|●default.css
'　|●default.css_smartp.css
'　|●default.css_tablet.css
'　|　プログラム固有CSSファイル（PC版/スマートフォン版/タブレット版）
'　|
'　|●default.js
'　|●default.js_smartp.js
'　|●default.js_tablet.js
'　|　プログラム固有JSファイル（PC版/スマートフォン版/タブレット版）
'　|
'　|●default_const.asp
'　|　定数定義ファイル
'　|
'　|●default_dim.asp
'　|　変数定義ファイル
'　|
'　|●default_dispatchDevice.asp
'　|　デバイス振り分け処理ASP
'　|
'　|●default_dispatcher.asp
'　|　振り分け処理ASP
'　|
'　|●default_framework_pc.asp
'　|●default_framework_smartp.asp
'　|●default_framework_tablet.asp
'　|　フレームワーク処理ASP。（PC版/スマートフォン版/タブレット版）
'　|
'　|●default_vbsfunction.asp
'　|　VBScript関数定義ファイル
'　|
'　|●include_ajax.asp
'　|　ajax呼び出し受付asp用の一括INCLUDEファイル
'　|
'　|●include_default.asp
'　|　default.aspのための一括INCLUDEファイル
'　|
'　================================================================
%>

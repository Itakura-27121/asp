<%
'************************************************************************
'*  モジュール名    : include.asp
'*  機能概要        : 特殊セレクトボックス共通関数の一括INCLUDE
'*                  : 必要なincludeﾌｧｲﾙを一括で読み込む
'*  備考            : ../selectbox_param/include.asp から呼び出される。
'*                  : selectbox_paramやselectbox_shiiresakiとはオプションが
'*                  : 大きく異なるセレクトボックス・検索レイヤーについて、
'*                  : ここで作成すること
'*                  : ★★★！！使用特性は作成者・変更者の責任で記載すること！！★★★
'*  更新履歴        : Rev 13.12.26 新規作成 by 吉村
'************************************************************************
%>

<%
'* ■仕入先セレクトボックス・検索レイヤー
'* 使用特性：
'* 　・配送部門を含む
'* 　・発注入力で使用
%>
<!--#INCLUDE FILE="../selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Select.asp"-->			<%' セレクトボックス用関数 %>
<!--#INCLUDE FILE="../selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Select_js.asp"-->		<%' セレクトボックス用JavaScript %>
<!--#INCLUDE FILE="../selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Search.asp"-->			<%' 検索レイヤー用HTML %>
<!--#INCLUDE FILE="../selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Search_js.asp"-->		<%' 検索レイヤー用JavaScript %>

<%
'* ■配送パターンセレクトボックス
'* 使用特性：
'* 　・発注入力で使用
'* 　・？？？？？？？？？？
%>
<!--#INCLUDE FILE="../selectbox_special/haisou_pattern_thf020/HaisouPatternSelect.asp"-->			<%' セレクトボックス用関数 %>
<!--#INCLUDE FILE="../selectbox_special/haisou_pattern_thf020/HaisouPatternSelect_js.asp"-->		<%' セレクトボックス用JavaScript %>


<%
'* ■店舗セレクトボックス・検索レイヤー
'* 使用特性：
'* 　・発注分類マスタの部門別表示制御設定で使用
'* 　・指定した業態CDで表示する店舗を絞り込む
%>
<!--#INCLUDE FILE="../selectbox_special/tenpo_tmf410/Tenpo_tmf410_Select.asp"-->					<%' セレクトボックス用関数 %>
<!--#INCLUDE FILE="../selectbox_special/tenpo_tmf410/Tenpo_tmf410_Select_js.asp"-->					<%' セレクトボックス用JavaScript %>
<!--#INCLUDE FILE="../selectbox_special/tenpo_tmf410/Tenpo_tmf410_Search.asp"-->					<%' 検索レイヤー用HTML %>
<!--#INCLUDE FILE="../selectbox_special/tenpo_tmf410/Tenpo_tmf410_Search_js.asp"-->					<%' 検索レイヤー用JavaScript %>


<%
'* 発注分類セレクトボックス
'* 使用特性：
'* 　・企業ログイン
'* 　・業態発注分類、店舗発注分類を一緒に表示
'* 　・店舗・業態と連動する
'* 　・店舗がマルチセレクトになる
'* 　・店舗が選択無しでも発注分類を表示 
'* 　・TMF740オーダーブックダウンロードで使用
%>
<!--#INCLUDE FILE="../selectbox_special/hacchu_bunrui_tmf740/HacchuBunrui_tmf740_Select.asp"-->			<%' セレクトボックス用関数 %>
<!--#INCLUDE FILE="../selectbox_special/hacchu_bunrui_tmf740/HacchuBunrui_tmf740_Select_js.asp"-->		<%' セレクトボックス用JavaScript %>


<%
'* ■？？？？？セレクトボックス・検索レイヤー
'* 使用特性：
'* 　・？？？？？？？？？？
'* 　・？？？？？？？？？？
%>




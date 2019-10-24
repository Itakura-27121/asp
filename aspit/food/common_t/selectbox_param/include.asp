<%
'************************************************************************
'*  モジュール名    : include.asp
'*  機能概要        : セレクトボックス共通関数の一括INCLUDE（パラメータクエリ対応版）
'*                  : 必要なincludeﾌｧｲﾙを一括で読み込む
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 13.9.25  仕入先ログイン用追加 by 吉村
'*                  : Rev 13.11.22 発注関連発注分類ｾﾚｸﾄﾎﾞｯｸｽ追加 by 安田
'************************************************************************
%>

<%'■共通関数定義 %>
<!--#INCLUDE FILE="common.asp"-->
<!--#INCLUDE FILE="common_js.asp"-->

<%'■セレクトボックス用 %>
<!--#INCLUDE FILE="kigyo/KigyoSelect.asp"-->											<%' 企業 %>
<!--#INCLUDE FILE="kigyo/KigyoSelect_js.asp"-->											<%' 企業(JavaScript) %>
<!--#INCLUDE FILE="chiku/ChikuSelect.asp"-->											<%' 地区 %>
<!--#INCLUDE FILE="chiku/ChikuSelect_js.asp"-->											<%' 地区(JavaScript) %>
<!--#INCLUDE FILE="gyotai/GyotaiSelect.asp"-->											<%' 業態 %>
<!--#INCLUDE FILE="gyotai/GyotaiSelect_js.asp"-->										<%' 業態(JavaScript) %>
<!--#INCLUDE FILE="tenpo/TenpoSelect.asp"-->											<%' 店舗 %>
<!--#INCLUDE FILE="tenpo/TenpoSelect_js.asp"-->											<%' 店舗(JavaScript) %>
<!--#INCLUDE FILE="bumon/BumonSelect.asp"-->											<%' 部門 %>
<!--#INCLUDE FILE="bumon/BumonSelect_js.asp"-->											<%' 部門(JavaScript) %>
<!--#INCLUDE FILE="shiiresaki/ShiiresakiSelect.asp"-->									<%' 仕入先 %>
<!--#INCLUDE FILE="shiiresaki/ShiiresakiSelect_js.asp"-->								<%' 仕入先(JavaScript) %>
<!--#INCLUDE FILE="eigyosho/EigyoshoSelect.asp"-->										<%' 営業所 %>
<!--#INCLUDE FILE="eigyosho/EigyoshoSelect_js.asp"-->									<%' 営業所(JavaScript) %>
<!--#INCLUDE FILE="shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect.asp"-->		<%' 仕入先配送パターン %>
<!--#INCLUDE FILE="shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect_js.asp"-->	<%' 仕入先配送パターン(JavaScript) %>
<!--#INCLUDE FILE="menu_group/MenuGroupSelect.asp"-->									<%' メニューグループ %>
<!--#INCLUDE FILE="menu_group/MenuGroupSelect_js.asp"-->								<%' メニューグループ(JavaScript) %>
<!--#INCLUDE FILE="menu_bumon/MenuBumonSelect.asp"-->									<%' メニュー部門 %>
<!--#INCLUDE FILE="menu_bumon/MenuBumonSelect_js.asp"-->								<%' メニュー部門(JavaScript) %>
<!--#INCLUDE FILE="menu_bunrui/MenuBunruiSelect.asp"-->									<%' メニュー分類１・２ %>
<!--#INCLUDE FILE="menu_bunrui/MenuBunruiSelect_js.asp"-->								<%' メニュー分類１・２(JavaScript) %>
<!--#INCLUDE FILE="hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect.asp"-->				<%' 業態発注分類 %>
<!--#INCLUDE FILE="hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect_js.asp"-->				<%' 業態発注分類(JavaScript) %>
<!--#INCLUDE FILE="hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect.asp"-->					<%' 店舗発注分類 %>
<!--#INCLUDE FILE="hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect_js.asp"-->				<%' 店舗発注分類(JavaScript) %>
<!--#INCLUDE FILE="hacchu_bunrui_hacchu/HacchuBunruiHacchu.asp"-->						<%' 発注関連発注分類 %>
<!--#INCLUDE FILE="hacchu_bunrui_hacchu/HacchuBunruiHacchu_js.asp"-->					<%' 発注関連発注分類(JavaScript) %>
<!--#INCLUDE FILE="shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->					<%' 食材大分類 %>
<!--#INCLUDE FILE="shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->				<%' 食材大分類(JavaScript) %>
<!--#INCLUDE FILE="shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect.asp"-->					<%' 食材中分類 %>
<!--#INCLUDE FILE="shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->				<%' 食材中分類(JavaScript) %>
<!--#INCLUDE FILE="kamoku/KamokuSelect.asp"-->											<%' 科目 %>
<!--#INCLUDE FILE="kamoku/KamokuSelect_js.asp"-->										<%' 科目(JavaScript) %>

<%'■検索レイヤー用 ※二番目のレイヤーは引数対応 %>
<!--#INCLUDE FILE="tenpo/TenpoSearch.asp"-->											<%' 店舗 %>
<!--#INCLUDE FILE="tenpo/TenpoSearch_js.asp"-->											<%' 店舗(JavaScript) %>
<!--#INCLUDE FILE="shiiresaki/ShiiresakiSearch.asp"-->									<%' 仕入先 %>
<!--#INCLUDE FILE="shiiresaki/ShiiresakiSearch_js.asp"-->								<%' 仕入先(JavaScript) %>
<!--#INCLUDE FILE="eigyosho/EigyoshoSearch.asp"-->										<%' 営業所 %>
<!--#INCLUDE FILE="eigyosho/EigyoshoSearch_js.asp"-->									<%' 営業所(JavaScript) %>



<%'■共通関数定義（仕入先ログイン用） %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/common.asp"-->

<%'■セレクトボックス用（仕入先ログイン用） %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/eigyosho/EigyoshoSelect.asp"-->										<%' 営業所 %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/eigyosho/EigyoshoSelect_js.asp"-->									<%' 営業所(JavaScript) %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->											<%' 企業 %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->											<%' 企業(JavaScript) %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/gyotai/GyotaiSelect.asp"-->											<%' 業態 %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/gyotai/GyotaiSelect_js.asp"-->										<%' 業態(JavaScript) %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->											<%' 店舗 %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->											<%' 店舗(JavaScript) %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/bumon/BumonSelect.asp"-->											<%' 部門 %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/bumon/BumonSelect_js.asp"-->											<%' 部門(JavaScript) %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect.asp"-->		<%' 仕入先配送パターン %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect_js.asp"-->	<%' 仕入先配送パターン(JavaScript) %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect.asp"-->				<%' 業態発注分類 %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect_js.asp"-->				<%' 業態発注分類(JavaScript) %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect.asp"-->					<%' 店舗発注分類 %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect_js.asp"-->				<%' 店舗発注分類(JavaScript) %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->					<%' 食材大分類 %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->				<%' 食材大分類(JavaScript) %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect.asp"-->					<%' 食材中分類 %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->				<%' 食材中分類(JavaScript) %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/kamoku/KamokuSelect.asp"-->											<%' 科目 %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/kamoku/KamokuSelect_js.asp"-->										<%' 科目(JavaScript) %>

<%'■検索レイヤー用（仕入先ログイン用） ※二番目のレイヤーは引数対応 %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/eigyosho/EigyoshoSearch.asp"-->										<%' 営業所 %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/eigyosho/EigyoshoSearch_js.asp"-->									<%' 営業所(JavaScript) %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->											<%' 企業 %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->											<%' 企業(JavaScript) %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->											<%' 店舗 %>
<!--#INCLUDE FILE="../selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->											<%' 店舗(JavaScript) %>



<%'■特殊条件のセレクトボックス・検索レイヤー用（特殊条件用） ※上記の共通セレクトとは大きく条件が異なる場合に作成 %>
<!--#INCLUDE FILE="../selectbox_special/include.asp"-->




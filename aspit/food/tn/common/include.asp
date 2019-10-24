<%
'************************************************************************
'*  モジュール名    : include.asp
'*  機能概要        : セレクトボックス共通関数の一括INCLUDE（仕入先発注用）
'*                  : 必要なincludeﾌｧｲﾙを一括で読み込む
'*  備考            : 
'*  更新履歴        : Rev 14.1.31  No.12_012 国分(受発注) 新規作成 by 吉村
'*                  : Rev 14.2.20  発注先仕入先テキスト検索・検索レイヤー追加 by 吉村
'*                  : Rev 14.4.22  仕入先発注食材検索レイヤー追加 by 森川
'************************************************************************
%>

<%
'* ■業者大分類セレクトボックス
%>
<!--#INCLUDE FILE="../common/gyosha_dai_bunrui/GyoshaDaiBunruiSelect.asp"-->			<%' セレクトボックス用関数 %>
<!--#INCLUDE FILE="../common/gyosha_dai_bunrui/GyoshaDaiBunruiSelect_js.asp"-->			<%' セレクトボックス用JavaScript %>
<%
'* ■業者中分類セレクトボックス
%>
<!--#INCLUDE FILE="../common/gyosha_chu_bunrui/GyoshaChuBunruiSelect.asp"-->			<%' セレクトボックス用関数 %>
<!--#INCLUDE FILE="../common/gyosha_chu_bunrui/GyoshaChuBunruiSelect_js.asp"-->			<%' セレクトボックス用JavaScript %>
<%
'* ■業者小分類セレクトボックス
%>
<!--#INCLUDE FILE="../common/gyosha_sho_bunrui/GyoshaShoBunruiSelect.asp"-->			<%' セレクトボックス用関数 %>
<!--#INCLUDE FILE="../common/gyosha_sho_bunrui/GyoshaShoBunruiSelect_js.asp"-->			<%' セレクトボックス用JavaScript %>

<%
'* ■発注元仕入先セレクトボックス・テキスト検索・検索レイヤー
'*  （セレクトボックスに依存したテキスト検索）
%>
<!--#INCLUDE FILE="../common/hacchu_moto_shiiresaki/HacchuMotoShiiresakiSelect.asp"-->			<%' セレクトボックス用関数 %>
<!--#INCLUDE FILE="../common/hacchu_moto_shiiresaki/HacchuMotoShiiresakiSelect_js.asp"-->		<%' セレクトボックス用JavaScript %>
<!--#INCLUDE FILE="../common/hacchu_moto_shiiresaki/HacchuMotoShiiresakiSearch.asp"-->			<%' 検索レイヤー用HTML %>
<!--#INCLUDE FILE="../common/hacchu_moto_shiiresaki/HacchuMotoShiiresakiSearch_js.asp"-->		<%' 検索レイヤー用JavaScript %>

<%
'* ■発注元仕入先営業所セレクトボックス
%>
<!--#INCLUDE FILE="../common/hacchu_moto_shiiresaki_eigyosho/HacchuMotoShiiresakiEigyoshoSelect.asp"-->			<%' セレクトボックス用関数 %>
<!--#INCLUDE FILE="../common/hacchu_moto_shiiresaki_eigyosho/HacchuMotoShiiresakiEigyoshoSelect_js.asp"-->		<%' セレクトボックス用JavaScript %>

<%
'* ■発注先仕入先テキスト検索・セレクトボックス・検索レイヤー
'*  （テキスト検索結果に連動するセレクトボックス）
%>
<!--#INCLUDE FILE="../common/hacchu_saki_shiiresaki/HacchuSakiShiiresakiText_js.asp"-->			<%' テキスト検索用JavaScript %>
<!--#INCLUDE FILE="../common/hacchu_saki_shiiresaki/HacchuSakiShiiresakiSearch.asp"-->			<%' 検索レイヤー用HTML %>
<!--#INCLUDE FILE="../common/hacchu_saki_shiiresaki/HacchuSakiShiiresakiSearch_js.asp"-->		<%' 検索レイヤー用JavaScript %>

<%
'* ■仕入先発注企業セレクトボックス・テキスト検索・検索レイヤー
'*  （セレクトボックスに依存したテキスト検索）
%>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_kigyo/ShiiresakiHacchuKigyoSelect.asp"-->		<%' セレクトボックス用関数 %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_kigyo/ShiiresakiHacchuKigyoSelect_js.asp"-->		<%' セレクトボックス用JavaScript %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_kigyo/ShiiresakiHacchuKigyoSearch.asp"-->		<%' 検索レイヤー用HTML %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_kigyo/ShiiresakiHacchuKigyoSearch_js.asp"-->		<%' 検索レイヤー用JavaScript %>

<%
'* ■仕入先発注店舗セレクトボックス・テキスト検索・検索レイヤー
'*  （セレクトボックスに依存したテキスト検索）
%>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_tenpo/ShiiresakiHacchuTenpoSelect.asp"-->		<%' セレクトボックス用関数 %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_tenpo/ShiiresakiHacchuTenpoSelect_js.asp"-->		<%' セレクトボックス用JavaScript %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_tenpo/ShiiresakiHacchuTenpoSearch.asp"-->		<%' 検索レイヤー用HTML %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_tenpo/ShiiresakiHacchuTenpoSearch_js.asp"-->		<%' 検索レイヤー用JavaScript %>

<%
'* ■仕入先発注食材テキスト検索・検索レイヤー
'*  （テキスト検索結果に連動するラベル）
%>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_shokuzai/ShiiresakiHacchuShokuzaiText_js.asp"-->		<%' テキスト検索用JavaScript %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_shokuzai/ShiiresakiHacchuShokuzaiSearch.asp"-->		<%' 検索レイヤー用HTML %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_shokuzai/ShiiresakiHacchuShokuzaiSearch_js.asp"-->	<%' 検索レイヤー用JavaScript %>

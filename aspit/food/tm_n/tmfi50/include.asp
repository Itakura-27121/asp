<%
'************************************************************************
'*  モジュール名　: INCLUDE一括呼び出しファイル
'*  機能概要　　　: 食材管理設定マスタにて必要なincludeﾌｧｲﾙを一括で読み込む
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 12.11.7 新規作成 by 井上
'************************************************************************
%>

<!--#INCLUDE FILE="shiiresaki/ShiiresakiSelect_js.asp"-->	<%' 仕入先セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="shiiresaki/ShiiresakiSearch.asp"-->		<%' 仕入先検索レイヤー%>
<!--#INCLUDE FILE="shiiresaki/ShiiresakiSearch_js.asp"-->	<%' 仕入先検索レイヤー(JavaScript)%>

<!--#INCLUDE FILE="gyotai_copysaki/GyotaiCopySakiSelect_js.asp"-->	    <%' 業態セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="tenpo_copymoto/TenpoCopyMotoSecondSearch.asp"-->	    <%' 店舗検索(複写元)レイヤー%>
<!--#INCLUDE FILE="tenpo_copymoto/TenpoCopyMotoSecondSearch_js.asp"-->	<%' 店舗検索(複写元)レイヤー(JavaScript)%>
<!--#INCLUDE FILE="tenpo_copysaki/TenpoCopySakiSecondSelect_js.asp"-->	<%' 店舗セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="tenpo_copysaki/TenpoCopySakiSecondSearch.asp"-->	    <%' 店舗検索(複写先)レイヤー%>
<!--#INCLUDE FILE="tenpo_copysaki/TenpoCopySakiSecondSearch_js.asp"-->	<%' 店舗検索(複写先)レイヤー(JavaScript)%>

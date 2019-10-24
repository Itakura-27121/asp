<%
'************************************************************************
'*  モジュール名	: セレクトボックス共通関数の一括INCLUDE
'*  機能概要		: 必要なincludeﾌｧｲﾙを一括で読み込む
'*  備考			: 
'*  更新履歴		: Rev 11.6.20 新規作成 by 鈴木
'*					: Rev 11.11.16 CK在庫用項目追加（企業、仕入先） by 高木
'*					: Rev 11.11.16 仕入先ﾛｸﾞｲﾝ用項目追加（企業） by 神田
'*					: Rev 11.12.5  管理区分用項目追加 by 吉村
'*					: Rev 12.1.5   従業員用項目追加 by 吉村
'*					: Rev 12.3.12  部署(企業識別なし版)用項目追加
'*					:              管理区分(企業識別なし版)用項目追加
'*					:              従業員検索(企業識別なし版)用項目追加 by 吉村
'*					: Rev 12.12.19 小口現金科目用項目追加 by 吉村
'*					: Rev 13.3.19  条件付き企業/店舗項目追加 by tamura
'************************************************************************
%>

<!--#INCLUDE FILE="common.asp"-->								<%' 共通%>
<!--#INCLUDE FILE="kigyo/KigyoSelect.asp"-->					<%' 企業セレクトボックス%>
<!--#INCLUDE FILE="kigyo/KigyoSelect_js.asp"-->					<%' 企業セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="tenpo/TenpoSelect.asp"-->					<%' 店舗セレクトボックス%>
<!--#INCLUDE FILE="tenpo/TenpoSelect_js.asp"-->					<%' 店舗セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="tenpo/TenpoSearch.asp"-->					<%' 店舗検索レイヤー%>
<!--#INCLUDE FILE="tenpo/TenpoSearch_js.asp"-->					<%' 店舗検索レイヤー(JavaScript)%>
<!--#INCLUDE FILE="tenpo_portal/TenpoPortalSelect.asp"-->		<%' Portal店舗セレクトボックス%>
<!--#INCLUDE FILE="tenpo_portal/TenpoPortalSelect_js.asp"-->	<%' Portal店舗セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="tenpo_portal/TenpoPortalSearch.asp"-->		<%' Portal店舗検索レイヤー%>
<!--#INCLUDE FILE="tenpo_portal/TenpoPortalSearch_js.asp"-->	<%' Portal店舗検索レイヤー(JavaScript)%>
<!--#INCLUDE FILE="tenpo_second/TenpoSecondSearch.asp"-->		<%' 二重目店舗検索レイヤー%>
<!--#INCLUDE FILE="tenpo_second/TenpoSecondSearch_js.asp"-->	<%' 二重目店舗検索レイヤー(JavaScript)%>
<!--#INCLUDE FILE="bumon/BumonSelect.asp"-->					<%' 部門セレクトボックス%>
<!--#INCLUDE FILE="bumon/BumonSelect_js.asp"-->					<%' 部門セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="hacchubunrui/HacchuBunruiSelect.asp"-->		<%' 発注分類セレクトボックス%>
<!--#INCLUDE FILE="hacchubunrui/HacchuBunruiSelect_js.asp"-->	<%' 発注分類セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="daibunrui/DaiBunruiSelect.asp"-->			<%' 大分類セレクトボックス%>
<!--#INCLUDE FILE="daibunrui/DaiBunruiSelect_js.asp"-->			<%' 大分類セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="chubunrui/ChuBunruiSelect.asp"-->			<%' 中分類セレクトボックス%>
<!--#INCLUDE FILE="chubunrui/ChuBunruiSelect_js.asp"-->			<%' 中分類セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="busho/BushoSelect.asp"-->					<%' 部署セレクトボックス%>
<!--#INCLUDE FILE="busho/BushoSelect_js.asp"-->					<%' 部署セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="busho2/Busho2Select.asp"-->					<%' 部署(企業識別なし版)セレクトボックス%>
<!--#INCLUDE FILE="busho2/Busho2Select_js.asp"-->				<%' 部署(企業識別なし版)セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="chiku/ChikuSelect.asp"-->					<%' 地区セレクトボックス%>
<!--#INCLUDE FILE="chiku/ChikuSelect_js.asp"-->					<%' 地区セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="gyotai/GyotaiSelect.asp"-->					<%' 業態セレクトボックス%>
<!--#INCLUDE FILE="gyotai/GyotaiSelect_js.asp"-->				<%' 業態セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="menugroup/MenuGroupSelect.asp"-->			<%' ﾒﾆｭｰｸﾞﾙｰﾌﾟセレクトボックス%>
<!--#INCLUDE FILE="menugroup/MenuGroupSelect_js.asp"-->			<%' ﾒﾆｭｰｸﾞﾙｰﾌﾟセレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="menubumon/MenuBumonSelect.asp"-->			<%' ﾒﾆｭｰ部門セレクトボックス%>
<!--#INCLUDE FILE="menubumon/MenuBumonSelect_js.asp"-->			<%' ﾒﾆｭｰ部門セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="timezone/TimezoneSelect.asp"-->				<%' 時間帯名称セレクトボックス%>
<!--#INCLUDE FILE="timezone/TimezoneSelect_js.asp"-->			<%' 時間帯名称セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="kanrikubun/KanriKubunSelect.asp"-->			<%' 管理区分セレクトボックス%>
<!--#INCLUDE FILE="kanrikubun/KanriKubunSelect_js.asp"-->		<%' 管理区分セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="kanrikubun2/KanriKubun2Select.asp"-->		<%' 管理区分(企業識別なし版)セレクトボックス%>
<!--#INCLUDE FILE="kanrikubun2/KanriKubun2Select_js.asp"-->		<%' 管理区分(企業識別なし版)セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="jyugyoin/JyugyoinSearch.asp"-->				<%' 従業員検索レイヤー%>
<!--#INCLUDE FILE="jyugyoin/JyugyoinSearch_js.asp"-->			<%' 従業員検索レイヤー(JavaScript)%>
<!--#INCLUDE FILE="jyugyoin2/Jyugyoin2Search.asp"-->			<%' 従業員検索(企業識別なし版)レイヤー%>
<!--#INCLUDE FILE="jyugyoin2/Jyugyoin2Search_js.asp"-->			<%' 従業員検索(企業識別なし版)レイヤー(JavaScript)%>
<!--#INCLUDE FILE="koguchi_genkin_kamoku/KoguchiGenkinKamokuSelect.asp"-->		<%' 小口現金科目セレクトボックス				%>
<!--#INCLUDE FILE="koguchi_genkin_kamoku/KoguchiGenkinKamokuSelect_js.asp"-->	<%' 小口現金科目セレクトボックス(JavaScript)	%>
<!--#INCLUDE FILE="existskigyo/ExistsKigyoSearch.asp"-->		<%' 条件付き企業セレクトボックス				%>
<!--#INCLUDE FILE="existskigyo/ExistsKigyoSearch_js.asp"-->		<%' 条件付き企業セレクトボックス(JavaScript)	%>
<!--#INCLUDE FILE="existskigyo/ExistsKigyoSelect.asp"-->		<%' 条件付き企業セレクトボックス				%>
<!--#INCLUDE FILE="existskigyo/ExistsKigyoSelect_js.asp"-->		<%' 条件付き企業セレクトボックス(JavaScript)	%>
<!--#INCLUDE FILE="existstenpo/ExistsTenpoSearch.asp"-->		<%' 条件付き店舗セレクトボックス				%>
<!--#INCLUDE FILE="existstenpo/ExistsTenpoSearch_js.asp"-->		<%' 条件付き店舗セレクトボックス(JavaScript)	%>
<!--#INCLUDE FILE="existstenpo/ExistsTenpoSelect.asp"-->		<%' 条件付き店舗セレクトボックス				%>
<!--#INCLUDE FILE="existstenpo/ExistsTenpoSelect_js.asp"-->		<%' 条件付き店舗セレクトボックス(JavaScript)	%>


<%'■CK在庫用項目%>
<!--#INCLUDE FILE="ck_kigyo/CK_KigyoSelect.asp"-->				<%' 企業セレクトボックス				%>
<!--#INCLUDE FILE="ck_kigyo/CK_KigyoSelect_js.asp"-->			<%' 企業セレクトボックス(JavaScript)	%>
<!--#INCLUDE FILE="ck_kigyo/CK_KigyoSearch.asp"-->				<%' 企業検索レイヤー					%>
<!--#INCLUDE FILE="ck_kigyo/CK_KigyoSearch_js.asp"-->			<%' 企業検索レイヤー(JavaScript)		%>
<!--#INCLUDE FILE="ck_shiiresaki/CK_ShiiresakiSelect.asp"-->	<%' 仕入先セレクトボックス				%>
<!--#INCLUDE FILE="ck_shiiresaki/CK_ShiiresakiSelect_js.asp"-->	<%' 仕入先セレクトボックス(JavaScript)	%>
<!--#INCLUDE FILE="ck_shiiresaki/CK_ShiiresakiSearch.asp"-->	<%' 仕入先検索レイヤー					%>
<!--#INCLUDE FILE="ck_shiiresaki/CK_ShiiresakiSearch_js.asp"-->	<%' 仕入先検索レイヤー(JavaScript)		%>
<!--#INCLUDE FILE="ck_eigyosyo/CK_EigyosyoSelect.asp"-->		<%' 営業所セレクトボックス				%>
<!--#INCLUDE FILE="ck_eigyosyo/CK_EigyosyoSelect_js.asp"-->		<%' 営業所セレクトボックス(JavaScript)	%>


<%'■仕入先ﾛｸﾞｲﾝ用項目%>
<!--#INCLUDE FILE="s_kigyo/S_KigyoSelect.asp"-->				<%' 企業セレクトボックス				%>
<!--#INCLUDE FILE="s_kigyo/S_KigyoSelect_js.asp"-->				<%' 企業セレクトボックス(JavaScript)	%>
<!--#INCLUDE FILE="s_kigyo/S_KigyoSearch.asp"-->				<%' 企業検索レイヤー					%>
<!--#INCLUDE FILE="s_kigyo/S_KigyoSearch_js.asp"-->				<%' 企業検索レイヤー(JavaScript)		%>
<!--#INCLUDE FILE="s_tenpo/S_TenpoSelect.asp"-->				<%' 店舗セレクトボックス				%>
<!--#INCLUDE FILE="s_tenpo/S_TenpoSelect_js.asp"-->				<%' 店舗セレクトボックス(JavaScript)	%>
<!--#INCLUDE FILE="s_tenpo/S_TenpoSearch.asp"-->				<%' 店舗検索レイヤー					%>
<!--#INCLUDE FILE="s_tenpo/S_TenpoSearch_js.asp"-->				<%' 店舗検索レイヤー(JavaScript)		%>
<!--#INCLUDE FILE="s_kamoku/S_KamokuSelect.asp"-->				<%' 科目セレクトボックス				%>
<!--#INCLUDE FILE="s_kamoku/S_KamokuSelect_js.asp"-->			<%' 科目セレクトボックス(JavaScript)	%>

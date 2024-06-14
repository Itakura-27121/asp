<!-- include_ajax.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : include_ajax.asp
'*  機能概要    : includeされるファイルを一括で呼び出す（ajax呼び出し受付asp用）
'*  備考        : 
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 16.5.9   センターフィー設定の項目追加と全企業オープン（No.15_086 仕入データアップロード） by 高木
'*        　　　: Rev 18.11.21 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'*              : Rev 24.6.13 V2A9-1000 調整伝票における科目CD、部門CD指定の件（s-1308） by 山下
'************************************************************************
'★★★INCLUDEは最小限になるように調整してください★★★
'★このファイルはajax呼び出し受付aspでの共通分のみとし、個別のaspで不足を補完してください
' PCでしか使用しない場合：common_t/vbs_multidevice.aspを削除'
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->          <%'共通HTML定義ファイル'%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <%'VBScript標準関数ファイル（HTML用機能）'%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->   <%'マルチデバイス対応'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect_js.asp"-->


<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf400/default_const.asp"-->
<!--#INCLUDE FILE="../tmf400/default_dim.asp"-->
<!--#INCLUDE FILE="../tmf400/default_vbsfunction.asp"-->

<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 22.7.19 -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/ta/common/include.asp"-->
<!--#INCLUDE FILE="../../../drillDown.asp"-->
<!--#INCLUDE FILE="default_common.asp"-->
<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="kensaku_js.asp"-->
<!--#INCLUDE FILE="message.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 営業日報：開始画面
'*  備考        : 
'*  更新履歴    : Rev 11.7.8   新規作成 by 吉村
'*              : Rev 12.4.24  afUpdateBatchParamRptDispConf追加 by 吉村
'*              : Rev 13.1.21  プロシージャ内からのSELECTするとSVFがデータ無しとなる事の対応 by 鈴木
'*              : Rev 13.2.4   No.12_035 SQLServer2008 検証 プロシージャ分割対応 by 吉村
'*              : Rev 14.10.21 includeファイルの変更  by 末永
'*              : Rev 18.7.11  No.18_011 棚卸数の原価への反映と食材管理マスタの改修(s-833)・Ajaxタイムアウト無しに修正 by 吉村
'*              : Rev 19.9.6   No.19_010  営業日報売上と、メニューグループの差異解消(s-891) by 川村
'*              : Rev 21.5.11  No.175 FC機能の強化（FCザーとFCジー間データの合算と閲覧権限設定を設ける）（s-1075） by 鈴木
'*              : Rev 22.7.19  V2A9-306 売上日報入力の機能追加 by 吉村
'************************************************************************
	'モジュール定数
	Const P_CON_PROCID				= "TAR820"
	Const P_CON_LOG_NAME			= "tar820"

	SESSION("PROCID") = P_CON_PROCID

	'メイン処理
	Call asMain

	'HTML処理
	Call asHtml
%>

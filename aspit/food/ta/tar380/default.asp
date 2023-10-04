<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 23.10.4 -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : Rev 11.7.4 新規作成 by 池松
'*              : Rev 12.5.10 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*              : Rev 13.5.7 時間帯が24H設定の場合のバグ修正 by 土井
'*              : Rev 14.10.21 includeファイルの変更  by 末永
'*              : Rev 15.6.4 <colgroup>廃止 by 田中
'*              : Rev 15.7.29 粗利等の合計が絶対値の合計となっている不具合対応(cfChgKingaku廃止)
'*              :             構成比が正しく出力されない不具合対応 by tamura
'*              : Rev 15.12.10 出力パターン２ 時間別の場合、Toの時間まで含まれてしまうバグ修正 by tamura
'*              : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 22.7.7   V2A9-301 iOS15・iPadOS15対応(s-1139) by中間
'*              : Rev 23.10.4  【保守対応】時間帯が10個指定されている場合に時間帯の並び順が不正になる不具合対応(help-10231) by 田坂
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->

<!--#INCLUDE FILE="common.asp"-->
<%
	'SESSIONIDを設定
	SESSION("PROCID") = "TAR380"

	'セッションの値設定
	Call cfSessionSet
		
	Call asMakeMain

	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'メイン処理呼出
	Call asMainInit()
	
	'画面表示
	Call asCreateHTML()
%>
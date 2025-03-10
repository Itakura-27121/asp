<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 25.3.10 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 発注量計算
'*  備考        :
'*  更新履歴    : Rev 12.10.22 新規作成 by tamura
'*              : Rev 12.12.18 バグ修正（業態・部門が複数存在時ｴﾗｰとなるバグ） by tamura
'*              : Rev 14.2.14  棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加(M_棚卸カレンダー加味) by tamura
'*              : Rev 14.7.2   確認処理の追加、前回実行時刻の表示追加対応 by 吉村
'*              : Rev 14.9.24  No.14_030 アメイズ発注量制限対応 by 吉村
'*              : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'*              : Rev 16.2.25  No.15_015 食材ステータス管理 [M_業態別食材終了日設定]の追加に対応 By 吉村
'*	            : Rev 17.1.17  No.16_055 iOS10対応
'*	            :                 - 年リストが空白となる不具合対応（取得データがリスト範囲外） by 高木
'*              : Rev 17.1.26  No.16_055 iOS10対応(ダブルタップやピンチ操作での拡大操作を禁止・ソフトウェアキーボード導入) by 藤本
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 22.7.7   V2A9-301 iOS15・iPadOS15対応(s-1139) by 村山
'*              : Rev 24.7.19  V2A9-856 iOS17・Android13対応（s-1248）by 吉村
'*              : Rev 24.8.20  V2A9-856 iOS17・Android13対応（s-1248）by 高柳
'*              : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<%
	SESSION("PROCID") = "THF410"
	Call cfSessionSet

	'使用ﾃﾞﾊﾞｲｽﾁｪｯｸ
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄ
		Response.Redirect("kensaku_ipad.asp")
		Response.End
	ElseIf cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝ
		Response.Redirect("kensaku_iphone.asp")
		Response.End
	Else
		'PC
		Response.Redirect("default_ctrl.asp")
		Response.End
	End If
%>

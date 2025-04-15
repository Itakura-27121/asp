<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 25.4.11 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  版数        : 001
'*  機能概要    : 発注量計算
'*  備考        :
'*  更新履歴    : Rev 12.10.22 新規作成 by tamura
'*              : Rev 12.12.18 バグ修正（業態・部門が複数存在時ｴﾗｰとなるバグ） by tamura
'*              : Rev 14.2.14  棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加(M_棚卸カレンダー加味) by tamura
'*              : Rev 14.7.2   確認処理の追加、前回実行時刻の表示追加対応 by 吉村
'*              : Rev 14.9.24  No.14_030 アメイズ発注量制限対応 by 吉村
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by 村山
'*              : Rev 25.4.11  V2A9-1105 スマートフォン・タブレット端末のAndroid14対応（s-1366） by メーダーヴィ
'*  特記事項    : ★★★★★★★★★★★★★★★★★★★★★
'*              : ★ 次回改修時にexe呼び出し個所を改修し、★
'*              : ★ このコメントを削除する事             ★
'*              : ★★★★★★★★★★★★★★★★★★★★★
'************************************************************************
%>
<%
	SESSION("PROCID") = "THF390"
	

	'使用ﾃﾞﾊﾞｲｽﾁｪｯｸ
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄ
		Response.Redirect("kensaku_ipad.asp")
		Response.End
	End If
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝ
		Response.Redirect("kensaku_iphone.asp")
		Response.End
	End If

%>
<!--#INCLUDE FILE="../thf390/default_ctrl.asp"-->

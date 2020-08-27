<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			<% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	<% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tsf170/const.asp"-->
<!--#INCLUDE FILE="../tsf170/default_vbs.asp"-->
<!--#INCLUDE FILE="../tsf170/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tsf170/meisai_html.asp"-->

<%
'************************************************************************
'*  ファイル名  : meisai_ajax_redisplay.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 16.6.15  No.16_007 ホンダ開発(#208) 検索条件追加対応 by 吉村
'*              : Rev 17.8.22  No.17_039 セレクトボックス＆検索レイヤをselectbox_deferred版に差し替え by 吉村
'*              : Rev 20.8.19  No.130 仕入実績ダウンロード検索条件への「使用日」項目追加（s-1058） by 吉村み
'************************************************************************
	Dim apRequestDataMap
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	apintFcMode = CLng(Right(SESSION("PROCID"),1))
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apintPatternCd = apRequestDataMap.GetInt("intPatternCd", 0)
	apintPatternCd_Idx = apRequestDataMap.GetInt("intPatternCd_Idx", 0)
	apstrKitenDay = apRequestDataMap.GetStr("strKitenDay")
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	Erase apSearchConfigListTbl
	apSearchConfigListFlg = 0
	'ダウンロードパターン取得
	If Not afGetDLPatternList(aparrDownloadPatternTbl,aparrDownloadPatternCnt, 1) Then
		apstrMessage = MSG_ERR001
	    Call asMake_MessageHtml(apstrMessage)
	Else
		If aparrDownloadPatternCnt <> 0 Then
			'検索条件リストの取得
			If Not(afGetSearchConfigList(apSearchConfigListTbl,apSearchConfigListFlg)) Then
				apintDefault_ErrCd = 99
			End If
		End If	
		'仕入日ラベルの取得
		If Not afGetShiireRabel(apstrRabel) Then
			apintDefault_ErrCd = 99	    
		End If
        '[ｿﾌﾒﾘ使用ﾌﾗｸﾞ]の取得
        If Not afGetUseSoftMerit(apblnUseSoftMerit) Then
            apintDefault_ErrCd = 99
        End If
        '[使用日表示ﾌﾗｸﾞ]の取得
        If Not afGetDisplayUseDate(apintPatternCd, apblnDisplayUseDate) Then
            apintDefault_ErrCd = 99
        End If
        '[ソフメリ項目有無]の取得
        If Not afGetItemSoftMerit(apintPatternCd, apblnItemSoftMerit) Then
            apintDefault_ErrCd = 99
        End If
        If apblnUseSoftMerit Then
            '提供時間リストの取得
            If Not afGetTeikyoTimeList(apTeikyoTimeDBResult) Then
                apintDefault_ErrCd = 99
            End If
        End If
		Call asCreateChushutsuConfigHtml(P_CON_DISPLAY_PERIOD_ON)

	End If
	

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase

 %>
 
 
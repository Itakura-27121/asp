<!-- meisai_ajax_search_js.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateJavascript_Selectbox()
'************************************************************************
'*  関数名      : Sub asCreateJavascript_Selectbox() 
'*  機能概要    : 検索結果の大分類・中分類セレクトボックスの値の取得
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.19 新規作成 by 森川
'*              : Rev 14.09.10 明細表示時の処理速度対応 by佐藤
'*              : Rev 15.9.14  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応 by 藤本
'************************************************************************
	Dim xIdx
    For xIdx = 0 To Ubound(aparrMeisaiData,2)
	    '--中分類
	    If aparrChubunruiSelectFlg(xIdx) = 1 and aparrDaibunruiSelectFlg(xIdx) = 1 Then
	        Call csIncludeShokuzaiChuBunruiSelectHeader_Param("idChubunruiSelector_Meisai" & xIdx , apblnConst_DebugMode)
	    End If
	Next

End Sub
 %>


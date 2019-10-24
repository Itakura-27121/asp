<!-- FakeCommon.asp -->
<%
'************************************************************************
'*	ファイル名  : FakeCommon.asp
'*  機能概要    : 共通関数の複製
'*  備考        : SESSION("PROCID")を保持しないことから、共通関数が使えないものを
'*              : タイムレコーダー版として複写作成
'*  更新履歴    : Rev 12.2.6 新規作成 by 神田
'*              : Rev 15.6.22 デバイス判定対応 by 吉村
'************************************************************************


Sub asIncludeCommonJavascriptHtmlHeader()
'************************************************************************
'*  関数名      : Sub asIncludeCommonJavascriptHtmlHeader()
'*  機能概要    : 共通Javascriptインクルードを行うHTMLヘッダ文を作成
'*  引数        : 無し
'*  備考        : SESSION("PROCID")の代わりに"TBF230"を指定
'*  更新履歴    : Rev 12.2.6 新規作成 by 神田
'*              : Rev 15.6.22  デバイス判定対応 csIncludeCommonJavaScriptHtml_MainByProcIdを呼ぶように修正 by 吉村
'************************************************************************
	Call csIncludeCommonJavaScriptHtml_MainByProcId(True, G_CON_VERSION4JQUERY_OLD, "TBF230")
End Sub

Sub asCommonCommandButton(ByVal vExeName, ByVal vStartMode, ByVal vSystemId)
'************************************************************************
'*  関数名      : Sub asCommonCommandButton()
'*  機能概要    : 共通コマンドボタン（戻る・閉じる・ヘルプ）を書き出すHTML文を作成
'*  引数        : vExeName:プログラム名称（終了確認用）
'*              : vStartMode:最初の画面遷移時の”Request("hidStartMode")”の値
'*              : vSystemId:ｼｽﾃﾑID（vbs_const.aspの定数）
'*  備考        : SESSION("PROCID")の代わりに"TBF230"を指定
'*  更新履歴    : Rev 12.2.6 新規作成 by 神田
'*              : Rev 15.6.22  デバイス判定対応 csCommonCommandButtonByProcIdを呼ぶように修正 by 吉村
'************************************************************************
	Call csCommonCommandButtonByProcId(vExeName, vStartMode, vSystemId, "TBF230")
End Sub

Function afGetHelpURL()
'************************************************************************
'*  関数名      : Function afGetHelpURL
'*  機能概要    : ヘルプファイルのURLを取得する
'*  引数        : なし
'*  戻り値      : ヘルプファイルのURL
'*  備考        : SESSION("PROCID")の代わりに"TBF230"を指定
'*  更新履歴    : Rev 12.2.6 新規作成 by 神田
'*              : Rev 15.6.22  デバイス判定対応 cfGetHelpURLByProcIdを呼ぶように修正 by 吉村
'************************************************************************
	afGetHelpURL = cfGetHelpURLByProcId("TBF230")
End Function
%>

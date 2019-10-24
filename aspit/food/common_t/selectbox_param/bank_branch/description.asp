<%
'************************************************************************
'*  フォルダの説明用ＡＳＰファイル
'************************************************************************
'
'
'・銀行支店セレクト・検索レイヤ共通部品
'・企業ログインでも仕入先ログインでも使用できる
'・ドキュメントモード「Edge」を前提とする
'・使い方が他のセレクト・検索レイヤなどと異なるので注意
'
'・銀行支店セレクト・検索レイヤの使い方
'    ０．必要なINCLUDEを行う。
'      例）include_default.aspにて・・・
'        <!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bank_branch/BankBranchSelect.asp"-->
'        <!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bank_branch/BankBranchSelect_js.asp"-->
'        <!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bank_branch/BankBranchSearch.asp"-->
'        <!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bank_branch/BankBranchSearch_js.asp"-->
'    
'    １．VBScript関数「csCreateLayerHtml_BankSearch」を呼び出して検索レイヤ用のHTMLを作成する。
'      例）kensaku_html.aspの「asCreateHtml_Kensaku」内で・・・
'        Call csCreateLayerHtml_BankSearch()
'    
'    ２．VBScript関数「csIncludeJavaScript_BankSelect」「csIncludeJavaScript_BankSelect」を呼び出してJavaScript関数を定義する。
'      例）kensaku_js.aspの「asCreateJavascriptHtml_Kensaku」内で・・・
'        Call csIncludeJavaScript_BankSelect()
'        Call csIncludeJavaScript_BankSearch()
'    
'    ３．セレクトボックスを初期化したいタイミングでJavascript関数「cfInitializeBankSelect」を呼び出す。
'      例）kensaku_js.aspの画面ロード時の初期処理で・・・
'        apBankSelect = cfInitializeBankSelect({
'             strSelectId            : "lngBank"
'            ,strInitValue           : "0"
'            ,lngFlagNoSelect        : 1
'            ,lngNoSelectLabelType   : <％ cwStr(G_CON_NOSELECT_LABEL_TYPE_DEFAULT) ％>
'            ,lngValueType           : <％ cwStr(G_CON_BANK_SELECT_VALUE_TYPE_CODE) ％>
'            ,blnDebugMode           : <％ cwStr(cfIIf(apblnConst_DebugMode, "true", "false")) ％>
'        });
'    
'    ４．３に続いてJavascript関数「csBindSelectBox_BankSearch」を呼び出して検索レイヤと紐づける。
'      例）kensaku_js.aspの３の続きで・・・
'        csBindSelectBox_BankSearch("#btnSearch_Bank", apBankSelect, 1);
'
'※上記のうち１と２は関数名がちょっと違うだけで他のセレクト・検索レイヤと同じ。３と４が追加。
'※動作を制御するパラメータはすべてJavaScript関数の引数で渡す。
'※他のセレクトと違い、セレクトの近くに<input type=hidden>でパラメータを渡さない
'※他の検索レイヤと違い、検索レイヤの近くに<input type=hidden>でパラメータを渡さない
'※他のセレクトと違い、VBScript関数をAjax処理の中で呼び出してはいけない
%>

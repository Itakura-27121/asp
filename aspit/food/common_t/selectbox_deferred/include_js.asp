<!-- include_js.asp -->
<%
'************************************************************************
'*  ファイル名  : include_js.asp
'*  機能概要    : selectbox_deferred用の必要JavaScript定義INCLUDE用
'*  備考        : 
'*  更新履歴    : Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
'************************************************************************


'************************************************************************
'*  関数名      : Sub csInclude_selectbox_deferred()
'*  機能概要    : selectbox_deferred用JavaScript定義INCLUDE主処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
'************************************************************************
Sub csInclude_selectbox_deferred()
    
    '■selectbox_deferred用の共通処理関数群
    Call csLoadJSFile_selectbox_deferred("js_selectbox_deferred.js?Rev=17.8.22c")
    
    '■検索レイヤ用
    Call csLoadJSFile_selectbox_deferred("layer/chiku.js?Rev=17.8.22")
    Call csLoadJSFile_selectbox_deferred("layer/gyotai.js?Rev=17.8.22")
    Call csLoadJSFile_selectbox_deferred("layer/tenpo.js?Rev=17.8.22")
    Call csLoadJSFile_selectbox_deferred("layer/bumon.js?Rev=17.8.22")
    Call csLoadJSFile_selectbox_deferred("layer/shiiresaki.js?Rev=17.8.22")
    Call csLoadJSFile_selectbox_deferred("layer/kamoku.js?Rev=17.8.22")
    Call csLoadJSFile_selectbox_deferred("layer/shokuzai_daichu_bunrui.js?Rev=17.8.22")
    
End Sub


'************************************************************************
'*  関数名      : Sub csLoadJSFile_selectbox_deferred()
'*  機能概要    : Jsファイルのロード処理
'*  引数        : ByVal vPath : JSファイルのパス（このフォルダからの相対パス）
'*  備考        : 
'*  更新履歴    : Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 新規作成 by 吉村
'************************************************************************
Sub csLoadJSFile_selectbox_deferred(ByVal vPath)
    Dim xFullPath
    
    xFullPath = LOAD_MAPPATH & "/food/common_t/selectbox_deferred/" & vPath
%>
<script type="text/javascript" src="<% cwStr(xFullPath) %>"></script>
<%
End Sub
%>

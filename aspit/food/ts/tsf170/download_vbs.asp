<!-- download_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apintPatternFlg				'ﾊﾟﾀｰﾝCD存在フラグ
	Dim apblnIsError				'エラー区分
Sub asInitialize_Download()
'************************************************************************
'*  関数名      : Sub asMainLogic_Download
'*  機能概要    : ダウンロード実行画面用の処理
'*  引数        : 無し
'*  備考        : GREP時に引っかからないように実装を空にする。削除前はTFS参照。
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 16.6.15   No.16_007 ホンダ開発(#208) ダウンロード実行履歴追加・ダウンロード実行画面の廃止 by 吉村
'************************************************************************
    apstrMessage = MSG_ERR001
    apblnIsError = True
End Sub
%>

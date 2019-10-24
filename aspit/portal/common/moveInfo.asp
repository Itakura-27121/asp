<%
'************************************************************************
'*  ファイル名  : moveInfo.inc
'*  機能概要    : 変更案内表示共通処理
'*  備考        : 
'*  更新履歴    : Rev 18.10.1 変更案内表示共通処理  by ISP河野
'************************************************************************

'************************************************************************
'環境別－HTTP定義  
' ※Request.ServerVariables("HTTPS")がHTTPSでもoffのため、環境別にConst定義
'  "http://"   : [デモ環境]、[開発環境]
'  "https://"  : [本番環境]、[テスト環境]
'************************************************************************
	Const Config_HTTP = "http://"
	'Const Config_HTTP = "https://"

Function filedate(filename)
'************************************************************************
'*  関数名      : filedate()
'*  版数        : 001
'*  機能概要    : ファイル名を更新日時パラメータ付きで返す
'*  引数        : ファイル名
'*  戻り値      : ファイル名＋"?date="＋更新日時
'*  備考        :
'*  更新履歴    : Rev 18.10.1 変更案内表示共通処理  by ISP河野
'************************************************************************
    Dim fso,file,dtm

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set file = fso.GetFile(Server.MapPath(filename))
    dtm = file.DateLastModified
    Set fso = Nothing
    Set file = Nothing

    'yyyy/mm/dd hh:mm:ss を yyyymmddhhmmss に変換
    filedate = filename & "?date=" & Replace(Replace(Replace(dtm, "/", ""), ":", ""), " ", "")
End Function
%>

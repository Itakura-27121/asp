<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名      : meisai.asp
'*  機能概要        : 明細画面を表示
'*  備考            :
'*  更新履歴        : 2009/11/18  新規作成　by 橋本
'*                  : 2010/01/06  入力チェックDLL可対応 by 池松
'*                  : 2010/09/09  CSV項目追加　by 神田
'*                  : Rev 12.10.1 品質230対応(既存バグ修正) by 田坂
'*                  : Rev 12.11.9  情報公開可能年月日を考慮してしまう不具合を修正 by 田坂
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/dispStatus.asp"-->	
<!--#INCLUDE FILE="../../../food/common/putlog.asp" -->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<title>商品情報ｱｯﾌﾟﾛｰﾄﾞ</title>
</head>

<script type="text/javascript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();

//前回取込結果画面ｳｲﾝﾄﾞｳを開く
function asDetWindowOpen(KanrenKigyoCd,KanrenUserID)
{
var url;
var option;
var xPrm
var apDetWin;

	asWindowChk();
	
	url = '../fmf120/kekka.asp?KanrenKigyoCd=' + KanrenKigyoCd + '&KanrenUserID=' + KanrenUserID

	option = 'width=1010,height=650,' ;
	option = option + 'status=yes, toolbar=no, location=no, menubar=no, scrollbars=yes, resizable=yes';
	
//	apDetWin = window.open(url,'DetWin',option)
	DetWin = window.open(url,'DetWin',option)
}

//ｽﾃｰﾀｽｳｨﾝﾄﾞｳ表示
var subWin
function csOpenStatusWin(xSession,xCreDate,xCount,xExeData,xStyle){
	var url
	var option
	var intLeft
	var intTop
	
	var Msg
	
	Msg = "CSVファイル取込中です。完了までしばらくお待ちください。"

	intLeft = (screen.width - 400) / 2;
	intTop = (screen.height - 100) / 2;
	if(intLeft<0) intLeft = 0;
	if(intTop<0) intTop = 0;
	
	url = '../../../food/common/status.asp';
	url = url + '?int_SessionID=' + xSession + '&str_creDate=' + xCreDate + '&int_count=' + xCount + '&str_exe=' + xExeData + '&str_style=' + xStyle + '&str_msg=' + Msg;

	option = 'width=400,height=100,left=' + intLeft + ',top=' + intTop + ','
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}


//ﾌｫｰﾏｯﾄDLﾎﾞﾀﾝ制御
function asFormatDLimg2()
{
	parent.fraCommand.document.imgFormatDL.disabled=false;
	parent.fraCommand.document.imgFormatDL.src="../images/formatdownload.gif";
}
function asFormatDLimg3()
{
	parent.fraCommand.document.imgFormatDL.disabled=true;
	parent.fraCommand.document.imgFormatDL.src="../images/formatdownload_disable.gif";
}


var Win;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (window.DetWin){
		window.DetWin.close()
	}
/*
	if (Win==null){
	alert('Winはnull');
		return true;
	}
	if (Win.closed){
	alert('Winはclose');
		return true;
	}else{
	alert('今から閉じる');
		Win.close();
	}
*/
}

//ｱｯﾌﾟﾛｰﾄﾞﾌｧｲﾙの拡張子ﾁｪｯｸ
function afFileNameChk(){
	
	var intLength
	var str
	var extend
	var name
	str=document.frmFileUp.uploadCsv.value
	intLength = str.length
	extend = str.substring(intLength,intLength-4)
	if(extend=='.csv' || extend=='.CSV'){
	}
	else{
		alert("アップロードするファイル形式は、CSVのみ可能です。")
		document.frmFileUp.uploadCsv.focus();
		return false;
	}
	for(i=1;i<15;i++){
		if(i==14){
			str=document.frmFileUp.elements['uploadGazou14'].value
		}
		else{
			str=document.frmFileUp.elements['uploadGazou'+i].value
		}
		intLength = str.length
		if (intLength==0) {
		}
		else{
			extend = str.substring(intLength,intLength-4)
			if (i==9 || i==10 || i==14) {
				if (extend=='.JPG' || extend=='.PNG' || extend=='.GIF' || extend=='.EPS' || extend=='.TXT' || extend=='.DOC' || extend=='.XLS' || extend=='.PPT' || extend=='.PDF' || extend=='.LZH' || extend=='.ZIP' || extend=='.jpg' || extend=='.png' || extend=='.gif' || extend=='.eps' || extend=='.txt' || extend=='.doc' || extend=='.xls' || extend=='.ppt' || extend=='.pdf' || extend=='.lzh' || extend=='.zip') {
				} else {
					alert("ファイル形式が間違っています。(JPG/PNG/GIF/EPS/TXT/DOC/XLS/PPT/PDF/LZH/ZIP)")
					if(i=14){
						document.frmFileUp.elements['uploadGazou14'].focus()
					}
					else{
						document.frmFileUp.elements['uploadGazou'+i].focus()
					}
					return false;
				}
			} else {
				if (extend=='.JPG' || extend=='.jpg') {
				} else {
					alert("アップロードするファイル形式は、JPGのみ可能です。")
					document.frmFileUp.elements['uploadGazou'+i].focus()
					return false;
				}
			}
		}
	}
	return true;	
}

//ﾊﾞｯﾁ終了後の処理
function csExecute(xFlg){

	switch (xFlg)
	{
		case 100:
			document.frmResult.hidPhase.value="100";
			document.frmResult.submit();
			break;
		case 200:
			document.frmMeisai.hidPhase.value="200";
			document.frmMeisai.submit();
			break;
		case 500:
			document.frmResult.hidPhase.value="500";
			document.frmResult.submit();
			break;
//---- add start (Rev 10.9.9) by kanda ----
		case 600:	//ﾌｫｰﾏｯﾄﾌｧｲﾙｴﾗｰ
			document.frmResult.hidPhase.value="600";
			document.frmResult.submit();
			break;
//---- add end   (Rev 10.9.9) by kanda ----
		case 999:	//データベースエラー
			document.frmResult.hidPhase.value="999";
			document.frmResult.submit();
			break;
	}

}

-->
</script>

<%
	Dim agstrGyosyaCD		'業者ｺｰﾄﾞ
	Dim agstrMakerCDKbn		'ﾒｰｶｰｺｰﾄﾞ区分
	Dim agstrMakerCD		'ﾒｰｶｰｺｰﾄﾞ
	Dim agstrMakerPrvCD		'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
	Dim agstrCmGoodsCD		'共通商品ｺｰﾄﾞ
	Dim agstrITFCD			'ITFｺｰﾄﾞ
	Dim agstrWkTime			'作成日時
	Dim agKanrenUserID		'仕入先ﾛｸﾞｲﾝ時の関連ﾕｰｻﾞID
	Dim agKanrenKigyoCD		'仕入先ﾛｸﾞｲﾝ時の関連企業CD
	Dim agintRirekiMax		'履歴保持件数

	Dim binary
	Dim baspobj				'BASP21ｵﾌﾞｼﾞｪｸﾄ
	Dim csvFilePath			'ｱｯﾌﾟﾛｰﾄﾞを行うCSVﾌｧｲﾙのﾌｧｲﾙﾊﾟｽ(ﾛｰｶﾙ)
	Dim csvFileName			'ｱｯﾌﾟﾛｰﾄﾞCSVﾌｧｲﾙ名
	Dim gazoData(14)		'登録画像ﾃﾞｰﾀ
	Dim gazoFileName(14)	'登録画像ﾌｧｲﾙ名
	Dim agUploadPath		'ｱｯﾌﾟﾛｰﾄﾞﾊﾟｽ
	Dim agstrKekkaMsg()		'結果ﾒｯｾｰｼﾞ
	Dim agErrFlg			'ｴﾗｰﾌﾗｸﾞ

	Dim agTableName(15)		'ﾃｰﾌﾞﾙ名
	agTableName(0) = "M_FDB商品情報_商品基本他"
	agTableName(1) = "M_FDB商品情報_ｱﾚﾙｹﾞﾝ他"
	agTableName(2) = "M_FDB商品情報_価格他"
	agTableName(3) = "M_FDB商品情報_計算用栄養成分"
	agTableName(4) = "M_FDB商品情報_表示1"
	agTableName(5) = "M_FDB商品情報_表示2"
	agTableName(6) = "M_FDB商品情報_表示用栄養成分"
	agTableName(7) = "M_FDB商品情報_品質一般"
	agTableName(8) = "M_FDB商品情報_品質詳細"
	agTableName(9) = "M_FDBITF情報"
	agTableName(10) = "M_FDB画像情報"
	agTableName(11) = "M_FDBASPIT使用期間"
'---- add start (Rev 10.9.9) by kanda ----
	agTableName(12) = "M_FDB商品情報_品質詳細2"
	agTableName(13) = "M_FDB内訳情報"
'---- add end   (Rev 10.9.9) by kanda ----
	agTableName(14) = "M_FDBﾒｰｶｰ登録商品_IN"
	agTableName(15) = "M_FDB公開商品設定"
	
	Dim agRirekiTableName(15)		'ﾃｰﾌﾞﾙ名
	agRirekiTableName(0) = "M_履歴_FDB商品情報_商品基本他"
	agRirekiTableName(1) = "M_履歴_FDB商品情報_ｱﾚﾙｹﾞﾝ他"
	agRirekiTableName(2) = "M_履歴_FDB商品情報_価格他"
	agRirekiTableName(3) = "M_履歴_FDB商品情報_計算用栄養成分"
	agRirekiTableName(4) = "M_履歴_FDB商品情報_表示1"
	agRirekiTableName(5) = "M_履歴_FDB商品情報_表示2"
	agRirekiTableName(6) = "M_履歴_FDB商品情報_表示用栄養成分"
	agRirekiTableName(7) = "M_履歴_FDB商品情報_品質一般"
	agRirekiTableName(8) = "M_履歴_FDB商品情報_品質詳細"
	agRirekiTableName(9) = "M_履歴_FDBITF情報"
	agRirekiTableName(10) = "M_履歴_FDB画像情報"
	agRirekiTableName(11) = "M_履歴_FDBASPIT使用期間"
'---- add start (Rev 10.9.9) by kanda ----
	agRirekiTableName(12) = "M_履歴_FDB商品情報_品質詳細2"
	agRirekiTableName(13) = "M_履歴_FDB内訳情報"
'---- add end   (Rev 10.9.9) by kanda ----
	agRirekiTableName(14) = "M_履歴_FDBﾒｰｶｰ登録商品"
	agRirekiTableName(15) = "M_履歴_FDB公開商品設定"

'---- add start (Rev 10.9.9) by kanda ----
	Dim apGazoKbn(13)		'画像区分
	apGazoKbn(0)  = "G01"
	apGazoKbn(1)  = "G02"
	apGazoKbn(2)  = "G03"
	apGazoKbn(3)  = "G04"
	apGazoKbn(4)  = "G05"
	apGazoKbn(5)  = "G06"
	apGazoKbn(6)  = "G07"
	apGazoKbn(7)  = "G08"
	apGazoKbn(8)  = "G09"
	apGazoKbn(9)  = "G10"
	apGazoKbn(10) = "G11"
	apGazoKbn(11) = "G12"
	apGazoKbn(12) = "G13"
	apGazoKbn(13) = "G99"
'---- add end   (Rev 10.9.9) by kanda ----
	
	'ﾒｲﾝ処理実行
	Call asMain()
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: asMain() 
'*  版数　　　: 001
'*  機能概要　: 商品情報ｱｯﾌﾟﾛｰﾄﾞ
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2009/11/18 Rev 9.11.18 新規作成  by 橋本
'************************************************************************
	Dim xIdx
	Dim xPath
	
On Error Resume Next
	
	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub
	
	'作成日時
	agstrWkTime=Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	
	'DB接続
	If Not(cfConnectDatabase) Then  
		Call csOutputLogTxt(err.number, "asMain(meisai.asp)DB接続ｴﾗｰ", "Error","fmf120")
		Call asDisplayMsg(99)
		Exit Sub
	End If
	
	'業者CDｾｯﾄ
	If Trim(CStr(Session("wk_ComType"))) = CON_MAKERKBN Then
		'ﾒｰｶｰﾛｸﾞｵﾝ時
		agstrGyosyaCD = 0
	Else
		agstrGyosyaCD = Session("wk_ComCD")
	End If
	
	'仕入先ﾛｸﾞｲﾝの場合、関連ﾕｰｻﾞIDﾁｪｯｸ
	If Trim(CStr(SESSION("wk_ComType"))) = CON_SIIRE Then
		If Not(afGetKanrenUserId()) Then 
			Call asDisplayMsg(99)
			Call cfCloseDatabase
			Exit Sub
		End If
	End If
	
	If (Trim(CStr(Request("hidPhase"))) = "") Then
		'★ ﾊﾞｯﾁ起動前処理 ★
		
		'ｱｯﾌﾟﾛｰﾄﾞﾌｧｲﾙﾊﾟｽの取得
		If Request.TotalBytes > 20 then
			binary=Request.BinaryRead(Request.TotalBytes)
			Set baspobj = Server.CreateObject("BASP21")
			csvFilePath = baspobj.FormFileName(binary, "uploadCsv")
		End If
		
		If (csvFilePath = "") Then
			'ｱｯﾌﾟﾛｰﾄﾞﾌｧｲﾙﾊﾟｽの指定が存在しない
			
			If (Request("DownLoadFlg") <> "") Then
				'ﾌｫｰﾏｯﾄDLﾎﾞﾀﾝ押下時
				If Not afDLExcel() Then
					Call asDisplayMsg(10)
					Call cfCloseDatabase
					Set baspobj = Nothing
					Exit Sub
				End If
			Else
				'初期表示時
				Call asMeisaiHTML
			End If
			
		Else
			'ｱｯﾌﾟﾛｰﾄﾞﾌｧｲﾙﾊﾟｽの指定が存在する場合
			
			xPath = Split(csvFilePath,"\")
			csvFileName = xPath(UBound(xPath))
			
			'商品情報ﾌｧｲﾙをｱｯﾌﾟﾛｰﾄﾞ
			If Not afUploadCsv() then
				Call asDisplayMsg(40)
				Call cfCloseDatabase
				Set baspobj = Nothing
				Exit Sub
			End If
			
			'CSVﾌｧｲﾙからｷｰ項目取得
			If Not afGetKeyFromCSV(agUploadPath & "\" & csvFileName) Then
				'エラー画面は表示済み
				Call cfCloseDatabase
				Set baspobj = Nothing
				Exit Sub
			End If
			
			'画像ファイル名・バイナリデータを取得(G01～G99)
			For xIdx = 1 To 14
				gazoData(xIdx) = baspobj.FormBinary(binary,"uploadGazou" & xIdx)
				gazoFileName(xIdx) = baspobj.FormFileName(binary,"uploadGazou"& xIdx,0)
			Next
	
			'画像ファイルをWKへ登録
			If Not afInsertIntoWkTbl_Image() Then
				Call asDisplayMsg(30)
				Call cfCloseDatabase
				Set baspobj = Nothing
				Exit Sub
			End If
			
			'ｴﾗｰ時、ｴﾗｰﾒｯｾｰｼﾞを結果ﾃｰﾌﾞﾙに登録
			If agErrFlg = 1 Then
				If Not afInsUploadResultTable Then
					Call asDisplayMsg(99)
					Call cfCloseDatabase
					Set baspobj = Nothing
					Exit Sub
				End If
				
				'ｴﾗｰﾒｯｾｰｼﾞ画面を表示
				asDisplayMsg(50)
				Call cfCloseDatabase
				Set baspobj = Nothing
				Exit Sub
			End If
			
			'ﾊﾞｯﾁ起動
			Call asExecuteBatch
			
		End If
		
		Set baspobj = Nothing
		
	Else
		'★ﾊﾞｯﾁ起動後処理★
		
		If Trim(CStr(Request("hidPhase"))) < "500" Then
		
			'作成日時の取得
			If Not afGetWkTime() Then
				Call asDisplayMsg(99)
				Call cfCloseDatabase
				Exit Sub
			End If
			
			'ｷｰ情報取得
			If Not afGetKeyData() Then
				Call asDisplayMsg(99)
				Call cfCloseDatabase
				Exit Sub
			End If
			
			Select Case Trim(CStr(Request("hidPhase")))
				Case "100"	'ﾊﾞｯﾁでﾁｪｯｸOK(100)
					
					'ITF情報の更新(ｼｽﾃﾑ上での計算値)
					If Not asITFUpdate() Then
						Call asDisplayMsg(99)
						Call cfCloseDatabase
						Exit Sub
					End If
					
					'DLLでの入力チェックを行う
					'　○DLL側でやること…DB入力ﾁｪｯｸ、エラーテーブルIns
					'　　　　　　　　　　エラーテーブルIns時、登録0件(バッチ側でエラーなし)、エラー0件の場合、「正常終了」と登録
					'　　　　　　　　　　(返り値はtrue or false) falseの場合、DBエラー
					'　○ASP側でやること…エラーテーブル検索、登録1件の場合、メッセージが「正常終了」ならチェックOK
					'　　　　　　　　　　登録1件でメッセージが「正常終了」以外、もしくは登録が1件以上なら、エラーあり。
	
					'DB入力ﾁｪｯｸ
					If Not afDBInputChk() Then
						Call asDisplayMsg(99)
						Call cfCloseDatabase
						Exit Sub
					End If
						
					'ｴﾗｰﾌﾗｸﾞが1(aspでのﾁｪｯｸｴﾗｰあり→エラー画面を表示して終了)
					If (agErrFlg = 1) Then
						Call asDisplayMsg(50)
						Call cfCloseDatabase
						Exit Sub
					End If
				
					'ﾒｰｶｰﾛｸﾞｲﾝまたは仕入先ﾛｸﾞｲﾝで関連ﾕｰｻﾞIDあり
					If (Trim(CStr(Session("wk_ComType"))) = CON_MAKERKBN) Or (agKanrenUserID <> "") Then
						'業者使用設定画面表示
						Call asGyosyaSentakuHTML()
						Call cfCloseDatabase
						Exit Sub
					End If
					
				Case "200"	'業者設定画面で更新ﾎﾞﾀﾝ押下
					
					'WKへ登録
					If Not afUpdateMaker() Then
						Call asDisplayMsg(99)
						Call cfCloseDatabase
						Exit Sub
					End If
				
			End Select
			
			'WKﾃﾞｰﾀをﾏｽﾀへ登録
			If Not afInsUpdWorkTtoMasterT() Then
				Call cfCloseDatabase
				Call asDisplayMsg(99)
				Exit Sub
			End If
			
			'正常終了メッセージ
			Call asDisplayMsg(100)

'---- add start (Rev 10.9.9) by kanda ----
		ElseIf Trim(CStr(Request("hidPhase"))) = "600" Then
			'ﾊﾞｯﾁでﾌｫｰﾏｯﾄﾌｧｲﾙｴﾗｰ
			Call asDisplayMsg(60)
'---- add end   (Rev 10.9.9) by kanda ----
			
		ElseIf Trim(CStr(Request("hidPhase"))) = "500" Then
			'ﾊﾞｯﾁでﾁｪｯｸｴﾗｰ
			Call asDisplayMsg(50)
		
		ElseIf Trim(CStr(Request("hidPhase"))) = "999" Then
			'ﾊﾞｯﾁでDBｴﾗｰ
			Call asDisplayMsg(99)
			
		End If
		
	End If
	
	'DB切断
	Call cfCloseDatabase
	
End Sub
%>

<%
Function afUploadCsv()
'************************************************************************
'*  関数名      : afUploadCsv()
'*  版数        : 001
'*  機能概要    : CSVｱｯﾌﾟﾛｰﾄﾞ
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: 2009/11/18 新規登録 by 橋本
'************************************************************************
Dim xWkTime
Dim strFile
Dim strTemp
Dim rc
Dim cFso

	afUploadCsv = false
	
	'作成日時のﾊｲﾌﾝとｺﾛﾝ除去
	xWkTime = left(agstrWkTime,4) & Mid(agstrWkTime,6,2) & Mid(agstrWkTime,9,2) & Mid(agstrWkTime,12,2) & Mid(agstrWkTime,15,2) & right(agstrWkTime,2)
	
	' ﾌｧｲﾙのｱｯﾌﾟﾛｰﾄﾞ
    Set cFso = Server.CreateObject("Scripting.FileSystemObject")
    agUploadPath = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile" & "\apfdb" & Session.SESSIONID & xWkTime
    
    'ﾌｫﾙﾀﾞが存在しなければ作成
    if cFso.FolderExists(agUploadPath) = false Then
        cFso.CreateFolder(agUploadPath)
    end if
		
	if csvFileName<>"" Then
		rc =baspobj.FormSaveAs(binary,"uploadCsv", agUploadPath & "\" & csvFileName) 
		afUploadCsv = true
	else
		afUploadCsv = false
		exit function
	end if
	
	set cFso = nothing
	
end function
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細画面表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2009/11/18 Rev 9.11.18 新規作成  by 橋本
'************************************************************************
%>
<html>
<head>
<meta name="VI60_DefaultClientScript" Content="VBScript">

<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>
<body onunload="asWindowChk();">
	<br>
	<br>
	<form action="meisai.asp" method="post" enctype="multipart/form-data" name="frmFileUp" target="fraMeisai">
	<table border="1" width="650px" height="26px" align="center"  cellspacing="1" cellpadding="1" bordercolor="black">
		<tr>
			<td class="tdHead" align="left" width="40%" height="26px"><font class="font01">商品情報ファイル</font></td>
			<td class="tdData" align="left" width="60%" height="26px"><input type="file" name="uploadCsv" value="" size="80%"></td>
		</tr>
	</table>
	<table align="center" border="0" cellPadding="0" cellSpacing="1" width="640px">
		<tr>
			<td><font class="font02"style="font-weight:bold" align="center">注意)指定のテンプレート(CSV形式)に入力したデータをアップロードしてください</font></td>
		</tr>
	</table>
	<table border="1" width="650px" height="26px" align="center"  cellspacing="1" cellpadding="1" bordercolor="black">
		<tr>
			<td class="tdHead" align="center"colspan="3" height="26px"><font class="font01">画像・添付ファイル</font></td>
		</tr>
		<tr>
			<td class="tdHead" align="left" width="40%" height="26px"><font class="font01">G01 外観情報</font></td>
			<td class="tdData" align="left" width="60%" height="26px"><input type="file" name="uploadGazou1" value="" size="80%"></td>
		</tr>
		<tr>
			<td class="tdHead" align="left" width="40%" height="26px"><font class="font01">G02 棚割画像(正面)</font></td>
			<td class="tdData" align="left" width="60%" height="26px"><input type="file" name="uploadGazou2" value="" size="80%"></td>
		</tr>
		<tr>
			<td class="tdHead" align="left" width="40%" height="26px"><font class="font01">G03 棚割画像(上面)</font></td>
			<td class="tdData" align="left" width="60%" height="26px"><input type="file" name="uploadGazou3" value="" size="80%"></td>
		</tr>
		<tr>
			<td class="tdHead" align="left" width="40%" height="26px"><font class="font01">G04 棚割画像(右側面)</font></td>
			<td class="tdData" align="left" width="60%" height="26px"><input type="file" name="uploadGazou4" value="" size="80%"></td>
		</tr>
		<tr>
			<td class="tdHead" align="left" width="40%" height="26px"><font class="font01">G05 棚割画像(左側面)</font></td>
			<td class="tdData" align="left" width="60%" height="26px"><input type="file" name="uploadGazou5" value="" size="80%"></td>
		</tr>
		<tr>
			<td class="tdHead" align="left" width="40%" height="26px"><font class="font01">G06 棚割画像(裏面)</font></td>
			<td class="tdData" align="left" width="60%" height="26px"><input type="file" name="uploadGazou6" value="" size="80%"></td>
		</tr>
		<tr>
			<td class="tdHead" align="left" width="40%" height="26px"><font class="font01">G07 棚割画像(底面)</font></td>
			<td class="tdData" align="left" width="60%" height="26px"><input type="file" name="uploadGazou7" value="" size="80%"></td>
		</tr>
		<tr>
			<td class="tdHead" align="left" width="40%" height="26px"><font class="font01">G08 高精細画像</font></td>
			<td class="tdData" align="left" width="60%" height="26px"><input type="file" name="uploadGazou8" value="" size="80%"></td>
		</tr>
		<tr>
			<td class="tdHead" align="left" width="40%" height="26px"><font class="font01">G09 製造工程図</font></td>
			<td class="tdData" align="left" width="60%" height="26px"><input type="file" name="uploadGazou9" value="" size="80%"></td>
		</tr>
		<tr>
			<td class="tdHead" align="left" width="40%" height="26px"><font class="font01">G10 品質規格と管理基準</font></td>
			<td class="tdData" align="left" width="60%" height="26px"><input type="file" name="uploadGazou10" value="" size="80%"></td>
		</tr>
		<tr>
			<td class="tdHead" align="left" width="40%" height="26px"><font class="font01">G11 ケース外観画像</font></td>
			<td class="tdData" align="left" width="60%" height="26px"><input type="file" name="uploadGazou11" value="" size="80%"></td>
		</tr>
		<tr>
			<td class="tdHead" align="left" width="40%" height="26px"><font class="font01">G12 調理済み外観画像</font></td>
			<td class="tdData" align="left" width="60%" height="26px"><input type="file" name="uploadGazou12" value="" size="80%"></td>
		</tr>
		<tr>
			<td class="tdHead" align="left" width="40%" height="26px"><font class="font01">G13 原型バラ画像</font></td>
			<td class="tdData" align="left" width="60%" height="26px"><input type="file" name="uploadGazou13" value="" size="80%"></td>
		</tr>
		<tr>
			<td class="tdHead" align="left" width="40%" height="26px"><font class="font01">G99 その他添付</font></td>
			<td class="tdData" align="left" width="60%" height="26px"><input type="file" name="uploadGazou14" value="" size="80%"></td>
		</tr>
	</table>
	<br>
	<br>
	<table align="center" width="640px">
		<tr>
			<td width="270px" align="right">
				<input type="button" value="アップロード" onclick="if(afFileNameChk()){document.frmFileUp.submit();asFormatDLimg3();};" style="width:150px;height:23px;background-color:tomato;color:white;">
			</td>
			<td width="100px"></td>
			<td width="270px">
				<input type="button" value="前回取込結果" onclick="asDetWindowOpen('<%=agKanrenKigyoCD%>','<%=agKanrenUserID%>');" style="width:150px;height:23px;background-color:tomato;color:white;">
			</td>
		</tr>
	</table>
	</form>
	
	<form action="meisai.asp" method="post" name="frmDownLoad">
		<input type="hidden" name="DownLoadFlg">
	</form>
</body>
</html>

<%
End Sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴      : 2008/12/02 Ver 8.12.2 新規作成  by M.Iiduka
'************************************************************************
	Dim apstrMsg	'ﾒｯｾｰｼﾞ

	Select Case apintMsgCd
		Case 10
			apstrMsg = "フォーマットファイルが存在しません。"
		Case 20
			apstrMsg = "メーカーマスタが存在しません。"
		Case 30
			apstrMsg = "画像アップロードに失敗しました。"
		Case 40
			apstrMsg = "CSVファイルアップロードに失敗しました。"
		Case 50
			apstrMsg = "アップロードデータにエラー入力値が存在します。"

'---- add start (Rev 10.9.9) by kanda ----
		Case 60
			apstrMsg = "ファイルのフォーマットが正しくありません。"
'---- add end   (Rev 10.9.9) by kanda ----

		Case 99
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
		Case 999
			apstrMsg = "データの送信に失敗しました。"
		Case 100
			apstrMsg = "正常に送信されました。"	
	End Select	

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis" id="button1" name="button1">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>
<body onload="asFormatDLimg2()" onunload="asWindowChk();">
<form action="kekka.asp" method="post" name="frmKekka">
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<tr height="40%">
	<td></td>
</tr>
<tr height="10%">
	<td align="center">
		<font color="red"><strong><%=apstrMsg%></strong></font>
	</td>
</tr>
<tr height="10%">
	<td align="center">
		<input type="button" name="result" value="前回取込結果" onclick="asDetWindowOpen('<%=agKanrenKigyoCD%>','<%=agKanrenUserID%>');">
	</td>
</tr>
<tr height="40%">
	<td></td>
</tr>
<input type="hidden" name="hidPhase">
</form>
<form action="meisai.asp" method="post" name="frmDownLoad">
	<input type="hidden" name="DownLoadFlg">
</form>
</body>
</html>
<% 
End Sub
%>

<%
Function afGetKeyFromCSV(fileName)
'************************************************************************
'*  関数名　　: afGetKeyFromCSV() 
'*  版数　　　: 001
'*  機能概要　: ｷｰ項目をCSVから取得
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/18 Rev 9.11.18 新規作成  by 橋本
'************************************************************************
	Dim xSql
	Dim xFso
	Dim xCsv
	Dim xstrData
	Dim xarrLines
	Dim xMakerCDKbn
	Dim xMakerCD
	Dim xCount
	DIm xData()

	afGetKeyFromCSV = False
	
On Error Resume Next

	Set xFso = CreateObject("Scripting.FileSystemObject")
	Set xCsv = xFso.OpenTextFile(fileName, 1)
	
	'全行読み込む
	xstrData = xCsv.ReadAll
	'最後に改行があれば削除
	If InStrRev(xstrData, vbCrLf) = Len(xstrData) - Len(vbCrLf) + 1 Then
		xstrData = Left( xstrData, Len(xstrData) - Len(vbCrLf) )
	End If

	'行単位に分割
	xarrLines = Split(xstrData, vbCrLf)
	
	'ﾒｰｶｰｺｰﾄﾞ区分
	xMakerCDKbn = Split(xarrLines(4),",")(6)
	'ﾒｰｶｰｺｰﾄﾞ
	xMakerCD = Split(xarrLines(5),",")(6)
	'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
	agstrMakerPrvCD = Split(xarrLines(6),",")(6)
	'共通商品ｺｰﾄﾞ
	agstrCmGoodsCD = Split(xarrLines(7),",")(6)

	Set xCsv = Nothing
	Set xFso = Nothing
	
	'ﾒｰｶｰｺｰﾄﾞ、ﾒｰｶｰｺｰﾄﾞ区分を取得
	If (Trim(CStr(Session("wk_ComType"))) = CON_MAKERKBN) Or (agKanrenUserID <> "") Then
		'ﾒｰｶーﾛｸﾞｵﾝまたは仕入先ﾛｸﾞｵﾝの場合、マスタから取得
		xSql = ""
		xSql = xSql & "SELECT ﾒｰｶｰCD"
		xSql = xSql & "     , ﾒｰｶｰｺｰﾄﾞ区分"
		xSql = xSql & "  FROM M_ﾒｰｶｰ"
		If agKanrenUserID <> "" Then
			'仕入先ﾛｸﾞｵﾝで関連ﾒｰｶｰﾕｰｻﾞが存在する場合
			xSql = xSql & " WHERE ASPITﾒｰｶｰCD = " & agKanrenKigyoCD
		Else
			'ﾒｰｶｰﾛｸﾞｵﾝ時
			xSql = xSql & " WHERE ASPITﾒｰｶｰCD = " & Session("Wk_ComCd")
		End If
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xCount, xData, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afGetKeyFromCSV(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				Call asDisplayMsg(99)
				Exit Function
			Case SQL_DATA_NONE
				'ﾒｰｶｰﾏｽﾀが存在しない
				Call asDisplayMsg(20)
				Exit Function
			Case SQL_SUCCESS
			    agstrMakerCD = xData(0, 0)
			    agstrMakerCDKbn = xData(1, 0)
		End Select
		
		'取得したﾒｰｶｰｺｰﾄﾞ区分、ﾒｰｶｰｺｰﾄﾞがCSVﾃﾞｰﾀを一致しているかﾁｪｯｸ
		If CStr(xMakerCD) <> CStr(agstrMakerCD) Then
			If agErrFlg = 0 Then
				Redim agstrKekkaMsg(0)
			Else
				Redim Preserve agstrKekkaMsg(UBound(agstrKekkaMsg) + 1)
			End If
			agErrFlg = 1
			agstrKekkaMsg(UBound(agstrKekkaMsg)) = "商品情報：ﾒｰｶｰｺｰﾄﾞがﾏｽﾀﾃﾞｰﾀと異なります"
		End If
		If CStr(xMakerCDKbn) <> CStr(agstrMakerCDKbn) Then
			If agErrFlg = 0 Then
				Redim agstrKekkaMsg(0)
			Else
				Redim Preserve agstrKekkaMsg(UBound(agstrKekkaMsg) + 1)
			End If
			agErrFlg = 1
			agstrKekkaMsg(UBound(agstrKekkaMsg)) = "商品情報：ﾒｰｶｰｺｰﾄﾞ区分がﾏｽﾀﾃﾞｰﾀと異なります"
		End If
		
	Else
		'上記以外の場合、ｱｯﾌﾟﾛｰﾄﾞﾃﾞｰﾀの値を使用
		agstrMakerCDKbn = xMakerCDKbn
		agstrMakerCD = xMakerCD
	End If
	
	afGetKeyFromCSV = True

End Function
%>

<%
Function afInsertIntoWkTbl_Image()
'************************************************************************
'*  関数名　　: Function afInsertIntoWkTbl_Image() 
'*  版数　　　: 001
'*  機能概要　: 画像ﾃﾞｰﾀをWKﾃｰﾌﾞﾙへ登録
'*  引数　　　: 
'*  戻り値　　: True:正常 False:異常
'*  備考　　　:
'*  更新履歴　: 2009/11/18 Rev 9.11.18 新規作成  by 橋本
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xNum
	Dim cntest
	Dim xfileKakuTyosi

	afInsertIntoWkTbl_Image = False
	
On Error Resume Next
	
	agErrFlg = 0
	
	Set cntest=server.CreateObject ("ADODB.command")
	
	'画像区分ごとに句登録処理を実行
	For xIdx = 1 To 14
		
		'ﾌｧｲﾙ名指定がある場合のみ実行
		If gazoFileName(xIdx) <> "" Then
			
			'ﾌｧｲﾙ拡張子
			xfileKakuTyosi = right(gazoFileName(xIdx),3)
			xNum = Right("0" & CStr(xIdx), 2)
			
			'画像ﾃﾞｰﾀInsert
			Select Case xNum
				Case "09"
					xSql = "INSERT INTO WM_FDB商品情報_品質詳細(SESSIONID, 作成日時, 業者CD, メーカーコード, メーカープライベートコード,"
					xSql = xSql & " 共通商品コード, 製造工程図, [製造工程図_拡張子], ﾕｰｻﾞID, 更新日付) "
					xSql = xSql & " VALUES('" & Session.SessionID & "','" & agstrWkTime & "'," & agstrGyosyaCD & ","
					xSql = xSql & "'" & agstrMakerCD & "','" & agstrMakerPrvCD & "','" & agstrCmGoodsCD & "',"
					xSql = xSql & "?,'" & xfileKakuTyosi & "', '" & Session("LogonID") & "','" & Now() & "')"	
				Case "10"
					xSql = "INSERT INTO WM_FDB商品情報_品質詳細(SESSIONID, 作成日時, 業者CD, メーカーコード, メーカープライベートコード,"
					xSql = xSql & " 共通商品コード, 品質規格と管理基準, [品質規格と管理基準_拡張子], ﾕｰｻﾞID, 更新日付) "
					xSql = xSql & " VALUES('" & Session.SessionID & "','" & agstrWkTime & "'," & agstrGyosyaCD & ","
					xSql = xSql & "'" & agstrMakerCD & "','" & agstrMakerPrvCD & "','" & agstrCmGoodsCD & "',"
					xSql = xSql & "?,'" & xfileKakuTyosi & "', '" & Session("LogonID") & "','" & Now() & "')"
				Case "14"
					xSql = "INSERT INTO WM_FDBASPIT使用期間(SESSIONID, 作成日時, 業者CD, メーカーコード, メーカープライベートコード,"
					xSql = xSql & " 共通商品コード, ASPIT使用開始日,ASPIT使用終了日,添付ファイル, [添付ファイル_拡張子], ﾕｰｻﾞID, 更新日付)"
					xSql = xSql & " VALUES('" & Session.SessionID & "','" & agstrWkTime & "'," & agstrGyosyaCD & ","
					xSql = xSql & "'" & agstrMakerCD & "','" & agstrMakerPrvCD & "','" & agstrCmGoodsCD & "',"
					xSql = xSql & "'0000/00/00', '9999/99/99',"
					xSql = xSql & "?,'" & xfileKakuTyosi & "', '" & Session("LogonID") & "','" & Now() & "')"		
				Case Else
					xSql = "INSERT INTO WM_FDB画像情報(SESSIONID, 作成日時, 業者CD, メーカーコード区分,メーカーコード,"
					xSql = xSql & " メーカープライベートコード, 共通商品コード, 画像区分, 画像ファイル, 拡張子, 画像登録更新日"
					'---- add start (Rev 10.9.9) by kanda ----
					xSql = xSql & " ,[棚割サイズ＜幅＞],[棚割サイズ＜高さ＞],[棚割サイズ＜奥行＞] "
					'---- add end   (Rev 10.9.9) by kanda ----
					xSql = xSql & ")"
					xSql = xSql & " VALUES('" & Session.SessionID & "','" & agstrWkTime & "'," & agstrGyosyaCD & ",'" & agstrMakerCDKbn & "',"
					xSql = xSql & "'" & agstrMakerCD & "','" & agstrMakerPrvCD & "','" & agstrCmGoodsCD & "',"
					xSql = xSql & "'G" & xNum & "',?,'" & xfileKakuTyosi & "', '" & format(Now(),"yyyy/mm/dd") & "'"
					'---- add start (Rev 10.9.9) by kanda ----
					xSql = xSql & " ,Null,Null,Null "
					'---- add end   (Rev 10.9.9) by kanda ----					
					xSql = xSql & ")"
			End Select
			cntest.Activeconnection = objConn
			cntest.CommandText = xSql
			cntest.parameters(0).value=gazoData(xIdx)
			cntest.execute
			
			If err <> 0 Then
				
				'画像ﾃﾞｰﾀUpdate
				Select Case xNum
				Case "09"
					xSql = "UPDATE WM_FDB商品情報_品質詳細 SET 製造工程図 = ? "
					xSql = xSql & ",[製造工程図_拡張子] = '" & xfileKakuTyosi & "'"
					xSql = xSql & ",ﾕｰｻﾞID = '" & Session("LogonID") & "' "
					xSql = xSql & ",更新日付 = '" & Now() & "' "
					xSql = xSql & "WHERE SESSIONID='" & Session.SessionID & "' "
					xSql = xSql & "AND 作成日時='" & agstrWkTime & "' "
					xSql = xSql & "AND 業者CD=" & agstrGyosyaCD & " " 
					xSql = xSql & "AND メーカーコード='" & agstrMakerCD & "' "
					xSql = xSql & "AND メーカープライベートコード='" & agstrMakerPrvCD & "' "
					xSql = xSql & "AND 共通商品コード='" & agstrCmGoodsCD & "'"		
				Case "10"
					xSql = "UPDATE WM_FDB商品情報_品質詳細 SET 品質規格と管理基準 = ? "
					xSql = xSql & ",[品質規格と管理基準_拡張子] = '" & xfileKakuTyosi & "'"
					xSql = xSql & ",ﾕｰｻﾞID = '" & Session("LogonID") & "' "
					xSql = xSql & ",更新日付 = '" & Now() & "' "
					xSql = xSql & "WHERE SESSIONID='" & Session.SessionID & "' "
					xSql = xSql & "AND 作成日時='" & agstrWkTime & "' "
					xSql = xSql & "AND 業者CD=" & agstrGyosyaCD & " " 
					xSql = xSql & "AND メーカーコード='" & agstrMakerCD & "' "
					xSql = xSql & "AND メーカープライベートコード='" & agstrMakerPrvCD & "' "
					xSql = xSql & "AND 共通商品コード='" & agstrCmGoodsCD & "'"
				Case "14"
					xSql = "UPDATE WM_FDBASPIT使用期間 SET 添付ファイル = ? "
					xSql = xSql & ",[添付ファイル_拡張子] = '" & xfileKakuTyosi & "'"
					xSql = xSql & ",ﾕｰｻﾞID = '" & Session("LogonID") & "' "
					xSql = xSql & ",更新日付 = '" & Now() & "' "
					xSql = xSql & "WHERE SESSIONID='" & Session.SessionID & "' "
					xSql = xSql & "AND 作成日時='" & agstrWkTime & "' "
					xSql = xSql & "AND 業者CD=" & agstrGyosyaCD & " " 
					xSql = xSql & "AND メーカーコード='" & agstrMakerCD & "' "
					xSql = xSql & "AND メーカープライベートコード='" & agstrMakerPrvCD & "' "
					xSql = xSql & "AND 共通商品コード='" & agstrCmGoodsCD & "'"		
				Case Else
					xSql = "UPDATE WM_FDB画像情報 SET 画像ファイル = ? "
					xSql = xSql & ",拡張子 = '" & xfileKakuTyosi & "'"
					xSql = xSql & ",画像登録更新日 = '" & format(Now(),"yyyy/mm/dd") & "' "
					xSql = xSql & "WHERE SESSIONID='" & Session.SessionID & "' "
					xSql = xSql & "AND 作成日時='" & agstrWkTime & "' "
					xSql = xSql & "AND 業者CD=" & agstrGyosyaCD & " " 
					xSql = xSql & "AND メーカーコード='" & agstrMakerCD & "' "
					xSql = xSql & "AND メーカープライベートコード='" & agstrMakerPrvCD & "' "
					xSql = xSql & "AND 共通商品コード='" & agstrCmGoodsCD & "' "
					xSql = xSql & "AND 画像区分='G" & xNum & "'"
				End Select
				err = 0
				cntest.Activeconnection = objConn
				cntest.CommandText = xSql
				cntest.parameters(0).value=gazoData(xIdx)
				cntest.execute
				If (err <> 0) Then
					call csOutputLogTxt(err.number, "meisai.asp:" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				End If
			
			End If
			
		End If
		
	Next
	
	Set cntest = Nothing

	afInsertIntoWkTbl_Image = True
	
End Function
%>


<%
Function afDLExcel()
'************************************************************************
'*  関数名      : afDLExcel()
'*  版数        : 001
'*  機能概要    : ﾌｫｰﾏｯﾄﾌｧｲﾙ(EXCEL)のﾀﾞｳﾝﾛｰﾄﾞ
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: 2009/11/18 Rev 9.11.18 新規登録 by 橋本
'************************************************************************
Dim ReadDirectory	'読み込みファイル格納ディレクトリ
Dim FileNm
Dim objBASP
Dim Buffer
Dim FSO				'FileSystemObject

	ReadDirectory = Server.MapPath(LOAD_MAPPATH) & "\Safetyfood\fm\fmf120\"

	Set FSO = CreateObject("Scripting.FileSystemObject")
	
	'ﾌｫｰﾏｯﾄﾌｧｲﾙが存在しない場合
	if not FSO.FileExists(ReadDirectory & FDB_FORMAT_FILENAME) then
		afDLExcel = false
		exit function
	end if
	
	Set objBASP = Server.CreateObject("BASP21")
	Buffer = objBASP.BinaryRead(ReadDirectory & FDB_FORMAT_FILENAME)
	
	Response.Buffer = true
	Response.Clear
	
	if InStr(Request.ServerVariables("HTTP_USER_AGENT"), " MSIE 5.5;") > 0 then
	'IE 5.5 の場合の回避策
		Response.ContentType = "application/octet-stream-dummy"
	else
	'その他のブラウザ
		Response.ContentType = "application/octet-stream"
	end if
	Response.AddHeader "content-disposition", "inline;filename=" & FDB_FORMAT_FILENAME
	Response.BinaryWrite Buffer

	Set objBASP = Nothing
	Response.Flush 
	
	Set FSO = Nothing
	Response.Clear 
	'Response.Buffer = False
	
	afDLExcel = true
	
End Function
%>


<% 
function afDBInputChk()
'************************************************************************
'*  関数名　　: afDBInputChk() 
'*  版数　　　: 001
'*  機能概要　: DB入力チェック
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/18 Rev 9.11.18 新規作成  by 橋本
'************************************************************************
	Dim objDLL
	Dim Buffer
	Dim xSql
	Dim xTemp
	Dim xResult
	Dim xData()
	Dim xTblFlg '0:既存Tbl、 1:_企業Tbl
	Const CON_FLG_FMP120 = 2
	
	agErrFlg = 0
	
	if SESSION("Wk_ComType")=3 then
		xTblFlg = 1
	else
		xTblFlg = 0
	end if

	'DLLの呼出し → 入力チェック、ｴﾗｰﾃｰﾌﾞﾙInsert
	Set objDLL = Server.CreateObject(CON_DATACHK_COM & ".fdb")
	Buffer = objDLL.afDBInputChk(Session.SessionID, agstrWkTime, agstrGyosyaCd,agstrMakerCD, agstrMakerPrvCD, agstrCmGoodsCD, _
								 SESSION("LogonID"), SESSION("Wk_ComCD"), _
								 SESSION("WK_ComType"),xTblFlg,CON_FLG_FMP120,CInt(ASPIT_TYPE))				
							
	'戻り値で判定
	if not Buffer then
		'DLLチェック時にエラー発生
		call csOutputLogTxt(err.number, "afDBInputChk(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		exit function
	end if
	
	Response.Buffer = TRUE

	'ｴﾗｰﾃｰﾌﾞﾙに登録された件数をカウントする
	xSql = "SELECT ﾒｯｾｰｼﾞ FROM L_FDB商品情報ｱｯﾌﾟﾛｰﾄﾞ結果 "
	if agKanrenUserID<>"" then
		xSql = xSql & " WHERE ﾕｰｻﾞID = '" & agKanrenUserID & "'"
		xSql = xSql & " AND 企業CD = " & agKanrenKigyoCD
	else
		xSql = xSql & " WHERE ﾕｰｻﾞID = '" & SESSION("LogonID") & "'"
		xSql = xSql & " AND 企業CD = " & SESSION("Wk_ComCd")
	end if
	
	'SQL実行
	xResult = cfMkArraySearchData(xSql,xTemp,xData,False)
	select case xResult
		case SQL_NG			'異常終了
			call csOutputLogTxt(err.number, "afDBInputChk(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		case SQL_SUCCESS
			'"正常終了"ならOK
			if ubound(xData, 2) = 0 then
				if xData(0,0) <> "正常終了" then
					agErrFlg = 1		
				end if
			else
				'登録が複数件ある場合、チェックNG
				agErrFlg = 1
			end if
	end select	
	
	afDBInputChk = True
End Function
%>


<%
Function afInsUploadResultTable()
'************************************************************************
'*  関数名　　: afInsUploadResultTable()
'*  機能概要　: L_FDB商品情報ｱｯﾌﾟﾛｰﾄﾞ結果に登録
'*  引数　　　: vMessage       ﾒｯｾｰｼﾞ
'*  戻り値　　: True:正常 False:異常
'*  更新履歴　: 2009/11/18 新規作成  by 橋本
'************************************************************************
	Dim xSql
	Dim xIdx

	afInsUploadResultTable = False
	
	'ｴﾗｰﾒｯｾｰｼﾞがない場合、処理を抜ける
	If agErrFlg = 0 Then
		afInsUploadResultTable = True
		Exit Function
	End If
	
	'結果ﾃｰﾌﾞﾙ内のﾃﾞｰﾀを削除
    xSql = ""
    xSql = xSql & "DELETE "
    xSql = xSql & "  FROM L_FDB商品情報ｱｯﾌﾟﾛｰﾄﾞ結果 "
    If (agKanrenUserID <> "") Then
		xSql = xSql & " WHERE ﾕｰｻﾞID = '" & agKanrenUserID & "'"
		xSql = xSql & "   AND 企業CD = " & agKanrenKigyoCD
	Else
		xSql = xSql & " WHERE ﾕｰｻﾞID = '" & Session("LogonID") & "'"
		xSql = xSql & "   AND 企業CD = " & Session("Wk_ComCd")
	End If
    'SQL実行
	objConn.Execute xSql
	If Err <> 0 Then
	 	Call csOutputLogTxt(err.number, "afInsUploadResultTable(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
	 	Exit Function
	End If
	
	'ｴﾗｰﾒｯｾｰｼﾞを登録
	For xIdx = 0 To UBound(agstrKekkaMsg)
	   xSql = ""
	   xSql = xSql & "INSERT INTO L_FDB商品情報ｱｯﾌﾟﾛｰﾄﾞ結果 "
	   xSql = xSql & "     ( ﾕｰｻﾞID"
	   xSql = xSql & "     , 企業CD"
	   xSql = xSql & "     , 行番号"
	   xSql = xSql & "     , ﾒｯｾｰｼﾞ"
	   xSql = xSql & "     , 作成日付"
	   xSql = xSql & ") VALUES ("
	   If agKanrenUserID <> "" Then
	   	xSql = xSql & " '" & agKanrenUserID & "'"
	   	xSql = xSql & ", " & agKanrenKigyoCD
	   Else
	   	xSql = xSql & " '" & Session("LogonID") & "'"
	   	xSql = xSql & ", " & Session("Wk_ComCd")
	   End If
	   xSql = xSql & ",  " & xIdx + 1
	   xSql = xSql & ", '" & agstrKekkaMsg(xIdx) & "'"
	   xSql = xSql & ", '" & agstrWkTime & "'"
	   xSql = xSql & ")"
	   objConn.Execute xSql
	   If Err <> 0 Then
			Call csOutputLogTxt(err.number, "afInsUploadResultTable(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			Exit Function
	   End If
	Next
	
	afInsUploadResultTable = True
End Function
%>

<% Sub asExecuteBatch()
'************************************************************************
'*  関数名　　: asExecuteBatch()
'*  機能概要　: VB(バッチ)を起動
'*  引数　　　: なし
'*  戻り値　　: なし
'*  更新履歴　: 2009/11/18 新規作成  by 橋本
'************************************************************************
	Dim xEXE
	
	'fmp140.exe 起動 
	xEXE ="fmp140.exe "
	xEXE = xEXE & Session.SessionID & ", "
	xEXE = xEXE & agstrWkTime & ","
	xEXE = xEXE & replace(agUploadPath,"\","\\")  & "\\" & csvFileName & ", "
	xEXE = xEXE & SESSION("wk_ComCd") & ", "
	xEXE = xEXE & SESSION("wk_ComType") & ", "
	xEXE = xEXE & SESSION("LogonID") & ", "
	xEXE = xEXE & ASPIT_TYPE
%>
<html>
<body>
<form action="meisai.asp" method="post" name="frmResult">
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidWkTime">
</form>
</body>
</html>
<script language="JavaScript">
<!--
	csOpenStatusWin('<%=Session.SessionID%>','<%=agstrWkTime%>',5,'<%=xEXE%>','../../Safetyfood/common/ss_fm.css');
 -->
</script>
<%
End Sub
%>


<%Function afGetWkTime()
'************************************************************************
'*  関数名　　: afGetWkTime() 
'*  版数　　　: 001
'*  機能概要　: 作成日時取得
'*  引数　　　: なし
'*  戻り値　　: True:正常 False:異常
'*  備考　　　: 
'*  更新履歴  : 2009/11/18  新規作成  by 橋本
'************************************************************************ 
Dim xSql		'SQL
Dim xTemp
Dim xResult
Dim xData()
	xSql = "SELECT TOP 1 作成日時 FROM W_処理状況"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SESSIONID & "'" 
	xSql = xSql & " ORDER BY 作成日時 DESC"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
		case SQL_SUCCESS
			agstrWkTime = xData(0,0)
		case SQL_NG
			call csOutputLogTxt(err.number, "afGetWkTime(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			afGetWkTime = false
	end select
	
	afGetWkTime = true

End Function
%>

<%
Function afGetKanrenUserId()
'************************************************************************
'*  関数名　　: Function afGetKanrenUserId() 
'*  版数　　　: 001
'*  機能概要　: 関連ﾕｰｻﾞID情報取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常 False:異常
'*  備考　　　:
'*  更新履歴　: 2009/11/18  新規作成  by 橋本
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xData()

	afGetKanrenUserId = False

	xSql = "SELECT M_ﾕｰｻﾞ関連付け.関連ﾕｰｻﾞID,M_ﾕｰｻﾞ関連付け.関連企業CD"
	xSql = xSql & " FROM M_ﾕｰｻﾞ関連付け"
	xSql = xSql & " INNER JOIN M_ﾒｰｶｰ ON M_ﾕｰｻﾞ関連付け.関連企業CD=M_ﾒｰｶｰ.ASPITﾒｰｶｰCD"
	xSql = xSql & " WHERE M_ﾕｰｻﾞ関連付け.ﾕｰｻﾞID = '" & SESSION("LogonID") & "'"
	xSql = xSql & " AND M_ﾕｰｻﾞ関連付け.企業CD = " & SESSION("wk_ComCd")
	Select Case cfMkArraySearchData(xSql, xTemp, xData, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKanrenUserId(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			Call asDisplayMsg(99)
			Exit Function
		Case SQL_DATA_NONE
			afGetKanrenUserId = True
			Exit Function
		Case SQL_SUCCESS
			agstrGyosyaCD = 0
			agKanrenUserID = xData(0,0)
			agKanrenKigyoCD = xData(1,0)
	End Select
		
	afGetKanrenUserId = True
End Function
%>

<%
Function asITFUpdate()
'************************************************************************
'*  関数名　　: asITFUpdate()
'*  版数　　　: 001
'*  機能概要　: ITF情報をUpdate
'*  引数　　　: apintCtgryCd:ｶﾃｺﾞﾘｰCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Rev 8.11.20 新規作成  by 土井
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xData()
	Dim xKekka(3)
	
	asITFUpdate = False
	
On Error Resume Next
	
	If agstrITFCD <> "" Then
		asITFUpdate = True
		Exit Function
	End If
	
	'ｼｽﾃﾑでの計算処理
	xSql = "SELECT * FROM WM_FDBITF情報 "
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
	xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
	xSql = xSql & " AND ITFコード='" & agstrITFCD & "'"
	xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
	xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
	xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
	Select Case cfMkArraySearchData(xSql, xTemp, xData, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "asITFUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			Call asDisplayMsg(99)
			Exit Function
		Case SQL_DATA_NONE
			asITFUpdate = True
			Exit Function
	End Select
	
	xKekka(0)=0
	xKekka(1)=0
	xKekka(2)=0
	xKekka(3)=0
	'内装容積
	If CStr(xData(33,0)) = "0" Then
		xKekka(0) = CInt(xData(28,0)) * CInt(xData(29,0)) * CInt(xData(30,0))
		If Len(CStr(xKekka(0))) >= 8 Then
			xKekka(0) = 0
		End If
	End If
	'ケース容積
	If CStr(xData(47,0)) = "0" Then
		xKekka(1) = CInt(xData(43,0)) * CInt(xData(44,0)) * CInt(xData(45,0))
		If Len(CStr(xKekka(1))) >= 8 Then
			xKekka(1) = 0
		End If
	End If
	'容積
	If CStr(xData(61,0)) = "0" Then
		xKekka(2) = CInt(xData(57,0)) * CInt(xData(58,0)) * CInt(xData(59,0))
		If Len(CStr(xKekka(2))) >= 8 Then
			xKekka(2) = 0
		End If
	End If
	'パレット容積
	If CStr(xData(76,0)) = "0" Then
		xKekka(3) = CInt(xData(72,0)) * CInt(xData(73,0)) * CInt(xData(74,0))
		If Len(CStr(xKekka(3))) >= 8 Then
			xKekka(3) = 0
		End If
	End If
	xSql = "UPDATE WM_FDBITF情報 SET [パック（中装）容積]=" & xKekka(0)
	xSql = xSql & ",[ケース（外装）容積]=" & xKekka(1)			
	xSql = xSql & ",[梱（バンド掛・半裁品）容積]=" & xKekka(2)			
	xSql = xSql & ",パレット容積=" & xKekka(3)			
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
	xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
	xSql = xSql & " AND ITFコード='" & agstrITFCD & "'"
	xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
	xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
	xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
	If Err <> 0 Then
		Call csOutputLogTxt(err.number, "asITFUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		Call asDisplayMsg(99)
		Exit Function
	End If
	
	asITFUpdate = True
	
End Function
%>

<%
Function afInsUpdWorkTtoMasterT()
'************************************************************************
'*  関数名　　: afInsUpdWorkTtoMasterT() 
'*  機能概要　: 更新対象のﾃﾞｰﾀをﾏｽﾀﾃｰﾌﾞﾙにInsert
'*  引数　　　: 無し
'*  戻り値　　: True:正常 False:異常
'*  備考　　　:
'*  更新履歴　: 2009/11/18　新規作成  by 橋本
'*            : Rev 12.10.1 品質230対応(既存バグ修正) by 田坂
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xTemp
	Dim xResult
	Dim xData()
	Dim xData2()
	Dim xWKData()
	Dim xMastData()
	Dim xTempData
	Dim xInsertFlg
	Dim xCnt

	afInsUpdWorkTtoMasterT = False

On Error Resume Next

	'**ｲﾚｷﾞｭﾗｰﾃﾞｰﾀｾｯﾄ
	'*同一JAN存在数Update
	xSql = "UPDATE WM_FDB商品情報_商品基本他 SET 同一JAN存在数 = 1 "
	xSql = xSql & "WHERE SESSIONID='" & Session.SessionID & "' AND 作成日時='" & agstrWkTime & "'"
	xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
	xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
	xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
	objConn.execute xSql
	if err<>0 then
		call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		exit function
	end if
	
	'*内訳商品数Update
	xSql = "SELECT COUNT(メーカーコード) FROM WM_FDB内訳情報 "
	xSql = xSql & "WHERE SESSIONID='" & Session.SessionID & "' AND 作成日時='" & agstrWkTime & "'"
	xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
	xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
	xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
	call cfMkArraySearchData(xSql,xTemp,xData,false)
	xSql = "UPDATE WM_FDB商品情報_商品基本他 SET 内訳商品数 = " & cint(xData(0,0))
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "' AND 作成日時='" & agstrWkTime & "'"
	xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
	xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
	xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
	objConn.execute xSql
	if err<>0 then
		call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		exit function
	end if

'---- add start (Rev 10.9.9) by kanda ----
	'*ﾒｰｶｰ希望小売価格区分Update
	If afUpdateKouriKakakuKbn = False Then
		Exit Function
	End If

	'*単品(個装)入数Update
	If afUpdateTanpin = False Then
		Exit Function
	End If

	'*推奨以下のｱﾚﾙｷﾞｰ物質確認実施をｾｯﾄ
	If afUpdateAllergen = False Then
		Exit Function
	End If
	
	'*調理方法有無区分Update
	If afUpdateChoriUmuKbn = False Then
		Exit Function
	End If
	
	'*ASPIT使用終了日Update
	If afUpdateAspitEnd = False Then
		Exit Function
	End If
'---- add end   (Rev 10.9.9) by kanda ----
	
	'トランザクション開始
	objConn.BeginTrans
	
	'履歴フラグ初期化
	xInsertFlg = False
	
	'履歴登録が必要かどうか
	
	'①商品基本
	xSql = "SELECT * FROM WM_FDB商品情報_商品基本他 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		exit function	
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'データ有り
		ReDim xTempData(ubound(xData,1)-3)
		for xIdx=0 to ubound(xData,1)-3
			xTempData(xIdx)=xData(xIdx,0)
		next
		ReDim xWKData(ubound(xTempData)-3)
		for xIdx=0 to ubound(xWKData)
			If IsNull(xTempData(xIdx+3)) Then
				xWKData(xIdx)=""
			Else
				xWKData(xIdx)=xTempData(xIdx+3)
			End If
		next
		if SESSION("Wk_ComType")=3 then
			xSql = "SELECT * FROM M_FDB商品情報_商品基本他_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "SELECT * FROM M_FDB商品情報_商品基本他 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
		xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"	
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function	
		case SQL_DATA_NONE	'データ無し
		case SQL_SUCCESS	'データ有り
			ReDim xMastData(ubound(xData,1)-3)
			for xIdx=0 to ubound(xData,1)-3
				If IsNull(xData(xIdx,0)) Then
					xMastData(xIdx)=""
				Else
					xMastData(xIdx)=xData(xIdx,0)
				End If
			next
			'一応チェックのため
			if ubound(xMastData) = ubound(xWKData) then
				for xIdx=0 to ubound(xMastData)
'					if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
						if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
							xInsertFlg = true
							exit for
						end if
'					end if
				next
			else
				exit Function
			end if
		end select
	end select
	
	'②ITF情報
	If Not xInsertFlg Then
		xSql = "SELECT * FROM WM_FDBITF情報 "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function	
		case SQL_DATA_NONE	'データ無し
		case SQL_SUCCESS	'データ有り
'			ReDim xTempData(ubound(xData,1)-3)
'			for xIdx=0 to ubound(xData,1)-3
'				xTempData(xIdx)=xData(xIdx,0)
'			next
'			ReDim xWKData(ubound(xTempData)-2)
'			for xIdx=0 to ubound(xWKData)
'				If IsNull(xTempData(xIdx+2)) Then
'					xWKData(xIdx)=""
'				Else
'					xWKData(xIdx)=xTempData(xIdx+2)
'				End If
'			next
'			xSql = ""
'			if SESSION("Wk_ComType")=3 then
'				xSql = "SELECT * FROM M_FDBITF情報_企業 "
'				xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
'			else
'				xSql = "SELECT * FROM M_FDBITF情報 "
'				xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
'			end if
'			xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
'			xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
'			xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
'			xSql = xSql & " AND ITFコード = '" & xWKData(1) & "'"
'			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
'			select case xResult
'			case SQL_NG			'異常終了
'				objConn.RollbackTrans
'				call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
'				exit function	
'			case SQL_DATA_NONE	'データ無し
'			case SQL_SUCCESS	'データ有り
'				ReDim xMastData(ubound(xData,1)-3)
'				for xIdx=0 to ubound(xData,1)-3
'					If IsNull(xData(xIdx,0)) Then
'						xMastData(xIdx)=""
'					Else
'						xMastData(xIdx)=xData(xIdx,0)
'					End If
'				next
'				'一応チェックのため
'				if ubound(xMastData) = ubound(xWKData) then
'					for xIdx=0 to ubound(xMastData)
'						if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
'							if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
'								xInsertFlg = true
'								exit for
'							end if
''						end if
'					next
'				else
'					exit Function
'				end if
'			end select
'---- add start (Rev 10.9.9) by kanda ----
			For xCnt = 0 To Ubound(xData,2)
				ReDim xTempData(Ubound(xData,1)-3)
				For xIdx=0 To Ubound(xData,1)-3
					xTempData(xIdx)=xData(xIdx,xCnt)
				Next
				ReDim xWKData(Ubound(xTempData)-2)
				For xIdx=0 To Ubound(xWKData)
					If IsNull(xTempData(xIdx+2)) Then
						xWKData(xIdx)=""
					Else
						xWKData(xIdx)=xTempData(xIdx+2)
					End If
				Next
				xSql = ""
				If SESSION("Wk_ComType")=3 Then
					xSql = xSql & "SELECT * FROM M_FDBITF情報_企業 "
					xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
				Else
					xSql = xSql & "SELECT * FROM M_FDBITF情報 "
					xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
				End If
				xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
				xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
				xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
				xSql = xSql & " AND ITFコード = '" & xWKData(1) & "'"
				xResult = cfMkArraySearchData(xSql,xTemp,xData2,false)
				Select Case xResult
				Case SQL_NG			'異常終了
					objConn.RollbackTrans
					Call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
					Exit Function	
				Case SQL_DATA_NONE	'データ無し
				Case SQL_SUCCESS	'データ有り
					ReDim xMastData(Ubound(xData2,1)-3)
					For xIdx=0 To Ubound(xData2,1)-3
						If IsNull(xData2(xIdx,0)) Then
							xMastData(xIdx)=""
						Else
							xMastData(xIdx)=xData2(xIdx,0)
						End If
					Next
					'一応チェックのため
					If Ubound(xMastData) = Ubound(xWKData) Then
						For xIdx=0 To Ubound(xMastData)
							If Cstr(xMastData(xIdx))<>Cstr(xWKData(xIdx)) Then
								xInsertFlg = True
								Exit For
							End If
						Next
					Else
						Exit Function
					End If
				End Select
			Next
'---- add end   (Rev 10.9.9) by kanda ----
		end select
	End If
	
	'③ｱﾚﾙｹﾞﾝ他
	if Not xInsertFlg then
		xSql = "SELECT * FROM WM_FDB商品情報_ｱﾚﾙｹﾞﾝ他 "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function	
		case SQL_DATA_NONE	'データ無し
		case SQL_SUCCESS	'データ有り
			ReDim xTempData(ubound(xData,1)-2)
			for xIdx=0 to ubound(xData,1)-2
				xTempData(xIdx)=xData(xIdx,0)
			next
			ReDim xWKData(ubound(xTempData)-2)
			for xIdx=0 to ubound(xWKData)
				If IsNull(xTempData(xIdx+2)) Then
					xWKData(xIdx)=""
				Else
					xWKData(xIdx)=xTempData(xIdx+2)
				End If
			next
			xSql = ""
			if SESSION("Wk_ComType")=3 then
				xSql = "SELECT * FROM M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_企業 "
				xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
			else
				xSql = "SELECT * FROM M_FDB商品情報_ｱﾚﾙｹﾞﾝ他 "
				xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
			end if
			xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
			xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
			xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"	
			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
			select case xResult
			case SQL_NG			'異常終了
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				exit function	
			case SQL_DATA_NONE	'データ無し
			case SQL_SUCCESS	'データ有り
				ReDim xMastData(ubound(xData,1)-2)
				for xIdx=0 to ubound(xData,1)-2
					If IsNull(xData(xIdx,0)) Then
						xMastData(xIdx)=""
					Else
						xMastData(xIdx)=xData(xIdx,0)
					End If
				next
				'一応チェックのため
				if ubound(xMastData) = ubound(xWKData) then
					for xIdx=0 to ubound(xMastData)
'						if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
							if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
								xInsertFlg = true
								exit for
							end if
'						end if
					next
				else
					exit Function
				end if
			end select
		end select
	end if
	
	'④価格他
	if Not xInsertFlg then
		xSql = "SELECT * FROM WM_FDB商品情報_価格他 "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function	
		case SQL_DATA_NONE	'データ無し
		case SQL_SUCCESS	'データ有り
			ReDim xTempData(ubound(xData,1)-2)
			for xIdx=0 to ubound(xData,1)-2
				xTempData(xIdx)=xData(xIdx,0)
			next
			ReDim xWKData(ubound(xTempData)-2)
			for xIdx=0 to ubound(xWKData)
				If IsNull(xTempData(xIdx+2)) Then
					xWKData(xIdx)=""
				Else
					xWKData(xIdx)=xTempData(xIdx+2)
				End If
			next
			xSql = ""
			if SESSION("Wk_ComType")=3 then
				xSql = "SELECT * FROM M_FDB商品情報_価格他_企業 "
				xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
			else
				xSql = "SELECT * FROM M_FDB商品情報_価格他 "
				xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
			end if
			xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
			xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
			xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
					
			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
			select case xResult
			case SQL_NG			'異常終了
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				exit function	
			case SQL_DATA_NONE	'データ無し
			case SQL_SUCCESS	'データ有り
				ReDim xMastData(ubound(xData,1)-2)
				for xIdx=0 to ubound(xData,1)-2
					If IsNull(xData(xIdx,0)) Then
						xMastData(xIdx)=""
					Else
						xMastData(xIdx)=xData(xIdx,0)
					End If
				next
				'一応チェックのため
				if ubound(xMastData) = ubound(xWKData) then
					for xIdx=0 to ubound(xMastData)
'						if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
							if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
								xInsertFlg = true
								exit for
							end if
'						end if
					next
				else
					exit Function
				end if
			end select
		end select
	end if
	
	'⑤計算用栄養成分
	if Not xInsertFlg then
		xSql = "SELECT * FROM WM_FDB商品情報_計算用栄養成分 "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function	
		case SQL_DATA_NONE	'データ無し
		case SQL_SUCCESS	'データ有り
			ReDim xTempData(ubound(xData,1)-2)
			for xIdx=0 to ubound(xData,1)-2
				xTempData(xIdx)=xData(xIdx,0)
			next
			ReDim xWKData(ubound(xTempData)-2)
			for xIdx=0 to ubound(xWKData)
				If IsNull(xTempData(xIdx+2)) Then
					xWKData(xIdx)=""
				Else
					xWKData(xIdx)=xTempData(xIdx+2)
				End If
			next
			xSql = ""
			if SESSION("Wk_ComType")=3 then
				xSql = "SELECT * FROM M_FDB商品情報_計算用栄養成分_企業 "
				xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
			else
				xSql = "SELECT * FROM M_FDB商品情報_計算用栄養成分 "
				xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
			end if
			xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
			xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
			xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"	
				
			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
			select case xResult
			case SQL_NG			'異常終了
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				exit function	
			case SQL_DATA_NONE	'データ無し
			case SQL_SUCCESS	'データ有り
				ReDim xMastData(ubound(xData,1)-2)
				for xIdx=0 to ubound(xData,1)-2
					If IsNull(xData(xIdx,0)) Then
						xMastData(xIdx)=""
					Else
						xMastData(xIdx)=xData(xIdx,0)
					End If
				next
				'一応チェックのため
				if ubound(xMastData) = ubound(xWKData) then
					for xIdx=0 to ubound(xMastData)
'						if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
							if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
								xInsertFlg = true
								exit for
							end if
'						else
'''							'---- add start (Rev 10.9.9) by kanda ----
'''							if not(isNull(xMastData(xIdx)) and isNull(xWKData(xIdx))) then
'''								xInsertFlg = true
'''								exit for	
'''							end if
'''							'---- add end   (Rev 10.9.9) by kanda ----
'						end if
					next
				else
					exit Function
				end if
			end select
		end select
	end if
	
	'⑥表示1
	if Not xInsertFlg then
		xSql = "SELECT * FROM WM_FDB商品情報_表示1 "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function	
		case SQL_DATA_NONE	'データ無し
		case SQL_SUCCESS	'データ有り
			ReDim xTempData(ubound(xData,1)-2)
			for xIdx=0 to ubound(xData,1)-2
				xTempData(xIdx)=xData(xIdx,0)
			next
			ReDim xWKData(ubound(xTempData)-2)
			for xIdx=0 to ubound(xWKData)
				If IsNull(xTempData(xIdx+2)) Then
					xWKData(xIdx)=""
				Else
					xWKData(xIdx)=xTempData(xIdx+2)
				End If
			next
				
			if SESSION("Wk_ComType")=3 then
				xSql = "SELECT * FROM M_FDB商品情報_表示1_企業 "
				xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
			else
				xSql = "SELECT * FROM M_FDB商品情報_表示1 "
				xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
			end if
			xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
			xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
			xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"	
				
			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
			select case xResult
			case SQL_NG			'異常終了
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				exit function	
			case SQL_DATA_NONE	'データ無し
			case SQL_SUCCESS	'データ有り
				ReDim xMastData(ubound(xData,1)-2)
				for xIdx=0 to ubound(xData,1)-2
					If IsNull(xData(xIdx,0)) Then
						xMastData(xIdx)=""
					Else
						xMastData(xIdx)=xData(xIdx,0)
					End If
				next
				'一応チェックのため
				if ubound(xMastData) = ubound(xWKData) then
					for xIdx=0 to ubound(xMastData)
'						if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
							if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
								xInsertFlg = true
								exit for
							end if
'						end if
					next
				else
					exit Function
				end if
			end select
		end select
	end if
	
	'⑦表示2
	if Not xInsertFlg then
		xSql = "SELECT * FROM WM_FDB商品情報_表示2 "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function	
		case SQL_DATA_NONE	'データ無し
		case SQL_SUCCESS	'データ有り
			ReDim xTempData(ubound(xData,1)-2)
			for xIdx=0 to ubound(xData,1)-2
				xTempData(xIdx)=xData(xIdx,0)
			next
			ReDim xWKData(ubound(xTempData)-2)
			for xIdx=0 to ubound(xWKData)
				If IsNull(xTempData(xIdx+2)) Then
					xWKData(xIdx)=""
				Else
					xWKData(xIdx)=xTempData(xIdx+2)
				End If
			next
			xSql = ""
			if SESSION("Wk_ComType")=3 then
				xSql = "SELECT * FROM M_FDB商品情報_表示2_企業 "
				xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
			else
				xSql = "SELECT * FROM M_FDB商品情報_表示2 "
				xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
			end if
			xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
			xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
			xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"	
			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
			select case xResult
			case SQL_NG			'異常終了
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				exit function	
			case SQL_DATA_NONE	'データ無し
			case SQL_SUCCESS	'データ有り
				ReDim xMastData(ubound(xData,1)-2)
				for xIdx=0 to ubound(xData,1)-2
					If IsNull(xData(xIdx,0)) Then
						xMastData(xIdx)=""
					Else
						xMastData(xIdx)=xData(xIdx,0)
					End If
				next
				'一応チェックのため
				if ubound(xMastData) = ubound(xWKData) then
					for xIdx=0 to ubound(xMastData)
'						if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
							if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
								xInsertFlg = true
								exit for
							end if
'						end if
					next
				else
					exit Function
				end if
			end select
		end select
	end if
	
	'⑧表示用栄養成分
	if Not xInsertFlg then
		xSql = "SELECT * FROM WM_FDB商品情報_表示用栄養成分 "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function	
		case SQL_DATA_NONE	'データ無し
		case SQL_SUCCESS	'データ有り
			ReDim xTempData(ubound(xData,1)-2)
			for xIdx=0 to ubound(xData,1)-2
				xTempData(xIdx)=xData(xIdx,0)
			next
			ReDim xWKData(ubound(xTempData)-2)
			for xIdx=0 to ubound(xWKData)
				If IsNull(xTempData(xIdx+2)) Then
					xWKData(xIdx)=""
				Else
					xWKData(xIdx)=xTempData(xIdx+2)
				End If
			next
			xSql = ""
			if SESSION("Wk_ComType")=3 then
				xSql = "SELECT * FROM M_FDB商品情報_表示用栄養成分_企業 "
				xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
			else
				xSql = "SELECT * FROM M_FDB商品情報_表示用栄養成分 "
				xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
			end if
			xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
			xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
			xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"	
			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
			select case xResult
			case SQL_NG			'異常終了
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				exit function	
			case SQL_DATA_NONE	'データ無し
			case SQL_SUCCESS	'データ有り
				ReDim xMastData(ubound(xData,1)-2)
				for xIdx=0 to ubound(xData,1)-2
					If IsNull(xData(xIdx,0)) Then
						xMastData(xIdx)=""
					Else
						xMastData(xIdx)=xData(xIdx,0)
					End If
				next
				'一応チェックのため
				if ubound(xMastData) = ubound(xWKData) then
					for xIdx=0 to ubound(xMastData)
'						if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
							if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
								xInsertFlg = true
								exit for
							end if
'						end if
					next
				else
					exit Function
				end if
			end select
		end select
	end if
	
	'⑨品質一般
	if Not xInsertFlg then
		xSql = "SELECT * FROM WM_FDB商品情報_品質一般 "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function	
		case SQL_DATA_NONE	'データ無し
		case SQL_SUCCESS	'データ有り
			ReDim xTempData(ubound(xData,1)-2)
			for xIdx=0 to ubound(xData,1)-2
				xTempData(xIdx)=xData(xIdx,0)
			next
			ReDim xWKData(ubound(xTempData)-2)
			for xIdx=0 to ubound(xWKData)
				If IsNull(xTempData(xIdx+2)) Then
					xWKData(xIdx)=""
				Else
					xWKData(xIdx)=xTempData(xIdx+2)
				End If
			next
			xSql = ""
			if SESSION("Wk_ComType")=3 then
				xSql = "SELECT * FROM M_FDB商品情報_品質一般_企業 "
				xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
			else
				xSql = "SELECT * FROM M_FDB商品情報_品質一般 "
				xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
			end if
			xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
			xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
			xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"	
			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
			select case xResult
			case SQL_NG			'異常終了
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				exit function	
			case SQL_DATA_NONE	'データ無し
			case SQL_SUCCESS	'データ有り
				ReDim xMastData(ubound(xData,1)-2)
				for xIdx=0 to ubound(xData,1)-2
					If IsNull(xData(xIdx,0)) Then
						xMastData(xIdx)=""
					Else
						xMastData(xIdx)=xData(xIdx,0)
					End If
				next
				'一応チェックのため
				if ubound(xMastData) = ubound(xWKData) then
					for xIdx=0 to ubound(xMastData)
'						if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
							if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
								xInsertFlg = true
								exit for
							end if
'						end if
					next
				else
					exit Function
				end if
			end select
		end select
	end if
	
	'⑩品質詳細
	if Not xInsertFlg then
		xSql = "SELECT * FROM WM_FDB商品情報_品質詳細 "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function	
		case SQL_DATA_NONE	'データ無し
		case SQL_SUCCESS	'データ有り
			ReDim xTempData(ubound(xData,1)-2)
			for xIdx=0 to ubound(xData,1)-2
				xTempData(xIdx)=xData(xIdx,0)
			next
			ReDim xWKData(ubound(xTempData)-2)
			for xIdx=0 to ubound(xWKData)
				If IsNull(xTempData(xIdx+2)) Then
					xWKData(xIdx)=""
				Else
					xWKData(xIdx)=xTempData(xIdx+2)
				End If
			next
			xSql = ""
			if SESSION("Wk_ComType")=3 then
				xSql = "SELECT * FROM M_FDB商品情報_品質詳細_企業 "
				xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
			else
				xSql = "SELECT * FROM M_FDB商品情報_品質詳細 "
				xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
			end if
			xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
			xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
			xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
			select case xResult
			case SQL_NG			'異常終了
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				exit function	
			case SQL_DATA_NONE	'データ無し
			case SQL_SUCCESS	'データ有り
				ReDim xMastData(ubound(xData,1)-2)
				for xIdx=0 to ubound(xData,1)-2
					If IsNull(xData(xIdx,0)) Then
						xMastData(xIdx)=""
					Else
						xMastData(xIdx)=xData(xIdx,0)
					End If
				next
				'一応チェックのため
				if ubound(xMastData) = ubound(xWKData) then
					for xIdx=0 to ubound(xMastData)
'						if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
							if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
								xInsertFlg = true
								exit for
							end if
'						end if
					next
				else
					exit Function
				end if
			end select
		end select
	end if
'---- add start (Rev 10.9.9) by kanda ----
	'⑪品質詳細2
	if Not xInsertFlg then
		xSql = "SELECT * FROM WM_FDB商品情報_品質詳細2 "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function	
		case SQL_DATA_NONE	'データ無し
		case SQL_SUCCESS	'データ有り
			ReDim xTempData(ubound(xData,1)-2)
			for xIdx=0 to ubound(xData,1)-2
				xTempData(xIdx)=xData(xIdx,0)
			next
			ReDim xWKData(ubound(xTempData)-2)
			for xIdx=0 to ubound(xWKData)
				If IsNull(xTempData(xIdx+2)) Then
					xWKData(xIdx)=""
				Else
					xWKData(xIdx)=xTempData(xIdx+2)
				End If
			next
			xSql = ""
			if SESSION("Wk_ComType")=3 then
				xSql = "SELECT * FROM M_FDB商品情報_品質詳細2_企業 "
				xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
			else
				xSql = "SELECT * FROM M_FDB商品情報_品質詳細2 "
				xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
			end if
			xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
			xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
			xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
			select case xResult
			case SQL_NG			'異常終了
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				exit function	
			case SQL_DATA_NONE	'データ無し
			case SQL_SUCCESS	'データ有り
				ReDim xMastData(ubound(xData,1)-2)
				for xIdx=0 to ubound(xData,1)-2
					If IsNull(xData(xIdx,0)) Then
						xMastData(xIdx)=""
					Else
						xMastData(xIdx)=xData(xIdx,0)
					End If
				next
				'一応チェックのため
				if ubound(xMastData) = ubound(xWKData) then
					for xIdx=0 to ubound(xMastData)
'						if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
							if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
								xInsertFlg = true
								exit for
							end if
'						end if
					next
				else
					exit Function
				end if
			end select
		end select
	end if

	'⑫内訳情報
	If Not xInsertFlg Then
		xSql = "SELECT * FROM WM_FDB内訳情報 "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,False)
		Select Case xResult
		Case SQL_NG			'異常終了
			objConn.RollbackTrans
			Call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			Exit Function
		Case SQL_DATA_NONE	'データ無し
		Case SQL_SUCCESS	'データ有り
			For xCnt = 0 To Ubound(xData,2)
				ReDim xTempData(ubound(xData,1)-3)
				For xIdx=0 To Ubound(xData,1)-3
					xTempData(xIdx)=xData(xIdx,xCnt)
				Next
				ReDim xWKData(Ubound(xTempData)-2)
				For xIdx=0 To Ubound(xWKData)
					If IsNull(xTempData(xIdx+2)) Then
						xWKData(xIdx)=""
					Else
						xWKData(xIdx)=xTempData(xIdx+2)
					End If
				Next
				xSql = ""
				If SESSION("Wk_ComType")=3 Then
					xSql = xSql & "SELECT * FROM M_FDB内訳情報_企業 "
					xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
				Else
					xSql = xSql & "SELECT * FROM M_FDB内訳情報 "
					xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
				End If
				xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
				xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
				xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
				xSql = xSql & " AND 内訳商品のメーカープライベートコード = '" & xWKData(5) & "'"
				xResult = cfMkArraySearchData(xSql,xTemp,xData2,false)
				Select Case xResult
				Case SQL_NG			'異常終了
					objConn.RollbackTrans
					Call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
					Exit Function	
				Case SQL_DATA_NONE	'データ無し
				Case SQL_SUCCESS	'データ有り
					ReDim xMastData(Ubound(xData2,1)-3)
					For xIdx=0 To Ubound(xData2,1)-3
						If IsNull(xData2(xIdx,0)) Then
							xMastData(xIdx)=""
						Else
							xMastData(xIdx)=xData2(xIdx,0)
						End If
					Next
					'一応チェックのため
					If Ubound(xMastData) = Ubound(xWKData) Then
						For xIdx=0 To Ubound(xMastData)
							If Cstr(xMastData(xIdx))<>Cstr(xWKData(xIdx)) Then
								xInsertFlg = True
								Exit For
							End If
						Next
					Else
						Exit Function
					End If
				End Select
			Next
		End Select
	End If
'---- add end   (Rev 10.9.9) by kanda ----

	'⑬画像情報
	if Not xInsertFlg then
'---- chg start (Rev 10.9.9) by kanda ----　画像区分毎にﾃﾞｰﾀﾁｪｯｸ
'		xSql = "SELECT * FROM WM_FDB画像情報 "
'		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
'		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
'		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
'		select case xResult
'		case SQL_NG			'異常終了
'			objConn.RollbackTrans
'			call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
'			exit function
'		case SQL_DATA_NONE	'データ無し
'			if SESSION("Wk_ComType")=3 then
'				xSql = "DELETE FROM M_FDB画像情報_企業 "
'				xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
'			else
'				xSql = "DELETE FROM M_FDB画像情報 "
'				xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
'			end if
'			xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
'			xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
'			xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
'			objConn.execute xSql
'			if err<>0 then
'				objConn.RollbackTrans
'				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
'				exit function
'			end if
'		case SQL_SUCCESS	'データ有り
'			ReDim xTempData(ubound(xData,1)-3)
'			for xIdx=0 to ubound(xData,1)-3
'				xTempData(xIdx)=xData(xIdx,0)
'			next
'			ReDim xWKData(ubound(xTempData)-2)
'			for xIdx=0 to ubound(xWKData)
'				xWKData(xIdx)=xTempData(xIdx+2)
'			next
'			xSql = ""
'			if SESSION("Wk_ComType")=3 then
'				xSql = "SELECT * FROM M_FDB画像情報_企業 "
'				xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
'			else
'				xSql = "SELECT * FROM M_FDB画像情報 "
'				xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
'			end if
'			xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
'			xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
'			xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"	
'			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
'			select case xResult
'			case SQL_NG			'異常終了
'				objConn.RollbackTrans
'				call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
'				exit function	
'			case SQL_DATA_NONE	'データ無し
'			case SQL_SUCCESS	'データ有り
'				ReDim xMastData(ubound(xData,1)-3)
'				for xIdx=0 to ubound(xData,1)-3
'					xMastData(xIdx)=xData(xIdx,0)
'				next
'				'一応チェックのため
'				if ubound(xMastData) = ubound(xWKData) then
'					for xIdx=0 to ubound(xMastData)
'						if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
'							if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
'								xInsertFlg = true
'								exit for
'							end if
'						end if
'					next
'				else
'					exit Function
'				end if
'			end select
		For xCnt = 0 To Ubound(apGazoKbn,1)
			xSql = ""
			xSql = xSql & " SELECT * FROM WM_FDB画像情報"
			xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & " AND 作成日時    = '" & agstrWkTime & "'"
			xSql = xSql & " AND 画像区分    = '" & apGazoKbn(xCnt) & "'"
			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
			Select Case xResult
			Case SQL_NG			'異常終了
				objConn.RollbackTrans
				Call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				Exit Function
			Case SQL_DATA_NONE	'データ無し
			Case SQL_SUCCESS	'データ有り
				'ﾜｰｸﾃﾞｰﾀｾｯﾄ
				ReDim xTempData(Ubound(xData,1)-3)
				For xIdx=0 To Ubound(xData,1)-3
					xTempData(xIdx)=xData(xIdx,0)
				Next
				ReDim xWKData(Ubound(xTempData,1)-2)
				For xIdx=0 To Ubound(xWKData,1)
					If IsNull(xTempData(xIdx+2)) Then
						xWKData(xIdx)=""
					Else
						xWKData(xIdx)=xTempData(xIdx+2)
					End If
				Next
				'ﾏｽﾀﾃﾞｰﾀ取得
				xSql = ""
				If SESSION("Wk_ComType")=3 Then
					xSql = "SELECT * FROM M_FDB画像情報_企業 "
					xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
				Else
					xSql = "SELECT * FROM M_FDB画像情報 "
					xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
				End If
				xSql = xSql & " AND ﾒｰｶｰｺｰﾄﾞ         = '" & agstrMakerCD & "'"
				xSql = xSql & " AND ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = '" & agstrMakerPrvCD & "'"
				xSql = xSql & " AND 共通商品ｺｰﾄﾞ     = '" & agstrCmGoodsCD & "'"
				xSql = xSql & " AND 画像区分         = '" & apGazoKbn(xCnt) & "'"
				xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
				Select Case xResult
				Case SQL_NG			'異常終了
					objConn.RollbackTrans
					Call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
					Exit Function	
				Case SQL_DATA_NONE	'データ無し
				Case SQL_SUCCESS	'データ有り
					ReDim xMastData(Ubound(xData,1)-3)
					For xIdx=0 To Ubound(xData,1)-3
						If IsNull(xData(xIdx,0)) Then
							xMastData(xIdx)=""
						Else
							xMastData(xIdx)=xData(xIdx,0)
						End If
					Next
					'一応チェックのため
					If Ubound(xMastData,1) = Ubound(xWKData,1) Then
						For xIdx=0 To Ubound(xMastData,1)
							If Cstr(xMastData(xIdx)) <> Cstr(xWKData(xIdx)) Then
								xInsertFlg = True
								Exit For
							End If
						Next
					Else
						Exit Function
					End If
				End Select
			End Select
		Next
'		end select
'---- chg end   (Rev 10.9.9) by kanda ----
	end if

	'⑭ASPIT使用期間
	if Not xInsertFlg then
		xSql = "SELECT * FROM WM_FDBASPIT使用期間 "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function	
		case SQL_DATA_NONE	'データ無し
			if SESSION("Wk_ComType")=3 then
				xSql = "INSERT INTO M_FDBASPIT使用期間_企業 "
			else
				xSql = "INSERT INTO M_FDBASPIT使用期間 "
			end if
			xSql = xSql & "SELECT "
			xSql = xSql & "業者CD, メーカーコード, メーカープライベートコード, 共通商品コード, "
			xSql = xSql & "'" & left(agstrWkTime,10) & "', '9999/99/99',添付ファイル備考,添付ファイル,添付ファイル_拡張子, ﾕｰｻﾞID, 更新日付 "
		    xSql = xSql & "FROM WM_FDBASPIT使用期間 WHERE SESSIONID = '" & Session.SessionID & "' "
			xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				exit function
			end if
			'L_ﾛｸﾞに登録
			call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		case SQL_SUCCESS	'データ有り
			ReDim xTempData(ubound(xData,1)-2)
			for xIdx=0 to ubound(xData,1)-2
				xTempData(xIdx)=xData(xIdx,0)
			next
			ReDim xWKData(ubound(xTempData)-2)
			for xIdx=0 to ubound(xWKData)
				If IsNull(xTempData(xIdx+2)) Then
					xWKData(xIdx)=""
				Else
					xWKData(xIdx)=xTempData(xIdx+2)
				End If
			next
			xSql = ""
			if SESSION("Wk_ComType")=3 then
				xSql = "SELECT * FROM M_FDBASPIT使用期間_企業 "
				xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
			else
				xSql = "SELECT * FROM M_FDBASPIT使用期間 "
				xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
			end if
			xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
			xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
			xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"	
			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
			select case xResult
			case SQL_NG			'異常終了
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				exit function	
			case SQL_DATA_NONE	'データ無し
			case SQL_SUCCESS	'データ有り
				ReDim xMastData(ubound(xData,1)-2)
				for xIdx=0 to ubound(xData,1)-2
					If IsNull(xData(xIdx,0)) Then
						xMastData(xIdx)=""
					Else
						xMastData(xIdx)=xData(xIdx,0)
					End If
				next
				'一応チェックのため
				if ubound(xMastData) = ubound(xWKData) then
					for xIdx=0 to ubound(xMastData)
'						if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
							if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
								xInsertFlg = true
								exit for
							end if
'						end if
					next
				else
					exit Function
				end if
			end select
		end select
	end if

	'⑮ﾒｰｶｰ登録商品
	if Not xInsertFlg then
		if cstr(SESSION("wk_ComType")) = CON_MAKERKBN or agKanrenUserID<>"" then
			xSql = "SELECT * FROM WM_FDBﾒｰｶｰ登録商品_IN "
			xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
			xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
			select case xResult
			case SQL_NG			'異常終了
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				exit function	
			case SQL_DATA_NONE	'データ無し
			case SQL_SUCCESS	'データ有り
				ReDim xTempData(ubound(xData,1)-3)
				for xIdx=0 to ubound(xData,1)-3
					xTempData(xIdx)=xData(xIdx,0)
				next
				ReDim xWKData(ubound(xTempData)-2)
				for xIdx=0 to ubound(xWKData)
					If IsNull(xTempData(xIdx+2)) Then
						xWKData(xIdx)=""
					Else
						xWKData(xIdx)=xTempData(xIdx+2)
					End If
				next
				xSql = ""
				xSql = "SELECT * FROM M_FDBﾒｰｶｰ登録商品_IN "
				xSql = xSql & "WHERE ASPITﾒｰｶｰCD=" & agstrGyosyaCd
				xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
				xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
				xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"	
				xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
				select case xResult
				case SQL_NG			'異常終了
					objConn.RollbackTrans
					call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
					exit function	
				case SQL_DATA_NONE	'データ無し
				case SQL_SUCCESS	'データ有り
					ReDim xMastData(ubound(xData,1)-3)
					for xIdx=0 to ubound(xData,1)-3
						If IsNull(xData(xIdx,0)) Then
							xMastData(xIdx)=""
						Else
							xMastData(xIdx)=xData(xIdx,0)
						End If
					next
					'一応チェックのため
					if ubound(xMastData) = ubound(xWKData) then
						for xIdx=0 to ubound(xMastData)
'							if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
								if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
									xInsertFlg = true
									exit for
								end if
'							end if
						next
					else
						exit Function
					end if
				end select	
			end select
		end if
	end if
	
	'⑯公開商品設定
	if Not xInsertFlg then
		if cstr(SESSION("wk_ComType")) = CON_MAKERKBN or agKanrenUserID<>"" then
			xSql = "SELECT * FROM WM_FDB公開商品設定 "
			xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
			xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
			select case xResult
			case SQL_NG			'異常終了
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				exit function	
			case SQL_DATA_NONE	'データ無し
			case SQL_SUCCESS	'データ有り
				ReDim xTempData(ubound(xData,1)-3)
				for xIdx=0 to ubound(xData,1)-3
					xTempData(xIdx)=xData(xIdx,0)
				next
				ReDim xWKData(ubound(xTempData)-2)
				for xIdx=0 to ubound(xWKData)
					If IsNull(xTempData(xIdx+2)) Then
						xWKData(xIdx)=""
					Else
						xWKData(xIdx)=xTempData(xIdx+2)
					End If
				next
				xSql = ""
				xSql = "SELECT * FROM M_FDB公開商品設定 "
				xSql = xSql & "WHERE 業者CD=0 AND 企業CD=0 "
				xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
				xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
				xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"	
				xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
				select case xResult
				case SQL_NG			'異常終了
					objConn.RollbackTrans
					call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
					exit function	
				case SQL_DATA_NONE	'データ無し
				case SQL_SUCCESS	'データ有り
					ReDim xMastData(ubound(xData,1)-3)
					for xIdx=0 to ubound(xData,1)-3
						If IsNull(xData(xIdx,0)) Then
							xMastData(xIdx)=""
						Else
							xMastData(xIdx)=xData(xIdx,0)
						End If
					next
					'一応チェックのため
					if ubound(xMastData) = ubound(xWKData) then
						for xIdx=0 to ubound(xMastData)
'							if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
								if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
									xInsertFlg = true
									exit for
								end if
'							end if
						next
					else
						exit Function
					end if
				end select	
			end select	
		end if
	end if
	
	'履歴登録
	If xInsertFlg Then
		If Not afInsertRireki() Then
			Exit Function
		End If
	End If
	
	'ワークデータをマスタに登録
	
	'①商品基本
	xSql = "SELECT * FROM WM_FDB商品情報_商品基本他 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		exit function	
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'データ有り
		'いったんDelete
		xSql = ""
		if SESSION("Wk_ComType")=3 then
			xSql = "DELETE FROM M_FDB商品情報_商品基本他_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB商品情報_商品基本他 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if	
		xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
		xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		'登録
		xSql = ""
		if SESSION("Wk_ComType")=3 then
			xSql = "INSERT INTO M_FDB商品情報_商品基本他_企業 "
		else
			xSql = "INSERT INTO M_FDB商品情報_商品基本他 "
		end if
		xSql = xSql & "SELECT 業者CD,メーカーコード,メーカープライベートコード,共通商品コード,"
		xSql = xSql & "メーカーコード区分, 情報提供者ＧＬＮ, 情報受領者ＧＬＮ, [メーカーコード（代表メーカーコード）], ＧＴＩＮ, 次下位層ＧＴＩＮ, 次下位層アイテム数," 
		xSql = xSql & "最下位層ＧＴＩＮ, 以前のＧＴＩＮ, [ＪＩＣＦＳコード（標準分類）], [GPC（グローバル商品分類コード）], 同一JAN存在数, "
		xSql = xSql & "商品コード種別, ソースマーキングの有無, [標準・短縮識別区分], [単品（個装）・集合包装識別区分], 内訳レコードの有無区分," 
		xSql = xSql & "内訳レコード登録完了フラグ, 商品種別識別区分, [単品（個装）入数], 内容量, 内容量単位コード, "
		xSql = xSql & "[容器形態コード（内容物容器形態）], [容器形態コード（外装容器形態）], 保存時温度帯区分, [保存時最高温度（℃）（メーカー）], "
		xSql = xSql & "[保存時最低温度（℃）（メーカー）], [賞味・消費区分], 品質保証期間値, 品質保証期間単位コード, [商品サイズ＜幅＞], "
		xSql = xSql & "[商品サイズ＜高さ＞], [商品サイズ＜奥行＞], 商品サイズ単位, 総重量, 総重量単位コード, 固形量, 固形量単位コード, 容積," 
		xSql = xSql & "[商品特徴（フル）], [商品特徴（概要）], [商品特徴（短）], 輸入国産区分, 登録内容区分, 関連商品区分, 関連商品共通商品コード," 
		xSql = xSql & "関連商品プライベートコード, [PB/NB分類コード], 販売エリア, 販売チャンネル, 内訳商品数, "
		xSql = xSql & "[内包商品コード（プライベートコード）], [内包商品コード（共通商品コード）], [メーカー出荷単位（商品情報）]," 
		xSql = xSql & "店頭販売単位フラグ, 物流単位フラグ, 決済単位フラグ, 販売対象国コード, 販売対象地域コード, [定貫/不定貫フラグ], ＣＦ投入量," 
		xSql = xSql & "[取り扱い注意（危険物等）区分], 基本情報の更新日, メーカー発売日, メーカー終売日, 新規登録日付, 最新変更日付, 削除日付, "
		xSql = xSql & "情報公開可能年月日, [メーカー名（正式メーカー名）], [メーカー名（正式メーカーカナ名）], [商品名－短縮メーカー名], "
		xSql = xSql & "[商品カナ名－短縮メーカー名], メーカー正式商品名, [メーカー正式商品名（カナ）], [商品名（漢字）], [商品名・長], [商品名・短]," 
		xSql = xSql & "[商品カナ名・長], [商品カナ名・短], レシート名, [ブランド名（漢字）], [ブランド名（カナ）], [サブブランド名（漢字）], "
		xSql = xSql & "商品グループ, 変更内容, [IF/DB登録許可区分], ﾚｺｰﾄﾞ連番, [登録・更新・削除区分], ﾕｰｻﾞID, 更新日付 "
		xSql = xSql & "FROM WM_FDB商品情報_商品基本他 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select
	
	'②ITF情報
	xSql = "SELECT * FROM WM_FDBITF情報 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		exit function	
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'データ有り
		'いったんDelete
		xSql = ""
		if SESSION("Wk_ComType")=3 then
			xSql = "DELETE FROM M_FDBITF情報_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDBITF情報 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
		xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		if SESSION("Wk_ComType")=3 then
			xSql = "INSERT INTO M_FDBITF情報_企業 "
		else
			xSql = "INSERT INTO M_FDBITF情報 "
		end if
		xSql = xSql & "SELECT "
		xSql = xSql & "業者CD, ITFコード, メーカーコード区分, メーカーコード, メーカープライベートコード, 共通商品コード, ＳＤＰコード, "
		xSql = xSql & "[ＪＡＮ＋荷姿], ＩＴＦコード識別区分, ソースマーキングの有無, 酒類識別区分, [メーカー正式商品名（カナ）], [商品名・長]," 
		xSql = xSql & "[商品カナ名・長], [商品名・短], メーカー希望小売価格, 新価格, 希望小売価格切替日付, 新価格適用日, 空容器保証金単価, "
		xSql = xSql & "空瓶保証金単価, 空容器保証金単価切替日, 請求書表示入数, [パック（中装）ＧＴＩＮ], [パック（中装）次下位層ＧＴＩＮ], "
		xSql = xSql & "[パック（中装）単品入数], [パック（中装）サイズ（縦）], [パック（中装）サイズ（横）], [パック（中装）サイズ（高さ）],"
		xSql = xSql & "[パック（中装）包装区分], [パック（中装）重量], [パック（中装）容積], [パック（中装）プライベートコード]," 
		xSql = xSql & "[パック（中装）共通商品コード], [パック（中装）旧ＧＴＩＮ], [パック（中装）旧共通商品コード], "
		xSql = xSql & "[パック（中装）メーカー出荷単位], [パック（中装）印字フラグ], [ケース（外装）ＧＴＩＮ], [ケース（外装）次下位層ＧＴＩＮ]," 
		xSql = xSql & "[ケース（外装）単品入数], [ケース（外装）サイズ（縦）], [ケース（外装）サイズ（横）], [ケース（外装）サイズ（高さ）]," 
		xSql = xSql & "[ケース（外装）重量], [ケース（外装）容積], [ケース（外装）プライベートコード], [ケース（外装）共通商品コード], "
		xSql = xSql & "[ケース（外装）旧ＧＴＩＮ], [ケース（外装）旧共通商品コード], [ケース（外装）メーカー出荷単位], [ケース（外装）印字フラグ]," 
		xSql = xSql & "[梱（バンド掛・半裁品）ＧＴＩＮ], [梱（バンド掛・半裁品）次下位層ＧＴＩＮ], [梱（バンド掛・半裁品）単品入数], "
		xSql = xSql & "[梱（バンド掛・半裁品）サイズ（縦）], [梱（バンド掛・半裁品）サイズ（横）], [梱（バンド掛・半裁品）サイズ（高さ）]," 
		xSql = xSql & "[梱（バンド掛・半裁品）重量], [梱（バンド掛・半裁品）容積], [梱（バンド掛・半裁品）プライベートコード], "
		xSql = xSql & "[梱（バンド掛・半裁品）共通商品コード], [梱（バンド掛・半裁品）旧ＧＴＩＮ], [梱（バンド掛・半裁品）旧共通商品コード], "
		xSql = xSql & "[梱（バンド掛・半裁品）メーカー出荷単位], [梱（バンド掛・半裁品）印字フラグ], [バンド掛・半裁品区分], パレットＧＴＩＮ," 
		xSql = xSql & "パレット次下位層ＧＴＩＮ, パレット単品入数, [パレットサイズ（縦）], [パレットサイズ（横）], [パレットサイズ（高さ）]," 
		xSql = xSql & "パレット重量, パレット容積, パレットプライベートコード, パレット旧ＧＴＩＮ, [使用パレットサイズ－縦], "
		xSql = xSql & "[使用パレットサイズ－横], 使用パレット種類, パレット段数, ハイ組み, メーカーパレット才数, パレット当たり積載数量," 
		xSql = xSql & "パレットメーカー出荷単位, パレット印字フラグ, 新規登録日付, 最新変更日付, 削除日付, 情報公開可能年月日, "
		xSql = xSql & "[単品（個装）プライベートコード], [単品（個装）共通商品コード], レコード連番, [登録・更新・削除区分], ﾕｰｻﾞID, 更新日付 "
		xSql = xSql & "FROM WM_FDBITF情報 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select
	
	'③ｱﾚﾙｹﾞﾝ他
	xSql = "SELECT * FROM WM_FDB商品情報_ｱﾚﾙｹﾞﾝ他 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		exit function	
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'データ有り
		'いったんDelete
		xSql = ""
		if SESSION("Wk_ComType")=3 then
			xSql = "DELETE FROM M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB商品情報_ｱﾚﾙｹﾞﾝ他 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
		xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		if SESSION("Wk_ComType")=3 then
			xSql = "INSERT INTO M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_企業 "
		else
			xSql = "INSERT INTO M_FDB商品情報_ｱﾚﾙｹﾞﾝ他 "
		end if
		xSql = xSql & "SELECT "
		xSql = xSql & "業者CD, メーカーコード, メーカープライベートコード, 共通商品コード, [アレルギー物質：小麦], [アレルギー物質：そば], "
		xSql = xSql & "[アレルギー物質：卵], [アレルギー物質：乳], [アレルギー物質：落花生], 推奨以下のアレルギー物質確認実施, "
		xSql = xSql & "[アレルギー物質：あわび], [アレルギー物質：いか], [アレルギー物質：いくら], [アレルギー物質：えび], "
		xSql = xSql & "[アレルギー物質：オレンジ], [アレルギー物質：かに], [アレルギー物質：キウイフルーツ], [アレルギー物質：牛肉]," 
		xSql = xSql & "[アレルギー物質：くるみ], [アレルギー物質：さけ], [アレルギー物質：さば], [アレルギー物質：大豆], [アレルギー物質：鶏肉]," 
		xSql = xSql & "[アレルギー物質：豚肉], [アレルギー物質：まつたけ], [アレルギー物質：もも], [アレルギー物質：やまいも], "
		xSql = xSql & "[アレルギー物質：りんご], [アレルギー物質：ゼラチン], [アレルギー物質：バナナ], [アレルギー物質：魚介類]," 
		xSql = xSql & "主原料の遺伝子組み換え区分, 主原料の遺伝子組み換え表示の有無, 主原料の遺伝子組み換え義務表示, ﾕｰｻﾞID, 更新日付 "
		xSql = xSql & "FROM WM_FDB商品情報_ｱﾚﾙｹﾞﾝ他 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select
	
	
	'④価格他
	xSql = "SELECT * FROM WM_FDB商品情報_価格他 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		exit function	
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'データ有り
		'いったんDelete
		xSql = ""
		if SESSION("Wk_ComType")=3 then
			xSql = "DELETE FROM M_FDB商品情報_価格他_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB商品情報_価格他 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
		xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		if SESSION("Wk_ComType")=3 then
			xSql = "INSERT INTO M_FDB商品情報_価格他_企業 "
		else
			xSql = "INSERT INTO M_FDB商品情報_価格他 "
		end if
		xSql = xSql & "SELECT "
		xSql = xSql & "業者CD, メーカーコード, メーカープライベートコード, 共通商品コード, ユニット容量, ユニット単位コード, 消費税区分, "
		xSql = xSql & "消費税率, [tax agency code], メーカー希望小売価格区分, メーカー希望小売価格本体総額区分, メーカー希望小売価格, 新価格," 
		xSql = xSql & "希望小売価格切替日付, 新価格適用日, 空容器保証金単価, 空容器保証金単価切替日, 仕切価格, 二次卸価格, 三次卸価格, "
		xSql = xSql & "倉入れ条件, 二次直送条件, 三次直送条件, 小売直送条件, 条件単位, [納価・条件情報の更新日], 酒類識別区分, 酒類分類, 単品容量," 
		xSql = xSql & "アルコール分, ワインカラー, ワイン原産地, ワイン分類, エキス分, 製法品質表示コード, 製法品質内訳コード, 日本酒度, 酸度, "
		xSql = xSql & "都道府県コード, 酒類味分類, 清酒麹米名, 清酒麹米歩合, 清酒掛米名, 清酒掛米歩合, 清酒濃淡度区分, 洋酒分類, 調理方法有無区分," 
		xSql = xSql & "揚げる, 電子レンジ, フライパン, コンベクションオーブン, 湯煎, 蒸す, 煮る, オーブントースター, 自然解凍, 流水解凍, "
		xSql = xSql & "冷蔵庫解凍, 希釈, ﾕｰｻﾞID, 更新日付 "
		xSql = xSql & "FROM WM_FDB商品情報_価格他 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select
	
	'⑤計算用栄養成分
	xSql = "SELECT * FROM WM_FDB商品情報_計算用栄養成分 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		exit function	
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'データ有り
		'いったんDelete
		xSql = ""
		if SESSION("Wk_ComType")=3 then
			xSql = "DELETE FROM M_FDB商品情報_計算用栄養成分_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB商品情報_計算用栄養成分 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
		xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		if SESSION("Wk_ComType")=3 then
			xSql = "INSERT INTO M_FDB商品情報_計算用栄養成分_企業 "
		else
			xSql = "INSERT INTO M_FDB商品情報_計算用栄養成分 "
		end if
		xSql = xSql & "SELECT "
		xSql = xSql & "業者CD, メーカーコード, メーカープライベートコード, 共通商品コード, [計算用栄養成分：分析・計算単位], "
		xSql = xSql & "[計算用栄養成分：分析・計算区分（栄養表示基準５項目）], [計算用栄養成分：エネルギー（ｋｃａｌ）], "
		xSql = xSql & "[計算用栄養成分：たんぱく質（ｇ）], [計算用栄養成分：脂質（ｇ）], [計算用栄養成分：炭水化物（ｇ）]," 
		xSql = xSql & "[計算用栄養成分：ナトリウム（ｍｇ）], [計算用栄養成分：分析・計算区分（栄養表示基準５項目以外）], "
		xSql = xSql & "[計算用栄養成分：灰分（ｇ）], [計算用栄養成分：カリウム（ｍｇ）], [計算用栄養成分：カルシウム（ｍｇ）]," 
		xSql = xSql & "[計算用栄養成分：マグネシウム（ｍｇ）], [計算用栄養成分：リン（ｍｇ）], [計算用栄養成分：鉄（ｍｇ）], "
		xSql = xSql & "[計算用栄養成分：亜鉛（ｍｇ）], [計算用栄養成分：銅（ｍｇ）], [計算用栄養成分：マンガン（ｍｇ）], "
		xSql = xSql & "[計算用栄養成分：ビタミンＡ（μｇ）], [計算用栄養成分：レチノール（μｇ）], [計算用栄養成分：α－カロテン（μｇ）], "
		xSql = xSql & "[計算用栄養成分：β－カロテン（μｇ）], [計算用栄養成分：クリプトキサンチン（μｇ）], "
		xSql = xSql & "[計算用栄養成分：β－カロテン当量（μｇ）], [計算用栄養成分：レチノール当量（μｇ）], "
		xSql = xSql & "[計算用栄養成分：ビタミンＤ（μｇ）], [計算用栄養成分：ビタミンＥ（ｍｇ）], [計算用栄養成分：α－トコフェロール（ｍｇ）], "
		xSql = xSql & "[計算用栄養成分：β－トコフェロール（ｍｇ）], [計算用栄養成分：γ－トコフェロール（ｍｇ）], "
		xSql = xSql & "[計算用栄養成分：δ－トコフェロール（ｍｇ）], [計算用栄養成分：ビタミンＫ（μｇ）], "
		xSql = xSql & "[計算用栄養成分：ビタミンＢ１（ｍｇ）], [計算用栄養成分：ビタミンＢ２（ｍｇ）], [計算用栄養成分：ナイアシン（ｍｇ）], "
		xSql = xSql & "[計算用栄養成分：ビタミンＢ６（ｍｇ）], [計算用栄養成分：ビタミンＢ１２（μｇ）], [計算用栄養成分：葉酸（μｇ）], "
		xSql = xSql & "[計算用栄養成分：パントテン酸（ｍｇ）], [計算用栄養成分：ビタミンＣ（ｍｇ）], [計算用栄養成分：飽和脂肪酸（ｇ）], "
		xSql = xSql & "[計算用栄養成分：一価不飽和脂肪酸（ｇ）], [計算用栄養成分：多価不飽和脂肪酸（ｇ）], "
		xSql = xSql & "[計算用栄養成分：コレステロール（ｍｇ）], [計算用栄養成分：水溶性食物繊維（ｇ）], "
		xSql = xSql & "[計算用栄養成分：不水溶性食物繊維（ｇ）], [計算用栄養成分：食物繊維総量（ｇ）], [計算用栄養成分：糖質（ｇ）], "
		xSql = xSql & "[計算用栄養成分：食塩相当量（ｇ）], [計算用栄養成分：ショ糖（ｇ）], [計算用栄養成分：クロム（μｇ）], "
		xSql = xSql & "[計算用栄養成分：セレン（μｇ）], [計算用栄養成分：ヨウ素（μｇ）], [計算用栄養成分：ビオチン（μｇ）]," 
		xSql = xSql & "[計算用栄養成分：糖類（ｇ）], ﾕｰｻﾞID, 更新日付 "
		xSql = xSql & "FROM WM_FDB商品情報_計算用栄養成分 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select
	
	'⑥表示1
	xSql = "SELECT * FROM WM_FDB商品情報_表示1 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		exit function	
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'データ有り
		
		if Not xInsertFlg then
			ReDim xTempData(ubound(xData,1)-3)
			for xIdx=0 to ubound(xData,1)-3
				xTempData(xIdx)=xData(xIdx,0)
			next
			ReDim xWKData(ubound(xTempData)-2)
			for xIdx=0 to ubound(xWKData)
				xWKData(xIdx)=xTempData(xIdx+2)
			next
			
			if SESSION("Wk_ComType")=3 then
				xSql = "SELECT * FROM M_FDB商品情報_表示1_企業 "
				xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
			else
				xSql = "SELECT * FROM M_FDB商品情報_表示1 "
				xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
			end if
			xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
			xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
			xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"	
			
			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
			select case xResult
			case SQL_NG			'異常終了
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				exit function	
			case SQL_DATA_NONE	'データ無し
			case SQL_SUCCESS	'データ有り
				ReDim xMastData(ubound(xData,1)-3)
				for xIdx=0 to ubound(xData,1)-3
					xMastData(xIdx)=xData(xIdx,0)
				next
				'一応チェックのため
				if ubound(xMastData) = ubound(xWKData) then
					for xIdx=0 to ubound(xMastData)
						if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
							if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
								xInsertFlg = true
								exit for
							end if
						end if
					next
				else
					exit Function
				end if
			end select
		end if
		'いったんDelete
		if SESSION("Wk_ComType")=3 then
			xSql = "DELETE FROM M_FDB商品情報_表示1_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB商品情報_表示1 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if	
		xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
		xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		if SESSION("Wk_ComType")=3 then
			xSql = "INSERT INTO M_FDB商品情報_表示1_企業 "
		else
			xSql = "INSERT INTO M_FDB商品情報_表示1 "
		end if
		xSql = xSql & "SELECT "
		xSql = xSql & "業者CD, メーカーコード, メーカープライベートコード, 共通商品コード, 容器材質表示の有無, 使用資材, [使用資材（部位名）], "
        xSql = xSql & "製造年月日の表示有無, [賞味期限・消費期限の表示有無], 原産国コード, 原産国, 一括表示の有無, [一括表示：名称区分], "
        xSql = xSql & "[一括表示：名称], [一括表示：原材料名], [一括表示：内容量], [内容量表示（カナ）], [一括表示：固形量], [一括表示：内容総量]," 
        xSql = xSql & "[一括表示：保存方法], [一括表示：原料原産地名], ﾕｰｻﾞID, 更新日付 "
		xSql = xSql & "FROM WM_FDB商品情報_表示1 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select
	
	'⑥表示1
	xSql = "SELECT * FROM WM_FDB商品情報_表示1 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		exit function	
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'データ有り
		'いったんDelete
		if SESSION("Wk_ComType")=3 then
			xSql = "DELETE FROM M_FDB商品情報_表示1_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB商品情報_表示1 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if	
		xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
		xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		if SESSION("Wk_ComType")=3 then
			xSql = "INSERT INTO M_FDB商品情報_表示1_企業 "
		else
			xSql = "INSERT INTO M_FDB商品情報_表示1 "
		end if
		xSql = xSql & "SELECT "
		xSql = xSql & "業者CD, メーカーコード, メーカープライベートコード, 共通商品コード, 容器材質表示の有無, 使用資材, [使用資材（部位名）], "
        xSql = xSql & "製造年月日の表示有無, [賞味期限・消費期限の表示有無], 原産国コード, 原産国, 一括表示の有無, [一括表示：名称区分], "
        xSql = xSql & "[一括表示：名称], [一括表示：原材料名], [一括表示：内容量], [内容量表示（カナ）], [一括表示：固形量], [一括表示：内容総量]," 
        xSql = xSql & "[一括表示：保存方法], [一括表示：原料原産地名], ﾕｰｻﾞID, 更新日付 "
		xSql = xSql & "FROM WM_FDB商品情報_表示1 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select
	
	'⑦表示2
	xSql = "SELECT * FROM WM_FDB商品情報_表示2 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		exit function	
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'データ有り
		'いったんDelete
		xSql = ""
		if SESSION("Wk_ComType")=3 then
			xSql = "DELETE FROM M_FDB商品情報_表示2_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB商品情報_表示2 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
		xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		if SESSION("Wk_ComType")=3 then
			xSql = "INSERT INTO M_FDB商品情報_表示2_企業 "
		else
			xSql = "INSERT INTO M_FDB商品情報_表示2 "
		end if
		xSql = xSql & "SELECT "
		xSql = xSql & "業者CD, メーカーコード, メーカープライベートコード, 共通商品コード, [一括表示：使用上の注意], [一括表示：使用方法], "
        xSql = xSql & "[一括表示：殺菌方法], [一括表示：凍結前加熱の有無], [一括表示：加熱調理の必要性], [一括表示：でん粉含有量], "
        xSql = xSql & "[一括表示：無脂乳固形分], [一括表示：乳脂肪分], [一括表示：期限], [一括表示：その他表示], 産地表示対象原材料の有無," 
        xSql = xSql & "産地表示対象原材料の名称, 産地表示対象原材料の産地, 対象原材料に占める表示産地原材料の割合, ﾕｰｻﾞID, 更新日付 "
		xSql = xSql & "FROM WM_FDB商品情報_表示2 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select
	
	'⑧表示用栄養成分
	xSql = "SELECT * FROM WM_FDB商品情報_表示用栄養成分 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		exit function	
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'データ有り
		'いったんDelete
		xSql = ""
		if SESSION("Wk_ComType")=3 then
			xSql = "DELETE FROM M_FDB商品情報_表示用栄養成分_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB商品情報_表示用栄養成分 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
		xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		if SESSION("Wk_ComType")=3 then
			xSql = "INSERT INTO M_FDB商品情報_表示用栄養成分_企業 "
		else
			xSql = "INSERT INTO M_FDB商品情報_表示用栄養成分 "
		end if
		xSql = xSql & "SELECT "
		xSql = xSql & "業者CD, メーカーコード, メーカープライベートコード, 共通商品コード, 栄養成分表示の有無, 栄養成分強調表示, "
        xSql = xSql & "[表示栄養成分：分析・計算単位], [表示栄養成分：分析・計算区分], [表示栄養成分：エネルギー], [表示栄養成分：たんぱく質]," 
        xSql = xSql & "[表示栄養成分：脂質], [表示栄養成分：炭水化物], [表示栄養成分：ナトリウム], [表示栄養成分：灰分], [表示栄養成分：カリウム]," 
        xSql = xSql & "[表示栄養成分：カルシウム], [表示栄養成分：マグネシウム], [表示栄養成分：リン], [表示栄養成分：鉄], [表示栄養成分：亜鉛], "
        xSql = xSql & "[表示栄養成分：銅], [表示栄養成分：マンガン], [表示栄養成分：ビタミンＡ], [表示栄養成分：レチノール], "
        xSql = xSql & "[表示栄養成分：α－カロテン], [表示栄養成分：β－カロテン], [表示栄養成分：クリプトキサンチン], "
        xSql = xSql & "[表示栄養成分：β－カロテン当量], [表示栄養成分：レチノール当量], [表示栄養成分：ビタミンＤ], [表示栄養成分：ビタミンＥ], "
        xSql = xSql & "[表示栄養成分：α－トコフェロール], [表示栄養成分：β－トコフェロール], [表示栄養成分：γ－トコフェロール], "
        xSql = xSql & "[表示栄養成分：δ－トコフェロール], [表示栄養成分：ビタミンＫ], [表示栄養成分：ビタミンＢ１], [表示栄養成分：ビタミンＢ２], "
        xSql = xSql & "[表示栄養成分：ナイアシン], [表示栄養成分：ビタミンＢ６], [表示栄養成分：ビタミンＢ１２], [表示栄養成分：葉酸], "
        xSql = xSql & "[表示栄養成分：パントテン酸], [表示栄養成分：ビタミンＣ], [表示栄養成分：飽和脂肪酸], [表示栄養成分：一価不飽和脂肪酸]," 
        xSql = xSql & "[表示栄養成分：多価不飽和脂肪酸], [表示栄養成分：コレステロール], [表示栄養成分：水溶性食物繊維], "
        xSql = xSql & "[表示栄養成分：不溶性食物繊維], [表示栄養成分：食物繊維総量], [表示栄養成分：糖質], [表示栄養成分：食塩相当量], "
        xSql = xSql & "[表示栄養成分：ショ糖], [表示栄養成分：クロム], [表示栄養成分：セレン], [表示栄養成分：ヨウ素], [表示栄養成分：ビオチン], "
        xSql = xSql & "[表示栄養成分：糖類], ﾕｰｻﾞID, 更新日付 "
		xSql = xSql & "FROM WM_FDB商品情報_表示用栄養成分 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select
	
	'⑨品質一般
	xSql = "SELECT * FROM WM_FDB商品情報_品質一般 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		exit function	
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'データ有り
		'いったんDelete
		xSql = ""
		if SESSION("Wk_ComType")=3 then
			xSql = "DELETE FROM M_FDB商品情報_品質一般_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB商品情報_品質一般 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
		xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		if SESSION("Wk_ComType")=3 then
			xSql = "INSERT INTO M_FDB商品情報_品質一般_企業 "
		else
			xSql = "INSERT INTO M_FDB商品情報_品質一般 "
		end if
		xSql = xSql & "SELECT "
		xSql = xSql & "業者CD, メーカーコード, メーカープライベートコード, 共通商品コード, 業界カテゴリ分類, 原型バラ単位の重量規定, "
        xSql = xSql & "原型バラ重量, [原型バラサイズ＜幅＞], [原型バラサイズ＜高さ＞], [原型バラサイズ＜奥行＞], 原型バラの単品当たり入数目安, "
        xSql = xSql & "[召し上がり方・利用方法], 製造者名, 製造者住所, 製造者電話番号, 販売者名, 販売者住所, 販売者電話番号, 輸入者名, 輸入者住所," 
        xSql = xSql & "輸入者電話番号, 加工者名, 加工者住所, 消費者問い合わせ先, 品質情報作成承認日, 品質保持剤の有無, [有機・特定栽培表示], "
        'xSql = xSql & "[警告・ＰＬ対応表示], 病者用食品, [妊産婦、授乳婦用調製粉乳], 乳幼児用調製粉乳, 高齢者用食品, 特定保健用食品, 栄養機能食品, "
        xSql = xSql & "[警告・ＰＬ対応表示], 病者用食品, [妊産婦、授乳婦用調製粉乳], 乳幼児用調製粉乳, [えん下困難者用食品（高齢者用食品）], 特定保健用食品, 栄養機能食品, "
        xSql = xSql & "特別用途食品等の商品コメント, ﾕｰｻﾞID, 更新日付 "
		xSql = xSql & "FROM WM_FDB商品情報_品質一般 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select
	
	'⑩品質詳細
	xSql = "SELECT * FROM WM_FDB商品情報_品質詳細 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		exit function	
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'データ有り
		'いったんDelete
		xSql = ""
		if SESSION("Wk_ComType")=3 then
			xSql = "DELETE FROM M_FDB商品情報_品質詳細_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB商品情報_品質詳細 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
		xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		if SESSION("Wk_ComType")=3 then
			xSql = "INSERT INTO M_FDB商品情報_品質詳細_企業 "
		else
			xSql = "INSERT INTO M_FDB商品情報_品質詳細 "
		end if
		xSql = xSql & "SELECT 業者CD,メーカーコード,メーカープライベートコード,共通商品コード,"
		xSql = xSql & "[製造者のＰＬ保険加入内容],[製造工場のアレルゲンコンタミ注意喚起],[販売者のＰＬ保険加入内容],"
		xSql = xSql & "[品質系・栄養情報の更新日],[原材料（個別）],[原材料（個別）の配合比率],[製造工程図],[製造工程図_拡張子],"
		xSql = xSql & "[自社検査室の有無],[品質規格と管理基準],[品質規格と管理基準_拡張子],ﾕｰｻﾞID,更新日付 "
		xSql = xSql & "FROM WM_FDB商品情報_品質詳細 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select

'---- add start (Rev 10.9.9) by kanda ----
	'⑪品質詳細2
	xSql = "SELECT * FROM WM_FDB商品情報_品質詳細2 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		exit function	
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'データ有り
		'いったんDelete
		xSql = ""
		if SESSION("Wk_ComType")=3 then
			xSql = "DELETE FROM M_FDB商品情報_品質詳細2_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB商品情報_品質詳細2 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
		xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		if SESSION("Wk_ComType")=3 then
			xSql = "INSERT INTO M_FDB商品情報_品質詳細2_企業 "
		else
			xSql = "INSERT INTO M_FDB商品情報_品質詳細2 "
		end if
		xSql = xSql & "SELECT 業者CD,メーカーコード,メーカープライベートコード,共通商品コード,"
		xSql = xSql & "期限表示例,販売者ＰＬ保険加入の有無,製造者ＰＬ保険加入の有無,工場名,工場住所,金属探知器の有無,"
		xSql = xSql & "[金属探知器（ＦE）],[金属探知器（ＳＵＳ）],その他異物除去方法,ウエイトチェッカーの有無,"
		xSql = xSql & "アレルギー物質コンタミ可能性の有無,[品質規格（検査項目）],[品質規格（管理基準）],[品質規格（検査頻度）],"
		xSql = xSql & "[製造工程図（文字）],ＡＳＰ規格書システム連携フラグ,ﾕｰｻﾞID,更新日付 "
		xSql = xSql & "FROM WM_FDB商品情報_品質詳細2 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select
	
	'⑪内訳情報
	xSql = "SELECT * FROM WM_FDB内訳情報 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		exit function
	case SQL_DATA_NONE	'データ無し
		if SESSION("Wk_ComType")=3 then
			xSql = "DELETE FROM M_FDB内訳情報_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB内訳情報 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
		xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
	case SQL_SUCCESS	'データ有り
		'いったんDelete
		xSql = ""
		if SESSION("Wk_ComType")=3 then
			xSql = "DELETE FROM M_FDB内訳情報_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB内訳情報 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
		xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		if SESSION("Wk_ComType")=3 then
			xSql = "INSERT INTO M_FDB内訳情報_企業 "
		else
			xSql = "INSERT INTO M_FDB内訳情報 "
		end if
		xSql = xSql & " SELECT 業者CD,メーカーコード区分,メーカーコード,メーカープライベートコード,共通商品コード,"
		xSql = xSql & " 内訳商品のメーカープライベートコード,内訳商品の共通商品コード,個入数,[登録・更新・削除区分],ﾕｰｻﾞID,更新日付"
		xSql = xSql & " FROM WM_FDB内訳情報 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & " AND 作成日時 = '" & agstrWkTime & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select

'---- add end   (Rev 10.9.9) by kanda ----
	
	'⑫画像情報
	xSql = "SELECT * FROM WM_FDB画像情報 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		exit function
	case SQL_DATA_NONE	'データ無し
		if SESSION("Wk_ComType")=3 then
			xSql = "DELETE FROM M_FDB画像情報_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB画像情報 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
		xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
	case SQL_SUCCESS	'データ有り
		'いったんDelete
		xSql = ""
		if SESSION("Wk_ComType")=3 then
			xSql = "DELETE FROM M_FDB画像情報_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB画像情報 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
		xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		if SESSION("Wk_ComType")=3 then
			xSql = "INSERT INTO M_FDB画像情報_企業 "
		else
			xSql = "INSERT INTO M_FDB画像情報 "
		end if
		xSql = xSql & "SELECT 業者CD,メーカーコード区分,メーカーコード,メーカープライベートコード,共通商品コード,画像区分,"
		xSql = xSql & "[棚割サイズ＜幅＞],[棚割サイズ＜高さ＞],[棚割サイズ＜奥行＞],[フック穴位置X],[フック穴位置Y],[フック穴サイズ],"
		xSql = xSql & "[フック穴サイズ単位],[圧縮率＜幅＞],[圧縮率＜高さ＞],[圧縮率＜奥行＞],[上商品重なりサイズ],[下商品重なりサイズ],"
		xSql = xSql & "[重なり形式],[重なり＜幅＞],[重なり＜高さ＞],[重なり＜奥行＞],[重なり単位],[商品説明],[商品画像取込URL],"
		xSql = xSql & "[高精細画像情報],[画像使用上の注意],[画像登録更新日],[画像ファイル],[拡張子],[登録・更新・削除区分],ﾕｰｻﾞID,更新日付 "
		xSql = xSql & "FROM WM_FDB画像情報 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select
	
	'⑬ASPIT使用期間
	xSql = "SELECT * FROM WM_FDBASPIT使用期間 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		exit function	
	case SQL_DATA_NONE	'データ無し
		if SESSION("Wk_ComType")=3 then
			xSql = "INSERT INTO M_FDBASPIT使用期間_企業 "
		else
			xSql = "INSERT INTO M_FDBASPIT使用期間 "
		end if
		xSql = xSql & "SELECT "
		xSql = xSql & "業者CD, メーカーコード, メーカープライベートコード, 共通商品コード, "
		xSql = xSql & "'" & left(agstrWkTime,10) & "', '9999/99/99',添付ファイル備考,添付ファイル,添付ファイル_拡張子, ﾕｰｻﾞID, 更新日付 "
        xSql = xSql & "FROM WM_FDBASPIT使用期間 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	case SQL_SUCCESS	'データ有り
		'いったんDelete
		xSql = ""
		if SESSION("Wk_ComType")=3 then
			xSql = "DELETE FROM M_FDBASPIT使用期間_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDBASPIT使用期間 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
		xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		if SESSION("Wk_ComType")=3 then
			xSql = "INSERT INTO M_FDBASPIT使用期間_企業 "
		else
			xSql = "INSERT INTO M_FDBASPIT使用期間 "
		end if
		xSql = xSql & "SELECT "
		xSql = xSql & "業者CD, メーカーコード, メーカープライベートコード, 共通商品コード, "
		xSql = xSql & "case when ASPIT使用開始日<>'' then ASPIT使用開始日 else '0000/00/00' end, "
        xSql = xSql & "case when ASPIT使用終了日<>'' then ASPIT使用終了日 else '9999/99/99' end, "
		xSql = xSql & "添付ファイル備考, 添付ファイル, 添付ファイル_拡張子, ﾕｰｻﾞID, 更新日付 "
		xSql = xSql & "FROM WM_FDBASPIT使用期間 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select
	
	
	'⑭ﾒｰｶｰ登録商品
	if cstr(SESSION("wk_ComType")) = CON_MAKERKBN or agKanrenUserID<>"" then
		xSql = "SELECT * FROM WM_FDBﾒｰｶｰ登録商品_IN "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function	
		case SQL_DATA_NONE	'データ無し
			xSql = ""
			xSql = "DELETE FROM M_FDBﾒｰｶｰ登録商品_IN "
'chg sta Rev 10.9.9
			If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
				'仕入先ﾛｸﾞｲﾝ時は、ASPITﾒｰｶｰCDを関連CDで
				xSql = xSql & "WHERE ASPITﾒｰｶｰCD=" & agKanrenKigyoCD
			Else
				xSql = xSql & "WHERE ASPITﾒｰｶｰCD=" & SESSION("wk_ComCd")
			End If
'chg end Rev 10.9.9
			xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
			xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
			xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				exit function
			end if
		case SQL_SUCCESS	'データ有り
			'いったんDelete
			xSql = ""
			xSql = "DELETE FROM M_FDBﾒｰｶｰ登録商品_IN "
'chg sta Rev 10.9.9
			If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
				'仕入先ﾛｸﾞｲﾝ時は、ASPITﾒｰｶｰCDを関連CDで
				xSql = xSql & "WHERE ASPITﾒｰｶｰCD=" & agKanrenKigyoCD
			Else
				xSql = xSql & "WHERE ASPITﾒｰｶｰCD=" & SESSION("wk_ComCd")
			End If
'chg end Rev 10.9.9
			xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
			xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
			xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				exit function
			end if
			xSql = "INSERT INTO M_FDBﾒｰｶｰ登録商品_IN "
			xSql = xSql & "SELECT "
			xSql = xSql & "ASPITﾒｰｶｰCD, メーカーコード, メーカープライベートコード, 共通商品コード, "
			xSql = xSql & "指定業者CD, 非公開ﾌﾗｸﾞ, ﾌｧｲﾈｯﾄﾌﾗｸﾞ, 品質非公開ﾌﾗｸﾞ, 価格非公開ﾌﾗｸﾞ, ﾕｰｻﾞID, 更新日付 "
			xSql = xSql & "FROM WM_FDBﾒｰｶｰ登録商品_IN WHERE SESSIONID = '" & Session.SessionID & "' "
			xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				exit function
			end if
			'L_ﾛｸﾞに登録
			call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end select
	end if
	
	'⑮公開商品設定
	if cstr(SESSION("wk_ComType")) = CON_MAKERKBN or agKanrenUserID<>"" then
		xSql = "SELECT * FROM WM_FDB公開商品設定 "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "asShohinUpdate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function	
		case SQL_DATA_NONE	'データ無し
			xSql = ""
			xSql = "DELETE FROM M_FDB公開商品設定 "
'chg sta Rev 10.9.9
'			xSql = xSql & "WHERE 業者CD=0 AND 企業CD=0 "
			xSql = xSql & " WHERE 業者CD = 0"
			If Cstr(SESSION("wk_ComType")) = CON_MAKERKBN Then
				'ﾒｰｶｰﾛｸﾞｲﾝ時
				xSql = xSql & " AND 企業CD = 0"
			End If
'chg end Rev 10.9.9
			xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
			xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
			xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				exit function
			end if
		case SQL_SUCCESS	'データ有り
			'いったんDELETE
			xSql = ""
			xSql = xSql & "DELETE "
			xSql = xSql & "  FROM M_FDB公開商品設定"
'chg sta Rev 10.9.9
'			xSql = xSql & " WHERE 企業CD                     = 0"
'			xSql = xSql & "   AND 仕入先CD                   = 0"
			xSql = xSql & " WHERE 業者CD = 0"
			If Cstr(SESSION("wk_ComType")) = CON_MAKERKBN Then
				'ﾒｰｶｰﾛｸﾞｲﾝ時
				xSql = xSql & "   AND 企業CD = 0"
			End If
'chg end Rev 10.9.9
			xSql = xSql & "   AND 業者CD                     = 0"
			xSql = xSql & "   AND メーカーコード             = '" & agstrMakerCD & "'"
			xSql = xSql & "   AND メーカープライベートコード = '" & agstrMakerPrvCD & "'"
			xSql = xSql & "   AND 共通商品コード             = '" & agstrCmGoodsCD & "'"
			objConn.execute xSql
			If err <> 0 Then
				objConn.RollbackTrans
				Call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				Exit Function
			End If
			xSql = ""
			xSql = xSql & "INSERT INTO M_FDB公開商品設定"
			xSql = xSql & "     ( 仕入先CD"
			xSql = xSql & "     , 企業CD"
			xSql = xSql & "     , 業者CD"
			xSql = xSql & "     , メーカーコード"
			xSql = xSql & "     , メーカープライベートコード"
			xSql = xSql & "     , 共通商品コード"
			xSql = xSql & "     , 品質非公開ﾌﾗｸﾞ"
			xSql = xSql & "     , 価格非公開ﾌﾗｸﾞ"
			xSql = xSql & "     , ﾕｰｻﾞID"
			xSql = xSql & "     , 更新日付 ) "
			xSql = xSql & "SELECT 仕入先CD"
			xSql = xSql & "     , 企業CD"
			xSql = xSql & "     , 業者CD"
			xSql = xSql & "     , メーカーコード"
			xSql = xSql & "     , メーカープライベートコード"
			xSql = xSql & "     , 共通商品コード"
			xSql = xSql & "     , 品質非公開ﾌﾗｸﾞ"
			xSql = xSql & "     , 価格非公開ﾌﾗｸﾞ"
			xSql = xSql & "     , ﾕｰｻﾞID"
			xSql = xSql & "     , 更新日付"
			xSql = xSql & "  FROM WM_FDB公開商品設定"
			xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & "   AND 作成日時  = '" & agstrWkTime & "'"
			objConn.execute xSql
			If err <> 0 Then
				objConn.RollbackTrans
				Call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				Exit Function
			End If
			'L_ﾛｸﾞに登録
			Call csInsLog(0, xSql, 1, ERR.NUMBER, ERR.DESCRIPTION, False)
		end select
	end if
	
	
	'**ﾜｰｸﾃｰﾌﾞﾙ削除
	for xIdx = 0 to 15
		'Rev 9.4.9 ﾒｰｶｰ対応
		if xIdx = 14 and (cstr(SESSION("wk_ComType")) <> CON_MAKERKBN and agKanrenUserID="") then
			exit for
		end if
		xSql = ""
		xSql = "DELETE FROM W" & agTableName(xIdx)
		xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時='" & agstrWkTime & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		end if
	next
	
	objConn.CommitTrans
		
	afInsUpdWorkTtoMasterT = true

End Function
%>

<%
Function afGetKeyData()
'************************************************************************
'*  関数名　　: afGetKeyData() 
'*  版数　　　: 001
'*  機能概要　: ｷｰ項目を取得
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2009/11/18　新規作成  by 橋本
'************************************************************************
	Dim xSql
	Dim xData()
	Dim xTemp
	
	afGetKeyData = false
	
	xSql = "SELECT メーカーコード, メーカープライベートコード, 共通商品コード"
	xSql = xSql & " FROM WM_FDB商品情報_商品基本他"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & agstrWkTime & "'"
	select case cfMkArraySearchData(xSql,xTemp,xData,false)
		case SQL_NG,SQL_DATA_NONE
			call csOutputLogTxt(err.number, "afGetKeyData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		case SQL_SUCCESS
			agstrMakerCD = xData(0,0)
			agstrMakerPrvCD = xData(1,0)
			agstrCmGoodsCD = xData(2,0)
	end select
	
	xSql = "SELECT ITFコード"
	xSql = xSql & " FROM WM_FDBITF情報"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & agstrWkTime & "'"
	select case cfMkArraySearchData(xSql,xTemp,xData,false)
		case SQL_NG
			call csOutputLogTxt(err.number, "afGetKeyData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			afGetKeyData = false
			exit function
		case SQL_DATA_NONE
			agstrITFCD = ""
		case SQL_SUCCESS
			agstrITFCD = xData(0,0)
	end select
	
	afGetKeyData = true
	
End Function
%>

<%
Function afInsertRireki()
'************************************************************************
'*  関数名　　: afInsertRireki() 
'*  版数　　　: 001
'*  機能概要　: 履歴テーブルへInsert
'*  引数　　　: なし
'*  戻り値　　: True:正常 False:異常
'*  備考　　　:
'*  更新履歴　: 2009/11/04 Rev 9.11.4 新規作成  by 橋本
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xCount
	Dim xTempArr()

On Error Resume Next
	
	afInsertRireki = False
	
	If Not  afGetRirekiMAX() Then
		Exit Function
	End If
	
	For xIdx = 0 To 13
		If SESSION("Wk_ComType")=3 then
			xSql = "SELECT * FROM " & agTableName(xIdx) & "_企業 "
			xSql = xSql & " WHERE 企業CD=" & agstrGyosyaCd
		Else
			xSql = "SELECT * FROM " & agTableName(xIdx)
			xSql = xSql & " WHERE 業者CD=" & agstrGyosyaCd
		End If
		xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
		xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
		select case cfMkArraySearchData(xSql,xCount,xTempArr,false)
		case SQL_SUCCESS	
			if SESSION("Wk_ComType")=3 then
				xSql = "INSERT INTO " & agRirekiTableName(xIdx) & "_企業 "
				xSql = xSql & " SELECT '" & agstrWkTime & "',  * FROM " & agTableName(xIdx) & "_企業 "
				xSql = xSql & " WHERE 企業CD=" & agstrGyosyaCd
			else
				xSql = "INSERT INTO " & agRirekiTableName(xIdx)
				xSql = xSql & " SELECT '" & agstrWkTime & "',  * FROM " & agTableName(xIdx)
				xSql = xSql & " WHERE 業者CD=" & agstrGyosyaCd
			end if
			xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
			xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
			xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsertRireki(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
			end if
			'L_ﾛｸﾞに登録
			call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end select
	Next
	
	if cstr(SESSION("wk_ComType")) = CON_MAKERKBN or agKanrenUserID<>"" then
		xSql = "INSERT INTO "  & agRirekiTableName(14)
		xSql = xSql & " SELECT '" & agstrWkTime & "',  * FROM " & agTableName(14)
		xSql = xSql & " WHERE ASPITﾒｰｶｰCD=" & agstrGyosyaCd
		xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
		xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsertRireki(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		exit Function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		
		xSql = "INSERT INTO "  & agRirekiTableName(15)
		xSql = xSql & " SELECT '" & agstrWkTime & "',  * FROM " & agTableName(15)
		xSql = xSql & " WHERE 業者CD=0 AND 企業CD=0 "
		xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
		xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "asInsertRireki(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit function
		End If
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	If Not afDeleteRireki() Then
		Exit Function
	End If
	
	afInsertRireki = True
End Function
%>

<%
Function afDeleteRireki()
'************************************************************************
'*  関数名　　: afDeleteRireki() 
'*  版数　　　: 001
'*  機能概要　: 履歴テーブル削除
'*  引数　　　: なし
'*  戻り値　　: True:正常 False:異常
'*  備考　　　:
'*  更新履歴　: 2009/11/04 Rev 9.11.4 新規作成  by 橋本
'*　　　　　　: 2010/09/09 Rev 10.9.9 5件以上履歴に登録している判断は商品基本他ﾃｰﾌﾞﾙのみに変更　by 神田
'************************************************************************
	Dim xSql
	Dim xCount
	Dim xTempArr()
	Dim xResult
	Dim xIdx
	
	afDeleteRireki = false
	
	on error resume next
'---- chg start (Rev 10.9.9) by kanda ----
'	for xIdx=0 to 13
		if SESSION("Wk_ComType")=3 then
			xSql = "SELECT COUNT(*) FROM " & agRirekiTableName(0) & "_企業"
			xSql = xSql & " WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "SELECT COUNT(*) FROM " & agRirekiTableName(0)
			xSql = xSql & " WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
		xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
	
		xResult = cfMkArraySearchData(xSql,xCount,xTempArr,false)
		select case xResult
		case SQL_NG
			call csOutputLogTxt(err.number, "afDeleteRireki(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			exit Function
		case SQL_DATA_NONE
'			exit for
		case SQL_SUCCESS		
			if cint(xTempArr(0,0))<>0 and cint(xTempArr(0,0))>CON_RIREKI_CNT then
				'履歴に5件以上存在したら全てのﾃｰﾌﾞﾙを削除
				for xIdx=0 to 13
					if SESSION("Wk_ComType")=3 then
						xSql = "DELETE FROM " & agRirekiTableName(xIdx) & "_企業"
						xSql = xSql & " WHERE 変更日付=("
						xSql = xSql & " SELECT TOP 1 変更日付 FROM " & agRirekiTableName(xIdx)
						xSql = xSql & " WHERE 企業CD=" & agstrGyosyaCd
					else
						xSql = "DELETE FROM " & agRirekiTableName(xIdx)
						xSql = xSql & " WHERE 変更日付=("
						xSql = xSql & " SELECT TOP 1 変更日付 FROM " & agRirekiTableName(xIdx)
						xSql = xSql & " WHERE 業者CD=" & agstrGyosyaCd
					end if
					xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
					xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
					xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
					xSql = xSql & " ORDER BY 変更日付)"
					objConn.execute xSql
					call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					if err<>0 then
						objConn.RollbackTrans
						call csOutputLogTxt(err.number, "afDeleteRireki(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
						call asDisplayMsg(99)
						exit function
					end if
				next
			end if
		end select
'	next
'---- chg end (Rev 10.9.9) by kanda ----	
	
	xSql = "SELECT COUNT(*) FROM " & agRirekiTableName(14)
	xSql = xSql & " WHERE ASPITﾒｰｶｰCD=" & agstrGyosyaCd
	xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
	xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
	xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
	select case	cfMkArraySearchData(xSql,xCount,xTempArr,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "afDeleteRireki(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		exit function
	case SQL_DATA_NONE
		exit function
	case SQL_SUCCESS
		if cint(xTempArr(0,0))<>0 and cint(xTempArr(0,0))>CON_RIREKI_CNT then		
			xSql = "DELETE FROM " & agRirekiTableName(14)
			xSql = xSql & " WHERE 変更日付=("
			xSql = xSql & " SELECT TOP 1 変更日付 FROM " & agRirekiTableName(14)
			xSql = xSql & " WHERE ASPITﾒｰｶｰCD=" & agstrGyosyaCd
			xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
			xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
			xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
			xSql = xSql & " ORDER BY 変更日付)"
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afDeleteRireki(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				exit function
			end if
		end if
	end select
	
	xSql = "SELECT COUNT(*) FROM " & agRirekiTableName(15)
	xSql = xSql & " WHERE 業者CD=0 AND 企業CD=0 "
	xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
	xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
	xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
	select case	cfMkArraySearchData(xSql,xCount,xTempArr,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "afDeleteRireki(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		exit function
	case SQL_DATA_NONE
		exit function
	case SQL_SUCCESS
		if cint(xTempArr(0,0))<>0 and cint(xTempArr(0,0))>CON_RIREKI_CNT then		
			xSql = "DELETE FROM " & agRirekiTableName(15)
			xSql = xSql & " WHERE 変更日付=("
			xSql = xSql & " SELECT TOP 1 変更日付 FROM " & agRirekiTableName(15)
			xSql = xSql & " WHERE 業者CD=0 AND 企業CD=0 "
			xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
			xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
			xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
			xSql = xSql & " ORDER BY 変更日付)"
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afDeleteRireki(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				exit function
			end if
		end if
	end select
	
	afDeleteRireki = true
	
End Function%>

<%
Function afGetRirekiMAX()
'************************************************************************
'*  関数名　　: afGetRirekiMAX() 
'*  版数　　　: 001
'*  機能概要　: 履歴保持件数を取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常 False:異常
'*  備考　　　:
'*  更新履歴　: 2009/11/04  新規作成  by 橋本
'************************************************************************
Dim xSql
Dim xCount
DIm xData()

	xSql = "SELECT 履歴件数 FROM M_FDBｺﾝﾄﾛｰﾙ"
	xSql = xSql & " WHERE Rec_Key=1"
	select case cfMkArraySearchData(xSql,xCount,xData,false)
	case SQL_NG,SQL_DATA_NONE
		call csOutputLogTxt(err.number, "afGetRirekiMAX(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		afGetRirekiMAX=false
	case SQL_SUCCESS 
		agintRirekiMax = xData(0,0)
		afGetRirekiMAX=true
	end select
	
End Function
%>

<%
Sub asGyosyaSentakuHTML()
'************************************************************************
'*  関数名　　: Sub asGyosyaSentakuHTML() 
'*  版数　　　: 001
'*  機能概要　: 業者使用設定画面表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/18 Rev 9.11.18 新規作成  by 橋本
'*  更新履歴　: 2010/09/09 Rev 10.9.9 仕入先ﾛｸﾞｲﾝ時の公開設定を追加  by 神田
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTemp
	Dim xMakerGyosya()
	Dim xDisable
	Dim xCheck
	Dim xGyoushaFlg

'chg sta Rev 10.9.9　仕入先ﾛｸﾞｲﾝ(関連ﾕｰｻﾞ有)時に対応
'	'ﾒｰｶｰ関連仕入先
'	xSql = ""
'	xSql = xSql & "SELECT 999999999"
'	xSql = xSql & "     , '全企業'"
'	xSql = xSql & "     , CASE WHEN (SELECT IsNull(COUNT(*), 0)"
'	xSql = xSql & "                    FROM M_FDB公開商品設定"
'	xSql = xSql & "                   WHERE 企業CD                     = 0"
'	xSql = xSql & "                     AND 仕入先CD                   = 0"
'	xSql = xSql & "                     AND 業者CD                     = 0"
'	xSql = xSql & "                     AND メーカーコード             = '" & agstrMakerCD & "'"
'	xSql = xSql & "                     AND メーカープライベートコード = '" & agstrMakerPrvCD & "'"
'	xSql = xSql & "                     AND 共通商品コード             = '" & agstrCmGoodsCD & "'"
'	xSql = xSql & "                 ) > 0"
'	xSql = xSql & "            THEN 'checked'"
'	xSql = xSql & "            ELSE ' '"
'	xSql = xSql & "        END "
'	xSql = xSql & "     , 0 AS SORT"
'	xSql = xSql & " UNION "
'	xSql = xSql & "SELECT 0"
'	xSql = xSql & "     , '全業者'"
'	xSql = xSql & "     , CASE WHEN (SELECT IsNull(COUNT(*), 0)"
'	xSql = xSql & "                    FROM M_FDBﾒｰｶｰ登録商品"
'	xSql = xSql & "                   WHERE ASPITﾒｰｶｰCD                =  " & Session("wk_ComCd")
'	xSql = xSql & "                     AND メーカーコード             = '" & agstrMakerCD & "'"
'	xSql = xSql & "                     AND メーカープライベートコード = '" & agstrMakerPrvCD & "'"
'	xSql = xSql & "                     AND 共通商品コード             = '" & agstrCmGoodsCD & "'"
'	xSql = xSql & "                     AND 指定業者CD = 0"
'	xSql = xSql & "                 ) > 0"
'	xSql = xSql & "            THEN 'checked'"
'	xSql = xSql & "            ELSE ' '"
'	xSql = xSql & "        END "
'	xSql = xSql & "     , 1 AS SORT"
'	xSql = xSql & " UNION "
'	xSql = xSql & "SELECT M_仕入先.仕入先CD"
'	xSql = xSql & "     , M_仕入先.仕入先名称 "
'	xSql = xSql & "     , CASE WHEN WK_TBL.指定業者CD Is Not Null"
'	xSql = xSql & "            THEN 'checked'"
'	xSql = xSql & "            ELSE ' '"
'	xSql = xSql & "        END "
'	xSql = xSql & "     , 2 AS SORT"
'	xSql = xSql & "  FROM M_仕入先"
'	xSql = xSql & "  LEFT JOIN"
'	xSql = xSql & "       (SELECT DISTINCT"
'	xSql = xSql & "               指定業者CD"
'	xSql = xSql & "          FROM M_FDBﾒｰｶｰ登録商品"
'	xSql = xSql & "         WHERE ASPITﾒｰｶｰCD                =  " & Session("wk_ComCd")
'	xSql = xSql & "           AND メーカーコード             = '" & agstrMakerCD & "'"
'	xSql = xSql & "           AND メーカープライベートコード = '" & agstrMakerPrvCD & "'"
'	xSql = xSql & "           AND 共通商品コード             = '" & agstrCmGoodsCD & "'"
'	xSql = xSql & "           AND 指定業者CD <> 0"
'	xSql = xSql & "       ) WK_TBL"
'	xSql = xSql & "    ON M_仕入先.仕入先CD = WK_TBL.指定業者CD"
'	xSql = xSql & " WHERE M_仕入先.FDB使用区分 = 1"
'	xSql = xSql & " ORDER BY"
'	xSql = xSql & "       SORT"
	'***** 企業ﾃﾞｰﾀ ******
	xSql = ""
	xSql = xSql & " SELECT TBL_企業.*, "
	xSql = xSql & " CASE WHEN TBL_公開商品.企業CD IS NULL THEN ' ' ELSE 'checked' END AS ﾁｪｯｸ "
	xSql = xSql & " FROM (SELECT 0 AS ｺｰﾄﾞ, '全企業' AS 名称,0 AS 業者ﾌﾗｸﾞ,9 AS ﾛｸﾞｲﾝﾕｰｻﾞﾌﾗｸﾞ "
	If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
		'仕入先ﾛｸﾞｲﾝ時
		xSql = xSql & "       FROM M_ﾒｰｶｰ仕入先 "
		xSql = xSql & "       UNION "
		xSql = xSql & "       SELECT M_企業選択.企業CD AS ｺｰﾄﾞ, M_企業.企業略称 AS 名称,0 AS 業者ﾌﾗｸﾞ,9 AS ﾛｸﾞｲﾝﾕｰｻﾞﾌﾗｸﾞ "
		xSql = xSql & "       FROM M_企業選択 "
		xSql = xSql & "       INNER JOIN M_企業 "
		xSql = xSql & "       ON M_企業選択.企業CD = M_企業.企業CD "
		xSql = xSql & "       WHERE M_企業選択.仕入先CD = " & Session("wk_ComCd")
	End If
	xSql = xSql & "      ) TBL_企業 "
	xSql = xSql & " LEFT JOIN (SELECT 企業CD "
	xSql = xSql & "            FROM M_FDB公開商品設定 "
	xSql = xSql & "            WHERE 業者CD   = 0 "
	If Cstr(SESSION("wk_ComType")) = CON_MAKERKBN Then
		'ﾒｰｶｰﾛｸﾞｲﾝ時
		xSql = xSql & "            AND 企業CD = 0"
	End If
	xSql = xSql & "            AND メーカーコード = '" & agstrMakerCD & "' "
	xSql = xSql & "            AND メーカープライベートコード = '" & agstrMakerPrvCD & "' "
	xSql = xSql & "            AND 共通商品コード             = '" & agstrCmGoodsCD & "' ) TBL_公開商品 "
	xSql = xSql & " ON TBL_企業.ｺｰﾄﾞ = TBL_公開商品.企業CD "
	'***** 業者ﾃﾞｰﾀ ******
	xSql = xSql & " UNION "
	xSql = xSql & " SELECT TBL_仕入先.*, "
	xSql = xSql & " CASE WHEN TBL_登録商品.指定業者CD IS NULL THEN ' ' ELSE 'checked' END AS ﾁｪｯｸ "
	xSql = xSql & " FROM (SELECT 0 AS ｺｰﾄﾞ, '全業者' AS 名称,1 AS 業者ﾌﾗｸﾞ,9 AS ﾛｸﾞｲﾝﾕｰｻﾞﾌﾗｸﾞ "
	xSql = xSql & "       FROM M_ﾒｰｶｰ仕入先 "
	xSql = xSql & "       UNION "
	xSql = xSql & "       SELECT 仕入先CD AS ｺｰﾄﾞ,仕入先名称 AS 名称,1 AS 業者ﾌﾗｸﾞ,9 AS ﾛｸﾞｲﾝﾕｰｻﾞﾌﾗｸﾞ "
	xSql = xSql & "       FROM M_仕入先 "
	xSql = xSql & "       WHERE FDB使用区分 = 1 "
	If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
		'仕入先ﾛｸﾞｲﾝ時
		xSql = xSql & "       AND 仕入先CD <> " & Session("wk_ComCd")
		xSql = xSql & "       UNION "
		xSql = xSql & "       SELECT 仕入先CD AS ｺｰﾄﾞ,仕入先名称 AS 名称,1 AS 業者ﾌﾗｸﾞ,1 AS ﾛｸﾞｲﾝﾕｰｻﾞﾌﾗｸﾞ "
		xSql = xSql & "       FROM M_仕入先 "
		xSql = xSql & "       WHERE 仕入先CD = " & Session("wk_ComCd")
	End If
	xSql = xSql & "     ) TBL_仕入先 "
	xSql = xSql & " LEFT JOIN (SELECT 指定業者CD "
	xSql = xSql & "            FROM M_FDBﾒｰｶｰ登録商品_IN "
	If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
		'仕入先ﾛｸﾞｲﾝ時は関連企業CD
		xSql = xSql & "            WHERE ASPITﾒｰｶｰCD = " & agKanrenKigyoCD
	Else
		'ﾒｰｶｰﾛｸﾞｲﾝ時はﾛｸﾞｲﾝしているﾒｰｶｰｺｰﾄﾞ
		xSql = xSql & "            WHERE ASPITﾒｰｶｰCD = " & Session("wk_ComCd")
	End If
	xSql = xSql & "            AND メーカーコード = '" & agstrMakerCD & "' "
	xSql = xSql & "            AND メーカープライベートコード = '" & agstrMakerPrvCD & "' "
	xSql = xSql & "            AND 共通商品コード             = '" & agstrCmGoodsCD & "' ) TBL_登録商品 "
	xSql = xSql & " ON TBL_仕入先.ｺｰﾄﾞ = TBL_登録商品.指定業者CD "
	xSql = xSql & " ORDER BY 業者ﾌﾗｸﾞ,ﾛｸﾞｲﾝﾕｰｻﾞﾌﾗｸﾞ,ｺｰﾄﾞ "
'chg end Rev 10.9.9

	Select Case cfMkArraySearchData(xSql, xTemp, xMakerGyosya, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "asGyosyaSentakuHTML(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			Call asDisplayMsg(99)
			Exit Sub
	End Select
	
%>
<script type="text/javascript">
<!--
//全行チェック
function afChecked(apFlg,pCnt)
{
	var apIdx = 0;
	while (apIdx <= pCnt-1){
	    document.frmMeisai.elements["chkSentaku" + apIdx].checked = apFlg;
	    document.frmMeisai.elements["chkSentaku" + apIdx].onclick();
		apIdx++;
	}

	return true;
}
//-->
</script>
<%
	Dim xWidth
	xWidth = 500
%>
<body style="text-align:center">
<div id="divAll" style="width:<%= xWidth%>px; height:80%; overflow-y:hidden; overflow-x:auto;">
<form name="frmMeisai" action="meisai.asp" method="post" target="fraMeisai">
	<table align="center" width="<%= (xWidth - 15)%>px" height="100%" border="0" cellspacing="0" cellpadding="0">
	
	<tr height="23px">
		<td>
			<div id="divTop" style="width:<%= (xWidth - 35)%>px; height:100%;">
				<table width="100%" align="center" border="0" cellspacing="0" cellpadding="0">
					<hr style="width:100%;" align="center">
					<tr>
						<td width="50%" height="30px" align="center" valign="top">
							<input type="button" value="更新" id="btnKosin" name="btnKosin" style="width:100px;height:23px;background-color:tomato;color:white;" onclick="csExecute(200);">
						</td>
						<td width="50%" height="30px" align="center" valign="top">
							<input type="reset" value="入力リセット" id="btnClear" name="btnClear" style="width:100px;height:23px;background-color:tomato;color:white;">
						</td>
					</tr>
				</table>
			</div>
		<td>
	</tr>
	<tr height="30px">
		<td>
			<div id="divTop2" style="width:<%= (xWidth - 35)%>px; height:100%;">
				<table align="left" width="100%" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
					<tr>
						<td class="tdHead" width="360px"><font class="font01">&nbsp;公開設定</font></td>
						<td class="tdHead" width="70px"><input type="button" name="btnAll" value=" 全選択 " onclick="afChecked(true,<%= xTemp%>);"></td>
						<td class="tdHead" width="70px"><input type="button" name="btnKaijo" value="選択解除" onclick="afChecked(false,<%= xTemp%>);"></td>
					</tr>
				</table>
			</div>
		<td>
	</tr>
	<tr>
		<td>
			<div id="divBottom" style="width:100%; height:100%; overflow:auto; overflow-x:hidden;">
				<table width="<%= (xWidth - 35)%>px" cellspacing="1" cellpadding="1" border="1" bordercolor="black">
				<%xGyoushaFlg = 0	'初期値%>
				<%For xIdx = 0 To UBound(xMakerGyosya, 2)%>
				<!--add sta Rev 10.9.9　disable制御を追加-->
				<%If Cstr(xMakerGyosya(3,xIdx)) = "1" Then
					'自社仕入先の時
					xDisable = "disabled"
					xCheck   = "checked"
				Else
					xDisable = " "
					xCheck   = xMakerGyosya(4,xIdx)
				End If%>
				<%'企業ヘッダー・業者ヘッダー作成%>
				<%If xIdx = 0 Then%>
					<tr>
						<td class="tdSub" width="360px" colspan=2><font class="font01">&nbsp;企業選択</font></td>	
					</tr>
				<%Else%>
					<%If CStr(xMakerGyosya(2,xIdx)) = "1" And xGyoushaFlg = 0 Then '企業⇒業者になったとき%>
					<tr>
						<td class="tdSub" width="360px" colspan=2><font class="font01">&nbsp;業者選択</font></td>	
					</tr>
					<%End If%>
				<%End If%>
				<!--add end Rev 10.9.9-->
				<tr>
					<td class="tdData" width="20px">
						<input type="checkbox" name="chkSentaku<%=xIdx%>" <%=xCheck%> value="<%=cfSetSpace(xMakerGyosya(0,xIdx))%>" <%=xDisable%>
						 onclick="if (this.checked) {frmMeisai.hidGSentaku[<%=xIdx%>].value='<%=cfSetSpace(xMakerGyosya(0,xIdx))%>';frmMeisai.hidGyoshaFlg[<%=xIdx%>].value='<%=xMakerGyosya(2,xIdx)%>';} else {frmMeisai.hidGSentaku[<%=xIdx%>].value='';frmMeisai.hidGyoshaFlg[<%=xIdx%>].value=''}">
					</td>
					<td class="tdData">
						&nbsp;<%=xMakerGyosya(1,xIdx)%>
					</td>
					<%If Trim(xCheck) <> "" Then%>
					<input type="hidden" name="chkSentakuFlg" value="<%=cfSetSpace(xMakerGyosya(0,xIdx))%>">
					<input type="hidden" name="hidGSentaku"   value="<%=cfSetSpace(xMakerGyosya(0,xIdx))%>">
					<input type="hidden" name="hidGyoshaFlg"  value="<%=xMakerGyosya(2,xIdx)%>"> 
					<%Else %>
					<input type="hidden" name="chkSentakuFlg" value>
					<input type="hidden" name="hidGSentaku">
					<input type="hidden" name="hidGyoshaFlg"> 
					<%End If%>
				</tr>
				<%xGyoushaFlg = CStr(xMakerGyosya(2,xIdx))%>
				<%Next%>
				</table>
			</div>
		<td>
	</tr>
	</table>
<input type="hidden" name="hidPhase">
</form>
</div>
<table width="100%" height="*" align="center" border="0" cellspacing="1" cellpadding="1">
<tr height="100%">
	<td style="text-align:center;">
		<font color="red">
		<strong>
		<br>
		”全企業”を選択すると、『食の安心情報サービス』に加入している全ての外食企業様、<br>
		”全業者”を選択すると、『食の安心情報サービス』に加入している全ての卸企業様に<br>
		商品情報を公開できます。
		<br><br>
		ＰＢ商品、留め型商品など、特定の相手先以外に情報を公開したくない商品は、<br>
		”全企業”にチェックを付けず情報公開する卸企業様だけにチェックを付けてください。
		</strong>
		</font>
	</td>
</tr>
</table>
</body>
</html>
<%
End Sub

Function afUpdateMaker()
'************************************************************************
'*  関数名　　: afUpdateMaker() 
'*  機能概要　: HTML情報をﾜｰｸﾃｰﾌﾞﾙにUpdate（ﾒｰｶｰ登録商品）
'*  引数　　　: True：正常、False：異常
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/18 Rev 9.11.18 新規作成  by 橋本
'*            : Rev 12.11.9  情報公開可能年月日を考慮してしまう不具合を修正 by 田坂
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xData
	Dim xIdx
	Dim xTemp2()
	Dim xFlgData

	afUpdateMaker = False

On Error Resume Next
	
	xData = Split(Trim(Request("hidGSentaku")),",")
	xFlgData = Split(Trim(Request("hidGyoshaFlg")),",")	'業者ﾌﾗｸﾞ(0:企業選択 / 1:業者選択)
	
	objConn.BeginTrans

	'Delete文
	xSql = "DELETE FROM WM_FDBﾒｰｶｰ登録商品_IN "
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
'del sta Rev 10.9.9
'	xSql = xSql & " AND ASPITﾒｰｶｰCD=" & SESSION("wk_ComCd")
'del end Rev 10.9.9
	xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
	xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
	xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
	objConn.execute xSql
	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afUpdateMaker(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		exit function
	end if
	
	xSql = "DELETE FROM WM_FDB公開商品設定 "
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
'del sta Rev 10.9.9
'	xSql = xSql & " AND 仕入先CD=0"
'	xSql = xSql & " AND 企業CD=0"
'del end Rev 10.9.9
	xSql = xSql & " AND 業者CD=0"
	xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
	xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
	xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
	objConn.execute xSql
	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afUpdateMaker(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		exit function
	end if
	
	for xIdx = 0 to ubound(xData)
		if Trim(xData(xIdx)) = "" or isnull(Trim(xData(xIdx))) then
		else
'			If Trim(xData(xIdx)) <> "999999999" Then
			If Trim(xFlgData(xIdx)) = "1" Then
				xSql = "INSERT INTO WM_FDBﾒｰｶｰ登録商品_IN (SESSIONID, 作成日時, ASPITﾒｰｶｰCD, メーカーコード, メーカープライベートコード, "
				xSql = xSql & "共通商品コード, 指定業者CD, 非公開ﾌﾗｸﾞ, ﾌｧｲﾈｯﾄﾌﾗｸﾞ,ﾕｰｻﾞID, 更新日付) VALUES("
				xSql = xSql & "'" & Session.SessionID & "', '" & agstrWkTime & "',"
				'chg sta Rev 10.9.9
				If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
					'仕入先ﾛｸﾞｲﾝ時は、ASPITﾒｰｶｰCDを関連CDで登録
					xSql = xSql & agKanrenKigyoCD & ",'"
				Else
					xSql = xSql & SESSION("wk_ComCd") & ",'"
				End If
				'chg end Rev 10.9.9
				xSql = xSql & agstrMakerCD & "',"
				xSql = xSql & "'" & agstrMakerPrvCD & "','" & agstrCmGoodsCD & "', " & xData(xIdx) & ", 0, 0, "
			Else
				xSql = "INSERT INTO WM_FDB公開商品設定 (SESSIONID, 作成日時, 仕入先CD, 企業CD, 業者CD, メーカーコード, メーカープライベートコード, "
				xSql = xSql & "共通商品コード,ﾕｰｻﾞID, 更新日付) VALUES("
				xSql = xSql & "'" & Session.SessionID & "', '" & agstrWkTime & "',"
				'chg sta Rev 10.9.9
				If Cstr(SESSION("wk_ComType")) = CON_SIIRE Then
					xSql = xSql & SESSION("wk_ComCd") & ","
				Else
					xSql = xSql & "0,"
				End If
				'chg end Rev 10.9.9
				xSql = xSql & xData(xIdx) & ", 0, " & agstrMakerCD & ","
				xSql = xSql & "'" & agstrMakerPrvCD & "','" & agstrCmGoodsCD & "', "
			End If
			If agKanrenUserID <> "" Then
				xSql = xSql & "'" & agKanrenUserID & "', '" & agstrWkTime & "')"
			Else
				xSql = xSql & "'" & SESSION("LogonID") & "', '" & agstrWkTime & "')"
			End If
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afUpdateMaker(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				exit function
			end if
		end if
	next
	
	objConn.CommitTrans
	
	afUpdateMaker = true

End Function
%>

<%
Function afUpdateAllergen()
'************************************************************************
'*  関数名　　: afUpdateAllergen() 
'*  版数　　　: 001
'*  機能概要　: "推奨以下のｱﾚﾙｷﾞｰ物質確認実施"(WM_FDB商品情報_ｱﾚﾙｹﾞﾝ他)の更新
'*  引数　　　: 無し
'*  戻り値　　: True:更新成功　False:更新失敗
'*  備考　　　:
'*  更新履歴　: 2010/09/09 Rev 10.9.9 新規作成  by 神田
'************************************************************************
Dim xSql
Dim xTemp
Dim xData()
Dim xResult
Dim xIdx
Dim xCheckedFlg
Dim xNoCheckedFlg
Dim xAllergenFlg
	
	afUpdateAllergen = False
	xCheckedFlg = 0
	xNoCheckedFlg = 0
	
	xSql = "SELECT 項目名 FROM M_FDBﾏｽﾀ項目名管理 "
	xSql = xSql & "WHERE 登録ﾃｰﾌﾞﾙ名 = 'M_FDB商品情報_ｱﾚﾙｹﾞﾝ他' "
	xSql = xSql & "AND ( CSV項目連番 BETWEEN 175 AND 177 "
	xSql = xSql &   " OR CSV項目連番 BETWEEN 181 AND 195 )"
	xSql = xSql & "ORDER BY CSV項目連番"
	Select Case cfMkArraySearchData(xSql,xTemp,xData,False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afUpdateAllergen(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		Exit Function
	Case SQL_SUCCESS
'''		xSql = ""
		For xIdx = 0  To Ubound(xData, 2)
'''			If xSql = "" Then
			If xIdx = 0 Then
				xSql = "SELECT [" & xData(0,xIdx) & "]"
			Else
				xSql = xSql & ",[" & xData(0,xIdx) & "]"
			End If 
		Next
		xSql = xSql & " FROM WM_FDB商品情報_ｱﾚﾙｹﾞﾝ他"
		xSql = xSql & " WHERE SESSIONID      = '" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時         = '" & agstrWkTime & "'"
		xSql = xSql & " AND 業者CD           = "  & agstrGyosyaCd
		xSql = xSql & " AND ﾒｰｶｰｺｰﾄﾞ         = '" & agstrMakerCD & "'"
		xSql = xSql & " AND ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = '" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品ｺｰﾄﾞ     = '" & agstrCmGoodsCD & "'"

		Select Case cfMkArraySearchData(xSql,xTemp,xData,False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afUpdateAllergen(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			Exit Function
		Case SQL_SUCCESS 
			For xIdx = 0 To Ubound(xData)
				If xData(xIdx, 0) = "0" Or isNull(xData(xIdx,0)) Then
					'未入力
					xNoCheckedFlg = 1
				Else
					'含む/含まない
					xCheckedFlg = 1
				End If
			Next
		End Select
	End Select
	
	If xNoCheckedFlg = 0 Then
		'全て実施
		xAllergenFlg = 1
	ElseIf xCheckedFlg = 0 Then
		'実施していない
		xAllergenFlg = 9
	Else
		'一部実施
		xAllergenFlg = 2
	End If
	
	'UPDATE
	xSql = "UPDATE WM_FDB商品情報_アレルゲン他 SET "
	xSql = xSql & "推奨以下のアレルギー物質確認実施 = '" & xAllergenFlg & "'"
	xSql = xSql & " WHERE SESSIONID      = '" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時         = '" & agstrWkTime & "'"
	xSql = xSql & " AND 業者CD           = "  & agstrGyosyaCd
	xSql = xSql & " AND ﾒｰｶｰｺｰﾄﾞ         = '" & agstrMakerCD & "'"
	xSql = xSql & " AND ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = '" & agstrMakerPrvCD & "'"
	xSql = xSql & " AND 共通商品ｺｰﾄﾞ     = '" & agstrCmGoodsCD & "'"
	objConn.execute xSql
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afUpdateAllergen(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		Exit Function
	End If
	
	afUpdateAllergen = True

End Function
%>

<%
Function afUpdateKouriKakakuKbn()
'************************************************************************
'*  関数名　　: afUpdateKouriKakakuKbn() 
'*  版数　　　: 001
'*  機能概要　: "ﾒｰｶｰ希望小売価格区分"(WM_FDB商品情報_価格他)の更新
'*  引数　　　: 無し
'*  戻り値　　: True:更新成功　False:更新失敗
'*  備考　　　:
'*  更新履歴　: 2010/09/09 Rev 10.9.9 新規作成  by 神田
'************************************************************************
Dim xSql
Dim xTemp
Dim xData()
	
	afUpdateKouriKakakuKbn = False

	xSql = ""
	xSql = xSql & " SELECT CASE WHEN ﾒｰｶｰ希望小売価格 = 0 THEN '00' ELSE '01' END"
	xSql = xSql & " FROM WM_FDB商品情報_価格他"
	xSql = xSql & " WHERE SESSIONID      = '" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時         = '" & agstrWkTime & "'"
	xSql = xSql & " AND 業者CD           = "  & agstrGyosyaCd
	xSql = xSql & " AND ﾒｰｶｰｺｰﾄﾞ         = '" & agstrMakerCD & "'"
	xSql = xSql & " AND ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = '" & agstrMakerPrvCD & "'"
	xSql = xSql & " AND 共通商品ｺｰﾄﾞ     = '" & agstrCmGoodsCD & "'"
	Select Case cfMkArraySearchData(xSql,xTemp,xData,False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afUpdateKouriKakakuKbn(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		Exit Function
	Case SQL_SUCCESS
		xSql = ""
		xSql = xSql & " UPDATE WM_FDB商品情報_価格他"
		xSql = xSql & " SET ﾒｰｶｰ希望小売価格区分 = '" & Cstr(xData(0,0)) & "'"
		xSql = xSql & " WHERE SESSIONID      = '" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時         = '" & agstrWkTime & "'"
		xSql = xSql & " AND 業者CD           = "  & agstrGyosyaCd
		xSql = xSql & " AND ﾒｰｶｰｺｰﾄﾞ         = '" & agstrMakerCD & "'"
		xSql = xSql & " AND ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = '" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品ｺｰﾄﾞ     = '" & agstrCmGoodsCD & "'"
		objConn.execute xSql
		If err<>0 Then
			Call csOutputLogTxt(err.number, "afUpdateKouriKakakuKbn(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			Exit Function
		End If
	End Select
	
	afUpdateKouriKakakuKbn = True

End Function
%>

<%
Function afUpdateTanpin()
'************************************************************************
'*  関数名　　: afUpdateTanpin() 
'*  版数　　　: 001
'*  機能概要　: "単品(個装)入数"(WM_FDB商品情報_商品基本他)の更新
'*  引数　　　: 無し
'*  戻り値　　: True:更新成功　False:更新失敗
'*  備考　　　:
'*  更新履歴　: 2010/09/09 Rev 10.9.9 新規作成  by 神田
'************************************************************************
Dim xSql
Dim xTemp
Dim xData()
	
	afUpdateTanpin = False

	xSql = ""
	xSql = xSql & " SELECT CASE WHEN [単品(個装)・集合包装識別区分] = '1' OR [単品(個装)・集合包装識別区分] = '4'"
	xSql = xSql &             " THEN 1"
	xSql = xSql &             " ELSE [単品(個装)入数] END"
	xSql = xSql & " FROM WM_FDB商品情報_商品基本他"
	xSql = xSql & " WHERE SESSIONID      = '" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時         = '" & agstrWkTime & "'"
	xSql = xSql & " AND 業者CD           = "  & agstrGyosyaCd
	xSql = xSql & " AND ﾒｰｶｰｺｰﾄﾞ         = '" & agstrMakerCD & "'"
	xSql = xSql & " AND ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = '" & agstrMakerPrvCD & "'"
	xSql = xSql & " AND 共通商品ｺｰﾄﾞ     = '" & agstrCmGoodsCD & "'"
	Select Case cfMkArraySearchData(xSql,xTemp,xData,False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afUpdateTanpin(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		Exit Function
	Case SQL_SUCCESS
		xSql = ""
		xSql = xSql & " UPDATE WM_FDB商品情報_商品基本他"
		xSql = xSql & " SET [単品(個装)入数] = "  & Cint(xData(0,0))
		xSql = xSql & " WHERE SESSIONID      = '" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時         = '" & agstrWkTime & "'"
		xSql = xSql & " AND 業者CD           = "  & agstrGyosyaCd
		xSql = xSql & " AND ﾒｰｶｰｺｰﾄﾞ         = '" & agstrMakerCD & "'"
		xSql = xSql & " AND ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = '" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品ｺｰﾄﾞ     = '" & agstrCmGoodsCD & "'"
		objConn.execute xSql
		If err<>0 Then
			Call csOutputLogTxt(err.number, "afUpdateTanpin(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			Exit Function
		End If
	End Select
	
	afUpdateTanpin = True

End Function
%>

<%
Function afUpdateChoriUmuKbn()
'************************************************************************
'*  関数名　　: afUpdateChoriUmuKbn() 
'*  版数　　　: 001
'*  機能概要　: "調理方法有無区分"(WM_FDB商品情報_価格他)の更新
'*  引数　　　: 無し
'*  戻り値　　: True:更新成功　False:更新失敗
'*  備考　　　:
'*  更新履歴　: 2010/09/09 Rev 10.9.9 新規作成  by 神田
'************************************************************************
Dim xSql
Dim xTemp
Dim xData()
Dim xIdx
Dim xCheckedFlg
	
	afUpdateChoriUmuKbn = False
	
	xSql = ""
	xSql = xSql & " SELECT 項目名"
	xSql = xSql & " FROM M_FDBﾏｽﾀ項目名管理"
	xSql = xSql & " WHERE 登録ﾃｰﾌﾞﾙ名 = 'M_FDB商品情報_価格他'"
	xSql = xSql & " AND   CSV項目連番 BETWEEN 134 AND 145"
	Select Case cfMkArraySearchData(xSql,xTemp,xData,False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afUpdateChoriUmuKbn(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		Exit Function
	Case SQL_SUCCESS
		xSql = ""
		For xIdx = 0  To Ubound(xData, 2)
			If xSql = "" Then
				xSql = xSql & " SELECT " & xData(0,xIdx)
			Else
				xSql = xSql & "," & xData(0,xIdx)
			End If
		Next
		xSql = xSql & " FROM WM_FDB商品情報_価格他"
		xSql = xSql & " WHERE SESSIONID      = '" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時         = '" & agstrWkTime & "'"
		xSql = xSql & " AND 業者CD           = "  & agstrGyosyaCd
		xSql = xSql & " AND ﾒｰｶｰｺｰﾄﾞ         = '" & agstrMakerCD & "'"
		xSql = xSql & " AND ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = '" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品ｺｰﾄﾞ     = '" & agstrCmGoodsCD & "'"	
		Select Case cfMkArraySearchData(xSql,xTemp,xData,False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afUpdateChoriUmuKbn(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			Exit Function
		Case SQL_SUCCESS
			xCheckedFlg = "0"
			For xIdx = 0 To Ubound(xData)
				If xData(xIdx, 0) = "1" Then
					'該当
					xCheckedFlg = "1"
					Exit For
				End If
			Next
			xSql = ""
			xSql = xSql & " UPDATE WM_FDB商品情報_価格他"
			xSql = xSql & " SET 調理方法有無区分 = '" & Cstr(xCheckedFlg) & "'"
			xSql = xSql & " WHERE SESSIONID      = '" & Session.SessionID & "'"
			xSql = xSql & " AND 作成日時         = '" & agstrWkTime & "'"
			xSql = xSql & " AND 業者CD           = "  & agstrGyosyaCd
			xSql = xSql & " AND ﾒｰｶｰｺｰﾄﾞ         = '" & agstrMakerCD & "'"
			xSql = xSql & " AND ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = '" & agstrMakerPrvCD & "'"
			xSql = xSql & " AND 共通商品ｺｰﾄﾞ     = '" & agstrCmGoodsCD & "'"
			objConn.execute xSql
			If err<>0 Then
				Call csOutputLogTxt(err.number, "afUpdateChoriUmuKbn(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
				Exit Function
			End If
		End Select	
	End Select
	
	afUpdateChoriUmuKbn = True

End Function
%>

<%
Function afUpdateAspitEnd()
'************************************************************************
'*  関数名　　: afUpdateAspitEnd() 
'*  版数　　　: 001
'*  機能概要　: "ASPIT使用終了日"(WM_FDBASPIT使用期間)の更新
'*  引数　　　: 無し
'*  戻り値　　: True:更新成功　False:更新失敗
'*  備考　　　:
'*  更新履歴　: 2010/09/09 Rev 10.9.9 新規作成  by 神田
'************************************************************************
Dim xSql
Dim xTemp
Dim xData()
	
	afUpdateAspitEnd = False

	xSql = ""
	xSql = xSql & " SELECT CASE WHEN ASPIT使用終了日 = ''"
	xSql = xSql &             " THEN '9999/99/99'"
	xSql = xSql &             " ELSE ASPIT使用終了日 END"
	xSql = xSql & " FROM WM_FDBASPIT使用期間"
	xSql = xSql & " WHERE SESSIONID      = '" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時         = '" & agstrWkTime & "'"
	xSql = xSql & " AND 業者CD           = "  & agstrGyosyaCd
	xSql = xSql & " AND ﾒｰｶｰｺｰﾄﾞ         = '" & agstrMakerCD & "'"
	xSql = xSql & " AND ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = '" & agstrMakerPrvCD & "'"
	xSql = xSql & " AND 共通商品ｺｰﾄﾞ     = '" & agstrCmGoodsCD & "'"
	Select Case cfMkArraySearchData(xSql,xTemp,xData,False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afUpdateAspitEnd(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
		Exit Function
	Case SQL_SUCCESS
		xSql = ""
		xSql = xSql & " UPDATE WM_FDBASPIT使用期間"
		xSql = xSql & " SET ASPIT使用終了日  = '" & Cstr(xData(0,0)) & "'"
		xSql = xSql & " WHERE SESSIONID      = '" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時         = '" & agstrWkTime & "'"
		xSql = xSql & " AND 業者CD           = "  & agstrGyosyaCd
		xSql = xSql & " AND ﾒｰｶｰｺｰﾄﾞ         = '" & agstrMakerCD & "'"
		xSql = xSql & " AND ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = '" & agstrMakerPrvCD & "'"
		xSql = xSql & " AND 共通商品ｺｰﾄﾞ     = '" & agstrCmGoodsCD & "'"
		objConn.execute xSql
		If err<>0 Then
			Call csOutputLogTxt(err.number, "afUpdateAspitEnd(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf120")
			Exit Function
		End If
	End Select
	
	afUpdateAspitEnd = True

End Function
%>

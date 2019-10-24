<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->

<%
'************************************************************************
'*  ファイル名　　: meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2009/11/30 Rev 9.11.30 新規作成 by 池松
'*          　　  : 2012/04/26 Rev 12.4.26 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************

Dim agstrOpenMode '画面オープンモード(0:UpLoad / 1:DownLoad)
Dim agstrWorkFlg  '処理モード(0:登録 / 1:削除 / 2:ファイルDL(添付ファイル) / 3:ファイルDL(テンプレート))

Dim agstrTenpoCd  '店舗コード(wk:SQL条件用、nullの場合、"0"を設定)
Dim agstrGyotaiCd '業態コード(wk:SQL条件用、nullの場合、"0"を設定)

Dim agstrWkTenpoCd  '店舗コード(Requestで送られてくるそのままの形の店舗コード)
Dim agstrWkGyotaiCd '業態コード(Requestで送られてくるそのままの形の業態コード)
Dim agstrMenuCd   'メニューコード
Dim agstrOldNewKbn  '新旧区分
Dim agstrRecipeKbn  'ﾚｼﾋﾟ区分
Dim agstrMenuKbn    'ﾒﾆｭｰ区分(0:ﾒﾆｭｰ/1:半製品)
Dim agstrYoyaku     '予約日
Dim agstrFoodCnt    '設定食材数

Dim agstrUpdDate  '更新日時
Dim agstrFirstFlg '初回起動ﾌﾗｸﾞ
Dim agstrFileName 'DL対象ﾌｧｲﾙ名(初期値)

Dim agintSubmitFlg '登録成功時=1(画面を閉じる),それ以外0

%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=MASTER_STYLESHEET%>">
<title>レシピマスタ</title>
</head>

<script Language="JavaScript">
<!--


function ajFileInputCheck()
{
	var FileName;
	var objFileSys;
	var objFile;
	
	//ﾌｧｲﾙ存在ﾁｪｯｸ用
	var fs;
	var str;
	
	FilePath = frmUpLoad.txtULFile.value;
	
	// 入力がない場合
	if(FilePath == ""){
		alert("ファイル名を入力してください");
		return false;
	}
	
	try {
			fs = new ActiveXObject("Scripting.FileSystemObject");
			if(fs.FileExists(FilePath)){
			}else{
				alert("入力されたファイルが見つかりません。");
				return false;
			}
	} catch(e) {
		for (var i=0; i<FilePath.length; i++) {
			if (i==1) {
				//if (str.charAt(i)==':') {
				//} else {
				//	alert("参照ボタンからファイルを選択してください。")
				//	return false;
				//}
			}
		}
	}

	// ﾌﾗｸﾞ設定(0=登録実行時)
	frmUpLoad.hidWorkFlg.value = "Ins";
	
	// submit
	frmUpLoad.submit();
}

function ajBtnDeleteClick()
{
	var jResult

	// 確認メッセージ
	jResult = confirm("ファイルを削除してもよろしいですか");
	if(jResult == false){
		return false;
	}

	// ﾌﾗｸﾞ設定(1 = 削除実行時)
	frmFileDel.hidWorkFlg.value = "Del"; 
	
	// submit
	frmFileDel.submit();
}

function ajBtnFileDLClick()
{
	// ダウンロードボタン(添付ファイル)クリック
	// ﾌﾗｸﾞ設定(3 = 添付ファイルDL実行時)
	frmFileDel.hidWorkFlg.value = 3;
	
	// submit
	frmFileDel.submit();
}

function ajFileUpLoad(jSubmitFlg)
{
	if(jSubmitFlg == 1){
		ajPopUpWinClose();
	}
}

function ajPopUpWinClose()
{
	// 明細を更新する
	window.opener.document.frmAction.hidKensakuHoukou.value = "";
	window.opener.document.frmAction.hidTotalData.value = null;
	window.opener.document.frmAction.hidRcdNumber.value = null;
	window.opener.document.frmAction.submit();
}
//-->
</script>


<%	
	'パラメータ初期設定
	agstrWorkFlg  = cstr(Request("hidWorkFlg"))
	agstrOpenMode = cstr(Request("hidOpenMode"))
	agstrWkTenpoCd  = cstr(Request("hidTenpoCd"))
	agstrMenuCd   = cstr(Request("hidMenuCd"))
	agstrWkGyotaiCd = cstr(Request("hidGyotaiCd"))
	agstrOldNewKbn = cstr(Request("hidOldNewKbn"))
	agstrRecipeKbn = cstr(Request("hidRecipeKbn"))
	agstrMenuKbn   = cstr(Request("hidMenuKbn"))
	agstrFirstFlg = cstr(Request("hidFirstFlg"))
	agstrYoyaku  = cstr(Request("hidYoyaku"))
	agstrFoodCnt  = Trim(cstr(Request("hidFoodCnt")))
	agintSubmitFlg = 0
	
	'現在日時取得
	dim xNowDate
	xNowDate = cstr(Now())
	xNowDate = Replace(xNowDate, "/", "")
	xNowDate = Replace(xNowDate, ":" , "")
	xNowDate = Replace(xNowDate, " " , "")
	
	'DL用デフォルトファイル名設定
	agstrFileName = "recipe_" & agstrMenuCd & xNowDate
	
	'店舗コード・業態コード設定
	'nullの場合、"0"を設定する(SQLエラー回避)
	if agstrWkGyotaiCd = "" then
		agstrGyotaiCd = "0"
	else
		agstrGyotaiCd = agstrWkGyotaiCd
	end if
	
	if agstrWkTenpoCd = "" then
		agstrTenpoCd = "0"
	else
		'店舗コードがnot nullの場合、業態コードを0に設定する
		agstrTenpoCd = agstrWkTenpoCd
		agstrGyotaiCd = "0"
	end if
	
	if isNull(agstrOpenMode) then
		agstrOpenMode = 0
	end if

	'メイン処理
	call asMain
	
	'データベース接続解除
	call cfCloseDatabase
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: asMain
'*  版数　　　: 001
'*  機能概要　: ファイルUL/DL画面主処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2009/11/30 Rev 9.11.30 新規作成  by 池松
'************************************************************************
		
	'セッションチェック
	if not cfSessionChk then 
		exit sub
	end if

	'データベース接続
	if not(cfConnectDatabase) then 
		call asErrorHTML(99)
		exit sub
	end if
	
	'ファイルダウンロード時
	if Request("hidWorkFlg") = "3" then
		call afFileDL
		exit sub
	end if
	
	objConn.BeginTrans
	
	'初回起動時かつ更新モードの場合、マスタに登録を行う
	if agstrFirstFlg = "1" and agstrOpenMode = "0" then
		if not afInsertData() then
			'エラー出力
			call asErrorHTML(99)
			exit sub
		end if
	end if
		
	'削除モードの場合、削除処理を行う
	if agstrWorkFlg = "Del" then

		'マスタの削除処理
		if not asDeleteFile("MST") then
			'エラー出力
			call asErrorHTML(99)
			exit sub
		else
			'削除時、WKデータINSERT
			if not afInsertData() then
				'エラー出力
				call asErrorHTML(99)
				exit sub
			end if
		end if
		
	elseif agstrWorkFlg = "" and agstrFirstFlg = "" then
		if not afFileUL() then
			exit sub
		end if
	end if
	
	objConn.CommitTrans
	
	'初回起動でない場合、画面を閉じるフラグを設定する
	if agstrFirstFlg <> "1" then
		agintSubmitFlg = 1
	end if
	
	'初回起動フラグを0に戻す
	if agstrFirstFlg = "1" or agstrFirstFlg = "" then
		agstrFirstFlg = "0"
	end if	
	
	'HTML文作成
	call asMakeHTML
	
end sub
%>

<%
function asDeleteFile(xKbn)
'************************************************************************
'*  関数名　　: asDeleteFile
'*  版数　　　: 001
'*  機能概要　: ファイル削除処理
'*  引数　　　: xKbn DelFile:削除ボタン押下時
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2009/11/30 Rev 9.11.30 新規作成  by 池松
'************************************************************************
Dim xSql
Dim xCnt
		
	'初期化
	asDeleteFile = false
		
	select case xKbn
	case "WK_OPEN" 
		'登録モード初期OPEN時
		xSql = "DELETE "
		xSql = xSql & "FROM WM_ﾒﾆｭｰﾚｼﾋﾟ添付 "
		xSql = xSql & " WHERE"
		xSql = xSql & " SESSIONID = '" & SESSION.SessionID & "' "
		xSql = xSql & " AND 企業CD = " & cstr(Session("wk_ComCD")) & " "
		xSql = xSql & " AND ﾕｰｻﾞID = " & "'" & Session("LogonID") & "' "
		xSql = xSql & " AND 作成日付 = '9999/99/99' "
	case "MST"
		'マスタデータ削除
		xSql = "DELETE "
		xSql = xSql & "FROM M_ﾒﾆｭｰﾚｼﾋﾟ添付 "
		xSql = xSql & " WHERE"
		xSql = xSql & " 企業CD = " & cstr(Session("wk_ComCD")) & " "
		xSql = xSql & " AND 店舗CD = " & agstrTenpoCd & " "
		xSql = xSql & " AND 業態CD = " & agstrGyotaiCd & " "
		xSql = xSql & " AND ﾒﾆｭｰCD = '" & agstrMenuCd & "' " 
		xSql = xSql & " AND 新旧区分 = " & agstrOldNewKbn
	case "WK"
		'登録処理終了時or失敗時
		xSql = "DELETE "
		xSql = xSql & "FROM WM_ﾒﾆｭｰﾚｼﾋﾟ添付 "
		xSql = xSql & "WHERE "
		xSql = xSql & "SESSIONID = '" & SESSION.SessionID & "'" & " AND "
		xSql = xSql & "企業CD = " & Session("wk_ComCD") & " AND "
		xSql = xSql & "ﾕｰｻﾞID = '" & Session("LogonID") & "' AND "
		xSql = xSql & "作成日付 = '9999/99/99'"
	end select
	
	'sql実行
	objConn.execute xSql, xCnt
	If err<>0 then
		call csOutputLogTxt(err.number, "asDeleteFile(file_pop_up.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf310")
		if xKbn = "MST" then
			CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
		call asDisplayMsg(99)
		exit function
	Else
		if xKbn = "MST" then
			CALL csInsLog(1,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	end If
	
	'戻り値設定
	asDeleteFile = true
	
	end function
%>


<%
function afFileDL()
'************************************************************************
'*  関数名　　: afFileDL 
'*  版数　　　: 001
'*  機能概要　: ファイルのダウンロード(添付ファイルが存在する場合)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/30 Rev 9.11.30 新規作成 by 池松
'************************************************************************
Dim FileNm			'ダウンロード対象ファイル名
Dim Buffer
Dim FSO				'FileSystemObject
Dim xSql
Dim xTemp
Dim xData()
Dim xResult
Dim baspobj
Dim xFileName
Dim byData
Dim xTblName
Dim xSession

	afFileDL=false
	
	'SQL文作成
	xSql = "SELECT 添付ファイル, 添付ﾌｧｲﾙ名 FROM M_ﾒﾆｭｰﾚｼﾋﾟ添付" & " WHERE "
	xSql = xSql & " 企業CD = " & cstr(Session("wk_ComCD")) & " "
	xSql = xSql & " AND 店舗CD = " & agstrTenpoCd & " "
	xSql = xSql & " AND 業態CD = " & agstrGyotaiCd & " "
	xSql = xSql & " AND ﾒﾆｭｰCD = '" & agstrMenuCd & "' " 
	xSql = xSql & " AND 新旧区分 = " & agstrOldNewKbn
	
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG
		Response.Write xSql
		call asErrorHTML(99)
	
	case SQL_DATA_NONE
		call asErrorHTML(50)
	case SQL_SUCCESS
		xFileName = cstr(xData(1,0))
		Response.ContentType = "application/octet-stream;name=" & xFileName
		Response.Clear
		Response.AddHeader "Content-Disposition","attachment;filename=" & xFileName
		set baspobj = Server.CreateObject("BASP21")
		Response.AddHeader "Content-Length", ubound(xData(0,0))+1
		Response.Flush
		Response.BinaryWrite(xData(0,0))
		set baspobj=nothing
		Response.End

	end select
			
	afFileDL = true
	
end function
%>


<%
function afInsertData()
'************************************************************************
'*  関数名　　: afInsertData
'*  版数　　　: 001
'*  機能概要　: ワークへデータの登録を行う
'*  引数　　　: 無し
'*  戻り値　　: true or  false
'*  備考　　　: レシピマスタ
'*  更新履歴　: 2009/11/30 Rev 9.11.30 新規作成 by 池松
'************************************************************************
Dim xSql

	'初期化
	afInsertData = false
	
	'既存の一時保存データがある場合、削除
	if not asDeleteFile("WK") then
		call csOutputLogTxt(err.number, "afInsertData(pop_file_up.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf310")
		call asErrorHTML(99)
		exit function
	end if

	xSql = "INSERT INTO WM_ﾒﾆｭｰﾚｼﾋﾟ添付( "
	xSql = xSql & "SESSIONID, 企業CD, 業態CD, 店舗CD, ﾒﾆｭｰCD, 新旧区分, ﾕｰｻﾞID, 作成日付, 更新日付) "
	xSql = xSql & "VALUES( "
	xSql = xSql & "'" & Session.SessionID & "', "
	xSql = xSql & cstr(Session("wk_ComCD")) & ", "
	xSql = xSql & agstrGyotaiCd & ", "
	xSql = xSql & "'" & agstrTenpoCd & "', "
	xSql = xSql & "'" & agstrMenuCd & "', "
	xSql = xSql & agstrOldNewKbn & ", "
	xSql = xSql & "'" & cstr(Session("LogonID")) & "', "
	xSql = xSql & "'9999/99/99', "
	xSql = xSql & "'" & cstr(Now()) & "')"	

	objConn.execute xSql
	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afInsertData(pop_file_up.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf310")
		call asErrorHTML(99)
		exit function
	end if
	 
	'返り値設定
	afInsertData = true

end function
%>


<%
function afFileUL()
'************************************************************************
'*  関数名　　: afFileUL()
'*  版数　　　: 001
'*  機能概要　: ファイルのアップロード
'*  引数　　　: なし
'*  戻り値　　: true or false
'*  備考　　　: レシピマスタ
'*  更新履歴　: 2009/11/30 Rev 9.11.30 新規作成 by 池松
'************************************************************************
Dim b
Dim gazoData
Dim baspobj
Dim cntest
Dim aaa
Dim agstrSql
Dim xfilename

Dim xResult
Dim xData()
Dim xTemp
Dim xPos
Dim fsize
Dim xCnt

on error resume next
	
	'初期化
	afFileUL = false
	
	'UL画像ﾌｧｲﾙを処理する
	b=Request.BinaryRead(Request.TotalBytes)
	
	set baspobj = Server.CreateObject("BASP21")
	gazoData=baspobj.FormBinary(b,"txtULFile")
	aaa=baspobj.FormFileName(b,"txtULFile",0)
	if aaa="" then
		Response.end
	end if
	
	'ファイル名の取得
	xPos = InstrRev( aaa, "\" )
	xfilename = Mid(aaa, xPos + 1, Len(aaa) - xPos)
	Set cntest=server.CreateObject ("ADODB.command")
	

	fsize = baspobj.FileCheck(aaa)

	'1M以上はエラーとする
	if fsize > 1048576 then
		call asErrorHTML(2)
		exit function
	end if
	

	'キー項目の取得(wkより)
	if not asGetKeyFromWkTbl() then
		call asErrorHTML(99)
		exit function
	end if
	
	'存在チェック
	agstrSql = "SELECT count(*) FROM M_ﾒﾆｭｰﾚｼﾋﾟ添付 "
	agstrSql = agstrSql & "WHERE "
	agstrSql = agstrSql & "企業CD = " & Session("wk_ComCD") & " "
	agstrSql = agstrSql & "AND 業態CD = " & agstrGyotaiCd & " "
	agstrSql = agstrSql & "AND 店舗CD = " & agstrTenpoCd & " "
	agstrSql = agstrSql & "AND ﾒﾆｭｰCD = '" & agstrMenuCd & "' "
	agstrSql = agstrSql & "AND 新旧区分 = " & agstrOldNewKbn
	
	xResult = cfMkArraySearchData(agstrSql,xTemp,xData,false)
	select case xResult
	case SQL_NG
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
		
	case SQL_SUCCESS
		'データがある場合、エラー
		if xData(0,0) > 0 then
			call asErrorHTML(20)
			exit function
		end if
	end select
	
	'画像ﾃﾞｰﾀInsert
	agstrSql = "INSERT INTO M_ﾒﾆｭｰﾚｼﾋﾟ添付( "
	agstrSql = agstrSql & "企業CD, 業態CD, 店舗CD, ﾒﾆｭｰCD, 新旧区分, 添付ﾌｧｲﾙ, 添付ﾌｧｲﾙ名, ﾕｰｻﾞID, 更新日付) "
	agstrSql = agstrSql & "VALUES( "
	agstrSql = agstrSql & Session("wk_ComCD") & ", "
	agstrSql = agstrSql & agstrGyotaiCd & ", "
	agstrSql = agstrSql & agstrTenpoCd & ", "
	agstrSql = agstrSql & "'" & agstrMenuCd & "', "
	agstrSql = agstrSql & agstrOldNewKbn & ", "
	agstrSql = agstrSql & "?"  & ", "
	agstrSql = agstrSql & "'" & xfilename & "', "
	agstrSql = agstrSql & "'" & Session("LogonID") & "', "
	agstrSql = agstrSql & "'" & cstr(Now()) & "')"
	

	cntest.Activeconnection = objConn
	cntest.CommandText = agstrSql
	cntest.parameters(0).value=gazoData
	cntest.execute xCnt
	if err<>0 then
		call csOutputLogTxt(err.number, "(pop_file_up.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gmf310")
		'一時ファイルの削除
		call asDeleteFile("WK")
		CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asErrorHTML(99)
	else
		CALL csInsLog(1,agstrSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
    set baspobj=nothing
    
    '一時ファイルの削除
    if not asDeleteFile("WK") then
		exit function 
    end if
    
    '返り値設定
    afFileUL = true

end function
%>

<%
function asGetULFileName()
'************************************************************************
'*  関数名　　: asGetULFileName()
'*  版数　　　: 001
'*  機能概要　: ULされたファイル名を取得する
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　: レシピマスタ
'*  更新履歴　: 2009/11/30 Rev 9.11.30 新規作成 by 池松
'************************************************************************
Dim xResult
Dim xData()
Dim xTemp
Dim xPos
Dim xSql

	'初期化
	asGetULFileName = false
	
	'存在チェック
	xSql = "SELECT 添付ﾌｧｲﾙ名 FROM M_ﾒﾆｭｰﾚｼﾋﾟ添付 "
	xSql = xSql & "WHERE "
	xSql = xSql & "企業CD = " & Session("wk_ComCD") & " "
	xSql = xSql & "AND 業態CD = " & agstrGyotaiCd & " "
	xSql = xSql & "AND 店舗CD = " & agstrTenpoCd & " "
	xSql = xSql & "AND ﾒﾆｭｰCD = '" & agstrMenuCd & "' "
	xSql = xSql & " AND 新旧区分 = " & agstrOldNewKbn
	
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
		call asErrorHTML(50)
		exit function
	case SQL_SUCCESS
		agstrFileName = xData(0,0)
	end select
	
	asGetULFileName = true

end function
%>

<%
function asGetKeyFromWkTbl()
'************************************************************************
'*  関数名　　: asGetKeyFromWkTbl()
'*  版数　　　: 001
'*  機能概要　: wk_ﾒﾆｭｰﾚｼﾋﾟ添付よりkey項目(業態/店舗/ﾒﾆｭｰCD)を取得する
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　: レシピマスタ
'*  更新履歴　: 2009/11/30 Rev 9.11.30 新規作成 by 池松
'************************************************************************
Dim xSql
Dim xResult
Dim xData()	
Dim xTemp
	
	'初期化
	asGetKeyFromWkTbl = false
	
	xSql = "SELECT 業態CD, 店舗CD, ﾒﾆｭｰCD, 新旧区分 FROM WM_ﾒﾆｭｰﾚｼﾋﾟ添付 "
	xSql = xSql & "WHERE "
	xSql = xSql & "SESSIONID = '" & SESSION.SessionID & "'" & " AND "
	xSql = xSql & "企業CD = " & Session("wk_ComCD") & " AND "
	xSql = xSql & "ﾕｰｻﾞID = '" & Session("LogonID") & "' AND "
	xSql = xSql & "作成日付 = '9999/99/99'"
	
	'sql実行
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG
		call csOutputLogTxt(err.number, "asGetKeyFromWkTbl(pop_file_up.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf310")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
		call csOutputLogTxt(err.number, "asGetKeyFromWkTbl(pop_file_up.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf310")
		call asErrorHTML(99)
		exit function
	case SQL_SUCCESS
		'キー項目設定
		agstrGyotaiCd = cstr(xData(0,0))
		agstrTenpoCd  = cstr(xData(1,0))
		agstrMenuCd   = cstr(xData(2,0))
		agstrOldNewKbn = cstr(xData(3,0))
	end select

	'返り値設定
	asGetKeyFromWkTbl = true

end function
%>


<%
sub asDeleteTempData()
'************************************************************************
'*  関数名　　: asDeleteTempData()
'*  版数　　　: 001
'*  機能概要　: 一時データの削除
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　: レシピマスタ
'*  更新履歴　: 2009/11/30 Rev 9.11.30 新規作成 by 池松
'************************************************************************
	Dim xSql
	
	xSql = "DELETE "
	xSql = xSql & "FROM WM_ﾒﾆｭｰﾚｼﾋﾟ添付 "
	xSql = xSql & "WHERE "
	xSql = xSql & "SESSIONID = '" & SESSION.SessionID & "'" & " AND "
	xSql = xSql & "企業CD = " & Session("wk_ComCD") & " AND "
	xSql = xSql & "ﾕｰｻﾞID = '" & Session("LogonID") & "' AND "
	xSql = xSql & "作成日付 = '9999/99/99'"
	
	'sql実行
	objConn.execute xSql, xCnt
	If err<>0 then
		call csOutputLogTxt(err.number, "asDeleteTempData(pop_file_up.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf310")
		call asErrorHTML(99)
		exit sub
	end If

	end sub
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: asMakeHTML
'*  版数　　　: 001
'*  機能概要　: ファイルUL/DL画面HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2009/11/30 Rev 9.11.30 新規作成  by 池松
'************************************************************************
Dim xDisabled
Dim xTmpDLDisabled

	'削除ボタンの使用可否設定(店舗ログイン時、使用不可)
	xDisabled = ""
	xTmpDLDisabled = ""
	if cstr(Session("wk_ComType")) = 4 then
		xDisabled = "disabled"
	end if
	
	if agstrFoodCnt = "" then
		xTmpDLDisabled = "disabled"
	end if

%>
	<body onload="ajFileUpLoad(<%=agintSubmitFlg%>);">
	
<%
	'登録･削除後は画面をすぐ閉じる為、以下のフォームを作らない
	if agintSubmitFlg <> 1 then
    '****************ファイルULモードで画面を開いた場合 ****************
		if agstrOpenMode = "0" then %>
		<center>
			<table border="0">
				<tr><td align=center valign=center colspan="3">
				<% 'ﾌｧｲﾙUL用ﾌｫｰﾑ %>
				<form enctype="multipart/form-data" method="post" name="frmUpLoad" action="pop_file_up.asp" target="_self">
					<table border="1" cellspacing="1" cellpadding="2" bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>" 
						   bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" 
						   bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">
						<tr>
							<td bgcolor="<%=MASTER_TABLE_TITLE%>" width="100px" nowrap>
								<font color="white">ファイル</font></td>
							<td colspan="3" nowrap bgcolor="<%=MASTER_TABLE_FIELD%>">
								<input type="file" name="txtULFile" style="width:350px" <%=xDisabled%>></td>
						</tr>
					</table>
							
					<% '隠し項目 %>
					<input type="hidden" name="hidWorkFlg"  id="hidWorkFlg"  value=<%=agstrWorkFlg%>>
					<input type="hidden" name="hidOpenMode" id="hidOpenMode" value=<%=agstrOpenMode %>>
					<input type="hidden" name="hidTenpoCd"  id="hidTenpoCd"  value=<%=agstrWkTenpoCd %>>
					<input type="hidden" name="hidGyotaiCd" id="hidGyotaiCd" value=<%=agstrWkGyotaiCd %>>
					<input type="hidden" name="hidMenuCd"   id="hidMenuCd"   value=<%=agstrMenuCd %>>
					<input type="hidden" name="hidUpdDate"  id="hidUpdDate"  value=<%=agstrUpdDate %>>
					<input type="hidden" name="hidFirstFlg" id="hidFirstFlg" value=<%=agstrFirstFlg %>>
					<input type="hidden" name="hidSubmitFlg" id="hidSubmitFlg" value=<%=agintSubmitFlg %>>
					<input type="hidden" name="hidFoodCnt"   id="hidFoodCnt" value=<%=agstrFoodCnt%>>
				</form>
				
				<% 'ﾃﾝﾌﾟﾚｰﾄﾌｧｲﾙDL用ﾌｫｰﾑ %>
				<form method="post" name="frmTempDownload" action="crw.asp" target="_self">
					<input type="hidden" name="hidTenpoCd_DL"  id="hidTenpoCd_DL"  value=<%=agstrWkTenpoCd %>>
					<input type="hidden" name="hidGyotaiCd_DL" id="hidGyotaiCd_DL" value=<%=agstrWkGyotaiCd %>>
					<input type="hidden" name="hidMenuCd_DL"   id="hidMenuCd_DL"   value=<%=agstrMenuCd %>>
					<input type="hidden" name="hidOldNewKbn" id="hidOldNewKbn" value=<%=agstrOldNewKbn %>>
					<input type="hidden" name="hidRecipeKbn" id="hidRecipeKbn" value=<%=agstrRecipeKbn%>> 
					<input type="hidden" name="hidMenuKbn"   id="hidMenuKbn"   value=<%=agstrMenuKbn%>>
					<input type="hidden" name="hidYoyaku"    id="hidYoyaku" value=<%=agstrYoyaku%>>
					<input type="hidden" name="hidPhase"     id="hidPhase"  value="1">
					<input type="hidden" name="hidFoodCnt"   id="hidFoodCnt" value=<%=agstrFoodCnt%>>
				</form>
					
						
				</tr>
				<tr>	
					<td align="right">
						<input type="button" value="商品情報ﾀﾞｳﾝﾛｰﾄﾞ" style="HEIGHT:25px;WIDTH:120px" id="btnDownload" name="btnDownload" onclick="frmTempDownload.submit();" <%=xTmpDLDisabled%>>					
					</td>
					<td width="10px"></td>
					<td align="left">
						<input type="button" value="登　録" style="HEIGHT:25px;WIDTH:80px" id="btnInsert" name="btnInsert" onclick="ajFileInputCheck();" <%=xDisabled%>></td>	
				</tr>
			</table>
			
		</center>

<%  '****************ファイルULモードで画面を開いた場合(ここまで) ****************
		else
    '****************ファイルDLモードで画面を開いた場合(ここから) ****************
			
			'DLﾌｧｲﾙ名を取得する
			 if not asGetULFileName then
				call asErrorHTML(99)
				exit sub
			 end if
	%>
			<center>
			<table border="0">
				<tr>
					<td align=center valign=center colspan="3">
						<FORM action="pop_file_up.asp" method="post" name="frmFileDel" target="_self">	
							<table border="1" cellspacing="1" cellpadding="2" bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>" 
								   bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" 
								   bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">
								<tr>
									<td bgcolor="<%=MASTER_TABLE_TITLE%>" width="100px" nowrap>
										<font color="white">ファイル</font></td>
									<td nowrap bgcolor="<%=MASTER_TABLE_FIELD%>">
										<input type="text" name="txtDLFile" style="width:300px" value="<%=agstrFileName%>"></td>
									<td nowrap bgcolor="<%=MASTER_TABLE_FIELD%>">
										<input type="button" name="btnDelete" id="btnDelete" value="削　除" onclick="ajBtnDeleteClick()" <%=xDisabled%>></td>
								</tr>
							</table>
							
							<% '隠し項目 %>
							<input type="hidden" name="hidWorkFlg"  id="hidWorkFlg"  value=<%=agstrWorkFlg%>>
							<input type="hidden" name="hidOpenMode" id="hidOpenMode" value=<%=agstrOpenMode %>>
							<input type="hidden" name="hidTenpoCd"  id="hidTenpoCd"  value=<%=agstrWkTenpoCd %>>
							<input type="hidden" name="hidGyotaiCd" id="hidGyotaiCd" value=<%=agstrWkGyotaiCd %>>
							<input type="hidden" name="hidMenuCd"   id="hidMenuCd"   value=<%=agstrMenuCd %>>
							<input type="hidden" name="hidUpdDate"  id="hidUpdDate"  value=<%=agstrUpdDate %>>
							<input type="hidden" name="hidFirstFlg" id="hidFirstFlg" value=<%=agstrFirstFlg %>>
							<input type="hidden" name="hidOldNewKbn" id="hidOldNewKbn" value=<%=agstrOldNewKbn %>>
							<input type="hidden" name="hidRecipeKbn" id="hidRecipeKbn" value=<%=agstrRecipeKbn%>> 
							<input type="hidden" name="hidMenuKbn"   id="hidMenuKbn"   value=<%=agstrMenuKbn%>>
							<input type="hidden" name="hidYoyaku"    id="hidYoyaku"	  value=<%=agstrYoyaku%>>
							<input type="hidden" name="hidSubmitFlg" id="hidSubmitFlg" value=0>
							<input type="hidden" name="hidFoodCnt"   id="hidFoodCnt" value=<%=agstrFoodCnt%>>
						</FORM>
					</td>
				<tr>
					<td>
						<FORM action="pop_file_up.asp" method="post" name="frmDownload" target="frmDownload">
							<td align="center">
								<input type="button" value="商品情報ﾀﾞｳﾝﾛｰﾄﾞ" style="HEIGHT:25px;WIDTH:120px" id="btnDownLoad" name="btnDownLoad" onclick="ajBtnFileDLClick();">
							</td>
						</FORM>
					</td>
				</tr>
			</table>
			</center>
<% '****************ファイルDLモードで画面を開いた場合(ここまで) ****************
		end if
	end if
%>
	</body>
	</html>

<%
	end sub
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: pErr:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/30 Rev 9.11.30 新規作成 by 池松
'************************************************************************
Dim xMsg

	select case pErr
	case SQL_DATA_NONE
		xMsg="検索データはありませんでした"
	case 2
		xMsg="アップロード可能なファイルのサイズは１Mまでです。"
	case 20
		xMsg="既にファイルが登録されている可能性があります。<BR>検索を実行し、一覧を更新してください。"
	case 50
		xMsg="対象のファイルは削除されている可能性があります。<BR>検索を実行し、一覧を更新してください。"
	case 99
		xMsg="データベースエラー(管理者に問い合わせてください)"
	case else
		xMsg="処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select
	
%>
	<BODY onUnLoad="ajFileUpLoad(1);">
	<FORM name="frmErr">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
		<br>
		<font color="red"><strong><%=xMsg%></strong></font>
		<br><br>
		<input type="button" value="閉じる" style="HEIGHT:25px;WIDTH:90px" onclick="window.close();">
	</center>
	</td></tr></table>
	</body>
	</html>
<%	
end sub
%>
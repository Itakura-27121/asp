<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : list.asp
'*  機能概要    : 未使用食材一覧を作成
'*  備考        :
'*  更新履歴    : 2004/11/29 Ver 001 版数を001とする  by 山村
'*              : 2006/11/14 Ver 002 条件追加,一部VB化  by 山村
'*              : 2014/03/18 履歴テーブル登録でエラーになるバグ修正 by 鈴木
'*              : 2015/08/10 CInt関数をCLngに変更 by 樋野
'*              : Rev 22.1.11  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.1.12  No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 横尾
'************************************************************************
'Const CON_DEBUG="Debug"
Const CON_DEBUG=""

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

function ajCommandOn(pFlg)
{
    parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	if (pFlg==0){
	    parent.fraCommand.imgDelete.removeAttribute("disabled");
		parent.fraCommand.imgDelete.src="images/delete.gif";
	}else{
	    parent.fraCommand.imgDelete.setAttribute("disabled", true);
		parent.fraCommand.imgDelete.src="images/delete_disable.gif";
	}
	
}

function ajChgPage(pKbn){
	frmList.hidKensakuHoukou.value=pKbn;
	frmList.submit();
}

var subWin
function afOpenWindow()
{
	var url
	var option
	url = 'Warning.asp'

	option = 'width=680,height=200,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

	subWin = window.open(url,'subWindow',option)
}

function MovePage(xNum)
{
	frmList.hidKensakuHoukou.value=1;
	frmList.hidRcdNumber.value=<% = Request("selKensu")%> * (xNum - 2);
	frmList.submit();
}
//-->

//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}

//-->
</script>
<% 
	
	Dim aplngKigyoCd			'ﾛｸﾞｲﾝ企業CD
	Dim apintComType			'利用区分
	Dim apstrDelSyokuzai()		'削除可能食材
	Dim apstrSysDay				'ｼｽﾃﾑ日付
	Dim apstrWkTime				'WK作成時間
	Dim apstrSession			'SESSIONID
	Dim apintHyojiKensu
	Dim apintCnt
	Dim apintKensakuHoukou
	Dim apintRcdNum
	Dim apstrOnload
	Dim apstrSyokuzaiFrom
	Dim apstrSyokuzaiTo
	Dim apstrSyokuzaiNm
	Dim apintToriatukaiKbn
	Dim apintDelCnt
		
	'メイン
	call asMain
	call cfCloseDataBase
	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		'ﾃﾞﾊﾞｯｸﾞ
		call csOutputLogTxt(err.number, "関数【cfConnectDatabase】" & err.Description, "Error","gmfb20")
		exit sub
	end if
	
	aplngKigyoCd = Session("wk_ComCD")		'企業CD
	apintComType = Session("wk_ComType")	'利用区分
	apintHyojiKensu = Request("selKensu")	'表示件数
	apstrSession = Session.SessionID		'SESSIONID
	apstrSysDay  = Format(now,"yyyy/mm/dd")	'ｼｽﾃﾑ日付
	if Request("hidWkTime")="" then			'WK作成時間
		apstrWkTime=Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	else
		apstrWkTime=left(Request("hidWkTime"),10) & " " & right(Request("hidWkTime"),8) 
	end if
	if Request("hidKensakuHoukou")="" then
		'初期画面
		apintKensakuHoukou = 0	
		apstrOnload="afOpenWindow();"
	else
		apintKensakuHoukou = Request("hidKensakuHoukou")
	end if
	apintRcdNum = Request("hidRcdNumber")	'ﾚｺｰﾄﾞ番号
	
	apstrSyokuzaiFrom = Request("txtSyokuzaiFrom")
	apstrSyokuzaiTo = Request("txtSyokuzaiTo")
	apstrSyokuzaiNm = Request("txtSyokuzaiNm")
	apintToriatukaiKbn = Request("radToriDay")	
	apintDelCnt=0
	select case Request("hidPhase")
	case "1"
		if Not(afDelSyokuzai) then exit sub
		if apintDelCnt=0 then
			call asDisplayMsg(4)
		else
			call asDisplayMsg(3)
		end if
	case "2"
		if Not(afGetInfo) then exit sub
	case "3"
		if Not(afWkUpd) then exit sub
		call asEditHTML
	case else
		if Not(afGetSyokuzai) then exit sub
		if Not(afGetInfo) then exit sub
	end select
	
end sub
%>

<%
Function afGetSyokuzai
'************************************************************************
'*  関数名　　: afGetSyokuzai
'*  版数　　　: 003
'*  機能概要　: 削除可能ﾃﾞｰﾀ検出
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/11/29 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2006/11/13 Ver 002 WK作成部VB化  by 山村
'*  更新履歴　: 2015/08/10 Ver 003 CInt関数をCLngに変更 by 樋野
'************************************************************************
Dim xSql		'SQL
Dim xWhere		'WHERE
Dim xCommand	'Command引数用
Dim wshShell
'Dim xResult		'検索結果
'Dim xCnt		'件数
'Dim xDelCnt		'削除件数
'Dim xChkTbl()   '食材実績ﾁｪｯｸﾃｰﾌﾞﾙ
'Dim xIdx		'ｲﾝﾃﾞｯｸｽ

On error Resume Next

	afGetSyokuzai=false

	xWhere = ""
	if apstrSyokuzaiFrom<>"" then
		xWhere = xWhere & " AND M_企業食材.企業食材CD >= ''" & apstrSyokuzaiFrom & "''"
	end if
	if apstrSyokuzaiTo<>"" then
		xWhere = xWhere & " AND M_企業食材.企業食材CD <= ''" & apstrSyokuzaiTo & "''"
	end if
	if apstrSyokuzaiNm<>"" then
		xWhere = xWhere & " AND M_企業食材.企業食材名称 Like ''%" & apstrSyokuzaiNm & "%''"
	end if
	select case clng(apintToriatukaiKbn)
	case 0
		xWhere = xWhere & " AND M_業者企業食材.取扱終了日 <> ''9999/99/99''"
	case 1
		xWhere = xWhere & " AND M_業者企業食材.取扱終了日 = ''9999/99/99''"
	end select
	
'2006/11/13 追加 --S
	xSql = " INSERT INTO WM_未使用食材ｽﾃｰﾀｽ (SESSIONID,作成日時,企業CD,処理ｽﾃｰﾀｽ,WHERESQL) "
	xSql = xSql & " VALUES ("
	xSql = xSql & " '" & apstrSession & "'"
	xSql = xSql & ",'" & apstrWkTime & "'"
	xSql = xSql & "," & aplngKigyoCd 
	xSql = xSql & ",0"
	xsql = xSql & ",'" & xWhere & "')"
	
	objConn.execute xSql
	if err<>0 then
	'ｴﾗｰ
		call asDisplayMsg(99)
		'ﾃﾞﾊﾞｯｸﾞ
		call csOutputLogTxt(err.number, "関数【afGetSyokuzai】" & err.Description, "Error","gmfb20")
		exit function
	end if

	xCommand = ASPIT_TYPE
	xCommand = xCommand & RIGHT("00000000" & cstr(aplngKigyoCd),8)  
	xCommand = xCommand & RIGHT("                    " & cstr(apstrSession),20)
	xCommand = xCommand & cstr(apstrWkTime)
	xCommand = xCommand & RIGHT("        " & cstr(Session("LogonID")),8)

	'WK作成EXE作成
	Set wshShell = Server.CreateObject("WScript.Shell")

	wshShell.Run SERVER_EXEPATH & "gmfb20.exe " & xCommand 	

	Set wshShell=Nothing

	if err<>0 then
	'ｴﾗｰ
		call asDisplayMsg(80)
		call csOutputLogTxt(err.number, "関数【afGetSyokuzai(exe起動)】" & err.Description, "Error","gmfb20")
		exit function
	end if
	
'2006/11/13 追加 --e
	
'2006/11/13 削除 --S
'	xSql = " INSERT INTO WM_未使用食材削除"
'	xSql = xSql & " SELECT '" & apstrSession & "','" & apstrWkTime & "',M_企業食材.企業CD"
'	xSql = xSql & ",M_企業食材.企業食材CD,M_企業食材.企業食材名称,業者CD,仕入先略称,M_業者企業食材.取扱終了日,0"
'	xSql = xSql & " FROM M_企業食材"
'	xSql = xSql & " LEFT JOIN M_業者企業食材"
'	xSql = xSql & "	 ON M_企業食材.企業CD=M_業者企業食材.企業CD"
'	xSql = xSql & " AND M_企業食材.旧食材ID=M_業者企業食材.食材ID"
'	xSql = xSql & " LEFT JOIN M_企業仕入先"
'	xSql = xSql & "	 ON M_業者企業食材.企業CD=M_企業仕入先.企業CD"
'	xSql = xSql & "	AND M_業者企業食材.業者CD=M_企業仕入先.仕入先CD"
'	xSql = xSql & " WHERE M_企業食材.企業CD=" & aplngKigyoCd
'	xSql = xSql & " AND M_業者企業食材.取扱終了日<'" & apstrSysDay & "'"
'	xSql = xSql & " AND M_企業食材.新仕入先開始日='9999/99/99'"
'	xSql = xSql & " ORDER BY M_企業食材.企業食材CD"
'	
'	xCnt=0
'	objConn.execute xSql,xCnt
'	
'	if err<>0 then
'	'ｴﾗｰ
'		call asDisplayMsg(99)
'		exit function
'	end if
'	
'	if cint(xCnt)=0 then
'	'ﾃﾞｰﾀ無し
'		call asDisplayMsg(1)
'		exit function
'	end if		
'	
'	xSql = " SELECT 変換元ﾃｰﾌﾞﾙ名,変換名称"
'	xSql = xSql & " FROM M_食材変換"
'	xSql = xSql & " WHERE 区分=0"
'	
'	xResult = cfMkArraySearchData(xSql,xDelCnt,xChkTbl,false)
'	select case xResult
'	case SQL_DATA_NONE,SQL_DATA_DEL
'	'データ無し処理
'		call asDisplayMsg(2)
'		exit function
'	case SQL_NG
'	'エラー
'		call asDisplayMsg(99)
'		exit function
'	end select
'	
'	for xIdx=0 to ubound(xChkTbl,2)
'		'H_発注F実績検索
'		xSql = " DELETE WM_未使用食材削除 FROM WM_未使用食材削除"
'		xSql = xSql & " INNER JOIN (SELECT 企業CD," & xChkTbl(1,xIdx) & " 食材CD FROM " & xChkTbl(0,xIdx)
'		xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd & " GROUP BY 企業CD," & xChkTbl(1,xIdx) & ") TBL_実績"
'		xSql = xSql & " ON WM_未使用食材削除.企業CD=TBL_実績.企業CD"
'		xSql = xSql & " AND WM_未使用食材削除.企業食材CD=TBL_実績.食材CD"
'		xSql = xSql & " WHERE SESSIONID='" & apstrSession & "'"
'		xSql = xSql & " AND 作成日時='" & apstrWkTime & "'"
'		xDelCnt=0
'		objConn.execute xSql,xDelCnt
'	
'		if err<>0 then
'		'ｴﾗｰ
'			call asDisplayMsg(99)
'			exit function
'		end if
'		'削除後の件数
'		xCnt=cint(xCnt)-cint(xDelCnt)
'		if cint(xCnt)=0 then
'		'ﾃﾞｰﾀ無し
'			call asDisplayMsg(1)
'			exit function
'		end if		
'	next
'	
'	xSql = " SELECT 企業食材CD,食材名称,取扱終了日,削除ﾌﾗｸﾞ,仕入先名称"
'	xSql = xSql & " FROM WM_未使用食材削除"
'	xSql = xSql & " WHERE SESSIONID='" & apstrSession & "'"
'	xSql = xSql & " AND 作成日時='" & apstrWkTime & "'"
'	
'	xResult = cfMkArraySearchData(xSql,xCnt,apstrDelSyokuzai,false)
'
'	select case xResult
'	case SQL_DATA_NONE,SQL_DATA_DEL
'	'データ無し処理
'		call asDisplayMsg(1)
'		exit function
'	case SQL_NG
'	'エラー
'		call asDisplayMsg(99)
'		exit function
'	end select
'2006/11/13 削除 --e
	
	afGetSyokuzai=true
	
end function
%>

<%
Function afGetInfo
'************************************************************************
'*  関数名　　: afGetInfo
'*  版数　　　: 002
'*  機能概要　: WK作成状況ﾁｪｯｸ
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/11/13 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2015/08/10 Ver 002 CInt関数をCLngに変更 by 樋野
'************************************************************************
Dim xSql		'SQL
Dim xStatus		'WHERE
Dim xResult
Dim xCnt

On error Resume Next

	afGetInfo = false

	xSql = " SELECT 処理ｽﾃｰﾀｽ"
	xSql = xSql & " FROM WM_未使用食材ｽﾃｰﾀｽ"
	xSql = xSql & " WHERE SESSIONID='" & apstrSession & "'"
	xSql = xSql & " AND 作成日時='" & apstrWkTime & "'"
	xSql = xSql & " AND 企業CD=" & aglngKigyoCd 
	
	xResult = cfGetSearchData(xSql,xStatus,false)

	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "関数【afGetInfo】ﾃﾞｰﾀがありません" , "Error","gmfb20")
		exit function
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "関数【afGetInfo】" & err.Description, "Error","gmfb20")
		call asDisplayMsg(99)
		exit function
	end select
	
	select case clng(xStatus)
	case 0
		call asWaitHTML()
	case 1
		call asEditHTML()
	case else
		call asDisplayMsg(80)
		exit function
	end select
	 
	afGetInfo = true
	
end function
%>

<%
Function afWkUpd()
'************************************************************************
'*  関数名　　: afWkUpd
'*  版数　　　: 001
'*  機能概要　: 食材削除
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/11/29 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql		'SQL
Dim xDelSyokuzai
Dim xIdx

On error Resume Next

	afWkUpd=false

	xSql = " UPDATE WM_未使用食材削除 SET"
	xSql = xSql & " 削除ﾌﾗｸﾞ=0"
	xSql = xSql & " WHERE SESSIONID='" & apstrSession & "'"
	xSql = xSql & " AND 作成日時='" & apstrWkTime & "'"
	xSql = xSql & " AND 企業CD=" & aplngKigyoCd 
	xSql = xSql & " AND 企業食材CD IN ('" & Replace(Request("hidKSyokuCd"),", ","','") & "')"
		
	objConn.execute xSql
	if err<>0 then
		call csOutputLogTxt(err.number, "関数【afWkUpd】" & err.Description, "Error","gmfb20")
		call asDisplayMsg(99)
		exit function
	end if
	
	xDelSyokuzai=Split(Request("chkDel"),",")
	
	for xIdx=0 to ubound(xDelSyokuzai)
		xSql = " UPDATE WM_未使用食材削除 SET"
		xSql = xSql & " 削除ﾌﾗｸﾞ=1"
		xSql = xSql & " WHERE SESSIONID='" & apstrSession & "'"
		xSql = xSql & " AND 作成日時='" & apstrWkTime & "'"
		xSql = xSql & " AND 企業CD=" & aplngKigyoCd 
		xSql = xSql & " AND 企業食材CD='" & Trim(xDelSyokuzai(xIdx)) & "'"
		
		objConn.execute xSql
		if err<>0 then
			call csOutputLogTxt(err.number, "関数【afWkUpd】" & err.Description, "Error","gmfb20")
			call asDisplayMsg(99)
			exit function
		end if
	next

	afWkUpd=true
	
end function
%>

<%
Function afDelSyokuzai()
'************************************************************************
'*  関数名      : afDelSyokuzai
'*  機能概要    : 食材削除
'*  引数        : 無し
'*  戻り値      : 無し
'*  備          :
'*  更新履歴    : 2004/11/29 Ver 001 版数を001とする  by 山村
'*              : 2014/03/18 履歴テーブル登録でエラーになるバグ修正 by 鈴木
'*              : 2019/05/7  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
Dim xSql		'SQL
Dim xDelSyokuzai
Dim xIdx
Dim xDelTargetIdx
Dim xDelCnt
Dim xDelTbl()
Dim xDelTargetCnt
Dim xDelTargetTbl()
Dim xResult

	afDelSyokuzai=false
	
On error Resume Next

	if Not(afWkUpd) then exit function

	xSql = " SELECT 変換元ﾃｰﾌﾞﾙ名,変換名称"
	xSql = xSql & " FROM M_食材変換"
	xSql = xSql & " WHERE 区分=1"
	
	xResult = cfMkArraySearchData(xSql,xDelCnt,xDelTbl,false)
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(2)
		exit function
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "関数【afDelSyokuzai】" & err.Description, "Error","gmfb20")
		call asDisplayMsg(99)
		exit function
	end select
	
	objConn.BeginTrans
	
	xSql = ""
	xSql = xSql & "INSERT INTO MK_企業食材削除履歴"
	xSql = xSql & "     ( 削除日時"
	xSql = xSql & "     , 削除ﾕｰｻﾞID"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業食材CD"
	xSql = xSql & "     , 企業食材名称"
	xSql = xSql & "     , 企業食材ｶﾅ名称"
	xSql = xSql & "     , 半製品区分"
	xSql = xSql & "     , 新仕入先開始日"
	xSql = xSql & "     , 旧食材ID"
	xSql = xSql & "     , 新食材ID"
	xSql = xSql & "     , 大分類CD"
	xSql = xSql & "     , 中分類CD"
	xSql = xSql & "     , 配送区分"
	xSql = xSql & "     , 配送部門CD"
	xSql = xSql & "     , 調理単位CD"
	xSql = xSql & "     , 調理倍率"
	xSql = xSql & "     , 廃棄率"
	xSql = xSql & "     , 仕入区分"
	xSql = xSql & "     , 経費区分"
	xSql = xSql & "     , 棚番CD"
	xSql = xSql & "     , 本部在庫単位"
	xSql = xSql & "     , 本部発注単位"
	xSql = xSql & "     , 本部入数"
	xSql = xSql & "     , 新振替単価開始日"
	xSql = xSql & "     , 振替単価"
	xSql = xSql & "     , 振替単価適用区分"
	xSql = xSql & "     , 新振替単価"
	xSql = xSql & "     , 新振替単価適用区分"
	xSql = xSql & "     , 半製品原価"
	xSql = xSql & "     , 本部配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "     , 商品区分"
	xSql = xSql & "     , 自社管理項目"
	xSql = xSql & "     , ロス管理対象区分"
	xSql = xSql & "     , 新半製品開始日"
	xSql = xSql & "     , 新半製品原価"
	xSql = xSql & "     , ﾕｰｻﾞID"
	xSql = xSql & "     , 更新日付"
	xSql = xSql & "     ) "
	xSql = xSql & "SELECT '" & apstrWkTime & "'"
	xSql = xSql & "     , '" & Session("LogonID") & "'"
	xSql = xSql & "     , M_企業食材.企業CD"
	xSql = xSql & "     , M_企業食材.企業食材CD"
	xSql = xSql & "     , M_企業食材.企業食材名称"
	xSql = xSql & "     , M_企業食材.企業食材ｶﾅ名称"
	xSql = xSql & "     , M_企業食材.半製品区分"
	xSql = xSql & "     , M_企業食材.新仕入先開始日"
	xSql = xSql & "     , M_企業食材.旧食材ID"
	xSql = xSql & "     , M_企業食材.新食材ID"
	xSql = xSql & "     , M_企業食材.大分類CD"
	xSql = xSql & "     , M_企業食材.中分類CD"
	xSql = xSql & "     , M_企業食材.配送区分"
	xSql = xSql & "     , M_企業食材.配送部門CD"
	xSql = xSql & "     , M_企業食材.調理単位CD"
	xSql = xSql & "     , M_企業食材.調理倍率"
	xSql = xSql & "     , M_企業食材.廃棄率"
	xSql = xSql & "     , M_企業食材.仕入区分"
	xSql = xSql & "     , M_企業食材.経費区分"
	xSql = xSql & "     , M_企業食材.棚番CD"
	xSql = xSql & "     , M_企業食材.本部在庫単位"
	xSql = xSql & "     , M_企業食材.本部発注単位"
	xSql = xSql & "     , M_企業食材.本部入数"
	xSql = xSql & "     , M_企業食材.新振替単価開始日"
	xSql = xSql & "     , M_企業食材.振替単価"
	xSql = xSql & "     , M_企業食材.振替単価適用区分"
	xSql = xSql & "     , M_企業食材.新振替単価"
	xSql = xSql & "     , M_企業食材.新振替単価適用区分"
	xSql = xSql & "     , M_企業食材.半製品原価"
	xSql = xSql & "     , M_企業食材.本部配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "     , M_企業食材.商品区分"
	xSql = xSql & "     , M_企業食材.自社管理項目"
	xSql = xSql & "     , M_企業食材.ロス管理対象区分"
	xSql = xSql & "     , M_企業食材.新半製品開始日"
	xSql = xSql & "     , M_企業食材.新半製品原価"
	xSql = xSql & "     , M_企業食材.ﾕｰｻﾞID"
	xSql = xSql & "     , M_企業食材.更新日付"
	xSql = xSql & "  FROM M_企業食材"
	xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
	xSql = xSql & "   AND 企業食材CD IN"
	xSql = xSql & "        (SELECT 企業食材CD"
	xSql = xSql & "           FROM WM_未使用食材削除"
	xSql = xSql & "          WHERE SESSIONID = '" & apstrSession & "'"
	xSql = xSql & "            AND 作成日時 = '" & apstrWkTime & "'"
	xSql = xSql & "            AND 削除ﾌﾗｸﾞ = 1)"
	objConn.execute xSql,apintDelCnt
	if err<>0 then
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "関数【afDelSyokuzai1】" & err.Description, "Error","gmfb20")
		objConn.RollBackTrans
		call asDisplayMsg(99)
		exit function
	end if

	xSql = ""
	xSql = xSql & "INSERT INTO MK_業者企業食材削除履歴"
	xSql = xSql & "     ( 削除日時"
	xSql = xSql & "     , 削除ﾕｰｻﾞID"
	xSql = xSql & "     , 食材ID"
	xSql = xSql & "     , 業者CD"
	xSql = xSql & "     , 業者食材CD"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業食材CD"
	xSql = xSql & "     , 業者食材名称"
	xSql = xSql & "     , 業者食材ｶﾅ名称"
	xSql = xSql & "     , 企業食材名称"
	xSql = xSql & "     , 企業食材ｶﾅ名称"
	xSql = xSql & "     , 規格"
	xSql = xSql & "     , 規格ｶﾅ名称"
	xSql = xSql & "     , 大分類CD"
	xSql = xSql & "     , 中分類CD"
	xSql = xSql & "     , 取扱開始日"
	xSql = xSql & "     , 取扱終了日"
	xSql = xSql & "     , 業者新単価開始日"
	xSql = xSql & "     , 業者本部旧売価"
	xSql = xSql & "     , 業者本部新売価"
	xSql = xSql & "     , 業者店舗旧売価"
	xSql = xSql & "     , 業者店舗新売価"
	xSql = xSql & "     , 業者前回新単価開始日"
	xSql = xSql & "     , 業者前回本部旧売価"
	xSql = xSql & "     , 業者前回本部新売価"
	xSql = xSql & "     , 業者前回店舗旧売価"
	xSql = xSql & "     , 業者前回店舗新売価"
	xSql = xSql & "     , 業者店舗旧単価適用区分"
	xSql = xSql & "     , 業者店舗新単価適用区分"
	xSql = xSql & "     , 新単価開始日"
	xSql = xSql & "     , 本部旧売価"
	xSql = xSql & "     , 本部新売価"
	xSql = xSql & "     , 店舗旧売価"
	xSql = xSql & "     , 店舗新売価"
	xSql = xSql & "     , 店舗旧単価適用区分"
	xSql = xSql & "     , 店舗新単価適用区分"
	xSql = xSql & "     , 前回新単価開始日"
	xSql = xSql & "     , 前回本部旧売価"
	xSql = xSql & "     , 前回本部新売価"
	xSql = xSql & "     , 前回店舗旧売価"
	xSql = xSql & "     , 前回店舗新売価"
	xSql = xSql & "     , 単価単位"
	xSql = xSql & "     , 発注入数"
	xSql = xSql & "     , 発注単位"
	xSql = xSql & "     , 消費税区分"
	xSql = xSql & "     , 発注区分"
	xSql = xSql & "     , 物流区分"
	xSql = xSql & "     , 新二次店開始日"
	xSql = xSql & "     , 二次店仕入先CD"
	xSql = xSql & "     , 新二次店仕入先CD"
	xSql = xSql & "     , 業者単価単位"
	xSql = xSql & "     , 業者発注入数"
	xSql = xSql & "     , 業者発注単位"
	xSql = xSql & "     , 業者消費税区分"
	xSql = xSql & "     , 業者発注区分"
	xSql = xSql & "     , 業者物流区分"
	xSql = xSql & "     , 業者新二次店開始日"
	xSql = xSql & "     , 業者二次店仕入先CD"
	xSql = xSql & "     , 業者新二次店仕入先CD"
	xSql = xSql & "     , 諸口区分"
	xSql = xSql & "     , 業者相場品区分"
	xSql = xSql & "     , 相場品区分"
	xSql = xSql & "     , 配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "     , 登録ﾕｰｻﾞID"
	xSql = xSql & "     , 登録日付"
	xSql = xSql & "     , 商品情報管理区分"
	xSql = xSql & "     , 修正ﾕｰｻﾞID"
	xSql = xSql & "     , 修正日付"
	xSql = xSql & "     , 企業反映ﾕｰｻﾞID"
	xSql = xSql & "     , 企業反映日付"
	xSql = xSql & "     , 企業更新ﾌﾗｸﾞ"
	xSql = xSql & "     , 業者取扱開始日"
	xSql = xSql & "     , 業者取扱終了日"
	xSql = xSql & "     , SESSIONID"
	xSql = xSql & "     , 新規作成日時"
	xSql = xSql & "     ) "
	xSql = xSql & "SELECT '" & apstrWkTime & "'"
	xSql = xSql & "     , '" & Session("LogonID") & "'"
	xSql = xSql & "     , M_業者企業食材.食材ID"
	xSql = xSql & "     , M_業者企業食材.業者CD"
	xSql = xSql & "     , M_業者企業食材.業者食材CD"
	xSql = xSql & "     , M_業者企業食材.企業CD"
	xSql = xSql & "     , M_業者企業食材.企業食材CD"
	xSql = xSql & "     , M_業者企業食材.業者食材名称"
	xSql = xSql & "     , M_業者企業食材.業者食材ｶﾅ名称"
	xSql = xSql & "     , M_業者企業食材.企業食材名称"
	xSql = xSql & "     , M_業者企業食材.企業食材ｶﾅ名称"
	xSql = xSql & "     , M_業者企業食材.規格"
	xSql = xSql & "     , M_業者企業食材.規格ｶﾅ名称"
	xSql = xSql & "     , M_業者企業食材.大分類CD"
	xSql = xSql & "     , M_業者企業食材.中分類CD"
	xSql = xSql & "     , M_業者企業食材.取扱開始日"
	xSql = xSql & "     , M_業者企業食材.取扱終了日"
	xSql = xSql & "     , M_業者企業食材.業者新単価開始日"
	xSql = xSql & "     , M_業者企業食材.業者本部旧売価"
	xSql = xSql & "     , M_業者企業食材.業者本部新売価"
	xSql = xSql & "     , M_業者企業食材.業者店舗旧売価"
	xSql = xSql & "     , M_業者企業食材.業者店舗新売価"
	xSql = xSql & "     , M_業者企業食材.業者前回新単価開始日"
	xSql = xSql & "     , M_業者企業食材.業者前回本部旧売価"
	xSql = xSql & "     , M_業者企業食材.業者前回本部新売価"
	xSql = xSql & "     , M_業者企業食材.業者前回店舗旧売価"
	xSql = xSql & "     , M_業者企業食材.業者前回店舗新売価"
	xSql = xSql & "     , M_業者企業食材.業者店舗旧単価適用区分"
	xSql = xSql & "     , M_業者企業食材.業者店舗新単価適用区分"
	xSql = xSql & "     , M_業者企業食材.新単価開始日"
	xSql = xSql & "     , M_業者企業食材.本部旧売価"
	xSql = xSql & "     , M_業者企業食材.本部新売価"
	xSql = xSql & "     , M_業者企業食材.店舗旧売価"
	xSql = xSql & "     , M_業者企業食材.店舗新売価"
	xSql = xSql & "     , M_業者企業食材.店舗旧単価適用区分"
	xSql = xSql & "     , M_業者企業食材.店舗新単価適用区分"
	xSql = xSql & "     , M_業者企業食材.前回新単価開始日"
	xSql = xSql & "     , M_業者企業食材.前回本部旧売価"
	xSql = xSql & "     , M_業者企業食材.前回本部新売価"
	xSql = xSql & "     , M_業者企業食材.前回店舗旧売価"
	xSql = xSql & "     , M_業者企業食材.前回店舗新売価"
	xSql = xSql & "     , M_業者企業食材.単価単位"
	xSql = xSql & "     , M_業者企業食材.発注入数"
	xSql = xSql & "     , M_業者企業食材.発注単位"
	xSql = xSql & "     , M_業者企業食材.消費税区分"
	xSql = xSql & "     , M_業者企業食材.発注区分"
	xSql = xSql & "     , M_業者企業食材.物流区分"
	xSql = xSql & "     , M_業者企業食材.新二次店開始日"
	xSql = xSql & "     , M_業者企業食材.二次店仕入先CD"
	xSql = xSql & "     , M_業者企業食材.新二次店仕入先CD"
	xSql = xSql & "     , M_業者企業食材.業者単価単位"
	xSql = xSql & "     , M_業者企業食材.業者発注入数"
	xSql = xSql & "     , M_業者企業食材.業者発注単位"
	xSql = xSql & "     , M_業者企業食材.業者消費税区分"
	xSql = xSql & "     , M_業者企業食材.業者発注区分"
	xSql = xSql & "     , M_業者企業食材.業者物流区分"
	xSql = xSql & "     , M_業者企業食材.業者新二次店開始日"
	xSql = xSql & "     , M_業者企業食材.業者二次店仕入先CD"
	xSql = xSql & "     , M_業者企業食材.業者新二次店仕入先CD"
	xSql = xSql & "     , M_業者企業食材.諸口区分"
	xSql = xSql & "     , M_業者企業食材.業者相場品区分"
	xSql = xSql & "     , M_業者企業食材.相場品区分"
	xSql = xSql & "     , M_業者企業食材.配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "     , M_業者企業食材.登録ﾕｰｻﾞID"
	xSql = xSql & "     , M_業者企業食材.登録日付"
	xSql = xSql & "     , M_業者企業食材.商品情報管理区分"
	xSql = xSql & "     , M_業者企業食材.修正ﾕｰｻﾞID"
	xSql = xSql & "     , M_業者企業食材.修正日付"
	xSql = xSql & "     , M_業者企業食材.企業反映ﾕｰｻﾞID"
	xSql = xSql & "     , M_業者企業食材.企業反映日付"
	xSql = xSql & "     , M_業者企業食材.企業更新ﾌﾗｸﾞ"
	xSql = xSql & "     , M_業者企業食材.業者取扱開始日"
	xSql = xSql & "     , M_業者企業食材.業者取扱終了日"
	xSql = xSql & "     , M_業者企業食材.SESSIONID"
	xSql = xSql & "     , M_業者企業食材.新規作成日時"
	xSql = xSql & "  FROM M_業者企業食材"
	xSql = xSql & " WHERE M_業者企業食材.企業CD=" & aplngKigyoCd
	xSql = xSql & "   AND M_業者企業食材.企業食材CD IN"
	xSql = xSql & "        (SELECT 企業食材CD"
	xSql = xSql & "           FROM WM_未使用食材削除"
	xSql = xSql & "          WHERE SESSIONID='" & apstrSession & "'"
	xSql = xSql & "            AND 作成日時='" & apstrWkTime & "'"
	xSql = xSql & "            AND 削除ﾌﾗｸﾞ=1)"
	objConn.execute xSql
	if err<>0 then
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "関数【afDelSyokuzai】" & err.Description, "Error","gmfb20")
		objConn.RollBackTrans
		call asDisplayMsg(99)
		exit function
	end if
	
    '削除対象リストの取得
    xSql = " SELECT 企業食材CD, 業者食材CD "
	xSql = xSql & "  FROM WM_未使用食材削除 WITH(NOLOCK) "
	xSql = xSql & " WHERE SESSIONID = '" & apstrSession & "'"
    xSql = xSql & "   AND 作成日時  = '" & apstrWkTime & "'"
    xSql = xSql & "   AND 削除ﾌﾗｸﾞ  = 1"
	
	xResult = cfMkArraySearchData(xSql,xDelTargetCnt,xDelTargetTbl,false)
	select case xResult
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "関数【afDelSyokuzai】" & err.Description, "Error","gmfb20")
		call asDisplayMsg(99)
		exit function
	end select

	for xIdx=0 to ubound(xDelTbl,2)
        for xDelTargetIdx=0 to ubound(xDelTargetTbl,2)
		    xSql = " DELETE " & xDelTbl(0,xIdx) & " FROM " & xDelTbl(0,xIdx)
		    xSql = xSql & " WHERE " & xDelTbl(0,xIdx) & ".企業CD=" & aplngKigyoCd
		    xSql = xSql & " AND " & xDelTbl(0,xIdx) & "." & xDelTbl(1,xIdx) & "='" & xDelTargetTbl(0,xDelTargetIdx) & "'"
            if xDelTbl(0,xIdx) = "M_業者企業食材" then
                xSql = xSql & " AND M_業者企業食材.業者食材CD='" & xDelTargetTbl(1,xDelTargetIdx) & "'"
            end if
    '		xSql = xSql & " INNER JOIN (SELECT 企業CD,企業食材CD FROM WM_未使用食材削除"
    '		xSql = xSql & " WHERE SESSIONID='" & apstrSession & "'"
    '		xSql = xSql & " AND 作成日時='" & apstrWkTime & "'"
    '		xSql = xSql & " AND 削除ﾌﾗｸﾞ=1) TBL_削除"
    '		xSql = xSql & " ON " & xDelTbl(0,xIdx) & ".企業CD=TBL_削除.企業CD"
    '		xSql = xSql & " AND " & xDelTbl(0,xIdx) & "." & xDelTbl(1,xIdx) & "=TBL_削除.企業食材CD"
		
		    objConn.execute xSql
		    if err<>0 then
		    'ｴﾗｰ
			    call csOutputLogTxt(err.number, "関数【afDelSyokuzai】" & err.Description, "Error","gmfb20")
			    objConn.RollBackTrans
			    call asDisplayMsg(99)
			    exit function
		    end if
        next
	next

	objConn.CommitTrans
		
	afDelSyokuzai=true
	
end function
%>

<%
sub asWaitHTML()
'************************************************************************
'*  関数名      : asWaitHTML 
'*  機能概要    : EXE処理完了待ち画面
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2006/11/13 Ver 001 版数を001とする  by 山村
'*              : Rev 22.1.11  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim xMsg
Dim xForeColorM
Dim xBackColorM
Dim xMeta
	
	xMeta = "<META HTTP-EQUIV=""Refresh"" CONTENT=""10;URL=list.asp?hidPhase=2&selKensu=" & apintHyojiKensu & "&hidWkTime=" & left(apstrWkTime,10) & right(apstrWkTime,8) & """>"
	xMsg = "<b><marquee>＜只今、対象データを検索中です。しばらくお待ち下さい。＞</marquee></b>"
	xForeColorM = "#ff6600"
	xBackColorM = "Snow"
	
%>	
<body>
	<%=xMeta%>
	<table align="center" height="90%" width="100%"><tr><td>
		<table WIDTH="60%" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr height="30px">
			<td nowrap bgcolor="<% = xBackColorM %>">
				<font color="<%=xForeColorM%>"><%=xMsg%></font>
			</td>
		</tr>
		</table>
	</td></tr></table>

</body>
<%
end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/14 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx		'Index
Dim xBackHtml	'HTML作成用
Dim xNextHtml	'HTML作成用
Dim xSql		'SQL
Dim xResult
Dim xBackColor
Dim xChecked
Dim xForColor
Dim xBoldSt
Dim xBoldEd

Const COL_DEL_KBN=0
Const COL_KSYOKUCD=1
Const COL_KSYOKUNM=2
Const COL_KLASTUP=3
Const COL_GTORISYU=4
Const COL_SHIIRESAKI=5
Const COL_GSYOKUCD=6
Const COL_GSYOKUNM=7

	xSql = " SELECT"
	xSql = xSql & " 削除ﾌﾗｸﾞ"
	xSql = xSql & ",企業食材CD"
	xSql = xSql & ",食材名称"
	xSql = xSql & ",CASE WHEN 最終更新日 is Null or 最終更新日='' THEN '未承認' ELSE 最終更新日 END"
	xSql = xSql & ",CASE WHEN 取扱終了日='9999/99/99' THEN '　' ELSE 取扱終了日 END"
	xSql = xSql & ",仕入先名称"
	xSql = xSql & ",業者食材CD"
	xSql = xSql & ",業者食材名称"
	xSql = xSql & " FROM WM_未使用食材削除 "
	xSql = xSql & " WHERE SESSIONID='" & apstrSession & "'"
	xSql = xSql & " AND 作成日時='" & apstrWkTime & "'"
	xSql = xSql & " AND 企業CD=" & aplngKigyoCd 
	
	xResult = cfMkSearchTbl(xSql,apintKensakuHoukou,apintHyojiKensu,apintRcdNum,apintCnt,apstrDelSyokuzai,false)

	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(1)
		exit sub
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "関数【asEditHTML】" & err.Description, "Error","gmfb20")
		exit sub
	end select

'HTML作成
	'ページ判定処理
	select case xResult
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		xBackHtml=""
		xNextHtml=""
	case BUTTON_BACK
	'最後のページのときの処理
		xBackHtml=" <input type='button' value='前のデータ' id='button1' name='btnBack' onclick='ajChgPage(2);'>"
		xNextHtml=""
	case BUTTON_BOTH
	'途中のページのときの処理
		xBackHtml=" <input type='button' value='前のデータ' id='button1' name='btnBack' onclick='ajChgPage(2);'>"
		xNextHtml=" <input type='button' value='次のデータ' id='button2' name='btnNext' onclick='ajChgPage(1);'>"
	case BUTTON_NEXT
		xBackHtml=""
		xNextHtml=" <input type='button' value='次のデータ' id='button2' name='btnNext' onclick='ajChgPage(1);'>"
	end select
	
'HTML作成
%>
<body onload="asWindowChk();ajCommandOn(0);<%=apstrOnload%>" onunload="asWindowChk();">
<a href="javascript:asWindowChk();afOpenWindow();">
	<font color="red"><b>≪注意事項≫</b></font></a><br>
	<center>
	<table WIDTH="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td WIDTH="25%" align="left" height="25px" valign="center">
			<font color="red"><b>赤字：取扱終了日を過ぎていない食材</b></font></td>
		<td WIDTH="10%" align="right" height="25px" valign="center">
			<%=xBackHtml%>&nbsp;</td>
		<td WIDTH="30%" align="center">
			<table WIDTH="100%" ALIGN="center" height="100%" BORDER="1" CELLSPACING="1" CELLPADDING="0">
			<tr><td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="21px" align="center">
				<font color="white">件数：</font>
				<font color="white"><strong><% = apintCnt %></strong></font>
				<font color="white">件（</font>
				<select name="selPage" style="WIDTH: 45px" onchange="MovePage(this.value);">
				<%for xIdx=1 to (clng(apintCnt)+clng(apintHyojiKensu)-1)\clng(apintHyojiKensu)
					if xIdx = clng(apintRcdNum)/clng(apintHyojiKensu)+1 then
						%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
					else
						%><option value="<%=xIdx%>"><%=xIdx%></option><%
					end if
				next%></select>
				<font color="white"> / <% = (clng(apintCnt)+clng(apintHyojiKensu)-1)\clng(apintHyojiKensu) %>ページ）
				</font></td></tr>
			</table>
		</td>
		<td WIDTH="35%" align="left" height="25px" valign="center">&nbsp;<%=xNextHtml%></td>
	</tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<form action="list.asp" method="post" name="frmList" target="_self">
	<tr height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td width="35px" align="center" nowrap><font color="white">削除</font></td>
		<td width="100px" align="center" nowrap><font color="white">食材ｺｰﾄﾞ</font></td>
		<td width="200px" align="center" nowrap><font color="white">食材名称</font></td>
		<td width="80px" align="center" nowrap><font color="white">取扱終了日</font></td>
		<td width="180px" align="center" nowrap><font color="white">仕入先名称</font></td>
		<td width="100px" align="center" nowrap><font color="white">業者食材ｺｰﾄﾞ</font></td>
		<td width="200px" align="center" nowrap><font color="white">業者食材名称</font></td>
		<td width="80px" align="center" nowrap><font color="white">最終更新日</font></td></tr>
<%
	for xIdx = 0 to ubound(apstrDelSyokuzai,2)
		if xIdx mod 2 = 0 then
			xBackColor=MASTER_TABLE_FIELD
		else
			xBackColor="LightYellow"
		end if
		if apstrDelSyokuzai(COL_DEL_KBN,xIdx)="1" then
			xChecked="checked"
		else
			xChecked=""
		end if
		
		if apstrDelSyokuzai(COL_GTORISYU,xIdx)>=apstrSysDay then
			xForColor="Red"
			xBoldSt="<b>"
			xBoldEd="</b>"
		else
			xForColor="Black"
			xBoldSt=""
			xBoldEd=""
		end if
%>
		<tr bgcolor="<%=xBackColor%>" height="20px">
			<td align="center">
				<input type="checkbox" name="chkDel" value="<%=apstrDelSyokuzai(COL_KSYOKUCD,xIdx)%>" <%=xChecked%> onclick="ajChkBoxControl(<%=xIdx%>)"></td>
			<td align="right" nowrap><%=apstrDelSyokuzai(COL_KSYOKUCD,xIdx)%>
				<input type="hidden" name="hidKSyokuCd" value="<%=apstrDelSyokuzai(COL_KSYOKUCD,xIdx)%>"></td>
			<td align="left" nowrap><%=apstrDelSyokuzai(COL_KSYOKUNM,xIdx)%></td>
			<td align="center" nowrap><%=xBoldSt%><font color="<%=xForColor%>"><%= apstrDelSyokuzai(COL_GTORISYU,xIdx)%></font><%= xBoldEd%></td>
<%		If IsNull(apstrDelSyokuzai(COL_SHIIRESAKI, xIdx)) Then %>
			<!-- 仕入先名称が取得できていない場合(企業仕入先マスタから関連が外されている) -->
			<td align="left" nowrap>&nbsp;</td>
<%		Else %>
			<td align="left" nowrap><%=apstrDelSyokuzai(COL_SHIIRESAKI,xIdx)%></td>
<%		End If %>
			<td align="right" nowrap><%=apstrDelSyokuzai(COL_GSYOKUCD,xIdx)%></td>
			<td align="left" nowrap><%=apstrDelSyokuzai(COL_GSYOKUNM,xIdx)%></td>
			<td align="center" nowrap><%=left(apstrDelSyokuzai(COL_KLASTUP,xIdx),10)%></td>
		</tr>
<%
	next
%>
		<input type="hidden" name="hidWkTime" value="<%=apstrWkTime%>">
		<input type="hidden" name="hidKensakuHoukou" value="<%= apintKensakuHoukou%>">
		<input type="hidden" name="hidPhase" value="3">
		<input type="hidden" name="hidRcdNumber" value="<% = apintRcdNum %>">
		<input type="hidden" name="selKensu" value="<%=apintHyojiKensu%>">
	</form>
	</table>
	</center>	
</body>

<script Language="JavaScript">
<!--
function ajChkBoxControl(jSel)
{
<%  if ubound(apstrDelSyokuzai,2)>0 then	%>
	var jIdx;
	for (jIdx=jSel;jIdx>=0;jIdx--){
		if (frmList.chkDel[jIdx].value==frmList.chkDel[jSel].value){
			frmList.chkDel[jIdx].checked=frmList.chkDel[jSel].checked;}
		else{
			break;}
	}
	for (jIdx=jSel;jIdx<=<%=ubound(apstrDelSyokuzai,2)%>;jIdx++){
		if (frmList.chkDel[jIdx].value==frmList.chkDel[jSel].value){
			frmList.chkDel[jIdx].checked=frmList.chkDel[jSel].checked;}
		else{
			break;}
	}
<%	end if	%>
}
//-->
</script>
</html>
<%
end sub
%>


<%
Sub asDisplayMsg(pErr)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/11/29 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg

	select case pErr
	case 1
		xMsg = "削除できる食材がありませんでした"
	case 2
		xMsg = "M_食材変換にデータがありません"
	case 3
		xMsg = "削除が終了しました"
	case 4
		xMsg = "削除対象がありませんでした"
	case 80
		xMsg = "WKの作成に失敗しました"
	case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
%>
<body onload="asWindowChk();ajCommandOn(1);">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=xMsg%></strong></font>
			</center></td></tr>
	</table>
</body>
</html>

<%
end sub
%>


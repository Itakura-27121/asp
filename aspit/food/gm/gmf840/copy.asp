<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : copy.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 食材在庫情報マスタの複写登録画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2002/03/07 Ver 001    版数を001とする  by 宮城
'*  更新履歴　    : 2007/07/03 Ver 7.3.3  バグ対応         by 大庭
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<HTML>
<HEAD><meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft FrontPage 4.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<SCRIPT Language="JavaScript">
<!--
function afChk()
{
	if (confirm("複写してもよろしいですか？")==false){
		return false;
	}else{
		return true;
	}}
	
function afTenpoChk()
{
	if (document.frmCopy.selTenpoListMoto.value == document.frmCopy.selTenpoListSaki.value) { 
		alert("｢複写元店舗｣と｢複写先店舗｣に、同じ店舗は指定できません。")
		document.frmCopy.selTenpoListSaki.focus()
		return false;
	}else{
		return true;
	}
}
//複写結果HTML Onload時 (コマンドのボタン制御をする)
function afjCopyOnld()
{
	//明細画面 未表示
	if(parent.fraKensaku.document.frmKensaku.hidCmdflg.value==1){
		parent.fraCommand.CommandRedrawNone();
	}else{
	//明細画面 表示済
		parent.fraCommand.CommandRedrawOK();
	}
}

-->
</script>
</HEAD>
<%
Dim aglngKigyoCd						'所属企業コード
Dim aglngTenpoCd						'所属店舗コード
Dim agstrTenpoNm						'所属店舗名
Dim agstrTenpoDataTbl()					'店舗保存配列
Dim agintTenpoDataCnt					'店舗保存配列・件数
Dim agintError							'エラー処理コード
Dim agstrSql
Dim aglngCodeMoto						'複写元店舗CD
Dim aglngCodeSaki						'複写先店舗CD
Dim agintPhase
Dim agstrUserId							'ユーザーID

call main()


sub main()
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2002/03/07 Ver 001 版数を001とする  by 宮城
'************************************************************************

'セッションチェック
	if not cfSessionChk then exit sub
	
	agintPhase = request("hidphase")
	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd = Session("wk_BrcCD")
	agstrUserId = Session("LogonID")
	
	if agintPhase = 0 then
		'検索条件の店舗データ取得
		if Not (afGetTenpo()) then
			call asErrorHTML
			exit sub
		end if	
		'HTML文作成
		call CopyHTML()
	else
		aglngCodeMoto = request("selTenpoListMoto")
		aglngCodeSaki = request("selTenpoListSaki")
				
		if not(afCopy()) then
			call asErrorHTML
			exit sub
		end if
		agintError = 99
		call asErrorHTML
	end if	
	
end sub

function afCopy()
'************************************************************************
'*  関数名　　: function afCopy() 
'*  版数　　　: 001
'*  機能概要　: 複写登録
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/06 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrSysDate
Dim xRcdCount     'SQL処理行数

	afCopy = false
	
	apstrSysDate = FORMAT(now,"yyyy/mm/dd") & " " & FORMAT(now,"hh:nn:ss")	
	'DB接続
	call cfConnectDatabase
	'ﾄﾗﾝｻﾞｸｼｮﾝ
	objConn.BeginTrans		
	agstrSQL = "delete from M_食材在庫情報 where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngCodeSaki

	On Error Resume Next
	objConn.EXECUTE agstrSQL,xRcdCount
	If Err=0 Then '成功
		call csInsLog(1,agstrSQL,xRcdCount,Err.number,Err.description,False)
	else          '失敗
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		call cfCloseDatabase 
		agintError = SQL_NG
		call csInsLog(1,agstrSQL,0,Err.number,Err.description,False)
		call csOutputLogTxt(err.number, "afCopy(copy.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","gmf840")
		exit function
	end if	
	
	agstrSQL = "insert into M_食材在庫情報 (企業CD,店舗CD,企業食材CD,自動計算区分,発注方法,発注点"
	agstrSQL = agstrSQL & ",定量数,適正在庫数,安全在庫数,ﾕｰｻﾞID,更新日付)"
	agstrSQL = agstrSQL & " select 企業CD," & aglngCodeSaki & ",企業食材CD,自動計算区分,発注方法,発注点"
	agstrSQL = agstrSQL & ",定量数,適正在庫数,安全在庫数,'"& agstrUserId &"','" & apstrSysDate & "'"
	agstrSQL = agstrSQL & " from M_食材在庫情報 where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngCodeMoto

	On Error Resume Next
	objConn.EXECUTE agstrSQL,xRcdCount

	If Err=0 Then '成功
		call csInsLog(1,agstrSQL,xRcdCount,Err.number,Err.description,False)
	else          '失敗
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		call cfCloseDatabase
		agintError = SQL_NG
		call csInsLog(1,agstrSQL,0,Err.number,Err.description,False)
		call csOutputLogTxt(err.number, "afCopy(copy.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","gmf840")
		exit function
	end if
	
	'ｺﾐｯﾄ
	objConn.CommitTrans	
	call cfCloseDatabase 
	
	afCopy = true
	
end function

function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/06 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrSql

	afGetTenpo= false

	agstrSql = "SELECT M_店舗.店舗CD,M_店舗.店舗名称 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " order by 店舗CD"

	select case cfMkArraySearchData(agstrSql,agintTenpoDataCnt,agstrTenpoDataTbl,True)
	case SQL_NG	'エラー
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetTenpo(copy.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","gmf840")
		exit function
	case SQL_DATA_NONE	'検索データ無し
		agintError = 9
		exit function
	case SQL_SUCCESS

	end select
	
	afGetTenpo= true
	
End function


sub CopyHTML()
'************************************************************************
'*  関数名　　: Sub CopyHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/26 Ver 001 版数を001とする by 宮城
'************************************************************************
%>
<BODY onload=""> 
<form action="copy.asp?hidphase=1" method="POST" name="frmCopy" target="fraCopy" onsubmit="return false">
<!--複写登録ヘッダ-->
<table width="560px"  BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align=center>
<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px" nowrap>
		<font color="white">複写元店舗</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="80px" nowrap>
		<select name="selTenpoListMoto"  style="width:180px;height:20px">
		<%call csMakeList(agstrTenpoDataTbl,0,1,0,false,agintTenpoDataCnt)%>
		</select>
		</td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px" nowrap>
		<font color="white">複写先店舗</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="45px" nowrap>
		<select name="selTenpoListSaki"  style="width:180px;height:20px">
		<%call csMakeList(agstrTenpoDataTbl,0,1,0,false,agintTenpoDataCnt)%>
		</select>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="80px" nowrap>
		<input type="button" value="複写" id=button1 name=button1 style="width:80px" 
		onclick="if(afTenpoChk()){if(afChk()){parent.fraCommand.asjBtndisable();frmCopy.submit();};};">
		</td>
</tr>
</table>
<br>
	<input type="hidden" name="hidKigyou" value ="<%=aglngKigyoCd%>">
</form>
</BODY>
</HTML>
<%end sub

Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラー＆終了時HTML文作成
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/11/27 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case agintError
		case SQL_DATA_NONE
			apstrMsg = "検索データはありませんでした"
		case SQL_NG
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
		case 9
			apstrMsg = "店舗マスタに必要なデータが存在しませんでした"
		case 99
			apstrMsg = "複写登録が正常に終了しました"
	end select
	'HTML作成
	%>
	<body onload="afjCopyOnld();">
	<form>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red" ><strong><% = apstrMsg%><strong></font>
	</td></tr></table></center>
	</form>
	</body>
	</html>

<%end sub%>


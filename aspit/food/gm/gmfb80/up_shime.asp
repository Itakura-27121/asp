<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ﾌｧｲﾙ名		    : up_shime.asp
'*  版数			: 002
'*  機能概要		: 検索結果画面表示・更新処理
'*  備考			:
'*  更新履歴        : 2005/03/03 Ver 001 版数を001とする  by 元野
'************************************************************************

	Dim aglngRcdNum					'レコードナンバー
	Dim agstrTblData()				'検索結果データ
	Dim agblnResultFlg				'検索結果フラグ
	
	dim agstrUserId					'引継ﾕｰｻﾞID
	
	Dim aglngTotalData				'検索データ総数
	Dim aglngHyoujikensu			'明細部に表示件数
	Dim aglngTaishoFrom				'引継対象期間From
	Dim aglngTaishoTo				'引継対象期間To
	
	'取得データ列インデックス
	Const COL_KIGYOCD = 0			'企業CD
	Const COL_CENTERCD = 1			'配送部門CD
	Const COL_CENTERNM = 2			'配送部門名称
	Const COL_PATTERNCD = 3			'配送ﾊﾟﾀｰﾝCD
	Const COL_PATTERNNM = 4			'配送ﾊﾟﾀｰﾝ名称
	Const COL_TIKUCD = 5			'地区CD
	Const COL_TIKUNM = 6			'地区名称
	Const COL_TENPOCD = 7			'店舗CD
	Const COL_TENPONM = 8			'店舗名称
	Const COL_SHIMETIME = 9			'発注時間
	Const COL_TODAYSHIMETIME = 10	'発注時間
	Const COL_HACCHUBI = 11			'発注日
	
	DIm agintUpdPhase				'更新ﾌﾗｸﾞ
	Dim agintTiku					'地区ﾃﾞｰﾀ
	Dim agintTenpo					'店舗ﾃﾞｰﾀ
	Dim aglngKigyoCd				'引継企業CD
	Dim agstrHacchu					'発注日
	Dim agstrCenterCd				'配送センターｺｰﾄﾞ
	Dim agstrPatternCd
	Dim agstrShimeTime				'発注時間
	Dim agstrTodayShimeTime			'発注時間
	Dim agintTodayUpdFlg			'当日分更新ﾌﾗｸﾞ
	Dim agstrKirikaeTime			'発注日切替時間
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//ページボタン押下時の更新確認メッセージ
function afNextUpdateMsg()
{
	frmIchiran.submit();		
	return true;
}

//更新処理失敗時、入力画面の変更処理
function afRedraw_fraUpdate()
{
	parent.fraUpdate.location.href="../null.asp";
}

-->
</script>
</head>
<%
	'メイン
	call Main
	
sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd	 = ccur(Session("wk_ComCD"))	'引継業者CD
	agstrUserId		 = Session("LogonID")			'引継ﾕｰｻﾞID
	aglngHyoujikensu = Request("selKensu")			'引継明細部表示件数
	agintUpdPhase	 = Request("hidUpdPhase")
	
	agstrCenterCd	 = Request("selCenterList")
	agstrPatternCd	 = Request("selPatternList")
	agintTiku        = Request("selTiku")
	agintTenpo       = Request("selTenpo")
	agstrHacchu		 = Request("hidHacchu")					'発注日
	agstrShimeTime		= Request("hidShimeTime")			'通常発注締時間
	agstrTodayShimeTime	= Request("hidTodayShimeTime")		'当日発注締時間
	agstrKirikaeTime	= Request("hidKirikaeTime")			'発注日切替時間

	'当日締時間設定可/不可ﾁｪｯｸ《新規登録時》
	If agintUpdPhase="1" And agstrTodayShimeTime<>":" Then
		If (Ins_Chk=false) then exit sub
	End If	
	if (afUpdate=false) then exit sub	'データ更新
	call cfCloseDatabase				'データベース接続解除

End sub
%>

<%
function afUpdate()
'************************************************************************
'*  関数名　　: function afUpdate()
'*  版数　　　: 001
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/03/03 Ver 001 版数を001とする  by 元野
'************************************************************************
Dim xSysDate
Dim xSql
Dim xLoopCnt
Dim xTodayKbn
Dim xIdx
Dim xExit
Dim agintCnt
Dim agstrTbl()
Dim agDataRes			'検索結果

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
'On Error Resume Next
	
	afUpdate=false
	
	'データベース接続
	if cfConnectDatabase=false then		
		call asDisplayMsg(99)
		exit function
	end if
	
	objConn.BeginTrans'ﾄﾗﾝｻﾞｸｼｮﾝ

	xSysDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")

	If agintUpdPhase <> "1" Then	'更新/削除時

		agstrCenterCd	 = Request("hidCenterList")
		agstrPatternCd	 = Request("hidPatternList")
		agintTiku        = Request("hidTikucd")
		agintTenpo       = Request("hidTenpocd")
		agstrHacchu		 = Request("hidHacchu")					'発注日
		agstrShimeTime		= Request("hidShimeTime")			'通常発注締時間
		agstrTodayShimeTime	= Request("hidTodayShimeTime")		'当日発注締時間
		
		'****** Delete ******
		xSql = "DELETE FROM M_発注締時間配送"
		xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
		xSql = xSql & " AND 配送部門CD=" & agstrCenterCd
		xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD=" & agstrPatternCd
		xSql = xSql & " AND 地区CD=" & agintTiku
		xSql = xSql & " AND 店舗CD=" & agintTenpo
		xSql = xSql & " AND 発注曜日=0"
		xSql = xSql & " AND 発注日='" & agstrHacchu & "'"
				   
		objconn.execute xSql
	
		if err<>0 then'異常終了
			xErrFlg = 1
			 objConn.RollbackTrans'ﾛｰﾙﾊﾞｯｸ
			call asMessageHTML(SQL_NG)
			exit function
		end if
	End If
	
	If agintUpdPhase <> "2" Then	'登録/更新時
		'****** Select ******
		xSql = "SELECT * FROM M_発注締時間配送"
		xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
		xSql = xSql & " AND 配送部門CD=" & agstrCenterCd
		xSql = xSql & " AND 配送ﾊﾟﾀｰﾝCD=" & agstrPatternCd
		xSql = xSql & " AND 地区CD=" & agintTiku
		xSql = xSql & " AND 店舗CD=" & agintTenpo
		xSql = xSql & " AND 発注曜日=0"
		xSql = xSql & " AND 発注日='" & agstrHacchu & "'"

		agDataRes=cfMkArraySearchData(xSql,agintCnt,agstrTbl,False)
   		select case agDataRes
		case SQL_NG				'エラー
			call asMessageHTML(SQL_NG)
			exit function
		case SQL_SUCCESS		'正常
			if agintUpdPhase="1" Then '登録時
				call asMessageHTML(4) 
				exit function
			End If
		case SQL_DATA_NONE		'検索データ無し
			xLoopCnt=1
			For xIdx = 0 To xLoopCnt
				'****** Insert ******
				xSql = "INSERT INTO M_発注締時間配送("
				xSql = xSql & "企業CD," 
				xSql = xSql & "配送部門CD," 
				xSql = xSql & "配送ﾊﾟﾀｰﾝCD," 
				xSql = xSql & "地区CD," 
				xSql = xSql & "店舗CD," 
				xSql = xSql & "発注曜日," 
				xSql = xSql & "発注日," 
				xSql = xSql & "当日納品区分," 
				xSql = xSql & "発注締時間," 
				xSql = xSql & "ﾕｰｻﾞID,更新日付"
				xSql = xSql & ") VALUES ("
				xSql = xSql & aglngKigyoCd & "," 
				xSql = xSql & agstrCenterCd & ","
				xSql = xSql & agstrPatternCd & ","
				xSql = xSql & agintTiku & ","
				xSql = xSql & agintTenpo & ","
				xSql = xSql & 0 & ","
				xSql = xSql & "'" & agstrHacchu & "',"
				If xIdx=0 And agstrShimeTime<>":" Then
					xSql = xSql & 0 & ","
					xSql = xSql & "'" & agstrShimeTime & "',"
				ElseIf xIdx=1 And agstrTodayShimeTime<>":" Then
					xSql = xSql & 1 & ","
					xSql = xSql & "'" & agstrTodayShimeTime & "',"
				ElseIf xIdx=0 And agstrShimeTime=":" Then
					xSql = xSql & 1 & ","
					xSql = xSql & "'" & agstrTodayShimeTime & "',"
					xExit=1
				End If
				xSql = xSql & "'" & agstrUserId & "',"
				xSql = xSql & "'" & xSysDate & "')"
		
				objconn.execute xSql

				if err<>0 then				'異常終了
					objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
					call asMessageHTML(SQL_NG)
					exit function
				end if
				
				If agstrTodayShimeTime=":" Or xExit=1 or agintTodayUpdFlg="0" Then
					Exit For
				End If	
			Next	
		end select	
	End If

	objConn.CommitTrans				'ｺﾐｯﾄ
	call asMessageHTML(agintUpdPhase)

	afUpdate=true
	
end function
%>

<%
sub asMessageHTML(MsgCd)
'************************************************************************
'*  関数名　　: Sub asMessageHTML() 
'*  版数　　　: 001
'*  機能概要　: 処理終了HTML文作成
'*  引数　　　: MsgCd
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/24 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim apstrMsg

	select case MsgCd
		case 1
			apstrMsg = "登録が完了しました"
		case 2
			apstrMsg = "削除が完了しました"
		case 3
			apstrMsg = "更新が完了しました"
		case 4
			apstrMsg = "既に登録されています"
		case 5
			apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		case 6
			apstrMsg = "当日締時間の設定はできません"
		case 7
			apstrMsg = "当日締時間は、通常締時間より早い時間を設定してください"
		case SQL_DATA_NONE
			apstrMsg = "検索データがありませんでした"
		case SQL_NG
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	'HTML作成
	
	%>	
	<body onload="//if(parent.fraCommand.asChkDate()){parent.fraCommand.KensakuKaishi();}">
	<center>
	<table width="250px" BORDER="0" CELLSPACING="0" CELLPADDING="1" height="26px">
		<tr>
			<td width="50%">
				<input type="button"value="配送登録へ" style="WIDTH:100%" onclick="frmHaiso.submit();" id="btnChg" name="btnChg">
			</TD>
			<td width="50%">
				<input type="button"value="締時間登録へ" style="WIDTH:100%" onclick="frmShime.submit();" id="btnChg" name="btnChg">
			</TD>
		</tr>
		</TD>
	</table>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red"><strong><%= apstrMsg%><strong></font>
	</td></tr></table></center>
		<form action="nyuryoku_shime.asp" method="post" name="frmShime" target="_self" onsubmit="return false"></form>
		<form action="nyuryoku.asp" method="post" name="frmHaiso" target="_self" onsubmit="return false"></form>
	</body>
	</html>
<%
end sub
%>

<%
function Ins_Chk()
'************************************************************************
'*  関数名　　: function Ins_Chk() 
'*  版数　　　: 001
'*  機能概要　: 当日納品日締時間の比較
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/10 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim apintCnt	'検索件数
	Dim apstrSQL
	Dim apTbl()
	Dim xYobi
	Dim xWhere
	Dim xSelect
	
'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
'On Error Resume Next
	
	Ins_Chk = false
	
	'当日締時間設定-可(1)/不可(0)
	If afGetTodayChk=false Then exit function
	
	'当日締時間のみの設定で当日設定不可
	If agintTodayUpdFlg="0" And agstrShimeTime=":" Then
		call asMessageHTML(6)
		exit function
	End If
	
	'当日設定可能
	If agintTodayUpdFlg="1" And agstrShimeTime=":" Then
		xYobi=WeekDay(agstrHacchu)
	
		xSelect =" 発注締時間,店舗CD,地区CD FROM M_発注締時間配送 " & _
		         " WHERE 企業CD=" & aglngKigyoCd & _
		         "   AND 配送部門CD=" & agstrCenterCd & _
		         "   AND 配送ﾊﾟﾀｰﾝCD=" & agstrPatternCd & _
		         "   AND 当日納品区分=0"
	
		'条件設定
		If agintTenpo<>"0" And agintTiku="0" Then		'店舗
			xWhere =" AND ((地区CD=0 AND 店舗CD=" & agintTenpo & ")" & _
					"  OR  (地区CD=(Select 地区CD from M_店舗" & _
					"                Where 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & agintTenpo & ") AND 店舗CD=0)" & _
					"  OR  (地区CD=0 AND 店舗CD=0))"
		Elseif agintTenpo="0" And agintTiku<>"0" Then	'地区
			xWhere =" AND ((地区CD=" & agintTiku & " AND 店舗CD=0) OR (地区CD=0 AND 店舗CD=0))"
		Elseif agintTenpo="0" And agintTiku="0" Then	'基本
			xWhere =" AND 地区CD=0 AND 店舗CD=0"
		End If
 
 		apstrSQL = " SELECT 1," & xSelect & " AND 発注日='" & agstrHacchu & "'" & xWhere
		apstrSQL = apstrSQL & " UNION SELECT 2," & xSelect & " AND 発注曜日=" & xYobi & xWhere
		apstrSQL = apstrSQL & " ORDER BY  1,店舗CD desc,地区CD desc"
 
 		select case cfMkArraySearchData(apstrSQL,apintCnt,apTbl,True)
		case SQL_SUCCESS
			if agstrKirikaeTime > agstrTodayShimeTime OR agstrTodayShimeTime > Cstr(apTbl(1,0)) Then
				call asMessageHTML(7)
				exit function
			End if	
		case SQL_DATA_NONE
			call asMessageHTML(SQL_DATA_NONE)
			exit function
		case SQL_NG
			call asMessageHTML(SQL_NG)
			exit function
		end select
	End If
	
	Ins_Chk=true

end function
%>

<%
function afGetTodayChk()
'************************************************************************
'*  関数名　　: function afGetTodayChk() 
'*  版数　　　: 001
'*  機能概要　: 当日納品日存在チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/03 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim apintCnt	'検索件数
	Dim apstrSQL
	Dim apTbl()
	Dim xYobi
	Dim xWhere
	
'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
'On Error Resume Next
	
	afGetTodayChk = false
	
	'配送ﾊﾟﾀｰﾝが全配送の時は、当日納品はできない
	if agstrPatternCd=99999 Then 
		agintTodayUpdFlg = "0" 
		afGetTodayChk = True
'		call asMessageHTML(6)
		exit function
	end if	
	
	xYobi=WeekDay(agstrHacchu)
	
	'条件設定
	If agintTenpo<>"0" And agintTiku="0" Then		'店舗
		xWhere =" AND ((地区CD=0 AND 店舗CD=" & agintTenpo & ")" & _
				"  OR  (地区CD=(Select 地区CD from M_店舗" & _
				"                Where 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & agintTenpo & ") AND 店舗CD=0)" & _
				"  OR  (地区CD=0 AND 店舗CD=0))"
	Elseif agintTenpo="0" And agintTiku<>"0" Then	'地区
		xWhere =" AND ((地区CD=" & agintTiku & " AND 店舗CD=0) OR (地区CD=0 AND 店舗CD=0))"
	Elseif agintTenpo="0" And agintTiku="0" Then	'基本
		xWhere =" AND 地区CD=0 AND 店舗CD=0"
	End If
	
	apstrSQL = " SELECT 当日納品区分,納品日" & xYobi & " FROM M_配送ﾊﾟﾀｰﾝ設定"
	apstrSQL = apstrSQL & " WHERE 企業CD=" & aglngKigyoCd
	apstrSQL = apstrSQL & "   AND 配送部門CD=" & agstrCenterCd
	apstrSQL = apstrSQL & "   AND 配送ﾊﾟﾀｰﾝCD=" & agstrPatternCd & xWhere
	apstrSQL = apstrSQL & " ORDER BY 店舗CD desc,地区CD desc,当日納品区分 desc"
 
 	select case cfMkArraySearchData(apstrSQL,apintCnt,apTbl,True)
	case SQL_SUCCESS
		if Cstr(apTbl(0,0))="1" And Cstr(WeekDay(agstrHacchu)) = Cstr(apTbl(1,0)) Then
			agintTodayUpdFlg = "1"
		Else
			agintTodayUpdFlg = "0"
		End if	
	case SQL_DATA_NONE
		agintTodayUpdFlg = "0"
'		call asMessageHTML(SQL_DATA_NONE)
'		exit function
	case SQL_NG
		call asMessageHTML(SQL_NG)
		exit function
	end select

	afGetTodayChk=true

end  function
%>
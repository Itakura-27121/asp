<!-- meisai.asp -->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細表示
'*  備考　　　　　:
'*  更新履歴　　  : 2012/11/01 Ver 001 版数を001とする by 井上
'************************************************************************
'メイン画面用変数定義
Dim apintShimebi        '締日
Dim apintGatsudoFlag    '月度ﾌﾗｸﾞ
Dim	aplngKigyoCd		'企業CD

	aplngKigyoCd = Session("Wk_ComCD")	'企業CD

	if cint(apintPhase) = P_CON_PHASE_UPDATE then
		'■更新処理

		'更新ボタンの制御
		apblnBtnUpdateVisible = "false"
		'データ更新
		call asUpdate()

	else
		'■明細部表示
		
		'明細データ取得
		if afGetData = false then
			'明細データ取得失敗 ･･･ エラー画面を表示
			call asDisplayMsg(99)
		else
			'更新ボタンの制御
			apblnBtnUpdateVisible = "true"
			'明細データ取得成功 ･･･ 明細画面を表示
			call asEditHTML()
		end if
		
	end if

%>

<%
Sub asUpdate()
'************************************************************************
'*  関数名　　: asUpdate
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2012/11/01 Ver 001 版数を001とする by 井上
'************************************************************************
Dim xStrTemp			'検索結果格納変数
Dim xIntRecCnt			'実行件数
Dim xBlnResultFlg		'検索結果
Dim xStr
Dim xErrNo
Dim xErrMsg
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'M_小口現金基本存在チェック
	xStr = ""
	xStr = xStr & "SELECT 企業CD FROM M_小口現金基本"
	xStr = xStr & " WHERE 企業CD = " & aplngKigyoCd

	xBlnResultFlg = cfGetSearchData(xStr,xStrTemp,true) 
	select case xBlnResultFlg
	case SQL_SUCCESS
	
		xStr = ""
		xStr = xStr & "UPDATE M_小口現金基本 SET "
		xStr = xStr & " 締日 = " & Request("selShimebi")
		xStr = xStr & ",月度ﾌﾗｸﾞ = " & Request("rdoGatsudoFlag")
		xStr = xStr & ",ﾕｰｻﾞID = '" & Session("LogonID") & "'"
		xStr = xStr & ",更新日付 = '" & cfSetDatetime() & "'"
		xStr = xStr & " WHERE 企業CD = " & aplngKigyoCd
		
	case SQL_DATA_NONE

		xStr = ""
		xStr = xStr & "INSERT INTO M_小口現金基本 ("
		xStr = xStr & " 企業CD,"
		xStr = xStr & " 締日,"
		xStr = xStr & " 月度ﾌﾗｸﾞ,"
		xStr = xStr & " ﾕｰｻﾞID,"
		xStr = xStr & " 更新日付"
		xStr = xStr & ") VALUES ("
		xStr = xStr & aplngKigyoCd & ","
		xStr = xStr & Request("selShimebi") & ","
		xStr = xStr & Request("rdoGatsudoFlag") & ","
		xStr = xStr & "'" & Session("LogonID") & "',"
		xStr = xStr & "'" & cfSetDatetime() & "'"
		xStr = xStr & ")"
			
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "asUpdate(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","TMFF20")
		call asDisplayMsg(99)
		exit sub
	end select

	'データベース接続
	if cfConnectDatabase=false then
		call csOutputLogTxt(err.number, "asUpdate(Meisai.asp):データベース接続エラー " &  err.Description, "Error","TMFF20")
		call asDisplayMsg(99)
		exit sub
	end if
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans
	'M_小口現金基本更新・追加	
	objConn.EXECUTE xStr,xIntRecCnt

	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		xErrNo  = ERR.NUMBER
		xErrMsg = ERR.DESCRIPTION
		Call csOutputLogTxt(xErrNo, "asUpdate(Meisai.asp):" & xErrMsg & "【SQL】" & xStr, "Error","TMFF20")
		CALL csInsLog(1,xStr,0,xErrNo,xErrMsg,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	else
		CALL csInsLog(1,xStr,xIntRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if

	call asDisplayMsg(1)

	'ｺﾐｯﾄ
	objConn.CommitTrans	
	'データベース接続解除
	call cfCloseDatabase
		
end sub
%>

<%
Function afGetData
'************************************************************************
'*  関数名　　: afGetData
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 成功:True or  NG:False
'*  備考　　　:
'*  更新履歴　: 2012/11/01 Ver 001 版数を001とする by 井上
'************************************************************************
Dim xStrTemp()			'検索結果格納変数
Dim xIntRecCnt			'検索結果件数
Dim xBlnResultFlg
Dim xStr

on error resume next

	afGetData = False

	'SQL文
	xStr = ""
	xStr = xStr & "SELECT 締日,月度ﾌﾗｸﾞ FROM M_小口現金基本"
	xStr = xStr & " WHERE 企業CD = " & aplngKigyoCd

	'検索データの取得
	xBlnResultFlg = cfMkArraySearchData(xStr,xIntRecCnt,xStrTemp,True)
	select case xBlnResultFlg
	case SQL_SUCCESS
		apintShimebi     = CInt(cfNullToDefault(xStrTemp(0,0), 1))
		apintGatsudoFlag = CInt(cfNullToZero(xStrTemp(1,0)))
	case SQL_DATA_NONE,SQL_DATA_DEL
		erase xStrTemp
		redim preserve xStrTemp(1,0)
		apintShimebi     = 99
		apintGatsudoFlag = 0
	case SQL_NG
		Call csOutputLogTxt(Err.Number, "afGetData(Meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error","TMFF20")
		exit function
	end select
	
	afGetData = True
	
end function
%>

<%
Sub asMakeShimebiList(vintDefault)
'************************************************************************
'*	関数名　　: Sub asMakeShimebiList
'*	版数　　　: 001
'*	機能概要　: 締日指定のリスト作成処理。1～27＆99の<option>を出力する。
'*	引数　　　: vintDefault：デフォルト選択値
'*	備考　　　:
'*  更新履歴　: 2012/11/01 Ver 001 版数を001とする by 井上
'************************************************************************
Dim xIdx

	For xIdx = 1 To 27
		Response.Write "<option value=""" & xIdx & """ " & cfCompareToSelected(xIdx, vintDefault) & ">" & xIdx & "</option>" & vbCrLf
	Next
	Response.Write "<option value=""99"" " & cfCompareToSelected(99, vintDefault) & ">月末</option>" & vbCrLf

End Sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2012/11/01 Ver 001 版数を001とする by 井上
'************************************************************************

	On error Resume Next

%>

  <form action="default.asp" method="post" name="frmMeisai" id="frmMeisai" onsubmit="return false">
	<table width="350px" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="25%" />
		<col />
	</colgroup>
    <tr>  
		<td class="cell_header cell_center">締日</td> 
		<td class="cell_field">
		  <select name="selShimebi" size="1" class="selNum4">
			<%	Call asMakeShimebiList(apintShimebi) %>
		  </select>
		  <input type="radio" name="rdoGatsudoFlag" id="rdoGatsudoFlag_0" value="0" <% = cfCompareToChecked(apintGatsudoFlag, 0) %>>
			<label for="rdoGatsudoFlag_0">開始月</label>
		  <input type="radio" name="rdoGatsudoFlag" id="rdoGatsudoFlag_1" value="1" <% = cfCompareToChecked(apintGatsudoFlag, 1) %>>
			<label for="rdoGatsudoFlag_1">終了月</label>
		</td>
	</tr>
	</table>

	<input type="hidden" name="hidPhase" value="<%=P_CON_PHASE_UPDATE%>">

	<% 'セッションチェック用隠し項目 %>
	<% call csSessionCheck_hiddenHtml %>

  </form>
<%
end sub
%>

<%
Sub asDisplayMsg(vintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: vintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2012/11/01 Ver 001 版数を001とする by 井上
'************************************************************************
Dim xStrMsg

	select case vintMsgCd
	case P_CON_PHASE_UPDATE
		xStrMsg = MSG_INF003
	case 99
		xStrMsg = MSG_ERR001
	end select	
	%>
	<form action="default.asp" method="post" name="frmMeisai" id="frmMeisai" onsubmit="return false">
	  <table width="90%" height="200px">
		<tr>
		  <td width="90%" height="200px" align="center" valign="middle">
		    <span style="color: red; font-weight: bold;"><% = xStrMsg %></span>
		  </td>
		</tr>
	  </table>
	  
	<% 'セッションチェック用隠し項目 %>
	<% call csSessionCheck_hiddenHtml %>

	</form>
	
<% 
End sub
%>
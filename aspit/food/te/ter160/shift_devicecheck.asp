<!-- shift_devicecheck.asp -->
<%

'************************************************************************
'*  ファイル名　  : shift_devicecheck.asp
'*  機能概要　　　: URL起動初期画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : Rev12.7.9 新規作成 by 佐藤
'*                : Rev15.9.14  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*                : Rev 21.8.16 No.230 シフト管理表示用社員CD使用可能対応（s-1101） by tamura
'************************************************************************
Dim aglngKigyoCd	'企業CD
Dim aglngTenpoCd	'店舗CD
Dim aglngJugyoinCd	'従業員CD
Dim agstrYMD		'対象日
Dim agShiftMode		'シフトモード(0:PC/通常モード(ここでは未使用)、1:スマートフォン/通常モード(ここでは未使用)、2:スマートフォン/従業員固定モード)、3:携帯/従業員固定モード)
Dim agintURLErrFlg

Dim agstrAspFile	
	
	Call asMain()


Sub asMain()
'************************************************************************
'*  関数名		: Sub asMainInit()
'*  機能概要	: 初期処理
'*  備考		:
'*  更新履歴　	: Rev12.7.9 新規作成 by 佐藤
'*              : Rev 21.8.16 No.230 シフト管理表示用社員CD使用可能対応（s-1101） by tamura
'************************************************************************
Dim strDeviceMsg
Dim objBASP

on error resume next

	Set objBASP = Server.CreateObject("BASP21")
	
	'①URLより引き継ぎデータを取得
	aglngKigyoCd	= objBASP.base64(Request("key1"), 1)
	aglngTenpoCd	= objBASP.base64(Request("key2"), 1)
	aglngJugyoinCd	= objBASP.base64(Request("key3"), 1)
	agstrYMD		= objBASP.base64(Request("key4"), 1)

	agShiftMode = 0
	agintURLErrFlg = 0
	
	'上の４つが取得出来なかった場合は、エラー画面に遷移
    If  (aglngKigyoCd = "") Or (aglngTenpoCd = "") Or (aglngJugyoinCd = "") Or (agstrYMD = "") Then
        agintURLErrFlg = 1
    End If
	

	'②携帯端末かを判断⇒携帯だったらmobileのaspに遷移
    If (afSessionIns_mob) Then
		agShiftMode = 3
        agstrAspFile = "../../mobile/ter160/default.asp"
    Else

        If (agintURLErrFlg = 1) Then
            Call asErrorHTML(100)
            Exit Sub
        End If


        '③引数の入力チェック
        '日付妥当性チェック
        If IsDate(Left(agstrYMD, 4) & "/" & Mid(agstrYMD, 5, 2) & "/" & Right(agstrYMD, 2)) = False Then
            Call asErrorHTML(100)
            Exit Sub
        End If

        '従業員CDの数値チェック
        If IsNumeric(aglngJugyoinCd) = False Then
            Call asErrorHTML(100)
            Exit Sub
        End If

        '従業員CDの桁数チェック
        If Len(aglngJugyoinCd) > 9 Then
            Call asErrorHTML(100)
            Exit Sub
        End If


        '④PC・スマートフォンの対応端末を判断⇒エラーの場合はエラー画面に遷移
        Select Case afCheckLogonDevice(strDeviceMsg, True)
        Case SQL_NG
        'ｴﾗｰ
            Call asErrorHTML(999)
            Exit Sub
        End Select

        agstrAspFile = "../ter160/default.asp"

        'PCでもスマートフォンでもモードは2
        agShiftMode = "2"


    End If

	Call asRoadAspFile()
	

End Sub
%>
<%
function afSessionIns_mob()
'************************************************************************
'*  関数名　　: function cfSessionIns_mob()
'*  版数　　　: 001
'*  機能概要　: セッション情報登録（携帯用)
'*  引数　　　: なし
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: ※errmsg_mobile.asp がincludeされていることが前提です。
'*  　　　　　: ※DBは接続しておいてください。
'*  更新履歴　: Rev12.7.9 新規作成 by 佐藤
'************************************************************************
Dim xSql
Dim strAgentType        'ｷｬﾘｱ端末取得
Dim strType             'ｷｬﾘｱ判別

on error resume next
	
	afSessionIns_mob = false

	'キャリア端末取得
	strAgentType = Request.ServerVariables("HTTP_USER_AGENT")
	
	'キャリア判別
	If (Instr(1, strAgentType, "DOCOMO", 1) <> 0) Then
  		strType=1
	ElseIf (Instr(1, strAgentType, "KDDI", 1) <> 0) Then
  		strType=2
	ElseIf (Instr(1, strAgentType, "J-PHONE", 1) <> 0) Then  'ソフトバンクの歴史を全部書きます
  		strType=3
	ElseIf (Instr(1, strAgentType, "Vodafone", 1) <> 0) Then
  		strType=3
	ElseIf (Instr(1, strAgentType, "SoftBank", 1) <> 0) Then 'Disneyモバイルもここ含まれます
  		strType=3
	ElseIf (Instr(1, strAgentType, "WILLCOM", 1) <> 0) Then
  		strType=4
	ElseIf (Instr(1, strAgentType, "emobile", 1) <> 0) Then 'モバイルブラウザモードのみ
  		strType=5
	Else    'その他、パソコンや、iphone、pcブラウザモード用
  		strType=0
  		exit function
	End If
	
	afSessionIns_mob= true

End function
%>
<%
Sub asRoadAspFile()
'************************************************************************
'*  関数名		: Sub asMainInit()
'*  機能概要	: 初期処理
'*  備考		:
'*  更新履歴　	: Rev12.7.9 新規作成 by 佐藤
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

</head>

<%
'携帯版の場合はSubmitを行わない
If  agShiftMode = 3 Then
%>
	<body>
<%
Else
%>
	<body onload="document.forms[0].submit();">
<%
End If
%>

	<div id="idShifiDivMain"> 
  
	
	<form name="frmShift" id="idFrmShift" action="<%= agstrAspFile%>" target="_self"
      method="POST">

<%
		'携帯版の場合はボタンを表示
		If  agShiftMode = 3 Then
%>
			<table border="0" width="100%" height="100%">
			  <tr>
			    <td align="center">
			      <br>
			        <input type="submit" name="btnDisp" value="シフト表示">
			    </td>
			  </tr>
			</table>
<%
		End If
%>
	
		<input type="hidden" name="hidShiftKigyoCd" value="<%= aglngKigyoCd%>">
		<input type="hidden" name="hidShiftTenpoCd" value="<%= aglngTenpoCd%>">
		<input type="hidden" name="hidShiftJugyoinCd" value="<%= aglngJugyoinCd%>">
		<input type="hidden" name="hidShiftYMD" value="<%= agstrYMD%>">
		<input type="hidden" name="hidShiftMode" value="<%= agShiftMode%>">
		<input type="hidden" name="hidURLErrFlg" value="<%= agintURLErrFlg%>">
	
	</form>
	</div>

</body>
</html>
<%
End Sub
%>

<%
Sub asErrorHTML(vErrorCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML()
'*  機能概要　: エラー表示画面
'*  引数　　　: vErrorCd : エラーCD
'*  備考　　　: 
'*  更新履歴　: Rev12.7.9 新規作成 by 佐藤
'*            : Rev15.9.14  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
Dim xErrorMessage
Dim xIdx

	
	Select Case vErrorCd
		Case 100
			xErrorMessage = "URL不正のため、ページを表示できません"
		Case 999
			xErrorMessage = "データベースエラー(管理者に問い合わせてください)"
	End Select

%>
<html>
<body>
<br>
    
<div width="100%" style="text-align: center;">
<h4><% = xErrorMessage %></h4>
<br>
<br>

<a href="<% = Application("TopPage") %>">Aspitホームへ移動する</a>
</div>
</body>
</html>
<%
End Sub
%>
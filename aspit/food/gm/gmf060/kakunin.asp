<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../common/aspitinfo.asp"-->
<%
'************************************************************************
'*  ?t?@?C?????@  : kakunin.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ?X?U?}?X?^?I?f?[?^?X?V?d?m?F
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/02/01 Ver 001 ?A???d001?A?・?e  by ????
'*  更新履歴		　: 2003/11/27 Ver 002 項目追加  by 山村
'*				  : 2007/03/30 rev 7.3.30 「FC区分」選択時の「店舗単価適用区分」の設定追加 by 飯塚
'*                : 2011/05/18 Ver 003 ASPIT請求2対応   by 木下
'*                : Rev 13.07.17 自社管理店舗CDの追加(アイビー)   by 安田
'*          　　　: Rev 17.9.5   No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'*                : Rev 24.11.08 V2A9-870 勤怠締プログラム強化 by メーダーヴィ
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>

<%
	Dim agstrButtonname		      'フォームボタン名(value)
    Dim agintReflectUpdatedFlg	  '反映更新ﾌﾗｸﾞ（0:未押下、1:押下済み、2:押下済み後、確認画面遷移済み）
    Dim aplngGyotaiCd             '画面変更前の業態CD
    Dim aplngChikuCd              '画面変更前の地区CD
    Dim aplngBeforeFcOwnerCd      '画面変更前のFCｵｰﾅｰ企業CD
    Dim aplngAfterFcOwnerCd       '画面変更後のFCｵｰﾅｰ企業CD
    Dim apstrMessage              'メッセージ
    Dim apblnExeButtonExistFlg    '[登録・削除・更新]ボタン存在フラグ(True:存在する,False:存在しない)
    apblnExeButtonExistFlg = True

    Const P_CON_MSG_UPDATE = "以下の内容で更新しますか？"
    Const P_CON_MSG_MISHIME_HACCHU_DATA_EXIST = "該当の店舗にて未締の発注データが存在します。<br>発注を取り消すか、締め時間が過ぎてから改めて設定の変更を行ってください。"

    Dim apblnKintaiShimeMessageFlg  '勤怠実績締データあるか確認フラグ
    Dim apblnKintaiJissekiFlg       '勤怠実績データあるか確認フラグ
	
    'メイン
	call asMain
	
Sub asMain()
    Dim xstrKigyoShokuzaiCd     '企業食材CD

	'セッションチェック
	if not cfSessionChk then exit sub

    agintReflectUpdatedFlg = Request("hidReflectUpdatedFlg")
	'--- 反映更新ボタンが押下済みの場合、反映更新ボタンを再表示しない（ﾌﾗｸﾞ=2）にする
	if agintReflectUpdatedFlg = "1" then agintReflectUpdatedFlg = "2"

%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
<%
	Select case Request("hidPhase")
	case 7
	'削除
		%>
		<p><center><font color="red"><strong>以下の内容を削除しますか？</strong></font></center>
		<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonname = "削除"
		call asEdithtml
	case 8
	'新規登録
		'データチェック
		if not afTourokuChk then exit sub
		%>
		<p><center><font color="red"><strong>以下の内容を登録しますか？</strong></font></center>
		<input type="hidden" name="hidPhase" value="3">
		<%
		agstrButtonname = "登録"
		call asEdithtml
	case 9
	'更新
        'DB接続
        If cfConnectDatabase Then
		    'データチェック
		    if not afKoushinChk then exit sub

            '「業態名称」,「地区名称」が変更されているかチェック
            If aplngGyotaiCd = CLng(Request("selGyouList")) And aplngChikuCd = CLng(Request("selTikuList")) Then
                apstrMessage = P_CON_MSG_UPDATE
            Else
                '未締め発注データチェック
                If Not afCheckMishimeHacchuData(xstrKigyoShokuzaiCd) Then
                    'DB接続解除
                    Call cfCloseDatabase
                    Exit Sub
                End If
                '未締め発注データが存在するならば「業態名称」,「地区名称」の変更に対応するチェックをそれぞれ行う
                If xstrKigyoShokuzaiCd = "" Then
                    apstrMessage = P_CON_MSG_UPDATE
                Else
                    '「業態名称」変更時
                    If aplngGyotaiCd <> CLng(Request("selGyouList")) Then
                        If Not afCheckShokuzaiSettei(xstrKigyoShokuzaiCd) Then
                            'DB接続解除
                            Call cfCloseDatabase
                            Exit Sub
                        End If
                    End If
                    '「業態名称」変更時チェックがNGの場合は、「地区名称」変更時チェックを行わない
                    If apblnExeButtonExistFlg Then
                        '「地区名称」変更時
                        If aplngChikuCd <> CLng(Request("selTikuList")) Then
                            If Not afCheckTankaSettei(xstrKigyoShokuzaiCd) Then
                                'DB接続解除
                                Call cfCloseDatabase
                                Exit Sub
                            End If
                        End If
                    End If
                End If
            End If
           
            '変更前後勤怠締年月度確認
            If aplngBeforeFcOwnerCd <> aplngAfterFcOwnerCd then
	        '勤怠実績確認
	            If Not afChkKintaiJissekiData Then
	            'DB接続解除
	                Call cfCloseDatabase
	                Call asDisplayMsg(99)
	                Exit Sub
	            End If
	            If apblnKintaiJissekiFlg Then
		        '勤怠実績締差異確認
		            If Not afChkKintaishimeData() Then
		            'DB接続解除
		                Call cfCloseDatabase
		                Call asDisplayMsg(99)
		                Exit Sub
		            End If
	            End If
            End If

            'DB接続解除
            Call cfCloseDatabase
        Else
            'DB接続エラー
            Call asDisplayMsg(99)
            Exit Sub
        End If
		%>
		<p><center><font color="red"><strong><%=apstrMessage%></strong></font></center>
		<input type="hidden" name="hidPhase" value="1">
		<%
        if apblnKintaiShimeMessageFlg then
            agstrButtonname = ""
        else
		    agstrButtonname = "更新"
        end if
		call asEdithtml
	End select
End sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: 確認時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'*            : 2011/05/18 Ver 003 ASPIT請求2対応   by 木下
'*            : Rev 13.07.17 自社管理店舗CDの追加(アイビー)   by 安田
'*      　　　: Rev 17.9.5   No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************
    Dim xstrInputType

    If apblnExeButtonExistFlg Then
        xstrInputType = "button"
    Else
        xstrInputType = "hidden"
    End If

	'HTML作成
	%>
		<table WIDTH="440px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
		    <td noWrap width="120px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗コード</font></td>
		    <td width="320px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidTenCd") %></label>
				<input type="hidden" name="hidTenCd" value="<% = Request("hidTenCd") %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">自社管理店舗ｺｰﾄﾞ</font></td>
			<td noWrap align="left" height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label>
		<% if Request("hidJisyaCd")<>"" then %>
				<% = formatnumber(Request("hidJisyaCd"),0,-1,0,0) %>
		<% end if %>
				</label>
				<input type="hidden" name="hidJisyaCd" value="<% = Request("hidJisyaCd") %>"></td></tr> 
		<tr>
		    <td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
		    <td height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidTenpoNm") %></label>
				<input type="hidden" name="hidTenpoNm" value="<% = Request("hidTenpoNm") %>"></td></tr>
				<input type="hidden" name="hidTenpoNmSin" value="<% = Request("hidTenpoNmSin") %>"></td></tr>
		<tr>
			<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗ｶﾅ名称</font></td>
			<td height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidTenpoKana") %></label>
				<input type="hidden" name="hidTenpoKana" value="<% = Request("hidTenpoKana") %>"></td></tr> 
				<input type="hidden" name="hidTenpoKanaSin" value="<% = Request("hidTenpoKanaSin") %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織上位名称</font></td>
			<td noWrap height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidJouiNm") %></label>
				<input type="hidden" name="selSosikiUeList" value="<% = Request("selSosikiUeList") %>"></td></tr> 
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織下位名称</font></td>
			<td noWrap height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidKaiNm") %></label>
				<input type="hidden" name="selSosikisitaList" value="<% = Request("selSosikisitaList") %>"></td></tr> 
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">業態名称</font></td>
			<td noWrap height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidGyotaiNm") %></label>
				<input type="hidden" name="selGyouList" value="<% = Request("selGyouList") %>"></td></tr> 
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">地区名称</font></td>
			<td noWrap height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidTikuNm") %></label>
				<input type="hidden" name="selTikuList" value="<% = Request("selTikuList") %>"></td></tr> 
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店長名</font></td>
			<td noWrap height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidTentyou") %></label>
				<input type="hidden" name="hidTentyou" value="<% = Request("hidTentyou") %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">所在地郵便番号</font></td>
			<td noWrap height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidYubin") %></label>
				<input type="hidden" name="hidYubin" value="<% = Request("hidYubin") %>"></td></tr> 
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">所在地1</font></td>
			<td noWrap height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidSyozai1") %></label>
				<input type="hidden" name="hidSyozai1" value="<% = Request("hidSyozai1") %>"></td></tr> 
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">所在地2</font></td>
			<td noWrap height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidSyozai2") %></label>
				<input type="hidden" name="hidSyozai2" value="<% = Request("hidSyozai2") %>"></td></tr> 
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">電話番号</font></td>
			<td noWrap height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidDenNo") %></label>
				<input type="hidden" name="hidDenNo" value="<% = Request("hidDenNo") %>"></td></tr> 
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">FAX番号</font></td>
			<td noWrap height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidFaxNo") %></label>
				<input type="hidden" name="hidFaxNo" value="<% = Request("hidFaxNo") %>"></td></tr> 
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒｰﾙｱﾄﾞﾚｽ</font></td>
			<td noWrap height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidMail") %></label>
				<input type="hidden" name="hidMail" value="<% = Request("hidMail") %>"></td></tr> 
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">坪数</font></td>
			<td noWrap align="left" height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label>
		<% if Request("hidTubo")<>"" then %>
				<% = formatnumber(Request("hidTubo"),0,-1,0,-1) %>
		<% end if %>
				</label>
				<input type="hidden" name="hidTubo" value="<% = Request("hidTubo") %>"></td></tr> 
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">席数</font></td>
			<td noWrap align="left" height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label>
		<% if Request("hidSekisu")<>"" then %>
			<% = formatnumber(Request("hidSekisu"),0,-1,0,-1) %>
		<% end if %>
				</label>
				<input type="hidden" name="hidSekisu" value="<% = Request("hidSekisu") %>"></td></tr> 
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">賃貸料</font></td>
			<td noWrap align="left" height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label>
		<% if Request("hidYatin")<>"" then %>
			<% = formatnumber(Request("hidYatin"),0,-1,0,-1) %>
		<% end if %>
				</label>
				<input type="hidden" name="hidYatin" value="<% = Request("hidYatin") %>"></td></tr> 
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗区分</font></td>
			<td noWrap height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidTenKbnNm") %></label>
				<input type="hidden" name="selTenkubun" value="<% = Request("selTenkubun") %>"></td></tr> 
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">FC区分</font></td>
			<td noWrap height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidFcKbnNm")%></label>
				<input type="hidden" name="selTrueFccd" value="<% = Request("selTrueFccd") %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗単価適用区分</font></td>
			<td noWrap height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidTenpoTankaTekiyoKbnNm") %></label>
				<input type="hidden" name="selTenpoTankaTekiyoKbn" value="<% = Request("selTenpoTankaTekiyoKbn") %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">FCｵｰﾅｰ(ｼﾞｰ)企業</font></td>
			<td noWrap height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidOwnerNm")%></label>
				<input type="hidden" name="selOwner" value="<% = Request("selOwner") %>"></td></tr>
		
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">FCｻﾞｰ企業</font></td>
			<td noWrap height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidZerKigyoNm")%></label>
				<input type="hidden" name="selZerKigyo" value="<% = Request("selZerKigyo") %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ発注区分</font></td>
			<td noWrap height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidHattyuKbnNm") %></label>
				<input type="hidden" name="selMenuKbn" value="<% = Request("selMenuKbn") %>"></td></tr>
<!--'*** Rev.1.1.0 Begin ***-->
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">自動発注区分</font></td>
			<td noWrap height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% 
				SELECT case Request("selJidoHatyu")
				case 0 
					Response.Write "しない"
				case 1
					Response.Write "予測"
				case 2
					Response.Write "予算"
				end select 
				%>
				</label>
				<input type="hidden" name="selJidoHatyu" value="<% = Request("selJidoHatyu") %>">
			</td>
		</tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">開始日</font></td>
			<td noWrap height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label>
			<%	IF Request("txtOpenYear") = "" then
					Response.Write "　" %>
					<input type="hidden" name="hidOpenDate" value="">
			<%	ELSE
					Response.Write Request("txtOpenYear") & "年" & Request("selOpenMonth") & "月" & Request("selOpenDay") & "日"%>
					<input type="hidden" name="hidOpenDate" value="<% Response.Write right("0000" & Request("txtOpenYear"),4) & "/" & right("00" & Request("selOpenMonth"),2) & "/" & right("00" & Request("selOpenDay"),2)%>">
			<%
				END IF
			%>
			</label>
		</tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">終了日</font></td>
			<td noWrap height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label>
			<%	IF Request("txtCloseYear") = "" then
					Response.Write "　" %>
					<input type="hidden" name="hidCloseDate" value="">
			<%	ELSE
					Response.Write Request("txtCloseYear") & "年" & Request("selCloseMonth") & "月" & Request("selCloseDay") & "日"%>
					<input type="hidden" name="hidCloseDate" value="<% Response.Write right("0000" & Request("txtCloseYear"),4) & "/" & right("00" & Request("selCloseMonth"),2) & "/" & right("00" & Request("selCloseDay"),2)%>">
			<%
				END IF
			%>
			</label>
		</tr>
<!--		<tr height="25px">
			<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASPIT利用開始日</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label>
			<%	IF Request("txtASPITYear") = "" then
					Response.Write "　" %>
					<input type="hidden" name="hidASPITDate" value="">
			<%	ELSE
					Response.Write Request("txtASPITYear") & "年" & Request("selASPITMonth") & "月" & Request("selASPITDay") & "日"%>
					<input type="hidden" name="hidASPITDate" value="<% Response.Write right("0000" & Request("txtASPITYear"),4) & "/" & right("00" & Request("selASPITMonth"),2) & "/" & right("00" & Request("selASPITDay"),2)%>">
			<%
				END IF
			%>
			</label>
		</tr>-->
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ローカルシステム</font></td>
			<td noWrap height="25px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidLocalNm") %></label>
				<input type="hidden" name="selLocal" value="<% = Request("selLocal") %>"></td></tr>

	    <tr>
		    <td height="25px"  bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2" align="center"><font color="white">緊急連絡先</font></td>
        </tr>
	    <tr>
		    <td height="25px"  bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】FAX</font></td>
		    <td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidEmFaxNo") %></label>
			   <input type="hidden" name="hidEmFaxNo" value="<% = Request("hidEmFaxNo") %>"></td></tr>
		</tr> 
	    <tr>
		    <td height="25px"  bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】担当窓口</font></td>
		    <td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidEmTanto") %></label>
			   <input type="hidden" name="hidEmTanto" value="<% = Request("hidEmTanto") %>"></td></tr>
		</tr> 
	    <tr>
		    <td height="25px"  bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】電話番号</font></td>
		    <td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidEmTelNo") %></label>
			   <input type="hidden" name="hidEmTelNo" value="<% = Request("hidEmTelNo") %>"></td></tr>
		</tr> 
	    <tr>
		    <td height="25px"  bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】ﾒｰﾙｱﾄﾞﾚｽ</font></td>
		    <td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidEmMail") %></label>
			   <input type="hidden" name="hidEmMail" value="<% = Request("hidEmMail") %>"></td>
		</tr>
	</tr>

		<input type="hidden" name="txtOpenYear" value="<% = Request("txtOpenYear") %>">
		<input type="hidden" name="selOpenMonth" value="<% = Request("selOpenMonth") %>">
		<input type="hidden" name="selOpenDay" value="<% = Request("selOpenDay") %>">
		<input type="hidden" name="txtCloseYear" value="<% = Request("txtCloseYear") %>">
		<input type="hidden" name="selCloseMonth" value="<% = Request("selCloseMonth") %>">
		<input type="hidden" name="selCloseDay" value="<% = Request("selCloseDay") %>">
		<input type="hidden" name="txtASPITYear" value="<% = Request("txtASPITYear") %>">
		<input type="hidden" name="selASPITMonth" value="<% = Request("selASPITMonth") %>">
		<input type="hidden" name="selASPITDay" value="<% = Request("selASPITDay") %>">
        <input type="hidden" name="hidShinseiChk" value="<% = Request("hidShinseiChk") %>">
        <input type="hidden" name="hidHanei" value="<%=Request("hidHanei")%>">
        <input type="hidden" name="hidReflectUpdatedFlg" value="<% = agintReflectUpdatedFlg %>">
<!--'*** Rev.1.1.0 End ***-->

		</table>

        <table border="0" width="45%" align="center">
	    <tr>
            <% If agstrButtonname <> "削除" Then %>
                <% If Request("hidjidotoroku") = "on" Then %>
		            <td noWrap><label><font color="red">ASPITからのお知らせを自動登録する</font></label>
                <% Else %>
		            <td noWrap><label><font color="red">ASPITからのお知らせを自動登録しない</font></label>
                <% End If %>
            <% End If %>
			   <input type="hidden" name="hidjidotoroku" value="<% = Request("hidjidotoroku") %>"></td>
		</tr>
        </table>
        <p>
		<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
		<tr>
            <% If agstrButtonname <> "" Then %>
			<td align="center">
				<input type="<%cwStr(xstrInputType)%>" value="<% = agstrButtonname %>" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="button1"></td>
			<% End If %>
            <td align="center">
				<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="button2"></td></tr>
		</table>
	</form></td></tr>
	</table>
	</body>
	</html>
<%
End sub
%>

<%
function afTourokuChk()
'************************************************************************
'*  関数名　　: Sub afTourokuChk() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 志藤
'*            : Rev 13.07.17 自社管理店舗CDの追加(アイビー)   by 安田
'************************************************************************

	afTourokuChk = true
	
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="select 店舗CD from M_店舗" 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 店舗CD = " & Request("hidTenCd")
	objRS.Open xStr,objConn
	if objRS.EOF=false then
		afTourokuChk = false
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
					<center><font color="red"><strong>店舗CD「<% = Request("hidTenCd") %>」はすでに登録済みです</strong></font>
					<p>
					<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="form1">
						<input type="hidden" name="hidPhase" value="3">
						<input type="hidden" name="hidTenCd" value="<% = Request("hidTenCd") %>">
						<input type="hidden" name="hidJisyaCd" value="<% = Request("hidJisyaCd") %>">
						<input type="hidden" name="hidTenpoNm" value="<% = Request("hidTenpoNm") %>">
						<input type="hidden" name="hidTenpoKana" value="<% = Request("hidTenpoKana") %>">
						<input type="hidden" name="selSosikiUeList" value="<% = Request("selSosikiUeList") %>">
						<input type="hidden" name="selSosikisitaList" value="<% = Request("selSosikisitaList") %>">
						<input type="hidden" name="selGyouList" value="<% = Request("selGyouList") %>">
						<input type="hidden" name="selTikuList" value="<% = Request("selTikuList") %>">
						<input type="hidden" name="hidTentyou" value="<% = Request("hidTentyou") %>">
						<input type="hidden" name="hidYubin" value="<% = Request("hidYubin") %>">
						<input type="hidden" name="hidSyozai1" value="<% = Request("hidSyozai1") %>">
						<input type="hidden" name="hidSyozai2" value="<% = Request("hidSyozai2") %>">
						<input type="hidden" name="hidDenNo" value="<% = Request("hidDenNo") %>">
						<input type="hidden" name="hidFaxNo" value="<% = Request("hidFaxNo") %>">
						<input type="hidden" name="hidMail" value="<% = Request("hidMail") %>">
						<input type="hidden" name="hidTubo" value="<% = Request("hidTubo") %>">
						<input type="hidden" name="hidSekisu" value="<% = Request("hidSekisu") %>">
						<input type="hidden" name="hidYatin" value="<% = Request("hidYatin") %>">
						<input type="hidden" name="selTenkubun" value="<% =Request("selTenkubun") %>">
						<input type="hidden" name="selTrueFccd" value="<% = Request("selTrueFccd") %>">
						<input type="hidden" name="selMenuKbn" value="<% = Request("selMenuKbn") %>">
						<input type="hidden" name="txtOpenYear" value="<% = Request("txtOpenYear") %>">
						<input type="hidden" name="selOpenMonth" value="<% = Request("selOpenMonth") %>">
						<input type="hidden" name="selOpenDay" value="<% = Request("selOpenDay") %>">
						<input type="hidden" name="txtCloseYear" value="<% = Request("txtCloseYear") %>">
						<input type="hidden" name="selCloseMonth" value="<% = Request("selCloseMonth") %>">
						<input type="hidden" name="selCloseDay" value="<% = Request("selCloseDay") %>">
						<input type="hidden" name="selOwner" value="<% = Request("selOwner") %>">
						<input type="hidden" name="selZerKigyo" value="<% = Request("selZerKigyo") %>">
						<input type="hidden" name="txtASPITYear" value="<% = Request("txtASPITYear") %>">
						<input type="hidden" name="selASPITMonth" value="<% = Request("selASPITMonth") %>">
						<input type="hidden" name="selASPITDay" value="<% = Request("selASPITDay") %>">
                        <input type="hidden" name="hidEmFaxNo" value="<% = Request("hidEmFaxNo") %>">
                        <input type="hidden" name="hidEmTanto" value="<% = Request("hidEmTanto") %>">
                        <input type="hidden" name="hidEmTelNo" value="<% = Request("hidEmTelNo") %>">
                        <input type="hidden" name="hidEmMail" value="<% = Request("hidEmMail") %>">
                        <input type="hidden" name="hidjidotoroku" value="<% = Request("hidjidotoroku") %>">
                        <input type="hidden" name="hidShinseiChk" value="<% = Request("hidShinseiChk") %>">
                        <input type="hidden" name="hidReflectUpdatedFlg" value="<% = agintReflectUpdatedFlg %>">
                        <input type="hidden" name="hidHanei" value="<%=Request("hidHanei")%>">
						<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form></center></td></tr>
			</table>
		</body>
		</html>
		<%
	end if
	call cfCloseDatabase
end function
%>

<%
function afKoushinChk()
'************************************************************************
'*  関数名　　: Sub afKoushinChk() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 志藤
'*      　　　: Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************

	afKoushinChk = true
		
	'データ削除チェック
	xStr ="select 店舗CD,業態CD,地区CD,FCｵｰﾅｰ企業CD from M_店舗 WITH(NOLOCK) " 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 店舗CD = " & Request("hidTenCd")
	objRS.Open xStr,objConn
	if objRS.EOF then
		afKoushinChk = false
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
					<center><font color="red"><strong>店舗コード「<% = Request("hidTenCd") %>」は、ユーザにより<br>
					すでにデータが削除されています</strong></font>	</center></td></tr>
			</table>
		</body>
		</html>
		<%
	else
        aplngGyotaiCd = CLng(objRS("業態CD"))
        aplngChikuCd  = CLng(objRS("地区CD"))
        aplngBeforeFcOwnerCd  = CLng(objRS("FCｵｰﾅｰ企業CD"))
    end if
    objRS.Close
end function
%>

<%
function afChkKintaishimeData()
'************************************************************************
'*  関数名　　: Sub afChkKintaishimeData() 
'*  版数　　　: 001
'*  機能概要　: データ更新時の締年月度チェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2024/11/07 新規作成 V2A9-870 勤怠締プログラム強化  by メーダーヴィ
'************************************************************************
Dim aglngCntBeforeUpdate
Dim agstrShimeDataBeforeUpdate()
Dim aglngCntAfterUpdate
Dim agstrShimeDataAfterUpdate()
Dim agblnResultFlg
Dim aplngNengatsudoBeforeUpdateShain '社員画面変更前の締年月度
Dim aplngNengatsudoAfterUpdateShain  '社員画面変更後の締年月度
Dim aplngNengatsudoBeforeUpdateBaito 'PA画面変更前の締年月度
Dim aplngNengatsudoAfterUpdateBaito  'PA画面変更後の締年月度

	afChkKintaishimeData = false
		
	'更新前データチェック
	xStr ="select 従業員区分,締年月度 from B_勤怠実績締F2024 WITH(NOLOCK) " 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and FCｵｰﾅｰ企業CD = " & aplngBeforeFcOwnerCd
    xStr = xStr & " ORDER BY 従業員区分"
    agblnResultFlg = cfMkArraySearchData(xStr,aglngCntBeforeUpdate,agstrShimeDataBeforeUpdate,true)
    select case agblnResultFlg
    case SQL_SUCCESS
        if aglngCntBeforeUpdate = 1 then
            if CLng(agstrShimeDataBeforeUpdate(0,0)) = 0 then
                aplngNengatsudoBeforeUpdateShain = agstrShimeDataBeforeUpdate(1,0)
                aplngNengatsudoBeforeUpdateBaito = ""
            else
                aplngNengatsudoBeforeUpdateShain = ""
                aplngNengatsudoBeforeUpdateBaito = agstrShimeDataBeforeUpdate(1,0)
            end if
        else if aglngCntBeforeUpdate = 2 then
                aplngNengatsudoBeforeUpdateShain = agstrShimeDataBeforeUpdate(1,0)
                aplngNengatsudoBeforeUpdateBaito = agstrShimeDataBeforeUpdate(1,1)
        end if
        end if

    case SQL_DATA_NONE
        aplngNengatsudoBeforeUpdateShain = "データ無"
        aplngNengatsudoBeforeUpdateBaito = "データ無"
	case SQL_NG
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
		exit function
	end select	

    aplngAfterFcOwnerCd = Request("selOwner")			'FCｵｰﾅｰ
	if aplngAfterFcOwnerCd = "NOSELECT" or aplngAfterFcOwnerCd = "" then
		aplngAfterFcOwnerCd = 0
	end if

    '更新後データチェック
	xStr ="select 従業員区分,締年月度 from B_勤怠実績締F2024 WITH(NOLOCK) " 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and FCｵｰﾅｰ企業CD = " & aplngAfterFcOwnerCd
    xStr = xStr & " ORDER BY 従業員区分"
    agblnResultFlg = cfMkArraySearchData(xStr,aglngCntAfterUpdate,agstrShimeDataAfterUpdate,true)
    select case agblnResultFlg
    case SQL_SUCCESS
        if aglngCntAfterUpdate = 1 then
            if CLng(agstrShimeDataAfterUpdate(0,0)) = 0 then
                aplngNengatsudoAfterUpdateShain = agstrShimeDataAfterUpdate(1,0)
                aplngNengatsudoAfterUpdateBaito = ""
            else
                aplngNengatsudoAfterUpdateShain = ""
                aplngNengatsudoAfterUpdateBaito = agstrShimeDataAfterUpdate(1,0)
            end if
        else if aglngCntAfterUpdate = 2 then
                aplngNengatsudoAfterUpdateShain = agstrShimeDataAfterUpdate(1,0)
                aplngNengatsudoAfterUpdateBaito = agstrShimeDataAfterUpdate(1,1)
        end if
        end if
    case SQL_DATA_NONE
        aplngNengatsudoAfterUpdateShain = "データ無"
        aplngNengatsudoAfterUpdateBaito = "データ無"
	case SQL_NG
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
		exit function
	end select	
    if (aplngNengatsudoBeforeUpdateShain <> aplngNengatsudoAfterUpdateShain) or (aplngNengatsudoBeforeUpdateBaito <> aplngNengatsudoAfterUpdateBaito) then
        apstrMessage = "FC情報を変更する場合は、変更前後の勤怠締年月度を一致させる必要があります。<br>勤怠締画面から勤怠締あるいは勤怠締解除を行って、勤怠締年月度を一致させてください。<br>社員<br>変更前の勤怠締年月度："& aplngNengatsudoBeforeUpdateShain & "<br>変更後の勤怠締年月度："& aplngNengatsudoAfterUpdateShain & "<br>パート・アルバイト<br>変更前の勤怠締年月度："& aplngNengatsudoBeforeUpdateBaito & "<br>変更後の勤怠締年月度："& aplngNengatsudoAfterUpdateBaito
        apblnKintaiShimeMessageFlg = true
    else
        apblnKintaiShimeMessageFlg = false
    end if
    afChkKintaishimeData = true

end function
%>

<%
function afChkKintaiJissekiData()
'************************************************************************
'*  関数名　　: afChkKintaiJissekiData() 
'*  版数　　　: 001
'*  機能概要　: 過去3か月で勤怠実績データが存在している企業かチェック
'*  引数　　　: 無し
'*  戻り値　　: true:有り False:無し
'*  備考　　　:
'*  更新履歴　: 2024/11/07 新規作成 V2A9-870 勤怠締プログラム強化  by メーダーヴィ
'************************************************************************
Dim xSql
Dim xTemp
Dim systemDate

    afChkKintaiJissekiData = false	'戻り値セット

    'システム日付の3か月前の日付（YYYY/MM/DD）フォーマット
    systemDate = Format(DateAdd("m",-3,now()),"yyyy/mm/dd") 

    '過去3か月で勤怠実績データ取得
	xSql= ""
    xSql= "SELECT TOP 1 * FROM B_勤怠実績F with(nolock) WHERE 企業CD = " & Session("WK_ComCD") & " and 年月日 >= '" & systemDate & "'"
	select case cfGetSearchData(xSql,xTemp,true)
    Case SQL_SUCCESS
        apblnKintaiJissekiFlg = true
        afChkKintaiJissekiData = true
	Case SQL_DATA_NONE
        apblnKintaiJissekiFlg = false
        afChkKintaiJissekiData =true
	Case Else
	'Dbエラー時処理
		Call csOutputLogTxt(err.number, "afChkKintaiJissekiData(kakunin.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf060")
		Exit function
	End Select

end function
%>

<%
Function afCheckMishimeHacchuData(ByRef rstrKigyoShokuzaiCd)
'************************************************************************
'*  関数名      : Function afCheckMishimeHacchuData
'*  機能概要    : 未締め発注データチェック
'*  引数        : ByRef rstrKigyoShokuzaiCd : 未締め発注データの企業食材CD(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************
    Dim xSql
    Dim xResultCode
    Dim xlngDataCnt
    Dim xDataTbl()
    Dim xIdx
    Const X_CON_KIGYOSHOKUZAI_CD = 0    '企業食材CD

    afCheckMishimeHacchuData = False
    rstrKigyoShokuzaiCd = ""
    
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT DISTINCT 企業食材CD "
    xSql = xSql & " FROM H_発注F "
    xSql = xSql & " WHERE 企業CD = " & Session("WK_ComCD")
    xSql = xSql & " AND 店舗CD = " & Request("hidTenCd")
    xSql = xSql & " AND 発注締ﾌﾗｸﾞ = 0 "
    xSql = xSql & " AND 発注数量 > 0 "

    xResultCode = cfMkArraySearchData(xSql,xlngDataCnt,xDataTbl,False)
    Select Case xResultCode
    Case SQL_SUCCESS
        For xIdx = 0 To xlngDataCnt - 1
            If xIdx <> 0 Then
                rstrKigyoShokuzaiCd = rstrKigyoShokuzaiCd & ","
            End If
            rstrKigyoShokuzaiCd = rstrKigyoShokuzaiCd & "'" & xDataTbl(X_CON_KIGYOSHOKUZAI_CD,xIdx) & "'"
        Next
        afCheckMishimeHacchuData = True
    Case SQL_DATA_NONE
        afCheckMishimeHacchuData = True
    Case Else
        'SQL_NG
        Call csOutputLogTxt(Err.Number, "afCheckMishimeHacchuData(kakunin.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmf060")
        Call asDisplayMsg(99)
    End Select
    
End Function
%>

<%
Function afCheckShokuzaiSettei(ByVal vstrKigyoShokuzaiCd)
'************************************************************************
'*  関数名      : Function afCheckShokuzaiSettei
'*  機能概要    : 未締め発注データの食材に、使用不可食材設定があるかチェック
'*  引数        : ByVal vstrKigyoShokuzaiCd : 未締め発注データの企業食材CD(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************
    Dim xSql
    Dim xResultCode
    Dim xData

    afCheckShokuzaiSettei = False
    
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT TOP 1 企業CD "
    xSql = xSql & " FROM M_使用食材選択 "
    xSql = xSql & " WHERE 企業CD = " & Session("WK_ComCD")
    xSql = xSql & " AND 区分 = 0 "
    xSql = xSql & " AND KeyCD = " & Request("selGyouList")
    xSql = xSql & " AND 企業食材CD IN (" & vstrKigyoShokuzaiCd & ")"

    xResultCode = cfGetSearchData(xSql,xData,False)
    Select Case xResultCode
    Case SQL_SUCCESS
        apstrMessage = P_CON_MSG_MISHIME_HACCHU_DATA_EXIST
        apblnExeButtonExistFlg = False
        afCheckShokuzaiSettei = True
    Case SQL_DATA_NONE
        apstrMessage = P_CON_MSG_UPDATE
        afCheckShokuzaiSettei = True
    Case Else
        'SQL_NG
        Call csOutputLogTxt(Err.Number, "afCheckShokuzaiSettei(kakunin.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmf060")
        Call asDisplayMsg(99)
    End Select
    
End Function
%>

<%
Function afCheckTankaSettei(ByVal vstrKigyoShokuzaiCd)
'************************************************************************
'*  関数名      : Function afCheckTankaSettei
'*  機能概要    : 未締め発注データの食材に、地区単価設定があるかチェック
'*  引数        : ByVal vstrKigyoShokuzaiCd : 未締め発注データの企業食材CD(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************
    Dim xSql
    Dim xResultCode
    Dim xData

    afCheckTankaSettei = False
    
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT TOP 1 企業CD "
    xSql = xSql & " FROM M_食材地区単価 "
    xSql = xSql & " WHERE 企業CD = " & Session("WK_ComCD")
    xSql = xSql & " AND 地区CD IN (" & aplngChikuCd & "," & Request("selTikuList") & ")"
    xSql = xSql & " AND 企業食材CD IN (" & vstrKigyoShokuzaiCd & ")"

    xResultCode = cfGetSearchData(xSql,xData,False)
    Select Case xResultCode
    Case SQL_SUCCESS
        apstrMessage = P_CON_MSG_MISHIME_HACCHU_DATA_EXIST
        apblnExeButtonExistFlg = False
        afCheckTankaSettei = True
    Case SQL_DATA_NONE
        apstrMessage = P_CON_MSG_UPDATE
        afCheckTankaSettei = True
    Case Else
        'SQL_NG
        Call csOutputLogTxt(Err.Number, "afCheckTankaSettei(kakunin.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmf060")
        Call asDisplayMsg(99)
    End Select
    
End Function
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  備考　　　:
'*  更新履歴　: Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
	
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>
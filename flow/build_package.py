"""Builds a Power Automate import package (.zip) for the Borrower Portal flow.
Usage: python3 build_package.py <shared-mailbox-address> <out.zip>
"""
import json, sys, uuid, zipfile, datetime

MAILBOX = sys.argv[1]
OUT = sys.argv[2]
RD = "https://phgllc.sharepoint.com/sites/RDrive"
BAP = "https://phgllc.sharepoint.com/sites/BorrowerAccessPortal"
PAGE_PATH = "/SiteAssets/Borrower Portal/portal.html"
SESS_TYPE = "SP.Data.Portal_x0020_SessionsListItem"
SESS = "_api/web/lists/getbytitle('Portal%20Sessions')/items"
DT = "_api/web/lists/getbytitle('Deal%20Tracker')/items"
DTD = "_api/web/lists/getbytitle('Deal%20Tracker%20Detail')/items"
NM = "application/json;odata=nometadata"
VB = "application/json;odata=verbose"

def sp(site, method, uri, body=None, after=None, extra_headers=None):
    h = {"Accept": NM}
    if body is not None:
        h["Content-Type"] = VB
    if extra_headers:
        h.update(extra_headers)
    p = {"dataset": site, "parameters/method": method, "parameters/uri": uri, "parameters/headers": h}
    if body is not None:
        p["parameters/body"] = body
    return {"type": "OpenApiConnection", "inputs": {"host": {"connectionName": "shared_sharepointonline", "operationId": "HttpRequest", "apiId": "/providers/Microsoft.PowerApps/apis/shared_sharepointonline"}, "parameters": p, "authentication": "@parameters('$authentication')"}, "runAfter": after or {}}

def compose(v, after=None):
    return {"type": "Compose", "inputs": v, "runAfter": after or {}}

def resp(code, body, after=None, ctype="application/json"):
    return {"type": "Response", "kind": "Http", "inputs": {"statusCode": code, "headers": {"Content-Type": ctype, "Cache-Control": "no-store"}, "body": body}, "runAfter": after or {}}

def iff(expr, yes, no=None, after=None):
    a = {"type": "If", "expression": expr, "actions": yes, "runAfter": after or {}}
    a["else"] = {"actions": no or {}}
    return a

ok = ["Succeeded"]
def q(expr):  # value safe for a REST $filter string literal
    return "@{encodeUriComponent(replace(string(" + expr + "),'''',''''''))}"

def session_actions(p):
    """Look up a live session by token. Returns actions dict; result rows in body('{p}Find')."""
    return {
        p + "Find": sp(RD, "GET", SESS + "?$select=Title,ContactName&$top=1&$filter=Token%20eq%20'" + q("outputs('Req')?['token']") + "'%20and%20TokenExpires%20gt%20datetime'@{utcNow()}'"),
    }

def email_filter(e):
    v = q(e)
    return "ContactEmail1%20eq%20'" + v + "'%20or%20ContactEmail2%20eq%20'" + v + "'%20or%20ContactEmail3%20eq%20'" + v + "'"

expired = {"ok": False, "error": "Your session ended. Please sign in again."}

# ---------- sendCode ----------
send_yes = {
    "S_Code": compose("@{rand(100000,1000000)}"),
    "S_Row": compose("@first(body('S_Contact')?['value'])", {"S_Code": ok}),
    "S_Name": compose("@if(equals(toLower(coalesce(outputs('S_Row')?['ContactEmail1'],'')),outputs('S_Email')),outputs('S_Row')?['ContactName1'],if(equals(toLower(coalesce(outputs('S_Row')?['ContactEmail2'],'')),outputs('S_Email')),outputs('S_Row')?['ContactName2'],outputs('S_Row')?['ContactName3']))", {"S_Row": ok}),
    "S_Save": sp(RD, "POST", SESS, json.dumps({"__metadata": {"type": SESS_TYPE}, "Title": "@{outputs('S_Email')}", "Code": "@{outputs('S_Code')}", "CodeExpires": "@{addMinutes(utcNow(),10)}", "Attempts": 0, "ContactName": "@{replace(string(coalesce(outputs('S_Name'),'')),'\"','')}"}), {"S_Name": ok}),
    "S_Mail": {"type": "OpenApiConnection", "inputs": {"host": {"connectionName": "shared_office365", "operationId": "SharedMailboxSendEmailV2", "apiId": "/providers/Microsoft.PowerApps/apis/shared_office365"}, "parameters": {
        "emailMessage/MailboxAddress": MAILBOX,
        "emailMessage/To": "@outputs('S_Email')",
        "emailMessage/Subject": "Your Peachtree borrower portal code",
        "emailMessage/Body": "<p>Your sign-in code is:</p><p style=\"font-size:28px;font-weight:bold;letter-spacing:4px\">@{outputs('S_Code')}</p><p>It expires in 10 minutes. If you didn't try to sign in, you can ignore this email.</p><p>Peachtree Credit Asset Management</p>",
        "emailMessage/Importance": "Normal"}, "authentication": "@parameters('$authentication')"}, "runAfter": {"S_Save": ok}},
}
case_send = {
    "S_Email": compose("@toLower(trim(string(outputs('Req')?['email'])))"),
    "S_Contact": sp(RD, "GET", DT + "?$select=ContactEmail1,ContactEmail2,ContactEmail3,ContactName1,ContactName2,ContactName3&$top=1&$filter=" + email_filter("outputs('S_Email')"), after={"S_Email": ok}),
    "S_Recent": sp(RD, "GET", SESS + "?$select=Id&$top=1&$filter=Title%20eq%20'" + q("outputs('S_Email')") + "'%20and%20Created%20gt%20datetime'@{addSeconds(utcNow(),-60)}'", after={"S_Contact": ok}),
    "S_IfSend": iff("@and(greater(length(body('S_Contact')?['value']),0),equals(length(body('S_Recent')?['value']),0))", send_yes, after={"S_Recent": ok}),
    "S_Respond": resp(200, {"ok": True}, {"S_IfSend": ["Succeeded", "Failed", "Skipped", "TimedOut"]}),
}

# ---------- verify ----------
merge = {"X-HTTP-Method": "MERGE", "IF-MATCH": "*"}
case_verify = {
    "V_Email": compose("@toLower(trim(string(outputs('Req')?['email'])))"),
    "V_Find": sp(RD, "GET", SESS + "?$select=Id,Code,Attempts,ContactName&$top=1&$orderby=Id%20desc&$filter=Title%20eq%20'" + q("outputs('V_Email')") + "'%20and%20CodeExpires%20gt%20datetime'@{utcNow()}'", after={"V_Email": ok}),
    "V_Row": compose("@first(body('V_Find')?['value'])", {"V_Find": ok}),
    "V_Check": iff("@and(not(equals(outputs('V_Row'),null)),not(empty(string(outputs('V_Row')?['Code']))),equals(string(outputs('V_Row')?['Code']),trim(string(outputs('Req')?['code']))),less(int(coalesce(outputs('V_Row')?['Attempts'],0)),5))",
        {
            "V_Token": compose("@{replace(concat(guid(),guid()),'-','')}"),
            "V_Save": sp(RD, "POST", "_api/web/lists/getbytitle('Portal%20Sessions')/items(@{outputs('V_Row')?['Id']})", json.dumps({"__metadata": {"type": SESS_TYPE}, "Code": "", "Token": "@{outputs('V_Token')}", "TokenExpires": "@{addHours(utcNow(),8)}"}), {"V_Token": ok}, merge),
            "V_Ok": resp(200, {"ok": True, "token": "@{outputs('V_Token')}", "name": "@{coalesce(outputs('V_Row')?['ContactName'],'')}"}, {"V_Save": ok}),
        },
        {
            "V_Bump": iff("@not(equals(outputs('V_Row'),null))", {
                "V_Inc": sp(RD, "POST", "_api/web/lists/getbytitle('Portal%20Sessions')/items(@{outputs('V_Row')?['Id']})", json.dumps({"__metadata": {"type": SESS_TYPE}, "Attempts": "@{add(int(coalesce(outputs('V_Row')?['Attempts'],0)),1)}"}), None, merge)}),
            "V_Bad": resp(200, {"ok": False, "error": "That code didn't work or has expired. Check the email and try again."}, {"V_Bump": ["Succeeded", "Failed", "Skipped"]}),
        }, {"V_Row": ok}),
}

# ---------- deals ----------
deals_yes = {
    "D_Email": compose("@toLower(first(body('D_Find')?['value'])?['Title'])"),
    "D_Deals": sp(RD, "GET", DT + "?$select=Id,Title,LoanID,Fund,Category,Quarter,Year,InitialEmail,FollowUp1,Followup2,Followup3&$top=200&$filter=" + email_filter("outputs('D_Email')"), after={"D_Email": ok}),
    "D_RIDs": {"type": "Select", "inputs": {"from": "@body('D_Deals')?['value']", "select": "@concat('RID eq ',item()?['Id'])"}, "runAfter": {"D_Deals": ok}},
    "D_Items": sp(RD, "GET", DTD + "?$select=Id,Title,Description,RID,Status&$top=1000&$filter=@{encodeUriComponent(concat('(',if(empty(body('D_RIDs')),'RID eq -1',join(body('D_RIDs'),' or ')),') and Status ne ''Hide'''))}", after={"D_RIDs": ok}),
    "D_SelDeals": {"type": "Select", "inputs": {"from": "@body('D_Deals')?['value']", "select": {
        "id": "@string(item()?['Id'])", "loanId": "@item()?['LoanID']", "name": "@item()?['Title']", "fund": "@item()?['Fund']", "category": "@item()?['Category']",
        "period": "@trim(concat(coalesce(item()?['Quarter'],''),' ',coalesce(item()?['Year'],'')))",
        "d0": "@if(empty(item()?['InitialEmail']),'',formatDateTime(item()?['InitialEmail'],'MMM d'))",
        "d1": "@if(empty(item()?['FollowUp1']),'',formatDateTime(item()?['FollowUp1'],'MMM d'))",
        "d2": "@if(empty(item()?['Followup2']),'',formatDateTime(item()?['Followup2'],'MMM d'))",
        "d3": "@if(empty(item()?['Followup3']),'',formatDateTime(item()?['Followup3'],'MMM d'))"}}, "runAfter": {"D_Items": ok}},
    "D_SelItems": {"type": "Select", "inputs": {"from": "@body('D_Items')?['value']", "select": {
        "id": "@string(item()?['Id'])", "rid": "@string(item()?['RID'])", "title": "@item()?['Title']", "desc": "@coalesce(item()?['Description'],'')",
        "status": "@if(equals(item()?['Status'],'Received'),'received','needed')"}}, "runAfter": {"D_SelDeals": ok}},
    "D_Ok": resp(200, {"ok": True, "name": "@{coalesce(first(body('D_Find')?['value'])?['ContactName'],'')}", "deals": "@body('D_SelDeals')", "items": "@body('D_SelItems')"}, {"D_SelItems": ok}),
}
case_deals = dict(session_actions("D_"))
case_deals["D_Valid"] = iff("@greater(length(body('D_Find')?['value']),0)", deals_yes, {"D_Expired": resp(401, expired)}, {"D_Find": ok})

# ---------- upload ----------
bad = ['\\', '/', ':', '*', '?', '\"', '<', '>', '|']
nm = "string(outputs('Req')?['fileName'])"
for ch in bad:
    nm = "replace(" + nm + ",'" + ch + "','-')"
owns_yes = {
    "U_Folder": sp(BAP, "GET", "_api/web/GetFolderByServerRelativeUrl('@{replace(encodeUriComponent(concat('Shared Documents/',body('U_Deal')?['Fund'])),'%2F','/')}')/Folders?$select=ServerRelativeUrl&$filter=startswith(Name,'" + q("body('U_Deal')?['LoanID']") + "')"),
    "U_Path": compose("@if(greater(length(coalesce(body('U_Folder')?['value'],createArray())),0),replace(first(body('U_Folder')?['value'])?['ServerRelativeUrl'],'/sites/BorrowerAccessPortal',''),concat('/Shared Documents/',body('U_Deal')?['Fund'],'/',body('U_Deal')?['LoanID'],'-',body('U_Deal')?['Title']))", {"U_Folder": ["Succeeded", "Failed"]}),
    "U_Name": compose("@{concat(formatDateTime(utcNow(),'yyyy-MM-dd HHmm'),' - '," + nm + ")}", {"U_Path": ok}),
    "U_Create": {"type": "OpenApiConnection", "inputs": {"host": {"connectionName": "shared_sharepointonline", "operationId": "CreateFile", "apiId": "/providers/Microsoft.PowerApps/apis/shared_sharepointonline"}, "parameters": {
        "dataset": BAP, "folderPath": "@outputs('U_Path')", "name": "@outputs('U_Name')", "body": "@base64ToBinary(string(outputs('Req')?['contentBase64']))"}, "authentication": "@parameters('$authentication')"}, "runAfter": {"U_Name": ok}, "runtimeConfiguration": {"contentTransfer": {"transferMode": "Chunked"}}},
    "U_Ok": resp(200, {"ok": True}, {"U_Create": ok}),
}
upload_yes = {
    "U_Email": compose("@toLower(first(body('U_Find')?['value'])?['Title'])"),
    "U_Deal": sp(RD, "GET", "_api/web/lists/getbytitle('Deal%20Tracker')/items(@{int(outputs('Req')?['dealId'])})?$select=Id,Title,LoanID,Fund,ContactEmail1,ContactEmail2,ContactEmail3", after={"U_Email": ok}),
    "U_Owns": iff("@contains(createArray(toLower(coalesce(body('U_Deal')?['ContactEmail1'],'')),toLower(coalesce(body('U_Deal')?['ContactEmail2'],'')),toLower(coalesce(body('U_Deal')?['ContactEmail3'],''))),outputs('U_Email'))",
        owns_yes, {"U_Forbid": resp(403, {"ok": False, "error": "You don't have access to that loan."})}, {"U_Deal": ok}),
    "U_Err": resp(500, {"ok": False, "error": "Upload failed. Please try again, or email the file to us."}, {"U_Owns": ["Failed", "Skipped", "TimedOut"]}),
}
case_upload = dict(session_actions("U_"))
case_upload["U_Valid"] = iff("@greater(length(body('U_Find')?['value']),0)", upload_yes, {"U_Expired": resp(401, expired)}, {"U_Find": ok})

api = {
    "Req": compose("@json(string(triggerBody()))"),
    "Route": {"type": "Switch", "expression": "@string(outputs('Req')?['action'])", "runAfter": {"Req": ok},
              "cases": {"c1": {"case": "sendCode", "actions": case_send}, "c2": {"case": "verify", "actions": case_verify},
                        "c3": {"case": "deals", "actions": case_deals}, "c4": {"case": "upload", "actions": case_upload}},
              "default": {"actions": {"Unknown": resp(400, {"ok": False, "error": "Unknown request."})}}},
}
page = {
    "Get_page": {"type": "OpenApiConnection", "inputs": {"host": {"connectionName": "shared_sharepointonline", "operationId": "GetFileContentByPath", "apiId": "/providers/Microsoft.PowerApps/apis/shared_sharepointonline"}, "parameters": {"dataset": RD, "path": PAGE_PATH, "inferContentType": False}, "authentication": "@parameters('$authentication')"}, "runAfter": {}},
    "Send_page": resp(200, "@base64ToString(body('Get_page')?['$content'])", {"Get_page": ok}, "text/html; charset=utf-8"),
}
definition = {
    "$schema": "https://schema.management.azure.com/providers/Microsoft.Logic/schemas/2016-06-01/workflowdefinition.json#",
    "contentVersion": "1.0.0.0",
    "parameters": {"$connections": {"defaultValue": {}, "type": "Object"}, "$authentication": {"defaultValue": {}, "type": "SecureObject"}},
    "triggers": {"manual": {"type": "Request", "kind": "Http", "inputs": {"triggerAuthenticationType": "All", "schema": {}}}},
    "actions": {"Is_page_request": iff("@equals(length(string(coalesce(triggerBody(),''))),0)", page, api)},
    "outputs": {},
}

# ---------- legacy import package ----------
fid = str(uuid.uuid4())
r_flow, r_sp_api, r_sp_conn, r_o_api, r_o_conn = (str(uuid.uuid4().int)[:19] for _ in range(5))
apis = {"shared_sharepointonline": ("SharePoint", r_sp_api, r_sp_conn), "shared_office365": ("Office 365 Outlook", r_o_api, r_o_conn)}
resources = {r_flow: {"id": "/providers/Microsoft.Flow/flows/" + fid, "name": fid, "type": "Microsoft.Flow/flows", "suggestedCreationType": "New", "creationType": "Existing, New, Update",
                      "details": {"displayName": "Borrower Portal"}, "configurableBy": "User", "hierarchy": "Root", "dependsOn": [r_sp_api, r_sp_conn, r_o_api, r_o_conn]}}
for k, (disp, ra, rc) in apis.items():
    resources[ra] = {"id": "/providers/Microsoft.PowerApps/apis/" + k, "name": k, "type": "Microsoft.PowerApps/apis", "suggestedCreationType": "Existing", "details": {"displayName": disp}, "configurableBy": "System", "hierarchy": "Child", "dependsOn": []}
    resources[rc] = {"type": "Microsoft.PowerApps/apis/connections", "suggestedCreationType": "Existing", "creationType": "Existing", "details": {"displayName": disp}, "configurableBy": "User", "hierarchy": "Child", "dependsOn": [ra]}
manifest = {"schema": "1.0", "details": {"displayName": "Borrower Portal", "description": "Serves the borrower portal page and handles sign-in codes, deal lookups and uploads.", "createdTime": datetime.datetime.utcnow().isoformat() + "Z", "packageTelemetryId": str(uuid.uuid4()), "creator": "N/A", "sourceEnvironment": ""}, "resources": resources}
flowdef = {"name": fid, "id": "/providers/Microsoft.Flow/flows/" + fid, "type": "Microsoft.Flow/flows", "properties": {
    "apiId": "/providers/Microsoft.PowerApps/apis/shared_logicflows", "displayName": "Borrower Portal", "definition": definition,
    "connectionReferences": {k: {"connectionName": k.replace("_", "-") + "-conn", "source": "Embedded", "id": "/providers/Microsoft.PowerApps/apis/" + k, "tier": "NotSpecified"} for k in apis},
    "flowFailureAlertSubscribed": False, "isManaged": False}}
with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as z:
    z.writestr("manifest.json", json.dumps(manifest))
    z.writestr("Microsoft.Flow/flows/manifest.json", json.dumps({"packageSchemaVersion": "1.0", "flowAssets": {"assetPaths": [fid]}}))
    z.writestr(f"Microsoft.Flow/flows/{fid}/definition.json", json.dumps(flowdef))
    z.writestr(f"Microsoft.Flow/flows/{fid}/apisMap.json", json.dumps({k: v[1] for k, v in apis.items()}))
    z.writestr(f"Microsoft.Flow/flows/{fid}/connectionsMap.json", json.dumps({k: v[2] for k, v in apis.items()}))
print("built", OUT)

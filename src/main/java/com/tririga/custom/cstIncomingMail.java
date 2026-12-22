package com.tririga.custom;

import com.sun.istack.ByteArrayDataSource;
import com.tririga.platform.oauth.OAuthService;
import com.tririga.platform.oauth.brb.MSOAuth;
import com.tririga.platform.oauth.model.OAuthToken;
import com.tririga.platform.util.locator.Locator;
import com.tririga.pub.workflow.*;
import com.tririga.pub.workflow.Record;
import com.tririga.ws.TririgaWS;
import com.tririga.ws.dto.*;
import com.tririga.ws.dto.content.Content;
import org.apache.logging.log4j.LogManager;
import org.apache.logging.log4j.Logger;
import org.apache.logging.log4j.core.config.Configurator;

import java.io.BufferedReader;
import java.io.InputStream;
import java.io.InputStreamReader;
import java.io.OutputStream;
import java.lang.reflect.Field;
import java.lang.reflect.Modifier;
import java.net.HttpURLConnection;
import java.net.URL;
import java.net.URLEncoder;
import java.text.SimpleDateFormat;
import java.util.*;

import com.google.gson.Gson;

import org.apache.http.client.config.RequestConfig;
import org.apache.http.client.methods.HttpPatch;
import org.apache.http.entity.StringEntity;
import org.apache.http.impl.client.CloseableHttpClient;
import org.apache.http.impl.client.HttpClients;
import org.apache.http.client.methods.CloseableHttpResponse;

import org.apache.http.conn.ssl.SSLConnectionSocketFactory;

import javax.activation.DataHandler;
import javax.net.ssl.SSLContext;
import javax.xml.datatype.DatatypeFactory;

public class cstIncomingMail implements CustomBusinessConnectTask {
    private String MAILBOX;
    // Mail folder to read from, taken from the subscription resource path.
    // Well-known name (e.g. "inbox") or folder ID. null = all folders.
    private String MAIL_FOLDER;
    private String TENANT_ID;
    private String CLIENT_SECRET;
    private String CLIENT_ID;
    private static final String TRIRIGA_DATE_FORMAT = "MM/dd/yyyy HH:mm:ss";
    private long MESSAGE_ID;

    // Module that contains the EmailMessage BO (module ID 17).
    private static final String EMAIL_MODULE_NAME = "Mail";
    // Text field on EmailMessage (section "General Info") holding the email's internetMessageId.
    private static final String MESSAGE_ID_FIELD = "cstMessageIdTX";

    private static final int CONNECT_TIMEOUT_MS = 15000;
    private static final int READ_TIMEOUT_MS = 60000;

    static {
        Configurator.initialize(null, String.valueOf(cstIncomingMail.class.getClassLoader().getResource("custom-log4j2.xml")));
    }

    private static final Logger log = LogManager.getLogger(cstIncomingMail.class);

    @Override
    public boolean execute(TririgaWS tws, long l, Record[] records) {
        String subscriptionId = "";

        try {
            tws.register(l);
            for (Record record : records) {
                subscriptionId = String.valueOf(record.getId());
            }
            log.info("Run started: subscription={}, thread={}", subscriptionId, Thread.currentThread().getName());
        } catch (Exception ex) {
            log.error(ex.getMessage());
            return false;
        }

        // Retrieve Exchange Mailbox
        DisplayLabel displayLabel = new DisplayLabel();
        displayLabel.setFieldName("triResourcePathTX");
        displayLabel.setSectionName("General");

        Filter filter = new Filter();
        filter.setDataType(Filter.DT_STRING);
        filter.setFieldName("triRecordIdSY");
        filter.setValue(subscriptionId);
        filter.setOperator(Filter.OP_EQUALS);

        try {
            QueryResult query = tws.runDynamicQuery("", "System", new String[]{"triExchangeSubscription"}, null,
                    null, null, 2, new DisplayLabel[]{displayLabel}, null, null, new Filter[] {filter}, null, 1, 1);
            QueryResponseHelper[] qHelpers = query.getQueryResponseHelpers();

            for (QueryResponseHelper qrh : qHelpers) {
                QueryResponseColumn[] queryResponseColumns = qrh.getQueryResponseColumns();
                for (QueryResponseColumn qrc : queryResponseColumns) {
                    if (qrc.getValue() != null) {
                        String[] pathParts = qrc.getValue().split("/");
                        MAILBOX = pathParts[2];
                        MAIL_FOLDER = extractFolder(pathParts);
                        log.debug("Mailbox: {}, Folder: {} ", MAILBOX,
                                MAIL_FOLDER == null ? "(all folders)" : MAIL_FOLDER);
                    }
                }
            }

            // Retrieve OAuth Settings
            DisplayLabel displayRecord = new DisplayLabel();
            displayRecord.setFieldName("triNameTX");
            displayRecord.setSectionName("General");
            DisplayLabel displaySecret = new DisplayLabel();
            displaySecret.setFieldName("triName");
            displaySecret.setSectionName("General");

            query = tws.runDynamicQuery("", "triSetup", new String[]{"triApplicationSettings"}, null,
                    "System", "triMSOAuth", 2, new DisplayLabel[]{displayRecord}, new DisplayLabel[]{displaySecret}, null, null, null, 1, 1);
            qHelpers = query.getQueryResponseHelpers();

            String oauthName = null;
            for (QueryResponseHelper qrh : qHelpers) {
                QueryResponseColumn[] queryResponseColumns = qrh.getQueryResponseColumns();
                for (QueryResponseColumn qrc : queryResponseColumns) {
                    if (qrc.getValue() != null) {
                        if (qrc.getName().equals("triName")) {
                            oauthName = qrc.getValue();
                            log.debug("triName: {} ", oauthName);
                        }
                    }
                }
            }

            if (oauthName != null) {
                OAuthService oAuthService = (OAuthService) Locator.getInstance().locate(OAuthService.class);
                MSOAuth profile = oAuthService.getOAuthProfile(oauthName, false);
                OAuthToken token = oAuthService.requestToken(profile);

                String accessToken = token.getAccessToken();

                String jsonResponse = fetchUnreadEmails(accessToken);
                List<GraphMessage> emails = parseEmails(jsonResponse);
                if (emails != null) {
                    populateAttachments(emails, accessToken);
                    createEmailMessageRecords(emails, tws, accessToken);
                }
            }

        } catch (Exception e) {
            log.error("Error: {}", e.getMessage());
            throw new RuntimeException(e);
        }
        return true;
    }

    private String fetchAccessToken() throws Exception {
        String tokenUrl = "https://login.microsoftonline.com/" + TENANT_ID + "/oauth2/v2.0/token";

        String body = "client_id=" + CLIENT_ID
                + "&client_secret=" + URLEncoder.encode(CLIENT_SECRET, "UTF-8")
                + "&scope=" + URLEncoder.encode("https://graph.microsoft.com/.default", "UTF-8")
                + "&grant_type=client_credentials";

        URL url = new URL(tokenUrl);
        HttpURLConnection conn = (HttpURLConnection) url.openConnection();
        conn.setConnectTimeout(CONNECT_TIMEOUT_MS);
        conn.setReadTimeout(READ_TIMEOUT_MS);
        conn.setRequestMethod("POST");
        conn.setRequestProperty("Content-Type", "application/x-www-form-urlencoded");
        conn.setRequestProperty("Accept", "application/x-www-form-urlencoded");
        conn.setDoOutput(true);

        try (OutputStream os = conn.getOutputStream()) {
            os.write(body.getBytes("UTF-8"));
        }

        String response = readResponse(conn);
        conn.disconnect();

        return parseJsonValue(response, "access_token");
    }

    /**
     * Extracts the mail folder from a subscription resource path split on "/".
     * Supports both forms Graph accepts:
     *   /users/{mailbox}/mailFolders('Inbox')/messages
     *   /users/{mailbox}/mailFolders/Inbox/messages
     * Returns null when the path has no mailFolders segment (= all folders).
     */
    private String extractFolder(String[] pathParts) {
        for (int i = 0; i < pathParts.length; i++) {
            String p = pathParts[i];
            String lower = p.toLowerCase();
            if (lower.startsWith("mailfolders('") && p.endsWith("')")) {
                return p.substring("mailFolders('".length(), p.length() - 2);
            }
            if (lower.equals("mailfolders") && i + 1 < pathParts.length && !pathParts[i + 1].isEmpty()) {
                return pathParts[i + 1];
            }
        }
        return null;
    }

    private String fetchUnreadEmails(String accessToken) throws Exception {
        String folderPart = (MAIL_FOLDER != null)
                ? "/mailFolders/" + URLEncoder.encode(MAIL_FOLDER, "UTF-8")
                : "";

        String mailUrl = "https://graph.microsoft.com/v1.0/users/" + MAILBOX
                + folderPart
                + "/messages"
                + "?$filter=isRead%20eq%20false"
                + "&$select=id,internetMessageId,subject,body,from,receivedDateTime,sentDateTime,hasAttachments,toRecipients";

        URL url = new URL(mailUrl);
        HttpURLConnection conn = (HttpURLConnection) url.openConnection();
        conn.setConnectTimeout(CONNECT_TIMEOUT_MS);
        conn.setReadTimeout(READ_TIMEOUT_MS);
        conn.setRequestMethod("GET");
        conn.setRequestProperty("Authorization", "Bearer " + accessToken);
        conn.setRequestProperty("Content-Type", "application/json");
        conn.setRequestProperty("Accept", "application/json");

        String response = readResponse(conn);
        conn.disconnect();
        return response;
    }

    private String fetchAttachments(String accessToken, String messageId) throws Exception {
        String attachmentsUrl = "https://graph.microsoft.com/v1.0/users/" + MAILBOX
                + "/messages/" + messageId
                + "/attachments";

        URL url = new URL(attachmentsUrl);
        HttpURLConnection conn = (HttpURLConnection) url.openConnection();
        conn.setConnectTimeout(CONNECT_TIMEOUT_MS);
        conn.setReadTimeout(READ_TIMEOUT_MS);
        conn.setRequestMethod("GET");
        conn.setRequestProperty("Authorization", "Bearer " + accessToken);
        conn.setRequestProperty("Content-Type", "application/json");
        conn.setRequestProperty("Accept", "application/json");

        String response = readResponse(conn);
        conn.disconnect();
        return response;
    }

    public List<GraphEmailAttachment> parseAttachments(String jsonResponse) {
        Gson gson = new Gson();
        GraphAttachmentResponse response = gson.fromJson(jsonResponse, GraphAttachmentResponse.class);
        return response.value;
    }

    private void populateAttachments(List<GraphMessage> messages, String accessToken) {
        for (GraphMessage msg : messages) {
            try {
                String attachmentJson = fetchAttachments(accessToken, msg.id);
                List<GraphEmailAttachment> attachments = parseAttachments(attachmentJson);
                loadItemAttachments(attachments, msg.id, accessToken);
                msg.attachments = attachments;
                // DEBUG: what Graph returned for this message's attachments
                log.debug("Message {} hasAttachments={} -> {} attachment(s) parsed",
                        msg.id, msg.hasAttachments, attachments == null ? "null" : attachments.size());
            } catch (Exception e) {
                log.error("Failed to fetch attachments for message " + msg.id, e);
            }
        }
    }

    /**
     * Attached emails, events and contacts are returned by Graph as itemAttachment,
     * which has no contentBytes. Their raw content is fetched separately via /$value
     * and stored on the attachment, so uploadAttachment can treat them as normal files.
     */
    private void loadItemAttachments(List<GraphEmailAttachment> attachments, String messageId, String accessToken) {
        if (attachments == null) {
            return;
        }
        for (GraphEmailAttachment a : attachments) {
            if (!"#microsoft.graph.itemAttachment".equals(a.odataType)) {
                continue;
            }
            try {
                byte[] raw = fetchAttachmentRaw(accessToken, messageId, a.id);
                String head = new String(raw, 0, Math.min(raw.length, 20), "UTF-8");

                String ext = ".eml";
                String type = "message/rfc822";
                if (head.startsWith("BEGIN:VCALENDAR")) {
                    ext = ".ics";
                    type = "text/calendar";
                } else if (head.startsWith("BEGIN:VCARD")) {
                    ext = ".vcf";
                    type = "text/vcard";
                }

                // The name is usually the email subject, without an extension
                String name = a.name == null ? "" : a.name.replaceAll("[\\\\/:*?\"<>|\\r\\n\\t]", "_").trim();
                if (name.toLowerCase().endsWith(ext)) {
                    name = name.substring(0, name.length() - ext.length());
                }
                if (name.isEmpty()) {
                    name = "attached-item";
                }
                if (name.length() > 100) {
                    name = name.substring(0, 100);
                }

                a.name = name + ext;
                a.contentType = type;
                a.contentBytes = Base64.getEncoder().encodeToString(raw);
                log.debug("Loaded item attachment '{}' ({} bytes)", a.name, raw.length);
            } catch (Exception e) {
                log.error("Failed to fetch item attachment '" + a.name + "' for message " + messageId, e);
            }
        }
    }

    private byte[] fetchAttachmentRaw(String accessToken, String messageId, String attachmentId) throws Exception {
        URL url = new URL("https://graph.microsoft.com/v1.0/users/" + MAILBOX
                + "/messages/" + messageId
                + "/attachments/" + attachmentId
                + "/$value");
        HttpURLConnection conn = (HttpURLConnection) url.openConnection();
        conn.setConnectTimeout(CONNECT_TIMEOUT_MS);
        conn.setReadTimeout(READ_TIMEOUT_MS);
        conn.setRequestMethod("GET");
        conn.setRequestProperty("Authorization", "Bearer " + accessToken);

        try {
            int status = conn.getResponseCode();
            if (status != 200) {
                throw new Exception("Fetching raw attachment content returned HTTP " + status);
            }
            try (InputStream is = conn.getInputStream()) {
                java.io.ByteArrayOutputStream out = new java.io.ByteArrayOutputStream();
                byte[] buffer = new byte[8192];
                int n;
                while ((n = is.read(buffer)) != -1) {
                    out.write(buffer, 0, n);
                }
                return out.toByteArray();
            }
        } finally {
            conn.disconnect();
        }
    }

    private void markAsRead(String accessToken, String messageId) throws Exception {
        String patchUrl = "https://graph.microsoft.com/v1.0/users/" + MAILBOX
                + "/messages/" + messageId;

        try {
            SSLContext sslContext = SSLContext.getInstance("TLSv1.2");
            sslContext.init(null, null, null);

            SSLConnectionSocketFactory sslSocketFactory = new SSLConnectionSocketFactory(
                    sslContext,
                    new String[]{"TLSv1.2"},
                    null,
                    SSLConnectionSocketFactory.getDefaultHostnameVerifier()
            );

            CloseableHttpClient client = HttpClients.custom()
                    .setSSLSocketFactory(sslSocketFactory)
                    .setDefaultRequestConfig(RequestConfig.custom()
                            .setConnectTimeout(CONNECT_TIMEOUT_MS)
                            .setSocketTimeout(READ_TIMEOUT_MS)
                            .build())
                    .build();

            HttpPatch patch = new HttpPatch(patchUrl);
            patch.setHeader("Authorization", "Bearer " + accessToken);
            patch.setHeader("Content-Type", "application/json");
            patch.setHeader("Accept", "application/json");
            patch.setEntity(new StringEntity("{\"isRead\": true}", "UTF-8"));

            try (CloseableHttpResponse response = client.execute(patch)) {
                int statusCode = response.getStatusLine().getStatusCode();
                if (statusCode != 200) {
                    throw new Exception("Failed to mark email as read. Status: " + statusCode);
                }
            }
        } catch (Exception e) {
            log.error(e.getMessage());
            throw new RuntimeException(e);
        }
    }

    private String readResponse(HttpURLConnection conn) throws Exception {
        int responseCode = conn.getResponseCode();
        InputStream is = (responseCode >= 200 && responseCode < 300)
                ? conn.getInputStream()
                : conn.getErrorStream();

        BufferedReader reader = new BufferedReader(
                new InputStreamReader(is, "UTF-8"));
        StringBuilder sb = new StringBuilder();
        String line;
        while ((line = reader.readLine()) != null) {
            sb.append(line);
        }
        reader.close();
        return sb.toString();
    }

    private String parseJsonValue(String json, String key) {
        String searchKey = "\"" + key + "\":\"";
        int start = json.indexOf(searchKey);
        if (start == -1) return null;
        start += searchKey.length();
        int end = json.indexOf("\"", start);
        return json.substring(start, end);
    }

    private void allowPatch() {
        try {
            Field methodsField = HttpURLConnection.class.getDeclaredField("methods");
            methodsField.setAccessible(true);

            Field modifiersField = Field.class.getDeclaredField("modifiers");
            modifiersField.setAccessible(true);
            modifiersField.setInt(methodsField, methodsField.getModifiers() & ~Modifier.FINAL);

            String[] methods = {
                    "GET", "POST", "HEAD", "OPTIONS", "PUT", "DELETE", "TRACE", "PATCH"
            };
            methodsField.set(null, methods);
        } catch (Exception e) {
            throw new RuntimeException("Failed to enable PATCH method", e);
        }
    }

    public List<GraphMessage> parseEmails(String jsonResponse) {
        Gson gson = new Gson();
        GraphMessageResponse response = gson.fromJson(jsonResponse, GraphMessageResponse.class);
        return response.value;
    }

    private void createEmailMessageRecords(List<GraphMessage> messages, TririgaWS tws, String accessToken) {
        for (GraphMessage msg : messages) {
            try {
                if (alreadyImported(msg.internetMessageId, tws)) {
                    log.info("Message {} already imported - skipping", msg.internetMessageId);
                    markAsRead(accessToken, msg.id);
                    continue;
                }

                IntegrationSection section = new IntegrationSection();
                section.setName("General Info");

                populateFieldsFromGraphMessage(msg, section);

                IntegrationRecord newRecord = new IntegrationRecord();
                newRecord.setActionName("CREATE");
                newRecord.setSections(new IntegrationSection[]{section});
                newRecord.setId(-1);
                newRecord.setGuiId(10014746);
                newRecord.setObjectTypeId(10009438);
                newRecord.setObjectTypeName("EmailMessage");
                newRecord.setModuleId(17);

                describeRecord("EmailMessage", newRecord);
                ResponseHelperHeader rhh = tws.saveRecord(new IntegrationRecord[]{newRecord});

                long newRecordId = extractRecordId(rhh, "EmailMessage");
                if (newRecordId <= 0) {
                    log.error("Skipping attachments/addresses for message {} because EmailMessage was not created", msg.id);
                    continue;
                }

                if (msg.attachments != null) {
                    for (GraphEmailAttachment attachment : msg.attachments) {
                        uploadAttachment(attachment, newRecordId, tws);
                    }
                }

                if (msg.toRecipients != null) {
                    for (GraphPerson recipient : msg.toRecipients) {
                        uploadToRecipient(recipient, newRecordId, tws);
                    }
                }

                if(msg.from != null) {
                    uploadFrom(msg.from, newRecordId, tws);
                }

                markAsRead(accessToken, msg.id);

                TriggerActions triggerActions = new TriggerActions();
                triggerActions.setActionName("triProcessInbound");
                triggerActions.setRecordId(newRecordId);
                tws.triggerActions(new TriggerActions[]{triggerActions});

                log.info("Created Email Message {} for {}: ", newRecordId, msg.id);
            } catch (Exception e) {
                log.error("Failed to create EmailMessage record for subject: {}", msg.subject, e);
            }
        }
    }

    /**
     * Returns true when an EmailMessage record with this internetMessageId already exists.
     * If the query fails, the exception reaches the caller and the email stays unread for the next run.
     */
    private boolean alreadyImported(String internetMessageId, TririgaWS tws) throws Exception {
        if (internetMessageId == null || internetMessageId.isEmpty()) {
            log.warn("Message has no internetMessageId - duplicate check skipped");
            return false;
        }

        DisplayLabel label = new DisplayLabel();
        label.setFieldName(MESSAGE_ID_FIELD);
        label.setSectionName("General Info");

        Filter filter = new Filter();
        filter.setDataType(Filter.DT_STRING);
        filter.setFieldName(MESSAGE_ID_FIELD);
        filter.setSectionName("General Info");
        filter.setOperator(Filter.OP_EQUALS);
        filter.setValue(internetMessageId);

        QueryResult result = tws.runDynamicQuery("", EMAIL_MODULE_NAME, new String[]{"EmailMessage"}, null,
                null, null, 2, new DisplayLabel[]{label}, null, null, new Filter[]{filter}, null, 1, 1);
        QueryResponseHelper[] rows = result.getQueryResponseHelpers();
        return rows != null && rows.length > 0;
    }

    private void uploadToRecipient(GraphPerson recipient, long recordId, TririgaWS tws) {
        try {
            IntegrationSection section = new IntegrationSection();
            section.setName("EmailAddress");

            populateFieldsFromGraphAddress(recipient, section);

            IntegrationRecord newRecord = new IntegrationRecord();
            newRecord.setActionName("CREATE");
            newRecord.setSections(new IntegrationSection[]{section});
            newRecord.setId(-1);
            newRecord.setGuiId(10014744);
            newRecord.setObjectTypeId(10009441);
            newRecord.setObjectTypeName("EmailAddress");
            newRecord.setModuleId(17);

            describeRecord("EmailAddress (To)", newRecord);
            ResponseHelperHeader rhh = tws.saveRecord(new IntegrationRecord[]{newRecord});

            long newRecordId = extractRecordId(rhh, "EmailAddress (To)");
            if (newRecordId <= 0) {
                return;
            }

            Association association = new Association();
            association.setAssociatedRecordId(newRecordId);
            association.setRecordId(recordId);
            association.setAssociationName("Email To Address");

            tws.associateRecords(new Association[] {association});

        } catch (Exception e) {
            log.error("Failed to create RecipientToAddress record for: {}", recipient.emailAddress, e);
        }
    }

    private void uploadFrom(GraphPerson from, long recordId, TririgaWS tws) {
        try {
            IntegrationSection section = new IntegrationSection();
            section.setName("EmailAddress");

            populateFieldsFromGraphAddress(from, section);

            IntegrationRecord newRecord = new IntegrationRecord();
            newRecord.setActionName("CREATE");
            newRecord.setSections(new IntegrationSection[]{section});
            newRecord.setId(-1);
            newRecord.setGuiId(10014744);
            newRecord.setObjectTypeId(10009441);
            newRecord.setObjectTypeName("EmailAddress");
            newRecord.setModuleId(17);

            describeRecord("EmailAddress (From)", newRecord);
            ResponseHelperHeader rhh = tws.saveRecord(new IntegrationRecord[]{newRecord});

            long newRecordId = extractRecordId(rhh, "EmailAddress (From)");
            if (newRecordId <= 0) {
                return;
            }

            Association association = new Association();
            association.setAssociatedRecordId(newRecordId);
            association.setRecordId(recordId);
            association.setAssociationName("Email From Address");

            tws.associateRecords(new Association[] {association});

        } catch (Exception e) {
            log.error("Failed to create RecipientToAddress record for: {}", from.emailAddress, e);
        }
    }

    /**
     * DEBUG: logs exactly what is being sent to saveRecord, so a failure can be
     * matched against the BO, form, section and field names in Data Modeler / Form Builder.
     */
    private void describeRecord(String label, IntegrationRecord rec) {
        StringBuilder sb = new StringBuilder();
        sb.append("saveRecord request [").append(label).append("] ")
                .append("action=").append(rec.getActionName())
                .append(", moduleId=").append(rec.getModuleId())
                .append(", objectTypeId=").append(rec.getObjectTypeId())
                .append(", objectTypeName=").append(rec.getObjectTypeName())
                .append(", guiId=").append(rec.getGuiId())
                .append(", id=").append(rec.getId());

        IntegrationSection[] sections = rec.getSections();
        if (sections != null) {
            for (IntegrationSection s : sections) {
                sb.append("\n  section '").append(s.getName()).append("'");
                IntegrationField[] fields = s.getFields();
                if (fields != null) {
                    for (IntegrationField f : fields) {
                        String v = f.getValue();
                        int len = v == null ? 0 : v.length();
                        if (v != null && v.length() > 200) {
                            v = v.substring(0, 200) + "...";
                        }
                        sb.append("\n    ").append(f.getName())
                                .append(" (len=").append(len).append(") = '").append(v).append("'");
                    }
                }
            }
        }
        log.debug(sb.toString());
    }

    /**
     * Returns the new record ID, or -1 on failure.
     * DEBUG: logs every ResponseHelper BEFORE deciding success/failure.
     * Previously the method returned on isAnyFailed() without ever looking
     * at the helpers, which is where TRIRIGA puts the reason for the failure.
     */
    private long extractRecordId(ResponseHelperHeader rhh, String label) {
        if (rhh == null) {
            log.error("[{}] saveRecord returned a null response header", label);
            return -1;
        }

        log.debug("[{}] saveRecord header: total={}, successful={}, failed={}, anyFailed={}",
                label, rhh.getTotal(), rhh.getSuccessful(), rhh.getFailed(), rhh.isAnyFailed());

        ResponseHelper[] helpers = rhh.getResponseHelpers();
        if (helpers == null || helpers.length == 0) {
            log.error("[{}] saveRecord response contained no responseHelpers entries", label);
            return -1;
        }

        for (int i = 0; i < helpers.length; i++) {
            ResponseHelper h = helpers[i];
            // getValue() usually carries the error text when status is not Successful
            log.debug("[{}] responseHelper[{}]: status='{}', recordId={}, id='{}', key='{}', name='{}', value='{}'",
                    label, i, h.getStatus(), h.getRecordId(), h.getRecordId(), h.getKey(), h.getName(), h.getValue());
        }

        ResponseHelper helper = helpers[0];

        if (rhh.isAnyFailed() || !"Successful".equals(helper.getStatus())) {
            log.error("[{}] saveRecord failed: status='{}', message='{}'",
                    label, helper.getStatus(), helper.getValue());
            return -1;
        }

        log.info("[{}] extractRecordID -- {}", label, helper.getRecordId());
        return helper.getRecordId();
    }

    private void uploadAttachment(GraphEmailAttachment attachment, long recordId, TririgaWS tws) {
        try {
            // DEBUG: what Graph gave us for this attachment
            log.debug("Attachment for EmailMessage {}: name='{}', contentType='{}', size={}, contentBytes={}",
                    recordId, attachment.name, attachment.contentType, attachment.size,
                    attachment.contentBytes == null ? "NULL" : (attachment.contentBytes.length() + " base64 chars"));

            if (attachment.contentBytes == null) {
                // referenceAttachment (OneDrive link), or an itemAttachment whose raw content could not be fetched
                log.warn("Attachment '{}' has no contentBytes (not a fileAttachment?) - skipping", attachment.name);
                return;
            }

            IntegrationSection section = new IntegrationSection();
            section.setName("General Info");

            populateFieldsFromGraphAttachment(attachment, section);

            IntegrationRecord newRecord = new IntegrationRecord();
            newRecord.setActionName("CREATE");
            newRecord.setSections(new IntegrationSection[]{section});
            newRecord.setId(-1);
            newRecord.setGuiId(10014745);
            newRecord.setObjectTypeId(10009440);
            newRecord.setObjectTypeName("EmailAttachment");
            newRecord.setModuleId(17);

            describeRecord("EmailAttachment", newRecord);
            ResponseHelperHeader rhh = tws.saveRecord(new IntegrationRecord[]{newRecord});

            long newRecordId = extractRecordId(rhh, "EmailAttachment");

            // GUARD: never call upload() with -1, it only produces a misleading
            // "No Smart Object with id '-1' exists" exception.
            if (newRecordId <= 0) {
                log.error("EmailAttachment record not created for '{}' - skipping content upload and association",
                        attachment.name);
                return;
            }

            byte[] bytes = Base64.getDecoder().decode(attachment.contentBytes);
            log.debug("Uploading {} bytes to EmailAttachment {} field 'Content' as '{}' ({})",
                    bytes.length, newRecordId, attachment.name, attachment.contentType);

            DataHandler dh = new DataHandler(new ByteArrayDataSource(bytes, attachment.contentType));
            Content content = new Content();
            content.setContent(dh);
            content.setRecordId(newRecordId);
            content.setFileName(attachment.name);
            content.setFieldName("Content");

            tws.upload(content);

            Association association = new Association();

            association.setAssociatedRecordId(newRecordId);
            association.setRecordId(recordId);
            association.setAssociationName("Email Attachment");
            association.setReverseAssociationName("Email Attachment");

            tws.associateRecords(new Association[]{association});
            log.debug("Associated EmailAttachment {} with EmailMessage {}", newRecordId, recordId);

        } catch (Exception e) {
            log.error("Failed to create EmailAttachment record for: " + attachment.name, e);
        }

    }

    private void populateFieldsFromGraphMessage(GraphMessage msg, IntegrationSection section) {
        List<IntegrationField> fields = new ArrayList<>();

        fields.add(buildField(MESSAGE_ID_FIELD, msg.internetMessageId));
        fields.add(buildField("Subject", msg.subject));
        fields.add(buildField("Body", msg.body != null ? msg.body.content : null));
        fields.add(buildField("SentDate", formatDate(msg.sentDateTime)));
        fields.add(buildField("ReceivedDate", formatDate(msg.receivedDateTime)));
        section.setFields(fields.toArray(new IntegrationField[0]));
    }

    private void populateFieldsFromGraphAttachment(GraphEmailAttachment attachment, IntegrationSection section) {
        List<IntegrationField> fields = new ArrayList<>();

        fields.add(buildField("FileName", attachment.name));
        section.setFields(fields.toArray(new IntegrationField[0]));
    }

    private void populateFieldsFromGraphAddress(GraphPerson recipient, IntegrationSection section) {
        List<IntegrationField> fields = new ArrayList<>();

        fields.add(buildField("PersonalName", recipient.emailAddress.name));
        fields.add(buildField("Address", recipient.emailAddress.address));
        section.setFields(fields.toArray(new IntegrationField[0]));
    }

    private IntegrationField buildField(String name, String value) {
        IntegrationField f = new IntegrationField();
        f.setName(name);
        f.setValue(value != null ? value : "");
        return f;
    }

    private String formatDate(Object dateValue) {
        if (dateValue == null) {
            return "";
        }
        try {
            Date parsed;
            if (dateValue instanceof Date) {
                parsed = (Date) dateValue;
            } else {
                parsed = DatatypeFactory.newInstance()
                        .newXMLGregorianCalendar(String.valueOf(dateValue))
                        .toGregorianCalendar()
                        .getTime();
            }
            long millis = parsed.getTime();
            return String.valueOf(millis);
        } catch (Exception e) {
            log.warn("Failed to format date value: " + dateValue, e);
            return "";
        }
    }
}
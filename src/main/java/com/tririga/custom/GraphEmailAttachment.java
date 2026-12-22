package com.tririga.custom;

import com.google.gson.annotations.SerializedName;
import com.tririga.ws.dto.content.Content;

public class GraphEmailAttachment {
    // e.g. #microsoft.graph.fileAttachment, #microsoft.graph.itemAttachment
    @SerializedName("@odata.type")
    public String odataType;
    public String id;
    public String name;
    public String contentType;
    public long size;
    public String contentBytes;

}
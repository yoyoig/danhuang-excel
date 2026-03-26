package com.yoyoig.danhuang.export.vo;

import lombok.Data;

import java.util.List;

/**
 * <p>
 * 导出参数
 * </p>
 *
 * @author mingke.yan@qq.com 2024-11-15
 */
@Data
public class ExportParam {

    public static final String REQUEST_TYPE_COLUMN = "COLUMN";
    public static final String REQUEST_TYPE_EXPORT = "EXPORT";

    /**
     * 导出字段名称
     */
    private List<String> fieldNames;
    /**
     * 请求类型 COLUMN/EXPORT
     */
    private String requestType;


}

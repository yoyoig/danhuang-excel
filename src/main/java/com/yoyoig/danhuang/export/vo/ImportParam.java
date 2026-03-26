package com.yoyoig.danhuang.export.vo;

import lombok.Data;

import java.util.List;

/**
 * <p>
 * 导入参数
 * </p>
 *
 * @author mingke.yan@qq.com 2024-11-15
 */
@Data
public class ImportParam<T> {

    /**
     * 执行导入
     */
    public static final String REQUEST_TYPE_IMPORT = "IMPORT";
    /**
     * 导出导入模板
     */
    public static final String REQUEST_TYPE_IMPORT_TEMPLATE = "IMPORT_TEMPLATE";
    /**
     * 导出导入模板-带数据
     */
    public static final String REQUEST_TYPE_IMPORT_DATA_TEMPLATE = "IMPORT_DATA_TEMPLATE";

    /**
     * 请求类型 IMPORT/IMPORT_TEMPLATE
     */
    private String requestType;

    private List<T> importData;


}

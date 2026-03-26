package com.yoyoig.danhuang.export.vo;

import lombok.Data;

/**
 * <p>
 * 导出字段
 * </p>
 *
 * @author mingke.yan@qq.com 2024-11-15
 */
@Data
public class ExportField {

    private String fieldName;
    private String title;
    private int order;
    private String dateformat;
    private String vsCode;
    private boolean mergeFlag; 

}

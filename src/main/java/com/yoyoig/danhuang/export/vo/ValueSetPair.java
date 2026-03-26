package com.yoyoig.danhuang.export.vo;

import lombok.Data;

/**
 * <p>
 * 值集键值对
 * </p>
 *
 * @author mingke.yan@qq.com 2024-11-15
 */
@Data
public class ValueSetPair {

    public ValueSetPair() {
    }

    public ValueSetPair(String key, String value, String vsCode) {
        this.key = key;
        this.value = value;
        this.vsCode = vsCode;
    }

    private String key;
    private String value;
    private String vsCode;

}

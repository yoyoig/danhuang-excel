package com.yoyoig.danhuang.export.vo;

import lombok.Data;

/**
 * <p>
 * description
 * </p>
 *
 * @author mingke.yan@qq.com 2024-11-15
 */
@Data
public class ValueSetCellPosition {

    public ValueSetCellPosition() {
    }

    public ValueSetCellPosition(Integer valueColumNum, Integer meaningColumNum, Integer size) {
        this.valueColumNum = valueColumNum;
        this.meaningColumNum = meaningColumNum;
        this.size = size;
    }

    private Integer valueColumNum;
    private Integer meaningColumNum;
    private Integer size;

}

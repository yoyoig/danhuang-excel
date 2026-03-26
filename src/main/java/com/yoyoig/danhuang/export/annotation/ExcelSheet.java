package com.yoyoig.danhuang.export.annotation;

import java.lang.annotation.*;

/**
 * <p>
 * excel导出页
 * </p>
 *
 * @author mingke.yan@qq.com 2024-11-15
 */
@Target({ElementType.TYPE})
@Retention(RetentionPolicy.RUNTIME)
@Documented
public @interface ExcelSheet {

    /**
     * sheet标题
     *
     * @return string
     */
    String title() default "";

    /**
     * 头列表高度，默认为excel默认单行高度
     * 
     * @return 高度
     */
    short headerHeight() default 0;

    /**
     * 头颜色 默认为浅灰色
     * 
     * @return headerColor
     */
    String headerColor() default "";

    /**
     * 用于导入场景
     * <p>
     * 唯一字段表
     *
     * @return array
     */
    String[] uniqueFields() default {};
}

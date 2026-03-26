package com.yoyoig.danhuang.export.annotation;

import java.lang.annotation.*;

/**
 * <p>
 * Excel公式注解，用于在导出的Excel中添加计算公式
 * </p>
 *
 * @author mingke.yan@qq.com 2025-11-28
 */
@Target({ElementType.FIELD})
@Retention(RetentionPolicy.RUNTIME)
@Documented
public @interface ExcelFormula {

    /**
     * 公式表达式，例如 "=lastTimePrice*discountFactor"
     * @return 公式字符串
     */
    String value() default "";

}

package com.yoyoig.danhuang.export.annotation;

import java.lang.annotation.*;

/**
 * <p>
 * excel导入
 * </p>
 *
 * @author mingke.yan@qq.com 2024-11-15
 */
@Target({ElementType.METHOD})
@Retention(RetentionPolicy.RUNTIME)
@Documented
public @interface ExcelImport {

    /**
     * 导入类
     *
     * @return clazz
     */
    Class<?> value() default Object.class;

    /**
     * 最大导入数量
     *
     * @return maxQuantity
     */
    int maxQuantity() default 1000;

}

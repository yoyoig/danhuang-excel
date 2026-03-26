package com.yoyoig.danhuang.export.annotation;

import java.lang.annotation.*;

/**
 * <p>
 * excel导出
 * </p>
 *
 * @author mingke.yan@qq.com 2024-11-15
 */
@Target({ElementType.METHOD})
@Retention(RetentionPolicy.RUNTIME)
@Documented
public @interface ExcelExport {

    /**
     * 导出类
     *
     * @return clazz
     */
    Class<?> value() default Object.class;

    int pageSize() default 5000;

}

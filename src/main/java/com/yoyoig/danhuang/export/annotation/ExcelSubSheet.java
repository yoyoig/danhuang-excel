package com.yoyoig.danhuang.export.annotation;

import java.lang.annotation.*;

/**
 * <p>
 * 子sheet注解
 * </p>
 *
 * @author mingke.yan@qq.com 2024-12-18
 */
@Target({ElementType.FIELD})
@Retention(RetentionPolicy.RUNTIME)
@Documented
public @interface ExcelSubSheet {

    /**
     * 子sheet实体类
     *
     * @return clazz
     */
    Class<?> value() default Object.class;

}

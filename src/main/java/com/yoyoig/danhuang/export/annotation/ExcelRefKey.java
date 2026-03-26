package com.yoyoig.danhuang.export.annotation;

import java.lang.annotation.*;

/**
 * <p>
 * 子sheet关联父sheet键值字段
 * </p>
 *
 * @author mingke.yan@qq.com 2024-12-18
 */
@Target({ElementType.FIELD})
@Retention(RetentionPolicy.RUNTIME)
@Documented
public @interface ExcelRefKey {

}

package com.yoyoig.danhuang.export.annotation;


import org.apache.poi.ss.usermodel.DataValidationConstraint;

import java.lang.annotation.*;

/**
 * <p>
 * 导入数据校验注解； 当前只支持数字类型校验
 * </p>
 *
 * @author mingke.yan@qq.com 2024-11-15
 */
@Target({ElementType.FIELD})
@Retention(RetentionPolicy.RUNTIME)
@Documented
public @interface ExcelValidation {


    String minValue() default "";
    
    String maxValue() default "";

    String errorMsg() default "";

    /**
     * 比较类型
     * 
     * @return DataValidationConstraint.OperatorType
     */
    int operatorType() default DataValidationConstraint.OperatorType.BETWEEN;



}

// ai-generated-code:30,author: Cursor
package com.yoyoig.danhuang.export.annotation;

import java.lang.annotation.*;

/**
 * <p>
 * Excel公式验证注解，用于在导出的Excel模板中添加基于公式的数据验证
 * </p>
 *
 * @author mingke.yan@qq.com
 */
@Target({ElementType.FIELD})
@Retention(RetentionPolicy.RUNTIME)
@Documented
public @interface ExcelFunctionValidation {

    /**
     * 验证公式，支持以下三种方式引用单元格：
     * 
     * 1. 使用 ${currentCell} 占位符（推荐）：明确引用当前字段所在的单元格
     *    例如：=AND(ISNUMBER(${currentCell}), ${currentCell}>0, ${currentCell}<=1, MOD(${currentCell}*10000, 1)=0)
     * 
     * 2. 使用当前字段名：直接使用当前字段的字段名，会被替换为当前单元格引用
     *    例如：如果字段名为 discountRate，公式 =AND(ISNUMBER(discountRate), discountRate>0)
     * 
     * 3. 使用单元格引用（如 A1）：如果没有使用占位符或字段名，公式中的单元格引用会被自动替换为当前列的引用
     *    例如：=AND(ISNUMBER(A1), A1>0) 会被替换为 =AND(ISNUMBER(C2), C2>0)（假设字段在第3列）
     * 
     * 注意：Excel会自动将相对引用应用到每一行进行验证
     * 
     * @return 公式字符串
     */
    String formula() default "";

    /**
     * 验证失败时的错误提示信息
     * 支持占位符 ${tittle} 表示字段标题
     * 
     * @return 错误提示信息
     */
    String errorMsg() default "数据验证失败";

}


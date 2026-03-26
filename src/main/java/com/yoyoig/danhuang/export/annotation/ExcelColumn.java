package com.yoyoig.danhuang.export.annotation;


import org.apache.poi.ss.usermodel.HorizontalAlignment;

import java.lang.annotation.*;

/**
 * <p>
 * 导出字段注解
 * </p>
 *
 * @author mingke.yan@qq.com 2024-11-15
 */
@Target({ElementType.FIELD})
@Retention(RetentionPolicy.RUNTIME)
@Documented
public @interface ExcelColumn {

    /**
     * 字段标题
     *
     * @return string
     */
    String title() default "";

    /**
     * 字段顺序
     *
     * @return int
     */
    int order() default 1;

    /**
     * 日期格式
     *
     * @return dateformat
     */
    String dateformat() default "";

    /**
     * 用于导入场景
     * <p>
     * 值集编码
     */
    String vsCode() default "";

    /**
     * 用于导入场景
     * <p>
     * 当前值集的父级值集
     *
     * @return parent vsCode
     */
    String parentVsCode() default "";

    /**
     * 值集含义字段，当导入需要导入值集含义字段时，进行指定。
     * 含义字段无需再另外添加 ExcelColumn 注解
     *
     * @return meaning field
     */
    String vsMeaning() default "";

    /**
     * 用于导入场景
     * <p>
     * 是否必输
     *
     * @return return
     */
    boolean requireFlag() default false;

    /**
     * 忽略校验卡控必填。场景:配合requireFlag使仅导出excel标红星，导入时不强校验必填
     *
     */
    boolean ignoreRequireValidate() default false;

    /**
     * 表头字体标红
     * @return
     */
    boolean fontRed() default false;
    /**
     * 用于导入场景
     * <p>
     * 值集来源
     */
    String vsCodeSource() default "default";

    /**
     * 合并行相同的数据
     *
     * @return boolean
     */
    boolean mergeFlag() default false;

    /**
     * 锁定字段 （锁定字段不可编辑）
     *
     * @return boolean
     */
    boolean lockFlag() default false;

    /**
     * 条件锁定的字段 （锁定字段不可编辑）
     *
     * @return boolean
     */
    String lockConditionField() default "";

    /**
     * 锁定条件值, 多个用 , 隔开 
     * @return list
     */
    String lockConditionValues() default "";

    /**
     * 列宽度,长度为中文字符的长度。默认最小长度未5
     * 
     * @return width
     */
    int width() default 0;

    /**
     * 是否为百分数
     * 
     * @return boolean
     */
    boolean percentFlag() default false;

    /**
     * 指定冻结列
     * 
     * @return boolean
     */
    boolean fixedFlag() default false;

    /**
     * 自动换行
     * 
     * @return autoWrap
     */
    boolean autoWrap() default false;

    /**
     * 水平对齐方式
     * 
     * @return alignment
     */
    HorizontalAlignment horizAlignment() default HorizontalAlignment.CENTER;

    /**
     * 字典编码
     */
    String dictCode() default "";

    /**
     * 字典名称
     * @return
     */
    String dictText() default "";
    /**
     * 字典值
     * @return
     */
    String dictValue() default "";

    /**
     * 字典卡控字段
     * @return
     */
    String dictFiled() default "";

    /**
     * bigDecimal类型，导入时空值，是否默认为0。
     * 
     * @return boolean
     */
    boolean decimalZeroDefault() default true;
}

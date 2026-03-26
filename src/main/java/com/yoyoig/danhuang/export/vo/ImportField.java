package com.yoyoig.danhuang.export.vo;

import com.yoyoig.danhuang.export.annotation.*;
import lombok.Data;
import org.apache.poi.ss.usermodel.HorizontalAlignment;

import java.lang.reflect.Field;


/**
 * <p>
 * 导出字段
 * </p>
 *
 * @author mingke.yan@qq.com 2024-11-15
 */
@Data
public class ImportField {

    public ImportField() {
    }

    public ImportField(Field field) {
        ExcelColumn annotation = field.getAnnotation(ExcelColumn.class);
        ExcelValidation validation = field.getAnnotation(ExcelValidation.class);
        ExcelComment comment = field.getAnnotation(ExcelComment.class);
        ExcelFormula formula = field.getAnnotation(ExcelFormula.class);
        ExcelFunctionValidation functionValidation = field.getAnnotation(ExcelFunctionValidation.class);
        if (annotation != null) {
            this.fieldName = field.getName();
            this.tittle = annotation.title();
            this.order = annotation.order();
            this.vsCode = annotation.vsCode();
            this.vsCodeSource = annotation.vsCodeSource();
            this.requireFlag = annotation.requireFlag();
            this.ignoreRequireValidate = annotation.ignoreRequireValidate();
            this.fontRed = annotation.fontRed();
            this.vsMeaning = annotation.vsMeaning();
            this.parentVsCode = annotation.parentVsCode();
            this.lockFlag = annotation.lockFlag();
            this.lockConditionField = annotation.lockConditionField();
            this.lockConditionValues = annotation.lockConditionValues();
            this.dateformat = annotation.dateformat();
            this.width = annotation.width();
            this.percentFlag = annotation.percentFlag();
            this.fixedFlag = annotation.fixedFlag();
            this.autoWrap = annotation.autoWrap();
            this.horizAlignment = annotation.horizAlignment();
            this.dictCode = annotation.dictCode();
            this.dictValue = annotation.dictValue();
            this.dictText = annotation.dictText();
            this.dictFiled = annotation.dictFiled();
            this.decimalZeroDefault = annotation.decimalZeroDefault();
            if (validation != null) {
                this.validation = validation;
            }            
            if (comment != null) {
                this.comment = comment;
            }
            if (formula != null) {
                this.formula = formula.value();
            }
            if (functionValidation != null) {
                this.functionValidation = functionValidation;
            }
        }
    }
    
    

    private String fieldName;
    private String tittle;
    private String vsCode;
    private String vsMeaning;
    private String vsCodeSource;
    private String parentVsCode;
    private int order;
    private boolean requireFlag;
    private boolean ignoreRequireValidate;
    private boolean fontRed;
    private boolean lockFlag;
    private String lockConditionField;
    private String lockConditionValues;
    private String dateformat;
    private boolean percentFlag;
    private int width;
    private HorizontalAlignment horizAlignment;
    private boolean autoWrap;
    private boolean fixedFlag;
    private ExcelValidation validation;
    private ExcelComment comment;
    private ExcelFunctionValidation functionValidation;
    private String dictCode;
    private String dictText;
    private String dictValue;
    private String dictFiled;
    private boolean decimalZeroDefault;
    private String formula;

    /**
     * excel 序号
     */
    private Integer sequence;
    /**
     * 值集时，对应值集值字段的位置
     */
    private Integer vsValueIndex;

    public String getRawTittle() {
        return tittle;
    }

    public String getTittle() {
        if (requireFlag) {
            return tittle + " *";
        }
        return tittle;
    }
}

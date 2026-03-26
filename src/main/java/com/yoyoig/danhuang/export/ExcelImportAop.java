package com.yoyoig.danhuang.export;

import cn.hutool.core.bean.BeanUtil;
import cn.hutool.core.bean.copier.CopyOptions;
import cn.hutool.core.date.DateUtil;
import cn.hutool.core.io.IoUtil;
import cn.hutool.core.util.ReflectUtil;
import cn.hutool.poi.excel.ExcelReader;
import cn.hutool.poi.excel.ExcelUtil;
import cn.hutool.poi.excel.ExcelWriter;
import cn.hutool.poi.excel.StyleSet;
import cn.hutool.poi.excel.cell.CellUtil;
import cn.hutool.poi.excel.style.StyleUtil;
import com.yoyoig.danhuang.export.annotation.*;
import com.yoyoig.danhuang.export.exception.ExcelException;
import com.yoyoig.danhuang.export.service.IDictService;
import com.yoyoig.danhuang.export.vo.*;
import lombok.extern.slf4j.Slf4j;
import org.apache.commons.lang3.StringUtils;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddressList;
import org.apache.poi.xssf.usermodel.*;
import org.aspectj.lang.ProceedingJoinPoint;
import org.aspectj.lang.annotation.Around;
import org.aspectj.lang.annotation.Aspect;
import org.springframework.core.annotation.Order;
import org.springframework.stereotype.Component;
import org.springframework.web.multipart.MultipartFile;

import javax.annotation.Resource;
import javax.servlet.ServletOutputStream;
import javax.servlet.http.HttpServletResponse;
import javax.validation.ConstraintViolation;
import javax.validation.Validation;
import javax.validation.Validator;
import java.awt.Color;
import java.lang.reflect.Field;
import java.math.BigDecimal;
import java.net.URLEncoder;
import java.util.List;
import java.util.*;
import java.util.function.Function;
import java.util.stream.Collectors;
import java.util.stream.IntStream;

@Aspect
@Component
@Order(12)
@Slf4j
public class ExcelImportAop {

    final static String[] COL_NAMES = {"A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P", "Q", "R", "S", "T", "U", "V", "W", "X", "Y", "Z", "AA", "AB", "AC", "AD", "AE", "AF", "AG", "AH", "AI", "AJ", "AK", "AL", "AM", "AN", "AO", "AP", "AQ", "AR", "AS", "AT", "AU", "AV", "AW", "AX", "AY", "AZ"};

    /**
     * 值集页名称
     */
    final static String VS_SHEET_NAME = "valueSet";
    /**
     * VLOOKUP(meaning值的位置 ，查找范围，返回值的列索引，精确OR模糊查找)
     */
    final static String LOOKUP_TEMPLATE = "IFERROR(VLOOKUP($%s$%s,%s,2, 0),\"\")";
    /**
     * $值索引$1:$含义索引$值集长度"
     */
    final static String LOOKUP_RANGE_TEMPLATE = VS_SHEET_NAME + "!$%s$1:$%s$%s";
    /**
     * 子级字段联动
     * INDIRECT(父级值的位置)
     */
    final static String SUB_VS_EFFECT = "INDIRECT($%s$%s)";
    /**
     * 函数联动生效开始行
     */
    final static int BEGIN_ROW = 2;
    /**
     * 函数联动生效结束行
     */
    final static int MAX_ROW = 1000;
    @Resource
    private IDictService dictService;
    @Resource
    private Validator validator;

    public ExcelImportAop() {
        validator = Validation.buildDefaultValidatorFactory().getValidator();
    }

    @Around("@annotation(excelImport)")
    public Object excelExport(ProceedingJoinPoint joinPoint, ExcelImport excelImport) throws Throwable {
        HttpServletResponse response = null;
        ImportParam importParam = null;
        Object[] args = joinPoint.getArgs();

        for (Object arg : args) {
            if (arg instanceof HttpServletResponse) {
                response = (HttpServletResponse) arg;
            }
            if (arg instanceof ImportParam) {
                importParam = (ImportParam) arg;
            }
        }
        if (response == null || importParam == null) {
            throw new ExcelException("导入接口必须使用HttpServletResponse和ImportParam参数");
        }
        Class<?> clazz = excelImport.value();
        List<ImportField> importFields = this.getImportField(clazz);
        Map<Field,Class<?>> subClazzList = this.getSubSheetClazz(clazz);
        if (!StringUtils.equalsAny(importParam.getRequestType(), ImportParam.REQUEST_TYPE_IMPORT_TEMPLATE, 
                ImportParam.REQUEST_TYPE_IMPORT,
                ImportParam.REQUEST_TYPE_IMPORT_DATA_TEMPLATE)) {
            throw new ExcelException("导入接口,请输入正确的导入请求类型【requestType error】!");
        }
        //===============================================================================
        //  导出时查询选择导出字段
        //===============================================================================
        if (ImportParam.REQUEST_TYPE_IMPORT_TEMPLATE.equals(importParam.getRequestType())
                || ImportParam.REQUEST_TYPE_IMPORT_DATA_TEMPLATE.equals(importParam.getRequestType())) {

            ExcelWriter writer = ExcelUtil.getWriter(true);
            Workbook workbook = writer.getWorkbook();

            Sheet mainSheet = workbook.getSheetAt(0);

            // 获取sheet页数据
            ExcelSheet excelSheet = excelImport.value().getAnnotation(ExcelSheet.class);
            workbook.setSheetName(0, excelSheet.title());
            
            // 初始化调入sheet页，包括头、字典渲染、函数联动等
            this.initSheetImport(importFields, excelSheet, workbook, mainSheet, writer);
            
            // 子sheet页逻辑
            for (Map.Entry<Field, Class<?>> entry : subClazzList.entrySet()) {
                ExcelSheet subExcelSheet = entry.getValue().getAnnotation(ExcelSheet.class);
                Sheet subSheet = workbook.createSheet(subExcelSheet.title());
                List<ImportField> subImportFields = this.getImportField(entry.getValue());
                writer.setSheet(subSheet);
                this.initSheetImport(subImportFields, subExcelSheet, workbook, subSheet, writer);
            }
            // mainSheet还原
            writer.setSheet(mainSheet);

            if (ImportParam.REQUEST_TYPE_IMPORT_DATA_TEMPLATE.equals(importParam.getRequestType())) {
                // 执行查询，并写入数据
                Object result = joinPoint.proceed(args);

                // 查询数据
                // TODO 改造成通用模式
                List<Object> list;
//                if (result instanceof Result) {
//                    result = ((Result)result).getResult();
//                }
//                if (result instanceof Page<?>) {
//                    Page<?> page = (Page<?>) result;
//                    list = (List<Object>) page.getRecords();
//                } else {
                    list = (List<Object>) result;
//                }
                
                this.initTemplateBizData(list, importFields, workbook, mainSheet, writer);
                
                this.initExcelValidation(mainSheet, importFields);
                
                // 导出带数据的，需要锁定sheet
                mainSheet.protectSheet("p@ssw0rd1srm23");

                // 子sheet页赋值逻辑
                for (Map.Entry<Field, Class<?>> entry : subClazzList.entrySet()) {
                    // 子sheet页赋值
                    List<Object> subList = new ArrayList<>();
                    for (Object obj : list) {
                        Object subDataList = ReflectUtil.getFieldValue(obj, entry.getKey());
                        if (subDataList != null) {
                            subList.addAll((List<Object>)subDataList);
                        }
                    }
                    // 给子sheet页赋值。
                    ExcelSheet subExcelSheet = entry.getValue().getAnnotation(ExcelSheet.class);
                    Sheet subSheet = workbook.getSheet(subExcelSheet.title());
                    List<ImportField> subImportFields = this.getImportField(entry.getValue());
                    writer.setSheet(subSheet);
                    this.initTemplateBizData(subList, subImportFields, workbook, subSheet, writer);
                    this.initExcelValidation(subSheet, subImportFields);
                }
            }


            ///===============================================================================
            //  excel导出
            //===============================================================================
            response.setContentType("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;charset=utf-8");
            // 文件名
            response.setHeader("Content-Disposition", String.format("attachment;filename=%s.xlsx", URLEncoder.encode(excelSheet.title(), "UTF-8")));

            ServletOutputStream out = response.getOutputStream();
            writer.flush(out, true);
            writer.close();
            IoUtil.close(out);
            return null;
        }
        //===============================================================================
        //  执行导入
        //===============================================================================
        if (ImportParam.REQUEST_TYPE_IMPORT.equals(importParam.getRequestType())) {
            int maxQuantity = excelImport.maxQuantity();
            // 校验是否有文件
            MultipartFile multipartFile = this.getMultipartFile(args);
            ExcelReader reader = ExcelUtil.getReader(multipartFile.getInputStream());
            List<Map<String, Object>> data = reader.readAll();
            if (data.size() > maxQuantity) {
                throw new ExcelException(String.format("每次最多上传%s行，请分批上传数据", maxQuantity));
            }
            List<Object> bizData = this.validData(clazz, data, importFields);
            // 多sheet页，取值。多sheet页之间为父子关系。目前支持2级父子sheet页
            for (Map.Entry<Field, Class<?>> entry : subClazzList.entrySet()) {
                Class<?> subClazz = entry.getValue();
                Field subField = entry.getKey();
                ExcelSheet annotation = subClazz.getAnnotation(ExcelSheet.class);
                if (annotation == null) {
                    continue;
                }
                List<ImportField> subImportFields = this.getImportField(subClazz);
                List<String> refFields = this.getRefField(subClazz);
                ExcelReader subReader = ExcelUtil.getReader(multipartFile.getInputStream(), annotation.title());
                List<Map<String, Object>> subData = subReader.readAll();
                List<Object> subBizData = this.validData(subClazz, subData, subImportFields);
                
                // 父子关系赋值, 需要在子对象关联字段上，添加ExcelRefKey注解，字段名称需要和父类一致。
                for (Object bizDatum : bizData) {
                    List<Object> refSubData = subBizData.stream().filter(e -> StringUtils.equals(this.getKeyValue(e, refFields), this.getKeyValue(bizDatum, refFields))).collect(Collectors.toList());
                    ReflectUtil.setFieldValue(bizDatum, subField, refSubData);
                }
            }
            importParam.setImportData(bizData);
        }
        return joinPoint.proceed(args);
    }

    private void initExcelValidation(Sheet sheet, List<ImportField> importFields) {
        DataValidationHelper dvHelper = sheet.getDataValidationHelper();
        for (ImportField importField : importFields) {
            // 处理数字类型验证
            ExcelValidation excelValidation = importField.getValidation();
            if (importField.getValidation() != null) {
                CellRangeAddressList addressList = new CellRangeAddressList(2, sheet.getLastRowNum(), importField.getSequence(), importField.getSequence());

                DataValidationConstraint constraint = dvHelper.createNumericConstraint(
                        DataValidationConstraint.ValidationType.DECIMAL,
                        excelValidation.operatorType(),
                        excelValidation.minValue(),
                        excelValidation.maxValue());
                DataValidation validation = dvHelper.createValidation(constraint, addressList);
                validation.setShowErrorBox(true);
                String errorMsg = excelValidation.errorMsg().replace("${tittle}", importField.getRawTittle());
                validation.createErrorBox("数据错误", errorMsg);
                sheet.addValidationData(validation);
            }
            
            // 处理公式验证
            ExcelFunctionValidation functionValidation = importField.getFunctionValidation();
            if (functionValidation != null && StringUtils.isNotBlank(functionValidation.formula())) {
                String formula = functionValidation.formula();
                // 替换公式中的字段名为实际的Excel列引用
                // 公式中使用相对引用，例如 A2 表示当前行的A列
                // 按字段名长度从长到短排序，避免短字段名被长字段名包含的问题
                List<ImportField> sortedFields = new ArrayList<>(importFields);
                sortedFields.sort((f1, f2) -> Integer.compare(f2.getFieldName().length(), f1.getFieldName().length()));
                for (ImportField field : sortedFields) {
                    String fieldName = field.getFieldName();
                    String colName = COL_NAMES[field.getSequence()];
                    // 将字段名替换为列引用，使用相对引用（如 A2）
                    // 注意：公式验证中，Excel会自动将相对引用应用到每一行
                    formula = formula.replace(fieldName, colName + "3");
                }
                
                // 确保公式以 '=' 开头
                if (!formula.startsWith("=")) {
                    formula = "=" + formula;
                }
                
                CellRangeAddressList addressList = new CellRangeAddressList(BEGIN_ROW, MAX_ROW, importField.getSequence(), importField.getSequence());
                DataValidationConstraint constraint;
                // 使用 XSSFDataValidationConstraint 创建公式验证约束
                // 0x07 表示 CUSTOM 类型，用于自定义公式验证
                if (sheet instanceof XSSFSheet) {
                    constraint = new XSSFDataValidationConstraint(0x07, formula);
                    XSSFDataValidationHelper xssfDvHelper = new XSSFDataValidationHelper((XSSFSheet) sheet);
                    DataValidation validation = xssfDvHelper.createValidation(constraint, addressList);
                    validation.setShowErrorBox(true);
                    String errorMsg = functionValidation.errorMsg().replace("${tittle}", importField.getRawTittle());
                    validation.createErrorBox("数据错误", errorMsg);
                    sheet.addValidationData(validation);
                } else {
                    // 对于非 XSSFSheet，使用通用方法
                    constraint = dvHelper.createCustomConstraint(formula);
                    DataValidation validation = dvHelper.createValidation(constraint, addressList);
                    validation.setShowErrorBox(true);
                    String errorMsg = functionValidation.errorMsg().replace("${tittle}", importField.getRawTittle());
                    validation.createErrorBox("数据错误", errorMsg);
                    sheet.addValidationData(validation);
                }
            }
        }
    }

    /**
     * 初始化调入sheet页，包括头、字典渲染、函数联动等
     *
     * @param importFields importFields
     * @param excelSheet excelSheet
     * @param workbook workbook
     * @param mainSheet mainSheet
     * @param writer writer
     */
    private void initSheetImport(List<ImportField> importFields, ExcelSheet excelSheet, Workbook workbook, Sheet mainSheet, ExcelWriter writer) {
        // 排序
        importFields.sort(Comparator.comparing(ImportField::getOrder));

        // 列自适应长度
        this.autoColumnWidth(importFields, writer);
        
        //  获取值集信息 以及生产标头
        Map<String, List<DictDTO>> columValueSetMap = new HashMap<>(8);
        List<ImportField> valueSetFields = this.generateMainSheetHeader(excelSheet, workbook, mainSheet, importFields, columValueSetMap);

        // 创建名称管理器 TODO，父子sheet会导致父子字典联动失败
        this.generateNameManager(workbook, valueSetFields, columValueSetMap);

        //  创建值集页
        Map<String, ValueSetCellPosition> positionMap = this.generateValueSetSheet(workbook, mainSheet.getSheetName(),  columValueSetMap);

        //  绑定值集下拉
        this.bindValueSetMeaningCol(mainSheet, valueSetFields, positionMap);

        //  绑定值集联动
        this.bindValueSetValueCol(mainSheet, valueSetFields, positionMap);

 
    }

    /**
     * 给模板进行业务数据渲染
     *
     * @param list         业务数据
     * @param importFields importFields
     * @param workbook     workbook
     * @param sheet        sheet
     * @param writer       writer
     */
    private void initTemplateBizData(List<Object> list, List<ImportField> importFields, Workbook workbook, Sheet sheet, ExcelWriter writer) {
        // ai-generated-code:38,author: Cursor
        List<ImportField> dictFields = importFields.stream().filter(e -> StringUtils.isNotBlank(e.getVsCode())).collect(Collectors.toList());
        // 冻结，指定列
        OptionalInt index = IntStream.range(0, importFields.size())
                .filter(i -> importFields.get(i).isFixedFlag())
                .findFirst();
        if (index.isPresent()) {
            sheet.createFreezePane(index.getAsInt() + 1, 0);
        }
        // 查询字典 & 赋值
        Map<String, Map<String, String>> columValueDictSetMap = new HashMap<>();
        for (ImportField dictField : dictFields) {
            columValueDictSetMap.put(dictField.getFieldName(), dictService.queryDictMap(dictField.getVsCode()));
        }
        
        // 预先创建并缓存样式，避免在循环中重复创建导致样式数量超限
        Map<Integer, CellStyle> lockCellStyleMap = new HashMap<>();
        Map<Integer, CellStyle> editableCellStyleMap = new HashMap<>();
        for (int j = 0; j < importFields.size(); j++) {
            ImportField importField = importFields.get(j);
            
            // 创建锁定样式
            CellStyle lockCellStyle = StyleUtil.createDefaultCellStyle(workbook);
            lockCellStyle.setLocked(true);
            lockCellStyle.setFillForegroundColor(IndexedColors.GREY_25_PERCENT.getIndex());
            lockCellStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);
            lockCellStyle.setWrapText(importField.isAutoWrap());
            lockCellStyle.setAlignment(importField.getHorizAlignment());
            
            // 创建可编辑样式
            CellStyle editableCellStyle = StyleUtil.createDefaultCellStyle(workbook);
            editableCellStyle.setLocked(false);
            editableCellStyle.setFillPattern(FillPatternType.NO_FILL);
            editableCellStyle.setWrapText(importField.isAutoWrap());
            editableCellStyle.setAlignment(importField.getHorizAlignment());
            
            // 处理百分比格式
            if (importField.isPercentFlag()) {
                short percentFormatIndex = workbook.createDataFormat().getFormat("0.00%");
                lockCellStyle.setDataFormat(percentFormatIndex);
                editableCellStyle.setDataFormat(percentFormatIndex);
            }
            
            lockCellStyleMap.put(j, lockCellStyle);
            editableCellStyleMap.put(j, editableCellStyle);
        }
        
        // 便利数据，进行数据赋值 row 维度
        for (int i = 0; i < list.size(); i++) {
            Object rowData = list.get(i);
            // 字典赋值
            for (ImportField dictField : dictFields) {
                Map<String, String> dictMap = columValueDictSetMap.get(dictField.getFieldName());
                Object fieldValue = ReflectUtil.getFieldValue(rowData, dictField.getFieldName());
                if (fieldValue != null) {
                    ReflectUtil.setFieldValue(rowData, dictField.getFieldName(), dictMap.get(fieldValue.toString()));
                }
            }
    
            writer.getOrCreateRow(i + BEGIN_ROW);
            // column 维度
            for(int j = 0; j < importFields.size(); j++) {
                ImportField importField = importFields.get(j);
                Cell cell = writer.getOrCreateCell(j, i + BEGIN_ROW);
                
                // 从缓存中获取样式
                CellStyle lockCellStyle = lockCellStyleMap.get(j);
                CellStyle editableCellStyle = editableCellStyleMap.get(j);
    
                if (importField.isLockFlag()) {
                    if (StringUtils.isNotBlank(importField.getLockConditionField())
                            && StringUtils.isNotBlank(importField.getLockConditionValues()) ) {
                        // 符合条件锁定，其他条件解锁
                        Object conditionFieldValue = ReflectUtil.getFieldValue(rowData, importField.getLockConditionField());
                        List<String> values = Arrays.asList(importField.getLockConditionValues().split(","));
                        if (values.contains(String.valueOf(conditionFieldValue))) {
                            cell.setCellStyle(lockCellStyle);
                        } else {
                            cell.setCellStyle(editableCellStyle);
                        }
                    } else {
                        // 条件锁定
                        cell.setCellStyle(lockCellStyle);
                    }
                } else {
                    // 条件解锁
                    if (StringUtils.isNotBlank(importField.getLockConditionField())
                            && StringUtils.isNotBlank(importField.getLockConditionValues()) ) {
                        // 符合条件解锁，其他条件锁定
                        Object conditionFieldValue = ReflectUtil.getFieldValue(rowData, importField.getLockConditionField());
                        List<String> values = Arrays.asList(importField.getLockConditionValues().split(","));
                        if (values.contains(String.valueOf(conditionFieldValue))) {
                            cell.setCellStyle(editableCellStyle);
                        } else {
                            cell.setCellStyle(lockCellStyle);
                        }
                    } else {
                        cell.setCellStyle(editableCellStyle);
                    }
                }
                
                // 处理公式字段 - 如果存在公式则设置公式，但仍允许设置值作为备选
                if (StringUtils.isNotBlank(importField.getFormula())) {
                    String formula = importField.getFormula();
                    // 替换公式中的字段名为实际的Excel列引用
                    for (ImportField field : importFields) {
                        String fieldName = field.getFieldName();
                        String cellReference = "$" + COL_NAMES[field.getSequence()] + (i + BEGIN_ROW + 1);
                        formula = formula.replace(fieldName, cellReference);
                    }
                    cell.setCellFormula(formula.substring(1)); // 移除开头的 '=' 符号
                }

                // 设置单元格的值（即使设置了公式也设置值，作为默认值或备选）
                Object fieldValue = ReflectUtil.getFieldValue(rowData, importField.getFieldName());
                if (fieldValue != null) {
                    if (StringUtils.isNotBlank(importField.getDateformat()) && fieldValue instanceof Date) {
                        cell.setCellValue(DateUtil.format((Date) fieldValue, importField.getDateformat()));
                    } else if (fieldValue instanceof BigDecimal) {
                        cell.setCellValue(((BigDecimal) fieldValue).doubleValue());
                    } else {
                        cell.setCellValue(String.valueOf(fieldValue));
                    }
                }
            }
        }
    }
    
    private Map<Field,Class<?>> getSubSheetClazz(Class<?> clazz) {
        Field[] fields = ReflectUtil.getFields(clazz);
        Map<Field,Class<?>> subClazzMap = new HashMap<>();
        for (Field field : fields) {
            ExcelSubSheet annotation = field.getAnnotation(ExcelSubSheet.class);
            if (annotation != null) {
                subClazzMap.put(field, annotation.value());
            }
        }
        return subClazzMap;
    }

    private void generateNameManager(Workbook workbook, List<ImportField> valueSetFields, Map<String, List<DictDTO>> columValueSetMap) {
        // 可能的父字典字典map，若多个，则取第一个
        Map<String, ImportField> parentImportFieldMap = valueSetFields.stream().collect(Collectors.toMap(ImportField::getVsCode, Function.identity(), (e1, e2) -> e1));
        List<ImportField> subValueSetFields = valueSetFields.stream().filter(e -> StringUtils.isNotBlank(e.getParentVsCode())).collect(Collectors.toList());
        for (int i = 0; i < subValueSetFields.size(); i++) {
            ImportField valueSetField = subValueSetFields.get(i);
            int numberOfSheets = workbook.getNumberOfSheets();
            Sheet sheet = workbook.createSheet();
            /*设置工作簿名称*/
            workbook.setSheetName(numberOfSheets, "vsName" + i);
            /*设置工作簿隐藏*/
            workbook.setSheetHidden(numberOfSheets, true);
            ImportField parentImportField = parentImportFieldMap.get(valueSetField.getParentVsCode());
            List<DictDTO> parentDictDTOs = columValueSetMap.get(parentImportField.getFieldName());
            List<DictDTO> subDictDTOs = columValueSetMap.get(valueSetField.getFieldName());
            // 子值集map, 将desc6 作为父字典的值。
            Map<String, List<DictDTO>> subDictDTOMap = subDictDTOs.stream().collect(Collectors.groupingBy(DictDTO::getParentValue));
            for (int j = 0; j < parentDictDTOs.size(); j++) {
                DictDTO DictDTO = parentDictDTOs.get(j);
                Row row = sheet.createRow(j);
                List<DictDTO> DictDTOs = subDictDTOMap.get(DictDTO.getValue());
                for (int k = 0; k < DictDTOs.size(); k++) {
                    DictDTO subValue = DictDTOs.get(k);
                    Cell cell = row.createCell(k);
                    if (DictDTOs.size() == 1) {
                        cell.setCellValue(subValue.getValue() + ".");
                        subValue.setValue(subValue.getValue() + ".");
                    } else {
                        cell.setCellValue(subValue.getValue());
                    }
                }
                Name name = createName(workbook, DictDTO.getText());
                name.setRefersToFormula(String.format("%s!$%s$%s:$%s$%s","vsName" + i, "A", j + 1, COL_NAMES[DictDTOs.size() - 1], j + 1));
            }
        }
    }

    private Name createName(Workbook workbook, String nameName) {
        Name name = workbook.getName(nameName);
        if (name != null) {
            name =  createName(workbook, nameName + ".");
        } else {
            name = workbook.createName();
            name.setNameName(nameName);
        }
        return name;
    }

    /**
     * 校验并生产biz数据
     *
     * @param data         data
     * @param importFields importFields
     * @return list
     */
    private List<Object> validData(Class<?> clazz, List<Map<String, Object>> data, List<ImportField> importFields) throws NoSuchFieldException, IllegalAccessException {
        if (data.size() <= 1) {
            return new ArrayList<>();
        }
        List<ImportField> dictFields = importFields.stream().filter(e -> StringUtils.isNotBlank(e.getVsCode())).collect(Collectors.toList());
        // 查询字典 & 赋值
        Map<String, Map<String, String>> columValueDictSetMap = new HashMap<>();
        for (ImportField dictField : dictFields) {
            columValueDictSetMap.put(dictField.getFieldName(), dictService.queryDictMap(dictField.getVsCode()));
        }
        
        List<Object> result = new ArrayList<>();
        Map<String, ImportField> importFieldMap = importFields.stream().collect(Collectors.toMap(ImportField::getFieldName, e -> e));
        // 跳过第一行标题
        for (int i = 1; i < data.size(); i++) {
            Map<String, Object> dataMap = data.get(i);
            for (Map.Entry<String, Object> entry : dataMap.entrySet()) {
                ImportField importField = importFieldMap.get(entry.getKey());
                if (importField != null) {
                    // 导入decimal类型，默认不为0处理
                    if (!importField.isDecimalZeroDefault()) {
                        // 值为空，则设置为null
                        if (entry.getValue() != null && StringUtils.isBlank(String.valueOf(entry.getValue()))) {
                            dataMap.put(entry.getKey(), null);
                        }
                    }
                    //忽略校验卡控必填,场景:配合requireFlag使仅导出excel标红星，导入时不强校验必填
                    if(importField.isIgnoreRequireValidate()){
                        importField.setRequireFlag(false);
                    }
                    if (entry.getValue() == null || StringUtils.isBlank(String.valueOf(entry.getValue()))) {
                        this.initDictValue(importField, dataMap, columValueDictSetMap);
                    }
                    // 是否为必输
                    if (importField.isRequireFlag() && (entry.getValue() == null || StringUtils.isBlank(String.valueOf(entry.getValue())))) {
                        boolean dictResult = this.initDictValue(importField, dataMap, columValueDictSetMap);
                        // 字典值反查失败
                        if (!dictResult) {
                            throw new ExcelException(String.format("excel第【%s】行数据中，字段【%s】值必输!", i  + 2, importField.getRawTittle()));
                        }
                    }
                }
            }
            Object resultData = BeanUtil.mapToBean(dataMap, clazz, true, CopyOptions.create());
            Set<ConstraintViolation<Object>> violations = validator.validate(resultData);
            if (!violations.isEmpty()) {
                StringBuilder errorMsg = new StringBuilder();
                for (ConstraintViolation<Object> violation : violations) {
                    if (errorMsg.indexOf(violation.getMessage()) == -1) {
                        errorMsg.append(violation.getMessage()).append(";");
                    }
                }
                throw new ExcelException(String.format("excel第【%s】行数据中，校验失败: 【%s】", i  + 2, errorMsg));
            }
            result.add(resultData);
        }
        return result;
    }

    private MultipartFile getMultipartFile(Object[] args) {
        MultipartFile file = null;
        for (Object arg : args) {
            if (arg instanceof MultipartFile) {
                file = (MultipartFile) arg;
            }
        }
        if (file == null) {
            throw new ExcelException("导入请上传excel文件!");
        }
        return file;
    }

    /**
     * 生产主页的头字段，并返回值集字段列表 以及收集 字段对应值集的map信息
     *
     * @param workbook         workbook
     * @param mainSheet        mainSheet
     * @param importFields     导入字段
     * @param columValueSetMap 值集信息map 收集字段对应的值集信息
     * @return 导入的值集字段
     */
    private List<ImportField> generateMainSheetHeader(ExcelSheet excelSheet, Workbook workbook, Sheet mainSheet, List<ImportField> importFields, Map<String, List<DictDTO>> columValueSetMap) {
        StyleSet headerStyleSet = new StyleSet(workbook);
        CellStyle headerRowStyle = headerStyleSet.getHeadCellStyle();
        if (StringUtils.isNotBlank(excelSheet.headerColor())) {
            // 创建自定义颜色 
            XSSFColor customColor = new XSSFColor(Color.decode(excelSheet.headerColor()), null);
            // 创建单元格样式并设置背景色
            XSSFCellStyle cellStyle = (XSSFCellStyle) headerRowStyle;
            cellStyle.setFillForegroundColor(customColor);
        } else {
            headerRowStyle.setFillForegroundColor(IndexedColors.GREY_25_PERCENT.getIndex());
        }
        headerRowStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        headerRowStyle.setWrapText(true);
        Row hiddenHeaderRow = mainSheet.createRow(0);
        hiddenHeaderRow.setZeroHeight(true);

        Row headerRow = mainSheet.createRow(1);
        headerRow.setRowStyle(headerRowStyle);
        if (excelSheet.headerHeight() > 0) {
            headerRow.setHeight(excelSheet.headerHeight());
        } else {
            headerRow.setHeight((short) 300);
        }

        mainSheet.getFirstRowNum();

        List<ImportField> valueSetFields = new ArrayList<>();

        Font requirefont = workbook.createFont();
        requirefont.setColor(Font.COLOR_RED);

        // 创建加粗字体
        Font headerFont = workbook.createFont();
        headerFont.setFontName("微软雅黑");
        headerFont.setBold(true);

        Font headerColorFont = workbook.createFont();
        headerColorFont.setFontName("微软雅黑");
        headerColorFont.setBold(true);
        headerColorFont.setColor(Font.COLOR_RED);

        for (int i = 0; i < importFields.size(); i++) {
            ImportField importField = importFields.get(i);
            Cell hiddenCell = hiddenHeaderRow.createCell(i);
            Cell headerCell = headerRow.createCell(i);

            RichTextString richText = new XSSFRichTextString(importField.getTittle());
            if(importField.isFontRed()){
                // 将整个文本设置为加粗标红
                richText.applyFont(0, importField.getTittle().length(), headerColorFont);
            }else{
                // 将整个文本设置为加粗
                richText.applyFont(0, importField.getTittle().length(), headerFont);
            }
            if (importField.isRequireFlag()) {
                richText.applyFont(importField.getTittle().length() - 1, importField.getTittle().length(), requirefont);
            }
            
            headerCell.setCellValue(richText);
            headerCell.setCellStyle(headerRowStyle);
            if (importField.getComment() != null) {
                CellUtil.setComment(headerCell, importField.getComment().value(),"", null);
            }
            importField.setSequence(i);
            if (StringUtils.isNotBlank(importField.getVsCode())) {
                // 若为值集，则见到的实际是meaning列，value列隐藏
                if (StringUtils.isNotEmpty(importField.getVsMeaning())) {
                    // meaning 字段在导入时，取用
                    hiddenCell.setCellValue(importField.getVsMeaning());
                } else {
                    // meaning 字段在导入时，废弃
                    hiddenCell.setCellValue(importField.getFieldName() + "$meaning");
                }
                columValueSetMap.put(importField.getFieldName(), dictService.queryDictList(importField.getVsCode()));
                if (columValueSetMap.get(importField.getFieldName()).isEmpty()) {
                    throw new ExcelException(String.format("生成导入模板时，获取值集【%s, %s】失败；请稍后重试.", importField.getVsCode(), importField.getVsCodeSource()));
                }
                valueSetFields.add(importField);
            } else {
                hiddenCell.setCellValue(importField.getFieldName());
            }
        }

        //===============================================================================
        //  生生成 值集字段的真实值
        //===============================================================================
        int valueSetCellIndex = importFields.size();
        for (int i = 0; i < valueSetFields.size(); i++) {
            ImportField importField = valueSetFields.get(i);
            importField.setVsValueIndex(valueSetCellIndex + i);
            Cell hiddenCell = hiddenHeaderRow.createCell(valueSetCellIndex + i);
            Cell headerCell = headerRow.createCell(valueSetCellIndex + i);
            hiddenCell.setCellValue(importField.getFieldName());
            headerCell.setCellValue(importField.getTittle() + "$value");
            headerCell.setCellStyle(headerRowStyle);
        }
        return valueSetFields;
    }

    /**
     * 生产值集excel页，并返回值集字段对应值集的excel坐标信息
     *
     * @param workbook         workbook
     * @param columValueSetMap columValueSetMap
     * @return map
     */
    private Map<String, ValueSetCellPosition> generateValueSetSheet(Workbook workbook, String sheetName, Map<String, List<DictDTO>> columValueSetMap) {
        int numberOfSheets = workbook.getNumberOfSheets();
        Sheet valueSetSheet = workbook.createSheet();
        /*设置工作簿名称*/
        workbook.setSheetName(numberOfSheets, sheetName + VS_SHEET_NAME);
        /*设置工作簿隐藏*/
        workbook.setSheetHidden(numberOfSheets, true);
        /* 值集列表 */

        List<List<ValueSetPair>> valuePairs = new ArrayList<>();
        for (Map.Entry<String, List<DictDTO>> entry : columValueSetMap.entrySet()) {
            List<ValueSetPair> pairs = new ArrayList<>();
            List<DictDTO> vsList = entry.getValue();
            for (DictDTO DictDTO : vsList) {
                pairs.add(new ValueSetPair(DictDTO.getValue(), DictDTO.getText(), entry.getKey()));
            }
            valuePairs.add(pairs);
        }

        // 值集值最多数量
        int maxValueSetSize = valuePairs.stream()
                .max(Comparator.comparingInt(List::size))
                .orElse(Collections.emptyList()).size();

        Map<String, ValueSetCellPosition> positionMap = new HashMap<>();
        for (int i = 0; i < maxValueSetSize; i++) {
            Row row = valueSetSheet.getRow(i);
            if (row == null) {
                row = valueSetSheet.createRow(i);
            }
            for (int j = 0; j < valuePairs.size(); j++) {
                List<ValueSetPair> pairs = valuePairs.get(j);
                if (i < pairs.size()) {
                    ValueSetPair valueSetPair = pairs.get(i);
                    int valueIndex = j * 2 + 1;
                    int meaningIndex = j * 2;
                    ValueSetCellPosition valueSetCellPosition = positionMap.get(valueSetPair.getVsCode());
                    if (valueSetCellPosition == null) {
                        positionMap.put(valueSetPair.getVsCode(), new ValueSetCellPosition(valueIndex, meaningIndex, pairs.size()));
                    }
                    Cell valueCell = row.createCell(valueIndex);
                    Cell meaninCell = row.createCell(meaningIndex);
                    valueCell.setCellValue(valueSetPair.getKey());
                    meaninCell.setCellValue(valueSetPair.getValue());
                }
            }
        }
        return positionMap;
    }

    /**
     * 值集含义列绑定下拉框
     *
     * @param mainSheet      mainSheet
     * @param valueSetFields valueSetFields
     * @param positionMap    positionMap
     */
    private void bindValueSetMeaningCol(Sheet mainSheet, List<ImportField> valueSetFields, Map<String, ValueSetCellPosition> positionMap) {
        Map<String, ImportField> vsCodeFieldMap = valueSetFields.stream().collect(Collectors.toMap(ImportField::getVsCode, Function.identity(), (e1,e2) -> e1));
        for (ImportField valueSetField : valueSetFields) {
            DataValidationHelper validationHelper = new XSSFDataValidationHelper((XSSFSheet) mainSheet);
            if (StringUtils.isNotEmpty(valueSetField.getParentVsCode())) {
                // 创建名称管理器， 需要知道父级的位置
                Integer parentIndex = vsCodeFieldMap.get(valueSetField.getParentVsCode()).getSequence();
                // 设置值
                for (int i = BEGIN_ROW; i < MAX_ROW; i++) {
                    String lookup = String.format(SUB_VS_EFFECT, COL_NAMES[parentIndex], i + 1);
                    XSSFDataValidationConstraint constraint = new XSSFDataValidationConstraint(0x03, lookup);
                    CellRangeAddressList addressList = new CellRangeAddressList(i, i, valueSetField.getSequence(), valueSetField.getSequence());
                    DataValidation dataValidation = validationHelper.createValidation(constraint, addressList);
                    mainSheet.addValidationData(dataValidation);
                }
            } else {
                ValueSetCellPosition valueSetCellPosition = positionMap.get(valueSetField.getFieldName());
                String colName = COL_NAMES[valueSetCellPosition.getMeaningColumNum()];
                String listFormula = String.format(mainSheet.getSheetName() + LOOKUP_RANGE_TEMPLATE, colName, colName, valueSetCellPosition.getSize());
                log.debug(">>>>>>>>>>. colum : {}, listFormula : {}", valueSetField.getSequence(), listFormula);
                // 定义列表和列表取值范围
                XSSFDataValidationConstraint constraint = new XSSFDataValidationConstraint(0x03, listFormula);
                // 设置生效cell地址
                CellRangeAddressList addressList = new CellRangeAddressList(BEGIN_ROW, MAX_ROW, valueSetField.getSequence(), valueSetField.getSequence());
                // 指定cell地址 绑定 列表
                DataValidation dataValidation = validationHelper.createValidation(constraint, addressList);
                mainSheet.addValidationData(dataValidation);
            }
        }
    }

    /**
     * 绑定值集联动
     *
     * @param mainSheet      mainSheet
     * @param valueSetFields valueSetFields
     * @param positionMap    positionMap
     */
    private void bindValueSetValueCol(Sheet mainSheet, List<ImportField> valueSetFields, Map<String, ValueSetCellPosition> positionMap) {
        for (ImportField valueSetField : valueSetFields) {
            ValueSetCellPosition valueSetCellPosition = positionMap.get(valueSetField.getFieldName());
            String lookupRange = String.format(mainSheet.getSheetName() + LOOKUP_RANGE_TEMPLATE, COL_NAMES[valueSetCellPosition.getMeaningColumNum()], COL_NAMES[valueSetCellPosition.getValueColumNum()], valueSetCellPosition.getSize());

            for (int i = BEGIN_ROW; i < MAX_ROW; i++) {
                Row row = mainSheet.getRow(i);
                if (row == null) {
                    row = mainSheet.createRow(i);
                }
                String lookup = String.format(LOOKUP_TEMPLATE, COL_NAMES[valueSetField.getSequence()], i + 1, lookupRange);
                Cell cell = row.createCell(valueSetField.getVsValueIndex());
                cell.setCellFormula(lookup);
            }
            mainSheet.setColumnHidden(valueSetField.getVsValueIndex(), true);
        }
    }


    private List<ImportField> getImportField(Class<?> clazz) {
        Field[] fields = ReflectUtil.getFields(clazz);
        List<ImportField> importFields = new ArrayList<>();
        for (Field field : fields) {
            ExcelColumn annotation = field.getAnnotation(ExcelColumn.class);
            if (annotation != null) {
                importFields.add(new ImportField(field));
            }
        }
        importFields.sort(Comparator.comparing(ImportField::getOrder));
        return importFields;
    }

    /**
     * 获取类中，关联父级的字段列表
     * 
     * @param clazz clazz
     * @return list
     */
    private List<String> getRefField(Class<?> clazz) {
        Field[] fields = ReflectUtil.getFields(clazz);
        List<String> refKeyFieldNames = new ArrayList<>();
        for (Field field : fields) {
            ExcelRefKey annotation = field.getAnnotation(ExcelRefKey.class);
            if (annotation != null) {
                refKeyFieldNames.add(field.getName());
            }
        }
        return refKeyFieldNames;
    }
    
    private String getKeyValue(Object obj, List<String> refKeyFieldNames) {
        String key = "";
        for (String refKeyFieldName : refKeyFieldNames) {
            key = key + ReflectUtil.getFieldValue(obj, refKeyFieldName) + "#";
        }
        return key;
    }
    
    private void autoColumnWidth(List<ImportField> importFields, ExcelWriter writer) {
        // 列自适应长度
        for (int i = 0; i < importFields.size(); i++) {
            ImportField importField = importFields.get(i);
            if (importField.getWidth() > 0) {
                writer.setColumnWidth(i, importField.getWidth() * 2);
                continue;
            }

            String tittle = importField.getTittle();
            int length = tittle.length();
            if (tittle.contains("\n")) {
                String[] split = tittle.split("\n");
                List<Integer> widthList = new ArrayList<>();
                for (String s : split) {
                    int rawLength = s.length();
                    // 清除特殊字符
                    s = s.replaceAll("[()*/\\s]", "");
                    int withoutSpecLength = s.length();
                    int diffLength = rawLength - withoutSpecLength;
                    // 特殊字符，两个算作一个中文字符长度
                    int addLength = diffLength / 2;
                    widthList.add(s.length() + addLength);
                }
                length = widthList.stream().max(Integer::compare).get();
                // 去除换行符
                importField.setTittle(tittle.replace("\n", "").replace("*", ""));
                // 必输，长度+1，防止必输符号不显示
                if (importField.isRequireFlag()) {
                    length += 1;
                }
            }
            // 设置最小列宽度
            if (length < 5) {
                length = 5;
            }
            writer.setColumnWidth(i, length * 2);
        }
    }

    /**
     * 当字典字典，值为空，含义值不为空，时，进行字典反查设置字典值
     *
     * @param importField          importField
     * @param dataMap              dataMap
     * @param columValueDictSetMap columValueDictSetMap
     * @return boolean
     */
    private boolean initDictValue(ImportField importField, Map<String,Object> dataMap, Map<String, Map<String, String>> columValueDictSetMap) {
        boolean result = false;
        // 如果是字典，进行进一步补救
        if (StringUtils.isNotBlank(importField.getVsCode())) {
            // 字典含义字典值
            Object dictMeaning = dataMap.get(importField.getFieldName() + "$meaning");
            Map<String, String> dictMap = columValueDictSetMap.get(importField.getFieldName());
            // 含义字典不空
            if (dictMeaning != null && StringUtils.isNotBlank(String.valueOf(dictMeaning)) && dictMap != null) {
                // 字典反查值
                for (Map.Entry<String, String> dictEntry : dictMap.entrySet()) {
                    if (StringUtils.equals(String.valueOf(dictMeaning), dictEntry.getValue())) {
                        // 设置值
                        dataMap.put(importField.getFieldName(), dictEntry.getKey());
                        result = true;
                    }
                }
            }
        }
        return result;
    }

}

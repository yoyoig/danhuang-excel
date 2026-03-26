package com.yoyoig.danhuang.export;

import cn.hutool.core.io.IoUtil;
import cn.hutool.core.util.ReflectUtil;
import cn.hutool.json.JSONUtil;
import cn.hutool.poi.excel.ExcelUtil;
import cn.hutool.poi.excel.ExcelWriter;
import cn.hutool.poi.excel.StyleSet;
import cn.hutool.poi.excel.style.StyleUtil;
import com.baomidou.mybatisplus.extension.plugins.pagination.Page;
import com.yoyoig.danhuang.export.annotation.ExcelColumn;
import com.yoyoig.danhuang.export.annotation.ExcelExport;
import com.yoyoig.danhuang.export.annotation.ExcelSheet;
import com.yoyoig.danhuang.export.service.IDictService;
import com.yoyoig.danhuang.export.vo.ExportField;
import com.yoyoig.danhuang.export.vo.ExportParam;
import lombok.extern.slf4j.Slf4j;
import org.apache.commons.lang3.StringUtils;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.DataFormat;
import org.apache.poi.ss.usermodel.Workbook;
import org.aspectj.lang.ProceedingJoinPoint;
import org.aspectj.lang.annotation.Around;
import org.aspectj.lang.annotation.Aspect;
import org.springframework.core.annotation.Order;
import org.springframework.http.HttpStatus;
import org.springframework.stereotype.Component;

import javax.annotation.Resource;
import javax.servlet.ServletOutputStream;
import javax.servlet.http.HttpServletResponse;
import java.io.IOException;
import java.lang.reflect.Field;
import java.net.URLEncoder;
import java.nio.charset.StandardCharsets;
import java.util.*;
import java.util.stream.Collectors;

/**
 * <p>
 * excel导出切面
 * </p>
 *
 * @author mingke.yan@qq.com 2024-11-15
 */
@Aspect
@Component
@Order(12)
@Slf4j
public class ExcelExportAop {

    private static final String DATE_FORMAT_DEFAULT = "yyyy-MM-dd hh:mm:ss";

    @Resource
    private IDictService dictService;

    @Around("@annotation(excelExport)")
    public Object excelExport(ProceedingJoinPoint joinPoint, ExcelExport excelExport) throws Throwable {
        ExportContext context = resolveArgs(joinPoint.getArgs());

        if (context.response == null || context.exportParam == null) {
            return joinPoint.proceed(joinPoint.getArgs());
        }

        String requestType = context.exportParam.getRequestType();

        if (ExportParam.REQUEST_TYPE_COLUMN.equals(requestType)) {
            handleColumnRequest(context.response, excelExport.value());
            return null;
        }

        if (ExportParam.REQUEST_TYPE_EXPORT.equals(requestType)) {
            handleExportRequest(joinPoint, context, excelExport);
            return null;
        }

        return joinPoint.proceed(joinPoint.getArgs());
    }

    /**
     * 解析方法参数
     */
    private ExportContext resolveArgs(Object[] args) {
        ExportContext context = new ExportContext();
        for (Object arg : args) {
            if (arg instanceof HttpServletResponse) {
                context.response = (HttpServletResponse) arg;
            } else if (arg instanceof ExportParam) {
                context.exportParam = (ExportParam) arg;
            } else if (arg instanceof Page) {
                context.pageRequest = (Page<?>) arg;
            }
        }
        return context;
    }

    /**
     * 处理字段查询请求
     */
    private void handleColumnRequest(HttpServletResponse response, Class<?> clazz) {
        List<ExportField> exportFields = getExportField(clazz);
        writeJson(response, exportFields);
    }

    /**
     * 处理导出请求
     */
    private void handleExportRequest(ProceedingJoinPoint joinPoint, ExportContext context,
                                      ExcelExport excelExport) throws Throwable {
        if (context.pageRequest != null) {
            context.pageRequest.setSize(excelExport.pageSize());
        }

        Class<?> exportClass = excelExport.value();
        List<ExportField> exportFields = getExportField(exportClass);
        ExcelSheet excelSheet = exportClass.getAnnotation(ExcelSheet.class);

        try (ExcelWriter writer = ExcelUtil.getWriter(true)) {
            configureWriter(writer, exportFields);
            configureDateFormat(writer);

            Object result = joinPoint.proceed(joinPoint.getArgs());
            @SuppressWarnings("unchecked")
            List<Object> dataList = (List<Object>) result;

            applyDictConversion(dataList, exportFields);
            writer.write(dataList, true);

            applyDateFormats(writer, exportFields);
            applyCellMerging(writer, dataList, exportFields);

            writer.autoSizeColumnAll();
            writeExcelResponse(context.response, writer, excelSheet.title());
        }
    }

    /**
     * 配置Writer别名
     */
    private void configureWriter(ExcelWriter writer, List<ExportField> exportFields) {
        writer.setOnlyAlias(true);
        for (ExportField field : exportFields) {
            writer.addHeaderAlias(field.getFieldName(), field.getTitle());
        }
    }

    /**
     * 配置默认日期格式
     */
    private void configureDateFormat(ExcelWriter writer) {
        StyleSet style = writer.getStyleSet();
        Workbook workbook = writer.getWorkbook();
        CellStyle cellStyleForDate = style.getCellStyleForDate();
        DataFormat format = workbook.createDataFormat();
        cellStyleForDate.setDataFormat(format.getFormat(DATE_FORMAT_DEFAULT));
    }

    /**
     * 应用字典值转换
     */
    private void applyDictConversion(List<Object> dataList, List<ExportField> exportFields) {
        List<ExportField> dictFields = exportFields.stream()
                .filter(e -> StringUtils.isNotBlank(e.getVsCode()))
                .collect(Collectors.toList());

        if (dictFields.isEmpty()) {
            return;
        }

        // 批量查询字典
        Map<String, Map<String, String>> dictMapByField = dictFields.stream()
                .collect(Collectors.toMap(
                        ExportField::getFieldName,
                        f -> dictService.queryDictMap(f.getVsCode()),
                        (existing, replacement) -> existing
                ));

        // 转换数据
        for (Object obj : dataList) {
            for (ExportField dictField : dictFields) {
                Map<String, String> dictMap = dictMapByField.get(dictField.getFieldName());
                Object fieldValue = ReflectUtil.getFieldValue(obj, dictField.getFieldName());
                if (fieldValue != null && dictMap != null) {
                    String convertedValue = dictMap.get(fieldValue.toString());
                    if (convertedValue != null) {
                        ReflectUtil.setFieldValue(obj, dictField.getFieldName(), convertedValue);
                    }
                }
            }
        }
    }

    /**
     * 应用自定义日期格式
     */
    private void applyDateFormats(ExcelWriter writer, List<ExportField> exportFields) {
        Workbook workbook = writer.getWorkbook();
        for (int i = 0; i < exportFields.size(); i++) {
            ExportField field = exportFields.get(i);
            if (StringUtils.isNotBlank(field.getDateformat())) {
                CellStyle dateStyle = StyleUtil.cloneCellStyle(workbook,
                        StyleUtil.createDefaultCellStyle(workbook));
                dateStyle.setDataFormat(workbook.createDataFormat().getFormat(field.getDateformat()));
                writer.setColumnStyleIfHasData(i, 1, dateStyle);
            }
        }
    }

    /**
     * 应用单元格合并
     */
    private void applyCellMerging(ExcelWriter writer, List<Object> dataList, List<ExportField> exportFields) {
        if (dataList.isEmpty()) {
            return;
        }

        List<ExportField> mergeFields = exportFields.stream()
                .filter(ExportField::isMergeFlag)
                .collect(Collectors.toList());

        Map<String, Integer> columnIndexMap = new HashMap<>();
        for (int i = 0; i < exportFields.size(); i++) {
            columnIndexMap.put(exportFields.get(i).getFieldName(), i);
        }

        for (ExportField mergeField : mergeFields) {
            Integer columnIndex = columnIndexMap.get(mergeField.getFieldName());
            if (columnIndex == null) {
                continue;
            }
            mergeColumn(writer, dataList, mergeField, columnIndex);
        }
    }

    /**
     * 合并指定列的相邻相同值单元格
     */
    private void mergeColumn(ExcelWriter writer, List<Object> dataList,
                              ExportField mergeField, int columnIndex) {
        int rowIndex = 1;
        int size = dataList.size();

        for (int i = 1; i < size; i++) {
            Object currentValue = ReflectUtil.getFieldValue(dataList.get(i), mergeField.getFieldName());
            Object previousValue = ReflectUtil.getFieldValue(dataList.get(i - 1), mergeField.getFieldName());

            if (!Objects.equals(currentValue, previousValue)) {
                if (rowIndex < i) {
                    writer.merge(rowIndex, i, columnIndex, columnIndex, previousValue, false);
                }
                rowIndex = i + 1;
            }
        }

        // 处理最后一段
        if (rowIndex < size) {
            Object lastValue = ReflectUtil.getFieldValue(dataList.get(size - 1), mergeField.getFieldName());
            writer.merge(rowIndex, size, columnIndex, columnIndex, lastValue, false);
        }
    }

    /**
     * 写入Excel响应
     */
    private void writeExcelResponse(HttpServletResponse response, ExcelWriter writer,
                                     String sheetTitle) throws IOException {
        response.setContentType("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;charset=utf-8");
        response.setHeader("Content-Disposition",
                String.format("attachment;filename=%s.xlsx", URLEncoder.encode(sheetTitle, StandardCharsets.UTF_8.name())));

        try (ServletOutputStream out = response.getOutputStream()) {
            writer.flush(out, true);
        }
    }

    /**
     * 写入JSON响应
     */
    private void writeJson(HttpServletResponse response, Object data) {
        response.setStatus(HttpStatus.OK.value());
        response.setContentType("application/json");
        response.setCharacterEncoding(StandardCharsets.UTF_8.displayName());

        try {
            response.getWriter().write(JSONUtil.toJsonStr(data));
        } catch (IOException e) {
            log.error("写入JSON响应失败", e);
        }
    }

    /**
     * 获取导出字段信息
     */
    private List<ExportField> getExportField(Class<?> clazz) {
        return Arrays.stream(ReflectUtil.getFields(clazz))
                .filter(field -> field.isAnnotationPresent(ExcelColumn.class))
                .map(this::createExportField)
                .sorted(Comparator.comparing(ExportField::getOrder))
                .collect(Collectors.toList());
    }

    /**
     * 创建ExportField对象
     */
    private ExportField createExportField(Field field) {
        ExcelColumn annotation = field.getAnnotation(ExcelColumn.class);
        ExportField exportField = new ExportField();
        exportField.setFieldName(field.getName());
        exportField.setTitle(annotation.title());
        exportField.setOrder(annotation.order());
        exportField.setDateformat(annotation.dateformat());
        exportField.setVsCode(annotation.vsCode());
        exportField.setMergeFlag(annotation.mergeFlag());
        return exportField;
    }

    /**
     * 导出上下文
     */
    private static class ExportContext {
        HttpServletResponse response;
        ExportParam exportParam;
        Page<?> pageRequest;
    }
}
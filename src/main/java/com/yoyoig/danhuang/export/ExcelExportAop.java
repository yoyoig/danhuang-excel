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

    @Resource
    private IDictService dictService;

    @Around("@annotation(excelExport)")
    public Object excelExport(ProceedingJoinPoint joinPoint, ExcelExport excelExport) throws Throwable {
        HttpServletResponse response = null;
        ExportParam exportParam = null;
        // 需要改造兼容多种Page类
        Page<?> pageRequest = null;
        Object[] args = joinPoint.getArgs();

        for (Object arg : args) {
            if (arg instanceof HttpServletResponse) {
                response = (HttpServletResponse) arg;
            }
            if (arg instanceof ExportParam) {
                exportParam = (ExportParam) arg;
            }
            if (arg instanceof Page) {
                pageRequest = (Page<?>) arg;
            }
        }
        if (response == null || exportParam == null) {
            return joinPoint.proceed(args);
        }
        
        //===============================================================================
        //  导出时查询选择导出字段
        //===============================================================================
        if (ExportParam.REQUEST_TYPE_COLUMN.equals(exportParam.getRequestType())) {
            Class<?> value = excelExport.value();
            List<ExportField> exportField = this.getExportField(value);
            // TODO 需要改造，兼容多种情况
            this.write(response, exportField);
            return null;
        }
        //===============================================================================
        //  执行导出
        //===============================================================================
        if (ExportParam.REQUEST_TYPE_EXPORT.equals(exportParam.getRequestType())) {
            
            if (pageRequest != null) {
                pageRequest.setSize(excelExport.pageSize());
            }

            ExcelWriter writer = ExcelUtil.getWriter(true);
            //===============================================================================
            //  默认情况下，excel表格全部日期格式为 yyyy-MM-dd hh:mm:ss
            //===============================================================================
            StyleSet style = writer.getStyleSet();
            Workbook workbook = writer.getWorkbook();
            CellStyle cellStyleForDate = style.getCellStyleForDate();
            DataFormat format = workbook.createDataFormat();
            cellStyleForDate.setDataFormat(format.getFormat("yyyy-MM-dd hh:mm:ss"));

            // 获取sheet页数据
            ExcelSheet excelSheet = excelExport.value().getAnnotation(ExcelSheet.class);
            // 获取需要导出的字段信息 & 默认导出全部字段
            List<String> fieldNames = this.getExportField(excelExport.value()).stream().map(ExportField::getFieldName).collect(Collectors.toList());
            List<ExportField> exportFields = this.getExportField(excelExport.value());
            Map<String, ExportField> map = exportFields.stream().collect(Collectors.toMap(ExportField::getFieldName, e -> e));
            List<ExportField> requestExportField = new ArrayList<>();
            for (String fieldName : fieldNames) {
                requestExportField.add(map.get(fieldName));
            }
            // 排序
            requestExportField.sort(Comparator.comparing(ExportField::getOrder));
            // 仅导出定义了别名的字段
            writer.setOnlyAlias(true);
            // 给字段标题
            for (ExportField field : requestExportField) {
                //自定义标题别名
                writer.addHeaderAlias(field.getFieldName(), field.getTitle());
            }

            Object result = joinPoint.proceed(args);

            // 查询字典 & 赋值
            // TODO 改造成通用场景
            List<Object> list;
//            if (result instanceof Result) {
//                result = ((Result)result).getResult();
//            }
//            if (result instanceof Page<?>) {
//                Page<?> page = (Page<?>) result;
//                list = (List<Object>) page.getRecords();
//            } else {
                list = (List<Object>) result;
//            }

            List<ExportField> dictFields = exportFields.stream().filter(e -> StringUtils.isNotBlank(e.getVsCode())).collect(Collectors.toList());
            // 查询字典 & 赋值
            if (!dictFields.isEmpty()) {
                Map<String, Map<String, String>> columValueSetMap = new HashMap<>();
                for (ExportField dictField : dictFields) {
                    columValueSetMap.put(dictField.getFieldName(), dictService.queryDictMap(dictField.getVsCode()));
                }
    
                for (Object o : list) {
                    for (ExportField dictField : dictFields) {
                        Map<String, String> dictMap = columValueSetMap.get(dictField.getFieldName());
                        Object fieldValue = ReflectUtil.getFieldValue(o, dictField.getFieldName());
                        if (fieldValue != null) {
                            ReflectUtil.setFieldValue(o, dictField.getFieldName(), dictMap.get(fieldValue.toString()));
                        }
                    }
                }
            }

            writer.write(list, true);
            
            // 设置日期格式
            for (int i = 0; i < requestExportField.size(); i++) {
                ExportField exportField = requestExportField.get(i);
                if (StringUtils.isNotBlank(exportField.getDateformat())) {
                    CellStyle cellStyle = StyleUtil.createDefaultCellStyle(workbook);
                    CellStyle dateStyle = StyleUtil.cloneCellStyle(workbook, cellStyle);
                    DataFormat cellDateformat = workbook.createDataFormat();
                    dateStyle.setDataFormat(cellDateformat.getFormat(exportField.getDateformat()));
                    writer.setColumnStyleIfHasData(i, 1, dateStyle);
                }
            }

            List<ExportField> mergeFields = exportFields.stream().filter(ExportField::isMergeFlag).collect(Collectors.toList());
            List<String> orderFieldNameList = requestExportField.stream().map(ExportField::getFieldName).collect(Collectors.toList());
            for (ExportField mergeField : mergeFields) {
                int columnIndex = orderFieldNameList.indexOf(mergeField.getFieldName());
                int rowIndex = 1;
                for (int i = 1; i < list.size(); i++) {
                    Object obj = list.get(i);
                    Object perObj = list.get(i - 1);
                    Object value = ReflectUtil.getFieldValue(obj, mergeField.getFieldName());
                    Object preValue = ReflectUtil.getFieldValue(perObj, mergeField.getFieldName());
                    if (!Objects.equals(value, preValue)) {
                        if (rowIndex != i) {
                            // 不相等时，合并前面相同的值
                            writer.merge(rowIndex, i , columnIndex, columnIndex, preValue, false);
                        }
                        rowIndex = i + 1;
                    }
                }
                Object value = ReflectUtil.getFieldValue(list.get(list.size() - 1), mergeField.getFieldName());
                if (rowIndex != list.size()) {
                    writer.merge(rowIndex, list.size(), columnIndex, columnIndex, value, false);
                }
            }
            
            writer.autoSizeColumnAll();

            // excel导出
            response.setContentType("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;charset=utf-8");
            // 文件名
            response.setHeader("Content-Disposition", String.format("attachment;filename=%s.xlsx", URLEncoder.encode(excelSheet.title(), "UTF-8")));

            ServletOutputStream out = response.getOutputStream();
            writer.flush(out, true);
            writer.close();
            IoUtil.close(out);
            return null;
        } else {
            // 正常查询返回响应
            return joinPoint.proceed(args);
        }
    }


    public void write(HttpServletResponse response, Object data) {
        response.setStatus(HttpStatus.OK.value());
        response.setContentType("application/json");
        response.setCharacterEncoding(StandardCharsets.UTF_8.displayName());

        try {
            response.getWriter().write(JSONUtil.toJsonStr(data));
        } catch (IOException exception) {
            log.error(exception.getMessage(), exception);
        }
    }

    private List<ExportField> getExportField(Class<?> clazz) {
        Field[] fields = ReflectUtil.getFields(clazz);
        List<ExportField> exportFields = new ArrayList<>();
        for (Field field : fields) {
            ExcelColumn annotation = field.getAnnotation(ExcelColumn.class);
            if (annotation != null) {
                ExportField exportField = new ExportField();
                exportField.setFieldName(field.getName());
                exportField.setTitle(annotation.title());
                exportField.setOrder(annotation.order());
                exportField.setDateformat(annotation.dateformat());
                exportField.setVsCode(annotation.vsCode());
                exportField.setMergeFlag(annotation.mergeFlag());
                exportFields.add(exportField);
            }
        }
        exportFields.sort(Comparator.comparing(ExportField::getOrder));
        return exportFields;
    }
}

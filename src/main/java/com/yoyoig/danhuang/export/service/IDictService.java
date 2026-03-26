package com.yoyoig.danhuang.export.service;

import com.yoyoig.danhuang.export.vo.DictDTO;

import java.util.List;
import java.util.Map;

/**
 * <p>
 * description
 * </p>
 *
 * @author mingke.yan@smooretech.com 2026-03-26
 */
public interface IDictService {
    
    List<DictDTO> queryDictList(String dictCode);
    
    Map<String, String> queryDictMap(String dictCode);
}

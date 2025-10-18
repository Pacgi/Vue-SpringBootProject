package com.example.laboratoryreservationsystem.service;

import com.example.laboratoryreservationsystem.dox.Lab;
import com.example.laboratoryreservationsystem.dox.LabManage;
import com.example.laboratoryreservationsystem.dto.LabDto;
import com.example.laboratoryreservationsystem.dto.LabReservation;
import com.example.laboratoryreservationsystem.repository.LMRepository;
import com.example.laboratoryreservationsystem.repository.LabRepository;
import com.example.laboratoryreservationsystem.repository.LabReservationRepository;
import lombok.RequiredArgsConstructor;
import lombok.extern.slf4j.Slf4j;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.data.domain.Page;
import org.springframework.data.domain.PageRequest;
import org.springframework.data.domain.Pageable;
import org.springframework.jdbc.core.JdbcTemplate;
import org.springframework.stereotype.Service;
import org.springframework.web.multipart.MultipartFile;

import java.io.InputStream;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

@Service
@Slf4j
@RequiredArgsConstructor
public class LabService {
    //  注入持久化组件
    private final LabRepository labRepository;
    private final LabReservationRepository labReservationRepository;
    private final LMRepository lmRepository;
    @Autowired
    private JdbcTemplate jdbcTemplate;

    //基于实验室id和预约周次，查询实验室的预约信息列表
    public List<LabReservation> getLabReservation(String labId, String week) {
        List<LabReservation> labReservations = labReservationRepository.findLabReservationByIdAndWeek(labId, week);
        return labReservations;
    }

    // 基于实验室id查询实验室具体信息
    public Lab getLabInfo(String labId) {
        return labRepository.findLabById(labId);
    }

    // 基于实验室id查询实验室管理员信息
    public LabManage getLabManager(String labId) {
        return lmRepository.findLMByLabId(labId);
    }

    //获取所有实验室的id和name
    public List<Lab> getAllLabs() {
        return labRepository.findAllLabIdAndName();

    }

    // 基于容量查询实验室
    public List<LabDto> getLabByCapacity(int capacity) {
        return labRepository.findLabByCapacity(capacity);
    }


    public void importExcel(MultipartFile file) throws Exception {
        try (InputStream is = file.getInputStream()) {
            Workbook workbook;

            if (file.getOriginalFilename().endsWith(".xls")) {
                workbook = new HSSFWorkbook(is);
            } else if (file.getOriginalFilename().endsWith(".xlsx")) {
                workbook = new XSSFWorkbook(is);
            } else {
                throw new IllegalArgumentException("不支持的文件格式，只支持 .xls/.xlsx");
            }

            Sheet sheet = workbook.getSheetAt(0);
            List<Object[]> batchArgs = new ArrayList<>();

            for (int i = 1; i <= sheet.getLastRowNum(); i++) {
                Row row = sheet.getRow(i);
                if (row == null) continue;

                String name = getCellValueAsString(row.getCell(0));
                String id = getCellValueAsString(row.getCell(1));
                String staffId = getCellValueAsString(row.getCell(2));
                int capacity = Integer.parseInt(getCellValueAsString(row.getCell(3)));
                String configuration = getCellValueAsString(row.getCell(4));
                String statusStr = getCellValueAsString(row.getCell(5));
                Lab.Status status = convertStatus(statusStr);

                batchArgs.add(new Object[]{
                        id, name, staffId, capacity, configuration, status.name()
                });
            }

            String sql = "INSERT INTO lab(id, name, staff_id, capacity, configuration, status) " +
                    "VALUES (?, ?, ?, ?, ?, ?) " +
                    "ON DUPLICATE KEY UPDATE " +
                    "name=VALUES(name), staff_id=VALUES(staff_id), capacity=VALUES(capacity), " +
                    "configuration=VALUES(configuration), status=VALUES(status)";

            jdbcTemplate.batchUpdate(sql, batchArgs);
        }
    }

    private String getCellValueAsString(Cell cell) {
        if (cell == null) return "";
        switch (cell.getCellType()) {
            case STRING:
                return cell.getStringCellValue().trim();
            case NUMERIC:
                if (DateUtil.isCellDateFormatted(cell)) {
                    return cell.getDateCellValue().toString();
                } else {
                    double d = cell.getNumericCellValue();
                    return d == (int) d ? String.valueOf((int)d) : String.valueOf(d);
                }
            case BOOLEAN:
                return String.valueOf(cell.getBooleanCellValue());
            case FORMULA:
                return cell.getCellFormula();
            case BLANK:
            default:
                return "";
        }
    }



    private Lab.Status convertStatus(String statusStr) {
        switch (statusStr) {
            case "可用":
                return Lab.Status.Available;
            case "不可用":
                return Lab.Status.NotAvailable;
            case "正在维护":
                return Lab.Status.Maintenance;
            default:
                throw new IllegalArgumentException("未知状态: " + statusStr);
        }
    }


    public Map<String, Object> getLabPage(
            String labId,
            String staffId,
            Integer capacity,
            String configuration,
            Lab.Status status,
            int page,
            int size
    ) {
        // 将空字符串或 null 转换为 null
        labId = (labId == null || labId.isEmpty()) ? null : labId;
        staffId = (staffId == null || staffId.isEmpty()) ? null : staffId;
        configuration = (configuration == null || configuration.isEmpty()) ? null : configuration;

        // 构建 SQL
        StringBuilder sql = new StringBuilder("SELECT * FROM Lab WHERE 1=1");
        StringBuilder countSql = new StringBuilder("SELECT COUNT(*) FROM Lab WHERE 1=1");
        List<Object> params = new ArrayList<>();

        if (labId != null) {
            sql.append(" AND id = ?");
            countSql.append(" AND id = ?");
            params.add(labId);
        }
        if (staffId != null) {
            sql.append(" AND staff_id = ?");
            countSql.append(" AND staff_id = ?");
            params.add(staffId);
        }
        if (capacity != null) {
            sql.append(" AND capacity = ?");
            countSql.append(" AND capacity = ?");
            params.add(capacity);
        }
        if (configuration != null) {
            sql.append(" AND configuration = ?");
            countSql.append(" AND configuration = ?");
            params.add(configuration);
        }
        if (status != null) {
            sql.append(" AND status = ?");
            countSql.append(" AND status = ?");
            params.add(status.name()); // 存储枚举名
        }

        // 分页
        int offset = page * size;
        sql.append(" LIMIT ? OFFSET ?");
        List<Object> queryParams = new ArrayList<>(params);
        queryParams.add(size);
        queryParams.add(offset);

        // 查询列表
        List<Lab> list = jdbcTemplate.query(
                sql.toString(),
                queryParams.toArray(),
                (rs, rowNum) -> Lab.builder()
                        .id(rs.getString("id"))
                        .name(rs.getString("name"))
                        .staffId(rs.getString("staff_id"))
                        .capacity(rs.getInt("capacity"))
                        .configuration(rs.getString("configuration"))
                        .status(Lab.Status.valueOf(rs.getString("status")))
                        .build()
        );

        // 查询总数
        Long total = jdbcTemplate.queryForObject(countSql.toString(), params.toArray(), Long.class);

        // 构建返回结果
        Map<String, Object> result = new HashMap<>();
        result.put("list", list);
        result.put("total", total);
        result.put("page", page);
        result.put("size", size);

        return result;
    }


    public List<Lab> findAllLab() {
        return labRepository.findAllLab();
    }

    // LabService.java
    public Map<String, Integer> getLabStatusCount() {
        String sql = "SELECT status, COUNT(*) as count FROM Lab GROUP BY status";
        List<Map<String, Object>> rows = jdbcTemplate.queryForList(sql);

        Map<String, Integer> result = new HashMap<>();
        for (Map<String, Object> row : rows) {
            String status = (String) row.get("status");
            Integer count = ((Number) row.get("count")).intValue();
            result.put(status, count);
        }

        // 保证三个状态都有值
        for (Lab.Status s : Lab.Status.values()) {
            result.putIfAbsent(s.name(), 0);
        }
        return result;
    }

}

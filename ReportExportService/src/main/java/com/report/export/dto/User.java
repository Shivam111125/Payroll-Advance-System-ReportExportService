package com.report.export.dto;

import lombok.Data;

@Data
public class User {

    private Long id;
    private String name;
    private String email;
    private Double advanceAmount;
}
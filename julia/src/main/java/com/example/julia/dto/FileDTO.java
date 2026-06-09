package com.example.julia.dto;

import jakarta.validation.constraints.NotBlank;
import lombok.Data;

@Data
public class FileDTO {
    

    @NotBlank
    private byte[] file;

    @NotBlank
    private String name;

    @NotBlank
    private String type;
    
    @NotBlank
    private String transformTo;


}
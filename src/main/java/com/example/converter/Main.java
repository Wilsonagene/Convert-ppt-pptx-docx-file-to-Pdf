package com.example.converter;

import static spark.Spark.*;

import org.apache.commons.fileupload.*;
import org.apache.commons.fileupload.servlet.ServletFileUpload;
import org.apache.commons.fileupload.disk.DiskFileItemFactory;

import java.io.*;
import java.nio.file.Files;
import java.util.List;

public class Main {
    public static void main(String[] args) throws Exception {
        // 1. Set the port
        port(4567);

        // 2. Configure static files. This automatically serves index.html
        //    from your resources folder at http://localhost:4567/ without needing a manual get("/") route.
        staticFiles.location("/static");

        // 3. Emergency Catch-All Logger (Prevents silent infinite loading on errors)
        exception(Exception.class, (exception, request, response) -> {
            System.err.println("SERVER ERROR TRACTION: ");
            exception.printStackTrace();
            response.status(500);
            response.body("Internal Server Error: " + exception.getMessage());
        });

        // 4. File Conversion Endpoint
        post("/convert", (req, res) -> {
            boolean isMultipart = ServletFileUpload.isMultipartContent(req.raw());
            if (!isMultipart) {
                res.status(400);
                return "Expected multipart request";
            }

            DiskFileItemFactory factory = new DiskFileItemFactory();
            ServletFileUpload upload = new ServletFileUpload(factory);
            List<FileItem> items = upload.parseRequest(req.raw());

            FileItem fileItem = null;
            for (FileItem item : items) {
                if (!item.isFormField() && "file".equals(item.getFieldName())) {
                    fileItem = item;
                    break;
                }
            }
            if (fileItem == null) {
                res.status(400);
                return "No file uploaded";
            }

            // Save uploaded file to temp directory
            File uploaded = Files.createTempFile("upload-", "-" + fileItem.getName()).toFile();
            try (InputStream in = fileItem.getInputStream(); FileOutputStream fos = new FileOutputStream(uploaded)) {
                in.transferTo(fos);
            }

            File pdf;
            try {
                pdf = Converter.convertToPdf(uploaded);
            } catch (Exception e) {
                e.printStackTrace();
                uploaded.delete();
                res.status(500);
                return "Conversion failed: " + e.getMessage();
            }

            // Stream back the completed PDF
            res.type("application/pdf");
            res.header("Content-Disposition", "attachment; filename=\"result.pdf\"");

            try (OutputStream out = res.raw().getOutputStream(); FileInputStream fis = new FileInputStream(pdf)) {
                fis.transferTo(out);
                out.flush();
            } finally {
                uploaded.delete();
                pdf.delete();
            }

            // FIX: Return null so Spark knows you manually handled and closed the stream output
            return null;
        });
    }
}
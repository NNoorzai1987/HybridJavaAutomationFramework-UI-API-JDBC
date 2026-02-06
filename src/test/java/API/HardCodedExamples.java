package API;

import io.restassured.RestAssured;
import io.restassured.response.Response;
import io.restassured.specification.RequestSpecification;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;
import org.junit.FixMethodOrder;
import org.junit.Test;
import org.junit.runners.MethodSorters;

import java.io.BufferedWriter;
import java.io.FileOutputStream;
import java.io.FileWriter;
import java.io.IOException;

import static io.restassured.RestAssured.given;
import static org.hamcrest.Matchers.equalTo;

@FixMethodOrder(MethodSorters.NAME_ASCENDING)
public class HardCodedExamples {

    String baseURI = RestAssured.baseURI = "http://hrm.syntaxtechs.net/syntaxapi/api";//the URI is not correct
    //CRUD operations we perform
    String token = "Bearer eyJ0eXAiOiJKV1QiLCJhbGciOiJIUzI1NiJ9.eyJpYXQiOjE3NTA5MDQwNTksImlzcyI6ImxvY2FsaG9zdCIsImV4cCI6MTc1MDk0NzI1OSwidXNlcklkIjoiNDM2NiJ9.2JAq5yRA8AlunIm8OMRAx2xuc_lYyKoQGmXOhOPQ3eQ";
    static String employee_id;

    @Test
    public void getCreatedEmployee() {
        // Prepare the request
        RequestSpecification preparedRequest = RestAssured.given()
                .header("Content-Type", "application/json")
                .header("Authorization", token)
                .queryParam("employee_id", employee_id);

        Response response = preparedRequest.when().get("/getOneEmployee.php");
        response.prettyPrint();
        response.then().assertThat().statusCode(200);

        // Save the payload to a Word document
        try {
            // Retrieve the payload data from the response
            String payload = response.getBody().asString();

            // Specify the file path
            String filePath = "response_payload.docx";

            // Create a new Word document
            XWPFDocument document = new XWPFDocument();
            XWPFParagraph paragraph = document.createParagraph();
            XWPFRun run = paragraph.createRun();
            run.setText(payload);

            // Save the document to a file
            FileOutputStream outputStream = new FileOutputStream(filePath);
            document.write(outputStream);
            outputStream.close();

            System.out.println("Payload saved successfully to " + filePath);
        } catch (IOException e) {
            e.printStackTrace();
        }}

    @Test
    public void acreateEmployee() {
        //prepare the request
        //POST
        RequestSpecification preparedRequest = given().header("Content-Type", "application/json")
                .header("Authorization", token).body("{\n" +
                        "  \"emp_firstname\": \"Mrio Jan\",\n" +
                        "  \"emp_lastname\": \"sterling\",\n" +
                        "  \"emp_middle_name\": \"Mastak\",\n" +
                        "  \"emp_gender\": \"M\",\n" +
                        "  \"emp_birthday\": \"2012-09-14\",\n" +
                        "  \"emp_status\": \"normal\",\n" +
                        "  \"emp_job_title\": \"QA Engineer\"\n" +
                        "}");

        //hitting the endpoint
        Response response = preparedRequest.when().post("/createEmployee.php");
        //printing the response in console
        response.prettyPrint();

        //assertions and validation
        //verifying the correct  status code of the request
        response.then().assertThat().statusCode(201);
        response.then().assertThat().body("Employee.emp_firstname", equalTo("Mrio Jan"));
        response.then().assertThat().body("Employee.emp_lastname", equalTo("sterling"));
        response.then().assertThat().body("Employee.emp_middle_name", equalTo("Mastak"));
        response.then().assertThat().body("Message", equalTo("Employee Created"));

        //verify the response headers
        response.then().assertThat().header("Server", "Apache/2.4.39 (Win64) PHP/7.2.18");

        //to get the employee id from the body
        employee_id = response.jsonPath().getString("Employee.employee_id");
        System.out.println(employee_id);

        // Save the payload to a file
        try {
            // Retrieve the payload data from the response
            String payload = response.getBody().asString();

            // Specify the file path
            String filePath = "response_payload_create_employee.txt";

            // Create the file writer
            BufferedWriter writer = new BufferedWriter(new FileWriter(filePath));

            // Write the payload data to the text file
            writer.write(payload);

            // Close the writer
            writer.close();

            System.out.println("Payload saved successfully to " + filePath);
        } catch (IOException e) {
            e.printStackTrace();
        }
    }


    @Test
    public void cUpdateEmployee(){
        RequestSpecification preparedRequest = given().header("Authorization", token).
                header("Content-Type", "application/json").body("{\n" +
                        "  \"employee_id\": \""+employee_id+"\",\n" +
                        "  \"emp_firstname\": \"ozkana\",\n" +
                        "  \"emp_lastname\": \"zee\",\n" +
                        "  \"emp_middle_name\": \"pati chai\",\n" +
                        "  \"emp_gender\": \"F\",\n" +
                        "  \"emp_birthday\": \"2005-08-24\",\n" +
                        "  \"emp_status\": \"fired\",\n" +
                        "  \"emp_job_title\": \"Manager\"\n" +
                        "}");

        Response response = preparedRequest.when().put("/updateEmployee.php");
        response.then().assertThat().statusCode(200);
    }

    @Test
    public void dGetUpdatedEmployee(){
        //prepare the request
        RequestSpecification preparedRequest = given().
                header("Content-Type", "application/json")
                .header("Authorization", token).
                queryParam("employee_id", employee_id);

        //hitting the endpoint

        Response response = preparedRequest.when().get("/getOneEmployee.php");

        response.prettyPrint();

        response.then().assertThat().statusCode(200);

        response.then().assertThat().
                body("employee.emp_lastname", equalTo("zee"));
    }

}
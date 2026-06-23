package cn.com.picc.newelife.dto.basicconfig.wapconfig;


import cn.com.picc.newelife.po.newelife.basic.model.PrpdwapconfigCombine;
import io.swagger.annotations.ApiModelProperty;
import lombok.Data;
import lombok.EqualsAndHashCode;
import org.springframework.web.multipart.MultipartFile;

import java.io.File;
import java.util.List;

@Data
@EqualsAndHashCode(callSuper=false)
public class AddWapDTO{


    @ApiModelProperty(value = "")
    private String sessionId;

    @ApiModelProperty(value = "")
    private String addstartdate;

    @ApiModelProperty(value = "送修码")
    private String storecode;

    @ApiModelProperty(value = "")
    private String storename;

    @ApiModelProperty(value = "")
    private String loginsource = "ELIFE";

    @ApiModelProperty(value = "")
    private String addenddate;

    @ApiModelProperty(value = "职场营销是否选择方案")
    private String displayplan;

    @ApiModelProperty(value = "产品代码")
    private String addproduct;

    @ApiModelProperty(value = "微信链接代码")
    private String addwechatCode;

    @ApiModelProperty(value = "微信链接名称")
    private String addwechatName;

    @ApiModelProperty(value = "归属渠道代码-归属渠道名称")
    private String addbelongchannel;

    @ApiModelProperty(value = "交叉销售员工号")
    private String agentsalescode;

    @ApiModelProperty(value = "交叉销售人员名称")
    private String agentsalesname;

    @ApiModelProperty(value = "交叉销售机构代码")
    private String organcode;

    @ApiModelProperty(value = "交叉销售机构名称")
    private String organcname;

    @ApiModelProperty(value = "是否执行客户引流流程")
    private String officialAccountsShowFlag;

    @ApiModelProperty(value = "起保日期是否允许用户修改")
    private String startDateUserControlFlag;

    @ApiModelProperty(value = "是否执行客户引流流程")
    private String isHolderSignature;

    @ApiModelProperty(value = "")
    private String belongusercode;

    @ApiModelProperty(value = "归属业务员代码-归属业务员姓名")
    private String addbelonguser;

    @ApiModelProperty(value = "归属业务员英文名")
    private String belonguserename;

    @ApiModelProperty(value = "归属业务员电话号")
    private String addbelonguserphone;

    @ApiModelProperty(value = "归属业务员发送短信")
    private String addsendmessage;

    @ApiModelProperty(value = "归属业务员邮箱")
    private String belonguseremail;

    @ApiModelProperty(value = "归属业务员发送邮件")
    private String addsendemail;

    @ApiModelProperty(value = "归属机构-归属机构名称")
    private String addbelonginst;

    @ApiModelProperty(value = "销售地区")
    private String salearea;

    @ApiModelProperty(value = "经办人代码-经办人姓名")
    private String handler;

    @ApiModelProperty(value = "经办人手机号")
    private String handlerphone;

    @ApiModelProperty(value = "经办人邮箱")
    private String handleremail;

    @ApiModelProperty(value = "经办人发送短信")
    private String handlersendmsg;

    @ApiModelProperty(value = "经办人发送邮件")
    private String handlersendmail;

    @ApiModelProperty(value = "适用年龄起始阶段(新增)")
    private String addapplyagestart;

    @ApiModelProperty(value = "适用年龄终止段(新增)")
    private String addapplyageend;

    @ApiModelProperty(value = "适用年龄月份起始段(新增)")
    private String addapplymonthstart;

    @ApiModelProperty(value = "适用年龄月份终止段(新增)")
    private String addapplymonthend;

    @ApiModelProperty(value = "ZFO被保险人数")
    private String numberofinsurer;

    @ApiModelProperty(value = "")
    private String insuredcountshowflag;

    @ApiModelProperty(value = "适用人群说明")
    private String addexplain;

    @ApiModelProperty(value = "投保须知")
    private String addnotice;

    @ApiModelProperty(value = "第二业务联系人姓名")
    private String handler2name;

    @ApiModelProperty(value = "第二业务联系人手机号")
    private String handler2phone;

    @ApiModelProperty(value = "第二业务联系人邮箱")
    private String handler2email;

    @ApiModelProperty(value = "第二业务联系人发送短信标志")
    private String handler2sendmsg;

    @ApiModelProperty(value = "第二业务联系人发送邮件标志")
    private String handler2sendemail;

    @ApiModelProperty(value = "对保险期间的重要说明")
    private String insuredperiodinfo;

    @ApiModelProperty(value = "介入方案类型")
    private String interventionTreatmentType;

    @ApiModelProperty(value = "选中的介入方案名称")
    private String interventionTreatmenContent;

    @ApiModelProperty(value = "下一个整点")
    private String dateFlag;

    @ApiModelProperty(value = "JAB保险期间")
    private String periodInsureddate;

    @ApiModelProperty(value = "JAB终保日期")
    private String endInsureddate;

    @ApiModelProperty(value = "")
    private String acceptParameterFlag;

    @ApiModelProperty(value = "本二维码涉及共保标识：0：否，1：是")
    private String involvedCoinsFlag;

    @ApiModelProperty(value = "本二维码涉及联保标识：0：否，1：是")
    private String involvedJoinsFlag;

    @ApiModelProperty(value = "是否添加个人信息授权书 0：否，1：是")
    private String authorizationFlag;

    @ApiModelProperty(value = "")
    private String immediateStartInsuranceFlag;

    @ApiModelProperty(value = "")
    private String typeOfHolder;

    @ApiModelProperty(value = "被保险人与投保人关系")
    private String typeOfInsured;

    @ApiModelProperty(value = "")
    private String typeOfPupillus;

    @ApiModelProperty(value = "")
    private String defaultHolder;

    @ApiModelProperty(value = "被保险人与投保人关系投保默认值")
    private String defaultInsured;

    @ApiModelProperty(value = "被监护人与投保人关系默认值")
    private String defaultPupillus;

    @ApiModelProperty(value = "承保公司")
    private String insurancecompany;

    @ApiModelProperty(value = "促销导语")
    private String saleslead;

    @ApiModelProperty(value = "最高投保份数")
    private String rationcount;

    @ApiModelProperty(value = "适用年龄月份起始段")
    private String monthstart;

    @ApiModelProperty(value = "适用年龄月份终止段")
    private String monthend;

    @ApiModelProperty(value = "模板代码")
    private String modelid;

    @ApiModelProperty(value = "模板名称")
    private String modelname;

    @ApiModelProperty(value = "填写须知")
    private String modelnotice;

    @ApiModelProperty(value = "理赔须知")
    private String modelclaimsnotice;

    @ApiModelProperty(value = "产品花名")
    private String productnickname;

    @ApiModelProperty(value = "分享导语")
    private String sharelead;

    @ApiModelProperty(value = "在页面是否展示业务员信息")
    private String belonguserflag;

    @ApiModelProperty(value = "学校类型")
    private String typeOfSchool;

    @ApiModelProperty(value = "班级")
    private String classScope;

    @ApiModelProperty(value = "班级录入模式（0数字1文字）")
    private String classFlag;

    @ApiModelProperty(value = "核定载人数")
    private String typeOfPassengersNum;

    @ApiModelProperty(value = "机动车性质")
    private String typeOfBusNature;

    @ApiModelProperty(value = "统一社会信用代码")
    private String uniformSocialCreditCode;

    @ApiModelProperty(value = "组织机构名称")
    private String organizeName;

    @ApiModelProperty(value = "组织机构代码")
    private String organizeCode;

    @ApiModelProperty(value = "学幼险起保日期")
    private String startInsureddate;

    @ApiModelProperty(value = "JAB是否固定起终保日期")
    private String isDefaultDateFlag;

    @ApiModelProperty(value = "是否默认起终保日期")
    private String changDefaultDate;

    @ApiModelProperty(value = "学校录入模式(0手机1智能粘贴)")
    private String schoolinputmodel;

    @ApiModelProperty(value = "多渠道方案")
    private String batchno;

    @ApiModelProperty(value = "")
    private String remark;

    @ApiModelProperty(value = "服务经理代码")
    private String serviceManager;

    @ApiModelProperty(value = "服务经理姓名")
    private String serviceManagerName;

    @ApiModelProperty(value = "")
    private String rationcountshowflag;

    @ApiModelProperty(value = "ECG EHB 医疗机构名称")
    private String medicalname;

    @ApiModelProperty(value = "")
    private String defaultDate;

    @ApiModelProperty(value = "标题图片名称")
    private String uploadFileName;

    @ApiModelProperty(value = "标题图片")//EAS/ECG/EGA
    private String uploadFilePath;

    @ApiModelProperty(value = "图片1路径")
    private String oneFilePath;

    @ApiModelProperty(value = "图片2路径")
    private String twoFilePath;

    @ApiModelProperty(value = "图片3路径")
    private String threeFilePath;

    @ApiModelProperty(value = "图片1名称")
    private String oneFileName;

    @ApiModelProperty(value = "图片2名称")
    private String twoFileName;

    @ApiModelProperty(value = "图片3名称")
    private String threeFileName;

    @ApiModelProperty(value = "")
    private String staffInfo;

    @ApiModelProperty(value = "")
    private String staffVerifyType;

    @ApiModelProperty(value = "")
    private String plantype;

    @ApiModelProperty(value = "学幼险默认3,6,9")
    private String defaultStartdate;

    @ApiModelProperty(value = "")
    private String startdatetohourflag;

    @ApiModelProperty(value = "北京绑定出单员")
    private String userList;

    @ApiModelProperty(value = "")
    private String userclassificationCode;

    @ApiModelProperty(value = "")
    private String groupCode;

    @ApiModelProperty(value = "唯一标识")
    private String uuid;

    @ApiModelProperty(value = "")
    private String fileChangFlag;

    @ApiModelProperty(value = "")
    private String paymentfileChangFlagOne;


    @ApiModelProperty(value = "")
    private String paymentfileChangFlagTwo;


    @ApiModelProperty(value = "")
    private String paymentfileChangFlagThree;

    @ApiModelProperty(value = "学校地址所在省")
    private String schoolprovince;

    @ApiModelProperty(value = "学校地址所在市")
    private String schoolcity;

    @ApiModelProperty(value = "学校地址所在县支")
    private String schoolcountry;

    @ApiModelProperty(value = "是否预置学生信息")
    private String presetstudent;

    @ApiModelProperty(value = "地区代码")
    private String areacode;

    @ApiModelProperty(value = "是否展示邮箱")
    private String isemailshowflag;

    @ApiModelProperty(value = "被保险人（家长）适用年龄起始段(年)")
    private String parentAgeStart;

    @ApiModelProperty(value = "被保险人（家长）适用年龄终止段(年)")
    private String parentAgeEnd;

    @ApiModelProperty(value = "被保险人（家长）适用年龄起始段(月)")
    private String parentMonthStart;

    @ApiModelProperty(value = "被保险人（家长）适用年龄终止段(月)")
    private String parentMonthEnd;

    @ApiModelProperty(value = "是否招投标业务")
    private String isbiddingbusiness;

    @ApiModelProperty(value = "是否为政府业务")
    private String isgovbusiness;

    @ApiModelProperty(value = "禁止重复投保")
    private String repeatflag;

    @ApiModelProperty(value = "固定起保日期有效起期")
    private String startInsureddateStart;

    @ApiModelProperty(value = "固定起保日期有效止期")
    private String startInsureddateEnd;

    @ApiModelProperty(value = "学校年级班级是否必录")
    private String schoolgradeclassflag;

    @ApiModelProperty(value = "是否需支持EBI同步出单")
    private String supportEBIFlag;

    @ApiModelProperty(value = "财产地址是否必录")
    private String isInputEstateAddress;

    @ApiModelProperty(value = "捆绑同步出单产品码")
    private String combineSaleRisk;

    @ApiModelProperty(value = "是否支持固定起保规则-捆绑产品")
    private String isDefaultDateFlagCombine;

    @ApiModelProperty(value = "学期-捆绑产品")
    private String defaultStartDateCombine;

    @ApiModelProperty(value = "保单固定起保日期-捆绑产品")
    private String startInsuredDateCombine;

    @ApiModelProperty(value = "起保日期是否允许投保人修改-捆绑产品")
    private String startDateUserControlFlagCombine;

    @ApiModelProperty(value = "固定起保规则有效起期-捆绑产品")
    private String startInsuredDateStartCombine;

    @ApiModelProperty(value = "固定起保规则有效止期-捆绑产品")
    private String startInsuredDateEndCombine;

    /**
     * 附加投的其他险种，附加多个险种以逗号隔开
     */
    @ApiModelProperty(value = "附加险种")
    private String addRiskCode;

    /**
     *  组合产品信息列表
     */
    private List<WapConfigCombineDTO> wapConfigCombineRiskInfoList;

    //是否验证p2  1是 0否
    private String ifCheckP2;

    //是否允许选择去年续保日期
    private String ifAllowSelectLastYearRenewalDate;

    //是否允许选择去年续保日期
    private String ifAllowSelectLastYearRenewalDateCombine;
    @ApiModelProperty(value = "归属业务员发送企微通知 1-通知 0-不通知")
    private String noticeFlag;

    @ApiModelProperty(value = "是否录入其他被保险人明细 1-是，0-否")
    private String insureddetailsFlag;

    @ApiModelProperty(value = "默认起保日期是否允许用户修改 1-是，0-否")
    private String changDefaultDateFlag;

    @ApiModelProperty(value = "是否支持固定终保 0-否，1-是")
    private String isDefaultEndDateFlag;

    @ApiModelProperty(value = "保单固定终保日期")
    private String defaultEndDate;

}

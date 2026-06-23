package cn.com.picc.newelife.surface.basic.wapconfig;

import cn.com.picc.newelife.basic.BasicService;
import cn.com.picc.newelife.dto.basicconfig.agentms.AgentParamDTO;
import cn.com.picc.newelife.dto.basicconfig.organizauser.UserParamDTO;
import cn.com.picc.newelife.dto.basicconfig.wapconfig.*;
import cn.com.picc.newelife.dto.businessconfig.order.PolicyOrderReqDTO;
import cn.com.picc.newelife.dto.common.*;
import cn.com.picc.newelife.dto.servicemanage.UtiiServiceManagerConfig;
import cn.com.picc.newelife.dto.system.config.SessionUser;
import cn.com.picc.newelife.order.exception.BusinessException;
import cn.com.picc.newelife.order.exception.runtime.RbvmRuntimeException;
import cn.com.picc.newelife.order.exception.runtime.RbvmSerializationException;
import cn.com.picc.newelife.order.model.order.dto.OrderListReqBody;
import cn.com.picc.newelife.order.service.db.orderdb.PrpBusinessExtendService;
import cn.com.picc.newelife.outPojo.wap.*;
import cn.com.picc.newelife.po.newelife.basic.dao.*;
import cn.com.picc.newelife.po.newelife.basic.model.*;
import cn.com.picc.newelife.po.newelife.business.dao.PrpdbranchMapper;
import cn.com.picc.newelife.po.newelife.business.model.Prpdbranch;
import cn.com.picc.newelife.po.newelife.business.model.Prpmaxno;
import cn.com.picc.newelife.po.newelife.common.dao.UticonfigMapper;
import cn.com.picc.newelife.po.newelife.common.model.Prpdcode;
import cn.com.picc.newelife.po.newelife.common.model.Uticonfig;
import cn.com.picc.newelife.po.newelife.policy.dao.PrpcinsuredtempMapper;
import cn.com.picc.newelife.po.newelife.policy.model.Prpcinsuredtemp;
import cn.com.picc.newelife.po.newelife.system.dao.ElfSysUserMapper;
import cn.com.picc.newelife.po.newelife.system.model.ElfSysUser;
import cn.com.picc.newelife.po.piccms.model.PrpdRisk;
import cn.com.picc.newelife.service.basic.agentms.AgentManageService;
import cn.com.picc.newelife.service.basic.organizauserservice.organization.OrganizationService;
import cn.com.picc.newelife.service.basic.organizauserservice.usermsg.StaffService;
import cn.com.picc.newelife.service.basic.planmsg.plancommon.PlanCommonService;
import cn.com.picc.newelife.service.basic.wapconfig.WapConfigService;
import cn.com.picc.newelife.service.common.OrderService;
import cn.com.picc.newelife.service.common.PrpmaxnoService;
import cn.com.picc.newelife.service.common.UticonfigService;
import cn.com.picc.newelife.service.common.mail.WapMailService;
import cn.com.picc.newelife.service.common.page.PageMessage;
import cn.com.picc.newelife.service.common.utibusinessconfig.UtibusinessconfigService;
import cn.com.picc.newelife.service.common.uticompany.UticompanyService;
import cn.com.picc.newelife.service.commonservice.CommonService;
import cn.com.picc.newelife.service.eisService.service.piccms.PiccMSService;
import cn.com.picc.newelife.service.eisService.service.piccms.PrpdnewcodeService;
import cn.com.picc.newelife.service.wap.impl.WapOutServiceImpl;
import cn.com.picc.newelife.surface.commonsurface.CommonMethod;
import cn.com.picc.newelife.util.date.DateFormatter;
import cn.com.picc.newelife.util.date.DateUtil;
import cn.com.picc.newelife.util.encode.DesensitizedUtil;
import cn.com.picc.newelife.util.enums.BusinessStatus;
import cn.com.picc.newelife.util.net.NetUtil;
import cn.com.picc.newelife.util.pinyin.HanYuPinYinUtil;
import cn.com.picc.newelife.util.qrcode.QRCodeUtil;
import cn.com.picc.newelife.util.spring.ApplicationContextRegister;
import cn.com.picc.newelife.util.string.StringUtil;
import cn.com.picc.newelife.util.tools.CommonMethodUtil;
import cn.com.picc.newelife.util.tools.FileTools;
import cn.com.picc.newelife.util.tools.OBSUtils;
import cn.com.picc.newelife.util.tools.StringTools;
import cn.com.picc.newelife.util.upload.FileUtil;
import cn.com.picc.newelife.vo.basicconfig.wapconfig.*;
import cn.com.picc.newelife.vo.businessconfig.school.SchoolInfoVO;
import cn.com.picc.newelife.vo.common.CompanyResultVO;
import cn.com.picc.newelife.vo.common.InsuredResultVO;
import cn.com.picc.newelife.vo.common.ResultVO;
import cn.com.picc.newelife.vo.common.UserInfoVO;
import cn.hutool.core.codec.Base64;
import cn.hutool.core.collection.CollectionUtil;
import com.alibaba.fastjson.JSONObject;
import com.github.pagehelper.Page;
import jxl.Sheet;
import jxl.Workbook;
import jxl.write.WritableWorkbook;
import lombok.extern.slf4j.Slf4j;
import org.apache.commons.collections.CollectionUtils;
import org.apache.commons.lang3.StringUtils;
import org.apache.ibatis.session.ExecutorType;
import org.apache.ibatis.session.SqlSession;
import org.apache.ibatis.session.SqlSessionFactory;
import org.apache.poi.hssf.usermodel.*;
import org.apache.poi.poifs.filesystem.POIFSFileSystem;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.util.CellRangeAddress;
import org.jetbrains.annotations.Nullable;
import org.springframework.beans.BeanUtils;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.stereotype.Service;
import org.springframework.transaction.annotation.Transactional;
import org.springframework.util.ObjectUtils;
import org.springframework.web.bind.annotation.RequestBody;

import javax.servlet.http.HttpServletRequest;
import javax.servlet.http.HttpServletResponse;
import java.io.*;
import java.math.BigDecimal;
import java.net.URLEncoder;
import java.nio.charset.StandardCharsets;
import java.text.DateFormat;
import java.text.DecimalFormat;
import java.text.ParseException;
import java.text.SimpleDateFormat;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.util.*;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import java.util.stream.Collectors;
import java.util.stream.IntStream;


@Slf4j
@Service
public class WapConfigSurface extends BasicService {

    @Autowired
    private WapConfigService wapConfigService;
    @Autowired
    private WapOutServiceImpl wapOutService;
    @Autowired
    private OrderService orderService;
    @Autowired
    private UticonfigService uticonfigService;
    @Autowired
    private OrganizationService organizationService;
    @Autowired
    private UticompanyService uticompanyService;
    @Autowired
    private UtibusinessconfigService utibusinessconfigService;
    @Autowired
    private PrpdnewcodeService prpdnewcodeService;
    @Autowired
    private StaffService staffService;
    @Autowired
    private PlanCommonService planCommonService;
    @Autowired
    private CommonService commonService;
    @Autowired
    private HttpServletRequest req;
    @Autowired
    private AgentManageService agentManageService;
    @Autowired
    private PrpmaxnoService prpmaxnoService;
    @Autowired
    private PrpdbranchMapper prpdbranchMapper;
    @Autowired
    private PrpdcodeMapper prpdcodeMapper;
    @Autowired
    private ElfSysUserMapper elfSysUserMapper;
    @Autowired
    private PrpdwaprenewalMapper prpdwaprenewalMapper;
    @Autowired
    private PrpBusinessExtendService prpBusinessExtendService;
    @Autowired
    private PrpdstaffinfoMapper prpdstaffinfoMapper;
    @Autowired
    private PrpdwapconfigMapper prpdwapconfigMapper;
    @Autowired
    private PrpdcompanyMapper prpdcompanyMapper;
    @Autowired
    private PrpdagentMapper prpdagentMapper;
    @Autowired
    private WapMailService wapMailService;
    @Autowired
    private PrpdriskMapper prpdriskMapper;
    @Autowired
    private PrpdwapplantempNewMapper prpdwapplantempNewMapper;
    @Autowired
    private PrpcinsuredtempMapper prpcinsuredtempMapper;
    @Autowired
    private PrpdbusinessbelongTempMapper prpdbusinessbelongTempMapper;
    @Autowired
    private PiccMSService piccMSService;
    @Autowired
    private PrpdusermemoryMapper prpdusermemoryMapper;

    final String  xyxTitle = "序号*姓名证件号码投保人手机号码学校年级班级院系专�?";
    final String  notXyxTitle = "序号*姓名证件号码投保人手机号�?";
    @Autowired
    private PrpdwapconfigFileMapper prpdwapconfigFileMapper;

    public ApiResponse queryWapConfigByCondition(ReqModel<WapConfigParamDTO> wapConfigParamDTOReqModel){
        //校验登录渠道
        if ("CAR_AGENT".equals(getSessionUser().getLoginsource())) {
            wapConfigParamDTOReqModel.getBody().setLoginsource("CAR_AGENT");
        }
        WapConditionVO wapConditionVO = new WapConditionVO();
        WapConfigParamDTO wapConfigParamDTO = wapConfigParamDTOReqModel.getBody();
        SessionUser sessionUser = getSessionUser();
//        Date date = new Date();
//        SimpleDateFormat dateFormat = new SimpleDateFormat("yyyy-MM-dd");
//        wapConfigParamDTO.setVerificationTime(dateFormat.format(date));
        //按条件查询wap配置信息
        Page<WapConfigInfoVO> wapConfigInfoVOS = wapConfigService.queryWapConfigByCondition(wapConfigParamDTO, sessionUser);
        List<String> uuidList = new ArrayList();
        for(int i=0;i<wapConfigInfoVOS.size();i++){
            uuidList.add(i,wapConfigInfoVOS.get(i).getUuid());
        }
        if(CollectionUtil.isNotEmpty(uuidList)){
            //根据uuid查询二维码链接对应的的学校名�?
            List<Map<String,String>> schoolNames = wapConfigService.getSchoolName(uuidList);
            if(CollectionUtil.isNotEmpty(schoolNames)){
                Map<String,String> schoolNameMap = new HashMap<String, String>();
                for (Map<String, String> schoolName : schoolNames) {
                    schoolNameMap.put(schoolName.get("uuid"),schoolName.get("schoolname"));
                }
                for(WapConfigInfoVO wapConfigInfoVO:wapConfigInfoVOS){
                    wapConfigInfoVO.setSchoolName(schoolNameMap.get(wapConfigInfoVO.getUuid()));
                }
            }
        }
        Map<String,String> cipherMap = orderService.getBillCipher(wapConfigInfoVOS.getResult());//将uuid加密?
        wapConditionVO.setCipherMap(cipherMap);
        wapConditionVO.setWapConfigInfoVOS(wapConfigInfoVOS.getResult());
        wapConditionVO.getWapConfigInfoVOS().forEach(x ->{
            String renewalRisks = wapConfigService.getRenewalRisks("renewal_Config", x.getComCode(), "1");
            if(StringUtils.isNotEmpty(renewalRisks) && renewalRisks.contains(x.getRiskCode())){
                x.setRenewalFlag("1");
                if (StringUtils.isNotBlank(x.getCombinesalerisk())) {
                    x.setRenewalFlag("0");
                }
            }else{
                x.setRenewalFlag("0");
            }
            if(StringUtils.isNotEmpty(x.getLastLinkCode())){
                x.setLastUuid(wapConfigService.getUuidByLinkcode(x.getLastLinkCode()));
            }

        });
        //上一年待续保链接代码、上一年待续保链接名称 -> prpdwaprenewal.linkcode,linkname -----start
        if (StringUtils.isNotBlank(wapConfigParamDTO.getLastLinkCode()) || StringUtils.isNotBlank(wapConfigParamDTO.getLastLinkName())) {
            List<WapConfigInfoVO> wapConfigInfoVOSNew = wapConfigService.queryWapConfigByConditionAll(wapConfigParamDTO, sessionUser);
            Prpdwaprenewal prpdwaprenewal = new Prpdwaprenewal();
            if(StringUtils.isNotBlank(wapConfigParamDTO.getLastLinkCode())){
                prpdwaprenewal.setLinkcode(wapConfigParamDTO.getLastLinkCode());
            }
            if(StringUtils.isNotBlank(wapConfigParamDTO.getLastLinkName())){
                prpdwaprenewal.setLinkname(wapConfigParamDTO.getLastLinkName());
            }

            List<Prpdwaprenewal> prpdwResultList = prpdwaprenewalMapper.queryPrpdwaprenewalByCondition(prpdwaprenewal);
            //可能存在同一个链接下有多个续保相�?
            List<WapConfigInfoVO> newWapConfigInfoVOS = new ArrayList<>();
            if (null != prpdwResultList && prpdwResultList.size() > 0) {
                Prpdwaprenewal prpdwaprenewal1 = prpdwResultList.get(0);
                for (WapConfigInfoVO wapConfigInfoVO : wapConfigInfoVOSNew) {
                    if(wapConfigInfoVO.getUuid().equals(prpdwaprenewal1.getRenewaluuid())){
                        newWapConfigInfoVOS.add(wapConfigInfoVO);
                        break;
                    }
                }
            }
            wapConditionVO.setWapConfigInfoVOS(newWapConfigInfoVOS);
            wapConfigInfoVOS.setTotal(1);
        }
        //上一年待续保链接代码、上一年待续保链接名称 -> prpdwaprenewal.linkcode,linkname -----end
        ResModel<WapConditionVO> resModel = ResModel.data(wapConditionVO);
        resModel.setPages(PageUtil.convertToPage(wapConfigInfoVOS));
        return ApiResponse.ok(resModel);
    }

    public ApiResponse DownWapPlanByCondition(ReqModel<WapConfigParamDTO> wapConfigParamDTOReqModel, HttpServletResponse rsp) {
        try{
            WapConfigParamDTO wapConfigParamDTO = wapConfigParamDTOReqModel.getBody();
            SessionUser sessionUser = getSessionUser();
            wapConfigService.DownWapPlanByCondition(wapConfigParamDTO,rsp,sessionUser);
        }catch (Exception e) {
            ApiResponse.fail(BusinessStatus.ERROR);
        }
        ResultVO resultVO = new ResultVO();
        resultVO.setFlag("success");
        return ApiResponse.ok(resultVO);
    }

    public ApiResponse initWapConfigByCondition(ReqModel<WapConfigParamDTO> wapConfigParamDTOReqModel) {
        //校验登录渠道
        if ("CAR_AGENT".equals(getSessionUser().getLoginsource())) {
            wapConfigParamDTOReqModel.getBody().setLoginsource("CAR_AGENT");
        }
        WapConditionVO wapConditionVO = new WapConditionVO();
        WapConfigParamDTO wapConfigParamDTO = wapConfigParamDTOReqModel.getBody();
        SessionUser sessionUser = getSessionUser();
        //初始化下拉条�?
        wapConfigService.initWapQueryCondition(sessionUser, wapConfigParamDTO);
        wapConditionVO.setWapConfigParamDTO(wapConfigParamDTO);

        //订单管理点击链接代码
        if (!"0".equals(sessionUser.getBelongComtype())) { //非�?
            List<WapInItVO> provinceList = wapConfigService.getSelectInfoByCondition("province", wapConfigParamDTO, sessionUser);
            wapConditionVO.setProvinceList(provinceList);
        }
        if (!"1".equals(sessionUser.getBelongComtype()) && !"0".equals(sessionUser.getBelongComtype())) {//非省 非�?
            List<WapInItVO> cityList = wapConfigService.getSelectInfoByCondition("city", wapConfigParamDTO, sessionUser);
            wapConditionVO.setCityList(cityList);
        }
        //按条件查询wap配置信息
        Page<WapConfigInfoVO> wapConfigInfoVOS = wapConfigService.queryWapConfigByCondition(wapConfigParamDTO, sessionUser);
        List<String> uuidList = new ArrayList();
        for (int i = 0; i < wapConfigInfoVOS.size(); i++) {
            uuidList.add(i, wapConfigInfoVOS.get(i).getUuid());
        }
        if (CollectionUtil.isNotEmpty(uuidList)) {
            //根据uuid查询二维码链接对应的的学校名�?
            List<Map<String, String>> schoolNames = wapConfigService.getSchoolName(uuidList);
            if (CollectionUtil.isNotEmpty(schoolNames)) {
                Map<String, String> schoolNameMap = new HashMap<String, String>();
                for (Map<String, String> schoolName : schoolNames) {
                    schoolNameMap.put(schoolName.get("uuid"), schoolName.get("schoolname"));
                }
                for (WapConfigInfoVO wapConfigInfoVO : wapConfigInfoVOS) {
                    wapConfigInfoVO.setSchoolName(schoolNameMap.get(wapConfigInfoVO.getUuid()));
                }
            }
        }
        Map<String, String> cipherMap = orderService.getBillCipher(wapConfigInfoVOS.getResult());//将uuid加密?
        wapConditionVO.setWapConfigInfoVOS(wapConfigInfoVOS.getResult());
        wapConditionVO.getWapConfigInfoVOS().forEach(x -> {
            String renewalRisks = wapConfigService.getRenewalRisks("renewal_Config", x.getComCode(), "1");
            if (StringUtils.isNotEmpty(renewalRisks) && renewalRisks.contains(x.getRiskCode())) {
                x.setRenewalFlag("1");
                if (StringUtils.isNotBlank(x.getCombinesalerisk())) {
                    x.setRenewalFlag("0");
                }
            } else {
                x.setRenewalFlag("0");
            }
        });
        wapConditionVO.setCipherMap(cipherMap);
        String sendmsFlag = "0";
        Uticonfig uticonfig = uticonfigService.findByPKAndValidstatus("1", "wap_sendmg_code", "10000000", "COM");
        if (null == uticonfig) {
            uticonfig = uticonfigService.findByPKAndValidstatus("1", "wap_sendmg_code", sessionUser.getBelongComcode().substring(0, 4) + "0000", "COM");
            if (null == uticonfig) {
                uticonfig = uticonfigService.findByPKAndValidstatus("1", "wap_sendmg_code", sessionUser.getBelongComcode().substring(0, 2) + "000000", "COM");
            }
            if (null != uticonfig) {
                String sendVlaue = uticonfig.getConfigvalue();
                if ("Y".equals(sendVlaue)) {
                    sendmsFlag = "1";
                }
            }
        } else {
            String sendVlaue = uticonfig.getConfigvalue();
            if ("Y".equals(sendVlaue)) {
                sendmsFlag = "1";
            }
        }
        wapConditionVO.setSendmsFlag(sendmsFlag);
        // 二维码复制功能权�?
        String copyPower = uticonfigService.findByPKAndValidstatus("1", "wap_copyLink_power", "10000000", "COM").getConfigvalue();
        wapConditionVO.setCopyPower(copyPower);

        String sendMessagePower = uticonfigService.findByPKAndValidstatus("1", "wap_sendMessage", "10000000", "COM").getConfigvalue();
        wapConditionVO.setSendMessagePower(sendMessagePower);
        ResModel<WapConditionVO> resModel = ResModel.data(wapConditionVO);
        resModel.setPages(PageUtil.convertToPage(wapConfigInfoVOS));
        return ApiResponse.ok(resModel);
    }

    public ApiResponse queryWapConfigByCom(){
        SessionUser sessionUser = getSessionUser();
        List<WapResComCodeVO> wapResComCodeVOList = new ArrayList<>();
        List<Prpdcompany> prpdcompanyList = wapConfigService.queryWapConfigByCom(sessionUser);
        prpdcompanyList.forEach(item ->{
            WapResComCodeVO wapResComCodeVO = new WapResComCodeVO();
            wapResComCodeVO.setComCode(item.getComcode());
            wapResComCodeVO.setComName(item.getComcname());
            wapResComCodeVO.setPinYin(HanYuPinYinUtil.hanziToPinyin(item.getComcname()).toUpperCase().replaceAll(" ", ""));
            wapResComCodeVOList.add(wapResComCodeVO);
        });
        return ApiResponse.businessOk(wapResComCodeVOList);
    }

    public ApiResponse deleteFileByAjax(ReqModel<WapReqParamDTO> reqModel){
        WapReqParamDTO reqParamDTO = reqModel.getBody();
        ResultVO resultVO = new ResultVO();
        String operationType = reqParamDTO.getOperationType();
        String uuid = reqParamDTO.getUuid();
        String uploadFilePath = reqParamDTO.getUploadFilePath();
        Prpdwapconfig prpdWapConfig = null;
        if(null == uploadFilePath || "".equals(uploadFilePath)){
            resultVO.setFlag("error");
            resultVO.setMessage("null");
            return ApiResponse.checkResult(resultVO);
        }
        try {
            FileUtil.deleteImagesFiles(uploadFilePath);
            if("edit".equals(operationType)){//如果是链接修改，则实时进行修改，
                prpdWapConfig = wapConfigService.getPrpdwapconfigByUuid(uuid);
                prpdWapConfig.setUploadfilepath("");
                prpdWapConfig.setUploadfilename("");
                wapConfigService.updateWapLink(prpdWapConfig);
            }
        } catch (Exception e1) {
            resultVO.setFlag("error");
            resultVO.setMessage("serverError");
            ApiResponse.fail(BusinessStatus.ERROR,resultVO);
        }
        return ApiResponse.businessOk(resultVO);
    }

    public ApiResponse findUserByBelongusercode(ReqModel<WapReqParamDTO> reqModel){
        String belongUsercode =  reqModel.getBody().getBelongUsercode();  //输入的归属出单网�?
        List<UserInfoVO> userList = commonService.findUserByBelongusercode(belongUsercode);//归属出单�?
        return ApiResponse.businessOk(userList);
    }

    public ApiResponse querySendMsgInfo(ReqModel<WapReqParamDTO> reqModel){
        WapReqParamDTO reqParamDTO = reqModel.getBody();
        String applyName = reqParamDTO.getApplyName();
        String phoneNum = reqParamDTO.getPhoneNum();
        String uploadTime = reqParamDTO.getUploadTime();
        String sessionId = reqParamDTO.getSessionid();
        SessionUser sessionUser = getSessionUser();
        String comCode = sessionUser.getBelongComcode(); //登录用户所在机构代�?
        String userType = sessionUser.getBelongComtype();
        String time = new SimpleDateFormat("yyyyMMddHHmmss").format(Calendar.getInstance().getTime());// 取时间精确到毫秒
        if(null == sessionId || "".equals(sessionId)){
            String  random = CommonMethod.getRandomNum(4); //生成四位随机�?
            sessionId = sessionUser.getUserCode() +"WAP"+ req.getSession().getCreationTime()+time + random;/*生成临时ID*/
        }
        SendMsgVO sendMsgVO = new SendMsgVO();
        ResModel resModel = null;
        try {
            uploadTime = uploadTime.trim().replaceAll("-", "").replaceAll(":","").replaceAll(" ","");
            Page<SendmgResVO> sendmgResVOS = wapConfigService.querySendMsgInfo(applyName, phoneNum, uploadTime, comCode, userType, sessionUser.getUserCode(), reqParamDTO.getPageNo(), reqParamDTO.getPageSize(), reqParamDTO.isQueryTotalPageFlag());
            List<String> uploadtimeList = wapConfigService.getUploadTimeList(userType,sessionUser.getBelongComcode());
            sendMsgVO.setSendmgResVOS(sendmgResVOS.getResult());
            sendMsgVO.setUploadtimeList(uploadtimeList);
            sendMsgVO.setIsUploadFlag(wapConfigService.checkSendMsgTime());
            sendMsgVO.setSessionId(sessionId);
            resModel = ResModel.data(sendMsgVO);
            resModel.setPages(PageUtil.convertToPage(sendmgResVOS));
        } catch (Exception e) {
            e.printStackTrace();
        }
        return ApiResponse.ok(resModel);
    }

    public ApiResponse uploadMsgExcel(String file,String sessionid){
        SessionUser sessionUser = getSessionUser();
        StringBuilder result = new StringBuilder();
        List<Prpdwapsendmg> prpdwapsendmgs = null;
        ResultVO resultVO = new ResultVO();
        try {
            if("".equals(sessionid)){
                return ApiResponse.checkResult(ResultVO.setValue("checkError","sessionid不能为空"));
            }else{
                prpdwapsendmgs = wapConfigService.uploadMsgExcel(file, sessionid, sessionUser, result);
                wapConfigService.sendMsgService(prpdwapsendmgs);
            }
        }catch (Exception e) {
            log.info("文件上传失败");
            e.printStackTrace();
            return ApiResponse.fail(BusinessStatus.ERROR,"文件上传失败");
        }
        if("".equals(result.toString())){
            return ApiResponse.businessOk(null);
        }else {
            Map<String,String> parse = (Map<String,String>)JSONObject.parse(result.toString());
            return ApiResponse.checkResult(ResultVO.setValue("checkError",parse));
        }

    }


    public ApiResponse queryWapConfigByComa(ReqModel<WapReqParamDTO> reqModel){
        WapReqParamDTO wapReqParamDTO = reqModel.getBody();
        List<WapResComCodeVO> wapResComCodeVOList = new ArrayList<>();
        String saleArea = wapReqParamDTO.getSaleArea();//销售地区代�?
        List<Prpdcompany> prpdcompanyList = wapConfigService.queryWapConfigByComa(saleArea, getSessionUser());
        prpdcompanyList.forEach(item ->{
            WapResComCodeVO wapResComCodeVO = new WapResComCodeVO();
            wapResComCodeVO.setComCode(item.getComcode());
            wapResComCodeVO.setComName(item.getComcname());
            wapResComCodeVO.setPinYin(HanYuPinYinUtil.hanziToPinyin(item.getComcname()).toUpperCase().replaceAll(" ", ""));
            wapResComCodeVOList.add(wapResComCodeVO);
        });
        return ApiResponse.businessOk(wapResComCodeVOList);
    }

    public ApiResponse prepareAddLink(){
        WapPrepareAddVO wapPrepareAddVO = new WapPrepareAddVO();
        SessionUser sessionUser = getSessionUser();
        String userCode = sessionUser.getUserCode();
        String comCode = sessionUser.getBelongComcode();
        Prpdcompany prpdcompany = organizationService.findComInfoByCode(comCode);
        String comLevel = prpdcompany.getComlevel();
        String comName = prpdcompany.getComcname();
        Uticompany uticompany = uticompanyService.findUticompanyByPK(comCode);
        wapPrepareAddVO.setComName(comName);
        String specialAreaFlag = "";

        Uticonfig configSpecialArea = uticonfigService.findByPKAndValidstatus("1", "specialArea", uticompany.getProvincecode(), "COM");
        if(null != configSpecialArea){
            specialAreaFlag = "true";
        }
        String specialAreaDefaultOption = ""; //特殊地区默认选项：默认起保日期可以选择3-1
        Uticonfig configDefaultOption= uticonfigService.findByPKAndValidstatus("1", "specialArea", uticompany.getProvincecode(), "DOM");
        if(null != configDefaultOption){
            specialAreaDefaultOption = "true";
        }
        String checkDate = new SimpleDateFormat("yyyy-MM-dd").format(Calendar.getInstance().getTime());
        String year = new SimpleDateFormat("yyyy").format(Calendar.getInstance().getTime());
        String time = new SimpleDateFormat("yyMMdd").format(Calendar.getInstance().getTime());    //取时间精确到毫秒
        String random = CommonMethod.getRandomNum(4);    //生成四位随机�?
        String sessionId = sessionUser.getBelongComcode() + req.getSession().getCreationTime() + time + random;  //生成临时ID

        String groupNo = "L" + userCode + time;
        String linckCode = wapConfigService.createMaxno(groupNo);
        if("NoError".equals(linckCode)) {
            return ApiResponse.checkResult(ResultVO.setValue("checkError","生成二维码链接代码异�?"));
        }
        String noticeName = uticompany.getProvincename();
        String uuid= StringTools.getUUID();
        List<WapPreAddAgentVO> belong = wapConfigService.queryBelongs(comLevel, comCode);//归属渠道
        List<WapInItVO> product = wapConfigService.queryProduct(userCode);//产品查询
        List<WapInItVO> belonguser = wapConfigService.queryBelongUser(comLevel, comCode, userCode);//归属业务�?
        List<Prpdcompany> companyList = wapConfigService.getCountyBolongCom(comCode);//科室机构
        List<WapInItVO> usercodeList = wapConfigService.getCountyBolongCode(comCode);//归属出单网点

        String trucComcode = uticompany.getProvincecode().substring(0,4);
        List<WapInItVO> belongEcgEhb = utibusinessconfigService.findByPKAndValidstatus("1", "medicalCode", "ELF000000", trucComcode);
        List<WapInItVO> treatmentContentOne = utibusinessconfigService.findByPKAndValidstatusEcgEhb("1", "Defaultdateofprotection_ECG_EHB", "COD");
        List<WapInItVO> treatmentContentTwo = utibusinessconfigService.findByPKAndValidstatusEcgEhb("1", "Defaultdateofprotection_ECG_EHB", "COQ");
        Uticonfig config = uticonfigService.findByPKAndValidstatus("1", "salearea_extend", uticompany.getProvincecode(), "COM");
        if(null != config){
            String salearea_extend =config.getConfigvalue().trim();
            wapPrepareAddVO.setSalearea_extend(salearea_extend);
        }
        Uticonfig configTwo= uticonfigService.findByPKAndValidstatus("1", "Defaultdateofprotection_ECD_ECE_ECL", "10000000", "COM");
        if(null != configTwo){
            setStartAndEndRange(configTwo,checkDate,year,specialAreaFlag, wapPrepareAddVO);
        }
        //与投保人关系 -》查询微服务picc_ms
        List<WapInItVO> insuredIdentityList = prpdnewcodeService.queryCodeInfoByCodeType("InsuredIdentity");
        wapPrepareAddVO.setInsuredIdentityList(insuredIdentityList);

        String serviceManager_switch = uticonfigService.findByUticompany("1", "serviceManager_switch", comCode, "COM");
        List<WapInItVO> schoolprovinceList =   wapConfigService.getAreaProvinceByComcode(comCode);
        List<WapInItVO> schoolcityList  = null;
        //260204-prpHome存在null处理
        if(null != schoolprovinceList && !schoolprovinceList.isEmpty()){ //获取下级地区
            schoolcityList = prpdnewcodeService.queryCodeInfoByUppercodeType("AreaCode" ,schoolprovinceList.get(0).getResultCode());
        }

        Uticonfig combineSaleRisk2 = uticonfigMapper.findByPKAndValidstatus("1", "wapconfig_combine_sale2", "00000000", "COM");
        List<String> allAddRisk = Arrays.asList(combineSaleRisk2.getConfigvalue().split(","));
        Map<String, Prpdrisk> riskInfoBatch = prpdriskMapper.getRiskInfoBatch(allAddRisk).stream().collect(Collectors.toMap(Prpdrisk::getRiskcode, p -> p));
        IntStream.range(0, allAddRisk.size()).forEach(i -> allAddRisk.set(i, allAddRisk.get(i) + "-" + riskInfoBatch.get(allAddRisk.get(i)).getRiskcname()));
       /* Uticonfig regularDate2 = uticonfigService.findByPKAndValidstatus("1", "regularDate2Flag", uticompany.getProvincecode(), "COM");
        String regularDate2Flag = regularDate2 != null ? regularDate2.getConfigvalue().trim() : "0" ;*/
        List<Map<String,String>> unitNatures = piccMSService.queryMSPrpdnewcodeByType("UnitNature");  //单位性质
        List<Prpdcode> industryCodes = prpdcodeMapper.selectByCodetypeAndValid("industryCode","1"); //行业代码

        //查询该省级机构下有效期内支持的固定起保月�?
        List<String> semesterList = wapConfigService.getSemesters(uticompany.getProvincecode(),new Date());
        wapPrepareAddVO.setSemesterList(semesterList);
        wapPrepareAddVO.setSchoolprovinceList(schoolprovinceList);
        wapPrepareAddVO.setSchoolcityList(schoolcityList);
        wapPrepareAddVO.setServiceManager_switch(serviceManager_switch);
        wapPrepareAddVO.setYear(year);
        wapPrepareAddVO.setUsercodeList(usercodeList);
        wapPrepareAddVO.setSessionId(sessionId);
        wapPrepareAddVO.setUuid(uuid);
        wapPrepareAddVO.setLinckCode(linckCode);
        wapPrepareAddVO.setBelongList(belong);
        wapPrepareAddVO.setBelongEcgEhbList(belongEcgEhb);
        wapPrepareAddVO.setTreatmentContentOneList(treatmentContentOne);
        wapPrepareAddVO.setTreatmentContentTwoList(treatmentContentTwo);
        wapPrepareAddVO.setProductList(product);
        wapPrepareAddVO.setBelonguserList(belonguser);
        wapPrepareAddVO.setCompanyList(companyList);
        wapPrepareAddVO.setCheckDate(checkDate);
        wapPrepareAddVO.setUticompany(uticompany);
        wapPrepareAddVO.setComCode(comCode);
        wapPrepareAddVO.setNoticeName(noticeName);
        wapPrepareAddVO.setSpecialAreaFlag(specialAreaFlag);
        wapPrepareAddVO.setSpecialAreaDefaultOption(specialAreaDefaultOption);
        wapPrepareAddVO.setAllAddRisk(allAddRisk);
        wapPrepareAddVO.setUnitNatures(unitNatures);
        wapPrepareAddVO.setIndustryCodes(industryCodes);
//        wapPrepareAddVO.setRegularDate2Flag(regularDate2Flag);

        return ApiResponse.businessOk(wapPrepareAddVO);
    }

    @Transactional(transactionManager="shardingTransactionManager")
    public ApiResponse checkRisk(ReqModel<WapReqParamDTO> reqModel){
        WapReqParamDTO reqParamDTO = reqModel.getBody();
        Map<String,String> map = new HashMap<>();
        String riskCode = reqParamDTO.getRiskcode().split("-")[0];
        String linkcode = reqParamDTO.getLinkcode();
        String sessionid = reqParamDTO.getSessionid();

        List<ProductInfo> riskSupports = new ArrayList<ProductInfo>();
        String res = wapConfigService.getSupportRsiks(riskCode, riskSupports);
        String flag = "success";
        if (!"success".equals(res)){
            flag = "riskError";
            return ApiResponse.checkResult(ResultVO.setValue(flag,"外部接口调用异常"));
        }else {
            wapConfigService.initPrpdwapplantemp(sessionid, linkcode, riskCode, getSessionUser().getBelongComcode(),"common");
        }
        PrpdRisk prpdRisk = commonService.getPrpdRiskInfo(riskCode);
        map.put("clientrisktype",StringTools.check(prpdRisk.getClientrisktype()));//2-商团 1-个非
        map.put("flag",flag);
        return ApiResponse.ok(ResModel.data(map));
    }

    public ApiResponse getWapplanByServiceManager(ReqModel<WapReqParamDTO> reqModel){
        WapReqParamDTO reqParamDTO = reqModel.getBody();
        Map<String,String> map = new HashMap<>();
        String riskCode = reqParamDTO.getRiskcode().split("-")[0];
        String linkcode = reqParamDTO.getLinkcode();
        String sessionid = reqParamDTO.getSessionid();
        String serviceManager = reqParamDTO.getServiceManager();//服务经理
        String managerType = reqParamDTO.getUserclassificationCode(); //团队类型
        if(null ==serviceManager || null ==managerType || "".equals(serviceManager)  ||"".equals(managerType)){
            return ApiResponse.fail(BusinessStatus.ERROR,"服务经理不能为空");
        }
        wapConfigService.initWapplantempByServiceManager(sessionid, linkcode, riskCode, getSessionUser().getBelongComcode(),managerType, reqParamDTO.getIsAddRisk());
        return ApiResponse.ok();
    }

    public void setStartAndEndRange(Uticonfig configTwo, String checkDate, String year, String specialAreaFlag, WapPrepareAddVO wapPrepareAddVO){
        String defaultText =configTwo.getConfigvalue().trim();
        String month =configTwo.getExtend1().trim();
        String day =configTwo.getExtend2().trim();
        String checkDateSpecial = "";
        SimpleDateFormat sdf = new SimpleDateFormat("yyyy-MM-dd");
        Calendar calendar = Calendar.getInstance();
        calendar.set(Integer.parseInt(year),8,1);
        String setStartDate = sdf.format(calendar.getTime());
        calendar.set(Integer.parseInt(year),8,30);
        String setEndDate = sdf.format(calendar.getTime());
        calendar.set(Integer.parseInt(year),7,15);
        String setStartDateRange = sdf.format(calendar.getTime());
        calendar.set(Integer.parseInt(year),11,31);
        String setEndDateRange = sdf.format(calendar.getTime());

        try {
            String s = sdf.format(new Date());
            Date date =  sdf.parse(s);
            Date startDate = new SimpleDateFormat("yyyy-MM-dd").parse(setStartDate);
            Date endDate = new SimpleDateFormat("yyyy-MM-dd").parse(setEndDate);

            if("true".equals(specialAreaFlag) && (startDate.getTime() <= date.getTime() && date.getTime()<= endDate.getTime())){
                checkDateSpecial = setStartDateRange;
            }else{
                checkDateSpecial = checkDate;
            }

        } catch (Exception e) {
            e.printStackTrace();
        }
        wapPrepareAddVO.setDefaultText(defaultText);
        wapPrepareAddVO.setMonth(month);
        wapPrepareAddVO.setDay(day);
        wapPrepareAddVO.setSetStartDate(setStartDate);
        wapPrepareAddVO.setSetEndDate(setEndDate);
        wapPrepareAddVO.setSetStartDateRange(setStartDateRange);
        wapPrepareAddVO.setSetEndDateRange(setEndDateRange);
        wapPrepareAddVO.setCheckDateSpecial(checkDateSpecial);
    }

    public ApiResponse getModelInfo(ReqModel<WapReqParamDTO> reqModel){
        WapModelVO wapModelVO = new WapModelVO();
        WapReqParamDTO wapReqParamDTO = reqModel.getBody();
        String riskcode =wapReqParamDTO.getRiskcode().split("-")[0];
        SessionUser sessionUser = getSessionUser();
        Set<String> roles = sessionUser.getRoleAuthorities();
        String platformcode = "";
        if(roles.stream().anyMatch(item -> item.substring(1, 3).equals("026"))){
            platformcode = "WPE000003";
        }else if("ZFO".equals(riskcode)){
            platformcode = "WPE000002";
        }else{
            platformcode = "WPE000000";
        }
        String comcode = sessionUser.getBelongComcode();
        Uticompany uticompany = uticompanyService.findUticompanyByPK(comcode);
        Map<String,String> baseMap = new HashMap<>();
        baseMap.put("riskcode",riskcode);
        baseMap.put("salearea",uticompany.getProvincecode().trim());
        baseMap.put("comcode",comcode);
        baseMap.put("platformcode",platformcode);
        //省公司查�?
        List<Prpdwapmodel> modelInfoByProvince = wapConfigService.getModelInfoByRiskcode(baseMap, "1");
        //总公司查�?
        List<Prpdwapmodel> modelInfoByBase = wapConfigService.getModelInfoByRiskcode(baseMap, "0");
        if ((null == modelInfoByProvince || modelInfoByProvince.isEmpty()) && (null == modelInfoByBase || modelInfoByBase.isEmpty())) {
            return ApiResponse.checkResult(ResultVO.setValue("checkError","模板数据为空"));
        }
        Uticonfig configs = uticonfigService.findByPKAndValidstatus("1", "startdatetohourflag_"+riskcode, "10000000", "COM");//是否配置起保日期为小�?
        String flagshow ="0";
        if(configs != null && configs.getConfigvalue() !=null && configs.getConfigvalue().indexOf(uticompany.getProvincecode()) != -1 ){
            flagshow = "1";
        }

        Uticonfig configRemark= uticonfigService.findByPKAndValidstatus("1", "WapConfig_remark", "10000000", "COM"); //其它须知，根据地区控制是否支�?
        String remarkflag = "0";
        if(null != configRemark && null != configRemark.getConfigvalue()){
            if(configRemark != null && configRemark.getConfigvalue() !=null && configRemark.getConfigvalue().indexOf(uticompany.getProvincecode()) != -1 ){
                remarkflag = "1";
            }
        }
        //与投保人关系
        List<WapInItVO> insuredIdentityList = prpdnewcodeService.queryCodeInfoByCodeType("InsuredIdentity");
        if("EBH".equals(riskcode)){
            List<WapInItVO> insuredIdentityList2 = new ArrayList<>();
            for(WapInItVO identity :insuredIdentityList){
                String name = identity.getResultName();
                if("本人".equals(name) || "配偶".equals(name) || "其他".equals(name)){
                    insuredIdentityList2.add(identity);
                }
            }
            insuredIdentityList = insuredIdentityList2;
        }
        Uticonfig showHoderConfig= uticonfigService.findByPKAndValidstatus("1", "showHoderFlag", "10000000", "COM"); //是否展示预置投保人信�?
        String showHoderFlag = "N";
        if(null != showHoderConfig &&  StringUtil.isNotBlank(showHoderConfig.getConfigvalue())){
            if(showHoderConfig.getConfigvalue().indexOf(riskcode) != -1 ){
                showHoderFlag = "Y";
            }
        }
        wapModelVO.setBaseModelList(modelInfoByBase);
        wapModelVO.setProvinceModelList(modelInfoByProvince);
        wapModelVO.setFlagshow(flagshow);
        wapModelVO.setRemarkflag(remarkflag);
        wapModelVO.setInsuredIdentityList(insuredIdentityList);
        wapModelVO.setShowHoderFlag(showHoderFlag);

        return ApiResponse.businessOk(wapModelVO);
    }

    public ApiResponse ajaxQueryHandlerInfo(ReqModel<AgentParamDTO> reqModel){
        AgentParamDTO agentParamDTO = reqModel.getBody();
        String comcode = agentParamDTO.getComcode();
        //String agentcode = agentParamDTO.getAgentcode();
        //String newAgentCode = agentManageService.getCheckPrpdagent(comcode, agentcode);
        List<ElfSysUser> sysUsers = staffService.getPrpduserByComcode(comcode);
        if(sysUsers.size()==0)
        {
            return ApiResponse.checkResult(ResultVO.setValue("checkError","未查询到归属业务�?"));
        }
        List<WapInItVO> wapInItVOList = new ArrayList<>();
        for (ElfSysUser sysUser : sysUsers) {
            WapInItVO wapInItVO = new WapInItVO();
            wapInItVO.setResultCode(sysUser.getUserCode());
            wapInItVO.setResultName(sysUser.getUserName());
            wapInItVOList.add(wapInItVO);
        }

        return ApiResponse.businessOk(wapInItVOList);
    }

    public ApiResponse checkClearingInfos(ReqModel<AgentParamDTO> reqModel) {
        ResultVO resultVO = new ResultVO();
        AgentParamDTO agentParamDTO = reqModel.getBody();
        checkClearingInfo(agentParamDTO);
        if (!"success".equals(resultVO.getFlag())) {
            return ApiResponse.checkResult(resultVO);
        }
        if (StringUtils.isNotBlank(agentParamDTO.getCombineSaleRisk())) {
            for (String riskCode : agentParamDTO.getCombineSaleRisk().split(",")) {
                agentParamDTO.setRiskCode(riskCode);
                resultVO = checkClearingInfo(agentParamDTO);
                if (!"success".equals(resultVO.getFlag())) {
                    return ApiResponse.checkResult(resultVO);
                }
            }
        }
        resultVO.setFlag("success");
        return ApiResponse.checkResult(resultVO);
    }

        public ResultVO checkClearingInfo(AgentParamDTO agentParamDTO){
        ResultVO resultVO = new ResultVO();
        String comcode = agentParamDTO.getComcode();
        String agentcode = agentParamDTO.getAgentcode();
        String handlerCode = agentParamDTO.getHandlerCode();
        String belongUserCode = agentParamDTO.getBelongUserCode();
        String riskCode = agentParamDTO.getRiskCode();
        //查询分公司代�?  20251127添加根据分公司及险种管控生成二维码拦�?
        String companyCode = null;
        //是否单列�? 默认单列市false
        boolean bFlag = false;
        //单列市验�?
        //优先截取前四位机构号，判断是否单列市
        companyCode = comcode.substring(0,4);
        //判断一下单列市 大连、青岛、宁波、厦门、深�? 2102,3702,3302,3502,4403 1314-河北雄安,3110-上海自贸
        String areaCode = "2102,3702,3302,3502,4403,1314,3110";
        if (areaCode.contains(companyCode)){
            bFlag = true;
        }
        //Wap控制二维码出�?
        String comCodeCheckControl = "comCodeCheckControl" + riskCode + "Wap";
        //校验qyc并且所属机�?  例如大连分公�?
        Uticonfig utiConfigCheck = uticonfigMapper.findByPKAndValidstatus("1",comCodeCheckControl, "00000000", "COM");
        if (utiConfigCheck != null && StringUtils.isNotBlank(comcode)){
            String companyCodeOne = comcode.substring(0,2);
            String companyCodeTwo = comcode.substring(0,4);
            String companyCodeThree = comcode.substring(0,6);
            boolean resFlag = false;
            if (StringUtils.isNotBlank(utiConfigCheck.getConfigvalue())){
                //根据英文逗号截取
                List<String> stringList = Arrays.asList(utiConfigCheck.getConfigvalue().split(","));
                if (!bFlag && stringList.contains(companyCodeOne)){
                    companyCode = companyCodeOne + "000000";
                    resFlag = true;
                }else if (stringList.contains(companyCodeTwo)){
                    companyCode = companyCodeTwo + "0000";
                    resFlag = true;
                }else if (stringList.contains(companyCodeThree)){
                    companyCode = companyCodeThree + "00";
                    resFlag = true;
                }else if (stringList.contains(comcode)){
                    companyCode = comcode;
                    resFlag = true;
                }
            }
            //不存在配置跳过此返回
            if(resFlag){
                //查询机构名称
                Uticompany uticompany = uticompanyMapper.selectByPrimaryKey(companyCode);
                //封装返回参数
                String res = null;
                if (uticompany != null && StringUtils.isNotBlank(uticompany.getComname())){
                    res = uticompany.getComname()+"暂不支持销售此产品";
                }else{
                    res = "归属机构暂不支持销售此产品";
                }
                resultVO.setFlag(res);
                return resultVO;
            }
        }
        //组装PrpdWapConfig对象
        Prpdwapconfig wapconfig = new Prpdwapconfig();
        wapconfig.setAgentcode(agentcode);
        wapconfig.setComcode(comcode);
        wapconfig.setBelongusercode(belongUserCode);
        wapconfig.setRiskcode(riskCode);
        wapconfig.setHandlercode(handlerCode);
        String precheck =  uticonfigService.findByPKAndValidstatus("1", "wapconfig_reprecheck", "10000000", "COM").getConfigvalue().trim();
        if("N".equals(precheck))
        {
            resultVO.setFlag("success");
        }else
        {
            String flag = wapOutService.checkPreClearingInfo(wapconfig);
            resultVO.setFlag(flag);
        }
        return resultVO;
    }

    public ApiResponse findPlanbyriskcode(@RequestBody ReqModel<WapPlanDTO> reqModel){
        WapPlanVO wapPlanVO = new WapPlanVO();
        WapPlanDTO wapPlanDTO = reqModel.getBody();
        String riskcode = StringTools.check(wapPlanDTO.getRiskcode());
        String linkcode = StringTools.check(wapPlanDTO.getLinkcode());
        String sessionId = StringTools.check(wapPlanDTO.getSessionId());
        String queryType = StringTools.check(wapPlanDTO.getQueryType());
        String plancode = StringTools.check(wapPlanDTO.getPlancode());
        String queryPlanType = StringTools.check(wapPlanDTO.getQueryPlanType());
        String num = StringTools.check(wapPlanDTO.getSerialno());

        Page<PrpdwapplantempNew> planInfoD = null;
        Uticonfig combineSaleRisk = uticonfigMapper.findByPKAndValidstatus("1", "wapconfig_combine_sale", "00000000", "COM");
        Uticonfig combineSaleRisk2 = uticonfigMapper.findByPKAndValidstatus("1", "wapconfig_combine_sale2", "00000000", "COM");
        if ((StringUtils.isNotBlank(riskcode) && (Arrays.asList(combineSaleRisk.getConfigvalue().split(",")).contains(riskcode)  || Arrays.asList(combineSaleRisk2.getConfigvalue().split(",")).contains(riskcode) ))
                || "1".equals(wapPlanDTO.getIsAddRisk())) {
            //单方案模�?
            planInfoD = wapConfigService.findPlanInfoE(sessionId, queryType, plancode, wapPlanDTO, riskcode);
        } else {
            //方案分组模式
            planInfoD = wapConfigService.findPlanInfoD(sessionId, queryType, plancode, wapPlanDTO, riskcode);
        }
        List<PrpdwapplantempNew> prpdwapplantempList =  planInfoD.getResult();
        wapConfigService.findPlanClauseInfoD(prpdwapplantempList);

        wapPlanVO.setSessionId(sessionId);
        wapPlanVO.setQueryType(queryType);
        wapPlanVO.setLinkcode(linkcode);
        wapPlanVO.setRiskcode(riskcode);
        wapPlanVO.setQueryPlanType(queryPlanType);
        wapPlanVO.setPlanList(planInfoD.getResult());
        ResModel<WapPlanVO> resModel = ResModel.data(wapPlanVO);
        resModel.setPages(PageUtil.convertToPage(planInfoD));
        return ApiResponse.ok(resModel);
    }

    public ApiResponse savePlantempCopy(@RequestBody ReqModel<WapPlanDTO> reqModel){
        WapPlanDTO reqParamDTO = reqModel.getBody();
        String sessionId = reqParamDTO.getSessionId();
        String plancode = reqParamDTO.getPlancode();
        String selectFlag = reqParamDTO.getSelectFlag();
        String nickname = reqParamDTO.getNickname();
        String planSort = reqParamDTO.getPlanSort();
        String dimensionremark = reqParamDTO.getDimensionremark();
        if("Y".equals(selectFlag)){
            selectFlag ="1";
        }else{
            selectFlag ="0";//不选择该方�?
            nickname = "";//既然没选这个方案，那就把方案别称去掉吧
            planSort = "";
        }
        ApiResponse apiResponse = wapConfigService.updatePrpdwapplantemp(sessionId, plancode, selectFlag, nickname, planSort,dimensionremark);
        return apiResponse;
    }

    public ApiResponse savePlantempCopyEBI(@RequestBody ReqModel<WapPlanDTO> reqModel){
        WapPlanDTO reqParamDTO = reqModel.getBody();
        String sessionId = reqParamDTO.getSessionId();
        ApiResponse apiResponse = wapConfigService.updatePrpdwapplantempEBI(sessionId,"EBI");
        return apiResponse;
    }

    public ApiResponse setNickName(@RequestBody ReqModel<WapPlanDTO> reqModel){
        WapPlanDTO reqParamDTO = reqModel.getBody();
        String sessionid = reqParamDTO.getSessionId();
        String nickName = reqParamDTO.getNickname();
        String planSort = reqParamDTO.getPlanSort();
        String planinfo = reqParamDTO.getPlancode();
        String planSortflag = reqParamDTO.getPlanSortflag();
        String riskCode = reqParamDTO.getRiskcode();
        String dimensionremark = reqParamDTO.getDimensionremark();
        String plangroupcode = reqParamDTO.getPlangroupcode();
        String comcode = reqParamDTO.getComcode();
        ApiResponse apiResponse = new ApiResponse();
        ResultVO resultVO = new ResultVO();
        if ("1".equals(planSortflag)){
            apiResponse = wapConfigService.setPlanSort(sessionid, planinfo,planSort);
        } else if ("2".equals(planSortflag)) {
            boolean area = false;
            Uticonfig uticonfig = uticonfigMapper.findByPKAndValidstatus("1", "dimensionremark", "10000000", "COM");
            String extend1 = uticonfig.getExtend1();
            Uticompany uticompanyByPK = uticompanyMapper.findUticompanyByPK(comcode);
            for (String s : extend1.split(",")) {
                if (uticompanyByPK.getProvincecode().equals(s)) {
                    area = true;
                }
            }
            if (("ZID".equals(reqModel.getBody().getRiskcode())
                    || "ZDB".equals(reqModel.getBody().getRiskcode())
                    || "ECD".equals(reqModel.getBody().getRiskcode())
                    || "EEW".equals(reqModel.getBody().getRiskcode())) && area) {
                List<String> strings = prpdplanMapper.checkDimensionremark(planinfo.split("_")[0],planinfo.split("_")[1], sessionid,comcode);
                if (null != strings) {
                    for (String string : strings) {
                        if (!"02".equals(string)) {
                            return ApiResponse.checkResult(ResultVO.setValue("error","方案组中存在非年方案，不能配置“投保年�?"));
                        }
                    }
                }
                apiResponse = wapConfigService.setDimensionRemark(sessionid, planinfo,dimensionremark);
            } else if("ECL".equals(reqModel.getBody().getRiskcode())){
                apiResponse = wapConfigService.setDimensionRemark(sessionid, planinfo,dimensionremark);
            } else {
                return ApiResponse.checkResult(ResultVO.setValue("noZID","该方案组不允许配置投保年�?"));
            }


        } else{//方案别称
            if("".equals(nickName)){
                return ApiResponse.checkResult(ResultVO.setValue("checkError","名称不能为空"));
            }else if(getStrLengths(nickName)>120 || getChineseLength(nickName)>50){
                return ApiResponse.checkResult(ResultVO.setValue("checkError","长度违规:中文不能超过50,英文不能超过120"));
            }else {
                int count = wapConfigService.findCount(sessionid, planinfo, nickName,riskCode);
                if (count > 0){
                    return ApiResponse.checkResult(ResultVO.setValue("theSameNickname","名称重复"));
                }
            }
            apiResponse = wapConfigService.setNickName(sessionid, planinfo,nickName,dimensionremark);
        }

        return apiResponse;
    }

    public ApiResponse savePlanCopy(@RequestBody ReqModel<WapPlanDTO> reqModel){
        ResultVO resultVO = new ResultVO();
        try{
            WapPlanDTO reqParamDTO = reqModel.getBody();
            SessionUser sessionUser = getSessionUser();
            String sessionId = reqParamDTO.getSessionId();
            String riskcode = reqParamDTO.getRiskcode();
            String comcode = sessionUser.getBelongComcode();
            //Set<String> roleCodeList = sessionUser.getRoleAuthorities();
            //String displayplan = reqParamDTO.getDisplayplan(); //区域或者总版方案
            String plancodeSortStr = reqParamDTO.getPlancodeSortStr(); //出单方案_出单序号

            Uticompany uticompany = uticompanyService.findUticompanyByPK(comcode);
            String provincecode = uticompany.getProvincecode(); //省机�?

            //校验方案别称是否为空、非法、长度校�?,重复校验�?
            String plancodeNickNameStr = reqParamDTO.getPlancodeNickNameStr();
            if("".equals(plancodeNickNameStr)){
                resultVO.setFlag("plansError");
                resultVO.setMessage("请选择方案");
                return ApiResponse.checkResult(resultVO);
            }
            String[] planNickNameObj = plancodeNickNameStr.split(",");
            String nickName = "";
            List<String> nickNameList = new ArrayList<String>();
            for(int i = 0; i < planNickNameObj.length; i++){
                if(planNickNameObj[i].split("_").length <= 1){
                    String errormsg = planNickNameObj[i].split("_")[0]+"组方案，产品别称必录，请输入产品别称�?";
                    resultVO.setFlag("plansError");
                    resultVO.setMessage(errormsg);
                    return ApiResponse.checkResult(resultVO);
                }
                nickName = planNickNameObj[i].split("_")[1];
                if("".equals(nickName)){//校验是否为空�?
                    String errormsg = planNickNameObj[i].split("_")[0]+"组方案，产品别称必录，请输入产品别称�?";
                    resultVO.setFlag("plansError");
                    resultVO.setMessage(errormsg);
                    return ApiResponse.checkResult(resultVO);
                }
                if(getStrLengths(nickName)>120 || getChineseLength(nickName)>50){//校验长度
                    String errormsg = planNickNameObj[i].split("_")[0]+"组方案，别称不能超过120个字符或�?50个汉字！";
                    resultVO.setFlag("plansError");
                    resultVO.setMessage(errormsg);
                    return ApiResponse.checkResult(resultVO);
                }
                if(nickNameList.contains(nickName)){//校验重复
                    String errormsg = planNickNameObj[i].split("_")[0]+"组方案，别称重复�?";
                    resultVO.setFlag("plansError");
                    resultVO.setMessage(errormsg);
                    return ApiResponse.checkResult(resultVO);
                }
                nickNameList.add(nickName);
            }

            String[] planSortObj = plancodeSortStr.split(",");
            String planSort = "";
            List<String> planSortList = new ArrayList<String>();
            for(int i = 0; i < planSortObj.length; i++){
                if(planSortObj[i].split("_").length <= 1){
                    String errormsg = planSortObj[i].split("_")[0]+"组方案，出单序号，请输入出单序号�?";
                    resultVO.setFlag("plansError");
                    resultVO.setMessage(errormsg);
                    return ApiResponse.checkResult(resultVO);
                }
                planSort = planSortObj[i].split("_")[1];
                if("".equals(planSort)){//校验是否为空�?
                    String errormsg = planSortObj[i].split("_")[0]+"组方案，出单序号，请输入出单序号�?";
                    resultVO.setFlag("plansError");
                    resultVO.setMessage(errormsg);
                    return ApiResponse.checkResult(resultVO);
                }
                if(planSortList.contains(planSort)){//校验重复
                    String errormsg = planSortObj[i].split("_")[0]+"组方案，出单序号重复�?";
                    resultVO.setFlag("plansError");
                    resultVO.setMessage(errormsg);
                    return ApiResponse.checkResult(resultVO);
                }
                planSortList.add(planSort);
            }
            //获取到所有已经选择的方�?
            List<PrpdwapplantempNew> prpdwapplantemps = wapConfigService.queryPrpdwapplantempBySessionid(sessionId,riskcode);

            //江苏地区职场营销是否需要校�?
            String  configureComcode="";
            /*if(roleCodeList.stream().anyMatch(item -> item.substring(1, 3).equals("026")) && "1".equals(displayplan)){
                configureComcode =  uticonfigService.findByPKAndValidstatus(displayplan, "check_riskcode_comcode", "10000000", riskcode).getRemark().trim();
            }*/
            String controlNum = "";
            //方案最大条数限制开�?
            //if(riskcode.equals("ZFO")){
            if("ZFO".equals(riskcode) || "EAS".equals(riskcode)|| "EBU".equals(riskcode)){
                controlNum =  uticonfigService.findByPKAndValidstatus("1", "wapPlan_Control", "10000000", riskcode).getConfigvalue().trim();
            }else if(provincecode.equals(configureComcode)){
                controlNum =  uticonfigService.findByPKAndValidstatus("1", "wapPlan_Control", "10000000", riskcode).getConfigvalue().trim();
            }else{
                controlNum =  uticonfigService.findByPKAndValidstatus("1", "wapPlan_Control", "10000000", "COM").getConfigvalue().trim();
            }
            if(CollectionUtil.isNotEmpty(prpdwapplantemps)) {
                //过滤没选中的方�?
                prpdwapplantemps = prpdwapplantemps.stream().filter(temps -> !"".equals(StringTools.check(temps.getPlansort()))).collect(Collectors.toList());
                if (null != prpdwapplantemps && prpdwapplantemps.size() > Integer.parseInt(controlNum)) {
                    resultVO.setFlag("errorNum");
                    resultVO.setMessage("方案最大条数为:" + controlNum + "�?");
                    return ApiResponse.checkResult(resultVO);
                }
            }
            //校验医疗险是否配置给付比例信�?
            String errorPlancode="";
            String paymentSwitch =  uticonfigService.findByPKAndValidstatus("1", "downplanbasic_switch", "10000000", "COM").getConfigvalue().trim();
            if(paymentSwitch.equals("Y")){
                if(riskcode.equals("EAS") ||riskcode.equals("ECG") || riskcode.equals("EGA")|| riskcode.equals("EBU")){
                    //校验选择的方案是否配置给付比例信�?
                    errorPlancode = wapConfigService.checkIsExistsPayment(sessionId,comcode);
                    if(errorPlancode.length()>0){
                        errorPlancode = errorPlancode.substring(1);
                        if(errorPlancode.length() > 53){
                            errorPlancode = errorPlancode.substring(0,53)+"�?";
                        }
                        resultVO.setFlag("paymentnone");
                        resultVO.setMessage(errorPlancode);
                        return ApiResponse.checkResult(resultVO);
                    }
                }
            }
            wapConfigService.confirmEditPlan(sessionId);
        }catch (Exception e){
            e.printStackTrace();
            return ApiResponse.fail(BusinessStatus.ERROR,e);
        }
        resultVO.setFlag("success");
        resultVO.setMessage("");
        return ApiResponse.businessOk(resultVO);
    }


    public ApiResponse checkBelongUser(@RequestBody ReqModel<UserParamDTO> reqModel){
        UserParamDTO userParamDTO = reqModel.getBody();
        String userCode = userParamDTO.getUserCode();
        List<String> list = wapConfigService.checkBelongUser(userCode);
        ResultVO resultVO = new ResultVO();
        if(null == list || list.isEmpty() || list.size() == 0){
            resultVO.setFlag("isNull");
        }else {
            resultVO.setFlag(list.get(0));
        }
        return ApiResponse.businessOk(resultVO);
    }

    public ApiResponse checkValidPlan(@RequestBody ReqModel<WapReqParamDTO> reqModel){
        WapReqParamDTO wapReqParamDTO = reqModel.getBody();
        String sessionId = wapReqParamDTO.getSessionid();
        String linkcode = wapReqParamDTO.getLinkcode();
        String riskcode = wapReqParamDTO.getRiskcode();
        String isDefaultDateFlag = wapReqParamDTO.getIsDefaultDateFlag();

        List<PlanResultVO> list = wapConfigService.getValidPlan(sessionId, linkcode, riskcode);
        ResultVO resultVO = new ResultVO();
        if(CollectionUtils.isNotEmpty(list)){
            Uticonfig combineSaleRisk = uticonfigMapper.findByPKAndValidstatus("1", "wapconfig_combine_sale", "00000000", "COM");
            Uticonfig combineSaleRisk2 = uticonfigMapper.findByPKAndValidstatus("1", "wapconfig_combine_sale2", "00000000", "COM");
            if (("ECD".equals(riskcode) || "ECE".equals(riskcode) || "ECL".equals(riskcode)  || "EEW".equals(riskcode)  || "LCJ".equals(riskcode)|| "ZKF".equals(riskcode) || ("JAB".equals(riskcode) && "1".equals(isDefaultDateFlag)))
                    && !combineSaleRisk.getConfigvalue().contains(riskcode)
                    && !combineSaleRisk2.getConfigvalue().contains(riskcode) ) {
                Map<String, String> map=new HashMap<String, String>();
                Map<Integer, Integer> mapD=new HashMap<Integer, Integer>();
                Map<Integer, Integer> mapY=new HashMap<Integer, Integer>();
                String periodInsureddate = wapReqParamDTO.getPeriodInsureddate();//学幼险保�?
                String param = wapReqParamDTO.getParam();//学幼险保�?
                if ("1".equals(param) || "1".equals(isDefaultDateFlag)) {//是否校验方案区间与保�?
                    if (null != periodInsureddate && !periodInsureddate.isEmpty()) {
                        String dateString=(periodInsureddate.equals("3")?"一个月":(periodInsureddate.equals("4")?"两个�?":(periodInsureddate.equals("1")?"半年":"一�?")));
                        if ("5".equals(periodInsureddate)){//两年
                            dateString = "两年";
                        }
                        for (PlanResultVO obj : list) {
                            if (!"(1)".equals(obj.getLcode())) {
                                resultVO.setMessage(riskcode+"产品：所选各方案保期不同或方案保期与固定选择�?" + dateString + "不相符，请重新调�?");
                                return ApiResponse.checkResult(resultVO);
                            }
                            if (null != obj.getDimensionRemark() && !obj.getDimensionRemark().isEmpty() && null != obj.getDimensions() && !obj.getDimensions().isEmpty()) {
                                String dimensionremark = obj.getDimensionRemark();
                                String dimensions = obj.getDimensions();
                                String max = dimensions.substring(dimensions.length() / 2);//最大�?
                                int mid = Integer.valueOf(max);//保期
                                if ("01".equals(dimensionremark)) {//�?
                                    mapD.put(mid, 1);
                                    if (29 < mid && mid < 40) {//一�?
                                        if (!"3".equals(periodInsureddate)) {
                                            resultVO.setMessage(riskcode+"产品：所选各方案保期不同或方案保期与固定选择�?" + dateString + "不相符，请重新调�?");
                                            return ApiResponse.checkResult(resultVO);
                                        }
                                    } else if (59 < mid && mid < 70) {//两月
                                        if (!"4".equals(periodInsureddate)) {
                                            resultVO.setMessage(riskcode+"产品：所选各方案保期不同或方案保期与固定选择�?" + dateString + "不相符，请重新调�?");
                                            return ApiResponse.checkResult(resultVO);
                                        }
                                    } else if (179 < mid && mid < 190) {//半年
                                        if (!"1".equals(periodInsureddate)) {
                                            resultVO.setMessage(riskcode+"产品：所选各方案保期不同或方案保期与固定选择�?" + dateString + "不相符，请重新调�?");
                                            return ApiResponse.checkResult(resultVO);
                                        }
                                    } else if (359 < mid && mid < 370) {//一�?
                                        if (!"2".equals(periodInsureddate)) {
                                            resultVO.setMessage(riskcode+"产品：所选各方案保期不同或方案保期与固定选择�?" + dateString + "不相符，请重新调�?");
                                            return ApiResponse.checkResult(resultVO);
                                        }
                                    } else if (719 < mid && mid < 730) { //两年
                                        if (!"5".equals(periodInsureddate)) {
                                            resultVO.setMessage(riskcode+"产品：所选各方案保期不同或方案保期与固定选择�?" + dateString + "不相符，请重新调�?");
                                            return ApiResponse.checkResult(resultVO);
                                        }
                                    } else {//除此以外的，全不可用
                                        resultVO.setMessage(riskcode+"产品：所选各方案保期不同或方案保期与固定选择�?" + dateString + "不相符，请重新调�?");
                                        return ApiResponse.checkResult(resultVO);
                                    }
                                } else if ("02".equals(dimensionremark)) {//�?
                                    mapY.put(mid, 2);
                                    if (1 == mid) {//一�?
                                        if (!"2".equals(periodInsureddate)) {
                                            resultVO.setMessage(riskcode+"产品：所选各方案保期不同或方案保期与固定选择�?" + dateString + "不相符，请重新调�?");
                                            return ApiResponse.checkResult(resultVO);
                                        }
                                    } else if (2 == mid) {
                                        if (!"5".equals(periodInsureddate)) {
                                            resultVO.setMessage(riskcode+"产品：所选各方案保期不同或方案保期与固定选择�?" + dateString + "不相符，请重新调�?");
                                            return ApiResponse.checkResult(resultVO);
                                        }
                                    } else {//除此以外的，全不可用
                                        resultVO.setMessage(riskcode+"产品：所选各方案保期不同或方案保期与固定选择�?" + dateString + "不相符，请重新调�?");
                                        return ApiResponse.checkResult(resultVO);
                                    }
                                } else {//除此以外的，全不可用
                                    resultVO.setMessage(riskcode+"产品：所选各方案保期不同或方案保期与固定选择�?" + dateString + "不相符，请重新调�?");
                                    return ApiResponse.checkResult(resultVO);
                                }
                            } else {
                                resultVO.setMessage(riskcode+"产品：所选各方案保期不同或方案保期与固定选择�?" + dateString + "不相符，请重新调�?");
                                return ApiResponse.checkResult(resultVO);
                            }
                        }
                        if ((!mapY.isEmpty() && !mapD.isEmpty())) {
                            resultVO.setMessage(riskcode+"产品：所选各方案保期不同或方案保期与固定选择�?" + dateString + "不相符，请重新调�?");
                            return ApiResponse.checkResult(resultVO);
                        }
                        if(mapD.isEmpty() && mapY.size() != 1){
                            resultVO.setMessage(riskcode+"产品：所选各方案保期不同或方案保期与固定选择�?" + dateString + "不相符，请重新调�?");
                            return ApiResponse.checkResult(resultVO);
                        }
                        if(mapY.isEmpty() && mapD.size() != 1){
                            resultVO.setMessage(riskcode+"产品：所选各方案保期不同或方案保期与固定选择�?" + dateString + "不相符，请重新调�?");
                            return ApiResponse.checkResult(resultVO);
                        }
                    }
                }
            }
            resultVO.setFlag("success");
            return ApiResponse.businessOk(resultVO);
        }else {
            resultVO.setFlag("error");
            resultVO.setMessage("请为该链接配置有效的方案");
            return ApiResponse.checkResult(resultVO);
        }
    }

    public ApiResponse checkPlanCommon(@RequestBody ReqModel<WapReqParamDTO> reqModel){
        ResultVO resultVO = new ResultVO();
        WapReqParamDTO reqParamDTO = reqModel.getBody();
        SessionUser sessionUser = getSessionUser();
        String comCode = sessionUser.getBelongComcode();
        String sessionId = reqParamDTO.getSessionid();
        //商团产品不校�?
        Uticonfig groupSwitch= uticonfigService.findByPKAndValidstatus("1", "wap_group_switch", "10000000", "COM");
        String groupSwitchFlag = "Y";
        if(null != groupSwitch && groupSwitch.getConfigvalue().contains(reqParamDTO.getAddproduct())){
            groupSwitchFlag = "N";
        }
        //获取到该产品所有已经选择的方�?
        List<String> planList = new ArrayList<>();
        if (StringUtils.isNotBlank(reqParamDTO.getCombineSaleRisk())) {
            planList = wapConfigService.queryPrpdwapplantempBySessionid(sessionId, reqParamDTO.getAddproduct()).stream().map(PrpdwapplantempNew::getPlancode).collect(Collectors.toList());
        } else {
            planList = wapConfigService.queryPlanListByGroup(sessionId,comCode);
        }
        if("Y".equals(groupSwitchFlag)){//非商团校�?
            Uticonfig lifeSwitch= uticonfigService.findByPKAndValidstatus("1", "wap_life_switch", "10000000", "COM");
            if(null != lifeSwitch && "Y".equals(lifeSwitch.getConfigvalue())){
                if(reqParamDTO.getAddproduct().startsWith("E") || reqParamDTO.getAddproduct().startsWith("W") || reqParamDTO.getAddproduct().startsWith("L")){
                    for (String plancode : planList) {
                        boolean plantypeflag = planCommonService.queryPlantypeBycode(plancode);
                        boolean planInternetflag = planCommonService.queryInternetplanBycode(plancode);
                        if (plantypeflag && planInternetflag){
                            resultVO.setFlag("error");
                            resultVO.setMessage(reqParamDTO.getAddproduct() + "产品：该链接包含互联网方案，暂不允许分享");
                            return ApiResponse.checkResult(resultVO);
                        }
                        if (plantypeflag && !planInternetflag){
                            if(null == reqParamDTO.getAddbelonguserphone() || "".equals(reqParamDTO.getAddbelonguserphone())){
                                resultVO.setFlag("error");
                                resultVO.setMessage(reqParamDTO.getAddproduct() + "产品：商团险产品配置非互联网方案时，归属业务员手机号不能为空");
                                return ApiResponse.checkResult(resultVO);
                            }
                        }
                    }
                }
            }
        }else{//商团校验
            for (String plancode : planList) {
                boolean plantypeflag = planCommonService.queryPlantypeBycode(plancode);
                boolean planInternetflag = planCommonService.queryInternetplanBycode(plancode);
                if (plantypeflag && !planInternetflag){
                    if(null == reqParamDTO.getAddbelonguserphone() || "".equals(reqParamDTO.getAddbelonguserphone())){
                        resultVO.setFlag("error");
                        resultVO.setMessage(reqParamDTO.getAddproduct() + "产品：商团险产品配置非互联网方案时，归属业务员手机号不能为空");
                        return ApiResponse.checkResult(resultVO);
                    }
                }
                if (plantypeflag && planInternetflag){
                    resultVO.setFlag("isInternetplan");
                    return ApiResponse.checkResult(resultVO);
                }
            }
        }
        if (planList == null|| planList.isEmpty()){
            resultVO.setFlag("success");
            return ApiResponse.businessOk(resultVO);
        }
        String rationcount = reqParamDTO.getRationcount();
        int fenshu = Integer.parseInt(rationcount.trim());
        List<Map<String, Object>> planInfo = planCommonService.getPlanInfo(planList);
        int maxCountInt = 0;
        if (null!=planInfo && !planInfo.isEmpty() && StringUtils.isBlank(reqParamDTO.getCombineSaleRisk())) {
            Map<String, Object> planAndMaxCount = planInfo.get(0);
            if (null!=planAndMaxCount||0!= Objects.requireNonNull(planAndMaxCount).size()) {
                String maxcount = String.valueOf(planAndMaxCount.get("maxcount"));
                String s = maxcount.trim();
                try {
                     maxCountInt = Integer.parseInt(s);
                } catch (NumberFormatException e) {

                    e.printStackTrace();
                }
                if (maxCountInt<fenshu){
                    String specificKey = "plancode";
                    Object value = planAndMaxCount.get(specificKey);
                    resultVO.setFlag("error");
                    resultVO.setMessage("链接中配置的最高投保份数超�?"+value+"的最大份数�?");
                    return ApiResponse.checkResult(resultVO);
                }
            }
        }
        //绑定销售产品校�?
        if(StringUtils.isNotBlank(reqParamDTO.getCombineSaleRisk()) && !"combine".equals(reqParamDTO.getCombineSaleRisk())){
            reqParamDTO.setAddproduct(reqParamDTO.getCombineSaleRisk());
            reqParamDTO.setCombineSaleRisk("combine");
            reqModel.setBody(reqParamDTO);
            return checkPlanCommon(reqModel);
        }
        resultVO.setFlag("success");
        return ApiResponse.businessOk(resultVO);




    }

    public ApiResponse queryLinkinit(ReqModel<WapReqParamDTO> reqModel)
    {
        String handlercode = reqModel.getBody().getHandlercode();
        log.info("准备批量更新二维码归属业务员的归属机�?");
        SessionUser sessionUser = getSessionUser();
        List<ElfSysUser> sysUsers = commonService.queryHandlercode(sessionUser.getBelongComcode());
        LinkInItVO linkInItVO = new LinkInItVO();
        linkInItVO.setTexthandlercode(handlercode);
        linkInItVO.setUserList(sysUsers);
        if (null != handlercode && !"".equals(handlercode)){
            linkInItVO.setIsqueryBranch("1");
        }

        return ApiResponse.businessOk(linkInItVO);
    }

    public ApiResponse queryLinkTobatch(ReqModel<WapReqParamDTO> reqModel)
    {
        String handlercode = reqModel.getBody().getHandlercode();
        String branchflag = reqModel.getBody().getBranchflag();
        log.info("准备批量更新二维码归属业务员的归属机�?");
        SessionUser sessionUser = getSessionUser();
        String comCode = sessionUser.getBelongComcode();	//登录用户所在机构代�?
        Page<LinkInfoVO> LinkInfoVOList = wapConfigService.findLinkInfoTobatch(reqModel.getBody(), sessionUser);
        List<ElfSysUser> sysUsers = commonService.queryHandlercode(comCode);
        LinkTobatchVO linkTobatchVO = new LinkTobatchVO();
        linkTobatchVO.setLinkInfoVOS(LinkInfoVOList);
        linkTobatchVO.setUserList(sysUsers);
        linkTobatchVO.setTexthandlercode(handlercode);
        linkTobatchVO.setCheckDivId("1");
        linkTobatchVO.setCheckDivId(branchflag);
        ResModel resModel = ResModel.data(linkTobatchVO);
        resModel.setPages(PageUtil.convertToPage(LinkInfoVOList));
        return ApiResponse.ok(resModel);
    }

    @Transactional(transactionManager="shardingTransactionManager")
    public ApiResponse updateLinkByBatch(@RequestBody ReqModel<WapReqParamDTO> reqModel){
        LinkResultVO linkResultVO = new LinkResultVO();
        log.info("开始批量更新出单网点归属业务员的归属机�?");
        SessionUser sessionUser = getSessionUser();
        String linkcodes = reqModel.getBody().getLinkcodes();
        String handlercode = reqModel.getBody().getHandlercode();
        String[] linkcodeList = linkcodes.split(",");
        String flag = "success";
        int updatecount = 0;//满足修改的网点总数
        int nocount = 0;//不满足修改的网点总数
        String[] agentinfos = new String[2];
        List<CompanyResultVO> comcodeinfos = commonService.checkcomcodebyhandler(handlercode);
        try {
            int allcount = linkcodeList.length;//勾选的网点总数
            //判断是否满足修改，即：是否有对应的渠�?
            List<String> linkscodes = wapConfigService.checkLinkforupdate(linkcodeList);
            updatecount = linkscodes.size();
            nocount = allcount-updatecount;
            if(nocount !=0){
                flag = "exception";
            }
            //满足修改的网点进行修�?
            if(null != linkscodes && linkscodes.size()>0){
                for(int j = 0; j < linkscodes.size(); j++){
                    wapConfigService.updateLinkByBatch(linkscodes.get(j));
                }
            }
            //查询不满足修改的网点需要添加的渠道
            agentinfos = wapConfigService.querynoupdateAgentInfo(linkcodeList,sessionUser.getBelongComcode(),String.valueOf(comcodeinfos.get(0).getBelongComCode()));

        } catch (Exception e) {
            e.printStackTrace();
            return ApiResponse.fail(BusinessStatus.ERROR,e);
        }
        linkResultVO.setFlag(flag);
        linkResultVO.setUpdatecount(Integer.toString(updatecount));
        linkResultVO.setNocount(Integer.toString(nocount));
        linkResultVO.setComcode(comcodeinfos.get(0).getBelongComCode());
        linkResultVO.setComcname(comcodeinfos.get(0).getComName());
        linkResultVO.setAgentinfos1(agentinfos[0]);
        linkResultVO.setAgentinfos2(agentinfos[1]);

        return ApiResponse.businessOk(linkResultVO);
    }

    public ApiResponse alertWapConfigStatus(@RequestBody ReqModel<WapReqParamDTO> reqModel){
        WapStatusVO wapStatusVO = new WapStatusVO();
        WapReqParamDTO reqModelBody = reqModel.getBody();
        String uuid = reqModelBody.getUuid();
        String status = reqModelBody.getStatus();
        String flag = "success";
        wapConfigService.updateWapConfigStatus(uuid, status, getSessionUser());
        WapStatusVO wapConfigById = wapConfigService.getWapConfigById(uuid);

        String validstatus = "";
        String operatetimeforhis = "";

        if(wapConfigById==null)
        {
            flag = "error";
        }else
        {
            validstatus = String.valueOf(wapConfigById.getValidstatus());
            operatetimeforhis = String.valueOf(wapConfigById.getOperatetimeforhis());

            //e2c修改有效中通重新推�?
            try {
                Uticonfig utiConfig =  uticonfigService.findByPKAndValidstatus("1", "wapconfig_e2c_risk", "10000000", "COM");
                String riskContains = null == utiConfig?"":utiConfig.getConfigvalue().trim();
                if(riskContains.contains(String.valueOf(wapConfigById.getRiskcode()))){
                    CommonReturn common = new CommonReturn();
                    String returnMsg = wapOutService.sendConfigInfo(uuid,common);
                    if(!"success".equals(returnMsg)){
                        flag = "error";
                    }
                }
            }catch(Exception e){
                e.printStackTrace();
                flag = "error";
            }
        }

        if(!"success".equals(flag)){
            if("1".equals(status)){
                wapConfigService.updateWapConfigStatus(uuid, "0", getSessionUser());
            }else if("0".equals(status)){
                wapConfigService.updateWapConfigStatus(uuid, "1", getSessionUser());
            }
        }
        // 车渠标识为是则推送车�?
        if ("CAR_AGENT".equals(getSessionUser().getLoginsource())) {
            Prpdwapconfig prpdwapconfig = wapConfigService.getPrpdwapconfigByUuid(uuid);
            String time = new SimpleDateFormat("yymmdd").format(Calendar.getInstance().getTime());    //取时间精确到毫秒
            String random = CommonMethod.getRandomNum(4);    //生成四位随机�?
            String sessionId = getSessionUser().getBelongComcode() + prpdwapconfig.getRiskcode() + req.getSession().getCreationTime() + time + random;  //生成临时ID
            if(!("WPE000003".equals(prpdwapconfig.getPlatformcode()) && "EBN".equals(prpdwapconfig.getRiskcode()) && "0".equals(prpdwapconfig.getDisplaytype()))){
                String plantype = "common";
                Object[] obj = new Object[]{sessionId,prpdwapconfig.getLinkcode(),prpdwapconfig.getLinkcode(),uticompanyService.findUticompanyByPK(prpdwapconfig.getComcode()).getCountycode(),prpdwapconfig.getRiskcode()};
                if("EBN".equals(prpdwapconfig.getRiskcode()) && "3".equals(prpdwapconfig.getDisplaytype())){ //分等级配置方�?
                    plantype = "degree";
                }
                String servicemanagertype="";
                if(null != prpdwapconfig.getServicemanager() && !"".equals(prpdwapconfig.getServicemanager())){
                    ElifeServicemanager elifeServicemanager = commonService.queryServiceManagerByCode(prpdwapconfig.getServicemanager());
                    if(null !=elifeServicemanager){ //获取团队类型
                        servicemanagertype = elifeServicemanager.getUserclassificationcode();
                    }
                }
                //获取服务经理团队类型,过滤，组装方�?
                Uticonfig combineSaleRisk = uticonfigMapper.findByPKAndValidstatus("1", "wapconfig_combine_sale", "00000000", "COM");
                Uticonfig combineSaleRisk2 = uticonfigMapper.findByPKAndValidstatus("1", "wapconfig_combine_sale2", "00000000", "COM");
                if (combineSaleRisk.getConfigvalue().contains(prpdwapconfig.getRiskcode())
                        || combineSaleRisk2.getConfigvalue().contains(prpdwapconfig.getRiskcode())) {
                    wapConfigService.prepareCombineWapPlan(obj,plantype,servicemanagertype);
                }else {
                    wapConfigService.prepareWapPlan(obj,plantype,servicemanagertype);
                }
            }
            //北京特殊需�?
            List<PrpdwapconfigUser> linkUser = new ArrayList<>();
            String branchCode = prpdwapconfig.getExtend2();
            if(StringUtil.isNotBlank(branchCode) || "10000000".equals(getSessionUser().getBelongComcode())){
                List<UserInfoVO> list2 = wapConfigService.findUserByLinkcode(prpdwapconfig.getLinkcode());
                if(CollectionUtils.isNotEmpty(list2)){
                    linkUser = list2.stream().map(user -> {
                        PrpdwapconfigUser prpdwapconfigUser = new PrpdwapconfigUser();
                        prpdwapconfigUser.setUsercode(user.getUserCode());
                        prpdwapconfigUser.setUsername(user.getUserName());
                        return prpdwapconfigUser;
                    }).collect(Collectors.toList());
                }
            }
            sendCarAgent(prpdwapconfig, sessionId, linkUser);
        }
        wapStatusVO.setFlag(flag);
        wapStatusVO.setValidstatus(validstatus);
        wapStatusVO.setOperatetimeforhis(operatetimeforhis);

        return ApiResponse.businessOk(wapStatusVO);
    }

    public ApiResponse saveStudentInfoToTemp(ReqModel<WapReqParamDTO> reqModel){
        SaveStaffTempVO saveStaffTempVO = new SaveStaffTempVO();
        WapReqParamDTO reqParamDTO = reqModel.getBody();
        String uuid = reqParamDTO.getUuid();
        String sessionid = reqParamDTO.getSessionid();
        wapConfigService.saveStaffInfoToTemp(sessionid, uuid, "1");

        //查询总人数和总的出错行数
        StaffCountResultVO staffCountResultVO = wapConfigService.queryStaffInfoTempCount(sessionid, "1");
        String totalSize = staffCountResultVO.getTotalSize();
        saveStaffTempVO.setFlag("success");
        saveStaffTempVO.setTotalSize(totalSize);
        saveStaffTempVO.setErrorCount("0");
        return ApiResponse.businessOk(saveStaffTempVO);

    };

    public ApiResponse prepareEditLink(ReqModel<WapReqParamDTO> reqModel){
        PrepareEidtVO prepareEidtVO = new PrepareEidtVO();
        WapReqParamDTO reqParamDTO = reqModel.getBody();
        SessionUser sessionUser = getSessionUser();
        String uuid = reqParamDTO.getUuid();
        String checkDate = new SimpleDateFormat("yyyy-MM-dd").format(Calendar.getInstance().getTime());
        String comcode = sessionUser.getBelongComcode();
        Prpdcompany prpdcompany = organizationService.findComInfoByCode(comcode);

        Prpdwapconfig prpdwapconfig = wapConfigService.getPrpdwapconfigByUuid(uuid);
        List<PrpdwapconfigCombine> prpdwapconfigCombineList = wapConfigService.getWapConfigCombineByLinkCode(prpdwapconfig.getLinkcode());
        ArrayList<WapConfigCombineDTO> wapConfigCombineDTOS = new ArrayList<>();
        prpdwapconfigCombineList.forEach(p -> {
            WapConfigCombineDTO wapConfigCombineDTO = new WapConfigCombineDTO();
            BeanUtils.copyProperties(p, wapConfigCombineDTO);
            wapConfigCombineDTO.setModelId(p.getModelid());
            wapConfigCombineDTO.setAddPlanType(p.getAddplantype());
            wapConfigCombineDTOS.add(wapConfigCombineDTO);
        });
        //判断是否配置了默认起保日�? 0非默�?/1默认
        if (StringUtils.isNotBlank(prpdwapconfig.getDefaultstartdate())){
            prepareEidtVO.setChangDefaultDate("1");
        }else {
            prepareEidtVO.setChangDefaultDate("0");
        }
        //判断一下班级录入类型，针对历史数据的处�?
        if (StringUtils.isEmpty(prpdwapconfig.getClassflag() )){
            prpdwapconfig.setClassflag("0");
        }
        List<PrpdwapconfigFile> prpdwapconfigFiles = wapConfigService.getPrpdwapconfigfileByUuid(uuid);
        String riskcode = prpdwapconfig.getRiskcode();
        Uticompany utiCompany = uticompanyService.findUticompanyByPK(prpdwapconfig.getComcode());
        String time = new SimpleDateFormat("yymmdd").format(Calendar.getInstance().getTime());    //取时间精确到毫秒
        String random = CommonMethod.getRandomNum(4);    //生成四位随机�?
        String sessionId = sessionUser.getBelongComcode() + riskcode + req.getSession().getCreationTime() + time + random;  //生成临时ID
        List<UserInfoVO> usercodeLists = commonService.getCountyBolongCode(utiCompany.getCountycode());  //县支下的归属出单网点
        String comlevel = prpdcompany.getComlevel();
        List<Prpdagent> belong = new ArrayList<>();
        //查询保单下未退保的保单�?
        List<String> policyList = wapConfigService.getPolicyList(prpdwapconfig.getUuid());
        if(CollectionUtil.isEmpty(policyList)){
            belong = agentManageService.queryBelongs(comlevel,comcode);            //归属渠道
        }
        String specialAreaFlag = "";
        Uticonfig configSpecialArea= uticonfigService.findByPKAndValidstatus("1", "specialArea", utiCompany.getProvincecode(), "COM");
        if(null != configSpecialArea){
            specialAreaFlag = "true";
        }

        String specialAreaDefaultOption = ""; //特殊地区默认选项：默认起保日期可以选择3-1
        Uticonfig configDefaultOption= uticonfigService.findByPKAndValidstatus("1", "specialArea", utiCompany.getProvincecode(), "DOM");
        if(null != configDefaultOption){
            specialAreaDefaultOption = "true";
        }

        String year = new SimpleDateFormat("yyyy").format(Calendar.getInstance().getTime());

        String imgPath = prpdwapconfig.getQrfilepath();
        List<WapInItVO> belongEcgEhbResult = new ArrayList<>();
        List<Uticonfig> treatmentContentOne = new ArrayList<>();
        List<Uticonfig> treatmentContentTwo = new ArrayList<>();
        int countSchool=0;//学校总数
        Prpdwapmodel prpdwapmodel = null;
        SqlSessionFactory sessionFactory = ApplicationContextRegister.getBean("gaussDBSqlSessionFactory",SqlSessionFactory.class);
        SqlSession sqlSession = null;
        try {
            sqlSession = sessionFactory.openSession(ExecutorType.BATCH, false);
            sqlSession.getMapper(PrpdwapplantempNewMapper.class);

            //职场营销EBNdisplaytype�?0的时候，不选方�?
            if(!("WPE000003".equals(prpdwapconfig.getPlatformcode()) && "EBN".equals(prpdwapconfig.getRiskcode()) && "0".equals(prpdwapconfig.getDisplaytype()))){
                String plantype = "common";
                Object[] obj = new Object[]{sessionId,prpdwapconfig.getLinkcode(),prpdwapconfig.getLinkcode(),uticompanyService.findUticompanyByPK(prpdwapconfig.getComcode()).getCountycode(),prpdwapconfig.getRiskcode()};
                if("EBN".equals(prpdwapconfig.getRiskcode()) && "3".equals(prpdwapconfig.getDisplaytype())){ //分等级配置方�?
                    plantype = "degree";
                }
                String servicemanagertype="";
                if(null != prpdwapconfig.getServicemanager() && !"".equals(prpdwapconfig.getServicemanager())){
                    ElifeServicemanager elifeServicemanager = commonService.queryServiceManagerByCode(prpdwapconfig.getServicemanager());
                    if(null !=elifeServicemanager){ //获取团队类型
                        servicemanagertype = elifeServicemanager.getUserclassificationcode();
                        prepareEidtVO.setUserclassificationcode(null ==servicemanagertype?"":servicemanagertype);
                    }
                }
                 //获取服务经理团队类型,过滤，组装方�?
                Uticonfig combineSaleRisk = uticonfigMapper.findByPKAndValidstatus("1", "wapconfig_combine_sale", "00000000", "COM");
                Uticonfig combineSaleRisk2 = uticonfigMapper.findByPKAndValidstatus("1", "wapconfig_combine_sale2", "00000000", "COM");
                if (combineSaleRisk.getConfigvalue().contains(prpdwapconfig.getRiskcode())
                        || combineSaleRisk2.getConfigvalue().contains(prpdwapconfig.getRiskcode())) {
                    wapConfigService.prepareCombineWapPlan(obj,plantype,servicemanagertype);
                }else {
                    wapConfigService.prepareWapPlan(obj,plantype,servicemanagertype);
                }
            }
            prpdwapmodel = wapConfigService.queryModelByModelid(prpdwapconfig.getModelid());  //通过modelid查询模板信息

            Uticonfig config= uticonfigService.findByPKAndValidstatus("1", "salearea_extend", utiCompany.getProvincecode(), "COM");
            if(null != config){
                String salearea_extend =config.getConfigvalue().trim();
                prepareEidtVO.setSaleareaextend(salearea_extend);
            }
            String trucComcode = utiCompany.getProvincecode().substring(0,4);

            belongEcgEhbResult = utibusinessconfigService.findByPKAndValidstatus("1","medicalCode","ELF000000",trucComcode);
            treatmentContentOne = uticonfigService.findByPKAndValidstatusNoComCode("1", "Defaultdateofprotection_ECG_EHB", "COD");
            treatmentContentTwo = uticonfigService.findByPKAndValidstatusNoComCode("1", "Defaultdateofprotection_ECG_EHB", "COQ");

            Uticonfig configTwo= uticonfigService.findByPKAndValidstatus("1", "Defaultdateofprotection_ECD_ECE_ECL", "10000000", "COM");
            if(null != configTwo){
                setStartAndEndRange(configTwo,checkDate,year,specialAreaFlag,prepareEidtVO);
            }
            String schoolinputmodel = prpdwapconfig.getSchoolinputmodel();
            log.info("初始化配置过学校信息�?"+schoolinputmodel);
            if ("1".equals(schoolinputmodel) || "2".equals(schoolinputmodel)) {//获取学校总数
                log.info("初始化配置过学校信息开始sessionId�?"+sessionId);
                try {
                    wapConfigService.saveSchoolInfoToTemp(sessionId, uuid);//从正式表到临时表
                    countSchool = wapConfigService.getSchoolTempCount(sessionId);//获取总数
                } catch (Exception e) {
                    e.printStackTrace();
                }
                log.info("初始化配置过学校信息结束uuid�?"+uuid);
            }
            if ("1".equals(prpdwapconfig.getClassflag())) {//获取班级
                try {
                    wapConfigService.saveClasstempByClass(sessionId, uuid);//从正式表到临时表
                } catch (Exception e) {
                    e.printStackTrace();
                }
            }
            //将预置投保人拷贝到临时表�?
            List<Prpcinsuredtemp> insuredtemps = prpcinsuredtempMapper.queryUsermemory(sessionId,prpdwapconfig.getLinkcode());
            if (CollectionUtils.isNotEmpty(insuredtemps)){
                insuredtemps.forEach(data -> prpdbusinessbelongTempMapper.copyUsermemoryToTemp(data));
            }
            // 批次提交
            sqlSession.commit();
            // 清理缓存, 防止内存溢出
            sqlSession.clearCache();
        }catch (Exception e){
            if (null != sqlSession){
                sqlSession.rollback();
            }
            e.printStackTrace();
        }finally {
            if (null != sqlSession){
                // 清理缓存, 防止内存溢出
                sqlSession.clearCache();
                // 关闭
                sqlSession.close();
            }
        }
        int classCount = 0;
        if (null != prpdwapconfig.getClassscope() && !"".equals(prpdwapconfig.getClassscope())){
            if ("1".equals(prpdwapconfig.getClassflag())){
                classCount = prpdwapconfig.getClassscope().split(",").length;
            }
        }
        String usercodeName = "";         //归属出单网点
        if(null!=prpdwapconfig.getExtend2()&& !"".equals(prpdwapconfig.getExtend2())){
            ElfSysUser usercodes = commonService.findPrpduserByUserCode(prpdwapconfig.getExtend2());
            if(null != usercodes && !"".equals(usercodes)){
                usercodeName = prpdwapconfig.getExtend2()+"-"+usercodes.getUserCode()+"-"+ usercodes.getUserName();
            }
        }

        if("EAS".equals(prpdwapconfig.getRiskcode()) || "ECG".equals(prpdwapconfig.getRiskcode()) ||"EGA".equals(prpdwapconfig.getRiskcode())){
            if(null != prpdwapconfigFiles  &&  prpdwapconfigFiles.size() > 0){
                for(PrpdwapconfigFile prpdwapconfigFile:prpdwapconfigFiles){
                    if("1".equals(String.valueOf(prpdwapconfigFile.getSerialno()))){
                        prepareEidtVO.setFileNameOne(null==prpdwapconfigFile?"":prpdwapconfigFile.getUploadfilename());
                        prepareEidtVO.setFilePathOne(null==prpdwapconfigFile?"":prpdwapconfigFile.getUploadfilepath());
                    }else if("2".equals(String.valueOf(prpdwapconfigFile.getSerialno()))){
                        prepareEidtVO.setFileNameTwo(null==prpdwapconfigFile?"":prpdwapconfigFile.getUploadfilename());
                        prepareEidtVO.setFilePathTwo(null==prpdwapconfigFile?"":prpdwapconfigFile.getUploadfilepath());
                    }else if("3".equals(String.valueOf(prpdwapconfigFile.getSerialno()))){
                        prepareEidtVO.setFileNameThree(null==prpdwapconfigFile?"":prpdwapconfigFile.getUploadfilename());
                        prepareEidtVO.setFilePathThree(null==prpdwapconfigFile?"":prpdwapconfigFile.getUploadfilepath());
                    }
                }
            }
        }

        Uticonfig configs = uticonfigService.findByPKAndValidstatus("1", "startdatetohourflag_"+prpdwapconfig.getRiskcode(), "10000000", "COM");
        if(configs != null){
            String configvalue = configs.getConfigvalue();
            if(configvalue.indexOf(utiCompany.getProvincecode())!= -1 && "1".equals(sessionUser.getBelongComtype())){ //省公司可以修�?
                prepareEidtVO.setStartdatetohourflagshow("1");
            }else if(configvalue.indexOf(utiCompany.getProvincecode())!= -1){
                prepareEidtVO.setStartdatetohourflagshow("2");
            }else{
                prepareEidtVO.setStartdatetohourflagshow("0");
            }
        }else{
            prepareEidtVO.setStartdatetohourflagshow("0");
        }

        //北京特殊需�?
        String branchCode = prpdwapconfig.getExtend2();
        if(StringUtil.isNotBlank(branchCode) || "10000000".equals(sessionUser.getBelongComcode())){
            List<UserInfoVO> list = commonService.findUserByBelongusercode(branchCode);
            prepareEidtVO.setInsurancelist(list);
            List<UserInfoVO> list2 = wapConfigService.findUserByLinkcode(prpdwapconfig.getLinkcode());
            Map<String,Object> insuranceMap = new HashMap<>();
            if(list2.size()>0){
                String val = "";
                for(int i=0;i<list2.size();i++){
                    insuranceMap.put("insurance"+i,list2.get(i).getUserCode());
                    val += list2.get(i).getUserCode() + "-" + list2.get(i).getUserName() + ",";
                }
                val = val.substring(0, val.length()-1);
                prepareEidtVO.setInsuranceInfo(val);
                prepareEidtVO.setInsuranceMap(insuranceMap);
            }
        }
        if("ECD".equals(prpdwapconfig.getRiskcode()) || "ECE".equals(prpdwapconfig.getRiskcode()) ||"ECL".equals(prpdwapconfig.getRiskcode())  ||"EEW".equals(prpdwapconfig.getRiskcode()) ||"LCJ".equals(prpdwapconfig.getRiskcode()) ||"ZKF".equals(prpdwapconfig.getRiskcode())){
            String classscope  = prpdwapconfig.getClassscope();
            String minclassscope  = "1";
            String maxclassscope  = "9999";
            if(null !=classscope && !"".equals(classscope.trim())){
                minclassscope= classscope.split(",")[0];
                if(classscope.split(",").length > 1){
                    maxclassscope = classscope.split(",")[1];
                }else{
                    maxclassscope = "";
                }
            }
            prepareEidtVO.setMinclassscope(minclassscope);
            prepareEidtVO.setMaxclassscope(maxclassscope);
        }
        Uticonfig configRemark= uticonfigService.findByPKAndValidstatus("1", "WapConfig_remark", "10000000", "COM"); 		//其它须知，目前只支持广东地区
        String remarkflag = "0";
        if(null != configRemark && null != configRemark.getConfigvalue()){
            if(configRemark != null && configRemark.getConfigvalue() !=null && configRemark.getConfigvalue().indexOf(utiCompany.getProvincecode()) != -1 ){
                remarkflag = "1";
            }
        }
        //查询渠道类型
        String  agentType = wapConfigService.queryAgenttype(prpdwapconfig.getAgentcode(),prpdwapconfig.getComcode());
        String  newagentcode = wapConfigService.queryNewagentcode(prpdwapconfig.getAgentcode(),prpdwapconfig.getComcode());

        //与投保人关系
        List<WapInItVO> insuredIdentityList = prpdnewcodeService.queryCodeInfoByCodeType("InsuredIdentity");
        if("EBH".equals(riskcode)){
            List<WapInItVO> insuredIdentityList2 = new ArrayList<>();
            for(WapInItVO identity :insuredIdentityList){
                String name = identity.getResultName();
                if("本人".equals(name) || "配偶".equals(name) || "其他".equals(name)){
                    insuredIdentityList2.add(identity);
                }
            }
            insuredIdentityList = insuredIdentityList2;
        }
        prepareEidtVO.setInsuredIdentityList(insuredIdentityList);
        prepareEidtVO.setInsuredIdentityListSize(insuredIdentityList.size());
        //JAB是否固定起保日期
        if ("".equals(prpdwapconfig.getIsdefaultdateflag()) || null == prpdwapconfig.getIsdefaultdateflag()){
            prpdwapconfig.setIsdefaultdateflag("0");
        }
        String serviceManager_switch = uticonfigService.findByUticompany("1", "serviceManager_switch", comcode, "COM");

        PrpdRisk prpdRisk = commonService.getPrpdRiskInfo(prpdwapmodel.getRiskcode());
        prepareEidtVO.setClientrisktype(prpdRisk.getClientrisktype());
        List<WapInItVO> schoolcityList  = null;
        List<WapInItVO> schoolcountryList  = new ArrayList<>();
        List<WapInItVO> schoolprovinceList =   wapConfigService.getAreaProvinceByComcode(prpdwapconfig.getComcode());//根据县支机构获取省地�?
        if(StringUtils.isNotBlank(prpdwapconfig.getSchoolprovince())){ //获取下级地区
            schoolcityList = prpdnewcodeService.queryCodeInfoByUppercodeType("AreaCode" ,prpdwapconfig.getSchoolprovince());
        }else{
            //260204-prpHome存在null处理
            if (schoolprovinceList != null && !schoolprovinceList.isEmpty()){
                schoolcityList = prpdnewcodeService.queryCodeInfoByUppercodeType("AreaCode" ,schoolprovinceList.get(0).getResultCode());
            }
        }
        if (CollectionUtils.isEmpty(schoolcityList) || !schoolcityList.stream().map(WapInItVO::getResultCode).collect(Collectors.toList()).contains(prpdwapconfig.getSchoolcity())) {
            prpdwapconfig.setSchoolcity("");
        }
        if(null != prpdwapconfig.getSchoolcity()){ //获取下级地区
            schoolcountryList = prpdnewcodeService.queryCodeInfoByUppercodeType("AreaCode" ,prpdwapconfig.getSchoolcity());
        }
        if (CollectionUtils.isEmpty(schoolcountryList) || !schoolcountryList.stream().map(WapInItVO::getResultCode).collect(Collectors.toList()).contains(prpdwapconfig.getSchoolcountry())) {
            prpdwapconfig.setSchoolcountry("");
        }
        Uticonfig combineSaleRisk2 = uticonfigMapper.findByPKAndValidstatus("1", "wapconfig_combine_sale2", "00000000", "COM");
        List<String> allAddRisk = Arrays.asList(combineSaleRisk2.getConfigvalue().split(","));
        Map<String, Prpdrisk> riskInfoBatch = prpdriskMapper.getRiskInfoBatch(allAddRisk).stream().collect(Collectors.toMap(Prpdrisk::getRiskcode, p -> p));
        IntStream.range(0, allAddRisk.size()).forEach(i -> allAddRisk.set(i, allAddRisk.get(i) + "-" + riskInfoBatch.get(allAddRisk.get(i)).getRiskcname()));
       /* Uticonfig regularDate2 = uticonfigService.findByPKAndValidstatus("1", "regularDate2Flag", utiCompany.getProvincecode(), "COM");
        String regularDate2Flag = regularDate2 != null ? regularDate2.getConfigvalue().trim() : "0" ;

        prepareEidtVO.setRegularDate2Flag(regularDate2Flag);*/
        Uticonfig showHoderConfig= uticonfigService.findByPKAndValidstatus("1", "showHoderFlag", "10000000", "COM"); //是否展示预置投保人信�?
        String showHoderFlag = "N";
        if(null != showHoderConfig &&  StringUtil.isNotBlank(showHoderConfig.getConfigvalue())){
            if(showHoderConfig.getConfigvalue().indexOf(riskcode) != -1 ){
                showHoderFlag = "Y";
            }
        }
        List<Map<String,String>> unitNatures = piccMSService.queryMSPrpdnewcodeByType("UnitNature");  //单位性质
        List<Prpdcode> industryCodes = prpdcodeMapper.selectByCodetypeAndValid("industryCode","1");  //行业代码
        //查询该省级机构下有效期内支持的固定起保月�?
        List<String> semesterList = wapConfigService.getSemesters(utiCompany.getProvincecode(),new Date());
        prepareEidtVO.setSemesterList(semesterList);
        prepareEidtVO.setSchoolprovinceList(schoolprovinceList);
        prepareEidtVO.setSchoolcityList(schoolcityList);
        prepareEidtVO.setSchoolcountryList(schoolcountryList);
        prepareEidtVO.setYear(year);
        prepareEidtVO.setRemarkflag(remarkflag);
        prepareEidtVO.setBelong(belong);
        prepareEidtVO.setServiceManager_switch(serviceManager_switch);
        prepareEidtVO.setUsercodeLists(usercodeLists);
        prepareEidtVO.setUsercodes(usercodeName);
        prepareEidtVO.setBelongEcgEhb(belongEcgEhbResult);
        prepareEidtVO.setTreatmentContentOne(treatmentContentOne);
        prepareEidtVO.setTreatmentContentTwo(treatmentContentTwo);
        prepareEidtVO.setSessionId(sessionId);
        prepareEidtVO.setPrpdWapConfig(prpdwapconfig);
        prepareEidtVO.setCheckDate(checkDate);
        prepareEidtVO.setImgPath(imgPath);
        prepareEidtVO.setComcode(comcode);
        prepareEidtVO.setUtiCompany(utiCompany);
        prepareEidtVO.setPrpdwapmodel(prpdwapmodel);
        prepareEidtVO.setCountSchool(countSchool);
        prepareEidtVO.setSpecialAreaFlag(specialAreaFlag);
        prepareEidtVO.setSpecialAreaDefaultOption(specialAreaDefaultOption);
        prepareEidtVO.setWapComcode(prpdwapconfig.getComcode());
        prepareEidtVO.setClassCount(classCount);
        prepareEidtVO.setNewagentcode(newagentcode);
        prepareEidtVO.setAgentType(agentType);
        prepareEidtVO.setAllAddRisk(allAddRisk);
        prepareEidtVO.setAddRiskCode(prpdwapconfig.getAddRiskCode());
        prepareEidtVO.setWapConfigCombineList(wapConfigCombineDTOS);

        prepareEidtVO.setShowHoderFlag(showHoderFlag);
        prepareEidtVO.setUnitNatures(unitNatures);
        prepareEidtVO.setIndustryCodes(industryCodes);
        wapConfigService.prepareEditGZSPage(prepareEidtVO,riskcode, prpdwapconfig.getUuid(), sessionId);
        wapConfigService.prepareEditTxtPage(prepareEidtVO,riskcode, prpdwapconfig.getUuid(), sessionId);
        return ApiResponse.businessOk(prepareEidtVO);
    }

    public ApiResponse prepareCopyLink(ReqModel<WapReqParamDTO> reqModel){
        PrepareEidtVO prepareEidtVO = new PrepareEidtVO();
        WapReqParamDTO reqParamDTO = reqModel.getBody();
        SessionUser sessionUser = getSessionUser();
        String uuid = reqParamDTO.getUuid();
        String checkDate = new SimpleDateFormat("yyyy-MM-dd").format(Calendar.getInstance().getTime());
        String comcode = sessionUser.getBelongComcode();
        String usercode = sessionUser.getUserCode();
        Prpdcompany prpdcompany = organizationService.findComInfoByCode(comcode);

        Prpdwapconfig prpdwapconfig = wapConfigService.getPrpdwapconfigByUuid(uuid);
        List<PrpdwapconfigCombine> prpdwapconfigCombineList = wapConfigService.getWapConfigCombineByLinkCode(prpdwapconfig.getLinkcode());
        ArrayList<WapConfigCombineDTO> wapConfigCombineDTOS = new ArrayList<>();
        prpdwapconfigCombineList.forEach(p -> {
            WapConfigCombineDTO wapConfigCombineDTO = new WapConfigCombineDTO();
            BeanUtils.copyProperties(p, wapConfigCombineDTO);
            wapConfigCombineDTO.setModelId(p.getModelid());
            wapConfigCombineDTO.setAddPlanType(p.getAddplantype());
            wapConfigCombineDTOS.add(wapConfigCombineDTO);
        });
        /* 需�? 26197171 2025149214-001 关于开放管理平台“elife二维码“复制时学生险固定起保日期校验的请示
        * 复制二维码时清空固定起保日期和有效起止期，由管理员重新录�? */
        prpdwapconfig.setStartinsureddate(null);
        prpdwapconfig.setStartInsureddateStart(null);
        prpdwapconfig.setStartInsureddateEnd(null);
        //判断是否配置了默认起保日�? 0非默�?/1默认
        if (null!=prpdwapconfig.getDefaultstartdate() && !"".equals(prpdwapconfig.getDefaultstartdate())){
            prepareEidtVO.setChangDefaultDate("1");
        }else {
            prepareEidtVO.setChangDefaultDate("0");
        }
        //判断一下班级录入类型，针对历史数据的处�?
        if (null == prpdwapconfig.getClassflag() || "".equals(prpdwapconfig.getClassflag())){
            prpdwapconfig.setClassflag("0");
        }
        List<PrpdwapconfigFile> prpdwapconfigFiles = wapConfigService.getPrpdwapconfigfileByUuid(uuid);
        String riskcode = prpdwapconfig.getRiskcode();
        Uticompany utiCompany = uticompanyService.findUticompanyByPK(prpdwapconfig.getComcode());
        String time = new SimpleDateFormat("yymmdd").format(Calendar.getInstance().getTime());    //取时间精确到毫秒
        String random = CommonMethod.getRandomNum(4);    //生成四位随机�?
        String sessionId = sessionUser.getBelongComcode() + riskcode + req.getSession().getCreationTime() + time + random;  //生成临时ID
        List<UserInfoVO> usercodeLists = commonService.getCountyBolongCode(utiCompany.getCountycode());  //县支下的归属出单网点
        //String usercodeLists = prepareBelongusercode(usercodeList);

        // 重新生成链接代码
        String groupno = "L" + usercode + time;
        String linkCode = wapConfigService.createMaxno(groupno);

        String specialAreaFlag = "";
        Uticonfig configSpecialArea= uticonfigService.findByPKAndValidstatus("1", "specialArea", utiCompany.getProvincecode(), "COM");
        if(null != configSpecialArea){
            specialAreaFlag = "true";
        }

        String specialAreaDefaultOption = ""; //特殊地区默认选项：默认起保日期可以选择3-1
        Uticonfig configDefaultOption= uticonfigService.findByPKAndValidstatus("1", "specialArea", utiCompany.getProvincecode(), "DOM");
        if(null != configDefaultOption){
            specialAreaDefaultOption = "true";
        }

        String year = new SimpleDateFormat("yyyy").format(Calendar.getInstance().getTime());

        String imgPath = prpdwapconfig.getQrfilepath();
        List<WapInItVO> belongEcgEhbResult = new ArrayList<>();
        List<Uticonfig> treatmentContentOne = new ArrayList<>();
        List<Uticonfig> treatmentContentTwo = new ArrayList<>();
        int countSchool=0;//学校总数
        Prpdwapmodel prpdwapmodel = null;
        SqlSessionFactory sessionFactory = ApplicationContextRegister.getBean("gaussDBSqlSessionFactory",SqlSessionFactory.class);
        SqlSession sqlSession = null;
        try {
            sqlSession = sessionFactory.openSession(ExecutorType.BATCH, false);
            sqlSession.getMapper(PrpdwapschoolTempMapper.class);
            //职场营销EBNdisplaytype�?0的时候，不选方�?
            if(!("WPE000003".equals(prpdwapconfig.getPlatformcode()) && "EBN".equals(prpdwapconfig.getRiskcode()) && "0".equals(prpdwapconfig.getDisplaytype()))){
                String plantype = "common";
                Object[] obj = new Object[]{sessionId,linkCode,prpdwapconfig.getLinkcode(),uticompanyService.findUticompanyByPK(prpdwapconfig.getComcode()).getCountycode(),prpdwapconfig.getRiskcode()};
                if("EBN".equals(prpdwapconfig.getRiskcode()) && "3".equals(prpdwapconfig.getDisplaytype())){ //分等级配置方�?
                    plantype = "degree";
                }
                String servicemanagertype="";
                if(null != prpdwapconfig.getServicemanager() && !"".equals(prpdwapconfig.getServicemanager())){
                    ElifeServicemanager elifeServicemanager = commonService.queryServiceManagerByCode(prpdwapconfig.getServicemanager());
                    if(null !=elifeServicemanager){ //获取团队类型
                        servicemanagertype = elifeServicemanager.getUserclassificationcode();
                        prepareEidtVO.setUserclassificationcode(null ==servicemanagertype?"":servicemanagertype);
                    }
                }
                Uticonfig combineSaleRisk = uticonfigMapper.findByPKAndValidstatus("1", "wapconfig_combine_sale", "00000000", "COM");
                Uticonfig combineSaleRisk2 = uticonfigMapper.findByPKAndValidstatus("1", "wapconfig_combine_sale2", "00000000", "COM");
                if (combineSaleRisk.getConfigvalue().contains(prpdwapconfig.getRiskcode())
                        || combineSaleRisk2.getConfigvalue().contains(prpdwapconfig.getRiskcode())) {
                    wapConfigService.prepareCombineWapPlan(obj,plantype,servicemanagertype);
                }else {
                    wapConfigService.prepareWapPlan(obj,plantype,servicemanagertype);
                }
                if("degree".equals(plantype)){
                    wapConfigService.orderPrpdwapplantempNew(sessionId,riskcode);
                }
            }
            prpdwapmodel = wapConfigService.queryModelByModelid(prpdwapconfig.getModelid());  //通过modelid查询模板信息

            Uticonfig config= uticonfigService.findByPKAndValidstatus("1", "salearea_extend", utiCompany.getProvincecode(), "COM");
            if(null != config){
                String salearea_extend =config.getConfigvalue().trim();
                prepareEidtVO.setSaleareaextend(salearea_extend);
            }
            String trucComcode = utiCompany.getProvincecode().substring(0,4);

            belongEcgEhbResult = utibusinessconfigService.findByPKAndValidstatus("1","medicalCode","ELF000000",trucComcode);
            treatmentContentOne = uticonfigService.findByPKAndValidstatusNoComCode("1", "Defaultdateofprotection_ECG_EHB", "COD");
            treatmentContentTwo = uticonfigService.findByPKAndValidstatusNoComCode("1", "Defaultdateofprotection_ECG_EHB", "COQ");

            Uticonfig configTwo= uticonfigService.findByPKAndValidstatus("1", "Defaultdateofprotection_ECD_ECE_ECL", "10000000", "COM");
            if(null != configTwo){
                setStartAndEndRange(configTwo,checkDate,year,specialAreaFlag,prepareEidtVO);
            }
            String schoolinputmodel = prpdwapconfig.getSchoolinputmodel();
            if ("1".equals(schoolinputmodel) || "2".equals(schoolinputmodel)) {//获取学校总数
                try {
                    wapConfigService.saveSchoolInfoToTemp(sessionId, uuid);//从正式表到临时表
                    countSchool = wapConfigService.getSchoolTempCount(sessionId);//获取总数
                } catch (Exception e) {
                    e.printStackTrace();
                }
            }
            if ("1".equals(prpdwapconfig.getClassflag())) {//获取班级
                try {
                    wapConfigService.saveClasstempByClass(sessionId, uuid);//从正式表到临时表
                } catch (Exception e) {
                    e.printStackTrace();
                }
            }
            //将预置投保人拷贝到临时表�?
            List<Prpcinsuredtemp> insuredtemps = prpcinsuredtempMapper.queryUsermemory(sessionId,prpdwapconfig.getLinkcode());
            if (CollectionUtils.isNotEmpty(insuredtemps)){
                insuredtemps.forEach(data -> prpdbusinessbelongTempMapper.copyUsermemoryToTemp(data));
            }
            // 批次提交
            sqlSession.commit();
            // 清理缓存, 防止内存溢出
            sqlSession.clearCache();
        }catch (Exception e){
            if (null != sqlSession){
                sqlSession.rollback();
            }
            e.printStackTrace();
        }finally {
            if (null != sqlSession){
                // 清理缓存, 防止内存溢出
                sqlSession.clearCache();
                // 关闭
                sqlSession.close();
            }
        }
        int classCount = 0;
        if (null != prpdwapconfig.getClassscope() && !"".equals(prpdwapconfig.getClassscope())){
            if ("1".equals(prpdwapconfig.getClassflag())){
                classCount = prpdwapconfig.getClassscope().split(",").length;
            }
        }
        String usercodeName = "";         //归属出单网点
        if(null!=prpdwapconfig.getExtend2()&& !"".equals(prpdwapconfig.getExtend2())){
            ElfSysUser usercodes = commonService.findPrpduserByUserCode(prpdwapconfig.getExtend2());
            if(null != usercodes && !"".equals(usercodes)){
                usercodeName = prpdwapconfig.getExtend2()+"-"+usercodes.getUserCode()+"-"+ usercodes.getUserName();
            }
        }

        if("EAS".equals(prpdwapconfig.getRiskcode()) || "ECG".equals(prpdwapconfig.getRiskcode()) ||"EGA".equals(prpdwapconfig.getRiskcode()) || "EBU".equals(prpdwapconfig.getRiskcode())){
            if (StringUtils.isNotBlank(prpdwapconfig.getUploadfilepath())) {
                byte[] oldFile = OBSUtils.download(prpdwapconfig.getUploadfilepath());
                String oldFileType = prpdwapconfig.getUploadfilename().substring(prpdwapconfig.getUploadfilename().lastIndexOf(".") + 1);
                String copyPath = OBSUtils.fileUpload(oldFile, oldFileType, "/material/");
                prpdwapconfig.setUploadfilepath(copyPath);

                Uticonfig configRootDirectory= uticonfigService.findByPKAndValidstatus("1", "ftp_title_rootDirectory", "10000000", "COM");
                String ftpPath = commonService.imageUploadFPT(new ByteArrayInputStream(oldFile), prpdwapconfig.getUploadfilename(), "wapLinkMainImg", null, false);
                ftpPath = configRootDirectory.getConfigvalue() + ftpPath;
                int serialNo = prpdwapconfigFileMapper.getSerialnoBySessionid(sessionId);
                prpdwapconfigFileMapper.saveFileTemp(sessionId, serialNo + 1, prpdwapconfig.getRiskcode(), oldFileType, prpdwapconfig.getUploadfilename(), "", ftpPath, new Date(), new Date(), "WAP_MAIN_IMG");
            }

        }

        Uticonfig configs = uticonfigService.findByPKAndValidstatus("1", "startdatetohourflag_"+prpdwapconfig.getRiskcode(), "10000000", "COM");
        if(configs != null){
            String configvalue = configs.getConfigvalue();
            if(configvalue.indexOf(utiCompany.getProvincecode())!= -1 && "1".equals(sessionUser.getBelongComtype())){ //省公司可以修�?
                prepareEidtVO.setStartdatetohourflagshow("1");
            }else if(configvalue.indexOf(utiCompany.getProvincecode())!= -1){
                prepareEidtVO.setStartdatetohourflagshow("2");
            }else{
                prepareEidtVO.setStartdatetohourflagshow("0");
            }
        }else{
            prepareEidtVO.setStartdatetohourflagshow("0");
        }

        //北京特殊需�?
        String branchCode = prpdwapconfig.getExtend2();
        if(StringUtil.isNotBlank(branchCode) || "10000000".equals(sessionUser.getBelongComcode())){
            List<UserInfoVO> list = commonService.findUserByBelongusercode(branchCode);
            prepareEidtVO.setInsurancelist(list);
            List<UserInfoVO> list2 = wapConfigService.findUserByLinkcode(prpdwapconfig.getLinkcode());
            Map<String,Object> insuranceMap = new HashMap<>();
            if(list2.size()>0){
                String val = "";
                for(int i=0;i<list2.size();i++){
                    insuranceMap.put("insurance"+i,list2.get(i).getUserCode());
                    val += list2.get(i).getUserCode() + "-" + list2.get(i).getUserName() + ",";
                }
                val = val.substring(0, val.length()-1);
                prepareEidtVO.setInsuranceInfo(val);
                prepareEidtVO.setInsuranceMap(insuranceMap);
            }
        }
        if("ECD".equals(prpdwapconfig.getRiskcode()) || "ECE".equals(prpdwapconfig.getRiskcode()) ||"ECL".equals(prpdwapconfig.getRiskcode())  || "EEW".equals(prpdwapconfig.getRiskcode()) ||"LCJ".equals(prpdwapconfig.getRiskcode()) ||"ZKF".equals(prpdwapconfig.getRiskcode())){
            String classscope  = prpdwapconfig.getClassscope();
            String minclassscope  = "1";
            String maxclassscope  = "9999";
            if(null !=classscope && !"".equals(classscope.trim())){
                minclassscope= classscope.split(",")[0];
                if(classscope.split(",").length > 1){
                    maxclassscope = classscope.split(",")[1];
                }else{
                    maxclassscope = "";
                }
            }
            prepareEidtVO.setMinclassscope(minclassscope);
            prepareEidtVO.setMaxclassscope(maxclassscope);
        }
        Uticonfig configRemark= uticonfigService.findByPKAndValidstatus("1", "WapConfig_remark", "10000000", "COM"); 		//其它须知，目前只支持广东地区
        String remarkflag = "0";
        if(null != configRemark && null != configRemark.getConfigvalue()){
            if(configRemark != null && configRemark.getConfigvalue() !=null && configRemark.getConfigvalue().indexOf(utiCompany.getProvincecode()) != -1 ){
                remarkflag = "1";
            }
        }
        //查询渠道类型
        String  agentType = wapConfigService.queryAgenttype(prpdwapconfig.getAgentcode(),prpdwapconfig.getComcode());
        String  newagentcode = wapConfigService.queryNewagentcode(prpdwapconfig.getAgentcode(),prpdwapconfig.getComcode());

        //与投保人关系
        List<WapInItVO> insuredIdentityList = prpdnewcodeService.queryCodeInfoByCodeType("InsuredIdentity");
        if("EBH".equals(riskcode)){
            List<WapInItVO> insuredIdentityList2 = new ArrayList<>();
            for(WapInItVO identity :insuredIdentityList){
                String name = identity.getResultName();
                if("本人".equals(name) || "配偶".equals(name) || "其他".equals(name)){
                    insuredIdentityList2.add(identity);
                }
            }
            insuredIdentityList = insuredIdentityList2;
        }
        prepareEidtVO.setInsuredIdentityList(insuredIdentityList);
        prepareEidtVO.setInsuredIdentityListSize(insuredIdentityList.size());

        String comlevel = prpdcompany.getComlevel();
        List<Prpdagent> belong = agentManageService.queryBelongs(comlevel,comcode);            //归属渠道
//        List<UserInfoVO> belonguser = commonService.queryBelongUser(comlevel,comcode,usercode);  //归属业务�?
        List<BeLongResultVO> currentBelong = commonService.queryBelongByAgentcode(comlevel,comcode,prpdwapconfig.getAgentcode());            // 当前产品归属渠道
        String noticeName = utiCompany.getProvincename();

        String serviceManager_switch = uticonfigService.findByUticompany("1", "serviceManager_switch", comcode, "COM");
        PrpdRisk prpdRisk = commonService.getPrpdRiskInfo(prpdwapmodel.getRiskcode());
        prepareEidtVO.setClientrisktype(prpdRisk.getClientrisktype());

        List<WapInItVO> schoolcityList  = null;
        List<WapInItVO> schoolcountryList  = new ArrayList<>();
        List<WapInItVO> schoolprovinceList =   wapConfigService.getAreaProvinceByComcode(prpdwapconfig.getComcode());//根据县支机构获取省地�?
        if(null != prpdwapconfig.getSchoolprovince() && !"".equals(prpdwapconfig.getSchoolprovince()) ){ //获取下级地区
            schoolcityList = prpdnewcodeService.queryCodeInfoByUppercodeType("AreaCode" ,prpdwapconfig.getSchoolprovince());
        }else{
            //260204-prpHome存在null处理
            if (schoolprovinceList != null && !schoolprovinceList.isEmpty()){
                schoolcityList = prpdnewcodeService.queryCodeInfoByUppercodeType("AreaCode" ,schoolprovinceList.get(0).getResultCode());
            }
        }
        if (CollectionUtils.isEmpty(schoolcityList) || !schoolcityList.stream().map(WapInItVO::getResultCode).collect(Collectors.toList()).contains(prpdwapconfig.getSchoolcity())) {
            prpdwapconfig.setSchoolcity("");
        }
        if(null != prpdwapconfig.getSchoolcity()){ //获取下级地区
            schoolcountryList = prpdnewcodeService.queryCodeInfoByUppercodeType("AreaCode" ,prpdwapconfig.getSchoolcity());
        }
        if (CollectionUtils.isEmpty(schoolcountryList) || !schoolcountryList.stream().map(WapInItVO::getResultCode).collect(Collectors.toList()).contains(prpdwapconfig.getSchoolcountry())) {
            prpdwapconfig.setSchoolcountry("");
        }
        Uticonfig combineSaleRisk2 = uticonfigMapper.findByPKAndValidstatus("1", "wapconfig_combine_sale2", "00000000", "COM");
        List<String> allAddRisk = Arrays.asList(combineSaleRisk2.getConfigvalue().split(","));
        Map<String, Prpdrisk> riskInfoBatch = prpdriskMapper.getRiskInfoBatch(allAddRisk).stream().collect(Collectors.toMap(Prpdrisk::getRiskcode, p -> p));
        IntStream.range(0, allAddRisk.size()).forEach(i -> allAddRisk.set(i, allAddRisk.get(i) + "-" + riskInfoBatch.get(allAddRisk.get(i)).getRiskcname()));
       /* Uticonfig regularDate2 = uticonfigService.findByPKAndValidstatus("1", "regularDate2Flag", utiCompany.getProvincecode(), "COM");
        String regularDate2Flag = regularDate2 != null ? regularDate2.getConfigvalue().trim() : "0" ;

        prepareEidtVO.setRegularDate2Flag(regularDate2Flag);*/
        Uticonfig showHoderConfig= uticonfigService.findByPKAndValidstatus("1", "showHoderFlag", "10000000", "COM"); //是否展示预置投保人信�?
        String showHoderFlag = "N";
        if(null != showHoderConfig &&  StringUtil.isNotBlank(showHoderConfig.getConfigvalue())){
            if(showHoderConfig.getConfigvalue().indexOf(riskcode) != -1 ){
                showHoderFlag = "Y";
            }
        }
        List<Map<String,String>> unitNatures = piccMSService.queryMSPrpdnewcodeByType("UnitNature");  //单位性质
        List<Prpdcode> industryCodes = prpdcodeMapper.selectByCodetypeAndValid("industryCode","1");  //行业代码
        //查询该省级机构下有效期内支持的固定起保月�?
        List<String> semesterList = wapConfigService.getSemesters(utiCompany.getProvincecode(),new Date());
        prepareEidtVO.setSemesterList(semesterList);
        prepareEidtVO.setSchoolprovinceList(schoolprovinceList);
        prepareEidtVO.setSchoolcityList(schoolcityList);
        prepareEidtVO.setSchoolcountryList(schoolcountryList);
        prepareEidtVO.setBelong(belong);
//        prepareEidtVO.setBelonguser(belonguser);
        prepareEidtVO.setCurrentBelong(currentBelong);
        prepareEidtVO.setNoticeName(noticeName);

        prepareEidtVO.setYear(year);
        prepareEidtVO.setRemarkflag(remarkflag);
        prepareEidtVO.setServiceManager_switch(serviceManager_switch);
        prepareEidtVO.setUsercodeLists(usercodeLists);
        prepareEidtVO.setUsercodes(usercodeName);
        prepareEidtVO.setBelongEcgEhb(belongEcgEhbResult);
        prepareEidtVO.setTreatmentContentOne(treatmentContentOne);
        prepareEidtVO.setTreatmentContentTwo(treatmentContentTwo);
        prepareEidtVO.setSessionId(sessionId);
        prepareEidtVO.setPrpdWapConfig(prpdwapconfig);
        prepareEidtVO.setCheckDate(checkDate);
        prepareEidtVO.setImgPath(imgPath);
        prepareEidtVO.setComcode(comcode);
        prepareEidtVO.setUtiCompany(utiCompany);
        prepareEidtVO.setPrpdwapmodel(prpdwapmodel);
        prepareEidtVO.setCountSchool(countSchool);
        prepareEidtVO.setSpecialAreaFlag(specialAreaFlag);
        prepareEidtVO.setSpecialAreaDefaultOption(specialAreaDefaultOption);
        prepareEidtVO.setWapComcode(prpdwapconfig.getComcode());
        prepareEidtVO.setClassCount(classCount);
        prepareEidtVO.setAgentType(agentType);
        prepareEidtVO.setNewagentcode(newagentcode);
        prepareEidtVO.setLinkCode(linkCode);
        prepareEidtVO.setAllAddRisk(allAddRisk);
        prepareEidtVO.setAddRiskCode(prpdwapconfig.getAddRiskCode());
        prepareEidtVO.setWapConfigCombineList(wapConfigCombineDTOS);
        prepareEidtVO.setShowHoderFlag(showHoderFlag);
        prepareEidtVO.setUnitNatures(unitNatures);
        prepareEidtVO.setIndustryCodes(industryCodes);
        wapConfigService.prepareEditTxtPage(prepareEidtVO,riskcode, prpdwapconfig.getUuid(), sessionId);
        return ApiResponse.businessOk(prepareEidtVO);
    }

    public ApiResponse changSalearea(ReqModel<WapReqParamDTO> reqModel){
        SaleareaVO saleareaVO = new SaleareaVO();
        String salearea = reqModel.getBody().getSaleArea();
        WapConfigParamDTO wapQueryCondition = new WapConfigParamDTO();

        wapQueryCondition.setSaleArea(salearea);
        String flag = "error";
        List<WapInItVO> com = wapConfigService.getSelectInfoByCondition("com", wapQueryCondition, getSessionUser());
        saleareaVO.setFlag(flag);
        saleareaVO.setComlist(com);
        return ApiResponse.businessOk(saleareaVO);
    }

    public ApiResponse queryCityCompany(ReqModel<WapReqParamDTO> reqModel){
        SessionUser sessionUser = getSessionUser();
        String flag = "success";
        ConditionVO conditionVO = new ConditionVO();
        String provincecode = reqModel.getBody().getProvincecode();
        WapConfigParamDTO wapQueryCondition = new WapConfigParamDTO();
        wapQueryCondition.setProvinceCode(provincecode);
        List<WapInItVO>  cityList = new ArrayList<>();
        List<WapInItVO>  comList = new ArrayList<>();
        List<WapInItVO>  handlerList = new ArrayList<>();
        cityList = wapConfigService.getSelectInfoByCondition("city",wapQueryCondition,sessionUser);
        comList = wapConfigService.getSelectInfoByCondition("com",wapQueryCondition,sessionUser);
        handlerList = wapConfigService.getSelectInfoByCondition("handler",wapQueryCondition,sessionUser);

        if (null == cityList || cityList.size() == 0 ||
            null == comList || comList.size() == 0 ||
            null == handlerList || handlerList.size() == 0){
            flag = "error";
        }

        conditionVO.setFlag(flag);
        conditionVO.setCityList(cityList);
        conditionVO.setComList(comList);
        conditionVO.setHandlerList(handlerList);

        return ApiResponse.businessOk(conditionVO);
    }

    public ApiResponse queryComCompany(ReqModel<WapReqParamDTO> reqModel){
        SessionUser sessionUser = getSessionUser();
        String flag = "success";
        ConditionVO conditionVO = new ConditionVO();
        String provincecode = reqModel.getBody().getProvincecode();
        String citycode = reqModel.getBody().getCitycode();
        WapConfigParamDTO wapQueryCondition = new WapConfigParamDTO();
        wapQueryCondition.setProvinceCode(provincecode);
        wapQueryCondition.setCityCode(citycode);
        List<WapInItVO>  comList = new ArrayList<>();
        comList = wapConfigService.getSelectInfoByCondition("com",wapQueryCondition,sessionUser);

        if (null == comList || comList.size() == 0 ){
            flag = "error";
        }

        conditionVO.setFlag(flag);
        conditionVO.setComList(comList);

        return ApiResponse.businessOk(conditionVO);
    }

    public ApiResponse changComcode(ReqModel<WapReqParamDTO> reqModel){
        SessionUser sessionUser = getSessionUser();
        String flag = "success";
        ConditionVO conditionVO = new ConditionVO();
        String comcode = reqModel.getBody().getComcode();
        WapConfigParamDTO wapQueryCondition = new WapConfigParamDTO();
        wapQueryCondition.setComCode(comcode);
        List<WapInItVO> agentlist = wapConfigService.getSelectInfoByCondition("agent",wapQueryCondition,sessionUser);
        List<WapInItVO> handlerlist = wapConfigService.getSelectInfoByCondition("handler",wapQueryCondition,sessionUser);

        if (null == agentlist || agentlist.size() == 0 ||
            null == handlerlist || handlerlist.size() == 0){
            flag = "error";
        }

        conditionVO.setFlag(flag);
        conditionVO.setHandlerList(handlerlist);
        conditionVO.setAgentlist(agentlist);

        return ApiResponse.businessOk(conditionVO);
    }

    public ApiResponse queryWaplink(ReqModel<WapReqParamDTO> reqModel){
        LinkInfoVO linkInfoVO = new LinkInfoVO();
        SessionUser sessionUser = getSessionUser();
        String uuid = reqModel.getBody().getUuid();
        Prpdwapconfig prpdWapConfig = wapConfigService.getPrpdwapconfigByUuid(uuid);
        String comcode = prpdWapConfig.getComcode();
        String comCode = uticompanyService.findCountycodeByComcode(comcode);
        String time = new SimpleDateFormat("yyMMdd").format(Calendar.getInstance().getTime());    //取时间精确到毫秒
        String random = CommonMethod.getRandomNum(4);    //生成四位随机�?
        String sessionId = sessionUser.getBelongComcode() + req.getSession().getCreationTime() + time + random;  //生成临时ID
        Object[] obj = new Object[]{sessionId,prpdWapConfig.getLinkcode(),prpdWapConfig.getLinkcode(),comCode,prpdWapConfig.getRiskcode()};

        if(!("WPE000003".equals(prpdWapConfig.getPlatformcode()) && "EBN".equals(prpdWapConfig.getRiskcode()) && "0".equals(prpdWapConfig.getDisplaytype()))){
            String plantype = "common";
            if("EBN".equals(prpdWapConfig.getRiskcode()) && "3".equals(prpdWapConfig.getDisplaytype())){ //分等级配置方�?
                plantype = "degree";
            }
            String servicemanagertype="";
            if(null != prpdWapConfig.getServicemanager() && !"".equals(prpdWapConfig.getServicemanager())){
                ElifeServicemanager elifeServicemanager = commonService.queryServiceManagerByCode(prpdWapConfig.getServicemanager());
                if(null !=elifeServicemanager){ //获取团队类型
                    servicemanagertype = elifeServicemanager.getUserclassificationcode();
                }
            }
            Uticonfig combineSaleRisk = uticonfigMapper.findByPKAndValidstatus("1", "wapconfig_combine_sale", "00000000", "COM");
            Uticonfig combineSaleRisk2 = uticonfigMapper.findByPKAndValidstatus("1", "wapconfig_combine_sale2", "00000000", "COM");
            if (combineSaleRisk.getConfigvalue().contains(prpdWapConfig.getRiskcode())
                    || combineSaleRisk2.getConfigvalue().contains(prpdWapConfig.getRiskcode())) {
                wapConfigService.prepareCombineWapPlan(obj,plantype,servicemanagertype);
            }else {
                wapConfigService.prepareWapPlan(obj,plantype,servicemanagertype);
            }
        }
        linkInfoVO.setComcode(comcode);
        linkInfoVO.setSessionId(sessionId);
        linkInfoVO.setPrpdWapConfig(prpdWapConfig);
        linkInfoVO.setPrpdwapschool(wapConfigService.getPrpdwapschoolByUuid(prpdWapConfig.getUuid()));
        linkInfoVO.setPrpdwapschoolinfo(wapConfigService.getPrpdwapschoolinfoByUuid(prpdWapConfig.getUuid()));
        return ApiResponse.businessOk(linkInfoVO);
    }

    public void downloadOrder_WAP(String linkcodes, HttpServletResponse rsp){
        log.info("下载订单列表 begin");
        String flag = checkLinkcodes(linkcodes);
        QueryContent queryContent = new QueryContent();
        queryContent.setPlatformcode("WPE"); //平台�?

        String name = "订单列表";
        WritableWorkbook wb = null;
        try {

            List<BusinessResVO> list = new ArrayList();
            list = wapConfigService.downloadOrderByContent_WAP(linkcodes, getSessionUser());
            rsp.addHeader("Content-Disposition","attachment;filename="+new String((name).getBytes("gbk"),"iso8859-1")+".xls");
            wb = commonService.downloadOrderExcel_new(list,name,rsp.getOutputStream(),queryContent);
            wb.write();
        }catch (Exception e) {
            e.printStackTrace();
        }finally{
            if(wb != null){
                try {
                    wb.close();
                } catch (Exception e) {
                    e.printStackTrace();
                }
            }
        }
    }

    public ApiResponse checkLinkcodes(ReqModel<WapReqParamDTO> reqModel){
        String flag = checkLinkcodes(reqModel.getBody().getLinkcodes());
        ResultVO resultVO = new ResultVO();
        resultVO.setFlag(flag);
        return ApiResponse.businessOk(resultVO);
    }

    public ApiResponse sendWapGetOrder(ReqModel<WapReqParamDTO> reqModel){
        List<WapOrderInfo> wapOrderInfoList =new ArrayList();
        String uuid = reqModel.getBody().getUuid();
        OrderResponse orderResponse = wapConfigService.sendWapGetOrders(uuid, "", "");
        wapOrderInfoList = orderResponse.getData();
        //证件号码做脱�? 现在没有证件类型�?18为默认是身份证号码，其余默认脱敏号码后四�?
        List<WapOrderInfo> wapOrderInfoListTemp = new ArrayList();
        for (int i=0;i<wapOrderInfoList.size();i++) {
            WapOrderInfo wapOrderInfo = wapOrderInfoList.get(i);
            //投保人证件号�?
            String applyIdentifyNum= StringUtils.trimToEmpty(wapOrderInfo.getApplyIdentifyNum());
            //被保人证件号�?
            String insuredIdentifyNum= StringUtils.trimToEmpty(wapOrderInfo.getInsuredIdentifyNum());
            //手机�?
            String mobile= StringUtils.trimToEmpty(wapOrderInfo.getMobile());
            applyIdentifyNum=(StringUtils.isNotBlank(applyIdentifyNum)&&applyIdentifyNum.length()==18)? DesensitizedUtil.desensitizedCard(applyIdentifyNum,"01"):
                    DesensitizedUtil.hide(wapOrderInfo.getApplyIdentifyNum(),2,2,"*");
            insuredIdentifyNum=(StringUtils.isNotEmpty(insuredIdentifyNum)&&insuredIdentifyNum.length()==18)?DesensitizedUtil.desensitizedCard(insuredIdentifyNum,"01"):
                    DesensitizedUtil.hide(wapOrderInfo.getApplyIdentifyNum(),2,2,"*");
            wapOrderInfo.setApplyIdentifyNum(applyIdentifyNum);
            wapOrderInfo.setInsuredIdentifyNum(insuredIdentifyNum);
            wapOrderInfo.setMobile(DesensitizedUtil.mobilePhone(mobile));
            wapOrderInfoListTemp.add(wapOrderInfo);
        }
        wapOrderInfoList = wapOrderInfoListTemp;

        NewPageBean pageBean = null;
        try {
            pageBean = PageMessage.getNewPageMessage(reqModel.getBody().getPageNo(), orderResponse.getData().size(), reqModel.getBody().getPageSize());
            wapOrderInfoList = orderResponse.getData().subList(pageBean.getBeginIndex(), pageBean.getEndIndex());
            pageBean.setCollection(wapOrderInfoList);
        } catch (Exception e) {
            e.printStackTrace();
        }

        return ApiResponse.businessOk(pageBean);
    }

    public ApiResponse sendOrder(ReqModel<WapReqParamDTO> reqModel){
        String orderId = reqModel.getBody().getOrderId();
        String flag = wapConfigService.sendOrder(orderId);
        ResultVO resultVO = new ResultVO();
        resultVO.setFlag(flag);

        return ApiResponse.businessOk(resultVO);
    }

    public ApiResponse downloadOrderInfo(String uuid,HttpServletResponse res){
        log.info("未缴费订单清单下�? begin");
        try {

            String realPath = req.getServletContext().getRealPath("/downloadfiles");
            FileInputStream fs = new FileInputStream(realPath+"/未缴费投保单清单.xls");
            POIFSFileSystem fileSystem = new POIFSFileSystem(fs);
            HSSFWorkbook hssfWorkbook = new HSSFWorkbook(fileSystem);
            HSSFSheet hssfSheet = hssfWorkbook.getSheetAt(0);//sheet�?
            HSSFRow row = hssfSheet.getRow(0);//�?

            OrderResponse orderResponse = new OrderResponse();
            orderResponse = wapConfigService.sendWapGetOrders(uuid, "", "");
            List<WapOrderInfo> wapOrderInfoList = orderResponse.getData();

            //设置单元格格�?
            HSSFCellStyle cellStyle = hssfWorkbook.createCellStyle();
            cellStyle.setLocked(false);
            cellStyle.setAlignment(HorizontalAlignment.CENTER);// 居中
            HSSFFont font = hssfWorkbook.createFont();
            font.setFontName("宋体");
            font.setFontHeightInPoints((short) 10);//设置字体大小
            cellStyle.setFont(font);//选择需要用到的字体格式


            WapOrderInfo orderInfo = new WapOrderInfo();

            for(int i=0;i<wapOrderInfoList.size();i++){
                orderInfo = wapOrderInfoList.get(i);
                row = hssfSheet.getRow(i+2);//�?
                for(int k = 0; k < 8; k++){
                    if(orderInfo == null){
                        row.getCell(k+1).setCellStyle(cellStyle);
                        continue;
                    }
                    switch(k){
                        case 0:
                            // 投保单号
                            row.getCell(k+1).setCellValue(orderInfo.getProposalNo());
                            break;
                        case 1:
                            // 被保险人姓名
                            row.getCell(k+1).setCellValue(orderInfo.getInsuredName());
                            break;
                        case 2:
                            // 被保险人证件�?
                            row.getCell(k+1).setCellValue(orderInfo.getInsuredIdentifyNum());
                            break;
                        case 3:
                            // 班级
                            row.getCell(k+1).setCellValue(orderInfo.getClassname());
                            break;
                        case 4:
                            // 投保人姓�?
                            row.getCell(k+1).setCellValue(orderInfo.getApplyName());
                            break;
                        case 5:
                            // 投保人证件号
                            row.getCell(k+1).setCellValue(orderInfo.getApplyIdentifyNum());
                            break;
                        case 6:
                            // 投保人手机号
                            row.getCell(k+1).setCellValue(orderInfo.getMobile());
                            break;
                        default:
                            row.getCell(k+1).setCellValue(orderInfo.getPremium());
                    }
                }
            }

            hssfSheet.protectSheet("elife");
            OutputStream os = res.getOutputStream();
            String fileName = "未缴费投保单清单.xls";
            // 请求浏览器打开下载窗口
            res.reset();
            res.setCharacterEncoding("UTF-8");
            // Content-disposition 告诉浏览器以下载的形式打开
            String header = req.getHeader("User-Agent").toUpperCase();
            if (header.contains("MSIE") || header.contains("TRIDENT") || header.contains("EDGE")) {
                fileName = URLEncoder.encode(fileName, "utf-8");
                fileName = fileName.replace("+", "%20"); // IE下载文件名空格变+号问�?
            } else {
                fileName = new String(fileName.getBytes(), "ISO8859-1");
            }
            res.setHeader("Content-Disposition", "attachment; filename=" + fileName);// 要保存的文件�?
            res.setContentType("application/vnd.ms-excel");
            // 直接用数组缓冲输出流输出
            hssfWorkbook.write(os);
        } catch (Exception e) {
            e.printStackTrace();
        }

        log.info("未缴费订单清单下�? end");
        ResultVO resultVO = new ResultVO();
        resultVO.setFlag("success");
        return ApiResponse.businessOk(resultVO);
    }

    public ApiResponse findProposalByCondition(ReqModel<WapReqParamDTO> reqModel){
        WapReqParamDTO reqParamDTO = reqModel.getBody();
        String proposalNo = reqParamDTO.getProposalNo();
        String holderName = reqParamDTO.getHolderName();
        String className = reqParamDTO.getClassName();
        String insuredName = reqParamDTO.getInsuredName();
        String uuid = reqParamDTO.getUuid();
        List<WapOrderInfo> wapOrderInfoList =new ArrayList();
        NewPageBean pageBean = new NewPageBean();
        //全部查询条件为空
        if("".equals(proposalNo) && "".equals(holderName) && "".equals(insuredName) && "".equals(className))
        {
           return sendWapGetOrder(reqModel);
        }else
        {
            List<WapOrderInfo> orderInfoList = new ArrayList<>();
            OrderResponse orderResponse = wapConfigService.sendWapGetOrders(uuid, "", "");
            List<WapOrderInfo> list = orderResponse.getData();
            if (list.size() < 0 ){

                return ApiResponse.businessOk("");
            }

            for (WapOrderInfo wapOrderInfo : list) {

                String infoProposalNo = wapOrderInfo.getProposalNo();
                String infoApplyName = wapOrderInfo.getApplyName();
                String infoInsuredName = wapOrderInfo.getInsuredName();
                String infoClassName = wapOrderInfo.getClassname();

                if( (holderName != null && !"".equals(holderName.trim())) && (insuredName != null && !"".equals(insuredName.trim())) && (className != null && !"".equals(className.trim())) )
                {
                    //  投保�? + 被保险人 + 班级
                    if (infoApplyName.indexOf(holderName.trim()) > -1 && infoInsuredName.indexOf(insuredName.trim()) > -1 && infoClassName.indexOf(className.trim()) > -1){
                        orderInfoList.add(wapOrderInfo);
                    }

                }else if ((holderName != null && !"".equals(holderName.trim())) && (insuredName != null && !"".equals(insuredName.trim()))){
                    //  投保�? + 被保险人
                    if (infoApplyName.indexOf(holderName.trim()) > -1 && infoInsuredName.indexOf(insuredName.trim()) > -1){
                        orderInfoList.add(wapOrderInfo);
                    }

                }else if ((holderName != null && !"".equals(holderName.trim())) && (className != null && !"".equals(className.trim()))){
                    //  投保�? +  班级
                    if (infoApplyName.indexOf(holderName.trim()) > -1 && infoClassName.indexOf(className.trim()) > -1){
                        orderInfoList.add(wapOrderInfo);
                    }

                }else if ((insuredName != null && !"".equals(insuredName.trim())) && (className != null && !"".equals(className.trim()))){
                    // 被保险人 + 班级
                    if (infoInsuredName.indexOf(insuredName.trim()) > -1 && infoClassName.indexOf(className.trim()) > -1){
                        orderInfoList.add(wapOrderInfo);
                    }

                }else if(!"".equals(proposalNo) && proposalNo != null) {

                    if (proposalNo.equals(infoProposalNo) || infoProposalNo.indexOf(proposalNo.trim()) > -1 ){
                        orderInfoList.add(wapOrderInfo);
                        break;
                    }
                }else if (holderName != null && !"".equals(holderName.trim())){

                    if (infoApplyName.indexOf(holderName.trim()) > -1){
                        orderInfoList.add(wapOrderInfo);
                    }

                }else if(insuredName != null && !"".equals(insuredName.trim())){

                    if (infoInsuredName.indexOf(insuredName.trim()) > -1){
                        orderInfoList.add(wapOrderInfo);
                    }

                }else if(className != null && !"".equals(className.trim())){

                    if (infoClassName.indexOf(className.trim()) > -1){
                        orderInfoList.add(wapOrderInfo);
                    }

                }


            }

            try {
                pageBean = PageMessage.getNewPageMessage(reqParamDTO.getPageNo(), orderInfoList.size() , reqParamDTO.getPageSize());
                // 按条件查询返回的学校信息
                wapOrderInfoList = orderInfoList.subList(pageBean.getBeginIndex(), pageBean.getEndIndex());
                pageBean.setCollection(wapOrderInfoList);

            } catch (Exception e) {
                e.printStackTrace();
            }
        }

        return ApiResponse.businessOk(pageBean);
    }



//    /**
//     * 获取固定起保日期规则
//     * 1.先获取链接维度规�?
//     * 2.机构维度规则，从下级机构开始匹�?
//     */
//    public List<String[]> getRegularDate( String linkCode, String comcode, String year, String semester){
//
//        ResultVO resultVO = new ResultVO();
//        List<String[]> counts = wapConfigService.findRegularDate(linkCode,year,semester);
//
//        if(CollectionUtils.isEmpty(counts)){
//            counts = wapConfigService.findRegularDateRule(comcode,year,semester);
//
//            if(CollectionUtils.isEmpty(counts)){
//                Uticompany utiCompany = uticompanyService.findUticompanyByPK(comcode);
//                if(!StringUtil.isStringNull(utiCompany.getCitycode())){
//                    counts = wapConfigService.findRegularDateRule(utiCompany.getCitycode(),year,semester);
//                }else{
//                    counts = wapConfigService.findRegularDateRule(utiCompany.getProvincecode(),year,semester);
//                }
//                if(CollectionUtils.isEmpty(counts) && !StringUtil.isStringNull(utiCompany.getCitycode())){
//                    counts = wapConfigService.findRegularDateRule(utiCompany.getProvincecode(),year,semester);
//                }
//            }
//        }
//        return counts;
//    }


    /**
     * 获取固定起保日期规则
     * 1.先获取链接维度规�?
     * 2.机构维度规则，从下级机构开始匹�?
     */
    public ApiResponse getRegularDate( ReqModel<WapReqDto> reqModel){
        String year = new SimpleDateFormat("yyyy").format(Calendar.getInstance().getTime());
        SessionUser sessionUser = getSessionUser();
        WapReqDto modelBody = reqModel.getBody();
        String linkCode = modelBody.getLinkCode();
        String semester = modelBody.getSemester();
        String comcode = sessionUser.getBelongComcode();
        ResultVO resultVO = new ResultVO();
        //List<String[]> counts = wapConfigService.findRegularDate(linkCode,year,semester);
        Prpdwapconfig prpdwapconfig = wapConfigService.getPrpdwapconfigByCode(linkCode);
        List<WarrantyPeriodResult> counts = new ArrayList<>();
        if(null != prpdwapconfig){
            //修改二维码链接机构取链接创建人的归属机构
            ElfSysUser user = elfSysUserMapper.selectByPrimaryKey(prpdwapconfig.getExtend1());
            counts = wapConfigService.getRegularDate(linkCode,user.getBelongcomcode(),year,semester);
        }else{
            //新增、复制链接机构取当前登录人的归属机构
            counts = wapConfigService.getRegularDate(linkCode,comcode,year,semester);
        }
        if(CollectionUtils.isEmpty(counts)){
            resultVO.setFlag("none");
            //resultVO.setMessage("未配置固定起保规则或固定起保有效期限不符，请联系上级省公司管理员确认�?");
            return ApiResponse.checkResult(resultVO);
        }
        List<String[]> datess = new ArrayList<>();
        for (WarrantyPeriodResult date : counts) {
            String[] array = new String[2];
            array[0] = date.getValidTimeStart();
            array[1] = date.getValidTimeEnd();
            datess.add(array);
        }

        return ApiResponse.businessOk(datess);
    }


    /**
     * 新增二维码链�?
     * @param reqModel
     * @return
     */
    @Transactional(transactionManager="shardingTransactionManager")
    public ApiResponse addLink(ReqModel<AddWapDTO> reqModel){
        //校验登录渠道
        if ("CAR_AGENT".equals(getSessionUser().getLoginsource())) {
            reqModel.getBody().setLoginsource("CAR_AGENT");
        }
        AddWapDTO addWapDTO = reqModel.getBody();
        AddWapVO resultVO = new AddWapVO();
        SessionUser sessionUser = getSessionUser();
        Prpdwapconfig prpdWapConfig = new Prpdwapconfig();
        String comCode = sessionUser.getBelongComcode();
        String sessionId = StringTools.check(addWapDTO.getSessionId());
        String dstr = StringTools.check(addWapDTO.getAddstartdate()+" 00:00:00");
        String dstr1 = StringTools.check(addWapDTO.getAddenddate()+" 23:59:59");
        String displayplan = StringTools.check(addWapDTO.getDisplayplan());//职场营销是否选择方案
        //商团产品不校�?
        Uticonfig groupSwitch= uticonfigService.findByPKAndValidstatus("1", "wap_group_switch", "10000000", "COM");
        String groupSwitchFlag = "Y";
        if(null != groupSwitch && groupSwitch.getConfigvalue().contains(addWapDTO.getAddproduct())){
            groupSwitchFlag = "N";
        }
        String groupFlag = "0";//是否为商团险产品，并且需要展示提示语 0-不展�? 1-展示
        // 路径校验开�? 0：关闭，1：打开
        String pathSecurityCheck = uticonfigService.findByPKAndValidstatus("1","path_security_check","00000000","COM").getConfigvalue().trim();
        if("Y".equals(groupSwitchFlag)){
            Uticonfig lifeSwitch= uticonfigService.findByPKAndValidstatus("1", "wap_life_switch", "10000000", "COM");
            if(null != lifeSwitch && "Y".equals(lifeSwitch.getConfigvalue())){
                //包含E W L险不让配置互联网方案链接
                if(addWapDTO.getAddproduct().startsWith("E") || addWapDTO.getAddproduct().startsWith("W") || addWapDTO.getAddproduct().startsWith("L")){
                    groupFlag = "1";
                }
            }
        }else {
            //获取到所有已经选择的方�?
            groupFlag = "1";
        }
        if (!"0".equals(addWapDTO.getIfCheckP2())) {
            ApiResponse<AddWapVO> resultVO1 = checkWapP2(sessionId, addWapDTO);
            if (resultVO1 != null) return resultVO1;
        }
        //组装prpdwapconfig
        initPrpdwapconfigValues(prpdWapConfig,addWapDTO);
        String defaultstartdate = addWapDTO.getDefaultDate();
        prpdWapConfig.setDisplaytype(displayplan);
        prpdWapConfig.setQrfile(prpdWapConfig.getLinkname());//二维码文件名
        prpdWapConfig.setUploadfilename(addWapDTO.getUploadFileName());//标题文件名称
        prpdWapConfig.setUploadfilepath(addWapDTO.getUploadFilePath());//标题文件路径
        prpdWapConfig.setValidstatus("1");
        prpdWapConfig.setValidtimestart(DateUtil.formatStringToDate(dstr, DateFormatter.Year_To_Second));           //链接有效起期
        prpdWapConfig.setValidtimeend(DateUtil.formatStringToDate(dstr1, DateFormatter.Year_To_Second));             //链接有效终期
        prpdWapConfig.setDefaultstartdate(null==defaultstartdate?"":defaultstartdate);
        prpdWapConfig.setExtend1(sessionUser.getUserCode());
        //固定起保有效起期和止�?
        prpdWapConfig.setStartInsureddateStart(null == addWapDTO.getStartInsureddateStart()?"":addWapDTO.getStartInsureddateStart());
        prpdWapConfig.setStartInsureddateEnd(null == addWapDTO.getStartInsureddateEnd()?"":addWapDTO.getStartInsureddateEnd());
        prpdWapConfig.setIfAllowSelectLastYearRenewalDate(null == addWapDTO.getIfAllowSelectLastYearRenewalDate()?"":addWapDTO.getIfAllowSelectLastYearRenewalDate());
        prpdWapConfig.setTimestamp(new Date());
        prpdWapConfig.setStartinsureddate(null == addWapDTO.getStartInsureddate()?"":addWapDTO.getStartInsureddate());//学幼险起保日�?
        List<PlanResultVO> list = null;
        //增加校验如果对应的linkcode在数据库可以查询到数据直接返回已存在
        String linkCode=prpdWapConfig.getLinkcode();
        if(StringUtils.isNotEmpty(linkCode)){
            Prpdwapconfig prpdwapconfig = wapConfigService.getPrpdwapconfigByCode(linkCode);
            if(prpdwapconfig !=null && StringUtils.isNotEmpty(prpdwapconfig.getUuid())){
                resultVO.setFlag("exists");
                resultVO.setMessage("linkcode对应数据已存�?");
                return ApiResponse.businessOk(resultVO);
            }
        }
        //addbelonguser
        ElfSysUser elfSysUser = new ElfSysUser();
        //addbelonguser
        if (StringUtils.isNoneBlank(addWapDTO.getAddbelonguser())) {
            String[] split = addWapDTO.getAddbelonguser().split("-");
            String newusercode = split[0];
            elfSysUser = elfSysUserMapper.selectByUserCode(newusercode);
        }
        if (StringUtils.isBlank(elfSysUser.getNewusercode())|| 8 != elfSysUser.getNewusercode().length()) {
            resultVO.setFlag("error");
            resultVO.setMessage("归属业务员工号不�?8位，请先在人员管理更新归属业务员信息");
            return ApiResponse.checkResult(resultVO);
        }
        if("ZFO".equals(addWapDTO.getAddproduct())){
            prpdWapConfig.setPlatformcode("WPE000002");
        }else{
            prpdWapConfig.setPlatformcode("WPE000000");
        }
        if ("ECD".equals(addWapDTO.getAddproduct()) || "ECL".equals(addWapDTO.getAddproduct()) || "EEW".equals(addWapDTO.getAddproduct()) || "ECE".equals(addWapDTO.getAddproduct()) || "LCJ".equals(addWapDTO.getAddproduct()) || "ZKF".equals(addWapDTO.getAddproduct())) {
            prpdWapConfig.setExtend3(addWapDTO.getDefaultStartdate());
            ApiResponse<AddWapVO> checkRiskResult = checkDefaultDateInfo(prpdWapConfig,  addWapDTO.getAddproduct(), addWapDTO.getStartInsureddate(),addWapDTO.getStartInsureddateStart(), addWapDTO.getStartInsureddateEnd(), addWapDTO.getIsDefaultDateFlag(), addWapDTO.getDefaultStartdate());
            if (checkRiskResult != null) return checkRiskResult;
            //校验绑定产品起保规则
            if (StringUtils.isNotBlank(addWapDTO.getCombineSaleRisk())) {
                prpdWapConfig.setCombineSaleRisk(addWapDTO.getCombineSaleRisk());
                prpdWapConfig.setIsDefaultDateFlagCombine(addWapDTO.getIsDefaultDateFlagCombine());
                prpdWapConfig.setDefaultStartDateCombine(addWapDTO.getDefaultStartDateCombine());
                prpdWapConfig.setStartInsuredDateCombine(addWapDTO.getStartInsuredDateCombine());
                prpdWapConfig.setStartDateUserControlFlagCombine(addWapDTO.getStartDateUserControlFlagCombine());
                prpdWapConfig.setStartInsuredDateStartCombine(addWapDTO.getStartInsuredDateStartCombine());
                prpdWapConfig.setStartInsuredDateEndCombine(addWapDTO.getStartInsuredDateEndCombine());
                prpdWapConfig.setIfAllowSelectLastYearRenewalDateCombine(null == addWapDTO.getIfAllowSelectLastYearRenewalDateCombine()?"":addWapDTO.getIfAllowSelectLastYearRenewalDateCombine());
                ApiResponse<AddWapVO> checkCombineRiskResult = checkDefaultDateInfo(prpdWapConfig,  addWapDTO.getCombineSaleRisk(), addWapDTO.getStartInsuredDateCombine(),addWapDTO.getStartInsuredDateStartCombine(), addWapDTO.getStartInsuredDateEndCombine(), addWapDTO.getIsDefaultDateFlagCombine(), addWapDTO.getDefaultStartDateCombine());
                if (checkCombineRiskResult != null) return checkCombineRiskResult;
            }
        }
        //方案校验
        String combineType = "MAIN";
        if ("ECL".equals(prpdWapConfig.getCombineSaleRisk())) {
            combineType = "ECL";
        } else if (StringUtils.isNotBlank(prpdWapConfig.getAddRiskCode())) {
            combineType = "ADD";
        }
        AddWapVO checkPlanResult = checkPlan(prpdWapConfig.getRiskcode(), combineType, prpdWapConfig.getLinkcode(), sessionId, addWapDTO.getAddRiskCode());
        if (checkPlanResult !=  null) return ApiResponse.checkResult(checkPlanResult);
        ApiResponse<AddWapVO> checkDefaultEndDateInfoResult = checkDefaultEndDateInfo(prpdWapConfig,  addWapDTO);
        if (checkDefaultEndDateInfoResult != null) return checkDefaultEndDateInfoResult;
        if ("ECD".equals(addWapDTO.getAddproduct()) || "ECL".equals(addWapDTO.getAddproduct()) || "EEW".equals(addWapDTO.getAddproduct()) || "ECE".equals(addWapDTO.getAddproduct()) || "LCJ".equals(addWapDTO.getAddproduct()) || "ZKF".equals(addWapDTO.getAddproduct())) {
            StringBuilder errormsg;
            if(Integer.parseInt(wapConfigService.countvalidStaffInfoTemp(sessionId,"1","0"))>0){
                resultVO.setFlag("studentInfoError");
                resultVO.setMessage("存在错误的学生信息，请更正后重试�?");
                return ApiResponse.checkResult(resultVO);
            }else{
                List<InsuredResultVO> repeatlist = wapConfigService.checkRepeatStaffInfo(sessionId,"1");
                if(null !=repeatlist && repeatlist.size()>0){ //有重复数�?
                    List stuNames = wapConfigService.getStaffNameByIdNo(sessionId, "1", repeatlist.get(0).getIdentifyType(), repeatlist.get(0).getIdentifyNumber());
                    errormsg = new StringBuilder("学生�?");
                    for(int i =0;i<stuNames.size();i++){
                        if(i<(stuNames.size()-1)){
                            errormsg.append(stuNames.get(i).toString()).append(",");
                        }else{
                            errormsg.append(stuNames.get(i).toString());
                        }
                    }
                    resultVO.setFlag("studentInfoError");
                    resultVO.setMessage(" 证件号重�?,请更正后重试");
                    return ApiResponse.checkResult(resultVO);
                }
            }
            if("1".equals(prpdWapConfig.getClassflag())){
                List<Prpdwapschoolinfotemp> schoolInfos = wapConfigService.queryClassInfo(sessionId);
                for(Prpdwapschoolinfotemp schoolInfo : schoolInfos){
                    String college = null == schoolInfo.getCollege()?"":schoolInfo.getCollege();
                    String major = null == schoolInfo.getMajor()?"":schoolInfo.getMajor();
                    if(("".equals(college)&& !"".equals(major))||(!"".equals(college)&& "".equals(major))){
                        resultVO.setFlag("classInfoError");
                        resultVO.setMessage("年级班级信息中，院系和专业需成对录入�?");
                        return ApiResponse.checkResult(resultVO);
                    }
                }
                if("0".equals(prpdWapConfig.getSchoolinputmodel())){
                    for(Prpdwapschoolinfotemp schoolInfo : schoolInfos){
                        String school = null == schoolInfo.getSchool()?"":schoolInfo.getSchool();
                        if(!"".equals(school)){
                            resultVO.setFlag("classInfoError");
                            resultVO.setMessage("“学校录入模式”为“录单时填写”，导入年级班级信息时不能再导入学校");
                            return ApiResponse.checkResult(resultVO);
                        }
                    }
                }
                if(Integer.parseInt(wapConfigService.countvalidClassTemp(sessionId,"0"))>0)
                {
                    resultVO.setFlag("studentInfoError");
                    resultVO.setMessage("存在错误的班级信息，请更正后重试�?!");
                    return ApiResponse.checkResult(resultVO);
                }
                if("1".equals(prpdWapConfig.getSchoolinputmodel())|| "2".equals(prpdWapConfig.getSchoolinputmodel())){
                   List<String> schoolNameList = wapConfigService.checkSchoolAndClassByid(sessionId);
                   if(null !=schoolNameList && schoolNameList.size()>0){
                       resultVO.setFlag("studentInfoError");
                       resultVO.setMessage("年级班级预置信息中的学校与学校信息中学校不匹配，请修�?!!");
                       return ApiResponse.checkResult(resultVO);
                   }
                }
            }

            if("1".equals(prpdWapConfig.getSchoolinputmodel())|| "2".equals(prpdWapConfig.getSchoolinputmodel())){
                String schoolflag = wapConfigService.checkSchoolinfoByconfig(prpdWapConfig,sessionId);
                if("schooladressflag".equals(schoolflag)){
                    resultVO.setFlag("schoolNotMatched");
                    resultVO.setMessage("学校地址与学校信息中地址不匹配，请修改！");
                    return ApiResponse.checkResult(resultVO);
                }else if("schooltypeflag".equals(schoolflag)){
                    resultVO.setFlag("schoolNotMatched");
                    resultVO.setMessage("学校类型与学校信息中类型不匹配，请修改！");
                    return ApiResponse.checkResult(resultVO);
                }
            }
        }
        /**将temp数据copy到Prpdusermemory*/
        List<Prpcinsuredtemp> hoderList  = prpcinsuredtempMapper.queryBysessionId(sessionId);	//查询临时表预置投保人
        List<Prpdusermemory> usermemorys = new ArrayList<Prpdusermemory>();
        int lino = 0;
        Prpdusermemory usermemory;
        for (int i = 0; i < hoderList.size(); i++)
        {
            usermemory = new Prpdusermemory();
            lino = lino + 1;
            Prpcinsuredtemp prpcinsuredtemp = hoderList.get(i);
            usermemory.setUsercode(linkCode);
            usermemory.setRiskcode("COM");
            usermemory.setMemorytype(String.valueOf(lino));
            usermemory.setHodername(prpcinsuredtemp.getInsuredname());
            usermemory.setHoderidentifytype(prpcinsuredtemp.getIdentifytype());
            usermemory.setHoderidentifynumber(prpcinsuredtemp.getIdentifynumber()); //社会统一信用代码
            usermemory.setHoderphonenumber(prpcinsuredtemp.getPhonenumber());
            usermemory.setHoderename(prpcinsuredtemp.getInsuredename());  //客户代码
            usermemory.setValidstatus("1");
            usermemory.setExtend1(prpcinsuredtemp.getAliasname());  //组织机构代码
            usermemory.setExtend8(prpcinsuredtemp.getPostcode()); //行业代码借用字段
            usermemory.setExtend9(prpcinsuredtemp.getPostaddress()); //行业名称借用字段
            usermemory.setInserttimeforhis(new Date());
            usermemory.setOperatetimeforhis(new Date());
            usermemory.setHoderunittype(prpcinsuredtemp.getHoderunittype());
            usermemory.setHoderlinername(prpcinsuredtemp.getHoderlinername());
            usermemorys.add(usermemory);
        }
        SqlSessionFactory sessionFactory = ApplicationContextRegister.getBean("gaussDBSqlSessionFactory",SqlSessionFactory.class);
        SqlSession sqlSession = null;
        try {
            //开始保存数据：
            Uticonfig config = uticonfigService.findByPKAndValidstatus("1", "startdatetohourflag_"+prpdWapConfig.getRiskcode(), "10000000", "COM");
            Uticompany utiCompany = uticompanyService.findUticompanyByPK(prpdWapConfig.getComcode()); //获取机构
            if(config != null && config.getConfigvalue() !=null && config.getConfigvalue().contains(utiCompany.getProvincecode())){
                String startdatetohourflag = addWapDTO.getStartdatetohourflag();
                prpdWapConfig.setStartdatetohourflag(startdatetohourflag);
            }
            wapConfigService.addWapConfig(prpdWapConfig);
            if (StringUtils.isNotBlank(addWapDTO.getAddRiskCode()) && CollectionUtils.isNotEmpty(addWapDTO.getWapConfigCombineRiskInfoList())) {
                ApiResponse<AddWapVO> resultVO1 = addWapConfigCombine(addWapDTO, resultVO);
                if (resultVO1 != null) return resultVO1;
            }

            //预置投保�?
            if (CollectionUtils.isNotEmpty(usermemorys)){
                usermemorys.forEach(data -> prpdbusinessbelongTempMapper.saveByBatch(data));
            }
            //EAS,EGA,ECG 保存文件路径
            String riskcode = prpdWapConfig.getRiskcode();
            if ("EAS".equals(riskcode) || "ECG".equals(riskcode) || "EGA".equals(riskcode)  || "EBU".equals(riskcode)){
                saveWapConfigFile(prpdWapConfig,addWapDTO);
            }
            Uticonfig combineSaleRisk = uticonfigMapper.findByPKAndValidstatus("1", "wapconfig_combine_sale", "00000000", "COM");
            Uticonfig combineSaleRisk2 = uticonfigMapper.findByPKAndValidstatus("1", "wapconfig_combine_sale2", "00000000", "COM");
            String addType = (combineSaleRisk.getConfigvalue().contains(prpdWapConfig.getRiskcode()) ||  combineSaleRisk2.getConfigvalue().contains(prpdWapConfig.getRiskcode()))?"degree":"common";
            wapConfigService.addWapPlan(sessionId,comCode,addType);// 如果是联合售卖的产品，进行单方案处理
            wapConfigService.updateTime(prpdWapConfig);
            if("ECD".equals(addWapDTO.getAddproduct()) || "ECL".equals(addWapDTO.getAddproduct()) || "EEW".equals(addWapDTO.getAddproduct()) || "ECE".equals(addWapDTO.getAddproduct()) || "LCJ".equals(addWapDTO.getAddproduct())|| "ZKF".equals(addWapDTO.getAddproduct())){
//                wapConfigService.saveStaffInfo(sessionId, prpdWapConfig.getUuid(), "1");
//                wapConfigService.saveSchoolInfo(sessionId, prpdWapConfig.getUuid());//学幼险学校数�?
//                wapConfigService.saveClassInfo(sessionId, prpdWapConfig.getUuid());//学幼险班级年级数�?
                if("".equals(prpdWapConfig.getPresetstudent()) || "0".equals(prpdWapConfig.getPresetstudent()) ){
                    if("1".equals(prpdWapConfig.getSchoolinputmodel()) || "2".equals(prpdWapConfig.getSchoolinputmodel())) {
                        wapConfigService.saveSchoolInfo(sessionId, prpdWapConfig.getUuid());//学幼险学校数�?
                        wapOutService.sendWapLearningRelated(prpdWapConfig.getUuid(), "prpdwapschool", "add");
                    }
                    if("1".equals(prpdWapConfig.getClassflag())) {
                        wapConfigService.saveClassInfo(sessionId, prpdWapConfig.getUuid());//学幼险班级年级数�?
                        wapOutService.sendWapLearningRelated(prpdWapConfig.getUuid(), "prpdwapschoolinfo", "add");
                    }
                }else{
                    wapConfigService.saveStaffInfo(sessionId, prpdWapConfig.getUuid(), "1");
                    wapOutService.sendWapLearningRelated(prpdWapConfig.getUuid(),"prpdstaffinfo","add");
                }
            }
            CommonReturn common = new CommonReturn();//prpdwapconfig
            String returnMsg = wapOutService.sendConfigInfo(prpdWapConfig.getUuid(),common);
            if (!"success".equals(returnMsg)){
                resultVO.setFlag("error");
                resultVO.setMessage("调用wap失败�?"+returnMsg);
                throw new RbvmRuntimeException(-1, resultVO.getMessage());
            }

            //推送之后更新prpdwapconfig的数�?
            prpdWapConfig = wapConfigService.getPrpdwapconfigByUuid(prpdWapConfig.getUuid());
            //北京特殊需�?,绑定出单�?,存prpdwapconfig_user
            List<PrpdwapconfigUser> linkUser = new ArrayList<PrpdwapconfigUser>();
            if("11".equals(prpdWapConfig.getComcode().substring(0, 2))){
                String userList = StringTools.check(addWapDTO.getUserList());
                if(!StringTools.isBlank(userList)){
                    String[] userArr = userList.split(",");
                    for(String user:userArr){
                        String[] insuredUser = user.split("-");
                        PrpdwapconfigUser prpdwapconfiguser = new PrpdwapconfigUser();
                        prpdwapconfiguser.setLinkcode(prpdWapConfig.getLinkcode());
                        prpdwapconfiguser.setUsercode(insuredUser[0]);
                        prpdwapconfiguser.setUsername(insuredUser[1]);
                        linkUser.add(prpdwapconfiguser);
                    }
                    wapConfigService.addPrpdwapconfiguser(linkUser);
                }
            }

            String imgPath = "";
            File file = null;
            //生成二维码图�?
            String url = req.getSession().getServletContext().getRealPath("/");
            String imageTo = url+"/page/upload";
            String imagePath = imageTo+"/"+prpdWapConfig.getLinkcode()+".jpg";
            if(null != common.getResultMsg() && !"".equals(common.getResultMsg())){
                File d = new File(imageTo);// 建立代表Sub目录的File对象，并得到它的一个引�?
                if (d.exists()) {// 检查Sub目录是否存在
                    log.info("目录已经存在");
                } else {
                    log.info("目录不存�?,创建一�?!!");
                    d.mkdirs();// 建立Sub目录
                }
                int endIndex = common.getResultMsg().indexOf(",");
                QRCodeUtil.createQRCode_Two(common.getResultMsg().substring(0, endIndex), imagePath,"", 3, pathSecurityCheck);
                file = new File(imagePath);
                if (!uticonfigService.validatePath(file.getAbsolutePath(), file.getPath())) {
                    throw new RbvmRuntimeException(-1, BusinessStatus.ERROR.getMessage());
                }
                imgPath = FileUtil.fileUpload(file,"wapconfig/");//上传文件服务�?
                wapConfigService.updateFilePath(imgPath, prpdWapConfig.getUuid());
                prpdWapConfig.setQrfilepath(imgPath);
            }
            //wapConfigService.sendMSG(prpdWapConfig);//发送短�?
            wapConfigService.sendMail(prpdWapConfig,file);//发送邮�?
            FileTools.deleteFileByPath(imagePath, pathSecurityCheck);//删除临时路径下的文件

            //处理服务经理信息
            String userclassificationCode = addWapDTO.getUserclassificationCode();
            String groupCode = addWapDTO.getGroupCode();
            if(null != prpdWapConfig.getServicemanager() && !"".equals(prpdWapConfig.getServicemanager())){
                ElifeServicemanager elifeServicemanager = commonService.queryServiceManagerByCode(prpdWapConfig.getServicemanager());
                if(null == elifeServicemanager){
                    elifeServicemanager = commonService.selectByServiceManagerCode(prpdWapConfig.getServicemanager());
                    if(null != elifeServicemanager) {
                        commonService.deleteServiceManagerByKey(prpdWapConfig.getServicemanager());
                    }
                    commonService.insertServiceManager(prpdWapConfig.getServicemanager(), userclassificationCode, groupCode);
                }
            }
            //向销管系统推送服务经理信�?
            List<UtiiServiceManagerConfig> utiiServiceManagerConfigList = new ArrayList<>();
            UtiiServiceManagerConfig utiiServiceManagerConfig = new UtiiServiceManagerConfig();
            utiiServiceManagerConfig.setSystemCode("elife");
            utiiServiceManagerConfig.setRiskCode(prpdWapConfig.getRiskcode());
            utiiServiceManagerConfig.setAgentCode(prpdWapConfig.getAgentcode());
            utiiServiceManagerConfig.setComCode(prpdWapConfig.getComcode());
            utiiServiceManagerConfig.setHandler1Code(prpdWapConfig.getHandlercode());
            utiiServiceManagerConfig.setServiceManagerCode(prpdWapConfig.getServicemanager());
            utiiServiceManagerConfig.setServiceManagerName(prpdWapConfig.getServicemanagername());
            utiiServiceManagerConfigList.add(utiiServiceManagerConfig);
            commonService.sendServiceManagerInfo(utiiServiceManagerConfigList);
            resultVO.setFlag("success");
            resultVO.setUrl(common.getResultMsg());
            resultVO.setGroupFlag(groupFlag);
            resultVO.setImgPath(imgPath);
            // 车渠标识为是则推送车�?
            if ("CAR_AGENT".equals(getSessionUser().getLoginsource())) {
                sendCarAgent(prpdWapConfig, sessionId, linkUser);
            }
            if("WE3".equals(prpdWapConfig.getRiskcode())){
                wapConfigService.dealGZSPage(sessionId,prpdWapConfig.getUuid());
            }
            if("EBH".equals(prpdWapConfig.getRiskcode())){
                wapConfigService.dealHQPage(sessionId,prpdWapConfig);
            }
        }catch (Exception e){
            log.error(e.getMessage(),e);
            if(null == wapConfigService.queryWapConfig(prpdWapConfig.getUuid()) || null == wapConfigService.queryWapConfig(prpdWapConfig.getUuid()).getLinkurl() ||
                    "".equals(wapConfigService.queryWapConfig(prpdWapConfig.getUuid()).getLinkurl())){
                wapConfigService.deleteWapConfig(prpdWapConfig.getUuid());
            }
            throw new RuntimeException(e);
        }finally {
            if("WE3".equals(prpdWapConfig.getRiskcode())){
                wapConfigService.dropGZSPage(sessionId);
            }
        }
        return ApiResponse.businessOk(resultVO);
    }

    @Nullable
    private ApiResponse<AddWapVO> addWapConfigCombine(AddWapDTO addWapDTO, AddWapVO resultVO) {
        ArrayList<PrpdwapconfigCombine> wapConfigCombines = new ArrayList<>();
        for (WapConfigCombineDTO p : addWapDTO.getWapConfigCombineRiskInfoList()) {
            if (StringUtils.isBlank(p.getModelId())) {
                resultVO.setFlag("modelId blank error");
                resultVO.setMessage("模板不可为空，请修改�?");
                return ApiResponse.checkResult(resultVO);
            }
            PrpdwapconfigCombine configCombine = new PrpdwapconfigCombine();
            BeanUtils.copyProperties(p, configCombine);
            configCombine.setUuid(StringTools.getUUID());
            configCombine.setModelid(p.getModelId());
            configCombine.setRiskcode(addWapDTO.getAddproduct());
            configCombine.setLinkcode(addWapDTO.getAddwechatCode());
            configCombine.setAddplantype(p.getAddPlanType());
            wapConfigCombines.add(configCombine);
        }
        wapConfigService.addWapConfigCombineList(wapConfigCombines);
        return null;
    }

    @Nullable
    private ApiResponse<AddWapVO> checkWapP2(String sessionId, AddWapDTO addWapDTO) {
        String belongchannel = addWapDTO.getAddbelongchannel().split("-")[0];
        String riskCode = addWapDTO.getAddproduct();
        String combineRiskCode = addWapDTO.getCombineSaleRisk();
        String addRiskCodes = addWapDTO.getAddRiskCode();
        String linkCode = addWapDTO.getAddwechatCode();

        ApiResponse<AddWapVO> resultVO1 = checkP2(sessionId, belongchannel, riskCode, linkCode);
        if (resultVO1 != null) return resultVO1;
        if (StringUtils.isNotBlank(combineRiskCode)) {
            ApiResponse<AddWapVO> resultVO2 = checkP2(sessionId, belongchannel, combineRiskCode, linkCode);
            if (resultVO2 != null) return resultVO2;
        }
        if (StringUtils.isNotBlank(addRiskCodes)) {
            String[] addRiskCodesArray = addRiskCodes.split(",");
            for (String s : addRiskCodesArray) {
                ApiResponse<AddWapVO> resultVO3 = checkP2(sessionId, belongchannel, s, linkCode);
                if (resultVO3 != null) return resultVO3;
            }
        }
        return null;
    }

    @Nullable
    private ApiResponse<AddWapVO> checkP2(String sessionId, String belongchannel, String riskCode, String linkCode) {
        AddWapVO resultVO = new AddWapVO();
        //个非产品P2标识
        String clientrisktype = prpdriskMapper.selectByPrimaryKey(riskCode).getClientrisktype();
        String n5 = belongchannel.substring(4, 5);
        String n53 = belongchannel.substring(4, 7);
        if ("1".equals(clientrisktype)
                && ("2".equals(n5) || "4".equals(n5) || ("3".equals(n5) && !"3J2".equals(n53)))) {
            List<PlanResultVO> list = wapConfigService.getValidPlan(sessionId, linkCode, riskCode);
            if (list.stream().anyMatch(plan -> {
                String prpdriskclause = prpdwapplantempNewMapper.queryPlanListGroups(riskCode, null, null, plan.getPlanCode());
                return StringUtils.isNotBlank(prpdriskclause) && prpdriskclause.contains("P2");
            })) {
                resultVO.setFlag("P2Error");
                resultVO.setMessage("请验证P2");
                return ApiResponse.checkResult(resultVO);
            }
        }
        return null;
    }

    /**
     * 添加二维码链�?-方案校验
     * @param
     * @param sessionId sessionId
     * @return 校验结果 为空成功，否则返回错误信�?
     */
    public AddWapVO checkPlan(String riskCode, String combineSaleRisk, String linkCode, String sessionId, String addRiskCode) {
        AddWapVO resultVO = new AddWapVO();
        //查询该链接临时表所有方�?
        List<PlanResultVO> allPlanList = wapConfigService.getValidPlan(sessionId, linkCode, null);
        //根据产品进行分组
        Map<String, List<PlanResultVO>> groupByRisk = allPlanList.stream().collect(Collectors.groupingBy(PlanResultVO::getRiskCode));
        //校验方案
        List<PlanResultVO> list = groupByRisk.get(riskCode);
        if (CollectionUtils.isEmpty(list)) {
            resultVO.setFlag("plansError");
            resultVO.setMessage(riskCode + "产品：未配置方案信息，请联系上级省公司管理员确认�?");
            return resultVO;
        }
        if (StringUtils.isNotBlank(combineSaleRisk) && StringUtils.equals(combineSaleRisk, "MAIN")) {
            //主险，不继续校验
            return null;
        }
        //如果该字段不为空，则为ECL联合二维�?
        if (StringUtils.equals(combineSaleRisk, "ECL")) {
            List<PlanResultVO> combinePlanList = wapConfigService.getValidPlan(sessionId, linkCode, combineSaleRisk);
            if (CollectionUtils.isEmpty(combinePlanList)) {
                resultVO.setFlag("plansError");
                resultVO.setMessage(combineSaleRisk + "产品：未配置方案信息，请联系上级省公司管理员确认�?");
                return resultVO;
            }
            //多产品绑定出售，校验方案为一�?
            if (list.size() != 1) {
                resultVO.setFlag("plansError");
                resultVO.setMessage(riskCode + "产品：选择多个产品一起出单时，只能各选择一个方案，请修改后再提交�?");
                return resultVO;
            }
            if (combinePlanList.size() != 1) {
                resultVO.setFlag("plansError");
                resultVO.setMessage(combineSaleRisk + "产品：选择多个产品一起出单时，只能各选择一个方案，请修改后再提交�?");
                return resultVO;
            }
            //产品所选方案的保险期间类型、保险期间上限都必须有值不能是空的
            if (StringUtils.isBlank(list.get(0).getDimensionmark()) || StringUtils.isBlank(list.get(0).getDimensionupper())) {
                resultVO.setFlag("plansError");
                resultVO.setMessage(riskCode + "产品：所选方案的保险期间类型或保险期间上限值为空，请先将该方案维护完整后再使用此功能�?");
                return resultVO;
            }
            if (StringUtils.isBlank(combinePlanList.get(0).getDimensionmark()) || StringUtils.isBlank(combinePlanList.get(0).getDimensionupper())) {
                resultVO.setFlag("plansError");
                resultVO.setMessage(combineSaleRisk + "产品：所选方案的保险期间类型或保险期间上限值为空，请先将该方案维护完整后再使用此功能�?");
                return resultVO;
            }
            //主产品方案保险期间类型只能是�?(02)、月(03)、天(01)
            if (!"02,03,01".contains(list.get(0).getDimensionmark()) ) {
                resultVO.setFlag("plansError");
                resultVO.setMessage(riskCode + "产品：所选方案的保险期间类型是年、月、天时才支持使用�?");
                return resultVO;
            }
            //1.捆绑产品所选方案保险期间类型必须与主险种相�?
            if (Integer.parseInt(combinePlanList.get(0).getDimensionmark()) != Integer.parseInt(list.get(0).getDimensionmark())) {
                resultVO.setFlag("plansError");
                resultVO.setMessage( combineSaleRisk+"产品：保险期间类型需�?"+ riskCode +"产品的方案相同才能使�?");
                return resultVO;
            }
            //2.所选方案的上限�?<=主险种方案保险期间上�?
            if (Integer.parseInt(combinePlanList.get(0).getDimensionupper()) > Integer.parseInt(list.get(0).getDimensionupper())) {
                resultVO.setFlag("plansError");
                resultVO.setMessage( combineSaleRisk+"产品：保险期间上限需小于等于"+riskCode+"产品的方案才能使用�?");
                return resultVO;
            }
            //3.所选方案的上限*【投保份数】（指连投年数）的值需<=主险种方案上�?)
            if (StringUtils.isNotBlank(combinePlanList.get(0).getDimensionCount())
                    && Integer.parseInt(combinePlanList.get(0).getDimensionupper()) * Integer.parseInt(combinePlanList.get(0).getDimensionCount()) > Integer.parseInt(list.get(0).getDimensionupper())) {
                resultVO.setFlag("plansError");
                resultVO.setMessage(combineSaleRisk+"产品：总保障期限（保险期间上限×投保份数）不能超�?"+riskCode+"产品的方案上限，请修改�?");
                return resultVO;
            }
        } else if (StringUtils.equals(combineSaleRisk, "ADD")) {
            Set<String> risks = groupByRisk.keySet();
            if (StringUtils.isNotBlank(addRiskCode)) {
                risks = Arrays.stream(addRiskCode.split(",")).collect(Collectors.toSet());
            }
            //如果不为ECL出单，但多产品联合出�?
            for (String key : risks) {
                List<PlanResultVO> planResultVOS = groupByRisk.get(key);
                if (CollectionUtils.isEmpty(planResultVOS)) {
                    resultVO.setFlag("plansError");
                    resultVO.setMessage(key + "产品：未配置方案信息，请联系上级省公司管理员确认�?");
                    return resultVO;
                }
                //产品方案唯一性校�?
                if (planResultVOS.size() != 1) {
                    resultVO.setFlag("plansError");
                    resultVO.setMessage(key + "产品：仅支持添加一个方案�?");
                    return resultVO;
                }
                //非空校验
                if (StringUtils.isBlank(planResultVOS.get(0).getDimensionmark()) || StringUtils.isBlank(planResultVOS.get(0).getDimensionupper())) {
                    resultVO.setFlag("plansError");
                    resultVO.setMessage(key + "产品：所选方案的保险期间类型或保险期间上限值为空，请先将该方案维护完整后再使用此功能�?");
                    return resultVO;
                }
                //产品方案一年期校验
                if (!"02".equals(planResultVOS.get(0).getDimensionmark()) || 1 != Integer.parseInt(planResultVOS.get(0).getDimensionupper())) {
                    resultVO.setFlag("plansError");
                    resultVO.setMessage(key + "产品：仅支持选择一年期方案时使用�?");
                    return resultVO;
                }
            }
        }
        return null;
    }

    /**
     * 校验该链接下产品的方案和起保规则信息
     * @param prpdWapConfig  二维码链接信�?
     * @param riskCode  产品code
     * @param startInsureddate  保单固定起保日期
     * @param startInsureddateStart 固定起保规则有效起期
     * @param startInsureddateEnd   固定起保规则有效止期
     * @param isDefaultDateFlag 是否支持固定起保规则
     * @param defaultStartdate  学期
     * @return 校验结果 为空成功，否则返回错误信�?
     */
    @Nullable
    private ApiResponse<AddWapVO> checkDefaultDateInfo(Prpdwapconfig prpdWapConfig, String riskCode, String startInsureddate, String startInsureddateStart, String startInsureddateEnd, String isDefaultDateFlag, String defaultStartdate) {
        String comCode = getSessionUser().getBelongComcode();
        AddWapVO resultVO = new AddWapVO();
        String year = new SimpleDateFormat("yyyy").format(Calendar.getInstance().getTime());
        SimpleDateFormat sdf = new SimpleDateFormat("yyyy-MM-dd");
        long millis1 = 0;
        long millis2 = 0;
        try {
            if (StringUtils.isNotBlank(startInsureddate) && StringUtils.isNotBlank(startInsureddateEnd)) {
                Date d1 = sdf.parse(startInsureddate);
                Date d2 = sdf.parse(startInsureddateEnd);
                millis1 = d1.getTime();
                millis2 = d2.getTime();
            }
        } catch (ParseException e) {
            throw new RuntimeException(e);
        }

        if ("1".equals(isDefaultDateFlag)) {
            Uticompany utiCompany = uticompanyService.findUticompanyByPK(prpdWapConfig.getComcode());
            //查询该省级机构下有效期内支持的固定起保月�?
            List<String> semesterList = wapConfigService.getSemesters(utiCompany.getProvincecode(), new Date());
            if (!"99".equals(defaultStartdate) && semesterList.contains(defaultStartdate)) {
                if (millis1 != 0 && millis2 != 0 && millis2 >= millis1) {
                    List<WarrantyPeriodResult> dates = wapConfigService.getRegularDate(prpdWapConfig.getLinkcode(), comCode, year, defaultStartdate);
                    if (CollectionUtils.isEmpty(dates)) {
                        resultVO.setFlag("studentInfoError");
                        resultVO.setMessage(riskCode+"产品：未配置固定起保规则，请联系上级省公司管理员确认�?");
                        return ApiResponse.checkResult(resultVO);
                    }
                    List<String[]> datess = new ArrayList<>();
                    for (WarrantyPeriodResult date : dates) {
                        String[] array = new String[2];
                        array[0] = date.getValidTimeStart();
                        array[1] = date.getValidTimeEnd();
                        datess.add(array);
                    }
                    Date startDateRule = DateUtil.formatStringToDate(datess.get(0)[0], DateFormatter.Year_To_Day);
                    Date endDateRule = DateUtil.formatStringToDate(datess.get(0)[1], DateFormatter.Year_To_Day);
                    Date startDate = DateUtil.formatStringToDate(startInsureddateStart, DateFormatter.Year_To_Day);
                    Date endDate = DateUtil.formatStringToDate(startInsureddateEnd, DateFormatter.Year_To_Day);
                    if (startDateRule.compareTo(startDate) > 0 || endDateRule.compareTo(endDate) < 0) {
                        String start = sdf.format(startDateRule);
                        String end = sdf.format(endDateRule);
                        resultVO.setFlag("studentInfoError");
                        resultVO.setMessage(riskCode+"产品：当前链接的固定起保有效起止期与固定起保规则不符，固定起保规则有效起止期为：�?" + start + "�?-�?" + end + "】。如有疑问，请联系上级省公司管理员确认�?");
                        return ApiResponse.checkResult(resultVO);
                    }
                }
            } else {//99其他月份，不校验固定起保规则
                Date startDate = DateUtil.formatStringToDate(startInsureddate, DateFormatter.Year_To_Day);
                Date startDateValidEnd = DateUtil.formatStringToDate(startInsureddateEnd, DateFormatter.Year_To_Day);
                if (null != startDate && startDate.compareTo(startDateValidEnd) < 1) {//起保日期大于有效止期
                    resultVO.setMessage(riskCode+"产品：固定起保选择其他月份，固定起保有效止期应小于固定起保日期");
                    resultVO.setFlag("error");
                    return ApiResponse.checkResult(resultVO);
                }
            }
            Date startDates = DateUtil.formatStringToDate(startInsureddate, DateFormatter.Year_To_Day);
            Date startDateValidEnd = DateUtil.formatStringToDate(startInsureddateEnd, DateFormatter.Year_To_Day);
            if (null != startDateValidEnd && startDateValidEnd.compareTo(startDates) >= 0 && "0".equals(prpdWapConfig.getSchoolinputmodel()) && "0".equals(prpdWapConfig.getPresetstudent())) {//起保日期大于有效止期
                resultVO.setMessage(riskCode+"产品：固定起保有效止期大于固定起保日期时,学校录入模式不能选择录单时填�?");
                resultVO.setFlag("error");
                return ApiResponse.checkResult(resultVO);
            }

            prpdWapConfig.setImmediatestartinsuranceflag("");//即时起保为空
        }
        return null;
    }

    /**
     * 校验该链接下产品终保规则信息
     *
     * @param prpdWapConfig 二维码链接信�?
     * @return 校验结果 为空成功，否则返回错误信�?
     */
    @Nullable
    private ApiResponse<AddWapVO> checkDefaultEndDateInfo(Prpdwapconfig prpdWapConfig, AddWapDTO addWapDTO) {
        AddWapVO resultVO = new AddWapVO();
        String belongComcode = getSessionUser().getBelongComcode();
        String provincecode = uticompanyService.findUticompanyByPK(belongComcode).getProvincecode();
        Uticonfig defaultEndDateCheckSwitch = uticonfigService.findByPKAndValidstatus("1", "defaultEndDateCheck_switch", provincecode, "COM");
        //当开关defaultEndDateCheck打开且当isDefaultEndDateFlag = 1时，添加校验�?
        if ( "1".equals(addWapDTO.getIsDefaultEndDateFlag())) {
            if (null == defaultEndDateCheckSwitch || !"Y".equals(defaultEndDateCheckSwitch.getConfigvalue())) {
                resultVO.setFlag("endDateInfoCheckSwitchError");
                resultVO.setMessage(prpdWapConfig.getRiskcode()+"产品：终保规则配置功能，未配置固定终保校验规�?");
                return ApiResponse.checkResult(resultVO);
            }
            //①主产品riskcode为ECD或EEW
            if (!defaultEndDateCheckSwitch.getExtend1().contains(prpdWapConfig.getRiskcode())) {
                resultVO.setFlag("endDateInfoRiskCodeError");
                resultVO.setMessage(prpdWapConfig.getRiskcode()+"产品：终保规则配置功能，未配置固定终保校验规�?");
                return ApiResponse.checkResult(resultVO);
            }
            //②combineSaleRisk= “ECL�?
            if (!StringUtils.equals(addWapDTO.getCombineSaleRisk(), "ECL")) {
                resultVO.setFlag("endDateInfoRiskCodeError");
                resultVO.setMessage(prpdWapConfig.getRiskcode()+"产品：终保规则配置功能，仅在使用ECL产品同步出单时支�?");
                return ApiResponse.checkResult(resultVO);
            }
            //③isDefaultDateFlag != 1
            if ("1".equals(addWapDTO.getIsDefaultDateFlag())) {
                resultVO.setFlag("endDateInfoRiskCodeError");
                resultVO.setMessage(prpdWapConfig.getRiskcode()+"产品：终保规则配置功能，需"+prpdWapConfig.getRiskcode()+"产品不配置起保规�?");
                return ApiResponse.checkResult(resultVO);
            }
            //④方案的“保险期间”类型为03，保险期间的【上限�?>【下限�?
            String sessionId = StringTools.check(addWapDTO.getSessionId());
            List<PlanResultVO> planList = wapConfigService.getValidPlan(sessionId, prpdWapConfig.getLinkcode(), prpdWapConfig.getRiskcode());
            if (!planList.stream().allMatch(plan ->
                    "03".equals(plan.getDimensionmark())
                    && StringUtils.isNotBlank(plan.getDimensionupper())
                    && StringUtils.isNotBlank(plan.getDimensionlower())
                    && Integer.parseInt(plan.getDimensionupper()) > Integer.parseInt(plan.getDimensionlower()))) {
                resultVO.setFlag("endDateInfoRiskCodeError");
                resultVO.setMessage(prpdWapConfig.getRiskcode()+"产品：终保规则配置功能，需"+prpdWapConfig.getRiskcode()+"产品所选方案的保险期间类型为【月】且保险期间的上下限不相�?");
                return ApiResponse.checkResult(resultVO);
            }
            //⑤保单固定终保日�?>当前日期
            SimpleDateFormat sdf = new SimpleDateFormat("yyyy-MM-dd");
            try {
                if (sdf.parse(addWapDTO.getDefaultEndDate()).before(new Date())) {
                    resultVO.setFlag("endDateInfoRiskCodeError");
                    resultVO.setMessage(prpdWapConfig.getRiskcode()+"产品：终保规则配置功能，保单固定终保日期需大于当前日期");
                    return ApiResponse.checkResult(resultVO);
                }
            } catch (ParseException e) {
                log.error(e.getMessage(), e);
                resultVO.setFlag("endDateInfoRiskCodeError");
                resultVO.setMessage("终保规则配置功能，日期转化异�?");
                return ApiResponse.checkResult(resultVO);
            }
        }
        return null;
    }

    /**
     * 修改二维码链�?
     * @param reqModel
     * @return
     */
    @Transactional
    public ApiResponse editLink(ReqModel<AddWapDTO> reqModel){
        //校验登录渠道
        if ("CAR_AGENT".equals(getSessionUser().getLoginsource())) {
            reqModel.getBody().setLoginsource("CAR_AGENT");
        }
        AddWapDTO addWapDTO = reqModel.getBody();
        AddWapVO resultVO = new AddWapVO();
        SessionUser sessionUser = getSessionUser();
        Prpdwapconfig prpdWapConfig = null;
        Date date = new Date();
        String comcode = sessionUser.getBelongComcode();
        String sessionid = StringTools.check(addWapDTO.getSessionId());
        String uuid = StringTools.check(addWapDTO.getUuid());
        String fileChangFlag = addWapDTO.getFileChangFlag();
        String groupFlag = "0";

        Prpdcompany prpdcompany = new Prpdcompany();
        SqlSessionFactory sessionFactory = ApplicationContextRegister.getBean("gaussDBSqlSessionFactory",SqlSessionFactory.class);
        SqlSession sqlSession = null;
        sqlSession = sessionFactory.openSession(ExecutorType.BATCH, false);
        sqlSession.getMapper(PrpdwapconfigUserMapper.class);
        sqlSession.getMapper(PrpduserplanextendMapper.class);
        try
        {
            prpdWapConfig = wapConfigService.getPrpdwapconfigByUuid(uuid);
            addWapDTO.setAddproduct(prpdWapConfig.getRiskcode());
            addWapDTO.setAddwechatCode(prpdWapConfig.getLinkcode());
            String usertype  = sessionUser.getUserType();
            // 路径校验开�? 0：关闭，1：打开
            String pathSecurityCheck = uticonfigService.findByPKAndValidstatus("1","path_security_check","00000000","COM").getConfigvalue().trim();
            //商团产品不校�?
            Uticonfig groupSwitch= uticonfigService.findByPKAndValidstatus("1", "wap_group_switch", "10000000", "COM");
            String groupSwitchFlag = "Y";
            if(null != groupSwitch && groupSwitch.getConfigvalue().indexOf(prpdWapConfig.getRiskcode())>-1){
                groupSwitchFlag = "N";
            }
            if("Y".equals(groupSwitchFlag)){//非商团校�?
                Uticonfig lifeSwitch= uticonfigService.findByPKAndValidstatus("1", "wap_life_switch", "10000000", "COM");
                if(null != lifeSwitch && "Y".equals(lifeSwitch.getConfigvalue())){
                    //包含E W L险不让配置互联网方案链接
                    if(prpdWapConfig.getRiskcode().startsWith("E") || prpdWapConfig.getRiskcode().startsWith("W") || prpdWapConfig.getRiskcode().startsWith("L")){
                        groupFlag = "1";
                    }
                }
            }else{//商团校验
                groupFlag = "1";
            }
            ElfSysUser elfSysUser = new ElfSysUser();
            //addbelonguser
            if (StringUtils.isNoneBlank(addWapDTO.getAddbelonguser())) {
                String[] split = addWapDTO.getAddbelonguser().split("-");
                String newusercode = split[0];
                elfSysUser = elfSysUserMapper.selectByUserCode(newusercode);
            }
            if (StringUtils.isBlank(elfSysUser.getNewusercode())|| 8 != elfSysUser.getNewusercode().length()) {
                resultVO.setFlag("error");
                resultVO.setMessage("归属业务员工号不�?8位，请先在人员管理更新归属业务员信息");
                return ApiResponse.checkResult(resultVO);
            }
            if (!"0".equals(addWapDTO.getIfCheckP2())) {
                ApiResponse<AddWapVO> resultVO1 = checkWapP2(sessionid, addWapDTO);
                if (resultVO1 != null) return resultVO1;
            }

            String linkcode = prpdWapConfig.getLinkcode();
            String wechatName = addWapDTO.getAddwechatName();
            String belonguserphone = addWapDTO.getAddbelonguserphone();
            String sendmessage = addWapDTO.getAddsendmessage();
            String belonguseremail = addWapDTO.getBelonguseremail();
            String sendemail = addWapDTO.getAddsendemail();
            String agestart = addWapDTO.getAddapplyagestart();
            String ageend = addWapDTO.getAddapplyageend();
            String explain = addWapDTO.getAddexplain();
            String notice = addWapDTO.getAddnotice();
            String startDate = addWapDTO.getAddstartdate() + " 00:00:00";
            String endDate = addWapDTO.getAddenddate() + " 23:59:59";
            String defaultstartdate = addWapDTO.getDefaultDate();
            String defaultstarthourflag = addWapDTO.getDateFlag();
            String handler2sendmsg = addWapDTO.getHandler2sendmsg();
            String handler2sendmail = addWapDTO.getHandler2sendemail();
            String handlersendmsg = addWapDTO.getHandlersendmsg();
            String handlersendmail = addWapDTO.getHandlersendmail();
            String monthstart=addWapDTO.getAddapplymonthstart();
            String monthend=addWapDTO.getAddapplymonthend();
            String salearea = addWapDTO.getSalearea();
            String numberofinsurer = addWapDTO.getNumberofinsurer();//ZFO被保险人�?
            String uniformSocialCreditCode = addWapDTO.getUniformSocialCreditCode();//统一社会信用代码
            String organizeName = addWapDTO.getOrgancname();//组织机构名称
            String organizeCode = addWapDTO.getOrgancode();//组织机构代码
            String plantype = addWapDTO.getPlantype();//方案类型，AB�?
            String insuredperiodinfo = addWapDTO.getInsuredperiodinfo();//EAR责任期间类型
            String acceptParameterFlag = addWapDTO.getAcceptParameterFlag();//是否接受外部系统通过网址传入投保参数 标识
            String involvedCoinsFlag = addWapDTO.getInvolvedCoinsFlag();//本二维码涉及共保标识�?0：否�?1：是
            String involvedJoinsFlag = addWapDTO.getInvolvedJoinsFlag();//本二维码涉及联保标识�?0：否�?1：是
            String authorizationFlag = addWapDTO.getAuthorizationFlag(); //是否添加个人信息授权书标�? �?0：否�?1：是
            String immediateStartInsuranceFlag = addWapDTO.getImmediateStartInsuranceFlag();//EAK、EAJ、EDB、EBJ增加“即时起保”的选择项目  分钟
            String belongusercode = addWapDTO.getBelongusercode();//归属出单网点
            String startdatetohourflag = addWapDTO.getStartdatetohourflag();
            String remark = addWapDTO.getRemark();
            String userclassificationCode = addWapDTO.getUserclassificationCode();
            String groupCode = addWapDTO.getGroupCode();
            String agentsalescode = addWapDTO.getAgentsalescode();  //交叉销售员工号
            String agentsalesname = addWapDTO.getAgentsalesname();  //交叉销售人员名�?
            String organcode = addWapDTO.getOrgancode();  //交叉销售机构代�?
            String organcname = addWapDTO.getOrgancname();  //交叉销售机构名�?
            String schoolprovince = addWapDTO.getSchoolprovince();  //交叉销售机构名�?
            String schoolcity = addWapDTO.getSchoolcity();  //交叉销售机构名�?
            String schoolcountry = addWapDTO.getSchoolcountry();  //交叉销售机构名�?
            String schoolGradeClassFlag = addWapDTO.getSchoolgradeclassflag();

            String officialAccountsShowFlag = addWapDTO.getOfficialAccountsShowFlag();
            String startDateUserControlFlag = addWapDTO.getStartDateUserControlFlag();
            String isHolderSignature = addWapDTO.getIsHolderSignature();
            String isInputEstateAddress = addWapDTO.getIsInputEstateAddress();
            String  supportEBIFlag= addWapDTO.getSupportEBIFlag();
            String storecode = addWapDTO.getStorecode();
            String  storename= addWapDTO.getStorename();

            prpdWapConfig.setComcode(addWapDTO.getAddbelonginst().split("-")[0]);                 //归属机构
            prpdWapConfig.setComcname(addWapDTO.getAddbelonginst().split("-")[1]);               //归属机构名称
            prpdWapConfig.setAgentcode(addWapDTO.getAddbelongchannel().split("-")[0]);            //归属渠道代码
            prpdWapConfig.setAgentcname(addWapDTO.getAddbelongchannel().split("-")[1]);          //归属渠道名称
            prpdWapConfig.setAddRiskCode(addWapDTO.getAddRiskCode());
            //归属业务员信�?
            if(null != addWapDTO.getAddbelonguser() && !"".equals(addWapDTO.getAddbelonguser())){
                prpdWapConfig.setBelongusercode(addWapDTO.getAddbelonguser().split("-")[0]);  //归属业务员代�?
                prpdWapConfig.setBelongusername(addWapDTO.getAddbelonguser().split("-")[1]);  //归属业务员姓�?
            }
            if(null != addWapDTO.getHandler() && !"".equals(addWapDTO.getHandler())){
                prpdWapConfig.setHandlercode(addWapDTO.getHandler().split("-")[0]);   //经办人代�?
                prpdWapConfig.setHandlername(addWapDTO.getHandler().split("-")[1]);   //经办人姓�?
            }

            if(null != salearea && !"".equals(salearea.trim())){
                prpdWapConfig.setSalearea(salearea);
            }

            if ("on".equals(addWapDTO.getAddsendmessage())) {

                prpdWapConfig.setBelongusersendmsg("1"); //归属业务员发送短�?

            }else{
                prpdWapConfig.setBelongusersendmsg("0"); //归属业务员发送短�?
            }
            if("on".equals(addWapDTO.getAddsendemail())){
                prpdWapConfig.setBelongusersendmail("1");
            }else{
                prpdWapConfig.setBelongusersendmail("0");
            }

            if(null != agestart && !"".equals(agestart)){
                prpdWapConfig.setAgestart(BigDecimal.valueOf(Integer.valueOf(agestart)));
            }else{
                prpdWapConfig.setAgestart(null);
            }

            if(null != ageend && !"".equals(ageend)){
                prpdWapConfig.setAgeend(BigDecimal.valueOf(Integer.valueOf(ageend)));
            }else{
                prpdWapConfig.setAgeend(null);
            }
            if(null!=monthstart && !"".equals(monthstart)){    //适用年龄月份
                prpdWapConfig.setMonthstart(BigDecimal.valueOf(Integer.parseInt(monthstart)));  //适用年龄月份起始�?
            }else {
                prpdWapConfig.setMonthstart(null);
            }
            if(null!=monthend && !"".equals(monthend)){
                prpdWapConfig.setMonthend(BigDecimal.valueOf(Integer.parseInt(monthend)));  //适用年龄月份终止�?
            }else {
                prpdWapConfig.setMonthend(null);
            }
            if("on".equals(handler2sendmsg)){
                prpdWapConfig.setHandler2sendmsg("1"); //第二业务联系人是否发送短信标�?
            }else {
                prpdWapConfig.setHandler2sendmsg("0");
            }

            if("on".equals(handler2sendmail)){ //第二业务联系人是否发送邮件标�?
                prpdWapConfig.setHandler2sendmail("1");
            }else{
                prpdWapConfig.setHandler2sendmail("0");
            }
            if("on".equals(handlersendmsg)){      //经办人是否发送短信标�?
                prpdWapConfig.setHandlersendmsg("1");
            }else {
                prpdWapConfig.setHandlersendmsg("0");
            }
            if("on".equals(handlersendmail)){  //经办人是否发送邮件标�?
                prpdWapConfig.setHandlersendmail("1");
            }else {
                prpdWapConfig.setHandlersendmail("0");
            }
            if(null!=acceptParameterFlag && !"".equals(acceptParameterFlag)){
                prpdWapConfig.setAcceptparameterflag("1");
            }else{
                prpdWapConfig.setAcceptparameterflag("0");
            }
            if(null != involvedCoinsFlag && !"".equals(involvedCoinsFlag)){
                prpdWapConfig.setInvolvedcoinsflag("1");
            }else{
                prpdWapConfig.setInvolvedcoinsflag("0");
            }
            //是否涉及联保
            if(null != involvedJoinsFlag && !"".equals(involvedJoinsFlag)){
                prpdWapConfig.setInvolvedjoinsflag("1");
            }else{
                prpdWapConfig.setInvolvedjoinsflag("0");
            }
            //是否添加个人信息授权�?
            if(null != authorizationFlag && !"".equals(authorizationFlag)){
                prpdWapConfig.setAuthorizationflag("1");
            }else{
                prpdWapConfig.setAuthorizationflag("0");
            }
            //归属业务员发送企微通知
            if ("on".equals(addWapDTO.getNoticeFlag())) {
                prpdWapConfig.setNoticeFlag("1");
            }else{
                prpdWapConfig.setNoticeFlag("0");
            }

            //是否录入其他被保险人明细
            if ("on".equals(addWapDTO.getInsureddetailsFlag())) {
                prpdWapConfig.setInsureddetailsFlag("1");
            }else{
                prpdWapConfig.setInsureddetailsFlag("0");
            }
            //默认起保日期是否允许用户修改
            if ("on".equals(addWapDTO.getChangDefaultDateFlag())) {
                prpdWapConfig.setChangDefaultDateFlag("1");
            }else{
                prpdWapConfig.setChangDefaultDateFlag("0");
            }
            //是否需支持EBI同步出单
            if("on".equals(supportEBIFlag)){
                prpdWapConfig.setSupportebiflag("1");
            }else{
                prpdWapConfig.setSupportebiflag("0");
            }
            prpdWapConfig.setImmediatestartinsuranceflag(immediateStartInsuranceFlag);
            //新的group不一定等于网点，会导致订单关联查询的时候存在问题，优化调整取第二个
            if(null!=belongusercode && !"".equals(belongusercode)){
                prpdWapConfig.setExtend2(belongusercode.split("-")[0]);
            }else{
                prpdWapConfig.setExtend2("");
            }
            if(null!= notice && !"".equals(notice)){
                prpdWapConfig.setInsurednotes(notice);
            }else{
                prpdWapConfig.setInsurednotes("");
            }
            prpdWapConfig.setSchoolscope(addWapDTO.getTypeOfSchool());  //学校类型
            prpdWapConfig.setPresetstudent(addWapDTO.getPresetstudent()); //是否预置学生信息
            prpdWapConfig.setClassflag(addWapDTO.getClassFlag()); //班级录入模式
            prpdWapConfig.setSchoolinputmodel(addWapDTO.getSchoolinputmodel());//学校录入模式

            prpdWapConfig.setStartInsureddateStart(addWapDTO.getStartInsureddateStart()==null?"":addWapDTO.getStartInsureddateStart());
            prpdWapConfig.setStartInsureddateEnd(addWapDTO.getStartInsureddateEnd()==null? "":addWapDTO.getStartInsureddateEnd());
            prpdWapConfig.setStartinsureddate(null == addWapDTO.getStartInsureddate()?"":addWapDTO.getStartInsureddate());//学幼险起保日�?
            prpdWapConfig.setIfAllowSelectLastYearRenewalDate(null == addWapDTO.getIfAllowSelectLastYearRenewalDate()?"":addWapDTO.getIfAllowSelectLastYearRenewalDate());

            if("ECD".equals(prpdWapConfig.getRiskcode()) || "ECL".equals(prpdWapConfig.getRiskcode()) || "EEW".equals(prpdWapConfig.getRiskcode()) || "ECE".equals(prpdWapConfig.getRiskcode()) || "LCJ".equals(prpdWapConfig.getRiskcode()) || "ZKF".equals(prpdWapConfig.getRiskcode())){
                prpdWapConfig.setExtend3(addWapDTO.getDefaultStartdate());
                //学幼险固定起保校�?
                ApiResponse<AddWapVO> checkRiskResult = checkDefaultDateInfo(prpdWapConfig,  prpdWapConfig.getRiskcode(), addWapDTO.getStartInsureddate(),addWapDTO.getStartInsureddateStart(), addWapDTO.getStartInsureddateEnd(), addWapDTO.getIsDefaultDateFlag(), addWapDTO.getDefaultStartdate());
                if (checkRiskResult != null) return checkRiskResult;
                if (StringUtils.isNotBlank(addWapDTO.getCombineSaleRisk())) {
                    prpdWapConfig.setCombineSaleRisk(addWapDTO.getCombineSaleRisk());
                    prpdWapConfig.setIsDefaultDateFlagCombine(addWapDTO.getIsDefaultDateFlagCombine());
                    prpdWapConfig.setDefaultStartDateCombine(addWapDTO.getDefaultStartDateCombine());
                    prpdWapConfig.setStartInsuredDateCombine(addWapDTO.getStartInsuredDateCombine());
                    prpdWapConfig.setStartDateUserControlFlagCombine(addWapDTO.getStartDateUserControlFlagCombine());
                    prpdWapConfig.setStartInsuredDateStartCombine(addWapDTO.getStartInsuredDateStartCombine());
                    prpdWapConfig.setStartInsuredDateEndCombine(addWapDTO.getStartInsuredDateEndCombine());
                    prpdWapConfig.setIfAllowSelectLastYearRenewalDateCombine(null == addWapDTO.getIfAllowSelectLastYearRenewalDateCombine()?"":addWapDTO.getIfAllowSelectLastYearRenewalDateCombine());
                    ApiResponse<AddWapVO> checkCombineRiskResult = checkDefaultDateInfo(prpdWapConfig, addWapDTO.getCombineSaleRisk(), addWapDTO.getStartInsuredDateCombine(),addWapDTO.getStartInsuredDateStartCombine(), addWapDTO.getStartInsuredDateEndCombine(), addWapDTO.getIsDefaultDateFlagCombine(), addWapDTO.getDefaultStartDateCombine());
                    if (checkCombineRiskResult != null) return checkCombineRiskResult;
                }
            }
            //方案校验
            //方案校验
            String combineType = "MAIN";
            if ("ECL".equals(prpdWapConfig.getCombineSaleRisk())) {
                combineType = "ECL";
            } else if (StringUtils.isNotBlank(prpdWapConfig.getAddRiskCode())) {
                combineType = "ADD";
            }
            AddWapVO checkPlanResult = checkPlan(prpdWapConfig.getRiskcode(), combineType, prpdWapConfig.getLinkcode(), sessionid, addWapDTO.getAddRiskCode());
            if (checkPlanResult !=  null) return ApiResponse.checkResult(checkPlanResult);
            ApiResponse<AddWapVO> checkDefaultEndDateInfoResult = checkDefaultEndDateInfo(prpdWapConfig,  addWapDTO);
            if (checkDefaultEndDateInfoResult != null) return checkDefaultEndDateInfoResult;
            //ZFO被保险人�?
            if("ZFO".equals(prpdWapConfig.getRiskcode()) || "EB5".equals(prpdWapConfig.getRiskcode())){
                if(null != numberofinsurer && !"".equals(numberofinsurer.trim())){
                    prpdWapConfig.setNumberofinsurer(new Integer(numberofinsurer));
                }else{
                    prpdWapConfig.setNumberofinsurer(0);
                }
            }else if("ECD".equals(prpdWapConfig.getRiskcode()) || "ECL".equals(prpdWapConfig.getRiskcode()) || "EEW".equals(prpdWapConfig.getRiskcode()) || "ECE".equals(prpdWapConfig.getRiskcode()) || "LCJ".equals(prpdWapConfig.getRiskcode()) || "ZKF".equals(prpdWapConfig.getRiskcode())){
                prpdWapConfig.setExtend3(addWapDTO.getDefaultStartdate());
                //学校省市�?
                prpdWapConfig.setSchoolprovince(null ==schoolprovince?"":schoolprovince);
                prpdWapConfig.setSchoolcity(null ==schoolcity?"":schoolcity);
                prpdWapConfig.setSchoolcountry(null ==schoolcountry?"":schoolcountry);
                //保存修改的学生信�?
                String errormsg = "";
                if(Integer.parseInt(wapConfigService.countvalidStaffInfoTemp(sessionid,"1","0"))>0){
                    errormsg = "存在错误的学生信息，请更正后重试�?";
                    resultVO.setFlag("studentInfoError");
                    resultVO.setMessage(errormsg);
                    return ApiResponse.checkResult(resultVO);
                }else{
                    List<InsuredResultVO> repeatlist = wapConfigService.checkRepeatStaffInfo(sessionid,"1");
                    if(null !=repeatlist && repeatlist.size()>0){ //有重复数�?
                        List stuNames = wapConfigService.getStaffNameByIdNo(sessionid, "1", repeatlist.get(0).getIdentifyType(), repeatlist.get(0).getIdentifyNumber());
                        errormsg = "学生�?";
                        for(int i =0;i<stuNames.size();i++){
                            if(i<(stuNames.size()-1)){
                                errormsg+=(stuNames.get(i).toString()+",");
                            }else{
                                errormsg+=(stuNames.get(i).toString());
                            }
                        }
                        errormsg+=" 证件号重�?,请更正后重试";
                        resultVO.setFlag("studentInfoError");
                        resultVO.setMessage(errormsg);
                        return ApiResponse.checkResult(resultVO);
                    }
                }
                if("1".equals(addWapDTO.getClassFlag())){
                    List<Prpdwapschoolinfotemp> schoolInfos = wapConfigService.queryClassInfo(sessionid);
                    for(Prpdwapschoolinfotemp schoolInfo : schoolInfos){
                        String college = null == schoolInfo.getCollege()?"":schoolInfo.getCollege();
                        String major = null == schoolInfo.getMajor()?"":schoolInfo.getMajor();
                        if(("".equals(college)&& !"".equals(major))||(!"".equals(college)&& "".equals(major))){
                            resultVO.setFlag("classInfoError");
                            resultVO.setMessage("年级班级信息中，院系和专业需成对录入�?");
                            return ApiResponse.checkResult(resultVO);
                        }
                    }
                    if("0".equals(prpdWapConfig.getSchoolinputmodel())){
                        for(Prpdwapschoolinfotemp schoolInfo : schoolInfos){
                            String school = null == schoolInfo.getSchool()?"":schoolInfo.getSchool();
                            if(!"".equals(school)){
                                resultVO.setFlag("classInfoError");
                                resultVO.setMessage("“学校录入模式”为“录单时填写”，导入年级班级信息时不能再导入学校");
                                return ApiResponse.checkResult(resultVO);
                            }
                        }
                    }
                    if(Integer.parseInt(wapConfigService.countvalidClassTemp(sessionid,"0"))>0)
                    {
                        resultVO.setFlag("studentInfoError");
                        resultVO.setMessage("存在错误的学生信息，请更正后重试�?");
                        return ApiResponse.checkResult(resultVO);
                    }
                    if("1".equals(addWapDTO.getSchoolinputmodel()) || "2".equals(addWapDTO.getSchoolinputmodel())){
                        List<String> schoolNameList = wapConfigService.checkSchoolAndClassByid(sessionid);
                        if(null !=schoolNameList && schoolNameList.size()>0){
                            resultVO.setFlag("studentInfoError");
                            resultVO.setMessage("年级班级预置信息中的学校与学校信息中学校不匹配，请修�?!!");
                            return ApiResponse.checkResult(resultVO);
                        }
                    }
                }
                if("1".equals(addWapDTO.getSchoolinputmodel())|| "2".equals(addWapDTO.getSchoolinputmodel())){
                    String schoolflag = wapConfigService.checkSchoolinfoByconfig(prpdWapConfig,sessionid);
                    if("schooladressflag".equals(schoolflag)){
                        resultVO.setFlag("schoolNotMatched");
                        resultVO.setMessage("学校地址与学校信息中地址不匹配，请修改！");
                        return ApiResponse.checkResult(resultVO);
                    }else if("schooltypeflag".equals(schoolflag)){
                        resultVO.setFlag("schoolNotMatched");
                        resultVO.setMessage("学校类型与学校信息中类型不匹配，请修改！");
                        return ApiResponse.checkResult(resultVO);
                    }
                }
            }else if( "EAS,ECG,EHB,EGA,EAT,ECN,EDN,EBU".indexOf(prpdWapConfig.getRiskcode()) !=-1 ){
                prpdWapConfig.setMedicalname(addWapDTO.getMedicalname());//ECG EHB 医疗机构名称
                if("ECG".equals(prpdWapConfig.getRiskcode()) || "EHB".equals(prpdWapConfig.getRiskcode())){
                    prpdWapConfig.setInterventiontreatmenttype(addWapDTO.getInterventionTreatmentType());
                    prpdWapConfig.setInterventiontreatmencontent(addWapDTO.getInterventionTreatmenContent());
                }
            }

            //EAR责任期间类型
            if("EAR".equals(prpdWapConfig.getRiskcode())){
                prpdWapConfig.setInsuredperiodinfo(insuredperiodinfo);
            }
            prpdWapConfig.setSuitablecrowd(explain);//适用人群说明
            if ("001".equals(sessionUser.getUserType()) || "002".equals(sessionUser.getUserType())) {
                prpdWapConfig.setInsurednotes(notice);//投保须知
            }
            Uticompany utiCompany = uticompanyService.findUticompanyByPK(prpdWapConfig.getComcode()); //获取机构
            Uticonfig configs = uticonfigService.findByPKAndValidstatus("1", "startdatetohourflag_"+prpdWapConfig.getRiskcode(), "10000000", "COM");
            if(configs != null && configs.getConfigvalue() !=null && configs.getConfigvalue().indexOf(utiCompany.getProvincecode()) != -1 ){
                prpdWapConfig.setStartdatetohourflag(startdatetohourflag);
            }
            prpdWapConfig.setAgentsalescode(agentsalescode); //交叉销售员工号
            prpdWapConfig.setAgentsalesname(agentsalesname); //交叉销售人员名�?
            prpdWapConfig.setOrgancode(organcode); //交叉销售机构代�?
            prpdWapConfig.setOrgancname(organcname); //交叉销售机构名�?

            // 与投保人关系 �?  默认�?
            prpdWapConfig.setHolderrelationship(null == addWapDTO.getTypeOfHolder() ? "" : addWapDTO.getTypeOfHolder().trim());
            prpdWapConfig.setInsuredrelationship(null == addWapDTO.getTypeOfInsured() ? "" : addWapDTO.getTypeOfInsured().trim());
            prpdWapConfig.setPupillusrelationship(null == addWapDTO.getTypeOfPupillus() ? "" : addWapDTO.getTypeOfPupillus().trim());
            prpdWapConfig.setDefaultholderrelation(null == addWapDTO.getDefaultHolder() ? "" : addWapDTO.getDefaultHolder().trim());
            prpdWapConfig.setDefaultinsuredrelation(null == addWapDTO.getDefaultInsured() ? "" : addWapDTO.getDefaultInsured().trim());
            prpdWapConfig.setDefaultpupillusrelation(null == addWapDTO.getDefaultPupillus() ? "" : addWapDTO.getDefaultPupillus().trim());

            prpdWapConfig.setLinkname(wechatName);//链接名称
            prpdWapConfig.setQrfile(wechatName);//二维码文件名
            prpdWapConfig.setBelonguserphone(belonguserphone);//归属业务员手机号
            prpdWapConfig.setBelonguseremail(belonguseremail);//邮箱
            prpdWapConfig.setValidtimestart(DateUtil.formatStringToDate(startDate, DateFormatter.Year_To_Second));
            prpdWapConfig.setValidtimeend(DateUtil.formatStringToDate(endDate, DateFormatter.Year_To_Second));
            prpdWapConfig.setDefaultstartdate(defaultstartdate);
            prpdWapConfig.setDefaultenddate(addWapDTO.getDefaultStartdate());
            prpdWapConfig.setDefaultstarthourflag(defaultstarthourflag);
            prpdWapConfig.setOperatetimeforhis(date);
            prpdWapConfig.setUpdateplanendtime(date);
            prpdWapConfig.setHandler2name(addWapDTO.getHandler2name()); //第二业务联系�?
            prpdWapConfig.setHandler2phone(addWapDTO.getHandler2phone()); //第二业务联系人电话号
            prpdWapConfig.setHandler2email(addWapDTO.getHandler2email()); //第二业务联系人邮�?
            prpdWapConfig.setHandlerphone(addWapDTO.getHandlerphone());  //经办人电话号
            prpdWapConfig.setHandleremail(addWapDTO.getHandleremail()); //经办人邮�?
            prpdWapConfig.setSaleslead(addWapDTO.getSaleslead());    //促销导语
            prpdWapConfig.setRationcount(Integer.valueOf(addWapDTO.getRationcount())); //最高投保份�?
            prpdWapConfig.setLinklasteditcode(sessionUser.getUserCode());     //链接最后修改人代码
            prpdWapConfig.setLinklasteditname(sessionUser.getUsername());    //链接最后修改人名称
            prpdWapConfig.setBelonguserflag(addWapDTO.getBelonguserflag());  //在页面是否展示信�?
            if("001".equals(usertype) || "002".equals(usertype)){
                prpdWapConfig.setProductnickname(addWapDTO.getProductnickname());   //产品花名
            }
            prpdWapConfig.setSharelead(addWapDTO.getSharelead());           //分享导语
            prpdWapConfig.setClassscope(addWapDTO.getClassScope());  //班级
            prpdWapConfig.setSchoolgradeclassflag(schoolGradeClassFlag);  //学校年级班级是否必录
            prpdWapConfig.setBatchno(addWapDTO.getBatchno());//多渠道方�?

            prpdWapConfig.setStartinsureddate(null==addWapDTO.getStartInsureddate()?"":addWapDTO.getStartInsureddate());//学幼险起保日�?
            prpdWapConfig.setIsdefaultdateflag(addWapDTO.getIsDefaultDateFlag());//是否固定保险期间--学幼险是否固定起�?
            prpdWapConfig.setIsdefaultenddateflag(addWapDTO.getIsDefaultEndDateFlag());//是否固定保险期间--学幼险是否固定终�?
            if("JAB".equals(prpdWapConfig.getRiskcode())){
                prpdWapConfig.setPeriodinsureddate(addWapDTO.getPeriodInsureddate());//保险期间
                prpdWapConfig.setEndinsureddate(addWapDTO.getEndInsureddate());//终保日期
            }
//			prpdWapConfig.setPeriodInsureddate(getRequest().getParameter("periodInsureddate"));//学幼险保险期�?
//			prpdWapConfig.setEndInsureddate(getRequest().getParameter("endInsureddate"));//学幼险终保日�?
            prpdWapConfig.setModelclaimsnotice(addWapDTO.getModelclaimsnotice());//理赔须知

            prpdWapConfig.setPassengersnum(addWapDTO.getTypeOfPassengersNum()); //核定载人�?
            prpdWapConfig.setBusnature(addWapDTO.getTypeOfBusNature()); //机动车性质
            // prpdWapConfig.setNumberofInsurers(getRequest().getParameter("numberofInsurer")); //ZFO被保险人�?
            prpdWapConfig.setUniformsocialcreditcode(uniformSocialCreditCode);//统一社会信用代码
            prpdWapConfig.setDisplaytype(addWapDTO.getDisplayplan());//EBN可选方案标�?
            prpdWapConfig.setOrganizename(organizeName);//组织机构名称
            prpdWapConfig.setOrganizecode(organizeCode);//组织机构代码
            prpdWapConfig.setRemark(remark);//其它须知
            prpdWapConfig.setServicemanager(addWapDTO.getServiceManager());
            prpdWapConfig.setServicemanagername(addWapDTO.getServiceManagerName());
            prpdWapConfig.setOfficialaccountsshowflag(null == officialAccountsShowFlag ? "" : officialAccountsShowFlag.trim());
            prpdWapConfig.setStartdateusercontrol(null == startDateUserControlFlag ? "" : startDateUserControlFlag.trim());
            prpdWapConfig.setIsholdersignature(null == isHolderSignature ? "" : isHolderSignature.trim());
            prpdWapConfig.setIsinputestateaddress(null == isInputEstateAddress ? "" : isInputEstateAddress.trim());
            prpdWapConfig.setUploadfilename(addWapDTO.getUploadFileName());
            prpdWapConfig.setUploadfilepath(addWapDTO.getUploadFilePath());
            prpdWapConfig.setIsemailshowflag(null ==addWapDTO.getIsemailshowflag()? "" :  addWapDTO.getIsemailshowflag());
            if("LCJ".equals(prpdWapConfig.getRiskcode())) {
                prpdWapConfig.setParentagestart("".equals(StringTools.check(addWapDTO.getParentAgeStart())) ? null : new BigDecimal(addWapDTO.getParentAgeStart()));
                prpdWapConfig.setParentageend("".equals(StringTools.check(addWapDTO.getParentAgeEnd())) ? null : new BigDecimal(addWapDTO.getParentAgeEnd()));
                prpdWapConfig.setParentmonthstart("".equals(StringTools.check(addWapDTO.getParentMonthStart())) ? null : new BigDecimal(addWapDTO.getParentMonthStart()));
                prpdWapConfig.setParentmonthend("".equals(StringTools.check(addWapDTO.getParentMonthEnd())) ? null : new BigDecimal(addWapDTO.getParentMonthEnd()));
            }
            prpdWapConfig.setRepeatflag(null ==  addWapDTO.getRepeatflag() ? "" :  addWapDTO.getRepeatflag());
            prpdWapConfig.setIsbiddingbusiness(null ==  addWapDTO.getIsbiddingbusiness() ? "" :   addWapDTO.getIsbiddingbusiness());
            prpdWapConfig.setIsgovbusiness(null == addWapDTO.getIsgovbusiness() ? "" : addWapDTO.getIsgovbusiness());
            //送修�?
            prpdWapConfig.setStorecode(storecode);
            prpdWapConfig.setStorename(storename);
            prpdWapConfig.setLoginsource(addWapDTO.getLoginsource());
            //保存数据
            if("3".equals(sessionUser.getBelongComtype())){
                //县支公司才会修改方案，如果省公司修改方案，就要考虑到这里取到的的comcode会不一�?
                Uticonfig combineSaleRisk = uticonfigMapper.findByPKAndValidstatus("1", "wapconfig_combine_sale", "00000000", "COM");
                Uticonfig combineSaleRisk2 = uticonfigMapper.findByPKAndValidstatus("1", "wapconfig_combine_sale2", "00000000", "COM");
                String addType = (combineSaleRisk.getConfigvalue().contains(prpdWapConfig.getRiskcode()) || combineSaleRisk2.getConfigvalue().contains(prpdWapConfig.getRiskcode()))?"degree":"common";
                wapConfigService.updateWapPlan(comcode, linkcode, sessionid, addType);
            }

            //北京特殊需�?,绑定出单�?,存prpdwapconfig_user
            List<PrpdwapconfigUser> linkUser = new ArrayList<>();
            if("11".equals(prpdWapConfig.getComcode().substring(0, 2))){
                wapConfigService.delUserByLinkcode(prpdWapConfig.getLinkcode());
                String userList = StringTools.check(addWapDTO.getUserList());
                if(!StringTools.isBlank(userList)){
                    String[] userArr = userList.split(",");
                    for(String user:userArr){
                        String[] insuredUser = user.split("-");
                        PrpdwapconfigUser prpdwapconfiguser = new PrpdwapconfigUser();
                        prpdwapconfiguser.setLinkcode(prpdWapConfig.getLinkcode());
                        prpdwapconfiguser.setUsercode(insuredUser[0]);
                        prpdwapconfiguser.setUsername(insuredUser[1]);
                        linkUser.add(prpdwapconfiguser);
                    }
                    wapConfigService.addPrpdwapconfiguser(linkUser);
                }
            }

            wapConfigService.updateWapLink(prpdWapConfig);
            if (StringUtils.isNotBlank(addWapDTO.getAddRiskCode()) && CollectionUtils.isNotEmpty(addWapDTO.getWapConfigCombineRiskInfoList())) {
                ApiResponse<AddWapVO> resultVO1 = addWapConfigCombine(addWapDTO, resultVO);
                if (resultVO1 != null) return resultVO1;
            }
            /**将temp数据copy到Prpdusermemory*/
            List<Prpcinsuredtemp> hoderList  = prpcinsuredtempMapper.queryBysessionId(sessionid);	//查询临时表预置投保人
            List<Prpdusermemory> usermemorys = new ArrayList<Prpdusermemory>();
            int lino = 0;
            Prpdusermemory usermemory;
            for (int i = 0; i < hoderList.size(); i++)
            {
                usermemory = new Prpdusermemory();
                lino = lino + 1;
                Prpcinsuredtemp prpcinsuredtemp = hoderList.get(i);
                usermemory.setUsercode(linkcode);
                usermemory.setRiskcode("COM");
                usermemory.setMemorytype(String.valueOf(lino));
                usermemory.setHodername(prpcinsuredtemp.getInsuredname());
                usermemory.setHoderidentifytype(prpcinsuredtemp.getIdentifytype());
                usermemory.setHoderidentifynumber(prpcinsuredtemp.getIdentifynumber()); //社会统一信用代码
                usermemory.setHoderphonenumber(prpcinsuredtemp.getPhonenumber());
                usermemory.setHoderename(prpcinsuredtemp.getInsuredename());  //客户代码
                usermemory.setValidstatus("1");
                usermemory.setExtend1(prpcinsuredtemp.getAliasname());  //组织机构代码
                usermemory.setExtend8(prpcinsuredtemp.getPostcode()); //行业代码借用字段
                usermemory.setExtend9(prpcinsuredtemp.getPostaddress()); //行业名称借用字段
                usermemory.setInserttimeforhis(new Date());
                usermemory.setOperatetimeforhis(new Date());
                usermemory.setHoderunittype(prpcinsuredtemp.getHoderunittype());
                usermemory.setHoderlinername(prpcinsuredtemp.getHoderlinername());
                usermemorys.add(usermemory);
            }
            prpdusermemoryMapper.deleteByUsercode(linkcode);
            //预置投保�?
            if (CollectionUtils.isNotEmpty(usermemorys)){
                usermemorys.forEach(data -> prpdbusinessbelongTempMapper.saveByBatch(data));
            }
            //EAS,EGA,ECG 保存文件路径
            String riskcode = prpdWapConfig.getRiskcode();
            if ("EAS".equals(riskcode) || "ECG".equals(riskcode) || "EGA".equals(riskcode)  || "EBU".equals(riskcode)){
                saveWapConfigFile(prpdWapConfig,addWapDTO);
            }
            //处理服务经理信息
            if(null != prpdWapConfig.getServicemanager() && !"".equals(prpdWapConfig.getServicemanager())){
                ElifeServicemanager elifeServicemanager = commonService.queryServiceManagerByCode(prpdWapConfig.getServicemanager());
                if(null == elifeServicemanager){
                    elifeServicemanager = commonService.selectByServiceManagerCode(prpdWapConfig.getServicemanager());
                    if(null != elifeServicemanager) {
                        commonService.deleteServiceManagerByKey(prpdWapConfig.getServicemanager());
                    }
                    commonService.insertServiceManager(prpdWapConfig.getServicemanager(), userclassificationCode, groupCode);
                }
            }
            if("ECD".equals(prpdWapConfig.getRiskcode()) || "ECL".equals(prpdWapConfig.getRiskcode()) || "EEW".equals(prpdWapConfig.getRiskcode()) || "ECE".equals(prpdWapConfig.getRiskcode()) || "LCJ".equals(prpdWapConfig.getRiskcode()) || "ZKF".equals(prpdWapConfig.getRiskcode())){
                wapOutService.sendWapLearningRelated(prpdWapConfig.getUuid(),"prpdstaffinfo","delete");
                wapConfigService.saveEditStaffInfo(sessionid, uuid, "1");
                wapOutService.sendWapLearningRelated(prpdWapConfig.getUuid(),"prpdstaffinfo","add");

                wapOutService.sendWapLearningRelated(prpdWapConfig.getUuid(), "prpdwapschool", "delete");
                wapConfigService.saveEditSchoolInfo(sessionid, prpdWapConfig.getUuid());//保存修改的学幼险学校数据
                wapOutService.sendWapLearningRelated(prpdWapConfig.getUuid(), "prpdwapschool", "add");

                wapOutService.sendWapLearningRelated(prpdWapConfig.getUuid(), "prpdwapschoolinfo", "delete");
                wapConfigService.saveEditClassInfo(sessionid, prpdWapConfig.getUuid());//学幼险班级年级数�?
                wapOutService.sendWapLearningRelated(prpdWapConfig.getUuid(), "prpdwapschoolinfo", "add");
            }
            //向销管系统推送服务经理信�?
            List<UtiiServiceManagerConfig> utiiServiceManagerConfigList = new ArrayList<UtiiServiceManagerConfig>();
            UtiiServiceManagerConfig utiiServiceManagerConfig = new UtiiServiceManagerConfig();
            utiiServiceManagerConfig.setSystemCode("elife");
            utiiServiceManagerConfig.setRiskCode(prpdWapConfig.getRiskcode());
            utiiServiceManagerConfig.setAgentCode(prpdWapConfig.getAgentcode());
            utiiServiceManagerConfig.setComCode(prpdWapConfig.getComcode());
            utiiServiceManagerConfig.setHandler1Code(prpdWapConfig.getHandlercode());
            utiiServiceManagerConfig.setServiceManagerCode(prpdWapConfig.getServicemanager());
            utiiServiceManagerConfig.setServiceManagerName(prpdWapConfig.getServicemanagername());
            utiiServiceManagerConfigList.add(utiiServiceManagerConfig);
            commonService.sendServiceManagerInfo(utiiServiceManagerConfigList);
            CommonReturn common = new CommonReturn();
            String returnMsg = wapOutService.sendConfigInfo(prpdWapConfig.getUuid(),common);
            if("success".equals(returnMsg)){
                File file = null;
                String imgPath = "";
                // 建立图片保存路径
                String url = req.getSession().getServletContext().getRealPath("/");
                String imageTo = url+"/page/upload";
                String imagePath = imageTo+"/"+prpdWapConfig.getLinkcode()+".jpg";
                if(null != common.getResultMsg() && !"".equals(common.getResultMsg())) {
                    if(null == OBSUtils.getFileInfo(prpdWapConfig.getQrfilepath())){
                        File d = new File(imageTo);// 建立代表Sub目录的File对象，并得到它的一个引�?
                        if (!uticonfigService.validatePath(d.getAbsolutePath(), d.getPath())) {
                            return ApiResponse.fail(BusinessStatus.ERROR, resultVO);
                        }
                        if (d.exists()) {// 检查Sub目录是否存在
                            log.info("目录已经存在");
                        } else {
                            log.info("目录不存�?,创建一�?!!");
                            d.mkdirs();// 建立Sub目录
                        }
                        int endIndex = common.getResultMsg().indexOf(",");
                        QRCodeUtil.createQRCode_Two(common.getResultMsg().substring(0, endIndex), imagePath, "", 3, pathSecurityCheck);
                        file = new File(imagePath);
                        if (!uticonfigService.validatePath(file.getAbsolutePath(), file.getPath())) {
                            return ApiResponse.fail(BusinessStatus.ERROR,resultVO);
                        }
                        imgPath = FileUtil.fileUpload(file,"wapconfig/");//上传文件服务�?
                        wapConfigService.updateFilePath(imgPath, prpdWapConfig.getUuid());
                        prpdWapConfig.setQrfilepath(imgPath);
                    }
                    //wapConfigService.sendMSG(prpdWapConfig);//发送短�?
                    wapConfigService.sendMail(prpdWapConfig,file);//发送邮�?
                    FileTools.deleteFileByPath(imagePath,pathSecurityCheck);//删除临时路径下的文件
                }
                resultVO.setFlag("success");
                resultVO.setUrl(common.getResultMsg());
                resultVO.setGroupFlag(groupFlag);
                // 车渠标识为是则推送车�?
                if ("CAR_AGENT".equals(getSessionUser().getLoginsource())) {
                    sendCarAgent(prpdWapConfig, sessionid, linkUser);
                }
                if("WE3".equals(prpdWapConfig.getRiskcode())){
                    wapConfigService.dealGZSPage(sessionid,prpdWapConfig.getUuid());
                }
                if("EBH".equals(prpdWapConfig.getRiskcode())){
                    wapConfigService.dealHQPage(sessionid,prpdWapConfig);
                }
            }else if ("plansError".equals(returnMsg)) {
                resultVO.setFlag("plansError");
                resultVO.setMessage(common.getResultMsg());
                return ApiResponse.checkResult(resultVO);
            }else{
                resultVO.setFlag(common.getResultFlag());
                resultVO.setMessage(common.getResultMsg());
                return ApiResponse.checkResult(resultVO);
            }
            // 批次提交
            sqlSession.commit();
            // 清理缓存, 防止内存溢出
            sqlSession.clearCache();
        } catch (Exception e) {
            if (null != sqlSession){
                sqlSession.rollback();
            }
            e.printStackTrace();
            return ApiResponse.fail(BusinessStatus.ERROR,e,resultVO);
        }finally {
            if("WE3".equals(prpdWapConfig.getRiskcode())){
                wapConfigService.dropGZSPage(sessionid);
            }
        }

        return ApiResponse.businessOk(resultVO);
    }


    public ApiResponse updatePlantempByDegree(ReqModel<WapPlanDTO> reqModel){
        WapPlanDTO wapPlanDTO = reqModel.getBody();
        String sessionId = StringTools.check(wapPlanDTO.getSessionId());
        String plancode = StringTools.check(wapPlanDTO.getPlancode());
        String plangroupcode = StringTools.check(wapPlanDTO.getPlangroupcode());
        String degree = StringTools.check(wapPlanDTO.getDegree());
        String relation = StringTools.check(wapPlanDTO.getRelation());
        String agegroup = StringTools.check(wapPlanDTO.getAgegroup());
        String planSort = StringTools.check(wapPlanDTO.getPlanSort());
        String selectFlag = StringTools.check(wapPlanDTO.getSelectFlag());//保存还是删除
        ResultVO resultVO = new ResultVO();
        if("0".equals(selectFlag)){//删除方案
            wapConfigService.updatePrpdwapplantempByDegree(sessionId, plancode, selectFlag, "", "", "", plangroupcode,planSort);
        }else if("1".equals(selectFlag)){//新增方案
            //所有已选择的方�?
            List<PrpdwapplantempNew> list = wapConfigService.queryPlan(sessionId);
            List<String> selectDegrees = new ArrayList<String>();//分等级配置方案时已经选择的方案等�?
            for(PrpdwapplantempNew PrpdwapplantempNew : list){
                String degreeName = PrpdwapplantempNew.getExtend1();
                if(!selectDegrees.contains(degreeName)){
                    selectDegrees.add(degreeName);
                }
            }
            if(!selectDegrees.contains(degree) && selectDegrees.size()==3){ //说明这是一个新增的方案等级
                resultVO.setFlag("error");
                resultVO.setMessage("新增失败，最多可新增三个方案等级�?");
                return ApiResponse.businessOk(resultVO);
            }else if(checkString(degree)){
                resultVO.setFlag("error");
                resultVO.setMessage("新增失败，等级名称含非法字符!");
                return ApiResponse.businessOk(resultVO);
            }else if(degree.length()>5){
                resultVO.setFlag("error");
                resultVO.setMessage("新增失败，等级名称过�?!");
                return ApiResponse.businessOk(resultVO);
            }else if("未成年人子女".equals(relation)){//适用人群
                agegroup = "0-17";
            }else if("成年子女".equals(relation)){
                agegroup = "18-100";
            }else{
                relation = "员工/配偶/父母";
                if(!"0-39".equals(agegroup) && !"40-49".equals(agegroup)){
                    agegroup = "50-64";
                }
            }
            if(wapConfigService.selectCountByExtend(sessionId,degree,relation,agegroup)>0){
                resultVO.setFlag("error");
                resultVO.setMessage("新增失败，同种类型方案只能选择一�?!");
                return ApiResponse.businessOk(resultVO);
            }else{
                if("员工/配偶/父母".equals(relation)){ //可以选三个年龄段，但是等级相同情况下，这三个年龄段方案条款信息必须一样，保额也一�?
                    List<Prpdplanclausekind> planinfo =wapConfigService.findClausekind1(sessionId,degree);//2-冻结

                    if(planinfo.size()>0 && null != planinfo.get(0) && !"".equals(planinfo.get(0))){

                        List<Prpdplanclausekind> planinfo1 =wapConfigService.findClausekind2(plancode);//2-冻结

                        if(planinfo.size() != planinfo1.size()){//条款条数对不�?
                            resultVO.setFlag("error");
                            resultVO.setMessage("相同方案等级相同被保险人类型，须保额相同，请重新配置!");
                            return ApiResponse.businessOk(resultVO);
                        }else{
                            int count = 0;
                            String clausecode = "";
                            String kindcode = "";
                            String amount = "";
                            String clausecode1 = "";
                            String kindcode1 = "";
                            String amount1 = "";
                            for(int i=0; i<planinfo.size(); i++){
                                clausecode = planinfo.get(i).getClausecode();
                                if(null != planinfo.get(i).getKindcode()&& !"".equals(planinfo.get(i).getKindcode())){
                                    kindcode = planinfo.get(i).getKindcode();
                                }else{
                                    kindcode = "";
                                }
                                if(null != planinfo.get(i).getAmount() && !"".equals(planinfo.get(i).getAmount())){
                                    amount = planinfo.get(i).getAmount().toString();
                                }else{
                                    amount = "";
                                }

                                for(int j=0; j<planinfo1.size(); j++){
                                    clausecode1 = planinfo1.get(j).getClausecode();
                                    if(null != planinfo1.get(i).getKindcode() && !"".equals(planinfo1.get(i).getKindcode())){
                                        kindcode1 = planinfo1.get(i).getKindcode();
                                    }else{
                                        kindcode1 = "";
                                    }
                                    if(null != planinfo1.get(i).getAmount() && !"".equals(planinfo1.get(i).getAmount())){
                                        amount1 = planinfo1.get(i).getAmount().toString();
                                    }else{
                                        amount1 = "";
                                    }

                                    if(clausecode.equals(clausecode1) && kindcode.equals(kindcode1) && amount.equals(amount1)){ //三个都对上了算一�?
                                        count++;
                                        break;
                                    }
                                }
                            }
                            if(planinfo.size() != count){
                                resultVO.setFlag("error");
                                resultVO.setMessage("相同方案等级相同被保险人类型，须保额相同，请重新配置!");
                                return ApiResponse.businessOk(resultVO);
                            }
                        }
                    }
                }

                wapConfigService.updatePrpdwapplantempByDegree(sessionId, plancode, selectFlag, degree, relation, agegroup, plangroupcode,planSort);
            }
        }
        resultVO.setFlag("success");
        return ApiResponse.businessOk(resultVO);
    }

    public ApiResponse cleanPlan(ReqModel<WapPlanDTO> reqModel){
        ResultVO resultVO = new ResultVO();
        String sessionid = StringTools.check(reqModel.getBody().getSessionId());
        if (wapConfigService.deletWapLink(sessionid) > 0){
            resultVO.setFlag("success");
        }else {
            resultVO.setFlag("error");
        }
        return ApiResponse.businessOk(resultVO);
    }

    public ApiResponse cleanPlanCopy(ReqModel<WapPlanDTO> reqModel){
        ResultVO resultVO = new ResultVO();
        String sessionid = StringTools.check(reqModel.getBody().getSessionId());
        try {
            wapConfigService.deletWapLinkCopy(sessionid);
            resultVO.setFlag("success");
        }catch (Exception e){
            e.printStackTrace();
            resultVO.setFlag("error");
        }
        return ApiResponse.businessOk(resultVO);
    }

    public ApiResponse readStaffInfo(ReqModel<WapReqParamDTO> reqModel){
        String staffInfo = reqModel.getBody().getStaffInfo();
        String staffVerifyType = reqModel.getBody().getStaffVerifyType();
        List<Prpdwapstaff> staffList = new ArrayList<Prpdwapstaff>();
        try {
            staffList = getStaffInfo(staffInfo, staffVerifyType);
        } catch (Exception e1) {
            return  ApiResponse.fail(BusinessStatus.ERROR,e1);
        }
        return  ApiResponse.businessOk(staffList);
    }

    public ApiResponse queryStaffInfo(@RequestBody ReqModel<WapReqParamDTO> reqModel){
        WapReqParamDTO reqModelBody = reqModel.getBody();
        Page<Prpdwapstaff> page = wapConfigService.queryStaffInfo(reqModelBody);
        return ApiResponse.ok(page);
    }

    public ApiResponse checkUsercode(ReqModel<WapReqParamDTO> reqModel){
        ResultVO resultVO = new ResultVO();
        WapReqParamDTO reqModelBody = reqModel.getBody();
        String belongUsercode = reqModelBody.getBelongUsercode();  //输入的归属出单网�?
        String belongcomcode = reqModelBody.getBelongcomcode();    //县支机构
        String comcode = getSessionUser().getBelongComcode();                      //获取当前登陆机构
        Uticompany utiCompany = null;
        String usercodeList = "";
        if(null !=belongcomcode && !"".equals(belongcomcode) ){               //获取当前县支机构
            utiCompany = uticompanyService.findUticompanyByPK(belongcomcode);
        }
        if (null!=utiCompany){
            comcode = utiCompany.getCountycode();
            usercodeList = wapConfigService.CheckBolongUserCode("3009",belongUsercode,comcode);  //归属出单网点
            if("".equals(usercodeList)){
                resultVO.setFlag("error");
            }else{
                resultVO.setFlag("success");
            }
        }else {
            resultVO.setFlag("success");
        }
        return ApiResponse.businessOk(resultVO);
    }

    public ApiResponse checkDefaultSeptemberOne(ReqModel<WapReqParamDTO> reqModel){
        WapReqParamDTO reqParamDTO = reqModel.getBody();
        ResultVO resultVO = new ResultVO();
        String type = reqParamDTO.getType();
        String defaultSeptember = reqParamDTO.getDefaultSeptemberOne();
        resultVO.setFlag("success");

        String comcode = getSessionUser().getBelongComcode();
        Prpdwapconfig prpdWapConfig = null;
        if(!"add".equals(type)){
            String uuid = StringTools.check(reqParamDTO.getUuid());
            prpdWapConfig = wapConfigService.getPrpdwapconfigByUuid(uuid);
            comcode = prpdWapConfig.getComcode();
        }

        Uticompany utiCompany = uticompanyService.findUticompanyByPK(comcode);

        String specialAreaDefaultOption = ""; //特殊地区默认选项：默认起保日期可以选择3-1
        Uticonfig configDefaultOption= uticonfigService.findByPKAndValidstatus("1", "specialArea", utiCompany.getProvincecode(), "DOM");
        if(null != configDefaultOption){
            specialAreaDefaultOption = "true";
        }
        if("0".equals(defaultSeptember) || ("true" != specialAreaDefaultOption && "1".equals(defaultSeptember))){
            return ApiResponse.businessOk(reqModel);
        }
        String flag = checkDefaultDateRange(comcode,defaultSeptember);
        if(!"true".equals(flag)){
            resultVO.setFlag(flag);
        }
        return ApiResponse.businessOk(reqModel);
    }

    public ApiResponse checkMechanism(ReqModel<WapReqParamDTO> reqModel){
        WapReqParamDTO reqParamDTO = reqModel.getBody();
        ResultVO resultVO = new ResultVO();
        String medicalname = StringTools.check(reqParamDTO.getMedicalname());
        String comcode = StringTools.check(reqParamDTO.getComcode());
        Uticompany utiCompany = uticompanyService.findUticompanyByPK(comcode);
        String trucComcode = "10000000";
        if(null != utiCompany || !"10000000".equals(comcode)){
            trucComcode = utiCompany.getProvincecode().substring(0,4);
        }
//		String trucComcode = utiCompany.getProvincecode().substring(0,4);
        Boolean flag = utibusinessconfigService.findUtiConfigByMedical("1","medicalCode","ELF000000",medicalname,trucComcode);
        resultVO.setFlag(flag.toString());

        return ApiResponse.businessOk(reqModel);
    }

    public ApiResponse checkBatchnoIsOk(ReqModel<WapReqParamDTO> reqModel){
        Map<String, String> map = new HashMap<>();
        WapReqParamDTO reqParamDTO = reqModel.getBody();
        String batchno = StringTools.check(reqParamDTO.getBachno());
        if(null != batchno || !("".equals(batchno))){
            //查询湖南'多代理方案详细信息获取接�?'路径
            String url =  uticonfigService.findByPKAndValidstatus("1", "multi_agent_scheme_interface_url", "43000000", "COM").getConfigvalue().trim();
            map= wapConfigService.checkBatchnoIsOk(batchno,url);
        }

        return ApiResponse.businessOk(map);
    }

    public ApiResponse initPageOfAddWapModel(){
        InitWapModelVO initWapModelVO = new InitWapModelVO();
        SessionUser sessionUser = getSessionUser();
        String belongComtype = sessionUser.getBelongComtype();
        List<String> roles = getSessionUserRoles(sessionUser);
        String modelcode;
        if("0".equals(belongComtype)){//总公�?
            modelcode="0000";
            List<Uticompany> uticompanyList = wapConfigService.getProvinceCompanyInfo();
            initWapModelVO.setUticompanyList(uticompanyList);
        }else{
            modelcode=sessionUser.getBelongComcode().substring(0, 4);
        }
        List<RmResVO> rmResVOS = wapConfigService.queryProduct(sessionUser);
        initWapModelVO.setProducts(rmResVOS);
        initWapModelVO.setModelcode(modelcode);

        return ApiResponse.businessOk(initWapModelVO);
    }

    public ApiResponse addWapModel(ReqModel<WapModelContent> reqModel){
        WapModelContent wapModelContent = reqModel.getBody();
        SessionUser sessionUser = getSessionUser();
        String belongComtype = sessionUser.getBelongComtype();
        List<String> roletypes = getSessionUserRoles(sessionUser);
        Prpdwapmodel prpdwapmodel = new Prpdwapmodel();
        String comcode = sessionUser.getBelongComcode();
        String[] product;
        String salearea;
        if("0".equals(belongComtype)){
            product = wapModelContent.getProduct().split("-");
            salearea = wapModelContent.getSalearea();
        }else{
            product = wapModelContent.getProduct_stable().split("-");
            salearea = wapModelContent.getSalearea_stable();
        }
        String modelcode = comcode.substring(0,4);
        String modelid = (roletypes.contains(belongComtype+"026")?"Z":"M")+product[0];

        if("0".equals(belongComtype)){
            prpdwapmodel.setModelcode("0000");
            modelid=modelid+"KFA";
            modelid = getModelId(modelid);
            prpdwapmodel.setUppermodelid(modelid);//父级modelid是其本身
        }else{
            prpdwapmodel.setModelcode(modelcode);
            modelid=modelid+"KFB";
            modelid = getModelId(modelid);
            prpdwapmodel.setUppermodelid(wapModelContent.getModelId());//父级modelid是其引用的总公司modelid
        }

        String platformcode;
        if(roletypes.contains(belongComtype+"026")){
            platformcode = "WPE000003";
        }else if("ZFO".equals(product[0])){
            platformcode = "WPE000002";
        }else{
            platformcode = "WPE000000";
        }
        prpdwapmodel.setRiskcode(product[0]);
        prpdwapmodel.setModelid(modelid);
        prpdwapmodel.setModelnotice(wapModelContent.getModelNotice());
        prpdwapmodel.setModelclaimsnotice(wapModelContent.getModelclaimsnotice());//理赔须知
        prpdwapmodel.setProductname(product[1]);
        prpdwapmodel.setSalearea(salearea);
        prpdwapmodel.setModelname(wapModelContent.getModelName());
        prpdwapmodel.setCreator(sessionUser.getUserCode());
        prpdwapmodel.setCreatorname(sessionUser.getUsername());
        prpdwapmodel.setUpdator(sessionUser.getUserCode());
        prpdwapmodel.setUpdatorname(sessionUser.getUsername());
        prpdwapmodel.setComcode(sessionUser.getBelongComcode());
        prpdwapmodel.setComcname(organizationService.findComInfoByCode(sessionUser.getBelongComcode()).getComcname());
        prpdwapmodel.setProductnickname(wapModelContent.getNickName());
        prpdwapmodel.setSharelead(wapModelContent.getShareLead());
        prpdwapmodel.setSuitablecrowd(wapModelContent.getSuitableCrowed());
        prpdwapmodel.setInsurednotes(wapModelContent.getInsuredNotes());
        prpdwapmodel.setAgestart(BigDecimal.valueOf(wapModelContent.getAgeStart()));
        prpdwapmodel.setMonthstart(BigDecimal.valueOf(wapModelContent.getMonthStart()));
        prpdwapmodel.setAgeend(BigDecimal.valueOf(wapModelContent.getAgeEnd()));
        prpdwapmodel.setMonthend(BigDecimal.valueOf(wapModelContent.getMonthEnd()));
        prpdwapmodel.setParentAgeStart("".equals(StringTools.check(wapModelContent.getParentAgeStart()))?null:new BigDecimal(wapModelContent.getParentAgeStart()));
        prpdwapmodel.setParentAgeEnd("".equals(StringTools.check(wapModelContent.getParentAgeEnd()))?null:new BigDecimal(wapModelContent.getParentAgeEnd()));
        prpdwapmodel.setParentMonthStart("".equals(StringTools.check(wapModelContent.getParentMonthStart()))?null:new BigDecimal(wapModelContent.getParentMonthStart()));
        prpdwapmodel.setParentMonthEnd("".equals(StringTools.check(wapModelContent.getParentMonthEnd()))?null:new BigDecimal(wapModelContent.getParentMonthEnd()));
        prpdwapmodel.setMaxrationcount(BigDecimal.valueOf(Integer.parseInt(wapModelContent.getMaxRationCount())));
        prpdwapmodel.setMaxvalidtime(BigDecimal.valueOf(Integer.parseInt(wapModelContent.getMaxValidTime())));
        prpdwapmodel.setBelonguserflag(wapModelContent.getBelonguserflag());
        prpdwapmodel.setPlatformcode(platformcode);

        if("1".equals(wapModelContent.getValidstatus())){
            List<Prpdwapmodel>  pwm = wapConfigService.getDefaultPrpdmodel(product[0], prpdwapmodel.getModelcode(), platformcode);
//            Prpdwapmodel pwm = wapConfigService.getPrpdmodelByid(wapModelContent.getModelId());
            //第一：该险种不存在默认模板，强制默认
            if(null==pwm || pwm.size()<1)
            {
                prpdwapmodel.setRemark("default");
                //第二：该险种存在默认模板，当前要设置成默�?
            }else if(null != wapModelContent.getIsDefaultModel() && !"".equals(wapModelContent.getIsDefaultModel())){
                prpdwapmodel.setRemark("default");
                //要把该模板设为默认模板，且该险种已经存在默认模板，需要把原来默认模板取消默认
                for(Prpdwapmodel pw:pwm){
                    pw.setRemark("");
                    wapConfigService.updateWapModel(pw);
                }
            }
        }
        prpdwapmodel.setValidstatus(wapModelContent.getValidstatus());
        prpdwapmodel.setInserttimeforhis(new Date());
        prpdwapmodel.setOperatetimeforhis(new Date());
        wapConfigService.savePrpdwapmodel(prpdwapmodel);
        ResultVO resultVO = new ResultVO();
        resultVO.setFlag("success");
        return ApiResponse.businessOk(resultVO);
    }

    public ApiResponse queryWapModelByCondition(ReqModel<WapModelContent> reqModel){
        WapModelContent wapModelContent = reqModel.getBody();
        if (null == wapModelContent){
            wapModelContent = new WapModelContent();
        }
        Page<PrpdwapmodelVO> prpdwapmodels = wapConfigService.queryWapModelByCondition(wapModelContent, getSessionUser());
        for (PrpdwapmodelVO prpdwapmodelVO : prpdwapmodels.getResult()) {
            prpdwapmodelVO.setValidstatus(prpdwapmodelVO.getValidstatus().trim());
        }

        List<Prpdwapmodel> riskCodeList =
                wapConfigService.initSelect(getSessionUser(), "distinct(riskcode),productname")
                .stream().sorted(Comparator.comparing(Prpdwapmodel::getRiskcode)).collect(Collectors.toList());
        List<Prpdwapmodel> modelIdList =
                wapConfigService.initSelect(getSessionUser(), "modelid")
                        .stream().sorted(Comparator.comparing(Prpdwapmodel::getModelid)).collect(Collectors.toList());;
        List<Prpdwapmodel> founderList =
                wapConfigService.initSelect(getSessionUser(), "distinct(modelcode),comcname")
                        .stream().sorted(Comparator.comparing(Prpdwapmodel::getModelcode)).collect(Collectors.toList());
        List<Prpdwapmodel> areaList =
                wapConfigService.initSelect(getSessionUser(), "distinct(salearea)")
                        .stream().sorted(Comparator.comparing(Prpdwapmodel::getSalearea)).collect(Collectors.toList());
        WapModelQueryVO wapModelQueryVO = new WapModelQueryVO();
        wapModelQueryVO.setAreaList(areaList);
        wapModelQueryVO.setFounderList(founderList);
        wapModelQueryVO.setModelIdList(modelIdList);
        wapModelQueryVO.setRiskCodeList(riskCodeList);
        wapModelQueryVO.setPrpdwapmodels(prpdwapmodels);
        ResModel<WapModelQueryVO> resModel = ResModel.data(wapModelQueryVO);
        resModel.setPages(PageUtil.convertToPage(prpdwapmodels));
        return ApiResponse.ok(resModel);

    }

    public ApiResponse changeWapModelValidStatus(ReqModel<WapModelContent> reqModel){
        ChangeWapModelVO changeWapModelVO = new ChangeWapModelVO();
        WapModelContent wapModelContent = reqModel.getBody();
        SessionUser sessionUser = getSessionUser();
        String belongComtype = sessionUser.getBelongComtype();

        String modelId = wapModelContent.getModelId();
        String modelcode = wapModelContent.getSalearea();
        String validstatus = wapModelContent.getValidstatus();
        //当前模板
        Prpdwapmodel prpdwapmodel = wapConfigService.getPrpdmodelByid(modelId);
        String flag = "success";
        String defaultFlag = ""; //修改后模板是否为默认
        //该模版父级模板（总公司模板）
        Prpdwapmodel upperPrpdwapmodel = wapConfigService.getPrpdmodelByid(wapConfigService.getPrpdmodelByid(modelId).getUppermodelid());
        //该模版父级模板（总公司模板）销售地�?
        String salearea_0000[] = upperPrpdwapmodel.getSalearea().split("-");
        if(!"0000".equals(modelcode)){    //省公司模�?
            if("0".equals(upperPrpdwapmodel.getValidstatus()) && "1".equals(validstatus)){    //对应总公司模板无效的情况下要使省公司模板有效是不允许�?
                flag = "validstatus_error";
                changeWapModelVO.setFlag(flag);
                changeWapModelVO.setValidstatus(validstatus);
                changeWapModelVO.setSalearea_0000(salearea_0000[1]);
                return ApiResponse.checkResult(changeWapModelVO);
            }else if((!"10000000".equals(salearea_0000[0])) && (!prpdwapmodel.getComcode().equals(salearea_0000[0])) && ("1".equals(validstatus)) ){
                //对应总公司模板销售地区不适用于本地区，无法将省公司模板修改为有效
                flag = "salearea_error";
                changeWapModelVO.setFlag(flag);
                changeWapModelVO.setValidstatus(validstatus);
                changeWapModelVO.setSalearea_0000(salearea_0000[1]);
                return ApiResponse.checkResult(changeWapModelVO);
            }
        }
        String effectModelid = wapConfigService.changeWapModelValidStatus(prpdwapmodel, validstatus, sessionUser);
        if(!"".equals(prpdwapmodel.getRemark()) || null != prpdwapmodel.getRemark()){
            if("default".equals(prpdwapmodel.getRemark())){
                defaultFlag = "default";
            }
        }
        changeWapModelVO.setFlag(flag);
        changeWapModelVO.setValidstatus(validstatus);
        changeWapModelVO.setSalearea_0000(salearea_0000[1]);
        changeWapModelVO.setDefaultFlag(defaultFlag);
        changeWapModelVO.setEffectModelid(effectModelid);

        return ApiResponse.businessOk(changeWapModelVO);
    }

    public ApiResponse initPageOfEditWapModel(ReqModel<WapModelContent> reqModel){
        InitPageOfEditWapModelVO initPageOfEditWapModelVO = new InitPageOfEditWapModelVO();
        WapModelContent wapModelContent = reqModel.getBody();
        String modelId = wapModelContent.getModelId();
        String comlevel = "0";  //总公�?
        Prpdwapmodel prpdWapModel = wapConfigService.getPrpdmodelByid(modelId);//当前模板
        List<Uticompany> uticompanyList = wapConfigService.getProvinceCompanyInfo();
        Prpdwapmodel parentModel = wapConfigService.getPrpdmodelByid(prpdWapModel.getUppermodelid());//父级模板
        if(!"0000".equals(prpdWapModel.getModelcode())){
            comlevel = "1";
        }
        initPageOfEditWapModelVO.setComlevel(comlevel);
        initPageOfEditWapModelVO.setPrpdwapmodel(prpdWapModel);
        initPageOfEditWapModelVO.setUticompanyList(uticompanyList);
        initPageOfEditWapModelVO.setParentModel(parentModel);
        return ApiResponse.businessOk(initPageOfEditWapModelVO);
    }

    public ApiResponse saveEditWapModel(ReqModel<WapModelContent> reqModel){
        SessionUser sessionUser = getSessionUser();
        WapModelContent wapModelContent = reqModel.getBody();
        Prpdwapmodel prpdWapModel = wapConfigService.getPrpdmodelByid(wapModelContent.getModelId());
        prpdWapModel.setModelnotice(wapModelContent.getModelNotice());
        prpdWapModel.setModelclaimsnotice(wapModelContent.getModelclaimsnotice());//理赔须知
        prpdWapModel.setSalearea(wapModelContent.getSalearea());
        prpdWapModel.setModelname(wapModelContent.getModelName());
        prpdWapModel.setUpdator(sessionUser.getUserCode());
        prpdWapModel.setUpdatorname(sessionUser.getUsername());
        prpdWapModel.setProductnickname(wapModelContent.getNickName());
        prpdWapModel.setSharelead(wapModelContent.getShareLead());
        prpdWapModel.setSuitablecrowd(wapModelContent.getSuitableCrowed());
        prpdWapModel.setInsurednotes(wapModelContent.getInsuredNotes());
        prpdWapModel.setAgestart(BigDecimal.valueOf(wapModelContent.getAgeStart()));
        prpdWapModel.setMonthstart(BigDecimal.valueOf(wapModelContent.getMonthStart()));
        prpdWapModel.setAgeend(BigDecimal.valueOf(wapModelContent.getAgeEnd()));
        prpdWapModel.setMonthend(BigDecimal.valueOf(wapModelContent.getMonthEnd()));
        prpdWapModel.setParentAgeStart("".equals(StringTools.check(wapModelContent.getParentAgeStart()))?null:new BigDecimal(wapModelContent.getParentAgeStart()));
        prpdWapModel.setParentAgeEnd("".equals(StringTools.check(wapModelContent.getParentAgeEnd()))?null:new BigDecimal(wapModelContent.getParentAgeEnd()));
        prpdWapModel.setParentMonthStart("".equals(StringTools.check(wapModelContent.getParentMonthStart()))?null:new BigDecimal(wapModelContent.getParentMonthStart()));
        prpdWapModel.setParentMonthEnd("".equals(StringTools.check(wapModelContent.getParentMonthEnd()))?null:new BigDecimal(wapModelContent.getParentMonthEnd()));
        prpdWapModel.setMaxrationcount(BigDecimal.valueOf(Integer.parseInt(wapModelContent.getMaxRationCount())));
        prpdWapModel.setMaxvalidtime(BigDecimal.valueOf(Integer.parseInt(wapModelContent.getMaxValidTime())));
        prpdWapModel.setBelonguserflag(wapModelContent.getBelonguserflag());
        prpdWapModel.setValidstatus(wapModelContent.getValidstatus());

        if("1".equals(wapModelContent.getValidstatus())){
            List<Prpdwapmodel> pwm = wapConfigService.getOtherDefaultPrpdmodel(prpdWapModel.getRiskcode(), prpdWapModel.getModelcode(),prpdWapModel.getModelid(),prpdWapModel.getPlatformcode());
            List<Prpdwapmodel> prpdwapmodels = wapConfigService.getOtherValidPrpdmodels(wapModelContent.getModelId().substring(1,4), wapModelContent.getModelCode(), wapModelContent.getModelId(), prpdWapModel.getPlatformcode());
            //第一种：没有其他默认模板（有可能有其他有效模板），并且也没有其他有效模板，强制设置成默认
            if((null==pwm || pwm.size()<1) && (null== prpdwapmodels || prpdwapmodels.size()==0 || null == prpdwapmodels.get(0))){  //没有其它默认模板
                prpdWapModel.setRemark("default");
                //第二种：想把本模板设置成默认
            }else if(null !=wapModelContent.getIsDefaultModel() && !"".equals(wapModelContent.getIsDefaultModel()))
            {
                prpdWapModel.setRemark("default");
                if(null!=pwm  && pwm.size() > 1){
                    for(Prpdwapmodel pw:pwm){
                        pw.setRemark("");  //要把该模板设为默认模板，且该险种已经存在默认模板，需要把原来默认模板取消默认
                        wapConfigService.updateWapModel(pw);
                    }
                }
                //第三种：想把本模板设置成非默�?
            }else{
                prpdWapModel.setRemark(null);
                if((null==pwm  || pwm.size()<1) && null!=prpdwapmodels && prpdwapmodels.size()>0 && null !=prpdwapmodels.get(0))//如果该机构该险种还有其他模板，将最近一次新增的模板设置为默�?
                {
                    Prpdwapmodel pwm1 = prpdwapmodels.get(0);
                    pwm1.setRemark("default");
                    wapConfigService.updateWapModel(pwm1);
                }
            }
        }else if("0".equals(wapModelContent.getValidstatus())){    //将该模板修改为无�?
            prpdWapModel.setRemark("");

            List<Prpdwapmodel> prpdwapmodels = wapConfigService.getOtherValidPrpdmodels(wapModelContent.getModelId().substring(1,4), wapModelContent.getModelCode(), wapModelContent.getModelId(), prpdWapModel.getPlatformcode());
            if(null!=prpdwapmodels && prpdwapmodels.size()>0 && null !=prpdwapmodels.get(0))//如果该机构该险种还有其他模板，将最近一次新增的模板设置为默�?
            {
                Prpdwapmodel pwm = prpdwapmodels.get(0);
                pwm.setRemark("default");
                wapConfigService.updateWapModel(pwm);
            }
        }
        prpdWapModel.setOperatetimeforhis(new Date());
        wapConfigService.updateWapModel(prpdWapModel);
        ResultVO resultVO = new ResultVO();
        resultVO.setFlag("success");

        return ApiResponse.businessOk(resultVO);
    }

    public ApiResponse getPrpdmodelByModelId(ReqModel<WapModelContent> reqModel){
        SessionUser sessionUser = getSessionUser();
        WapModelContent reqModelBody = reqModel.getBody();
        String modelid = reqModelBody.getModelId();
        Prpdwapmodel prpdwapmodel =  wapConfigService.getPrpdmodelByid(modelid);
        Uticompany utiCompany = uticompanyService.findUticompanyByPK(sessionUser.getBelongComcode());
        String insurednote;
        String insuredNotes = prpdwapmodel.getInsurednotes();
        if(null==insuredNotes || "".equals(insuredNotes)){
            insurednote = "本链接产品仅面向"+utiCompany.getProvincename()+"地区销售。\r\n本产品由中国人民财产保险股份有限公司"+utiCompany.getProvincename()+"承保�?";
        }else{
            insurednote = "本链接产品仅面向"+utiCompany.getProvincename()+"地区销售。\r\n"+  insuredNotes  +"\r\n本产品由中国人民财产保险股份有限公司"+utiCompany.getProvincename()+"承保�?";
        }
        WapModelContent wapModelContent = new WapModelContent();
        wapModelContent.setInsuredNotes(insurednote);
        wapModelContent.setSalearea(sessionUser.getBelongComcode()+"-"+utiCompany.getProvincename());

        PrpdWapModelInfoVO prpdWapModelInfoVO = new PrpdWapModelInfoVO();
        prpdWapModelInfoVO.setPrpdwapmodel(prpdwapmodel);
        prpdWapModelInfoVO.setWapModelContent(wapModelContent);
        return  ApiResponse.businessOk(prpdWapModelInfoVO);
    }

    public ApiResponse isHaveDefaultModel(ReqModel<WapModelContent> reqModel){
        String riskcode = reqModel.getBody().getProduct();
        String modelcode = getModelcode();//用于模板新增，因此modelcode用的是当前登录用户的modelcode
        String belongComtype = getSessionUser().getBelongComtype();
        List<String> roles = getSessionUserRoles(getSessionUser());
        String flag = "yes";
        String platformcode;
        if(roles.contains(belongComtype+"026")){
            platformcode = "WPE000003";
        }else if("ZFO".equals(riskcode)){
            platformcode = "WPE000002";
        }else{
            platformcode = "WPE000000";
        }
        List<Prpdwapmodel> prpdwapmodel = wapConfigService.getDefaultPrpdmodel(riskcode, modelcode, platformcode);
        if(null==prpdwapmodel || prpdwapmodel.size() < 1 ){  //该险种在该机构没有默认模�?
            flag = "no";
        }
        ResultVO resultVO = new ResultVO();
        resultVO.setFlag(flag);

        return ApiResponse.businessOk(resultVO);
    }

    public ApiResponse isHaveOtherValidPrpdmodels(ReqModel<WapModelContent> reqModel){
        WapModelContent wapModelContent = reqModel.getBody();
        String riskcode = wapModelContent.getProduct();
        String modelid = wapModelContent.getModelId();
        String modelcode = wapModelContent.getModelCode();
        Prpdwapmodel prpdwapmodel = wapConfigService.getPrpdmodelByid(modelid);
        if(null == modelid || "".equals(modelid)){
            modelid = "modelid";
        }
        String flag = "no";
        List<Prpdwapmodel> prpdwapmodels = wapConfigService.getOtherValidPrpdmodels(riskcode, modelcode, modelid, prpdwapmodel.getPlatformcode());
        if(null!=prpdwapmodels && prpdwapmodels.size()>0 && null!=prpdwapmodels.get(0)){  //该险种在该机构有其它有效模板
            flag = "yes";
        }
        ResultVO resultVO = new ResultVO();
        resultVO.setFlag(flag);

        return ApiResponse.businessOk(resultVO);
    }

    public ApiResponse findSchoolByCondition(ReqModel<WapSchoolDTO> reqModel){
        WapSchoolDTO wapSchoolDTO = reqModel.getBody();
        List<String> schoolTypeList = new ArrayList<>();
        String[] typeNames = wapSchoolDTO.getSchooltype().split("/");
        String schoolType = "";
        Map<String,String> codeList = new HashMap<>();
        for(String typeName : typeNames) {
            //学校类型转成码�?
            codeList = prpdcodeMapper.getCodeList("SchoolType_zh","",typeName);
            schoolType = codeList.get("codecode");
           schoolTypeList.add(schoolType);
        }
        Page<PrpdwapschoolTemp> page = wapConfigService.findSchoolByCondition(wapSchoolDTO,schoolTypeList);
        return ApiResponse.ok(page);
    }

    public ApiResponse querySchoolInfo(ReqModel<WapSchoolDTO> reqModel){
        WapSchoolDTO wapSchoolDTO = reqModel.getBody();
        Page<PrpdwapschoolTemp> page = wapConfigService.querySchoolTempInfo(wapSchoolDTO);
        return ApiResponse.ok(page);
    }

    public ApiResponse editSchoolInfo(ReqModel<WapSchoolDTO> reqModel){
        ResultVO resultVO = new ResultVO();
        WapSchoolDTO wapSchoolDTO = reqModel.getBody();
        String sessionid = StringTools.check(wapSchoolDTO.getSessionid());
        String serialno = StringTools.check(wapSchoolDTO.getSerialno());

        String schoolname = StringTools.check(wapSchoolDTO.getSchoolname());//学校名称

        List<String> lists = wapConfigService.getSchoolNameBySessionid(sessionid);

        String result = "error";
        if (lists.contains(schoolname)) {
            resultVO.setFlag(result);
            resultVO.setMessage("修改失败，学校名称与已导入的重复�?");
            return ApiResponse.checkResult(resultVO);
        }
        if(StringTools.stringLength(schoolname)>50){
            resultVO.setFlag(result);
            resultVO.setMessage("名字过长（最�?50字符）！");
            return ApiResponse.checkResult(resultVO);
        }else{
            SchoolInfoVO  schoolInfo = prpdbranchMapper.queryPrpdbranchBySchoolName(schoolname);
            String schoolcode = "";
            String schooltype = "";
            if( null != schoolInfo){
                schoolcode = null == schoolInfo.getSchoolcode()? "":schoolInfo.getSchoolcode();
                schooltype = null == schoolInfo.getSchooltype()? "":schoolInfo.getSchooltype();
            }
            PrpdwapschoolTemp prpdwapschoolTemp = new PrpdwapschoolTemp();
            prpdwapschoolTemp.setSessionid(sessionid);
            prpdwapschoolTemp.setSerialno(Long.parseLong(serialno));
            prpdwapschoolTemp.setSchoolname(schoolname);
            prpdwapschoolTemp.setSchooltype(schooltype);
            prpdwapschoolTemp.setSchoolcode(schoolcode);
            prpdwapschoolTemp.setIsuse("1");
            result = wapConfigService.updateSchoolInfoTemp(prpdwapschoolTemp);
            if("success".equals(result)){
                resultVO.setFlag(result);
                return ApiResponse.businessOk(resultVO);
            }else{
                resultVO.setFlag(result);
                resultVO.setMessage("系统未知错误，修改失�?");
                return ApiResponse.checkResult(resultVO);
            }
        }
    }

    public ApiResponse deleteSchoolInfo(ReqModel<WapSchoolDTO> reqModel){
        ResultVO resultVO = new ResultVO();
        WapSchoolDTO wapSchoolDTO = reqModel.getBody();
        String sessionid = StringTools.check(wapSchoolDTO.getSessionid());
        String serialno = StringTools.check(wapSchoolDTO.getSerialno());
        if("".equals(sessionid)|| "".equals(serialno)){
            resultVO.setFlag("error");
            resultVO.setMessage("参数不能为空");
            return ApiResponse.checkResult(resultVO);
        }else{
            wapConfigService.deleteSchoolInfoTemp(sessionid, serialno);
            resultVO.setFlag("success");
            resultVO.setMessage("删除成功");
        }
        return ApiResponse.businessOk(resultVO);
    }

    public ApiResponse searchSchoolByName(ReqModel<WapSchoolDTO> reqModel){
        WapSchoolDTO wapSchoolDTO = reqModel.getBody();
        Page<PrpdwapschoolTemp> page = wapConfigService.querySchoolListByName(wapSchoolDTO);
        return ApiResponse.ok(page);
    }

    public ApiResponse getSchoolName(ReqModel<WapSchoolDTO> reqModel){
        WapSchoolDTO wapSchoolDTO = reqModel.getBody();
        String sessionid = StringTools.check(wapSchoolDTO.getSessionid());
        List<String> schoolNameList = wapConfigService.getSchoolNameBySessionid(sessionid);
        return ApiResponse.businessOk(schoolNameList);
    }

    public ApiResponse readSchoolInfo(ReqModel<WapSchoolDTO> reqModel){
        Map<String, String> map=new HashMap<String, String>();
        WapSchoolDTO wapSchoolDTO = reqModel.getBody();
        String sessionid = StringTools.check(wapSchoolDTO.getSessionid());
        List<String> lists = wapConfigService.getSchoolNameBySessionid(sessionid);//查询已有的，去重
        String schoolInfo = wapSchoolDTO.getSchoolInfo();
        List<PrpdwapschoolTemp> list=new ArrayList<PrpdwapschoolTemp>();
        Map<String, Integer> mapCheackMap=new HashMap<String, Integer>();
        if(null != schoolInfo && !("".equals(schoolInfo.replaceAll("\\s*", "")))){
            String[] info=schoolInfo.split(",");
            int count=0;
            int serialno = wapConfigService.selectMaxNoSchoolInfoTemp(sessionid);
            for (int i = 0; i < info.length; i++) {
                if (null != info[i] && !("".equals(info[i].replaceAll("\\s*", "")))) {
                    if(StringTools.stringLength(info[i])>50){
                        map.put("flag", "error");
                        map.put("msg", info[i]+"，学校名字过长（最�?50字符�?");
                        return ApiResponse.checkResult(map);
                    }
                    if (lists.contains(info[i].replaceAll("\\s*", ""))) {
                        map.put("flag", "error");
                        map.put("msg", info[i].replaceAll("\\s*", "")+"，与已导入的重复�?");
                        return ApiResponse.checkResult(map);
                    }
                    count++;
                    PrpdwapschoolTemp prpdwapschoolTemp=new PrpdwapschoolTemp();
                    prpdwapschoolTemp.setSerialno(Long.parseLong(String.valueOf(count+serialno)));

                    prpdwapschoolTemp.setSessionid(sessionid);
                    prpdwapschoolTemp.setSchoolname(info[i]);

                    List<Prpdbranch> prpdbranchs = prpdbranchMapper.findPrpdbranchByBranchname("",info[i], "001");
                    String schoolType = "";
                    Map<String,String> codeList = new HashMap<>();

                    if(!CollectionUtil.isEmpty(prpdbranchs)){
                        //学校信息表prpdbranch中的学校名称不允许重�?
                        prpdwapschoolTemp.setSchoolcode(prpdbranchs.get(0).getBranchcode());
                        codeList = prpdcodeMapper.getCodeList("SchoolType_zh",prpdbranchs.get(0).getBranchtype(),"");
                        schoolType = codeList.get("codecname");
                        prpdwapschoolTemp.setSchooltype(schoolType);
                    }
                    prpdwapschoolTemp.setIsuse("1");
                    list.add(prpdwapschoolTemp);
                    if (mapCheackMap.containsKey(info[i].replaceAll("\\s*", ""))) {//去重
                        int countCheak=mapCheackMap.get(info[i].replaceAll("\\s*", ""));
                        countCheak++;
                        mapCheackMap.put(info[i].replaceAll("\\s*", ""), countCheak);
                    }else {
                        mapCheackMap.put(info[i].replaceAll("\\s*", ""), 1);
                    }
                }
            }
            if(count > 100){
                map.put("flag", "error");
                map.put("msg", "因服务器压力过大，每次导入学校信息不能超�?100所�?");
                return ApiResponse.checkResult(map);
            }
            if(!mapCheackMap.isEmpty()){
                boolean flag=false;
                String msg="";
                for (Map.Entry<String, Integer> entry : mapCheackMap.entrySet()) {
                    int value = entry.getValue();
                    if (value > 1) {
                        flag=true;
                        String key = entry.getKey().toString();
                        msg+=key+"�?";

                    }
                }
                if(flag){
                    map.put("flag", "error");
                    map.put("msg", msg+"有重复项�?");
                    return ApiResponse.checkResult(map);
                }
            }
            if (!list.isEmpty()) {
                try {
                    wapConfigService.saveSchoolInfoTemps(list);
                    int countSchool=wapConfigService.getSchoolTempCount(sessionid);
                    map.put("flag", "success");
                    map.put("msg", "添加学校信息成功�?");
                    map.put("count", countSchool+"");
                } catch (Exception e) {
                    e.printStackTrace();
                    map.put("flag", "error");
                    map.put("msg", "添加学校信息失败�?");
                    return ApiResponse.fail(BusinessStatus.ERROR,map);
                }
            }
        }
        return ApiResponse.businessOk(map);
    }

    public ApiResponse saveSchoolInfoToTemp(ReqModel<WapSchoolDTO> reqModel){
        WapSchoolDTO wapSchoolDTO = reqModel.getBody();
        String sessionid = StringTools.check(wapSchoolDTO.getSessionid());
        String uuid = StringTools.check(wapSchoolDTO.getUuid());
        wapConfigService.saveSchoolInfoToTemp(sessionid,uuid);
        ResultVO resultVO = new ResultVO();
        resultVO.setFlag("success");
        return ApiResponse.businessOk(resultVO);
    }

    public ApiResponse uploadStudentInfo(ReqModel<CommonFile> reqModel){
        CommonFile body = reqModel.getBody();
        String sessionid = body.getSessionid();
        String linkcode = body.getLinkcode();
        String file = body.getFile();
        ResultVO resultVO = new ResultVO();
        Map<String,String> result = new HashMap<>();
        if("".equals(sessionid) || "".equals(linkcode)){
            resultVO.setFlag("error");
            return ApiResponse.checkResult(resultVO);
        }else{
            result = readStudentInfo(file,sessionid,linkcode);
        }
        return ApiResponse.businessOk(result);
    }

    public ApiResponse queryStudentInfo(ReqModel<WapStudentDTO> reqModel){
        WapStudentDTO wapStudentDTO = reqModel.getBody();
        String sessionid = wapStudentDTO.getSessionid();
        wapStudentDTO.setStafftype("1");
        Page<Prpdstaffinfotemp> page = wapConfigService.queryStaffTempInfo(wapStudentDTO);
        String errorCount = wapConfigService.countvalidStaffInfoTemp(sessionid, "1", "0");
        Map<String,Object> map = new HashMap<>();
        map.put("studentList",page.getResult());
        map.put("errorCount",errorCount);
        ResModel resModel = ResModel.data(map);
        resModel.setPages(PageUtil.convertToPage(page));
        return ApiResponse.ok(resModel);
    }

    public ApiResponse editStudentInfo(ReqModel<WapStudentDTO> reqModel){
        Map<String,String> map = new HashMap<>();
        WapStudentDTO wapStudentDTO = reqModel.getBody();
        ResultVO resultVO = new ResultVO();
        String sessionid = StringTools.check(wapStudentDTO.getSessionid());
        String serialno = StringTools.check(wapStudentDTO.getSerialno());

        String studentname = StringTools.check(wapStudentDTO.getStudentname());//学校名称
        String identifytype0 = wapStudentDTO.getIdentifytype().trim();
        String identifynumber0 = wapStudentDTO.getIdentifynumber().trim();
        identifynumber0 = "01".equals(identifytype0) ? identifynumber0.replace('x','X') : identifynumber0;
        String identifytype = StringTools.check(identifytype0);//证件类型
        String identifynumber = StringTools.check(identifynumber0);//证件号码
        String schoolname = StringTools.check(wapStudentDTO.getSchoolname());//学校名称
        String gradeinfo = StringTools.check(wapStudentDTO.getGradeinfo());//年级
        String classinfo = StringTools.check(wapStudentDTO.getClassinfo());//班级
        String college = StringTools.check(wapStudentDTO.getCollege());//院系
        String major = StringTools.check(wapStudentDTO.getMajor());//专业
        String mobile = StringTools.check(wapStudentDTO.getMobile());//手机号码
        String result = "error";
        if("".equals(studentname) || StringTools.stringLength(studentname)>60 || checkNameString(studentname)){
            resultVO.setFlag(result);
            resultVO.setMessage("修改失败，学生姓名有误！");
            return ApiResponse.checkResult(resultVO);
        }else if(!checkIdentifyNumber(identifytype, identifynumber)){
            resultVO.setFlag(result);
            resultVO.setMessage("修改失败，证件类型或证件号有误！");
            return ApiResponse.checkResult(resultVO);
        }else if(StringTools.stringLength(schoolname)>160 || checkSchoolString(schoolname)){
            resultVO.setFlag(result);
            resultVO.setMessage("修改失败，学校名称有误！");
            return ApiResponse.checkResult(resultVO);
        }else if(StringTools.stringLength(gradeinfo)>20 || checkNameString(gradeinfo)){
            resultVO.setFlag(result);
            resultVO.setMessage("修改失败，年级有误！");
            return ApiResponse.checkResult(resultVO);
        }else if(StringTools.stringLength(classinfo)>20 || checkNameString(classinfo)){
            resultVO.setFlag(result);
            resultVO.setMessage("修改失败，班级有误！");
            return ApiResponse.checkResult(resultVO);
        }else if(StringTools.stringLength(college)>40 || checkNameString(college)){
            resultVO.setFlag(result);
            resultVO.setMessage("修改失败，院系有误！");
            return ApiResponse.checkResult(resultVO);
        }else if(StringTools.stringLength(major)>40 || checkNameString(major)){
            resultVO.setFlag(result);
            resultVO.setMessage("修改失败，专业有误！");
            return ApiResponse.checkResult(resultVO);
        }else if(!"".equals(mobile) && !CommonMethod.checkPhone(mobile)){
            resultVO.setFlag(result);
            resultVO.setMessage("修改失败，手机号有误�?");
            return ApiResponse.checkResult(resultVO);
        }else{
            Prpdstaffinfotemp prpdstaffinfotemp = new Prpdstaffinfotemp();
            prpdstaffinfotemp.setSessionid(sessionid);
            prpdstaffinfotemp.setSerialno(Integer.parseInt(serialno));
            prpdstaffinfotemp.setStafftype("1");

            prpdstaffinfotemp.setStaffname(studentname);
            prpdstaffinfotemp.setIdentifytype(identifytype);
            prpdstaffinfotemp.setIdentifynumber(identifynumber);
            prpdstaffinfotemp.setSchoolname(schoolname);
            prpdstaffinfotemp.setClassinfo(classinfo);
            prpdstaffinfotemp.setGradeinfo(gradeinfo);
            prpdstaffinfotemp.setCollege(college);
            prpdstaffinfotemp.setMajor(major);
            prpdstaffinfotemp.setMobile(mobile);
            prpdstaffinfotemp.setValidstatus("1");

            result = wapConfigService.updateStaffInfoTemp(prpdstaffinfotemp);
            String errorCount = wapConfigService.countvalidStaffInfoTemp(sessionid,"1","0");
            if("success".equals(result)){
                resultVO.setFlag(result);
                resultVO.setMessage(errorCount);
                return ApiResponse.businessOk(resultVO);
            }else{
                resultVO.setFlag(result);
                resultVO.setMessage("系统未知错误，修改失�?");
                return ApiResponse.fail(BusinessStatus.ERROR,resultVO);
            }
        }
    }

    public ApiResponse deleteStudentInfo(ReqModel<WapStudentDTO> reqModel){
        Map<String,Object> map = new HashMap<>();
        ResultVO resultVO = new ResultVO();
        WapStudentDTO wapStudentDTO = reqModel.getBody();
        String sessionid = StringTools.check(wapStudentDTO.getSessionid());
        String serialno = StringTools.check(wapStudentDTO.getSerialno());
        String deleteFlag = StringTools.check(wapStudentDTO.getDeleteFlag());
        if("".equals(sessionid) || ("One".equals(deleteFlag) && "".equals(serialno))){
            resultVO.setFlag("error");
            return ApiResponse.checkResult(resultVO);
        }else{
            wapConfigService.deleteStaffInfoTemp(sessionid, "1", serialno,deleteFlag);
        }
        StaffCountResultVO staffCountResultVO = wapConfigService.queryStaffInfoTempCount(sessionid, "1");
        map.put("flag","success");
        map.put("totalSize",staffCountResultVO.getTotalSize());
        return ApiResponse.businessOk(map);
    }

    public ApiResponse searchStudentByName(ReqModel<WapStudentDTO> reqModel){
        WapStudentDTO wapStudentDTO = reqModel.getBody();
        String sessionid = wapStudentDTO.getSessionid();
        wapStudentDTO.setStafftype("1");
        Page<Prpdstaffinfotemp> page = wapConfigService.queryListByName(wapStudentDTO);
        String errorCount = wapConfigService.countvalidStaffInfoTemp(sessionid, "1", "0");
        Map<String,Object> map = new HashMap<>();
        map.put("studentList",page.getResult());
        map.put("errorCount",errorCount);
        ResModel resModel = ResModel.data(map);
        resModel.setPages(PageUtil.convertToPage(page));
        return ApiResponse.ok(resModel);
    }

    public ApiResponse getStudentName(ReqModel<WapStudentDTO> reqModel){
        WapStudentDTO wapStudentDTO = reqModel.getBody();
        String sessionid = StringTools.check(wapStudentDTO.getSessionid());
        List<String> list = wapConfigService.getStaffNameBySessionid(sessionid, "1");
        return ApiResponse.businessOk(list);
    }
    /**
     * 解析学生信息excel文档，暂存学生信�?
     * @param file
     * @param sessionid
     * @param linkcode
     * @return
     */
    public Map<String,String> readStudentInfo(String file,String sessionid,String linkcode){

        String resultFlag = "success";
        Map<String,String> map = new HashMap<>();
        String result = "";
        List<Prpdstaffinfotemp> prpdstaffinfotemps = new ArrayList<>();

        Prpdstaffinfotemp prpdstaffinfotemp;
        String staffname;//姓名
        String identifytype;//证件类型
        String identifynumber;//证件号码
        String schoolname;//学校名称
        String classinfo;//班级
        String gradeinfo;//年级
        String college;//院系
        String major;//专业
        String mobile;//手机号码
        String totalSize = "";
        String errorCount = "";
        try {
            byte[] bytes = Base64.decode(file);
            ByteArrayInputStream inputStream = new ByteArrayInputStream(bytes);
            Workbook rwb=Workbook.getWorkbook(inputStream);

            Sheet sheet=rwb.getSheet(0);//读取第一个sheet�?
            int rows=sheet.getRows();//得到所有的�?
            if(rows>5003){
                resultFlag = "muchOneTime";//一次最多导�?5000�?
                map.put("flag",resultFlag);
                return map;
            }else if(!"wap学幼险新生导入名�?".equals(sheet.getCell(10, 2).getContents())){
                resultFlag = "modelError";//使用了错误的模板
                map.put("flag",resultFlag);
                return map;
            }
            //已经导入的学生信息最大号
            Integer MaxNo = wapConfigService.getStaffTempMaxSerialno(sessionid,"1");
            for (int i = 3; i < rows; i++) {

                prpdstaffinfotemp = new Prpdstaffinfotemp();
                prpdstaffinfotemp.setSerialno(i+MaxNo-2);
                prpdstaffinfotemp.setSessionid(sessionid);
                prpdstaffinfotemp.setStafftype("1");
                prpdstaffinfotemp.setValidstatus("1");

                staffname = StringTools.check(sheet.getCell(1, i).getContents());//姓名
                if("".equals(staffname) || StringTools.stringLength(staffname)>60 || checkNameString(staffname)){
                    prpdstaffinfotemp.setValidstatus("0");
                }else{
                    prpdstaffinfotemp.setStaffname(staffname);
                }

                identifytype = StringTools.check(sheet.getCell(2, i).getContents());//证件类型
                if(!"".equals(identifytype)){
                    if("身份�?".equals(identifytype)){
                        identifytype = "01";
                    }else if("户口�?".equals(identifytype)){
                        identifytype = "02";
                    }else if("外国人永久居留身份证".equals(identifytype)){
                        identifytype = "16";
                    }else{
                        identifytype = null;
                        prpdstaffinfotemp.setValidstatus("0");
                    }
                    prpdstaffinfotemp.setIdentifytype(identifytype);
                }else{
                    prpdstaffinfotemp.setValidstatus("0");
                }

                identifynumber = StringTools.check(sheet.getCell(3, i).getContents());//证件号码
                if(!checkIdentifyNumber(identifytype, identifynumber)){
                    prpdstaffinfotemp.setValidstatus("0");
                }else{
                    prpdstaffinfotemp.setIdentifynumber(identifynumber);
                }

                if("".equals(staffname) && "".equals(identifytype) && "".equals(identifynumber)){ //这几项都为空，当作该行无数据
                    continue;
                }

                schoolname = StringTools.check(sheet.getCell(4, i).getContents());//学校名称
                if(StringTools.stringLength(schoolname) <=30 && !checkSchoolString(schoolname)){
                    prpdstaffinfotemp.setSchoolname(schoolname);
                }else{
                    prpdstaffinfotemp.setValidstatus("0");
                }

                classinfo = StringTools.check(sheet.getCell(5, i).getContents());//班级
                if(StringTools.stringLength(classinfo) <= 20 && !checkNameString(classinfo)){
                    prpdstaffinfotemp.setGradeinfo(classinfo);
                }

                classinfo = StringTools.check(sheet.getCell(6, i).getContents());//班级
                if(StringTools.stringLength(classinfo) <= 20 && !checkNameString(classinfo)){
                    prpdstaffinfotemp.setClassinfo(classinfo);
                }

                college = StringTools.check(sheet.getCell(7, i).getContents());//院系
                if(StringTools.stringLength(college) <= 40 && !checkNameString(college)){
                    prpdstaffinfotemp.setCollege(college);
                }

                major = StringTools.check(sheet.getCell(8, i).getContents());//专业
                if(StringTools.stringLength(major) <= 40 && !checkNameString(major)){
                    prpdstaffinfotemp.setMajor(major);
                }

                mobile = StringTools.check(sheet.getCell(9, i).getContents());//手机号码
                prpdstaffinfotemp.setMobile(mobile);
                if(!"".equals(mobile) && !CommonMethod.checkPhone(mobile)){
                    prpdstaffinfotemp.setValidstatus("0");
                }

                prpdstaffinfotemp.setLinkcode(linkcode);

                prpdstaffinfotemps.add(prpdstaffinfotemp);
            }
            if(null == prpdstaffinfotemps || prpdstaffinfotemps.size() == 0){
                resultFlag = "modelIsNull"; //空模�?
                map.put("flag",resultFlag);
                return map;
            }
            if((prpdstaffinfotemps.size()+wapConfigService.getStaffTempCount(sessionid,"1"))>10000){
                resultFlag = "muchTotal";//一个链接最多导�?10000�?
                map.put("flag",resultFlag);
                return map;
            }
            //保存学生信息到临时表
            wapConfigService.saveStaffInfoTemps(prpdstaffinfotemps);
            //查询总人数和总的出错行数
            StaffCountResultVO staffCountResultVO = wapConfigService.queryStaffInfoTempCount(sessionid, "1");
            totalSize = staffCountResultVO.getTotalSize();
            errorCount = null == staffCountResultVO.getErrorCount() ? "0" : staffCountResultVO.getErrorCount();
        } catch (Exception e) {
            // TODO Auto-generated catch block
            e.printStackTrace();
            resultFlag = "error";
        }
        map.put("flag",resultFlag);
        map.put("totalSize",totalSize);
        map.put("errorCount",errorCount);
        return map;
    }



    /**
     * 获取字符串长�?
     * @throws Exception
     */
    public static int getStrLengths(String str){
        String chinese = "[\u0391-\uFFE5]";
        int valueLength = 0;
        for (int i = 0; i < str.length(); i++) {
            /* 获取一个字�? */
            String temp = str.substring(i, i + 1);

            /* 判断是否为中文字�? */
            if (temp.matches(chinese)) {
                /* 中文字符长度�?2 */
                valueLength += 2;
            } else {
                /* 其他字符长度�?1 */
                valueLength += 1;
            }
        }
        return valueLength;
    }

    /**
     * 获取汉字长度
     * @throws Exception
     */
    public static int getChineseLength(String str){
        String chinese = "[\u0391-\uFFE5]";
        int valueLength = 0;
        for (int i = 0; i < str.length(); i++) {
            /* 获取一个字�? */
            String temp = str.substring(i, i + 1);

            /* 判断是否为中文字�? */
            if (temp.matches(chinese)) {
                /* 中文字符长度�?2 */
                valueLength += 1;
            }
        }
        return valueLength;
    }

    /**
     * 获取当前用户的角色代�?
     * @param sessionUser
     */
    public List<String> getSessionUserRoles(SessionUser sessionUser){
        List<String> roleList = new ArrayList<>();
        Set<String> roles = sessionUser.getRoleAuthorities();
        String comtype = sessionUser.getBelongComtype();
        roles.stream().forEach(item->{
            roleList.add(comtype+item);
        });

        return roleList;
    }


    private void initPrpdwapconfigValues(Prpdwapconfig prpdWapConfig,AddWapDTO addWapDTO) {
        String riskCode = addWapDTO.getAddproduct();
        prpdWapConfig.setUuid(StringTools.getUUID());
        prpdWapConfig.setLinkcode(addWapDTO.getAddwechatCode());              //微信链接代码
        prpdWapConfig.setLinkname(addWapDTO.getAddwechatName());              //微信链接名称
        prpdWapConfig.setAddRiskCode(addWapDTO.getAddRiskCode());
        prpdWapConfig.setRiskcode(riskCode);              //产品

        prpdWapConfig.setAgentcode(addWapDTO.getAddbelongchannel().split("-")[0]);            //归属渠道代码
        prpdWapConfig.setAgentcname(addWapDTO.getAddbelongchannel().split("-")[1]);          //归属渠道名称
        prpdWapConfig.setAgentsalescode(addWapDTO.getAgentsalescode());    //交叉销售员工号
        prpdWapConfig.setAgentsalesname(addWapDTO.getAgentsalesname());   //交叉销售人员名�?
        prpdWapConfig.setOrgancode(addWapDTO.getOrgancode());      //交叉销售机构代�?
        prpdWapConfig.setOrgancname(addWapDTO.getOrgancname());    //交叉销售机构名�?

        String officialAccountsShowFlag = addWapDTO.getOfficialAccountsShowFlag(); // 是否执行客户引流流程
        String startDateUserControlFlag = addWapDTO.getStartDateUserControlFlag(); // 起保日期是否允许用户修改
        String isHolderSignature = addWapDTO.getIsHolderSignature(); // 是否执行客户引流流程
        String isInputEstateAddress = addWapDTO.getIsInputEstateAddress(); // 财产地址是否必录

        if (!"".equals(addWapDTO.getBelongusercode())){
            prpdWapConfig.setExtend2(addWapDTO.getBelongusercode().split("-")[0]);  //归属出单网点
        }
        //归属业务员信�?
        prpdWapConfig.setBelongusercode(addWapDTO.getAddbelonguser().split("-")[0]);  //归属业务员代�?
        prpdWapConfig.setBelongusername(addWapDTO.getAddbelonguser().split("-")[1]);  //归属业务员姓�?
        if (!"".equals(addWapDTO.getBelonguserename())) {
            prpdWapConfig.setBelonguserename(addWapDTO.getBelonguserename());//归属业务员英文名
        }
        prpdWapConfig.setBelonguserphone(addWapDTO.getAddbelonguserphone());//归属业务员电话号
        if ("on".equals(addWapDTO.getAddsendmessage())) {

            prpdWapConfig.setBelongusersendmsg("1"); //归属业务员发送短�?

        }else{
            prpdWapConfig.setBelongusersendmsg("0"); //归属业务员发送短�?
        }
        prpdWapConfig.setBelonguseremail(addWapDTO.getBelonguseremail());    //归属业务员邮�?
        if ("on".equals(addWapDTO.getAddsendemail())) {

            prpdWapConfig.setBelongusersendmail("1"); //归属业务员发送邮�?
        }else{
            prpdWapConfig.setBelongusersendmail("0"); //归属业务员发送邮�?
        }
//		String uuieString = getRequest().getParameter("addbelonginst");
        prpdWapConfig.setComcode(addWapDTO.getAddbelonginst().split("-")[0]);                 //归属机构
        prpdWapConfig.setComcname(addWapDTO.getAddbelonginst().split("-")[1]);               //归属机构名称
        prpdWapConfig.setSalearea(addWapDTO.getSalearea());               //销售地�?

        //经办人信�?
        if(addWapDTO.getAddbelonguser().equals(addWapDTO.getHandler())){	 //经办人与归属业务员相同时
            prpdWapConfig.setHandlercode(addWapDTO.getAddbelonguser().split("-")[0]);      //经办人代�?
            prpdWapConfig.setHandlername(addWapDTO.getAddbelonguser().split("-")[1]);      //经办人姓�?
            if (!"".equals(addWapDTO.getBelonguserename())) {
                prpdWapConfig.setHandlerename(addWapDTO.getBelonguserename());//经办人英文名
            }
            prpdWapConfig.setHandlerphone(addWapDTO.getAddbelonguserphone());    //经办人电话号
            prpdWapConfig.setHandleremail(addWapDTO.getBelonguseremail());    //经办人邮�?
            if ("on".equals(addWapDTO.getAddsendmessage())) {
                prpdWapConfig.setHandlersendmsg("1");//经办人发送短�?

            }else{
                prpdWapConfig.setBelongusersendmsg("0"); //归属业务员发送短�?
                prpdWapConfig.setHandlersendmsg("0");//经办人发送短�?
            }
            if ("on".equals(addWapDTO.getAddsendemail())) {
                prpdWapConfig.setHandlersendmail("1");//经办人发送邮�?

            }else{
                prpdWapConfig.setHandlersendmail("0");//经办人发送邮�?

            }
        }else {        //经办人与归属业务员不相同�?
            prpdWapConfig.setHandlercode(addWapDTO.getHandler().split("-")[0]);   //经办人代�?
            prpdWapConfig.setHandlername(addWapDTO.getHandler().split("-")[1]);   //经办人姓�?
            prpdWapConfig.setHandlerename(addWapDTO.getBelonguserename());    //经办人英文名
            prpdWapConfig.setHandlerphone(addWapDTO.getHandlerphone());       //经办人手机号
            prpdWapConfig.setHandleremail(addWapDTO.getHandleremail());       //经办人邮�?
            if ("on".equals(addWapDTO.getHandlersendmsg())) {                 //经办人发送短�?
                prpdWapConfig.setHandlersendmsg("1");
            }else{
                prpdWapConfig.setHandlersendmsg("0");
            }
            if ("on".equals(addWapDTO.getHandlersendmail())) {                //经办人发送邮�?
                prpdWapConfig.setHandlersendmail("1");

            }else{
                prpdWapConfig.setHandlersendmail("0");
            }
        }

        if (!"".equals(addWapDTO.getAddapplyagestart())) {

            prpdWapConfig.setAgestart(BigDecimal.valueOf(Integer.parseInt(addWapDTO.getAddapplyagestart())));  //适用年龄起始阶段
        }
        if (!"".equals(addWapDTO.getAddapplyageend())) {

            prpdWapConfig.setAgeend(BigDecimal.valueOf(Integer.parseInt(addWapDTO.getAddapplyageend())));      //适用年龄终止�?
        }

        String numberofinsurer = addWapDTO.getNumberofinsurer();
        if("ZFO".equals(prpdWapConfig.getRiskcode()) || "EB5".equals(prpdWapConfig.getRiskcode())){
            if(null != numberofinsurer && !"".equals(numberofinsurer)){
                prpdWapConfig.setNumberofinsurer(Integer.parseInt(addWapDTO.getNumberofinsurer()));   //ZFO被保险人�?
            }else{
                prpdWapConfig.setNumberofinsurer(0);   //ZFO被保险人�?
            }
        }

        if("EAS".equals(prpdWapConfig.getRiskcode())|| "EGA".equals(prpdWapConfig.getRiskcode())||"ECG".equals(prpdWapConfig.getRiskcode())){
            prpdWapConfig.setInsuredcountshowflag(addWapDTO.getInsuredcountshowflag());
            prpdWapConfig.setRationcountshowflag(addWapDTO.getRationcountshowflag());
        }
        prpdWapConfig.setSuitablecrowd(addWapDTO.getAddexplain());       //适用人群说明
        prpdWapConfig.setUpdateplanendtime(new Date());
        prpdWapConfig.setInsurednotes(addWapDTO.getAddnotice());           //投保须知
        prpdWapConfig.setInserttimeforhis(new Date());
        prpdWapConfig.setOperatetimeforhis(new Date());

        //第二业务联系人信�?
        prpdWapConfig.setHandler2name(addWapDTO.getHandler2name());     //第二业务联系人姓�?
        prpdWapConfig.setHandler2phone(addWapDTO.getHandler2phone());   //第二业务联系人手机号
        prpdWapConfig.setHandler2email(addWapDTO.getHandler2email());   //第二业务联系人邮�?
        if("on".equals(addWapDTO.getHandler2sendmsg())){                //第二业务联系人发送短信标�?
            prpdWapConfig.setHandler2sendmsg("1");
        }else {
            prpdWapConfig.setHandler2sendmsg("0");
        }
        if ("on".equals(addWapDTO.getHandler2sendemail())) {		      //第二业务联系人发送邮件标�?
            prpdWapConfig.setHandler2sendmail("1");
        }else {
            prpdWapConfig.setHandler2sendmail("0");
        }

        if("EAR".equals(prpdWapConfig.getRiskcode())){
            prpdWapConfig.setInsuredperiodinfo(addWapDTO.getInsuredperiodinfo());  //对保险期间的重要说明
        }else if( "EAS,ECG,EHB,EGA,EAT,ECN,EDN,EBU".indexOf(prpdWapConfig.getRiskcode()) !=-1 ){
            prpdWapConfig.setMedicalname(addWapDTO.getMedicalname());//ECG EHB 医疗机构名称
            if("ECG".equals(prpdWapConfig.getRiskcode()) || "EHB".equals(prpdWapConfig.getRiskcode())){
                prpdWapConfig.setInterventiontreatmenttype(addWapDTO.getInterventionTreatmentType());
                prpdWapConfig.setInterventiontreatmencontent(addWapDTO.getInterventionTreatmenContent());
            }
        }

        prpdWapConfig.setDefaultstarthourflag(addWapDTO.getDateFlag());
        if("on".equals(addWapDTO.getAcceptParameterFlag())){
            prpdWapConfig.setAcceptparameterflag("1");
        }else{
            prpdWapConfig.setAcceptparameterflag("0");
        }

        if("on".equals(addWapDTO.getInvolvedCoinsFlag())){//本二维码涉及共保标识�?0：否�?1：是
            prpdWapConfig.setInvolvedcoinsflag("1");
        }else{
            prpdWapConfig.setInvolvedcoinsflag("0");
        }
        //是否涉及联保
        if("on".equals(addWapDTO.getInvolvedJoinsFlag())){//本二维码涉及共保标识�?0：否�?1：是
            prpdWapConfig.setInvolvedjoinsflag("1");
        }else{
            prpdWapConfig.setInvolvedjoinsflag("0");
        }


        //是否添加个人信息授权�? 0：否�?1：是
        if("on".equals(addWapDTO.getAuthorizationFlag())){
            prpdWapConfig.setAuthorizationflag("1");
        }else{
            prpdWapConfig.setAuthorizationflag("0");
        }

        prpdWapConfig.setImmediatestartinsuranceflag(addWapDTO.getImmediateStartInsuranceFlag());
        // 与投保人关系 �?  默认�?
        prpdWapConfig.setHolderrelationship(null == addWapDTO.getTypeOfHolder() ? "" : addWapDTO.getTypeOfHolder().trim());
        prpdWapConfig.setInsuredrelationship(null == addWapDTO.getTypeOfInsured() ? "" : addWapDTO.getTypeOfInsured().trim());
        prpdWapConfig.setPupillusrelationship(null == addWapDTO.getTypeOfPupillus() ? "" : addWapDTO.getTypeOfPupillus().trim());
        prpdWapConfig.setDefaultholderrelation(null == addWapDTO.getDefaultHolder() ? "" : addWapDTO.getDefaultHolder().trim());
        prpdWapConfig.setDefaultinsuredrelation(null == addWapDTO.getDefaultInsured() ? "" : addWapDTO.getDefaultInsured().trim());
        prpdWapConfig.setDefaultpupillusrelation(null == addWapDTO.getDefaultPupillus() ? "" : addWapDTO.getDefaultPupillus().trim());
        // 是否执行客户引流流程
        prpdWapConfig.setOfficialaccountsshowflag(null == officialAccountsShowFlag ? "" : officialAccountsShowFlag.trim());
        prpdWapConfig.setIsholdersignature(null == isHolderSignature ? "" : isHolderSignature.trim());
        prpdWapConfig.setIsinputestateaddress(null == isInputEstateAddress ? "" : isInputEstateAddress.trim());
        // 学幼险起保日期是否允许用户修�?
        prpdWapConfig.setStartdateusercontrol(null == startDateUserControlFlag ? "" : startDateUserControlFlag.trim());

        prpdWapConfig.setInsurancecompany(addWapDTO.getInsurancecompany());  //承保公司
        prpdWapConfig.setSaleslead(addWapDTO.getSaleslead());   //促销导语
        prpdWapConfig.setRationcount(Integer.parseInt(addWapDTO.getRationcount())); //最高投保份�?
        prpdWapConfig.setMonthstart(BigDecimal.valueOf(Integer.parseInt(addWapDTO.getAddapplymonthstart())));  //适用年龄月份起始�?
        prpdWapConfig.setMonthend(BigDecimal.valueOf(Integer.parseInt(addWapDTO.getAddapplymonthend())));  //适用年龄月份终止�?
        prpdWapConfig.setModelid(addWapDTO.getModelid());	  //模板代码
        prpdWapConfig.setModelname(addWapDTO.getModelname());     //模板名称
        prpdWapConfig.setModelnotice(addWapDTO.getModelnotice());     //填写须知
        prpdWapConfig.setModelclaimsnotice(addWapDTO.getModelclaimsnotice());     //理赔须知
        prpdWapConfig.setProductnickname(addWapDTO.getProductnickname()); //产品花名
        prpdWapConfig.setSharelead(addWapDTO.getSharelead());    //分享导语
        prpdWapConfig.setLinklasteditcode(getSessionUser().getUserCode());  //链接最后修改人代码
        prpdWapConfig.setLinklasteditname(getSessionUser().getUsername());  //链接最后修改人名称
        prpdWapConfig.setBelonguserflag(addWapDTO.getBelonguserflag());  //在页面是否展示业务员信息
        prpdWapConfig.setSchoolscope(addWapDTO.getTypeOfSchool());  //学校类型
        prpdWapConfig.setClassscope(addWapDTO.getClassScope());  //班级
        prpdWapConfig.setClassflag(addWapDTO.getClassFlag());
        prpdWapConfig.setPassengersnum(addWapDTO.getTypeOfPassengersNum()); //核定载人�?
        prpdWapConfig.setBusnature(addWapDTO.getTypeOfBusNature()); //机动车性质
        prpdWapConfig.setUniformsocialcreditcode(addWapDTO.getUniformSocialCreditCode()); //统一社会信用代码
        prpdWapConfig.setOrganizename(addWapDTO.getOrganizeName()); //组织机构名称
        prpdWapConfig.setOrganizecode(addWapDTO.getOrganizeCode()); //组织机构代码
        prpdWapConfig.setStartinsureddate(null==addWapDTO.getStartInsureddate()?"":addWapDTO.getStartInsureddate());//学幼险起保日�?
        prpdWapConfig.setIsdefaultdateflag(addWapDTO.getIsDefaultDateFlag());//是否固定起保日期
        prpdWapConfig.setIsdefaultenddateflag(addWapDTO.getIsDefaultEndDateFlag());//是否固定终保日期
        prpdWapConfig.setDefaultenddate(addWapDTO.getDefaultEndDate());
        prpdWapConfig.setIsemailshowflag(null == addWapDTO.getIsemailshowflag() ? "" :  addWapDTO.getIsemailshowflag());
        if("JAB".equals(prpdWapConfig.getRiskcode())){
            prpdWapConfig.setPeriodinsureddate(addWapDTO.getPeriodInsureddate());//保险期间
            prpdWapConfig.setEndinsureddate(addWapDTO.getEndInsureddate());//终保日期
        }
        prpdWapConfig.setSchoolinputmodel(addWapDTO.getSchoolinputmodel());//学校录入模式
        prpdWapConfig.setBatchno(addWapDTO.getBatchno());//多渠道方�?
        prpdWapConfig.setRemark(addWapDTO.getRemark());//其它须知
        //存储服务经理�?
        prpdWapConfig.setServicemanager(addWapDTO.getServiceManager());
        prpdWapConfig.setServicemanagername(addWapDTO.getServiceManagerName());
        if("ECD,ECL,EEW,ECE,ZKF,LCJ".contains(prpdWapConfig.getRiskcode())){//省市�?
            prpdWapConfig.setSchoolprovince(null ==addWapDTO.getSchoolprovince()?"":addWapDTO.getSchoolprovince());
            prpdWapConfig.setSchoolcity(null == addWapDTO.getSchoolcity()?"":addWapDTO.getSchoolcity());
            prpdWapConfig.setSchoolcountry(null == addWapDTO.getSchoolcountry()?"":addWapDTO.getSchoolcountry());
            prpdWapConfig.setPresetstudent(null == addWapDTO.getPresetstudent()?"":addWapDTO.getPresetstudent());//是否预置学生信息
            prpdWapConfig.setRepeatflag(null == addWapDTO.getRepeatflag()?"":addWapDTO.getRepeatflag());


        }
        prpdWapConfig.setSchoolgradeclassflag(null == addWapDTO.getSchoolgradeclassflag()?"":addWapDTO.getSchoolgradeclassflag());//学校年级班级是否必录
        prpdWapConfig.setIsbiddingbusiness(null == addWapDTO.getIsbiddingbusiness()?"":addWapDTO.getIsbiddingbusiness());
        prpdWapConfig.setIsgovbusiness(null == addWapDTO.getIsgovbusiness()?"":addWapDTO.getIsgovbusiness());
        if("LCJ".contains(prpdWapConfig.getRiskcode())){//省市�?
            prpdWapConfig.setParentagestart("".equals(StringTools.check(addWapDTO.getParentAgeStart()))?null:new BigDecimal(addWapDTO.getParentAgeStart()));
            prpdWapConfig.setParentageend("".equals(StringTools.check(addWapDTO.getParentAgeEnd()))?null:new BigDecimal(addWapDTO.getParentAgeEnd()));
            prpdWapConfig.setParentmonthstart("".equals(StringTools.check(addWapDTO.getParentMonthStart()))?null:new BigDecimal(addWapDTO.getParentMonthStart()));
            prpdWapConfig.setParentmonthend("".equals(StringTools.check(addWapDTO.getParentMonthEnd()))?null:new BigDecimal(addWapDTO.getParentMonthEnd()));
        }
        //是否需支持EBI同步出单
        if("on".equals(addWapDTO.getSupportEBIFlag())){//是否需支持EBI同步出单�?0：否�?1：是
            prpdWapConfig.setSupportebiflag("1");
        }else{
            prpdWapConfig.setSupportebiflag("0");
        }
        //送修�?
        prpdWapConfig.setStorecode(addWapDTO.getStorecode());
        prpdWapConfig.setStorename(addWapDTO.getStorename());
        prpdWapConfig.setLoginsource(addWapDTO.getLoginsource());
        //归属业务员发送企微通知
        if ("on".equals(addWapDTO.getNoticeFlag())) {
            prpdWapConfig.setNoticeFlag("1");
        }else{
            prpdWapConfig.setNoticeFlag("0");
        }
        if (StringUtils.isNotBlank(addWapDTO.getAddRiskCode())) {

        }

        //是否录入其他被保险人明细
        if ("on".equals(addWapDTO.getInsureddetailsFlag())) {
            prpdWapConfig.setInsureddetailsFlag("1");
        }else{
            prpdWapConfig.setInsureddetailsFlag("0");
        }
        //默认起保日期是否允许用户修改
        if ("on".equals(addWapDTO.getChangDefaultDateFlag())) {
            prpdWapConfig.setChangDefaultDateFlag("1");
        }else{
            prpdWapConfig.setChangDefaultDateFlag("0");
        }

    }

    /**
     * 组装prpdwapconfigFile表，并保�?
     * @param prpdWapConfig
     * @param addWapDTO
     */
    private void saveWapConfigFile(Prpdwapconfig prpdWapConfig,AddWapDTO addWapDTO) {
        List<PrpdwapconfigFile> wapMainImgTemp = prpdwapconfigFileMapper.queryEditFileTempByCategory(addWapDTO.getSessionId(), "WAP_MAIN_IMG");
        Uticonfig configRootDirectory= uticonfigService.findByPKAndValidstatus("1", "ftp_title_rootDirectory", "10000000", "COM");

        List<PrpdwapconfigFile> wapMainImg = prpdwapconfigFileMapper.getPrpdwapconfigfileByUuidAndCategory(prpdWapConfig.getUuid(), "WAP_MAIN_IMG");
        if (CollectionUtils.isNotEmpty(wapMainImg)) {
            String oldUrl = wapMainImg.get(0).getUploadfilepath().split(configRootDirectory.getConfigvalue())[1];
            commonService.deleteFile( oldUrl, false);
            prpdwapconfigFileMapper.deleteFileByCategory(prpdWapConfig.getUuid(), "WAP_MAIN_IMG");
        }

        //如果配置的文件地址为空，则说明删除
        if (StringUtils.isBlank(addWapDTO.getUploadFilePath())) {
            prpdwapconfigFileMapper.deleteFileTempByCategory(addWapDTO.getSessionId(), "WAP_MAIN_IMG");
            prpdWapConfig.setUploadfilepath("");
            prpdWapConfig.setUploadfilename("");
        }else if (StringUtils.isNotBlank(addWapDTO.getUploadFilePath()) && CollectionUtils.isNotEmpty(wapMainImgTemp)){
            prpdwapconfigFileMapper.changeTempToFilesForWapMainImg(prpdWapConfig.getUuid(), addWapDTO.getSessionId(), "WAP_MAIN_IMG");
        }
    }

    /**
     * 获取职场营销人员信息
     * @throws Exception
     */
    public List<Prpdwapstaff> getStaffInfo(String staffInfo,String staffVerifyType) throws Exception{

        Scanner scan = new Scanner(staffInfo);
        List<Prpdwapstaff> staffList = new ArrayList<Prpdwapstaff>();
        Prpdwapstaff prpdwapstaff =new Prpdwapstaff();

        if("1".equals(staffVerifyType)){
            while(scan.hasNext()){
                String idcode = scan.next();
                prpdwapstaff = new Prpdwapstaff();
                prpdwapstaff.setStaffverifytype(staffVerifyType);
                prpdwapstaff.setStaffidno(idcode);

                if(!"".equals(CommonMethod.IDCardValidate(idcode))){
                    throw new Exception();
                }else{
                    staffList.add(prpdwapstaff);
                }
            }
        }else{
            int i = 1;
            String reg = "[0-9]{8}";//八位数字校验

            while(scan.hasNext()){
                String staffinfo = scan.next();

                if(i%2!=0){
                    prpdwapstaff = new Prpdwapstaff();
                    prpdwapstaff.setStaffverifytype(staffVerifyType);
                    if(getStrLength(staffinfo)>60){
                        throw new Exception();
                    }else{
                        prpdwapstaff.setStaffname(staffinfo);
                    }
                }else{

                    staffinfo=staffinfo.replace("/", "-");
                    staffinfo=getStr(staffinfo.split("-"));

                    if("false".equals(staffinfo)){
                        throw new Exception();
                    }else if(staffinfo.matches(reg)){
                        prpdwapstaff.setStaffdateofbirth(staffinfo);
                    }else{
                        throw new Exception();
                    }
                    staffList.add(prpdwapstaff);
                }
                i++;
            }
        }
        return staffList;
    }

    /**
     * 获取字符串长�?
     * @throws Exception
     */
    public static int getStrLength(String str){
        String chinese = "[\u0391-\uFFE5]";
        int valueLength = 0;
        for (int i = 0; i < str.length(); i++) {
            /* 获取一个字�? */
            String temp = str.substring(i, i + 1);

            if(!temp.matches("[~!@#%$^&*=|{}':;',\\[\\]<>/?~@#&*&;|{}'\"+\\\\]")){  //不是非法字符
                /* 判断是否为中文字�? */
                if (temp.matches(chinese)) {
                    /* 中文字符长度�?2 */
                    valueLength += 2;
                } else {
                    /* 其他字符长度�?1 */
                    valueLength += 1;
                }
            }
        }
        return valueLength;
    }

    public String getStr(String[] strArr)
    {
        String staffinfoStr="";
        if(strArr.length==1){
            staffinfoStr=strArr[0];
        }else if(strArr.length!=3){
            return "false";
        }else{
            if(strArr[1].length()<2){
                strArr[1]="0"+strArr[1];
            }
            if(strArr[2].length()<2){
                strArr[2]="0"+strArr[2];
            }
            staffinfoStr=strArr[0]+strArr[1]+strArr[2];
        }
        return staffinfoStr;
    }

    /**
     * 校验默认起保时间选择范围
     * @param comcode
     * @param defaultSeptember
     * @return
     */
    public String checkDefaultDateRange(String comcode,String defaultSeptember){
        String flag="true";
        int[] monthDay = DateUtil.getMonthDay();//获取当前日期�?-日：开�?
        int monthMm = monthDay[0];
        int daysDd = monthDay[1];

        Uticompany utiCompany = uticompanyService.findUticompanyByPK(comcode);
        Uticonfig configSpecialArea= null;
        if("3".equals(defaultSeptember)){//ECD/ECE/ECL选择默认起保日期�?3�?1�?3�?31
            configSpecialArea= uticonfigService.findByPKAndValidstatus("1", "specialArea", utiCompany.getProvincecode(), "DOM");
        }else if("9".equals(defaultSeptember)){//ECD/ECE/ECL选择默认起保日期�?9�?1�?9�?30
            configSpecialArea= uticonfigService.findByPKAndValidstatus("1", "specialAreaSeptember", utiCompany.getProvincecode(), "DOM");
        }
        if((null == configSpecialArea || null == configSpecialArea.getExtend1() || "".equals(configSpecialArea.getExtend1()))
                || (null == configSpecialArea.getExtend2() || "".equals(configSpecialArea.getExtend2()))){
            return flag;
        }

        try {
            String[] startDateRange = configSpecialArea.getExtend1().split("-");
            String[] endDateRange = configSpecialArea.getExtend2().split("-");
            int startMonth = Integer.parseInt(startDateRange[0].trim());
            int startDay = Integer.parseInt(startDateRange[1].trim());
            int endDay = Integer.parseInt(endDateRange[1].trim());
            if(monthMm > startMonth){
                flag = "error";
            }else if(monthMm==startMonth && daysDd < startDay && daysDd > endDay){
                flag = "error";
            }
        } catch (Exception e) {
            e.printStackTrace();
            return "error";
        }

        return flag;
    }

    public String checkStartinsureddate(String comcode,AddWapDTO addWapDTO){
        String flag="";
        String startInsureddate = addWapDTO.getStartInsureddate();
        if(startInsureddate == null || "".equals(startInsureddate)){
            return flag;
        }

        Uticompany utiCompany = uticompanyService.findUticompanyByPK(comcode);
        String specialAreaFlag = "";
        Uticonfig configSpecialArea= uticonfigService.findByPKAndValidstatus("1", "specialArea", utiCompany.getProvincecode(), "COM");
        if(null != configSpecialArea){
            specialAreaFlag = "true";
        }

        String year = new SimpleDateFormat("yyyy").format(Calendar.getInstance().getTime());

        try {
            DateFormat df = new SimpleDateFormat("yyyy-MM-dd");
            String s = df.format(new Date());
            Date date =  df.parse(s);

            Date startInsuredDate = df.parse(startInsureddate);
            Date startDate = df.parse(""+year+"-09-01");
            Date endDate = df.parse(""+year+"-09-30");
            Date startDateRange = df.parse(""+year+"-08-15");
            Date endDateRange = df.parse(""+year+"-12-31");

            if(!"true".equals(specialAreaFlag)){//针对湖南�?43000000）和浙江�?33000000，不含宁�?33020000）两个省分公�?  两个省分下的机构，系统时间在当年�?9�?1日至当年�?9�?30日之间，则起保日期范围为往前选择�?8�?15日、往后选择�?12�?31�?
                flag = "";
                return flag;
            }
            if(startDate.getTime() <= date.getTime() && date.getTime() <= endDate.getTime()){
                if(startDateRange.getTime() <= startInsuredDate.getTime() && startInsuredDate.getTime() <= endDateRange.getTime()){
                    flag = "";
                }else{
                    flag = "septemberFail";
                }
            }
        } catch (Exception e) {
            e.printStackTrace();
        }

        return flag;
    }

    public void setStartAndEndRange(Uticonfig configTwo,String checkDate,String year,String specialAreaFlag,PrepareEidtVO prepareEidtVO){
        String defaultText =configTwo.getConfigvalue().trim();
        String month =configTwo.getExtend1().trim();
        String day =configTwo.getExtend2().trim();
        String checkDateSpecial = "";
        SimpleDateFormat sdf = new SimpleDateFormat("yyyy-MM-dd");
        Calendar calendar = Calendar.getInstance();
        calendar.set(Integer.parseInt(year),8,1);
        String setStartDate = sdf.format(calendar.getTime());
        calendar.set(Integer.parseInt(year),8,30);
        String setEndDate = sdf.format(calendar.getTime());
        calendar.set(Integer.parseInt(year),7,15);
        String setStartDateRange = sdf.format(calendar.getTime());
        calendar.set(Integer.parseInt(year),11,31);
        String setEndDateRange = sdf.format(calendar.getTime());

        try {
            String s = sdf.format(new Date());
            Date date =  sdf.parse(s);
            Date startDate = new SimpleDateFormat("yyyy-MM-dd").parse(setStartDate);
            Date endDate = new SimpleDateFormat("yyyy-MM-dd").parse(setEndDate);

            if("true".equals(specialAreaFlag) && (startDate.getTime() <= date.getTime() && date.getTime()<= endDate.getTime())){
                checkDateSpecial = setStartDateRange;
            }else{
                checkDateSpecial = checkDate;
            }

        } catch (Exception e) {
            e.printStackTrace();
        }
        prepareEidtVO.setDefaultText(defaultText);
        prepareEidtVO.setMonth(month);
        prepareEidtVO.setDay(day);
        prepareEidtVO.setSetStartDate(setStartDate);
        prepareEidtVO.setSetEndDate(setEndDate);
        prepareEidtVO.setSetStartDateRange(setStartDateRange);
        prepareEidtVO.setSetEndDateRange(setEndDateRange);
        prepareEidtVO.setCheckDateSpecial(checkDateSpecial);
    }

    //校验当前用户是否有权下载微信二维码下的保单信�?
    private String checkLinkcodes(String linkcodes){
        String flag = "success";
        SessionUser sessionUser = getSessionUser();
        String[] linkCodes = linkcodes.split(",");
        String  companyerror = "false";
        String comcode =sessionUser.getBelongComcode();
        for(int i =0; i<linkCodes.length; i++){
            Prpdwapconfig prpdwapconfig = wapConfigService.getPrpdwapconfigByCode(linkCodes[i]);
            Uticompany uticompanyByUsercode = uticompanyService.findUticompanyByPK(comcode);  //登录用户对应的机构信�?
            Uticompany uticompanyByLinkode = uticompanyService.findUticompanyByPK(prpdwapconfig.getComcode());   //微信二维码对应的机构信息
            String usertype = sessionUser.getUserType();
            if("2".equals(sessionUser.getBelongComtype())){
                if(!uticompanyByUsercode.getProvincecode().equals(uticompanyByLinkode.getProvincecode())){
                    companyerror = "true";
                }
            }else if("3".equals(sessionUser.getBelongComtype())){
                if(!uticompanyByUsercode.getCitycode().equals(uticompanyByLinkode.getCitycode())){
                    companyerror = "true";
                }
            }else if("4".equals(sessionUser.getBelongComtype())){
                if(!uticompanyByUsercode.getComcode().equals(uticompanyByLinkode.getCountycode())){
                    companyerror = "true";
                }
            }else{
                companyerror = "false";
            }
            if("true".equals(companyerror)) {
                log.info("用户正在非法操作，异常信息：当前用户无权下载"+linkCodes[i]+"下的保单信息");
                flag = "error";
            }
        }
        return flag;
    }


    //校验字符串非法字�?
    public boolean checkString(String str){
        String reg4="[｀`~!@#%$^&*()=|{}':;',\\[\\].<>/?~@#&*&;|{}'\"+\\\\]";
        Pattern pattern = Pattern.compile(reg4);
        Matcher mat = pattern.matcher(str);
        return mat.find();
    }
    /**创建wap模板id
     * @param beno
     * @return
     */
    public String getModelId(String beno) {
        String modelIdStr = "";
        boolean flag = true;
        long maxNo = 0L;
        Prpmaxno prpmaxno ;
        prpmaxno = prpmaxnoService.findPrpmaxnoById(beno);
        if(prpmaxno!=null)
        {
            maxNo = prpmaxno.getMaxno();
            flag = false;
            if(maxNo>999999)
            {
                beno = beno.substring(0, beno.length()-1)+"F";
                prpmaxno = prpmaxnoService.findPrpmaxnoById(beno);
                if(null == prpmaxno)
                {
                    flag =true;
                }
                else
                {
                    maxNo = prpmaxno.getMaxno();
                }
            }

        }
        if(flag){
            maxNo = 1L;
            modelIdStr = getXXnum((int)maxNo);
            Prpmaxno prpmaxno_t= new Prpmaxno();
            prpmaxno_t.setGroupno(beno);
            prpmaxno_t.setMaxno((long)2);
            prpmaxno_t.setFlag("0");
            prpmaxnoService.addPrpmaxno(prpmaxno_t);

        } else {
            modelIdStr = getXXnum((int)maxNo);
            prpmaxno.setMaxno(maxNo+1);
            prpmaxnoService.editPrpmaxno(prpmaxno);
        }
        log.info("~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~生成的模板id�?"+beno+modelIdStr);
        log.info("beNo="+beno);
        log.info("maxNo="+maxNo);
        return beno+modelIdStr;
    }

    /**
     * 转换表达方式 数字转换XX1234
     * @param a
     * @return
     */
    public static String getXXnum(int a)
    {
        String s="";
        String result="";
        if(a>999999)
        {
            s="F";
            result=s+(a%1000000);
        }else
        {
            String as=String.valueOf(a);
            int i =as.length();
            for (int j = 0; j < 6 - i; j++){
                as = "0" + as;
            }
            result=as;
        }
        return result;
    }

    public String getModelcode(){
        String modelcode = null;
        if("0".equals(getSessionUser().getBelongComtype())){
            modelcode="0000";
        }else{
            modelcode=getSessionUser().getBelongComcode().substring(0, 4);
        }
        return modelcode;
    }
    //校验姓名非法字符
    public boolean checkNameString(String str){
        String reg4="[｀`~!@#%$^&*()=|{}':;',\\[\\].<>/?~@#&*&;|{}'\"+\\\\]";
        Pattern pattern = Pattern.compile(reg4);
        Matcher mat = pattern.matcher(str);
        return mat.find();
    }

    //校验学校名称非法字符
    public boolean checkSchoolString(String str){
        String reg4="[｀`~!@#%$^&*=|{}':;',\\[\\].<>/?~@#&*&;|{}'\"+\\\\]";
        Pattern pattern = Pattern.compile(reg4);
        Matcher mat = pattern.matcher(str);
        return mat.find();
    }
    /**
     * 校验证件类型
     * @param identifyType
     * @param identifyNumber
     * @return
     */
    public Boolean checkIdentifyNumber(String identifyType,String identifyNumber){
        if(null == identifyType || "".equals(identifyType) || null == identifyNumber || "".equals(identifyNumber)){
            return false;
        }else if("01".equals(identifyType)){
            try {
                if(!"".equals(CommonMethod.IDCardValidate(identifyNumber))){
                    return false;
                }
                if ("9".equals(identifyNumber.substring(0,1))){
                    return false;
                }
                String idnumbers = identifyNumber.substring(0, 2);
                if("81".equals(idnumbers)||"82".equals(idnumbers)||"83".equals(idnumbers)){
                    return false;
                }
            } catch (ParseException e) {
                e.printStackTrace();
                return false;
            }
        }else if("02".equals(identifyType)){
            String regex = "^[a-zA-Z0-9]{3,21}$";
            Pattern p = Pattern.compile(regex);
            Matcher m = p.matcher(identifyNumber);
            if(!m.find()){
                return false;
            }
            if ("9".equals(identifyNumber.substring(0,1))){
                return false;
            }
            String idnumbers = identifyNumber.substring(0, 2);
            if("81".equals(idnumbers)||"82".equals(idnumbers)||"83".equals(idnumbers)){
                return false;
            }
        }else if("16".equals(identifyType)){
            try {
                if(!"".equals(CommonMethodUtil.foreignerIDCardValidate(identifyNumber))){
                    return false;
                }
            } catch (ParseException e) {
                e.printStackTrace();
                return false;
            }
        }else{
            return false;
        }
        return true;
    }

    public ApiResponse getAreaByUppercodeInfo(ReqModel<AddWapDTO> reqModel) {
        List<WapInItVO> vo  = new ArrayList<>();
        AddWapDTO addWapDTO = reqModel.getBody();
        String areacode     =  addWapDTO.getAreacode();
        if(null ==areacode || "".equals(areacode)){
            return ApiResponse.fail(BusinessStatus.ERROR,"参数不正�?");
        }
        vo = prpdnewcodeService.queryCodeInfoByUppercodeType("AreaCode" ,areacode);
        return ApiResponse.businessOk(vo);
    }

    public ApiResponse deleteAllStudentInfo(ReqModel<WapStudentDTO> reqModel) {
        Map<String,Object> map = new HashMap<>();
        ResultVO resultVO = new ResultVO();
        WapStudentDTO wapStudentDTO = reqModel.getBody();
        String sessionid = StringTools.check(wapStudentDTO.getSessionid());
        String serialno = StringTools.check(wapStudentDTO.getSerialno());
        if("".equals(sessionid) ||  "".equals(serialno)){
            resultVO.setFlag("error");
            return ApiResponse.checkResult(resultVO);
        }else{
            if("all".equals(serialno)){
                wapConfigService.deleteAllStaffInfoTemp(sessionid, "all", null);
            }else {
                String[] serialnos = serialno.split(",");
                List<String> serialnoList = new ArrayList<String>(Arrays.asList(serialnos));
                wapConfigService.deleteAllStaffInfoTemp(sessionid, "1", serialnoList);
            }
        }
        StaffCountResultVO staffCountResultVO = wapConfigService.queryStaffInfoTempCount(sessionid, "1");
        map.put("flag","success");
        map.put("totalSize",staffCountResultVO.getTotalSize());
        return ApiResponse.businessOk(map);
    }

    /**
     *处理班级年级
     * @param reqModel
     * @return
     */
    public ApiResponse uploadClassInfo(ReqModel<CommonFile> reqModel) {
        CommonFile body = reqModel.getBody();
        String sessionid = body.getSessionid();
        String linkcode = body.getLinkcode();
        String file = body.getFile();
        ResultVO resultVO = new ResultVO();
        Map<String,String> result = new HashMap<>();
        if("".equals(sessionid) || "".equals(linkcode)){
            return ApiResponse.fail(BusinessStatus.ERROR,"参数有误");
        }else{
            result = readClassInfo(file,sessionid,linkcode);
            if("error".equals(result.get("flag"))){
                return ApiResponse.fail(BusinessStatus.ERROR,result.get("errorMsg"));
            }
        }

        return ApiResponse.businessOk(result);

    }

    /**
     * 解析班级年级信息excel文档，暂存学生信�?
     * @param file
     * @param sessionid
     * @param linkcode
     * @return
     */
    public Map<String,String> readClassInfo(String file,String sessionid,String linkcode){

        String resultFlag = "success";
        Map<String,String> map = new HashMap<>();
        Map<String,Integer> mapData = new HashMap<>();
        String result = "";
        List<Prpdwapschoolinfotemp> schoolinfotemps = new ArrayList<>();

        Prpdwapschoolinfotemp schoolinfotemp;
        String schoolname;//学校名称
        String classinfo;//班级
        String gradeinfo;//年级
        String college;//院系
        String major;//专业

        String totalSize = "";
        String errorCount = "";
        boolean flag =false;
        try {
            byte[] bytes = Base64.decode(file);
            ByteArrayInputStream inputStream = new ByteArrayInputStream(bytes);
            Workbook rwb=Workbook.getWorkbook(inputStream);

            Sheet sheet=rwb.getSheet(0);//读取第一个sheet�?
            int rows=sheet.getRows();//得到所有的�?
            if(rows>5004){ //由于没有录入5000条数据时会多读取一条空行，因此改为5004
                map.put("flag", "error");
                map.put("errorMsg","导入数据超过模板限制！！�?");
                return map;
            }else if(!"学幼险年级班级信�?".equals(sheet.getName()) && !"wap学幼险新生导入名�?".equals(sheet.getCell(6, 2).getContents())){
                map.put("flag", "error");
                map.put("errorMsg","请使用正确的模板！！�?");
                return map;
            }

            //已经导入的学生信息最大号
            Integer MaxNo = wapConfigService.getClassTempMaxSerialno(sessionid);
            for (int i = 3; i < rows; i++) {

                schoolinfotemp = new Prpdwapschoolinfotemp();
                schoolinfotemp.setSerialno(new BigDecimal(i+MaxNo-2));
                schoolinfotemp.setSessionid(sessionid);
                schoolinfotemp.setValidstatus("1");
                schoolinfotemp.setLinkcode(linkcode);
                flag =false;

                schoolname = StringTools.check(sheet.getCell(1, i).getContents());//学校名称
                if(StringTools.stringLength(schoolname) <=30 && !checkSchoolString(schoolname)){
                    schoolinfotemp.setSchool(schoolname);
                }else{
                    flag =true;
                }

                gradeinfo = StringTools.check(sheet.getCell(2, i).getContents());//班级
                if(StringTools.stringLength(gradeinfo) <= 20 && StringTools.stringLength(gradeinfo) > 0  && !checkNameString(gradeinfo)){
                    schoolinfotemp.setGradescope(gradeinfo);
                }else{
                    flag =true;
                }

                classinfo = StringTools.check(sheet.getCell(3, i).getContents());//班级
                if(StringTools.stringLength(classinfo) <= 20 && StringTools.stringLength(classinfo) > 0   && !checkNameString(classinfo)){
                    schoolinfotemp.setClassscope(classinfo);
                }else{
                    flag =true;
                }

                college = StringTools.check(sheet.getCell(4, i).getContents());//院系
                if(StringTools.stringLength(college) <= 40 && !checkNameString(college)){
                    schoolinfotemp.setCollege(college);
                }else{
                    flag =true;
                }

                major = StringTools.check(sheet.getCell(5, i).getContents());//专业
                if(StringTools.stringLength(major) <= 40 && !checkNameString(major)){
                    schoolinfotemp.setMajor(major);
                }else{
                    flag =true;
                }
                if(flag){
                    schoolinfotemp.setValidstatus("0");
                }
                schoolinfotemp.setOperatetimeforhis(new Date());
                schoolinfotemp.setInserttimeforhis(new Date());

                if(!"".equals(schoolname) || !"".equals(gradeinfo) || !"".equals(classinfo) || !"".equals(college) || !"".equals(major) ){
                    schoolinfotemps.add(schoolinfotemp);
                    if(null != mapData.get(schoolname+gradeinfo+classinfo+college+major)){
                        int num = mapData.get(schoolname+gradeinfo+classinfo+college+major);
                        map.put("flag", "error");
                        map.put("errorMsg",num+"�?"+(i-2)+"行的数据重复，请修改！！�?");
                        return map;
                    }else{
                        mapData.put(schoolname+gradeinfo+classinfo+college+major,i-2);
                    }

                }
            }
            if(schoolinfotemps.size() == 0){
                map.put("flag", "error");
                map.put("errorMsg","空模板，请检查后再导入！！！");
                return map;
            }

            for(Prpdwapschoolinfotemp schoolInfo:schoolinfotemps) {
                college = schoolInfo.getCollege();
                major = schoolInfo.getMajor();
                if (("".equals(college) && !"".equals(major)) || (!"".equals(college) && "".equals(major))) {
                    map.put("flag", "error");
                    map.put("errorMsg","年级班级信息中，院系和专业需成对录入�?");
                    return map;
                }
            }

            //保存学生信息到临时表
            wapConfigService.saveSchoolinfotemps(schoolinfotemps);

            //查询总人数和总的出错行数
            StaffCountResultVO staffCountResultVO = wapConfigService.querySchoolinfoTempCount(sessionid);
            totalSize = staffCountResultVO.getTotalSize();
            errorCount = null == staffCountResultVO.getErrorCount() ? "0" : staffCountResultVO.getErrorCount();
        } catch (Exception e) {
            // TODO Auto-generated catch block
            e.printStackTrace();
            map.put("flag", "error");
            map.put("errorMsg","系统异常，请检查模板后上传！！�?");
            return map;
        }
        map.put("flag",resultFlag);
        map.put("totalSize",totalSize);
        map.put("errorCount",errorCount);
        return map;
    }


    /**
     * 班级年级查询
     * @param reqModel
     * @return
     */
    public ApiResponse queryClassInfo(ReqModel<WapClassInfoDTO> reqModel){
        WapClassInfoDTO wapClassInfoDTO = reqModel.getBody();
        Page<Prpdwapschoolinfotemp> page = wapConfigService.queryClassTempInfo(wapClassInfoDTO);
        StaffCountResultVO staffCountResultVO = wapConfigService.querySchoolinfoTempCount(wapClassInfoDTO.getSessionid());
        String  totalSize = staffCountResultVO.getTotalSize();
        String errorCount = null == staffCountResultVO.getErrorCount() ? "0" : staffCountResultVO.getErrorCount();
        Map<String,Object> map = new HashMap<>();
        map.put("classList",page.getResult());
        map.put("totalSize",totalSize);
        map.put("errorCount",errorCount);
        ResModel resModel = ResModel.data(map);
        resModel.setPages(PageUtil.convertToPage(page));
        return ApiResponse.ok(resModel);
    }


    /**
     * 根据班级年级查班级信�?
     * @param reqModel
     * @return
     */
    public ApiResponse searchClassInfo(ReqModel<WapClassInfoDTO> reqModel) {
        WapClassInfoDTO wapClassInfoDTO = reqModel.getBody();
        Page<Prpdwapschoolinfotemp> page = wapConfigService.searchClassTempInfo(wapClassInfoDTO);
        StaffCountResultVO staffCountResultVO = wapConfigService.querySchoolinfoTempCount(wapClassInfoDTO.getSessionid());
        String  totalSize = staffCountResultVO.getTotalSize();
        String errorCount = null == staffCountResultVO.getErrorCount() ? "0" : staffCountResultVO.getErrorCount();
        Map<String,Object> map = new HashMap<>();
        map.put("classList",page.getResult());
        map.put("totalSize",totalSize);
        map.put("errorCount",errorCount);
        ResModel resModel = ResModel.data(map);
        resModel.setPages(PageUtil.convertToPage(page));
        return ApiResponse.ok(resModel);
    }


    /**
     * 修改班级年级
     * @param reqModel
     * @return
     */
    public ApiResponse editClassInfo(ReqModel<WapClassInfoDTO> reqModel){
        ResultVO resultVO = new ResultVO();
        WapClassInfoDTO wapClassInfoDTO = reqModel.getBody();
        String sessionid = StringTools.check(wapClassInfoDTO.getSessionid());
        String serialno = StringTools.check(wapClassInfoDTO.getSerialno());
        if(StringUtil.isStringNull(wapClassInfoDTO.getClassinfo())){
            return ApiResponse.fail(BusinessStatus.ERROR,"班级不能为空");
        }
        if(StringUtil.isStringNull(wapClassInfoDTO.getGradeinfo())){
            return ApiResponse.fail(BusinessStatus.ERROR,"年级不能为空");
        }
        String schoolname = StringTools.check(wapClassInfoDTO.getSchool());//学校名称
        String classname = StringTools.check(wapClassInfoDTO.getClassinfo());//班级
        String gradename = StringTools.check(wapClassInfoDTO.getGradeinfo());//年级
        String majorname = StringTools.check(wapClassInfoDTO.getMajor());//专业
        String collegename = StringTools.check(wapClassInfoDTO.getCollege());//院系

        List<Prpdwapschoolinfotemp> lists = wapConfigService.queryClassTempInfoByAll(wapClassInfoDTO);
        String result = "error";
        if (null !=lists &&  lists.size()>0) {
            resultVO.setFlag(result);
            resultVO.setMessage("修改失败，班级信息与已导入的重复�?");
            return ApiResponse.checkResult(resultVO);
        }
        if(StringTools.stringLength(schoolname)>50){
            resultVO.setFlag(result);
            resultVO.setMessage("学校名字过长（最�?50字符）！");
            return ApiResponse.checkResult(resultVO);
        }
        if(StringTools.stringLength(classname)>20){
            resultVO.setFlag(result);
            resultVO.setMessage("班级名字过长（最�?20字符）！");
            return ApiResponse.checkResult(resultVO);
        }
        if(StringTools.stringLength(gradename)>20){
            resultVO.setFlag(result);
            resultVO.setMessage("年级名字过长（最�?20字符）！");
            return ApiResponse.checkResult(resultVO);
        }
        if(StringTools.stringLength(majorname)>40){
            resultVO.setFlag(result);
            resultVO.setMessage("专业名字过长（最�?40字符）！");
            return ApiResponse.checkResult(resultVO);
        }
        if(StringTools.stringLength(collegename)>40){
            resultVO.setFlag(result);
            resultVO.setMessage("院系名字过长（最�?40字符）！");
            return ApiResponse.checkResult(resultVO);
        }
        if(("".equals(collegename) && !"".equals(majorname)) ||(!"".equals(collegename) && "".equals(majorname))){
            resultVO.setFlag(result);
            resultVO.setMessage("年级班级信息中，院系和专业需成对录入�?");
            return ApiResponse.checkResult(resultVO);
        }
            Prpdwapschoolinfotemp  prpdwapschoolTemp = new Prpdwapschoolinfotemp();
            prpdwapschoolTemp.setSessionid(sessionid);
            prpdwapschoolTemp.setSerialno(new BigDecimal(serialno));
            prpdwapschoolTemp.setSchool(schoolname);
            prpdwapschoolTemp.setClassscope(classname);
            prpdwapschoolTemp.setGradescope(gradename);
            prpdwapschoolTemp.setMajor(majorname);
            prpdwapschoolTemp.setCollege(collegename);
            prpdwapschoolTemp.setValidstatus("1");
            prpdwapschoolTemp.setOperatetimeforhis(new Date());

            result = wapConfigService.updateClassInfoTemp(prpdwapschoolTemp);
            if("success".equals(result)){
                resultVO.setFlag(result);
                return ApiResponse.businessOk(resultVO);
            }else{
                resultVO.setFlag(result);
                resultVO.setMessage("系统未知错误，修改失�?");
                return ApiResponse.checkResult(resultVO);
            }
    }

    /**
     * 删除班级年级
     * @param reqModel
     * @return
     */
    public ApiResponse deleteClassInfo(ReqModel<WapClassInfoDTO> reqModel){
        ResultVO resultVO = new ResultVO();
        WapClassInfoDTO wapClassInfoDTO = reqModel.getBody();
        String sessionid = StringTools.check(wapClassInfoDTO.getSessionid());
        String serialno = StringTools.check(wapClassInfoDTO.getSerialno());
        if("".equals(sessionid)|| "".equals(serialno)){
            resultVO.setFlag("error");
            resultVO.setMessage("参数不能为空");
            return ApiResponse.checkResult(resultVO);
        }else{
            wapConfigService.deleteClassInfoTemp(sessionid, serialno);
            resultVO.setFlag("success");
            resultVO.setMessage("删除成功");
        }
        return ApiResponse.businessOk(resultVO);
    }


    /**
     * 批量删除班级年级
     * @param reqModel
     * @return
     */
    public ApiResponse deleteAllClassInfo(ReqModel<WapClassInfoDTO> reqModel) {

        Map<String,Object> map = new HashMap<>();
        ResultVO resultVO = new ResultVO();
        WapClassInfoDTO wapStudentDTO = reqModel.getBody();
        String sessionid = StringTools.check(wapStudentDTO.getSessionid());
        String serialno = StringTools.check(wapStudentDTO.getSerialno());
        if("".equals(sessionid) || "".equals(serialno)){
            resultVO.setFlag("error");
            return ApiResponse.checkResult(resultVO);
        }else{
            if("all".equals(serialno)){
                wapConfigService.deleteClassInfoTemp(sessionid,"all");
            }else{
                String[] serialnos = serialno.split(",");
                List<String> serialnoList = new ArrayList<String>(Arrays.asList(serialnos));
                wapConfigService.deleteAllCalssTemp(sessionid, serialnoList);
            }
        }
        StaffCountResultVO staffCountResultVO = wapConfigService.querySchoolinfoTempCount(sessionid);
        map.put("flag","success");
        map.put("totalSize",staffCountResultVO.getTotalSize());
        return ApiResponse.businessOk(map);

    }

    /**
     * 批量删除学校
     * @param reqModel
     * @return
     */
    public ApiResponse deleteAllSchoolInfo(ReqModel<WapSchoolDTO> reqModel) {

        Map<String,Object> map = new HashMap<>();
        ResultVO resultVO = new ResultVO();
        WapSchoolDTO wapStudentDTO = reqModel.getBody();
        String sessionid = StringTools.check(wapStudentDTO.getSessionid());
        String serialno = StringTools.check(wapStudentDTO.getSerialno());
        if("".equals(sessionid) ||  "".equals(serialno)){
            resultVO.setFlag("error");
            return ApiResponse.checkResult(resultVO);
        }else{
            if("all".equals(serialno)){
                wapConfigService.deleteSchoolInfoTemp(sessionid,"all");
            }else {
                String[] serialnos = serialno.split(",");
                List<String> serialnoList = new ArrayList<String>(Arrays.asList(serialnos));
                wapConfigService.deleteAllSchoolTemp(sessionid, serialnoList);
            }
        }
        StaffCountResultVO staffCountResultVO = wapConfigService.queryStaffInfoTempCount(sessionid, "1");
        map.put("flag","success");
        map.put("totalSize",staffCountResultVO.getTotalSize());
        return ApiResponse.businessOk(map);
    }

    public void downloadClass_WAP(String sessionid, HttpServletResponse rsp) {
        log.info("下载级班级信�? begin");
//        String flag = checkLinkcodes(sessionid);
        QueryContent queryContent = new QueryContent();
        queryContent.setPlatformcode("WPE"); //平台�?

        String name = "学幼险年级班级信�?";
        WritableWorkbook wb = null;
        try {
            log.info("下载级班级信息sessionid�?"+sessionid);
            List<Prpdwapschoolinfotemp> list = new ArrayList();
            list = wapConfigService.downloadClassByContent_WAP(sessionid);
            log.info("下载级班级信息数量："+list.size());
            rsp.addHeader("Content-Disposition","attachment;filename="+new String((name).getBytes("gbk"),"iso8859-1")+".xls");
            wb = commonService.downloadClassExcel_new(list,name,rsp.getOutputStream(),queryContent);
            wb.write();
        }catch (Exception e) {
            e.printStackTrace();
        }finally{
            if(wb != null){
                try {
                    wb.close();
                } catch (Exception e) {
                    e.printStackTrace();
                }
            }
        }


    }

    public ApiResponse updateWapPlan(ReqModel<WapReqParamDTO> reqModel) {
        String uuid = reqModel.getBody().getUuid();
        String flag = wapConfigService.deletePlanRedis(uuid);
        Map<String,Object> map = new HashMap<>();
        if("success".equals(flag)){
            Prpdwapconfig prpdwapconfig = wapConfigService.getPrpdwapconfigByUuid(uuid);
            String plantype = "common";
            Object[] obj1 = new Object[]{prpdwapconfig.getLinkcode(),prpdwapconfig.getLinkcode(),uticompanyService.findUticompanyByPK(prpdwapconfig.getComcode()).getCountycode(),prpdwapconfig.getRiskcode()};
            String servicemanagertype="";
            if(null != prpdwapconfig.getServicemanager() && !"".equals(prpdwapconfig.getServicemanager())){
                ElifeServicemanager elifeServicemanager = commonService.queryServiceManagerByCode(prpdwapconfig.getServicemanager());
                if(null !=elifeServicemanager){ //获取团队类型
                    servicemanagertype = elifeServicemanager.getUserclassificationcode();
                }
            }
            List<PrpdwapplantempNew> planList1 = wapConfigService.getWapPlan(obj1,plantype,servicemanagertype);
            List<Map<String,String>> planMapList = new ArrayList<>();
            Map<String,String> planMap = null;
            for(PrpdwapplantempNew planInfo : planList1){
                if("1".equals(planInfo.getValidflag())){
                    planMap = new HashMap<>();
                    planMap.put("planCode",planInfo.getPlangroupcode());
                    planMap.put("planName",planInfo.getPlangroupcname());
                    planMapList.add(planMap);
                }
            }
            if("EBH".equals(prpdwapconfig.getRiskcode())){
                Object[] obj2 = new Object[]{prpdwapconfig.getLinkcode(),prpdwapconfig.getLinkcode(),uticompanyService.findUticompanyByPK(prpdwapconfig.getComcode()).getCountycode(),"EBI"};
                List<PrpdwapplantempNew> planList2 = wapConfigService.getWapPlan(obj2,plantype,servicemanagertype);
                for(PrpdwapplantempNew planInfo : planList2){
                    if("1".equals(planInfo.getValidflag())){
                        planMap = new HashMap<>();
                        planMap.put("planCode",planInfo.getPlangroupcode());
                        planMap.put("planName",planInfo.getPlangroupcname());
                        planMapList.add(planMap);
                    }
                }
            }
            map.put("flag","success");
            map.put("planList",planMapList);
        }else{
            map.put("flag","error");
            map.put("message","接口调用失败，请重试");
        }
        return ApiResponse.businessOk(map);
    }

    public ApiResponse addGZSPage(ReqModel<WapReqParamDTO> reqModel) {
        Map<String, Object> map = null;
        try {
            map = wapConfigService.addGZSPage(reqModel.getBody());
        }catch (Exception e) {
            ApiResponse.fail(BusinessStatus.ERROR);
        }
        return ApiResponse.businessOk(map);
    }

    public ApiResponse deleteGZSPage(ReqModel<WapReqParamDTO> reqModel) {
        Map<String, String> map = null;
        try{
            map = wapConfigService.deleteGZSPage(reqModel.getBody());
        }catch (Exception e) {
            ApiResponse.fail(BusinessStatus.ERROR);
        }
        return ApiResponse.businessOk(map);
    }

    public ApiResponse addHealthQuestionnaire(ReqModel<WapReqParamDTO> reqModel) {
        Map<String, Object> map = null;
        try {
            map = wapConfigService.addHealthQuestionnaire(reqModel.getBody());
        }catch (Exception e) {
            ApiResponse.fail(BusinessStatus.ERROR);
        }
        return ApiResponse.businessOk(map);
    }

    public ApiResponse delHealthQuestionnaire(ReqModel<WapReqParamDTO> reqModel) {
        Map<String, String> map = null;
        try{
            map = wapConfigService.delHealthQuestionnaire(reqModel.getBody());
        }catch (Exception e) {
            ApiResponse.fail(BusinessStatus.ERROR);
        }
        return ApiResponse.businessOk(map);
    }

    /**
     * 初始化下载二维码信息
     * @param reqModel
     * @return
     */
    public ApiResponse initDownloadQRCode(ReqModel<WapReqParamDTO> reqModel) {
        Map<String, String> map = null;
        try{
            map = wapConfigService.initDownloadQRCode(reqModel.getBody().getUuid());
        }catch (Exception e) {
            ApiResponse.fail(BusinessStatus.ERROR);
        }
        return ApiResponse.businessOk(map);
    }
    @Autowired
    private UticonfigMapper uticonfigMapper;
    @Autowired
    private PrpdplanMapper prpdplanMapper;
    @Autowired
    private UticompanyMapper uticompanyMapper;
    public ApiResponse checkDimensionremark(ReqModel<WapPlanDTO> reqModel) {
        String riskcode = reqModel.getBody().getRiskcode();
        String comcode = reqModel.getBody().getComcode();
        // 险种不是ZID，直接返�?0
        if(StringUtils.isEmpty(comcode) || StringUtils.isEmpty(riskcode) || !(StringUtils.equals("ZID", riskcode) || StringUtils.equals("ZDB", riskcode))){
            return ApiResponse.ok(new ResultVO("0"));
        }
        // 判断支持的地址
        Uticonfig uticonfig = uticonfigMapper.findByPKAndValidstatus("1", "dimensionremark", "10000000", "COM");
        if(ObjectUtils.isEmpty(uticonfig) || StringUtils.isEmpty(uticonfig.getExtend1())){
            return ApiResponse.ok(new ResultVO("0"));
        }
        List<String> salesComCodes = Arrays.asList(uticonfig.getExtend1().split(","));
        if(!salesComCodes.contains(comcode)){
            return ApiResponse.ok(new ResultVO("0"));
        }

        return ApiResponse.ok(new ResultVO("1"));
    }

    /**
     * 微信链接二维�?-今年保单清单查询
     *
     * @param reqBody
     * @return
     */
    public ApiResponse<ResModel> queryWapProposal(ReqModel<PolicyOrderReqDTO> reqBody) {
        reqBody.getBody().setSeUsercode(getSessionUser().getUserCode());
        reqBody.getBody().setSeUsertype(getSessionUser().getBelongComtype());
        reqBody.getBody().setBelongComcode(getSessionUser().getBelongComcode());
        reqBody.getBody().setPlatformCode("WPE");
        ArrayList<String> strings = new ArrayList<>();
        strings.add("P1");
//        strings.add("P2");
        reqBody.getBody().setBusinessType(strings);
//        DateTimeFormatter dateTimeFormatter = DateTimeFormatter.ofPattern("yyyy-MM-dd");
//        String year = LocalDate.now().withDayOfYear(1).format(dateTimeFormatter);
//        reqBody.getBody().setStartDateOpen(year);
//        String tommorroYear = LocalDate.now().plusYears(1).withDayOfYear(1).format(dateTimeFormatter);
//        reqBody.getBody().setStartDateClosed(tommorroYear);

        return wapConfigService.quueryWapProposal(reqBody);
    }

    /**
     * 在线比对
     *
     * @param
     * @return
     */
    public ApiResponse<ResModel> compareProposal(WapUploadDTO uploadDTO, HttpServletResponse res) {
        InputStream inputStream = null;
        HSSFSheet sheet = null;
        int allRowNum = 0;
        try {
            OutputStream os = res.getOutputStream();
            List<String> identityNumberList;
            byte[] decode = Base64.decode(uploadDTO.getFile());
            inputStream = new ByteArrayInputStream(decode);
            HSSFWorkbook wb = new HSSFWorkbook(inputStream);
            log.info("在线对比compareProposal 获取workbook");
            sheet = wb.getSheetAt(0);
            allRowNum = sheet.getLastRowNum() + 1;
            HSSFCell cell = null;
            //获取有效列数和列名称
            HSSFRow titleRow = sheet.getRow(2);
            int cellNum = titleRow.getLastCellNum();
            String sheetTitleStr = "";
            for (int i = 0; i < cellNum; i++) {
                if (titleRow.getCell(i) != null && !StringTools.formatCellToString(titleRow.getCell(i)).isEmpty()) {
                    sheetTitleStr += titleRow.getCell(i);
                } else {
                    break;
                }
            }
            if ("1".equals(uploadDTO.getIsXYX()) && 9 == cellNum && sheetTitleStr.equals(xyxTitle)) {
                uploadDTO.setIsXYX("1");
            } else if ("0".equals(uploadDTO.getIsXYX()) && 4 == cellNum && sheetTitleStr.equals(notXyxTitle)) {
                uploadDTO.setIsXYX("0");
            } else {
                return ApiResponse.fail("-1", "请输入正确模�?");
            }

            int rowsNum = allRowNum;
            for (int nu = 0; nu < allRowNum; nu++) {
                HSSFRow rows = sheet.getRow(nu);
                rows.createCell(cellNum).setCellStyle(rows.getCell(1).getCellStyle());
                rows.createCell(cellNum+1).setCellStyle(rows.getCell(1).getCellStyle());
                cell = rows.getCell(1);
                if (nu >= 3 && (null == cell)) {
                    rowsNum = rowsNum - 1;
                } else if (nu >= 3 && StringTools.formatCellToString(cell).isEmpty()) {
                    rowsNum = rowsNum - 1;
                }
            }
            log.info("有效总行数为：：：：：：：：{}", rowsNum - 3);
            if (rowsNum > 5003) {
                return ApiResponse.fail("-1", "最多可比对5000条数�?!");
            }

            CellRangeAddress newCellAddresses0 = new CellRangeAddress(0, 0, 0, cellNum+1);
            CellRangeAddress newCellAddresses1 = new CellRangeAddress(1, 1, 0, cellNum+1);
            sheet.removeMergedRegion(0);
            sheet.addMergedRegion(newCellAddresses0);
            sheet.removeMergedRegion(0);
            sheet.addMergedRegion(newCellAddresses1);
            sheet.getRow(2).getCell(cellNum).setCellValue("匹配保单�?");
            sheet.getRow(2).getCell(cellNum+1).setCellValue("  保费  ");
            sheet.setGridsPrinted(true);
            sheet.setPrintGridlines(true);
            sheet.autoSizeColumn(cellNum);
            sheet.autoSizeColumn(cellNum+1);

            OrderListReqBody req = new OrderListReqBody();
            DateTimeFormatter dateTimeFormatter = DateTimeFormatter.ofPattern("yyyy-MM-dd");
            String year = LocalDate.now().withDayOfYear(1).format(dateTimeFormatter);
            String nextYear = LocalDate.now().plusYears(1).withDayOfYear(1).format(dateTimeFormatter);
            req.setStartDateOpen(year);
            req.setStartDateClosed(nextYear);
            req.setBelongComcode(getSessionUser().getBelongComcode());
            String uuid = StringUtils.isNotBlank(uploadDTO.getLinkCode()) ? prpdwapconfigMapper.getUUIDPrpdWapByLinkCode(uploadDTO.getLinkCode()) : "";
            if (StringUtils.isNotBlank(uuid)) {
                req.setGatherNo(uuid);
            } else {
                req.setGatherNo(uploadDTO.getLinkCode());
            }
            List<OrderListReqBody> orderList = prpBusinessExtendService.getOrderByInsuredInfo(req);
            // 预构建多维度订单索引
            Map<String, List<OrderListReqBody>> orderIndexMap = buildOrderIndexMap(orderList);

            sheet.getWorkbook().setForceFormulaRecalculation(false); // 遍历前关�?
            for (int i = 3; i < rowsNum; i++) {
                HSSFRow customRow = sheet.getRow(i);
                String studentName = getCellValueSafely(customRow.getCell(1));
                if (StringUtils.isBlank(studentName)) {
                    continue;
                }
                String identityNumber = getCellValueSafely(customRow.getCell(2));
                String phoneNumber = getCellValueSafely(customRow.getCell(3));

                String queryKey = buildQueryKey(studentName, identityNumber, phoneNumber);
                // 从索引中获取匹配的订单（无匹配则返回空列表）
                List<OrderListReqBody> matchedOrders = orderIndexMap.getOrDefault(queryKey, Collections.emptyList());

                if ("1".equals(uploadDTO.getIsXYX())) {
                    String school = getCellValueSafely(customRow.getCell(4));
                    String grade = getCellValueSafely(customRow.getCell(5));
                    String classes = getCellValueSafely(customRow.getCell(6));
                    String college = getCellValueSafely(customRow.getCell(7));
                    String major = getCellValueSafely(customRow.getCell(8));
                    // 过滤已匹配的订单
                    matchedOrders = matchedOrders.stream()
                            .filter(order -> matchSchoolInfo(order, school, grade, classes, college, major))
                            .collect(Collectors.toList());
                }

                customRow.getCell(cellNum).setCellValue(matchedOrders.size());
                double premium = matchedOrders.isEmpty() ? 0.0 : matchedOrders.get(0).getSumPremium().doubleValue();
                customRow.getCell(cellNum+1).setCellValue(premium);
            }
            sheet.getWorkbook().setForceFormulaRecalculation(true); // 遍历前关�?

            // 文件名处理（防止中文乱码�?
            SimpleDateFormat formatter = new SimpleDateFormat("yyyyMMdd");
            String format = formatter.format(new Date());
            String encode = Base64.encode( "在线比对结果-" + format ) + ".xls";
            String encodeName = URLEncoder.encode(encode, "UTF-8");
            res.reset();
            res.setCharacterEncoding("UTF-8");
            // Content-disposition 告诉浏览器以下载的形式打开
            res.setHeader("Content-Disposition", "attachment; filename=" + encodeName);// 要保存的文件�?
            res.setContentType("application/vnd.ms-excel");
            wb.write(os);
            wb.close();
            os.close();
        } catch (IOException e) {
            log.error(e.getMessage(),e);
            return ApiResponse.fail("-1", e.getMessage());
        } finally {
            try {
                if (inputStream != null) {
                    inputStream.close();
                }
            } catch (IOException e) {
                e.printStackTrace();
            }
        }
        return null;
    }


    public ApiResponse<ResModel> queryHandlerList(ReqModel<WapConfigParamDTO> wapConfigParamDTOReqModel) {

        WapConfigParamDTO wapConfigParamDTO = wapConfigParamDTOReqModel.getBody();
        //按条件查询wap配置信息
        Page<WapInItVO> wapInItVO = wapConfigService.queryHandlerList(wapConfigParamDTO);

        ResModel<List<WapInItVO>> resModel = ResModel.data(wapInItVO.getResult());
        resModel.setPages(PageUtil.convertToPage(wapInItVO));
        return ApiResponse.ok(resModel);
    }

    /**
     * 生成Excel行的查询�?
     */
    private String buildQueryKey(String studentName, String identityNumber, String phoneNumber) {
        // 基础键：仅姓名（姓名已校验非空）
        StringBuilder keyBuilder = new StringBuilder("NAME:").append(studentName);
        // 证件号非空：追加到键�?
        if (StringUtils.isNotBlank(identityNumber)) {
            keyBuilder.append("|ID:").append(identityNumber);
        }
        // 手机号非空：追加到键�?
        if (StringUtils.isNotBlank(phoneNumber)) {
            keyBuilder.append("|PHONE:").append(phoneNumber);
        }
        return keyBuilder.toString();
    }
    /**
     * 建多维度索引
     * 为每个订单生成所有可能的查询键（空字段不参与键组合）
     */
    private Map<String, List<OrderListReqBody>> buildOrderIndexMap(List<OrderListReqBody> orderList) {
        Map<String, List<OrderListReqBody>> indexMap = new HashMap<>();
        for (OrderListReqBody order : orderList) {
            // 1. 基础键：仅姓名（必须有，原代码姓名空则跳过，订单姓名空也不会被匹配）
            String name = StringUtils.trim(order.getInsuredName());
            if (StringUtils.isBlank(name)) {
                continue; // 订单姓名为空，原代码不会匹配，直接跳�?
            }
            String baseKey = "NAME:" + name; // 用前缀区分键类型，避免冲突

            // 2. 生成该订单的所有可能查询键，并存入索引
            List<String> orderKeys = new ArrayList<>();
            String idCard = StringUtils.trim(order.getIdentityNumber());
            String phone = StringUtils.trim(order.getAppliphone());

            // 情况1：仅姓名（订单证件号、手机号都空�?
            orderKeys.add(baseKey);
            // 情况2：姓�?+证件号（订单证件号非空，手机号空�?
            if (StringUtils.isNotBlank(idCard)) {
                orderKeys.add(baseKey + "|ID:" + idCard);
            }
            // 情况3：姓�?+手机号（订单手机号非空，证件号空�?
            if (StringUtils.isNotBlank(phone)) {
                orderKeys.add(baseKey + "|PHONE:" + phone);
            }
            // 情况4：姓�?+证件�?+手机号（订单两者都非空�?
            if (StringUtils.isNotBlank(idCard) && StringUtils.isNotBlank(phone)) {
                orderKeys.add(baseKey + "|ID:" + idCard + "|PHONE:" + phone);
            }

            // 3. 所有键都关联当前订单（同一订单会出现在多个键的列表中，确保多场景匹配）
            for (String key : orderKeys) {
                indexMap.computeIfAbsent(key, k -> new ArrayList<>()).add(order);
            }
        }
        return indexMap;
    }
    /**
     * 安全获取Excel单元格值（处理空单元格、数�?/字符串类型转换）
     */
    private String getCellValueSafely(HSSFCell cell) {
        if (cell == null) {
            return "";
        }
        switch (cell.getCellType()) {
            case STRING:
                return StringUtils.trim(cell.getStringCellValue()); // 去空格，避免匹配时因空格失败
            case NUMERIC:
                // 处理数字（如证件号可能是数字格式，需转为字符串避免丢失前导零�?
                return new DecimalFormat("#").format(cell.getNumericCellValue());
            default:
                return "";
        }
    }
    /**
     * 匹配学平险的学校、年级、班级等信息
     */
    private boolean matchSchoolInfo(OrderListReqBody order, String school, String grade, String classes, String college, String major) {
        // 仅当Excel中的字段非空时，才匹配订单（逻辑与原代码一致）
        if (StringUtils.isNotBlank(school) && !StringUtils.contains(order.getSchool(), school)) {
            return false;
        }
        if (StringUtils.isNotBlank(grade) && !StringUtils.contains(order.getGrade(), grade)) {
            return false;
        }
        if (StringUtils.isNotBlank(classes) && !StringUtils.contains(order.getClassName(), classes)) {
            return false;
        }
        if (StringUtils.isNotBlank(college) && !StringUtils.contains(order.getCollege(), college)) {
            return false;
        }
        if (StringUtils.isNotBlank(major) && !StringUtils.contains(order.getMajor(), major)) {
            return false;
        }
        return true;
    }

    /**
     * 风险管控校验--页面点击刷新按钮时调�?
     * @param wapConfigParamDTOReqModel
     * @return
     */
    public ApiResponse checkVerification(ReqModel<WapConfigParamDTO> wapConfigParamDTOReqModel){
        WapConfigParamDTO wapConfigParamDTO = wapConfigParamDTOReqModel.getBody();
        ResultVO resultVO = new ResultVO();
        Map<String,Object> map = new HashMap<>();
        //组装PrpdWapConfig对象
        Prpdwapconfig wapconfig = new Prpdwapconfig();
        String precheck =  uticonfigService.findByPKAndValidstatus("1", "checkVerification", "10000000", "COM").getConfigvalue().trim();  //校验渠道、归属业务员、服务经理开�?
        if("N".equals(precheck)){
            map.put("flag",true);
            map.put("message","");
        }else{
            SessionUser sessionUser = getSessionUser();
            wapConfigParamDTO.setValidStatus("1");
            wapConfigParamDTO.setLinkCode(wapConfigParamDTO.getLinkCode());
            //获取二维码链接的归属渠道、机构、归属业务员、经办人、服务经理，组装数据调用管控接口 (服务经理校验遗漏�?)
            Page<WapConfigInfoVO> wapConfigInfoVOS = wapConfigService.queryWapConfigByCondition(wapConfigParamDTO, sessionUser);
            List<WapConfigInfoVO> wapConfigInfoVOList = wapConfigInfoVOS.getResult();
            String agentName = "";
            for(WapConfigInfoVO wapConfigInfoVO:wapConfigInfoVOList){
                wapconfig.setAgentcode(wapConfigInfoVO.getAgentCode());
                wapconfig.setComcode(wapConfigInfoVO.getComCode());
                wapconfig.setBelongusercode(wapConfigInfoVO.getBelongUserCode());
                wapconfig.setBelongusername(wapConfigInfoVO.getBeLongUserName());
                wapconfig.setRiskcode(wapConfigInfoVO.getRiskCode());
                wapconfig.setHandlercode(wapConfigInfoVO.getHandlerCode());
                wapconfig.setHandlername(wapConfigInfoVO.getHandlerName());
                wapconfig.setServicemanager(wapConfigInfoVO.getServiceManager());
                wapconfig.setServicemanagername(wapConfigInfoVO.getServiceManagerName());
                wapconfig.setUuid(wapConfigInfoVO.getUuid());
                //获取渠道代码对应的渠道名�?
                PrpdagentKey key = new PrpdagentKey();
                key.setAgentcode(wapConfigInfoVO.getAgentCode());
                key.setComcode(wapConfigInfoVO.getComCode());
                Prpdagent prpdagent = prpdagentMapper.selectByPrimaryKey(key);
                if(null != prpdagent){
                    agentName = prpdagent.getAgentname();
                }
                map = wapOutService.checkVerification(wapconfig,agentName);
            }
        }
        return ApiResponse.businessOk(map);
    }

    /**
     * 查询是否存在出单管控风险的二维码
     * @return
     */
    public ApiResponse findVerification() {
        //参数只传有效状态和风险标识
        WapConfigParamDTO wapConfigParamDTO = new WapConfigParamDTO();
        SessionUser sessionUser = getSessionUser();
        wapConfigParamDTO.setValidStatus("1");
        wapConfigParamDTO.setVerificationFlag("1");
//        Date date = new Date();
//        SimpleDateFormat dateFormat = new SimpleDateFormat("yyyy-MM-dd");
//        wapConfigParamDTO.setVerificationTime(dateFormat.format(date));
        Page<WapConfigInfoVO> wapConfigInfoVOS = wapConfigService.queryWapConfigByCondition(wapConfigParamDTO, sessionUser);
        Map<String,Object> map = new HashMap<>();
        boolean flag = false;
        if(CollectionUtil.isNotEmpty(wapConfigInfoVOS)){
            flag = true;
        }else{
            flag = false;
        }
        map.put("flag",flag);
        return ApiResponse.businessOk(map);
    }


    /**
     * 定时更新风险管控
     * @return
     */
    public void checkVerificationJob() {
        Prpdwapconfig wapconfig = new Prpdwapconfig();
        //获取全部有效二维码链�?
        List<WapConfigInfoVO> wapConfigInfoVOList = wapConfigService.queryWapConfigByValid();
        String agentName = "";
        for(WapConfigInfoVO wapConfigInfoVO:wapConfigInfoVOList){
            //组装校验过程涉及的数�?
            wapconfig.setAgentcode(wapConfigInfoVO.getAgentCode());
            wapconfig.setComcode(wapConfigInfoVO.getComCode());
            wapconfig.setBelongusercode(wapConfigInfoVO.getBelongUserCode());
            wapconfig.setBelongusername(wapConfigInfoVO.getBeLongUserName());
            wapconfig.setRiskcode(wapConfigInfoVO.getRiskCode());
            wapconfig.setHandlercode(wapConfigInfoVO.getHandlerCode());
            wapconfig.setHandlername(wapConfigInfoVO.getHandlerName());
            wapconfig.setServicemanager(wapConfigInfoVO.getServiceManager());
            wapconfig.setServicemanagername(wapConfigInfoVO.getServiceManagerName());
            wapconfig.setUuid(wapConfigInfoVO.getUuid());
            //获取渠道代码对应的渠道名�?
            PrpdagentKey key = new PrpdagentKey();
            key.setAgentcode(wapConfigInfoVO.getAgentCode());
            key.setComcode(wapConfigInfoVO.getComCode());
            Prpdagent prpdagent = prpdagentMapper.selectByPrimaryKey(key);
            if(null != prpdagent){
                agentName = prpdagent.getAgentname();
            }
            wapOutService.checkVerification(wapconfig,agentName);
        }
    }

    /**
     * 发送风险核控结�?
     */
    public void sendWapCheckMail() {
        List<WapCheckVerificationVO> list = wapConfigService.getVerificationJobResult();

        if(CollectionUtil.isEmpty(list)){
            log.info("没有风险预警发送数�?");
        }else{
            wapMailService.sendWapCheckMail(list);
        }

        log.info("风险预警发送结�?");
    }

    public void sendCarAgent(Prpdwapconfig prpdwapconfig, String sessionid, List<PrpdwapconfigUser> userList) {
        Uticonfig carAgentUrlConfig = uticonfigMapper.findByPKAndValidstatus("1", "carAgent_sendCarAgent_url", "00000000", "COM");
        if (null == carAgentUrlConfig || !StringUtils.equals("1", carAgentUrlConfig.getFlag())) {
            //开关关闭，不同步车�?
            log.info("【同步车渠接口�? 配置回传 开关关闭，不同�?");
            return;
        }
        String carUserUrl = carAgentUrlConfig.getConfigvalue();
        List<PlanResultVO> list = wapConfigService.getValidPlan(sessionid, prpdwapconfig.getLinkcode(), prpdwapconfig.getRiskcode());
        String agentType = prpdagentMapper.queryAgenttype(prpdwapconfig.getAgentcode(), prpdwapconfig.getComcode());
        CarAgentSendWapInfo carAgentSendWapInfo = new CarAgentSendWapInfo()
                .setLinkCode(prpdwapconfig.getLinkcode())
                .setLinkName(prpdwapconfig.getLinkname())
                .setLinkUrl(prpdwapconfig.getLinkurl())
                .setProductCode(prpdwapconfig.getRiskcode())
                .setSolutionCount(list.size())//方案数量
                .setPlanCodeList(list.stream().map(plan -> new PlanCode(plan.getPlanCode(), plan.getPlanName())).collect(Collectors.toList())) //方案列表
                .setComCode(prpdwapconfig.getComcode())
                .setComName(prpdwapconfig.getComcname())
                .setBusinessCode(agentType.substring(0, 1))
                .setAgentCode(prpdwapconfig.getAgentcode())
                .setAgentName(prpdwapconfig.getAgentcname())
                .setAssigneeCode(prpdwapconfig.getBelongusercode())
                .setAssigneeName(prpdwapconfig.getBelongusername())
                .setHandlerCode(prpdwapconfig.getHandlercode())
                .setHandlerName(prpdwapconfig.getHandlername())
                .setServiceManagerCode(prpdwapconfig.getServicemanager())
                .setServiceManagerName(prpdwapconfig.getServicemanagername())
                .setConfigDate(new SimpleDateFormat("yyyy-MM-dd HH:mm:ss").format(new Date()))
                .setLinkStatus(StringUtils.isBlank(prpdwapconfig.getValidstatus()) ? 0 : Integer.parseInt(prpdwapconfig.getValidstatus()))
                .setStoreCode(prpdwapconfig.getStorecode())
                .setValidStartDate(new SimpleDateFormat("yyyy-MM-dd").format(prpdwapconfig.getValidtimestart()))
                .setValidEndDate(new SimpleDateFormat("yyyy-MM-dd").format(prpdwapconfig.getValidtimeend()));
        if (CollectionUtils.isNotEmpty(userList)) {
            //出单员列�?
            carAgentSendWapInfo.setOrderUserList(userList.stream().map(plan -> new OrderUserCode(plan.getUsercode(), plan.getUsername())).collect(Collectors.toList()));
        }
        try {
            log.info("【同步车渠接口】配置回�? url:{}", carUserUrl);
            log.info("【同步车渠接口】配置回�? 请求报文:{}---------", JSONObject.toJSONString(carAgentSendWapInfo));
            String responseJson = new String(NetUtil.request(carUserUrl, JSONObject.toJSONString(carAgentSendWapInfo), true, "UTF-8", false, null, null, "json", 60000, 180000, null), StandardCharsets.UTF_8);
            log.info("【同步车渠接口】配置回�? 返回报文：{}---------", responseJson);
        } catch (Exception e) {
            e.printStackTrace();
            log.error(e.getMessage(), e);
        }
    }

}

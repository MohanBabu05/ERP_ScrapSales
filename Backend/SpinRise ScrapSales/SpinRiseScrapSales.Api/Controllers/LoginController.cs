using Microsoft.AspNetCore.Mvc;
using SpinRiseScrapSales.Application.DTOs;
using SpinRiseScrapSales.Application.Interfaces;

namespace SpinRiseScrapSales.Api.Controllers
{
    [ApiController]
    [Route("api/[controller]")]
    public class LoginController : ControllerBase
    {
        private readonly IDivisionService _divisionService;
        private readonly ICompanyService _companyService;
        private readonly IUserService _userService;
        private readonly IPasswordService _passwordService;
        private readonly IFinYearService _finYearService;

        public LoginController(
            IDivisionService divisionService,
            ICompanyService companyService,
            IUserService userService,
            IPasswordService passwordService,
            IFinYearService finYearService)
        {
            _divisionService = divisionService;
            _companyService = companyService;
            _userService = userService;
            _passwordService = passwordService;
            _finYearService = finYearService;
        }

        [HttpGet("divisions")]
        public async Task<IActionResult> GetDivisions()
        {
            var divisions = await _divisionService.GetDivisionsAsync();
            return Ok(divisions);
        }

        [HttpGet("companies")]
        public async Task<IActionResult> GetCompanies()
        {
            var companies = await _companyService.GetCompaniesAsync();
            return Ok(companies);
        }

        [HttpPost("username")]
        public async Task<IActionResult> GetUserName([FromBody] UserLookupRequestDto request)
        {
            if (string.IsNullOrWhiteSpace(request.DivCode) || string.IsNullOrWhiteSpace(request.UserName))
            {
                return BadRequest("DivCode and UserName are required.");
            }

            var user = await _userService.GetUserAsync(request.DivCode, request.UserName);
            if (user is null)
            {
                return NotFound("User not found for the given division.");
            }

            return Ok(user);
        }

        [HttpPost("password")]
        public async Task<IActionResult> ValidatePassword([FromBody] PasswordValidationRequestDto request)
        {
            if (string.IsNullOrWhiteSpace(request.DivCode)
                || string.IsNullOrWhiteSpace(request.UserId)
                || string.IsNullOrWhiteSpace(request.ALevel)
                || string.IsNullOrWhiteSpace(request.Password))
            {
                return BadRequest("DivCode, UserId, ALevel and Password are required.");
            }

            var isValid = await _passwordService.ValidateAsync(request);
            if (!isValid)
            {
                return Unauthorized("Invalid credentials.");
            }

            return Ok(new { isValid = true });
        }

        [HttpGet("finyear")]
        public async Task<IActionResult> GetFinYear([FromQuery] DateOnly date)
        {
            var result = await _finYearService.ValidateAsync(date);
            if (result is null)
            {
                return BadRequest("Selected date does not fall within any financial year.");
            }

            return Ok(result);
        }
    }
}
